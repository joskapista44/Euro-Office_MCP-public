'use strict';

/**
 * GH #497 U2: the post-save step of a docx write that puts externally LINKED images back (the document server saves them embedded after any other successful write, GH #485 / #497 U1..U1e).
 * Runs in the docx write path's tail, BEFORE the linked-image loss check (docx-write-tools.cjs createDocxWriteExecution), only for a document that held a linked image BEFORE the write and
 * whose save was confirmed:
 *   1. read the saved package, restore the links (restoreLinkedImages: pre-write package vs saved package, a pure rewrite);
 *   2. locate the file in place: the file's own listing row (name, href) -> its folder's fileId (the EXISTING path-based PROPFIND) -> the folder listing must show a row of that NAME whose fileId IS the
 *      target fileId (a name that does not identify the very same file writes NOTHING);
 *   3. put it back IN PLACE (broker v2 put, overwrite + a quoted If-Match etag) -- retried until the document server lets go of the file (the lock answers 423 / 412 for a few seconds after a save,
 *      GH #497 U1e: ~3-9 s); every attempt takes a FRESH etag and, if the file changed since the package was read, RE-READS and re-derives the restore, so a newer save is never overwritten with stale bytes;
 *   4. read the stored package back and prove it: the stored bytes ARE the restored bytes and every linked image is a link again.
 * Anything short of that is a NAMED NOT_RESTORED with the state of the images the user is left with -- never silent. Pure orchestration: the broker access, the clock and the pause are injected.
 */

const crypto = require('node:crypto');
const { restoreLinkedImages, externalLinkedBlipCount, imageIntegrity } = require('../adapters/docx/linked-image-restore.cjs');
const { filesRootRelativePath } = require('./nc-webdav-v2-source.cjs');

const DEFAULT_LOCK_MAX_MS = 90000;
const DEFAULT_POLL_MS = 2000;
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
const dirname = p => (p.includes('/') ? p.slice(0, p.lastIndexOf('/')) : '');
const REQUIRED = ['readPackage', 'statFile', 'resolveFolderFileId', 'listFolder', 'putInPlace'];

/** what the user is left with when the images could NOT be put back: the saved package's own state */
const leftAs = 'the linked images stay as the save left them (embedded, or lost when their target was unreachable)';
const notRestored = (code, reason, extra = {}) => ({ status: 'NOT_RESTORED', code, reason, imagesState: leftAs, ...extra });

/**
 * -> null (nothing to do: the document had no linked image / the write did not save) | { status: 'RESTORED' | 'NOT_NEEDED' | 'NOT_RESTORED', ... }
 * `preBytes`: the package as stored BEFORE the write. `persistenceState`: the write's own persistence state.
 */
async function restoreLinkedImagesAfterWrite({ source, fileId, preBytes, persistenceState, pause = ms => new Promise(r => setTimeout(r, ms)), now = Date.now, lockMaxMs = DEFAULT_LOCK_MAX_MS, pollMs = DEFAULT_POLL_MS }) {
  if (persistenceState !== 'FORCESAVE_CONFIRMED') return null;
  const preLinked = Buffer.isBuffer(preBytes) ? externalLinkedBlipCount(preBytes) : null;
  if (!preLinked) return null; // null (unreadable pre-write package) or 0: no linked image -> no extra step; the existing loss check decides
  if (!source || REQUIRED.some(m => typeof source[m] !== 'function')) return notRestored('RESTORE_SOURCE_UNAVAILABLE', 'no broker source with the in-place write-back capability is configured');
  const t0 = now();
  try {
    // locate the file (name, folder) BEFORE any waiting: a file that cannot be addressed in place is a named limit, not a timeout
    const st = await source.statFile(fileId);
    if (!st || st.ok !== true) return notRestored('FILE_NOT_ADDRESSABLE', `the file's own listing row could not be read: ${st && st.code ? st.code : 'unknown'}`);
    const rel = filesRootRelativePath(st.href);
    if (rel === null) return notRestored('OUTSIDE_PRINCIPAL_ROOT', 'the file is not under the requester\'s own files root (a shared / mounted file) -- it cannot be put back in place');
    const folderPath = dirname(rel);
    const parent = await source.resolveFolderFileId(folderPath);
    if (!parent || parent.ok !== true) return notRestored('PARENT_UNRESOLVED', `the folder's fileId could not be resolved: ${parent && parent.code ? parent.code : 'unknown'}`);
    const attemptsLog = []; let cached = null; let lastRestore = null;
    for (;;) {
      // the etag FIRST, then the package: a save in between makes the put refuse (stale etag), never overwrite
      const folder = await source.listFolder(parent.fileId);
      if (!folder || folder.ok !== true) return notRestored('PARENT_LIST_FAILED', `the folder could not be listed: ${folder && folder.code ? folder.code : 'unknown'}`, { waitedMs: now() - t0 });
      const row = folder.rows.find(r => r.name === st.name && r.fileId !== null && String(r.fileId) === String(fileId));
      if (!row) return notRestored('NAME_DOES_NOT_IDENTIFY_FILE', 'the folder + name does not show the target file (no row of that name with that fileId) -- nothing was written', { waitedMs: now() - t0 });
      if (!row.etag) return notRestored('NO_ETAG', 'the listing carries no etag for the file -- an unconditional overwrite is refused', { waitedMs: now() - t0 });
      if (!cached || cached.etag !== row.etag) {
        const post = await source.readPackage(fileId);
        if (!post || post.ok !== true) return notRestored('PACKAGE_READ_FAILED', `the saved package could not be read: ${post && post.code ? post.code : 'unknown'}`, { waitedMs: now() - t0 });
        const rr = restoreLinkedImages({ preBytes, postBytes: post.bytes });
        if (!rr.ok) return rr.code === 'NOTHING_TO_RESTORE' ? { status: 'NOT_NEEDED', reason: 'every linked image is already a link in the saved package', waitedMs: now() - t0 } : notRestored(rr.code, rr.reason, { waitedMs: now() - t0 });
        cached = { etag: row.etag, restored: rr }; lastRestore = rr;
      }
      const put = await source.putInPlace({ parentFileId: parent.fileId, name: st.name, bytes: cached.restored.bytes, ifMatchEtag: row.etag });
      attemptsLog.push({ tMs: now() - t0, http: put.http, ncStatus: put.ncStatus || null, code: put.code || null });
      if (put.ok) {
        // prove it on the STORED package
        const back = await source.readPackage(fileId);
        if (!back || back.ok !== true) return notRestored('READBACK_FAILED', 'the put was accepted but the stored package could not be read back', { waitedMs: now() - t0, attempts: attemptsLog.length });
        if (sha(back.bytes) !== sha(cached.restored.bytes)) return notRestored('READBACK_MISMATCH', 'the stored package is not the restored package (the file changed after the put)', { waitedMs: now() - t0, attempts: attemptsLog.length });
        // the restored package must be CLEAN around images: no orphan media part and no broken internal image relationship beyond what the pre-write package already had (a leftover of the document server's embedding is not a restore)
        const before = imageIntegrity(preBytes) || { orphanMedia: [], brokenInternalImageRels: [] }; const after = imageIntegrity(back.bytes);
        const newOrphans = after ? after.orphanMedia.filter(m => !before.orphanMedia.includes(m)) : null;
        const newBroken = after ? after.brokenInternalImageRels.filter(b => !before.brokenInternalImageRels.some(x => x.rels === b.rels && x.id === b.id)) : null;
        if (!after) return notRestored('READBACK_PACKAGE_UNREADABLE', 'the stored package could not be inspected after the put', { waitedMs: now() - t0, attempts: attemptsLog.length });
        if (newOrphans.length || newBroken.length) return notRestored('READBACK_PACKAGE_NOT_CLEAN', `the stored package still carries leftovers of the embedding: ${newOrphans.length} orphan media part(s) [${newOrphans.join(', ')}], ${newBroken.length} broken internal image relationship(s) [${newBroken.map(b => b.id).join(', ')}]`, { waitedMs: now() - t0, attempts: attemptsLog.length, removedFallbacks: (lastRestore.actions || []).filter(a => a.removedFallbackFor) });
        if (externalLinkedBlipCount(back.bytes) !== preLinked) return notRestored('READBACK_LINKS_NOT_INTACT', `${externalLinkedBlipCount(back.bytes)} of ${preLinked} linked images are links in the stored package`, { waitedMs: now() - t0, attempts: attemptsLog.length });
        return { status: 'RESTORED', restoredImages: lastRestore.restored, linkedImages: preLinked, removedFallbacks: (lastRestore.actions || []).filter(x => x.removedFallbackFor), waitedMs: now() - t0, attempts: attemptsLog.length, statuses: attemptsLog.map(a => a.ncStatus || a.http) };
      }
      // the lock (423) and a stale etag (412) are the NEXTCLOUD's inner status inside a broker answer of HTTP 200 (put.ncStatus) -- the broker's own HTTP code is not the lock signal (LIVE prod); anything else, or an inner status that cannot be read, is a real refusal
      if (put.ncStatus !== 423 && put.ncStatus !== 412) return notRestored('PUT_REFUSED', `the in-place put was refused: broker HTTP ${put.http === null ? 'none' : put.http}${put.code ? ` ${put.code}` : ''}${put.ncStatus ? `, Nextcloud HTTP ${put.ncStatus}` : ', Nextcloud status not readable (not retried)'}`, { waitedMs: now() - t0, attempts: attemptsLog.length, statuses: attemptsLog.map(a => a.ncStatus || a.http) });
      if (now() - t0 >= lockMaxMs) return notRestored('LOCK_NOT_RELEASED', `the document server did not release the file within ${lockMaxMs} ms (last answer: Nextcloud HTTP ${put.ncStatus})`, { waitedMs: now() - t0, attempts: attemptsLog.length, statuses: attemptsLog.map(a => a.ncStatus || a.http) });
      await pause(pollMs);
    }
  } catch (err) {
    return notRestored('RESTORE_STEP_THREW', `the restore step failed unexpectedly: ${String((err && err.message) || err).slice(0, 160)}`);
  }
}

module.exports = { restoreLinkedImagesAfterWrite, DEFAULT_LOCK_MAX_MS, DEFAULT_POLL_MS };
