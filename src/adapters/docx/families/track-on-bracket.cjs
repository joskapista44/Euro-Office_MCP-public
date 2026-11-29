'use strict';

/**
 * GH #479 U11.3a (track mode ON, the FAMILY-NEUTRAL part every family opened under track mode shares).
 *
 * U11.1b measured, per family, that a write made while track mode is ON can be rejected back to the original and accepted to the track-OFF result (the REVERSIBLE
 * families). This module is what opening such a family needs and nothing else: the track-mode read, the SAME document-global `SetTrackRevisions(true)` -> write
 * -> restore bracket paragraph.cjs / formatting.cjs already prove LIVE (U5a-c), wrapped AROUND the family's own untouched untracked command body, and the "new
 * revisions exist, every one is bound to the write's own blocks, and no revision of the before-state is gone" re-proof of the fresh after-state.
 *
 * What is NOT claimed here (named, never rounded): that rejecting the revisions restores the original, or that accepting them equals the track-OFF write. Those
 * are each family's own LIVE criteria; this file only makes the write reachable and checkable.
 */

const { trackedChangesListOf, norm } = require('../inventory.cjs');
const { textHostBlocks, partKeyOf } = require('./doc-level-revision-exemption.cjs');

/** The document's own track-mode flag (inventory.cjs trackChangesOf) -- never re-derived. */
function isTrackModeOn(primary) {
  return !!(primary && primary.document && primary.document.trackChanges && primary.document.trackChanges.trackModeOn === true);
}

/**
 * The family's own command body, run inside the track bracket. The body keeps every statement and every `return` it already has (it runs as a function of its
 * own), so its guards, its drift checks and its receipt are byte-identical; only what surrounds it is new. The restore ALWAYS runs, whatever the body returned,
 * and a restore that did not take is a NAMED failure (the same never-silently-swallowed discipline as every other tracked primitive).
 * `receiptOnUndefined`: a body that returns nothing on success is reported `{ ok: true }` -- its own L1 read decides whether the write is there.
 */
function trackedBracketBody(innerBody, { receiptOnUndefined, writeFailureReason = 'tracked-write-threw' } = {}) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  let inner;
  try {
    window.__eoCommandPhase = 'write';
    inner = (function () {${innerBody}})();
  } catch (err) {
    inner = { ok: false, reason: ${JSON.stringify(writeFailureReason)}, stage: 'WRITE', error: String(err).slice(0, 200) };
  }
  window.__eoCommandPhase = 'track-restore';
  let restoreError = null;
  let trackAfterRestore = null;
  try {
    doc.SetTrackRevisions(wasTrackOn);
    trackAfterRestore = doc.IsTrackRevisions();
  } catch (err) {
    restoreError = String(err).slice(0, 200);
  }
  if (restoreError !== null || trackAfterRestore !== wasTrackOn) {
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, writeOutcome: inner === undefined ? null : inner };
  }
  window.__eoCommandPhase = 'done';
  ${receiptOnUndefined ? 'return inner === undefined ? { ok: true } : inner;' : 'return inner;'}
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

const signatureOf = c => `${c.type}\u0000${c.rawType || ''}\u0000${c.author}\u0000${String(c.date)}\u0000${c.reviewedElement}\u0000${String(c.value)}`;

/**
 * The tracked write's own proof, in the fresh after-state: at least ONE revision that was not there before, EVERY new revision sits in a block that carries one
 * of the write's own texts (or, when `allowBlocks` names block indexes, in one of those -- e.g. the anchor the new paragraphs hang off), and NO revision of the
 * before-state is gone (lostRevisions === 0). Both lists must be readable; an unlocated new revision is NOT bound (it cannot be shown to belong to this write).
 * `texts`: one string or an array of strings (a batch write).
 */
function newRevisionsBoundToTargets(before, after, texts, { allowBlocks = [], allowNotes = [], allowParts = [], level = 'TRACKED' } = {}) {
  const b = trackedChangesListOf((before.primary && before.primary.document) || null, (before.primary && before.primary.blocks) || []);
  const a = trackedChangesListOf((after.primary && after.primary.document) || null, (after.primary && after.primary.blocks) || []);
  if (!b || !a || !Array.isArray(b.changes) || !Array.isArray(a.changes)) return { ok: false, evidence: { reason: 'tracked-changes-unreadable' } };
  const seen = new Map();
  for (const c of b.changes) seen.set(signatureOf(c), (seen.get(signatureOf(c)) || 0) + 1);
  const fresh = [];
  for (const c of a.changes) {
    const k = signatureOf(c);
    if ((seen.get(k) || 0) > 0) seen.set(k, seen.get(k) - 1); else fresh.push(c);
  }
  // every revision the document carried BEFORE must still be there (same multiset, matched by signature): a tracked write that removes or accepts a pre-existing
  // revision (another author's, or one in another block) is a defect the new-revisions check alone cannot see. What is left unmatched in `seen` was lost.
  const lostRevisions = [...seen.values()].reduce((n, v) => n + v, 0);
  const hosts = new Set((Array.isArray(texts) ? texts : [texts]).flatMap(t => textHostBlocks(after.primary, t)));
  for (const i of allowBlocks) if (Number.isInteger(i)) hosts.add(i);
  // GH #479 U11.3f: a revision the engine wrote INSIDE a note the write itself created (`noteLocation`, inventory.cjs U10.10) is bound too -- when the fresh note list entry at that index
  // carries the write's own note text (`allowNotes`: [{ kind, text }]). The body host rule above is unchanged; a note revision of any OTHER note stays unbound.
  const doc = (after.primary && after.primary.document) || null;
  const inOwnNote = c => !!c.noteLocation && allowNotes.some(n => {
    const list = doc && Array.isArray(doc[`${n.kind}s`]) ? doc[`${n.kind}s`] : null;
    return c.noteLocation.kind === n.kind && !!list && Number.isInteger(c.noteLocation.index) && typeof list[c.noteLocation.index] === 'string' && norm(list[c.noteLocation.index]) === norm(n.text);
  });
  // GH #479 U12.2b: a revision the engine wrote INSIDE a header / footer part (`partLocation`, inventory.cjs U10.10/U10.11) is bound too -- when that part is one of `allowParts` (the write's own `<header|footer>|<section>|<variant>`
  // key, doc-level-revision-exemption.cjs partKeyOf). Any other part's revision stays unbound.
  const inOwnPart = c => !!c.partLocation && allowParts.includes(partKeyOf(c.partLocation));
  const bound = c => (!!c.object && Number.isInteger(c.object.blockIndex) && hosts.has(c.object.blockIndex)) || inOwnNote(c) || inOwnPart(c);
  const unbound = fresh.filter(c => !bound(c));
  return { ok: fresh.length >= 1 && unbound.length === 0 && lostRevisions === 0, evidence: { newRevisions: fresh.length, unboundNewRevisions: unbound.length, lostRevisions, types: fresh.map(c => c.rawType || c.type), level, ...(unbound.length ? { unboundDetail: unbound.slice(0, 5).map(c => ({ type: c.rawType || c.type, located: !!c.object, blockIndex: c.object ? c.object.blockIndex : null, noteLocated: !!c.noteLocation, unresolvedReason: c.unresolvedReason || null })) } : {}) } };
}

/**
 * The text shape of a target (a table cell, a header part) in the fresh after-state of a TRACKED write -- a NAMED shape, or null (never a catch-all):
 *   final-only                 the read shows the new text only (the pending-deleted text is excluded from the read)
 *   deleted-plus-final         the deleted old text followed by the new text, nothing else
 *   deleted-with-final-spliced the OLD text with the new text inserted ONCE somewhere in it (U12.1c LIVE, a two-paragraph cell: the new run sits in the FIRST paragraph, the deleted text of every paragraph is still read).
 *                              Exact, not loose: removing the new text once leaves EXACTLY the old text, and nothing else may differ.
 */
function trackedTextShape(afterText, oldText, newText) {
  const t = norm(afterText); const o = norm(oldText); const n = norm(newText);
  if (t === n) return 'final-only';
  if (t === norm(o + n) || t === norm(`${o} ${n}`)) return 'deleted-plus-final';
  const at = n === '' ? -1 : t.indexOf(n);
  if (at >= 0 && norm(t.slice(0, at) + t.slice(at + n.length)) === o) return 'deleted-with-final-spliced';
  return null;
}

module.exports = { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets, signatureOf, trackedTextShape };
