'use strict';

/**
 * R2: the READ side's session handling, moved verbatim from read-tools.cjs and shared by both formats: GH #100 U4c's
 * warm-session take/hold (the SAME registry key write-tools.cjs uses, so a read and a write on one file+requester share
 * the one held slot), the READ-REWRITES-STORED readLive guard stash, and the dirty-after-read report. The admission
 * gate (session-gate.cjs), the registry (session-registry.cjs) and the reuse rule (session-reuse-rule.cjs) are not
 * changed by the split.
 */

const { sessionKey } = require('./session-registry.cjs');
const { decideReuse } = require('./session-reuse-rule.cjs');

const closeDetail = closed => (closed && closed.detail ? String(closed.detail) : null);

/**
 * GH #100 U4c: the warm-session options of ONE read call, or null (then the call is exactly the pre-reuse one:
 * no registry.take/hold, no extra config fetch). `reuse` = { registry, principal, configSignature } -- the SAME
 * shape and the SAME key (fileId, principal, configSignature) write-tools.cjs's warmSessionOptions builds, so a
 * read and a write on the same file+requester contend for the ONE held slot rather than evicting each other
 * (docs/GH100-U4C-READ-REUSE-DESIGN.md sec. 3). Unlike the write side, a read never calls `withSession`; this
 * mirrors (does not reuse) lifecycle.cjs's private admitWarmSession/endCallKeepingSession admission/release shape,
 * because a read has no handle/opened descriptor of its own to carry through an executor (sec. 1, decision B).
 */
function readWarmSession(reuse, configSource, fileId, lease) {
  if (!reuse || !reuse.registry || reuse.registry.enabled !== true) return null;
  if (!configSource || typeof configSource.getEditorConfig !== 'function') return null;
  const id = String(fileId);
  const key = sessionKey({ fileId: id, principal: reuse.principal, configSignature: reuse.configSignature });
  if (!key) return null;
  const { registry } = reuse;
  return {
    key,
    async take() {
      let taken;
      try { taken = await registry.take(key); } catch { return null; }
      if (!taken) return null;
      lease.track(taken.driver);
      let decision;
      try {
        const driver = taken.driver;
        const health = await driver.health();
        const openedKey = driver.documentKey();
        let freshKey = null;
        try {
          const config = await configSource.getEditorConfig({ fileId: id, operation: 'READ' });
          const k = config && config.document ? config.document.key : null;
          freshKey = typeof k === 'string' && k !== '' ? k : null;
        } catch { freshKey = null; } // a failed fetch is a "no", never "unchanged"
        decision = taken.opened
          ? decideReuse({ health, openedKey, freshKey, lastRelease: taken.lastRelease, requestedOperation: 'READ', openedOperation: taken.opened.operation })
          : { reuse: false, reason: 'no-recorded-open-descriptor' };
        if (decision.reuse) {
          const reset = driver.resetForNextCall();
          if (!reset || reset.ok !== true) decision = { reuse: false, reason: 'reset-failed' };
        }
      } catch {
        decision = { reuse: false, reason: 'reuse-check-threw' };
      }
      // carry the ORIGINAL openedAt/calls/opened descriptor through -- a kept
      // chain must still age toward maxAge/maxCalls (R6), and a session another operation opened
      // (e.g. WRITE) must come back with that SAME descriptor so a later take() of either operation
      // still sees who really opened it, not what THIS call happened to be.
      if (decision.reuse) return { driver: taken.driver, reused: true, reason: decision.reason, openedAt: taken.openedAt, calls: taken.calls, opened: taken.opened };
      try { await taken.driver.close(); } catch { /* best-effort: a dead driver is simply not served */ }
      return null;
    },
    /**
     * hold(driver, session) -> true if kept (the caller must NOT close it), false if NOT kept (the
     * caller must close it -- hold() never closes it itself, so the driver is closed EXACTLY once).
     * ONLY a call whose read actually succeeded may be offered, and ONLY on
     * a REAL driver.release() (never a fabricated confirmation) -- a write-free call accepts a
     * null/confirmed release, exactly the same acceptance rule write-tools.cjs's endCallKeepingSession
     * uses (wroteVerified=false here, a read never dispatches). `session` = { openedAt, calls, opened }
     * from the ORIGINAL open (fresh) or the ORIGINAL taken descriptor (reused) -- never reset to
     * "now"/1 (point 3, R6).
     */
    async hold(driver, session) {
      let released;
      try { released = await driver.release(); } catch (err) { released = { ok: false, detail: String((err && err.message) || err) }; }
      const confirmation = (released && released.confirmation) || null;
      const clean = released && released.ok === true && (!confirmation || confirmation.state === 'confirmed');
      if (!clean) return false;
      let held;
      try {
        held = await registry.hold(key, driver, { openedAt: session.openedAt, calls: session.calls, lastRelease: { ok: true, confirmation }, opened: session.opened });
      } catch { held = { held: false, reason: 'registry-hold-threw' }; }
      return !!(held && held.held === true);
    },
  };
}

// READ-REWRITES-STORED U7: the driver's readLive guard (canSave before / after the property script, the undo issued RIGHT THERE) rides on the payload; readOnce's projection drops it, so it is stashed per driver and
// consumed by the handler. A driver without the guard (a test double, an older driver) stashes nothing -> the after-the-run detection below is the fallback, unchanged.
const READ_GUARDS = new WeakMap();
function stashReadGuard(driver, result) { try { const g = result && result.payload && result.payload.readGuard; if (g && typeof g === 'object' && driver && typeof driver === 'object') READ_GUARDS.set(driver, g); } catch (_e) { /* best-effort */ } }
/** the guard's own record -> a readSession (or null when it says nothing usable): prevented ONLY when the guard's SECOND canSave (after the undo) is false */
function readSessionFromGuard(g) {
  if (!g || typeof g !== 'object') return null;
  if (g.before !== false) return null; // not measured clean before the read: the after-the-run path names it
  if (g.afterScript === false) return { dirtied: false, canSave: false, prevented: false, guard: 'readLive' };
  if (g.afterScript !== true) return { dirtied: null, canSave: null, prevented: false, reason: 'canSave-unreadable', guard: 'readLive' };
  if (!g.undo || g.undo.ok !== true) return { dirtied: true, canSave: true, prevented: false, method: 'undo-all-changes', guard: 'readLive', warning: 'the read script left unsaved changes and the undo could not be issued (' + String((g.undo && g.undo.detail) || 'not-attempted') + '); the DS may re-save the stored package on close' };
  if (g.afterUndo === false) return { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes', guard: 'readLive' };
  return { dirtied: true, canSave: g.afterUndo === true ? true : null, prevented: false, method: 'undo-all-changes', guard: 'readLive', warning: 'the undo was issued right after the read script but the editor is ' + (g.afterUndo === true ? 'STILL dirty' : 'not measurable') + ' afterwards; the DS may re-save the stored package on close' };
}

/**
 * READ-REWRITES-STORED U4: the editor's own dirty flag right AFTER a read, from the driver's canSave() (docx-driver.cjs: asc_isDocumentCanSave). null = this driver cannot say (a test double, a driver without canSave) -- the field is then ABSENT,
 * never a guessed false. `dirtied: true` = the read left unsaved changes in the editor (the DS re-saves the stored package on close); `dirtied: null` = canSave unreadable, named. `prevented` is ALWAYS false here: this layer only REPORTS.
 */
async function readSessionStateOf(driver, opts) {
  if (!driver || typeof driver.canSave !== 'function') return null;
  const measure = async () => { const s = await driver.canSave(); return s && s.ok === true && typeof s.canSave === 'boolean' ? s.canSave : null; };
  try {
    const fromGuard = opts && opts.guard ? readSessionFromGuard(opts.guard) : null;
    if (fromGuard && fromGuard.dirtied === true && fromGuard.prevented === true) return fromGuard; // undone RIGHT AFTER the script: nothing left to measure
    const after = await measure();
    if (after === null) return { dirtied: null, canSave: null, prevented: false, reason: 'canSave-unreadable' };
    if (after === false) return { dirtied: false, canSave: false, prevented: false };
    const dirty = { dirtied: true, canSave: true, prevented: false, warning: 'the read left unsaved changes in the editor; the DS may re-save the stored package on close -- no prevention is in place' };
    // READ-REWRITES-STORED U6: the safety net (LIVE-measured, U5 P6h: asc_undoAllChanges right after the read script -> canSave false, stored bytes UNCHANGED). It runs ONLY when the editor was measured CLEAN before the read
    // (opts.before === false): undoing a session that was already dirty (an earlier unsaved write in a held session) would DISCARD that work, so then NO undo is attempted and the reason is named.
    if (!opts || !Object.prototype.hasOwnProperty.call(opts, 'before')) return dirty;
    if (opts.before !== false) return { ...dirty, method: 'none', warning: 'the read left unsaved changes in the editor and no undo was attempted: the editor was ' + (opts.before === true ? 'ALREADY dirty before the read (an undo would discard that earlier work)' : 'not measurable as clean before the read') + '; the DS may re-save the stored package on close' };
    if (typeof driver.undoAllChanges !== 'function') return { ...dirty, method: 'none' };
    let undone = null;
    try { undone = await driver.undoAllChanges(); } catch (_e) { undone = { ok: false, detail: 'undo-threw' }; }
    if (!undone || undone.ok !== true) return { ...dirty, method: 'undo-all-changes', warning: 'the read left unsaved changes and the undo could not be issued (' + String((undone && undone.detail) || 'unknown') + '); the DS may re-save the stored package on close' };
    let again = null;
    try { again = await measure(); } catch (_e) { again = null; }
    if (again === false) return { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes' };
    return { dirtied: true, canSave: again, prevented: false, method: 'undo-all-changes', warning: 'the undo was issued but the editor is ' + (again === true ? 'STILL dirty' : 'not measurable') + ' afterwards; the DS may re-save the stored package on close' };
  } catch (_e) { return { dirtied: null, canSave: null, prevented: false, reason: 'canSave-threw' }; }
}

module.exports = { closeDetail, readWarmSession, READ_GUARDS, stashReadGuard, readSessionFromGuard, readSessionStateOf };
