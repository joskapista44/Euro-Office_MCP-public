'use strict';

/**
 * READ-REWRITES-STORED U6 (internal tracker, offline): the product docx read UNDOES a dirtying read. LIVE-measured (U5 P6h): asc_undoAllChanges() right after the read script -> canSave false, stored bytes unchanged.
 * Guard rails: the undo runs ONLY when the editor was measured CLEAN before the read (else it would discard earlier unsaved work); `prevented` is true ONLY when the SECOND canSave is false; every failed branch is NAMED, never silent.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { readSessionStateOf, createReadTool } = require('../../src/server/read-tools.cjs');

function seqDriver(states, { undo } = {}) {
  const calls = []; let i = 0;
  const d = { calls, canSave: async () => { calls.push('canSave'); const v = states[Math.min(i, states.length - 1)]; i += 1; return { ok: true, canSave: v }; } };
  if (undo !== undefined) d.undoAllChanges = async () => { calls.push('undo'); if (undo === 'throw') throw new Error('boom'); return undo; };
  return d;
}

test('clean before + dirty after + undo ok + second canSave false -> prevented:true, method undo-all-changes, no warning', async () => {
  const d = seqDriver([true, false], { undo: { ok: true } });
  const r = await readSessionStateOf(d, { before: false });
  assert.deepEqual(r, { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes' });
  assert.deepEqual(d.calls, ['canSave', 'undo', 'canSave']);
});

test('prevented is true ONLY when the second canSave is false: still dirty / unreadable after the undo -> prevented:false + a named warning', async () => {
  const still = await readSessionStateOf(seqDriver([true, true], { undo: { ok: true } }), { before: false });
  assert.equal(still.prevented, false); assert.equal(still.canSave, true); assert.match(still.warning, /STILL dirty/);
  const unread = await readSessionStateOf({ canSave: (() => { let n = 0; return async () => (n++ === 0 ? { ok: true, canSave: true } : { ok: false, canSave: null }); })(), undoAllChanges: async () => ({ ok: true }) }, { before: false });
  assert.equal(unread.prevented, false); assert.equal(unread.canSave, null); assert.match(unread.warning, /not measurable/);
});

test('undo cannot be issued (ok:false / throws / no method) -> prevented:false, named, the read is never failed', async () => {
  const bad = await readSessionStateOf(seqDriver([true], { undo: { ok: false, detail: 'asc_undoAllChanges not available' } }), { before: false });
  assert.equal(bad.prevented, false); assert.match(bad.warning, /could not be issued \(asc_undoAllChanges not available\)/);
  const thr = await readSessionStateOf(seqDriver([true], { undo: 'throw' }), { before: false });
  assert.equal(thr.prevented, false); assert.match(thr.warning, /undo-threw/);
  const none = await readSessionStateOf(seqDriver([true]), { before: false });
  assert.equal(none.prevented, false); assert.equal(none.method, 'none');
});

test('ALREADY dirty (or unmeasurable) BEFORE the read -> NO undo is attempted (it would discard earlier work), the reason is named', async () => {
  for (const before of [true, null]) {
    const d = seqDriver([true], { undo: { ok: true } });
    const r = await readSessionStateOf(d, { before });
    assert.equal(r.prevented, false); assert.equal(r.method, 'none'); assert.ok(!d.calls.includes('undo'), 'no undo call for before=' + before);
    assert.match(r.warning, before === true ? /ALREADY dirty before the read/ : /not measurable as clean/);
  }
});

test('clean after the read -> no undo, dirtied:false (the happy path never touches the editor state)', async () => {
  const d = seqDriver([false], { undo: { ok: true } });
  assert.deepEqual(await readSessionStateOf(d, { before: false }), { dirtied: false, canSave: false, prevented: false });
  assert.ok(!d.calls.includes('undo'));
});

function handlerDriver(states, order, undo) {
  let i = 0;
  return {
    open: async () => ({ ok: true, id: 'x' }),
    readLive: async () => { order.push('readLive'); return { ok: true, payload: { html: '<p>x</p>', document: { shapes: [], charts: [] } } }; },
    canSave: async () => { order.push('canSave'); const v = states[Math.min(i, states.length - 1)]; i += 1; return { ok: true, canSave: v }; },
    undoAllChanges: async () => { order.push('undo'); return undo; },
    close: async () => { order.push('close'); return { ok: true }; },
  };
}
async function readWith(states, undo = { ok: true }) {
  const order = []; const tool = createReadTool('docx', { configSource: null, createDriver: () => handlerDriver(states, order, undo), loadPlaywright: () => ({ ok: true }) });
  return { r: await tool.handler({ fileId: '1', operation: 'read_shapes' }), order };
}

test('the real read handler: canSave BEFORE the read, undo + re-measure BEFORE the close, the read result itself unchanged', async () => {
  const fixed = await readWith([false, true, false]); const clean = await readWith([false, false]);
  assert.equal(fixed.r.ok, true); assert.deepEqual(fixed.r.readSession, { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes' });
  assert.deepEqual(fixed.order, ['canSave', 'readLive', 'canSave', 'undo', 'canSave', 'close']);
  assert.deepEqual(clean.order, ['canSave', 'readLive', 'canSave', 'close']);
  assert.deepEqual(fixed.r.shapes, clean.r.shapes);
});

test('the real read handler: a session already dirty BEFORE the read is never undone', async () => {
  const res = await readWith([true, true]);
  assert.equal(res.r.ok, true); assert.equal(res.r.readSession.prevented, false); assert.ok(!res.order.includes('undo'));
});

// ---- READ-REWRITES-STORED U7: the undo runs INSIDE the driver's readLive, directly after the property script ----
const { readSessionFromGuard } = require('../../src/server/read-tools.cjs');

test('U7 readSessionFromGuard: prevented ONLY when the guard measured clean BEFORE, dirty after the script, issued the undo AND the second canSave is false; every other branch is NAMED', () => {
  assert.deepEqual(readSessionFromGuard({ before: false, afterScript: true, undo: { ok: true }, afterUndo: false }), { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes', guard: 'readLive' });
  assert.equal(readSessionFromGuard({ before: false, afterScript: true, undo: { ok: true }, afterUndo: true }).prevented, false);
  assert.match(readSessionFromGuard({ before: false, afterScript: true, undo: { ok: true }, afterUndo: true }).warning, /STILL dirty/);
  assert.match(readSessionFromGuard({ before: false, afterScript: true, undo: { ok: false, detail: 'asc_undoAllChanges not available' } }).warning, /could not be issued \(asc_undoAllChanges not available\)/);
  assert.equal(readSessionFromGuard({ before: false, afterScript: false }).dirtied, false);
  assert.equal(readSessionFromGuard({ before: false, afterScript: null }).reason, 'canSave-unreadable');
  assert.equal(readSessionFromGuard({ before: true, afterScript: true }), null, 'dirty BEFORE: not the guard\'s verdict (and the guard never undoes it)');
  assert.equal(readSessionFromGuard({ before: null, afterScript: true }), null);
  assert.equal(readSessionFromGuard(null), null);
});

function guardedDriver(guard, order) {
  const d = handlerDriver([false, true, true], order, { ok: true });
  d.readLive = async () => { order.push('readLive'); return { ok: true, payload: { html: '<p>x</p>', document: { shapes: [], charts: [] }, ...(guard ? { readGuard: guard } : {}) } }; };
  return d;
}
test('U7 the real read handler: a guard that already UNDID the change right after the script is the verdict (prevented:true) -- no second undo after the run; a guard that saw nothing falls back to the after-the-run detection; the read result is unchanged', async () => {
  const run = async (guard, states) => { const order = []; const d = guardedDriver(guard, order); let i = 0; d.canSave = async () => { order.push('canSave'); const v = states[Math.min(i, states.length - 1)]; i += 1; return { ok: true, canSave: v }; };
    const tool = createReadTool('docx', { configSource: null, createDriver: () => d, loadPlaywright: () => ({ ok: true }) }); return { r: await tool.handler({ fileId: '1', operation: 'read_shapes' }), order }; };
  const done = await run({ before: false, afterScript: true, undo: { ok: true }, afterUndo: false }, [false, false]);
  assert.equal(done.r.ok, true); assert.deepEqual(done.r.readSession, { dirtied: true, canSave: false, prevented: true, method: 'undo-all-changes', guard: 'readLive' });
  assert.ok(!done.order.includes('undo'), 'no late undo when the guard already did it');
  const none = await run(null, [false, true, false]);
  assert.equal(none.r.readSession.prevented, true); assert.ok(none.order.includes('undo'), 'without a guard the after-the-run path is the fallback, unchanged');
  const clean = await run({ before: false, afterScript: false }, [false, false]);
  assert.equal(clean.r.readSession.dirtied, false);
});

test('U7 SOURCE ORDER (a guard on the real driver source -- the LIVE run is zero\'s): canSave BEFORE GetFileHTML, canSave right after the property script, the undo ONLY when before===false && after===true, and the guard rides the payload only when requested', () => {
  const src = require('node:fs').readFileSync(require('node:path').join(__dirname, '../../src/drivers/eurooffice/docx-driver.cjs'), 'utf8');
  const iBefore = src.indexOf('const guard = request.guardDirty === true'); const iHtml = src.indexOf('pluginMethod_GetFileHTML', iBefore);
  const iProps = src.indexOf('const propertyQueryMs = Date.now() - tProps0;'); const iAfter = src.indexOf('guard.afterScript = await readCanSave()');
  const iUndo = src.indexOf('guard.before === false && guard.afterScript === true');
  assert.ok(iBefore > 0 && iBefore < iHtml && iHtml < iProps && iProps < iAfter && iAfter < iUndo, 'order: before -> html -> property script -> afterScript -> conditional undo');
  assert.match(src, /\.\.\.\(guard \? \{ readGuard: guard \} : \{\}\)/);
  // R2: FORMATS.docx (the readLive request) moved verbatim from read-tools.cjs to docx-read.cjs
  const rt = require('node:fs').readFileSync(require('node:path').join(__dirname, '../../src/server/docx-read.cjs'), 'utf8');
  assert.match(rt, /d\.readLive\(null, \{ guardDirty: true,/);
});
