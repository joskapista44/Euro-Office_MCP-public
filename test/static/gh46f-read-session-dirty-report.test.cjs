'use strict';

/**
 * READ-REWRITES-STORED U4 (offline): the product docx read REPORTS whether the read script left the editor DIRTY (`readSession`), DETECTION ONLY -- never a claimed prevention. The reported flag is the driver's
 * canSave() right AFTER the read and BEFORE the close / hold; a driver without canSave (a test double) leaves the field ABSENT; an unreadable canSave is a NAMED null, never a guessed false.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { readSessionStateOf, createReadTool } = require('../../src/server/read-tools.cjs');

test('readSessionStateOf: dirty -> dirtied:true with a named warning and prevented:false; clean -> dirtied:false; no canSave -> null (absent); unreadable / throwing -> a NAMED null, never false', async () => {
  const d = await readSessionStateOf({ canSave: async () => ({ ok: true, canSave: true }) });
  assert.equal(d.dirtied, true); assert.equal(d.prevented, false); assert.match(d.warning, /re-save the stored package on close/);
  assert.deepEqual(await readSessionStateOf({ canSave: async () => ({ ok: true, canSave: false }) }), { dirtied: false, canSave: false, prevented: false });
  assert.equal(await readSessionStateOf({}), null); assert.equal(await readSessionStateOf(null), null);
  assert.equal((await readSessionStateOf({ canSave: async () => ({ ok: false, canSave: null }) })).reason, 'canSave-unreadable');
  assert.equal((await readSessionStateOf({ canSave: async () => ({ ok: true, canSave: 'yes' }) })).dirtied, null);
  const t = await readSessionStateOf({ canSave: async () => { throw new Error('x'); } }); assert.equal(t.dirtied, null); assert.equal(t.reason, 'canSave-threw');
});

function fakeDriver({ canSave, order }) {
  return {
    open: async () => ({ ok: true, id: 'x' }),
    readLive: async () => { order.push('readLive'); return { ok: true, payload: { html: '<p>x</p>', document: { shapes: [], charts: [] } } }; },
    canSave: async () => { order.push('canSave'); return canSave === 'throw' ? (() => { throw new Error('boom'); })() : { ok: true, canSave }; },
    close: async () => { order.push('close'); return { ok: true }; },
  };
}
async function readWith(driverOpts, operation = 'read_shapes') {
  const order = []; const tool = createReadTool('docx', { configSource: null, createDriver: () => fakeDriver({ ...driverOpts, order }), loadPlaywright: () => ({ ok: true }) });
  const r = await tool.handler({ fileId: '1', operation }); return { r, order };
}

test('the real read handler: readSession is measured AFTER the read and BEFORE the close; dirty is reported, clean is reported, the read result itself is unchanged', async () => {
  const dirty = await readWith({ canSave: true }); const clean = await readWith({ canSave: false });
  assert.equal(dirty.r.ok, true, JSON.stringify(dirty.r)); assert.equal(dirty.r.readSession.dirtied, true); assert.equal(dirty.r.readSession.prevented, false); // a driver without undoAllChanges: detection only
  assert.equal(clean.r.readSession.dirtied, false);
  assert.deepEqual(dirty.order, ['canSave', 'readLive', 'canSave', 'close'], 'canSave is measured BEFORE the read (U6) and again between the read and the close');
  assert.deepEqual(dirty.r.shapes, clean.r.shapes);
});

test('a driver that THROWS from canSave never fails the read: a named null is reported', async () => {
  const res = await readWith({ canSave: 'throw' }); assert.equal(res.r.ok, true); assert.equal(res.r.readSession.dirtied, null); assert.equal(res.r.readSession.reason, 'canSave-threw');
});
