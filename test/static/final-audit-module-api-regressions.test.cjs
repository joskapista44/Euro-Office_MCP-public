'use strict';
// Final audit (PR #511): three module-API behaviours the R2 / R3a rewrites changed against main 6a575e5c, found by an
// independent function-by-function review and reproduced on both trees (docs/evidence/mcp-modularization/final-audit/).
// None is reachable through an MCP tool call (the tools always pass 'xlsx' / 'docx' and the real broker throws
// Error objects), but each breaks a documented contract of an exported function. Every expected value below is what
// main returns for the same call.
const test = require('node:test');
const assert = require('node:assert/strict');
const rc = require('../../src/server/read-contract.cjs');
const rt = require('../../src/server/read-tools.cjs');
const tools = require('../../src/server/tools.cjs');

test('validateReadRequest never throws: a format named after an Object.prototype key is refused as on main', () => {
  const cases = [
    [['toString', { fileId: '1', operation: 'read_range' }], { ok: false, stage: 'PRE_DISPATCH', code: 'REFUSED_UNKNOWN', reason: 'unknown read operation: read_range', dispatched: false }],
    [['constructor', { fileId: '1', operation: 'x' }], { ok: false, stage: 'PRE_DISPATCH', code: 'REFUSED_UNKNOWN', reason: 'unknown read operation: x', dispatched: false }],
    [['__proto__', { fileId: '1', operation: 'x' }], { ok: false, stage: 'PRE_DISPATCH', code: 'REFUSED_UNKNOWN', reason: 'unknown read operation: x', dispatched: false }],
    [['hasOwnProperty', {}], { ok: false, stage: 'PRE_DISPATCH', code: 'INVALID_ARGS', reason: 'fileId must be a numeric string', dispatched: false }],
  ];
  for (const [args, want] of cases) {
    for (const fn of [rc.validateReadRequest, rt.validateReadRequest]) assert.deepEqual(JSON.parse(JSON.stringify(fn(...args))), want, args[0]);
  }
});

test('read_tracked_changes: a stored-package read that throws a non-Error (null / undefined) still degrades to the live result, as on main', async () => {
  const prim = Object.freeze({ document: Object.freeze({}), blocks: [] });
  const f = { read: async () => ({ ok: true, payload: {} }), inventory: { normalizeInventory: () => prim }, complete: () => true, project: p => ({ keys: Object.keys(p.document) }) };
  const want = { ok: true, tool: 'docx_read', fileId: '1', operation: 'read_tracked_changes', complete: true, result: { keys: [] } };
  for (const thrown of [null, undefined, new Error('boom')]) {
    const out = await rt.readOnce(f, {}, { fileId: '1', operation: 'read_tracked_changes', args: {} }, 'docx', { readPackage: async () => { throw thrown; } });
    assert.deepEqual(JSON.parse(JSON.stringify(out)), want, String(thrown));
  }
});

test('writeReleaseGate with a format it does not gate compares nothing and passes, as on main (it does not throw)', () => {
  for (const format of ['pdf', null]) assert.deepEqual(tools.writeReleaseGate({ format }), { ok: true, violations: [] }, String(format));
  // the gated formats are unchanged: a widened runtime list is still refused
  assert.equal(tools.writeReleaseGate({ format: 'xlsx', xlsxAllowlist: ['write_range'] }).ok, false);
  assert.equal(tools.writeReleaseGate({ format: 'docx', docxAllowlist: ['x', 'x'] }).ok, false);
  assert.equal(tools.writeReleaseGate().ok, true);
});
