'use strict';

/**
 * GH #450 U4 (LIVE finding on prod /11): a set_table_dimensions step combining an
 * exact rowHeights entry WITH columnWidths used to concatenate TWO self-contained preludes
 * (gh450TableExactHeightWritePrelude() + gh450TableGridSyncWritePrelude()), each embedding its OWN
 * copy of BRIDGE_CLIENT_SRC + BRIDGE_WRITE_CLIENT_SRC -- the combined script carried
 * `const __eoBridgeWriteGate = ...` (and `__eoBridgeRead`, `__eoBridgeWrite`) TWICE. `new
 * Function(src)` (docx-driver.cjs's own runInEditor) throws a SyntaxError on that duplicate
 * `const` BEFORE any editor callback runs; the try/catch around it turns that into a clean
 * `{ ok:false, outcome:'call-threw' }`, which lands in classifyDispatchAttempt's
 * DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH / DISPATCHED_OUTCOME_UNKNOWN branch -- exactly the
 * receipt #ref reported (cleanupOutcome FAILED, mutationCertainty UNCERTAIN), not a clean,
 * no-mutation refusal.
 *
 * This file proves, offline (no DS):
 *   RED   the OLD shape (two self-contained preludes, each with its own base block) throws a
 *         SyntaxError naming the duplicate identifier -- reproducing #ref's own mechanism.
 *   GREEN the NEW "client-only" shape (gh450TableExactHeightWriteClientOnly() +
 *         gh450TableGridSyncWriteClientOnly(), with BRIDGE_WRITE_CLIENT_SRC supplied ONCE by the
 *         caller -- exactly what docx-driver.cjs's dispatch() now does) compiles cleanly AND both
 *         capabilities WRITE CORRECTLY when called together in the one combined script.
 *   REGRESSION  a single flag alone (the common, non-combined case: exact height alone, grid-sync
 *         alone, chart-marker alone) still compiles and writes correctly with the new shape.
 *   The dispatch() source itself supplies BRIDGE_WRITE_CLIENT_SRC exactly once, never per-flag.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { BRIDGE_CLIENT_SRC, BRIDGE_WRITE_CLIENT_SRC, BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC, BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC } = require('../../src/drivers/eurooffice/ds-bridge.cjs');

const DRIVER_SRC = fs.readFileSync(path.join(__dirname, '../../src/drivers/eurooffice/docx-driver.cjs'), 'utf8');

/** The OLD (pre-#ref-fix) shape of gh450TableExactHeightWritePrelude(): a self-contained prelude
 * carrying its OWN copy of BRIDGE_CLIENT_SRC + BRIDGE_WRITE_CLIENT_SRC, reconstructed here ONLY to
 * prove the RED case -- the real function no longer looks like this. */
function oldSelfContainedExactHeightPrelude() {
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC}
  const __eoGh450TableExactHeightWrite = (fields) => { const g = __eoBridgeWriteGate('docx.table.row.exactHeight.write/v1', 1, []); return g; };
`;
}
function oldSelfContainedGridSyncPrelude() {
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC}
  const __eoGh450TableGridSyncWrite = (fields) => { const g = __eoBridgeWriteGate('docx.table.grid.sync.write/v1', 1, []); return g; };
`;
}

/** A fake `Api.GetEuroOfficeBridge()` advertising BOTH word /11 write capabilities, recording every
 * write() call it receives (args, in order) and returning a correctly-shaped `{ ok:true, value }`. */
function fakeBridge(writes = []) {
  const manifest = {
    bridgeVersion: '1.0.0', documentServerVersion: '9.3.5', patchVersion: 'euro-office-bridge-word-v1/9.3.5.0/11',
    capabilities: [
      { id: 'docx.table.row.exactHeight.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' },
      { id: 'docx.table.grid.sync.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' },
    ],
  };
  return {
    manifest: () => manifest,
    write: (id, args) => {
      writes.push({ id, args });
      if (id === 'docx.table.row.exactHeight.write/v1') return { ok: true, value: { applied: ['table-row-exact-height-set'], heightTwips: args.heightTwips } };
      if (id === 'docx.table.grid.sync.write/v1') return { ok: true, value: { applied: ['table-grid-synced'], columnWidthsTwips: args.columnWidthsTwips } };
      return { ok: false, reason: 'unexpected-capability' };
    },
  };
}

test('RED (#ref mechanism): the OLD self-contained preludes, concatenated, throw a SyntaxError naming the duplicate identifier -- never a clean construction', () => {
  const combined = oldSelfContainedExactHeightPrelude() + oldSelfContainedGridSyncPrelude();
  assert.throws(() => new Function('Api', `${combined} return 1;`), err => {
    assert.ok(err instanceof SyntaxError, `expected a SyntaxError, got ${err && err.constructor && err.constructor.name}`);
    assert.match(String(err.message), /Identifier '__eo\w+' has already been declared/);
    return true;
  });
});

test('RED CONTROL: a SINGLE old self-contained prelude (no combination) compiles fine -- the defect is specifically in COMBINING two, not in the old shape by itself', () => {
  assert.doesNotThrow(() => new Function('Api', `${oldSelfContainedExactHeightPrelude()} return typeof __eoGh450TableExactHeightWrite;`));
});

test('GREEN: the NEW client-only shape, combined (BRIDGE_WRITE_CLIENT_SRC supplied once), compiles cleanly and BOTH capabilities write correctly when called together', () => {
  const writes = [];
  const bridge = fakeBridge(writes);
  const src = BRIDGE_WRITE_CLIENT_SRC + driver.gh450TableExactHeightWriteClientOnly() + driver.gh450TableGridSyncWriteClientOnly()
    + ' return { row: __eoGh450TableExactHeightWrite({ table: 0, row: 0, heightTwips: 650 }), grid: __eoGh450TableGridSyncWrite({ table: 0, columnWidthsTwips: [1200, 1500, 1800] }) };';
  let r;
  assert.doesNotThrow(() => { r = new Function('Api', src)({ GetEuroOfficeBridge: () => bridge }); });
  assert.equal(r.row.ok, true, JSON.stringify(r.row));
  assert.equal(r.grid.ok, true, JSON.stringify(r.grid));
  assert.deepEqual(writes.map(w => w.id), ['docx.table.row.exactHeight.write/v1', 'docx.table.grid.sync.write/v1'], 'both capabilities actually reached the bridge, in the order the combined command calls them');
  assert.equal(writes[0].args.heightTwips, 650);
  assert.deepEqual(writes[1].args.columnWidthsTwips, [1200, 1500, 1800]);
});

test('GREEN: a single flag alone (exact height only) still compiles and writes correctly with the new client-only shape -- no regression for the common, non-combined case', () => {
  const writes = [];
  const bridge = fakeBridge(writes);
  const src = `${BRIDGE_WRITE_CLIENT_SRC}${driver.gh450TableExactHeightWriteClientOnly()} return __eoGh450TableExactHeightWrite({ table: 0, row: 0, heightTwips: 650 });`;
  const r = new Function('Api', src)({ GetEuroOfficeBridge: () => bridge });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(writes.map(w => w.id), ['docx.table.row.exactHeight.write/v1']);
});

test('GREEN: a single flag alone (grid-sync only) still compiles and writes correctly with the new client-only shape', () => {
  const writes = [];
  const bridge = fakeBridge(writes);
  const src = `${BRIDGE_WRITE_CLIENT_SRC}${driver.gh450TableGridSyncWriteClientOnly()} return __eoGh450TableGridSyncWrite({ table: 0, columnWidthsTwips: [1200, 1500, 1800] });`;
  const r = new Function('Api', src)({ GetEuroOfficeBridge: () => bridge });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(writes.map(w => w.id), ['docx.table.grid.sync.write/v1']);
});

test('GREEN: the chart-marker client-only block (never combined with the two table ones today) still compiles alone with the new shape', () => {
  const src = `${BRIDGE_WRITE_CLIENT_SRC}${driver.gh453ChartSeriesMarkerWriteClientOnly()} return typeof __eoGh453ChartSeriesMarkerWrite;`;
  assert.equal(new Function('Api', src)({}), 'function');
});

test('neither BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC nor BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC calls __eoBridgeRead -- BRIDGE_CLIENT_SRC was dead weight in the old preludes, confirmed by reading the actual client source, not assumed', () => {
  assert.doesNotMatch(BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC, /__eoBridgeRead\s*\(/);
  assert.doesNotMatch(BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC, /__eoBridgeRead\s*\(/);
});

test('dispatch() supplies BRIDGE_WRITE_CLIENT_SRC exactly once in its own source, guarded by a single combined flag check -- never once per flag (the source itself, read fresh, not a memory of what it used to say)', () => {
  const dispatchFn = DRIVER_SRC.slice(DRIVER_SRC.indexOf('async dispatch(_handle, command) {'), DRIVER_SRC.indexOf('\n    },\n', DRIVER_SRC.indexOf('async dispatch(_handle, command) {')));
  const codeLines = dispatchFn.split('\n').filter(l => !l.trim().startsWith('//'));
  const occurrences = codeLines.join('\n').match(/BRIDGE_WRITE_CLIENT_SRC/g) || [];
  assert.equal(occurrences.length, 1, `expected BRIDGE_WRITE_CLIENT_SRC to appear exactly once in dispatch()'s own CODE (comments excluded), found ${occurrences.length}`);
  assert.match(dispatchFn, /needsBridgeWriteClient/, 'the combined-flag guard must be present');
  assert.ok(dispatchFn.includes('gh450TableExactHeightWriteClientOnly()') && dispatchFn.includes('gh450TableGridSyncWriteClientOnly()') && dispatchFn.includes('gh453ChartSeriesMarkerWriteClientOnly()'), 'all three client-only functions must be wired in');
});

test('the renamed functions are exported (the SAME pattern b21BridgeReadPrelude already uses for its own standalone test)', () => {
  assert.equal(typeof driver.gh450TableExactHeightWriteClientOnly, 'function');
  assert.equal(typeof driver.gh450TableGridSyncWriteClientOnly, 'function');
  assert.equal(typeof driver.gh453ChartSeriesMarkerWriteClientOnly, 'function');
});
