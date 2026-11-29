'use strict';

/**
 * Bridge /11, capabilities (a)+(b) (parent GH #450): docx.table.row.exactHeight.write/v1 and
 * docx.table.grid.sync.write/v1 -- the REAL built block (rev11-candidate/bridge-block.js, derived
 * from the pinned rev10c-candidate /10 block by build-rev11.py) run in a fake-engine vm. Offline
 * gate only: addressing (0-based doc.GetAllTables() index), the row-height setter trying BOTH
 * candidate names (Set_Height/SetHeight, the LIVE report did not disambiguate which one actually
 * fires), the measured literal rule code 2 (never Asc.linerule_Exact), the grid-sync winning name
 * (SetTableGrid, never Set_TableGrid), every named refusal, the readback tolerance, and the build's
 * determinism and pin. Whether the REAL engine behaves this way is the LIVE harness's question (a
 * disposable the production host window) -- nothing here claims it.
 *
 * GH488 U1b (a maintainer's #ref kérése): (c) image docPr alt/title and (d) chart series marker joined
 * this SAME /11 revision -- their OWN offline coverage is a sibling file,
 * docx-gh488-u1b-image-chart-marker-bridge-11.test.cjs. The build-determinism test below (the
 * first `test(...)`) still covers the FULL /10->/11 capability-count delta (now four, not two),
 * so a future silent drop of any of the four is caught in exactly one place.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V10C = path.join(DIR, 'rev10c-candidate/bridge-block.js');
const V11 = path.join(DIR, 'rev11-candidate/bridge-block.js');
const ROW_ID = 'docx.table.row.exactHeight.write/v1';
const GRID_ID = 'docx.table.grid.sync.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
const TW_PER_MM = 1440 / 25.4;
// bit-for-bit the SAME formula as the production eoTableTwToMm -- a `tw / TW_PER_MM` division order
// differs by one ULP from `tw * 25.4 / 1440` and a strict equality assertion would see that.
const twToMm = tw => tw * 25.4 / 1440;

function makeRowRaw(opts = {}) {
  const state = { val: null, hRule: null };
  const raw = { Pr: { Height: null } };
  // GH #488 U1c (LIVE finding, the production host rev11-candidate round): apiRow.ToJSON().trHeight.val is reported
  // in the SAME millimetre unit the row's internal Set_Height/SetHeight setter takes, never twips
  // -- unlike apiTable.ToJSON().tblGrid, which is also mm-denominated (see makeTableRaw below, the
  // SAME convention). The fixture stores the raw mm value unconverted, matching the measured shape.
  // GH488 U7b (zero LIVE finding Re #ref): raw.Row.Pr.Height ({Value, HRule}) is the MEASURED
  // reliable readback (the tabledim harness's own ROUND0 probe, same LIVE session) -- the setter
  // updates it by default, matching a correct write; `opts.prHeightWrong` simulates it disagreeing.
  const setter = (mm, rule) => {
    state.val = mm; state.hRule = rule === 2 ? 'exact' : null;
    raw.Pr.Height = opts.prHeightWrong ? { Value: mm + 50, HRule: rule } : { Value: mm, HRule: rule };
  };
  if (opts.only !== 'SetHeight' && opts.missing !== 'Set_Height') raw.Set_Height = setter;
  if (opts.only !== 'Set_Height' && opts.missing !== 'SetHeight' && opts.only !== 'Set_Height') raw.SetHeight = setter;
  return { raw, state };
}

// GH488 U7 (zero LIVE finding Re #ref): row.ToJSON()'s root shape was never confirmed LIVE for
// the exact-height write path specifically -- the trusted reader (docx-driver.cjs dimRowHeightOf)
// already tries THREE roots. `shape` picks which one this fixture emits: 'root' (trHeight at the
// JSON root, the ORIGINAL assumption), 'trPr' (nested under trPr), 'pr' (nested under pr, which
// itself carries the tableRowPr type tag).
function makeApiRow(rowRaw, opts = {}) {
  const trHeight = () => ({ val: rowRaw.state.val, hRule: rowRaw.state.hRule });
  const shapeOf = () => {
    if (!rowRaw.state.hRule) return {};
    const shape = opts.shape || 'root';
    if (shape === 'root') return { trHeight: trHeight() };
    if (shape === 'trPr') return { trPr: { trHeight: trHeight() } };
    if (shape === 'pr') return { pr: { type: 'tableRowPr', trHeight: trHeight() } };
    // GH488 U7b (zero LIVE finding Re #ref): the DISPROVEN-live shape -- ToJSON parses cleanly
    // but carries trHeight on NONE of the three roots U7 tries.
    if (shape === 'none') return { type: 'tableRowPr', someUnrelatedField: 1 };
    throw new Error(`unknown shape: ${shape}`);
  };
  return {
    Row: opts.noRaw ? null : rowRaw.raw,
    ToJSON: () => JSON.stringify(shapeOf()),
  };
}

function makeTableRaw(initialGridTw, opts = {}) {
  const mmGrid = initialGridTw.map(tw => tw / TW_PER_MM);
  const state = { grid: mmGrid };
  const raw = {};
  Object.defineProperty(raw, 'TableGrid', { get: () => state.grid });
  if (!opts.missingSetter) {
    raw.SetTableGrid = widthsMm => { if (opts.throwOn === 'SetTableGrid') throw new Error('boom'); state.grid = widthsMm.slice(); };
  }
  if (opts.alsoOfferUnderscoreVariant) raw.Set_TableGrid = () => { throw new Error('this name must never be the one that persists'); };
  return { raw, state };
}

function makeApiTable(tableRaw, opts = {}) {
  return {
    Table: opts.noRaw ? null : tableRaw.raw,
    ToJSON: () => JSON.stringify({ tblGrid: tableRaw.state.grid.slice() }),
  };
}

function fakeEngine({ rows = [], tables = [] } = {}) {
  const doc = { GetAllTables: () => tables };
  return { Api: { GetDocument: () => doc }, doc, rows, tables };
}

function bridgeOf() {
  const src = fs.readFileSync(V11, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callRow = (apiObj, args) => { const r = bridgeOf()(apiObj).write(ROW_ID, args); return JSON.parse(JSON.stringify(r)); };
const callGrid = (apiObj, args) => { const r = bridgeOf()(apiObj).write(GRID_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, pinned /10 input, /11 patchVersion, TWO new capabilities advertised, the rev10c files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev11-candidate/build-rev11.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V11));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev11-candidate/build-rev11.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V11)), after1);
  const v10cSha = JSON.parse(out1).v10c_block_sha;
  assert.equal(sha(fs.readFileSync(V10C)), v10cSha, 'the rev10c block is untouched');

  const src = fs.readFileSync(V11, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/11');
  const rowCaps = m.capabilities.filter(c => c.id === ROW_ID);
  assert.equal(rowCaps.length, 1); assert.equal(rowCaps[0].kind, 'WRITE'); assert.equal(rowCaps[0].mutation, 'TARGETED');
  const gridCaps = m.capabilities.filter(c => c.id === GRID_ID);
  assert.equal(gridCaps.length, 1); assert.equal(gridCaps[0].kind, 'WRITE'); assert.equal(gridCaps[0].mutation, 'TARGETED');

  const v10cIds = new vm.Script('(function(Api){' + fs.readFileSync(V10C, 'utf8') + '})');
  const A = {}; v10cIds.runInNewContext({})(A);
  const old = A.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  // GH488 U1b (a maintainer's #ref kérése): (c) image docPr alt/title and (d) chart series marker joined
  // this SAME /11 revision, as this file's own header always said they would -- the /10->/11 delta
  // is FOUR now, not two. docx-gh488-u1b-image-chart-marker-bridge-11.test.cjs covers (c)/(d) own
  // behaviour; this assertion only re-counts the total so a FUTURE silent drop is still caught here.
  assert.equal(m.capabilities.length, old.length + 4, 'the /11 build adds exactly four new capabilities: (a)+(b) row/grid, (c)+(d) image/chart-marker');
});

// ---- (a) exactHeight -------------------------------------------------------------------------------

test('exactHeight: calls Set_Height(mm, 2) when present -- the MEASURED literal rule code, never a named enum', () => {
  const rowRaw = makeRowRaw();
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: i => (i === 0 ? row : null) }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rowRaw.state.hRule, 'exact');
  assert.equal(rowRaw.state.val, twToMm(600));
});

// GH488 U7 (zero LIVE finding Re #ref): the real /11's row.ToJSON() root for a JUST-WRITTEN
// exact height was NOT the 'root' shape the two tests above exercise -- the readback read tr as
// undefined and refused readback-mismatch on a write that had, in fact, landed (stored val 650,
// hRule exact). Trying all THREE roots the trusted reader already tries (docx-driver.cjs
// dimRowHeightOf) fixes this; GREEN on each, RED confirms the fix is load-bearing (not vacuous).
test('exactHeight: the readback finds trHeight under ALL THREE roots the trusted reader already tries -- nested under trPr, and under pr (tableRowPr-tagged), not just at the JSON root', () => {
  for (const shape of ['root', 'trPr', 'pr']) {
    const rowRaw = makeRowRaw();
    const row = makeApiRow(rowRaw, { shape });
    const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
    const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 650 });
    assert.equal(r.ok, true, `shape=${shape}: ${JSON.stringify(r)}`);
  }
});
test('RED: a fourth, unrecognised ToJSON root -- WITH Pr.Height also wrong (U7b made it primary) -- still refuses readback-mismatch, named, with the observed shape -- never a guessed accept', () => {
  const rowRaw = makeRowRaw({ prHeightWrong: true });
  const row = { Row: rowRaw.raw, ToJSON: () => JSON.stringify({ someOtherRoot: { trHeight: { val: twToMm(650), hRule: 'exact' } } }) };
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 650 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.hRule, null); assert.equal(r.observed.val, null); assert.equal(r.observed.storedTw, null);
});

// ---- U7b: raw.Pr.Height primary, ToJSON secondary (zero LIVE finding Re #ref) ------------------

test('exactHeight: raw.Pr.Height is the PRIMARY readback source -- a correct write PASSES even when ToJSON carries trHeight on NONE of the three roots (the shape DISPROVEN live)', () => {
  const rowRaw = makeRowRaw();
  const row = makeApiRow(rowRaw, { shape: 'none' });
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 650 });
  assert.equal(r.ok, true, JSON.stringify(r));
});
test('exactHeight: when BOTH raw.Pr.Height and the ToJSON fallback disagree, readback-mismatch carries full diagnostics (type tag, value prefix, parsed keys, prHeight) -- no secret, only shapes', () => {
  const rowRaw = makeRowRaw({ prHeightWrong: true });
  const row = makeApiRow(rowRaw, { shape: 'none' });
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 650 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.prHeight.HRule, 2);
  assert.equal(r.observed.prStoredTw, Math.round((twToMm(650) + 50) * TW_PER_MM));
  assert.equal(r.observed.toJsonType, 'string');
  assert.match(r.observed.toJsonPrefix, /someUnrelatedField/);
  assert.deepEqual(r.observed.jsonKeys, ['type', 'someUnrelatedField']);
  assert.equal(r.observed.hRule, null); assert.equal(r.observed.val, null); assert.equal(r.observed.storedTw, null);
});

test('exactHeight: falls back to SetHeight when Set_Height is absent (the probe did not disambiguate which name wins LIVE)', () => {
  const rowRaw = makeRowRaw({ missing: 'Set_Height' });
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 900 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rowRaw.state.hRule, 'exact');
  assert.equal(rowRaw.state.val, twToMm(900));
});

test('exactHeight readback tolerance: within 1 twip of mm-rounding passes, more than 1 twip off is readback-mismatch', () => {
  const rowRaw = makeRowRaw();
  rowRaw.raw.Set_Height = mm => { rowRaw.state.val = mm + 1 / TW_PER_MM; rowRaw.state.hRule = 'exact'; };
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const rOk = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(rOk.ok, true, JSON.stringify(rOk));
  rowRaw.raw.Set_Height = mm => { rowRaw.state.val = mm + 5 / TW_PER_MM; rowRaw.state.hRule = 'exact'; };
  const rBad = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(rBad.ok, false); assert.equal(rBad.reason, 'readback-mismatch');
  // GH488 U6 (zero kiosztas, item 2 diagnostics): the observed shape, so a LIVE window can tell a
  // rounding mismatch (this case) apart from an hRule/shape mismatch without a second ablak.
  assert.equal(rBad.observed.hRule, 'exact'); assert.equal(rBad.observed.val, rowRaw.state.val); assert.equal(rBad.observed.storedTw, Math.round(rowRaw.state.val * TW_PER_MM));
});

test('NEGATIVE CONTROL: a stored hRule other than "exact" after the call is readback-mismatch, never silently accepted', () => {
  const rowRaw = makeRowRaw();
  rowRaw.raw.Set_Height = (mm) => { rowRaw.state.val = mm; rowRaw.state.hRule = null; }; // simulates Asc.linerule_Exact's measured no-op-on-hRule behaviour
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  // hRule mismatch (not 'exact'): observed names the (A) branch -- storedTw not yet computed, null.
  assert.equal(r.observed.hRule, null); assert.equal(r.observed.storedTw, null);
});

test('exactHeight: table-not-found / row-not-found, named, before any write attempt', () => {
  const eng1 = fakeEngine({ tables: [] });
  const r1 = callRow(eng1.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'table-not-found');
  const eng2 = fakeEngine({ tables: [{ GetRow: () => null }] });
  const r2 = callRow(eng2.Api, { table: 0, row: 9, heightTwips: 600 });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'row-not-found');
});

test('exactHeight: internal-missing when the row object has no Row property, or neither candidate setter exists', () => {
  const rowRaw = makeRowRaw();
  const row = makeApiRow(rowRaw, { noRaw: true });
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');

  const rowRaw2 = makeRowRaw({ missing: 'Set_Height' });
  delete rowRaw2.raw.SetHeight;
  const row2 = makeApiRow(rowRaw2);
  const eng2 = fakeEngine({ tables: [{ GetRow: () => row2 }] });
  const r2 = callRow(eng2.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'internal-missing');
});

test('exactHeight: a throwing setter is write-threw, named', () => {
  const rowRaw = makeRowRaw();
  rowRaw.raw.Set_Height = () => { throw new Error('boom'); };
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: 600 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('exactHeight: bad-args on a non-positive or non-integer heightTwips, before any engine call', () => {
  const rowRaw = makeRowRaw();
  const row = makeApiRow(rowRaw);
  const eng = fakeEngine({ tables: [{ GetRow: () => row }] });
  for (const bad of [0, -5, 600.5, 'exact', null]) {
    const r = callRow(eng.Api, { table: 0, row: 0, heightTwips: bad });
    assert.equal(r.ok, false); assert.equal(r.reason, 'bad-args', JSON.stringify(bad));
  }
  assert.equal(rowRaw.state.val, null, 'no write happened across any bad-args attempt');
});

// ---- (b) grid sync ----------------------------------------------------------------------------------

test('gridSync: calls SetTableGrid(widthsMm) -- the MEASURED winning name, never Set_TableGrid', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000], { alsoOfferUnderscoreVariant: true });
  const apiTable = makeApiTable(tableRaw);
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(r.ok, true, JSON.stringify(r));
  const storedTw = tableRaw.state.grid.map(mm => Math.round(mm * TW_PER_MM));
  assert.deepEqual(storedTw, [2500, 3500, 4500]);
});

test('gridSync: column-count-mismatch when columnWidthsTwips.length != the table\'s CURRENT grid length, read fresh -- never trusting a caller count', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500] });
  assert.equal(r.ok, false); assert.equal(r.reason, 'column-count-mismatch');
  assert.deepEqual(tableRaw.state.grid.map(mm => Math.round(mm * TW_PER_MM)), [2000, 3000, 4000], 'the grid is untouched on refusal');
});

test('gridSync: readback tolerance +-1 twip (the SAME mm<->twips rounding every prior /10 table measurement uses), more than that is readback-mismatch', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  tableRaw.raw.SetTableGrid = widthsMm => { tableRaw.state.grid = widthsMm.map((mm, i) => mm + (i === 0 ? 0.001 : 0)); };
  const eng = fakeEngine({ tables: [apiTable] });
  const rOk = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(rOk.ok, true, JSON.stringify(rOk));

  const tableRaw2 = makeTableRaw([2000, 3000, 4000]);
  const apiTable2 = makeApiTable(tableRaw2);
  tableRaw2.raw.SetTableGrid = () => { tableRaw2.state.grid = [1 / TW_PER_MM, 1 / TW_PER_MM, 1 / TW_PER_MM]; }; // drastically wrong
  const eng2 = fakeEngine({ tables: [apiTable2] });
  const rBad = callGrid(eng2.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(rBad.ok, false); assert.equal(rBad.reason, 'readback-mismatch');
  // GH488 U6 (zero kiosztas, item 2 diagnostics): the SAME observed shape as the row writer.
  assert.deepEqual(rBad.observed.tblGrid, tableRaw2.state.grid);
  assert.deepEqual(rBad.observed.storedTw, tableRaw2.state.grid.map(mm => Math.round(mm * TW_PER_MM)));
  assert.equal(rBad.observed.mismatchIndex, 0);
});

test('gridSync: table-not-found / internal-missing, named, before any write attempt', () => {
  const eng1 = fakeEngine({ tables: [] });
  const r1 = callGrid(eng1.Api, { table: 0, columnWidthsTwips: [2000] });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'table-not-found');

  const tableRaw = makeTableRaw([2000]);
  const apiTable = makeApiTable(tableRaw, { noRaw: true });
  const eng2 = fakeEngine({ tables: [apiTable] });
  const r2 = callGrid(eng2.Api, { table: 0, columnWidthsTwips: [2000] });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'internal-missing');

  const tableRaw3 = makeTableRaw([2000], { missingSetter: true });
  const apiTable3 = makeApiTable(tableRaw3);
  const eng3 = fakeEngine({ tables: [apiTable3] });
  const r3 = callGrid(eng3.Api, { table: 0, columnWidthsTwips: [2000] });
  assert.equal(r3.ok, false); assert.equal(r3.reason, 'internal-missing');
});

test('gridSync: a throwing setter is write-threw, named', () => {
  const tableRaw = makeTableRaw([2000, 3000]);
  tableRaw.raw.SetTableGrid = () => { throw new Error('boom'); };
  const apiTable = makeApiTable(tableRaw);
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500] });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('gridSync: bad-args on a non-array, empty array, or a non-positive/non-integer entry, before any engine call', () => {
  const tableRaw = makeTableRaw([2000, 3000]);
  const apiTable = makeApiTable(tableRaw);
  const eng = fakeEngine({ tables: [apiTable] });
  for (const bad of [null, [], [2000, 0], [2000, -1], [2000, 1.5], [2000, 'x'], 'not-an-array']) {
    const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: bad });
    assert.equal(r.ok, false); assert.equal(r.reason, 'bad-args', JSON.stringify(bad));
  }
  assert.deepEqual(tableRaw.state.grid.map(mm => Math.round(mm * TW_PER_MM)), [2000, 3000], 'no write happened across any bad-args attempt');
});

// GH488 U12 (zero LIVE finding Re #ref/#ref): the OLD readback re-read via the PUBLIC
// apiTable.ToJSON().tblGrid -- on the real word /11 its entries are OBJECTS, so Number({}) is NaN
// and Math.abs(NaN - x) > 1 is ALWAYS false (a NaN comparison), which made the check never fire:
// ok:true, with nothing actually verified. Fixed by reading the SAME internal raw.TableGrid the
// write itself used, never ToJSON, for this one capability's own readback.
test('gridSync readback RED: a ToJSON().tblGrid of OBJECT entries must never make a wrong write look verified -- the readback reads the internal TableGrid, not the public projection', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  // the live /11 symptom: the public projection is decoupled from the real internal state
  apiTable.ToJSON = () => JSON.stringify({ tblGrid: [{}, {}, {}] });
  // and the internal write lands WRONG -- a readback that still trusted ToJSON would stay blind
  // to this (Number({}) is NaN on every entry, so the old comparison never even ran).
  tableRaw.raw.SetTableGrid = () => { tableRaw.state.grid = [1 / TW_PER_MM, 1 / TW_PER_MM, 1 / TW_PER_MM]; };
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(r.ok, false, 'a wrong write must be caught, even though the public tblGrid is object-shaped'); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.mismatchIndex, 0);
});
test('gridSync readback: a CORRECT write still passes when the public tblGrid is object-shaped -- the internal TableGrid alone decides, the public projection is never consulted for this capability', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  apiTable.ToJSON = () => JSON.stringify({ tblGrid: [{}, {}, {}] });
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(r.ok, true, JSON.stringify(r));
});
test('gridSync readback fail-closed: a non-finite internal TableGrid entry (NaN/Infinity) after the write is readback-mismatch, never a silent pass -- the SAME NaN-comparison trap as #ref/#ref, now excluded explicitly rather than relying on Math.abs(NaN-x)>1 being false', () => {
  const tableRaw = makeTableRaw([2000, 3000]);
  const apiTable = makeApiTable(tableRaw);
  tableRaw.raw.SetTableGrid = () => { tableRaw.state.grid = [NaN, 3000 / TW_PER_MM]; };
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500] });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.mismatchIndex, 0);
  assert.equal(r.observed.storedTw[0], null, 'a non-finite entry is reported as null, never as the string "NaN" or a guessed twips value');
});

// GH488 U12a (zero LIVE finding Re #ref): publicGridFirst -- the SAME diagnosis the MCP-side
// dimGridOf() now carries for the live /11's object-shaped public tblGrid -- travels on EVERY
// path this capability can return, success or readback-mismatch, PUBLIC ToJSON() only.
test('publicGridFirst: an object-shaped public tblGrid is named (type + bounded JSON.stringify) on a SUCCESSFUL write -- the internal TableGrid alone still decides ok/not-ok', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  apiTable.ToJSON = () => JSON.stringify({ tblGrid: [{ w: 2500 }, { w: 3500 }, { w: 4500 }] });
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.publicGridFirst, 'object:{"w":2500}');
});
test('publicGridFirst: carried on readback-mismatch too, including the column-count-shape branch', () => {
  const tableRaw = makeTableRaw([2000, 3000, 4000]);
  const apiTable = makeApiTable(tableRaw);
  apiTable.ToJSON = () => JSON.stringify({ tblGrid: [{ w: 2500 }, { w: 3500 }, { w: 4500 }] });
  tableRaw.raw.SetTableGrid = () => { tableRaw.state.grid = [1 / TW_PER_MM, 1 / TW_PER_MM, 1 / TW_PER_MM]; };
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500, 4500] });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.publicGridFirst, 'object:{"w":2500}');
});
test('publicGridFirst: a plain-number public tblGrid (the OLD, pre-/11 shape) is still named, not just the object case; an unreadable ToJSON is null, never a throw', () => {
  const tableRaw = makeTableRaw([2000, 3000]);
  const apiTable = makeApiTable(tableRaw);
  const eng = fakeEngine({ tables: [apiTable] });
  const r = callGrid(eng.Api, { table: 0, columnWidthsTwips: [2500, 3500] });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.publicGridFirst.startsWith('number:'), true, r.value.publicGridFirst);

  const apiTable2 = makeApiTable(tableRaw);
  apiTable2.ToJSON = () => { throw new Error('boom'); };
  const eng2 = fakeEngine({ tables: [apiTable2] });
  const r2 = callGrid(eng2.Api, { table: 0, columnWidthsTwips: [2500, 3500] });
  assert.equal(r2.ok, true, JSON.stringify(r2));
  assert.equal(r2.value.publicGridFirst, null, 'a throwing public ToJSON() never fails the write or the readback -- this field is diagnosis only');
});

test('unsupported-property on either capability when an extra field is sent (the schema-level guard every prior /10 write handler already carries)', () => {
  const rowRaw = makeRowRaw();
  const row = makeApiRow(rowRaw);
  const eng1 = fakeEngine({ tables: [{ GetRow: () => row }] });
  const r1 = callRow(eng1.Api, { table: 0, row: 0, heightTwips: 600, extra: 1 });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'unsupported-property');

  const tableRaw = makeTableRaw([2000]);
  const apiTable = makeApiTable(tableRaw);
  const eng2 = fakeEngine({ tables: [apiTable] });
  const r2 = callGrid(eng2.Api, { table: 0, columnWidthsTwips: [2000], extra: 1 });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'unsupported-property');
});
