'use strict';

/**
 * Bridge /13, capability docx.table.row.cantSplit.write/v1 (GH #453 "B" C-item, internal trackerdb9,
 * maintainer's spec #ref, built on a maintainer's own LIVE probe #ref/ug8-probe-live.json) -- the REAL
 * built block (rev13-candidate/bridge-block.js, derived from the pinned rev12-candidate /12
 * block, with the lineChart.showMarker capability already applied first) run in a fake-engine vm.
 * Offline gate only: addressing (0-based table/row indices, re-resolved live), the MEASURED
 * write path (IN-PLACE on `Row.Pr`, never the ApiTableRow's own `RowPr` copy -- maintainer's own
 * "C0 (NE!)" rejected path), idempotence (no write when already at the requested value), every
 * named refusal, the fresh-re-resolution readback, and the build's determinism. Whether the REAL
 * engine behaves this way is the LIVE harness's own question (a disposable the production host window) -- nothing
 * here claims it. Product-side wiring is maintainer's own part, not covered here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V12 = path.join(DIR, 'rev12-candidate/bridge-block.js');
const V13 = path.join(DIR, 'rev13-candidate/bridge-block.js');
const CANT_SPLIT_ID = 'docx.table.row.cantSplit.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

/** A table whose GetRow() always returns a FRESH Row.Pr snapshot derived from a `canonical` value
 * -- only a successful Set_Pr(host) commits a NEW canonical value; a snapshot mutated IN-PLACE but
 * never committed is never seen by a later GetRow() call. This is what lets `readback-mismatch`
 * mean something real: the capability's own readback is a FRESH GetRow(), never the cached
 * reference it just wrote on -- a fixture that shared ONE Pr object across every call could never
 * tell a real commit apart from an uncommitted in-place mutation. The `RowPr` on the returned row
 * (the ApiTableRow's OWN copy -- maintainer's REJECTED "C0" path) is a SEPARATE object the capability
 * must never touch, tracked here so a test can assert exactly that. */
function makeTable(opts = {}) {
  let canonical = opts.initialCantSplit === undefined ? false : opts.initialCantSplit;
  const decoyPr = { CantSplit: opts.decoyInitial === undefined ? false : opts.decoyInitial };
  let setPrCalls = 0;
  return {
    GetRow: rowIndex => {
      if (opts.noRow) return null;
      const row = { RowPr: decoyPr };
      if (opts.noRowProp) return row;
      const freshPr = opts.noPr ? undefined : { CantSplit: canonical };
      row.Row = {
        Pr: freshPr,
        Set_Pr: opts.noSetPr ? undefined : host => {
          setPrCalls += 1;
          if (opts.throwOnSetPr) throw new Error('boom');
          if (!opts.setPrIsNoop) canonical = host.CantSplit;
        },
      };
      return row;
    },
    _canonical: () => canonical,
    _decoyPr: decoyPr,
    _setPrCalls: () => setPrCalls,
  };
}

function fakeEngine({ tables = [] } = {}) {
  const doc = { GetAllTables: () => tables };
  return { Api: { GetDocument: () => doc }, doc };
}

function bridgeOf() {
  const src = fs.readFileSync(V13, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callCantSplit = (apiObj, args) => { const r = bridgeOf()(apiObj).write(CANT_SPLIT_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, BOTH /13 capabilities advertised (showMarker + cantSplit), the rev12-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev13-candidate/build-rev13.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V13));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev13-candidate/build-rev13.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V13)), after1);
  const v12Sha = JSON.parse(out1).v12_block_sha;
  assert.equal(sha(fs.readFileSync(V12)), v12Sha, 'the rev12-candidate block is untouched');

  const src = fs.readFileSync(V13, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/13');
  const caps = m.capabilities.filter(c => c.id === CANT_SPLIT_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');
  assert.equal(m.capabilities.filter(c => c.id === 'docx.chart.lineChart.showMarker.write/v1').length, 1, 'the OTHER /13 capability is still there too');

  const v12Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V12, 'utf8') + '})').runInNewContext({})(v12Api);
  const old = v12Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 3, 'the /13 build adds exactly three new capabilities on top of /12 (this one + showMarker + clearStale)');
});

test('cantSplit: ON from false -- host.CantSplit written in-place, Set_Pr commits, fresh readback agrees; the decoy RowPr is NEVER touched', () => {
  const t = makeTable({ initialCantSplit: false, decoyInitial: false });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { table: 0, row: 0, requested: true, inSessionBefore: false, inSessionAfter: true, applied: 'Set_Pr', alreadySet: false });
  assert.equal(t._canonical(), true);
  assert.equal(t._decoyPr.CantSplit, false, 'the REJECTED RowPr path is never written');
});

test('cantSplit: OFF from true -- round-trips, commits, fresh readback agrees', () => {
  const t = makeTable({ initialCantSplit: true });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: false });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { table: 0, row: 0, requested: false, inSessionBefore: true, inSessionAfter: false, applied: 'Set_Pr', alreadySet: false });
  assert.equal(t._canonical(), false);
});

test('IDEMPOTENCE: the current value already equals the request -- no write, no Set_Pr call, alreadySet true', () => {
  for (const initial of [true, false]) {
    const t = makeTable({ initialCantSplit: initial });
    const eng = fakeEngine({ tables: [t] });
    const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: initial });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.value, { table: 0, row: 0, requested: initial, inSessionBefore: initial, inSessionAfter: initial, applied: null, alreadySet: true });
    assert.equal(t._setPrCalls(), 0, 'no write happened');
  }
});

test('IDEMPOTENCE: an undefined/null/missing current CantSplit normalizes to false, matching a false request', () => {
  const noPrValue = { GetRow: () => ({ RowPr: { CantSplit: false }, Row: { Pr: {}, Set_Pr: () => { throw new Error('must not be called'); } } }) };
  const eng = fakeEngine({ tables: [noPrValue] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: false });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.alreadySet, true); assert.equal(r.value.inSessionBefore, false);
});

test('DECOY: the ApiTableRow own RowPr copy (maintainer "C0 (NE!)") is never read for the readback and never written', () => {
  const t = makeTable({ initialCantSplit: false, decoyInitial: true });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.inSessionBefore, false, 'the decoy RowPr (seeded true) is never consulted -- Row.Pr (seeded false) is the only source read');
  assert.equal(t._decoyPr.CantSplit, true, 'the decoy is untouched, still its own seed value');
});

test('table-not-found: an empty table list or an out-of-range table index', () => {
  const eng1 = fakeEngine({ tables: [] });
  assert.equal(callCantSplit(eng1.Api, { table: 0, row: 0, cantSplit: true }).reason, 'table-not-found');
  const eng2 = fakeEngine({ tables: [makeTable()] });
  assert.equal(callCantSplit(eng2.Api, { table: 1, row: 0, cantSplit: true }).reason, 'table-not-found');
});

test('row-not-found: GetRow returns null, throws, or is not a function', () => {
  const eng1 = fakeEngine({ tables: [makeTable({ noRow: true })] });
  assert.equal(callCantSplit(eng1.Api, { table: 0, row: 0, cantSplit: true }).reason, 'row-not-found');
  const eng2 = fakeEngine({ tables: [{ GetRow: () => { throw new Error('boom'); } }] });
  assert.equal(callCantSplit(eng2.Api, { table: 0, row: 0, cantSplit: true }).reason, 'row-not-found');
  const eng3 = fakeEngine({ tables: [{}] });
  assert.equal(callCantSplit(eng3.Api, { table: 0, row: 0, cantSplit: true }).reason, 'row-not-found');
});

test('internal-missing: no Row property, no Row.Pr, or no Row.Set_Pr function', () => {
  const eng1 = fakeEngine({ tables: [makeTable({ noRowProp: true })] });
  assert.equal(callCantSplit(eng1.Api, { table: 0, row: 0, cantSplit: true }).reason, 'internal-missing');
  const eng2 = fakeEngine({ tables: [makeTable({ noPr: true })] });
  assert.equal(callCantSplit(eng2.Api, { table: 0, row: 0, cantSplit: true }).reason, 'internal-missing');
  const eng3 = fakeEngine({ tables: [makeTable({ noSetPr: true })] });
  assert.equal(callCantSplit(eng3.Api, { table: 0, row: 0, cantSplit: true }).reason, 'internal-missing');
});

test('write-threw: a throwing Set_Pr is named, never swallowed; canonical is unaffected', () => {
  const t = makeTable({ initialCantSplit: false, throwOnSetPr: true });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: true });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
  assert.equal(t._canonical(), false, 'the throw happened inside Set_Pr -- nothing committed');
});

test('readback-mismatch: Set_Pr is accepted (no throw) but never actually commits -- a FRESH re-resolution still sees the old value', () => {
  const t = makeTable({ initialCantSplit: false, setPrIsNoop: true });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: true });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(t._canonical(), false, 'the mismatch is real -- the fixture really did not commit');
  assert.equal(t._setPrCalls(), 1, 'Set_Pr WAS called -- the capability does not skip it, the commit itself is the no-op');
});

test('bad-args: missing/invalid table or row index, missing/non-boolean cantSplit -- never any engine call', () => {
  const t = makeTable({ initialCantSplit: false });
  const eng = fakeEngine({ tables: [t] });
  const cases = [
    {},
    { table: 0 },
    { table: 0, row: 0 },
    { table: -1, row: 0, cantSplit: true },
    { table: 0, row: -1, cantSplit: true },
    { table: 0.5, row: 0, cantSplit: true },
    { table: 0, row: 0.5, cantSplit: true },
    { table: 0, row: 0, cantSplit: 'true' },
    { table: 0, row: 0, cantSplit: 1 },
    { table: 0, row: 0, cantSplit: null },
  ];
  for (const args of cases) {
    const r = callCantSplit(eng.Api, args);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.equal(t._setPrCalls(), 0, 'no write happened across any bad-args attempt');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const t = makeTable({ initialCantSplit: false });
  const eng = fakeEngine({ tables: [t] });
  const r = callCantSplit(eng.Api, { table: 0, row: 0, cantSplit: true, extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(t._setPrCalls(), 0);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing GetAllTables', () => {
  const r1 = callCantSplit({ GetDocument: () => { throw new Error('boom'); } }, { table: 0, row: 0, cantSplit: true });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callCantSplit({ GetDocument: () => ({}) }, { table: 0, row: 0, cantSplit: true });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});
