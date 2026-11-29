'use strict';

/**
 * Bridge /13, capability docx.section.columns.clearStale.write/v1 (GH #453 "B" stale-cols item,
 * internal trackerdb9, #ref/#ref/#ref/#ref) -- the REAL built block (rev13-candidate/
 * bridge-block.js, built on top of showMarker + cantSplit) run in a fake-engine vm. Offline gate
 * only: addressing (a 0-based doc.GetSections() index, re-resolved live), the MEASURED write path
 * (the section raw object's own `Set_Columns_Cols([])`, LIVE-confirmed as the ONE candidate of
 * three that actually persists -- #ref/ustale4c-probe-live.json: K1 CLEARED_CLEAN, K2
 * UNCHANGED, K3 never attempted), the equal-width hard gate, idempotence, every named refusal,
 * and the build's determinism and triple-capability coexistence.
 *
 * v2 (GH #453 B, internal tracker, LIVE finding): the gate used to call the public
 * `apiSection.IsEqualColumnWidth()` wrapper getter, which LIVE-measured LAGS the engine's own
 * internal state in-session right after `SetEqualColumns` (it was even `NOT_A_FUNCTION` on the
 * same wrapper object the stale-col LIVE probe used). The gate now reads `raw.Columns.EqualWidth` directly instead, the SAME raw object
 * `Set_Columns_Cols` already reaches -- LIVE-confirmed as an own property, never a guessed name.
 * The fixture mocks `columns.EqualWidth` the same way every other gate-condition mock in this
 * corpus is built; `IsEqualColumnWidth()` is kept on the fixture ONLY to prove it is no longer
 * read (see the dedicated test below).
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
const CLEAR_STALE_ID = 'docx.section.columns.clearStale.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

/** A section whose raw object (reached via the `Section` property-fallback -- the SAME fallback
 * LIVE-confirmed to resolve it, #ref's own INTROSPECT.source) carries `Columns.Cols` (the
 * measured array), `Columns.EqualWidth` (the LIVE-measured own property the v2 gate now reads),
 * and `Set_Columns_Cols` (the measured write method). `equalWidth` sets
 * `columns.EqualWidth` directly -- never a method call. `IsEqualColumnWidth()` is ALSO kept on
 * the fixture's `sec` (controllable via `isEqualColumnWidthReturns`, default `undefined` i.e.
 * NOT_A_FUNCTION, the exact LIVE-measured shape found) purely to prove the gate no longer
 * reads it -- it never drives the gate's own decision here. */
function makeSection(opts = {}) {
  const cols = Array.isArray(opts.cols) ? opts.cols.slice() : (opts.cols === undefined ? [1, 2, 3] : opts.cols);
  const columns = { Cols: cols, EqualWidth: opts.equalWidth === undefined ? true : opts.equalWidth };
  if (opts.noEqualWidthProp) delete columns.EqualWidth;
  const raw = opts.noRaw ? null : {
    Columns: opts.noColumns ? undefined : columns,
    Set_Columns_Cols: opts.noSetColumnsCols ? undefined : v => { if (opts.throwOn === 'Set_Columns_Cols') throw new Error('boom'); columns.Cols = opts.setIsNoop ? columns.Cols : v; },
  };
  const sec = {
    Section: raw,
    IsEqualColumnWidth: opts.noIsEqualColumnWidth ? undefined : () => opts.isEqualColumnWidthReturns,
  };
  return { sec, columns };
}

function fakeEngine({ sections = [] } = {}) {
  const doc = { GetSections: () => sections };
  return { Api: { GetDocument: () => doc }, doc };
}

function bridgeOf() {
  const src = fs.readFileSync(V13, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callClearStale = (apiObj, args) => { const r = bridgeOf()(apiObj).write(CLEAR_STALE_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, all THREE /13 capabilities advertised (showMarker + cantSplit + clearStale), the rev12-candidate files untouched', () => {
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
  const caps = m.capabilities.filter(c => c.id === CLEAR_STALE_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');
  assert.equal(m.capabilities.filter(c => c.id === 'docx.chart.lineChart.showMarker.write/v1').length, 1);
  assert.equal(m.capabilities.filter(c => c.id === 'docx.table.row.cantSplit.write/v1').length, 1);

  const v12Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V12, 'utf8') + '})').runInNewContext({})(v12Api);
  const old = v12Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 3, 'the /13 build adds exactly three new capabilities on top of /12');
});

test('clearStale: a section with stale children (equal-width) -- Set_Columns_Cols([]) called, children cleared, readback 0', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: true });
  const eng = fakeEngine({ sections: [sec] });
  const r = callClearStale(eng.Api, { section: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { section: 0, childrenBefore: 3, childrenAfter: 0, applied: 'Set_Columns_Cols', alreadyClear: false });
  // the array passed to Set_Columns_Cols was created INSIDE the vm (a different realm) -- deepEqual
  // against a main-realm `[]` literal fails there ("same structure but not reference-equal", a known
  // Node cross-realm assert quirk), so length is the comparison, not deepEqual against a literal.
  assert.equal(columns.Cols.length, 0);
});

test('IDEMPOTENCE: a section with zero children already -- nothing written, alreadyClear true', () => {
  const { sec, columns } = makeSection({ cols: [], equalWidth: true });
  const eng = fakeEngine({ sections: [sec] });
  const before = JSON.stringify(columns.Cols);
  const r = callClearStale(eng.Api, { section: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { section: 0, childrenBefore: 0, childrenAfter: 0, applied: null, alreadyClear: true });
  assert.equal(JSON.stringify(columns.Cols), before, 'no write happened');
});

test('columns-not-equal: an unequal-width section (raw Columns.EqualWidth !== true) is refused BEFORE any write, named', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: false });
  const eng = fakeEngine({ sections: [sec] });
  const r = callClearStale(eng.Api, { section: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'columns-not-equal');
  assert.deepEqual(columns.Cols, [1, 2, 3], 'no write happened');
});

test('columns-not-equal: a missing Columns.EqualWidth property, or a non-boolean-true value, is treated the SAME as false -- never assumed true', () => {
  const { sec: sec1 } = makeSection({ cols: [1, 2, 3], noEqualWidthProp: true });
  assert.equal(callClearStale(fakeEngine({ sections: [sec1] }).Api, { section: 0 }).reason, 'columns-not-equal');
  const sec2 = makeSection({ cols: [1, 2, 3], equalWidth: 1 }).sec; // truthy, NOT strictly === true
  assert.equal(callClearStale(fakeEngine({ sections: [sec2] }).Api, { section: 0 }).reason, 'columns-not-equal', 'NEG: a truthy-but-not-strictly-true value is never coerced to true');
});

test('v2 REGRESSION (internal tracker, LIVE finding): the gate no longer reads apiSection.IsEqualColumnWidth() at all -- it can return ANYTHING (including throw, or the LIVE-measured NOT_A_FUNCTION), the raw Columns.EqualWidth property is the sole decider', () => {
  // the old gate would have REFUSED here (IsEqualColumnWidth missing -> NOT_A_FUNCTION on the
  // fixture's default); the raw Columns.EqualWidth is true, so the v2 gate must ALLOW the write.
  const { sec: allowSec, columns: allowCols } = makeSection({ cols: [1, 2, 3], equalWidth: true, noIsEqualColumnWidth: true });
  const rAllow = callClearStale(fakeEngine({ sections: [allowSec] }).Api, { section: 0 });
  assert.equal(rAllow.ok, true, JSON.stringify(rAllow));
  assert.equal(allowCols.Cols.length, 0, 'the write actually happened -- IsEqualColumnWidth being unreachable did not block it');

  // the old gate would have ALLOWED here (IsEqualColumnWidth mocked true); the raw
  // Columns.EqualWidth is false, so the v2 gate must REFUSE -- proving the public getter's
  // return value is no longer consulted in either direction.
  const { sec: refuseSec, columns: refuseCols } = makeSection({ cols: [1, 2, 3], equalWidth: false, isEqualColumnWidthReturns: true });
  const rRefuse = callClearStale(fakeEngine({ sections: [refuseSec] }).Api, { section: 0 });
  assert.equal(rRefuse.ok, false); assert.equal(rRefuse.reason, 'columns-not-equal');
  assert.deepEqual(refuseCols.Cols, [1, 2, 3], 'no write happened -- IsEqualColumnWidth()===true did not override the raw field');

  // a throwing IsEqualColumnWidth must not even be reachable -- the write still succeeds.
  const { sec: throwSec, columns: throwCols } = makeSection({ cols: [1, 2, 3], equalWidth: true });
  throwSec.IsEqualColumnWidth = () => { throw new Error('should never be called'); };
  const rThrow = callClearStale(fakeEngine({ sections: [throwSec] }).Api, { section: 0 });
  assert.equal(rThrow.ok, true, JSON.stringify(rThrow));
  assert.equal(throwCols.Cols.length, 0);
});

test('section-not-found: an empty sections list or an out-of-range index', () => {
  const eng1 = fakeEngine({ sections: [] });
  assert.equal(callClearStale(eng1.Api, { section: 0 }).reason, 'section-not-found');
  const eng2 = fakeEngine({ sections: [makeSection({ equalWidth: true }).sec] });
  assert.equal(callClearStale(eng2.Api, { section: 1 }).reason, 'section-not-found');
});

test('internal-missing: no raw object, no Columns container, Columns.Cols not an array, or no Set_Columns_Cols function', () => {
  const eng1 = fakeEngine({ sections: [makeSection({ equalWidth: true, noRaw: true }).sec] });
  assert.equal(callClearStale(eng1.Api, { section: 0 }).reason, 'internal-missing');
  const eng2 = fakeEngine({ sections: [makeSection({ equalWidth: true, noColumns: true }).sec] });
  assert.equal(callClearStale(eng2.Api, { section: 0 }).reason, 'internal-missing');
  const eng3 = fakeEngine({ sections: [makeSection({ equalWidth: true, cols: 'not-an-array' }).sec] });
  assert.equal(callClearStale(eng3.Api, { section: 0 }).reason, 'internal-missing');
  const eng4 = fakeEngine({ sections: [makeSection({ equalWidth: true, cols: [1, 2, 3], noSetColumnsCols: true }).sec] });
  assert.equal(callClearStale(eng4.Api, { section: 0 }).reason, 'internal-missing');
});

test('write-threw: a throwing Set_Columns_Cols is named, never swallowed; the array is untouched', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: true, throwOn: 'Set_Columns_Cols' });
  const eng = fakeEngine({ sections: [sec] });
  const r = callClearStale(eng.Api, { section: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
  assert.deepEqual(columns.Cols, [1, 2, 3], 'the throw happened inside the call -- nothing committed');
});

test('readback-mismatch: Set_Columns_Cols is accepted (no throw) but Columns.Cols never actually empties', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: true, setIsNoop: true });
  const eng = fakeEngine({ sections: [sec] });
  const r = callClearStale(eng.Api, { section: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.deepEqual(columns.Cols, [1, 2, 3], 'the mismatch is real -- the fixture really did not clear');
});

test('bad-args: missing/invalid section index -- never any engine call', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: true });
  const eng = fakeEngine({ sections: [sec] });
  const cases = [{}, { section: -1 }, { section: 0.5 }, { section: 'a' }, { section: null }];
  for (const args of cases) {
    const r = callClearStale(eng.Api, args);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.deepEqual(columns.Cols, [1, 2, 3], 'no write happened across any bad-args attempt');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const { sec, columns } = makeSection({ cols: [1, 2, 3], equalWidth: true });
  const eng = fakeEngine({ sections: [sec] });
  const r = callClearStale(eng.Api, { section: 0, extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.deepEqual(columns.Cols, [1, 2, 3]);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing GetSections', () => {
  const r1 = callClearStale({ GetDocument: () => { throw new Error('boom'); } }, { section: 0 });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callClearStale({ GetDocument: () => ({}) }, { section: 0 });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});
