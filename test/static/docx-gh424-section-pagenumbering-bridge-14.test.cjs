'use strict';

/**
 * Bridge /14, capability docx.section.pageNumbering.write/v1 (GH #424 WRITE) --
 * the REAL built block (rev14-candidate/bridge-block.js, derived from the pinned rev13-candidate
 * /13 block by build-rev14.py) run in a fake-engine vm. Offline gate only: addressing (a 0-based
 * doc.GetSections() index, the SAME shape docx.section.columns.clearStale.write/v1 above already
 * uses), the measured write path (the raw Section object's own SetPageNumFormat(n) /
 * SetPageNumStart(-1)), the CLOSED six-name format list + its FIXED, MEASURED number mapping,
 * the combined-call ordering, every named refusal, and the build's determinism and pin. Whether
 * the REAL engine behaves this way is the LIVE harness's own question (a disposable the production host window) --
 * nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V13 = path.join(DIR, 'rev13-candidate/bridge-block.js');
const V14 = path.join(DIR, 'rev14-candidate/bridge-block.js');
const PAGENUMBERING_ID = 'docx.section.pageNumbering.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

// FIXED, MEASURED (internal tracker, serial number-sweep 0..70): the ST_NumberFormat alphabetical
// code for each of the six named formats this capability supports.
const FORMAT_CODES = { decimal: 13, lowerLetter: 46, lowerRoman: 47, none: 48, upperLetter: 60, upperRoman: 61 };

/** The raw Section object (reached via the `Section` property-fallback -- the SAME fallback
 * `eoSectionRawImplOf` already resolves for clearStale) carrying `SetPageNumFormat` and
 * `SetPageNumStart`, each recording the last argument it was called with. */
function makeSectionRaw(opts = {}) {
  const raw = {};
  if (!opts.noSetPageNumFormat) raw.SetPageNumFormat = n => { if (opts.throwOn === 'SetPageNumFormat') throw new Error('boom'); raw.formatCalledWith = n; };
  if (!opts.noSetPageNumStart) raw.SetPageNumStart = n => { if (opts.throwOn === 'SetPageNumStart') throw new Error('boom'); raw.startCalledWith = n; };
  return raw;
}

function makeApiSection(raw, opts = {}) {
  return { Section: opts.noRaw ? null : raw };
}

function fakeEngine({ sections = [] } = {}) {
  const doc = { GetSections: () => sections };
  return { Api: { GetDocument: () => doc }, doc };
}

function bridgeOf() {
  const src = fs.readFileSync(V14, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callPageNumbering = (apiObj, args) => { const r = bridgeOf()(apiObj).write(PAGENUMBERING_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, pinned /13 input, /14 patchVersion, this capability advertised alongside every /13 one, the rev13-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev14-candidate/build-rev14.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V14));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev14-candidate/build-rev14.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V14)), after1);
  const v13Sha = JSON.parse(out1).v13_block_sha;
  assert.equal(sha(fs.readFileSync(V13)), v13Sha, 'the rev13-candidate block is untouched');

  const src = fs.readFileSync(V14, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/14');
  const caps = m.capabilities.filter(c => c.id === PAGENUMBERING_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');
  assert.equal(m.capabilities.filter(c => c.id === 'docx.chart.lineChart.showMarker.write/v1').length, 1);
  assert.equal(m.capabilities.filter(c => c.id === 'docx.table.row.cantSplit.write/v1').length, 1);
  assert.equal(m.capabilities.filter(c => c.id === 'docx.section.columns.clearStale.write/v1').length, 1);

  const v13Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V13, 'utf8') + '})').runInNewContext({})(v13Api);
  const old = v13Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 1, 'the /14 build adds exactly one new capability on top of /13');
});

test('GREEN: each of the six named formats calls SetPageNumFormat with its MEASURED number, never the name itself', () => {
  for (const [name, code] of Object.entries(FORMAT_CODES)) {
    const raw = makeSectionRaw();
    const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, format: name });
    assert.equal(r.ok, true, JSON.stringify(r) + ` (format=${name})`);
    assert.deepEqual(r.value, { applied: ['pagenum-format-set'], section: 0 });
    assert.equal(raw.formatCalledWith, code, `format=${name} must call SetPageNumFormat(${code}), not the name`);
    assert.equal(raw.startCalledWith, undefined, 'continueFromPrevious was not requested -- SetPageNumStart must not be called');
  }
});

test('unsupported-format: a name outside the closed six-value list is refused BEFORE any write, named -- the caller value is NEVER passed through raw', () => {
  for (const bad of ['Decimal', 'lowerletter', 'roman', 'arabicAbjad', '', 13, null]) {
    const raw = makeSectionRaw();
    const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, format: bad });
    assert.equal(r.ok, false, JSON.stringify({ bad, r })); assert.equal(r.reason, 'unsupported-format');
    assert.equal(raw.formatCalledWith, undefined, `format=${JSON.stringify(bad)} must never reach SetPageNumFormat`);
  }
});

test('GREEN: continueFromPrevious calls SetPageNumStart(-1) -- the measured sentinel that removes the stored w:start attribute, never 0 or a bare call', () => {
  const raw = makeSectionRaw();
  const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, continueFromPrevious: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { applied: ['pagenum-continue-cleared'], section: 0 });
  assert.equal(raw.startCalledWith, -1);
  assert.equal(raw.formatCalledWith, undefined, 'format was not requested -- SetPageNumFormat must not be called');
});

test('bad-args: continueFromPrevious present but not literally true (never coerced)', () => {
  for (const bad of [false, 1, 'true', null, 0]) {
    const raw = makeSectionRaw();
    const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, continueFromPrevious: bad });
    assert.equal(r.ok, false, JSON.stringify({ bad, r })); assert.equal(r.reason, 'bad-args');
    assert.equal(raw.startCalledWith, undefined);
  }
});

test('GREEN: a combined {format, continueFromPrevious} call applies BOTH, format FIRST then the restart cleared, named in value.applied in that order', () => {
  const raw = makeSectionRaw();
  const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, format: 'lowerRoman', continueFromPrevious: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { applied: ['pagenum-format-set', 'pagenum-continue-cleared'], section: 0 });
  assert.equal(raw.formatCalledWith, 47); assert.equal(raw.startCalledWith, -1);
});

test('bad-args: neither format nor continueFromPrevious requested -- never any engine call', () => {
  const raw = makeSectionRaw();
  const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'bad-args');
  assert.equal(raw.formatCalledWith, undefined); assert.equal(raw.startCalledWith, undefined);
});

test('bad-args: missing/invalid section index -- never any engine call', () => {
  const raw = makeSectionRaw();
  const eng = fakeEngine({ sections: [makeApiSection(raw)] });
  const cases = [{ format: 'decimal' }, { section: -1, format: 'decimal' }, { section: 0.5, format: 'decimal' }, { section: 'a', format: 'decimal' }, { section: null, format: 'decimal' }];
  for (const args of cases) {
    const r = callPageNumbering(eng.Api, args);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.equal(raw.formatCalledWith, undefined, 'no write happened across any bad-args attempt');
});

test('section-not-found: an empty sections list or an out-of-range index', () => {
  const eng1 = fakeEngine({ sections: [] });
  assert.equal(callPageNumbering(eng1.Api, { section: 0, format: 'decimal' }).reason, 'section-not-found');
  const eng2 = fakeEngine({ sections: [makeApiSection(makeSectionRaw())] });
  assert.equal(callPageNumbering(eng2.Api, { section: 1, format: 'decimal' }).reason, 'section-not-found');
});

test('internal-missing: no raw object at all, or a raw object missing the specific setter the requested field needs', () => {
  const eng1 = fakeEngine({ sections: [makeApiSection(makeSectionRaw(), { noRaw: true })] });
  assert.equal(callPageNumbering(eng1.Api, { section: 0, format: 'decimal' }).reason, 'internal-missing');
  const eng2 = fakeEngine({ sections: [makeApiSection(makeSectionRaw({ noSetPageNumFormat: true }))] });
  assert.equal(callPageNumbering(eng2.Api, { section: 0, format: 'decimal' }).reason, 'internal-missing');
  const eng3 = fakeEngine({ sections: [makeApiSection(makeSectionRaw({ noSetPageNumStart: true }))] });
  assert.equal(callPageNumbering(eng3.Api, { section: 0, continueFromPrevious: true }).reason, 'internal-missing');
  // combined request, format setter present but continue setter missing -- BOTH setters are
  // checked BEFORE either is called, so format must NOT write either (atomic, nothing partially
  // applied, the SAME "refused BEFORE any write" promise every other named limit here keeps).
  const raw4 = makeSectionRaw({ noSetPageNumStart: true });
  const r4 = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw4)] }).Api, { section: 0, format: 'decimal', continueFromPrevious: true });
  assert.equal(r4.reason, 'internal-missing');
  assert.equal(raw4.formatCalledWith, undefined, 'format must NOT be applied when the OTHER requested field is missing its setter -- atomic, nothing partially applied');
});

test('write-threw: a throwing SetPageNumFormat or SetPageNumStart is named, never swallowed', () => {
  const raw1 = makeSectionRaw({ throwOn: 'SetPageNumFormat' });
  const r1 = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw1)] }).Api, { section: 0, format: 'decimal' });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'write-threw');
  const raw2 = makeSectionRaw({ throwOn: 'SetPageNumStart' });
  const r2 = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw2)] }).Api, { section: 0, continueFromPrevious: true });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'write-threw');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const raw = makeSectionRaw();
  const r = callPageNumbering(fakeEngine({ sections: [makeApiSection(raw)] }).Api, { section: 0, format: 'decimal', extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(raw.formatCalledWith, undefined);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing GetSections', () => {
  const r1 = callPageNumbering({ GetDocument: () => { throw new Error('boom'); } }, { section: 0, format: 'decimal' });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callPageNumbering({ GetDocument: () => ({}) }, { section: 0, format: 'decimal' });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});
