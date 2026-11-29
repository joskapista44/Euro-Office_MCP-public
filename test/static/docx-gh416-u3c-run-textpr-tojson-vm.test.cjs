'use strict';

/**
 * GH #416 U3c: the W1.1 run loop of the REAL PROPERTY_QUERY (imported, run via vm against a fake Api) reads ONE ApiTextPr.ToJSON() per run instead of 11 recomputing getters
 * (LIVE U3b rounds 3-4: ~1.6 ms per getter call vs ~0.04 ms for the ToJSON; 1608/1608 compared pairs equal on a formatting-rich fixture with inherited formatting).
 * Pinned here: (a) the run format is the SAME as the getter path's on live-shaped ToJSON samples (a default run, a rich run, an auto and an explicit colour); (b) with a complete ToJSON the mapped
 * getters are NOT called; (c) every fallback -- a missing field, another type, a non-JSON string, a ToJSON that is absent or throws -- reads the CURRENT getter and gives the same format;
 * (d) a getter-only text-pr (no ToJSON at all) is unchanged. The JSON samples are reconstructed from the field names the LIVE probe reported (b / i / u / strike / color{auto,r,g,b} / highlight /
 * lang{val} / rFonts / fontFamily{name} / spacing / sz / vertAlign); the raw LIVE files are not readable from this sandbox.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');

const COL_RED = { IsAutoColor: () => false, GetHex: () => 'FF0000' };
/** the getter values of a rich run, in the editor's own units (half-points, twips) */
const RICH = { bold: true, italic: true, underline: true, strike: true, fontFamily: 'Times New Roman', fontSize: 21, language: 'hu-HU', color: COL_RED, highlight: 'yellow', vertAlign: 'superscript', spacing: 40 };
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'en-US', color: null, highlight: 'none', vertAlign: 'baseline', spacing: 0 };
const JSON_RICH = { b: true, i: true, u: true, strike: true, color: { auto: false, r: 255, g: 0, b: 0 }, highlight: 'yellow', lang: { val: 'hu-HU' }, rFonts: { ascii: 'Times New Roman' }, fontFamily: { name: 'Times New Roman', idx: -1 }, spacing: 40, sz: 21, vertAlign: 'superscript' };
const JSON_PLAIN = { b: false, i: false, u: false, strike: false, color: { auto: true, r: 0, g: 0, b: 0 }, highlight: 'none', lang: { val: 'en-US' }, rFonts: { ascii: 'Arial' }, fontFamily: { name: 'Arial', idx: -1 }, spacing: 0, sz: 22, vertAlign: 'baseline' };

/** a run text-pr: the getters answer `v`, every call is logged; `toJson` undefined -> no ToJSON method at all */
function runPr(v, toJson, log) {
  const g = (name, val) => () => { log.push(name); return val; };
  const pr = { GetBold: g('GetBold', v.bold), GetItalic: g('GetItalic', v.italic), GetUnderline: g('GetUnderline', v.underline), GetStrikeout: g('GetStrikeout', v.strike), GetFontFamily: g('GetFontFamily', v.fontFamily),
    GetFontSize: g('GetFontSize', v.fontSize), GetLanguage: g('GetLanguage', v.language), GetColor: g('GetColor', v.color), GetHighlight: g('GetHighlight', v.highlight), GetVertAlign: g('GetVertAlign', v.vertAlign), GetSpacing: g('GetSpacing', v.spacing) };
  if (toJson !== undefined) pr.ToJSON = () => { log.push('ToJSON'); return typeof toJson === 'function' ? toJson() : toJson; };
  return pr;
}
const paraPr = v => ({ GetBold: () => v.bold, GetItalic: () => v.italic, GetUnderline: () => v.underline, GetStrikeout: () => v.strike, GetFontFamily: () => v.fontFamily, GetFontSize: () => v.fontSize, GetLanguage: () => v.language, GetColor: () => v.color, GetHighlight: () => v.highlight, GetVertAlign: () => v.vertAlign, GetSpacing: () => v.spacing });

function makeFakeApi(rp, v) {
  const text = 'RUN_TJ';
  const run = { GetClassType: () => 'run', GetText: () => text, GetRange: () => ({ GetTextPr: () => rp }) };
  const el = { GetClassType: () => 'paragraph', GetText: () => text, GetElementsCount: () => 1, GetElement: () => run, GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null, Paragraph: null };
  const doc = { GetElementsCount: () => 1, GetElement: () => el, Search: t => (t === text ? [{ GetText: () => text, GetTextPr: () => paraPr(v) }] : []), GetAllBookmarksNames: () => [], GetBookmarkRange: () => null,
    GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null, GetAllTables: () => [], GetSections: () => [], GetDefaultTextPr: () => null };
  return { GetDocument: () => doc };
}
function readRunFormat(v, toJson) {
  const log = []; const sandbox = { Api: makeFakeApi(runPr(v, toJson, log), v), result: undefined }; vm.createContext(sandbox);
  const r = JSON.parse(JSON.stringify(vm.runInContext(`(function(){ ${propertyQuery({})} })()`, sandbox)));
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  const p = r.paragraphs.find(x => x.text === 'RUN_TJ'); assert.ok(p && p.runs && p.runs.length === 1, 'the paragraph has its one run');
  return { format: p.runs[0].format, log };
}
const MAPPED = ['GetBold', 'GetItalic', 'GetUnderline', 'GetStrikeout', 'GetFontFamily', 'GetFontSize', 'GetLanguage', 'GetColor', 'GetHighlight', 'GetVertAlign', 'GetSpacing'];

test('GH #416 U3c (d): a text-pr with NO ToJSON reads every mapped getter -- the unchanged baseline the other cases are compared with', () => {
  const rich = readRunFormat(RICH); const plain = readRunFormat(PLAIN);
  for (const m of MAPPED) { assert.ok(rich.log.includes(m), `${m} read`); }
  assert.equal(rich.format.bold, true); assert.equal(rich.format.fontSize, 10.5); assert.equal(rich.format.color, '#FF0000'); assert.equal(rich.format.characterSpacing, 2); assert.equal(rich.format.vertAlign, 'superscript');
  assert.equal(plain.format.color, 'auto'); assert.equal(plain.format.fontSize, 11); assert.equal(plain.format.language, 'en-US');
});

test('GH #416 U3c (a)+(b): a complete live-shaped ToJSON gives the SAME run format as the getter path (rich and plain run, explicit and auto colour) and the mapped getters are NOT called', () => {
  for (const [v, j] of [[RICH, JSON_RICH], [PLAIN, JSON_PLAIN]]) {
    const viaGetters = readRunFormat(v); const viaJson = readRunFormat(v, JSON.stringify(j));
    assert.deepEqual(viaJson.format, viaGetters.format);
    assert.ok(viaJson.log.includes('ToJSON'), 'the JSON was read');
    assert.deepEqual(viaJson.log.filter(x => MAPPED.includes(x)), [], 'no mapped getter was called for the run');
  }
  const obj = readRunFormat(RICH, () => JSON_RICH);   // ToJSON may return an object, not only a string
  assert.deepEqual(obj.format, readRunFormat(RICH).format);
});

test('GH #416 U3c (c): every fallback reads the CURRENT getter, call for call, and the format is the same', () => {
  const base = readRunFormat(RICH).format;
  const cases = {
    'a missing field (b)': { ...JSON_RICH, b: undefined },
    'another type (sz as a string)': { ...JSON_RICH, sz: '21' },
    'a colour without the auto flag': { ...JSON_RICH, color: { r: 255, g: 0, b: 0 } },
    'a colour with a non-byte channel': { ...JSON_RICH, color: { auto: false, r: 300, g: 0, b: 0 } },
    'lang without val': { ...JSON_RICH, lang: {} },
  };
  const expectCalled = { 'a missing field (b)': 'GetBold', 'another type (sz as a string)': 'GetFontSize', 'a colour without the auto flag': 'GetColor', 'a colour with a non-byte channel': 'GetColor', 'lang without val': 'GetLanguage' };
  for (const [name, j] of Object.entries(cases)) { const r = readRunFormat(RICH, JSON.stringify(j)); assert.deepEqual(r.format, base, name); assert.ok(r.log.includes(expectCalled[name]), `${name}: ${expectCalled[name]} fell back to the getter`); }
  for (const [name, toJson] of [['a non-JSON string', 'not json {'], ['a JSON scalar', '5'], ['a ToJSON that throws', () => { throw new Error('boom'); }], ['a null result', () => null]]) {
    const r = readRunFormat(RICH, toJson); assert.deepEqual(r.format, base, name); for (const m of MAPPED) assert.ok(r.log.includes(m), `${name}: ${m} read through the getter`);
  }
});

test('GH #416 U3c: the driver source adds NO internal engine method (direct-internal-guard stays clean) and the generated body still compiles for the sliced forms', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/drivers/eurooffice/docx-driver.cjs'), 'utf8');
  assert.ok(!/\._(un)?trackPositions\b/.test(src.replace(/\/\/.*$/gm, '')), 'no range-tracking internals');
  for (const q of [propertyQuery({}), propertyQuery({ slice: { part: 'paragraphs', from: 0, budgetMs: 4000 } }), propertyQuery({ slice: { part: 'document', from: 0, budgetMs: 4000 } })]) assert.doesNotThrow(() => new vm.Script(`(function(){${q}})`));
});
