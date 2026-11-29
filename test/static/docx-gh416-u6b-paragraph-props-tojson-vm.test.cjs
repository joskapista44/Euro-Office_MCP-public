'use strict';

/**
 * GH #416 U6b: the PARAGRAPH-level props read of the REAL PROPERTY_QUERY (imported, run via vm against a fake Api) takes ONE ApiTextPr.ToJSON() instead of 11 recomputing getters -- on the TWO branches the U6 LIVE
 * probe proved equal (17469/17469 + 228/228 compared pairs, 0 differing): the single Search hit's TextPr ("search-hit") and the smallest GetRange(0, length + d) whose text is the paragraph text
 * ("paragraph-text-range"). The two branches that probe NEVER walked (0 visits) STAY on the getters: the whole-paragraph-range fallback and the Search-threw paragraph range.
 * Pinned PER BRANCH: (a) the same props / format as the getter path; (b) on the two proven branches the mapped getters are NOT called and the JSON is; (c) on the two unproven branches the getters ARE called and
 * ToJSON is NOT; (d) a fallback (missing field, wrong type, non-JSON, no ToJSON, a throwing ToJSON) on a proven branch reads the current getter with the same result.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');

const COL_RED = { IsAutoColor: () => false, GetHex: () => 'FF0000' };
const V = { bold: true, italic: false, underline: true, strike: false, fontFamily: 'Times New Roman', fontSize: 21, language: 'hu-HU', color: COL_RED, highlight: 'yellow', vertAlign: 'superscript', spacing: 40 };
const J = { b: true, i: false, u: true, strike: false, color: { auto: false, r: 255, g: 0, b: 0 }, highlight: 'yellow', lang: { val: 'hu-HU' }, rFonts: { ascii: 'Times New Roman' }, spacing: 40, sz: 21, vertAlign: 'superscript' };
const MAPPED = ['GetBold', 'GetItalic', 'GetUnderline', 'GetStrikeout', 'GetFontFamily', 'GetFontSize', 'GetLanguage', 'GetColor', 'GetHighlight', 'GetVertAlign', 'GetSpacing'];

/** a text-pr: the getters answer V and every call is logged under `log`; `toJson` undefined -> no ToJSON method */
function pr(log, toJson) {
  const g = (n, x) => () => { log.push(n); return x; };
  const o = { GetBold: g('GetBold', V.bold), GetItalic: g('GetItalic', V.italic), GetUnderline: g('GetUnderline', V.underline), GetStrikeout: g('GetStrikeout', V.strike), GetFontFamily: g('GetFontFamily', V.fontFamily), GetFontSize: g('GetFontSize', V.fontSize), GetLanguage: g('GetLanguage', V.language), GetColor: g('GetColor', V.color), GetHighlight: g('GetHighlight', V.highlight), GetVertAlign: g('GetVertAlign', V.vertAlign), GetSpacing: g('GetSpacing', V.spacing) };
  if (toJson !== undefined) o.ToJSON = () => { log.push('ToJSON'); return typeof toJson === 'function' ? toJson() : toJson; };
  return o;
}

/** one paragraph per branch, each with its OWN logged text-pr; texts: HIT (one Search hit), WIDE (two hits -> the widening branch), WHOLE (no hit, no matching range -> the whole-range fallback), THROW (Search throws) */
function makeApi(toJson) {
  const logs = { HIT: [], WIDE: [], WHOLE: [], THROW: [] }; const runPr = pr([], undefined); const T = { HIT: 'PARA_HIT', WIDE: 'PARA_WIDE', WHOLE: 'PARA_WHOLE', THROW: 'PARA_THROW' };
  const pHit = pr(logs.HIT, toJson); const pWide = pr(logs.WIDE, toJson); const pWhole = pr(logs.WHOLE, toJson); const pThrow = pr(logs.THROW, toJson);
  const mk = (key, text, rangeFn) => { const run = { GetClassType: () => 'run', GetText: () => text, GetRange: () => ({ GetTextPr: () => runPr }) }; return { key, text, GetClassType: () => 'paragraph', GetText: () => text, GetElementsCount: () => 1, GetElement: () => run, GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null, Paragraph: null, GetRange: rangeFn }; };
  const els = [
    mk('HIT', T.HIT, () => ({ GetText: () => 'x', GetTextPr: () => ({}) })),
    mk('WIDE', T.WIDE, (a, b) => (b === undefined ? { GetText: () => 'x', GetTextPr: () => ({}) } : { GetText: () => T.WIDE, GetTextPr: () => pWide })),
    mk('WHOLE', T.WHOLE, (a, b) => (b === undefined ? { GetText: () => T.WHOLE, GetTextPr: () => pWhole } : { GetText: () => 'never the text', GetTextPr: () => ({}) })),
    mk('THROW', T.THROW, () => ({ GetText: () => T.THROW, GetTextPr: () => pThrow })),
  ];
  const doc = { GetElementsCount: () => els.length, GetElement: i => els[i],
    Search: t => { if (t === T.THROW) throw new Error('boom: Search threw'); if (t === T.HIT) return [{ GetText: () => t, GetTextPr: () => pHit }]; if (t === T.WIDE) return [{ GetText: () => t, GetTextPr: () => ({}) }, { GetText: () => t, GetTextPr: () => ({}) }]; return []; },
    GetAllBookmarksNames: () => [], GetBookmarkRange: () => null, GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null, GetAllTables: () => [], GetSections: () => [], GetDefaultTextPr: () => null };
  return { api: { GetDocument: () => doc }, logs, T };
}
function read(toJson) {
  const { api, logs, T } = makeApi(toJson); const sandbox = { Api: api }; vm.createContext(sandbox);
  const r = JSON.parse(JSON.stringify(vm.runInContext(`(function(){ ${propertyQuery({})} })()`, sandbox)));
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  const by = k => r.paragraphs.find(p => p.text === T[k]); assert.ok(by('HIT') && by('WIDE') && by('WHOLE') && by('THROW'), 'the four branch paragraphs are all read');
  return { by, logs };
}
const mappedCalls = log => log.filter(x => MAPPED.includes(x));

test('GH #416 U6b: every branch\'s paragraph carries the branch label the product gives it (the fixture reaches all four branches)', () => {
  const { by } = read(undefined);
  assert.equal(by('HIT').propsVia, undefined, 'search-hit has no propsVia');
  assert.equal(by('WIDE').propsVia, 'paragraph-text-range');
  assert.equal(by('WHOLE').propsVia, 'paragraph-whole-range-fallback');
  assert.equal(by('THROW').propsVia, 'paragraph-range');
});

test('GH #416 U6b (a): with a faithful ToJSON the props / format of EVERY branch are the getter path\'s (a getter-only text-pr is the baseline)', () => {
  const base = read(undefined); const withJson = read(JSON.stringify(J));
  for (const k of ['HIT', 'WIDE', 'WHOLE', 'THROW']) {
    assert.deepEqual(withJson.by(k).format, base.by(k).format, `${k} format`);
    assert.equal(base.by(k).format.fontSize, 10.5); assert.equal(base.by(k).format.color, '#FF0000'); assert.equal(base.by(k).format.characterSpacing, 2);
  }
});

test('GH #416 U6b (b): on the TWO proven branches (search-hit, paragraph-text-range) the JSON is read and NO mapped getter is called', () => {
  const { logs } = read(JSON.stringify(J));
  for (const k of ['HIT', 'WIDE']) { assert.ok(logs[k].includes('ToJSON'), `${k}: ToJSON read`); assert.deepEqual(mappedCalls(logs[k]), [], `${k}: no mapped getter`); }
});

test('GH #416 U6b (c): on the TWO unproven branches (whole-range fallback, Search-threw range) the getters are read and ToJSON is NOT touched -- they stay as before', () => {
  const { logs } = read(JSON.stringify(J));
  for (const k of ['WHOLE', 'THROW']) { assert.ok(!logs[k].includes('ToJSON'), `${k}: ToJSON NOT read`); for (const m of MAPPED) assert.ok(logs[k].includes(m), `${k}: ${m} read through the getter`); }
});

test('GH #416 U6b (d): a fallback on a proven branch (missing field, wrong type, non-JSON, a throwing ToJSON, a JSON scalar) reads the current getter and gives the same format', () => {
  const base = read(undefined);
  const cases = { 'a missing field (b)': JSON.stringify({ ...J, b: undefined }), 'a wrong type (sz string)': JSON.stringify({ ...J, sz: '21' }), 'a non-JSON string': 'not json {', 'a JSON scalar': '5', 'a throwing ToJSON': () => { throw new Error('boom'); } };
  for (const [name, toJson] of Object.entries(cases)) {
    const r = read(toJson);
    for (const k of ['HIT', 'WIDE']) assert.deepEqual(r.by(k).format, base.by(k).format, `${name}: ${k}`);
  }
  const miss = read(JSON.stringify({ ...J, b: undefined })); assert.ok(miss.logs.HIT.includes('GetBold') && !miss.logs.HIT.includes('GetItalic'), 'only the missing field fell back to its getter');
});

test('GH #416 U6b: the driver adds no internal engine method (direct-internal-guard stays clean) and the generated body compiles for the sliced forms', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/drivers/eurooffice/docx-driver.cjs'), 'utf8');
  assert.ok(!/\._(un)?trackPositions\b/.test(src.replace(/\/\/.*$/gm, '')));
  for (const q of [propertyQuery({}), propertyQuery({ slice: { part: 'paragraphs', from: 0, budgetMs: 4000 } }), propertyQuery({ slice: { part: 'document', from: 0, budgetMs: 4000 } })]) assert.doesNotThrow(() => new vm.Script(`(function(){${q}})`));
});
