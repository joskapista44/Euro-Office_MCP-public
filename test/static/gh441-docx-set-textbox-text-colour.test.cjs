'use strict';

/**
 * GH #441 U4 colour fix v2 (offline): set_textbox_text carries the box's EXPLICIT text colour onto the runs it writes, and NOTHING else. A fresh run has no w:color and takes the shape style colour
 * (white), so an explicitly black box lost its text on the page. LIVE (v1, a range text-pr written back wholesale): the range text-pr answered the INHERITED size and NOT the colour, so the colour
 * was still lost AND a new explicit w:sz was stored on every run -- v2 reads the colour from the seed RUN's own text-pr (ToJSON colour, else GetColor()) and calls SetColor on the new runs, never
 * SetTextPr. What the real editor stores is proven by the LIVE harness (test/live/docx-gh441-u4-*), not here.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');

const ANCHOR = 'GH441 colour anchor';
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };
const plan = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const run = (body, Api) => new Function('Api', body)(Api);
const BLACK_JSON = JSON.stringify({ color: { auto: false, r: 0, g: 0, b: 0 }, sz: 22 });
const STEP = { intent: 'set_textbox_text', selector: { afterParagraph: ANCHOR }, paragraphs: [{ text: 'A' }, { text: 'B' }, { text: 'C' }] };

/** a stored run: its own text-pr (what the real editor answers) */
const seedRun = (text, textPr) => ({ t: text, GetClassType: () => 'run', GetText: () => text, GetTextPr: () => textPr });
/** a paragraph that stores runs; AddText makes a run with NO colour (the bug), AddElement keeps the run the caller built, with the SetColor / SetTextPr calls it received */
function paragraphOf(text, textPr) {
  const o = { runs: text ? [seedRun(text, textPr)] : [] };
  o.GetClassType = () => 'paragraph';
  o.GetText = () => `${o.runs.map(r => r.t).join('')}\r\n`;
  o.GetElementsCount = () => o.runs.length;
  o.GetElement = i => o.runs[i];
  // the LIVE shape of the range text-pr: the INHERITED size, no colour -- it must never be written back
  o.GetRange = () => ({ GetTextPr: () => ({ ToJSON: () => JSON.stringify({ sz: 22 }), GetColor: () => null }) });
  o.RemoveAllElements = () => { o.runs = []; return true; };
  o.AddText = x => { o.runs.push({ t: x, calls: [] }); return true; };
  o.AddElement = r => { o.runs.push(r); return true; };
  return o;
}
const makeRun = () => { const r = { t: '', calls: [] }; r.AddText = x => { r.t += x; return true; }; r.SetColor = (...a) => { r.calls.push(`SetColor(${a.join(',')})`); return true; }; r.SetTextPr = () => { r.calls.push('SetTextPr'); return true; }; return r; };
function box(texts, textPr, { withRun = true } = {}) {
  const els = texts.map((t, i) => paragraphOf(t, i === 0 ? textPr : textPr));
  const content = { GetElementsCount: () => els.length, GetElement: i => els[i], RemoveElement: i => { els.splice(i, 1); return true; }, Push: p => { els.push(p); return true; } };
  const shape = { GetClassType: () => 'shape', GetDocContent: () => content };
  const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
  const Api = { CreateParagraph: () => paragraphOf('', null), ...(withRun ? { CreateRun: makeRun } : {}), GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [shape])][i] }) };
  return { els, Api };
}
const texts = els => els.map(e => e.GetText().replace(/\r\n$/, ''));
const callsOf = e => e.runs.flatMap(r => r.calls || []);

test('colour v2: an explicit black seed colour (ToJSON) lands as SetColor(0,0,0,false) on EVERY written run, first and pushed -- and NOTHING else (no SetTextPr, so no explicit size)', () => {
  const b = box(['old one', 'old two'], { ToJSON: () => BLACK_JSON });
  assert.deepEqual(run(se.lower(plan(STEP), sel).body, b.Api), { ok: true });
  assert.deepEqual(texts(b.els), ['A', 'B', 'C']);
  for (const [i, e] of b.els.entries()) assert.deepEqual(callsOf(e), ['SetColor(0,0,0,false)'], `paragraph ${i}`);
});

test('colour v2: the getter is the fallback when ToJSON is unusable (GetColor / GetHex), an automatic colour is NOT carried', () => {
  const hex = { GetColor: () => ({ IsAutoColor: () => false, GetHex: () => '#0070C0' }) };
  const b1 = box(['old'], hex);
  assert.deepEqual(run(se.lower(plan(STEP), sel).body, b1.Api), { ok: true });
  for (const e of b1.els) assert.deepEqual(callsOf(e), ['SetColor(0,112,192,false)']);
  for (const tp of [{ ToJSON: () => JSON.stringify({ color: { auto: true, r: 0, g: 0, b: 0 } }) }, { ToJSON: () => JSON.stringify({ sz: 22 }) }, { GetColor: () => null }, null]) {
    const b = box(['old'], tp);
    assert.deepEqual(run(se.lower(plan(STEP), sel).body, b.Api), { ok: true });
    assert.deepEqual(texts(b.els), ['A', 'B', 'C']);
    assert.ok(b.els.every(e => callsOf(e).length === 0 && e.runs.every(r => r.calls)), 'no explicit colour -> the plain AddText path, no run is built');
  }
});

test('colour v2: without a run factory / a readable run the plain AddText path is kept (nothing is lost)', () => {
  const b = box(['old'], { ToJSON: () => BLACK_JSON }, { withRun: false });
  assert.deepEqual(run(se.lower(plan(STEP), sel).body, b.Api), { ok: true });
  assert.deepEqual(texts(b.els), ['A', 'B', 'C']);
});
