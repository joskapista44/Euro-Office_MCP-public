'use strict';

/**
 * GH #441 U4 (offline): set_textbox_text in families/shape-edit.cjs -- plan / classify / verify / the callCommand body on scripted box stand-ins / schema / registration, and the live row's
 * `paragraphTexts` (driver + inventory). What the real editor stores is measured by the GH #441 U3 probe and proven by the release-acceptance harness (test/live/docx-gh441-u4-*).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

const ANCHOR = 'GH441U4 anchor';
const MM = 36000;
const STEP = Object.freeze({ intent: 'set_textbox_text', selector: { afterParagraph: ANCHOR }, paragraphs: [{ text: 'one' }, { text: 'two', bold: true }, { text: 'three', fontSizePt: 12, alignment: 'center' }] });
const plan = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };

const shapeRow = (previous, over = {}) => ({ index: 0, text: 'old one', cx: 60 * MM, cy: 25 * MM, paragraph: '', previous, preset: 'rect', fill: null, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, lIns: 36000, tIns: 72000, rIns: 108000, bIns: 144000, bodyAnchor: 'b', paragraphTexts: ['old one', 'old two', 'old three'], ...over });
const obs = (shapes, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes, charts: [] } }) });

// ---- plan -------------------------------------------------------------------------------------

test('plan: 1..50 paragraphs of { text, bold?, fontSizePt?, alignment? }, frozen, selector defaulted', () => {
  const op = plan(STEP);
  assert.deepEqual(op.selector, { afterParagraph: ANCHOR, ordinal: 1 });
  assert.deepEqual(op.paragraphs, [{ text: 'one' }, { text: 'two', bold: true }, { text: 'three', fontSizePt: 12, alignment: 'center' }]);
  assert.equal(Object.isFrozen(op.paragraphs) && Object.isFrozen(op.paragraphs[0]), true);
  assert.equal(plan({ ...STEP, paragraphs: [{ text: 'Árvíztűrő & <tag> "q"', bold: false }] }).paragraphs[0].bold, false, 'bold:false is a request, not an absence');
  assert.equal(plan({ ...STEP, paragraphs: Array.from({ length: 50 }, (_v, i) => ({ text: `p${i}` })) }).paragraphs.length, 50);
});

test('plan: refuses no / too many paragraphs, a blank / multi-line / over-long text, an unknown / ill-typed field, an unmeasured alignment, an out-of-range size, extra step fields', () => {
  const no = over => { const r = se.plan({ ...STEP, ...over }, 0); assert.equal(r.ok, false, JSON.stringify(over).slice(0, 80)); return r.detail; };
  no({ paragraphs: undefined }); no({ paragraphs: [] }); no({ paragraphs: 'text' });
  no({ paragraphs: Array.from({ length: 51 }, () => ({ text: 'x' })) });
  no({ paragraphs: [{ text: '' }] }); no({ paragraphs: [{ text: '   ' }] }); no({ paragraphs: [{ text: 'a\nb' }] }); no({ paragraphs: [{ text: 'x'.repeat(501) }] }); no({ paragraphs: [{}] }); no({ paragraphs: ['plain string'] });
  no({ paragraphs: [{ text: 'x', color: 'red' }] });
  no({ paragraphs: [{ text: 'x', bold: 'yes' }] });
  no({ paragraphs: [{ text: 'x', fontSizePt: 0 }] }); no({ paragraphs: [{ text: 'x', fontSizePt: 401 }] }); no({ paragraphs: [{ text: 'x', fontSizePt: 10.5 }] });
  no({ paragraphs: [{ text: 'x', alignment: 'justify' }] });
  no({ extra: 1 }); no({ selector: { afterParagraph: '' } });
  assert.match(no({ paragraphs: [{ text: '' }] }), /paragraphs\[0\]\.text must be a non-empty single-line string/);
  assert.equal(se.plan({ ...STEP, paragraphs: [{ text: 'x'.repeat(500) }] }, 0).ok, true);
});

// ---- classify / verify ------------------------------------------------------------------------

test('classify: SATISFIED only for a TEXT-ONLY request whose paragraph texts already match; any formatting request is APPLY; an unreadable list fails closed', () => {
  const plain = plan({ ...STEP, paragraphs: [{ text: 'a' }, { text: 'b' }] });
  const at = texts => obs([shapeRow(ANCHOR, { paragraphTexts: texts })]).primary;
  assert.equal(se.classify(at(['a', 'b']), plain).state, 'SATISFIED');
  assert.equal(se.classify(at(['a']), plain).state, 'APPLY', 'a missing paragraph');
  assert.equal(se.classify(at(['a', 'b', 'c']), plain).state, 'APPLY', 'an extra paragraph');
  assert.equal(se.classify(at(['a', 'B']), plain).state, 'APPLY');
  const fmt = plan({ ...STEP, paragraphs: [{ text: 'a', bold: true }, { text: 'b' }] });
  assert.equal(se.classify(at(['a', 'b']), fmt).state, 'APPLY', 'the formatting is not on the live read -> never SATISFIED');
  const gap = se.classify(obs([shapeRow(ANCHOR, { paragraphTexts: 'UNOBSERVABLE:x' })]).primary, plain);
  assert.equal(gap.state, 'FAIL_CLOSED'); assert.equal(gap.evidence.reason, 'shape-edit-textbox-text-unreadable');
  assert.equal(se.classify(obs([]).primary, plain).state, 'FAIL_CLOSED');
  assert.equal(se.classify(obs([shapeRow(ANCHOR), shapeRow(ANCHOR)]).primary, plain).evidence.reason, 'shape-edit-drawing-chain-ambiguous');
});

test('verify: judged on the FRESH paragraph list; the own box layout / size must be untouched; another box changing (its paragraphs too) fails L3', () => {
  const op = plan({ ...STEP, paragraphs: [{ text: 'a' }, { text: 'b' }] });
  const other = over => shapeRow('other anchor', { text: 'other', paragraphTexts: ['other'], ...over });
  const html = `<p>${ANCHOR}</p><p>other anchor</p>`;
  const before = obs([shapeRow(ANCHOR), other()], html);
  const good = obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a', 'b'] }), other()], html);
  assert.equal(se.verifyPrimitive(op, before, good).ok, true);
  assert.equal(se.verifyPrimitive(op, before, before).ok, false, 'the text did not land');
  assert.equal(se.verifyPrimitive(op, before, obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['', 'a', 'b'] }), other()], html)).ok, false, 'a ghost empty first paragraph is NOT the request');
  assert.equal(se.verifyPreservation(op, before, good).ok, true);
  assert.equal(se.verifyPreservation(op, before, obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a', 'b'], lIns: 91440 }), other()], html)).ok, false, 'the own inset moved');
  assert.equal(se.verifyPreservation(op, before, obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a', 'b'], bodyAnchor: 'ctr' }), other()], html)).ok, false, 'the own anchor moved');
  assert.equal(se.verifyPreservation(op, before, obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a', 'b'], cx: 1 }), other()], html)).ok, false, 'the own size moved');
  assert.equal(se.verifyPreservation(op, before, obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a', 'b'] }), other({ paragraphTexts: ['other', 'extra'] })], html)).ok, false, 'another box gained a paragraph');
});

test('wholeTaskChecks: texts must match; formatting is NAMED not proven in session (only when requested), never silent', () => {
  const plain = plan({ ...STEP, paragraphs: [{ text: 'a' }] });
  const ok = obs([shapeRow(ANCHOR, { text: 'a', paragraphTexts: ['a'] })]);
  const c = se.wholeTaskChecks(plain, ok)[0];
  assert.equal(c.ok, true); assert.equal(c.notProven, undefined); assert.equal(c.operationId, plain.id);
  assert.equal(se.wholeTaskChecks(plain, obs([shapeRow(ANCHOR)]))[0].ok, false);
  const fmt = plan({ ...STEP, paragraphs: [{ text: 'a', bold: true }] });
  assert.deepEqual(se.wholeTaskChecks(fmt, ok)[0].notProven, ['paragraph-formatting-not-read-back-in-session']);
});

// ---- the callCommand body ---------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
/** a scripted text box whose DocContent records every call and really edits its paragraph list, so the in-body read-back is real */
function boxObj(log, { texts = ['old one', 'old two', 'old three'], nonParagraphAt = -1, failRemove = false, applyNothing = false, missing = [] } = {}) {
  const mk = (t, kind = 'paragraph') => { const o = { kind, t, fmt: [] }; o.GetClassType = () => o.kind; o.GetText = () => `${o.t}\r\n`;
    if (!missing.includes('RemoveAllElements')) o.RemoveAllElements = () => { log.push(`RemoveAllElements(${els.indexOf(o)})`); if (!applyNothing) o.t = ''; return true; };
    o.AddText = x => { log.push(`AddText(${els.indexOf(o)},${x})`); if (!applyNothing) o.t += x; return true; };
    o.SetBold = b => { log.push(`SetBold(${els.indexOf(o)},${b})`); return true; }; o.SetFontSize = n => { log.push(`SetFontSize(${els.indexOf(o)},${n})`); return true; }; o.SetJc = j => { log.push(`SetJc(${els.indexOf(o)},${j})`); return true; };
    return o; };
  const els = texts.map((t, i) => mk(t, i === nonParagraphAt ? 'table' : 'paragraph'));
  const content = { GetElementsCount: () => els.length, GetElement: i => els[i],
    RemoveElement: i => { log.push(`RemoveElement(${i})`); if (failRemove) return false; if (!applyNothing) els.splice(i, 1); return true; },
    Push: p => { log.push(`Push(${p.t})`); if (!applyNothing) els.push(Object.assign(p, { GetClassType: () => 'paragraph', GetText: () => `${p.t}\r\n` })); return true; } };
  const Api = { CreateParagraph: () => { const o = { t: '' }; o.AddText = x => { o.t += x; return true; }; o.SetBold = b => { log.push(`SetBold(new,${b})`); return true; }; o.SetFontSize = n => { log.push(`SetFontSize(new,${n})`); return true; }; o.SetJc = j => { log.push(`SetJc(new,${j})`); return true; }; return o; } };
  return { shape: { GetClassType: () => 'shape', GetDocContent: () => content }, Api, els };
}
const apiWith = (box) => ({ ...box.Api, GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [box.shape])][i] }) });
const body = op => se.lower(op, sel).body;

test('body: the FIRST paragraph is rewritten IN PLACE, the others removed last-to-first, the new ones pushed -- never a clear-all (which leaves an empty first paragraph)', () => {
  const log = []; const box = boxObj(log);
  assert.deepEqual(run(body(plan({ ...STEP, paragraphs: [{ text: 'A' }, { text: 'B' }] })), apiWith(box)), { ok: true });
  assert.deepEqual(log.slice(0, 5), ['RemoveAllElements(0)', 'AddText(0,A)', 'RemoveElement(2)', 'RemoveElement(1)', 'Push(B)']);
  assert.deepEqual(box.els.map(e => e.t), ['A', 'B'], 'no ghost empty first paragraph');
});

test('body: grow 1 -> 3 and shrink 3 -> 1; the formatting setters get bold / 2 x pt (half-points) / the alignment word, only where requested', () => {
  const g = []; const b1 = boxObj(g, { texts: ['only'] });
  assert.deepEqual(run(body(plan(STEP)), apiWith(b1)), { ok: true });
  assert.deepEqual(b1.els.map(e => e.t), ['one', 'two', 'three']);
  assert.ok(g.includes('SetBold(new,true)') && g.includes('SetFontSize(new,24)') && g.includes('SetJc(new,center)'), 'pushed paragraphs are formatted through GetElement(k)');
  assert.equal(g.filter(x => x.startsWith('SetBold')).length, 1, 'only the paragraph that asked for bold');
  assert.equal(g.filter(x => x.startsWith('SetFontSize')).length, 1); assert.equal(g.filter(x => x.startsWith('SetJc')).length, 1);
  const s = []; const b2 = boxObj(s);
  assert.deepEqual(run(body(plan({ ...STEP, paragraphs: [{ text: 'solo', bold: false }] })), apiWith(b2)), { ok: true });
  assert.deepEqual(b2.els.map(e => e.t), ['solo']); assert.ok(s.includes('SetBold(0,false)'), 'bold:false is applied');
});

test('body: refuses BEFORE touching anything when the box holds a non-paragraph element; a failing RemoveElement / a missing operation is named; an edit that does not show in the paragraph list is NOT ok', () => {
  const l1 = []; const b1 = boxObj(l1, { nonParagraphAt: 1 });
  assert.deepEqual(run(body(plan(STEP)), apiWith(b1)), { ok: false, reason: 'textbox-has-non-paragraph-content' });
  assert.deepEqual(l1, [], 'nothing was called');
  assert.deepEqual(run(body(plan(STEP)), apiWith(boxObj([], { failRemove: true }))), { ok: false, reason: 'remove-element-false' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(boxObj([], { missing: ['RemoveAllElements'] }))), { ok: false, reason: 'no-paragraph-edit' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(boxObj([], { applyNothing: true }))), { ok: false, reason: 'text-not-applied-live' }, 'the calls answered true but the list did not change');
  const noOps = boxObj([]); const orig = noOps.shape.GetDocContent; noOps.shape.GetDocContent = () => { const c = orig(); delete c.Push; return c; };
  assert.deepEqual(run(body(plan(STEP)), apiWith(noOps)), { ok: false, reason: 'no-paragraph-operations' });
  const miss = se.lower(plan({ ...STEP, selector: { afterParagraph: ANCHOR, ordinal: 2 } }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 2 });
  const l2 = []; assert.equal(run(miss.body, apiWith(boxObj(l2))).ok, false); assert.deepEqual(l2, []);
});

// ---- schema / registration --------------------------------------------------------------------

test('schema: the published step schema takes the paragraph list and refuses the rest pre-dispatch', () => {
  const problem = s => check(D.DOCX_STEP_SCHEMAS.set_textbox_text, s, 'step');
  const clone = o => JSON.parse(JSON.stringify(o));
  for (const s of [STEP, { ...STEP, id: 'a', selector: { afterParagraph: ANCHOR, ordinal: 2 } }, { ...STEP, paragraphs: [{ text: 'Árvíztűrő & <tag> "q"' }] }]) assert.equal(problem(clone(s)), null, JSON.stringify(s).slice(0, 80));
  const bad = [{ ...STEP, paragraphs: [] }, { ...STEP, paragraphs: [{ text: '' }] }, { ...STEP, paragraphs: [{ text: 'a\nb' }] }, { ...STEP, paragraphs: [{ text: 'x', alignment: 'justify' }] }, { ...STEP, paragraphs: [{ text: 'x', fontSizePt: 0 }] }, { ...STEP, paragraphs: [{ text: 'x', color: 'r' }] }, { ...STEP, extra: 1 }, { intent: 'set_textbox_text', paragraphs: [{ text: 'x' }] }, { ...STEP, paragraphs: Array.from({ length: 51 }, () => ({ text: 'x' })) }];
  for (const s of bad) assert.notEqual(problem(clone(s)), null, JSON.stringify(s).slice(0, 80));
});

test('registration: the planner routes to shape-edit; allowlists and schema tables carry it; NOT exempt from the pending-revision refusal (unmeasured)', () => {
  const planned = planOperations({ steps: [STEP] });
  assert.equal(planned.ok, true, planned.detail);
  assert.equal(planned.operations[0].intent, 'set_textbox_text');
  assert.ok(D.DOCX_STEP_SCHEMAS.set_textbox_text && D.DOCX_STEP_SCHEMAS_ALL.set_textbox_text && D.DOCX_CONSTRAINTS.set_textbox_text);
  assert.equal(D.docxIntentRefusal('set_textbox_text', 0), null);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [STEP] } }).ok, true);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ ...STEP, paragraphs: [] }] } }).ok, false);
  const { PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  assert.equal(PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.includes('set_textbox_text'), false);
});

// ---- the live row's paragraph list ------------------------------------------------------------

function liveRows(contentOf) {
  const drawing = { GetClassType: () => 'shape', GetDocContent: contentOf, GetWidth: () => 2160000, GetHeight: () => 900000, ToJSON: () => JSON.stringify({ drawingType: 'anchor' }) };
  const doc = { GetAllShapes: () => [drawing], GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [drawing])][i] };
  const info = {}; readShapesInto(doc, info);
  return info.shapes;
}

test('live row: paragraphTexts lists EVERY paragraph of the box (text stays the first); a throwing / incomplete content is a NAMED gap, never a guessed list; the inventory keeps strings / the gap', () => {
  const el = t => ({ GetText: () => `${t}\r\n` });
  const rows = liveRows(() => ({ GetElementsCount: () => 3, GetElement: i => [el('a'), el('b'), el('')][i] }));
  assert.deepEqual(rows[0].paragraphTexts, ['a', 'b', '']);
  assert.equal(rows[0].text, 'a');
  const inv = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: rows, charts: [] } }).document.shapes[0];
  assert.deepEqual([...inv.paragraphTexts], ['a', 'b', '']);
  const bad = liveRows(() => { throw new Error('no content'); })[0];
  assert.match(bad.paragraphTexts, /^UNOBSERVABLE:/);
  const inv2 = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [bad], charts: [] } }).document.shapes[0];
  assert.match(inv2.paragraphTexts, /^UNOBSERVABLE:/);
});
