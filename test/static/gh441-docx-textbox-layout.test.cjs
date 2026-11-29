'use strict';

/**
 * GH #441 U2 (offline): (A) set_textbox_layout in families/shape-edit.cjs -- plan / classify / verify / the callCommand body on scripted shape stand-ins / schema / registration;
 * (B) the STORED text box read (adapters/docx/textbox-stored-xml.cjs) and read_shapes' `textbox` through the real read-tools pipeline with a fake package source.
 * What the real editor stores is measured by the GH #441 U1 probe and proven by the release-acceptance harness (test/live/docx-gh441-u2-*).
 *
 * GH #441 U-AF2 (offline): (C) the autofit field added to set_textbox_layout
 * -- plan/the runtime gate/lower()/the callCommand body's Bridge /17 call (test/static/docx-gh441-
 * af2-textbox-autofit-bridge-17.test.cjs is the Bridge HANDLER's own offline proof; this file
 * covers the family-side wiring that calls it); (D) storedTextboxAutofitByAnchor/
 * storedTextboxAutofitVerify (textbox-stored-xml.cjs) and resolveStoredTextboxAutofitSteps
 * (docx-write-tools.cjs) -- the no-op retry pre-dispatch SATISFIED hold. What the real engine
 * does with the Bridge write is measured by GH #441 AF1's own LIVE probe; this
 * file never claims that part.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const tb = require('../../src/adapters/docx/textbox-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const ANCHOR = 'GH441 anchor';
const MM = 36000;
const STEP = Object.freeze({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, insetsEmu: { left: 36000, top: 72000, right: 108000, bottom: 144000 }, verticalAlign: 'center' });
const plan = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };

const shapeRow = (previous, over = {}) => ({ index: 0, text: 'txt', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });
const obs = (shapes, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes, charts: [] } }) });

// ---- (A) plan ---------------------------------------------------------------------------------

test('plan: insets only, align only, both; the four insets are frozen; selector defaulted', () => {
  const both = plan(STEP);
  assert.deepEqual(both.insetsEmu, { left: 36000, top: 72000, right: 108000, bottom: 144000 });
  assert.equal(both.verticalAlign, 'center');
  assert.equal(Object.isFrozen(both.insetsEmu), true);
  assert.deepEqual(both.selector, { afterParagraph: ANCHOR, ordinal: 1 });
  const onlyAlign = plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, verticalAlign: 'bottom' });
  assert.equal(onlyAlign.insetsEmu, undefined);
  const onlyInsets = plan({ ...STEP, verticalAlign: undefined });
  assert.equal(onlyInsets.verticalAlign, undefined);
  assert.deepEqual(plan({ ...STEP, insetsEmu: { left: 0, top: 0, right: 0, bottom: 0 }, verticalAlign: undefined }).insetsEmu, { left: 0, top: 0, right: 0, bottom: 0 });
});

test('plan: refuses neither field, a partial / extra / negative / fractional / over-range inset, an unmeasured align, an extra field', () => {
  const no = over => { const r = se.plan({ ...STEP, ...over }, 0); assert.equal(r.ok, false, JSON.stringify(over)); return r.detail; };
  assert.match(no({ insetsEmu: undefined, verticalAlign: undefined }), /at least one of insetsEmu \/ verticalAlign/);
  no({ insetsEmu: { left: 1, top: 1, right: 1 } });                     // partial: SetPaddings takes all four
  no({ insetsEmu: { left: 1, top: 1, right: 1, bottom: 1, extra: 1 } });
  no({ insetsEmu: { left: -1, top: 1, right: 1, bottom: 1 } });
  no({ insetsEmu: { left: 1.5, top: 1, right: 1, bottom: 1 } });
  no({ insetsEmu: { left: 400 * MM + 1, top: 1, right: 1, bottom: 1 } });
  no({ insetsEmu: [1, 2, 3, 4] });
  no({ verticalAlign: 'middle' });
  no({ verticalAlign: 'justify' });
  no({ extra: 1 });
  no({ selector: { afterParagraph: '' } });
  assert.equal(se.plan({ ...STEP, insetsEmu: { left: 400 * MM, top: 0, right: 0, bottom: 0 } }, 0).ok, true);
});

// ---- classify / verify ------------------------------------------------------------------------

const withLayout = (over = {}) => ({ lIns: 36000, tIns: 72000, rIns: 108000, bIns: 144000, bodyAnchor: 'ctr', ...over });

test('classify: SATISFIED only when every REQUESTED value already matches exactly (anchor code or word), APPLY otherwise, never on a null / unobserved field', () => {
  const op = plan(STEP);
  const at = over => obs([shapeRow(ANCHOR, withLayout(over))]).primary;
  assert.equal(se.classify(at({}), op).state, 'SATISFIED');
  assert.equal(se.classify(at({ lIns: 36001 }), op).state, 'APPLY');
  assert.equal(se.classify(at({ bodyAnchor: 'b' }), op).state, 'APPLY');
  assert.equal(se.classify(at({ lIns: null }), op).state, 'APPLY', 'a not-stored inset is never a match');
  assert.equal(se.classify(at({ lIns: 'UNOBSERVABLE:x' }), op).state, 'FAIL_CLOSED');
  assert.equal(se.classify(at({ lIns: 'UNOBSERVABLE:x' }), op).evidence.reason, 'shape-edit-layout-unreadable');
  const onlyAlign = plan({ ...STEP, insetsEmu: undefined });
  assert.equal(se.classify(at({ lIns: 5, bodyAnchor: 'center' }), onlyAlign).state, 'SATISFIED', 'an unrequested field is not compared');
  assert.equal(se.classify(at({ bodyAnchor: 'top' }), onlyAlign).state, 'APPLY');
  assert.equal(se.classify(obs([]).primary, op).state, 'FAIL_CLOSED');
  assert.equal(se.classify(obs([shapeRow(ANCHOR), shapeRow(ANCHOR)]).primary, op).evidence.reason, 'shape-edit-drawing-chain-ambiguous');
});

test('verify: judged on the FRESH live row; another shape changing (its layout too) fails L3; only the target may change', () => {
  const op = plan(STEP);
  const other = over => shapeRow('other anchor', { text: 'other', ...withLayout(), ...over });
  const html = `<p>${ANCHOR}</p><p>other anchor</p>`;
  const before = obs([shapeRow(ANCHOR), other()], html);
  const good = obs([shapeRow(ANCHOR, withLayout()), other()], html);
  assert.equal(se.verifyPrimitive(op, before, good).ok, true);
  assert.equal(se.verifyPrimitive(op, before, before).ok, false, 'the layout did not land');
  assert.equal(se.verifyPrimitive(op, before, obs([], html)).ok, false);
  assert.equal(se.verifyPreservation(op, before, good).ok, true);
  assert.equal(se.verifyPreservation(op, before, obs([shapeRow(ANCHOR, withLayout()), other({ lIns: 1 })], html)).ok, false, 'another box\'s inset moving is caught');
  assert.equal(se.wholeTaskChecks(op, good)[0].ok, true);
  assert.equal(se.wholeTaskChecks(op, before)[0].ok, false);
});

// ---- the callCommand body ---------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
/** a scripted text box: the setters store what they get into a ToJSON-shaped bodyPr (anchor as the stored CODE), so the in-body read-back is real */
function shapeObj(calls, { returns = {}, missing = [], stores = true, drift = 0, noBodyPr = false } = {}) {
  const bp = { lIns: 91440, tIns: 45720, rIns: 91440, bIns: 45720, anchor: 'ctr' };
  const s = { GetClassType: () => 'shape', ToJSON: () => JSON.stringify({ drawingType: 'anchor', textBody: noBodyPr ? {} : { bodyPr: bp } }) };
  const code = { top: 't', center: 'ctr', bottom: 'b' };
  const defs = { SetPaddings: (l, t, r, b) => { if (stores) Object.assign(bp, { lIns: l + drift, tIns: t, rIns: r, bIns: b }); }, SetVerticalTextAlign: a => { if (stores) bp.anchor = code[a]; } };
  for (const [name, key] of [['SetPaddings', 'pad'], ['SetVerticalTextAlign', 'valign']]) {
    if (missing.includes(name)) continue;
    s[name] = (...a) => { calls.push(`${name}(${a.join(',')})`); defs[name](...a); return returns[key] !== undefined ? returns[key] : true; };
  }
  return s;
}
const apiWith = shape => ({ GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [shape])][i] }) });
const body = op => se.lower(op, sel).body;

test('body: SetPaddings gets the four EMU in left/top/right/bottom order, SetVerticalTextAlign the word; either alone calls only its setter', () => {
  const calls = []; assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj(calls))), { ok: true });
  assert.deepEqual(calls, ['SetPaddings(36000,72000,108000,144000)', 'SetVerticalTextAlign(center)']);
  const c2 = []; assert.deepEqual(run(body(plan({ ...STEP, verticalAlign: undefined })), apiWith(shapeObj(c2))), { ok: true });
  assert.deepEqual(c2, ['SetPaddings(36000,72000,108000,144000)']);
  const c3 = []; assert.deepEqual(run(body(plan({ ...STEP, insetsEmu: undefined, verticalAlign: 'top' })), apiWith(shapeObj(c3))), { ok: true });
  assert.deepEqual(c3, ['SetVerticalTextAlign(top)']);
  const c4 = []; assert.deepEqual(run(body(plan({ ...STEP, insetsEmu: { left: 0, top: 0, right: 0, bottom: 0 }, verticalAlign: undefined })), apiWith(shapeObj(c4))), { ok: true }, 'all-zeroInsets insets read back as 0, not as "missing"');
});

test('body: a setter answering false is a failed write; a setter that answers true but stores nothing is NOT ok (read back from the shape); a missing setter / unreadable bodyPr is named; a drifted selector touches nothing', () => {
  const c1 = []; assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj(c1, { returns: { pad: false } }))), { ok: false, reason: 'setter-false-insets' });
  assert.equal(c1.length, 1);
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { returns: { valign: false } }))), { ok: false, reason: 'setter-false-vertical-align' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { stores: false }))), { ok: false, reason: 'layout-not-applied-live' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { drift: 1 }))), { ok: false, reason: 'layout-not-applied-live' }, 'one EMU is a real difference here');
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { noBodyPr: true }))), { ok: false, reason: 'layout-not-applied-live' });
  const zeroInsets = plan({ ...STEP, insetsEmu: { left: 0, top: 0, right: 0, bottom: 0 }, verticalAlign: undefined });
  assert.deepEqual(run(body(zeroInsets), apiWith(shapeObj([], { noBodyPr: true, stores: false }))), { ok: false, reason: 'layout-not-applied-live' }, 'a MISSING inset is never read back as 0');
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { missing: ['SetPaddings'] }))), { ok: false, reason: 'no-SetPaddings' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { missing: ['SetVerticalTextAlign'] }))), { ok: false, reason: 'no-SetVerticalTextAlign' });
  const miss = se.lower(plan({ ...STEP, selector: { afterParagraph: ANCHOR, ordinal: 2 } }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 2 });
  const c2 = []; assert.equal(run(miss.body, apiWith(shapeObj(c2))).ok, false); assert.deepEqual(c2, []);
});

// ---- schema / registration --------------------------------------------------------------------

test('schema: the published step schema takes the four insets and the three aligns, refuses the rest pre-dispatch; at-least-one is a constraint', () => {
  const problem = s => check(D.DOCX_STEP_SCHEMAS.set_textbox_layout, s, 'step');
  for (const s of [STEP, { ...STEP, verticalAlign: undefined }, { ...STEP, insetsEmu: undefined }, { ...STEP, id: 'a', selector: { afterParagraph: ANCHOR, ordinal: 2 } }]) assert.equal(problem(JSON.parse(JSON.stringify(s))), null, JSON.stringify(s));
  const bad = [{ ...STEP, insetsEmu: { left: 1, top: 1, right: 1 } }, { ...STEP, insetsEmu: { left: -1, top: 1, right: 1, bottom: 1 } }, { ...STEP, verticalAlign: 'inside' }, { ...STEP, extra: 1 }, { intent: 'set_textbox_layout', verticalAlign: 'top' }];
  for (const s of bad) assert.notEqual(problem(s), null, JSON.stringify(s));
  assert.notEqual(D.DOCX_CONSTRAINTS.set_textbox_layout({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR } }, 0), null, 'neither field -> refused');
  assert.equal(D.DOCX_CONSTRAINTS.set_textbox_layout(STEP, 0), null);
});

test('registration: the planner routes to shape-edit; allowlists, schema tables carry it; NOT exempt from the pending-revision refusal (unmeasured)', () => {
  const planned = planOperations({ steps: [STEP] });
  assert.equal(planned.ok, true, planned.detail);
  assert.equal(planned.operations[0].intent, 'set_textbox_layout');
  assert.ok(D.DOCX_STEP_SCHEMAS.set_textbox_layout && D.DOCX_STEP_SCHEMAS_ALL.set_textbox_layout && D.DOCX_CONSTRAINTS.set_textbox_layout);
  assert.equal(D.docxIntentRefusal('set_textbox_layout', 0), null);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [STEP] } }).ok, true);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR } }] } }).ok, false);
  const { PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  assert.equal(PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.includes('set_textbox_layout'), false);
});

// ---- (B) the stored read ----------------------------------------------------------------------

const wsp = ({ cx = 2160000, cy = 900000, body = '<wps:bodyPr lIns="36000" tIns="72000" rIns="108000" bIns="144000" anchor="ctr"><a:noAutofit/></wps:bodyPr>', paras = ['one', 'two'], txbx = true } = {}) =>
  `<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="${cx}" cy="${cy}"/></wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/>${txbx ? `<wps:txbx><w:txbxContent>${paras.map(t => (t === null ? '<w:p/>' : `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`)).join('')}</w:txbxContent></wps:txbx>` : ''}${body}</wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;

test('storedTextBoxes: insets in EMU, the anchor word, EVERY paragraph (entities decoded, an empty paragraph kept), a shape without txbx, document order', () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['Tom &amp; Jerry', null, 'last'] })}${wsp({ txbx: false, body: '<wps:bodyPr/>' })}${wsp({ body: '<wps:bodyPr anchor="b"/>', paras: ['x'] })}</w:body></w:document>`;
  const r = tb.storedTextBoxes(xml);
  assert.equal(r.nested, false);
  assert.equal(r.boxes.length, 3);
  assert.deepEqual(r.boxes[0].insetsEmu, { left: 36000, top: 72000, right: 108000, bottom: 144000 });
  assert.equal(r.boxes[0].verticalAlign, 'center');
  assert.deepEqual(r.boxes[0].paragraphs, ['Tom & Jerry', '', 'last']);
  assert.equal(r.boxes[1].hasTextBox, false);
  assert.equal(r.boxes[1].paragraphs, null);
  assert.deepEqual(r.boxes[2].insetsEmu, { left: null, top: null, right: null, bottom: null }, 'not stored = null, never an invented default');
  assert.equal(r.boxes[2].verticalAlign, 'bottom');
  assert.equal(tb.storedTextBoxes(`<w:p><w:r><w:drawing><wp:extent cx="1" cy="1"/><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:drawing><wps:wsp/></w:drawing></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></w:drawing></w:r></w:p>`).nested, true, 'a drawing inside a text box is not joined');
});

test('attachTextBoxes: reconciled by count + first paragraph + extent; ANY disagreement is ONE named reason, never a partial join', () => {
  const stored = tb.storedTextBoxes(`<w:body>${wsp({ paras: ['one', 'two'] })}${wsp({ txbx: false, body: '<wps:bodyPr/>', cx: 1000, cy: 2000 })}</w:body>`);
  const live = [{ text: 'one', widthEmu: 2160000, heightEmu: 900000 }, { text: '', widthEmu: 1000, heightEmu: 2000 }];
  const ok = tb.attachTextBoxes(live, stored);
  assert.equal(ok.reconciled, true);
  assert.deepEqual(ok.textboxes[0].paragraphs, ['one', 'two']);
  assert.equal(ok.textboxes[1], null);
  assert.equal(tb.attachTextBoxes(live.slice(0, 1), stored).reason, 'shape-count-differs:live=1:stored=2');
  assert.equal(tb.attachTextBoxes([{ ...live[0], text: 'other' }, live[1]], stored).reason, 'first-paragraph-differs-at-position-0');
  assert.equal(tb.attachTextBoxes([{ ...live[0], widthEmu: 5000 }, live[1]], stored).reason, 'extent-differs-at-position-0', 'a TEXT BOX with a different extent breaks the whole join');
  // GH #443 U2 round 3: a shape with NO text box (position 1 here) whose live extent differs gaps THAT ROW only (its line props), the join and the text boxes stay reconciled
  const noText = tb.attachTextBoxes([live[0], { ...live[1], widthEmu: 5000 }], stored);
  assert.equal(noText.reconciled, true); assert.deepEqual(noText.textboxes[0].paragraphs, ['one', 'two']); assert.equal(noText.textboxes[1], null); assert.match(String(noText.lines[1]), /^UNOBSERVABLE:line-stored-row-extent-differs:/);
  assert.equal(tb.attachTextBoxes([{ ...live[0], widthEmu: 2160001 }, live[1]], stored).reconciled, true, '+-1 EMU live rounding');
  assert.equal(tb.attachTextBoxes(null, stored).reason, 'live-shapes-unreadable');
  assert.equal(tb.attachTextBoxes(live, { nested: true, boxes: [] }).reason, 'nested-drawings-in-stored-document');
});

// ---- read_shapes through the real pipeline ----------------------------------------------------

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8'); const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(data.length, 22); local.writeUInt16LE(nameBuf.length, 26);
    const le = Buffer.concat([local, nameBuf, data]); locals.push(le);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt32LE(data.length, 20); c.writeUInt16LE(nameBuf.length, 28); c.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([c, nameBuf])); offset += le.length;
  }
  const lb = Buffer.concat(locals); const cb = Buffer.concat(centrals); const e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(entries.length, 10); e.writeUInt32LE(cb.length, 12); e.writeUInt32LE(lb.length, 16);
  return Buffer.concat([lb, cb, e]);
}
const pkgOf = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const rawShape = (over = {}) => ({ index: 0, text: 'one', cx: 2160000, cy: 900000, paragraph: '', previous: ANCHOR, preset: 'rect', fill: null, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });
async function readShapes(shapes, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes' }, 'docx', source);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('read_shapes: textbox { insetsEmu, verticalAlign, paragraphs[] } comes from the STORED package, joined by position; the live fields are untouched', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one', 'two', 'three'] })}</w:body></w:document>`;
  const res = await readShapes([rawShape()], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.equal(res.shapes.length, 1);
  // GH #442 U2 grew the object by `bodyPr` (the stored overflow-like attributes; the fixture's body is a bare noAutofit) and the named `overflow` gap -- the three #441 fields are unchanged
  assert.deepEqual(res.shapes[0].textbox, { insetsEmu: { left: 36000, top: 72000, right: 108000, bottom: 144000 }, verticalAlign: 'center', paragraphs: ['one', 'two', 'three'],
    bodyPr: { vertOverflow: null, horzOverflow: null, wrap: null, autofit: { type: 'noAutofit' } }, overflow: { observable: false, reason: 'no-engine-signal-render-required' } });
  assert.equal(res.shapes[0].text, 'one');
  assert.equal(res.shapes[0].widthEmu, 2160000);
});

test('read_shapes: no package source / a failed read / an unreconciled join -> ONE named gap on every row, the live list still returned', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['DIFFERENT'] })}</w:body></w:document>`;
  const a = await readShapes([rawShape()], null);
  assert.equal(a.shapes[0].textbox, 'UNOBSERVABLE:textbox-stored-read-unavailable:no-broker-package-source');
  const b = await readShapes([rawShape()], { readPackage: async () => ({ ok: false, detail: 'boom' }) });
  assert.equal(b.shapes[0].textbox, 'UNOBSERVABLE:textbox-stored-read-unavailable:boom');
  const c = await readShapes([rawShape()], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.match(c.shapes[0].textbox, /^UNOBSERVABLE:textbox-stored-join-unreconciled:first-paragraph-differs-at-position-0$/);
  assert.equal(c.shapes[0].text, 'one', 'the live list survives a failed join');
  const d = await readShapes([rawShape()], { readPackage: async () => { throw new Error('net'); } });
  assert.match(d.shapes[0].textbox, /^UNOBSERVABLE:textbox-stored-read-unavailable:/);
});

// ---- the live row: the driver's page-side read + the inventory projection -----------------------

const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');
function liveRows(toJson) {
  const drawing = { GetClassType: () => 'shape', GetDocContent: () => ({ GetElement: () => ({ GetText: () => 'one\r\n' }) }), GetWidth: () => 2160000, GetHeight: () => 900000, ToJSON: () => (typeof toJson === 'function' ? toJson() : JSON.stringify(toJson)) };
  const doc = { GetAllShapes: () => [drawing], GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [drawing])][i] };
  const info = {}; readShapesInto(doc, info);
  return info.shapes;
}

test('live row: the inner margins and the anchor come from the ToJSON bodyPr (EMU numbers; absent -> null, never a default; the anchor code becomes a word in the inventory); the placement fields are unaffected', () => {
  const rows = liveRows({ drawingType: 'anchor', positionH: { relativeFrom: 'page', posOffset: 5 }, textBody: { bodyPr: { lIns: 36000, tIns: 0, rIns: 108000, bIns: 144000, anchor: 'ctr', wrap: 'square' } } });
  assert.deepEqual([rows[0].lIns, rows[0].tIns, rows[0].rIns, rows[0].bIns, rows[0].bodyAnchor], [36000, 0, 108000, 144000, 'ctr']);
  assert.equal(rows[0].hRel, 'page');
  const inv = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: rows, charts: [] } });
  const r = inv.document.shapes[0];
  assert.deepEqual([r.lIns, r.tIns, r.bodyAnchor], [36000, 0, 'center']);
  const none = liveRows({ drawingType: 'anchor', textBody: { bodyPr: { anchor: 'b' } } })[0];
  assert.deepEqual([none.lIns, none.tIns, none.rIns, none.bIns, none.bodyAnchor], [null, null, null, null, 'b'], 'not stored = null');
  const noBody = liveRows({ drawingType: 'anchor' })[0];
  assert.deepEqual([noBody.lIns, noBody.bodyAnchor], [null, null]);
});

test('live row: an unparseable ToJSON marks the layout fields UNOBSERVABLE (named), a nested key outside bodyPr does not leak in when a bodyPr exists', () => {
  const bad = liveRows(() => { throw new Error('nope'); })[0];
  assert.match(String(bad.lIns), /^UNOBSERVABLE:/);
  assert.match(String(bad.bodyAnchor), /^UNOBSERVABLE:/);
  const scoped = liveRows({ drawingType: 'anchor', other: { lIns: 1, anchor: 'inside' }, textBody: { bodyPr: { lIns: 7 } } })[0];
  assert.deepEqual([scoped.lIns, scoped.bodyAnchor], [7, null], 'searched under bodyPr only');
});

// ---- (C) GH #441 U-AF2: autofit on set_textbox_layout --------------------------------------------

test('plan: autofit alone, each of the three names; combined with insets/verticalAlign; unknown name / extra field refused; at-least-one now includes autofit', () => {
  for (const name of ['none', 'shrinkText', 'resizeShape']) {
    const op = plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: name });
    assert.equal(op.autofit, name); assert.equal(op.insetsEmu, undefined); assert.equal(op.verticalAlign, undefined);
  }
  const combined = plan({ ...STEP, autofit: 'shrinkText' });
  assert.deepEqual(combined.insetsEmu, { left: 36000, top: 72000, right: 108000, bottom: 144000 });
  assert.equal(combined.verticalAlign, 'center'); assert.equal(combined.autofit, 'shrinkText');
  const no = over => { const r = se.plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, ...over }, 0); assert.equal(r.ok, false, JSON.stringify(over)); return r.detail; };
  assert.match(no({ autofit: 'normAutofit' }), /autofit must be one of/, 'the OOXML name, not the product one');
  assert.match(no({ autofit: 'SHRINKTEXT' }), /autofit must be one of/);
  assert.match(no({}), /at least one of insetsEmu \/ verticalAlign \/ autofit/);
  no({ autofit: 'none', extra: 1 });
});

const AUTOFIT_GATE = { lineEndsWriteBridge: true }; // never implies the autofit gate -- a NEG control for the two-gate independence below
const autofitOp = (extra = {}) => plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: 'shrinkText', ...extra });

test('classify / resolve: an autofit request FAIL_CLOSED / named-ambiguity off the proven runtime; the lineEnds gate does NOT imply it (two independent gates); insets/verticalAlign-only requests are completely unaffected', () => {
  const op = autofitOp();
  const primaryUnproven = obs([shapeRow(ANCHOR, withLayout())]).primary;
  const c1 = se.classify(primaryUnproven, op);
  assert.equal(c1.state, 'FAIL_CLOSED'); assert.equal(c1.evidence.reason, 'shape-textbox-autofit-write-runtime-not-proven');
  const r1 = se.resolve(primaryUnproven, op.selector, { operation: op });
  assert.equal(r1.ok, false); assert.equal(r1.ambiguity, 'SHAPE_TEXTBOX_AUTOFIT_WRITE_RUNTIME_NOT_PROVEN');
  // the lineEnds gate alone does NOT prove autofit -- two independent Bridge capabilities, two independent gate keys
  const primaryWrongGate = { ...primaryUnproven, internalGate: AUTOFIT_GATE };
  assert.equal(se.classify(primaryWrongGate, op).evidence.reason, 'shape-textbox-autofit-write-runtime-not-proven');
  const primaryProven = { ...primaryUnproven, internalGate: { textboxAutofitWriteBridge: true } };
  assert.notEqual(se.classify(primaryProven, op).state, 'FAIL_CLOSED');
  // insets-only / verticalAlign-only requests never touch this gate at all, proven runtime or not
  const insetsOnly = plan(STEP);
  assert.equal(se.classify(primaryUnproven, insetsOnly).state, 'SATISFIED');
  assert.equal(se.resolve(primaryUnproven, insetsOnly.selector, { operation: insetsOnly }).ok, true);
});

test('classify: autofit is NEVER satisfied via the live insets/verticalAlign comparison alone, even when both already match exactly -- only the pre-dispatch hold or a dispatched write can prove it', () => {
  const primaryProven = { ...obs([shapeRow(ANCHOR, withLayout())]).primary, internalGate: { textboxAutofitWriteBridge: true } };
  const mixed = plan({ ...STEP, autofit: 'shrinkText' }); // insets AND verticalAlign already match withLayout()'s defaults
  assert.equal(se.classify(primaryProven, mixed).state, 'APPLY', 'autofit present -> never SATISFIED via the live compare, regardless of the other fields');
  assert.equal(se.classify(primaryProven, plan(STEP)).state, 'SATISFIED', 'NEG: the SAME insets/align, no autofit -> SATISFIED as before');
});

test('lower(): meta.bridgeTextboxAutofitWrite + meta.autofit are set ONLY for an autofit request; insets/verticalAlign alone never set them', () => {
  const lowered = se.lower(autofitOp(), sel);
  assert.equal(lowered.meta.bridgeTextboxAutofitWrite, true); assert.equal(lowered.meta.autofit, 'shrinkText');
  const insetsOnly = se.lower(plan(STEP), sel);
  assert.equal(insetsOnly.meta.bridgeTextboxAutofitWrite, undefined); assert.equal(insetsOnly.meta.autofit, undefined);
});

// ---- (C) the callCommand body: the word /17 Bridge call ------------------------------------------

/** a scripted text box with setTextFitType/getTextFitType (the autofit Bridge handler's own target), independent of shapeObj's bodyPr simulation above. */
function autofitShapeObj(calls, { initial = null } = {}) {
  const state = { v: initial };
  return { GetClassType: () => 'shape', setTextFitType: v => { calls.push(`setTextFitType(${v})`); state.v = v; }, getTextFitType: () => state.v };
}
/** injects a fake `__eoGh441Af2TextboxAutofitWrite` global for the duration of `impl()`, the SAME
 * scope-resolution discipline withLineEndsBridge (gh443-docx-line-connector.test.cjs) already
 * uses for its own Bridge global. */
function withAutofitBridge(fn, impl) {
  const had = Object.prototype.hasOwnProperty.call(global, '__eoGh441Af2TextboxAutofitWrite'); const prev = global.__eoGh441Af2TextboxAutofitWrite;
  global.__eoGh441Af2TextboxAutofitWrite = fn;
  try { return impl(); } finally { if (had) global.__eoGh441Af2TextboxAutofitWrite = prev; else delete global.__eoGh441Af2TextboxAutofitWrite; }
}

test('body (autofit): no __eoGh441Af2TextboxAutofitWrite defined -- NAMED refusal, the setter is never called directly (the direct-internal-guard path), insets/verticalAlign are unaffected by its absence', () => {
  const calls = [];
  assert.deepEqual(run(body(autofitOp()), apiWith(autofitShapeObj(calls))), { ok: false, reason: 'no-textbox-autofit-write-bridge' });
  assert.deepEqual(calls, []);
});

test('body (autofit): the Bridge gate/write refusal reason is forwarded as-is', () => {
  const r = withAutofitBridge(() => ({ ok: false, stage: 'bridge-write-gate', reason: 'CAPABILITY_MISSING', mutation: 'NONE' }), () => run(body(autofitOp()), apiWith(autofitShapeObj([]))));
  assert.deepEqual(r, { ok: false, reason: 'CAPABILITY_MISSING' });
});

test('body (autofit): happy path, each of the three names -- __eoGh441Af2TextboxAutofitWrite is called with afterParagraph/ordinal (re-resolved, never a cached shape reference) + autofit (the product name, unmapped -- the Bridge handler owns the AscFormat lookup)', () => {
  for (const name of ['none', 'shrinkText', 'resizeShape']) {
    let seen = null;
    const r = withAutofitBridge(fields => { seen = fields; return { ok: true, autofit: fields.autofit }; }, () => run(body(plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: name })), apiWith(autofitShapeObj([]))));
    assert.deepEqual(r, { ok: true });
    assert.deepEqual(seen, { afterParagraph: ANCHOR, ordinal: 1, autofit: name });
  }
});

test('body (autofit): an autofit-ONLY request never calls readLayout()\'s checks -- a shape with NO readable bodyPr at all (noBodyPr) still succeeds', () => {
  const calls = [];
  const sh = Object.assign(shapeObj(calls, { noBodyPr: true }), autofitShapeObj([]));
  const r = withAutofitBridge(() => ({ ok: true, autofit: 'none' }), () => run(body(autofitOp({ autofit: 'none' })), apiWith(sh)));
  assert.deepEqual(r, { ok: true }, 'the layout-unreadable-live / layout-not-applied-live checks never run for this request');
});

test('body: a COMBINED call (insets + autofit) applies SetPaddings BEFORE calling the Bridge for autofit', () => {
  const calls = []; const order = [];
  const sh = Object.assign(shapeObj(calls), autofitShapeObj([]));
  const originalSetPaddings = sh.SetPaddings; sh.SetPaddings = (...a) => { order.push('setpaddings'); return originalSetPaddings(...a); };
  const r = withAutofitBridge(() => { order.push('bridge'); return { ok: true, autofit: 'resizeShape' }; }, () => run(body(plan({ ...STEP, verticalAlign: undefined, autofit: 'resizeShape' })), apiWith(sh)));
  assert.deepEqual(r, { ok: true });
  assert.deepEqual(order, ['setpaddings', 'bridge'], 'the colour/layout write happens strictly before the Bridge call, the SAME ordering set_shape_line uses for stroke+headEnd');
});

// ---- schema / registration (autofit) --------------------------------------------------------------

test('schema: autofit joins the published step schema (none/shrinkText/resizeShape); an OOXML name / an extra field are refused pre-dispatch; autofit alone satisfies at-least-one', () => {
  const problem = s => check(D.DOCX_STEP_SCHEMAS.set_textbox_layout, s, 'step');
  for (const name of ['none', 'shrinkText', 'resizeShape']) assert.equal(problem({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: name }), null, name);
  assert.notEqual(problem({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: 'noAutofit' }), null);
  assert.equal(D.DOCX_CONSTRAINTS.set_textbox_layout({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: 'none' }, 0), null);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit: 'shrinkText' }] } }).ok, true);
});

// ---- (D) storedTextboxAutofitByAnchor / storedTextboxAutofitVerify -------------------------------

test('storedTextboxAutofitByAnchor: 1-based ordinal, keyed by "anchorText\\u0000ordinal"; ambiguous anchor / broken chain -> the key is simply absent, never a guess', () => {
  const doc = `<w:document><w:body>${wsp({ body: '<wps:bodyPr><a:noAutofit/></wps:bodyPr>', paras: ['A1'] })}${wsp({ body: '<wps:bodyPr><a:spAutoFit/></wps:bodyPr>', paras: ['B1'] })}</w:body></w:document>`;
  // wsp() builds its OWN anchor-less paragraph + a holder paragraph in one go, so these two text
  // boxes are not CONSECUTIVE slots after one shared anchor -- build the anchor chain directly.
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  // a REAL text box always carries its own wps:txbx (LIVE-verified: the production host #ref -- the real
  // engine's wps:cNvSpPr is NEVER marked txBox="1" either way; wps:txbx presence is the only
  // structural signal that distinguishes a genuine text box from a plain shape)
  const holderP = body => `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wps:txbx>${body}</wps:wsp></w:drawing></w:r></w:p>`;
  const chain = `<w:document><w:body>${anchorP('A1')}${holderP('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')}${anchorP('A2')}${holderP('<wps:bodyPr><a:spAutoFit/></wps:bodyPr>')}${holderP('<wps:bodyPr><a:normAutofit fontScale="92000"/></wps:bodyPr>')}</w:body></w:document>`;
  const rows = tb.storedTextboxAutofitByAnchor(chain);
  assert.deepEqual(rows['A1\u00001'], { type: 'noAutofit' });
  assert.deepEqual(rows['A2\u00001'], { type: 'spAutoFit' });
  assert.deepEqual(rows['A2\u00002'], { type: 'normAutofit', fontScale: 92000, lnSpcReduction: null });
  assert.equal('A1\u00002' in rows, false, 'no second slot after A1');
  const dup = `<w:document><w:body>${anchorP('dup')}${anchorP('dup')}${holderP('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')}</w:body></w:document>`;
  assert.equal(Object.keys(tb.storedTextboxAutofitByAnchor(dup)).length, 0, 'ambiguous anchor -- no key at all, never a guess');
});

test('storedTextboxAutofitByAnchor: a text box WITH its own stored content (wps:txbx > w:txbxContent > w:p > w:r > w:t) is still found -- the the production host LIVE regression (internal tracker, #ref): a slot carrying its own nested <w:p>/<w:t> used to break the paragraph split and leak its own text into the outer slot text, so every text-bearing box vanished from the map while a no-text one (the family\'s own NOT_TEXTBOX fixture) survived', () => {
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const textHolderP = (body, innerText) => `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr txBox="1"/><wps:txbx><w:txbxContent><w:p><w:r><w:t>${innerText}</w:t></w:r></w:p></w:txbxContent></wps:txbx>${body}</wps:wsp></w:drawing></w:r></w:p>`;
  const noTextHolderP = body => `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr txBox="1"/>${body}</wps:wsp></w:drawing></w:r></w:p>`;
  const doc = `<w:document><w:body>${anchorP('T1')}${textHolderP('<wps:bodyPr><a:spAutoFit/></wps:bodyPr>', 'the box own text')}${anchorP('T2')}${noTextHolderP('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')}</w:body></w:document>`;
  const rows = tb.storedTextboxAutofitByAnchor(doc);
  assert.deepEqual(rows['T1\u00001'], { type: 'spAutoFit' }, 'the text-bearing box must still be reached');
  assert.equal(rows['T2\u00001'], tb.NOT_A_TEXTBOX, 'the no-txbx slot is CONFIRMED not a text box (see the dedicated not-a-textbox test below)');
  // the mc:AlternateContent wrapper (a Choice carrying the real wps:wsp + a legacy VML Fallback,
  // the SAME shape Word/DS adds for compatibility): the Fallback's OWN v:textbox > w:txbxContent >
  // w:p is a SECOND nested paragraph, outside any w:drawing span -- the wider swallow must take it too
  const acHolderP = (body, innerText) => `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:cNvSpPr txBox="1"/><wps:txbx><w:txbxContent><w:p><w:r><w:t>${innerText}</w:t></w:r></w:p></w:txbxContent></wps:txbx>${body}</wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>${innerText}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
  const acDoc = `<w:document><w:body>${anchorP('AC1')}${acHolderP('<wps:bodyPr><a:normAutofit fontScale="80000" lnSpcReduction="15000"/></wps:bodyPr>', 'ac box text')}${anchorP('AC2')}${noTextHolderP('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')}</w:body></w:document>`;
  const acRows = tb.storedTextboxAutofitByAnchor(acDoc);
  assert.deepEqual(acRows['AC1\u00001'], { type: 'normAutofit', fontScale: 80000, lnSpcReduction: 15000 }, 'the mc:AlternateContent-wrapped text-bearing box must still be reached');
  assert.equal(acRows['AC2\u00001'], tb.NOT_A_TEXTBOX);
});

test('storedTextboxAutofitByAnchor: a wps:wsp with NO wps:txbx child (not a text box) resolves the NOT_A_TEXTBOX sentinel, never a coincidentally-matching bodyPr value -- the the production host LIVE finding (internal tracker, #ref): a plain shape\'s bodyPr defaults to noAutofit, the SAME wantType a none-request resolves to; LIVE-verified against the REAL saved package (both the genuine text box and the non-text-box shape carry an EMPTY wps:cNvSpPr -- txBox="1" is never actually written by the engine, so wps:txbx presence is the only usable signal). SECOND FIX: `undefined` was indistinguishable from "the chain does not resolve at all", so a non-textbox write still fell through to the live Bridge call and WROTE before failing on the post-save stored-verify -- the sentinel lets a caller refuse pre-dispatch instead.', () => {
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const notTextboxHolder = `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></w:drawing></w:r></w:p>`;
  const realBoxHolder = `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>real</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr><a:normAutofit fontScale="80000"/></wps:bodyPr></wps:wsp></w:drawing></w:r></w:p>`;
  const doc = `<w:document><w:body>${anchorP('MIXED')}${notTextboxHolder}${realBoxHolder}</w:body></w:document>`;
  const rows = tb.storedTextboxAutofitByAnchor(doc);
  assert.equal(rows['MIXED\u00001'], tb.NOT_A_TEXTBOX, 'coincidentally noAutofit-shaped bodyPr on a NON-text-box must resolve the sentinel, never look like a real stored value');
  assert.deepEqual(rows['MIXED\u00002'], { type: 'normAutofit', fontScale: 80000, lnSpcReduction: null }, 'the ordinal walk still counts PAST the non-textbox slot, matching the LIVE walk exactly');
});

test('storedTextboxAutofitByAnchor: an UNRESOLVED chain (unknown anchor) is still plain `undefined`, distinct from the NOT_A_TEXTBOX sentinel -- never a guess either way', () => {
  const doc = `<w:document><w:body>${(t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`)('SOME_ANCHOR')}</w:body></w:document>`;
  const rows = tb.storedTextboxAutofitByAnchor(doc);
  assert.equal(rows['DOES_NOT_EXIST\u00001'], undefined);
  assert.notEqual(undefined, tb.NOT_A_TEXTBOX, 'the two absent-value shapes must never be confusable');
});

test('storedTextboxAutofitVerify: VERIFIED when the target type matches and every OTHER key is byte-identical; MISMATCH when the type differs or another key moved; NOT_MEASURED when either reader failed', () => {
  const before = { 'A1\u00001': { type: 'spAutoFit' }, 'A2\u00001': { type: 'noAutofit' } };
  const afterOk = { 'A1\u00001': { type: 'noAutofit' }, 'A2\u00001': { type: 'noAutofit' } };
  const r1 = tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, before, afterOk);
  assert.equal(r1.status, 'VERIFIED'); assert.deepEqual(r1.stored, { autofit: { type: 'noAutofit' } });
  const afterWrongType = { 'A1\u00001': { type: 'spAutoFit' }, 'A2\u00001': { type: 'noAutofit' } };
  assert.equal(tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, before, afterWrongType).status, 'MISMATCH');
  const afterWitnessMoved = { 'A1\u00001': { type: 'noAutofit' }, 'A2\u00001': { type: 'spAutoFit' } };
  const r3 = tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, before, afterWitnessMoved);
  assert.equal(r3.status, 'MISMATCH'); assert.ok(r3.mismatches.some(m => m.part === 'other-row:A2\u00001'));
  const afterMissingTarget = { 'A2\u00001': { type: 'noAutofit' } };
  const r4 = tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, before, afterMissingTarget);
  assert.equal(r4.status, 'MISMATCH'); assert.equal(r4.mismatches[0].part, 'target-row');
  assert.equal(tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, null, afterOk).status, 'NOT_MEASURED');
  assert.equal(tb.storedTextboxAutofitVerify({ afterParagraph: 'A1', ordinal: 1, autofit: 'none' }, before, undefined).status, 'NOT_MEASURED');
});

// ---- (D) resolveStoredTextboxAutofitSteps + classify SATISFIED (the no-op retry hold) -------------

const chainDoc = (...holders) => {
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  // a REAL text box always carries its own wps:txbx (LIVE-verified against the actual saved
  // package, internal tracker) -- these fixtures represent GENUINE text boxes, so they carry
  // one; the dedicated not-a-textbox test below uses a holder WITHOUT it on purpose.
  const holderP = b => `<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wps:txbx>${b}</wps:wsp></w:drawing></w:r></w:p>`;
  return `<w:document><w:body>${anchorP(ANCHOR)}${holders.map(holderP).join('')}</w:body></w:document>`;
};
const pkgWith = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const autofitStep = (autofit, extra = {}) => ({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, autofit, ...extra });
const taskOf = (...steps) => ({ id: 't', steps });
const holdAF = (t, bytes) => D.resolveStoredTextboxAutofitSteps(t, bytes);

test('resolveStoredTextboxAutofitSteps: the stored type already matches the request -> marked; the marked step plans with storedTextboxAutofitHolds', () => {
  const bytes = pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>'));
  const t = taskOf(autofitStep('none'));
  const out = holdAF(t, bytes);
  assert.notEqual(out, t); assert.equal(out.steps[0].storedTextboxAutofitHold, true);
  assert.equal(se.plan(out.steps[0], 0).operation.storedTextboxAutofitHolds, true);
  assert.equal('storedTextboxAutofitHolds' in se.plan(t.steps[0], 0).operation, false, 'NEG: an unmarked step carries nothing');
});

test('resolveStoredTextboxAutofitSteps: a RETRY (the SAME before-package asked twice, two unrelated task objects) marks both -- no state leaks between calls', () => {
  const bytes = pkgWith(chainDoc('<wps:bodyPr><a:spAutoFit/></wps:bodyPr>'));
  assert.equal(holdAF(taskOf(autofitStep('resizeShape')), bytes).steps[0].storedTextboxAutofitHold, true);
  assert.equal(holdAF(taskOf(autofitStep('resizeShape')), bytes).steps[0].storedTextboxAutofitHold, true);
});

test('resolveStoredTextboxAutofitSteps NEG: any difference / any doubt leaves the SAME task object (the ordinary APPLY path)', () => {
  const same = (t, bytes, why) => assert.equal(holdAF(t, bytes), t, why);
  same(taskOf(autofitStep('shrinkText')), pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')), 'stored noAutofit, request shrinkText');
  same(taskOf(autofitStep('none')), null, 'no before-package');
  same(taskOf(autofitStep('none')), Buffer.from('not a zip'), 'unreadable package');
  same(taskOf({ intent: 'set_textbox_layout', selector: { afterParagraph: 'nope' }, autofit: 'none' }), pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')), 'anchor not found -- broken chain');
  same(taskOf(autofitStep('none', { insetsEmu: { left: 0, top: 0, right: 0, bottom: 0 } })), pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')), 'a MIXED step (insets + autofit) is never eligible, even if autofit already matches');
  same(taskOf({ intent: 'format_text', text: 'x' }), pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>')), 'another intent');
});

test('resolveStoredTextboxAutofitSteps: only the step that holds is marked in a multi-step task; a REAL change is left untouched -> APPLY', () => {
  const bytes = pkgWith(chainDoc('<wps:bodyPr><a:noAutofit/></wps:bodyPr>'));
  const t = taskOf(autofitStep('none'), autofitStep('shrinkText'));
  const out = holdAF(t, bytes);
  assert.deepEqual(out.steps.map(s => s.storedTextboxAutofitHold === true), [true, false]);
});

test('resolveStoredTextboxAutofitSteps: a NOT-a-textbox shape (no wps:txbx) whose bodyPr coincidentally already matches the requested type is NEVER marked for the SATISFIED hold -- it is marked for a PRE_DISPATCH refusal instead (internal tracker, #ref -> #ref second fix): the LIVE Bridge handler\'s own not-a-textbox check never actually discriminates (every wps:wsp has setTextFitType/getTextFitType), so without this the write still happened and only failed AFTER the fact', () => {
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const notTextboxHolder = '<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></w:drawing></w:r></w:p>';
  const doc = `<w:document><w:body>${anchorP(ANCHOR)}${notTextboxHolder}</w:body></w:document>`;
  const bytes = pkgWith(doc);
  const t = taskOf(autofitStep('none')); // requests noAutofit -- the SAME value the shape's own bodyPr already (coincidentally) carries
  const out = holdAF(t, bytes);
  assert.notEqual(out, t, 'a new task object is returned -- the step IS marked');
  assert.equal(out.steps[0].storedTextboxAutofitNotATextbox, true);
  assert.equal(out.steps[0].storedTextboxAutofitHold, undefined, 'never BOTH flags on the same step');
  const planned = se.plan(out.steps[0], 0);
  assert.equal(planned.ok, true);
  assert.equal(planned.operation.storedTextboxAutofitNotATextboxes, true);
  const c = se.classify({}, planned.operation);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'shape-textbox-autofit-not-a-textbox');
});

test('resolveStoredTextboxAutofitSteps: a NOT-a-textbox shape whose bodyPr does NOT coincidentally match is marked the SAME way -- the refusal is about the SHAPE, never about whether the value happened to match', () => {
  const anchorP = t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const notTextboxHolder = '<w:p><w:r><w:drawing><wps:wsp><wps:cNvSpPr/><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></w:drawing></w:r></w:p>';
  const doc = `<w:document><w:body>${anchorP(ANCHOR)}${notTextboxHolder}</w:body></w:document>`;
  const bytes = pkgWith(doc);
  const t = taskOf(autofitStep('resizeShape')); // requests spAutoFit -- does NOT match the stored noAutofit
  const out = holdAF(t, bytes);
  assert.equal(out.steps[0].storedTextboxAutofitNotATextbox, true);
});

test('the marker is INTERNAL: a caller\'s request carrying it is refused before any dispatch; plan() accepts it only as true beside a SOLE autofit request', () => {
  const v = D.validateDocxWriteRequest({ fileId: '1', task: taskOf(autofitStep('none', { storedTextboxAutofitHold: true })) });
  assert.equal(v.ok, false, JSON.stringify(v).slice(0, 200));
  assert.equal(se.plan(autofitStep('none', { storedTextboxAutofitHold: false }), 0).ok, false);
  assert.equal(se.plan({ intent: 'set_textbox_layout', selector: { afterParagraph: ANCHOR }, insetsEmu: { left: 0, top: 0, right: 0, bottom: 0 }, storedTextboxAutofitHold: true }, 0).ok, false, 'internal flag with no autofit at all is refused');
  assert.equal(se.plan({ ...STEP, autofit: 'none', storedTextboxAutofitHold: true }, 0).ok, false, 'internal flag beside insets+autofit together is refused');
});

test('classify: storedTextboxAutofitHolds + a sole-autofit op -> SATISFIED (stored proof), WITHOUT needing the runtime Bridge gate; unmarked -> APPLY (never satisfied via the live compare)', () => {
  const marked = se.plan(autofitStep('none', { storedTextboxAutofitHold: true }), 0).operation;
  const primaryNoGate = obs([shapeRow(ANCHOR, withLayout())]).primary; // no internalGate at all
  const s = se.classify(primaryNoGate, marked);
  assert.equal(s.state, 'SATISFIED'); assert.equal(s.evidence.proof, 'stored-before-package-holds-the-requested-autofit');
  const plain = se.plan(autofitStep('none'), 0).operation;
  assert.equal(se.classify(primaryNoGate, plain).state, 'FAIL_CLOSED', 'unmarked + unproven runtime -> the gate fires first');
});

test('classify: a mixed op (insets + autofit) is never granted SATISFIED even if the internal flag were (incorrectly) forced true -- the single-field guard, not just the flag', () => {
  const mixed = se.plan({ ...STEP, autofit: 'none' }, 0).operation;
  const forced = { ...mixed, storedTextboxAutofitHolds: true };
  const primaryNoGate = obs([shapeRow(ANCHOR, withLayout())]).primary;
  assert.notEqual(se.classify(primaryNoGate, forced).state, 'SATISFIED');
});
