'use strict';

/**
 * internal tracker (offline): the STRUCTURED image id. read_images returns, per image, `imageId` = the STORED wp:docPr@id + the part label (`body#4`, `header:0:default#1`) and, beside the rows, `imageIdRead.anchor` (a fingerprint of the id
 * map of that document state); every image write intent (set_image_size / position / wrap / wrap_distances, delete_image, replace_image, set_z_order kind:image) accepts the SAME id as `selector.imageId` (+ optional `idAnchor`) beside the
 * unchanged { index } / { paragraph, ordinal } selectors. LIVE-measured premises (the 7cc5eb0d probe, prod, uimgid-probe-live.json): the stored id is unique across parts and within a part, stable across a no-op save / resize / delete of
 * ANOTHER image, but an image inserted BEFORE it renumbers the later ones -- hence the anchor; the live <-> stored join is (part, n-th image of the part), the extents agree within rounding (+-2 EMU confirmation, not the key).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const X = require('../../src/adapters/docx/image-id-xml.cjs');
const image = require('../../src/adapters/docx/families/image.cjs');
const zorder = require('../../src/adapters/docx/families/z-order.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const W = require('../../src/server/write-tools.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

// ---- the stored fixture ----------------------------------------------------------------------------------------------------------------------------------------------------------

const dr = (kind, id, cx, cy, inner = '<pic:pic/>', name = `Picture ${id}`) => `<w:drawing><wp:${kind}><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"/><a:graphic><a:graphicData>${inner}</a:graphicData></a:graphic></wp:${kind}></w:drawing>`;
const sectPr = '<w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/></w:sectPr>';
const DOC = `<w:document><w:body><w:p>${dr('inline', 3, 800000, 300000)}</w:p><w:p>${dr('anchor', 9, 111, 222, '<wps:wsp/>')}</w:p><w:p>${dr('anchor', 4, 650000, 400000)}</w:p><w:p>${dr('inline', 7, 50, 60, '<wpg:wgp><pic:pic/></wpg:wgp>')}</w:p>${sectPr}</w:body></w:document>`;
const RELS = '<Relationships><Relationship Id="rH" Type="x" Target="header1.xml"/><Relationship Id="rF" Type="x" Target="footer1.xml"/></Relationships>';
const HDR = `<w:hdr><w:p>${dr('inline', 1, 1371600, 457200)}</w:p></w:hdr>`;
const FTR = `<w:ftr><w:p>${dr('inline', 2, 914400, 342900)}</w:p></w:ftr>`;
const partsOf = (over = {}) => ({ 'word/document.xml': DOC, 'word/_rels/document.xml.rels': RELS, 'word/header1.xml': HDR, 'word/footer1.xml': FTR, ...over });
const storedOf = (over) => { const p = partsOf(over); return X.storedImageParts(p['word/document.xml'], p['word/_rels/document.xml.rels'], n => (n in p ? p[n] : null)); };

test('stored reader: ONLY images (a shape / a group is filtered by its first marker), top-level, document order, by the part LABEL read_images uses; an mc:Fallback and a nested drawing never double-count', () => {
  const S = storedOf();
  assert.deepEqual(Object.keys(S.parts).sort(), ['body', 'footer:0:default', 'header:0:default']);
  assert.deepEqual(S.parts.body.map(d => [d.id, d.cx, d.cy]), [['3', 800000, 300000], ['4', 650000, 400000]], 'the shape (id 9) and the group (id 7) are not images');
  assert.deepEqual(S.parts['header:0:default'].map(d => d.id), ['1']); assert.deepEqual(S.parts['footer:0:default'].map(d => d.id), ['2']);
  const nested = `<w:p><w:drawing><wp:anchor><wp:extent cx="9" cy="9"/><wp:docPr id="20" name="box"/><a:graphic><a:graphicData><wps:wsp><w:txbxContent>${dr('inline', 21, 5, 5)}</w:txbxContent></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:p>`;
  assert.deepEqual(X.topLevelDrawings(`<w:body>${nested}${dr('inline', 22, 7, 8)}</w:body>`).map(d => [d.id, d.family]), [['20', 'other'], ['22', 'image']], 'the drawing nested in a text box is not top-level');
  assert.deepEqual(X.topLevelDrawings(`<w:body><mc:AlternateContent><mc:Choice>${dr('inline', 30, 1, 2)}</mc:Choice><mc:Fallback>${dr('inline', 31, 1, 2)}</mc:Fallback></mc:AlternateContent></w:body>`).map(d => d.id), ['30'], 'the Fallback twin is cut out');
  assert.deepEqual(X.storedImageParts('', RELS, () => null), { parts: null, reason: 'document-xml-unreadable' });
  const noRels = X.storedImageParts(DOC, undefined, () => null); assert.deepEqual(Object.keys(noRels.parts), ['body']); assert.equal(noRels.hfUnmapped, true);
  assert.equal(storedOf({ 'word/header1.xml': undefined }).parts['header:0:default'], null, 'an unreadable part is null, never an empty list');
});
test('anchor: changes when an image is added / removed / renumbered / resized, stays when nothing of the id map moved; the id string and its parser round-trip', () => {
  const a0 = X.anchorOf(storedOf().parts); assert.match(a0, /^[0-9a-f]{16}$/); assert.equal(X.anchorOf(storedOf().parts), a0);
  const doc2 = DOC.replace(dr('inline', 3, 800000, 300000), dr('inline', 3, 800000, 300000) + dr('inline', 5, 10, 10)); assert.notEqual(X.anchorOf(storedOf({ 'word/document.xml': doc2 }).parts), a0, 'an inserted image');
  assert.notEqual(X.anchorOf(storedOf({ 'word/document.xml': DOC.replace('id="4"', 'id="5"') }).parts), a0, 'a renumbered id'); assert.notEqual(X.anchorOf(storedOf({ 'word/document.xml': DOC.replace('cx="650000"', 'cx="650001"') }).parts), a0, 'a resized image');
  assert.equal(X.anchorOf(storedOf({ 'word/document.xml': DOC.replace('name="Picture 4"', 'name="X"') }).parts), a0, 'a name change is not an id-map change');
  assert.equal(X.imageIdOf('header:0:default', '1'), 'header:0:default#1'); assert.deepEqual(X.parseImageId('header:1:title#12'), { part: 'header:1:title', id: '12' }); assert.deepEqual(X.parseImageId('body#4'), { part: 'body', id: '4' });
  for (const bad of ['', 'body', 'body#', 'body#x', '#4', 'sidebar#1', 'header:0#1', 'header:0:odd#1', 'body#4 ', null, 4]) assert.equal(X.parseImageId(bad), null, String(bad));
  assert.equal(new RegExp(X.ID_SCHEMA_PATTERN).test('header:0:default#1'), true); assert.equal(new RegExp(X.ID_SCHEMA_PATTERN).test('header:0:odd#1'), false);
});

// ---- the READ side: attachImageIds ---------------------------------------------------------------------------------------------------------------------------------------------

const row = (index, part, w, h) => ({ index, part, widthEmu: w, heightEmu: h, paragraph: `p${index}` });
const LIVE = [row(0, 'header:0:default', 1371600, 457200), row(1, 'footer:0:default', 914400, 342900), row(2, 'body', 799999, 299999.00000000006), row(3, 'body', 649998, 399999)];
test('attach: (part, n-th row of the part) joins the live row to the stored id, the extent confirms within +-2 EMU (the measured live rounding); every row of a part that cannot be joined gets a NAMED gap, never a guess', () => {
  const r = X.attachImageIds(LIVE, storedOf());
  assert.deepEqual(r.rows.map(x => x.imageId), ['header:0:default#1', 'footer:0:default#2', 'body#3', 'body#4']); assert.deepEqual([r.reconciled, r.reason, r.count], [true, null, 4]); assert.match(r.anchor, /^[0-9a-f]{16}$/);
  assert.equal(r.rows.every(x => !('imageIdGap' in x)), true); assert.equal(LIVE[2].imageId, undefined, 'the input rows are not mutated');
  const off = X.attachImageIds([row(0, 'body', 800003, 300000), row(1, 'body', 650000, 400000)], storedOf()); assert.equal(off.rows[0].imageId, null); assert.equal(off.rows[0].imageIdGap, 'image-id-extent-differs:body#0'); assert.equal(off.rows[1].imageId, 'body#4', 'the other row of the part still joins'); assert.equal(off.reconciled, false);
  assert.equal(X.attachImageIds([row(0, 'body', 800002, 300000), row(1, 'body', 650000, 400000)], storedOf()).rows[0].imageId, 'body#3', '+2 is inside the tolerance');
  const cnt = X.attachImageIds([row(0, 'body', 800000, 300000)], storedOf()); assert.equal(cnt.rows[0].imageIdGap, 'image-id-count-differs:body:live=1,stored=2');
  assert.equal(X.attachImageIds([row(0, 'header:1:default', 1, 1)], storedOf()).rows[0].imageIdGap, 'image-id-part-not-in-package:header:1:default');
  assert.equal(X.attachImageIds([row(0, 'header:0:default', 1371600, 457200)], storedOf({ 'word/header1.xml': undefined })).rows[0].imageIdGap, 'image-id-part-unreadable:header:0:default');
  assert.equal(X.attachImageIds([{ ...row(0, 'body', 1, 1), part: 'UNOBSERVABLE:part-docpr-id-unreadable' }], storedOf()).rows[0].imageIdGap, 'image-id-part-unknown');
  const dup = DOC.replace('id="4"', 'id="3"'); assert.equal(X.attachImageIds([row(0, 'body', 800000, 300000), row(1, 'body', 650000, 400000)], storedOf({ 'word/document.xml': dup })).rows[0].imageIdGap, 'image-id-not-unique-in-part:body');
  const none = X.attachImageIds(LIVE, { parts: null, reason: 'no broker' }); assert.deepEqual([none.rows === LIVE, none.reconciled, none.reason, none.anchor], [true, false, 'stored-read-unavailable: no broker', null], 'no stored package: the rows stay EXACTLY as read');
  assert.deepEqual(X.attachImageIds(null, storedOf()).rows, null);
});
const ROW = (i, over = {}) => ({ index: i, part: 'body', descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: `p${i}`, json: null, ...over });
async function project(doc, corePropertiesSource) {
  const store = createStore([{ text: 'Body', props: {} }], { doc }); const d = createFakeDocxDriver(store, {}); await d.open({ fileId: '1' });
  const r = await readOnce(FORMATS.docx, { readLive: (_n, req) => d.readLive(null, req) }, { fileId: '1', operation: 'read_images' }, 'docx', corePropertiesSource);
  assert.equal(r.ok, true, JSON.stringify(r)); return r.result;
}
const zipOf = over => zipParts({ '[Content_Types].xml': 'x', ...Object.fromEntries(Object.entries(partsOf(over)).filter(([, v]) => v !== undefined)) });
const source = bytes => ({ calls: [], readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'broker down' }) });
test('read_images (the full pipeline): rows gain `imageId`, the result gains `imageIdRead` { reconciled, count, anchor }; without a package the rows are byte-identical to before and the record names why; a package read that fails never blinds the live list', async () => {
  const pkg = zipOf();
  const res = await project({ images: [ROW(0, { part: 'header:0:default', cx: 1371600, cy: 457200 }), ROW(1, { cx: 800000, cy: 300000 }), ROW(2, { cx: 650000, cy: 400000 })] }, source(pkg));
  assert.deepEqual(res.images.map(r => r.imageId), ['header:0:default#1', 'body#3', 'body#4']); assert.deepEqual([res.imageIdRead.source, res.imageIdRead.reconciled, res.imageIdRead.count, res.imageIdRead.reason], ['stored-package', true, 3, null]); assert.match(res.imageIdRead.anchor, /^[0-9a-f]{16}$/);
  const bare = await project({ images: [ROW(0)] }, null); assert.equal('imageId' in bare.images[0], false); assert.deepEqual(bare.imageIdRead, { source: 'stored-package', scope: 'every-part', reconciled: false, reason: 'stored-read-unavailable: no broker package source configured', count: 0, anchor: null }, 'a read that never had the package carries no per-row key; the record names why');
  const down = await project({ images: [ROW(0)] }, source(null)); assert.equal(down.images.length, 1); assert.equal('imageId' in down.images[0], false); assert.equal(down.imageIdRead.reconciled, false); assert.match(down.imageIdRead.reason, /stored-read-unavailable: .*broker down/);
  const gap = await project({ images: [ROW(0, { cx: 1, cy: 1 }), ROW(1, { cx: 650000, cy: 400000 })] }, source(pkg)); assert.deepEqual(gap.images.map(r => r.imageId), [null, 'body#4']); assert.equal(gap.images[0].imageIdGap, 'image-id-extent-differs:body#0'); assert.equal(gap.imageIdRead.reconciled, false);
});

// ---- the WRITE side: the planner, the schema ------------------------------------------------------------------------------------------------------------------------------------

const intents = { set_image_size: { widthEmu: 5, heightEmu: 6 }, set_image_position: { horizontal: { relativeTo: 'page', offsetEmu: 100 }, vertical: { relativeTo: 'page', offsetEmu: 100 } }, set_image_wrap: { wrap: 'square' }, set_image_wrap_distances: { distances: { topEmu: 1, bottomEmu: 1, leftEmu: 1, rightEmu: 1 } }, delete_image: {}, replace_image: { source: 'data:image/png;base64,AAAA' } };
test('planner: every image intent takes { imageId [, idAnchor] }; it is EXCLUSIVE with index / paragraph / groupChildIndex / part / ordinal; the old selectors plan byte-identically; z-order kind:image takes it too', () => {
  for (const [intent, extra] of Object.entries(intents)) {
    const p = image.plan({ intent, selector: { imageId: 'header:0:default#1', idAnchor: '0123456789abcdef' }, ...extra }, 0);
    assert.equal(p.ok, true, `${intent}: ${p.detail}`); assert.deepEqual(p.operation.selector, { imageId: 'header:0:default#1', idAnchor: '0123456789abcdef' });
    assert.equal(image.plan({ intent, selector: { imageId: 'body#4', index: 1 }, ...extra }, 0).ok, false, `${intent} + index`); assert.equal(image.plan({ intent, selector: { imageId: 'body#4', paragraph: 'x' }, ...extra }, 0).ok, false);
    assert.match(image.plan({ intent, selector: { imageId: 'body#4', part: 'body' }, ...extra }, 0).detail, /cannot be combined with selector\.part/);
    for (const bad of ['', 'body', 'sidebar#1', 'body#x']) assert.match(image.plan({ intent, selector: { imageId: bad }, ...extra }, 0).detail, /selector\.imageId must be an id read_images returned/, bad);
    assert.match(image.plan({ intent, selector: { imageId: 'body#4', idAnchor: 'xyz' }, ...extra }, 0).detail, /idAnchor must be the 16-hex anchor/);
  }
  assert.deepEqual(image.plan({ intent: 'set_image_size', selector: { index: 2 }, widthEmu: 5, heightEmu: 6 }, 0).operation.selector, { index: 2 }, 'unchanged');
  assert.deepEqual(image.plan({ intent: 'delete_image', selector: { paragraph: 'x' } }, 0).operation.selector, { paragraph: 'x', ordinal: 1 }, 'unchanged');
  assert.match(image.plan({ intent: 'delete_image', selector: {} }, 0).detail, /exactly one of index or paragraph/, 'the old refusal text is untouched');
  const z = zorder.plan({ intent: 'set_z_order', kind: 'image', to: 'front', selector: { imageId: 'body#4' } }, 0); assert.equal(z.ok, true); assert.deepEqual(z.operation.selector, { imageId: 'body#4' });
  assert.equal(zorder.plan({ intent: 'set_z_order', kind: 'image', to: 'front', selector: { imageId: 'body#4', index: 0 } }, 0).ok, false);
});
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
test('schema: imageId / idAnchor validate on the image intents (and z-order kind:image); a malformed one is refused BEFORE dispatch; the internal imageRef is NOT a public field', () => {
  for (const [intent, extra] of Object.entries(intents)) { assert.equal(check({ intent, selector: { imageId: 'body#4' }, ...extra }).ok, true, intent); assert.equal(check({ intent, selector: { imageId: 'header:0:title#12', idAnchor: 'abcdef0123456789' }, ...extra }).ok, true, intent); }
  assert.equal(check({ intent: 'set_z_order', kind: 'image', to: 'back', selector: { imageId: 'body#4' } }).ok, true);
  for (const sel of [{ imageId: 'body' }, { imageId: 'body#4', idAnchor: 'ABC' }, { imageId: 'body#4', index: 1 }, { imageId: 'body#4', imageRef: { part: 'body', nth: 0, count: 1, cx: 1, cy: 1 } }, { imageId: 'x'.repeat(80) }]) {
    const r = check({ intent: 'delete_image', selector: sel }); assert.equal(r.ok, false, JSON.stringify(sel)); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.dispatched, false);
  }
});

// ---- the family: the live row an imageRef names ------------------------------------------------------------------------------------------------------------------------------

const img = (index, part, w, h, over = {}) => ({ index, part, paragraph: `p${index}`, placement: 'inline', widthEmu: w, heightEmu: h, alt: null, title: null, wrap: 'none', paragraphIndex: index, ...over });
const primaryOf = rows => ({ primary: { document: { images: rows, sections: [{}] } } });
// the live list is HEADERS FIRST in the measured run -- the (part, n-th) join does not depend on that order
const ROWS = [img(0, 'header:0:default', 1371600, 457200), img(1, 'body', 799999, 299999.00000000006), img(2, 'body', 649998, 399999), img(3, 'footer:0:default', 914400, 342900)];
const ref = (part, nth, count, cx, cy) => ({ imageId: `${part}#9`, part, nth, count, cx, cy, docPrId: '9', anchor: '0123456789abcdef' });
const withRef = (intent, extra, r) => image.plan({ intent, selector: { imageId: `${r.part}#9`, imageRef: r }, ...extra }, 0).operation;
test('targetRow / classify / resolve: the n-th row of the part is the target, CONFIRMED by the part\'s row count and the extent; a stale or unresolved id is a NAMED fail-closed and nothing is guessed', () => {
  const P = primaryOf(ROWS).primary;
  const t = image.targetRow(P, withRef('set_image_size', { widthEmu: 5, heightEmu: 6 }, ref('body', 1, 2, 650000, 400000))); assert.deepEqual([t.ok, t.row.index], [true, 2], 'body#1 is the SECOND body row (live index 2), not live index 1');
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('header:0:default', 0, 1, 1371600, 457200))).row.index, 0);
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('footer:0:default', 0, 1, 914401, 342902))).row.index, 3, '+-2 EMU');
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('body', 0, 3, 800000, 300000))).reason, 'image-id-stale-part-count', 'an image was inserted / deleted in the part since');
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('body', 0, 2, 600000, 300000))).reason, 'image-id-stale-extent', 'the n-th row is another image now');
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('body', 0, 2, 800000, 300003))).reason, 'image-id-stale-extent', '+3 is outside the tolerance');
  assert.equal(image.targetRow(P, withRef('delete_image', {}, ref('header:1:default', 0, 0, 1, 1))).reason, 'image-id-stale-position');
  assert.equal(image.targetRow(P, image.plan({ intent: 'delete_image', selector: { imageId: 'body#3' } }, 0).operation).reason, 'image-id-not-resolved', 'an id nobody resolved is never guessed');
  const op = withRef('set_image_size', { widthEmu: 5, heightEmu: 6 }, ref('body', 1, 2, 650000, 400000));
  assert.equal(image.classify(P, op).state, 'APPLY'); const res = image.resolve(P, op.selector, { operation: op }); assert.deepEqual([res.ok, res.target.imageIndex], [true, 2]);
  const stale = withRef('set_image_size', { widthEmu: 5, heightEmu: 6 }, ref('body', 1, 3, 650000, 400000)); assert.equal(image.classify(P, stale).state, 'FAIL_CLOSED'); assert.match(image.classify(P, stale).evidence.reason, /image-id-stale-part-count/);
  const del = withRef('delete_image', {}, ref('body', 0, 2, 800000, 300000)); assert.equal(image.classify(P, del).state, 'APPLY'); assert.equal(image.resolve(P, del.selector, { operation: del }).target.imageIndex, 1);
  const z = zorder.plan({ intent: 'set_z_order', kind: 'image', to: 'front', selector: { imageId: 'body#9', imageRef: ref('body', 1, 2, 650000, 400000) } }, 0).operation; assert.equal(zorder.targetRowFor(P, z).row.index, 2);
});

// ---- the handler: resolveImageIdSteps ---------------------------------------------------------------------------------------------------------------------------------------------

const pkg = () => zipOf();
const anchor = () => X.anchorOf(storedOf().parts);
test('resolveImageIdSteps: an id is resolved against the saved package into the internal imageRef; steps without an id are the SAME objects; every refusal is NAMED with its step; no package -> refused, never guessed', () => {
  const plain = { intent: 'set_image_size', selector: { index: 1 }, widthEmu: 1, heightEmu: 1 };
  const t = { id: 't', steps: [plain, { intent: 'delete_image', selector: { imageId: 'body#4', idAnchor: anchor() } }, { intent: 'set_z_order', kind: 'image', to: 'front', selector: { imageId: 'header:0:default#1' } }] };
  const r = D.resolveImageIdSteps(t, pkg()); assert.equal(r.ok, true); assert.equal(r.task.steps[0], plain); assert.equal(t.steps[1].selector.imageRef, undefined, 'the input task is not mutated');
  assert.deepEqual(r.task.steps[1].selector.imageRef, { imageId: 'body#4', part: 'body', nth: 1, count: 2, docPrId: '4', cx: 650000, cy: 400000, anchor: anchor() });
  assert.deepEqual([r.task.steps[2].selector.imageRef.part, r.task.steps[2].selector.imageRef.nth, r.task.steps[2].selector.imageRef.count], ['header:0:default', 0, 1]);
  assert.equal(D.resolveImageIdSteps({ steps: [plain] }, null).task.steps[0], plain, 'a task without an id never needs the package');
  const bad = (sel, re, bytes = pkg()) => { const x = D.resolveImageIdSteps({ steps: [plain, { intent: 'delete_image', selector: sel }] }, bytes); assert.equal(x.ok, false, JSON.stringify(sel)); assert.equal(x.stepIndex, 1); assert.equal(x.intent, 'delete_image'); assert.match(x.reason, re, JSON.stringify(sel)); };
  bad({ imageId: 'body#99' }, /^image-id-unknown:body#99/); bad({ imageId: 'header:3:default#1' }, /^image-id-part-not-in-package:header:3:default/); bad({ imageId: 'body#4', idAnchor: '0000000000000000' }, /^image-id-anchor-stale/);
  bad({ imageId: 'body#4' }, /image-id-needs-the-saved-package/, null); bad({ imageId: 'body#4' }, /image-id-not-unique-in-part:body#4/, zipOf({ 'word/document.xml': DOC.replace('id="3"', 'id="4"') }));
  assert.equal(D.resolveImageIdSteps({ steps: [{ intent: 'delete_image', selector: { imageId: 'header:0:default#1' } }] }, zipOf({ 'word/header1.xml': undefined })).ok, false, 'an unreadable part is refused, named');
  assert.deepEqual([...D.IMAGE_ID_INTENTS].sort(), ['delete_image', 'replace_image', 'set_image_position', 'set_image_size', 'set_image_wrap', 'set_image_wrap_distances', 'set_z_order']);
  assert.equal(typeof W.WRITE_ERRORS.REFUSED_PRE_MUTATION, 'string');
});

// ---- end to end through execute() on the fake driver ---------------------------------------------------------------------------------------------------------------------------

const { createSessionGate } = require('../../src/server/session-gate.cjs');
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
function exec(rows, bytes) {
  const store = createStore([{ text: 'Body', props: {} }], { doc: { images: rows } });
  const run = D.createDocxWriteExecution({ configSource: cfg, gate: createSessionGate(), runtime: { check: () => ({ ok: true }), load: () => ({ ok: false }) }, createDriver: () => createFakeDocxDriver(store, { saveObserver: true }), corePropertiesSource: bytes === undefined ? null : source(bytes) });
  return { store, run };
}
const E_ROWS = () => [ROW(0, { part: 'header:0:default', cx: 1371600, cy: 457200, paragraph: 'HDR' }), ROW(1, { cx: 800000, cy: 300000, paragraph: 'first' }), ROW(2, { cx: 650000, cy: 400000, paragraph: 'second' })];
test('execute(): `set_image_size` by imageId changes EXACTLY the named image (body#4 = the SECOND body image), the others and the header twin stay; an unknown / stale / unanchored-state id is refused PRE_DISPATCH with nothing saved', async () => {
  const bytes = zipOf(); const a = anchor();
  const { store, run } = exec(E_ROWS(), bytes);
  const r = await run({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: { imageId: 'body#4', idAnchor: a }, widthEmu: 777000, heightEmu: 555000 }] } });
  assert.equal(r.ok, true, JSON.stringify(r)); assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  assert.deepEqual(store.durableDoc.images.map(i => [i.cx, i.cy]), [[1371600, 457200], [800000, 300000], [777000, 555000]], 'only the named image moved');
  const wrap = exec(E_ROWS(), bytes); const w = await wrap.run({ fileId: '1', task: { steps: [{ intent: 'set_image_wrap', selector: { imageId: 'header:0:default#1' }, wrap: 'square' }] } });
  assert.equal(w.ok, true, JSON.stringify(w)); assert.deepEqual(wrap.store.durableDoc.images.map(i => i.wrapType), ['square', 'none', 'none'], 'the HEADER image was wrapped, both body images stayed');
  for (const [sel, re] of [[{ imageId: 'body#99' }, /image-id-unknown/], [{ imageId: 'body#4', idAnchor: '0000000000000000' }, /image-id-anchor-stale/]]) {
    const x = exec(E_ROWS(), bytes); const rr = await x.run({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: sel, widthEmu: 1, heightEmu: 1 }] } });
    assert.equal(rr.ok, false); assert.equal(rr.stage, 'PRE_DISPATCH'); assert.equal(rr.code, W.WRITE_ERRORS.REFUSED_PRE_MUTATION); assert.equal(rr.dispatched, false); assert.match(rr.reason, re); assert.equal(x.store.saves, 0, 'nothing saved');
  }
  const none = exec(E_ROWS(), null); const nr = await none.run({ fileId: '1', task: { steps: [{ intent: 'delete_image', selector: { imageId: 'body#4' } }] } });
  assert.equal(nr.ok, false); assert.match(nr.reason, /image-id-needs-the-saved-package/); assert.equal(none.store.saves, 0);
  const stale = exec([E_ROWS()[0], E_ROWS()[1]], bytes); const sr = await stale.run({ fileId: '1', task: { steps: [{ intent: 'delete_image', selector: { imageId: 'body#4' } }] } });
  assert.equal(sr.ok, false, 'the live part holds one body image, the stored one two: the family refuses, named'); assert.equal(stale.store.saves, 0); assert.match(JSON.stringify(sr), /IMAGE_ID_STALE_PART_COUNT|image-id-stale-part-count/i);
  const gone = exec(E_ROWS(), bytes); const gr = await gone.run({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: { imageId: 'body#3' }, widthEmu: 1, heightEmu: 1 }] } }); assert.equal(gr.ok, true); assert.deepEqual(gone.store.durableDoc.images.map(i => [i.cx, i.cy]), [[1371600, 457200], [1, 1], [650000, 400000]], 'body#3 is the FIRST body image');
  const idx = exec(E_ROWS(), bytes); const ir = await idx.run({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: { index: 1 }, widthEmu: 5, heightEmu: 6 }] } });
  assert.equal(ir.ok, true, 'the index selector needs no package and behaves as before'); assert.equal(idx.store.durableDoc.images[1].cx, 5);
});
