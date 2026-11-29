'use strict';

/**
 * GH #466 U1-G4: set_group_position -- the wrap, the anchor position and the frame SIZE of an EXISTING floating drawing group. A SEPARATE intent (the group has no live row, so the row-based shape resolver cannot
 * see it); the target is walked like ungroup_drawing's (anchor paragraph, `ordinal` empty paragraphs each holding exactly one group); the SAVED package is the proof; an unresolvable or INLINE target is refused BEFORE any session.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const gp = require('../../src/adapters/docx/families/group-position.cjs');
const X = require('../../src/adapters/docx/chart-chain-xml.cjs');
const G = require('../../src/adapters/docx/group-position-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const H = { relativeTo: 'margin', offsetEmu: 457200 }; const V = { relativeTo: 'paragraph', offsetEmu: 114300 }; const SIZE = { widthEmu: 3600000, heightEmu: 1800000 };
const step = (afterParagraph, extra = {}) => ({ intent: 'set_group_position', selector: { afterParagraph }, ...extra });
const task = (...steps) => ({ id: 't', steps });

// ---- plan ---------------------------------------------------------------------------------------------------------------------------------------------------------------
test('plan: every field and the combination plan; every malformed shape is a NAMED refusal before any write', () => {
  const ok = (extra) => gp.plan(step('A', extra), 0);
  assert.equal(ok({ wrap: 'square' }).ok, true); assert.equal(ok({ horizontal: H, vertical: V }).ok, true); assert.equal(ok({ size: SIZE }).ok, true);
  assert.deepEqual(ok({ wrap: 'square', horizontal: { relativeTo: 'page', align: 'center' }, size: SIZE }).operation.size, SIZE);
  const bad = (extra, re) => { const r = ok(extra); assert.equal(r.ok, false, JSON.stringify(extra)); assert.match(r.detail, re, JSON.stringify(extra)); };
  bad({}, /needs at least one of wrap \/ horizontal \/ vertical \/ size/);
  bad({ wrap: 'tight' }, /group-wrap-not-measured/);
  bad({ size: { widthEmu: 3600000 } }, /size must be exactly \{ widthEmu, heightEmu \}/); bad({ size: { widthEmu: 0, heightEmu: 1800000 } }, /size must be exactly/); bad({ size: { widthEmu: 3600000, heightEmu: 99999999 } }, /size must be exactly/); bad({ size: { widthEmu: 1500000.5, heightEmu: 1800000 } }, /size must be exactly/);
  bad({ horizontal: { relativeTo: 'paragraph', offsetEmu: 1 } }, /horizontal relativeTo must be one of/); bad({ vertical: { relativeTo: 'margin' } }, /vertical must be exactly/);
  assert.equal(gp.plan({ ...step('A', { wrap: 'square' }), selector: { afterParagraph: 'A', extra: 1 } }, 0).ok, false); assert.equal(gp.plan({ ...step('A', { wrap: 'square' }), color: 'red' }, 0).ok, false);
});
test('GH #505: plan accepts topAndBottom / inFront / behind -- tight / through / none / any other kind still refused by name', () => {
  for (const w of ['topAndBottom', 'inFront', 'behind']) assert.equal(gp.plan(step('A', { wrap: w }), 0).ok, true, w);
  for (const w of ['tight', 'through', 'none', 'Square', '']) assert.match(gp.plan(step('A', { wrap: w }), 0).detail, /group-wrap-not-measured/, w);
});
test('schema: the published step schema validates the same forms; the request validator refuses an empty / malformed step PRE_DISPATCH', () => {
  const v = s => D.validateDocxWriteRequest({ fileId: '1', task: task(s) });
  for (const extra of [{ wrap: 'square' }, { wrap: 'topAndBottom' }, { wrap: 'inFront' }, { wrap: 'behind' }, { size: SIZE }, { horizontal: H, vertical: V, size: SIZE }]) assert.equal(v(step('A', extra)).ok, true, JSON.stringify(extra));
  for (const extra of [{}, { wrap: 'tight' }, { size: { widthEmu: 1, heightEmu: 1 } }, { size: { widthEmu: 3600000 } }, { size: SIZE, color: 1 }]) { const r = v(step('A', extra)); assert.equal(r.ok, false, JSON.stringify(extra)); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.dispatched, false); }
});

// ---- the dispatched mechanism: a fake editor -------------------------------------------------------------------------------------------------------------------------------
function fakeEditor(opts = {}) {
  const log = [];
  const group = { GetClassType: () => 'group' };
  for (const m of ['SetSize', 'SetWrappingStyle', 'SetHorPosition', 'SetVerPosition', 'SetHorAlign', 'SetVerAlign']) if (!(opts.without || []).includes(m)) group[m] = (...a) => { log.push([m, ...a]); return opts.falseOn === m ? false : true; };
  const para = (text, objs = []) => ({ GetClassType: () => 'paragraph', GetText: () => text, GetAllDrawingObjects: () => objs });
  const els = [para('A'), para('', opts.noGroup ? [] : [group])];
  const Api = { GetDocument: () => ({ GetElementsCount: () => els.length, GetElement: i => els[i] }) };
  return { ctx: { Api }, log };
}
const metaOf = fields => { const op = gp.plan(step('A', fields), 0).operation; return gp.lower(op, { anchorText: 'A', ordinal: 1 }).meta; };
const run = (ctx, meta) => { const r = vm.runInNewContext(`(function(){ ${gp.commandBody(meta)} })()`, ctx); return JSON.parse(JSON.stringify(r)); };
test('commandBody: size, then wrap, then the positions -- the PUBLIC setters only, each with the planned arguments', () => {
  const { ctx, log } = fakeEditor();
  assert.deepEqual(run(ctx, metaOf({ size: SIZE, wrap: 'square', horizontal: H, vertical: { relativeTo: 'page', align: 'bottom' } })), { ok: true });
  assert.deepEqual(log, [['SetSize', 3600000, 1800000], ['SetWrappingStyle', 'square'], ['SetHorPosition', 'margin', 457200], ['SetVerAlign', 'page', 'bottom']]);
});
test('commandBody NEG: a missing setter or a false return aborts BEFORE / at the named step; no group in the live chain -> drawing-not-found-live; nothing is written on a missing setter (atomic)', () => {
  let e = fakeEditor({ without: ['SetSize'] }); assert.deepEqual(run(e.ctx, metaOf({ size: SIZE, wrap: 'square' })), { ok: false, reason: 'no-SetSize' }); assert.deepEqual(e.log, [], 'nothing written');
  e = fakeEditor({ without: ['SetVerPosition'] }); assert.deepEqual(run(e.ctx, metaOf({ wrap: 'square', vertical: V })), { ok: false, reason: 'no-vertical-setter' }); assert.deepEqual(e.log, []);
  e = fakeEditor({ falseOn: 'SetWrappingStyle' }); assert.equal(run(e.ctx, metaOf({ wrap: 'square' })).reason, 'setter-false-wrap');
  e = fakeEditor({ noGroup: true }); assert.deepEqual(run(e.ctx, metaOf({ wrap: 'square' })), { ok: false, reason: 'drawing-not-found-live' }, 'the live chain walk finds no group paragraph -> the shared named refusal, and NOTHING is written'); assert.deepEqual(e.log, []);
});
test('GH #505: commandBody calls SetWrappingStyle with topAndBottom / inFront / behind directly, no translation', () => {
  for (const wrap of ['topAndBottom', 'inFront', 'behind']) {
    const { ctx, log } = fakeEditor(); assert.deepEqual(run(ctx, metaOf({ wrap })), { ok: true }); assert.deepEqual(log, [['SetWrappingStyle', wrap]], wrap);
  }
});

// ---- the stored chain for a group ---------------------------------------------------------------------------------------------------------------------------------------
const P = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const GRP = (kind = 'anchor') => `<w:drawing><wp:${kind}><wp:extent cx="3780000" cy="1080000"/><wp:docPr name="G"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:ext cx="3780000" cy="1080000"/></a:xfrm></wpg:grpSpPr><wps:wsp><wps:spPr><a:ext cx="1800000" cy="1080000"/></wps:spPr></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:${kind}></w:drawing>`;
const PG = (kind) => `<w:p><w:r>${GRP(kind)}</w:r></w:p>`;
const SHP = '<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="1800000" cy="1080000"/><wp:docPr name="S"/><a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';
const doc = (...els) => `<w:document><w:body>${els.join('')}<w:sectPr/></w:body></w:document>`;
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
test('stored chain (group): anchor + one empty paragraph holding exactly one group; the drawing index and the placement are returned; every failure is named', () => {
  const x = doc(P('w'), SHP, P('A'), PG('anchor'));
  assert.deepEqual(X.storedDrawingChain(x, 'A', 1, 'group'), { ok: true, index: 3, drawingIndex: 1, placement: 'anchor' }, 'the shape before it is drawing 0, the group drawing 1');
  assert.equal(X.storedDrawingChain(doc(P('A'), PG('inline')), 'A', 1, 'group').placement, 'inline');
  const why = (xml, o = 1) => X.storedDrawingChain(xml, 'A', o, 'group').reason;
  assert.equal(why(doc(P('B'), PG())), 'anchor-paragraph-not-found'); assert.equal(why(doc(P('A'), SHP)), 'slot-1-group-count-0', 'a plain shape is not a group'); assert.equal(why(doc(P('A'), P('t'))), 'slot-1-not-empty');
  assert.equal(why(doc(P('A'), PG(), PG()), 2), undefined, 'two stacked group holders resolve at ordinal 2');
  assert.equal(X.storedDrawingChain(doc(P('A'), PG(), PG()), 'A', 2, 'group').drawingIndex, 1);
});

// ---- the stored verify ---------------------------------------------------------------------------------------------------------------------------------------------------
const anchorGroup = ({ cx = 3780000, cy = 1080000, wrap = '<wp:wrapSquare wrapText="bothSides"/>', h = '<wp:positionH relativeFrom="margin"><wp:posOffset>457200</wp:posOffset></wp:positionH>', v = '<wp:positionV relativeFrom="paragraph"><wp:posOffset>114300</wp:posOffset></wp:positionV>', members = [1800000], anchorAttrs = '' } = {}) =>
  `<w:p><w:r><w:drawing><wp:anchor${anchorAttrs}>${h}${v}<wp:extent cx="${cx}" cy="${cy}"/>${wrap}<wp:docPr name="G"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></wpg:grpSpPr>${members.map(m => `<wps:wsp><wps:spPr><a:ext cx="${m}" cy="1080000"/></wps:spPr></wps:wsp>`).join('')}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
const beforeXml = doc(P('A'), anchorGroup({ wrap: '<wp:wrapNone/>', h: '', v: '' }), P('witness'));
const reqAll = { wrap: 'square', horizontal: H, vertical: V, size: SIZE };
const verify = (afterXml, req = reqAll, di = 0) => G.storedGroupPositionVerify(req, di, G.storedGroupDrawings(beforeXml), G.storedGroupDrawings(afterXml));
test('verify: the target holds wrap / position / size -> VERIFIED, the members\' extents RECORDED (unchanged here), not judged', () => {
  const r = verify(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000 }), P('witness')));
  assert.equal(r.status, 'VERIFIED', JSON.stringify(r.mismatches)); assert.deepEqual(r.stored.extent, [3600000, 1800000]); assert.deepEqual(r.stored.memberExtents, [[1800000, 1080000]]); assert.deepEqual(r.stored.memberExtentsBefore, [[1800000, 1080000]]);
  assert.equal(verify(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000, members: [3600000] }), P('witness'))).status, 'VERIFIED', 'members scaled or not: recorded, never a verdict');
});
test('GH #505: verify VERIFIES an inFront / behind request on a group (wrapNone + behindDoc, the SAME shared fix chart-position-xml.cjs carries); MISMATCHes inFront against a stored behind', () => {
  for (const [wrap, attrs] of [['inFront', ''], ['behind', ' behindDoc="1"']]) {
    const after = doc(P('A'), anchorGroup({ cx: 3780000, cy: 1080000, wrap: '<wp:wrapNone/>', anchorAttrs: attrs, h: '', v: '' }), P('witness'));
    const r = verify(after, { wrap }); assert.equal(r.status, 'VERIFIED', `${wrap}: ${JSON.stringify(r.mismatches)}`); assert.equal(r.stored.wrap, wrap);
  }
  const stillInFront = doc(P('A'), anchorGroup({ cx: 3780000, cy: 1080000, wrap: '<wp:wrapNone/>', h: '', v: '' }), P('witness'));
  const r = verify(stillInFront, { wrap: 'behind' }); assert.equal(r.status, 'MISMATCH'); assert.match(r.mismatches[0].have, /wrap inFront != behind/);
});
test('verify NEG: every unmet promise is a NAMED mismatch; NOT_MEASURED when the target is unknown', () => {
  const part = (afterXml, req) => verify(afterXml, req).mismatches.map(m => m.part);
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3000000, cy: 1800000 }), P('witness'))).includes('target-size'), 'wrong size');
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000, wrap: '<wp:wrapNone/>' }), P('witness'))).includes('target'), 'wrong wrap');
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000, h: '' }), P('witness'))).includes('target'), 'no horizontal position');
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000 }), P('CHANGED'))).includes('body-text'), 'a text moved');
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000 }), P('witness'), SHP)).includes('drawing-count'), 'a drawing appeared');
  assert.ok(part(doc(P('A'), anchorGroup({ cx: 3600000, cy: 1800000 }), P('witness')), { wrap: 'square' }).includes('target-extent-changed-unrequested'), 'size moved without a size request');
  assert.equal(G.storedGroupPositionVerify(reqAll, 7, G.storedGroupDrawings(beforeXml), G.storedGroupDrawings(beforeXml)).status, 'NOT_MEASURED');
  assert.equal(G.storedGroupPositionVerify(reqAll, 0, G.storedGroupDrawings(doc(P('A'), SHP)), G.storedGroupDrawings(doc(P('A'), SHP))).failureReason, 'target-is-not-a-group-in-the-before-package');
});

// ---- the PRE-dispatch check + END TO END ----------------------------------------------------------------------------------------------------------------------------
test('check: unresolvable / inline -> a named refusal; a floating group, an unreadable package or a mixed task -> null (the live walk decides)', () => {
  const ok = pkg(doc(P('A'), PG('anchor')));
  assert.equal(D.checkStoredGroupPositionTargets(task(step('A', { wrap: 'square' })), ok), null);
  assert.match(D.checkStoredGroupPositionTargets(task(step('B', { wrap: 'square' })), ok).reason, /group-position-target-unresolved-in-saved-package \(anchor-paragraph-not-found\)/);
  assert.match(D.checkStoredGroupPositionTargets(task(step('A', { wrap: 'square' })), pkg(doc(P('A'), PG('inline')))).reason, /group-position-requires-floating-group \(the stored group is inline\)/);
  assert.match(D.checkStoredGroupPositionTargets(task(step('A', { wrap: 'square' })), pkg(doc(P('A'), SHP))).reason, /slot-1-group-count-0/, 'a shape is not a group');
  assert.equal(D.checkStoredGroupPositionTargets(task(step('B', { wrap: 'square' })), null), null); assert.equal(D.checkStoredGroupPositionTargets(task(step('B', { wrap: 'square' })), Buffer.from('nope')), null);
  assert.equal(D.checkStoredGroupPositionTargets(task({ intent: 'group_drawings', members: [] }, step('B', { wrap: 'square' })), ok), null, 'another step may create the group first');
});
test('END TO END through the REAL write tool: an unresolvable or inline group is refused PRE_DISPATCH -- no driver is ever created; a floating one goes on to the driver factory', async () => {
  let created = 0; const bytes = pkg(doc(P('A'), PG('anchor')));
  const tool = D.createDocxWriteTool({ configSource: { kind: 'BROKER' }, loadPlaywright: () => ({ ok: true }), createDriver: () => { created += 1; throw new Error('stub: no editor'); }, corePropertiesSource: { readPackage: async () => ({ ok: true, bytes }) } });
  const bad = await tool.handler({ fileId: '42', task: task(step('nope', { size: SIZE })) });
  assert.deepEqual([bad.ok, bad.stage, bad.dispatched, bad.intent], [false, 'PRE_DISPATCH', false, 'set_group_position']); assert.match(bad.reason, /group-position-target-unresolved-in-saved-package/); assert.equal(created, 0);
  await tool.handler({ fileId: '42', task: task(step('A', { size: SIZE })) }).catch(() => null);
  assert.equal(created, 1, 'POS: a resolvable floating group reaches the driver factory');
});

// ---- the frame: off / ext / chOff / chExt are RECORDED so a resize's effect on the members is visible; never judged here ----------------------------------------------
const frameDoc = (ext, chExt) => doc(P('A'), `<w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="margin"><wp:posOffset>457200</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>114300</wp:posOffset></wp:positionV><wp:extent cx="${ext[0]}" cy="${ext[1]}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr name="G"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/><a:chOff x="0" y="0"/><a:chExt cx="${chExt[0]}" cy="${chExt[1]}"/></a:xfrm></wpg:grpSpPr><wps:wsp><wps:spPr><a:ext cx="1800000" cy="1080000"/></wps:spPr></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`);
test('frame: the stored reader records off / ext / chOff / chExt of the GROUP (not of a member); the verify returns xfrm / xfrmBefore / childScale(Before) -- recorded, never a verdict', () => {
  assert.deepEqual(G.frameOf('<w:drawing><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="30" cy="40"/><a:chOff x="3" y="4"/><a:chExt cx="50" cy="60"/></a:xfrm></wpg:grpSpPr></wpg:wgp></w:drawing>'), { off: [1, 2], ext: [30, 40], chOff: [3, 4], chExt: [50, 60] });
  assert.equal(G.frameOf('<w:drawing><wpg:wgp></wpg:wgp></w:drawing>'), null, 'no grpSpPr -> null (unmeasured)');
  assert.equal(G.frameOf('<w:drawing><wpg:wgp><wpg:grpSpPr><a:xfrm><a:ext cx="3" cy="4"/></a:xfrm></wpg:grpSpPr></wpg:wgp></w:drawing>').chExt, null, 'a missing chExt is null, never invented');
  assert.deepEqual(G.childScaleOf({ ext: [3600000, 1800000], chExt: [3780000, 1080000] }).map(x => Math.round(x * 1000) / 1000), [0.952, 1.667]); assert.equal(G.childScaleOf({ ext: [1, 1], chExt: null }), null); assert.equal(G.childScaleOf({ ext: [1, 1], chExt: [0, 5] }), null);
  const before = frameDoc([3780000, 1080000], [3780000, 1080000]); const after = frameDoc([3600000, 1800000], [3780000, 1080000]);
  const r = G.storedGroupPositionVerify({ size: SIZE }, 0, G.storedGroupDrawings(before), G.storedGroupDrawings(after));
  assert.equal(r.status, 'VERIFIED', JSON.stringify(r.mismatches)); // a size-only request, positions / wrap unchanged: the frame record rides on a VERIFIED receipt
  assert.deepEqual(r.stored.xfrm.chExt, [3780000, 1080000]); assert.deepEqual(r.stored.xfrmBefore.chExt, [3780000, 1080000]); assert.deepEqual(r.stored.xfrm.ext, [3600000, 1800000]);
  assert.deepEqual(r.stored.childScaleBefore, [1, 1]); assert.ok(Math.abs(r.stored.childScale[0] - 3600000 / 3780000) < 1e-9);
  const rewritten = G.storedGroupPositionVerify({ size: SIZE }, 0, G.storedGroupDrawings(before), G.storedGroupDrawings(frameDoc([3600000, 1800000], [3600000, 1800000])));
  assert.equal(rewritten.status, 'VERIFIED', 'the verify does NOT judge the members\' scale'); assert.deepEqual(rewritten.stored.childScale, [1, 1], 'chExt rewritten to the frame size: the members do NOT scale -- RECORDED in the receipt, not judged');
});
