'use strict';

/**
 * GH #445 U3 (internal tracker, offline): `group_drawings` / `ungroup_drawing` (families/drawing-group.cjs). Covers: plan (the contract + the NAMED refusals), classify (the pre-dispatch
 * gates: <2 members, unknown anchor, INLINE member, ALREADY-GROUPED member, ungroup of a NON-group), the stored docPr-name enrichment (N3: the name rides on the resolve target and is SET on every
 * member BEFORE the group; an unreadable name is a NAMED gap, never invented), the page-side body RUNNING on a stub engine (SetName strictly before GroupDrawings), the live verify, the preservation
 * and the post-save STORED verify. NOT part of any LIVE claim: the engine behaviour is the GH #445 U1/U2 LIVE measurement, cited in the family header.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const dg = require('../../src/adapters/docx/families/drawing-group.cjs');
const nx = require('../../src/adapters/docx/shape-docpr-name-xml.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

const A1 = 'GH445 anchor one'; const A2 = 'GH445 anchor two';
const row = (index, previous, extra = {}) => ({ index, text: `t${index}`, widthEmu: 100, heightEmu: 100, paragraph: '', previous, drawingType: 'anchor', wrapType: 'none', ...extra });
const prim = (shapes, html = `<p>${A1}</p><p></p><p>${A2}</p><p></p>`) => normalizeInventory({ html, document: { shapes } });
const SEL = (afterParagraph, ordinal) => ({ afterParagraph, ...(ordinal ? { ordinal } : {}) });
const planOk = step => { const p = dg.plan(step, 0); assert.equal(p.ok, true, JSON.stringify(p)); return p.operation; };
const GROUP2 = { intent: 'group_drawings', members: [SEL(A1), SEL(A2)] };

test('plan: group_drawings contract -- members 2..10 selectors, duplicates / extras / non-selectors refused BY NAME; ungroup_drawing takes ONE group selector', () => {
  const op = planOk(GROUP2);
  assert.deepEqual(op.members.map(m => [m.afterParagraph, m.ordinal]), [[A1, 1], [A2, 1]]); assert.equal(op.intent, 'group_drawings'); assert.equal(op.preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.match(dg.plan({ intent: 'group_drawings', members: [SEL(A1)] }, 0).detail, /at least 2 members.*group-needs-at-least-two-members/);
  assert.match(dg.plan({ intent: 'group_drawings', members: [SEL(A1), SEL(A1)] }, 0).detail, /group-members-duplicate/);
  assert.match(dg.plan({ intent: 'group_drawings', members: [SEL(A1), SEL(A2)], name: 'X' }, 0).detail, /field-unsupported.*\.name/);
  assert.match(dg.plan({ intent: 'group_drawings', members: [SEL(A1), { afterParagraph: A2, name: 'x' }] }, 0).detail, /members\[1\] selector/);
  assert.match(dg.plan({ intent: 'group_drawings' }, 0).detail, /requires members/);
  assert.equal(dg.plan({ intent: 'group_drawings', members: Array.from({ length: 11 }, (_, i) => SEL(`P${i}`)) }, 0).ok, false);
  const u = planOk({ intent: 'ungroup_drawing', group: SEL(A1, 2) }); assert.deepEqual(u.group, { afterParagraph: A1, ordinal: 2 });
  assert.match(dg.plan({ intent: 'ungroup_drawing' }, 0).detail, /group selector/);
  assert.match(dg.plan({ intent: 'ungroup_drawing', group: SEL(A1), members: [] }, 0).detail, /field-unsupported/);
});

test('classify group_drawings: two floating shapes -> APPLY; the pre-dispatch gates are NAMED and write nothing (inline | unknown anchor | already grouped | unreadable)', () => {
  const op = planOk(GROUP2);
  const ok = prim([row(0, A1), row(1, A2)]);
  assert.equal(dg.classify(ok, op).state, 'APPLY');
  const inline = dg.classify(prim([row(0, A1), row(1, A2, { drawingType: 'inline' })]), op);
  assert.equal(inline.state, 'FAIL_CLOSED'); assert.match(inline.evidence.reason, /^group-member-1-is-inline$/);
  assert.match(dg.classify(prim([row(0, A1), row(1, A2)]), planOk({ intent: 'group_drawings', members: [SEL(A1), SEL('No such anchor')] })).evidence.reason, /^group-member-1-anchor-/);
  assert.match(dg.classify(prim([row(0, A1)]), op).evidence.reason, /^group-member-1-drawing-chain-broken$/);
  assert.match(dg.classify(prim([row(0, A1), row(1, A2, { drawingType: 'UNOBSERVABLE:x' })]), op).evidence.reason, /placement-unreadable/);
  // a member whose slot hosts a stored GROUP: the chain is broken, and the family NAMES it
  const blocks = ok.blocks; const slot = blocks.findIndex(b => b.kind === 'paragraph' && b.text === A2) + 1;
  const ctx = { enrichment: { shapeGroups: { reconciled: true, reason: null, groups: [{ container: 'paragraph', bodyIndex: slot, anchorKind: 'anchor', name: 'G', members: [1, 2] }] } } };
  const grouped = dg.classify(prim([row(0, A1)]), op, ctx);
  assert.equal(grouped.evidence.reason, 'group-member-1-member-already-grouped');
  assert.match(dg.classify(ok, op, { priorAppliedThisRun: true }).evidence.reason, /stale-after-an-earlier-write/);
});

test('classify ungroup_drawing: a stored GROUP at the slot -> APPLY; a NON-group target (the engine does not throw, U1 T5f) and unreadable stored groups are refused BEFORE dispatch, named', () => {
  const op = planOk({ intent: 'ungroup_drawing', group: SEL(A1) });
  const p = prim([]); const slot = p.blocks.findIndex(b => b.kind === 'paragraph' && b.text === A1) + 1;
  const withGroup = { enrichment: { shapeGroups: { reconciled: true, reason: null, groups: [{ container: 'paragraph', bodyIndex: slot, anchorKind: 'anchor', name: 'G', members: [1, 2, 3] }] } } };
  const a = dg.classify(p, op, withGroup); assert.equal(a.state, 'APPLY'); assert.equal(a.evidence.groupMembers, 3);
  assert.equal(dg.classify(p, op, { enrichment: { shapeGroups: { reconciled: true, groups: [] } } }).evidence.reason, 'ungroup-target-is-not-a-group');
  assert.match(dg.classify(p, op, { enrichment: { shapeGroups: { reconciled: false, reason: 'no-document-xml' } } }).evidence.reason, /^ungroup-stored-groups-unreadable:no-document-xml$/);
  assert.match(dg.classify(p, op, {}).evidence.reason, /ungroup-stored-groups-unreadable/);
  const inlineGroup = { enrichment: { shapeGroups: { reconciled: true, groups: [{ container: 'paragraph', bodyIndex: slot, anchorKind: 'inline', members: [] }] } } };
  assert.equal(dg.classify(p, op, inlineGroup).evidence.reason, 'ungroup-requires-floating-group');
});

test('docPr names: the STORED anchor scan reads each floating shape\'s wp:docPr name; zipped to the live rows by position; an unreadable name / a count mismatch is a NAMED null, never invented', () => {
  const anchor = (name, kind) => `<w:drawing><wp:anchor distT="0"><wp:docPr id="1" name="${name}"/><a:graphic><a:graphicData>${kind === 'shape' ? '<wps:wsp/>' : '<pic:pic/>'}</a:graphicData></a:graphic></wp:anchor></w:drawing>`;
  const xml = `<w:body>${anchor('Rect &amp; 1', 'shape')}${anchor('Pic', 'image')}${anchor('Rect 2', 'shape')}</w:body>`;
  assert.deepEqual(nx.storedAnchorNames(xml).map(x => [x.family, x.name]), [['shape', 'Rect & 1'], ['image', 'Pic'], ['shape', 'Rect 2']]);
  const live = [{ index: 0 }, { index: 2 }];
  const r = nx.attachDocPrNames(live, xml, null); assert.equal(r.reconciled, true); assert.deepEqual(r.names, ['Rect & 1', 'Rect 2']);
  const bad = nx.attachDocPrNames([{ index: 0 }], xml, null); assert.equal(bad.reconciled, false); assert.deepEqual(bad.names, [null]); assert.match(bad.reason, /floating-shape-count live=1 stored=2/);
  assert.equal(nx.attachDocPrNames(live, null, null).reconciled, false);
  assert.deepEqual(nx.attachDocPrNames([{ index: 0 }], `<w:body>${anchor('', 'shape')}</w:body>`, null).names, [null]);
});

test('resolve/lower: the stored docPr names ride on the TARGET (executePrimitive hands lower() only the target); an unreadable enrichment is a NAMED namesReason, the names are null', () => {
  const op = planOk(GROUP2); const p = prim([row(0, A1), row(1, A2)]);
  const ctx = { operation: op, enrichment: { shapeDocPrNames: { reconciled: true, reason: null, count: 2, byIndex: { 0: 'Alpha', 1: 'Beta' } } } };
  const r = dg.resolve(p, op.selector, ctx); assert.equal(r.ok, true);
  assert.deepEqual(r.target.members.map(m => m.name), ['Alpha', 'Beta']); assert.equal(r.target.namesReadable, true);
  assert.equal(dg.preDispatchCheck(op, r.target).ok, true);
  assert.equal(dg.preDispatchCheck(op, { ...r.target, members: [r.target.members[0]] }).ok, false);
  const lowered = dg.lower(op, r.target); assert.equal(lowered.kind, 'callCommand'); assert.deepEqual(lowered.meta.members.map(m => m.name), ['Alpha', 'Beta']);
  const nm = dg.resolve(p, op.selector, { operation: op, enrichment: { shapeDocPrNames: { reconciled: false, reason: 'count-mismatch', byIndex: {} } } });
  assert.deepEqual(nm.target.members.map(m => m.name), [null, null]); assert.equal(nm.target.namesReadable, false); assert.equal(nm.target.namesReason, 'count-mismatch');
  assert.equal(dg.resolve(prim([row(0, A1)]), op.selector, { operation: op }).ok, false);
});

function stubEngine({ names = {}, groupResult = 'group' } = {}) {
  const log = [];
  const mk = (id, para) => ({ id, GetClassType: () => 'shape', SetName(n) { log.push(`SetName:${id}:${n}`); return true; } });
  const shapes = [mk('s1'), mk('s2')];
  const paras = [{ t: A1 }, { t: '', d: shapes[0] }, { t: A2 }, { t: '', d: shapes[1] }];
  const els = paras.map(p => ({ GetClassType: () => 'paragraph', GetText: () => p.t, GetAllDrawingObjects: () => (p.d ? [p.d] : []) }));
  const doc = { GetElementsCount: () => els.length, GetElement: i => els[i], GroupDrawings(arr) { log.push(`GroupDrawings:${arr.map(x => x.id).join(',')}`); return groupResult === 'group' ? { GetClassType: () => 'group' } : null; } };
  return { ctx: { Api: { GetDocument: () => doc } }, log };
}
const bodyOf = (op, target) => dg.lower(op, target).body;
const run = (body, ctx) => JSON.parse(JSON.stringify(vm.runInNewContext(`(function(){ ${body} })()`, ctx))); // JSON round-trip: a vm-realm object is never reference-equal to a host one
const targetOf = (op, names) => ({ kind: 'drawing_group', members: op.members.map((s, i) => ({ anchorText: s.afterParagraph, ordinal: s.ordinal, name: names[i] })), namesReadable: names.every(n => n !== null), namesReason: names.every(n => n !== null) ? null : 'count-mismatch' });

test('the group body RUNS on a stub engine: SetName(<stored docPr name>) on EVERY member strictly BEFORE GroupDrawings (N3); a missing name is RECORDED and namesPreserved is false; a null group / an unfound member fail named', () => {
  const op = planOk(GROUP2);
  const e = stubEngine(); const r = run(bodyOf(op, targetOf(op, ['Alpha', 'Beta'])), e.ctx);
  assert.equal(r.ok, true); assert.equal(r.groupClass, 'group'); assert.equal(r.namesPreserved, true);
  assert.deepEqual(e.log, ['SetName:s1:Alpha', 'SetName:s2:Beta', 'GroupDrawings:s1,s2']);
  const e2 = stubEngine(); const r2 = run(bodyOf(op, targetOf(op, ['Alpha', null])), e2.ctx);
  assert.equal(r2.ok, true); assert.equal(r2.namesPreserved, false); assert.deepEqual(r2.named[1], { member: 1, set: false, why: 'stored-name-unreadable' }); assert.deepEqual(e2.log, ['SetName:s1:Alpha', 'GroupDrawings:s1,s2']);
  const e3 = stubEngine({ groupResult: 'null' }); const r3 = run(bodyOf(op, targetOf(op, ['A', 'B'])), e3.ctx);
  assert.equal(r3.ok, false); assert.equal(r3.reason, 'GroupDrawings-returned-null');
  const miss = planOk({ intent: 'group_drawings', members: [SEL(A1), SEL('Nope')] }); const e4 = stubEngine();
  const r4 = run(bodyOf(miss, targetOf(miss, ['A', 'B'])), e4.ctx);
  assert.equal(r4.ok, false); assert.equal(r4.reason, 'member-not-found-live'); assert.deepEqual(e4.log, [], 'nothing is renamed or grouped when a member is not found');
});

test('the ungroup body RUNS on a stub engine: Ungroup() on the group at the slot; a missing group / a non-true return fail named', () => {
  const op = planOk({ intent: 'ungroup_drawing', group: SEL(A1) });
  const target = { kind: 'drawing_group', anchorText: A1, ordinal: 1 };
  const mkCtx = ret => { const calls = []; const g = { GetClassType: () => 'group', Ungroup() { calls.push('Ungroup'); return ret; } };
    const els = [{ t: A1 }, { t: '', d: g }].map(p => ({ GetClassType: () => 'paragraph', GetText: () => p.t, GetAllDrawingObjects: () => (p.d ? [p.d] : []) }));
    return { calls, ctx: { Api: { GetDocument: () => ({ GetElementsCount: () => els.length, GetElement: i => els[i] }) } } }; };
  const a = mkCtx(true); assert.deepEqual(run(dg.lower(op, target).body, a.ctx), { ok: true, ungrouped: true }); assert.deepEqual(a.calls, ['Ungroup']);
  const b = mkCtx(false); assert.match(run(dg.lower(op, target).body, b.ctx).reason, /ungroup-returned-false/);
  const none = { Api: { GetDocument: () => ({ GetElementsCount: () => 1, GetElement: () => ({ GetClassType: () => 'paragraph', GetText: () => A1, GetAllDrawingObjects: () => [] }) }) } };
  assert.equal(run(dg.lower(op, target).body, none).reason, 'drawing-not-found-live');
});

test('live verify + preservation: grouping removes exactly members.length shape rows and leaves every OTHER shape / the body / charts / images intact; ungroup releases rows', () => {
  const op = planOk(GROUP2);
  const before = { primary: prim([row(0, A1), row(1, A2), row(2, '', { text: 'other' })]) };
  const after = { primary: prim([row(0, '', { text: 'other' })]) };
  assert.equal(dg.verifyPrimitive(op, before, after).ok, true);
  assert.equal(dg.verifyPrimitive(op, before, before).ok, false);
  assert.equal(dg.verifyPreservation(op, before, after).ok, true);
  const lostOther = { primary: prim([]) }; assert.equal(dg.verifyPreservation(op, before, lostOther).ok, false, 'a NON-member shape that vanished is a preservation failure');
  const uop = planOk({ intent: 'ungroup_drawing', group: SEL(A1) });
  assert.equal(dg.verifyPrimitive(uop, { primary: prim([row(0, A2)]) }, { primary: prim([row(0, A2), row(1, A1), row(2, '')]) }).ok, true);
  assert.equal(dg.verifyPrimitive(uop, before, before).ok, false);
});

const mem = (name, off, ext) => ({ name, pageRect: { off, ext } });
test('post-save STORED verify (family): exactly ONE new group with the requested member count, every name present, page rects unchanged within tolerance; names / geometry lost are NAMED; ungroup is judged by the target\'s docPr id and names the nested groups that remain', () => {
  const op = planOk(GROUP2);
  const before = [{ docPrId: 1 }];
  const good = [{ docPrId: 1 }, { docPrId: 9, name: 'Group 9', members: [mem('Alpha', [10, 10], [100, 50]), mem('Beta', [200, 10], [100, 50])] }];
  const exp = { names: ['Alpha', 'Beta'], rects: [{ name: 'Alpha', off: [10, 10], ext: [100, 50] }, { name: 'Beta', off: [201, 10], ext: [100, 50] }] };
  const anch = [null, [0, 0]]; exp.afterGroupAnchors = anch;
  const v = dg.storedGroupVerify(op, before, good, exp); assert.equal(v.status, 'VERIFIED'); assert.equal(v.namesChecked, 2); assert.equal(v.rectsChecked, 2);
  // THE U3b DEFECT: the reader's pageRect is in the GROUP's frame, not a page coordinate -- the absolute rectangle is the group's PAGE anchor offset + the member's rect
  const framed = [{ docPrId: 1 }, { docPrId: 9, members: [mem('Alpha', [0, 0], [100, 50]), mem('Beta', [200, 0], [100, 50])] }];
  const pageExp = { names: ['Alpha', 'Beta'], rects: [{ name: 'Alpha', off: [180000, 180000], ext: [100, 50] }, { name: 'Beta', off: [180200, 180000], ext: [100, 50] }] };
  assert.equal(dg.storedGroupVerify(op, before, framed, { ...pageExp, afterGroupAnchors: [null, [180000, 180000]] }).status, 'VERIFIED', 'group frame + the anchor page offset = the loose page rectangle');
  const gap = dg.storedGroupVerify(op, before, framed, { ...pageExp, afterGroupAnchors: [null, null] }); assert.equal(gap.status, 'VERIFIED'); assert.equal(gap.rectsChecked, 0); assert.equal(gap.rectsGap, 'group-anchor-not-page-relative-numeric'); assert.equal(gap.rectsNotChecked, 2, 'an unknown anchor is COUNTED as not checked -- never a pass-by-silence, never a false mismatch');
  assert.equal(dg.storedGroupVerify(op, before, framed, pageExp).rectsChecked, 0, 'no anchor information at all: the same named gap');
  assert.deepEqual(dg.groupAnchorOffsets([{ anchorKind: 'inline' }, { anchorKind: 'anchor' }], [{ family: 'shape', rect: { off: [1, 1] } }, { family: 'group', rect: { off: [7, 8] } }]), [null, [7, 8]]);
  assert.deepEqual(dg.groupAnchorOffsets([{ anchorKind: 'anchor' }, { anchorKind: 'anchor' }], [{ family: 'group', rect: { off: [7, 8] } }]), [null, null], 'a scan that does not line up is never guessed');
  const lost = [{ docPrId: 1 }, { docPrId: 9, members: [mem('Alpha', [10, 10], [100, 50]), mem('Group member', [200, 10], [100, 50])] }];
  const l = dg.storedGroupVerify(op, before, lost, exp); assert.equal(l.status, 'MISMATCH'); assert.ok(l.mismatches.some(m => m.part === 'name-lost' && m.want === 'Beta'));
  const moved = [{ docPrId: 1 }, { docPrId: 9, members: [mem('Alpha', [10, 10], [100, 50]), mem('Beta', [900, 10], [100, 50])] }];
  assert.ok(dg.storedGroupVerify(op, before, moved, exp).mismatches.some(m => m.part === 'rect-moved' && m.want.name === 'Beta' && m.toleranceEmu === 2));
  assert.equal(dg.storedGroupVerify(op, before, before, exp).failureReason, 'expected-exactly-one-new-group:got-0');
  assert.equal(dg.storedGroupVerify(op, before, [{ docPrId: 1 }, { docPrId: 2, members: [mem('Alpha', [10, 10], [100, 50])] }], exp).mismatches[0].part, 'member-count');
  assert.equal(dg.storedGroupVerify(op, null, good, exp).status, 'NOT_MEASURED');
  const nul = dg.storedGroupVerify(op, before, good, { names: ['Alpha', 'Beta'], rects: [null, null] }); assert.equal(nul.status, 'VERIFIED'); assert.equal(nul.rectsNotChecked, 2, 'a rectangle that could not be read from the stored loose anchor is COUNTED as unchecked, never silently passed');
  const uop = planOk({ intent: 'ungroup_drawing', group: SEL(A1) });
  const G = (id, ...ms) => ({ docPrId: id, members: ms.map(([kind, name]) => ({ kind, name })) });
  const target = G(null, ['shape', 'M1'], ['shape', 'M2']); const sig = dg.groupSignature(target);
  assert.equal(dg.storedGroupVerify(uop, [target], [], {}).status, 'NOT_MEASURED'); assert.equal(dg.storedGroupVerify(uop, [target], [], {}).failureReason, 'target-group-signature-unknown');
  // a group whose docPr id is NOT usable (null, as the saved engine group was LIVE) is still verified -- by its member signature
  assert.deepEqual(dg.storedGroupVerify(uop, [G(7, ['shape', 'X']), target], [G(7, ['shape', 'X'])], { groupSignature: sig }), { status: 'VERIFIED', remainingNestedGroups: 0, groupsBefore: 2, groupsAfter: 1 });
  const still = dg.storedGroupVerify(uop, [target], [target], { groupSignature: sig }); assert.equal(still.status, 'MISMATCH'); assert.equal(still.failureReason, 'target-group-signature-still-present', 'the group still there is a MISMATCH, never "a nested group remains"');
  const idStill = dg.storedGroupVerify(uop, [G(5, ['shape', 'M1'])], [G(5, ['shape', 'ZZ'])], { groupSignature: dg.groupSignature(G(5, ['shape', 'M1'])), groupDocPrId: 5 }); assert.equal(idStill.failureReason, 'target-group-docPr-id-still-present');
  // ONE level: a nested subgroup that remains is COUNTED and named, the dissolved parent is gone
  const nestedBefore = G(null, ['shape', 'M1'], ['group', 'S1']); const nestedAfter = G(null, ['shape', 'N1'], ['shape', 'N2']);
  assert.equal(dg.storedGroupVerify(uop, [nestedBefore], [nestedAfter], { groupSignature: dg.groupSignature(nestedBefore) }).remainingNestedGroups, 1, 'a nested subgroup that remains is NAMED, never a silent done');
});

test('classify APPLY evidence carries what the stored verify needs: the member docPr names + page rects (from the stored enrichment) and the target group docPr id; an unreadable one is a named null', () => {
  const op = planOk(GROUP2); const p = prim([row(0, A1), row(1, A2)]);
  const enr = { shapeDocPrNames: { reconciled: true, byIndex: { 0: 'Alpha', 1: 'Beta' }, byIndexRect: { 0: { off: [1, 2], ext: [3, 4] }, 1: null } } };
  const ev = dg.classify(p, op, { enrichment: enr }).evidence;
  assert.deepEqual(ev.memberNames, ['Alpha', 'Beta']); assert.deepEqual(ev.memberRects, [{ name: 'Alpha', off: [1, 2], ext: [3, 4] }, null]);
  assert.deepEqual(dg.classify(p, op, {}).evidence.memberNames, [null, null]);
  const uop = planOk({ intent: 'ungroup_drawing', group: SEL(A1) }); const slot = p.blocks.findIndex(b => b.kind === 'paragraph' && b.text === A1) + 1;
  const ge = dg.classify(p, uop, { enrichment: { shapeGroups: { reconciled: true, groups: [{ container: 'paragraph', bodyIndex: slot, anchorKind: 'anchor', docPrId: 42, name: 'G', members: [{ kind: 'shape', name: 'M1' }] }] } } }).evidence;
  assert.equal(ge.groupDocPrId, 42); assert.equal(ge.groupSignature, JSON.stringify([['shape', 'M1']]));
});

const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
const xf = (o, e, c, ce) => `<a:xfrm><a:off x="${o[0]}" y="${o[1]}"/><a:ext cx="${e[0]}" cy="${e[1]}"/>${c ? `<a:chOff x="${c[0]}" y="${c[1]}"/><a:chExt cx="${ce[0]}" cy="${ce[1]}"/>` : ''}</a:xfrm>`;
const wsp = (id, name, o, e) => `<wps:wsp><wps:cNvPr id="${id}" name="${name}"/><wps:spPr>${xf(o, e)}</wps:spPr></wps:wsp>`;
const groupDoc = (docPrId, members) => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${WP}><w:body><w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="page"><wp:posOffset>1000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>2000</wp:posOffset></wp:positionV><wp:docPr id="${docPrId}" name="Group ${docPrId}"/><wp:extent cx="400" cy="100"/><a:graphic><a:graphicData><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>${xf([0, 0], [400, 100], [0, 0], [400, 100])}</wpg:grpSpPr>${members.map((m, i) => wsp(10 + i, m[0], m[1], m[2])).join('')}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body></w:document>`;
const bytesOf = xml => writeZipEntries(new Map([['word/document.xml', Buffer.from(xml)]]));
const emptyDoc = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${WP}><w:body><w:p/></w:body></w:document>`;
const W = require('../../src/server/docx-write-tools.cjs');

test('runDrawingGroupStoredVerify reads the SAVED package through the REAL GH #446 reader: VERIFIED on a group holding the carried names + rects, MISMATCH when a name is lost or a rect moved, NOT_MEASURED without a source; applyDrawingGroupStoredVerify flips ok + code', async () => {
  const gstep = { intent: 'group_drawings', members: [SEL(A1), SEL(A2)] }; const planned = planOk(gstep);
  // the entry is built the way the EXECUTOR records an APPLIED op: `evidence: l1.evidence` = verifyPrimitive()'s OWN return -- the stored-verify expectations must come from THERE, never from classify
  const gBefore = { primary: prim([row(0, A1), row(1, A2)]), enrichment: { shapeDocPrNames: { reconciled: true, reason: null, byIndex: { 0: 'Alpha', 1: 'Beta' }, byIndexRect: { 0: { off: [1000, 2000], ext: [100, 50] }, 1: { off: [1200, 2000], ext: [100, 50] } } } } };
  const vp = dg.verifyPrimitive(planned, gBefore, { primary: prim([]) }); assert.equal(vp.ok, true);
  assert.deepEqual(vp.evidence.memberNames, ['Alpha', 'Beta']); assert.deepEqual(vp.evidence.memberRects.map(r => r.name), ['Alpha', 'Beta']);
  const entry = { operationId: planned.id, status: 'APPLIED', evidence: vp };
  const final = { execution: { appliedOperations: [entry] } }; const v = { fileId: '1', task: { steps: [gstep] } }; const r = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const src = xml => ({ readPackage: async () => ({ ok: true, bytes: bytesOf(xml) }) });
  const run = xml => W.runDrawingGroupStoredVerify({ corePropertiesSource: src(xml), v, r, final, prePackageBytes: bytesOf(emptyDoc) });
  const ok = await run(groupDoc(5, [['Alpha', [0, 0], [100, 50]], ['Beta', [200, 0], [100, 50]]]));
  assert.equal(ok.status, 'VERIFIED', JSON.stringify(ok));
  const lostName = await run(groupDoc(5, [['Alpha', [0, 0], [100, 50]], ['Group member', [200, 0], [100, 50]]]));
  assert.equal(lostName.status, 'MISMATCH'); assert.ok(lostName.mismatches.some(m => m.part === 'name-lost'));
  const movedRect = await run(groupDoc(5, [['Alpha', [0, 0], [100, 50]], ['Beta', [250, 0], [100, 50]]]));
  assert.ok(movedRect.mismatches.some(m => m.part === 'rect-moved'));
  assert.equal((await W.runDrawingGroupStoredVerify({ corePropertiesSource: null, v, r, final, prePackageBytes: bytesOf(emptyDoc) })).status, 'NOT_MEASURED');
  assert.equal((await W.runDrawingGroupStoredVerify({ corePropertiesSource: src(emptyDoc), v, r, final, prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal(await W.runDrawingGroupStoredVerify({ corePropertiesSource: src(emptyDoc), v, r: { ok: true, persistence: { state: 'UNSAVED' } }, final, prePackageBytes: bytesOf(emptyDoc) }), null, 'nothing saved: nothing to verify');
  assert.equal(await W.runDrawingGroupStoredVerify({ corePropertiesSource: src(emptyDoc), v, r, final: { execution: { appliedOperations: [] } }, prePackageBytes: bytesOf(emptyDoc) }), null, 'a step that did not apply is not verified');
  const base = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const bad = W.applyDrawingGroupStoredVerify(base, lostName); assert.equal(bad.ok, false); assert.equal(bad.code, 'DRAWING_GROUP_NOT_STORED'); assert.match(bad.reason, /name-lost \(want "Beta"/);
  const nm = W.applyDrawingGroupStoredVerify(base, { status: 'NOT_MEASURED', failureReason: 'denied' }); assert.equal(nm.ok, false); assert.equal(nm.code, 'DRAWING_GROUP_VERIFY_NOT_MEASURED');
  const good = W.applyDrawingGroupStoredVerify(base, ok); assert.equal(good.ok, true); assert.equal(good.persistence.drawingGroupStored.status, 'VERIFIED');
  assert.equal(W.applyDrawingGroupStoredVerify(base, null), base);
});

test('runDrawingGroupStoredVerify (ungroup, REAL reader): a saved group WITHOUT a usable docPr id is verified by its member signature; the cause is never swallowed -- the receipt names it (the LIVE defect: reason "null")', async () => {
  const noIdGroup = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${WP}><w:body><w:p><w:r><w:drawing><wp:anchor><wp:docPr name="Group"/><wp:extent cx="400" cy="100"/><a:graphic><a:graphicData><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>${xf([0, 0], [400, 100], [0, 0], [400, 100])}</wpg:grpSpPr>${wsp(10, 'M1', [0, 0], [100, 50])}${wsp(11, 'M2', [200, 0], [100, 50])}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body></w:document>`;
  const ustep = { intent: 'ungroup_drawing', group: SEL(A1) }; const planned = planOk(ustep);
  const sigOf = grp => dg.groupSignature(grp);
  const pre = require('../../src/adapters/docx/group-stored-xml.cjs').storedGroups(noIdGroup).groups[0];
  assert.equal(pre.docPrId, null, 'the fixture reproduces the unusable docPr id');
  const mkFinal = ev => ({ execution: { appliedOperations: [{ operationId: planned.id, status: 'APPLIED', evidence: { ok: true, evidence: ev } }] } });
  // the REAL path: the executor's APPLIED entry carries verifyPrimitive()'s evidence, derived from the BEFORE observation's enrichment (the stored groups of the pre-package)
  const slotPara = `<w:p><w:r><w:t>${A1}</w:t></w:r></w:p>`; const preDoc = noIdGroup.replace('<w:body>', `<w:body>${slotPara}`);
  const preStored = require('../../src/adapters/docx/group-stored-xml.cjs').storedGroups(preDoc).groups;
  const uBefore = { primary: prim([], `<p>${A1}</p><p></p>`), enrichment: { shapeGroups: { reconciled: true, reason: null, groups: preStored } } };
  const uvp = dg.verifyPrimitive(planned, uBefore, { primary: prim([row(0, A1), row(1, '')], `<p>${A1}</p><p></p>`) });
  assert.equal(uvp.ok, true); assert.equal(typeof uvp.evidence.groupSignature, 'string', 'the signature must come out of verifyPrimitive (the CLASSIFY evidence never reaches the receipt)');
  const v = { fileId: '1', task: { steps: [ustep] } }; const r = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const src = xml => ({ readPackage: async () => ({ ok: true, bytes: bytesOf(xml) }) });
  const run = (afterXml, ev) => W.runDrawingGroupStoredVerify({ corePropertiesSource: src(afterXml), v, r, final: mkFinal(ev), prePackageBytes: bytesOf(noIdGroup) });
  const ok = await run(emptyDoc, uvp.evidence);
  assert.equal(ok.status, 'VERIFIED', JSON.stringify(ok)); assert.equal(ok.detail.remainingNestedGroups, 0);
  const notDone = await run(noIdGroup, uvp.evidence);
  assert.equal(notDone.status, 'MISMATCH'); assert.equal(notDone.failureReason, 'target-group-signature-still-present');
  const blind = await run(emptyDoc, { groupDocPrId: null }); // the evidence carried no signature
  assert.equal(blind.status, 'NOT_MEASURED'); assert.equal(blind.failureReason, 'target-group-signature-unknown', 'the family\'s own cause rides on the TOP level (it used to be null)');
  const rec = W.applyDrawingGroupStoredVerify({ ok: true, persistence: {} }, blind); assert.match(rec.reason, /target-group-signature-unknown/); assert.doesNotMatch(rec.reason, /: null$/);
  assert.match(W.applyDrawingGroupStoredVerify({ ok: true, persistence: {} }, notDone).reason, /target-group-signature-still-present/);
});

test('the tool: both steps validate through the registered schema; the refusal texts reach the caller; the descriptions name the verify', () => {
  assert.equal(W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'group_drawings', members: [SEL(A1), SEL(A2, 2)] }] } }).ok, true);
  assert.equal(W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'ungroup_drawing', group: SEL(A1) }] } }).ok, true);
  const one = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'group_drawings', members: [SEL(A1)] }] } }); assert.equal(one.ok, false); assert.match(one.reason, /group-needs-at-least-two-members/);
  assert.equal(W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'group_drawings', members: [SEL(A1), SEL(A2)], name: 'x' }] } }).ok, false);
  assert.equal(W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'ungroup_drawing', members: [SEL(A1)] }] } }).ok, false);
  assert.match(W.DOCX_STEP_SCHEMAS.group_drawings.description, /DRAWING_GROUP_NOT_STORED/); assert.match(W.DOCX_STEP_SCHEMAS.ungroup_drawing.description, /DRAWING_GROUP_NOT_STORED/);
});
