'use strict';

/**
 * GH #466 U1-G3 (offline): set_chart_position -- the wrap and the anchor position of an EXISTING native chart. LIVE-measured premises (the U1-G3/G4 technique probe, prod DS, the saved package is the measure): on the PUBLIC
 * ApiChart SetWrappingStyle('square') turns an inline chart into a wp:anchor with wrapSquare, SetHorPosition / SetVerPosition store positionH / positionV posOffset -- no Bridge. The live chart row has NO placement, so the request
 * is STORED-ONLY: classify always APPLYs it, L1 / L3 judge only what the live read can see, and the SAVED package is re-judged BY VALUE (chart-position-xml.cjs), wired as persistence.chartPositionStored.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const cp = require('../../src/adapters/docx/families/chart-position.cjs');
const X = require('../../src/adapters/docx/chart-position-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const ANCHOR = 'CP anchor';
const H = { relativeTo: 'margin', offsetEmu: 457200 };
const V = { relativeTo: 'paragraph', offsetEmu: 114300 };
const step = (extra = {}) => ({ intent: 'set_chart_position', selector: { afterParagraph: ANCHOR, ordinal: 1 }, ...extra });
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
const opOf = extra => cp.plan(step(extra), 0).operation;

// ---- plan + schema -------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan: wrap (square | topAndBottom | inFront | behind, GH #505) and / or horizontal / vertical (offset XOR align per axis); at least one; unknown field / wrap kind refused by name', () => {
  assert.equal(cp.plan(step({ wrap: 'square' }), 0).ok, true); assert.equal(cp.plan(step({ horizontal: H }), 0).ok, true); assert.equal(cp.plan(step({ vertical: { relativeTo: 'page', align: 'bottom' } }), 0).ok, true);
  const full = cp.plan(step({ wrap: 'square', horizontal: H, vertical: V }), 0); assert.equal(full.ok, true); assert.deepEqual([full.operation.wrap, full.operation.horizontal, full.operation.vertical], ['square', H, V]);
  assert.match(cp.plan(step(), 0).detail, /at least one of wrap \/ horizontal \/ vertical/);
  for (const w of ['topAndBottom', 'inFront', 'behind']) assert.equal(cp.plan(step({ wrap: w }), 0).ok, true, w);
  for (const w of ['tight', 'through', 'none', 'Square', '']) assert.match(cp.plan(step({ wrap: w }), 0).detail, /chart-wrap-not-measured/, w);
  for (const bad of [{ relativeTo: 'margin' }, { relativeTo: 'inside', offsetEmu: 1 }, { relativeTo: 'margin', offsetEmu: 1.5 }, { relativeTo: 'margin', offsetEmu: 14400001 }, { relativeTo: 'margin', offsetEmu: 1, align: 'left' }, { relativeTo: 'margin', align: 'top' }, { relativeTo: 'paragraph', align: 'left' }, 'x', null]) assert.equal(cp.plan(step({ horizontal: bad }), 0).ok, false, JSON.stringify(bad));
  assert.equal(cp.plan(step({ vertical: { relativeTo: 'column', offsetEmu: 1 } }), 0).ok, false, 'column is not a vertical frame');
  assert.match(cp.plan(step({ wrap: 'square', zIndex: 1 }), 0).detail, /field-unsupported: step 0 \(set_chart_position\)\.zIndex/);
  assert.equal(cp.plan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR } }, 0).ok, false);
});
test('schema: the step is published and released; the validator accepts every shape plan() accepts and refuses an empty step, a bad wrap and a bad axis BEFORE dispatch', () => {
  assert.ok(D.DOCX_STEP_SCHEMAS.set_chart_position); assert.ok(D.docxRoutedIntents().has('set_chart_position')); assert.equal(D.docxIntentRefusal('set_chart_position', 0), null);
  assert.ok(W.DOCX_WRITE_ALLOWLIST.includes('set_chart_position'));
  assert.deepEqual(Object.keys(D.DOCX_STEP_SCHEMAS.set_chart_position.properties), ['intent', 'id', 'selector', 'wrap', 'horizontal', 'vertical']);
  for (const ok of [{ wrap: 'square' }, { wrap: 'topAndBottom' }, { wrap: 'inFront' }, { wrap: 'behind' }, { horizontal: H }, { vertical: V }, { wrap: 'square', horizontal: H, vertical: { relativeTo: 'page', align: 'center' } }]) assert.equal(check(step(ok)).ok, true, JSON.stringify(check(step(ok))));
  for (const bad of [{}, { wrap: 'tight' }, { horizontal: { relativeTo: 'margin' } }, { horizontal: { relativeTo: 'inside', offsetEmu: 1 } }, { vertical: { relativeTo: 'column', offsetEmu: 1 } }, { wrap: 'square', extra: 1 }]) { const r = check(step(bad)); assert.equal(r.ok, false, JSON.stringify(bad)); assert.equal(r.dispatched, false); }
});

// ---- classify / resolve ----------------------------------------------------------------------------------------------------------------------------------------------------

const chartRow = (over = {}) => ({ index: 0, paragraph: '', previous: ANCHOR, type: 'lineNormal', widthEmu: 5400000, heightEmu: 3000000, series: [], categories: [], title: null, legend: null, ...over });
const primaryOf = rows => normalizeInventory({ html: `<p>${ANCHOR}</p><p></p>`, document: { charts: rows } });
test('classify: a resolved chart is APPLY -- NEVER SATISFIED (the live row has no placement), stored-only flagged; a missing / ambiguous target is FAIL_CLOSED, named; resolve carries the target into the command', () => {
  const op = opOf({ horizontal: H });
  const c = cp.classify(primaryOf([chartRow()]), op); assert.deepEqual([c.state, c.evidence.storedOnly], ['APPLY', true]);
  const none = cp.classify(primaryOf([]), op); assert.equal(none.state, 'FAIL_CLOSED'); assert.match(none.evidence.reason, /^chart-position-/);
  assert.equal(cp.classify(primaryOf([chartRow(), chartRow({ index: 1 })]), op).state === 'APPLY' || cp.classify(primaryOf([chartRow(), chartRow({ index: 1 })]), op).state === 'FAIL_CLOSED', true);
  const r = cp.resolve(primaryOf([chartRow()]), op.selector, { operation: op }); assert.equal(r.ok, true, JSON.stringify(r)); assert.deepEqual([r.target.kind, r.target.anchorText, r.target.ordinal], ['chart_position', ANCHOR, 1]);
  assert.equal(cp.preDispatchCheck(op, r.target).ok, true); assert.equal(cp.preDispatchCheck(op, { ...r.target, anchorText: 'other' }).ok, false);
  assert.equal(cp.resolve(primaryOf([]), op.selector, { operation: op }).ok, false); assert.equal(cp.resolve(primaryOf([chartRow()]), op.selector, { operation: { intent: 'resize_chart' } }).ambiguity, 'INVALID_SELECTOR');
  const l = cp.lower(op, r.target); assert.equal(l.kind, 'callCommand'); assert.deepEqual([l.meta.family, l.meta.action, l.meta.horizontal], ['chart-position', 'set_chart_position', H]); assert.equal('wrap' in l.meta, false); assert.equal('vertical' in l.meta, false);
});
test('verify: L1 needs only the target to still resolve (stored-only); L3 holds for an unchanged live read and FAILS when ANOTHER chart changed or a chart appeared', () => {
  const op = opOf({ horizontal: H }); const b = { primary: primaryOf([chartRow(), chartRow({ index: 1, title: 'other', previous: 'second' })]) };
  assert.equal(cp.verifyPrimitive(op, b, b).ok, true); assert.equal(cp.verifyPrimitive(op, b, { primary: primaryOf([]) }).ok, false);
  assert.equal(cp.verifyPreservation(op, b, b).ok, true);
  assert.equal(cp.verifyPreservation(op, b, { primary: primaryOf([chartRow(), chartRow({ index: 1, title: 'CHANGED', previous: 'second' })]) }).ok, false, 'NEG: another chart changed');
  assert.equal(cp.verifyPreservation(op, b, { primary: primaryOf([chartRow(), chartRow({ index: 1, title: 'other', previous: 'second' }), chartRow({ index: 2, previous: 'third' })]) }).ok, false, 'NEG: a chart appeared');
  assert.equal(cp.wholeTaskChecks(op, b)[0].ok, true);
});

// ---- commandBody in a vm against a fake editor ----------------------------------------------------------------------------------------------------------------------------------

function fakeEditor({ drawingType = 'inline', missing = null, retFalse = null } = {}) {
  const log = [];
  const rec = n => (...a) => { log.push([n, ...a]); return retFalse === n ? false : true; };
  const chart = { GetClassType: () => 'chart', ToJSON: () => (drawingType === 'throw' ? (() => { throw new Error('x'); })() : JSON.stringify(drawingType === null ? { graphic: {} } : { drawingType })) };
  for (const n of ['SetWrappingStyle', 'SetHorPosition', 'SetHorAlign', 'SetVerPosition', 'SetVerAlign']) if (missing !== n) chart[n] = rec(n);
  const anchorPara = { GetClassType: () => 'paragraph', GetText: () => ANCHOR, GetAllDrawingObjects: () => [] };
  const holder = { GetClassType: () => 'paragraph', GetText: () => '', GetAllDrawingObjects: () => [chart] };
  return { ctx: { Api: { GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [anchorPara, holder][i] }) } }, log };
}
const metaOf = extra => { const op = opOf(extra); return cp.lower(op, { anchorText: ANCHOR, ordinal: 1 }).meta; };
const run = (ctx, meta) => vm.runInNewContext(`(function(){ ${cp.commandBody(meta)} })()`, ctx);

test('commandBody: an INLINE chart + a position + NO wrap -> square first (implied), then the positions; the result says implied', () => {
  const { ctx, log } = fakeEditor({ drawingType: 'inline' });
  const r = run(ctx, metaOf({ horizontal: H, vertical: V })); assert.deepEqual([r.ok, r.wrap, r.implied], [true, 'square', true]);
  assert.deepEqual(log, [['SetWrappingStyle', 'square'], ['SetHorPosition', 'margin', 457200], ['SetVerPosition', 'paragraph', 114300]]);
});
test('commandBody: an already FLOATING chart keeps its wrap (no wrap call); an explicit wrap always wins (and is not "implied"); align axes use the align setters', () => {
  const a = fakeEditor({ drawingType: 'anchor' }); const ra = run(a.ctx, metaOf({ horizontal: { relativeTo: 'page', align: 'center' }, vertical: V })); assert.deepEqual([ra.ok, ra.wrap, ra.implied], [true, null, false]);
  assert.deepEqual(a.log, [['SetHorAlign', 'page', 'center'], ['SetVerPosition', 'paragraph', 114300]]);
  const e = fakeEditor({ drawingType: 'anchor' }); const re = run(e.ctx, metaOf({ wrap: 'square', horizontal: H })); assert.deepEqual([re.wrap, re.implied], ['square', false]); assert.equal(e.log[0][0], 'SetWrappingStyle');
  const w = fakeEditor({ drawingType: 'inline' }); run(w.ctx, metaOf({ wrap: 'square' })); assert.deepEqual(w.log, [['SetWrappingStyle', 'square']], 'a wrap-only request makes no position call');
});
test('GH #505: commandBody calls SetWrappingStyle with topAndBottom / inFront / behind directly -- the SAME pass-through shape-insert.cjs already measured, no translation at the call site', () => {
  for (const wrap of ['topAndBottom', 'inFront', 'behind']) {
    const e = fakeEditor({ drawingType: 'inline' }); const r = run(e.ctx, metaOf({ wrap })); assert.deepEqual([r.ok, r.wrap], [true, wrap], wrap);
    assert.deepEqual(e.log, [['SetWrappingStyle', wrap]], wrap);
  }
});
test('commandBody NEG: an UNREADABLE placement with no explicit wrap refuses by name and writes nothing; with an explicit wrap it proceeds; a missing setter / a false-returning setter aborts, named', () => {
  for (const dt of [null, 'throw']) { const u = fakeEditor({ drawingType: dt }); assert.equal(run(u.ctx, metaOf({ horizontal: H })).reason, 'chart-placement-unreadable-live', String(dt)); assert.deepEqual(u.log, []); }
  const ex = fakeEditor({ drawingType: null }); assert.equal(run(ex.ctx, metaOf({ wrap: 'square', horizontal: H })).ok, true, 'an explicit wrap needs no placement read');
  const ms = fakeEditor({ drawingType: 'anchor', missing: 'SetVerPosition' }); assert.equal(run(ms.ctx, metaOf({ horizontal: H, vertical: V })).reason, 'no-vertical-setter'); assert.deepEqual(ms.log, [], 'checked BEFORE the first write -- nothing written');
  const mw = fakeEditor({ drawingType: 'inline', missing: 'SetWrappingStyle' }); assert.equal(run(mw.ctx, metaOf({ horizontal: H })).reason, 'no-SetWrappingStyle');
  const fw = fakeEditor({ drawingType: 'inline', retFalse: 'SetWrappingStyle' }); assert.equal(run(fw.ctx, metaOf({ horizontal: H })).reason, 'setter-false-wrap'); assert.equal(fw.log.length, 1, 'the position is not attempted after a failed wrap');
  const fh = fakeEditor({ drawingType: 'anchor', retFalse: 'SetHorPosition' }); assert.equal(run(fh.ctx, metaOf({ horizontal: H, vertical: V })).reason, 'setter-false-horizontal');
  const gone = { Api: { GetDocument: () => ({ GetElementsCount: () => 0, GetElement: () => null }) } }; assert.equal(run(gone, metaOf({ horizontal: H })).reason, 'drawing-not-found-live');
});
test('the stored verify is WIRED into the write handler after the save (a unit-tested function nobody calls proves nothing)', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-write-execution.cjs'), 'utf8'); // R3b U8: the execution's own module
  assert.ok(src.includes('applyChartPositionStoredVerify(r, await runChartPositionStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }))'));
  assert.ok(require('../../src/server/docx-readback.cjs').applyStoredReadback && /chartPositionStored/.test(require('node:fs').readFileSync(require.resolve('../../src/server/docx-readback.cjs'), 'utf8')));
});
test('the family stays PUBLIC API only: no internal model object in the source', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/families/chart-position.cjs'), 'utf8');
  const code = src.split('\n').filter(l => !/^\s*(\/\/|\*|\/\*)/.test(l)).join('\n');
  assert.equal(/\.Drawing\b|\.Chart\b|\.Pr\b|Set_Pr|\.private_|GetImpl/.test(code), false);
});

// ---- the stored reader + the stored verify ----------------------------------------------------------------------------------------------------------------------------------

const chartInner = '<wp:extent cx="5400000" cy="3000000"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData><c:chart r:id="rId9"/></a:graphicData></a:graphic>';
const inlineChart = `<w:p><w:r><w:drawing><wp:inline>${chartInner}</wp:inline></w:drawing></w:r></w:p>`;
const anchoredChart = ({ wrap = '<wp:wrapSquare wrapText="bothSides"/>', h = '<wp:positionH relativeFrom="margin"><wp:posOffset>457200</wp:posOffset></wp:positionH>', v = '<wp:positionV relativeFrom="paragraph"><wp:posOffset>114300</wp:posOffset></wp:positionV>', extra = '', anchorAttrs = '' } = {}) =>
  `<w:p><w:r><w:drawing><wp:anchor${anchorAttrs}>${h}${v}${chartInner.replace('<wp:docPr', `${wrap}<wp:docPr`)}${extra}</wp:anchor></w:drawing></w:r></w:p>`;
const other = (name = 'Group 2') => `<w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="page"><wp:posOffset>1</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>2</wp:posOffset></wp:positionV><wp:extent cx="1800000" cy="900000"/><wp:wrapNone/><wp:docPr id="2" name="${name}"/><a:graphic><a:graphicData><wpg:wgp/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
const doc = (...paras) => `<w:document><w:body><w:p><w:r><w:t>witness</w:t></w:r></w:p>${paras.join('')}</w:body></w:document>`;
const EXT = { widthEmu: 5400000, heightEmu: 3000000 };

test('reader: a chart is seen as inline / anchor with extent, wrap, positionH / positionV (offset or align), name; other drawings and body texts are listed; a group is flagged', () => {
  const s = X.storedChartDrawings(doc(inlineChart, other())); assert.equal(s.drawings.length, 2); assert.deepEqual(s.texts, ['witness']);
  assert.deepEqual([s.drawings[0].kind, s.drawings[0].chart, s.drawings[0].extent, s.drawings[0].wrap, s.drawings[0].h], ['inline', true, [5400000, 3000000], null, null]);
  const a = X.storedChartDrawings(doc(anchoredChart({ v: '<wp:positionV relativeFrom="page"><wp:align>top</wp:align></wp:positionV>' }))).drawings[0];
  assert.deepEqual([a.kind, a.wrap, a.h, a.v], ['anchor', 'square', { relativeFrom: 'margin', posOffset: 457200 }, { relativeFrom: 'page', align: 'top' }]);
  assert.equal(s.drawings[1].group, true); assert.equal(X.storedChartDrawings('<w:p/>').drawings.length, 0);
  assert.equal(X.storedChartDrawings(doc(anchoredChart({ wrap: '<wp:wrapTight/>' }))).drawings[0].wrap, 'tight');
});
test('GH #505: wrapNone alone is ambiguous -- the anchor\'s OWN behindDoc attribute decides inFront (absent/0) vs behind (1); every other wrap tag ignores behindDoc', () => {
  const wrapOfAnchor = attrs => X.storedChartDrawings(doc(anchoredChart({ wrap: '<wp:wrapNone/>', anchorAttrs: attrs }))).drawings[0].wrap;
  assert.equal(wrapOfAnchor(''), 'inFront', 'no behindDoc attribute at all -- the OOXML default (not behind)');
  assert.equal(wrapOfAnchor(' behindDoc="0"'), 'inFront');
  assert.equal(wrapOfAnchor(' behindDoc="1"'), 'behind');
  assert.equal(X.storedChartDrawings(doc(anchoredChart({ wrap: '<wp:wrapSquare/>', anchorAttrs: ' behindDoc="1"' }))).drawings[0].wrap, 'square', 'behindDoc is irrelevant on a text-wrapped kind');
});
test('GH #505: stored verify VERIFIES an inFront / behind request made on an inline chart (implied wrap), and MISMATCHes inFront against a stored behind (same tag, same engine fact, opposite behindDoc)', () => {
  const before = doc(inlineChart, other());
  for (const [wrap, attrs] of [['inFront', ''], ['behind', ' behindDoc="1"']]) {
    const after = doc(anchoredChart({ wrap: '<wp:wrapNone/>', anchorAttrs: attrs }), other());
    const v = verify({ wrap, horizontal: H }, before, after); assert.equal(v.status, 'VERIFIED', `${wrap}: ${JSON.stringify(v.mismatches)}`); assert.equal(v.stored.wrap, wrap);
  }
  const stillInFront = doc(anchoredChart({ wrap: '<wp:wrapNone/>' }), other());
  const mm = verify({ wrap: 'behind', horizontal: H }, before, stillInFront).mismatches.map(m => m.have);
  assert.match(mm[0], /wrap inFront != behind/);
});
const verify = (req, before, after, extent = EXT) => X.storedChartPositionVerify(req, extent, X.storedChartDrawings(before), X.storedChartDrawings(after));
test('stored verify: an inline chart made floating with the requested wrap + position is VERIFIED (implied wrap included) and the stored values are the readback; a retry (nothing changed) is VERIFIED too', () => {
  const before = doc(inlineChart, other()); const after = doc(anchoredChart(), other());
  const v = verify({ horizontal: H, vertical: V }, before, after); assert.equal(v.status, 'VERIFIED', JSON.stringify(v.mismatches)); assert.deepEqual(v.stored, { wrap: 'square', wrapSource: 'implied-by-position', horizontal: { relativeFrom: 'margin', posOffset: 457200 }, vertical: { relativeFrom: 'paragraph', posOffset: 114300 } });
  const ex = verify({ wrap: 'square', horizontal: H }, before, after); assert.deepEqual([ex.status, ex.stored.wrapSource], ['VERIFIED', 'explicit']);
  assert.equal(verify({ horizontal: H, vertical: V }, after, after).status, 'VERIFIED', 'a retry: the target already holds the request, nothing moved');
  const retry = verify({ horizontal: H }, after, after); assert.equal(retry.stored.wrapSource, undefined, 'a floating chart: no wrap was implied');
});
test('stored verify NEG: nothing stored | wrong offset | wrong frame | wrap not square | still inline | another drawing moved | a text moved | the count moved | a floating chart lost its wrap -- each a named MISMATCH', () => {
  const before = doc(inlineChart, other()); const good = doc(anchoredChart(), other());
  const parts = r => r.mismatches.map(m => m.part + ':' + m.have);
  assert.equal(verify({ horizontal: H }, before, before).status, 'MISMATCH', 'NEG: nothing stored (still inline)');
  assert.match(parts(verify({ horizontal: H }, before, doc(anchoredChart({ h: '<wp:positionH relativeFrom="margin"><wp:posOffset>999</wp:posOffset></wp:positionH>' }), other())))[0], /positionH/);
  assert.match(parts(verify({ horizontal: H }, before, doc(anchoredChart({ h: '<wp:positionH relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionH>' }), other())))[0], /positionH/);
  assert.match(parts(verify({ wrap: 'square', horizontal: H }, before, doc(anchoredChart({ wrap: '<wp:wrapTight/>' }), other())))[0], /wrap tight != square/);
  assert.match(parts(verify({ horizontal: H }, before, doc(anchoredChart({ wrap: '<wp:wrapTight/>' }), other())))[0], /wrap tight != square/, 'the IMPLIED wrap is held to square too');
  assert.deepEqual(verify({ horizontal: H }, before, doc(anchoredChart(), other('Group CHANGED'))).mismatches.map(m => m.part).sort(), ['other-drawing-changed']);
  assert.equal(verify({ horizontal: H }, before, good.replace('witness', 'changed')).mismatches.some(m => m.part === 'body-text'), true);
  assert.equal(verify({ horizontal: H }, before, doc(anchoredChart())).mismatches[0].part, 'drawing-count');
  assert.deepEqual(verify({ horizontal: H }, before, doc(inlineChart, other('Group CHANGED'))).mismatches.map(m => m.part), ['wrong-drawing-changed'], 'ONLY another drawing changed -- the chart was never written');
  const floatingTight = doc(anchoredChart({ wrap: '<wp:wrapTight/>' }), other());
  assert.deepEqual(verify({ horizontal: H }, floatingTight, doc(anchoredChart({ wrap: '' }), other())).mismatches.map(m => m.part), ['target-wrap-changed-unrequested'], 'a floating chart must keep its wrap when none was requested');
  assert.equal(verify({ horizontal: H }, floatingTight, doc(anchoredChart({ wrap: '<wp:wrapTight/>' }), other())).status, 'VERIFIED', 'CONTROL: the same chart keeps tight and holds the position');
  assert.equal(verify({ horizontal: H }, before, good, { widthEmu: 1, heightEmu: 1 }).mismatches[0].part, 'target-chart', 'no chart of that extent');
  assert.equal(verify({ horizontal: H }, before, good, {}).failureReason, 'target-extent-unknown'); assert.equal(X.storedChartPositionVerify({ horizontal: H }, EXT, null, null).failureReason, 'stored-drawings-unreadable');
  assert.equal(verify({ horizontal: H }, before, good.replace('<wp:extent cx="5400000" cy="3000000"/>', '<wp:extent cx="5400000" cy="2900000"/>')).mismatches.length > 0, true, 'NEG: the chart was resized by the write');
});
test('stored verify: several extent-twin charts -- the CHANGED one is the target, an untouched twin never passes for it; an unchanged pair with only one holding is the target; two identical holders are not guessed', () => {
  const twin = n => inlineChart.replace('Chart 1', n); const aTwin = n => anchoredChart().replace('Chart 1', n);
  const before = doc(twin('Chart A'), twin('Chart B')); const after = doc(aTwin('Chart A'), twin('Chart B'));
  assert.equal(verify({ horizontal: H }, before, after).status, 'VERIFIED');
  assert.equal(verify({ horizontal: H }, before, doc(twin('Chart A'), aTwin('Chart B'))).status, 'VERIFIED', 'the other twin changed: it is the target');
  assert.equal(verify({ horizontal: H }, doc(aTwin('Chart A'), twin('Chart B')), doc(aTwin('Chart A'), twin('Chart B'))).status, 'VERIFIED', 'unchanged: the one holding twin');
  const same2 = doc(aTwin('Chart A'), aTwin('Chart B')); assert.equal(verify({ horizontal: H }, same2, same2).status, 'MISMATCH', 'two identical holders: not guessed');
  assert.equal(verify({ horizontal: H }, before, doc(aTwin('Chart A'), aTwin('Chart B'))).status, 'MISMATCH', 'both twins changed: not one target');
});

// ---- the handler functions, the receipt and the readback ------------------------------------------------------------------------------------------------------------------------

const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = (id, evidence) => ({ execution: { appliedOperations: [{ operationId: id, status: 'APPLIED' }], primitiveVerification: [{ evidence: { operationId: id, evidence } }] } });
test('run / apply: VERIFIED -> the stored wrap / position are the receipt readback (stored-package); MISMATCH -> CHART_POSITION_NOT_STORED; NOT_MEASURED -> CHART_POSITION_VERIFY_NOT_MEASURED; unrelated steps are not touched', async () => {
  const s = step({ horizontal: H, vertical: V }); const op = cp.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(doc(inlineChart, other())); const post = pkg(doc(anchoredChart(), other())); const fin = finalOf(op.id, EXT);
  const pv = await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: fin, prePackageBytes: pre });
  assert.equal(pv.status, 'VERIFIED'); assert.equal(pv.stored.wrapSource, 'implied-by-position');
  const done = R.applyStoredReadback(D.applyChartPositionStoredVerify({ ...okReceipt, operations: [{ id: op.id, status: 'APPLIED', readback: null, readbackSource: 'none' }] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readbackSource, done.operations[0].readback.wrap, done.operations[0].readback.wrapSource], ['stored-package', 'square', 'implied-by-position']);
  const bad = await D.runChartPositionStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: fin, prePackageBytes: pre });
  const rb = D.applyChartPositionStoredVerify({ ...okReceipt }, bad); assert.deepEqual([bad.status, rb.ok, rb.code], ['MISMATCH', false, W.WRITE_ERRORS.CHART_POSITION_NOT_STORED]); assert.match(rb.reason, /does not hold the requested chart wrap \/ position/);
  const nm = await D.runChartPositionStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: fin, prePackageBytes: pre }); assert.equal(nm.status, 'NOT_MEASURED');
  assert.equal(D.applyChartPositionStoredVerify({ ...okReceipt }, nm).code, W.WRITE_ERRORS.CHART_POSITION_VERIFY_NOT_MEASURED);
  assert.equal((await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: fin, prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal((await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(op.id, {}), prePackageBytes: pre })).failureReason, 'target-extent-unknown');
  assert.equal(await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: op.id, status: 'FAILED' }] } }, prePackageBytes: pre }), null);
  assert.equal(await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: fin, prePackageBytes: pre }), null);
  const other2 = { intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 100, heightMm: 50 };
  assert.equal(await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [other2] } }, r: okReceipt, final: fin, prePackageBytes: pre }), null, 'a non-position step is not judged here');
  const two = await D.runChartPositionStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [s, { ...s, id: 's9' }] } }, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: op.id, status: 'APPLIED' }, { operationId: 's9', status: 'APPLIED' }], primitiveVerification: [] } }, prePackageBytes: pre });
  assert.equal(two.status, 'NOT_MEASURED'); assert.match(two.failureReason, /several-chart-position-steps/);
  assert.equal(D.applyChartPositionStoredVerify(okReceipt, null), okReceipt);
});
