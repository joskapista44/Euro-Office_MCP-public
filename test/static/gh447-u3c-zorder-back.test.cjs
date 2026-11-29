'use strict';

/**
 * GH #447 U3c: `set_z_order { to: 'back' }` -- the complement of 'front', shipped as a measured
 * product write intent (module header, z-order.cjs). Covers: schema acceptance, the SATISFIED/
 * APPLY direction (min instead of max), `lower()` routing to the NEW `commandBodyBack`, the
 * generated body's own cross-kind "others" enumeration + ATOMIC pre-flight (string-content checks,
 * the SAME convention U2f's own test already uses for `commandBody`), the extended
 * `verifyPreservationCore` (BOTH kinds multiset-checked for 'back', not just op.kind) and
 * `wholeTaskChecks` (BOTH kinds scanned for a leftover duplicate), and `storedFrontVerify` against
 * the document MINIMUM instead of the maximum.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

// ---- the tool's own JSON-schema enum accepts 'back' (plan() alone is unreachable if this gate refuses first) ----

test("the set_z_order tool schema's own `to` enum includes 'back' (plan() is unreachable if the schema itself refuses the value first)", () => {
  const { DOCX_STEP_SCHEMAS_ALL } = require('../../src/server/docx-write-tools.cjs');
  assert.deepEqual(DOCX_STEP_SCHEMAS_ALL.set_z_order.properties.to.enum, ['front', 'back']);
});

// ---- plan(): 'back' is accepted, 'forward'/'backward' are still refused ------------------------

test("plan(): to:'back' is accepted for both kind:'image' and kind:'shape'", () => {
  const img = zOrder.plan({ intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST' } }, 0);
  assert.equal(img.ok, true);
  assert.equal(img.operation.to, 'back');
  const shp = zOrder.plan({ intent: 'set_z_order', kind: 'shape', to: 'back', selector: { afterParagraph: 'ANCHOR' } }, 0);
  assert.equal(shp.ok, true);
  assert.equal(shp.operation.to, 'back');
});

test("plan(): to:'forward'/'backward' are still refused, named, same as any other unsupported value", () => {
  for (const to of ['forward', 'backward', 'middle']) {
    const r = zOrder.plan({ intent: 'set_z_order', kind: 'image', to, selector: { paragraph: 'HOST' } }, 0);
    assert.equal(r.ok, false);
    assert.match(r.detail, /only supports to: 'front' or 'back'/);
  }
});

// ---- classify (classifyCore via classify): SATISFIED-at-min / APPLY-with-min-target -----------

const IMG_ROW = (index, relativeHeight) => ({ index, paragraph: 'HOST', placement: 'floating' });
function enrichmentOf(imageByIndex) { return { zOrder: { reconciled: true, imageByIndex, shapeByIndex: {} } }; }

test("classify: to:'back', the target is ALREADY the minimum -- SATISFIED, never APPLY", () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const primary = { document: { images: [IMG_ROW(0, 10)] } };
  const ctx = { enrichment: enrichmentOf({ 0: 10, 1: 50 }) };
  // targetRowFor needs image.targetRow to resolve -- use the REAL target row shape from image.cjs's own contract
  const row = { index: 0, paragraph: 'HOST', placement: 'floating' };
  primary.document.images = [row, { index: 1, paragraph: 'OTHER', placement: 'floating' }];
  const out = zOrder.classify(primary, op, ctx);
  assert.equal(out.state, 'SATISFIED');
  assert.equal(out.evidence.relativeHeight, 10);
});

test("classify: to:'back', the target is NOT yet the minimum -- APPLY, targetRelativeHeight is the document MIN (not max)", () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const primary = { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating' },
    { index: 1, paragraph: 'OTHER', placement: 'floating' },
  ] } };
  const ctx = { enrichment: enrichmentOf({ 0: 50, 1: 10 }) };
  const out = zOrder.classify(primary, op, ctx);
  assert.equal(out.state, 'APPLY');
  assert.equal(out.evidence.relativeHeight, 50);
  assert.equal(out.evidence.targetRelativeHeight, 10, 'back wants the MIN, not the max');
});

test("classify: to:'front' is UNCHANGED by this unit -- still wants the MAX, SATISFIED only at the max", () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'HOST', ordinal: 1 } };
  const primary = { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating' },
    { index: 1, paragraph: 'OTHER', placement: 'floating' },
  ] } };
  const ctx = { enrichment: enrichmentOf({ 0: 10, 1: 50 }) };
  const out = zOrder.classify(primary, op, ctx);
  assert.equal(out.state, 'APPLY');
  assert.equal(out.evidence.targetRelativeHeight, 50);
});

// ---- lower(): GH #447 U3d -- 'back' now lowers into an ARRAY, one element per `target.others`
// entry, each using the UNCHANGED commandBody (reused verbatim, parameterized by that other's own
// descriptor); 'front' is a single object, unaffected. See the U3d block (resolve/othersFor/
// allShapeDescriptors/lower) in z-order.cjs for the full reasoning -- the OLD commandBodyBack
// (one callCommand looping over every "other") is REMOVED, not just unreached: LIVE measurement
// found that shape to be the root cause of the back-path's own
// EXECUTION_FAILED/forceSave-unavailable symptom.

test("lower(): to:'back' returns an ARRAY, one element per target.others entry, each a separate callCommand via the UNCHANGED commandBody", () => {
  const op = { kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = {
    kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1,
    others: [
      { kind: 'image', imageIndex: 1, expectedParagraph: 'OTHER-IMG' },
      { kind: 'shape', anchorText: 'OTHER-ANCHOR', ordinal: 1 },
    ],
  };
  const lowered = zOrder.lower(op, target);
  assert.ok(Array.isArray(lowered), 'to:\'back\' must lower into an array, not a single command');
  assert.equal(lowered.length, 2);
  for (const cmd of lowered) { assert.equal(cmd.kind, 'callCommand'); assert.equal(cmd.meta.action, 'zOrderBack'); }
  // element 0 (kind:'image') uses commandBody's IMAGE branch, addressed by ITS OWN descriptor
  assert.equal(lowered[0].meta.kind, 'image');
  assert.equal(lowered[0].meta.imageIndex, 1);
  assert.ok(lowered[0].body.includes('z-order-image-not-found-live'));
  assert.ok(!lowered[0].body.includes('findDrawingParaIndex'), "an image-kind other's body must be the IMAGE branch, not the shape chain-walk");
  // element 1 (kind:'shape') uses commandBody's SHAPE branch, addressed by ITS OWN descriptor
  assert.equal(lowered[1].meta.kind, 'shape');
  assert.equal(lowered[1].meta.anchorText, 'OTHER-ANCHOR');
  assert.ok(lowered[1].body.includes('z-order-shape-gone-live'));
  assert.ok(lowered[1].body.includes('findDrawingParaIndex'));
});

test("lower(): to:'back' with ZERO others would starve the generic empty-sequence refusal in adapter.cjs (this family's own contract -- never a silently-ok zero-element array)", () => {
  const op = { kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1, others: [] };
  const lowered = zOrder.lower(op, target);
  assert.deepEqual(lowered, [], 'an empty others list lowers into an empty array -- adapter.cjs refuses it named, this family never fabricates a placeholder command');
});

test("lower(): to:'front' (and the absence of `to`, matching every pre-U3c test fixture) still returns a SINGLE command via the UNCHANGED commandBody -- never an array", () => {
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1 };
  for (const to of ['front', undefined]) {
    const op = { kind: 'image', to, selector: { paragraph: 'HOST', ordinal: 1 } };
    const lowered = zOrder.lower(op, target);
    assert.ok(!Array.isArray(lowered), 'the front path must never become an array -- every OTHER family still expects a single object');
    assert.equal(lowered.meta.action, 'zOrderFront');
    assert.ok(lowered.body.includes('z-order-image-not-found-live'));
  }
});

// ---- othersFor / allShapeDescriptors: the NEW, purely stored-row addressing for "others" -------

const enrichmentBoth = (imageByIndex, shapeByIndex) => ({ zOrder: { reconciled: true, imageByIndex, shapeByIndex } });

test('othersFor: images -- every OTHER floating image row becomes a descriptor, by its own STORED index; the op\'s own target index is excluded; inline/non-body rows are not', () => {
  const primary = { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', part: 'body' },
    { index: 1, paragraph: 'OTHER', placement: 'floating', part: 'body' },
    { index: 2, paragraph: 'INLINE-HOST', placement: 'inline', part: 'body' },
  ], shapes: [] } };
  const op = { kind: 'image' };
  const targetRow = { index: 0 };
  const others = zOrder.othersFor(primary, op, targetRow, null, enrichmentBoth({ 0: 1, 1: 1 }, {}));
  assert.deepEqual(others, [{ kind: 'image', imageIndex: 1, expectedParagraph: 'OTHER' }]);
});

test('othersFor: shapes -- allShapeDescriptors finds every independent single-ordinal anchor, the op\'s own (anchorText, ordinal) excluded', () => {
  const shapes = [
    { previous: 'ANCHOR', paragraph: '', drawingType: 'anchor' }, // ANCHOR ordinal 1 -- the op's own target
    { previous: 'OTHER-ANCHOR', paragraph: '', drawingType: 'anchor' }, // OTHER-ANCHOR ordinal 1
  ];
  const all = zOrder.allShapeDescriptors(shapes);
  assert.deepEqual(all.map(d => [d.anchorText, d.ordinal]).sort(), [['ANCHOR', 1], ['OTHER-ANCHOR', 1]].sort());
  const primary = { document: { images: [], shapes } };
  const op = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const others = zOrder.othersFor(primary, op, null, 'ANCHOR', enrichmentBoth({}, { 0: 1, 1: 1 }));
  assert.deepEqual(others, [{ kind: 'shape', anchorText: 'OTHER-ANCHOR', ordinal: 1 }]);
});

test('allShapeDescriptors: a two-member chain at ONE anchor (ordinal 1 then 2, the SECOND member\'s own previous is the FIRST member\'s own empty host-paragraph text) resolves both, in order', () => {
  const shapes = [
    { previous: 'ANCHOR', paragraph: '', drawingType: 'anchor' }, // ordinal 1
    { previous: '', paragraph: '', drawingType: 'anchor' }, // ordinal 2, chained after ordinal 1 -- the ONLY anchor in this fixture, so no cross-anchor ambiguity
  ];
  const all = zOrder.allShapeDescriptors(shapes);
  assert.deepEqual(all.map(d => [d.anchorText, d.ordinal]), [['ANCHOR', 1], ['ANCHOR', 2]]);
});

test('RED: allShapeDescriptors returns null when TWO DIFFERENT anchors\' own walks both resolve to the SAME row (cross-anchor ambiguity -- never a silently doubled "other")', () => {
  const shapes = [
    { previous: 'ANCHOR', paragraph: '', drawingType: 'anchor' }, // ANCHOR ordinal 1
    { previous: '', paragraph: '', drawingType: 'anchor' }, // reachable as EITHER ANCHOR ordinal 2 OR OTHER-ANCHOR ordinal 2
    { previous: 'OTHER-ANCHOR', paragraph: '', drawingType: 'anchor' }, // OTHER-ANCHOR ordinal 1
  ];
  assert.equal(zOrder.allShapeDescriptors(shapes), null);
  const primary = { document: { images: [], shapes } };
  const op = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  assert.equal(zOrder.othersFor(primary, op, null, 'ANCHOR', enrichmentBoth({}, { 0: 1, 1: 1, 2: 1 })), null, 'othersFor must propagate the ambiguity as its own null, not swallow it');
});

test('othersFor: cross-family -- a shape op still returns every OTHER image too (GH #448\'s shared stacking space)', () => {
  const primary = { document: {
    images: [{ index: 0, paragraph: 'IMG', placement: 'floating', part: 'body' }],
    shapes: [{ previous: 'ANCHOR', paragraph: '', drawingType: 'anchor' }],
  } };
  const op = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const others = zOrder.othersFor(primary, op, null, 'ANCHOR', enrichmentBoth({ 0: 1 }, { 0: 1 }));
  assert.deepEqual(others, [{ kind: 'image', imageIndex: 0, expectedParagraph: 'IMG' }]);
});

test('RED: othersFor returns null (a named enumeration-incomplete failure, never a silent partial list) when its own row-based count disagrees with the ALREADY-RECONCILED z-order enrichment', () => {
  const primary = { document: { images: [{ index: 0, paragraph: 'HOST', placement: 'floating', part: 'body' }], shapes: [] } };
  const op = { kind: 'image' };
  const targetRow = { index: 0 };
  // the enrichment claims there SHOULD be a second floating image (index 1) that othersFor's own
  // row scan never found -- a MUTATION a real engine inconsistency could produce.
  const others = zOrder.othersFor(primary, op, targetRow, null, enrichmentBoth({ 0: 1, 1: 1 }, {}));
  assert.equal(others, null);
});

test("resolve(): to:'back' fails named (Z_ORDER_BACK_OTHERS_ENUMERATION_INCOMPLETE) rather than dispatch when othersFor cannot reconcile -- never a partial back", () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const primary = { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating' },
    { index: 1, paragraph: 'OTHER', placement: 'floating' },
  ] } };
  // enrichment disagrees with the row scan on purpose (claims a THIRD floating image, index 2, that is not in `images` at all)
  const ctx = { enrichment: { zOrder: { reconciled: true, imageByIndex: { 0: 50, 1: 10, 2: 5 }, shapeByIndex: {} } }, operation: op };
  const out = zOrder.resolve(primary, op.selector, ctx);
  assert.equal(out.ok, false);
  assert.equal(out.ambiguity, 'Z_ORDER_BACK_OTHERS_ENUMERATION_INCOMPLETE');
});

// ---- verifyPreservationCore (via verifyPreservation): 'back' multiset-checks BOTH kinds --------

const IMAGE_A = { widthEmu: 100, heightEmu: 200, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, part: 'body' };
const IMAGE_B = { widthEmu: 500, heightEmu: 600, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, part: 'body' };
const SHAPE_A = { widthEmu: 100, heightEmu: 200, drawingType: 'anchor', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, preset: 'rect', fill: 'A', stroke: 'A', text: null };
const SHAPE_B = { widthEmu: 500, heightEmu: 600, drawingType: 'anchor', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, preset: 'rect', fill: 'B', stroke: 'B', text: null };

test("verifyPreservation: to:'back' on a SHAPE target -- the IMAGE population is ALSO multiset-checked now (every other image's content, order-independent) -- a mutated/missing IMAGE content now FAILS, which 'front' would never have caught for a shape op", () => {
  const op = { kind: 'shape', to: 'back', preservationMode: 'PRIMITIVE_INTEGRAL', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const before = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  }, blocks: [] } };
  // the image's own content CHANGED (not just a refreshed id -- its actual geometry/placement did) -- this must FAIL for 'back'
  const afterMutated = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_B }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  }, blocks: [] } };
  const out = zOrder.verifyPreservation(op, before, afterMutated);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.imagesOk, false);
});

test("verifyPreservation: to:'back' -- EVERY other object of BOTH kinds getting a fresh `id` (content-key unchanged, since id is excluded from the key) still PASSES -- a refresh is not a mutation by this check's own contract", () => {
  const op = { kind: 'shape', to: 'back', preservationMode: 'PRIMITIVE_INTEGRAL', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const before = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }, { index: 1, paragraph: 'HOST2', placement: 'floating', ...IMAGE_B }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  }, blocks: [] } };
  // document order of the SAME content can shift after Copy()+Delete() -- shuffled, still a multiset match
  const afterRefreshed = { primary: { document: {
    images: [{ index: 1, paragraph: 'HOST2', placement: 'floating', ...IMAGE_B }, { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }],
    shapes: [{ index: 1, previous: '', paragraph: '', ...SHAPE_B }, { index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }],
  }, blocks: [] } };
  const out = zOrder.verifyPreservation(op, before, afterRefreshed);
  assert.equal(out.ok, true);
});

test("verifyPreservation: to:'front' is UNCHANGED -- a mutated image's content for a SHAPE-kind front op is NOT checked (front never touches the other kind at all)", () => {
  const op = { kind: 'shape', to: 'front', preservationMode: 'PRIMITIVE_INTEGRAL', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const before = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  }, blocks: [] } };
  const afterMutated = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_B }], // content DIFFERS -- ignored by 'front' for a shape op (same length, count-only)
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  }, blocks: [] } };
  const out = zOrder.verifyPreservation(op, before, afterMutated);
  assert.equal(out.ok, true, "'front' on a shape op only count-checks images, unchanged by this unit");
});

// ---- wholeTaskChecks: 'back' scans BOTH kinds for a leftover duplicate -------------------------

test("wholeTaskChecks: to:'back' -- a leftover duplicate in the IMAGE population FAILS even for a SHAPE op (both kinds are scanned), named with the failing kind", () => {
  const op = { id: 's0', kind: 'shape', to: 'back' };
  const finalObservation = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }, { index: 1, paragraph: 'HOST2', placement: 'floating', ...IMAGE_A }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }],
  } } };
  const checks = zOrder.wholeTaskChecks(op, finalObservation);
  assert.equal(checks[0].ok, false);
  assert.equal(checks[0].reason, 'z-order-wholetask-duplicate-content:image');
});

test("wholeTaskChecks: to:'back' -- no duplicate in either kind PASSES, delegated", () => {
  const op = { id: 's0', kind: 'shape', to: 'back' };
  const finalObservation = { primary: { document: {
    images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }],
    shapes: [{ index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A }, { index: 1, previous: '', paragraph: '', ...SHAPE_B }],
  } } };
  const checks = zOrder.wholeTaskChecks(op, finalObservation);
  assert.equal(checks[0].ok, true);
});

test("wholeTaskChecks: to:'front' keeps its ORIGINAL, unsuffixed reason strings (single kind only) -- no regression for the pre-U3c contract", () => {
  const op = { id: 's0', kind: 'image', to: 'front' };
  const finalObservation = { primary: { document: { images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A }, { index: 1, paragraph: 'HOST2', placement: 'floating', ...IMAGE_A }] } } };
  const checks = zOrder.wholeTaskChecks(op, finalObservation);
  assert.equal(checks[0].ok, false);
  assert.equal(checks[0].reason, 'z-order-wholetask-duplicate-content', 'no :kind suffix when only one kind is ever scanned');
});

// ---- storedFrontVerify: 'back' verifies against the document MINIMUM, not the maximum ----------

function anchorXml(relativeHeight, family) { return `<wp:anchor relativeHeight="${relativeHeight}">${family === 'image' ? '<pic:pic/>' : '<wps:wsp/>'}</wp:anchor>`; }
function docXml(anchors) { return `<w:document><w:body>${anchors.map(a => anchorXml(a.relativeHeight, a.family)).join('')}</w:body></w:document>`; }

test("storedFrontVerify: to:'back' -- VERIFIED when the target (by its carried-forward position) is now the document MIN among every floating object, cross-family", () => {
  const xml = docXml([{ relativeHeight: 5, family: 'image' }, { relativeHeight: 100, family: 'image' }, { relativeHeight: 50, family: 'shape' }]);
  const out = zOrder.storedFrontVerify({ kind: 'image', to: 'back' }, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'VERIFIED');
  assert.equal(out.relativeHeight, 5);
  assert.equal(out.targetRelativeHeight, 5);
});

test("RED: to:'back' -- MISMATCH when the target is NOT the document min (another floating object, cross-family, is lower) -- never a silent pass", () => {
  const xml = docXml([{ relativeHeight: 50, family: 'image' }, { relativeHeight: 100, family: 'image' }, { relativeHeight: 5, family: 'shape' }]);
  const out = zOrder.storedFrontVerify({ kind: 'image', to: 'back' }, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.relativeHeight, 50);
  assert.equal(out.targetRelativeHeight, 5);
});

test("storedFrontVerify: to:'front' is UNCHANGED -- still verifies against the MAX, not the min (no regression)", () => {
  const xml = docXml([{ relativeHeight: 999, family: 'image' }, { relativeHeight: 100, family: 'image' }, { relativeHeight: 500, family: 'shape' }]);
  const out = zOrder.storedFrontVerify({ kind: 'image', to: 'front' }, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'VERIFIED');
  assert.equal(out.targetRelativeHeight, 999);
});
