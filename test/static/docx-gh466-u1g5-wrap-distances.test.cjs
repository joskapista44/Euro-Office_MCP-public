'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #466 U1-G5 (offline): set_image_wrap_distances / set_shape_wrap_distances -- the four wrap distances of an already-floating image / shape.
 * The engine's SetDistances argument order is (left, top, right, bottom) (MEASURED live); the stored side is the PROOF (the live image row rounds, the shape row has none): the saved package's
 * <wp:anchor> list before vs after, judged by wrap-distance-xml.cjs and wired as persistence.wrapDistancesStored; the receipt readback is the STORED value.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const image = require('../../src/adapters/docx/families/image.cjs');
const shapeEdit = require('../../src/adapters/docx/families/shape-edit.cjs');
const X = require('../../src/adapters/docx/wrap-distance-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const DIST = { topEmu: 211111, bottomEmu: 222222, leftEmu: 233333, rightEmu: 244444 };
const IMG = { intent: 'set_image_wrap_distances', selector: { paragraph: 'host' }, distances: DIST };
const SHP = { intent: 'set_shape_wrap_distances', selector: { afterParagraph: 'host' }, distances: DIST };
const check = step => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [step] } });

// ---- schema + plan -----------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('both intents are published and released; a full four-side step validates, anything else is refused BEFORE dispatch', () => {
  for (const i of ['set_image_wrap_distances', 'set_shape_wrap_distances']) { assert.ok(D.DOCX_STEP_SCHEMAS[i], i); assert.ok(D.docxRoutedIntents().has(i)); assert.equal(D.docxIntentRefusal(i, 0), null); }
  assert.equal(check(IMG).ok, true); assert.equal(check(SHP).ok, true);
  const bad = [
    ['half quartet', { ...IMG, distances: { topEmu: 1, bottomEmu: 2 } }], ['no distances', { intent: IMG.intent, selector: IMG.selector }], ['extra side key', { ...SHP, distances: { ...DIST, centerEmu: 1 } }],
    ['non-integer', { ...IMG, distances: { ...DIST, topEmu: 1.5 } }], ['negative', { ...SHP, distances: { ...DIST, leftEmu: -1 } }], ['above 400 mm', { ...IMG, distances: { ...DIST, rightEmu: 14400001 } }],
    ['string', { ...SHP, distances: { ...DIST, topEmu: '1' } }], ['extra step field', { ...IMG, wrap: 'square' }],
  ];
  for (const [label, step] of bad) { const r = check(step); assert.equal(r.ok, false, label); assert.equal(r.stage, 'PRE_DISPATCH', label); assert.equal(r.dispatched, false, label); }
  assert.equal(check({ ...IMG, distances: { topEmu: 0, bottomEmu: 0, leftEmu: 0, rightEmu: 14400000 } }).ok, true, 'both range ends are valid');
});

test('plan(): the planner names the missing side / the bad value and carries exactly the four values', () => {
  const a = image.plan(IMG, 0); assert.equal(a.ok, true); assert.deepEqual(a.operation.distances, DIST);
  const b = shapeEdit.plan(SHP, 0); assert.equal(b.ok, true); assert.deepEqual(b.operation.distances, DIST);
  assert.match(image.plan({ ...IMG, distances: { topEmu: 1 } }, 0).detail, /missing bottomEmu, leftEmu, rightEmu/);
  assert.match(shapeEdit.plan({ ...SHP, distances: { ...DIST, bottomEmu: 1.5 } }, 0).detail, /distances\.bottomEmu must be an integer 0\.\.14400000/);
  for (const bad of [-1, 14400001]) { assert.match(image.plan({ ...IMG, distances: { ...DIST, rightEmu: bad } }, 0).detail, /distances\.rightEmu must be an integer 0\.\.14400000/, `image ${bad}`); assert.match(shapeEdit.plan({ ...SHP, distances: { ...DIST, topEmu: bad } }, 0).detail, /distances\.topEmu must be an integer 0\.\.14400000/, `shape ${bad}`); }
  assert.match(image.plan({ ...IMG, zIndex: 1 }, 0).detail, /field-unsupported: step 0 \(set_image_wrap_distances\)\.zIndex/);
  assert.match(shapeEdit.plan({ ...SHP, wrap: 'square' }, 0).detail, /field-unsupported: step 0 \(set_shape_wrap_distances\)\.wrap/);
});

// ---- classify: floating only, never SATISFIED -----------------------------------------------------------------------------------------------------------------------------------

const imgPrimary = placement => ({ document: { images: [{ index: 0, part: 'body', paragraph: 'host', placement, widthEmu: 914400, heightEmu: 914400, wrap: 'square', hRel: 'column', hAlign: null, hOffset: 0, vRel: 'paragraph', vAlign: null, vOffset: 0, distT: 211111, distB: 222222, distL: 233333, distR: 244444 }] }, blocks: [{ kind: 'paragraph', text: 'host' }] });
const shpPrimary = drawingType => ({ document: { shapes: [{ text: '', widthEmu: 1800000, heightEmu: 900000, paragraph: '', previous: 'host', drawingType, wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0 }] }, blocks: [{ kind: 'paragraph', text: 'host' }, { kind: 'paragraph', text: '' }] });

test('classify: a floating image / shape is APPLY -- NEVER SATISFIED, even when the live row already shows the same values (the live read rounds / is absent); inline is refused BY NAME, nothing dispatched', () => {
  const iop = image.plan(IMG, 0).operation; const sop = shapeEdit.plan(SHP, 0).operation;
  const a = image.classify(imgPrimary('floating'), iop, {}); assert.equal(a.state, 'APPLY', 'the live row holds exactly the wanted values and it is STILL APPLY');
  assert.equal(image.classify(imgPrimary('inline'), iop, {}).evidence.reason, 'image-wrap-distances-requires-floating-source');
  assert.equal(shapeEdit.classify(shpPrimary('anchor'), sop, {}).state, 'APPLY');
  assert.equal(shapeEdit.classify(shpPrimary('inline'), sop, {}).evidence.reason, 'shape-wrap-distances-requires-floating-source');
});

// ---- the ARGUMENT ORDER (L, T, R, B) -- a (t, b, l, r) call must fail --------------------------------------------------------------------------------------------------------

test('lower(): the setter is called with (left, top, right, bottom) -- the MEASURED engine order; a (t, b, l, r) call is a different array', () => {
  const want = [DIST.leftEmu, DIST.topEmu, DIST.rightEmu, DIST.bottomEmu]; assert.deepEqual(want, [233333, 211111, 244444, 222222]);
  assert.deepEqual(X.setDistancesArgs(DIST), want);
  assert.notDeepEqual(X.setDistancesArgs(DIST), [DIST.topEmu, DIST.bottomEmu, DIST.leftEmu, DIST.rightEmu], 'NEG: the naive (t, b, l, r) order is NOT what the engine takes');
  const li = image.lower(image.plan(IMG, 0).operation, { kind: 'image', imageIndex: 0, expectedParagraph: null }); assert.deepEqual(li.meta.distArgs, want); assert.equal(li.meta.action, 'imageSetWrapDistances');
  const ls = shapeEdit.lower(shapeEdit.plan(SHP, 0).operation, { anchorText: 'host', ordinal: 1 }); assert.deepEqual(ls.meta.distArgs, want); assert.equal(ls.meta.action, 'set_shape_wrap_distances');
  for (const l of [li, ls]) { assert.match(l.body, /SetDistances\(m\.distArgs\[0\], m\.distArgs\[1\], m\.distArgs\[2\], m\.distArgs\[3\]\)/); new Function(l.body); }
});

// ---- L1 + wholeTask ------------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('L1 proves only what is provable in-session (still floating, size kept) and carries the extent the stored verify needs; a changed size or an inline result is NOT ok', () => {
  const iop = image.plan(IMG, 0).operation; const sop = shapeEdit.plan(SHP, 0).operation;
  const ok = image.verifyPrimitive(iop, { primary: imgPrimary('floating') }, { primary: imgPrimary('floating') }); assert.equal(ok.ok, true); assert.deepEqual([ok.evidence.widthEmu, ok.evidence.heightEmu], [914400, 914400]);
  assert.equal(image.verifyPrimitive(iop, { primary: imgPrimary('floating') }, { primary: imgPrimary('inline') }).ok, false);
  const grown = imgPrimary('floating'); grown.document.images[0].widthEmu = 1; assert.equal(image.verifyPrimitive(iop, { primary: imgPrimary('floating') }, { primary: grown }).ok, false);
  const so = shapeEdit.verifyPrimitive(sop, { primary: shpPrimary('anchor') }, { primary: shpPrimary('anchor') }); assert.equal(so.ok, true); assert.deepEqual([so.evidence.widthEmu, so.evidence.heightEmu], [1800000, 900000]);
  assert.equal(shapeEdit.verifyPrimitive(sop, { primary: shpPrimary('anchor') }, { primary: shpPrimary('inline') }).ok, false);
  assert.equal(image.wholeTaskChecks(iop, { primary: imgPrimary('floating') })[0].ok, true); assert.equal(shapeEdit.wholeTaskChecks(sop, { primary: shpPrimary('anchor') })[0].ok, true);
});

// ---- the stored judge -----------------------------------------------------------------------------------------------------------------------------------------------------------------------

const anchorXml = (cx, cy, d, extra = '') => `<wp:anchor ${['distT', 'distB', 'distL', 'distR'].map((s, i) => (d[i] === null ? '' : `${s}="${d[i]}"`)).join(' ')} simplePos="0" ${extra}><wp:extent cx="${cx}" cy="${cy}"/><wp:wrapSquare wrapText="bothSides"/></wp:anchor>`;
const docOf = anchors => `<w:body>${anchors.map(a => `<w:p><w:r><w:drawing>${a}</w:drawing></w:r></w:p>`).join('')}</w:body>`;
const STORED = [DIST.topEmu, DIST.bottomEmu, DIST.leftEmu, DIST.rightEmu];
const EXT = { widthEmu: 914400, heightEmu: 914400 };
const BEFORE = X.storedWrapAnchors(docOf([anchorXml(914400, 914400, [1, 2, 3, 4]), anchorXml(1800000, 900000, [5, 6, 7, 8]), anchorXml(1371600, 1371600, [9, 10, 11, 12])]));
const afterWith = (tgt, mid = [5, 6, 7, 8], wit = [9, 10, 11, 12]) => X.storedWrapAnchors(docOf([anchorXml(914400, 914400, tgt), anchorXml(1800000, 900000, mid), anchorXml(1371600, 1371600, wit)]));

test('storedWrapAnchors: wp:inline is not an anchor, a missing attribute is null (never 0), document order', () => {
  const a = X.storedWrapAnchors(`<w:body><wp:inline distT="0"><wp:extent cx="1" cy="1"/></wp:inline>${anchorXml(10, 20, [1, null, 3, 4])}</w:body>`);
  assert.equal(a.length, 1); assert.deepEqual(a[0].dist, [1, null, 3, 4]); assert.deepEqual([a[0].cx, a[0].cy], [10, 20]);
  assert.deepEqual(X.storedWrapAnchors(''), []);
});

test('storedWrapDistanceVerify: VERIFIED exactly when the target anchor holds the four values and nothing else moved; every other outcome is a NAMED MISMATCH / NOT_MEASURED', () => {
  const ok = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith(STORED)); assert.equal(ok.status, 'VERIFIED'); assert.deepEqual(ok.stored, DIST);
  const rewrite = X.storedWrapDistanceVerify(DIST, EXT, afterWith(STORED), afterWith(STORED)); assert.equal(rewrite.status, 'VERIFIED', 'a re-write of the same values: the anchor already holds them, nothing moved');
  const unchanged = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith([1, 2, 3, 4])); assert.equal(unchanged.status, 'MISMATCH', 'the write did not land');
  const perm = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith([DIST.bottomEmu, DIST.rightEmu, DIST.topEmu, DIST.leftEmu])); assert.equal(perm.status, 'MISMATCH', 'the swapped-order storage the FIRST (t,b,l,r) probe saw is NEVER a success'); assert.ok(perm.mismatches.some(m => /^target\.dist/.test(m.part)));
  const partial = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith([DIST.topEmu, DIST.bottomEmu, DIST.leftEmu, 4])); assert.equal(partial.status, 'MISMATCH'); assert.deepEqual(partial.mismatches.map(m => m.part), ['target.distR']);
  const other = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith(STORED, [5, 6, 7, 99])); assert.equal(other.status, 'MISMATCH'); assert.equal(other.mismatches[0].part, 'other-anchor-changed');
  const witness = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith(STORED, [5, 6, 7, 8], [9, 10, 11, 0])); assert.equal(witness.status, 'MISMATCH', 'the witness anchor moved');
  const wrongOnly = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, afterWith([1, 2, 3, 4], STORED)); assert.equal(wrongOnly.status, 'MISMATCH'); assert.equal(wrongOnly.mismatches[0].part, 'wrong-anchor-changed', 'the values landed on ANOTHER drawing');
  const count = X.storedWrapDistanceVerify(DIST, EXT, BEFORE, BEFORE.slice(1)); assert.equal(count.status, 'MISMATCH'); assert.equal(count.mismatches[0].part, 'anchor-count');
  assert.equal(X.storedWrapDistanceVerify(DIST, { widthEmu: 5, heightEmu: 5 }, BEFORE, afterWith(STORED)).mismatches[0].part, 'target-anchor', 'no anchor of the target extent');
  const attr = X.storedWrapAnchors(docOf([anchorXml(914400, 914400, STORED, 'locked="1"'), anchorXml(1800000, 900000, [5, 6, 7, 8]), anchorXml(1371600, 1371600, [9, 10, 11, 12])]));
  assert.ok(X.storedWrapDistanceVerify(DIST, EXT, BEFORE, attr).mismatches.some(m => m.part === 'target-anchor-other-attributes-changed'), 'another attribute of the target moved with the write');
  assert.equal(X.storedWrapDistanceVerify(DIST, EXT, null, afterWith(STORED)).status, 'NOT_MEASURED'); assert.equal(X.storedWrapDistanceVerify(DIST, null, BEFORE, afterWith(STORED)).status, 'NOT_MEASURED');
});

// ---- the wiring: run + apply + readback -----------------------------------------------------------------------------------------------------------------------------------------

const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const source = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'gone' }) });
const okReceipt = () => ({ ok: true, operations: [{ id: 's0', status: 'APPLIED' }], persistence: { state: 'FORCESAVE_CONFIRMED' } });
const v = { fileId: '7', task: { steps: [IMG] } };
const finalOf = ev => ({ execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }], primitiveVerification: [{ verdict: 'PASS', evidence: { ok: true, operationId: 's0', evidence: ev } }] } });
const beforeBytes = pkg(docOf([anchorXml(914400, 914400, [1, 2, 3, 4]), anchorXml(1800000, 900000, [5, 6, 7, 8])]));
const afterBytes = d => pkg(docOf([anchorXml(914400, 914400, d), anchorXml(1800000, 900000, [5, 6, 7, 8])]));
const L1EV = { index: 0, placement: 'floating', widthEmu: 914400, heightEmu: 914400, sizeKept: true };

test('run + apply: the saved package holds the four values -> VERIFIED, the receipt stays ok, the readback is the STORED value (stored-package, integers)', async () => {
  const pv = await D.runWrapDistancesStoredVerify({ corePropertiesSource: source(afterBytes(STORED)), v, r: okReceipt(), final: finalOf(L1EV), prePackageBytes: beforeBytes });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, DIST);
  const r0 = R.applyReadback(okReceipt(), finalOf(L1EV), v); assert.equal(r0.operations[0].readbackSource, 'none', 'no live extractor: the live row rounds');
  const r = R.applyStoredReadback(D.applyWrapDistancesStoredVerify(r0, pv));
  assert.equal(r.ok, true); assert.equal(r.persistence.wrapDistancesStored.status, 'VERIFIED');
  assert.deepEqual([r.operations[0].readback, r.operations[0].readbackSource], [DIST, 'stored-package']); assert.equal('readbackReason' in r.operations[0], false);
});

test('run + apply for a SHAPE step: the same stored proof and the same stored-package readback (the shape row has no distance field, the saved package is the only proof)', async () => {
  const sv = { fileId: '7', task: { steps: [SHP] } };
  const sev = { anchor: 'host', drawingType: 'anchor', widthEmu: 1800000, heightEmu: 900000, sizeKept: true };
  const bytes = d => pkg(docOf([anchorXml(914400, 914400, [1, 2, 3, 4]), anchorXml(1800000, 900000, d)]));
  const pv = await D.runWrapDistancesStoredVerify({ corePropertiesSource: source(bytes(STORED)), v: sv, r: okReceipt(), final: finalOf(sev), prePackageBytes: bytes([5, 6, 7, 8]) });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, DIST);
  const r = R.applyStoredReadback(D.applyWrapDistancesStoredVerify(R.applyReadback(okReceipt(), finalOf(sev), sv), pv));
  assert.deepEqual([r.operations[0].readback, r.operations[0].readbackSource], [DIST, 'stored-package']);
  const miss = await D.runWrapDistancesStoredVerify({ corePropertiesSource: source(bytes([5, 6, 7, 8])), v: sv, r: okReceipt(), final: finalOf(sev), prePackageBytes: bytes([5, 6, 7, 8]) });
  assert.equal(miss.status, 'MISMATCH', 'the shape write did not land');
});

test('NEGATIVE: the write saved but the package does not hold the values -> MISMATCH, ok:false, code WRAP_DISTANCES_NOT_STORED, the readback is the stored (old) value, never the request', async () => {
  const pv = await D.runWrapDistancesStoredVerify({ corePropertiesSource: source(afterBytes([1, 2, 3, 4])), v, r: okReceipt(), final: finalOf(L1EV), prePackageBytes: beforeBytes });
  assert.equal(pv.status, 'MISMATCH'); const r = R.applyStoredReadback(D.applyWrapDistancesStoredVerify(okReceipt(), pv));
  assert.equal(r.ok, false); assert.equal(r.code, 'WRAP_DISTANCES_NOT_STORED'); assert.equal(W.WRITE_ERRORS.WRAP_DISTANCES_NOT_STORED, 'WRAP_DISTANCES_NOT_STORED'); assert.match(r.reason, /target\.distT \(want 211111, stored 1\)/);
});

test('NOT_MEASURED paths flip ok with the named twin code and never claim success; nothing to verify -> null (the receipt is untouched)', async () => {
  const base = { v, r: okReceipt(), final: finalOf(L1EV), prePackageBytes: beforeBytes };
  const a = await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: null }); assert.equal(a.failureReason, 'no-broker-package-source');
  const b = await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: source(afterBytes(STORED)), prePackageBytes: null }); assert.equal(b.failureReason, 'no-before-package');
  const c = await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: source(null) }); assert.equal(c.status, 'NOT_MEASURED');
  const d = await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: source(afterBytes(STORED)), final: finalOf({ index: 0 }) }); assert.equal(d.status, 'NOT_MEASURED'); assert.equal(d.failureReason, 'target-extent-unknown');
  const r = D.applyWrapDistancesStoredVerify(okReceipt(), a); assert.equal(r.ok, false); assert.equal(r.code, 'WRAP_DISTANCES_VERIFY_NOT_MEASURED');
  assert.equal(await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: source(afterBytes(STORED)), r: { ok: true, persistence: { state: 'NOT_SAVED' } } }), null, 'not saved: nothing to verify');
  assert.equal(await D.runWrapDistancesStoredVerify({ ...base, corePropertiesSource: source(afterBytes(STORED)), final: { execution: { appliedOperations: [{ operationId: 's0', status: 'SATISFIED' }] } } }), null, 'a step that was not APPLIED');
  const okR = okReceipt(); assert.equal(D.applyWrapDistancesStoredVerify(okR, null), okR);
});

test('WIRING GUARD (structural): the wrap-distance stored verify runs before the stored-readback overlay, which runs before the z-order verify', () => {
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8');
  const at = t => { const i = src.indexOf(t); assert.notEqual(i, -1, t); return i; };
  assert.ok(at('r = applyWrapDistancesStoredVerify(') < at('r = applyStoredReadback(r);') && at('r = applyStoredReadback(r);') < at('r = applyZOrderStoredVerify('));
});
