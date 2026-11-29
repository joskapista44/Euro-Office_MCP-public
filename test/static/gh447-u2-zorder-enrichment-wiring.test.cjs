'use strict';

/**
 * GH #447 U2 REVIEW (the LIVE acceptance run's own finding): `set_z_order`'s own
 * classify()/verifyPrimitive() read relativeHeight from `ctx.enrichment.zOrder`
 * (families/z-order.cjs's own module header: there is no live-row fallback at all). The LIVE
 * acceptance run found every round FAIL_CLOSED on `z-order-enrichment-missing` -- NOT because
 * `enrichObservation` computed it wrong, but because adapter.cjs's own `observationRequestFor`
 * never asked for the REQUIRED enrichment for a set_z_order task in the first place: the hook was
 * never even CALLED (the SAME class of gap GH #440's own `imagePositionWanted` and GH #453's own
 * `formatChartWanted` each close for THEIR intent -- this one was simply missed when
 * families/z-order.cjs was wired in).
 *
 * A test that calls `enrichObservation` directly (as the OWN hotfix test for the #440 align
 * regression does) PASSES on the broken code too: the hook's own internals were always correct,
 * so direct-calling it hides exactly this bug. The gate below instead reproduces the REAL
 * dispatch: `observationRequestFor` decides REQUIRED/NONE, and `enrichObservation` is called ONLY
 * when it says REQUIRED -- the same policy gate core/observation/enrichment.cjs's own
 * `runEnrichment` applies in production (duplicated here, not imported: enrichment.cjs needs a
 * full session `handle`, out of scope for an offline unit test; the POLICY DECISION itself is the
 * thing under test, and it is a pure function of the task).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

const made = [];
const mkdtempTracked = prefix => { const d = fs.mkdtempSync(path.join(os.tmpdir(), prefix)); made.push(d); return d; };
test.after(() => { for (const d of made) fs.rmSync(d, { recursive: true, force: true }); });

function buildZip(files) {
  const dir = mkdtempTracked('gh447u2-zip-');
  const names = Object.keys(files);
  for (const n of names) { fs.mkdirSync(path.dirname(path.join(dir, n)), { recursive: true }); fs.writeFileSync(path.join(dir, n), files[n]); }
  const zipPath = path.join(dir, '_.zip');
  execFileSync('zip', ['-q', zipPath, ...names], { cwd: dir });
  return fs.readFileSync(zipPath);
}

/** the SAME policy-then-dispatch sequence core/observation/enrichment.cjs's own runEnrichment
 * applies in production: enrichObservation is called ONLY when observationRequestFor says
 * REQUIRED for THIS task -- never unconditionally. */
async function planClassifyChain(step, primary, bytes) {
  const task = { steps: [step] };
  const planned = planOperations(task);
  assert.equal(planned.ok, true, planned.detail);
  const op = planned.operations[0];
  const req = docxAdapter.observationRequestFor(task);
  let enrichment = {};
  if (req.enrichment === 'REQUIRED') {
    const e = await docxAdapter.enrichObservation(null, primary, { readPackage: async () => ({ ok: true, bytes }) });
    if (e.ok) enrichment = e.enrichment;
  }
  return { reqEnrichment: req.enrichment, classified: zOrder.classify(primary, op, { enrichment }) };
}

const MIXED_TWO_IMAGES_XML = `<w:document><w:body>` +
  `<w:p><w:r><w:t>LOW</w:t></w:r><w:drawing><wp:anchor relativeHeight="100"><wp:positionH relativeFrom="margin"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>100</wp:posOffset></wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:p>` +
  `<w:p><w:r><w:t>HIGH</w:t></w:r><w:drawing><wp:anchor relativeHeight="200"><wp:positionH relativeFrom="margin"><wp:posOffset>200</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>200</wp:posOffset></wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:p>` +
  `</w:body></w:document>`;
const primaryWithTwoImages = () => ({ document: { images: Object.freeze([
  { index: 0, part: 'body', placement: 'floating', paragraph: 'LOW' },
  { index: 1, part: 'body', placement: 'floating', paragraph: 'HIGH' },
]), shapes: Object.freeze([]) } });

test('observationRequestFor: a task carrying set_z_order asks for the REQUIRED package enrichment; every other task keeps NONE (the "0 calls" scope every sibling helper already protects)', () => {
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'set_z_order', kind: 'image', to: 'front', selector: { index: 0 } }] }).enrichment, 'REQUIRED');
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'resize_shape', selector: { afterParagraph: 'x' }, widthEmu: 1, heightEmu: 1 } ] }).enrichment, 'NONE');
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'square' }] }).enrichment, 'NONE');
});

test('RED CONTROL: classify() alone, handed the EXACT ctx shape the enrichment policy gap produced in production ({enrichment: {}}, never reached by enrichObservation at all) -- FAIL_CLOSED, named z-order-enrichment-missing. This is the LIVE symptom, reproduced offline -- it is NOT what this patch fixes (classify() was always correct); planClassifyChain below is.', () => {
  const primary = primaryWithTwoImages();
  const planned = planOperations({ steps: [{ intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'LOW' } }] });
  assert.equal(planned.ok, true, planned.detail);
  const c = zOrder.classify(primary, planned.operations[0], { enrichment: {} });
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'z-order-enrichment-missing');
});

test('integration (the fix): plan -> observationRequestFor (REQUIRED) -> enrichObservation -> classify, chained exactly as production dispatches it -- a set_z_order task now reaches a REAL zOrder enrichment end to end and leaves FAIL_CLOSED behind', async () => {
  const bytes = buildZip({ 'word/document.xml': MIXED_TWO_IMAGES_XML });
  const primary = primaryWithTwoImages();
  const step = { intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'LOW' } };
  const { reqEnrichment, classified } = await planClassifyChain(step, primary, bytes);
  assert.equal(reqEnrichment, 'REQUIRED');
  assert.notEqual(classified.state, 'FAIL_CLOSED', JSON.stringify(classified));
  assert.equal(classified.state, 'APPLY', JSON.stringify(classified));
  assert.equal(classified.evidence.relativeHeight < classified.evidence.targetRelativeHeight, true, JSON.stringify(classified));
});

test('integration: the ALREADY-highest image classifies SATISFIED through the SAME real chain -- the retry-identity path LIVE round (b)/(d) exercise, now reachable at all', async () => {
  const bytes = buildZip({ 'word/document.xml': MIXED_TWO_IMAGES_XML });
  const primary = primaryWithTwoImages();
  const step = { intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'HIGH' } };
  const { reqEnrichment, classified } = await planClassifyChain(step, primary, bytes);
  assert.equal(reqEnrichment, 'REQUIRED');
  assert.equal(classified.state, 'SATISFIED', JSON.stringify(classified));
});

test('integration: every OTHER docx intent (0 calls scope) -- planClassifyChain never calls enrichObservation for it, matching observationRequestFor\'s own NONE', async () => {
  const req = docxAdapter.observationRequestFor({ steps: [{ intent: 'resize_shape', selector: { afterParagraph: 'x' }, widthEmu: 1, heightEmu: 1 }] });
  assert.equal(req.enrichment, 'NONE');
});
