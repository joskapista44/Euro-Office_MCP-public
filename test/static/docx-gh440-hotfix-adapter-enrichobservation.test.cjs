'use strict';

/**
 * HOTFIX (dev-lead decision, GH #447/#448 kor4 follow-up): a dedicated test for
 * `docxAdapter.enrichObservation()` ITSELF -- not `attachFloatingAlign()` in isolation
 * (docx-gh440-u2-kor4-align-reconciliation.test.cjs already covers that). The bug this test
 * exists to prevent a recurrence of: adapter.cjs's own `enrichObservation` called
 * `attachFloatingAlign(bodyFloating, documentXml, null)` WITHOUT its 4th `family` argument,
 * which the kor4 fix made REQUIRED (filtering the stored anchor list to the caller's family
 * BEFORE the count check) -- every static test that existed before this one called the PURE
 * function directly, correctly, so none of them could ever have caught a broken CALL SITE one
 * layer up. This is exactly the gap zero named: "a mero-hiany maga is NEVESITENDO".
 *
 * A REAL zip (built via the system `zip` CLI, the SAME technique file-verifier.test.cjs already
 * uses) with a MIXED document -- one floating image anchor (stored align: left/top) and one
 * floating shape anchor -- is the discriminating case: a single-family document's own anchor
 * count would happen to match live.length even through the OLD (broken) 3-arg call, so only a
 * MIXED document actually exercises the family filter end to end.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

const made = [];
const mkdtempTracked = prefix => { const d = fs.mkdtempSync(path.join(os.tmpdir(), prefix)); made.push(d); return d; };
test.after(() => { for (const d of made) fs.rmSync(d, { recursive: true, force: true }); });

function buildZip(files) {
  const dir = mkdtempTracked('gh440hotfix-zip-');
  const names = Object.keys(files);
  for (const n of names) { fs.mkdirSync(path.dirname(path.join(dir, n)), { recursive: true }); fs.writeFileSync(path.join(dir, n), files[n]); }
  const zipPath = path.join(dir, '_.zip');
  execFileSync('zip', ['-q', zipPath, ...names], { cwd: dir });
  return fs.readFileSync(zipPath);
}

const MIXED_DOCUMENT_XML = `<w:document><w:body>` +
  `<w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH><wp:positionV relativeFrom="page"><wp:align>top</wp:align></wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>` +
  `<w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="column"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>200</wp:posOffset></wp:positionV><a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>` +
  `</w:body></w:document>`;

const primaryWith = images => Object.freeze({ document: Object.freeze({ images: Object.freeze(images) }) });

test('enrichObservation: a MIXED (image+shape) stored document reconciles the IMAGE align correctly through the FULL adapter call -- the hotfix for the missed 4th-argument call site', async () => {
  const bytes = buildZip({ 'word/document.xml': MIXED_DOCUMENT_XML });
  const readPackage = async () => ({ ok: true, bytes });
  const primary = primaryWith([{ index: 0, part: 'body', placement: 'floating', hAlign: 'outside', vAlign: 'outside' }]);

  const r = await docxAdapter.enrichObservation(null, primary, { readPackage });
  assert.equal(r.ok, true, JSON.stringify(r));
  const pa = r.enrichment.imagePlacementAlign;
  assert.equal(pa.reconciled, true, `imagePlacementAlign must reconcile on a mixed document -- got ${JSON.stringify(pa)} (reconciled:false here is EXACTLY the regression: the family filter silently excluded every stored anchor)`);
  assert.deepEqual(pa.byIndex[0], { hAlign: 'left', vAlign: 'top' }, 'the STORED align (left/top), not the live row\'s own (outside/outside), must win -- the whole point of this enrichment');
});

test('RED CONTROL: the OLD, broken call shape (attachFloatingAlign without its 4th argument) now THROWS, named, rather than silently degrading -- proving the hotfix would have caught the original regression immediately, in CI, without needing a mixed-document scenario at all', () => {
  const { attachFloatingAlign } = require('../../src/adapters/docx/image-shape-placement-align-xml.cjs');
  const xml = `<w:document><w:body><w:p><w:r><w:drawing><wp:anchor><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body></w:document>`;
  assert.throws(() => attachFloatingAlign([{ index: 0 }], xml, null), /family must be one of image\/shape/, 'a 3-argument call (the exact shape adapter.cjs\'s own enrichObservation used before this hotfix) must throw, never silently return reconciled:false');
});

test('a single-family (image-only) document still reconciles correctly -- the hotfix does not regress the already-working, non-mixed case', async () => {
  const imageOnlyXml = `<w:document><w:body><w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body></w:document>`;
  const bytes = buildZip({ 'word/document.xml': imageOnlyXml });
  const readPackage = async () => ({ ok: true, bytes });
  const primary = primaryWith([{ index: 0, part: 'body', placement: 'floating', hAlign: null, vAlign: null }]);
  const r = await docxAdapter.enrichObservation(null, primary, { readPackage });
  assert.equal(r.enrichment.imagePlacementAlign.reconciled, true);
  assert.deepEqual(r.enrichment.imagePlacementAlign.byIndex[0], { hAlign: 'right', vAlign: 'bottom' });
});

test('no floating images at all -- imagePlacementAlign reconciles trivially (0 == 0, true), on a real (empty-of-anchors) stored package', async () => {
  const bytes = buildZip({ 'word/document.xml': '<w:document><w:body><w:p><w:r><w:t>plain text, no drawing</w:t></w:r></w:p></w:body></w:document>' });
  let called = false;
  const readPackage = async () => { called = true; return { ok: true, bytes }; };
  const primary = primaryWith([]);
  const r = await docxAdapter.enrichObservation(null, primary, { readPackage });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(called, true, 'the hook must still fetch the package once, for storedTablesWithRevisionsIn/storedListsWithRevisionsIn -- unconditional, regardless of image count');
  assert.equal(r.enrichment.imagePlacementAlign.reconciled, true, JSON.stringify(r.enrichment.imagePlacementAlign));
  assert.deepEqual(r.enrichment.imagePlacementAlign.byIndex, {});
});
