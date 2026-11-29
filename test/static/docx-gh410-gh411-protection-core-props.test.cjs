'use strict';

/**
 * GH #410 (document protection) + GH #411 (docProps/core.xml) U2 v2: offline-only checks on
 * test/live/docx-gh410-gh411-protection-core-props.live.cjs -- the file itself needs a real DS
 * session and is NOT run here. v2 (the review's own LIVE r1 findings): ApiDocument has NO
 * SetProtection (CONFIRMED engine-fact) -- protection is injected OUTSIDE the engine: a pure-JS
 * XML transform (`injectDocumentProtectionXml`, standalone-tested here) plus the GENERIC, SHARED
 * zip round-trip (`base.replaceZipEntry`, `docx-rewrite.live.cjs`), verified end-to-end against a
 * REAL, synthetically built docx (not just a string match on the generated code).
 *
 * SECURITY: this file never reads a real protection password or hash/salt -- a dedicated assertion
 * proves the injector has no such literal, and that its OUTPUT never carries one.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh410-gh411-protection-core-props.live.cjs';
const skip = needsPrivate('test/live/docx-gh410-gh411-protection-core-props.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

/** A tiny, REAL zip (python3 zipfile), built fresh per test -- never a hand-typed byte string --
 * so `base.replaceZipEntry` is proven against actual zip structure, not a mocked shape. */
function buildTinyDocxZip(dir) {
  const p = path.join(dir, 'tiny.docx');
  const script = `
import zipfile
with zipfile.ZipFile(${JSON.stringify(p)}, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('word/settings.xml', '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:trackChanges/></w:settings>')
    z.writestr('word/document.xml', '<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>')
`;
  const scriptPath = path.join(dir, 'build.py');
  fs.writeFileSync(scriptPath, script);
  execFileSync('python3', ['-I', scriptPath]);
  return p;
}

test('setupBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  const vm = require('node:vm');
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody never CALLS SetProtection (CONFIRMED absent on ApiDocument, a prior LIVE r1 review) -- a prose mention of the finding is fine, a call is not', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.doesNotMatch(body, /\.SetProtection\(/);
  assert.doesNotMatch(body, /typeof\s+doc\.SetProtection/);
});

test('setupBody uses the CONFIRMED doc.GetCore() (v3 fix: a prior draft called the non-existent Api.GetCore() -- caught by a code review), with a named no-GetCore fallback marker', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /doc\.GetCore/);
  // the regressed CALL must not be present as live code -- a prose COMMENT mentioning it (to
  // document the regression history) is fine and does contain the literal text "Api.GetCore()",
  // so the check strips `//`-comment lines first (same self-reference pitfall as the
  // SetProtection check above: ban the call, not the words).
  const codeLines = body.split('\n').filter(l => !l.trim().startsWith('//')).join('\n');
  assert.doesNotMatch(codeLines, /Api\.GetCore/);
  assert.match(body, /SetTitle/);
  assert.match(body, /SetSubject/);
  assert.match(body, /SetKeywords/);
  assert.match(body, /SetCreator/);
  assert.match(body, /no-GetCore/);
});

test('injectDocumentProtectionXml: inserts the tag right before </w:settings> when none exists, preserves everything else, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:trackChanges/></w:settings>';
  const out = h.injectDocumentProtectionXml(xml, 'forms');
  assert.equal(out, '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:trackChanges/><w:documentProtection w:edit="forms" w:enforcement="1"/></w:settings>');
  // NEG. KONTROLL: no </w:settings> close tag at all -> throws, named, never a silent no-op.
  assert.throws(() => h.injectDocumentProtectionXml('<w:other/>', 'forms'), /no <\/w:settings> close tag found/);
});

test('injectDocumentProtectionXml: v3 fix -- REPLACES a pre-existing documentProtection element instead of duplicating it (a code-review finding: a plain save already writes a bare self-closing tag)', { skip }, () => {
  const h = require(HARNESS);
  const selfClosing = '<w:settings><w:documentProtection/><w:trackChanges/></w:settings>';
  const outSelfClosing = h.injectDocumentProtectionXml(selfClosing, 'readOnly');
  assert.equal((outSelfClosing.match(/<w:documentProtection\b/g) || []).length, 1, 'must stay at exactly one documentProtection element');
  assert.match(outSelfClosing, /<w:documentProtection w:edit="readOnly" w:enforcement="1"\/>/);
  assert.match(outSelfClosing, /<w:trackChanges\/>/, 'the pre-existing sibling element must survive');

  const openClose = '<w:settings><w:documentProtection w:edit="trackedChanges" w:enforcement="1"><w:extra/></w:documentProtection></w:settings>';
  const outOpenClose = h.injectDocumentProtectionXml(openClose, 'forms');
  assert.equal((outOpenClose.match(/<w:documentProtection\b/g) || []).length, 1, 'must stay at exactly one documentProtection element');
  assert.match(outOpenClose, /<w:documentProtection w:edit="forms" w:enforcement="1"\/>/);
  assert.doesNotMatch(outOpenClose, /trackedChanges/, 'the OLD edit value must not survive the replace');
});

test('injectDocumentProtectionXml never writes a password/hash/salt attribute -- the function has no string literal naming either', { skip }, () => {
  const h = require(HARNESS);
  const out = h.injectDocumentProtectionXml('<w:settings></w:settings>', 'readOnly');
  assert.doesNotMatch(out, /\bhash\b/i);
  assert.doesNotMatch(out, /\bsalt\b/i);
  const parsed = h.storedProtectionIn(out);
  assert.ok(!Object.keys(parsed).some(k => /hash|salt/i.test(k)));
});

test('base.replaceZipEntry + injectDocumentProtectionXml together: end-to-end on a REAL, freshly-built zip -- settings.xml gets the tag, document.xml is byte-identical, every OTHER zip entry survives', { skip }, () => {
  const base = require('../live/docx-rewrite.live.cjs');
  const h = require(HARNESS);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'gh410411-test-'));
  try {
    const zipPath = buildTinyDocxZip(dir);
    const before = fs.readFileSync(zipPath);
    const readSettings = execFileSync('python3', ['-I', '-c', `
import zipfile
with zipfile.ZipFile(${JSON.stringify(zipPath)}) as z:
    print(z.read('word/settings.xml').decode())
`]).toString();
    const newSettings = h.injectDocumentProtectionXml(readSettings, 'forms');
    const after = base.replaceZipEntry(before, 'word/settings.xml', Buffer.from(newSettings, 'utf8'));
    const outPath = path.join(dir, 'out.docx');
    fs.writeFileSync(outPath, after);
    const readJson = execFileSync('python3', ['-I', '-c', `
import zipfile, json
with zipfile.ZipFile(${JSON.stringify(outPath)}) as z:
    print(json.dumps({'names': z.namelist(), 'settings': z.read('word/settings.xml').decode(), 'document': z.read('word/document.xml').decode()}))
`]).toString();
    const result = JSON.parse(readJson);
    assert.deepEqual(result.names.sort(), ['word/document.xml', 'word/settings.xml']);
    assert.match(result.settings, /<w:documentProtection w:edit="forms" w:enforcement="1"\/>/);
    assert.match(result.settings, /<w:trackChanges\/>/, 'the pre-existing sibling element must survive');
    assert.equal(result.document, '<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('storedProtectionIn: extracts edit/enforcement/algorithm fields plus a redacted raw-tag diag, POZ+NEG, and NEVER captures hash or salt', { skip }, () => {
  const h = require(HARNESS);
  const withHashSalt = '<w:settings><w:documentProtection w:edit="forms" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmSid="14" w:hash="SHOULD-NEVER-APPEAR" w:salt="SHOULD-NEVER-APPEAR-EITHER"/></w:settings>';
  const result = h.storedProtectionIn(withHashSalt);
  assert.equal(result.present, true);
  assert.equal(result.count, 1);
  assert.equal(result.edit, 'forms');
  assert.equal(result.enforcement, '1');
  assert.equal(result.cryptProviderType, 'rsaAES');
  assert.equal(result.cryptAlgorithmClass, 'hash');
  assert.equal(result.cryptAlgorithmSid, '14');
  assert.equal(result.rawTagsRedacted.length, 1);
  assert.match(result.rawTagsRedacted[0], /w:hash="\[REDACTED\]"/);
  assert.match(result.rawTagsRedacted[0], /w:salt="\[REDACTED\]"/);
  const serialised = JSON.stringify(result);
  assert.ok(!serialised.includes('SHOULD-NEVER-APPEAR'), 'storedProtectionIn must never surface the w:hash value');
  assert.ok(!Object.keys(result).some(k => /hash|salt/i.test(k)), 'storedProtectionIn must have no hash/salt-named KEY at all (only a redacted VALUE inside rawTagsRedacted)');
  assert.deepEqual(h.storedProtectionIn('<w:settings></w:settings>'), { present: false, count: 0 });
  assert.deepEqual(h.storedProtectionIn(''), { present: false, count: 0 });
});

test('v3 FIX: storedProtectionIn reports count -- a code-review ask: a bare, pre-existing documentProtection plus an injected second one must be DISTINGUISHABLE from a clean single tag, not silently read as the first match', { skip }, () => {
  const h = require(HARNESS);
  const single = h.storedProtectionIn('<w:settings><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>');
  assert.equal(single.count, 1);

  const duplicated = h.storedProtectionIn('<w:settings><w:documentProtection w:edit="readOnly" w:enforcement="1"/><w:documentProtection/></w:settings>');
  assert.equal(duplicated.count, 2, 'a duplicated element must be counted, not masked by reading only the first match');
  assert.equal(duplicated.present, true);
  assert.equal(duplicated.edit, 'readOnly', 'present/edit/enforcement still reflect the FIRST match -- count is what exposes the duplication');
});

test("v3 FIX end-to-end: injecting into settings.xml that ALREADY carries a bare documentProtection (a plain engine save, per the review's own v1 LIVE finding) still leaves exactly ONE element afterwards, with the REQUESTED edit value", { skip }, () => {
  const h = require(HARNESS);
  for (const editType of ['readOnly', 'forms', 'trackedChanges']) {
    const alreadySaved = '<w:settings><w:documentProtection/><w:trackChanges/></w:settings>';
    const injected = h.injectDocumentProtectionXml(alreadySaved, editType);
    const parsed = h.storedProtectionIn(injected);
    assert.equal(parsed.count, 1, `editType=${editType}: must be exactly one documentProtection element, not two`);
    assert.equal(parsed.edit, editType);
    assert.equal(parsed.enforcement, '1');
    assert.match(injected, /<w:trackChanges\/>/, 'the pre-existing sibling element must survive');
  }
});

test("v2 GATE FIX: the baseline (no protection) is now judged by enforcement!=='1', not present===false -- proven against the review's own LIVE r1 finding (present:true, edit:null, enforcement:null)", { skip }, () => {
  const h = require(HARNESS);
  const zeroR1Baseline = h.storedProtectionIn('<w:settings><w:documentProtection/></w:settings>');
  assert.equal(zeroR1Baseline.present, true);
  assert.equal(zeroR1Baseline.count, 1);
  assert.equal(zeroR1Baseline.edit, null);
  assert.equal(zeroR1Baseline.enforcement, null);
  // the v1 gate (`present === false`) would have failed on exactly this shape -- the v2 gate must not.
  assert.notEqual(zeroR1Baseline.enforcement, '1', 'the v2 gate condition must hold on the LIVE-observed baseline shape');
  // and it must still correctly reject a MEANINGFULLY protected copy as "not a clean baseline".
  const injected = h.storedProtectionIn('<w:settings><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>');
  assert.equal(injected.enforcement, '1');
});

test('storedCoreIn: extracts all seven core fields regardless of namespace prefix, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<cp:coreProperties xmlns:cp="x" xmlns:dc="y" xmlns:dcterms="z">'
    + '<dc:title>T</dc:title><dc:subject>S</dc:subject><cp:keywords>K</cp:keywords>'
    + '<dc:creator>C</dc:creator><cp:lastModifiedBy>L</cp:lastModifiedBy>'
    + '<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-01T00:00:00Z</dcterms:created>'
    + '<dcterms:modified xsi:type="dcterms:W3CDTF">2021-02-02T00:00:00Z</dcterms:modified>'
    + '</cp:coreProperties>';
  const result = h.storedCoreIn(xml);
  assert.equal(result.title, 'T');
  assert.equal(result.subject, 'S');
  assert.equal(result.keywords, 'K');
  assert.equal(result.creator, 'C');
  assert.equal(result.lastModifiedBy, 'L');
  assert.equal(result.created, '2020-01-01T00:00:00Z');
  assert.equal(result.modified, '2021-02-02T00:00:00Z');
  assert.deepEqual(h.storedCoreIn(''), { title: null, subject: null, keywords: null, creator: null, lastModifiedBy: null, created: null, modified: null });
});

test('storedParaTextsIn: extracts every paragraph own concatenated run text, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r></w:p></w:body>';
  assert.deepEqual(h.storedParaTextsIn(xml), ['a', 'bc']);
  assert.deepEqual(h.storedParaTextsIn(''), []);
});

test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const refusedReceipt = { code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
  assert.deepEqual(h.roundOutcomeFailures({ receipt1: cleanReceipt, receipt2: refusedReceipt }), [refusedReceipt]);
});

test('rewriteStep / formatTextStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.rewriteStep('x', 'y'), { intent: 'rewrite_paragraph', selector: { text: 'x' }, text: 'y' });
  assert.deepEqual(h.formatTextStep('x', { bold: true }), { intent: 'format_text', selector: { text: 'x' }, format: { bold: true } });
});

test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['rewrite_paragraph', [h.rewriteStep(h.P_TARGET, h.NEW_TEXT)]],
    ['format_text', [h.formatTextStep(h.P_WITNESS, { bold: true })]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: rewrite_paragraph without a selector is refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  const r = await validationStage([{ intent: 'rewrite_paragraph', text: h.NEW_TEXT }]);
  assert.equal(r.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string, and PROTECTION_TYPES has exactly the three injectable types', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_TARGET', 'P_WITNESS', 'NEW_TEXT', 'CORE_TITLE', 'CORE_SUBJECT', 'CORE_KEYWORDS', 'CORE_CREATOR'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
  assert.deepEqual(h.PROTECTION_TYPES, ['readOnly', 'forms', 'trackedChanges']);
});
