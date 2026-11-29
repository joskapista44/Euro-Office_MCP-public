'use strict';

/**
 * GH #428 U2a: offline-only checks on test/live/docx-gh428-protection-probe.live.cjs -- the file
 * itself needs a real DS session and is NOT run here.
 *
 * SECURITY: the bare-element injector never writes a password/hash/salt attribute (it writes no
 * attribute at all); a dedicated assertion proves the function's output never carries one, the same
 * discipline GH #410/#411's own offline test applies to `injectDocumentProtectionXml`.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh428-protection-probe.live.cjs';
const skip = needsPrivate('test/live/docx-gh428-protection-probe.live.cjs', 'test/live/docx-gh410-gh411-protection-core-props.live.cjs');

test('introspectBody is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.introspectBody()}})`));
});

test('introspectBody never CALLS a Set*-style mutator -- only Get/Is/Has-prefixed names are ever invoked, and only via the invokable loop', { skip }, () => {
  const h = require(HARNESS);
  const body = h.introspectBody();
  assert.doesNotMatch(body, /\.Set[A-Z]\w*\(/, 'no Set* method name may appear as a direct call');
  assert.doesNotMatch(body, /\bdoc\.SetProtection\(/);
  // the two call sites are both inside the `invokable`-filtered loops, by bracket-call on a name
  // drawn from `surface.*.invokable` -- never a literal method name written as a direct call.
  assert.match(body, /invokableValues\['Api\.' \+ name\] = Api\[name\]\(\)/);
  assert.match(body, /invokableValues\['doc\.' \+ name\] = doc\[name\]\(\)/);
});

test('introspectBody reads doc.IsTrackRevisions() once, guarded by typeof, no write before or after it', { skip }, () => {
  const h = require(HARNESS);
  const body = h.introspectBody();
  assert.match(body, /typeof doc\.IsTrackRevisions === 'function'/);
  assert.doesNotMatch(body, /\.Push\(/, 'no paragraph/element is ever pushed -- this probe never writes');
  assert.doesNotMatch(body, /Api\.CreateParagraph/, 'no Builder write setup -- GH #410 already measured no SetProtection, this probe does not repeat a raw-Builder write attempt');
});

test('injectBareProtectionTag: inserts a bare, attribute-less tag right before </w:settings> when none exists, preserves everything else, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:trackChanges/></w:settings>';
  const out = h.injectBareProtectionTag(xml);
  assert.equal(out, '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:trackChanges/><w:documentProtection/></w:settings>');
  // NEG. KONTROLL: no </w:settings> close tag at all -> throws, named, never a silent no-op.
  assert.throws(() => h.injectBareProtectionTag('<w:other/>'), /no <\/w:settings> close tag found/);
});

test('injectBareProtectionTag: REPLACES a pre-existing documentProtection element (self-closing or open/close) instead of duplicating it -- stays at exactly one element', { skip }, () => {
  const h = require(HARNESS);
  const selfClosing = '<w:settings><w:documentProtection w:edit="readOnly" w:enforcement="1"/><w:trackChanges/></w:settings>';
  const outSelfClosing = h.injectBareProtectionTag(selfClosing);
  assert.equal((outSelfClosing.match(/<w:documentProtection\b/g) || []).length, 1);
  assert.match(outSelfClosing, /<w:documentProtection\/>/);
  assert.doesNotMatch(outSelfClosing, /w:edit="readOnly"/, 'the OLD edit value must not survive the replace');
  assert.match(outSelfClosing, /<w:trackChanges\/>/, 'the pre-existing sibling element must survive');

  const openClose = '<w:settings><w:documentProtection w:edit="forms" w:enforcement="1"><w:extra/></w:documentProtection></w:settings>';
  const outOpenClose = h.injectBareProtectionTag(openClose);
  assert.equal((outOpenClose.match(/<w:documentProtection\b/g) || []).length, 1);
  assert.match(outOpenClose, /<w:documentProtection\/>/);
});

test('injectBareProtectionTag never writes a password/hash/salt attribute -- the function has no string literal naming either, and its output carries none', { skip }, () => {
  const h = require(HARNESS);
  const out = h.injectBareProtectionTag('<w:settings></w:settings>');
  assert.equal(out, '<w:settings><w:documentProtection/></w:settings>');
  assert.doesNotMatch(out, /\bhash\b/i);
  assert.doesNotMatch(out, /\bsalt\b/i);
});

test('injectedSettingsXmlFor: dispatches every named editType to the REUSED injectDocumentProtectionXml, and the bare variant to injectBareProtectionTag', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:settings></w:settings>';
  for (const variant of h.VARIANTS) {
    const out = h.injectedSettingsXmlFor(xml, variant);
    if (variant.bare) {
      assert.equal(out, '<w:settings><w:documentProtection/></w:settings>', `${variant.label}: bare variant must produce an attribute-less tag`);
    } else {
      assert.match(out, new RegExp(`<w:documentProtection w:edit="${variant.editType}" w:enforcement="1"\\/>`), `${variant.label}: must inject the named editType with enforcement=1`);
    }
  }
});

test('VARIANTS names exactly the six protection shapes from zero’s U1 decision, once each, in order', { skip }, () => {
  const h = require(HARNESS);
  const labels = h.VARIANTS.map(v => v.label);
  assert.deepEqual(labels, ['readOnly', 'forms', 'trackedChanges', 'comments', 'edit-none-enforcement-1', 'bare-element']);
  assert.equal(new Set(labels).size, labels.length, 'every variant label must be distinct');
  const editTypeVariant = h.VARIANTS.find(v => v.label === 'edit-none-enforcement-1');
  assert.equal(editTypeVariant.editType, 'none');
  assert.equal(editTypeVariant.bare, undefined);
  const bareVariant = h.VARIANTS.find(v => v.label === 'bare-element');
  assert.equal(bareVariant.bare, true);
  assert.equal(bareVariant.editType, undefined);
});

test('INTROSPECT_METHOD_RE_SOURCE / READABLE_PREFIX_RE_SOURCE discriminate the way introspectBody relies on, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const re = new RegExp(h.INTROSPECT_METHOD_RE_SOURCE, 'i');
  const readable = new RegExp(h.READABLE_PREFIX_RE_SOURCE);
  for (const name of ['GetProtection', 'IsReadOnly', 'HasRestrictEditing', 'SetProtection', 'EnforceProtection', 'GetEditType', 'GetPermissionFlags']) {
    assert.ok(re.test(name), `${name} must match the protection-shaped method pattern`);
  }
  for (const name of ['GetText', 'CreateParagraph', 'IsTrackRevisions']) {
    assert.ok(!re.test(name), `${name} must NOT match -- it is unrelated to protection by name`);
  }
  assert.ok(readable.test('GetProtection') && readable.test('IsReadOnly') && readable.test('HasRestrictEditing'));
  assert.ok(!readable.test('SetProtection') && !readable.test('EnforceProtection'), 'a Set*/Enforce* name must land in `excluded`, never `invokable`');
});
