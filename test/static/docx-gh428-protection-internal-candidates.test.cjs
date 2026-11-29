'use strict';

/**
 * GH #428 B1b: offline-only checks on
 * test/live/docx-gh428-protection-internal-candidates.live.cjs -- the file itself needs a real DS
 * session and is NOT run here.
 *
 * SECURITY: `readAllowedValues`' secret-key exclusion must win even over a key that ALSO matches
 * the allowed pattern -- a dedicated synthetic-object test proves this, by extracting the real
 * function bodies with `vm` and running them against a plain object (no DS session needed: these
 * two functions never touch `Api`/`doc`, only generic object introspection).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh428-protection-internal-candidates.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh428-protection-internal-candidates.live.cjs',
  'test/live/docx-gh410-gh411-protection-core-props.live.cjs',
);

test('candidateIntrospectBody is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.candidateIntrospectBody()}})`));
});

test('candidateIntrospectBody never calls a Set*-style mutator, never forceSaves -- read-only', { skip }, () => {
  const h = require(HARNESS);
  const body = h.candidateIntrospectBody();
  assert.doesNotMatch(body, /\.Set[A-Z]\w*\(/);
  assert.doesNotMatch(body, /forceSave/i);
  assert.doesNotMatch(body, /\.Push\(/);
});

/** extracts `nameScanOf` and `readAllowedValues` from the REAL script text (never retyped) and
 * runs them in a sandbox against plain synthetic objects -- no `Api`/`doc` needed, since neither
 * function touches the engine; they are generic object introspection, reused verbatim here. */
function loadPureHelpers(body) {
  // the real body opens with `try {` and references Api starting at `const doc =
  // Api.GetDocument();` -- slice OUT just the two helper function declarations between those two
  // points (both complete, self-contained, never touching Api/doc) so this sandbox run never
  // needs a DS session, and run them as plain statements (no need for the try/catch wrapper here).
  const tryStart = body.indexOf('try {');
  const docCut = body.indexOf('const doc = Api.GetDocument();');
  const helpersOnly = body.slice(tryStart + 'try {'.length, docCut);
  const src = `${helpersOnly}\nthis.__nameScanOf = nameScanOf; this.__readAllowedValues = readAllowedValues;`;
  const sandbox = {};
  vm.createContext(sandbox);
  new vm.Script(src).runInContext(sandbox);
  return { nameScanOf: sandbox.__nameScanOf, readAllowedValues: sandbox.__readAllowedValues };
}

test('readAllowedValues: a key matching BOTH the secret pattern and the allowed pattern is excluded -- the secret check wins, name+typeof only, value never read', { skip }, () => {
  const h = require(HARNESS);
  const { readAllowedValues } = loadPureHelpers(h.candidateIntrospectBody());
  const obj = { editHashSalt: 'SHOULD-NEVER-APPEAR', enforcement: '1', plainOther: 'x' };
  const out = readAllowedValues(obj);
  assert.ok(!('editHashSalt' in out.values), 'a key matching both patterns must never have its value read');
  assert.ok(out.namesOnly.some(n => n.name === 'editHashSalt'), 'it must still be NAMED, with its typeof');
  const serialised = JSON.stringify(out);
  assert.ok(!serialised.includes('SHOULD-NEVER-APPEAR'), 'the secret-shaped value must never appear anywhere in the output');
  assert.equal(out.values.enforcement, '1', 'a clean allowed-pattern key is still read normally');
  assert.ok(out.namesOnly.some(n => n.name === 'plainOther'), 'a non-matching key is named only, never valued');
  assert.ok(!('plainOther' in out.values));
});

// GH #428 v3 (the review decision on this card's LIVE run 2 -- a circular engine object broke
// JSON.stringify in production): a candidate value that is an OBJECT (never a string/number/
// boolean/null) must never reach `out.values` whole -- only its own {typeof, constructorName}
// shape. Proven two ways: (a) `readAllowedValues` on a synthetic object directly, (b) the FULL
// `candidateIntrospectBody()` run end-to-end on a sandbox whose own getter returns a genuinely
// self-referencing object -- the overall JSON.stringify this file's own serialize try/catch
// performs must not throw, and the name + constructorName of the circular getter's return value
// must survive the round trip.
test('readAllowedValues: an own-field value that is an object is reduced to {typeof, constructorName}, never serialized whole', { skip }, () => {
  const h = require(HARNESS);
  const { readAllowedValues } = loadPureHelpers(h.candidateIntrospectBody());
  class CGlobalFontLoader {}
  const circular = new CGlobalFontLoader();
  circular.self = circular; // genuinely circular -- JSON.stringify(circular) throws on its own
  const obj = { editorApi: circular, enforcement: 'readOnly' };
  const out = readAllowedValues(obj);
  // readAllowedValues runs inside loadPureHelpers' own vm sandbox (a separate realm) -- its
  // returned shape object's own prototype is that realm's Object.prototype, not this file's, so
  // deepEqual against a plain literal here reports a cross-realm mismatch even though every own
  // property matches; compared field-by-field instead.
  assert.equal(out.values.editorApi.typeof, 'object');
  assert.equal(out.values.editorApi.constructorName, 'CGlobalFontLoader');
  assert.equal(Object.keys(out.values.editorApi).length, 2, 'no extra fields beyond typeof/constructorName');
  assert.equal(out.values.enforcement, 'readOnly', 'a primitive candidate is still read as-is');
  assert.doesNotThrow(() => JSON.stringify(out), 'the reduced shape must itself be serializable');
});

test('readAllowedValues: a prototype getter returning a circular object is reduced the same way, by name, never calling JSON.stringify on it', { skip }, () => {
  const h = require(HARNESS);
  const { readAllowedValues } = loadPureHelpers(h.candidateIntrospectBody());
  class CGlobalFontLoader {}
  const proto = {
    GetEditorApi() { const c = new CGlobalFontLoader(); c.self = c; return c; },
  };
  const out = readAllowedValues(Object.create(proto));
  // same cross-realm reason as the own-field test above -- compared field-by-field.
  assert.equal(out.values.GetEditorApi.typeof, 'object');
  assert.equal(out.values.GetEditorApi.constructorName, 'CGlobalFontLoader');
});

test('candidateIntrospectBody end-to-end: an allowed-value getter returning a self-referencing object must not break the serialize step -- its name and constructorName survive the round trip', { skip }, () => {
  const h = require(HARNESS);
  // nameScanOf/readAllowedValues only ever walk the PROTOTYPE chain for methods (never an own
  // property) -- the SAME shape the real engine's own objects carry (methods on the class
  // prototype, not per-instance), so `GetEditType` is defined on a separate proto object here,
  // never directly on `Settings`.
  const settingsProto = {
    GetEditType() {
      function EditorApi() {}
      const obj = new EditorApi();
      obj.self = obj; // circular -- the LIVE run 2 lesson, no narrower repro needed
      return obj;
    },
  };
  const sandbox = {
    Api: {
      GetDocument: () => ({
        Document: {
          Settings: Object.create(settingsProto),
        },
      }),
    },
  };
  vm.createContext(sandbox);
  const raw = new vm.Script(`(function(){${h.candidateIntrospectBody()}})()`).runInContext(sandbox);
  assert.equal(typeof raw, 'string', 'the serialize try/catch must still return a string, not throw');
  const parsed = h.parseCandidateResult(raw);
  assert.equal(parsed.ok, true, 'a non-serializable VALUE must not fail the whole round -- only the SHAPE is lost, not the round');
  assert.deepEqual(parsed.settingsScan.protoMethods, ['GetEditType']);
  assert.deepEqual(parsed.settingsValues.values.GetEditType, { typeof: 'object', constructorName: 'EditorApi' }, 'the getter name and its return value\'s constructor name both survive; the circular content itself never does');
});

test('readAllowedValues: prototype getters follow the SAME order -- Get/Is/Has-prefixed AND secret-excluded AND allowed-matched, a Set* name is never called even if it matches both patterns by name', { skip }, () => {
  const h = require(HARNESS);
  const { readAllowedValues } = loadPureHelpers(h.candidateIntrospectBody());
  let setEditCalled = false;
  let getHashEnforcementCalled = false;
  const proto = {
    GetEdit() { return 'readOnly'; },
    GetHashEnforcement() { getHashEnforcementCalled = true; return 'SHOULD-NEVER-APPEAR'; },
    SetEditEnforcement() { setEditCalled = true; return 'mutated'; },
    IsEnforced() { return true; },
    GetUnrelated() { return 'noise'; },
  };
  const obj = Object.create(proto);
  const out = readAllowedValues(obj);
  assert.equal(out.values.GetEdit, 'readOnly');
  assert.equal(out.values.IsEnforced, true);
  assert.ok(!('GetHashEnforcement' in out.values), 'a Get-prefixed name that is ALSO secret-shaped must never be called for its value');
  assert.equal(getHashEnforcementCalled, false, 'the secret-shaped getter must never actually be invoked');
  assert.equal(setEditCalled, false, 'a Set*-style name is never called by this function, regardless of pattern match');
  assert.ok(!('SetEditEnforcement' in out.values));
  assert.ok(!('GetUnrelated' in out.values), 'a Get-prefixed name that does not match the allowed pattern is not read here');
});

test('nameScanOf: names only, never a value -- own fields and prototype methods both filtered by the protect-shaped pattern, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const { nameScanOf } = loadPureHelpers(h.candidateIntrospectBody());
  const proto = { GetEnforcement() { return true; }, GetUnrelatedThing() { return 1; } };
  const obj = Object.create(proto);
  obj.protectionFlag = true;
  obj.otherField = 'x';
  const scan = nameScanOf(obj);
  assert.ok(scan.ownFields.some(f => f.name === 'protectionFlag' && f.typeofValue === 'boolean'));
  assert.ok(!scan.ownFields.some(f => f.name === 'otherField'));
  assert.ok(scan.protoMethods.includes('GetEnforcement'));
  assert.ok(!scan.protoMethods.includes('GetUnrelatedThing'));
  const serialised = JSON.stringify(scan);
  assert.ok(!serialised.includes('true') || serialised === JSON.stringify({ ownFields: [{ name: 'protectionFlag', typeofValue: 'boolean' }], protoMethods: ['GetEnforcement'] }), 'the only "true" that may appear is a typeofValue label, never a read value');
});

test('VARIANTS names exactly the five modes from zero’s B1b decision, once each, in order, and the clean variant injects nothing', { skip }, () => {
  const h = require(HARNESS);
  const labels = h.VARIANTS.map(v => v.label);
  assert.deepEqual(labels, ['readOnly', 'forms', 'comments', 'trackedChanges', 'clean']);
  assert.equal(new Set(labels).size, labels.length);
  const clean = h.VARIANTS.find(v => v.label === 'clean');
  assert.equal(clean.editType, null);
});

test('candidateIntrospectBody always returns a JSON string, never the bare object -- run it against a synthetic Api/doc and parse it with parseCandidateResult', { skip }, () => {
  const h = require(HARNESS);
  const sandbox = {
    Api: {
      GetDocument: () => ({
        Document: {
          Settings: { editType: 'readOnly', hashValue: 'SHOULD-NEVER-APPEAR', GetEnforcement() { return true; } },
          unrelatedField: 1,
        },
      }),
    },
  };
  vm.createContext(sandbox);
  const raw = new vm.Script(`(function(){${h.candidateIntrospectBody()}})()`).runInContext(sandbox);
  assert.equal(typeof raw, 'string', 'the body must return a STRING, not an object');
  const parsed = h.parseCandidateResult(raw);
  assert.equal(parsed.ok, true);
  assert.equal(parsed.hasDocument, true);
  assert.equal(parsed.settingsValues.values.editType, 'readOnly');
  assert.ok(!JSON.stringify(parsed).includes('SHOULD-NEVER-APPEAR'), 'the secret-shaped field must not survive the round trip either');
});

// GH #428 B1c (the review decision's own LIVE finding on v3): Settings.DocumentProtection is
// itself typeof 'object' -- settingsExpanded walks Settings' OWN fields the same data-driven way
// `expanded` already walks doc.Document's, one level deeper.
test('candidateIntrospectBody: settingsExpanded walks Settings\' own object-typed fields (DocumentProtection) the same data-driven way, secret-exclusion still applies inside it', { skip }, () => {
  const h = require(HARNESS);
  // GetEnforcement is on a PROTOTYPE, never an own property -- the same shape the real engine's
  // own objects carry, and the only shape nameScanOf/readAllowedValues ever walk for methods.
  const dpProto = { GetEnforcement() { return true; } };
  const documentProtection = Object.assign(Object.create(dpProto), { editType: 'readOnly', hashValue: 'SHOULD-NEVER-APPEAR' });
  const sandbox = {
    Api: {
      GetDocument: () => ({
        Document: {
          Settings: {
            DocumentProtection: documentProtection,
            WriteProtection: undefined,
          },
        },
      }),
    },
  };
  vm.createContext(sandbox);
  const raw = new vm.Script(`(function(){${h.candidateIntrospectBody()}})()`).runInContext(sandbox);
  const parsed = h.parseCandidateResult(raw);
  assert.equal(parsed.ok, true);
  const dp = parsed.settingsExpanded.find(e => e.name === 'DocumentProtection');
  assert.ok(dp, 'DocumentProtection must be expanded');
  assert.equal(dp.values.values.editType, 'readOnly');
  assert.equal(dp.values.values.GetEnforcement, true);
  assert.ok(!('hashValue' in dp.values.values), 'the secret-shaped field must never have its value read, even one level deeper');
  assert.ok(!JSON.stringify(parsed).includes('SHOULD-NEVER-APPEAR'));
  assert.ok(!parsed.settingsExpanded.some(e => e.name === 'WriteProtection'), 'undefined is not typeof object -- never expanded');
});

// GH #428 B1c: an EXPLICIT allowlist of four doc-level getters (not the protect-shaped pattern)
// -- only these four are ever called, by name, regardless of what else matches Is*/Can*.
test('candidateIntrospectBody: docInvokableValues calls ONLY the four named allowlisted getters -- an unlisted Is*/Can* name and every Set*/Start*/End*/Open*/Edit*/Continue* name are never invoked', { skip }, () => {
  const h = require(HARNESS);
  let unlistedCalled = false;
  let startCalled = false;
  const docProto = {
    CanEdit() { return true; },
    IsViewModeInEditor() { return false; },
    IsEditCommentsMode() { return true; },
    IsEditingOFormMode() { return false; },
    IsUnlisted() { unlistedCalled = true; return true; },
    StartCollaborativeEditing() { startCalled = true; return undefined; },
  };
  const sandbox = { Api: { GetDocument: () => ({ Document: Object.create(docProto) }) } };
  vm.createContext(sandbox);
  const raw = new vm.Script(`(function(){${h.candidateIntrospectBody()}})()`).runInContext(sandbox);
  const parsed = h.parseCandidateResult(raw);
  assert.equal(parsed.ok, true);
  assert.deepEqual(parsed.docInvokableValues, { CanEdit: true, IsViewModeInEditor: false, IsEditCommentsMode: true, IsEditingOFormMode: false });
  assert.equal(unlistedCalled, false, 'an Is*-shaped name NOT on the explicit allowlist must never be invoked');
  assert.equal(startCalled, false, 'a Start*-style name must never be invoked, regardless of any pattern');
});

test('candidateIntrospectBody: docInvokableValues is empty when hasDocument is false, never throws on a missing method', { skip }, () => {
  const h = require(HARNESS);
  const sandbox = { Api: { GetDocument: () => ({}) } };
  vm.createContext(sandbox);
  const raw = new vm.Script(`(function(){${h.candidateIntrospectBody()}})()`).runInContext(sandbox);
  const parsed = h.parseCandidateResult(raw);
  assert.equal(parsed.ok, true);
  assert.deepEqual(parsed.docInvokableValues, {});
});

test('parseCandidateResult: a non-string input and an unparseable string are both named failures, never a throw', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.parseCandidateResult(null).ok, false);
  assert.match(h.parseCandidateResult(undefined).error, /expected a JSON string/);
  assert.equal(h.parseCandidateResult({ ok: true }).ok, false, 'an already-parsed object is not trusted either -- the contract is a string');
  const bad = h.parseCandidateResult('{not valid json');
  assert.equal(bad.ok, false);
  assert.match(bad.error, /JSON\.parse failed/);
  // the GREEN path: a well-formed JSON string round-trips exactly.
  const good = h.parseCandidateResult(JSON.stringify({ ok: true, hasDocument: false }));
  assert.deepEqual(good, { ok: true, hasDocument: false });
});

test('candidateIntrospectBody: the serialize step has its own try/catch, separate from the introspection try/catch (GH #428 B1b LIVE run 2 lesson -- the bare object escaped before delivery)', { skip }, () => {
  const h = require(HARNESS);
  const body = h.candidateIntrospectBody();
  assert.match(body, /return JSON\.stringify\(result\);/);
  assert.match(body, /error: 'serialize: '/);
  // the serialize try/catch must be OUTSIDE (after) the introspection try/catch, not nested inside it.
  const introspectionCatchEnd = body.indexOf("} catch (err) { result = { ok: false, error: String(err).slice(0, 300) }; }");
  const serializeTry = body.indexOf('JSON.stringify(result)');
  assert.ok(introspectionCatchEnd > -1 && serializeTry > introspectionCatchEnd, 'the serialize try must come after the introspection catch, not nested inside it');
});

test('NAME_PATTERN_SOURCE / SECRET_KEY_PATTERN_SOURCE / ALLOWED_VALUE_KEY_PATTERN_SOURCE discriminate the way the probe relies on, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const nameRe = new RegExp(h.NAME_PATTERN_SOURCE, 'i');
  const secretRe = new RegExp(h.SECRET_KEY_PATTERN_SOURCE, 'i');
  const allowedRe = new RegExp(h.ALLOWED_VALUE_KEY_PATTERN_SOURCE, 'i');
  for (const name of ['GetProtection', 'EnforceIt', 'RestrictEditing', 'EditType', 'IsReadOnly']) {
    assert.ok(nameRe.test(name), `${name} must match the protect-shaped name pattern`);
  }
  assert.ok(!nameRe.test('GetText'));
  for (const name of ['w:hash', 'cryptAlgorithmSid', 'saltValue', 'spinCount']) {
    assert.ok(secretRe.test(name), `${name} must match the secret-key pattern`);
  }
  assert.ok(!secretRe.test('enforcement'));
  assert.ok(allowedRe.test('edit') && allowedRe.test('enforcement'));
  assert.ok(!allowedRe.test('hash'));
});
