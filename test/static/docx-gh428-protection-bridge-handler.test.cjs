'use strict';

/**
 * GH #428 B2 -- the word /7 Bridge capability docx.document.protection.read/v1
 * (documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev7-candidate, built by build-rev7.py).
 * Held here, offline:
 *  - /7 is /6 plus exactly that one capability and its dispatch entry: removing the manifest entry and
 *    the handler from /7, and putting the /6 patchVersion back, gives the /6 block byte for byte (every
 *    /6 capability, including every WRITE handler, unchanged) -- the SAME subtraction proof
 *    docx-gh378-hyperlink-remove-bridge-handler.test.cjs uses for the /5 -> /6 transition;
 *  - the handler's own logic, run in a vm against a fake doc.Document.Settings.DocumentProtection
 *    object built from what the B1b/B1c LIVE probes measured on prod (tracker card
 *    an internal branch): a plain own `edit` field (a raw number;
 *    0=comments, 1=forms, 3=readOnly, 4=trackedChanges, anything else -> 'unknown') and a plain own
 *    `enforcement` field (boolean, or null on the measured unprotected copy) -- never a method call
 *    (review #ref: B1c recorded the FIELDS, never asc_getEditType()/getEnforcement()'s return
 *    values). present is true ONLY when enforcement===true; enforcement===null (the measured
 *    unprotected shape) or ===false both answer present:false, with edit/rawEdit still reported --
 *    present is never derived from edit/rawEdit, and a null enforcement must NOT be answered
 *    not-boolean (the original v1 bug: that would fail-closed every unprotected docx write).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const READ = 'docx.document.protection.read/v1';
const V6 = fs.readFileSync(path.join(DIR, 'rev6-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');
const V7 = fs.readFileSync(path.join(DIR, 'rev7-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

/** the index of the `}` closing the `{` at `open`; strings/escapes skipped, same technique the GH #378 sibling test uses */
function closingBrace(src, open) {
  let depth = 0; let quote = null;
  for (let k = open; k < src.length; k += 1) {
    const c = src[k];
    if (quote) { if (c === '\\') k += 1; else if (c === quote) quote = null; continue; }
    if (c === '"' || c === '\'' || c === '`') quote = c;
    else if (c === '{') depth += 1;
    else if (c === '}') { depth -= 1; if (depth === 0) return k; }
  }
  return -1;
}
const entryOf = (src, cap) => { const e = src.indexOf(`{ id: "${cap}"`); assert.ok(e > 0, `manifest entry ${cap}`); return src.slice(e, closingBrace(src, e) + 1) + ', '; };
const handlerOf = (src, cap) => { const h = src.indexOf(`"${cap}": function (args) {`); assert.ok(h > 0, `handler ${cap}`); return src.slice(h, closingBrace(src, src.indexOf('{', h + cap.length + 13)) + 1) + ', '; };

test('/7 = /6 + the one capability (no separate helper): without it, and with the /6 patchVersion, /7 IS the /6 block', () => {
  const parts = [entryOf(V7, READ), handlerOf(V7, READ)];
  for (const p of parts) assert.equal(V7.split(p).length, 2, 'each part exactly once');
  let back = V7; for (const p of parts) back = back.replace(p, '');
  back = back.replace('word-v1/9.3.5.0/7"', 'word-v1/9.3.5.0/6"');
  assert.equal(back, V6);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev7-candidate', 'old.txt'), 'utf8'), V6);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev7-candidate', 'new.txt'), 'utf8'), V7);
});

// ---- the fake editor: doc.Document.Settings.DocumentProtection, the shape the B1c LIVE probe measured ----

function fakeEditor({ hasDocument = true, settings = {}, documentProtection = undefined } = {}) {
  const dp = documentProtection;
  const doc = hasDocument ? { Settings: settings.missing ? undefined : { ...settings, ...(dp !== undefined ? { DocumentProtection: dp } : {}) } } : undefined;
  const ctx = { Api: { GetDocument: () => (hasDocument ? { Document: doc } : {}) } };
  const bridge = vm.runInNewContext(`(function(){ ${V7.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  const plain = r => JSON.parse(JSON.stringify(r));
  return { bridge: { manifest: () => plain(bridge.manifest()), read: (c, x) => plain(bridge.read(c, x)) } };
}

/** a plain object carrying `edit`/`enforcement` as OWN FIELDS -- never methods (review #ref: the
 * handler reads the fields directly, no asc_getEditType()/getEnforcement() call exists to spy on). */
function dpOf(rawEdit, enforcement, { noEdit = false, noEnforcement = false, editThrows = false, enforceThrows = false } = {}) {
  const dp = {};
  if (editThrows) Object.defineProperty(dp, 'edit', { get() { throw new Error('boom'); }, enumerable: true });
  else if (!noEdit) dp.edit = rawEdit;
  if (enforceThrows) Object.defineProperty(dp, 'enforcement', { get() { throw new Error('boom'); }, enumerable: true });
  else if (!noEnforcement) dp.enforcement = enforcement;
  return dp;
}

test('manifest: the capability is advertised as READ/NO on word /7', () => {
  const { bridge } = fakeEditor({ documentProtection: dpOf(3, true) });
  assert.equal(bridge.manifest().patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/7');
  const cap = bridge.manifest().capabilities.find(c => c.id === READ);
  assert.equal(cap.kind, 'READ'); assert.equal(cap.mutation, 'NO');
});

test('the four MEASURED edit modes map by the pinned numbers; enforcement:true -> present:true, rawEdit always present', () => {
  const cases = [[0, 'comments'], [1, 'forms'], [3, 'readOnly'], [4, 'trackedChanges']];
  for (const [rawEdit, edit] of cases) {
    const { bridge } = fakeEditor({ documentProtection: dpOf(rawEdit, true) });
    const r = bridge.read(READ, {});
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.value, { present: true, edit, enforcement: true, rawEdit }, `rawEdit=${rawEdit}`);
  }
});

test('REGRESSION (review #ref, point 1): enforcement:false on an otherwise-valid edit mode answers present:false, NOT the edit mode -- edit/rawEdit are still reported, unaffected by present', () => {
  const cases = [[0, 'comments'], [1, 'forms'], [3, 'readOnly'], [4, 'trackedChanges']];
  for (const [rawEdit, edit] of cases) {
    const { bridge } = fakeEditor({ documentProtection: dpOf(rawEdit, false) });
    const r = bridge.read(READ, {});
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.value, { present: false, edit, enforcement: false, rawEdit }, `rawEdit=${rawEdit} enforcement=false`);
  }
});

test('an UNMEASURED raw edit number (e.g. 2) answers edit:"unknown", never a guessed name -- rawEdit still carries the real number', () => {
  const { bridge } = fakeEditor({ documentProtection: dpOf(2, true) });
  const r = bridge.read(READ, {});
  assert.equal(r.ok, true);
  assert.deepEqual(r.value, { present: true, edit: 'unknown', enforcement: true, rawEdit: 2 });
});

test('REGRESSION (review #ref, point 1 -- the LIVE finding itself): the B1c-MEASURED unprotected shape is DocumentProtection PRESENT with edit:null, enforcement:null -- this is present:false, NOT a not-boolean refusal. The original v1 handler treated null as not-boolean here, which would have fail-closed every unprotected docx write.', () => {
  const { bridge } = fakeEditor({ documentProtection: dpOf(null, null) });
  const r = bridge.read(READ, {});
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { present: false, edit: null, enforcement: null, rawEdit: null });
});

test('DocumentProtection itself undefined (no object at all, distinct from the measured null-fields shape above) -- present:false, every other field null, never a guessed mode', () => {
  const { bridge } = fakeEditor({ documentProtection: undefined });
  const r = bridge.read(READ, {});
  assert.equal(r.ok, true);
  assert.deepEqual(r.value, { present: false, edit: null, enforcement: null, rawEdit: null });
});

test('DocumentProtection present but null is the SAME as absent -- present:false, never a throw', () => {
  const { bridge } = fakeEditor({ documentProtection: null });
  const r = bridge.read(READ, {});
  assert.equal(r.ok, true);
  assert.deepEqual(r.value, { present: false, edit: null, enforcement: null, rawEdit: null });
});

test('refusals, named: missing doc.Document, missing Settings, missing/threw fields, a non-null non-boolean enforcement -- never a silent guess', () => {
  assert.equal(fakeEditor({ hasDocument: false }).bridge.read(READ, {}).reason, 'document-unavailable');
  assert.equal(fakeEditor({ settings: { missing: true } }).bridge.read(READ, {}).value.present, false, 'no Settings at all reads as unprotected, not an error -- the object itself is absent, same as DocumentProtection being absent');
  assert.equal(fakeEditor({ documentProtection: dpOf(3, true, { noEdit: true }) }).bridge.read(READ, {}).reason, 'reader-missing');
  assert.equal(fakeEditor({ documentProtection: dpOf(3, true, { noEnforcement: true }) }).bridge.read(READ, {}).reason, 'reader-missing');
  assert.equal(fakeEditor({ documentProtection: dpOf(3, true, { editThrows: true }) }).bridge.read(READ, {}).reason, 'reader-threw');
  assert.equal(fakeEditor({ documentProtection: dpOf(3, true, { enforceThrows: true }) }).bridge.read(READ, {}).reason, 'reader-threw');
  // the MEASURED shape a maintainer's own review quoted: {3, 'x'} -> not-boolean (a genuinely wrong type, not the special-cased null)
  assert.equal(fakeEditor({ documentProtection: dpOf(3, 'x') }).bridge.read(READ, {}).reason, 'not-boolean');
  assert.equal(fakeEditor({ documentProtection: dpOf(3, 1) }).bridge.read(READ, {}).reason, 'not-boolean');
});

test('mutation NONE: the handler never calls a method at all (there is none to call) -- a Set-prefixed method placed on the object, even enumerable, is never invoked', () => {
  let setCalled = false;
  const dp = dpOf(3, true);
  dp.asc_setEditType = () => { setCalled = true; };
  const { bridge } = fakeEditor({ documentProtection: dp });
  bridge.read(READ, {});
  assert.equal(setCalled, false);
});

test('hash/salt/algorithm/password-shaped fields on the DocumentProtection object are never read by this handler -- only edit and enforcement are ever accessed', () => {
  let hashGetterCalled = false;
  const dp = dpOf(3, true);
  Object.defineProperty(dp, 'hashValue', { get() { hashGetterCalled = true; return 'SHOULD-NEVER-BE-TOUCHED'; }, enumerable: true });
  const { bridge } = fakeEditor({ documentProtection: dp });
  const r = bridge.read(READ, {});
  assert.equal(r.ok, true);
  assert.equal(hashGetterCalled, false);
  assert.ok(!JSON.stringify(r).includes('SHOULD-NEVER-BE-TOUCHED'));
});
