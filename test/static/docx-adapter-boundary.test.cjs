'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

/**
 * M4 DOCX adapter boundary (brief points 7, 9, 14, 15).
 *
 *   DOCX_ADAPTER_SESSION_OPEN=NONE   DOCX_ADAPTER_SESSION_CLOSE=NONE   DOCX_ADAPTER_PERSISTENCE=NONE
 *   DOCX_MUTATION_PATH=COMMON_DISPATCH
 *
 * The strongest form is structural: the adapter imports NOTHING outside src/adapters/docx (plus
 * node builtins), so it has no route to the session, the persistence barrier, the driver or a
 * browser. Its only way to mutate is the `dispatch` capability handed to executePrimitive, and its
 * only way to read is the observation it is handed. Each rule is also run on a synthetic violation.
 */

const DIR = path.join(__dirname, '..', '..', 'src', 'adapters', 'docx');

function stripComments(source) {
  return source.replace(/\/\*[\s\S]*?\*\//g, ' ').replace(/(^|[^:])\/\/.*$/gm, '$1');
}

function files(dir = DIR, out = []) {
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, e.name);
    if (e.isDirectory()) files(full, out);
    else if (e.name.endsWith('.cjs')) out.push(full);
  }
  return out;
}

const MODULES = files().map(full => ({
  file: path.relative(DIR, full).replace(/\\/g, '/'),
  full,
  code: stripComments(fs.readFileSync(full, 'utf8')),
}));

// The generated editor command is DATA (a string the driver executes), not adapter code. Its API
// names (Delete, AddText, ...) are therefore excluded from the token rules by blanking string
// literals first; the rules then see only what the adapter itself calls.
const codeOnly = code => code.replace(/`(?:\\[\s\S]|[^`\\])*`/g, '``').replace(/'(?:\\.|[^'\\\n])*'/g, "''").replace(/"(?:\\.|[^"\\\n])*"/g, '""');

// R3c: src/shared/ holds format-independent definitions the adapter may use (CRC-32, XML entity decoding, multiset
// equality). A require of it keeps the boundary ONLY when the shared module is itself a leaf -- it requires nothing but
// node builtins -- so the adapter still has no route to a session, the barrier, a driver or a browser; checked here,
// on the required file itself, not taken from test/static/edges-rules.cjs.
const SHARED_DIR = path.join(__dirname, '..', '..', 'src', 'shared');
const requiresOf = code => [...code.matchAll(/require\(\s*['"]([^'"]+)['"]\s*\)/g)].map(m => m[1]);
const leafCode = code => requiresOf(code).every(r => r.startsWith('node:'));
const sharedLeaf = target => target.startsWith(SHARED_DIR + path.sep) && fs.existsSync(target) && leafCode(stripComments(fs.readFileSync(target, 'utf8')));

const RULES = {
  'imports-outside-the-adapter': ({ full, code }) => requiresOf(code).some(r => {
    if (r.startsWith('node:')) return false;
    if (!r.startsWith('.')) return true; // a package (e.g. playwright) is a transport route
    const target = path.resolve(path.dirname(full), r);
    return !target.startsWith(DIR) && !sharedLeaf(target);
  }),
  'session-open-or-close': ({ code }) => /\b(openSession|closeSession|withSession|awaitReady|requestClose)\s*\(|\.(open|close)\s*\(/.test(codeOnly(code)),
  'persistence-or-save': ({ code }) => /\b(persist|forceSave|canSave|forceSaveBarrier)\b/.test(codeOnly(code)),
  'transport-backdoor': ({ code }) => /\b(evaluate|callCommand|readLive|readPackage|fetch|frames?|page)\s*\(|\.frame\b|\.page\b/.test(codeOnly(code)),
  'receipt-as-authority': ({ code }) => /receiptEvidence/.test(codeOnly(code)),
};

test('positive control: the gate sees the DOCX adapter tree', () => {
  const names = MODULES.map(m => m.file).sort();
  for (const f of ['adapter.cjs', 'inventory.cjs', 'resolver.cjs', 'intents.cjs', 'families/text.cjs']) assert.ok(names.includes(f), f);
});

for (const [name, rule] of Object.entries(RULES)) {
  test(`DOCX adapter: ${name} -- none`, () => {
    assert.deepEqual(MODULES.filter(rule).map(m => m.file), []);
  });
}

test('R3c: the transitive closure of every DOCX adapter module stays inside src/adapters/docx plus leaf src/shared/ modules', () => {
  const seen = new Set(); const outside = [];
  const visit = file => {
    if (seen.has(file)) return; seen.add(file);
    if (!file.startsWith(DIR) && !file.startsWith(SHARED_DIR + path.sep)) { outside.push(path.relative(path.join(DIR, '..', '..', '..'), file)); return; }
    for (const r of requiresOf(stripComments(fs.readFileSync(file, 'utf8')))) if (r.startsWith('.')) visit(path.resolve(path.dirname(file), r));
  };
  for (const m of MODULES) visit(m.full);
  assert.deepEqual(outside, []);
  const shared = [...seen].filter(f => f.startsWith(SHARED_DIR + path.sep));
  assert.ok(shared.length >= 1, 'R3c: the adapter uses src/shared/ (positive control for the leaf rule)');
  for (const f of shared) assert.ok(leafCode(stripComments(fs.readFileSync(f, 'utf8'))), `${f} is not a leaf`);
});

test('RED CONTROL (R3c): a src/shared/ module with an edge, or a missing one, does not pass the boundary (synthetic, not the real tree)', () => {
  assert.equal(leafCode("const x = require('../adapters/docx/inventory.cjs');"), false);
  assert.equal(leafCode("const zlib = require('node:zlib');"), true);
  const rule = RULES['imports-outside-the-adapter'];
  assert.equal(rule({ full: path.join(DIR, 'families', 'evil.cjs'), code: "require('../../../shared/no-such-module.cjs');" }), true, 'a missing shared module is outside');
  assert.equal(rule({ full: path.join(DIR, 'families', 'evil.cjs'), code: "require('../../../server/tools.cjs');" }), true, 'the server is outside');
});

// GH #480 U4b kor2 (pont 1): the rename-escape the transport-backdoor
// rule above is blind to by construction (`fetchPackage`, not `readPackage(`, see adapter.cjs's own
// comment at enrichObservation) must itself have exactly one source: a single `{ readPackage: <alias> }`
// destructure, in adapter.cjs, and that alias must not surface in any other file in the tree.
function readPackageDestructures(modules) {
  const out = [];
  for (const m of modules) {
    const re = /\{[^{}]*\breadPackage\b(?:\s*:\s*([A-Za-z_$][\w$]*))?[^{}]*\}/g;
    let mm;
    while ((mm = re.exec(codeOnly(m.code)))) out.push({ file: m.file, alias: mm[1] || 'readPackage' });
  }
  return out;
}

test('DOCX adapter: the package-read source is exclusive -- exactly one { readPackage: <alias> } destructure in the whole tree, only in adapter.cjs, and its alias names nothing in any other file', () => {
  const destructures = readPackageDestructures(MODULES);
  assert.equal(destructures.length, 1, `expected exactly one readPackage destructure, found: ${JSON.stringify(destructures)}`);
  assert.equal(destructures[0].file, 'adapter.cjs');
  const alias = destructures[0].alias;
  const elsewhere = MODULES.filter(m => m.file !== 'adapter.cjs' && new RegExp(`\\b${alias}\\b`).test(codeOnly(m.code))).map(m => m.file);
  assert.deepEqual(elsewhere, [], `the package-read alias "${alias}" must not appear outside adapter.cjs, found in: ${elsewhere.join(', ')}`);
});

test('RED CONTROL: a second { readPackage: <alias> } destructure elsewhere in the tree is caught (synthetic copy, not the real tree)', () => {
  const synthetic = [...MODULES, { file: 'families/evil.cjs', full: path.join(DIR, 'families', 'evil.cjs'), code: "async function f({ readPackage: sneakyFetch }) { return sneakyFetch({}); }" }];
  const destructures = readPackageDestructures(synthetic);
  assert.equal(destructures.length, 2);
});

test('RED CONTROL: the real alias leaking into a second file is caught (synthetic copy, not the real tree)', () => {
  const real = readPackageDestructures(MODULES);
  const alias = real[0].alias;
  const synthetic = [...MODULES, { file: 'families/evil.cjs', full: path.join(DIR, 'families', 'evil.cjs'), code: `function f() { return ${alias}({}); }` }];
  const elsewhere = synthetic.filter(m => m.file !== 'adapter.cjs' && new RegExp(`\\b${alias}\\b`).test(codeOnly(m.code))).map(m => m.file);
  assert.deepEqual(elsewhere, ['families/evil.cjs']);
});

test('DOCX_MUTATION_PATH=COMMON_DISPATCH: every dispatch call lives in adapter.cjs (no family/resolver/intents module ever reaches the capability directly)', () => {
  const filesWithCalls = [...new Set(MODULES.flatMap(m => [...codeOnly(m.code).matchAll(/\bdispatch\s*\(/g)].map(() => m.file)))];
  assert.deepEqual(filesWithCalls, ['adapter.cjs']);
});

test('DOCX_MUTATION_PATH=COMMON_DISPATCH: the single-command path (family.lower returns a non-array) dispatches it directly, unchanged', () => {
  const adapter = MODULES.find(m => m.file === 'adapter.cjs').code;
  assert.match(adapter, /executePrimitive\s*\([^)]*\{\s*dispatch,\s*target\s*\}\s*\)[\s\S]{0,400}return dispatch\(lowered\)/);
});

// GH #447 U3d: `executePrimitive` now has TWO dispatch call-sites, not one -- the single-command
// branch above, and a sequence-loop branch for when `family.lower()` returns an ARRAY of physical
// commands (LIVE-measured: the editor's back-path only marked itself
// dirty correctly when each "other" object's refresh was its own separate dispatch). The file-
// exclusivity rule above is unaffected -- both call-sites are still inside adapter.cjs, and every
// OTHER family's `lower()` still returns a single object, taking the unchanged branch above.
test('GH #447 U3d: executePrimitive has exactly TWO dispatch call-sites in its own source (single-command + sequence-loop), still only in adapter.cjs', () => {
  const adapter = MODULES.find(m => m.file === 'adapter.cjs').code;
  const calls = [...codeOnly(adapter).matchAll(/\bdispatch\s*\(/g)];
  assert.equal(calls.length, 2, `expected exactly 2 dispatch( call-sites in adapter.cjs, found ${calls.length}`);
});

// ---- GH #447 U3d: executePrimitive's own sequence-dispatch RUNTIME behaviour, not just its ----
// ---- source shape -- a fake `dispatch`, the REAL z-order family (today's only array-returning
// lower()), since the generic loop lives in adapter.cjs itself, not in any one family. ----

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

test('GH #447 U3d: executePrimitive, single-command path (front, or any other family) -- dispatch called exactly once with the exact lowered command', async () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1 };
  const calls = [];
  const dispatch = async cmd => { calls.push(cmd); return { ok: true }; };
  const result = await docxAdapter.executePrimitive(null, op, { dispatch, target });
  assert.equal(calls.length, 1);
  assert.equal(calls[0].kind, 'callCommand');
  assert.deepEqual(result, { ok: true });
});

test('GH #447 U3d: executePrimitive, sequence path (back, N others) -- dispatch called N times IN ORDER, result is the LAST call\'s result plus commands:N', async () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = {
    kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1,
    others: [
      { kind: 'image', imageIndex: 1, expectedParagraph: 'OTHER-1' },
      { kind: 'shape', anchorText: 'OTHER-2', ordinal: 1 },
      { kind: 'image', imageIndex: 2, expectedParagraph: 'OTHER-3' },
    ],
  };
  const calls = [];
  const dispatch = async cmd => { calls.push(cmd); return { ok: true, outcome: `applied-${calls.length}` }; };
  const result = await docxAdapter.executePrimitive(null, op, { dispatch, target });
  assert.equal(calls.length, 3);
  assert.equal(calls[0].meta.imageIndex, 1);
  assert.equal(calls[1].meta.anchorText, 'OTHER-2');
  assert.equal(calls[2].meta.imageIndex, 2);
  assert.deepEqual(result, { ok: true, outcome: 'applied-3', commands: 3 });
});

test("GH #447 U3d: executePrimitive, sequence path -- stops at the FIRST non-ok dispatch, never calling the remaining commands", async () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = {
    kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1,
    others: [
      { kind: 'image', imageIndex: 1, expectedParagraph: 'OTHER-1' },
      { kind: 'image', imageIndex: 2, expectedParagraph: 'OTHER-2' }, // fails here
      { kind: 'image', imageIndex: 3, expectedParagraph: 'OTHER-3' }, // must never be dispatched
    ],
  };
  const calls = [];
  const dispatch = async cmd => {
    calls.push(cmd);
    if (calls.length === 2) return { ok: false, reason: 'z-order-image-not-found-live' };
    return { ok: true };
  };
  const result = await docxAdapter.executePrimitive(null, op, { dispatch, target });
  assert.equal(calls.length, 2, 'the third command must never be dispatched once the second one failed');
  assert.deepEqual(result, { ok: false, reason: 'z-order-image-not-found-live' });
  assert.ok(!('commands' in result), 'a failed sequence must not report a commands count as if it had succeeded');
});

test('GH #447 U3d: executePrimitive, sequence path -- a falsy/undefined dispatch result also stops the sequence (never treated as ok)', async () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1, others: [{ kind: 'image', imageIndex: 1, expectedParagraph: 'OTHER-1' }, { kind: 'image', imageIndex: 2, expectedParagraph: 'OTHER-2' }] };
  const calls = [];
  const dispatch = async cmd => { calls.push(cmd); return undefined; };
  const result = await docxAdapter.executePrimitive(null, op, { dispatch, target });
  assert.equal(calls.length, 1);
  assert.equal(result, undefined);
});

test("RED: executePrimitive, sequence path -- an empty target.others is a NAMED refusal, dispatch is NEVER called, never a silent { ok: true }", async () => {
  const op = { intent: 'set_z_order', kind: 'image', to: 'back', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1, others: [] };
  let called = false;
  const dispatch = async () => { called = true; return { ok: true }; };
  const result = await docxAdapter.executePrimitive(null, op, { dispatch, target });
  assert.equal(called, false);
  assert.deepEqual(result, { ok: false, dispatched: false, outcome: 'empty-command-sequence' });
});

test('NEGATIVE CONTROL: every rule fires on its own violation', () => {
  const fake = code => ({ file: 'families/x.cjs', full: path.join(DIR, 'families', 'x.cjs'), code });
  assert.equal(RULES['imports-outside-the-adapter'](fake("const s = require('../../../core/session/handle.cjs');")), true);
  assert.equal(RULES['imports-outside-the-adapter'](fake("const pw = require('playwright');")), true);
  assert.equal(RULES['session-open-or-close'](fake('await closeSession(h);')), true);
  assert.equal(RULES['persistence-or-save'](fake('await driver.forceSave();')), true);
  assert.equal(RULES['transport-backdoor'](fake('await handle.frame.evaluate(() => 1);')), true);
  assert.equal(RULES['receipt-as-authority'](fake('if (prior.receiptEvidence) skip();')), true);
  // and the string-literal blanking does not hide a real call next to a string
  assert.equal(RULES['persistence-or-save'](fake("const x = 'forceSave'; forceSave();")), true);
});
