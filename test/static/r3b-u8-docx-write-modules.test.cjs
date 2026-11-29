'use strict';
// R3b U8: the DOCX WRITE tool is four modules -- docx-write-contract (schemas, intent stages, validation),
// docx-write-verify (the post-save checks), docx-write-execution (createDocxWriteExecution + the pre-dispatch stored
// readers) and docx-write-tools (createDocxWriteTool + every public name). Pinned here: each public name of the entry
// point IS the owning module's object; every module loads on its own in a fresh process (no circular-require
// placeholder) and only the dependency direction tools -> contract / verify / execution, execution -> verify; the
// contract loads no driver, browser runtime, session lifecycle, READ tool, XLSX module or WRITE tool; no DOCX WRITE
// module loads an XLSX adapter or write-tools.cjs.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..', '..');
const MODS = ['docx-write-contract', 'docx-write-verify', 'docx-write-execution'];
const D = require('../../src/server/docx-write-tools.cjs');
const own = Object.fromEntries(MODS.map(m => [m, require(`../../src/server/${m}.cjs`)]));
const fresh = m => {
  const code = `const b=new Set(Object.keys(require.cache));const x=require('./src/server/${m}.cjs');`
    + "const l=Object.keys(require.cache).filter(p=>!b.has(p)).map(p=>p.slice(process.cwd().length+1)).filter(p=>p.startsWith('src/'));"
    + 'process.stdout.write(JSON.stringify({keys:Object.keys(x),loaded:l}));';
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, `${m}: ${r.stderr}`);
  return JSON.parse(r.stdout);
};

test('R3b U8: every public name of docx-write-tools.cjs is the very object of exactly one owning module', () => {
  for (const name of Object.keys(D)) {
    const owners = MODS.filter(m => Object.prototype.hasOwnProperty.call(own[m], name));
    if (name === 'createDocxWriteTool') { assert.deepEqual(owners, [], 'createDocxWriteTool belongs to the entry point'); continue; }
    assert.equal(owners.length, 1, `${name}: owned by ${owners.join(', ') || 'no module'}`);
    assert.strictEqual(D[name], own[owners[0]][name], `${name}: not the owning module's object`);
  }
});

test('R3b U8: the public names sit in the module of their runtime role', () => {
  const where = name => MODS.find(m => Object.prototype.hasOwnProperty.call(own[m], name));
  for (const n of ['validateDocxWriteRequest', 'inputSchema', 'docxIntentRefusal', 'docxRoutedIntents', 'DOCX_STEP_SCHEMAS', 'DOCX_CONSTRAINTS', 'DOCX_STEP_SCHEMAS_ALL', 'DOCX_CONSTRAINTS_ALL']) assert.equal(where(n), 'docx-write-contract', n);
  for (const n of ['createDocxWriteExecution', 'countDocxPrewriteCensus', 'countDocxPrewriteCensusWithPackage', 'resolveImageIdSteps', 'IMAGE_ID_INTENTS', 'checkStoredChartPositionTargets', 'checkStoredGroupPositionTargets', 'checkStoredTableRowTargets', 'checkStoredSplitColsCeiling', 'resolveStoredRowFlagsSteps', 'resolveStoredSplitColsSteps', 'resolveStoredPageNumberingSteps', 'resolveStoredChartMarkerSteps', 'resolveStoredChartDataSteps', 'resolveStoredTextboxAutofitSteps']) assert.equal(where(n), 'docx-write-execution', n);
  for (const n of ['runDocxStoredContentVerify', 'runRejectAllFreshSessionVerify', 'runPendingRevisionFreshSessionVerify', 'taskHasPendingRevisionExemptStep', 'runFontCheck', 'applyFontCheck', 'runLinkedImageLossCheck', 'runSectionStartStoredVerify', 'runZOrderStoredVerify', 'applyTocMayBeStale']) assert.equal(where(n), 'docx-write-verify', n);
});

test('R3b U8: each module loads alone in a fresh process with the same public surface (no circular-require placeholder)', () => {
  for (const m of [...MODS, 'docx-write-tools']) {
    const got = fresh(m);
    assert.deepEqual(got.keys, Object.keys(m === 'docx-write-tools' ? D : own[m]), m);
  }
});

test('R3b U8: dependency direction and isolation of the four modules', () => {
  const req = m => [...fs.readFileSync(path.join(root, 'src/server', `${m}.cjs`), 'utf8').matchAll(/require\(\s*'\.\/(docx-write-[a-z-]+)\.cjs'\s*\)/g)].map(x => x[1]).filter(x => x !== 'docx-write-allowlist');
  assert.deepEqual(req('docx-write-contract'), []);
  assert.deepEqual(req('docx-write-verify'), []);
  assert.deepEqual(req('docx-write-execution'), ['docx-write-verify']);
  assert.deepEqual(req('docx-write-tools').sort(), ['docx-write-contract', 'docx-write-execution', 'docx-write-verify']);
  const contract = fresh('docx-write-contract').loaded;
  for (const re of [/driver/, /browser-runtime/, /core\/session\//, /server\/read-tools\.cjs$/, /server\/write-tools\.cjs$/, /adapters\/xlsx\//, /server\/xlsx-/, /docx-write-(verify|execution|tools)\.cjs$/]) {
    assert.deepEqual(contract.filter(p => re.test(p)), [], `the contract loads ${re}`);
  }
  for (const m of [...MODS, 'docx-write-tools']) {
    const l = fresh(m).loaded;
    assert.deepEqual(l.filter(p => /adapters\/xlsx\/|server\/write-tools\.cjs$|server\/xlsx-write-contract\.cjs$/.test(p)), [], `${m} loads an XLSX module`);
  }
});
