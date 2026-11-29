'use strict';

/**
 * v2.0.0: documentserver-patches/9.3.5.0/fresh-install-v2.0.0.json installs cell /29 (the v1.2.0 plan's cell section,
 * unchanged) and word /19: the rev19 Bridge block followed by a one-byte ',' separator, inserted right before the word
 * anchor of the UNPATCHED 9.3.5.0 word bundle. Modelled on ds935-v120-fresh-install-plan.test.cjs.
 *
 * word.output_sha256 was MEASURED (2026-11-29) by running this repo's install_bridge.py --apply with this plan against
 * the unpatched 9.3.5.0 word sdk-all.js (input hash = the earlier plans' input); the output is byte-identical to the
 * word bundle served by the reference production deployment.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { ACCEPTED_RUNTIMES } = require('../../src/core/runtime-identity.cjs');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0');
const PLAN = JSON.parse(fs.readFileSync(path.join(DIR, 'fresh-install-v2.0.0.json'), 'utf8'));
const V120 = JSON.parse(fs.readFileSync(path.join(DIR, 'fresh-install-v1.2.0.json'), 'utf8'));
const sha = file => crypto.createHash('sha256').update(fs.readFileSync(path.join(DIR, file))).digest('hex');
const HEX64 = /^[0-9a-f]{64}$/;
const WORD_19_SERVED = '45a24d2920b3a0afafe8e35256e1a9f389a6b874635d5140cb755da037f1b671';

test('the plan installs cell /29 and word /19 -- both are accepted runtimes', () => {
  assert.equal(PLAN.cell.patchVersion, 'euro-office-bridge-v1/9.3.5.0/29');
  assert.equal(PLAN.word.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/19');
  for (const [target, format] of [['cell', 'xlsx'], ['word', 'docx']]) {
    assert.ok(ACCEPTED_RUNTIMES[format].some(r => r.patchVersion === PLAN[target].patchVersion), `${target}: not an accepted runtime`);
  }
});

test('the cell section is the v1.2.0 plan\'s, byte for byte (no cell change in 2.0.0)', () => {
  assert.deepEqual(PLAN.cell, V120.cell);
});

test('word: the rev19 Bridge block, then exactly one "," separator, both pinned by hash; same unpatched input and anchor', () => {
  const ins = PLAN.word.blocks.filter(b => 'file' in b);
  assert.equal(ins.length, 2);
  assert.equal(ins[0].file, 'euro-office-bridge-word-v1/rev19-candidate/bridge-block.js');
  assert.equal(ins[0].layer, PLAN.word.patchVersion);
  assert.equal(fs.readFileSync(path.join(DIR, ins[1].file), 'utf8'), ',');
  for (const b of ins) assert.equal(sha(b.file), b.sha256, b.file);
  assert.equal(PLAN.word.input_sha256, V120.word.input_sha256);
  assert.equal(PLAN.word.anchor, V120.word.anchor);
  assert.equal(PLAN.word.file, V120.word.file);
});

test('word.output_sha256 is the measured, production-served /19 bundle and differs from the /5 output', () => {
  assert.match(PLAN.word.output_sha256, HEX64);
  assert.equal(PLAN.word.output_sha256, WORD_19_SERVED);
  assert.notEqual(PLAN.word.output_sha256, V120.word.output_sha256);
});

const errors = plan => [
  ...['cell', 'word'].flatMap(t => plan[t].blocks.filter(b => 'file' in b && sha(b.file) !== b.sha256).map(b => `${t}:${b.file}`)),
  ...(plan.word.output_sha256 === WORD_19_SERVED ? [] : ['word:output']),
];

test('RED CONTROL: the same checks fail on a copy with a wrong block hash or a different output', () => {
  assert.deepEqual(errors(PLAN), []);
  const bad = JSON.parse(JSON.stringify(PLAN));
  bad.word.blocks[1].sha256 = bad.word.blocks[0].sha256;
  bad.word.output_sha256 = V120.word.output_sha256;
  assert.deepEqual(errors(bad), ['word:euro-office-bridge-word-v1/rev19-candidate/install-separator.js', 'word:output']);
});
