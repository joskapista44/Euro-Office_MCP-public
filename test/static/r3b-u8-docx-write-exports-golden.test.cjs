'use strict';
// R3b U8: src/server/docx-write-tools.cjs stays the compatible entry point of the DOCX WRITE tool after its internals
// moved to docx-write-contract / -verify / -execution. Its export surface is pinned against the accepted R3b U7 tree
// (test/fixtures/r3b-u8-docx-write-exports-golden.json, recorded by test/fakes/export-shape.cjs): the export names in
// order, the type, a deep digest per export (function source text, own properties with descriptor flags, frozen state)
// and one whole-surface digest that also covers identity ACROSS exports. The module is also required twice and from a
// fresh process: no lazy getter, no circular-require placeholder.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const { exportShape, surfaceDigest } = require('../fakes/export-shape.cjs');

const root = path.resolve(__dirname, '..', '..');
const golden = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3b-u8-docx-write-exports-golden.json'), 'utf8'));
const D = require('../../src/server/docx-write-tools.cjs');

test('R3b U8: docx-write-tools.cjs exports the same names, in the same order, with the same types as R3b U7', () => {
  const shape = exportShape(D);
  assert.deepEqual(shape.map(e => e.name), golden.exports.map(e => e.name));
  assert.deepEqual(shape.map(e => [e.name, e.type]), golden.exports.map(e => [e.name, e.type]));
  assert.equal(shape.length, 83);
});

test('R3b U8: every export is byte-identical to R3b U7 (function source, properties, descriptors, frozen state)', () => {
  const byName = new Map(exportShape(D).map(e => [e.name, e]));
  for (const want of golden.exports) {
    const got = byName.get(want.name);
    assert.deepEqual(got.info, want.info, `${want.name}: ${JSON.stringify(got.info)}`);
    assert.equal(got.digest, want.digest, `${want.name}: the deep export digest differs from U7`);
  }
});

test('R3b U8: the whole export surface digest (identity across exports) equals R3b U7', () => {
  assert.equal(surfaceDigest(D), golden.surface);
});

test('R3b U8: no export is a getter, and a fresh process sees the same complete surface (no circular-require placeholder)', () => {
  for (const k of Object.keys(D)) assert.ok('value' in Object.getOwnPropertyDescriptor(D, k), `${k} is an accessor`);
  assert.strictEqual(require('../../src/server/docx-write-tools.cjs'), D);
  const code = "const {exportShape,surfaceDigest}=require('./test/fakes/export-shape.cjs');const D=require('./src/server/docx-write-tools.cjs');"
    + 'process.stdout.write(JSON.stringify({surface:surfaceDigest(D),n:exportShape(D).length}));';
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  assert.deepEqual(JSON.parse(r.stdout), { surface: golden.surface, n: 83 });
});
