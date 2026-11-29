'use strict';
// R3c: every place that defined a helper R3c shares must behave byte for byte as it did on the accepted R3b U8 tree.
// The golden (test/fixtures/r3c-shared-helpers-golden.json) was recorded on 1d99b7a4, before any R3c production change,
// by test/fakes/r3c-shared-helpers.cjs: per group and per member (module + local binding), the rows of one corpus --
// boundary and seeded generated inputs plus the real inputs the full suite passed on 1d99b7a4
// (test/fixtures/r3c-shared-helpers-captured.json) -- each the result or the thrown error class and message, any
// argument mutation, and for the broker client every request it sent. The members are reached through a second,
// in-memory instance of their module, so a module-private copy is tested exactly like an exported one.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('../fakes/r3c-shared-helpers.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const golden = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3c-shared-helpers-golden.json'), 'utf8'));
let live = null;
const run = async () => (live = live || await H.run(ROOT));

test('R3c: the golden names every shared group and every former copy, and its corpus discriminates', () => {
  assert.deepEqual(Object.keys(golden.groups), H.GROUPS.map(g => g.id));
  for (const g of H.GROUPS) {
    assert.deepEqual(golden.groups[g.id].members, g.members.map(([f, n]) => `${f}#${n}`), `${g.id}: members`);
    assert.ok(golden.groups[g.id].rows.length > 0, `${g.id}: an empty corpus proves nothing`);
  }
  // the four XML entity decoders differ on purpose (coercion, falsy handling, character references): the corpus must
  // tell every pair apart, or a wrong variant picked for a member would pass
  const xe = ['R3C-XE1', 'R3C-XE2', 'R3C-XE3', 'R3C-XE4'].map(id => JSON.stringify(golden.groups[id].rows));
  for (let i = 0; i < xe.length; i++) for (let j = i + 1; j < xe.length; j++) assert.notEqual(xe[i], xe[j], `XML decoder variants ${i + 1} and ${j + 1} are indistinguishable`);
  assert.notEqual(JSON.stringify(golden.groups['R3C-MALA'].rows), JSON.stringify(golden.groups['R3C-MALB'].rows), 'the two malformed-PDF refusal variants are indistinguishable');
});

test('R3c: every former copy of every shared helper is byte-identical to R3b U8 on the whole corpus', async () => {
  const cur = await run();
  for (const g of H.GROUPS) {
    for (const [f, n] of g.members) {
      const rows = cur[g.id][`${f}#${n}`];
      assert.equal(JSON.stringify(rows), JSON.stringify(golden.groups[g.id].rows), `${g.id}: ${f}#${n} differs from R3b U8`);
    }
  }
});
