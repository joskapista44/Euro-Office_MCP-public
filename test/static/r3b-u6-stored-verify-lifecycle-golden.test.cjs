'use strict';
// R3b U6: the shared post-save READ lease lifecycle (write-stored-verify.cjs withStoredVerifyRead) must leave both
// stored-content verifiers byte-identical to the accepted R3b U1-U5 tree (ref). The golden
// (test/fixtures/r3b-u6-stored-verify-lifecycle-golden.json) was recorded on that tree with the scenario driver
// test/fakes/stored-verify-lifecycle.cjs:
//   direct  -- runStoredContentVerify / runDocxStoredContentVerify with a counting clock that also advances on every
//              gate / driver event: overheadMs, the position of every now() call, the gate/driver call order, the
//              forwarded driver options and every thrown error are part of the compared output;
//   product -- the real WRITE tools with the fake transports, faults injected into the verify's own lease / driver.
// Every branch the plan names: opt-out, NOT_APPLICABLE, VERIFIED, MISMATCH, UNCERTAIN (read-incomplete,
// key-not-rotated, open-failed), lease refusal, and exceptions from track / createDriver / open / the READ callback /
// close / release.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('../fakes/stored-verify-lifecycle.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const verifiers = H.loadVerifiers(ROOT); // before anything else in this process loads write-tools.cjs
const { rows: golden } = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3b-u6-stored-verify-lifecycle-golden.json'), 'utf8'));
const key = r => `${r.layer}/${r.format}/${r.id}`;
const byKey = new Map(golden.map(r => [key(r), r]));
const statusOf = r => {
  const sc = r.layer === 'direct' ? r.result : r.result && r.result.persistence ? r.result.persistence.storedContent : undefined;
  if (r.threw) return 'THREW';
  if (sc === null) return 'null';
  if (sc === undefined || sc === '<absent>') return 'absent';
  return `${sc.status}${sc.failureReason ? `/${sc.failureReason}` : ''}`;
};

let live = null;
const run = async () => (live = live || [...await H.direct(ROOT, verifiers), ...await H.product(ROOT)]);

test('R3b U6: the golden covers every stored-content branch, in both layers and both formats', () => {
  for (const layer of ['direct', 'product']) for (const format of ['xlsx', 'docx']) {
    const seen = new Set(golden.filter(r => r.layer === layer && r.format === format).map(statusOf));
    for (const want of ['VERIFIED', 'MISMATCH', 'UNCERTAIN/read-incomplete', 'UNCERTAIN/key-not-rotated', 'UNCERTAIN/open-failed', 'THREW', layer === 'direct' ? 'null' : 'absent']) {
      assert.ok(seen.has(want), `${layer}/${format} golden has no ${want}: ${[...seen].join(', ')}`);
    }
    assert.ok([...seen].some(s => s.startsWith('NOT_APPLICABLE/')), `${layer}/${format} golden has no NOT_APPLICABLE`);
  }
  const thrown = new Set(golden.filter(r => r.threw).map(r => r.threw.replace(/d\d\./, 'd.')));
  for (const want of ['Error: track boom', 'Error: release boom', 'Error: createDriver boom', 'Error: d.open sync boom', 'Error: d.open async boom', 'Error: d.close sync boom', 'Error: read callback boom']) {
    assert.ok(thrown.has(want), `no scenario throws ${want}`);
  }
});

test('R3b U6: every recorded scenario is byte-identical to the accepted U1-U5 tree (receipt, error, clock, event order)', async () => {
  const rows = await run();
  assert.deepEqual(rows.map(key), golden.map(key), 'the scenario set itself changed');
  for (const r of rows) assert.equal(JSON.stringify(r), JSON.stringify(byKey.get(key(r))), `${key(r)} differs from the U1-U5 golden`);
});

test('R3b U6: the READ lease order is enter -> create -> track -> open -> read -> close -> release, close only after a successful open', async () => {
  const rows = (await run()).filter(r => r.layer === 'direct');
  const at = (r, re) => r.events.findIndex(e => re.test(e));
  for (const r of rows) {
    const enter = at(r, /:gate\.enter#1$/), create = at(r, /:createDriver\(/), track = at(r, /:lease#1\.track/), open = at(r, /:d1\.open$/),
      close = at(r, /:d1\.close$/), release = at(r, /:lease#1\.release$/);
    if (enter < 0) continue; // never reached admission (opt-out, NOT_APPLICABLE, no targets, no key rotation)
    assert.equal(r.gateActive, 0, `${key(r)} left a lease held`);
    assert.ok(release > enter, `${key(r)} never released its lease`);
    assert.equal(release, Math.max(...r.events.map((e, i) => (/:lease#1\./.test(e) || /:d1\./.test(e) ? i : -1))), `${key(r)}: release is not the last lease/driver event`);
    if (create < 0) continue; // lease refused before a driver existed
    assert.ok(enter < create && (track < 0 || create < track) && (open < 0 || track < open), `${key(r)}: ${r.events.join(' ')}`);
    const openOk = r.events.some(e => /:d1\.readLive$/.test(e));
    if (open >= 0 && !openOk && /open/.test(r.id)) assert.equal(close, -1, `${key(r)}: close after a failed open`);
    if (openOk) assert.ok(open < close && close < release, `${key(r)}: ${r.events.join(' ')}`);
  }
});

test('R3b U6: on an unsuccessful open the clock is read BEFORE the lease is released (the pre-U6 overheadMs point)', async () => {
  const rows = (await run()).filter(r => r.layer === 'direct' && ['open-notok', 'open-null'].includes(r.id));
  assert.equal(rows.length, 4);
  for (const r of rows) {
    const release = r.events.find(e => /:lease#1\.release$/.test(e));
    const releaseTick = Number(release.split(':')[0]);
    // t0 is read at tick 0; the open-failed overheadMs is the tick of the now() that precedes the release event
    assert.equal(r.result.overheadMs, releaseTick - 1, `${key(r)}: overheadMs ${r.result.overheadMs}, release at ${releaseTick}`);
  }
});
