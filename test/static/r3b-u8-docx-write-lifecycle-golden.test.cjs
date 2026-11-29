'use strict';
// R3b U8: splitting docx-write-tools.cjs into contract / verify / execution modules must not change the DOCX WRITE
// execution lifecycle. The golden (test/fixtures/r3b-u8-docx-write-lifecycle-golden.json) was recorded on the accepted
// R3b U7 tree by test/fakes/docx-write-lifecycle.cjs: per scenario the ordered gate / lease / driver / config-source /
// package-source calls with a counting clock (Date.now is the scenario counter and every event advances it, so the
// receipt's timing fields are tied to the event order), the full receipt or the thrown error, the saves and the lease
// balance. Scenarios cover the normal path, stored-content verification, the section-start stored verify, a no-op
// retry, and failures at every lifecycle point (lease refusal / track / release, driver creation / open / dispatch /
// save / close, pre-write and post-save package reads, key rotation, the verify READ).
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('../fakes/docx-write-lifecycle.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const { rows: golden, freshRows: goldenFresh } = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3b-u8-docx-write-lifecycle-golden.json'), 'utf8'));
let live = null;
const run = async () => (live = live || await H.run(ROOT));
const codeOf = r => (r.threw ? 'THREW' : r.result && r.result.ok ? 'OK' : r.result && r.result.code);

test('R3b U8: the lifecycle golden covers the normal path, stored-content verification and every failure point', () => {
  const codes = new Set(golden.map(codeOf));
  for (const want of ['OK', 'BUSY', 'OPEN_FAILED', 'OPERATION_FAILED', 'EXECUTION_FAILED', 'STORED_CONTENT_MISMATCH', 'REFUSED_UNKNOWN_INTENT',
    'SECTION_START_NOT_STORED', 'SECTION_START_VERIFY_NOT_MEASURED', 'THREW']) assert.ok(codes.has(want), `no scenario ends in ${want}`);
  const sc = new Set(golden.map(r => r.result && r.result.persistence && r.result.persistence.storedContent && r.result.persistence.storedContent.status).filter(Boolean));
  for (const want of ['VERIFIED', 'MISMATCH', 'UNCERTAIN', 'NOT_APPLICABLE']) assert.ok(sc.has(want), `no stored-content ${want}`);
  for (const r of golden) assert.equal(r.gateActive, 0, `${r.id} left a lease held`);
  const restore = new Set(golden.map(r => r.result && r.result.persistence && r.result.persistence.linkedImageRestore && r.result.persistence.linkedImageRestore.status).filter(Boolean));
  for (const want of ['RESTORED', 'NOT_RESTORED']) assert.ok(restore.has(want), `no linked-image restore ${want}`);
});

test('R3b U8: every lifecycle scenario is byte-identical to R3b U7 (call order, clock, receipt, error, saves)', async () => {
  const rows = await run();
  assert.deepEqual(rows.map(r => r.id), golden.map(r => r.id));
  const byId = new Map(golden.map(r => [r.id, r]));
  for (const r of rows) {
    const g = byId.get(r.id);
    assert.deepEqual(r.events, g.events, `${r.id}: the lifecycle call order differs from U7`);
    assert.equal(JSON.stringify(r.result), JSON.stringify(g.result), `${r.id}: the receipt differs from U7`);
    assert.equal(r.threw, g.threw, `${r.id}: the thrown error differs from U7`);
    assert.equal(r.saves, g.saves, `${r.id}: saves`);
  }
});

test('R3b U8: the WRITE lease is released last among the write session events and the write driver closes before it', async () => {
  for (const r of await run()) {
    const at = re => r.events.findIndex(e => re.test(e));
    const release = at(/:lease#1\.release$/); const close = at(/:d1\.close$/); const open = at(/:d1\.open$/);
    if (release < 0) continue; // refused before admission
    if (close >= 0) assert.ok(close < release, `${r.id}: the write driver closes after the lease release`);
    if (open >= 0) assert.ok(open < release, `${r.id}`);
    // nothing of the WRITE driver happens after its lease is released
    assert.equal(r.events.slice(release + 1).some(e => /:d1\./.test(e)), false, `${r.id}: d1 used after release`);
  }
});

test('R3b U8: both fresh-session verifies (reject / accept-all, pending revisions) are byte-identical to R3b U7, faults included', async () => {
  const rows = await H.freshSessions(ROOT);
  assert.deepEqual(rows.map(r => `${r.layer}/${r.id}`), goldenFresh.map(r => `${r.layer}/${r.id}`));
  for (const [i, r] of rows.entries()) assert.equal(JSON.stringify(r), JSON.stringify(goldenFresh[i]), `${r.layer}/${r.id} differs from U7`);
  const statuses = new Set(goldenFresh.map(r => `${r.layer}:${r.threw ? 'THREW' : r.result && r.result.status}`));
  for (const want of ['fresh-session-bulk:VERIFIED', 'fresh-session-bulk:MISMATCH', 'fresh-session-bulk:UNCERTAIN', 'fresh-session-bulk:THREW',
    'fresh-session-pending:VERIFIED', 'fresh-session-pending:MISMATCH', 'fresh-session-pending:UNCERTAIN', 'fresh-session-pending:NOT_APPLICABLE', 'fresh-session-pending:THREW']) {
    assert.ok(statuses.has(want), `no ${want}`);
  }
  // the fresh-session lease is entered, the driver tracked, opened, read and closed, and only then released
  for (const r of goldenFresh) {
    const at = re => r.events.findIndex(e => re.test(e));
    const rel = at(/:lease#1\.release$/); const close = at(/:d1\.close$/); const open = at(/:d1\.open$/);
    if (rel < 0) continue;
    if (open >= 0) assert.ok(open < rel, `${r.id}: opened after the release`);
    if (close >= 0) assert.ok(close < rel, `${r.id}: closed after the release`);
    assert.equal(r.gateActive, 0, `${r.id} left a lease held`);
  }
});
