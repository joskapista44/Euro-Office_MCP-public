'use strict';

/**
 * GH #418 (P1): offline-only checks on
 * test/live/docx-gh418-track-changes-write-gate-product.live.cjs -- the file itself needs a real
 * DS session and is NOT run here. This is a product-endpoint harness (no embedded Builder script
 * strings), so there is nothing for `vm.Script` to check; coverage here is the pure helpers
 * (`findByPrefix`/`findIndexByPrefix`/`neighbourTextOf`/`isOpenFailed`/`classifyCaughtError`/
 * `SettleTimeoutError`), the no-collision property every new literal needs against the #393
 * fixture it reuses SETUP from, and that every `require` the file makes actually resolves.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh418-track-changes-write-gate-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh418-track-changes-write-gate-product.live.cjs');

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('findByPrefix: the first block whose text STARTS WITH the prefix, never a substring match elsewhere in the text', { skip }, () => {
  const h = require(HARNESS);
  const blocks = [{ text: 'Other GH393DEL not at the start' }, { text: 'GH393DEL keep end' }, { text: 'GH393DEL second match, never reached' }];
  const found = h.findByPrefix(blocks, 'GH393DEL');
  assert.equal(found.text, 'GH393DEL keep end', 'the FIRST block whose text starts with the prefix, not the one that merely contains it');
});

test('findByPrefix: no match -> undefined, never a throw; empty/undefined blocks array -> undefined too', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.findByPrefix([{ text: 'nothing here' }], 'GH393DEL'), undefined);
  assert.equal(h.findByPrefix([], 'GH393DEL'), undefined);
  assert.equal(h.findByPrefix(undefined, 'GH393DEL'), undefined);
  // a block whose text is not a string (e.g. a table/list block shape) is skipped, never thrown on.
  assert.equal(h.findByPrefix([{ rows: [] }, { text: 'GH393DEL ok' }], 'GH393DEL').text, 'GH393DEL ok');
});

test('R2/R3/R5 new-text literals and the R4 target/new-text do not collide with any #393 SETUP fixture literal -- an accidental collision would make a round\'s own selector ambiguous against content this harness did not intend to touch', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const fixtureLiterals = [
    h393.OUTSIDE, h393.P_PLAIN_BASE, h393.P_INS_BASE, h393.P_INS_TRACKED_SUFFIX,
    h393.P_DEL_BASE, h393.P_DEL_WORD, h393.P_FMT_BASE, h393.P_WITNESS_BASE, h393.P_WITNESS_TRACKED_SUFFIX,
  ];
  const own = [h.R2_NEW_TEXT, h.R3_NEW_TEXT, h.R5_NEW_TEXT, h.R4_NEW_TEXT];
  for (const lit of own) for (const fixtureLit of fixtureLiterals) assert.notEqual(lit, fixtureLit, `${lit} collides with ${fixtureLit}`);
  // R4_TARGET is DELIBERATELY one of the fixture's OWN pre-existing (non-SETUP) paragraphs
  // (the raw W010-RICH-BASE.docx content, never touched by h393.setupBody) -- confirm it is NOT
  // one of the SETUP-added literals above (those only exist AFTER setupBody runs, and R4's whole
  // point is a copy where setupBody never ran).
  for (const fixtureLit of fixtureLiterals) assert.notEqual(h.R4_TARGET, fixtureLit);
});

test('findIndexByPrefix: the INDEX of the first block whose text starts with the prefix, or -1', { skip }, () => {
  const h = require(HARNESS);
  const blocks = [{ text: 'other' }, { text: 'GH393DEL keep end' }, { text: 'GH393DEL second, never reached' }];
  assert.equal(h.findIndexByPrefix(blocks, 'GH393DEL'), 1);
  assert.equal(h.findIndexByPrefix(blocks, 'NOPE'), -1);
  assert.equal(h.findIndexByPrefix([], 'GH393DEL'), -1);
  assert.equal(h.findIndexByPrefix(undefined, 'GH393DEL'), -1);
});

test('neighbourTextOf: a text-bearing neighbour\'s own text, truncated to 80 chars; a missing/non-text neighbour (edge, list, table) is the empty string (the SAME meaning NEIGHBOUR_TEXT\'s own schema gives the document edge)', { skip }, () => {
  const h = require(HARNESS);
  const blocks = [{ text: 'short neighbour' }, { text: 'target' }, { rows: [] }, { text: 'x'.repeat(120) }];
  assert.equal(h.neighbourTextOf(blocks, 0), 'short neighbour');
  assert.equal(h.neighbourTextOf(blocks, -1), '', 'index -1 (the document edge, before the first block) is empty');
  assert.equal(h.neighbourTextOf(blocks, 2), '', 'a non-text (table/list) neighbour is treated as the edge, not thrown on');
  assert.equal(h.neighbourTextOf(blocks, 99), '', 'an out-of-range index is the edge, not a throw');
  const truncated = h.neighbourTextOf(blocks, 3);
  assert.equal(truncated.length, 80, 'NEIGHBOUR_TEXT\'s own schema caps at 80 chars');
  assert.equal(truncated, 'x'.repeat(80));
});

test('isOpenFailed: matches ONLY the exact {ok:false, stage:"OPEN", code:"OPEN_FAILED"} shape docx_read\'s own handler returns on a failed open -- never a throw on a missing/malformed row', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.isOpenFailed({ ok: false, stage: 'OPEN', code: 'OPEN_FAILED', reason: 'no-ds-event: no onDocumentReady/onError/onWarning/onInfo observed in the wait window' }), true);
  // NEG. KONTROLL: a successful read, and three near-miss shapes that must NOT match --
  // reason alone is not the signal, nor is a different code/stage/ok combination.
  assert.equal(h.isOpenFailed({ ok: true, blocks: [] }), false);
  assert.equal(h.isOpenFailed({ ok: false, stage: 'DISPATCH', code: 'OPEN_FAILED' }), false);
  assert.equal(h.isOpenFailed({ ok: false, stage: 'OPEN', code: 'SOME_OTHER_CODE' }), false);
  assert.equal(h.isOpenFailed({ ok: true, stage: 'OPEN', code: 'OPEN_FAILED' }), false);
  assert.equal(h.isOpenFailed(null), false);
  assert.equal(h.isOpenFailed(undefined), false);
});

test('SettleTimeoutError: carries the detail object and a dedicated .code, so a catch block can tell it apart from any other thrown error', { skip }, () => {
  const h = require(HARNESS);
  const detail = { ms: 90001, polls: 19, key: 'abc123' };
  const err = new h.SettleTimeoutError(detail);
  assert.ok(err instanceof Error);
  assert.equal(err.code, 'SETUP_KEY_NEVER_SETTLED');
  assert.equal(err.message, 'setup-key-never-settled');
  assert.equal(err.detail, detail);
});

test('classifyCaughtError: a SettleTimeoutError becomes NEM-MERT(setup-key-never-settled) with its detail carried as setupSettle; any other error becomes the generic ERROR verdict', { skip }, () => {
  const h = require(HARNESS);
  const detail = { ms: 90002, polls: 19, key: null };
  const settleResult = h.classifyCaughtError(new h.SettleTimeoutError(detail));
  assert.deepEqual(settleResult, { VERDICT: 'NEM-MERT', NEM_MERT_REASON: 'setup-key-never-settled', setupSettle: detail });

  const plainResult = h.classifyCaughtError(new Error('something else entirely'));
  assert.deepEqual(plainResult, { VERDICT: 'ERROR', ERROR: 'something else entirely' });

  // a non-Error thrown value (e.g. a plain string/object) is still handled -- never a second throw
  // from inside the classifier itself.
  assert.deepEqual(h.classifyCaughtError('a bare string'), { VERDICT: 'ERROR', ERROR: 'a bare string' });
  assert.deepEqual(h.classifyCaughtError(undefined), { VERDICT: 'ERROR', ERROR: 'undefined' });
});
