'use strict';

/**
 * EURO-MCP XLSX list-validation triple-quote card, U1: offline-only checks on
 * test/live/xlsx-list-validation-triple-quote-u1-probe.live.cjs -- the file itself needs a real DS
 * session (Playwright editor) and is NOT run here. Coverage: the module loads cleanly (every
 * `require` resolves) and CASES carries exactly the three measured shapes the review named, in the
 * order it named them.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/xlsx-list-validation-triple-quote-u1-probe.live.cjs';
const skip = needsPrivate('test/live/xlsx-list-validation-triple-quote-u1-probe.live.cjs');

test('the probe module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('CASES: exactly the three motor-level shapes the card named, in order -- MQ (manually quoted, today\'s adapter shape), MB (bare literal, the KONTROLL shape), MR (listRange)', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.CASES.map(c => c.k), ['MQ', 'MB', 'MR']);
  assert.equal(h.CASES.find(c => c.k === 'MQ').formula1, '"a,b"');
  assert.equal(h.CASES.find(c => c.k === 'MB').formula1, 'a,b');
  assert.equal(h.CASES.find(c => c.k === 'MR').formula1, '=$A$1:$A$3');
});
