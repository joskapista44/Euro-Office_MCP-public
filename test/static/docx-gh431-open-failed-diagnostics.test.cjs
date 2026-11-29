'use strict';

/**
 * GH #431 U2: offline-only checks on test/live/docx-gh431-open-failed-diagnostics.live.cjs -- the file
 * itself needs a real DS session and is NOT run here. Following the mandatory lesson from the GH #385-and-
 * on harness family: every step shape the harness builds is sent through the product's OWN pre-dispatch
 * validation here, offline, before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const HARNESS = '../live/docx-gh431-open-failed-diagnostics.live.cjs';
const skip = needsPrivate('test/live/docx-gh431-open-failed-diagnostics.live.cjs', 'test/live/docx-rewrite.live.cjs');

test('the harness module loads without throwing -- every require resolves', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
  const h = require(HARNESS);
  for (const name of ['driverWith', 'readSectionCount', 'writeOnce', 'partA', 'partB', 'partC']) {
    assert.equal(typeof h[name], 'function', name);
  }
});

/** The EXACT set_page_setup step writeOnce() builds, for both parities of its own cycle%2 branch --
 * mirrored here (not imported) because the real shape lives inside writeOnce()'s own driver-bound call;
 * this test proves the SHAPE passes pre-dispatch validation, not that writeOnce() itself does (that needs
 * a live DS session, which this file never has). */
function stepFor(sectionCount, cycle) {
  const margins = cycle % 2 === 0
    ? { top: 1000, right: 900, bottom: 1000, left: 1500 }
    : { top: 1100, right: 900, bottom: 1000, left: 1500 };
  return { intent: 'set_page_setup', section: { index: 0, of: sectionCount }, margins };
}

test('set_page_setup (both margin parities, several section counts): passes pre-dispatch validation, no text anchor needed', () => {
  for (const sectionCount of [1, 2, 3]) {
    for (const cycle of [0, 1, 2, 3]) {
      const steps = [stepFor(sectionCount, cycle)];
      const v = validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps } });
      assert.equal(v.ok, true, `section=${sectionCount} cycle=${cycle}: ${v.reason}`);
    }
  }
});

test('the two margin sets used across cycles are genuinely different -- a retry/rerun is never a no-op write', () => {
  assert.notDeepEqual(stepFor(1, 0).margins, stepFor(1, 1).margins);
  // the SAME cycle parity always gives the SAME margins (deterministic, not random per call)
  assert.deepEqual(stepFor(1, 0).margins, stepFor(1, 2).margins);
  assert.deepEqual(stepFor(1, 1).margins, stepFor(1, 3).margins);
});

