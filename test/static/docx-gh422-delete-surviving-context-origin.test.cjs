'use strict';

/**
 * GH #422 U3 (per a maintainer's instruction): "a delete-surviving-context-not-found eredete egy offline
 * reprodukcioval". This is an HONEST ELIMINATION, not a full explanation -- the card's own allowance
 * ("Ha a javitasod utan sem tudod, nevesitve maradjon") is used here.
 *
 * The LIVE round saw this reason string on a `rewrite_paragraph` task over the PAGEREF host
 * paragraph. The string, however, belongs EXCLUSIVELY to the UNRELATED `delete_paragraph` family
 * (paragraph.cjs, delete-surviving-context-ambiguous's sibling) -- grep-confirmed below. These
 * tests RULE OUT the adapter/classify()/text.cjs layer as the origin:
 *   1. `delete-surviving-context-not-found` exists in exactly one source file, paragraph.cjs, which
 *      is the `paragraph-structure` family, never `text`.
 *   2. `rewrite_paragraph` resolves to the `text` family exclusively (intents.cjs), never
 *      `paragraph-structure`.
 *   3. A fake-driver run of the EXACT task shape that failed LIVE (rewrite_paragraph over the
 *      PAGEREF host's exact text) APPLIES cleanly through the real classify()/dispatch path --
 *      ruling out a classify-time refusal as the LIVE failure's source.
 *
 * What remains NEM-MERT, named rather than guessed: the exact LIVE mechanism that produced this
 * string on that round. Candidates not ruled out here (no LIVE access from this offline session):
 * a stale/cached receipt from an EARLIER delete_paragraph step in the same multi-step LIVE run
 * leaking into a later step's reported reason (a receipt-plumbing bug, not a classify() bug); or a
 * live engine-side state the fake driver cannot reproduce. A future LIVE round, re-running the
 * EXACT failing step in isolation (no prior delete_paragraph step in the same task), would settle
 * which.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { INTENTS } = require('../../src/adapters/docx/intents.cjs');

test('the reason string exists in exactly one source file, and it is NOT text.cjs', () => {
  const familiesDir = path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families');
  const hits = [];
  for (const f of fs.readdirSync(familiesDir)) {
    const body = fs.readFileSync(path.join(familiesDir, f), 'utf8');
    if (body.includes('delete-surviving-context-not-found')) hits.push(f);
  }
  assert.deepEqual(hits, ['paragraph.cjs'], 'the string lives exclusively in the delete_paragraph family');
  assert.ok(!hits.includes('text.cjs'), 'text.cjs (rewrite_paragraph\'s own family) never produces this string');
});

test('rewrite_paragraph routes to the text family, never paragraph-structure (the family that owns the string)', () => {
  const row = INTENTS.find(i => i.intent === 'rewrite_paragraph');
  assert.equal(row.family, 'text');
  const delRow = INTENTS.find(i => i.intent === 'delete_paragraph');
  assert.equal(delRow.family, 'paragraph-structure', 'the OWNING family of the string is a different intent entirely');
});

test('NEG CONTROL: the string is reachable through delete_paragraph, confirming the grep is not blind', () => {
  const familiesDir = path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families');
  const body = fs.readFileSync(path.join(familiesDir, 'paragraph.cjs'), 'utf8');
  assert.match(body, /delete-surviving-context-not-found/);
  assert.match(body, /delete-surviving-context-ambiguous/, 'its named sibling outcome is right next to it');
});

test('a fake-driver run of the EXACT failing LIVE shape (rewrite_paragraph over the PAGEREF host text) APPLIES cleanly -- classify()/dispatch is ruled out as the LIVE failure\'s origin', async () => {
  const RICH = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
  const TARGET = 'GH397PAGEREF host: 0';
  const doc = () => [
    { text: 'GH397 Heading One', level: 1, props: { ...RICH, bold: true } },
    { text: TARGET, props: { ...RICH } },
    { text: 'GH397WITNESS host: ', props: { ...RICH } },
  ];
  const task = { id: 't', steps: [{ intent: 'rewrite_paragraph', selector: { text: TARGET }, text: 'GH397PAGEREF REWRITTEN' }] };
  const planned = planOperations(task);
  assert.equal(planned.ok, true, planned.detail);
  let t = 0;
  const store = createStore(doc());
  const driver = createFakeDocxDriver(store, {});
  const result = await withSession(
    { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } },
    docxAdapter, createExecutor(task),
  );
  assert.equal(result.execution.appliedOperations[0].status, 'APPLIED', JSON.stringify(result.execution.appliedOperations));
  assert.doesNotMatch(JSON.stringify(result.execution.appliedOperations), /delete-surviving-context/, 'the reason string never appears on this path');
});
