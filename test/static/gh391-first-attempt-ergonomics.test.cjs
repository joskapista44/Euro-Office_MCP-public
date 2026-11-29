'use strict';

/**
 * GH #391 (DOCX ERGONOMICS, the #370 tracker, the #390 follow-on): five FIRST-ATTEMPT guesses the
 * simple-tasks harness (run 73f630) measured as named, zero-write refusals -- correctly refused,
 * but the refusal text itself did not point anywhere. U1-U5, each a separate, independent fix:
 *
 *   U1 document_create + `paragraph`          -> the refusal now names the rewrite_paragraph +
 *                                                 { emptyDocument: true } path (GH #307/#387).
 *   U2 `replace_text` (no such intent)         -> *** SUPERSEDED BY GH #490: `replace_text` now
 *                                                 IS a real, allowlisted intent (document-wide,
 *                                                 non-tracked literal find/replace) -- the hint
 *                                                 entry (UNKNOWN_INTENT_HINTS.replace_text) is
 *                                                 removed in that same patch, since the allowlist
 *                                                 check resolves the intent before the hint map is
 *                                                 ever consulted. The U2 test below now confirms
 *                                                 `replace_text` is ACCEPTED, not refused. ***
 *   U3 insert_paragraph_after/before + `style` -> the refusal now names insert_paragraphs' own
 *                                                 per-item `style`.
 *   U4 apply_list selector.text as an array    -> *** SUPERSEDED BY GH #392 (its own test file,
 *                                                 gh392-docx-multi-item-apply-list.test.cjs) ***.
 *                                                 At #391 delivery time the refusal named "one
 *                                                 apply_list call per paragraph" because that WAS
 *                                                 the only working shape then -- TWICE-CORRECTED in
 *                                                 THIS card alone before landing (kept here so the
 *                                                 history is not lost): this file's 1st draft said
 *                                                 "one call per paragraph" (right, no reason given)
 *                                                 -> a maintainer's 1st correction (#391 comment #ref)
 *                                                 said "several steps in one task continue one
 *                                                 list" (families/list.cjs's annotateTask in
 *                                                 ISOLATION -- true of the adapter, false of the
 *                                                 product: zero had not checked the server gate) ->
 *                                                 a maintainer's OWN correction of that (#391 comment
 *                                                 #ref) measured the SOLO_INTENTS refusal and
 *                                                 restored the original wording, now WITH the
 *                                                 reason -- the state THIS card landed in. GH #392
 *                                                 then RELEASED exactly the gap that wording named
 *                                                 (several same-type+level apply_list steps, ADJACENT
 *                                                 paragraphs, in ONE task, now grow one list) -- the
 *                                                 hint text and the U4 tests below are updated to
 *                                                 match; the superseded "3 steps -> refused" test is
 *                                                 REPLACED by "3 steps -> APPLIED" (#392's own
 *                                                 positive/negative controls live in its own file).
 *   U5 delete_paragraph { selector: { text } } -> NOT turned into an unconditional JSON-Schema
 *                                                 `required` (before/after are meaningful, and
 *                                                 required, ONLY on the text branch -- a fingerprint
 *                                                 / sectionHeading+paragraphOrdinal selector never
 *                                                 carries them, and this minimal schema interpreter
 *                                                 has no conditional-required). The schema's own
 *                                                 `description` states the requirement instead; the
 *                                                 pre-dispatch refusal (unchanged, already named) is
 *                                                 the actual enforcement.
 *
 * None of these change WHAT is accepted (U4/U5 deliberately do not widen any shape) -- only the
 * text of an already-correct refusal, plus two schema `description` fields. Mechanism, not a new
 * capability: an opt-in `hintOnWrongType` (write-tools.cjs's own `check()`, the type-mismatch
 * branch) and `fieldHints` (its UNKNOWN_FIELD branch) -- both no-ops for every schema node that
 * does not set them, so every OTHER intent/field is provably unaffected (U3's own NEG. KONTROLL
 * below, plus the full existing suite).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const D = require('../../src/server/docx-write-tools.cjs');
const { validateRequest: documentCreateValidate } = require('../../src/server/document-create-tool.cjs');

const req = steps => ({ fileId: '1303626', task: { steps } });

// ---- U1: document_create + `paragraph` ------------------------------------------------------------

test('U1: document_create + paragraph -- the refusal names rewrite_paragraph + emptyDocument, RED on the pre-#391 message', () => {
  const r = documentCreateValidate({ format: 'docx', target: { kind: 'nextcloud', path: '/a.docx' }, paragraph: 'hi' });
  assert.equal(r.ok, false);
  assert.match(r.reason, /unknown argument\(s\): paragraph/);
  assert.match(r.reason, /rewrite_paragraph/);
  assert.match(r.reason, /emptyDocument/);
});

test('U1 NEG. KONTROLL: an unrelated unknown argument (no `paragraph`) is unaffected -- no hint appended', () => {
  const r = documentCreateValidate({ format: 'docx', target: { kind: 'nextcloud', path: '/a.docx' }, zebra: 1 });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'unknown argument(s): zebra');
  assert.doesNotMatch(r.reason, /rewrite_paragraph/);
});

// ---- U2: `replace_text` -- SUPERSEDED BY GH #490, see this file's own header comment ---------------

test('U2 (superseded by GH #490): replace_text is now a REAL, allowlisted intent -- the schema accepts a well-formed step (no rewrite_paragraph hint, no REFUSED_UNKNOWN_INTENT)', () => {
  const problem = require('../../src/server/write-tools.cjs').check(D.DOCX_STEP_SCHEMAS_ALL.replace_text, { intent: 'replace_text', find: 'a', replace: 'b' }, 'step');
  assert.equal(problem, null);
  assert.equal(D.docxIntentRefusal('replace_text', 0), null);
});

test('U2 NEG. KONTROLL: a different, genuinely unknown intent still carries no hint (the hint map is empty since GH #490, kept for the next first-attempt guess)', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'zebra_intent', selector: { text: 'x' } }]));
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'step 0: unknown intent zebra_intent');
});

// ---- U3: insert_paragraph_before/after + `style` -----------------------------------------------------

test('U3: insert_paragraph_after + style -- the refusal names insert_paragraphs\' per-item style', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'insert_paragraph_after', selector: { text: 'x' }, text: 'y', style: 'Heading 1' }]));
  assert.equal(r.ok, false);
  assert.equal(r.code, 'UNKNOWN_FIELD');
  assert.match(r.reason, /unknown field .*\.style/);
  assert.match(r.reason, /insert_paragraphs/);
});

test('U3: insert_paragraph_before + style -- same hint, the other side', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'insert_paragraph_before', selector: { text: 'x' }, text: 'y', style: 'Heading 1' }]));
  assert.equal(r.ok, false);
  assert.match(r.reason, /insert_paragraphs/);
});

test('U3 NEG. KONTROLL: an unrelated unknown field on the SAME intent carries no hint; a `style` field elsewhere (replace_table_cell) is also unaffected', () => {
  const noHint = D.validateDocxWriteRequest(req([{ intent: 'insert_paragraph_after', selector: { text: 'x' }, text: 'y', zebra: 1 }]));
  assert.equal(noHint.ok, false);
  assert.doesNotMatch(noHint.reason, /insert_paragraphs/);
  const other = D.validateDocxWriteRequest(req([{ intent: 'replace_table_cell', selector: { tableAnchor: 'x', row: 0, column: 0 }, text: 'y', style: 'Heading 1' }]));
  assert.equal(other.ok, false);
  assert.doesNotMatch(other.reason, /insert_paragraphs/, 'a DIFFERENT intent\'s own unknown-field refusal must not borrow this hint');
});

// ---- U4: apply_list selector.text as an array -------------------------------------------------------

test('U4: apply_list selector.text as an array -- the refusal names the WORKING shape (GH #392: several steps, same type+level, adjacent paragraphs)', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'apply_list', selector: { text: ['a', 'b'] }, type: 'bullet' }]));
  assert.equal(r.ok, false);
  assert.equal(r.code, 'REFUSED_SHAPE');
  assert.match(r.reason, /selector\.text must be a string/);
  assert.match(r.reason, /one paragraph per apply_list STEP, not a batched selector/);
});

test('U4: the SAME hint on the list family\'s relative intents (indent_list_item / outdent_list_item / remove_list / set_list_level), since they share the schema object', () => {
  for (const intent of ['indent_list_item', 'outdent_list_item', 'remove_list']) {
    const r = D.validateDocxWriteRequest(req([{ intent, selector: { text: ['a', 'b'] } }]));
    assert.equal(r.ok, false, intent);
    assert.match(r.reason, /one paragraph per apply_list STEP, not a batched selector/, intent);
  }
  const level = D.validateDocxWriteRequest(req([{ intent: 'set_list_level', selector: { text: ['a', 'b'] }, level: 1 }]));
  assert.equal(level.ok, false);
  assert.match(level.reason, /one paragraph per apply_list STEP, not a batched selector/);
});

test('U4 NEG. KONTROLL: apply_list with a genuinely wrong type (a number) on selector.text is unaffected -- no hint, same bare message as before', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'apply_list', selector: { text: 42 }, type: 'bullet' }]));
  assert.equal(r.ok, false);
  assert.match(r.reason, /selector\.text must be a string/);
  assert.doesNotMatch(r.reason, /one paragraph per apply_list STEP, not a batched selector/);
});

test('U4 NEG. KONTROLL: apply_list with a single, correct string text is unaffected by the hint mechanism (still reaches the real planner, not a shape refusal)', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'apply_list', selector: { text: 'a single paragraph' }, type: 'bullet' }]));
  // refused downstream (the paragraph does not exist in no document context here), but NOT at the
  // array-shape check -- proves the hint path is not accidentally firing on the happy path
  assert.doesNotMatch(JSON.stringify(r), /one paragraph per apply_list STEP, not a batched selector/);
});

test('U4: apply_list\'s OWN schema carries the same corrected text (a reader of the schema, not just a refused caller, sees the working shape)', () => {
  const schema = D.DOCX_STEP_SCHEMAS.apply_list;
  assert.match(schema.description, /Targets exactly ONE paragraph/);
});

// *** SUPERSEDED BY GH #392 ***: at #391 delivery time, three apply_list steps in one task were
// refused PRE_DISPATCH (SOLO_INTENTS + deleteNotAlone) -- that WAS the measured product behaviour,
// and the hint text correctly named it. GH #392 released exactly that shape for the SAME type+level,
// ADJACENT-paragraph case (its own full positive/negative coverage:
// test/acceptance/gh392-docx-multi-item-apply-list.test.cjs). The one case that stays refused here
// (mixed type/level, or ANY other intent in the task) is still SOLO_INTENTS -- covered by #392's own
// NEG. KONTROLL tests, not duplicated in this file.
//
// What stays TRUE after #392, and is kept here because it is still exactly what THIS card's hint
// text promises: apply_list used as THREE SEPARATE calls (three independent, single-step tasks --
// not one task with three steps) still starts three SEPARATE lists. #392 only changed the
// single-task, multi-step shape; it did not make separate calls continue each other's numbering.
test('U4 behaviour: three SEPARATE apply_list calls (three single-step tasks) each start their own list -- three distinct numIds', async () => {
  const { withSession } = require('../../src/core/session/lifecycle.cjs');
  const { createExecutor } = require('../../src/core/execution/executor.cjs');
  const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
  const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
  const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
  const ITEMS = ['T6 item one', 'T6 item two', 'T6 item three'];
  const doc = () => ITEMS.map(text => ({ text, props: { ...PLAIN } }));
  const numIdOf = (store, text) => { const p = store.durable.find(x => x.text === text); return p && p.list ? p.list.numId : null; };
  async function runOneStepTask(store, step) {
    const driver = createFakeDocxDriver(store, {});
    const options = { driver, fileId: 'd', now: () => 1, ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
    // each separate call is validated through the SAME product gate (a single-step task is NOT
    // refused by SOLO_INTENTS/deleteNotAlone -- that is exactly what makes it "separate calls")
    const v = D.validateDocxWriteRequest(req([step]));
    assert.equal(v.ok, true, JSON.stringify(v));
    await withSession(options, docxAdapter, createExecutor({ id: 'u4', steps: [step] }));
  }
  const store = createStore(doc());
  for (const text of ITEMS) await runOneStepTask(store, { intent: 'apply_list', selector: { text }, type: 'bullet', level: 0 });
  const ids = ITEMS.map(t => numIdOf(store, t));
  assert.equal(new Set(ids).size, 3, `three separate calls -> three distinct numIds, got ${JSON.stringify(ids)}`);
});

// ---- U5: delete_paragraph { selector: { text } } (no before/after) -----------------------------------

test('U5: delete_paragraph with text but no before/after -- the SAME, already-named refusal (unchanged); the schema itself now documents the requirement', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { text: 'x' } }]));
  assert.equal(r.ok, false);
  assert.match(r.reason, /selector requires before and after/);
  const schema = D.DOCX_STEP_SCHEMAS.delete_paragraph.properties.selector;
  assert.match(schema.description, /before AND after are REQUIRED/);
});

test('U5 NEG. KONTROLL: before/after are genuinely NOT schema `required` (a fingerprint/ordinal selector must still validate without them)', () => {
  const schema = D.DOCX_STEP_SCHEMAS.delete_paragraph.properties.selector;
  assert.ok(!Array.isArray(schema.required) || !schema.required.includes('before'), 'before must stay optional at the schema layer -- a fingerprint selector never carries it');
  assert.ok(!Array.isArray(schema.required) || !schema.required.includes('after'));
});

test('U5 NEG. KONTROLL: delete_paragraph WITH before/after is unaffected (same behaviour as pre-#391)', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { text: 'x', before: 'a', after: 'b' } }]));
  // this reaches the real planner (no document context here, so it fails further downstream) --
  // the point is it is NOT refused at deleteSelectorProblem's before/after check
  assert.doesNotMatch(JSON.stringify(r), /selector requires before and after/);
});
