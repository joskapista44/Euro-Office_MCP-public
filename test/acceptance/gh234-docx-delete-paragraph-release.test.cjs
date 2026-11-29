'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver, htmlOf } = require('../fakes/fake-docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const W = require('../../src/server/write-tools.cjs');
const T = require('../../src/server/tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

/**
 * GH #234 (DOCX P1 WRITE): delete_paragraph served by docx_execute_task (the B commit). Design and the measured reason for every schema
 * decision: docs/GH234-PARAGRAPH-DELETE-PRODUCT-DECISION.md. Offline only: the product handler runs the REAL docx adapter / executor /
 * lifecycle on test/fakes/fake-docx-driver.cjs; the LIVE acceptance is test/live/docx-delete-paragraph-product.live.cjs (not run by the author).
 */

const FILE = '1303626';
const RICH = { bold: true, italic: true, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const PLAIN = { ...RICH, bold: false, italic: false };
const ALPHA = 'GH234 ALPHA';
const BETA = 'GH234 BETA';
const GAMMA = 'GH234 GAMMA';
const DELTA = 'GH234 DELTA';
const TWIN = 'GH234 TWIN';
const doc = () => [
  { text: 'Heading', level: 1, props: PLAIN },
  { text: ALPHA, props: RICH },
  { text: BETA, props: PLAIN },
  { text: GAMMA, props: RICH },
  { text: DELTA, props: PLAIN },
  { text: TWIN, props: PLAIN },
  { text: 'Closing paragraph.', props: PLAIN },
  { text: TWIN, props: PLAIN },
];
const del = (text, before, after, extra = {}) => ({ intent: 'delete_paragraph', selector: { text, before, after }, ...extra });
const BETA_DEL = () => del(BETA, ALPHA, GAMMA);
const req = steps => ({ fileId: FILE, task: { steps } });
const texts = store => store.durable.map(x => x.text);

function product(script = {}, paragraphs = doc()) {
  const store = createStore(paragraphs);
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true, ...script }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  return { store, tool, writes: () => store.saves, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0) };
}
/** GH #320: the REAL, computed fingerprint of a named block (inventory.cjs's own decorate()) --
 * never guessed, the SAME pattern docx-wave1.test.cjs's own direct-family tests already use. */
const fingerprintOf = (paragraphs, text) => normalizeInventory({ html: htmlOf(paragraphs), paragraphs }).blocks.find(b => b.text === text).locator.fingerprint;

// ---- the step schema (pre-dispatch) --------------------------------------------------------------------------------

test('SCHEMA: the exact-text target with BOTH neighbours is accepted, with the optional kind and precondition qualifiers', () => {
  for (const sel of [{ text: BETA, before: ALPHA, after: GAMMA }, { text: BETA, before: ALPHA, after: GAMMA, kind: 'paragraph' },
    { text: BETA, before: ALPHA, after: GAMMA, precondition: { text: BETA } }, { text: BETA, before: 'x'.repeat(80), after: 'y' }]) {
    const v = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: sel, id: 'd1' }]));
    assert.equal(v.ok, true, `${JSON.stringify(sel)} -> ${v.code} ${v.reason}`);
  }
});

test('SCHEMA: every selector key outside {text, before, after, kind, fingerprint, sectionHeading, paragraphOrdinal, precondition} is UNKNOWN_FIELD, 0 dispatch; a delete step has no `text` of its own', () => {
  const extras = { heading: 'Heading', level: 1, headingPath: [{ level: 1, text: 'Heading' }], contains: true,
    ref: 's0', index: 1, position: 1, offset: 1, paragraphIndex: 1, bookmark: 'b', tableCell: { row: 1 } };
  for (const [k, val] of Object.entries(extras)) {
    const v = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { text: BETA, before: ALPHA, after: GAMMA, [k]: val } }]));
    assert.equal(v.code, 'UNKNOWN_FIELD', `${k}: ${v.code}`);
    assert.equal(v.dispatched, false, k);
  }
  for (const [k, val] of Object.entries({ text: 'x', dependsOn: ['s0'], expectedPreservation: { bold: true }, format: { bold: true }, destinationSelector: { text: BETA } })) {
    const v = D.validateDocxWriteRequest(req([{ ...BETA_DEL(), [k]: val }]));
    assert.equal(v.code, 'UNKNOWN_FIELD', `step ${k}: ${v.code}`);
  }
  assert.equal(D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { heading: 'Heading', level: 1 } }])).code, 'UNKNOWN_FIELD');
});

test('SCHEMA: text, before and after are ALL required; over-80 and non-string neighbours are REFUSED_SHAPE (an empty neighbour = the document edge is accepted, GH #321)', () => {
  const bad = [
    { before: ALPHA, after: GAMMA }, { text: BETA, after: GAMMA }, { text: BETA, before: ALPHA }, { text: BETA },
    { text: BETA, before: 'x'.repeat(81), after: GAMMA }, { text: BETA, before: ALPHA, after: 'y'.repeat(81) },
    { text: BETA, before: 5, after: GAMMA }, { text: BETA, before: ALPHA, after: GAMMA, kind: 'table' }, { text: '', before: ALPHA, after: GAMMA },
  ];
  for (const sel of bad) {
    const v = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: sel }]));
    assert.equal(v.code, 'REFUSED_SHAPE', `${JSON.stringify(sel)} -> ${v.code} ${v.reason}`);
    assert.equal(v.dispatched, false);
  }
  assert.equal(D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph' }])).code, 'REFUSED_SHAPE');
});

test('SCHEMA: a delete task is that ONE step -- next to any other step (or a second delete) it is REFUSED_SHAPE', () => {
  const ins = { intent: 'insert_paragraph_after', selector: { text: ALPHA }, text: 'X' };
  for (const steps of [[BETA_DEL(), ins], [ins, BETA_DEL()], [BETA_DEL(), del(DELTA, GAMMA, TWIN)], [BETA_DEL(), { intent: 'rewrite_paragraph', selector: { text: ALPHA }, text: 'y' }]]) {
    const v = D.validateDocxWriteRequest(req(steps));
    assert.equal(v.code, 'REFUSED_SHAPE', JSON.stringify(steps.map(s => s.intent)));
    assert.equal(v.dispatched, false);
  }
  assert.equal(D.validateDocxWriteRequest(req([ins, { ...ins, intent: 'insert_paragraph_before' }])).ok, true, 'the rule is about delete only');
});

test('ALLOWLIST: every OTHER routed docx intent is still REFUSED_NOT_ALLOWLISTED pre-dispatch, even next to a valid delete', () => {
  const others = D.docxRoutedIntents();
  for (const i of W.DOCX_WRITE_ALLOWLIST) others.delete(i);
  assert.deepEqual([...others].sort(), []); // GH #480 U4b kor6 (owner "ami kesz azt zarjuk", the owner): accept_change/reject_change RELEASED -- nothing routed remains outside the allowlist
  for (const intent of others) {
    const v = D.validateDocxWriteRequest(req([BETA_DEL(), { intent }]));
    assert.equal(v.code, 'REFUSED_NOT_ALLOWLISTED', `${intent}: ${v.code}`);
    assert.equal(v.stepIndex, 1);
    assert.equal(v.wholeTask, true);
  }
});

test('SCHEMA: the published inputSchema carries the delete step; text/before/after are required only on the text branch (DOCX_CONSTRAINTS_ALL, tested above), GH #320 fingerprint + sectionHeading/paragraphOrdinal are released selector fields too', () => {
  const items = D.inputSchema().properties.task.properties.steps.items;
  const d = items.oneOf.find(s => s.properties.intent.const === 'delete_paragraph');
  assert.deepEqual(d.required, ['intent', 'selector']);
  assert.equal(d.properties.selector.required, undefined);
  assert.deepEqual(Object.keys(d.properties.selector.properties).sort(), ['after', 'before', 'fingerprint', 'kind', 'paragraphOrdinal', 'precondition', 'sectionHeading', 'text'].sort());
  assert.equal(d.properties.selector.properties.before.maxLength, 80);
  assert.match(D.createDocxWriteTool({}).description, /delete_paragraph/);
});

// ---- GH #320: fingerprint + sectionHeading/paragraphOrdinal selector branches (the SAME two rewrite_paragraph already has) ----

test('SCHEMA: a fingerprint selector alone is accepted; combined with before/after it is REFUSED_SHAPE (field-contract: they would be ignored beside a non-text branch -- the resolver only reads before/after on the text branch)', () => {
  assert.equal(D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { fingerprint: 'abc123' } }])).ok, true);
  const v = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { fingerprint: 'abc123', before: ALPHA, after: GAMMA } }]));
  assert.equal(v.code, 'REFUSED_SHAPE', JSON.stringify(v));
  assert.equal(v.dispatched, false);
});

test('SCHEMA: sectionHeading + paragraphOrdinal alone passes the schema, but is ALWAYS refused one layer further in, named -- a delete changes its section\'s own paragraph count, so an ordinal selector on the deleting step itself is not retry-safe (adapter.cjs ordinalAfterStructuralStep; insert_paragraph_* is the one count-changing intent exempted from this, delete_paragraph deliberately is not)', async () => {
  const v = D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: { sectionHeading: 'Heading', paragraphOrdinal: 1 } }]));
  assert.equal(v.code, 'REFUSED_SHAPE', JSON.stringify(v));
  assert.match(v.reason, /ordinal-selector-on-count-changing-step/);
  assert.equal(v.dispatched, false);
  const p = product();
  const seq = texts(p.store);
  const r = await p.tool.handler(req([{ intent: 'delete_paragraph', selector: { sectionHeading: 'Heading', paragraphOrdinal: 1 } }]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.deepEqual(texts(p.store), seq);
  assert.equal(p.writes(), 0);
  assert.equal(p.opens(), 0, 'refused before any session opens');
});

test('FINGERPRINT TARGET: deletes the paragraph identified by its fingerprint instead of its text; the surviving neighbours close up; an ambiguous fingerprint (two paragraphs it matches) fails closed, 0 writes; a RETRY is refused, not SATISFIED -- a fingerprint-only selector carries no surviving-context proof (documented in paragraph.cjs, same safety posture as the text branch without before/after)', async () => {
  const p = product();
  const betaFp = fingerprintOf(doc(), BETA);
  const r = await p.tool.handler(req([{ intent: 'delete_paragraph', selector: { fingerprint: betaFp } }]));
  assert.equal(r.ok, true, JSON.stringify(r));
  const t = texts(p.store);
  assert.equal(t.includes(BETA), false);
  assert.equal(t.indexOf(GAMMA), t.indexOf(ALPHA) + 1, 'the former neighbours are adjacent');
  const retry = await p.tool.handler(req([{ intent: 'delete_paragraph', selector: { fingerprint: betaFp } }]));
  assert.equal(retry.ok, false, JSON.stringify(retry));
  const q = product();
  const twinFp = fingerprintOf(doc(), TWIN); // TWIN occurs twice, same section, same text -> same fingerprint
  const amb = await q.tool.handler(req([{ intent: 'delete_paragraph', selector: { fingerprint: twinFp } }]));
  assert.equal(amb.ok, false, JSON.stringify(amb));
  assert.equal(q.writes(), 0);
});

// ---- the product handler, end to end on the fake transport ---------------------------------------------------------------

test('SURVIVING ANCHOR: the target is gone and its two neighbours now stand next to each other; the receipt is APPLIED with L1 / whole-task PASS and NOTHING else changed', async () => {
  const p = product();
  const before = p.store.durable.map(x => ({ text: x.text, props: JSON.stringify(x.props) }));
  const r = await p.tool.handler(req([BETA_DEL()]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.tool, 'docx_execute_task');
  assert.deepEqual(r.operations.map(o => [o.status, o.l1]), [['APPLIED', 'PASS']]);
  assert.equal(r.wholeTask, 'PASS');
  assert.equal(r.noOp, false);
  assert.equal(p.writes() >= 1, true);
  const after = p.store.durable.map(x => ({ text: x.text, props: JSON.stringify(x.props) }));
  assert.deepEqual(after, before.filter(x => x.text !== BETA), 'the sequence is the old one minus the target; every other paragraph keeps its text AND run properties');
  const t = texts(p.store);
  assert.equal(t.indexOf(GAMMA), t.indexOf(ALPHA) + 1, 'the former neighbours are adjacent');
});

test('NEIGHBOUR TEXT is a PREFIX of at most 80 characters: a long neighbour works with its first characters, and its full text finds nothing (0 writes)', async () => {
  const LONG = `${'L'.repeat(60)} middle ${'M'.repeat(60)}`;
  const mk = () => [{ text: 'Heading', level: 1, props: PLAIN }, { text: `${LONG} one`, props: PLAIN }, { text: BETA, props: PLAIN }, { text: `${LONG} two`, props: PLAIN }, { text: DELTA, props: PLAIN }];
  const p = product({}, mk());
  const r = await p.tool.handler(req([del(BETA, `${LONG} one`.slice(0, 80), `${LONG} two`.slice(0, 80))]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(texts(p.store).includes(BETA), false);
  const q = product({}, mk());
  const full = await q.tool.handler(req([del(BETA, `${LONG} one`, `${LONG} two`)]));
  assert.equal(full.dispatched, false, 'over 80 characters is refused pre-dispatch');
  assert.equal(q.writes(), 0);
});

test('RETRY: the SAME task again is SATISFIED / noOp with ZERO new writes (the surviving anchor, not the absence alone, is the proof)', async () => {
  const p = product();
  const task = req([BETA_DEL()]);
  assert.equal((await p.tool.handler(task)).ok, true);
  const saves = p.writes(); const seq = texts(p.store);
  const retry = await p.tool.handler(task);
  assert.equal(retry.ok, true, JSON.stringify(retry));
  assert.equal(retry.noOp, true);
  assert.deepEqual(retry.operations.map(o => o.status), ['SATISFIED']);
  assert.equal(p.writes(), saves);
  assert.deepEqual(texts(p.store), seq);
});

test('ABSENCE ALONE IS NOT ENOUGH: a target that is not there, with neighbours that are NOT adjacent, fails closed (the typo case with a wrong pair)', async () => {
  const p = product();
  const seq = texts(p.store);
  const r = await p.tool.handler(req([del('GH234 TYPO', ALPHA, GAMMA)]));   // ALPHA and GAMMA are not adjacent (BETA is between)
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.noOp, false);
  assert.deepEqual(texts(p.store), seq);
  assert.equal(p.writes(), 0);
  const r2 = await p.tool.handler(req([del('GH234 TYPO', 'GH234 NOWHERE', GAMMA)]));
  assert.equal(r2.ok, false);
  assert.equal(p.writes(), 0);
});

test('KNOWN LIMIT (named in the decision doc): a target that was never there, with neighbours that ARE adjacent, reads SATISFIED / noOp / 0 writes -- after a deletion the text itself leaves no evidence, only the adjacency does', async () => {
  const p = product();
  assert.equal((await p.tool.handler(req([BETA_DEL()]))).ok, true);
  const saves = p.writes();
  const r = await p.tool.handler(req([del('GH234 NEVER EXISTED', ALPHA, GAMMA)]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.noOp, true);
  assert.deepEqual(r.operations.map(o => o.status), ['SATISFIED']);
  assert.equal(p.writes(), saves, 'nothing is written -- the claim is only "this pair is adjacent and no such paragraph exists"');
});

test('WRONG CONTEXT never deletes and never reads as done: the target exists but the named neighbours do not match -> ok:false, ZERO writes, the document unchanged', async () => {
  for (const [b, a] of [['GH234 WRONG', GAMMA], [ALPHA, 'GH234 WRONG'], [GAMMA, DELTA]]) {   // the last pair IS adjacent elsewhere: the step may read SATISFIED, the task must still fail
    const p = product();
    const seq = texts(p.store);
    const r = await p.tool.handler(req([del(BETA, b, a)]));
    assert.equal(r.ok, false, `${b} | ${a}: ${JSON.stringify(r)}`);
    assert.equal(r.noOp, false);
    assert.deepEqual(texts(p.store), seq);
    assert.equal(p.writes(), 0);
  }
});

test('AMBIGUOUS TARGET fails closed: two paragraphs with the target text -> ZERO writes, the document unchanged -- the neighbours do NOT disambiguate a duplicate (the editor command finds its target by exact text)', async () => {
  for (const sel of [del(TWIN, DELTA, 'Closing'), del(TWIN, 'Closing', 'GH234')]) {
    const p = product();
    const seq = texts(p.store);
    const r = await p.tool.handler(req([sel]));
    assert.equal(r.ok, false, JSON.stringify(r));
    assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
    assert.deepEqual(texts(p.store), seq);
    assert.equal(p.writes(), 0);
  }
});

test('MISSING TARGET / kind mismatch / PRECONDITION mismatch fail closed: refused, ZERO writes', async () => {
  for (const sel of [{ text: 'GH234 NOT THERE', before: ALPHA, after: GAMMA }, { text: BETA, before: ALPHA, after: GAMMA, kind: 'heading' }, { text: BETA, before: ALPHA, after: GAMMA, precondition: { text: 'something else' } }]) {
    const p = product();
    const seq = texts(p.store);
    const r = await p.tool.handler(req([{ intent: 'delete_paragraph', selector: sel }]));
    assert.equal(r.ok, false, JSON.stringify(sel) + JSON.stringify(r));
    assert.deepEqual(texts(p.store), seq);
    assert.equal(p.writes(), 0);
  }
});

test('EDITOR FAULT never reads as APPLIED: the command silently does nothing -> not ok, no APPLIED step, nothing saved', async () => {
  const p = product({ fault: 'ignore' });
  const seq = texts(p.store);
  const r = await p.tool.handler(req([BETA_DEL()]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
  assert.deepEqual(texts(p.store), seq);
  assert.equal(p.writes(), 0);
});

test('PRE-DISPATCH refusals never open a session: a refused delete task opens zero drivers', async () => {
  const p = product();
  for (const steps of [[{ intent: 'delete_paragraph', selector: { text: BETA } }], [BETA_DEL(), BETA_DEL()], [{ intent: 'delete_paragraph', selector: { heading: 'Heading', level: 1 } }]]) {
    const r = await p.tool.handler(req(steps));
    assert.equal(r.dispatched, false);
  }
  assert.equal(p.opens(), 0);
});

// ---- GH #321: the document edge ('' = no neighbour on that side) ---------------------------------------------------------------
const EDGE_DOC = () => [{ text: ALPHA, props: RICH }, { text: BETA, props: PLAIN }, { text: GAMMA, props: RICH }];

test('GH #321 SCHEMA: an empty before / after (the document edge) passes the schema, both empty too (the adapter decides)', () => {
  for (const sel of [{ text: GAMMA, before: BETA, after: '' }, { text: ALPHA, before: '', after: BETA }, { text: ALPHA, before: '', after: '' }]) {
    assert.equal(D.validateDocxWriteRequest(req([{ intent: 'delete_paragraph', selector: sel }])).ok, true, JSON.stringify(sel));
  }
});

test('GH #321: the LAST paragraph (after: \'\') and the FIRST (before: \'\') are deleted -- APPLIED, L1 / whole-task PASS, nothing else changed', async () => {
  for (const [sel, gone] of [[del(GAMMA, BETA, ''), GAMMA], [del(ALPHA, '', BETA), ALPHA]]) {
    const p = product({}, EDGE_DOC());
    const r = await p.tool.handler(req([sel]));
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.operations.map(o => [o.status, o.l1]), [['APPLIED', 'PASS']]);
    assert.equal(r.wholeTask, 'PASS');
    assert.deepEqual(texts(p.store), [ALPHA, BETA, GAMMA].filter(t => t !== gone));
    const retry = await p.tool.handler(req([sel]));
    assert.equal(retry.noOp, true, 'the retry is SATISFIED with zero new writes');
  }
});

test('GH #321: a WRONG edge is refused BEFORE any write (it used to apply and save, then report ok:false)', async () => {
  for (const sel of [del(BETA, ALPHA, ''), del(BETA, '', GAMMA)]) {   // BETA is in the middle: neither edge is true
    const p = product({}, EDGE_DOC());
    const r = await p.tool.handler(req([sel]));
    assert.equal(r.ok, false, JSON.stringify(r));
    assert.equal(p.writes(), 0, `${JSON.stringify(sel.selector)}: zero writes`);
    assert.deepEqual(texts(p.store), [ALPHA, BETA, GAMMA]);
  }
});

test('GH #321: both sides empty (the document\'s only paragraph) stays refused, zero writes', async () => {
  const p = product({}, [{ text: ALPHA, props: RICH }]);
  const r = await p.tool.handler(req([del(ALPHA, '', '')]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(p.writes(), 0);
  assert.deepEqual(texts(p.store), [ALPHA]);
});

// ---- the release gate ------------------------------------------------------------------------------------------------------

test('GATE: the DOCX allowlist is exactly the accepted set (both halves agree); a one-sided change withholds only docx_execute_task', () => {
  assert.deepEqual([...W.DOCX_WRITE_ALLOWLIST], ['rewrite_paragraph', 'insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph', 'move_paragraph_before', 'move_paragraph_after', 'apply_list', 'set_list_level', 'indent_list_item', 'outdent_list_item', 'remove_list', 'replace_table_cell', 'format_text', 'insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell', 'format_table', 'format_table_cell', 'set_table_dimensions', 'set_page_setup', 'edit_header', 'edit_footer', 'define_style', 'modify_style', 'set_numbering', 'set_list_type', 'add_footnote', 'add_endnote', 'add_link', 'add_bookmark', 'resolve_comment', 'reply_comment', 'add_comment_on_match', 'set_image_size', 'set_image_wrap', 'set_image_position', 'insert_table', 'insert_section_break', 'insert_image', 'insert_paragraphs', 'insert_shape', 'insert_chart', 'delete_image', 'replace_image', 'edit_comment', 'delete_comment', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote', 'remove_bookmark', 'resize_shape', 'set_shape_fill', 'set_shape_corner_radius', 'set_shape_line', 'set_shape_position', 'set_chart_position', 'set_group_position', 'set_textbox_layout', 'set_textbox_text', 'delete_shape', 'resize_chart', 'delete_chart', 'remove_link', 'remove_section_break', 'update_table_of_contents', 'accept_all_changes', 'reject_all_changes', 'insert_text_tracked', 'delete_text_tracked', 'replace_text_tracked', 'accept_change', 'reject_change', 'set_core_properties', 'set_content_control_value', 'set_note_numbering', 'replace_text', 'insert_cross_reference', 'set_z_order', 'format_table_cell_text', 'format_chart', 'set_chart_data', 'group_drawings', 'ungroup_drawing', 'insert_page_break', 'set_image_alt_text', 'set_image_wrap_distances', 'set_shape_wrap_distances']);
  assert.deepEqual([...W.DOCX_WRITE_ALLOWLIST], [...T.ACCEPTED_DOCX_WRITE_ALLOWLIST]);
  assert.deepEqual(T.writeReleaseGate(), { ok: true, violations: [] });  const xlsx = [...T.ACCEPTED_XLSX_WRITE_ALLOWLIST];
  const pre = ['rewrite_paragraph', 'insert_paragraph_before', 'insert_paragraph_after', 'define_style'];
  assert.equal(T.writeReleaseGate({ xlsxAllowlist: xlsx, docxAllowlist: pre, format: 'docx' }).ok, false, 'the pre-#234 list no longer matches');
  assert.equal(T.writeReleaseGate({ xlsxAllowlist: xlsx, docxAllowlist: pre, format: 'xlsx' }).ok, true);
  assert.ok(T.capabilityInventory().some(r => r.TOOL === 'docx:delete_paragraph' && r.EXPOSE_IN_PRODUCT_MCP === 'YES'));
});

// ---- GH #390 (follows #388): a LIST ITEM is now a released delete_paragraph target --------------

const NUM = { type: 'numbered', level: 0, numId: 'n1' };
const listDoc = () => [
  { text: 'GH390 intro', props: PLAIN },
  { text: 'T6 item one', props: PLAIN, list: NUM },
  { text: 'T6 item two', props: PLAIN, list: NUM },
  { text: 'T6 item three', props: PLAIN, list: NUM },
  { text: 'GH390 closing', props: PLAIN },
];

test('GH #390: a MIDDLE list item deletes with its neighbour list items as before/after -- the other two items and the surrounding paragraphs are byte-identical, same numId; a retry is a 0-write SATISFIED', async () => {
  const p = product({}, listDoc());
  const before = p.store.durable.map(x => ({ ...x }));
  const r = await p.tool.handler(req([del('T6 item two', 'T6 item one', 'T6 item three')]));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 400));
  assert.equal(r.operations[0].status, 'APPLIED');
  assert.deepEqual(texts(p.store), ['GH390 intro', 'T6 item one', 'T6 item three', 'GH390 closing']);
  assert.equal(p.writes(), 1);
  // every surviving paragraph (both remaining list items AND the plain ones) is UNTOUCHED: same
  // props, same list metadata (numId/type/level) -- deleting one item never renumbers the others'
  // stored identity, only the editor's own DISPLAYED numbering (not something we write).
  for (const b of before) {
    if (b.text === 'T6 item two') continue;
    const a = p.store.durable.find(x => x.text === b.text);
    assert.deepEqual(a, b, `untouched: ${b.text}`);
  }
  // retry: the item is gone, and its named context (one -> three) is now adjacent -- idempotent, 0 writes
  const retry = await p.tool.handler(req([del('T6 item two', 'T6 item one', 'T6 item three')]));
  assert.equal(retry.ok, true, JSON.stringify(retry).slice(0, 400));
  assert.equal(retry.operations[0].status, 'SATISFIED');
  assert.equal(p.writes(), 1, 'the retry writes nothing more');
});

test('GH #390: an EDGE item (first/last of the list) deletes with a boundary PARAGRAPH (not a list item) as the other side', async () => {
  for (const [text, before_, after_] of [['T6 item one', 'GH390 intro', 'T6 item two'], ['T6 item three', 'T6 item two', 'GH390 closing']]) {
    const p = product({}, listDoc());
    const r = await p.tool.handler(req([del(text, before_, after_)]));
    assert.equal(r.operations[0].status, 'APPLIED', JSON.stringify([text, r]).slice(0, 300));
    assert.ok(!texts(p.store).includes(text));
    assert.equal(p.writes(), 1);
  }
});

test('GH #390: WRONG before/after on a PRESENT list item is refused, named, 0 writes -- a real context mismatch, not "unsupported"', async () => {
  const p = product({}, listDoc());
  const before = JSON.stringify(texts(p.store));
  const r = await p.tool.handler(req([del('T6 item two', 'T6 item three', 'T6 item one')])); // swapped
  assert.notEqual(r.ok, true, JSON.stringify(r).slice(0, 300));
  assert.match(JSON.stringify(r), /delete-target-list-item-context-mismatch/);
  assert.equal(JSON.stringify(texts(p.store)), before, 'nothing deleted');
  assert.equal(p.writes(), 0);
});

test('GH #489 U2c (LIVE-measured, U1): deleting the LAST remaining item of a list is now released -- APPLIED, the item is gone, no empty paragraph left behind, the surrounding context closes up', async () => {
  const paragraphs = [{ text: 'GH390 solo intro', props: PLAIN }, { text: 'T6 solo item', props: PLAIN, list: NUM }, { text: 'GH390 solo closing', props: PLAIN }];
  const p = product({}, paragraphs);
  const r = await p.tool.handler(req([del('T6 solo item', 'GH390 solo intro', 'GH390 solo closing')]));
  assert.equal(r.operations[0].status, 'APPLIED', JSON.stringify(r).slice(0, 300));
  assert.ok(!texts(p.store).includes('T6 solo item'));
  assert.deepEqual(texts(p.store), ['GH390 solo intro', 'GH390 solo closing'], 'no empty paragraph left where the solo item was');
  assert.equal(p.writes(), 1);
});

test('GH #390 NEG. KONTROLL: a plain-paragraph delete is unaffected (same behaviour as before this card, including the GH #321 edge sentinels)', async () => {
  const p = product({}, doc());
  const r = await p.tool.handler(req([BETA_DEL()]));
  assert.equal(r.operations[0].status, 'APPLIED');
  assert.ok(!texts(p.store).includes(BETA));
  const retry = await p.tool.handler(req([BETA_DEL()]));
  assert.equal(retry.operations[0].status, 'SATISFIED');
});

test('GH #293 N5 finding (narrowed by GH #390): an AMBIGUOUS list item (same text, two different items) is still refused, named, 0 writes -- no disambiguation among same-text list items is released', async () => {
  const L2 = { type: 'numbered', level: 0, numId: 'n2' };
  const paragraphs = [{ text: 'GH293 intro', props: PLAIN }, { text: 'GH293 DUP', props: PLAIN, list: L2 }, { text: 'GH293 between', props: PLAIN }, { text: 'GH293 DUP', props: PLAIN, list: L2 }, { text: 'GH293 closing', props: PLAIN }];
  const p = product({}, paragraphs);
  const before = JSON.stringify(texts(p.store));
  // the schema requires before/after whenever text is given (the surviving-context proof) -- and
  // since each DUP sits in its OWN single-item list, the NAMED before/after here (GH293
  // intro/between) happens to disambiguate the BLOCK-level resolver down to the first one alone
  // (its own locator context matches, the second DUP's does not) -- so resolveKind reports that
  // ONE block as UNSUPPORTED_TARGET_KIND:list, and resolveDeleteSubject's own list-item lookup
  // then finds the text genuinely ambiguous among list ITEMS (both DUPs, text-only, no before/after
  // applied at that layer) and refuses rather than guessing which one. Either way: refused, 0 writes.
  const r = await p.tool.handler(req([del('GH293 DUP', 'GH293 intro', 'GH293 between')]));
  assert.notEqual(r.ok, true, JSON.stringify(r).slice(0, 400));
  assert.match(JSON.stringify(r), /delete-target-unsupported_target_kind/);
  assert.equal(JSON.stringify(texts(p.store)), before, 'nothing deleted');
  assert.equal(p.writes(), 0);
});
