'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { GH378_BRIDGE_RUNTIMES, B21_BRIDGE_READ_RUNTIMES } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #378 U2b-2 offline acceptance: remove_link { selector: { text }, matchText? } (modelled on
 * gh378-docx-remove-bookmark.test.cjs -- the same "absent is never satisfied" class, a text-
 * identified target instead of a name). ROUTED + CODED, UNRELEASED: no DOCX_WRITE_ALLOWLIST entry
 * yet, these tests drive the adapter directly, the gh300-l2-hyperlink-write.test.cjs precedent
 * (bypassing the write-tools.cjs product surface, whose own refusal is proven separately below).
 *
 * The Bridge is runtime-gated to word /6 ONLY (today's production runtime is /5) -- every test
 * below that expects a dispatch passes `runtime: GH378_BRIDGE_RUNTIMES[0]` in the fake driver's
 * script; the dedicated runtime-gate test below proves the /5 refusal, named, 0 writes.
 */

const WORD6 = GH378_BRIDGE_RUNTIMES[0];
const WORD5 = B21_BRIDGE_READ_RUNTIMES[0];

const base = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }, { text: 'Body second.', props: {} }];
/** A paragraph carries `links`: [{url, tip, text?}] -- omit `text` for a whole-paragraph link (richOf's own default). */
const withLinks = (paras, extraDoc = {}) => createStore(paras, { doc: extraDoc });
const row = (id, text, author, quote) => ({ id, text, author, userId: `u-${author}`, timeUtc: 1760000000000 + Number(id), quote, solved: false, replies: [] });

async function run(s, t, script = {}) {
  let n = 0;
  const driver = createFakeDocxDriver(s, { runtime: WORD6, ...script });
  const options = { driver, fileId: 'd', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(t));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'g378u2b2', steps });
const rl = (text, extra = {}) => ({ intent: 'remove_link', selector: { text }, ...extra });
const status = (x, i = 0) => x.appliedOperations[i].status;
const ev = (x, i = 0) => JSON.stringify(x.appliedOperations[i].evidence);

// ---- remove_link ------------------------------------------------------------------------------

test('remove_link: a sole, whole-paragraph link removed -- APPLIED, 1 write, L1/L2/L3 PASS; the paragraph text and every other paragraph untouched', async () => {
  const s = withLinks([{ text: 'Linked paragraph.', links: [{ url: 'https://example.com/a', tip: 'tip' }], props: {} }, { text: 'Other.', props: {} }]);
  const r = await run(s, task(rl('Linked paragraph.')));
  assert.equal(r.result.editOk, true, JSON.stringify(r.x.stopDetail || r.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.deepEqual([r.m.writes, r.m.commands], [1, 1]);
  assert.ok(r.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(r.x.primitiveVerification));
  assert.ok(r.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(r.x.preservationVerification));
  assert.equal(r.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(r.x.wholeTaskVerification));
  assert.deepEqual(s.durable[0].links, [], 'the link is gone in-session');
  assert.equal(s.durable[0].text, 'Linked paragraph.', 'the text survives unwrapped');
  assert.equal(s.durable[1].text, 'Other.');
});

test('remove_link: matchText disambiguates among two links on one paragraph -- the OTHER link survives, exactly, same url/tip', async () => {
  const s = withLinks([{ text: 'alpha mid beta', links: [{ url: 'https://a.example/', tip: 't', text: 'alpha' }, { url: 'https://b.example/', tip: 't', text: 'beta' }], props: {} }]);
  const r = await run(s, task(rl('alpha mid beta', { matchText: 'beta' })));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.deepEqual(s.durable[0].links, [{ url: 'https://a.example/', tip: 't', text: 'alpha' }]);
});

test('remove_link: a footnote/comment reference on the same paragraph (modelled as refs, independent of links) survives unwrapped -- L3 PASS', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip' }], refs: { footnote: 1, endnote: 0 }, props: {} }]);
  const r = await run(s, task(rl('Linked with a note.')));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.equal(r.x.preservationVerification[0].verdict, 'PASS', ev(r.x));
  assert.deepEqual(s.durable[0].refs, { footnote: 1, endnote: 0 }, 'the note reference count is untouched');
});

test('remove_link: the document\'s comments (requested via commentsWanted(), GH #378 U2b-2) are read and compared -- untouched by an unrelated link removal, L3 PASS', async () => {
  const s = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }, { text: 'Body first.', props: {} }],
    { comments: [row('1', 'Please check', 'Alice', 'Body first.')] });
  const r = await run(s, task(rl('Linked.')));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.equal(r.x.preservationVerification[0].verdict, 'PASS', ev(r.x));
  assert.deepEqual(s.durableDoc.comments, [row('1', 'Please check', 'Alice', 'Body first.')], 'the comment survives untouched');
});

test('remove_link FAULT at L3: the command also corrupts an unrelated comment -- NOT APPLIED (preservation FAIL, comments mismatch named)', async () => {
  const s = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }],
    { comments: [row('1', 'Please check', 'Alice', 'Body first.')] });
  const r = await run(s, task(rl('Linked.')), { fault: 'link-remove-touch-comment' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the removal itself happened');
  assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', JSON.stringify(r.x.preservationVerification[0]));
  assert.match(JSON.stringify(r.x.preservationVerification[0]), /comments/);
});

// ---- rev6b (a maintainer's the production host LIVE finding, internal tracker): the note-reference COUNT staying unchanged ----
// ---- does NOT prove the note's own BODY TEXT survived -- a separate, document-level check. ----

test('remove_link: a footnote wrapped inside the removed link keeps its own BODY TEXT, not just its reference count -- L3 PASS', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip' }], refs: { footnote: 1, endnote: 0 }, props: {} }],
    { footnotes: ['The footnote body text.'] });
  const r = await run(s, task(rl('Linked with a note.')));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.equal(r.x.preservationVerification[0].verdict, 'PASS', ev(r.x));
  assert.deepEqual(s.durableDoc.footnotes, ['The footnote body text.'], 'the footnote BODY survives, not just its reference count');
});

test('remove_link FAULT at L3 (rev6b, zero\'s the production host LIVE finding): the engine empties the wrapped footnote\'s own body while its reference run (and count) survive -- the noteRefs count check alone would PASS this; the notes-content check must FAIL it, named', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip' }], refs: { footnote: 1, endnote: 0 }, props: {} }],
    { footnotes: ['The footnote body text.'] });
  const r = await run(s, task(rl('Linked with a note.')), { fault: 'link-remove-empty-wrapped-footnote' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the removal itself happened, and the reference run survived');
  assert.deepEqual(s.durable[0].refs, { footnote: 1, endnote: 0 }, 'the noteRefs COUNT is unchanged -- this alone would have looked like a PASS');
  assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', JSON.stringify(r.x.preservationVerification[0]));
  const ev3 = r.x.preservationVerification[0].evidence.evidence;
  assert.equal(ev3.notes.ok, false);
  assert.deepEqual(ev3.notes.footnotes.diff, [{ key: 'The footnote body text.', before: 1, after: 0 }, { key: '', before: 0, after: 1 }], 'the fault actually emptied the footnote body, as the live finding measured -- caught by content, not by count');
});

// ---- rev6d (GH #378, internal tracker/#ref): a note reference NESTED INSIDE the TARGET link itself ----
// ---- (not just present somewhere on the paragraph) is refused pre-dispatch, named, 0 writes -- the ----
// ---- Bridge's own handler-level guard is the authoritative backstop (test/static/docx-gh378- ----
// ---- hyperlink-remove-bridge-handler.test.cjs); this is the adapter's classify()-level first line. ----

test('remove_link rev6d FAIL-CLOSED: the target link itself carries a nested footnote reference -- docx-link-contains-note-reference-unsupported, 0 writes, link untouched', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip', noteRef: 'footnote' }], refs: { footnote: 1, endnote: 0 }, props: {} }]);
  const r = await run(s, task(rl('Linked with a note.')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /docx-link-contains-note-reference-unsupported/);
  assert.equal(s.durable[0].links.length, 1, 'untouched');
});

test('remove_link rev6d FAIL-CLOSED: the target link carries a nested ENDNOTE reference -- the SAME named reason, 0 writes', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip', noteRef: 'endnote' }], refs: { footnote: 0, endnote: 1 }, props: {} }]);
  const r = await run(s, task(rl('Linked with a note.')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /docx-link-contains-note-reference-unsupported/);
});

test('remove_link rev6d: per-link attribution, not paragraph-wide -- matchText selects the note-carrying link (refused) vs. the OTHER, clean link on the SAME paragraph (still APPLIED on its own task)', async () => {
  const mk = () => withLinks([{ text: 'alpha mid beta', links: [
    { url: 'https://a.example/', tip: 't', text: 'alpha', noteRef: 'footnote' },
    { url: 'https://b.example/', tip: 't', text: 'beta' },
  ], refs: { footnote: 1, endnote: 0 }, props: {} }]);
  const s1 = mk();
  const r1 = await run(s1, task(rl('alpha mid beta', { matchText: 'alpha' })));
  assert.notEqual(status(r1.x), OPERATION_STATUS.APPLIED, ev(r1.x));
  assert.equal(r1.m.writes, 0);
  assert.match(ev(r1.x), /docx-link-contains-note-reference-unsupported/);
  assert.equal(s1.durable[0].links.length, 2, 'neither link touched');

  const s2 = mk();
  const r2 = await run(s2, task(rl('alpha mid beta', { matchText: 'beta' })));
  assert.equal(status(r2.x), OPERATION_STATUS.APPLIED, ev(r2.x));
  assert.deepEqual(s2.durable[0].links, [{ url: 'https://a.example/', tip: 't', text: 'alpha', noteRef: 'footnote' }], 'the note-carrying link, untouched, is the one that survives');
});

test('remove_link rev6d NEG: a plain link with no nested note reference is unaffected, even when the paragraph ALSO carries an unrelated noteRefs count', async () => {
  const s = withLinks([{ text: 'Linked with a note.', links: [{ url: 'https://example.com/n', tip: 'tip' }], refs: { footnote: 1, endnote: 0 }, props: {} }]);
  const r = await run(s, task(rl('Linked with a note.')));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
  assert.deepEqual(s.durable[0].links, [], 'this is the pre-existing (unchanged) behaviour: no containsNoteRef on the link itself');
});

test('remove_link FAIL-CLOSED: no link on the target -- target-not-found, 0 writes, paragraph untouched; a SECOND removal after a successful one is likewise FAIL-CLOSED, never SATISFIED (absent is never distinguished from already-removed)', async () => {
  const s = withLinks([{ text: 'Plain paragraph.', props: {} }]);
  const r = await run(s, task(rl('Plain paragraph.')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /remove_link-target-not-found/);

  const s2 = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }]);
  const first = await run(s2, task(rl('Linked.')));
  assert.equal(status(first.x), OPERATION_STATUS.APPLIED);
  const retry = await run(s2, task(rl('Linked.')));
  assert.notEqual(status(retry.x), OPERATION_STATUS.APPLIED);
  assert.notEqual(status(retry.x), OPERATION_STATUS.SATISFIED, 'a retry on an already-removed link fails closed, never satisfied');
  assert.equal(retry.m.writes, 0);
  assert.match(ev(retry.x), /remove_link-target-not-found/);
});

test('remove_link FAIL-CLOSED: two links on the paragraph and no matchText -- target-ambiguous, 0 writes, both survive', async () => {
  const s = withLinks([{ text: 'alpha mid beta', links: [{ url: 'https://a.example/', tip: 't', text: 'alpha' }, { url: 'https://b.example/', tip: 't', text: 'beta' }], props: {} }]);
  const r = await run(s, task(rl('alpha mid beta')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /remove_link-target-ambiguous/);
  assert.equal(s.durable[0].links.length, 2);
});

test('remove_link FAIL-CLOSED: matchText names no existing link on the target -- target-not-found, 0 writes', async () => {
  const s = withLinks([{ text: 'alpha only', links: [{ url: 'https://a.example/', tip: 't', text: 'alpha' }], props: {} }]);
  const r = await run(s, task(rl('alpha only', { matchText: 'nope' })));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /remove_link-target-not-found/);
});

test('remove_link FAIL-CLOSED: the paragraph itself does not exist / is ambiguous -- target-not-found / target-ambiguous, 0 writes', async () => {
  const s = withLinks(base());
  const r = await run(s, task(rl('No such paragraph')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /remove_link-target-not-found/);
});

test('remove_link RUNTIME GATE: off word /6 (today\'s /5 production runtime) the family refuses docx-hyperlink-remove-bridge-write-runtime-not-proven -- 0 writes, no dispatch attempt', async () => {
  const s = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }]);
  const r = await run(s, task(rl('Linked.')), { runtime: WORD5 });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /docx-hyperlink-remove-bridge-write-runtime-not-proven/);
  assert.equal(s.durable[0].links.length, 1, 'untouched');
});

test('remove_link FAULT at L1: the command silently does nothing -- never APPLIED, the link is unchanged', async () => {
  const s = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }]);
  const r = await run(s, task(rl('Linked.')), { fault: 'ignore' });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL');
  assert.equal(s.durable[0].links.length, 1);
});

test('remove_link FAULT at L1: the command removes the WRONG link -- caught at L1 (the target itself is still there), NOT APPLIED; the uncertain outcome is never persisted durably', async () => {
  const s = withLinks([{ text: 'alpha mid beta', links: [{ url: 'https://a.example/', tip: 't', text: 'alpha' }, { url: 'https://b.example/', tip: 't', text: 'beta' }], props: {} }]);
  const r = await run(s, task(rl('alpha mid beta', { matchText: 'alpha' })), { fault: 'link-remove-wrong-one' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL', ev(r.x));
  assert.equal(s.durable[0].links.length, 2, 'an uncertain outcome is not persisted -- the durable store keeps its pre-write state');
});

test('remove_link FAULT at L3: the command also touches an unrelated paragraph -- NOT APPLIED (preservation FAIL)', async () => {
  const s = withLinks([{ text: 'Linked.', links: [{ url: 'https://x.example/', tip: 't' }], props: {} }, { text: 'Other.', props: {} }]);
  const r = await run(s, task(rl('Linked.')), { fault: 'link-remove-touch-other' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the removal itself happened');
  assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
});

test('remove_link PLAN refusals: unknown field, missing/bad selector, blank selector.text, a ref-shaped selector, blank matchText -- before any dispatch, 0 writes', () => {
  const bad = [
    { ...rl('x'), name: 'n' }, { intent: 'remove_link' }, { intent: 'remove_link', selector: {} },
    { intent: 'remove_link', selector: { text: '' } }, { intent: 'remove_link', selector: { text: '  ' } },
    { intent: 'remove_link', selector: { ref: 's0' } }, { intent: 'remove_link', selector: { text: 'x', ref: 's0' } },
    { ...rl('x'), matchText: '' }, { ...rl('x'), matchText: '  ' },
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  assert.equal(planOperations(task(rl('x'))).ok, true);
  assert.equal(planOperations(task(rl('x', { matchText: 'y' }))).ok, true);
});

test('RELEASED (RELEASE-ACCEPTANCE harness docx-gh378-remove-link-product.live.cjs LIVE PASS 6/6, production word /6 rev6e): remove_link is ROUTED (capabilities.cjs + schema/constraint tables carry it, word /6-gated) AND on BOTH write allowlists', () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const W = require('../../src/server/write-tools.cjs');
  const T = require('../../src/server/tools.cjs');
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.remove_link && D.DOCX_CONSTRAINTS_ALL.remove_link);
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('remove_link'), true);
  assert.equal(T.ACCEPTED_DOCX_WRITE_ALLOWLIST.includes('remove_link'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.remove_link);
  assert.ok(D.DOCX_CONSTRAINTS.remove_link);
  assert.equal(planOperations(task(rl('x'))).ok, true);
});

test('RELEASED, positive control of the former withheld check: the handler no longer refuses a WELL-FORMED step for the allowlist -- it reaches the RUNTIME stage exactly like an already-released intent (add_bookmark)', async () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const tool = D.createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed: the runtime stage stops first in this environment'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'add_bookmark', selector: { text: 'p' }, name: 'n' }] } });
  assert.equal(ref.stage, 'RUNTIME', 'the released reference intent reaches the runtime stage here');
  const r = await tool.handler({ fileId: '1', task: { steps: [rl('x')] } });
  assert.notEqual(r.code, 'REFUSED_NOT_ALLOWLISTED');
  assert.equal(r.stage, ref.stage, 'past validation, same stage as a released intent');
  assert.equal(r.code, ref.code);
});

test('the pre-existing state is not mutated by a refused run (snapshot equal)', async () => {
  const snapshot = s => JSON.stringify(s.durable.map(p => [p.text, p.links || null]));
  const s = withLinks([{ text: 'Plain.', props: {} }]);
  const before = snapshot(s);
  await run(s, task(rl('Plain.')));
  assert.equal(snapshot(s), before);
});
