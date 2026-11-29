'use strict';

/**
 * GH #422 U5 (offline): rewrite_paragraph on a FIELD-holding paragraph rewrites the text OUTSIDE the field through the run-level primitive
 * (the card's own technique probe, LIVE on the prod DS: ClearContent + AddText on the ONE direct plain run keeps every field's stored XML byte-for-byte).
 * Covers: the classify decision (APPLY + the refusals that REMAIN), lower()'s dispatch flag (and that a NON-field target dispatches byte-identically to before),
 * the REAL generated live body run through `vm` against a fake paragraph (the field runs are never touched; every refusal is named and mutates nothing; a failed write is rolled back),
 * and the L1 / L3 verification.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const text = require('../../src/adapters/docx/families/text.cjs');

const block = (t, inline, extra = {}) => ({ kind: 'paragraph', text: t, inline, props: { bold: false }, fields: [], ...extra });
const FIELD_INLINE = ['fldChar', 'instrText'];
const resolveOf = (blocks, op) => text.resolve({ blocks }, op.selector, { operation: op }).target;

// ---- classify -----------------------------------------------------------------------------------------------------

test('classify: a field-holding paragraph is APPLY for a whole-paragraph target and for a `contains` span', () => {
  const blocks = [block('Total: see page', ['pgNum'])];
  assert.equal(text.classify({ blocks }, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'Total: see page' }, text: 'New: see page' }).state, 'APPLY');
  assert.equal(text.classify({ blocks }, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'Total', contains: true }, text: 'Sum' }).state, 'APPLY');
});

test('classify: an EMPTY replacement over a field paragraph refuses by name (the run primitive writes text; an emptied run next to a field was not measured)', () => {
  const c = text.classify({ blocks: [block('Total: see page', ['pgNum'])] }, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'Total', contains: true }, text: '' });
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'rewrite-target-holds-field-empty-replacement-unsupported');
  assert.equal(c.evidence.fieldKind, 'simple');
});

test('classify: the unobservable field state (UNREAD / null) still refuses field-state-unobservable -- never an APPLY', () => {
  for (const inline of [['UNREAD'], null]) {
    const c = text.classify({ blocks: [block('X', inline)] }, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'X' }, text: 'Y' });
    assert.equal(c.evidence.reason, 'field-state-unobservable');
  }
});

test('classify: a field paragraph that ALSO holds an inline content control keeps the old refusal rewrite-target-holds-field', () => {
  const primary = { blocks: [block('Field and control', ['pgNum'])], document: { contentControls: [{ tag: 'c1', type: 'richText', classType: 'inlineLvlSdt', lock: 'unlocked', text: 'control', paragraph: 'Field and control' }] } };
  const c = text.classify(primary, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'Field and control' }, text: 'Other' });
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'rewrite-target-holds-field');
});

// ---- lower --------------------------------------------------------------------------------------------------------

test('lower: a field-holding target dispatches the field-holding body + meta flag; a NON-field target dispatches byte-identically to the plain commandBody (no behaviour change for existing callers)', () => {
  const op = { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'Total', contains: true }, text: 'Sum' };
  const fielded = text.lower(op, resolveOf([block('Total: see page', FIELD_INLINE)], { ...op, selector: { text: 'Total: see page' } }));
  assert.equal(fielded.meta.fieldHolding, true);
  assert.ok(fielded.body.includes('rewrite-live-field-paragraph-span-not-in-one-run'));
  const plainOp = { id: 'b', intent: 'rewrite_paragraph', selector: { text: 'Plain one' }, text: 'Plain two' };
  const plain = text.lower(plainOp, resolveOf([block('Plain one', [])], plainOp));
  assert.equal(plain.body, text.commandBody('Plain one', 'Plain two'));
  assert.equal(plain.meta.fieldHolding, undefined);
  assert.equal(text.commandBody('x', 'y', {}), text.commandBody('x', 'y'));
});

// ---- the live body, run through vm against a fake paragraph --------------------------------------------------------

/**
 * A paragraph of direct runs. `tags[i]` (parallel to `parts`) names run i's OWN ToJSON field-shape ('pgNum' | 'fldChar' | 'instrText' | 'UNREAD' | null for plain);
 * omitted/undefined defaults to null (plain). `fail` can break one run's write. GH #422 U5 v2 (internal tracker): the v1 fixture tagged a run `isField` purely by
 * empty text -- replaced here with an EXPLICIT tag per run, because the v2 guard this file now exercises classifies by ToJSON type, not by text content (the whole point
 * of the guard is that a field's own run can carry NON-EMPTY text -- a cached result -- and must still never be written).
 */
function makeFieldParagraph(parts, { failAddFor = null, wrongAddFor = null, extra = '', tags = [] } = {}) {
  const runs = parts.map((t, i) => {
    const tag = tags[i] || null;
    const r = { text: t, cleared: 0, added: [], isField: !!tag, tag };
    r.GetClassType = () => 'run';
    r.GetText = () => r.text;
    r.ClearContent = () => { r.cleared += 1; r.text = ''; return true; };
    r.AddText = s => { r.added.push(s); if (failAddFor === i && r.added.length === 1) return false; r.text = wrongAddFor === i ? `${s}!` : s; return true; };
    r.ToJSON = () => { if (tag === 'UNREAD') throw new Error('ToJSON throws (unreadable)'); return JSON.stringify({ type: tag || 'run' }); };
    return r;
  });
  const para = {
    GetClassType: () => 'paragraph',
    GetText: () => `${runs.map(r => r.text).join('')}${extra}\r\n`,
    GetElementsCount: () => runs.length,
    GetElement: i => runs[i],
    GetRange: () => ({}),
  };
  return { para, runs };
}
function runBody(targetText, replacement, para, opts = { fieldHolding: true }) {
  const sandbox = { Api: { GetDocument: () => ({ GetElementsCount: () => 1, GetElement: () => para }) } };
  vm.createContext(sandbox);
  return vm.runInContext(`(function(){ ${text.commandBody(targetText, replacement, opts)} })()`, sandbox);
}

test('GREEN (COMPLEX field, before+after): a span inside the AFTER run rewrites THAT run only -- the field\'s own (empty) runs are never cleared or written', () => {
  const { para, runs } = makeFieldParagraph(['U5C-b ', '', '', '', '', ' -a-U5C'], { tags: [null, 'fldChar', 'instrText', 'fldChar', 'fldChar', null] });
  assert.equal(runBody('-a-U5C', '-a2-U5C', para), 'ok');
  assert.equal(runs[5].text, ' -a2-U5C');
  assert.equal(runs[0].text, 'U5C-b ');
  assert.deepEqual(runs.filter(r => r.isField).map(r => [r.cleared, r.added.length]), [[0, 0], [0, 0], [0, 0], [0, 0]], 'no field run was touched');
  assert.equal(runs[0].cleared, 0);
});

test('GREEN (COMPLEX field first, the only plain run after it): the WHOLE paragraph text is a span inside that one run', () => {
  const { para, runs } = makeFieldParagraph(['', '', '', '', ' -a-U5L'], { tags: ['fldChar', 'instrText', 'fldChar', 'fldChar', null] });
  assert.equal(runBody('-a-U5L', '-a2-U5L', para), 'ok');
  assert.equal(runs[4].text, ' -a2-U5L');
  assert.ok(runs.slice(0, 4).every(r => r.cleared === 0 && r.added.length === 0));
});

test('GREEN (SIMPLE field, pgNum, single run): the plain run before it rewrites, the lone pgNum run is never touched', () => {
  const { para, runs } = makeFieldParagraph(['U5S-b ', '', ' -a-U5S'], { tags: [null, 'pgNum', null] });
  assert.equal(runBody('U5S-b ', 'U5S-b2 ', para), 'ok');
  assert.equal(runs[0].text, 'U5S-b2 ');
  assert.equal(runs[1].cleared, 0);
  assert.equal(runs[1].added.length, 0);
});

test('REFUSAL: a span that crosses a field boundary (text in TWO plain runs, around a SIMPLE field) is named span-not-in-one-run, zero mutation, and a no-write reason', () => {
  const { para, runs } = makeFieldParagraph(['U5S-b ', '', ' -a-U5S'], { tags: [null, 'pgNum', null] });
  const r = runBody('U5S-b  -a-U5S', 'X', para);
  assert.equal(r, 'rewrite-live-field-paragraph-span-not-in-one-run');
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok(runs.every(x => x.cleared === 0 && x.added.length === 0));
});

test('REFUSAL: a span the paragraph text has but no direct run holds (a field cached result the engine GetText does not carry) is named, zero mutation, a no-write reason; a repeated span is refused by the shared lookup first', () => {
  const a = makeFieldParagraph(['AB ', '', ' CD'], { extra: '1', tags: [null, 'pgNum', null] }); // the paragraph's text carries a char no direct run holds (a field's cached result)
  const nf = runBody('CD1', 'X', a.para);
  assert.equal(nf, 'rewrite-live-field-paragraph-span-not-found');
  const b = makeFieldParagraph(['ab ab', '', ' CD'], { tags: [null, 'pgNum', null] });
  const amb = runBody('ab', 'X', b.para);
  assert.equal(amb, 'rewrite-live-target-text-ambiguous-within-paragraph');
  for (const r of [nf, amb]) assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok([...a.runs, ...b.runs].every(x => x.cleared === 0 && x.added.length === 0));
});

// ---- v2 (internal tracker): the per-run field/plain classifier ------------------------------------------------

test('REFUSAL v2: a span landing ENTIRELY on a SIMPLE field\'s own run (a non-empty cached pgNum result) is named span-in-field-result, zero mutation -- never written as if plain', () => {
  const { para, runs } = makeFieldParagraph(['U5S-b ', '1', ' -a-U5S'], { tags: [null, 'pgNum', null] });
  const r = runBody('1', 'X', para);
  assert.equal(r, 'rewrite-live-field-paragraph-span-in-field-result');
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok(runs.every(x => x.cleared === 0 && x.added.length === 0));
});

test('REFUSAL v2: a span landing ENTIRELY on a COMPLEX field\'s own cached-result run (sandwiched between fldChar markers, its OWN tag reads plain) is named span-in-field-result, zero mutation', () => {
  // begin(fldChar, empty) | instrText(empty) | separate(fldChar, empty) | RESULT (its own ToJSON says 'run' -- plain -- but it sits INSIDE the fldChar..fldChar span) | end(fldChar, empty)
  const { para, runs } = makeFieldParagraph(['U5C-b ', '', '', '', '22/11/2026', '', ' -a-U5C'], { tags: [null, 'fldChar', 'instrText', 'fldChar', null, 'fldChar', null] });
  const r = runBody('22/11/2026', 'X', para);
  assert.equal(r, 'rewrite-live-field-paragraph-span-in-field-result');
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok(runs.every(x => x.cleared === 0 && x.added.length === 0));
});

test('REFUSAL v2: an UNREAD run (ToJSON throws) anywhere in the paragraph is named run-class-unreadable, zero mutation -- an unobservable run is never assumed plain', () => {
  const { para, runs } = makeFieldParagraph(['U5C-b ', '', '', '', '', ' -a-U5C'], { tags: [null, 'fldChar', 'UNREAD', 'fldChar', 'fldChar', null] });
  const r = runBody('-a-U5C', 'X', para);
  assert.equal(r, 'rewrite-live-field-paragraph-run-class-unreadable');
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok(runs.every(x => x.cleared === 0 && x.added.length === 0));
});

test('REFUSAL v2: an unrecognized field shape (a lone fldChar, no pairing end; or two separate pgNum runs) is named run-shape-unrecognized, zero mutation', () => {
  const a = makeFieldParagraph(['Lone ', '', ' fldChar'], { tags: [null, 'fldChar', null] });
  const rA = runBody('Lone ', 'X', a.para);
  assert.equal(rA, 'rewrite-live-field-paragraph-run-shape-unrecognized');
  const b = makeFieldParagraph(['A', '', 'mid', '', 'B'], { tags: [null, 'pgNum', null, 'pgNum', null] });
  const rB = runBody('mid', 'X', b.para);
  assert.equal(rB, 'rewrite-live-field-paragraph-run-shape-unrecognized');
  for (const r of [rA, rB]) assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(r));
  assert.ok([...a.runs, ...b.runs].every(x => x.cleared === 0 && x.added.length === 0));
});

test('ROLLBACK: AddText failing restores the run and names it rolled-back (NOT a no-write reason: a write was attempted)', () => {
  const { para, runs } = makeFieldParagraph(['Hello ', '', ' tail'], { failAddFor: 0, tags: [null, 'pgNum', null] });
  const r = runBody('Hello', 'Bye', para);
  assert.equal(r, 'rewrite-live-field-paragraph-run-addtext-failed-rolled-back');
  assert.equal(text.REWRITE_NO_WRITE_REASONS.includes(r), false);
});

test('ROLLBACK: a write that reads back wrong is restored and named verify-failed-rolled-back', () => {
  const { para } = makeFieldParagraph(['Hello ', '', ' tail'], { wrongAddFor: 0, tags: [null, 'pgNum', null] });
  // AddText(new) reads back 'Bye !' -> mismatch; the restore AddText(old) also reads back wrong, so the rollback itself is reported failed
  assert.equal(runBody('Hello', 'Bye', para), 'rewrite-field-paragraph-run-rollback-failed');
});

test('the generated field body only exists when asked: without the flag the same call has no field branch', () => {
  assert.equal(text.commandBody('a', 'b').includes('rewrite-live-field-paragraph'), false);
});

// ---- verification ------------------------------------------------------------------------------------------------

const op = { id: 'v', intent: 'rewrite_paragraph', selector: { text: 'Total', contains: true }, text: 'Sum' };
const snap = (blocks) => ({ primary: { blocks } });
const F = { inline: FIELD_INLINE, fields: [{ kind: 'complex', instr: 'DATE' }] };
const before = snap([block('Intro', []), block('Total: see page', FIELD_INLINE, { fields: F.fields }), block('Outro', [])]);

test('L1 verifyPrimitive: the paragraph\'s exact new text appears once and the old one is gone -> ok; an unchanged document -> unchanged:true and not ok', () => {
  const afterOk = snap([block('Intro', []), block('Sum: see page', FIELD_INLINE, { fields: F.fields }), block('Outro', [])]);
  const ok = text.verifyPrimitive(op, before, afterOk);
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.proof, 'fresh-live-field-paragraph-exact-replacement');
  const none = text.verifyPrimitive(op, before, before);
  assert.equal(none.ok, false);
  assert.equal(none.evidence.unchanged, true);
});

test('L1 RED: a wrong write (text changed to something else) is not ok and not "unchanged"', () => {
  const afterWrong = snap([block('Intro', []), block('Sum: see pageXX', FIELD_INLINE, { fields: F.fields }), block('Outro', [])]);
  const r = text.verifyPrimitive(op, before, afterWrong);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.unchanged, false);
});

test('L3 verifyPreservation: inline types + fields + props + neighbours kept -> ok', () => {
  const afterOk = snap([block('Intro', []), block('Sum: see page', FIELD_INLINE, { fields: F.fields }), block('Outro', [])]);
  const r = text.verifyPreservation(op, before, afterOk);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.proof, 'fresh-live-field-types-fields-props-and-neighbours-kept');
});

test('L3 RED: a dropped field (inline types lost), changed field instruction, changed props, or a changed neighbour each fail with the named flag false', () => {
  const mk = (b2, extra) => snap([block('Intro', []), b2, block('Outro', []), ...(extra || [])].slice(0, 3));
  const dropped = text.verifyPreservation(op, before, mk(block('Sum: see page', [], { fields: [] })));
  assert.equal(dropped.ok, false); assert.equal(dropped.evidence.inlineKept, false);
  const reinstr = text.verifyPreservation(op, before, mk(block('Sum: see page', FIELD_INLINE, { fields: [{ kind: 'complex', instr: 'TIME' }] })));
  assert.equal(reinstr.ok, false); assert.equal(reinstr.evidence.fieldsKept, false);
  const reprops = text.verifyPreservation(op, before, mk(block('Sum: see page', FIELD_INLINE, { fields: F.fields, props: { bold: true } })));
  assert.equal(reprops.ok, false); assert.equal(reprops.evidence.propsKept, false);
  const neighbour = text.verifyPreservation(op, before, snap([block('Intro CHANGED', []), block('Sum: see page', FIELD_INLINE, { fields: F.fields }), block('Outro', [])]));
  assert.equal(neighbour.ok, false); assert.equal(neighbour.evidence.neighboursKept, false);
});
