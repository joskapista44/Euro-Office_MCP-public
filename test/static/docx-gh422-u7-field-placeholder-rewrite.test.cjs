'use strict';

/**
 * GH #422 U7 (offline): rewrite_paragraph on a paragraph that holds COMPLEX fields, with `{{field:N}}` placeholders in the new text, keeps every field run (begin / code / separate / result / end) untouched and
 * rewrites only the text OUTSIDE the fields. The field spans come from the word /15 Bridge READ (docx.paragraph.fieldSpans.read/v1) -- here the REAL built rev15 block runs in a fake engine behind the REAL driver
 * prelude, and the REAL generated live body runs against the same fake paragraph (never a stub of the part under test). Covers: the placeholder helpers, classify (every named refusal + the unchanged paths),
 * lower()'s dispatch flags, the live body (GREEN + every named refusal with zero mutation + rollback), the no-write reason list, the driver gate / prelude, and the L1 / L3 verification.
 * Whether the REAL engine behaves like this fake is the LIVE harness's own question (the stored fldChar chain) -- nothing here claims it.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const text = require('../../src/adapters/docx/families/text.cjs');
const DR = require('../../src/drivers/eurooffice/docx-driver.cjs');
const RI = require('../../src/core/runtime-identity.cjs');

const BRIDGE15 = fs.readFileSync(path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev15-candidate/bridge-block.js'), 'utf8');
const block = (t, inline, extra = {}) => ({ kind: 'paragraph', text: t, inline, props: { bold: false }, fields: [], ...extra });
const FIELD_INLINE = ['fldChar', 'instrText'];
const resolveOf = (blocks, op) => text.resolve({ blocks }, op.selector, { operation: op }).target;
const GATE_ON = { fieldSpansReadBridge: true };
const prim = (blocks, gate = GATE_ON) => ({ blocks, internalGate: gate });

// ---- the placeholder helpers --------------------------------------------------------------------------------------------

test('fieldPlaceholdersOf: absent / valid / malformed / out-of-sequence -- and a paragraph text without the opener is NEVER touched', () => {
  assert.deepEqual(text.fieldPlaceholdersOf('plain'), { present: false, valid: true, count: 0, reason: null });
  assert.deepEqual(text.fieldPlaceholdersOf('a {{field:0}} b {{field:1}} c'), { present: true, valid: true, count: 2, reason: null });
  assert.equal(text.fieldPlaceholdersOf('{{field:0}}{{field:1}}').valid, true, 'touching placeholders are valid');
  for (const bad of ['{{field:}}', '{{field:x}}', '{{field:0}', '{{field: 0}}', '{{ field:0}}x{{field:']) { const r = text.fieldPlaceholdersOf(bad); assert.equal(r.present || bad === '{{ field:0}}x{{field:', true); if (r.present) assert.equal(r.valid, false, bad); }
  for (const seq of ['{{field:1}}', '{{field:0}} {{field:0}}', '{{field:1}} {{field:0}}', '{{field:0}} {{field:2}}']) { const r = text.fieldPlaceholdersOf(seq); assert.deepEqual([r.present, r.valid, r.reason], [true, false, 'sequence'], seq); }
  assert.deepEqual(text.fieldPlaceholdersOf(null), { present: false, valid: true, count: 0, reason: null });
});

test('fieldPlaceholderSegments: k placeholders -> k + 1 segments, empty where they touch or open / close the text', () => {
  assert.deepEqual(text.fieldPlaceholderSegments('a {{field:0}} b {{field:1}} c'), ['a ', ' b ', ' c']);
  assert.deepEqual(text.fieldPlaceholderSegments('{{field:0}}{{field:1}}'), ['', '', '']);
  assert.deepEqual(text.fieldPlaceholderSegments('x'), ['x']);
});

test('fieldPlaceholderParagraphMatches: the shape (new segments in order, the fields\' own text found in order in the OLD text) -- POS, and each NEG', () => {
  const segs = ['NEW before ', ' NEW middle ', ' NEW after'];
  const old = 'OLD before 2026-11-25 OLD middle 7 OLD after';
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, 'NEW before 2026-11-25 NEW middle 7 NEW after'), true);
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, 'NEW before 2026-11-26 NEW middle 7 NEW after'), false, 'a changed field text');
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, 'NEW before 7 NEW middle 2026-11-25 NEW after'), false, 'the fields\' text out of order');
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, 'NEW before 2026-11-25 NEW after'), false, 'a missing interior segment');
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, 'X NEW before 2026-11-25 NEW middle 7 NEW after'), false, 'does not start with the first segment');
  assert.equal(text.fieldPlaceholderParagraphMatches(segs, old, old), false, 'the unchanged old paragraph');
  assert.equal(text.fieldPlaceholderParagraphMatches(['A ', ' B'], 'a 5 b', 'A 5 B'), true, 'one placeholder');
  assert.equal(text.fieldPlaceholderParagraphMatches(['', '', ''], 'x12y', '12'), true, 'touching placeholders, empty segments: the fields\' text only');
  assert.equal(text.fieldPlaceholderParagraphMatches(['', '', ''], 'x12y', '13'), false, 'touching placeholders: a changed field text');
});

// ---- classify -----------------------------------------------------------------------------------------------------

const FOP = (t, extra = {}) => ({ id: 'a', intent: 'rewrite_paragraph', selector: { text: 'OLD before DATE OLD middle 7 OLD after' }, text: t, ...extra });
const FBLOCKS = [block('Intro', []), block('OLD before DATE OLD middle 7 OLD after', FIELD_INLINE, { fields: [{ kind: 'complex', instr: 'DATE' }, { kind: 'complex', instr: 'PAGEREF' }] }), block('Outro', [])];

test('classify: a complex-field paragraph + valid placeholders + the proven /15 gate -> APPLY', () => {
  const c = text.classify(prim(FBLOCKS), FOP('NEW before {{field:0}} NEW middle {{field:1}} NEW after'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('classify: every refusal is named and happens BEFORE dispatch -- an unproven runtime, no gate at all, a simple field, `contains`, invalid placeholders, a literal collision in the old text', () => {
  const reason = (primary, op) => { const c = text.classify(primary, op); assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c)); return c.evidence.reason; };
  const ok = 'NEW {{field:0}} x {{field:1}} y';
  assert.equal(reason(prim(FBLOCKS, { fieldSpansReadBridge: false }), FOP(ok)), 'rewrite-field-spans-runtime-not-proven');
  assert.equal(reason({ blocks: FBLOCKS }, FOP(ok)), 'rewrite-field-spans-runtime-not-proven');
  assert.equal(reason(prim([block('T pgnum page', ['pgNum'])]), { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'T pgnum page' }, text: 'N {{field:0}}' }), 'rewrite-field-placeholder-needs-complex-field');
  assert.equal(reason(prim(FBLOCKS), FOP(ok, { selector: { text: 'OLD before', contains: true } })), 'rewrite-field-placeholder-contains-unsupported');
  assert.equal(reason(prim(FBLOCKS), FOP('N {{field:1}} x {{field:0}}')), 'rewrite-field-placeholder-invalid');
  assert.equal(reason(prim(FBLOCKS), FOP('N {{field:0}} x {{field:')), 'rewrite-field-placeholder-invalid');
  const collide = [block('keeps {{field:0}} literally', FIELD_INLINE, { fields: [{ kind: 'complex', instr: 'DATE' }] })];
  assert.equal(reason(prim(collide), { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'keeps {{field:0}} literally' }, text: 'X {{field:0}}' }), 'rewrite-field-placeholder-literal-collision');
});

test('classify NEG (nothing else moved): a field paragraph WITHOUT placeholders is the U5 path exactly; a PLAIN paragraph whose new text contains the opener is literal text, APPLY, no gate needed', () => {
  assert.equal(text.classify({ blocks: FBLOCKS }, { id: 'a', intent: 'rewrite_paragraph', selector: { text: 'OLD before DATE OLD middle 7 OLD after' }, text: 'no placeholders here' }).state, 'APPLY', 'no gate needed without a placeholder');
  assert.equal(text.classify({ blocks: [block('Plain one', [])] }, { id: 'b', intent: 'rewrite_paragraph', selector: { text: 'Plain one' }, text: 'literal {{field:0}} text' }).state, 'APPLY');
});

// ---- lower --------------------------------------------------------------------------------------------------------

test('lower: the placeholder rewrite dispatches the field-spans body + bridgeFieldSpansRead; the U5 body and the plain body are byte-identical to before', () => {
  const op = FOP('NEW before {{field:0}} NEW middle {{field:1}} NEW after');
  const target = resolveOf(FBLOCKS, op);
  const d = text.lower(op, target);
  assert.deepEqual([d.meta.fieldHolding, d.meta.fieldSpans, d.meta.bridgeFieldSpansRead], [true, true, true]);
  assert.ok(d.body.includes('__eoGh422FieldSpans(docIndex)'));
  const u5 = text.lower(FOP('no placeholders'), target);
  assert.equal(u5.meta.fieldSpans, undefined); assert.equal(u5.meta.bridgeFieldSpansRead, undefined);
  assert.equal(u5.body, text.commandBody(op.selector.text, 'no placeholders', { fieldHolding: true }));
  assert.equal(text.commandBody('a', 'b').includes('__eoGh422FieldSpans'), false);
  assert.equal(text.commandBody('a', 'b', { fieldHolding: true }).includes('__eoGh422FieldSpans'), false, 'the U5 body does not call the bridge');
});

// ---- the live body: the REAL rev15 block + the REAL driver prelude + the REAL body, against ONE fake paragraph -----------------------------------------------

/** parts[i] = { text, role }; role 'begin'|'sep'|'end' puts that field marker INSIDE the run (a Content array, the measured shape); `fields` = [{cls, begin, sep, end}] */
function makeFake(parts, fields, { failAddFor = null, wrongAddFor = null, nonRunAt = null, countMismatch = false, noBridge = false } = {}) {
  const markers = [];
  const runs = parts.map((t, i) => {
    const r = { text: t, cleared: 0, added: [], Content: [] };
    r.GetClassType = () => (nonRunAt === i ? 'hyperlink' : 'run');
    r.GetText = () => r.text;
    r.ClearContent = () => { r.cleared += 1; r.text = ''; return true; };
    r.AddText = s => { r.added.push(s); if (failAddFor === i && r.added.length === 1) return false; r.text = wrongAddFor === i ? `${s}!` : s; return true; };
    return r;
  });
  const containers = fields.map((f, k) => {
    const C = { ['CFieldInstruction' + f.kind]: class {} }['CFieldInstruction' + f.kind];
    const c = { GetInstruction: () => new C(), BeginChar: { m: `b${k}` }, SeparateChar: { m: `s${k}` }, EndChar: { m: `e${k}` } };
    runs[f.begin].Content.push(c.BeginChar); runs[f.sep].Content.push(c.SeparateChar); runs[f.end].Content.push(c.EndChar);
    return c;
  });
  const para = {
    GetClassType: () => 'paragraph',
    GetText: () => `${runs.map(r => r.text).join('')}\r\n`,
    GetElementsCount: () => runs.length,
    GetElement: i => runs[i],
    GetRange: () => ({}),
    Paragraph: { GetAllFields: (_f, items) => { for (const c of containers) items.push(c); }, GetElementsCount: () => runs.length + (countMismatch ? 1 : 0), GetElement: i => runs[i] },
  };
  return { para, runs, containers };
}
const U6 = (extra) => makeFake(
  ['OLD before ', '', '', '', 'DATE', '', ' OLD middle ', '', '', '', '7', '', ' OLD after'],
  [{ kind: 'DATE', begin: 1, sep: 3, end: 5 }, { kind: 'PAGEREF', begin: 7, sep: 9, end: 11 }], extra);
const TARGET = 'OLD before DATE OLD middle 7 OLD after';

/** the editor sandbox: Api.GetDocument + Api.GetEuroOfficeBridge (the REAL /15 block as the bridge), then the REAL prelude, then the REAL body */
function runBody(fake, replacement, { noBridge = false, targetText = TARGET } = {}) {
  const sandbox = { Api: { GetDocument: () => ({ GetElementsCount: () => 1, GetElement: () => fake.para }) } };
  vm.createContext(sandbox);
  if (!noBridge) new vm.Script('(function(Api){' + BRIDGE15 + '})').runInContext(sandbox)(sandbox.Api);
  const src = `${DR.gh422FieldSpansReadPrelude()}\n(function(){ ${text.commandBody(targetText, replacement, { fieldHolding: true, fieldSpans: true })} })()`;
  return vm.runInContext(src, sandbox);
}
const FIELD_RUNS = [1, 2, 3, 4, 5, 7, 8, 9, 10, 11];
const untouched = fake => FIELD_RUNS.every(i => fake.runs[i].cleared === 0 && fake.runs[i].added.length === 0);
const NEW = 'NEW before {{field:0}} NEW middle {{field:1}} NEW after';

test('GREEN (the U6 prod shape): the three gaps are rewritten, the TEN field runs (begin / code / separate / result / end, both fields) are never cleared or written', () => {
  const f = U6();
  assert.equal(runBody(f, NEW), 'ok');
  assert.deepEqual([f.runs[0].text, f.runs[6].text, f.runs[12].text], ['NEW before ', ' NEW middle ', ' NEW after']);
  assert.equal(untouched(f), true);
  assert.deepEqual([f.runs[4].text, f.runs[10].text], ['DATE', '7'], 'the cached results are unchanged');
  assert.equal(f.para.GetText(), 'NEW before DATE NEW middle 7 NEW after\r\n');
});

test('GREEN: a gap whose text is unchanged is not written at all; touching placeholders over adjacent fields work with empty segments', () => {
  const f = U6();
  assert.equal(runBody(f, 'OLD before {{field:0}} NEW middle {{field:1}} OLD after'), 'ok');
  assert.deepEqual([f.runs[0].cleared, f.runs[6].cleared, f.runs[12].cleared], [0, 1, 0]);
  const adj = makeFake(['A ', '', '', '', 'D', '', '', '', '', 'P', ''], [{ kind: 'DATE', begin: 1, sep: 3, end: 5 }, { kind: 'PAGEREF', begin: 6, sep: 8, end: 10 }]);
  assert.equal(runBody(adj, 'B {{field:0}}{{field:1}}', { targetText: 'A DP' }), 'ok');
  assert.equal(adj.runs[0].text, 'B ');
});

test('NAMED REFUSALS, each with ZERO mutation and each a no-write reason: bad sequence, collision, field count, nested, unresolved, run-count mismatch, non-run in a gap, gaps (multiple runs / no plain run / emptied)', () => {
  const mk = (build, repl, o) => { const f = build(); const r = runBody(f, repl, o); const all = f.runs; assert.ok(all.every(x => x.cleared === 0 && x.added.length === 0), `no mutation for ${JSON.stringify(r)}`); return typeof r === 'string' ? r : r.reason; };
  const names = [];
  const eq = (got, want) => { assert.equal(got, want); names.push(got); };
  eq(mk(() => U6(), 'NEW {{field:0}} only'), 'rewrite-live-field-spans-field-count-mismatch');
  eq(mk(() => U6(), 'NEW {{field:1}} x {{field:0}}'), 'rewrite-live-field-placeholder-sequence');
  eq(mk(() => U6(), 'no placeholder at all'), 'rewrite-live-field-spans-no-placeholder');
  eq(mk(() => makeFake(['keeps {{field:0}} lit ', '', '', '', 'D', ''], [{ kind: 'DATE', begin: 1, sep: 3, end: 5 }]), 'N {{field:0}}', { targetText: 'keeps {{field:0}} lit D' }), 'rewrite-live-field-placeholder-literal-collision');
  eq(mk(() => makeFake(['a', '', '', '', 'x', '', 'b', '', '', '', 'y', '', 'c'], [{ kind: 'DATE', begin: 1, sep: 3, end: 11 }, { kind: 'DATE', begin: 5, sep: 7, end: 9 }]), 'N {{field:0}} M {{field:1}} O', { targetText: 'axbyc' }), 'rewrite-live-field-spans-nested');
  eq(mk(() => U6({ countMismatch: true }), NEW), 'rewrite-live-field-spans-bridge-read-failed');
  eq(mk(() => U6({ nonRunAt: 0 }), NEW), 'rewrite-live-field-spans-gap-non-run');
  eq(mk(() => makeFake(['A ', 'B ', '', '', 'd', '', ' C'], [{ kind: 'DATE', begin: 2, sep: 3, end: 5 }]), 'N {{field:0}} z', { targetText: 'A B d C' }), 'rewrite-live-field-spans-gap-multiple-runs');
  eq(mk(() => makeFake(['', '', '', 'D', '', ' tail'], [{ kind: 'DATE', begin: 0, sep: 2, end: 4 }]), 'N {{field:0}} z', { targetText: 'D tail' }), 'rewrite-live-field-spans-gap-no-plain-run');
  eq(mk(() => U6(), '{{field:0}} NEW middle {{field:1}} OLD after'), 'rewrite-live-field-spans-gap-empty-replacement-unsupported');
  for (const n of names) assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(n), `${n} is a listed no-write reason`);
});

/** the SAME real body, but behind a STUB spans helper: the cases the real Bridge (rightly) never produces -- a runCount that disagrees with the live run list -- and the host-side guards' own cases */
function runBodyStub(fake, replacement, spansValue, targetText = TARGET) {
  const sandbox = { Api: { GetDocument: () => ({ GetElementsCount: () => 1, GetElement: () => fake.para }) } };
  vm.createContext(sandbox);
  const src = `const __eoGh422FieldSpans = () => (${JSON.stringify({ ok: true, value: spansValue })});\n(function(){ ${text.commandBody(targetText, replacement, { fieldHolding: true, fieldSpans: true })} })()`;
  return vm.runInContext(src, sandbox);
}
const GOOD_FIELDS = [{ index: 0, kind: 'DATE', beginRun: 1, separateRun: 3, endRun: 5, codeRuns: [2], resultRuns: [4], nestedIn: null }, { index: 1, kind: 'PAGEREF', beginRun: 7, separateRun: 9, endRun: 11, codeRuns: [8], resultRuns: [10], nestedIn: null }];

test('the host-side guards, behind a stubbed spans helper (the shapes the real Bridge never returns): a runCount that disagrees, an unresolved field, a nested field, overlapping fields, a gap with TWO non-empty runs and an EMPTY new segment -- each named, zero mutation', () => {
  const chk = (spans, repl, want, build = () => U6(), tt = TARGET) => { const f = build(); const r = runBodyStub(f, repl, spans, tt); assert.equal(r, want); assert.ok(f.runs.every(x => x.cleared === 0 && x.added.length === 0), `no mutation for ${want}`); assert.ok(text.REWRITE_NO_WRITE_REASONS.includes(want)); };
  chk({ paragraph: 0, runCount: 99, fields: GOOD_FIELDS }, NEW, 'rewrite-live-field-spans-run-count-mismatch');
  chk({ paragraph: 0, runCount: 13, fields: [GOOD_FIELDS[0], { index: 1, kind: 'PAGEREF', unresolved: 'marker-not-found' }] }, NEW, 'rewrite-live-field-spans-field-unresolved');
  chk({ paragraph: 0, runCount: 13, fields: [GOOD_FIELDS[0], { ...GOOD_FIELDS[1], nestedIn: 0 }] }, NEW, 'rewrite-live-field-spans-nested');
  chk({ paragraph: 0, runCount: 13, fields: [GOOD_FIELDS[0], { ...GOOD_FIELDS[1], beginRun: 5, separateRun: 6, endRun: 8, codeRuns: [], resultRuns: [7] }] }, NEW, 'rewrite-live-field-spans-field-unresolved');
  chk({ paragraph: 0, runCount: 7, fields: [{ index: 0, kind: 'DATE', beginRun: 2, separateRun: 3, endRun: 5, codeRuns: [], resultRuns: [4], nestedIn: null }] }, '{{field:0}} z', 'rewrite-live-field-spans-gap-multiple-runs', () => makeFake(['A ', 'B ', '', '', 'd', '', ' C'], [{ kind: 'DATE', begin: 2, sep: 3, end: 5 }]), 'A B d C');
});

test('the bridge read fails closed and NAMED: no bridge at all -> a bridge-read-failed object carrying the gate reason, zero mutation', () => {
  const f = U6(); const r = runBody(f, NEW, { noBridge: true });
  assert.equal(r.reason, 'rewrite-live-field-spans-bridge-read-failed'); assert.equal(r.detail, 'BRIDGE_UNAVAILABLE');
  assert.ok(f.runs.every(x => x.cleared === 0 && x.added.length === 0));
});

test('ROLLBACK: AddText failing on the SECOND gap restores the first (named rolled-back, NOT a no-write reason); a write that reads back wrong cannot be restored -> named rollback-failed', () => {
  const f = U6({ failAddFor: 6 });
  const r = runBody(f, NEW);
  assert.equal(r, 'rewrite-live-field-spans-run-addtext-failed-rolled-back');
  assert.equal(f.runs[0].text, 'OLD before ', 'the first gap is restored');
  assert.equal(text.REWRITE_NO_WRITE_REASONS.includes(r), false);
  assert.equal(untouched(f), true);
  const g = U6({ wrongAddFor: 0 });
  assert.equal(runBody(g, NEW), 'rewrite-field-spans-rollback-failed');
});

test('ROLLBACK (the final all-runs re-read): an engine side effect that changes a FIELD run while a gap is written rolls EVERYTHING back, named -- the field run text is proven unchanged, not assumed', () => {
  const f = U6();
  const orig = f.runs[0].AddText; f.runs[0].AddText = s => { const r = orig(s); f.runs[4].text = 'DATE-CORRUPTED'; return r; };
  const r = runBody(f, NEW);
  assert.ok(['rewrite-live-field-spans-verify-failed-rolled-back', 'rewrite-field-spans-rollback-failed'].includes(r), r);
  assert.equal(f.runs[0].text, 'OLD before ', 'the gap write is rolled back');
});

// ---- the driver ---------------------------------------------------------------------------------------------------

test('driver: the gate key is true on /15 only; the pre-dispatch refusal is named; the prelude defines the helper and is absent from every other command', () => {
  const r15 = RI.DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_IDS[0];
  assert.match(r15, /\/15$/);
  // GH #441 U-AF2: /17 widens this list too (build-rev17.py's substitution is scoped to the new
  // docx.shape.textbox.autofit.write/v1 handler alone, so fieldSpansRead stays byte-identical on it).
  assert.equal(RI.DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_ENTRIES.length, 5); // GH #507 U19: the /19 block carries every /18 capability too // GH #453 D U2: the /18 block carries every /15 capability too // GH #453 C U2: the /16 block carries every /15 capability, so the list is [/15, /16, /17, /18, /19]
  assert.equal(DR.internalGateOf(r15.replace(/\/15$/, '/17')).fieldSpansReadBridge, true, 'GH #441 U-AF2: /17 carries every /15 and /16 capability');
  assert.equal(DR.internalGateOf(r15.replace(/\/15$/, '/16')).fieldSpansReadBridge, true, 'GH #453 C U2: /16 carries every /15 capability');
  assert.equal(DR.internalGateOf(r15).fieldSpansReadBridge, true);
  assert.equal(DR.internalGateOf(r15.replace(/\/15$/, '/14')).fieldSpansReadBridge, false);
  assert.equal(DR.internalGateOf(null).fieldSpansReadBridge, false);
  assert.equal(DR.internalWriteRefusal({ meta: { bridgeFieldSpansRead: true } }, r15.replace(/\/15$/, '/14')).outcome, 'gh422-fieldspans-read-runtime-not-proven');
  assert.equal(DR.internalWriteRefusal({ meta: { bridgeFieldSpansRead: true } }, r15), null);
  assert.equal(DR.internalWriteRefusal({ meta: {} }, r15.replace(/\/15$/, '/14')), null, 'NEG: an unflagged command is untouched off /15');
  assert.ok(DR.gh422FieldSpansReadPrelude().includes('const __eoGh422FieldSpans'));
});

// ---- verification -------------------------------------------------------------------------------------------------

const vop = FOP(NEW);
const FF = [{ kind: 'complex', instr: 'DATE' }, { kind: 'complex', instr: 'PAGEREF' }];
const snap = blocks => ({ primary: { blocks } });
const vbefore = snap([block('Intro', []), block(TARGET, FIELD_INLINE, { fields: FF }), block('Outro', [])]);

test('L1 verifyPrimitive: the new shape appears once and the old paragraph is gone -> ok; unchanged -> unchanged:true and not ok; the fields\' text changed / dropped -> not ok', () => {
  const ok = text.verifyPrimitive(vop, vbefore, snap([block('Intro', []), block('NEW before DATE NEW middle 7 NEW after', FIELD_INLINE, { fields: FF }), block('Outro', [])]));
  assert.equal(ok.ok, true, JSON.stringify(ok.evidence)); assert.equal(ok.evidence.proof, 'fresh-live-field-placeholder-paragraph-shape');
  const none = text.verifyPrimitive(vop, vbefore, vbefore);
  assert.deepEqual([none.ok, none.evidence.unchanged], [false, true]);
  const changedField = text.verifyPrimitive(vop, vbefore, snap([block('Intro', []), block('NEW before DATE2 NEW middle 7 NEW after', FIELD_INLINE, { fields: FF }), block('Outro', [])]));
  assert.deepEqual([changedField.ok, changedField.evidence.unchanged], [false, false]);
  // KNOWN LIMIT, stated: a field whose result text is EMPTY after the write is indistinguishable by TEXT from a dropped field -- the live body re-reads EVERY run and the LIVE harness judges the stored fldChar chain.
  const twin = text.verifyPrimitive(vop, snap([block('NEW before DATE NEW middle 7 NEW after', []), ...vbefore.primary.blocks]), snap([block('NEW before DATE NEW middle 7 NEW after', []), block('Intro', []), block('Outro', [])]));
  assert.equal(twin.ok, false, 'a twin paragraph elsewhere cannot mask a missing write');
});

test('L3 verifyPreservation (placeholder rewrite): inline types + fields + props + neighbours kept -> ok; each of the four dropped / changed -> the named flag false', () => {
  const after = (b2, o = {}) => snap([o.intro ? block('Intro CHANGED', []) : block('Intro', []), b2, block('Outro', [])]);
  const goodBlock = block('NEW before DATE NEW middle 7 NEW after', FIELD_INLINE, { fields: FF });
  const ok = text.verifyPreservation(vop, vbefore, after(goodBlock));
  assert.equal(ok.ok, true, JSON.stringify(ok.evidence)); assert.equal(ok.evidence.proof, 'fresh-live-field-types-fields-props-and-neighbours-kept');
  const dropped = text.verifyPreservation(vop, vbefore, after(block('NEW before DATE NEW middle 7 NEW after', [], { fields: [] })));
  assert.deepEqual([dropped.ok, dropped.evidence.inlineKept], [false, false]);
  const reinstr = text.verifyPreservation(vop, vbefore, after(block('NEW before DATE NEW middle 7 NEW after', FIELD_INLINE, { fields: [{ kind: 'complex', instr: 'TIME' }, FF[1]] })));
  assert.deepEqual([reinstr.ok, reinstr.evidence.fieldsKept], [false, false]);
  const reprops = text.verifyPreservation(vop, vbefore, after(block('NEW before DATE NEW middle 7 NEW after', FIELD_INLINE, { fields: FF, props: { bold: true } })));
  assert.deepEqual([reprops.ok, reprops.evidence.propsKept], [false, false]);
  const neighbour = text.verifyPreservation(vop, vbefore, after(goodBlock, { intro: true }));
  assert.deepEqual([neighbour.ok, neighbour.evidence.neighboursKept], [false, false]);
});
