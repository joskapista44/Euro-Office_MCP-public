'use strict';

/**
 * GH #382 U4 (write side, offline): the `remove_section_break` family
 * (src/adapters/docx/families/section-break-remove.cjs). plan/classify/resolve/verify against
 * fabricated `normalizeInventory` observations -- no editor, no VM -- EXCEPT the one commandBody
 * mechanism test at the end, which DOES run the real generated string in a vm.Script against a
 * minimal fake editor (the SAME discipline docx-gh378-hyperlink-remove-bridge-handler.test.cjs
 * uses for its own Bridge handler) -- the LIVE harness (test/live/docx-gh382-section-break-removal-
 * probe.live.cjs) already proved the REAL engine's own behaviour; this proves the STRING ITSELF
 * (quoting/escaping, the guard conditions) is not broken offline, before a LIVE run spends it.
 *
 * Section fixture shape (`sec()`) mirrors docx-section-break-insert.test.cjs's own helper exactly
 * -- the SAME page-setup-shaped fields section-break-remove.cjs's own sectionFields() compares.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const sbr = require('../../src/adapters/docx/families/section-break-remove.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const BOUND = 'GH382 bound';
const OTHER0 = 'GH382 other0';
const AFTER1 = 'GH382 after1';

function sec(fields = {}) {
  return {
    pageWidth: 11906, pageHeight: 16838,
    margins: { top: 1134, right: 850, bottom: 1134, left: 1701 },
    columnsCount: 1, columnsSpaces: [], startPageNumber: -1,
    type: 'nextPage', titlePage: false, evenAndOdd: false,
    ...fields,
  };
}

/** `idx`: { paragraphText: sectionIndex } -- the SAME fabricated per-paragraph attach
 * docx-section-break-insert.test.cjs's own obsOf uses. `headings`: a set of texts to emit as
 * <h1> instead of <p> (kind 'heading', for the v1-scope-limit tests). */
function obsOf(html, sections, idx) {
  const paragraphs = idx ? Object.entries(idx).map(([text, sectionIndex]) => ({ text, sectionIndex })) : undefined;
  return { primary: normalizeInventory({ html, document: { sections: sections.map((s, i) => ({ ...s, index: i })) }, ...(paragraphs ? { paragraphs } : {}) }) };
}

const twoSection = () => `<p>${OTHER0}</p><p>${BOUND}</p><p>${AFTER1}</p>`;
const opOf = (i, of) => sbr.plan({ intent: 'remove_section_break', section: { index: i, of } }, 0).operation;

/** GH #498 U2: the SAME twoSection()/obsOf() shape, but each paragraph entry can also carry its own
 * `nonRunChildren` (inventory.cjs's own node.nonRunChildren) -- `spec`: { [text]: { sectionIndex,
 * nonRunChildren? } }. A plain obsOf() never sets this field (null, unmeasured); this helper is the
 * ONLY place it is set explicitly, on purpose. */
function obsWithNonRunChildren(spec) {
  const paragraphs = Object.entries(spec).map(([text, v]) => ({ text, ...v }));
  return { primary: normalizeInventory({ html: twoSection(), document: { sections: [sec(), sec()].map((s, i) => ({ ...s, index: i })) }, paragraphs }) };
}

// ---- plan -------------------------------------------------------------------------------------

test('plan: accepts section: { index, of } with 0 <= index <= of - 2', () => {
  const p = sbr.plan({ intent: 'remove_section_break', section: { index: 0, of: 2 } }, 0);
  assert.equal(p.ok, true, p.detail);
  assert.equal(p.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(p.operation.sectionIndex, 0);
  assert.equal(p.operation.sectionCount, 2);
});

test('plan: refuses of < 2, index < 0, index > of - 2, a non-integer, extra fields and a missing section', () => {
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 0, of: 1 } }, 0).ok, false, 'of < 2');
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: -1, of: 2 } }, 0).ok, false, 'index < 0');
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 1, of: 2 } }, 0).ok, false, 'index == of - 1, no later section');
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 0.5, of: 2 } }, 0).ok, false, 'non-integer index');
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 0, of: 2, extra: 1 } }, 0).ok, false, 'extra key in section');
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 0, of: 2 }, matchText: 'x' }, 0).ok, false, 'extra top-level field');
  assert.equal(sbr.plan({ intent: 'remove_section_break' }, 0).ok, false, 'missing section');
  assert.equal(sbr.plan({ intent: 'insert_section_break', section: { index: 0, of: 2 } }, 0).ok, false, 'wrong intent');
});

test('plan: a 3-section document allows index 0 or 1, never 2', () => {
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 0, of: 3 } }, 0).ok, true);
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 1, of: 3 } }, 0).ok, true);
  assert.equal(sbr.plan({ intent: 'remove_section_break', section: { index: 2, of: 3 } }, 0).ok, false, 'index 2 is the final section, no boundary after it');
});

// ---- classify -----------------------------------------------------------------------------------

test('classify: APPLY when the boundary paragraph closes section 0 and section 1 follows', () => {
  const op = opOf(0, 2);
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const c = sbr.classify(obsOf(twoSection(), [sec(), sec({ columnsCount: 2 })], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.boundaryText, BOUND);
});

test('classify: FAIL_CLOSED even when count dropped by exactly one (no implicit retry -- v1 scope)', () => {
  const op = opOf(0, 2);
  const c = sbr.classify(obsOf(twoSection(), [sec({ columnsCount: 2 })]).primary, op); // only 1 section now
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'section-descriptor-mismatch');
});

test('classify: FAIL_CLOSED section-descriptor-mismatch for ANY OTHER section-count delta too', () => {
  const op = opOf(0, 2);
  const grew = sbr.classify(obsOf(twoSection(), [sec(), sec(), sec()]).primary, op); // 3, not 2
  assert.equal(grew.state, 'FAIL_CLOSED');
  assert.equal(grew.evidence.reason, 'section-descriptor-mismatch');
  const emptied = sbr.classify(obsOf(twoSection(), []).primary, op); // 0 sections
  assert.equal(emptied.state, 'FAIL_CLOSED');
  assert.equal(emptied.evidence.reason, 'section-descriptor-mismatch');
});

test('classify: FAIL_CLOSED when the closing unit is unreadable (no sectionIndex data at all)', () => {
  const op = opOf(0, 2);
  const c = sbr.classify(obsOf(twoSection(), [sec(), sec()]).primary, op); // no idx given
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'section-break-remove-boundary-unreadable');
});

test('classify: APPLY, GH #488 U2 -- a HEADING closing the boundary is accepted (formatted clone keeps the heading), the kind is named in the evidence', () => {
  const op = opOf(0, 2);
  const html = `<p>${OTHER0}</p><h1>${BOUND}</h1><p>${AFTER1}</p>`;
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const c = sbr.classify(obsOf(html, [sec(), sec()], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.boundaryKind, 'heading');
});

test('classify: APPLY, GH #488 U5 -- a LIST ITEM (a numbered paragraph: direct numPr OR a heading numbered through its style) closing the boundary is accepted, the kind is named in the evidence', () => {
  const op = opOf(0, 2);
  const html = `<p>${OTHER0}</p><ul><li>${BOUND}</li></ul><p>${AFTER1}</p>`;
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const c = sbr.classify(obsOf(html, [sec(), sec()], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.boundaryKind, 'list_item');
  assert.equal(c.evidence.boundaryText, BOUND);
});

test('classify: FAIL_CLOSED, GH #498 U2 -- the boundary paragraph carries a KNOWN non-run child (a hyperlink/content-control/field the per-run clone cannot safely carry)', () => {
  const op = opOf(0, 2);
  const obs = obsWithNonRunChildren({ [OTHER0]: { sectionIndex: 0 }, [BOUND]: { sectionIndex: 0, nonRunChildren: 1 }, [AFTER1]: { sectionIndex: 1 } });
  const c = sbr.classify(obs.primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'section-break-remove-boundary-non-run-children');
  assert.equal(c.evidence.nonRunChildren, 1);
});

test('classify: APPLY when nonRunChildren is explicitly 0, or simply unmeasured (null) -- never refuses on absence alone', () => {
  const op = opOf(0, 2);
  const zero = obsWithNonRunChildren({ [OTHER0]: { sectionIndex: 0 }, [BOUND]: { sectionIndex: 0, nonRunChildren: 0 }, [AFTER1]: { sectionIndex: 1 } });
  assert.equal(sbr.classify(zero.primary, op).state, 'APPLY');
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const unmeasured = obsOf(twoSection(), [sec(), sec()], idx); // nonRunChildren never set by this fixture helper
  assert.equal(sbr.classify(unmeasured.primary, op).state, 'APPLY');
});

test('classify: a 3-section document -- the MIDDLE boundary (index 1) resolves independently of the first', () => {
  const MID = 'GH382 mid';
  const html = `<p>${OTHER0}</p><p>${BOUND}</p><p>${MID}</p><p>${AFTER1}</p>`;
  const op = opOf(1, 3);
  const idx = { [OTHER0]: 0, [BOUND]: 0, [MID]: 1, [AFTER1]: 2 };
  const c = sbr.classify(obsOf(html, [sec(), sec({ columnsCount: 2 }), sec({ columnsCount: 3 })], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.boundaryText, MID);
});

// ---- resolve / preDispatchCheck ------------------------------------------------------------------

test('resolve / preDispatchCheck: round-trip through the real planOperations pipeline', () => {
  const planned = planOperations({ steps: [{ intent: 'remove_section_break', section: { index: 0, of: 2 } }] });
  assert.equal(planned.ok, true, planned.detail);
  const op = planned.operations[0];
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const r = sbr.resolve(obsOf(twoSection(), [sec(), sec()], idx).primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.boundaryText, BOUND);
  assert.equal(sbr.preDispatchCheck(op, r.target).ok, true);
  assert.equal(sbr.preDispatchCheck(op, { kind: 'section_break_boundary', sectionIndex: 1, sectionCount: 2 }).ok, false);
});

test('resolve: SECTION_BREAK_REMOVE_BOUNDARY_NON_RUN_CHILDREN when the resolved boundary carries a non-run child (GH #498 U2)', () => {
  const op = opOf(0, 2);
  const obs = obsWithNonRunChildren({ [OTHER0]: { sectionIndex: 0 }, [BOUND]: { sectionIndex: 0, nonRunChildren: 2 }, [AFTER1]: { sectionIndex: 1 } });
  const r = sbr.resolve(obs.primary, { section: { index: 0, of: 2 } }, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'SECTION_BREAK_REMOVE_BOUNDARY_NON_RUN_CHILDREN');
});

// ---- verifyPrimitive (L1) -----------------------------------------------------------------------

test('verifyPrimitive: ok -- count dropped by one, the merged section carries what used to be section 1\'s own fields', () => {
  const op = opOf(0, 2);
  const before = obsOf(twoSection(), [sec({ columnsCount: 1 }), sec({ columnsCount: 2, startPageNumber: 5 })]);
  const after = obsOf(twoSection(), [sec({ columnsCount: 2, startPageNumber: 5 })]);
  const good = sbr.verifyPrimitive(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
});

test('verifyPrimitive: FAILS if the section count did not drop by exactly one', () => {
  const op = opOf(0, 2);
  const before = obsOf(twoSection(), [sec(), sec({ columnsCount: 2 })]);
  assert.equal(sbr.verifyPrimitive(op, before, before).ok, false, 'no merge at all');
});

test('verifyPrimitive: FAILS if the EARLIER section\'s settings survive instead of the later one\'s (Word-engine direction check)', () => {
  const op = opOf(0, 2);
  const before = obsOf(twoSection(), [sec({ columnsCount: 1 }), sec({ columnsCount: 2, startPageNumber: 5 })]);
  const after = obsOf(twoSection(), [sec({ columnsCount: 1 })]); // the EARLIER section's own fields survived -- wrong direction
  assert.equal(sbr.verifyPrimitive(op, before, after).ok, false);
});

// ---- verifyPreservation (L3) --------------------------------------------------------------------

test('verifyPreservation: ok -- body block count unchanged (boundary text survives), later sections shift down by one, unchanged otherwise', () => {
  const op = opOf(0, 2);
  const before = obsOf(twoSection(), [sec({ columnsCount: 1 }), sec({ columnsCount: 2 })]);
  const after = obsOf(twoSection(), [sec({ columnsCount: 2 })]); // 3 blocks either side -- the clone carries the SAME text
  const good = sbr.verifyPreservation(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
});

test('verifyPreservation: FAILS if the body block count changed (something besides the 1-for-1 clone happened)', () => {
  const op = opOf(0, 2);
  const before = obsOf(twoSection(), [sec(), sec({ columnsCount: 2 })]);
  const after = obsOf(`<p>${OTHER0}</p><p>${AFTER1}</p>`, [sec({ columnsCount: 2 })]); // the boundary paragraph is just GONE, not cloned
  assert.equal(sbr.verifyPreservation(op, before, after).ok, false);
});

test('verifyPreservation: FAILS if a section strictly BEFORE the removed boundary changed as a side effect', () => {
  const html = `<p>${OTHER0}</p><p>GH382 b0</p><p>${BOUND}</p><p>${AFTER1}</p>`;
  const op = opOf(1, 3);
  const before = obsOf(html, [sec({ columnsCount: 1 }), sec({ columnsCount: 2 }), sec({ columnsCount: 3 })]);
  const after = obsOf(html, [sec({ columnsCount: 9 }), sec({ columnsCount: 3 })]); // section 0 silently corrupted 1 -> 9
  assert.equal(sbr.verifyPreservation(op, before, after).ok, false);
});

test('verifyPreservation: FAILS if a section strictly AFTER the merge (two positions past the boundary, only shifted by the merge, never touched by it) changed as a side effect', () => {
  // 4 sections (0,1,2,3); op.sectionIndex=1 merges section1 into section2 -- section3 is
  // STRICTLY AFTER the merge (shifts 3 -> 2) and must be the ONLY thing L3 checks here; the
  // merge TARGET itself (former section2, now at index1) is L1's job, not L3's -- a prior,
  // now-removed version of this test corrupted THAT one instead and wrongly expected L3 to
  // catch it (it never did, by design: see the verifyPrimitive tests above for that coverage).
  const TAIL = 'GH382 tail';
  const html = `<p>${OTHER0}</p><p>GH382 b0</p><p>${BOUND}</p><p>${AFTER1}</p><p>${TAIL}</p>`;
  const op = opOf(1, 4);
  const before = obsOf(html, [sec({ columnsCount: 1 }), sec({ columnsCount: 2 }), sec({ columnsCount: 3 }), sec({ columnsCount: 4 })]);
  const after = obsOf(html, [sec({ columnsCount: 1 }), sec({ columnsCount: 3 }), sec({ columnsCount: 9 })]); // tail section corrupted 4 -> 9
  assert.equal(sbr.verifyPreservation(op, before, after).ok, false);
});

// ---- wholeTaskChecks (L2) / producedText ---------------------------------------------------------

test('wholeTaskChecks: one named check, true only when the merged section remains readable at its own index', () => {
  const op = opOf(0, 2);
  const pass = sbr.wholeTaskChecks(op, obsOf(twoSection(), [sec({ columnsCount: 2 })]));
  assert.equal(pass.length, 1);
  assert.equal(pass[0].ok, true);
  const fail = sbr.wholeTaskChecks(op, { primary: { document: null } });
  assert.equal(fail[0].ok, false);
});

test('producedText: the clone\'s own surviving text, from the resolved target', () => {
  assert.equal(sbr.producedText({}, { boundaryText: BOUND }), BOUND);
  assert.equal(sbr.producedText({}, {}), null);
});

// ---- commandBody mechanism (vm.Script, a minimal fake editor) -----------------------------------
// The LIVE engine's OWN behaviour (merge on delete, later section survives) is already proven by
// test/live/docx-gh382-section-break-removal-probe.live.cjs. This proves the GENERATED STRING
// itself -- quoting, the re-match guard, the clone+delete call sequence -- runs without throwing
// and produces the EXPECTED shape against a fake that mimics the public surface the body calls.

/** GH #498 U2: a fake ApiRun -- GetClassType 'run', Copy() returns a FRESH tagged object
 * (`copy.of === run`, matching the real engine's "a real copy, never re-described" contract) unless
 * `copyable` is false (a NEG case: a run whose own Copy() fails/returns falsy). */
function fakeRun(tag, { copyable = true } = {}) {
  const run = { GetClassType: () => 'run', _tag: tag };
  run.Copy = () => (copyable ? { GetClassType: () => 'run', of: run, _tag: tag } : null);
  return run;
}
/** Gives a fake paragraph GetElementsCount()/GetElement(i) over `children` (fake runs, or any object
 * with its own GetClassType() -- a NEG test can mix in a non-run child). Mutates and returns `para`. */
function withChildren(para, children) {
  para.GetElementsCount = () => children.length;
  para.GetElement = i => (i < 0 || i >= children.length ? null : children[i]);
  return para;
}

function fakeTwoSectionDoc(boundaryText, { children = [fakeRun('r0')] } = {}) {
  const sec0 = { GetPrevious: () => null };
  const sec1 = { GetPrevious: () => sec0 };
  const mutations = { cloned: false, deletedOriginal: false, addedRuns: [] };
  const other = { GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => 'other\r\n' };
  const boundary = withChildren({
    GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => `${boundaryText}\r\n`,
    // the REAL engine's Delete() removes the paragraph from the document -- the fake must too,
    // or the after-content assertion below would pass for the wrong reason (never actually removed).
    Delete: () => { mutations.deletedOriginal = true; const i = content.indexOf(boundary); if (i !== -1) content.splice(i, 1); },
  }, children);
  const after1 = { GetClassType: () => 'paragraph', GetSection: () => sec1, GetText: () => 'after1\r\n' };
  const content = [other, boundary, after1];
  const doc = {
    GetElementsCount: () => content.length,
    GetElement: i => (i < 0 || i >= content.length ? null : content[i]),
    AddElement: (i, p) => { content.splice(i, 0, p); mutations.cloned = true; },
  };
  const ctx = {
    Api: {
      GetDocument: () => doc,
      CreateParagraph: () => {
        const self = { GetClassType: () => 'paragraph', GetSection: () => sec0, AddElement: el => mutations.addedRuns.push(el) };
        return self;
      },
    },
  };
  return { ctx, mutations, content, contentKinds: () => content.map(c => (c === boundary ? 'ORIGINAL' : c === other ? 'OTHER' : c === after1 ? 'AFTER1' : 'CLONE')) };
}

function runCommand(ctx, body) {
  return vm.runInNewContext(`(function(){ ${body} })()`, ctx);
}

test('commandBody: every run of the boundary paragraph is copied (ApiRun.Copy()) onto the clone, in order, which is then inserted before the original and the original deleted -- GH #498 U2', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND };
  const body = sbr.commandBody(meta);
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${body} })`), 'generated body must be valid JS');
  const r0 = fakeRun('r0'); const r1 = fakeRun('r1'); const r2 = fakeRun('r2');
  const { ctx, mutations, contentKinds } = fakeTwoSectionDoc(BOUND, { children: [r0, r1, r2] });
  runCommand(ctx, body);
  assert.equal(mutations.cloned, true);
  assert.equal(mutations.deletedOriginal, true);
  assert.deepEqual(mutations.addedRuns.map(c => c.of), [r0, r1, r2], 'each source run is copied, in order -- a real copy, never re-described');
  assert.deepEqual(contentKinds(), ['OTHER', 'CLONE', 'AFTER1']);
});

test('commandBody NEG: a run whose own Copy() fails refuses the WHOLE clone -- it never reaches the document (the clone paragraph stays unattached, even if an earlier run already copied onto it)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND };
  const { ctx, mutations } = fakeTwoSectionDoc(BOUND, { children: [fakeRun('r0'), fakeRun('r1', { copyable: false })] });
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(mutations.cloned, false, 'doc.AddElement is never reached -- the partially-built clone is never attached');
  assert.equal(mutations.deletedOriginal, false);
});

test('commandBody NEG: a NON-RUN child (hyperlink/content-control/anything this engine does not wrap as a run) among the boundary\'s own elements refuses -- nothing cloned, nothing deleted (GH #498 U2)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND };
  const hyperlink = { GetClassType: () => 'hyperlink' };
  const { ctx, mutations } = fakeTwoSectionDoc(BOUND, { children: [fakeRun('r0'), hyperlink] });
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(mutations.cloned, false);
  assert.equal(mutations.deletedOriginal, false);
});

test('commandBody NEG: GetElementsCount missing on the boundary paragraph refuses (never guesses zero children)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND };
  const { ctx, mutations, content } = fakeTwoSectionDoc(BOUND);
  delete content[1].GetElementsCount;
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(mutations.cloned, false);
  assert.equal(mutations.deletedOriginal, false);
});

test('commandBody NEG: a re-match disagreeing with the pre-dispatch boundaryText refuses -- no clone, no delete', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: 'stale text from an earlier read' };
  const body = sbr.commandBody(meta);
  const { ctx, mutations } = fakeTwoSectionDoc(BOUND); // the LIVE text disagrees with meta.boundaryText
  runCommand(ctx, body);
  assert.equal(mutations.cloned, false);
  assert.equal(mutations.deletedOriginal, false);
});

test('commandBody NEG: no paragraph carries sectionIndex === meta.sectionIndex -- no mutation', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 7, boundaryText: BOUND };
  const body = sbr.commandBody(meta);
  const { ctx, mutations } = fakeTwoSectionDoc(BOUND);
  runCommand(ctx, body);
  assert.equal(mutations.cloned, false);
  assert.equal(mutations.deletedOriginal, false);
});

// ---- GH #488 U2: the HEADING boundary -- the formatted clone (M2) -------------------------------

function fakeHeadingDoc({ withStyle = true, boundaryText = BOUND, children = [fakeRun('r0')] } = {}) {
  const sec0 = { GetPrevious: () => null };
  const sec1 = { GetPrevious: () => sec0 };
  const styleObj = { name: 'Heading 1' };
  const calls = { setStyle: [], cloned: false, deletedOriginal: false, addedRuns: [] };
  const other = { GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => 'other\r\n' };
  const boundary = withChildren({
    GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => `${boundaryText}\r\n`,
    ...(withStyle ? { GetStyle: () => styleObj } : {}),
    Delete: () => { calls.deletedOriginal = true; const i = content.indexOf(boundary); if (i !== -1) content.splice(i, 1); },
  }, children);
  const after1 = { GetClassType: () => 'paragraph', GetSection: () => sec1, GetText: () => 'after1\r\n' };
  const content = [other, boundary, after1];
  const doc = {
    GetElementsCount: () => content.length,
    GetElement: i => (i < 0 || i >= content.length ? null : content[i]),
    AddElement: (i, p) => { content.splice(i, 0, p); calls.cloned = true; },
  };
  const ctx = {
    Api: {
      GetDocument: () => doc,
      CreateParagraph: () => {
        const self = { GetClassType: () => 'paragraph', GetSection: () => sec0, SetStyle: st => { calls.setStyle.push(st); }, AddElement: el => calls.addedRuns.push(el) };
        return self;
      },
    },
  };
  return { ctx, calls, styleObj, content };
}

test('commandBody (heading): the clone gets the ORIGINAL paragraph style AND every run copied, then the original is deleted (M2 + GH #498 U2)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND, boundaryKind: 'heading' };
  const body = sbr.commandBody(meta);
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${body} })`));
  const r0 = fakeRun('r0'); const r1 = fakeRun('r1');
  const { ctx, calls, styleObj } = fakeHeadingDoc({ children: [r0, r1] });
  runCommand(ctx, body);
  assert.equal(calls.cloned, true);
  assert.equal(calls.deletedOriginal, true);
  assert.deepEqual(calls.setStyle, [styleObj]);
  assert.deepEqual(calls.addedRuns.map(c => c.of), [r0, r1]);
});

test('commandBody NEG (heading): the original style cannot be read -- refuse BEFORE any mutation (a styleless clone would lose the heading silently)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND, boundaryKind: 'heading' };
  const { ctx, calls } = fakeHeadingDoc({ withStyle: false });
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(calls.cloned, false);
  assert.equal(calls.deletedOriginal, false);
});

test('commandBody NEG (heading): a non-run child among the boundary\'s own elements refuses, even with a readable style', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND, boundaryKind: 'heading' };
  const { ctx, calls } = fakeHeadingDoc({ children: [fakeRun('r0'), { GetClassType: () => 'inlineLvlSdt' }] });
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(calls.cloned, false);
  assert.equal(calls.deletedOriginal, false);
  assert.deepEqual(calls.setStyle, [], 'the run scan runs BEFORE the style is ever read');
});

test('commandBody (plain paragraph): no style is set; every run is still copied (the v1 mechanism gains run-copy too, GH #498 U2)', () => {
  const meta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND, boundaryKind: 'paragraph' };
  const r0 = fakeRun('r0');
  const { ctx, calls } = fakeHeadingDoc({ children: [r0] });
  runCommand(ctx, sbr.commandBody(meta));
  assert.equal(calls.cloned, true);
  assert.deepEqual(calls.setStyle, []);
  assert.deepEqual(calls.addedRuns.map(c => c.of), [r0]);
});

test('lower: the heading kind travels from the resolved target into the command meta', () => {
  const op = opOf(0, 2);
  const html = `<p>${OTHER0}</p><h1>${BOUND}</h1><p>${AFTER1}</p>`;
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const obs = obsOf(html, [sec(), sec()], idx).primary;
  const r = sbr.resolve(obs, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.boundaryKind, 'heading');
  assert.equal(sbr.lower(op, r.target).meta.boundaryKind, 'heading');
});

// ---- GH #488 U5: the NUMBERED boundary (list item) -- the clone inherits the numbering --------------------------------------------------------------------------------

/** A scripted editor whose boundary paragraph is numbered. `own` / `fromStyle`: the numPr in the paragraph's own ParaPr JSON / in the style's ParaPr JSON (null = none). The clone models the
 * measured behaviour: SetNumbering(level) / SetNumPr(num, lvl) put a numPr in ITS ParaPr (takes), unless `numberingTakes` is false / `numPrTakes` is false. */
function fakeNumberedDoc({ own = { numId: 1, ilvl: 0 }, fromStyle = null, level = 'LEVEL', numberingTakes = true, numPrTakes = false, ownJson = 'ok', withSetNumbering = true, children = [fakeRun('r0')] } = {}) {
  const sec0 = { GetPrevious: () => null }; const sec1 = { GetPrevious: () => sec0 };
  const calls = { setNumbering: [], setNumPr: [], setStyle: [], deletedOriginal: false, deletedClone: false, added: false, addedRuns: [] };
  const paraPr = (np, mode) => ({ ToJSON: () => { if (mode === 'throws') throw new Error('boom'); return JSON.stringify(np ? { numPr: np } : {}); } });
  const styleObj = { name: 'List Paragraph', GetParaPr: () => paraPr(fromStyle, 'ok') };
  const other = { GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => 'other\r\n' };
  const boundary = withChildren({
    GetClassType: () => 'paragraph', GetSection: () => sec0, GetText: () => `${BOUND}\r\n`, GetStyle: () => styleObj,
    GetParaPr: () => paraPr(own, ownJson), GetNumbering: () => level,
    Delete: () => { calls.deletedOriginal = true; const i = content.indexOf(boundary); if (i !== -1) content.splice(i, 1); },
  }, children);
  const after1 = { GetClassType: () => 'paragraph', GetSection: () => sec1, GetText: () => 'after1\r\n' };
  const content = [other, boundary, after1];
  const doc = {
    GetElementsCount: () => content.length, GetElement: i => (i < 0 || i >= content.length ? null : content[i]),
    AddElement: (i, p) => { content.splice(i, 0, p); calls.added = true; },
  };
  const mkClone = () => {
    const self = { _numPr: null,
      SetStyle: st => calls.setStyle.push(st), AddElement: el => calls.addedRuns.push(el),
      GetClassType: () => 'paragraph', GetSection: () => sec0,
      GetParaPr: () => paraPr(self._numPr, 'ok'),
      Delete: () => { calls.deletedClone = true; const i = content.indexOf(self); if (i !== -1) content.splice(i, 1); },
    };
    if (withSetNumbering) self.SetNumbering = l => { calls.setNumbering.push(l); if (numberingTakes) self._numPr = { numId: 1, ilvl: 0 }; };
    self.SetNumPr = (n, lv) => { calls.setNumPr.push([n, lv]); if (numPrTakes) self._numPr = { numId: 1, ilvl: lv }; };
    return self;
  };
  return { ctx: { Api: { GetDocument: () => doc, CreateParagraph: mkClone } }, calls, content, boundary };
}
const listMeta = { family: 'section-break-remove', action: 'remove', sectionIndex: 0, boundaryText: BOUND, boundaryKind: 'list_item' };
const runList = opts => { const e = fakeNumberedDoc(opts); runCommand(e.ctx, sbr.commandBody(listMeta)); return e; };

test('commandBody (list item, DIRECT numbering): the clone gets style + every run copied + SetNumbering(original.GetNumbering()), the number is READ BACK, then the original is deleted (M3 + GH #498 U2)', () => {
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${sbr.commandBody(listMeta)} })`));
  const r0 = fakeRun('r0');
  const { calls, content, boundary } = runList({ children: [r0] });
  assert.deepEqual(calls.setNumbering, ['LEVEL']);
  assert.equal(calls.setNumPr.length, 0, 'SetNumPr is only the fallback -- not called when SetNumbering took');
  assert.equal(calls.setStyle.length, 1);
  assert.deepEqual(calls.addedRuns.map(c => c.of), [r0]);
  assert.equal(calls.added, true); assert.equal(calls.deletedOriginal, true); assert.equal(calls.deletedClone, false);
  assert.equal(content.includes(boundary), false, 'the original was deleted');
  assert.equal(content.length, 3, 'exactly one clone replaces the original');
});
test('commandBody (list item, STYLE-supplied numbering -- a numbered heading): the MEASURED shape (ParaPr has NO numPr, GetNumbering() is still an object) -> NO direct numbering on the clone (the style link carries it); the original is deleted', () => {
  const { calls } = runList({ own: null, fromStyle: { numId: 1, ilvl: 0 } });
  assert.deepEqual(calls.setNumbering, []); assert.equal(calls.setNumPr.length, 0);
  assert.equal(calls.setStyle.length, 1); assert.equal(calls.deletedOriginal, true);
});
test('commandBody (list item): a ParaPr numPr EQUAL to the style\'s own is the style\'s (a ToJSON that also reports the inherited numbering) -> no direct numbering either', () => {
  const { calls } = runList({ own: { numId: 1, ilvl: 0 }, fromStyle: { numId: 1, ilvl: 0 } });
  assert.deepEqual(calls.setNumbering, []); assert.equal(calls.setNumPr.length, 0); assert.equal(calls.deletedOriginal, true);
});
test('commandBody (list item): a paragraph numPr DIFFERENT from the style\'s (the style numbers one list, the item another) is DIRECT numbering and is carried', () => {
  const { calls } = runList({ own: { numId: 2, ilvl: 1 }, fromStyle: { numId: 1, ilvl: 0 } });
  assert.deepEqual(calls.setNumbering, ['LEVEL']);
});
test('commandBody (list item): an UNREADABLE ParaPr JSON cannot tell the source -- the numbering is carried DIRECTLY (the safe direction: the number survives either way)', () => {
  const { calls } = runList({ ownJson: 'throws' });
  assert.deepEqual(calls.setNumbering, ['LEVEL']); assert.equal(calls.deletedOriginal, true, 'the clone\'s own ParaPr reads back fine, so the number took');
});
test('commandBody (list item): SetNumbering missing or not taking -> SetNumPr(level.GetNumbering(), level index) is the fallback; its read-back decides', () => {
  const lvl = { GetNumbering: () => 'NUM', GetLevelIndex: () => 2 };
  const a = runList({ level: lvl, numberingTakes: false, numPrTakes: true });
  assert.equal(a.calls.setNumbering.length, 1); assert.deepEqual(a.calls.setNumPr, [['NUM', 2]]); assert.equal(a.calls.deletedOriginal, true);
  const b = runList({ level: lvl, withSetNumbering: false, numPrTakes: true });
  assert.equal(b.calls.setNumbering.length, 0); assert.deepEqual(b.calls.setNumPr, [['NUM', 2]]); assert.equal(b.calls.deletedOriginal, true);
});
test('commandBody NEG (list item): the number does NOT take by either call -- the clone is REMOVED again, the original stays (the document is as it was, never a numberless merge)', () => {
  const { calls, content, boundary } = runList({ numberingTakes: false, numPrTakes: false });
  assert.equal(calls.deletedClone, true); assert.equal(calls.deletedOriginal, false);
  assert.equal(content.length, 3, 'exactly the original is left');
  assert.equal(content.includes(boundary), true, 'and it is the ORIGINAL');
});
test('commandBody NEG (list item): the live paragraph gives NO numbering level -- nothing is cloned and nothing is deleted; no setter at all -- nothing is cloned either', () => {
  const a = runList({ level: null });
  assert.equal(a.calls.added, false); assert.equal(a.calls.deletedOriginal, false);
  const e = fakeNumberedDoc({});
  const cl = e.ctx.Api.CreateParagraph;
  e.ctx.Api.CreateParagraph = () => { const p = cl(); delete p.SetNumbering; delete p.SetNumPr; return p; };
  runCommand(e.ctx, sbr.commandBody(listMeta));
  assert.equal(e.calls.added, false); assert.equal(e.calls.deletedOriginal, false);
});
test('commandBody NEG (list item): the original style cannot be read -- refuse BEFORE any mutation (as for a heading)', () => {
  const e = fakeNumberedDoc({});
  const content = e.content; content[1].GetStyle = undefined;
  runCommand(e.ctx, sbr.commandBody(listMeta));
  assert.equal(e.calls.added, false); assert.equal(e.calls.deletedOriginal, false);
});
test('commandBody: the heading / plain-paragraph mechanisms are UNCHANGED by U5\'s numbering logic (no numbering call, no ParaPr read)', () => {
  const r0 = fakeRun('r0');
  const heading = fakeHeadingDoc({ children: [r0] });
  runCommand(heading.ctx, sbr.commandBody({ ...listMeta, boundaryKind: 'heading' }));
  assert.equal(heading.calls.cloned, true); assert.equal(heading.calls.deletedOriginal, true);
  assert.deepEqual(heading.calls.addedRuns.map(c => c.of), [r0]);
});

// ---- the L1 numbering check (boundaryNumberingKept / verifyPrimitive) ----

const NUM = { present: true, numId: 7, level: 0, format: { numFmt: 'decimal', lvlText: '%1.' } };
function numObs(numberingByText, html = `<p>${OTHER0}</p><ul><li>${BOUND}</li></ul><p>${AFTER1}</p>`, sections = [sec(), sec()]) {
  const idx = { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 };
  const paragraphs = Object.entries(idx).map(([text, sectionIndex]) => ({ text, sectionIndex, ...(numberingByText[text] ? { numbering: numberingByText[text] } : {}) }));
  return { primary: normalizeInventory({ html, document: { sections: sections.map((x, i) => ({ ...x, index: i })) }, paragraphs }) };
}
const after1Sec = [sec({ columnsCount: 2 })];
const beforeSecs = [sec(), sec({ columnsCount: 2 })];
const afterObs = (numbering, html = `<p>${OTHER0}</p><ul><li>${BOUND}</li></ul><p>${AFTER1}</p>`) => {
  const paragraphs = [OTHER0, BOUND, AFTER1].map(text => ({ text, sectionIndex: 0, ...(text === BOUND && numbering ? { numbering } : {}) }));
  return { primary: normalizeInventory({ html, document: { sections: after1Sec.map((x, i) => ({ ...x, index: i })) }, paragraphs }) };
};
const beforeObs = numbering => numObs({ [BOUND]: numbering }, undefined, beforeSecs);

test('verifyPrimitive (list item): the clone keeps the numbering (present, numId, level, level format) -> ok, the check is named in the evidence', () => {
  const op = opOf(0, 2);
  const r = sbr.verifyPrimitive(op, beforeObs(NUM), afterObs({ ...NUM }));
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.boundaryNumbering.checked, true); assert.equal(r.evidence.boundaryNumbering.sameId, true);
});
test('verifyPrimitive (list item) RED/NEG: a LOST number, another list (numId), another level, another level format, an unreadable number before / after, a clone that is no longer a list item or is duplicated', () => {
  const op = opOf(0, 2);
  const fails = (after, before = beforeObs(NUM), why) => { const r = sbr.verifyPrimitive(op, before, after); assert.equal(r.ok, false, why); return r.evidence.boundaryNumbering; };
  assert.equal(fails(afterObs(null), undefined, 'lost').reason, 'boundary-numbering-unreadable-after');
  assert.equal(fails(afterObs({ ...NUM, numId: 8 }), undefined, 'another list').sameId, false);
  assert.equal(fails(afterObs({ ...NUM, level: 1 }), undefined, 'another level').sameLevel, false);
  assert.equal(fails(afterObs({ ...NUM, format: { numFmt: 'bullet', lvlText: '*' } }), undefined, 'another format').sameFormat, false);
  assert.equal(fails(afterObs(NUM), beforeObs(null), 'unreadable before').reason, 'boundary-numbering-unreadable-before');
  assert.equal(fails(afterObs(NUM, `<p>${OTHER0}</p><p>${BOUND}</p><p>${AFTER1}</p>`), undefined, 'plain paragraph after').reason, 'boundary-clone-not-a-list-item-after');
  assert.equal(fails(afterObs(NUM, `<p>${OTHER0}</p><ul><li>${BOUND}</li><li>${BOUND}</li></ul><p>${AFTER1}</p>`), undefined, 'duplicated').reason, 'boundary-clone-not-unique-after');
});
test('verifyPrimitive: a heading / plain-paragraph boundary is NOT numbering-checked (unchanged behaviour)', () => {
  const op = opOf(0, 2);
  const html = `<p>${OTHER0}</p><h1>${BOUND}</h1><p>${AFTER1}</p>`;
  const r = sbr.verifyPrimitive(op, obsOf(html, beforeSecs, { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 1 }), obsOf(html, after1Sec, { [OTHER0]: 0, [BOUND]: 0, [AFTER1]: 0 }));
  assert.equal(r.ok, true, JSON.stringify(r.evidence)); assert.equal(r.evidence.boundaryNumbering, undefined);
});
