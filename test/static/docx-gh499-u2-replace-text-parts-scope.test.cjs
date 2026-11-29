'use strict';

/**
 * GH #499 U2 (offline): replace_text scope in a header / footer / footnote / endnote -- plan, schema, the observation-level classify of the part units,
 * the engine script (the RUN technique, LIVE-proven by the probe round 2) against a recording fake, and the verification.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/replace-text.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const T = 'old';
const par = (text, inline = []) => ({ text, format: {}, runs: [], inline });
const part = (...paras) => ({ paragraphs: paras.length, simple: true, paras: paras.map(p => (typeof p === 'string' ? par(p) : p)), tables: [], withTables: false });
const empty = () => ({ default: null, even: null, title: null });
const section = (index, header, footer) => ({ index, header: { ...empty(), ...(header || {}) }, footer: { ...empty(), ...(footer || {}) } });
const chain = (...paragraphs) => ({ paragraphs, complete: true, stop: 'end' });
const doc = (extra = {}) => ({
  blocks: [{ kind: 'paragraph', text: 'body old', noteRefs: { footnote: 0, endnote: 0 } }],
  document: {
    trackChanges: { pendingRevisionCount: 0, allChanges: [] },
    sections: [section(0, { default: part('head old and old', 'head plain'), title: part('first old') }, { default: part('foot old') })],
    footnotes: ['fn old here old', 'fn two'], footnoteChains: [chain('fn old here old'), chain('fn two')],
    endnotes: ['en old'], endnoteChains: [chain('en old')],
    ...extra,
  },
});
const OP = { id: 's0', intent: 'replace_text', find: T, replace: 'NEW', occurrence: 'all', preservationMode: 'PRIMITIVE_INTEGRAL' };
const op = (scope, extra = {}) => ({ ...OP, scope, ...extra });
const why = (primary, scope, extra) => { const r = fam.classify(primary, op(scope, extra)); return [r.state, r.evidence.reason, r.evidence.ambiguity]; };
const HDR = { header: { section: { index: 0, of: 1 } } };

test('plan: the four part shapes pass through; malformed ones are refused named', () => {
  for (const scope of [HDR, { footer: { section: { index: 0, of: 1 } } }, { header: { section: { index: 0, of: 2 }, variant: 'title' } }, { footer: { section: { index: 1, of: 2 }, variant: 'even' } }, { footnote: { text: 'fn old here old' } }, { endnote: { text: 'en old' } }]) {
    const r = fam.plan({ intent: 'replace_text', find: T, replace: 'NEW', scope }, 0);
    assert.equal(r.ok, true, JSON.stringify(scope)); assert.deepEqual(r.operation.scope, scope);
  }
  for (const scope of [{ header: {} }, { header: { section: { index: 0 } } }, { header: { section: { index: -1, of: 1 } } }, { header: { section: { index: 0, of: 0 } } }, { header: { section: { index: 0, of: 1 }, variant: 'default' } },
    { header: { section: { index: 0, of: 1 }, extra: 1 } }, { footer: 'x' }, { footnote: {} }, { footnote: { text: ' ' } }, { footnote: { text: 'a', extra: 1 } }, { endnote: { text: 5 } }, { header: HDR.header, footer: HDR.header }]) {
    const r = fam.plan({ intent: 'replace_text', find: T, replace: 'NEW', scope }, 0);
    assert.equal(r.ok, false, JSON.stringify(scope)); assert.match(r.detail, /scope/);
  }
});

test('schema: the part shapes validate (and a malformed one does not) pre-dispatch', () => {
  const problem = scope => check(D.DOCX_STEP_SCHEMAS_ALL.replace_text, { intent: 'replace_text', find: T, replace: 'NEW', scope }, 'step');
  for (const scope of [HDR, { footer: { section: { index: 0, of: 1 }, variant: 'even' } }, { footnote: { text: 'x' } }, { endnote: { text: 'x' } }]) assert.equal(problem(scope), null, JSON.stringify(scope));
  for (const scope of [{ header: {} }, { header: { section: { index: 0 } } }, { header: { section: { index: 0, of: 1 }, variant: 'default' } }, { footnote: { text: '' } }, { footnote: { text: 'x', y: 1 } }, { header: HDR.header, footnote: { text: 'x' } }]) assert.notEqual(problem(scope), null, JSON.stringify(scope));
});

test('classify: the part units are counted INSIDE the part (APPLY, the body / other parts holding the token are not counted)', () => {
  const r = fam.classify(doc(), op(HDR));
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.totalOccurrences, 2);                     // 'head old and old' only -- the body, the footer, the title part and the notes also hold the token
  assert.deepEqual(r.evidence.targets.map(t => ({ unitIndex: t.unitIndex, offset: t.offset })), [{ unitIndex: 0, offset: 5 }, { unitIndex: 0, offset: 13 }]);
  assert.equal(fam.classify(doc(), op({ header: { section: { index: 0, of: 1 }, variant: 'title' } })).evidence.totalOccurrences, 1);
  assert.equal(fam.classify(doc(), op({ footer: { section: { index: 0, of: 1 } } })).evidence.totalOccurrences, 1);
  assert.equal(fam.classify(doc(), op({ footnote: { text: 'fn old here old' } })).evidence.totalOccurrences, 2);
  assert.equal(fam.classify(doc(), op({ endnote: { text: 'en old' } })).evidence.totalOccurrences, 1);
  assert.equal(fam.classify(doc(), op(HDR, { occurrence: 2 })).evidence.targets[0].offset, 13);      // the 2nd occurrence INSIDE the part
  // resolve: the part target carries the locator + the per-paragraph vector the engine script compares BEFORE writing
  assert.deepEqual(fam.resolve(doc(), null, { operation: op(HDR) }).target, { kind: 'part-scope', part: { kind: 'header', section: { index: 0, of: 1 }, variant: 'default' }, expectedCounts: [2, 0] });
  assert.deepEqual(fam.resolve(doc(), null, { operation: op({ footnote: { text: 'fn old here old' } }) }).target, { kind: 'part-scope', part: { kind: 'footnote', text: 'fn old here old' }, expectedCounts: [2] });
  assert.equal(fam.resolve(doc(), null, { operation: op({ header: { section: { index: 0, of: 1 }, variant: 'even' } }) }).ok, false);
});

test('classify RED: unresolvable / unreadable / unsupported parts are NAMED refusals, before any dispatch', () => {
  assert.deepEqual(why(doc(), { header: { section: { index: 0, of: 2 } } }), ['FAIL_CLOSED', 'replace-text-scope-section-count-differs', undefined]);
  assert.deepEqual(why(doc(), { header: { section: { index: 3, of: 1 } } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why(doc(), { header: { section: { index: 0, of: 1 }, variant: 'even' } }), ['FAIL_CLOSED', 'replace-text-scope-part-missing', undefined]);
  assert.deepEqual(why(doc(), { footer: { section: { index: 0, of: 1 }, variant: 'title' } }), ['FAIL_CLOSED', 'replace-text-scope-part-missing', undefined]);
  assert.deepEqual(why(doc({ sections: null }), HDR), ['FAIL_CLOSED', 'replace-text-scope-parts-unreadable', undefined]);
  assert.deepEqual(why(doc(), { footnote: { text: 'no such note' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why(doc({ footnotes: ['same', 'same'], footnoteChains: [chain('same'), chain('same')] }), { footnote: { text: 'same' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'AMBIGUOUS']);
  assert.deepEqual(why(doc({ footnoteChains: null }), { footnote: { text: 'fn two' } }), ['FAIL_CLOSED', 'replace-text-scope-parts-unreadable', undefined]);
  assert.deepEqual(why(doc({ footnoteChains: [chain('fn old here old', 'second'), chain('fn two')] }), { footnote: { text: 'fn old here old' } }), ['FAIL_CLOSED', 'replace-text-note-multi-paragraph-unsupported', undefined]);
  assert.deepEqual(why(doc({ endnoteChains: [{ paragraphs: ['en old'], complete: false, stop: 'x' }] }), { endnote: { text: 'en old' } }), ['FAIL_CLOSED', 'replace-text-note-chain-unreadable', undefined]);
  assert.deepEqual(why(doc(), HDR, { find: 'zzz' }), ['FAIL_CLOSED', 'replace-text-not-found-in-scope', undefined]);
  assert.deepEqual(why(doc(), { footer: { section: { index: 0, of: 1 } } }, { find: 'head' }), ['FAIL_CLOSED', 'replace-text-not-found-in-scope', undefined]);   // present in the HEADER, not in the footer
  assert.equal(fam.classify(doc(), op(HDR, { occurrence: 3 })).evidence.reason, 'replace-text-occurrence-exceeds-count');
});

test('classify RED: a part with a field / an image / a table, or an unread paragraph, is refused (the engine would have to guess)', () => {
  const withField = doc(); withField.document.sections[0].header.default = part(par('page old', ['pgNum']));
  assert.deepEqual(why(withField, HDR), ['FAIL_CLOSED', 'replace-text-part-paragraph-not-plain', undefined]);
  const unread = doc(); unread.document.sections[0].header.default = part(par('x old', null));
  assert.deepEqual(why(unread, HDR), ['FAIL_CLOSED', 'replace-text-part-paragraph-unobservable', undefined]);
  const tabled = doc(); tabled.document.sections[0].header.default = { ...part('t old'), withTables: true, tables: [{ at: 1, rows: [['a']] }] };
  assert.deepEqual(why(tabled, HDR), ['FAIL_CLOSED', 'replace-text-part-tables-unsupported', undefined]);
});

test('body scope and no scope are untouched by the part code (the U1 behaviour)', () => {
  assert.equal(fam.classify(doc(), { ...OP }).state, 'APPLY');
  assert.equal(fam.classify(doc(), op({ paragraph: { text: 'body old' } })).state, 'APPLY');
});

// ---- the engine script (RUN technique) against a recording fake -----------------------------------------------------

const vm = require('node:vm');
const run = t => { const st = { t, cleared: 0, added: 0 }; return { st, GetClassType: () => 'run', GetText: () => st.t, ClearContent() { st.cleared += 1; st.t = ''; return true; }, AddText(x) { st.added += 1; st.t += x; return true; } }; };
const paraOf = runs => ({ GetClassType: () => 'paragraph', GetText: () => runs.map(r => r.st.t).join(''), GetElementsCount: () => runs.length, GetElement: j => runs[j], GetNext: () => null });
const hdrApi = (paras, sections = 1) => ({ GetSections: () => Array.from({ length: sections }, () => ({ GetHeader: () => ({ GetElementsCount: () => paras.length, GetElement: i => paras[i] }), GetFooter: () => null })) });
const noteApi = (firsts, endFirsts = []) => ({ GetFootnotesFirstParagraphs: () => firsts, GetEndNotesFirstParagraphs: () => endFirsts });
const exec = (api, find, replace, occurrence, part, expected) => vm.runInNewContext(`(function(){${fam.commandBodyPart(find, replace, occurrence, part, expected)}})()`, { Api: { GetDocument: () => api } });
const H = { kind: 'header', section: { index: 0, of: 1 }, variant: 'default' };

test('engine: lower() on a part target produces the part script; it compiles', () => {
  const r = fam.resolve(doc(), null, { operation: op(HDR) });
  const l = fam.lower(op(HDR), r.target);
  assert.equal(l.kind, 'callCommand'); new vm.Script(`(function(){${l.body}})`);
  assert.equal(fam.lower(op({ table: 1 }), { kind: 'document-body-scope' }).body.includes('GetSections'), false);
});

test('engine header: every token in its run replaced IN PLACE (ClearContent + AddText once per run), the other runs untouched', () => {
  const r1 = run('head old and '); const r2 = run('old end'); const r3 = run('plain');
  const out = exec(hdrApi([paraOf([r1, r2, r3])]), 'old', 'NEW', 'all', H, [2]);
  assert.equal(out.ok, true); assert.equal(out.stage, 'DONE');
  assert.deepEqual([r1.st.t, r2.st.t, r3.st.t], ['head NEW and ', 'NEW end', 'plain']);
  assert.deepEqual([r1.st.cleared, r1.st.added, r3.st.cleared], [1, 1, 0]);
});

test('engine: occurrence N replaces ONLY that occurrence (inside a run holding two)', () => {
  const r1 = run('a old b old c');
  assert.equal(exec(hdrApi([paraOf([r1])]), 'old', 'NEW', 2, H, [2]).ok, true);
  assert.equal(r1.st.t, 'a old b NEW c');
  const r2 = run('x old y'); const r3 = run('old z');
  assert.equal(exec(hdrApi([paraOf([r2, r3])]), 'old', 'NEW', 2, H, [2]).ok, true);
  assert.deepEqual([r2.st.t, r3.st.t], ['x old y', 'NEW z']);
});

test('engine note: the reference mark run (index 0) is never scanned or touched; the content run is replaced', () => {
  const mark2 = run(' '); const body2 = run('fn old here');
  const out2 = exec(noteApi([paraOf([mark2, body2])]), 'old', 'NEW', 'all', { kind: 'footnote', text: 'fn old here' }, [1]);
  assert.equal(out2.ok, true); assert.deepEqual([mark2.st.t, body2.st.t, mark2.st.cleared], [' ', 'fn NEW here', 0]);
  // a token that sits in the MARK run itself is never replaced: the whole-paragraph count sees it, the scan (from run 1) does not -> refused, mark untouched
  const tm = run('old '); const tb = run('fn old');
  const tmOut = exec(noteApi([paraOf([tm, tb])]), 'old', 'NEW', 'all', { kind: 'footnote', text: 'old fn old' }, [1]);
  assert.equal(tmOut.reason, 'replace-text-part-match-spans-runs'); assert.deepEqual([tm.st.t, tb.st.t, tm.st.cleared, tb.st.cleared], ['old ', 'fn old', 0, 0]);
  const endMark = run(' '); const endBody = run('en old');
  assert.equal(exec(noteApi([], [paraOf([endMark, endBody])]), 'old', 'NEW', 'all', { kind: 'endnote', text: 'en old' }, [1]).ok, true);
  assert.equal(endBody.st.t, 'en NEW');
});

test('engine RED, BEFORE any write: a count mismatch, a match spanning two runs, a field, a tab, a missing/ambiguous part, a count change -> named, nothing written', () => {
  const written = rs => rs.some(r => r.st.cleared > 0 || r.st.added > 0);
  const a = run('x old'); assert.equal(exec(hdrApi([paraOf([a])]), 'old', 'NEW', 'all', H, [2]).reason, 'replace-text-traversal-mismatch'); assert.equal(written([a]), false);
  const s1 = run('x ol'); const s2 = run('d y'); const so = exec(hdrApi([paraOf([s1, s2])]), 'old', 'NEW', 'all', H, [0]);   // the observation also sees none inside a run
  assert.equal(so.reason, 'replace-text-not-found-in-scope');
  const sp1 = run('x old'); const sp2 = run('x ol'); const sp3 = run('d');                                                  // one inside a run + one spanning: whole 2, in-runs 1
  const spanOut = exec(hdrApi([paraOf([sp1, sp2, sp3])]), 'old', 'NEW', 'all', H, [1]);
  assert.equal(spanOut.reason, 'replace-text-part-match-spans-runs'); assert.equal(written([sp1, sp2, sp3]), false);
  const tab = run('x\told'); assert.equal(exec(hdrApi([paraOf([tab])]), 'old', 'NEW', 'all', H, [1]).reason, 'replace-text-part-run-has-control-char'); assert.equal(written([tab]), false);
  const f1 = run('x old'); const field = { GetClassType: () => 'field', GetText: () => '' };
  const fp = { GetClassType: () => 'paragraph', GetText: () => 'x old', GetElementsCount: () => 2, GetElement: j => [f1, field][j], GetNext: () => null };
  assert.equal(exec(hdrApi([fp]), 'old', 'NEW', 'all', H, [1]).reason, 'replace-text-part-paragraph-not-plain'); assert.equal(written([f1]), false);
  assert.equal(exec(hdrApi([paraOf([run('old')])], 2), 'old', 'NEW', 'all', H, [1]).reason, 'replace-text-scope-section-count-differs');
  assert.equal(exec({ GetSections: () => [{ GetHeader: () => null, GetFooter: () => null }] }, 'old', 'NEW', 'all', H, [1]).reason, 'replace-text-scope-part-missing');
  assert.equal(exec(noteApi([paraOf([run(' '), run('same')]), paraOf([run(' '), run('same')])]), 'old', 'NEW', 'all', { kind: 'footnote', text: 'same' }, [0]).reason, 'replace-text-scope-unresolved');
  const multi = paraOf([run(' '), run('n old')]); multi.GetNext = () => ({});
  assert.equal(exec(noteApi([multi]), 'old', 'NEW', 'all', { kind: 'footnote', text: 'n old' }, [1]).reason, 'replace-text-note-multi-paragraph-unsupported');
  assert.equal(exec(hdrApi([paraOf([run('old')])]), 'old', 'NEW', 3, H, [1]).reason, 'replace-text-occurrence-exceeds-count');
});

test('engine: a write whose read-back differs is reported (ok false, partial-failure), never silently passed', () => {
  const stubborn = run('a old'); stubborn.AddText = () => true;                  // AddText does nothing: the run stays empty
  const out = exec(hdrApi([paraOf([stubborn])]), 'old', 'NEW', 'all', H, [1]);
  assert.equal(out.ok, false); assert.equal(out.reason, 'replace-text-partial-failure'); assert.equal(out.results[0].reason, 'replace-text-part-run-write-readback-differs');
});

// ---- verification ---------------------------------------------------------------------------------------------------

const clone = o => JSON.parse(JSON.stringify(o));
test('verify: only the targeted part changed; a change ANYWHERE else (body, another part, the notes) is a mismatch', () => {
  const o = op(HDR);
  const b = doc();
  const good = clone(b); good.document.sections[0].header.default = part('head NEW and NEW', 'head plain');
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: good }).ok, true);
  const bodyLeak = clone(good); bodyLeak.blocks[0].text = 'body NEW';
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: bodyLeak }).ok, false);
  const footerLeak = clone(good); footerLeak.document.sections[0].footer.default = part('foot NEW');
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: footerLeak }).evidence.mismatches[0].reason, 'untouched-part-changed');
  const noteLeak = clone(good); noteLeak.document.footnoteChains[0] = chain('fn NEW here old');
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: noteLeak }).ok, false);
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: clone(b) }).ok, false);                           // nothing changed
  const o2 = op(HDR, { occurrence: 2 });
  const second = clone(b); second.document.sections[0].header.default = part('head old and NEW', 'head plain');
  assert.equal(fam.verifyPrimitive(o2, { primary: b }, { primary: second }).ok, true);
  assert.equal(fam.verifyPrimitive(o2, { primary: b }, { primary: good }).ok, false);                              // both replaced although only the 2nd was asked
});

test('verify: a footnote / endnote scope -- the note changed, the other note, the other kind and every part unchanged', () => {
  const b = doc();
  const o = op({ footnote: { text: 'fn old here old' } });
  const good = clone(b); good.document.footnoteChains[0] = chain('fn NEW here NEW'); good.document.footnotes[0] = 'fn NEW here NEW';
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: good }).ok, true);
  const otherNote = clone(good); otherNote.document.footnoteChains[1] = chain('fn two NEW');
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: otherNote }).ok, false);
  const endLeak = clone(good); endLeak.document.endnoteChains[0] = chain('en NEW');
  assert.equal(fam.verifyPrimitive(o, { primary: b }, { primary: endLeak }).ok, false);
  const oe = op({ endnote: { text: 'en old' } });
  const goodEnd = clone(b); goodEnd.document.endnoteChains[0] = chain('en NEW'); goodEnd.document.endnotes[0] = 'en NEW';
  assert.equal(fam.verifyPrimitive(oe, { primary: b }, { primary: goodEnd }).ok, true);
});

test('wholeTaskChecks: a replacement that exists only inside a part (a header, a note) is present', () => {
  const afterHdr = doc(); afterHdr.document.sections[0].header.default = part('head NEW and NEW');
  assert.equal(fam.wholeTaskChecks(op(HDR), { primary: afterHdr }).every(c => c.ok), true);
  const afterNote = doc(); afterNote.document.footnoteChains[0] = chain('fn NEW');
  assert.equal(fam.wholeTaskChecks(op({ footnote: { text: 'x' } }), { primary: afterNote }).every(c => c.ok), true);
  assert.equal(fam.wholeTaskChecks(op(HDR), { primary: doc() }).every(c => c.ok), false);
});
