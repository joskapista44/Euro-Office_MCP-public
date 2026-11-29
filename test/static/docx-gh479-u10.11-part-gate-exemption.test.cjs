'use strict';
// GH #479 U10.11 step 2 (track mode OFF only): edit_header / edit_footer / update_table_of_contents open on a document with pending revisions -- ONLY for the
// `document-has-pending-revisions` reason, past a dispatch-BEFORE target gate whose host is the target's OWN part (the header / footer part, or the TOC's block) -- and
// carry the same in-session L3 re-proof + the post-save fresh-session verify as the other opened families.
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { PROPERTY_QUERY } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory, trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');
const M = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const tocFam = require('../../src/adapters/docx/families/table-of-contents.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { taskHasPendingRevisionExemptStep } = require('../../src/server/docx-write-tools.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const rev = (type, el, i = 0) => ({ type, author: 'A', date: 1000 + i, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });

// ---- the lists -----------------------------------------------------------------------------------------------------------------------
test('the three part intents join the exempt list (37 -> 40; 46 with the U10.10 notes) and the target-gated list (19 -> 22; 28 with the U10.10 notes); the predicate follows', () => {
  assert.deepEqual([...M.PENDING_REVISIONS_EXEMPT_PART_INTENTS].sort(), ['edit_footer', 'edit_header', 'update_table_of_contents']);
  for (const i of M.PENDING_REVISIONS_EXEMPT_PART_INTENTS) { assert.ok(M.PENDING_REVISIONS_EXEMPT_ALL_INTENTS.includes(i), i); assert.ok(M.PENDING_REVISIONS_TARGET_GATED_INTENTS.includes(i), i); }
  assert.equal(M.PENDING_REVISIONS_EXEMPT_ALL_INTENTS.length, 46);
  assert.equal(M.PENDING_REVISIONS_TARGET_GATED_INTENTS.length, 28);
  assert.equal(M.isExemptPart({ intent: 'edit_header' }), true);
  assert.equal(M.isExemptPart({ intent: 'rewrite_paragraph' }), false);
  assert.equal(taskHasPendingRevisionExemptStep({ steps: [{ intent: 'update_table_of_contents' }] }), true);
});

// ---- the driver capture (vm, fake Api) ---------------------------------------------------------------------------------------------------
const runQuery = Api => new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(Api);
const para = id => ({ GetClassType: () => 'paragraph', GetInternalId: () => id, GetText: () => '' });
const content = ids => ({ GetElementsCount: () => ids.length, GetElement: i => para(ids[i]) });
const sdt = ids => ({ GetClassType: () => 'blockLvlSdt', GetInternalId: () => 'SDT', GetContent: () => content(ids) });
const sectionOf = (h, f) => ({ GetHeader: v => (h[v] ? content(h[v]) : null), GetFooter: v => (f[v] ? content(f[v]) : null) });
const fakeApi = (elements, sections = []) => ({ GetDocument: () => ({
  GetElementsCount: () => elements.length, GetElement: i => elements[i],
  GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
  GetAllTables: () => [], GetDefaultTextPr: () => null, GetSections: () => sections, GetAllStyles: () => [],
}) });

test('driver capture (vm): the header / footer paragraph ids by section / part / variant, and the block content control paragraph ids by the control\'s top-level index', () => {
  const r = runQuery(fakeApi([para('p0'), sdt(['t1', 't2'])], [sectionOf({ default: ['h1'], even: ['h2'] }, { default: ['f1'] })]));
  assert.equal(r.error, undefined, JSON.stringify(r));
  assert.deepEqual(r.document.partContentIds, [
    { part: 'header', section: 0, variant: 'default', id: 'h1', cls: 'paragraph' }, { part: 'header', section: 0, variant: 'even', id: 'h2', cls: 'paragraph' }, { part: 'footer', section: 0, variant: 'default', id: 'f1', cls: 'paragraph' },
  ]);
  assert.deepEqual(r.document.sdtContentIds, [{ hostIndex: 1, id: 't1' }, { hostIndex: 1, id: 't2' }]);
});

test('driver capture (vm), NEG. CONTROLS: none -> empty lists; a header whose content throws leaves partContentIds ABSENT (unread), an sdt whose content throws leaves sdtContentIds ABSENT; the rest of the read survives', () => {
  const none = runQuery(fakeApi([para('p0')]));
  assert.deepEqual(none.document.partContentIds, []);
  assert.deepEqual(none.document.sdtContentIds, []);
  const badHeader = runQuery(fakeApi([para('p0')], [{ GetHeader: () => ({ GetElementsCount: () => { throw new Error('boom'); } }), GetFooter: () => null }]));
  assert.equal(badHeader.error, undefined, JSON.stringify(badHeader));
  assert.equal('partContentIds' in badHeader.document, false);
  const badSdt = runQuery(fakeApi([para('p0'), { GetClassType: () => 'blockLvlSdt', GetInternalId: () => 'S', GetContent: () => { throw new Error('boom'); } }]));
  assert.equal('sdtContentIds' in badSdt.document, false);
  assert.equal(badSdt.document.topLevelIds.length, 2);
});

// ---- the locator --------------------------------------------------------------------------------------------------------------------------
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TOC', classType: 'blockLvlSdt' }, { index: 2, id: 'pt', classType: 'paragraph' }];
const PARTS = [{ part: 'header', section: 0, variant: 'default', id: 'h1' }, { part: 'footer', section: 0, variant: 'default', id: 'f1' }];
const SDT = [{ hostIndex: 1, id: 't1' }, { hostIndex: 1, id: 't2' }];
const primaryFor = (rows, over = {}) => normalizeInventory({
  html: '<p>intro</p><p>toc entry</p><p>tail</p>',
  document: { tables: [], trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: [], drawingContentIds: [], partContentIds: PARTS, sdtContentIds: SDT, toc: { present: true, index: 1, gallery: 'Table of Contents', entryTexts: ['toc entry'] }, protection: PROT, shapes: [], charts: [], images: [], ...over },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'toc entry', engineInternalId: 'TOC' }, { text: 'tail', engineInternalId: 'pt' }],
});
const changesOf = p => trackedChangesListOf(p.document, p.blocks).changes;

test('the inventory carries both id lists (null when unread)', () => {
  const p = primaryFor([]);
  assert.equal(p.document.partContentIds.length, 2);
  assert.equal(p.document.sdtContentIds.length, 2);
  const un = primaryFor([], { partContentIds: undefined, sdtContentIds: undefined });
  assert.equal(un.document.partContentIds, null);
  assert.equal(un.document.sdtContentIds, null);
});

test('locator: a change in a header / footer paragraph gets a `partLocation` (the row\'s `object` stays null: no consumer that reads `object.blockIndex` changes); an sdt paragraph is placed on the control\'s block', () => {
  const ch = changesOf(primaryFor([rev('ParaAdd', 'h1', 0), rev('TextAdd', 'f1', 1), rev('ParaPr', 't2', 2)]));
  assert.deepEqual(ch[0].partLocation, { part: 'header', section: 0, variant: 'default' });
  assert.equal(ch[0].object, null);
  assert.deepEqual(ch[1].partLocation, { part: 'footer', section: 0, variant: 'default' });
  assert.equal(ch[2].object && ch[2].object.blockIndex, 1);
  assert.equal(ch[2].partLocation, undefined);
});

test('locator, NEG. CONTROLS: an unknown id, an id two parts carry, a document whose lists were not read -> all stay UNPLACED, no partLocation', () => {
  assert.equal(changesOf(primaryFor([rev('ParaAdd', 'nowhere')]))[0].partLocation, undefined);
  const dup = changesOf(primaryFor([rev('ParaAdd', 'd')], { partContentIds: [{ part: 'header', section: 0, variant: 'default', id: 'd' }, { part: 'footer', section: 0, variant: 'default', id: 'd' }] }));
  assert.equal(dup[0].partLocation, undefined);
  const unread = changesOf(primaryFor([rev('ParaAdd', 'h1')], { partContentIds: undefined }));
  assert.equal(unread[0].partLocation, undefined);
  assert.equal(unread[0].object, null);
  const sdtDup = changesOf(primaryFor([rev('ParaPr', 'x')], { sdtContentIds: [{ hostIndex: 1, id: 'x' }, { hostIndex: 2, id: 'x' }] }));
  assert.equal(sdtDup[0].object, null);
});

// ---- the gate -------------------------------------------------------------------------------------------------------------------------------
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const HEADER_OP = () => opOf({ intent: 'edit_header', section: { index: 0, of: 1 }, text: 'new header' });
const FOOTER_OP = () => opOf({ intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'new footer' });
const TOC_OP = () => opOf({ intent: 'update_table_of_contents' });

test('the gate: a pending change in the target\'s OWN header part refuses (target-in-pending-change); one in ANOTHER part, or in the body, does NOT block', () => {
  const op = HEADER_OP();
  const inHeader = M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'h1')]), op, [], M.partHostsOf(op));
  assert.equal(inHeader.state, 'FAIL_CLOSED');
  assert.equal(inHeader.evidence.reason, 'target-in-pending-change');
  assert.deepEqual(inHeader.evidence.partLocation, { part: 'header', section: 0, variant: 'default' });
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'f1')]), op, [], M.partHostsOf(op)), null, 'a footer revision does not block a header write');
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('TextAdd', 'pi')]), op, [], M.partHostsOf(op)), null, 'a body revision does not block a header write');
  const fop = FOOTER_OP();
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'f1')]), fop, [], M.partHostsOf(fop)).evidence.reason, 'target-in-pending-change');
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'h1')]), fop, [], M.partHostsOf(fop)), null);
});

test('the gate, NEG. CONTROLS: an UNPLACED change still refuses (location unproven); a different variant / section of the same kind is not the target', () => {
  const op = HEADER_OP();
  const un = M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'h1'), rev('ParaAdd', 'nowhere', 1)]), op, [], M.partHostsOf(op));
  assert.equal(un.evidence.reason, 'target-in-pending-change', 'a hit wins over an unplaced one');
  const unOnly = M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'nowhere')]), op, [], M.partHostsOf(op));
  assert.equal(unOnly.evidence.reason, 'pending-revision-location-unproven');
  const evenOnly = M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'e1')], { partContentIds: [{ part: 'header', section: 0, variant: 'even', id: 'e1' }] }), op, [], M.partHostsOf(op));
  assert.equal(evenOnly, null, 'the even-variant header is another part');
});

test('the gate, TOC: the host is the TOC control\'s block; a change inside it refuses, one elsewhere does not; a document with no identifiable TOC has no host', () => {
  const op = TOC_OP();
  const hosts = M.tocHostBlocks(primaryFor([]));
  assert.deepEqual(hosts, [1]);
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('ParaPr', 't1')]), op, hosts).evidence.reason, 'target-in-pending-change');
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('TextAdd', 'pt')]), op, hosts), null);
  assert.deepEqual(M.tocHostBlocks(primaryFor([], { toc: null })), []);
});

// ---- through the families + the adapter -------------------------------------------------------------------------------------------------------
const run = o => o;
const DEFAULT_RUN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Calibri', fontSize: 11 };
const headerPara = t => ({ text: t, format: { alignment: 'left' }, runs: [{ text: t, ...DEFAULT_RUN }], inline: [] });
const SECTIONS = [{ header: { default: { paragraphs: 1, paras: [headerPara('old header')], simple: true, tables: [], withTables: false }, even: null, title: null }, footer: { default: null, even: null, title: null }, titlePage: false, evenAndOdd: false }];
const hfPrimary = (rows, over = {}) => primaryFor(rows, { sections: SECTIONS, defaultText: { fontFamily: 'Calibri', fontSize: 11 }, ...over });

test('edit_header classify (the family): APPLY on a clean target of a revised document; target-in-pending-change when the revision is in the header; unchanged on a document without revisions', () => {
  const op = HEADER_OP();
  const clean = hf.classify(hfPrimary([rev('TextAdd', 'pi')]), op);
  assert.equal(clean.state, 'APPLY', JSON.stringify(clean.evidence));
  const inHeader = hf.classify(hfPrimary([rev('ParaAdd', 'h1')]), op);
  assert.equal(inHeader.state, 'FAIL_CLOSED');
  assert.equal(inHeader.evidence.reason, 'target-in-pending-change');
  const norev = hf.classify(hfPrimary([]), op);
  assert.equal(norev.state, 'APPLY');
});

test('through the adapter: the pending-revisions refusal opens for the three intents; track mode ON still refuses; an unplaced revision still refuses', () => {
  const trackOn = hfPrimary([rev('TextAdd', 'pi')], { trackChanges: { trackModeOn: true, pendingRevisionCount: 1, allChanges: [rev('TextAdd', 'pi')] } });
  // GH #479 U12.2b opened edit_header (the whole-part single-text shape) under track mode ON; edit_footer (the same family) and every other part intent keep the refusal
  const r = docxAdapter.classifyOperation(trackOn, HEADER_OP());
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  const rf = docxAdapter.classifyOperation(trackOn, FOOTER_OP());
  assert.equal(rf.state, 'FAIL_CLOSED');
  assert.equal(rf.evidence.reason, 'document-track-changes-on-unsupported');
  const rt = docxAdapter.classifyOperation(trackOn, TOC_OP());
  assert.equal(rt.state, 'FAIL_CLOSED');
  assert.equal(rt.evidence.reason, 'document-track-changes-on-unsupported');
  const open = docxAdapter.classifyOperation(hfPrimary([rev('TextAdd', 'pi')]), HEADER_OP());
  assert.equal(open.state, 'APPLY', JSON.stringify(open.evidence));
  const blocked = docxAdapter.classifyOperation(hfPrimary([rev('ParaAdd', 'h1')]), HEADER_OP());
  assert.equal(blocked.evidence.reason, 'target-in-pending-change');
  const unproven = docxAdapter.classifyOperation(hfPrimary([rev('ParaAdd', 'nowhere')]), HEADER_OP());
  assert.equal(unproven.evidence.reason, 'pending-revision-location-unproven');
  const toc = docxAdapter.classifyOperation(primaryFor([rev('TextAdd', 'pt')]), TOC_OP());
  assert.equal(toc.state, 'APPLY', JSON.stringify(toc.evidence));
  const tocBlocked = docxAdapter.classifyOperation(primaryFor([rev('ParaPr', 't1')]), TOC_OP());
  assert.equal(tocBlocked.evidence.reason, 'target-in-pending-change');
  const tocOn = docxAdapter.classifyOperation(primaryFor([rev('TextAdd', 'pt')], { trackChanges: { trackModeOn: true, pendingRevisionCount: 1, allChanges: [rev('TextAdd', 'pt')] } }), TOC_OP());
  assert.equal(tocOn.evidence.reason, 'document-track-changes-on-unsupported');
});

// ---- the in-session L3 re-proof ---------------------------------------------------------------------------------------------------------------
test('the TOC primitive verification carries the pending-revision re-proof: an unchanged set passes and records the signatures for the fresh-session check; a CHANGED set fails', () => {
  const op = TOC_OP();
  const before = { primary: primaryFor([rev('TextAdd', 'pt', 0), rev('TextAdd', 'pi', 1)]) };
  const same = M.withPendingRevisionPreservation({ ok: true, evidence: {} }, before, { primary: primaryFor([rev('TextAdd', 'pt', 0), rev('TextAdd', 'pi', 1)]) });
  assert.equal(same.ok, true);
  assert.equal(same.evidence.pendingRevisionPreservation.beforeSignatures.length, 2);
  const lost = M.withPendingRevisionPreservation({ ok: true, evidence: {} }, before, { primary: primaryFor([rev('TextAdd', 'pt', 0)]) });
  assert.equal(lost.ok, false);
  assert.ok(op);
});

test('the fresh-session verify also reads the PRIMITIVE verification entries (the TOC family has no separate preservation layer)', async () => {
  const { runPendingRevisionFreshSessionVerify } = require('../../src/server/docx-write-tools.cjs');
  const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
  const { createSessionGate } = require('../../src/server/session-gate.cjs');
  const { revisionSignatureOf } = M;
  const r0 = { type: 'TextAdd', author: 'A', authorSeq: 0, date: 1795011506000, reviewedElement: 'e0', value: 'v0' };
  const sig = revisionSignatureOf({ type: 'insertion', author: 'A', date: r0.date, value: 'v0' });
  const final = { execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }], preservationVerification: [], primitiveVerification: [{ evidence: { operationId: 's0', evidence: { pendingRevisionPreservation: { reason: 'pending-revisions-unchanged-by-signature', beforeCount: 1, afterCount: 1, beforeSignatures: [sig] } } } }] } };
  const out = await runPendingRevisionFreshSessionVerify({ v: { fileId: '1', task: { steps: [{ intent: 'update_table_of_contents' }] } }, r: { persistence: { state: 'FORCESAVE_CONFIRMED' }, operations: [{ id: 's0', status: 'APPLIED' }] }, final, preKey: 'k0',
    configSource: { getEditorConfig: async () => ({ document: { key: 'k1' } }) }, createDriver: () => createFakeDocxDriver(createStore([{ text: 'Only paragraph.', props: {} }]), { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, allChanges: [r0] } }), loadPlaywright: undefined, gate: createSessionGate(), keyRotation: { timeoutMs: 0, pollMs: 0, wait: async () => {} } });
  assert.notEqual(out, null, 'a primitive-layer measurement is a target for the fresh-session check');
  assert.equal(out.status, 'VERIFIED', JSON.stringify(out));
});
