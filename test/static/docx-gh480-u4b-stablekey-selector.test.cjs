'use strict';
/**
 * GH #480 U4b (parent #467, tracker #370, owner-GO): `accept_change`/
 * `reject_change` gain a SECOND selector shape, `{ stableKey }`, alongside the existing
 * `{ identifier }` -- the only path that can ever target a table-cell/list-item change (its own
 * #469 `identifier` is always null, GH #480 U2 B/U3). This file tests the FAMILY side only
 * (plan/classify/resolve/preDispatchCheck/verifyPrimitive/wholeTaskChecks, offline, the SAME
 * fixture convention docx-gh480-u2b-table-cell-stable-key.test.cjs already uses) -- the adapter-
 * level wiring (observationRequestFor/enrichObservation) and the core/execution/executor.cjs
 * additive ctx.enrichment forwarding are tested separately
 * (docx-gh480-u4b-enrichment-scope.test.cjs, docx-adapter-boundary.test.cjs's own existing gate).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-changes-accept.cjs');
const { normalizeInventory, trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const GRID = [['A1', 'B1']];
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
const LIVE_DATE_SAME_SECOND = 1794422726500; // same second as '2026-11-11T18:45:26.123Z'
const rev = (type, el, i, date) => ({ type, author: 'A', date: date === undefined ? LIVE_DATE_SAME_SECOND : date, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TBL', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }];
const CELLS = [{ tableIndex: 0, row: 0, col: 0, id: 'c00' }, { tableIndex: 0, row: 0, col: 1, id: 'c01' }];

/** a primary carrying ONE table-cell change (c00), with `internalGate` for classify()'s runtime
 * check -- the stored revisions are attached SEPARATELY (as `enrichment`, via ctx), never baked
 * directly into the primary this helper returns, mirroring how adapter.cjs's enrichObservation
 * actually delivers them (additive, never merged by the caller of observeFresh itself). */
const primaryFor = rows => normalizeInventory({
  html: `<p>intro</p>${htmlOf(GRID)}<p>tail</p>`,
  document: { tables: [{ rows: GRID.map(r => r.map(cell)), gridCalc: null, format: {} }], trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: CELLS, protection: PROT, shapes: [], charts: [], images: [] },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const withGate = (primary, internalGate) => ({ ...primary, internalGate });
// [tableOrdinal][row][col] = revisions[] -- ONE table, ONE row, TWO cols (col0 gets `entry`, col1 empty).
const storedRevisionsFor00 = entry => [[[[entry], []]]];

function stableKeyOf(primary, ctx, row) {
  const enriched = fam.primaryWithEnrichment(primary, ctx);
  const list = trackedChangesListOf(enriched.document, enriched.blocks);
  const hit = list.changes.find(c => c.type === row.type && c.value === row.value && c.date === row.date);
  assert.ok(hit && hit.stableKey, `stableKey for ${JSON.stringify(row)}`);
  return hit.stableKey;
}

test('plan: a valid { stableKey } selector is accepted, the SAME shape as { identifier }', () => {
  const r = fam.plan({ intent: 'accept_change', selector: { stableKey: 'abc123' } }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation.selector, { stableKey: 'abc123' });
});

test('plan: rejects BOTH keys at once, and neither key -- exactly one is required', () => {
  for (const sel of [{ identifier: 'x', stableKey: 'y' }, {}, { stableKey: '' }, { stableKey: 5 }]) {
    const r = fam.plan({ intent: 'accept_change', selector: sel }, 0);
    assert.equal(r.ok, false, JSON.stringify(sel));
  }
});

test('changeTargetByStableKey: resolves the ONE cell row carrying a matching stableKey, 0/2+ refuse named (the SAME reasons changeTarget uses)', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  const enriched = fam.primaryWithEnrichment(primary, { enrichment: { storedTableCellRevisions: stored } });
  const key = stableKeyOf(primary, { enrichment: { storedTableCellRevisions: stored } }, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const ok = fam.changeTargetByStableKey(enriched, key);
  assert.equal(ok.ok, true);
  assert.equal(ok.row.value, 'v2');
  assert.equal(fam.changeTargetByStableKey(enriched, 'bogus-does-not-exist').reason, 'accept-change-target-not-found');
});

test('primaryWithEnrichment: absent/malformed ctx.enrichment returns the SAME primary object untouched (never a guess, never a mutation)', () => {
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  assert.equal(fam.primaryWithEnrichment(primary, {}), primary);
  assert.equal(fam.primaryWithEnrichment(primary, { enrichment: null }), primary);
  assert.equal(fam.primaryWithEnrichment(primary, undefined), primary);
});

test('classify: a stableKey selector resolves and APPLYs end to end (ctx.enrichment carrying storedTableCellRevisions, the SAME shape adapter.cjs\'s enrichObservation produces)', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = withGate(primaryFor([rev('TextAdd', 'c00', 2)]), { revisionAcceptBridge: true });
  const ctx = { enrichment: { storedTableCellRevisions: stored } };
  const key = stableKeyOf(primary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const r = fam.classify(primary, { intent: 'accept_change', selector: { stableKey: key } }, ctx);
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
  assert.equal(r.evidence.stableKey, key);
  assert.equal(r.evidence.type, 'insertion');
  assert.equal(r.evidence.author, 'A');
});

test('classify: a stableKey selector WITHOUT any ctx.enrichment (the caller forgot, or the merge never ran) refuses named -- never falls back to identifier, never guesses', () => {
  const primary = withGate(primaryFor([rev('TextAdd', 'c00', 2)]), { revisionAcceptBridge: true });
  const r = fam.classify(primary, { intent: 'accept_change', selector: { stableKey: 'whatever' } }, {});
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'accept-change-target-not-found');
});

test('classify: the runtime gate still runs FIRST for a stableKey selector too, the SAME as identifier (0 document walk on an unproven runtime)', () => {
  const primary = withGate(primaryFor([rev('TextAdd', 'c00', 2)]), { revisionAcceptBridge: false });
  const r = fam.classify(primary, { intent: 'accept_change', selector: { stableKey: 'whatever' } }, { enrichment: { storedTableCellRevisions: storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' }) } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
});

test('resolve: a stableKey selector resolves to a target carrying selector.stableKey (never a bare identifier field) -- lower()/commandBody() still only ever read target.row', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  const ctx = { enrichment: { storedTableCellRevisions: stored } };
  const key = stableKeyOf(primary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const op = { intent: 'accept_change', selector: { stableKey: key } };
  const r = fam.resolve(primary, op.selector, { operation: op, enrichment: ctx.enrichment });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.target.selector, { stableKey: key });
  assert.equal(r.target.row.value, 'v2');
  const pre = fam.preDispatchCheck(op, r.target);
  assert.equal(pre.ok, true);
  const cmd = fam.lower(op, r.target);
  assert.equal(cmd.meta.type, 'TextAdd');
  assert.equal(cmd.meta.value, 'v2');
});

test('preDispatchCheck: a target resolved for a DIFFERENT stableKey than the op now carries refuses -- target-unresolved, never silently dispatched', () => {
  const op = { intent: 'accept_change', selector: { stableKey: 'K1' } };
  const target = { kind: 'tracked_change_accept', selector: { stableKey: 'K2' }, row: {} };
  assert.equal(fam.preDispatchCheck(op, target).ok, false);
});

test('verifyPrimitive: a stableKey target is gone after the write, every OTHER row (including a SECOND cell) stays byte-identical', () => {
  // [tableOrdinal][row][col] = revisions[] -- ONE row, TWO cols.
  const twoCells = [
    [[[{ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' }], [{ kind: 'ins', id: 'W8', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v9' }]]],
  ];
  const beforePrimary = withGate(primaryFor([rev('TextAdd', 'c00', 2), rev('TextAdd', 'c01', 9)]), { revisionAcceptBridge: true });
  const ctx = { enrichment: { storedTableCellRevisions: twoCells } };
  const keyA = stableKeyOf(beforePrimary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const op = { intent: 'accept_change', selector: { stableKey: keyA } };
  // AFTER: the accepted cell's own change is gone from allChanges entirely (accept removes the
  // pending row, same as the identifier path's own convention) -- the OTHER cell (c01) survives.
  const afterPrimary = withGate(primaryFor([rev('TextAdd', 'c01', 9)]), { revisionAcceptBridge: true });
  const before = { primary: beforePrimary, enrichment: ctx.enrichment };
  const after = { primary: afterPrimary, enrichment: ctx.enrichment };
  const v = fam.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v));
  assert.equal(v.evidence.stillThere, false);
  assert.equal(v.evidence.others.ok, true);
});

test('verifyPrimitive: NEG -- if the OTHER cell also changed, the preservation check fails', () => {
  // [tableOrdinal][row][col] = revisions[] -- ONE row, TWO cols.
  const twoCells = [
    [[[{ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' }], [{ kind: 'ins', id: 'W8', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v9' }]]],
  ];
  const beforePrimary = withGate(primaryFor([rev('TextAdd', 'c00', 2), rev('TextAdd', 'c01', 9)]), { revisionAcceptBridge: true });
  const ctx = { enrichment: { storedTableCellRevisions: twoCells } };
  const keyA = stableKeyOf(beforePrimary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const op = { intent: 'accept_change', selector: { stableKey: keyA } };
  // the OTHER cell's own value changed too (v9 -> v99) -- a preservation violation
  const afterPrimary = withGate(primaryFor([rev('TextAdd', 'c01', 99)]), { revisionAcceptBridge: true });
  const before = { primary: beforePrimary, enrichment: ctx.enrichment };
  const after = { primary: afterPrimary, enrichment: ctx.enrichment };
  const v = fam.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false, JSON.stringify(v));
});

test('wholeTaskChecks: a stableKey target names itself in the message (never "undefined"), and passes once gone', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  const ctx = { enrichment: { storedTableCellRevisions: stored } };
  const key = stableKeyOf(primary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const op = { intent: 'accept_change', selector: { stableKey: key } };
  const finalObservation = { primary: primaryFor([]), enrichment: ctx.enrichment };
  const checks = fam.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.match(checks[0].name, new RegExp(key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  assert.equal(checks[0].ok, true);
});

test('reject_change: the SAME stableKey selector shape, action:"reject" reaches the Bridge', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  const ctx = { enrichment: { storedTableCellRevisions: stored } };
  const key = stableKeyOf(primary, ctx, { type: 'insertion', value: 'v2', date: LIVE_DATE_SAME_SECOND });
  const op = { intent: 'reject_change', selector: { stableKey: key } };
  const r = fam.resolve(primary, op.selector, { operation: op, enrichment: ctx.enrichment });
  assert.equal(r.ok, true);
  const cmd = fam.lower(op, r.target);
  assert.equal(cmd.meta.action, 'reject');
});

// GH #480 U4b kor2 (pont 2): "retry SATISFIED" is NOT a kész-feltétel
// for stableKey -- a vanished row refuses named (never SATISFIED) either way, and the tool
// description tells the caller to re-read before resending. Two things pinned here: the note
// actually says so (documentation drifts silently otherwise), and the refusal it describes is the
// SAME one changeTargetByStableKey already gives on 0 matches -- the doc is not describing
// behavior the code does not have.
test('capabilities.cjs: accept_change\'s note tells the caller to re-read (never assume SATISFIED) before resending a stableKey after an uncertain outcome', () => {
  const { NEW_INTENTS } = require('../../src/adapters/docx/capabilities.cjs');
  const note = NEW_INTENTS.find(r => r.intent === 'accept_change').note;
  assert.match(note, /re-read/i);
  assert.match(note, /read_tracked_changes/);
  assert.match(note, /never SATISFIED/);
  assert.match(note, /vanished row means the retry already landed/);
});

test('a vanished stableKey refuses named (the same reason the note promises), never SATISFIED -- this is the behavior the retry note describes', () => {
  const stored = storedRevisionsFor00({ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const primary = primaryFor([rev('TextAdd', 'c00', 2)]);
  const ctx = { enrichment: { storedTableCellRevisions: stored } };
  const r = fam.changeTargetByStableKey(fam.primaryWithEnrichment(primary, ctx), 'a-stableKey-that-already-stopped-matching');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'accept-change-target-not-found');
});
