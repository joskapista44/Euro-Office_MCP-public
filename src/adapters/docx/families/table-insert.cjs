'use strict';

const { norm } = require('../inventory.cjs');
const { isExemptInsert, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const { resolveAfterParagraphAnchor } = require('./paragraph-list-anchor.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets } = require('./track-on-bracket.cjs');
const { trackChangesRefusal } = require('./paragraph-lookup.cjs');

/**
 * DOCX `table-insert` family (GH #308, NEW_CAPABILITY): insert_table.
 *
 * No source intent: the table families (table.cjs / table-row.cjs / table-column.cjs /
 * table-format.cjs / table-merge-split.cjs) all operate on an EXISTING table; none creates one
 * (CreateTable/InsertContent: 0 hits in the pinned source registry, measured against main
 * e1e8c39a938a).
 *
 * LIVE-measured (test/live/docx-gh308-create-table-probe.live.cjs, run
 * gh308-tableprobe-1793158850683-882e64):
 *   - `doc.Push(table)` (the known-working call, docx-row-probe.live.cjs's own SETUP) lands the
 *     table at the document's END -- wrong for a position-preserving insert. When the anchor was
 *     the LAST body element the engine additionally inserted a TRAILING EMPTY PARAGRAPH after the
 *     pushed table (measured: elementCount 10 before -> 13 after; element 12 is an empty
 *     paragraph following the pushed table at 11).
 *   - `doc.AddElement(anchorIndex + 1, table)` lands the table EXACTLY between the anchor
 *     paragraph and its existing next sibling; `doc.AddElement` exists on this build and returns a
 *     boolean. The anchor's own body INDEX cannot be found by an identity walk
 *     (`doc.GetElement(i) === anchor`): the wrapper is a NEW object per call and the identity walk
 *     never matched (measured). The index comes from the SAME text-matching walk every other DOCX
 *     write family already uses (paragraph-lookup.cjs's own convention), re-checked for uniqueness
 *     inside the sandbox.
 *   - `Api.CreateTable(cols, rows)` returns `null` (no throw) for `cols` or `rows` 0 or negative;
 *     1x1 works. The write therefore validates rows/cols at PLAN time, never at dispatch.
 *   - A fresh reopen's saved document.xml carries exactly the written `<w:tbl>` count, in the
 *     written position, and the product's own `read_tables` (docx_read) reports the new table's
 *     cell texts/formats/style -- the write is visible on the product's read surface, not only in
 *     the raw XML.
 *
 * Preservation placement: PRIMITIVE_INTEGRAL. Every OTHER body block stays unchanged, in sequence
 * and content, after the new table's own position; the ONLY tolerated extra, and only when the
 * anchor was the LAST body element before the write, is EXACTLY ONE empty paragraph immediately
 * after the new table (the measured engine behaviour named above -- the body cannot end on a
 * table). Any other shape, including that same trailing paragraph when the anchor was NOT last,
 * is L3 FAIL.
 *
 * Scope (the card's own MI NEM TARTOZIK BELE): no table-style/border write (table-format.cjs
 * already covers that AFTER a table exists), no image-in-cell (#306), no nested-table anchor -- an
 * anchor "inside a table cell" is not a body-level paragraph/heading and is refused the same way
 * resolveStableTarget already refuses it for every other family (`primary.blocks` is body-level
 * only; a cell's own text is never one of its entries, only the whole table's joined text is).
 *
 * GH #479 U11.3c (parent #467, opening #2 of the 9 REVERSIBLE families, track mode ON): U11.1b
 * measured insert_table TRACKED (tblPrChange 1, insEmpty 14, ins 4) and REVERSIBLE (reject_all ==
 * the state before, accept_all == this same track-OFF write). `resolve()` tags the target
 * `__trackedWrite` under track mode ON (the SAME marker paragraphs-insert.cjs's own U11.3a uses);
 * `lower()` wraps THIS family's own, otherwise-unchanged `commandBody` in the family-neutral
 * tracked bracket (track-on-bracket.cjs); verify re-proves the write (new revisions bound, no
 * before-state revision lost) instead of guessing it from the classification alone.
 *
 * GH #479 U11.3c-2 (a LIVE finding, named a PRE-EXISTING boundary by this card's own earlier
 * review before it was fixed here): the paragraph above used to end "this
 * family's own classify() never calls trackChangesRefusal itself ... so there is no second gate
 * call to override" -- true at the time, but it meant an UNOBSERVABLE revision state (adapter.cjs's
 * own header comment on `adapterTrackChangesGate`: `revision-state-unobservable` is DELIBERATELY
 * left OUT of the adapter-level gate, by design, so it never masks a MORE-SPECIFIC family-level
 * refusal) reached NEITHER gate for insert_table, and classify() dispatched APPLY regardless.
 * classify() now carries its OWN copy of the SAME specificity-respecting wrapper the OTHER 8
 * EXACT_PARAGRAPH_LOOKUP-based families already have (paragraphs-insert.cjs's own U11.3a copy,
 * mirrored below) -- `document-has-pending-revisions` steps aside via `isExemptInsert` (the SAME
 * adapter-level exemption), `document-track-changes-on-unsupported` steps aside via `isTrackModeOn`
 * (the SAME measured-REVERSIBLE tracked-bracket path above), and `revision-state-unobservable` is
 * NEVER stepped aside for any intent -- a NAMED FAIL_CLOSED, no dispatch.
 *
 * Revision binding has no "text" to match against (a table write has no single string the way a
 * paragraph insert's own text does): the new revisions are bound by BLOCK INDEX instead --
 * inventory.cjs's own GH #479 U10 `locateChangeBlockByReviewedElement` already resolves a
 * table-id or table-cell-id reviewedElement to the TABLE's own top-level block index (never a
 * nested cell index), so passing the table's own after-write index as `allowBlocks` (with an empty
 * `texts` array) is the correct, measured shape -- never a new mechanism.
 */

const MAX_DIM = 50; // a schema sanity cap, not a measured limit -- the probe measured only the 0/negative boundary

function plan(step, index) {
  if (step.intent !== 'insert_table') return { ok: false, detail: `step ${index}: ${step.intent} is not a table-insert intent` };
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Object.keys(sel).sort().join(',') !== 'afterParagraph') {
    return { ok: false, detail: `step ${index}: insert_table requires a selector of exactly { afterParagraph }` };
  }
  if (typeof sel.afterParagraph !== 'string' || !norm(sel.afterParagraph)) {
    return { ok: false, detail: `step ${index}: insert_table selector.afterParagraph must be a non-empty string` };
  }
  if (!Number.isInteger(step.rows) || step.rows < 1 || step.rows > MAX_DIM) {
    return { ok: false, detail: `step ${index}: insert_table requires an integer rows between 1 and ${MAX_DIM}` };
  }
  if (!Number.isInteger(step.cols) || step.cols < 1 || step.cols > MAX_DIM) {
    return { ok: false, detail: `step ${index}: insert_table requires an integer cols between 1 and ${MAX_DIM}` };
  }
  let cells = null;
  if (step.cells !== undefined) {
    if (!Array.isArray(step.cells) || step.cells.length !== step.rows) {
      return { ok: false, detail: `step ${index}: insert_table cells, when given, must be an array of exactly rows (${step.rows}) rows` };
    }
    for (const row of step.cells) {
      if (!Array.isArray(row) || row.length !== step.cols || row.some(c => typeof c !== 'string' || /[\t\r\n]/.test(c))) {
        return { ok: false, detail: `step ${index}: insert_table cells, when given, must be rows of exactly cols (${step.cols}) strings, none holding a tab or line break` };
      }
    }
    cells = step.cells.map(row => row.map(c => c));
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: step.intent,
      selector: Object.freeze({ afterParagraph: sel.afterParagraph }),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      rows: step.rows,
      cols: step.cols,
      cells,
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- identity ------------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];

/** GH #389: a body-level paragraph/heading, or the LAST item of a list; GH #489 U2a-2: plus a MIDDLE item (the list continues after the table) -- see paragraph-list-anchor.cjs. */
const resolveAnchor = (primary, text) => resolveAfterParagraphAnchor(primary, text, { allowMidList: true });

/** The normalized cell texts this operation expects right after the anchor: its own `cells`, or every cell empty. */
function expectedCells(op) {
  if (op.cells) return op.cells.map(row => row.map(c => norm(c)));
  return Array.from({ length: op.rows }, () => Array.from({ length: op.cols }, () => ''));
}

/** Does the block right after `anchorIndex` already hold a table of this operation's own shape and cell texts? */
function matchingTableAfter(primary, anchorIndex, op) {
  const blocks = blocksOf(primary);
  const next = blocks[anchorIndex + 1];
  if (!next || next.kind !== 'table') return false;
  const rows = next.rows || [];
  if (rows.length !== op.rows || rows.some(r => r.length !== op.cols)) return false;
  const want = expectedCells(op);
  return rows.every((row, r) => row.every((cell, k) => norm(cell.text) === want[r][k]));
}

// ---- classify / resolve ----------------------------------------------------------------------------

// GH #479 U11.3c-2: the SAME wrapper paragraphs-insert.cjs's own classify() carries -- a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from classifyInner() always wins (never masked); otherwise
// `document-has-pending-revisions` steps aside for isExemptInsert(op) and `document-track-changes-on-unsupported` steps aside when isTrackModeOn(primary) (the tracked-bracket path above);
// `revision-state-unobservable` is never stepped aside -- a named FAIL_CLOSED, no dispatch, for every intent.
function classify(primary, op) {
  const result = classifyInner(primary, op);
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    if (trackGate && trackGate.evidence && trackGate.evidence.reason === 'document-has-pending-revisions' && isExemptInsert(op)) return result;
    if (trackGate && trackGate.evidence && trackGate.evidence.reason === 'document-track-changes-on-unsupported' && isTrackModeOn(primary)) return result;
    if (trackGate) return trackGate;
  }
  return result;
}

function classifyInner(primary, op) {
  const anchor = resolveAnchor(primary, op.selector.afterParagraph);
  if (!anchor.ok) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `insert-table-anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` } };
  }
  if (anchor.midList) {
    // a MIDDLE item: once the table is in, the anchor IS the last item of the list part before it, so an already-applied state resolves through the branch below and a middle anchor is by
    // construction not applied yet (the block after the WHOLE list is not the block after the item). Track mode is not part of this unit: the tracked bracket's revision binding was
    // measured for a block-level anchor only.
    if (isTrackModeOn(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: 'insert-table-mid-list-track-mode-unsupported' } };
    return { state: 'APPLY', evidence: { anchor: anchor.anchorText, midList: true, listItemIndex: anchor.listItemIndex } };
  }
  const anchorIndex = blocksOf(primary).indexOf(anchor.target);
  if (matchingTableAfter(primary, anchorIndex, op)) {
    return { state: 'SATISFIED', evidence: { anchor: anchor.anchorText, rows: op.rows, cols: op.cols, proof: 'fresh-live-table-immediately-after-anchor' } };
  }
  return { state: 'APPLY', evidence: { anchor: anchor.anchorText } };
}

function resolve(primary, selector) {
  const sel = selector || {};
  const anchor = resolveAnchor(primary, sel.afterParagraph);
  if (!anchor.ok) return { ok: false, target: null, selector, ambiguity: anchor.ambiguity };
  // GH #479 U11.3c: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read paragraphs-insert.cjs's own resolve() uses.
  return { ok: true, target: { kind: 'insert_table_anchor', anchorText: norm(anchor.anchorText), ...(isTrackModeOn(primary) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'insert_table_anchor' && target.anchorText === norm(op.selector.afterParagraph)
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'insert-table-anchor-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'table-insert', action: 'insert', anchorText: target.anchorText, rows: op.rows, cols: op.cols, cells: op.cells });
  // GH #479 U11.3c: under track mode ON the family's OWN, unchanged command body runs inside the document-global track bracket (track-on-bracket.cjs); the meta (and so the
  // stored-side identity the driver checks) is the same plus the `tracked` mark and the session-identity gate every tracked write carries.
  if (target.__trackedWrite === true) {
    return { kind: 'callCommand', body: trackedBracketBody(commandBody(meta), { receiptOnUndefined: true, writeFailureReason: 'insert-table-tracked-write-threw' }), meta: Object.freeze({ ...meta, tracked: true, sessionAuthor: true }) };
  }
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand (GH #308 probe candidate B, LIVE PASS). Re-locates the anchor paragraph by the
 * same text-matching walk every other DOCX write family uses, re-checked for uniqueness inside the
 * sandbox (the fresh-read-before-write guarantee re-stated inside it, not only outside); the
 * anchor's body INDEX comes from that SAME loop -- an identity walk never matches a new-per-call
 * wrapper (measured). Then `Api.CreateTable(cols, rows)` (null on the 0/negative boundary, guarded)
 * + `doc.AddElement(index + 1, table)`. Any guard miss returns unchanged.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  if (typeof doc.AddElement !== 'function') return;
  const textOpts = { Numbering: false };
  const lookupTextOf = p => String(p.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '');
  const n = doc.GetElementsCount();
  let anchorIndex = -1;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && lookupTextOf(e) === m.anchorText) {
      if (anchorIndex >= 0) return; // ambiguous at dispatch time: refuse rather than guess
      anchorIndex = i;
    }
  }
  if (anchorIndex < 0) return;
  const t = Api.CreateTable(m.cols, m.rows);
  if (!t) return;
  if (m.cells) {
    for (let r = 0; r < m.rows; r += 1) {
      for (let c = 0; c < m.cols; c += 1) {
        const text = m.cells[r][c];
        if (!text) continue;
        const p = t.GetRow(r).GetCell(c).GetContent().GetElement(0);
        const run = Api.CreateRun();
        run.AddText(text);
        p.AddElement(run);
      }
    }
  }
  doc.AddElement(anchorIndex + 1, t);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

function verifyPrimitive(op, before, after) {
  const anchorBefore = resolveAnchor(before && before.primary, op.selector.afterParagraph);
  if (!anchorBefore.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the before-state' } };
  const anchorAfter = resolveAnchor(after && after.primary, op.selector.afterParagraph);
  if (!anchorAfter.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the after-state' } };
  const anchorIndexAfter = blocksOf(after.primary).indexOf(anchorAfter.target);
  const ok = matchingTableAfter(after.primary, anchorIndexAfter, op);
  // GH #479 U11.3c: the before-state's OWN track-mode flag decides (re-read here, never a flag the dispatch side set). Tracked: the table landed AND new revisions exist, every
  // one bound to the NEW TABLE's own block index (never a text match -- a table write has no single "text" of its own), AND none of the before-state's revisions is gone.
  if (isTrackModeOn(before && before.primary)) {
    const tableIndexAfter = anchorIndexAfter + 1;
    const bound = newRevisionsBoundToTargets(before, after, [], { allowBlocks: [tableIndexAfter], level: 'INSERT_TABLE_TRACKED' });
    return { ok: ok && bound.ok, evidence: { anchor: anchorBefore.anchorText, rows: op.rows, cols: op.cols, anchorIndexAfter, tableImmediatelyAfterAnchor: ok, tracked: true, ...bound.evidence } };
  }
  return { ok, evidence: { anchor: anchorBefore.anchorText, rows: op.rows, cols: op.cols, anchorIndexAfter, tableImmediatelyAfterAnchor: ok } };
}

/**
 * Equivalent HTML-projection spellings of "no border" that the engine's own re-save flips the
 * ANCHOR paragraph's style between (LIVE-measured, test/live/docx-gh308-insert-table-product.live.cjs
 * ROUND1):
 *   mso-border-<side>-alt:none   <->   border-<side>:none
 * Same meaning, different CSS-alike spelling. This is scoped to the single anchor-style comparison
 * in verifyPreservation below -- normalizing it everywhere would also hide a REAL border change
 * (e.g. border-left:1px solid) on any other block.
 */
function normalizeAnchorBorderNoneAlt(style) {
  if (typeof style !== 'string') return style;
  return style.replace(/\bmso-border-(left|top|right|bottom)-alt\s*:\s*none\b/gi, 'border-$1:none');
}

/**
 * Canonical, order-sensitive key for a block (same fields constraints.cjs's own canonicalBlock
 * compares). `anchorStyleNormalized` applies the mso-border-*-alt:none equivalence above -- pass it
 * true ONLY for the single anchor block; every other block, and every other field of the anchor
 * block, still compares byte-exact.
 *
 * GH #389: a `list` block carries no `.text` of its own (inventory.cjs's `blockText` only COMPUTES
 * one by joining every item) -- before this card a list was never the anchor (the last entry of the
 * compared prefix), so the gap was latent. Now that the LAST item of a list is a valid anchor, the
 * list's own content (its items, in order, and whether it is ordered) is compared explicitly, or the
 * preservation check would silently pass regardless of whether the list itself changed.
 */
const canonicalBlock = (b, anchorStyleNormalized = false) => {
  if (b.kind === 'table') return ['table', (b.rows || []).map(row => row.map(c => [norm(c.text), c.span, c.rowspan]))];
  if (b.kind === 'list') return ['list', b.ordered === true, (b.items || []).map(item => norm(item.text))];
  return [b.kind, b.level || null, norm(b.text), anchorStyleNormalized ? normalizeAnchorBorderNoneAlt(b.style || null) : (b.style || null)];
};

/**
 * L3: every block before the anchor (inclusive) and every block after the new table is unchanged,
 * in sequence and content. The ONLY tolerated extra is the measured trailing empty paragraph, and
 * only when the anchor was the last body element before the write -- any other shape (missing,
 * extra, or present when the anchor was NOT last) fails.
 */
function verifyPreservationCore(op, before, after) {
  const anchorBefore = resolveAnchor(before && before.primary, op.selector.afterParagraph);
  if (!anchorBefore.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the before-state' } };
  const beforeBlocks = blocksOf(before.primary);
  const afterBlocks = blocksOf(after.primary);
  const anchorIndex = beforeBlocks.indexOf(anchorBefore.target);
  if (anchorBefore.midList) {
    // GH #489 U2a-2 (LIVE, the U2a-2 probe): after a MIDDLE item the observation shows the list as TWO list blocks around the TABLE block, and the DS puts NO empty paragraph after the
    // table (the list tail follows it) -- before = [..., LIST(0..n-1), ...rest], after = [..., LIST(0..k), TABLE, LIST(k+1..n-1), ...rest], the block count grows by 2.
    const { midListSplit } = require('./list-item-anchor.cjs');
    const split = midListSplit(anchorBefore, beforeBlocks, afterBlocks);
    const newTable = afterBlocks[anchorIndex + 1];
    const tableOk = !!newTable && newTable.kind === 'table';
    const ok = tableOk && split.headOk && split.tailOk && split.prefixSame && split.restSame && split.lengthOk;
    return { ok, evidence: { midList: true, anchorIndex, tableOk, headOk: split.headOk, tailOk: split.tailOk, prefixSame: split.prefixSame, restSame: split.restSame, lengthOk: split.lengthOk } };
  }
  const wasLast = anchorIndex === beforeBlocks.length - 1;
  const tableAt = anchorIndex + 1;
  const newTable = afterBlocks[tableAt];
  const tableOk = !!newTable && newTable.kind === 'table';
  const beforePrefix = beforeBlocks.slice(0, anchorIndex + 1);
  const afterPrefix = afterBlocks.slice(0, anchorIndex + 1);
  // the anchor is the LAST entry of each prefix slice -- only that one gets the border-alt equivalence
  const prefixKey = blocks => blocks.map((b, i) => canonicalBlock(b, i === blocks.length - 1));
  const prefixSame = JSON.stringify(prefixKey(beforePrefix)) === JSON.stringify(prefixKey(afterPrefix));
  const restBefore = beforeBlocks.slice(anchorIndex + 1);
  const restAfter = afterBlocks.slice(tableAt + 1, tableAt + 1 + restBefore.length);
  const restSame = JSON.stringify(restBefore.map(b => canonicalBlock(b))) === JSON.stringify(restAfter.map(b => canonicalBlock(b)));
  const tail = afterBlocks.slice(tableAt + 1 + restBefore.length);
  const tailOk = wasLast
    ? tail.length === 1 && tail[0].kind === 'paragraph' && norm(tail[0].text) === ''
    : tail.length === 0;
  const lengthOk = afterBlocks.length === beforeBlocks.length + (wasLast ? 2 : 1);
  const ok = tableOk && prefixSame && restSame && tailOk && lengthOk;
  return { ok, evidence: { wasLast, anchorIndex, tableOk, prefixSame, restSame, tailOk, tailLength: tail.length, lengthOk } };
}

function wholeTaskChecks(op, finalObservation) {
  const anchor = resolveAnchor(finalObservation.primary, op.selector.afterParagraph);
  const anchorIndex = anchor.ok ? blocksOf(finalObservation.primary).indexOf(anchor.target) : -1;
  const ok = anchor.ok && matchingTableAfter(finalObservation.primary, anchorIndex, op);
  return [{ name: `${op.id}: a ${op.rows}x${op.cols} table sits immediately after "${op.selector.afterParagraph}"`, ok }];
}

// refs: none -- a table is not a text unit a later step can name
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  // GH #479 U11.3c: a tracked write ADDS revisions, so the untracked "pending set exactly unchanged" proof cannot hold; its tracked counterpart is "every before-state revision is
  // still there" (lostRevisions === 0, inside newRevisionsBoundToTargets) on top of the unchanged block-sequence core -- the SAME shape paragraphs-insert.cjs's own U11.3a uses.
  if (isTrackModeOn(before && before.primary)) {
    const anchorAfter = resolveAnchor(after && after.primary, op.selector.afterParagraph);
    const anchorIndexAfter = anchorAfter.ok ? blocksOf(after.primary).indexOf(anchorAfter.target) : -1;
    const bound = newRevisionsBoundToTargets(before, after, [], { allowBlocks: [anchorIndexAfter + 1], level: 'INSERT_TABLE_TRACKED' });
    return { ok: core.ok && bound.ok, evidence: { ...core.evidence, tracked: true, priorRevisionsKept: bound.evidence.lostRevisions === 0, ...bound.evidence } };
  }
  return isExemptInsert(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  matchingTableAfter, expectedCells, resolveAnchor, canonicalBlock, normalizeAnchorBorderNoneAlt, MAX_DIM,
};
