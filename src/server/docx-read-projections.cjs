'use strict';

/**
 * R2: the DOCX READ projections, moved verbatim from read-tools.cjs: pure functions from the normalized inventory
 * (docx adapter normalizeInventory, plus the stored-package enrichments docx-read.cjs attaches) to each operation's
 * result -- DOCX_PROJECTIONS and its helpers (text/revision views, table cells, numbering, styles, notes, images,
 * content controls, core/note-numbering, comments, shapes, charts, track changes, protection, TOC). No I/O, no driver,
 * no broker call happens here.
 */

const docxInventory = require('../adapters/docx/inventory.cjs');
// GH #470: moved to inventory.cjs (the docx adapter boundary gate forbids a family file from
// importing anything outside src/adapters/docx -- see inventory.cjs's own comment on the move).
// Imported back here, UNCHANGED, so every existing caller of read-tools.cjs's own exports keeps
// working without a code change.
const { trackChangesContextOf, locateChangeBlock, derivedChangeIdentifier, trackedChangesListOf } = docxInventory;
const { tableCellSpansOf, cellMergeOf } = require('../adapters/docx/families/table-grid-read.cjs');
// R2b: pure section projections extracted; preserve existing readOnce behaviour.
const { distancesOf, pageNumbersOf } = require('./docx-section-projections.cjs');

// The DOCX projections. Never returned: gridCalc (PARTIAL), titlePage/evenAndOdd (INTERNAL),
// notes text (PARTIAL), images (NOT_MEASURED), the internal gate.
const orNull = v => (v === undefined ? null : v);

/** GH #470: trackChangesContextOf moved to inventory.cjs (imported above). */

/** one block's own { text, revisions, revisionTextAmbiguous } -- see trackChangesContextOf's
 * header comment above for the full matching rule. `b` must be a paragraph/heading-shaped block
 * (a `.text` string + optionally `.runs`); table/list blocks never call this.
 *
 * GH #468 (Track Changes 1/10, parent #467): the SAME function now also returns the other two of
 * the parent's three named views -- `originalText` (as if every change were REJECTED: unambiguous
 * insertions excluded, deletions kept), with its OWN ambiguity flag `insertionTextAmbiguous` --
 * kept SEPARATE from `revisionTextAmbiguous` because the two exclusions can disagree
 * block-by-block (an unambiguous deletion next to an ambiguous insertion, or the reverse) -- and
 * `markupText` ("with the changes"), which MARKS every UNAMBIGUOUSLY resolved run with
 * `{+inserted+}` / `{-deleted-}` (never the raw, unmarked GetText() this field held before the
 * review's own point 3 -- an insertion next to a deletion in raw text simply runs together, with
 * nothing to tell a reader which is which). An AMBIGUOUS run (either axis) is left PLAIN,
 * unmarked, in `markupText` too -- the same "never guess" rule the text exclusions already
 * follow, and the caller-facing signal for this is the document-level `incompleteBlocks` list
 * (`trackChangesViewsOf`, below), not a mark that would imply a resolution that was not made.
 *
 * `text`/`revisions`/`revisionTextAmbiguous` are UNCHANGED from GH #418 -- `text` is this unit's
 * "final" view (deletions excluded, insertions kept); the doc comment's "ambiguity in attribution
 * is not ambiguity about the TEXT" note for insertions (ORIGINAL GH #418 reasoning) no longer
 * fully holds once `originalText`/`markupText` depend on resolving them too --
 * `insertionTextAmbiguous` is the field that now carries that doubt; `revisions[]`'s own
 * silent-omission behaviour for an ambiguous insert is untouched. Only an UNAMBIGUOUS insertion is
 * excluded from `originalText` / marked in `markupText` (the SAME per-entry resolution
 * `insertions`/`revisions` already use) -- an ambiguous one is left in place, unmarked, named by
 * the flag, never guessed either way.
 */
/** GH #418 fix (a LIVE finding off GH #479 U6): the OWN
 * engineInternalId of a block, and the OWN reviewedElement of a TextAdd/TextRem entry, bind an
 * entry to the ONE paragraph it actually names -- the SAME equality `reduceByOwnPendingDeletions`
 * and `locateChangeBlockByReviewedElement` (inventory.cjs) already use elsewhere. `null` on
 * either side (an UNOBSERVABLE-prefixed or missing id, or an older driver/test double that
 * predates the field) means "not confirmed" -- this function's own caller falls back to the
 * pre-fix, document-wide text match in that case, never guessing a binding. */
const confirmedId = v => (typeof v === 'string' && v.indexOf('UNOBSERVABLE:') !== 0 ? v : null);

/** Every contiguous run span (`{start, end}`, inclusive, length 1 or more) whose concatenated
 * `.text` equals `value` exactly. A length-1 span is the SAME single-run match this function's
 * caller used before this fix; a longer span is a deletion/insertion the engine split across
 * adjacent runs (GH #418's own original test #4 named this case "caught by the raw-text safety
 * net", i.e. left ambiguous -- now resolved WHEN it is the only such span, since the caller only
 * reaches this helper after the entry is already bound to this ONE paragraph, closing the
 * cross-paragraph collision that made unbounded multi-run matching unsafe before). More than one
 * matching span, or none, is reported as-is -- the caller treats anything but exactly one as
 * unresolved, never guessed. */
function runSpansMatching(runs, value) {
  const spans = [];
  for (let i = 0; i < runs.length; i++) {
    let acc = '';
    for (let j = i; j < runs.length; j++) {
      acc += runs[j].text;
      if (acc === value) spans.push({ start: i, end: j });
      if (acc.length >= value.length) break;
    }
  }
  return spans;
}

const idxSetFromSpans = spans => { const s = new Set(); for (const sp of spans) for (let i = sp.start; i <= sp.end; i++) s.add(i); return s; };

function revisionInfoOf(b, ctx) {
  const rawText = b.text;
  const runs = Array.isArray(b.runs) ? b.runs : null;
  const ownId = confirmedId(b.engineInternalId);
  // GH #418 fix (review tightening): ownership is resolved DOCUMENT-WIDE (`ctx.engineIdCount`,
  // built once in trackChangesContextOf from EVERY block's own confirmed id), never just against
  // THIS block's own id. Without this, a block whose OWN id is unresolved (e.g. a text-match
  // attachMode twin) fell through to the pre-fix fallback for EVERY candidate, including one
  // whose true owner is a DIFFERENT, confirmed block elsewhere -- reopening exactly the
  // cross-paragraph collision this fix exists to close. "Owner known" now means: the entry's
  // reviewedElement is confirmed AND resolves to EXACTLY ONE block, document-wide (zero or 2+
  // stays unidentifiable, same as before -- never guessed).
  const ownerOf = e => {
    const entryId = confirmedId(e.reviewedElement);
    return entryId !== null && ctx.engineIdCount.get(entryId) === 1 ? entryId : null;
  };
  const candidateRem = ctx.textRem.filter(e => e.text && rawText.indexOf(e.text) >= 0);
  const deletions = [];
  const deletionSpans = [];
  let ambiguous = false;
  for (const e of candidateRem) {
    const entryId = ownerOf(e);
    if (entryId !== null) {
      // bound mode: a CONFIRMED, uniquely-resolved owner. An entry naming a DIFFERENT paragraph
      // (or this block when its own id is unresolved, which can never equal a confirmed entryId)
      // is not even a candidate HERE -- it is that OTHER paragraph's own deletion, never this
      // block's, regardless of a shared text value.
      if (entryId !== ownId) continue;
      if (!runs) { ambiguous = true; continue; }
      const spans = runSpansMatching(runs, e.text);
      if (spans.length !== 1) { ambiguous = true; continue; }
      deletions.push({ author: e.author, text: e.text });
      deletionSpans.push(spans[0]);
      continue;
    }
    // fallback mode (the entry's owner cannot be identified at all: reviewedElement missing/
    // UNOBSERVABLE, or it matches zero or 2+ blocks) -- BYTE-IDENTICAL to this function's pre-fix
    // behaviour.
    if (ctx.remValueCount.get(e.text) !== 1 || ctx.runTextCount.get(e.text) !== 1) { ambiguous = true; continue; }
    if (!runs) { ambiguous = true; continue; }
    const idx = runs.findIndex(r => r.text === e.text);
    if (idx < 0) { ambiguous = true; continue; }
    deletions.push({ author: e.author, text: e.text });
    deletionSpans.push({ start: idx, end: idx });
  }
  const candidateAdd = ctx.textAdd.filter(e => e.text && rawText.indexOf(e.text) >= 0);
  const insertions = [];
  const insertionSpans = [];
  let insertAmbiguous = false;
  for (const e of candidateAdd) {
    const entryId = ownerOf(e);
    if (entryId !== null) {
      if (entryId !== ownId) continue;
      if (!runs) { insertAmbiguous = true; continue; }
      const spans = runSpansMatching(runs, e.text);
      if (spans.length !== 1) { insertAmbiguous = true; continue; }
      insertions.push({ type: 'insert', author: e.author, text: e.text });
      insertionSpans.push(spans[0]);
      continue;
    }
    if (!runs) { insertAmbiguous = true; continue; }
    if (ctx.addValueCount.get(e.text) !== 1 || ctx.runTextCount.get(e.text) !== 1) { insertAmbiguous = true; continue; }
    const idx = runs.findIndex(r => r.text === e.text);
    if (idx < 0) { insertAmbiguous = true; continue; }
    insertions.push({ type: 'insert', author: e.author, text: e.text });
    insertionSpans.push({ start: idx, end: idx });
  }
  // `canMarkDeletions` mirrors the SAME gate `text`'s own exclusion below uses (`ambiguous ||
  // !runs`) -- an ambiguous block never has its `deletions` trusted for ANY view, markup included.
  const canMarkDeletions = !ambiguous && !!runs;
  const canMarkInsertions = !insertAmbiguous && !!runs;
  const delIdx = canMarkDeletions ? idxSetFromSpans(deletionSpans) : null;
  const insIdxSet = canMarkInsertions ? idxSetFromSpans(insertionSpans) : null;
  const markupText = runs
    ? runs.map((r, i) => (delIdx && delIdx.has(i) ? `{-${r.text}-}` : insIdxSet && insIdxSet.has(i) ? `{+${r.text}+}` : r.text)).join('')
    : rawText;
  const resolvedInsertionIdx = canMarkInsertions ? [...insIdxSet] : [];
  const originalText = !canMarkInsertions || !resolvedInsertionIdx.length
    ? rawText
    : runs.filter((_, i) => !resolvedInsertionIdx.includes(i)).map(r => r.text).join('');
  const common = { markupText, originalText, insertionTextAmbiguous: insertAmbiguous };
  if (ambiguous || !runs) {
    return { text: rawText, revisions: insertions, revisionTextAmbiguous: candidateRem.length > 0, ...common };
  }
  const excludedIdx = idxSetFromSpans(deletionSpans);
  const text = excludedIdx.size ? runs.filter((_, i) => !excludedIdx.has(i)).map(r => r.text).join('') : rawText;
  const revisions = [...deletions.map(d => ({ type: 'delete', author: d.author, text: d.text })), ...insertions];
  return { text, revisions, revisionTextAmbiguous: false, ...common };
}

const textOf = (b, ctx) => {
  // GH #480 U2 A (a LIVE finding, internal tracker: reject_all_changes/accept_all_changes already restore
  // these correctly in the stored file -- only this per-block reconstruction never attempted it):
  // when attachTableListRevisionViews reconciled this table against the stored package,
  // `originalRows`/`markupRows` carry the SAME string[][] shape `rows` already does -- passed
  // through unconditionally (null/undefined on an unreconciled block, read_text's own existing
  // null-or-value discipline, never a guess).
  if (b.kind === 'table') return { rows: b.rows.map(r => r.map(c => c.text)), originalRows: orNull(b.originalRows), markupRows: orNull(b.markupRows) };
  // GH #418 v2 (the card's own review, point 2 -- a real crash): a 'list' block has no own `.text` (its
  // ITEMS do, read_text's own list-items field maps those separately, above) -- revisionInfoOf
  // reads `b.text` unconditionally and would throw on `rawText.indexOf(...)` for `undefined`.
  // v1 BOUNDARY, named: list items are NOT revision-processed -- a tracked deletion/insertion
  // inside a list item's own text is reported neither excluded nor flagged here (the SAME v1
  // scope limit read_text's own STATUS evidence string states for the write-side gate's
  // document-wide, not-paragraph-scoped boundary). Only paragraph/heading blocks ever call
  // revisionInfoOf.
  // GH #480 U2 A: `originalItems`/`markupItems` pass through the SAME way, when reconciled.
  if (!ctx || b.kind === 'list') return { text: b.text, ...(b.kind === 'list' ? { originalItems: orNull(b.originalItems), markupItems: orNull(b.markupItems) } : {}) };
  // GH #468: `text` keeps GH #418's meaning (the "final" view: deletions excluded, insertions
  // kept) -- `original`/`markup` are ADDITIVE, new per-block fields; an existing caller reading
  // only `text`/`revisions`/`revisionTextAmbiguous` sees no change.
  // GH #468 review (point 2, size): `original`/`markup` are included ONLY when they differ from
  // `text` -- the overwhelmingly common case (no pending change at all, read_text's own busiest
  // path on large documents) carries neither, so the output is BYTE-IDENTICAL to pre-GH-#468
  // read_text (see test/static/docx-gh468-track-changes-views.test.cjs's own regression test for
  // this). The ambiguity flags are UNCONDITIONAL on their own true/false state (unchanged from
  // GH #418's own convention for `revisionTextAmbiguous`) -- trackChangesViewsOf's own
  // incompleteness detection below reads them directly, never the presence/absence of `original`/
  // `markup`.
  const { text, revisions, revisionTextAmbiguous, originalText, insertionTextAmbiguous, markupText } = revisionInfoOf(b, ctx);
  // GH #422 v4 (the card's own S1 goal -- "mezok es TOC lathatova tetele a readben" -- measured
  // gap: v1-v3 wired inline[]/fields[] into inventory.cjs's own blocks, consumed internally by
  // the WRITE side's S3 gate, but never into this READ-TOOL projection; a caller of
  // `docx_read`/read_text never actually saw either field). `inline` the type-tag array
  // (null = no unique live match, same as hyperlinks/noteRefs above), `fields` the
  // {kind,instr,result}[] detail list the S2/S3 work already produces -- a plain pass-through,
  // same null-or-value discipline, no new read.
  // GH #422 v12 (the review decision on this card's LIVE gh271 regression -- the root cause):
  // `b.toc` (inventory.cjs's own per-block structural TOC marker,
  // true/false/null) never reached this projection either, the SAME missing pass-through as
  // inline/fields above -- a caller (and the gh271 harness's own preserve-comparator) could not
  // tell a TOC-entry PARAGRAPH block apart from an ordinary one. Same null-or-value discipline,
  // no new read: inventory.cjs already computes it for every block.
  // GH #422 v16 -- the SAME pass-through discipline, for inlineTypesOf's own diagnostic
  // side-channel (null unless `inline` is exactly ['UNREAD'], never a substitute for it).
  return { text, ...(revisions.length ? { revisions } : {}), ...(revisionTextAmbiguous ? { revisionTextAmbiguous: true } : {}),
    ...(originalText !== text ? { original: originalText } : {}), ...(markupText !== text ? { markup: markupText } : {}),
    ...(insertionTextAmbiguous ? { insertionTextAmbiguous: true } : {}),
    inline: orNull(b.inline), inlineUnreadable: orNull(b.inlineUnreadable), fields: orNull(b.fields), fieldsUnreadable: orNull(b.fieldsUnreadable), toc: orNull(b.toc) };
};
const formatOf = n => ({ text: n.text, props: orNull(n.props), format: orNull(n.format), runs: orNull(n.runs), hyperlinks: orNull(n.hyperlinks), noteRefs: orNull(n.noteRefs),
  // GH #422 v4 -- the SAME pass-through as textOf above, for read_formatting's own per-block row.
  // GH #422 v12 -- the SAME toc pass-through as textOf above, for read_formatting's own per-block row.
  // GH #422 v16 -- the SAME inlineUnreadable pass-through as textOf above.
  inline: orNull(n.inline), inlineUnreadable: orNull(n.inlineUnreadable), fields: orNull(n.fields), fieldsUnreadable: orNull(n.fieldsUnreadable), toc: orNull(n.toc) });
const unitsOf = blocks => blocks.flatMap(b => (b.kind === 'list' ? b.items.map(it => ({ kind: 'list_item', ...formatOf(it) }))
  : (b.kind === 'paragraph' || b.kind === 'heading' ? [{ kind: b.kind, ...formatOf(b) }] : [])));
// `nestedTables` (the nested tables bound to the holding cell) is projected only when the cell has them (an array of { rows }, recursively, or the driver's named UNOBSERVABLE string).
// `merge` (GH #371, table-grid-read.cjs): the cell's own { gridSpan, rowSpan } or { continuation: true }; projected
// only when the caller supplies it (top-level table cells) -- a NESTED cell's own merge geometry is not measured
// (table-grid-read.cjs's reconciliation walks top-level table blocks only), so a recursive cellOf() call omits it,
// same as nested cells never carry gridCalc (GH-NESTED-TABLES-IN-READ-TABLES-DECISION.md).
/**
 * GH #451 U3 (read_tables cell-level formatting): the per-cell `cellFormat`, an ADDITIVE field next to text / format / paraFormats (nothing existing changes). The source is the
 * inventory's cellFormat (the driver's cell.ToJSON() read, GH #451 U1b/U2); the projection speaks the SAME vocabulary format_table_cell WRITES, so a write and the read after it
 * compare directly: borders per edge { style: 'single', size (eighths of a point), color '#RRGGBB' } | { style: 'none' } | null (no border set on that edge), shading '#RRGGBB' | null,
 * margins per edge in twips | null. A value the vocabulary cannot carry is kept NAMED, never coerced: an auto colour reads 'auto', a non-'clear' shading pattern reads
 * { pattern, fill }, a non-dxa margin reads { type, w }, a border style other than single/none keeps its raw style name. `null` on the whole cellFormat = the driver did not read it;
 * a 'UNOBSERVABLE:<reason>' string (whole cell or one field) passes through as-is.
 */
const isUnobsStr = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;
const hex2 = n => (Number.isInteger(n) && n >= 0 && n <= 255 ? n.toString(16).toUpperCase().padStart(2, '0') : null);
const colourOf = c => {
  if (c === null || c === undefined) return null;
  if (typeof c !== 'object') return 'UNOBSERVABLE:cell-colour-malformed';
  if (c.auto === true) return 'auto';
  const r = hex2(c.r); const g = hex2(c.g); const b = hex2(c.b);
  return r && g && b ? `#${r}${g}${b}` : 'UNOBSERVABLE:cell-colour-malformed';
};
const cellBorderOf = b => {
  if (b === null || b === undefined || isUnobsStr(b)) return b === undefined ? null : b;
  if (typeof b !== 'object') return 'UNOBSERVABLE:cell-border-malformed';
  if (b.value === 'none') return { style: 'none' };
  return { style: b.value, size: b.sz, color: colourOf(b.color) };
};
const cellShadingOf = sh => {
  if (sh === null || sh === undefined || isUnobsStr(sh)) return sh === undefined ? null : sh;
  if (typeof sh !== 'object') return 'UNOBSERVABLE:cell-shading-malformed';
  const fill = colourOf(sh.fill);
  return sh.val === 'clear' ? fill : { pattern: sh.val, fill };
};
const cellMarginOf = m => {
  if (m === null || m === undefined || isUnobsStr(m)) return m === undefined ? null : m;
  if (typeof m !== 'object') return 'UNOBSERVABLE:cell-margin-malformed';
  return m.type === 'dxa' ? m.w : { type: m.type, w: m.w };
};
const cellFormatProjection = cf => {
  if (cf === null || cf === undefined) return null;
  if (isUnobsStr(cf)) return cf;
  if (typeof cf !== 'object' || !cf.borders || !cf.margins) return 'UNOBSERVABLE:cell-format-malformed';
  return {
    borders: { top: cellBorderOf(cf.borders.top), right: cellBorderOf(cf.borders.right), bottom: cellBorderOf(cf.borders.bottom), left: cellBorderOf(cf.borders.left) },
    shading: cellShadingOf(cf.shading),
    margins: { top: cellMarginOf(cf.margins.top), right: cellMarginOf(cf.margins.right), bottom: cellMarginOf(cf.margins.bottom), left: cellMarginOf(cf.margins.left) },
  };
};
const cellOf = (c, merge) => ({ text: c.text, simple: c.simple, format: c.format, paraFormats: c.paraFormats,
  cellFormat: cellFormatProjection(c.cellFormat),
  ...(merge === undefined ? {} : { merge }),
  // GH #417 U2: the stored-package cell properties (read_tables only; absent on a nested cell and wherever the stored read did not run)
  ...(c.verticalAlign === undefined ? {} : { verticalAlign: c.verticalAlign, textDirection: c.textDirection }),
  // GH #417 U3b: the style-resolved `effective` { borders, shading, margins, appliedConditions } | null + `effectiveReason` (read_tables only; absent on a nested cell and wherever the stored read did not run)
  ...(c.effective === undefined ? {} : { effective: c.effective, ...(c.effectiveReason ? { effectiveReason: c.effectiveReason } : {}) }),
  // a NESTED cell's own merge geometry is not measured (see the comment above) -- `nestedCellOf`
  // (not `cellOf` passed straight to `.map()`) keeps `merge` out, deliberately: `Array.prototype.map`
  // calls its callback with (element, index, array), so `r.map(cellOf)` would bind `cellOf`'s own
  // `merge` parameter to the row INDEX, not to "no merge supplied" -- a measured bug (GH #371 review).
  ...(c.nestedTables === undefined ? {} : { nestedTables: Array.isArray(c.nestedTables) ? c.nestedTables.map(nt => ({ rows: nt.rows.map(r => r.map(nestedCellOf)) })) : c.nestedTables }) });
const nestedCellOf = c => cellOf(c);

/**
 * GH #225 (DOCX P1 READ, docs/GH225-NUMBERING-READ-DECISION.md): read_numbering, PARTIAL -> ACCEPTED.
 * Every field below is already measured and already consumed by families/numbering.cjs's own L1/L3
 * (the SAME `node.numbering` the canonical inventory (inventory.cjs:161-183) attaches to every
 * paragraph/heading/list-item, unchanged by this unit) -- this projection adds NO new reader, only
 * a new product-surface consumer, the same convention read_runs (X-F04) and read_pivots (GH #140 U2)
 * already used for a PARTIAL -> ACCEPTED flip.
 *
 * `type` ('bullet'|'numbered'|'normal') is NOT part of the Bridge numbering read (`present`/`level`/
 * `numId`/`levelFormats` only, docx-driver.cjs:172-179 validNumbering) -- it is derived EXACTLY the
 * way families/list.cjs's own listState() derives it (list.cjs:188): `block.ordered` (the HTML <ol>
 * vs <ul> the inventory already classified the list block as, inventory.cjs:88) for a list item,
 * `'normal'` for a non-list paragraph/heading whose numbering reads `present:false`. Reusing this
 * exact rule (not reinventing it) is what makes a caller's grouping of list.cjs's own write-side
 * `type` consistent with this read.
 *
 * A gap is per-item and NAMED, never silently dropped or guessed:
 *   numbering: null, numberingGap: 'unread'        -- the Bridge read never attached (ambiguous text
 *                                                      match, b19 parity gap, or this ONE paragraph's
 *                                                      own read failed) -- NOT the same as "not numbered"
 *   numbering: null, numberingGap: 'inconsistent'   -- a list_item block whose OWN numbering read says
 *                                                      present:false (or vice versa) -- a state the
 *                                                      driver should never produce; named, not hidden
 *   numbering: { present: false }                   -- a MEASURED negative: this paragraph carries no
 *                                                      NumPr. Never confused with the two gaps above.
 *   numbering: { present: true, type, numId, level, levelFormats, format }
 *     level            integer (Bridge-read level index) or null (B19 gate note: null IS a measured
 *                       value here, not a gap -- docx-driver.cjs's own validNumbering accepts it)
 *     levelFormats      the 9-slot internal per-level format array (EO_INTERNAL_DEPENDENCY gate,
 *                       inventory.cjs:170), or null when that ONE gate did not verify -- independent
 *                       of `format` below (a DIFFERENT gate; one failing never hides the other)
 *     format            each of numFmt/lvlText/suff/lvlJc/start/color/font individually: the measured
 *                       ToJSON value, or 'UNOBSERVABLE:<field>-not-set' when that ONE key was absent
 *                       (inventory.cjs:175-181 already strips anything not independently re-validated
 *                       -- this projection invents nothing beyond what that layer already decided was
 *                       safe to keep). `start` in practice is almost always present: the driver's own
 *                       OOXML-measured default-is-1 rule (docx-driver.cjs:268-275, W07-7 probe) fills
 *                       it in whenever the key was omitted FOR THAT reason -- `format` itself is only
 *                       `'UNOBSERVABLE:numbering-format-not-read'` (the WHOLE object, not per field)
 *                       when the ToJSON read did not run on this paragraph at all (a bridge/runtime
 *                       gap distinct from the per-field case). `color`/`font` (GH #319): the bullet
 *                       glyph's OWN rPr, '#RRGGBB' | 'auto' | font-family string -- absent (named)
 *                       on a level whose glyph was never explicitly set, never guessed from a style.
 *
 * Shared-numId semantics (SHARED_NUMID_OBSERVABLE): every item's own `numId` IS the observable
 * relationship -- a caller verifying a #248 numbering-definition write groups this operation's own
 * `items` by `numId` and checks every member changed together (the SAME multiset families/
 * numbering.cjs's own verifyPreservation (numbering.cjs:282-305) already builds server-side for its
 * L3 check; this projection does not pre-group, the same "raw per-item, caller aggregates" convention
 * read_runs/read_drawings already use -- grouping 20-200 named items client-side is not a capability
 * gap, so no new grouped shape is added here).
 *
 * DIRECT_INTERNAL_FALLBACK=0: the numId/level/levelFormats/format read is EXCLUSIVELY the Word Bridge
 * capability docx.numbering.levelFormat.read/v1 (docx-driver.cjs:238) plus the PUBLIC
 * ApiNumbering.ToJSON() (docx-driver.cjs:249-278, gated on `numbering.present === true` from that SAME
 * bridge read) -- "this driver no longer touches the internal per-level format reader at all... never
 * a direct-internal fallback" (docx-driver.cjs:232-237, the W-B1920-C1 cutover's own comment). This
 * projection calls neither driver method nor any internal getter itself; it only re-shapes
 * inventory.cjs's already-computed, already-gated `numbering` field.
 */
function numberingTypeOf(block, n) {
  if (n.present === true) return block && block.kind === 'list' ? (block.ordered ? 'numbered' : 'bullet') : 'UNOBSERVABLE:list-block-missing';
  return 'normal';
}
function numberingFormatFieldsOf(fmt) {
  if (!fmt || typeof fmt !== 'object') return 'UNOBSERVABLE:numbering-format-not-read';
  const field = k => (Object.prototype.hasOwnProperty.call(fmt, k) ? fmt[k] : `UNOBSERVABLE:${k}-not-set`);
  // GH #319: `color`/`font` -- the bullet glyph's OWN rPr (colour/typeface), the SAME
  // per-field-named-UNOBSERVABLE discipline as every other key here; absent on a level whose
  // glyph was never explicitly coloured/fonted (the DS still renders a default, this just never
  // claimed one).
  return { numFmt: field('numFmt'), lvlText: field('lvlText'), suff: field('suff'), lvlJc: field('lvlJc'), start: field('start'), color: field('color'), font: field('font') };
}
function numberingOfUnit(kind, block, n) {
  if (!n) return { kind, numbering: null, numberingGap: 'unread' };
  const isListItem = kind === 'list_item';
  if (isListItem ? n.present !== true : n.present !== false) return { kind, numbering: null, numberingGap: 'inconsistent' };
  if (!isListItem) return { kind, numbering: { present: false } };
  return { kind, numbering: {
    present: true, type: numberingTypeOf(block, n), numId: n.numId || null, level: n.level === undefined ? null : n.level,
    levelFormats: n.levelFormats || null, format: numberingFormatFieldsOf(n.format),
    // GH #293 N5: the driver's abstractId is NOT reported -- it is session-local (LIVE: '1_69' before a save + reopen, '700' after,
    // the same definition), so as a read field it would claim a change nobody made. The write guards compare it within one session.
  } };
}
function numberingUnitsOf(blocks) {
  const out = [];
  for (const b of blocks) {
    if (b.kind === 'list') for (const item of b.items || []) out.push({ text: item.text, ...numberingOfUnit('list_item', b, item.numbering) });
    else if (b.kind === 'paragraph' || b.kind === 'heading') out.push({ text: b.text, ...numberingOfUnit(b.kind, b, b.numbering) });
  }
  return out;
}

/**
 * GH #224 (DOCX P2 READ, docs/GH224-STYLE-DEFINITIONS-READ-DECISION.md): read_styles. A plain re-shape of the
 * canonical inventory's `document.styles` (inventory.cjs, keyed by style NAME, never styleId) -- NO new driver
 * read: the driver's styleOf (docx-driver.cjs, W-10) already measured every field below and the style-definition
 * family's own verification consumes the SAME map.
 *
 *   { styles: null }                          -- the style map was never read (no document / stylesUnreadable): a gap, NOT "no styles"
 *   { styles: [{ name, identity, text, paragraph }] }   -- in the inventory's own (GetAllStyles) order
 *     identity   { name, basedOn, next, link, styleType, basedOnName, nextName, linkName } or null when the style's ToJSON was unreadable (then text/paragraph
 *                carry 'UNOBSERVABLE:no-readable-ToJSON' per field -- the driver's own value, passed through)
 *     text       { bold, size (pt), color (hex | 'auto'), italic, underline, strike, fontFamily, language (GH #324: rPr.lang.val, BCP-47-ish tag) }
 *     paragraph  { align, indentLeft (pt), spacingAfter (pt) }
 *     each field: a measured value | 'inherited' (NOT set on this definition -- the base-style chain is NOT
 *                 resolved here, so it is NOT a value) | 'UNOBSERVABLE:<reason>'
 *   { name, gap: 'unread' }                    -- a name the enumeration listed but whose definition the driver could
 *                                                 not read back (GetStyle(name) did not return that name): named, not dropped
 *
 * SCOPE and what is NOT claimed: the list is the doc.GetAllStyles() enumeration (the built-in/default styles and any
 * custom style that enumeration happens to list); a session-created custom style GetAllStyles() is blind to (W-10
 * run3) is absent and `scope` says so. The result is the style DEFINITION -- it never claims the EFFECTIVE rendered
 * appearance of a paragraph that uses a style (a modified style's rendering is a different, unproven axis).
 */
function stylesOfDocument(document, args) {
  const names = args && Array.isArray(args.names) ? args.names : null;
  const map = document && document.styles;
  if (names) {
    // GH #224b: name-targeted mode -- exactly the requested names, in the REQUEST order, each read through doc.GetStyle(name) (the targeted query merged them into the style map). A name whose
    // GetStyle(name) did not return a style of that name is { name, gap: 'not-found' }: the style does not exist OR the lookup failed -- the driver cannot tell the two apart (GetStyle falls back to Normal).
    const scope = 'name-targeted doc.GetStyle(name) read of exactly the requested names, in request order (also covers a style GetAllStyles() is blind to); "not-found" = GetStyle(name) returned no style of that name; definition only, not effective rendered appearance';
    if (!map || typeof map !== 'object') return { styles: null, scope };
    return { styles: names.map(name => { const st = Object.prototype.hasOwnProperty.call(map, name) ? map[name] : null; return st ? { name, identity: st.identity, text: st.text, paragraph: st.paragraph } : { name, gap: 'not-found' }; }), scope };
  }
  const scope = 'doc.GetAllStyles() enumeration (a custom style it is blind to is not listed); definition only, not effective rendered appearance';
  if (!map || typeof map !== 'object') return { styles: null, scope };
  return { styles: Object.entries(map).map(([name, st]) => (st ? { name, identity: st.identity, text: st.text, paragraph: st.paragraph } : { name, gap: 'unread' })), scope };
}

/**
 * GH #222 (DOCX P1 READ, docs/GH222-TABLE-FORMAT-READ-DECISION.md): the product-side table-level
 * `format` -- an ADDITIVE field next to `rows` (never replacing it; the cell-level format/
 * paraFormats shape read_tables already returned is untouched). Six axes: borders (top/bottom/
 * left/right/insideH/insideV: value/sz/color), shading, cellMargins (top/right/bottom/left),
 * indent, width, style (identity + name). The source values are inventory.cjs's own
 * tableFormatOf() output (W04-4, src/adapters/docx/inventory.cjs:267-278) -- already measured,
 * per-field UNOBSERVABLE:<reason> on a failed read, `null` on a genuinely absent property; this
 * projection passes borders/shading/cellMargins/indent/width through AS-IS (no re-derivation, no
 * raw Builder object -- inventory.cjs already stripped that) and only adds the style NAME
 * resolution below. Never touches `t.format.style`'s own scalar shape: families/table-format.cjs's
 * write-side verification (fieldMatches 'style' case, line ~182) compares that value directly
 * against a resolved styleId and must keep seeing the SAME scalar it always has.
 */
const STYLE_LIST_UNREAD = 'UNOBSERVABLE:style-list-unread';
const STYLE_ID_NOT_LISTED = 'UNOBSERVABLE:style-id-not-in-list';
/** The REVERSE of table-format.cjs's own resolveStyleId() (name -> id, write side): id -> name,
 * against the SAME per-document tableStyles list (read BEFORE any dispatch). A per-field gap is
 * never guessed: an unread id propagates its own reason (the name could not be resolved either,
 * for the SAME reason); a measured `null` id (no style set) resolves to a measured `null` name --
 * both "no style", neither a read failure; a measured id absent from an unread/missing list is its
 * own distinct, named gap (the id IS known, only the name lookup failed).
 *
 * MEASURED (DS 9.3.5 W04 LIVE evidence, docs/evidence/docx-w04-table-format-live-acceptance-
 * rebased-PASS-20261012.json): the real tblStyle id is itself a STRING ("701", table-format.cjs's
 * own comment at line ~175 says the same -- "String() on both sides"). The gap-check below must
 * therefore key on the UNOBSERVABLE: PREFIX, never on `typeof === 'string'` -- a naive type check
 * would misread every real measured id as a gap. */
function styleNameOf(tableStyles, idVal) {
  if (typeof idVal === 'string' && idVal.startsWith('UNOBSERVABLE:')) return idVal; // propagate the id's own reason
  if (idVal === null) return null; // measured: no style set on this table
  if (!Array.isArray(tableStyles)) return STYLE_LIST_UNREAD; // tableStyles itself is a string (unread) or missing
  const hit = tableStyles.find(s => String(s.styleId) === String(idVal));
  return hit ? hit.name : STYLE_ID_NOT_LISTED;
}
const tableFormatOf = (t, tableStyles) => ({ borders: t.format.borders, shading: t.format.shading, cellMargins: t.format.cellMargins,
  indent: t.format.indent, width: t.format.width, style: { id: t.format.style, name: styleNameOf(tableStyles, t.format.style) } });

/**
 * GH #226 3: the notes of a document, per note: { paragraphs, text (paragraphs joined by a newline), complete, stop }, from the driver's GetNext() chain
 * (inventory.cjs footnoteChains/endnoteChains). A note whose chain is not TRUSTED (complete=false: no GetNext | error | overrun-suspected | bound) is
 * NAMED -- its `unobservable` carries 'UNOBSERVABLE:note-chain-<stop>' and its text is only what was read, never a guessed full text. `complete` is true
 * only when EVERY note of both kinds is complete. An unread kind (null) stays null: the read is not complete.
 */
function notesOfDocument(document) {
  const one = list => (Array.isArray(list)
    ? list.map(c => ({ paragraphs: [...c.paragraphs], text: c.paragraphs.join('\n'), complete: c.complete === true, stop: c.stop,
      ...(c.complete === true ? {} : { unobservable: `UNOBSERVABLE:note-chain-${c.stop}` }) }))
    : null);
  const footnotes = document ? one(document.footnoteChains) : null;
  const endnotes = document ? one(document.endnoteChains) : null;
  const all = [...(footnotes || []), ...(endnotes || [])];
  return { footnotes, endnotes, complete: footnotes !== null && endnotes !== null && all.every(n => n.complete) };
}

/**
 * GH #268b: read_images. A plain field-select over inventory.cjs's own document.images (the driver's page-side projection of ApiDrawing.ToJSON, docx-images-read.cjs): per image { index, part, alt,
 * title, placement: 'inline' | 'floating', wrap, widthEmu, heightEmu, behindDoc, hRel, hAlign, hOffset, vRel, vAlign, vOffset, distT, distB, distL, distR, paragraph, paragraphIndex }, each a read
 * value, null (genuinely absent) or a named 'UNOBSERVABLE:<reason>'. GH #426 U2 (LIVE, prod /7): distT/B/L/R are EMU, read the SAME flat ToJSON shape as hOffset/vOffset -- there is no dedicated
 * getter (LIVE-measured no-such-method); the engine's own value may be off by up to 1 EMU from the stored wp:anchor attribute (a ToJSON serialization rounding artefact, not a write failure).
 * `paragraphIndex` (GH #317 follow-up) is
 * the paragraph's index inside its own part (the same docPr.id part-join; null inside a table cell) -- `paragraph` is GetText(), which drops a real tab. A wholly unread list is `images: null` with the
 * reason in `gap`. SCOPE (GH #306b, LIVE-measured -- the old "header / footer not listed" claim was FALSE): doc.GetAllImages() lists EVERY image in the main document content, table cells, AND every
 * section's header/footer part+variant. `part` names which, joined back to GetAllImages() by ToJSON's own docPr.id -- identity (===) was LIVE-measured FALSE on the real DS first (0/3 matched even
 * within one synchronous execution -- the fourth wrapper-identity-never-matches instance); docPr.id was then LIVE-measured readable+unique on both enumerations with matching id-sets, valid only
 * within one callCommand (never the stored XML docPr id, never persisted). GH #375 (LIVE r1): a single row's id missing from one side (e.g. a group-shape child -- see below) now only
 * fails closed THAT row's own part/paragraphIndex ('UNOBSERVABLE:part-docpr-id-unreadable / -duplicate / -not-found-in-walk / -duplicate-in-walk'), never every row in the response. GH #375 also
 * found (and the U1 source-reading corrected on this point) that an INLINE Picture Content Control's image IS listed here already (LIVE-confirmed); the remaining gap is a GROUP-SHAPE (or
 * locked-canvas) child, which `doc.GetAllImages()` never reports at all -- those are now surfaced in a SIBLING field, `groupShapeImages` (below), never inserted into this array (its `index` is the
 * only key every image write intent resolves against; a group child never gets one). The image BYTES are never part of the result (the projection drops them page-side).
 */
function imagesOfDocument(document) {
  const scope = 'doc.GetAllImages() of the main document content, table cells, and every section\'s header/footer part+variant (LIVE PASS); a part field labels which, joined back to GetAllImages() by ToJSON\'s own docPr.id (LIVE PASS: readable+unique on both enumerations, matching id-sets, valid only within one callCommand -- identity (===) was LIVE-measured FALSE on the real DS first); if a row\'s own id is unreadable, duplicated on the GetAllImages() side, or has no exact 1:1 counterpart in the walk, THAT row\'s part/paragraphIndex is a named UNOBSERVABLE gap (never a guess, and never costs any OTHER row its own part/paragraphIndex); inline Picture Content Control images ARE listed here (LIVE-confirmed, GH #375); a group-shape (or locked-canvas) child image is NOT -- it is listed instead in the sibling `groupShapeImages` array, the SAME per-row shape as `images` (alt/title/placement/wrap/widthEmu/heightEmu/paragraph/paragraphIndex/part) minus `index`, deliberately, since no image write intent can resolve one; alt / title / placement / wrap / size from the public ApiDrawing.ToJSON() projected page-side; the image bytes never leave the editor; the docPr id / name are NOT part of the row (g268v1 LIVE: session-local random values that differ from the saved docPr id / name, read internally only as the part-join key, never exposed) -- index is the only key, valid within ONE read';
  const imgs = document ? document.images : undefined;
  const groupImgs = document ? document.groupShapeImages : undefined;
  // GH #485 U2: `linkedImages` -- a DOCUMENT-LEVEL list of { relationshipId, target } for every
  // externally-linked (TargetMode=External) image relationship in the STORED package, read
  // package-side (readOnce's own linked-image branch, never the live engine, which cannot see
  // link info at all -- see that branch's own header comment). A per-row `linked` flag on `images`/
  // `groupShapeImages` would need to join a relationship id back to a SPECIFIC live row, and
  // nothing here makes that join non-guessed (the SAME docPr.id instability this file already
  // documents above), so this stays its own, separate field, never merged into either array.
  const linkedImgs = document ? document.linkedImages : undefined;
  const linkedImages = Array.isArray(linkedImgs) ? linkedImgs.map(r => ({ ...r })) : (typeof linkedImgs === 'string' ? linkedImgs : 'UNOBSERVABLE:unread');
  // GH #440 U2 kor4 (decision B, zero): `imagePlacementAlignRead` -- whether
  // each BODY, FLOATING row's own hAlign/vAlign (already inside `images[]` above) came from the
  // stored word/document.xml (reconciled) or stayed on the live ToJSON value (unreconciled, named
  // reason) -- additive, document-level, undefined when this read never ran the attach at all
  // (images itself unread).
  const placementAlignRead = document && document.imagePlacementAlignRead ? { ...document.imagePlacementAlignRead } : undefined;
  // GH #447/#448 U1: `imageZOrderRead` -- the SAME additive, document-level
  // shape as imagePlacementAlignRead above, for `relativeHeight` (already inside `images[]`,
  // the SAME spread as every other field) -- stored-package only, no live equivalent exists.
  const zOrderRead = document && document.imageZOrderRead ? { ...document.imageZOrderRead } : undefined;
  // structured image addressing: `imageIdRead` -- the SAME additive document-level record for the per-row `imageId`: { source, reconciled, reason, count, anchor } (anchor = the state fingerprint a write may carry as selector.idAnchor)
  const idRead = document && document.imageIdRead ? { ...document.imageIdRead } : undefined;
  if (Array.isArray(imgs)) return { images: imgs.map(r => ({ ...r })), groupShapeImages: Array.isArray(groupImgs) ? groupImgs.map(r => ({ ...r })) : (typeof groupImgs === 'string' ? groupImgs : 'UNOBSERVABLE:unread'), linkedImages, ...(placementAlignRead ? { imagePlacementAlignRead: placementAlignRead } : {}), ...(zOrderRead ? { imageZOrderRead: zOrderRead } : {}), ...(idRead ? { imageIdRead: idRead } : {}), scope };
  return { images: null, gap: typeof imgs === 'string' ? imgs : 'UNOBSERVABLE:unread', groupShapeImages: Array.isArray(groupImgs) ? groupImgs.map(r => ({ ...r })) : (typeof groupImgs === 'string' ? groupImgs : 'UNOBSERVABLE:unread'), linkedImages, scope };
}

/**
 * GH #420 U2: read_content_controls. A plain field-select over inventory.cjs's own document.contentControls
 * (the driver's page-side projection, docx-content-controls-read.cjs): per control
 * { tag, alias, lock, classType, type, checkboxChecked, dropdownItems, dropdownSelectedValue, dateIso, paragraph, blockPosition },
 * each a read value, null (genuinely absent / not this control's type), or a named 'UNOBSERVABLE:<reason>'.
 * `type` is derived from the TYPED PROBE RESULTS (IsCheckBoxChecked/IsDropDownList/GetDate), never from the
 * visible text. `blockPosition` is a measured number for a block-level control (GH #420 U2 LIVE, prod /7:
 * GetPosInParent() confirmed), or a named UNOBSERVABLE string if that getter is missing/throws/returns a
 * non-number. `dropdownItems` is a measured array of {displayText, value} (GH #420 U2 round 2 LIVE:
 * GetDropdownList().GetListPr().ListItems) for a dropdown, null otherwise. `dropdownSelectedValue` is
 * STILL UNCONDITIONALLY a named UNOBSERVABLE string for a dropdown (GetListPr() also carries a LastValue
 * index, but whether it reliably names the SELECTED item is not yet confirmed) -- never null, never a
 * guessed value. `paragraph` is only populated for an inline-level control (GetParentParagraph().GetText());
 * a wholly unread list is `contentControls: null` with the reason in `gap`.
 */
function contentControlsOfDocument(document) {
  const scope = 'doc.GetAllContentControls() of the main document content (GH #420 U1/U2 LIVE, prod /7); per control the PUBLIC GetTag/GetAlias/GetLock/GetClassType, and `type` derived from the typed probe results (IsCheckBoxChecked/IsDropDownList/GetDate), never the visible text; blockPosition is a measured number (GetPosInParent(), GH #420 U2 LIVE) or a named UNOBSERVABLE; dropdownItems is a measured array of {displayText,value} (GetDropdownList().GetListPr().ListItems, GH #420 U2 round 2 LIVE); dropdownSelectedValue (GH #421 round 2) is the item whose DisplayText matches the control\'s own visible text, or a named UNOBSERVABLE gap, never GetListPr()\'s own LastValue; paragraph is populated for inline-level controls only (GetParentParagraph().GetText())';
  const ccs = document ? document.contentControls : undefined;
  if (Array.isArray(ccs)) return { contentControls: ccs.map(r => ({ ...r })), scope };
  return { contentControls: null, gap: typeof ccs === 'string' ? ccs : 'UNOBSERVABLE:unread', scope };
}

/**
 * GH #429: read_core_properties. docProps/core.xml -- a LIVE decision: EVERY field comes from the
 * STORED package (replaced directly in readOnce's own read_core_properties branch, NOT through
 * docx adapter.cjs's enrichObservation hook -- see readOnce's own comment for why -- via the
 * broker's nc-webdav-broker-v2 'get' op with the caller's own token), NEVER the live engine's
 * doc.GetCore() -- the U1 LIVE finding proved a fresh session's own GetLastModifiedBy/GetModified
 * answer the FIXTURE's original metadata, not the document's actual saved state, and the SAME
 * distrust now applies to every field for consistency (one source of truth, not a per-field mix).
 * { title, subject, keywords, creator, lastModifiedBy, created, modified }: a field is its own
 * measured string, or 'absent' (the field is simply not present in the saved XML -- core-xml.cjs's
 * own parseCoreXml returns null for it, never an empty string, which would be indistinguishable
 * from an intentionally cleared field). If the enrichment itself could not run at all, readOnce
 * refuses the WHOLE call before this projection is ever reached -- it never falls back to
 * doc.GetCore() -- so `core` here is never null/gap; by the time this runs, the stored read
 * already succeeded.
 */
function coreOfDocument(document) {
  const core = document ? document.core : null;
  const absentIfNull = v => (v === null || v === undefined ? 'absent' : v);
  return {
    core: {
      title: absentIfNull(core && core.title),
      subject: absentIfNull(core && core.subject),
      keywords: absentIfNull(core && core.keywords),
      creator: absentIfNull(core && core.creator),
      lastModifiedBy: absentIfNull(core && core.lastModifiedBy),
      created: absentIfNull(core && core.created),
      modified: absentIfNull(core && core.modified),
    },
  };
}

/**
 * GH #430: read_note_numbering. Per-section footnote/endnote numbering, parsed in readOnce's own
 * read_note_numbering branch from the STORED package (note-numbering-xml.cjs's parseNoteNumbering)
 * -- NEVER the live engine (GH #412 LIVE CONFIRMED: ApiDocument/ApiSection expose zero public
 * footnote/endnote-numbering methods, read or write, at either level, so there is no live value to
 * prefer or fall back to). `sections`: one entry per section, in document order --
 * { sectionIndex, footnote, endnote }, each of footnote/endnote already resolved PER FIELD
 * (numFmt/numStart/numRestart/pos), each field its own { value, source }, source one of
 * 'section' | 'document' | 'absent' -- never re-derived here, only passed through. If the
 * enrichment itself could not run at all, readOnce refuses the WHOLE call before this projection is
 * ever reached (note-numbering-stored-read-unavailable) -- so `sections` here is never null; by the
 * time this runs, the stored read already succeeded.
 */
function noteNumberingOfDocument(document) {
  const sections = document ? document.noteNumbering : null;
  return { sections: Array.isArray(sections) ? sections : [] };
}

/**
 * GH #269b: the comments of the main document, one row per top-level comment: { id, text, author, userId, timeUtc (UTC ms), quote, resolved, replies: [{ text, author, userId }], anchor }.
 * Every field is a measured value or a NAMED 'UNOBSERVABLE:<reason>'. `quote` is the
 * text at CREATION time (docs/GH269-DOCX-COMMENTS-READ-WRITE-RESEARCH.md 2.). `comments` null = the read did not happen (never an empty list); `complete` is true only when
 * the list was read and no field of any row is NAMED unobservable.
 *
 * GH #484 U7: `anchor` is NO LONGER unconditionally a bare gap. readOnce's own stored-package
 * override (read-tools.cjs, the `read_comments` branch above `f.project`) already resolves each
 * `document.comments[i].anchor` -- to `comment-anchor-xml.cjs`'s `resolveLiveCommentAnchors` result
 * (an object) or one of its named gap strings -- BEFORE this projection ever runs; `c.anchor`
 * falls back to `COMMENT_ANCHOR_GAP` only if that override never ran at all (a caller that builds
 * a `document` object directly, never through readOnce's own read_comments path). Because
 * `anchor` can now be a genuine resolved object, it is NO LONGER exempted from the `complete`
 * check below -- a comment whose anchor could have been resolved but came back a named gap now
 * counts toward incompleteness, the same as every other field here (the old exemption existed
 * only because `anchor` was, before this unit, structurally incapable of ever being anything
 * else).
 */
const COMMENT_ANCHOR_GAP = 'UNOBSERVABLE:no-public-anchor-getter';
function commentsOfDocument(document) {
  const list = document ? document.comments : null;
  if (!Array.isArray(list)) return { comments: null, complete: false };
  const rows = list.map(c => ({ id: c.id, text: c.text, author: c.author, userId: c.userId, timeUtc: c.timeUtc, quote: c.quote, resolved: c.solved,
    replies: Array.isArray(c.replies) ? c.replies.map(r => ({ text: r.text, author: r.author, userId: r.userId })) : c.replies, anchor: typeof c.anchor !== 'undefined' ? c.anchor : COMMENT_ANCHOR_GAP }));
  const named = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;
  const clean = rows.every(r => !Object.entries(r).some(([k, v]) => named(v) || (k === 'replies' && Array.isArray(v) && v.some(x => Object.values(x).some(named)))));
  return { comments: rows, complete: clean };
}

/** GH #441 U2: one row's `textbox` -- { insetsEmu { left, top, right, bottom }, verticalAlign, paragraphs[] } from the STORED package (a null inset / verticalAlign = not stored, the
 * document default applies), `null` for a shape that is not a text box, or ONE named gap string when the stored read or the positional join could not be confirmed. */
function textboxOf(list, i) {
  if (Array.isArray(list)) return list[i] === undefined ? 'UNOBSERVABLE:textbox-unread' : list[i];
  return typeof list === 'string' ? list : 'UNOBSERVABLE:textbox-unread';
}

/** GH #379: read_shapes -- a field-select over document.shapes (shapeRowOf, docx-shapes-read.cjs). Groups the placement fields
 * the SAME way insert_shape's own retry-identity reads them (drawingType/wrapType/behindDoc/hRel/hAlign/hOffset/vRel/vAlign/vOffset) into one `placement` object;
 * every other field (preset/fill/stroke/text/size/paragraph/previous) is passed through as-is, each already carrying its own
 * NAMED gap where unread (docx-shapes-read.cjs / inventory.cjs shapeRowOf). */
function shapesOfDocument(document) {
  const list = document ? document.shapes : null;
  const groupsView = document && document.shapeGroups !== undefined ? (Array.isArray(document.shapeGroups) ? { groups: document.shapeGroups } : { groups: null, groupsGap: document.shapeGroups }) : {};
  if (!Array.isArray(list)) return { shapes: null, gap: typeof list === 'string' ? list : 'UNOBSERVABLE:unread', ...groupsView };
  // GH #440 U2 kor4 (decision B/D, zero): `shapePlacementAlignRead` -- the SAME
  // reconciliation summary as read_images' imagePlacementAlignRead, for the shapes' own
  // hAlign/vAlign (already folded into `placement` below).
  const placementAlignRead = document && document.shapePlacementAlignRead ? { ...document.shapePlacementAlignRead } : undefined;
  // GH #447/#448 U1: `shapeZOrderRead` -- the SAME additive summary, for
  // `relativeHeight` (folded into `placement`, alongside behindDoc -- the SAME z-order field
  // family, stored-package only, no live equivalent exists).
  const zOrderRead = document && document.shapeZOrderRead ? { ...document.shapeZOrderRead } : undefined;
  return { shapes: list.map(r => ({
    index: r.index, text: r.text, preset: r.preset, widthEmu: r.widthEmu, heightEmu: r.heightEmu, fill: r.fill, stroke: r.stroke,
    paragraph: r.paragraph, previous: r.previous,
    placement: { drawingType: r.drawingType, wrapType: r.wrapType, behindDoc: r.behindDoc, relativeHeight: r.relativeHeight === undefined ? null : r.relativeHeight, hRel: r.hRel, hAlign: r.hAlign, hOffset: r.hOffset, vRel: r.vRel, vAlign: r.vAlign, vOffset: r.vOffset },
  })).map((row, i) => ({ ...row, textbox: textboxOf(document.shapeTextBoxes, i), ...lineViewOf(row, document.shapeLineProps, i) })), ...(placementAlignRead ? { shapePlacementAlignRead: placementAlignRead } : {}), ...(zOrderRead ? { shapeZOrderRead: zOrderRead } : {}), ...groupsView };
}

/** GH #443 U2: stroke.dash + flipH / flipV from the STORED package (null = not stored); ONE named gap string when the stored read / join could not be confirmed; a gap `stroke` stays as it is. */
function lineViewOf(row, list, i) {
  if (list === undefined) return {};
  const gap = typeof list === 'string' ? list : (Array.isArray(list) && list[i] === undefined ? 'UNOBSERVABLE:line-unread' : null);
  const entry = gap === null ? list[i] : null;
  const rowGap = typeof entry === 'string' ? entry : gap;   // GH #443 U2 round 3: ONE row can be a named gap while the others read
  const lp = rowGap === null ? entry : null;
  const dash = rowGap === null ? lp.dash : rowGap;
  const base = { stroke: row.stroke && typeof row.stroke === 'object' ? { ...row.stroke, dash } : row.stroke, flipH: rowGap === null ? lp.flipH : rowGap, flipV: rowGap === null ? lp.flipV : rowGap };
  // GH #444 U2: a LINE / straight-connector row also carries endpoints / rotation / connection (the stored read, or the SAME named gap); any other row does not get them
  if (!(row.preset === 'line' || row.preset === 'straightConnector1')) return base;
  return { ...base, endpoints: rowGap === null ? lp.endpoints : rowGap, rotation: rowGap === null ? lp.rotation : rowGap, connection: rowGap === null ? lp.connection : rowGap };
}

/** GH #379: read_charts -- a field-select over document.charts (chartRowOf, docx-charts-read.cjs); every field already carries
 * its own NAMED gap where unread (title cross-check disagreement, legend read failure, etc). */
function chartsOfDocument(document) {
  const list = document ? document.charts : null;
  if (!Array.isArray(list)) return { charts: null, gap: typeof list === 'string' ? list : 'UNOBSERVABLE:unread' };
  // GH #454 U2: `format` (plot / axes / series fill, line, marker, data labels / legend / title / workbook agreement) from the STORED package, additive: absent unless the read attached `chartFormat`; an array = one entry per chart
  // (a format object, or that chart's own named gap), a string = ONE named gap for every chart (no package source / unreconciled join) -- never a guess
  const fmt = document && document.chartFormat !== undefined ? document.chartFormat : undefined;
  return { charts: list.map((r, i) => ({ index: r.index, type: r.type, widthEmu: r.widthEmu, heightEmu: r.heightEmu, paragraph: r.paragraph, previous: r.previous, series: r.series, categories: r.categories, title: r.title, legend: r.legend, ...(fmt === undefined ? {} : { format: Array.isArray(fmt) ? (fmt[i] === undefined ? null : fmt[i]) : fmt }) })) };
}

/** GH #418: read_text's own document-level summary -- lets a caller see BEFORE issuing a write
 * whether the document carries anything tracked, without a separate read. `null` (not `{trackModeOn:
 * null, ...}`) when the underlying read never attempted this at all (inv.document.trackChanges
 * undefined) -- the SAME undobserved-vs-confirmed-clean distinction the write-side gate makes. */
function trackChangesSummaryOf(document) {
  const tc = document && document.trackChanges;
  if (tc === undefined) return null;
  if (!tc || typeof tc !== 'object' || typeof tc.trackModeOn !== 'boolean' || !Number.isInteger(tc.pendingRevisionCount)) {
    return { trackModeOn: null, pendingRevisionCount: null };
  }
  return { trackModeOn: tc.trackModeOn, pendingRevisionCount: tc.pendingRevisionCount };
}

/**
 * GH #468 (Track Changes 1/10, parent #467): read_text's document-level `views` -- the parent's
 * three named views (`original`: every change rejected; `final`: every change accepted, GH #418's
 * own `text`; `markup`: with the changes, `{+inserted+}`/`{-deleted-}` marked), joined from the
 * ALREADY-PROJECTED `blocks[]` (never re-derives from the raw inventory). `null` when trackChanges
 * was never confirmed read, OR was asked and could not be confirmed (the driver's own
 * 'UNOBSERVABLE:...' string) -- the SAME "not asked" vs "asked, could not confirm" distinction
 * `trackChangesSummaryOf` makes, both landing on `null` here because NEITHER lets this function
 * safely build or safely skip a views object. `{ identical: true }` (review point 2) when
 * `pendingRevisionCount` is confirmed zero -- nothing to join, the three views ARE `text`.
 *
 * Review point 1 (the most important one): a views object this function DOES build always
 * carries `complete`/`incompleteBlocks` -- `complete: true` only when NO block below was flagged.
 * A paragraph/heading whose OWN exclusion was ambiguous (`insertionTextAmbiguous`/
 * `revisionTextAmbiguous`, textOf's own flags, never re-derived here) contributes its RAW,
 * unresolved text to `original`/`final` -- the views must never silently imply a resolution that
 * textOf itself refused to make. A table cell or list item carries no run breakdown at all (the
 * SAME v1 boundary `textOf`'s own branches document), so it is ALWAYS named incomplete in this
 * branch (which only runs when `pendingRevisionCount > 0` SOMEWHERE in the document -- the
 * `=== 0` fast path above already covers the no-table/list-flag-as-noise case).
 *
 * Blocks are joined with a blank line, the same separation `blocks[]` itself represents
 * structurally; a table's rows/cells are joined tab/newline, a list's items by line -- neither
 * join is itself part of the parent's symmetry requirement (that is about TEXT and AUTHOR and
 * the saved OOXML surviving a reopen, not about one particular flattening of many blocks into one
 * string), so a later unit may replace this join without touching `revisionInfoOf`'s own result.
 */
/**
 * GH #468 v3 (a v2 LIVE-run finding): how many of the document's TEXT-
 * bearing pending changes (`ctx.textAdd`/`ctx.textRem` -- NOT `pendingRevisionCount` itself,
 * which also counts format-only entries no TEXT view could ever carry) are found ANYWHERE in
 * some block's RAW text at all, independent of whether `revisionInfoOf` went on to resolve or
 * flag them ambiguous. The live bug this catches: a tracked deletion whose text the engine's own
 * GetText() already excludes before `revisionInfoOf` ever sees it (measured live: track-on, the
 * deleted word absent from `original`/`final`/`markup` alike) is INVISIBLE to the existing
 * per-block logic -- `rawText.indexOf(e.text) >= 0` never matches, so the entry becomes neither a
 * resolved revision nor an ambiguity flag; nothing names it missing. `rawBlocks` are the ORIGINAL,
 * unprojected blocks (the ones `revisionInfoOf` itself reads `.text` from) -- not the serialized
 * output, whose paragraph/heading `.text` is already the "final" view with deletions excluded.
 */
// GH #480 U3 (parent #467, tracker #370): a table cell's or list item's own
// text-bearing pending change was never "located" by the scan below, even after GH #480 U2 A
// reconciled that cell/item against the stored package's own w:ins/w:del -- the two units read
// DIFFERENT fields of the SAME block (U2 A attaches `cellRevisions`/`itemRevisions`, already
// trusted for `views.original`/`markup`; the scan below only ever reads `.text`, which a
// table/list block never carries, GH #468's own v1 boundary). A change whose own text appears in
// a RECONCILED cell's/item's `cellRevisions`/`itemRevisions` now counts as located too -- the
// SAME reconciliation, never a new or weaker signal; an UNRECONCILED table/list carries neither
// field and stays invisible here exactly as before (the v1 boundary stays, for whatever U2 A
// itself could not reconcile).
const tableListRevisionTextHas = (rawBlocks, text) => rawBlocks.some(b => {
  if (b.kind === 'table' && Array.isArray(b.cellRevisions)) return b.cellRevisions.some(row => row.some(cell => cell.some(r => r.text === text)));
  if (b.kind === 'list' && Array.isArray(b.itemRevisions)) return b.itemRevisions.some(item => item.some(r => r.text === text));
  return false;
});
function locatedRevisionsOf(ctx, rawBlocks) {
  const entries = [...ctx.textAdd, ...ctx.textRem];
  if (!entries.length) return { located: 0, pending: 0 };
  const located = entries.filter(e => e.text && (rawBlocks.some(b => typeof b.text === 'string' && b.text.indexOf(e.text) >= 0) || tableListRevisionTextHas(rawBlocks, e.text))).length;
  return { located, pending: entries.length };
}

function trackChangesViewsOf(document, blocks, locateInfo) {
  const tc = document && document.trackChanges;
  if (tc === undefined) return null;
  // asked, could not confirm (the driver's own 'UNOBSERVABLE:...' string, or a malformed shape) --
  // the SAME "cannot safely say" outcome as never asked, for THIS purpose: a views object cannot
  // be built (nor safely skipped as "nothing pending") without a confirmed pendingRevisionCount.
  if (!tc || typeof tc !== 'object' || !Number.isInteger(tc.pendingRevisionCount)) return null;
  // GH #468 review (point 2, size): the overwhelmingly common case on a document with NOTHING
  // pending -- every block's own `text` already IS all three views, so this skips joining the
  // whole document three times over for no reason. `{ identical: true }` names the fast path
  // explicitly, rather than a caller having to notice an absent key means the same thing.
  if (tc.pendingRevisionCount === 0) return { identical: true };
  const original = []; const final = []; const markup = [];
  const incompleteBlocks = [];
  // GH #468 v3: a text-bearing pending change that no block even CONTAINS, named document-wide
  // (`index: null` -- unlike every other reason here, it is not attributable to one block index,
  // because the text that would locate it is exactly what is missing) -- this is checked and
  // pushed FIRST so the one real-world case that triggered it (the live run) sorts first too.
  if (locateInfo && locateInfo.located < locateInfo.pending) {
    incompleteBlocks.push({ index: null, reason: 'revisions-not-located', located: locateInfo.located, pending: locateInfo.pending });
  }
  blocks.forEach((b, index) => {
    // GH #468 review (point 1): a table cell or list item carries no run breakdown (the SAME v1
    // boundary textOf's own branches document) -- it CANNOT be resolved either way, so every one
    // is named incomplete HERE, in the branch that only runs when something IS pending somewhere
    // in the document (the `=== 0` fast path above already covers "nothing pending" -- flagging
    // every table/list unconditionally would be noise on a document with no tracked changes at
    // all, which is why the gate is pendingRevisionCount, not the mere presence of a table/list).
    // GH #480 U2 A (a LIVE finding, internal tracker): when attachTableListRevisionViews reconciled this
    // block against the stored package's own w:ins/w:del, `original`/`markup` are the SAME
    // reconstruction `reject_all_changes`/`accept_all_changes` already apply to the stored file
    // (measured LIVE to be correct there) -- `final` stays the live `text`/`items` join (unchanged
    // meaning), and the block is no longer incomplete. An UNRECONCILED table/list (no stored
    // package, or a live/stored mismatch -- attachTableListRevisionViews's own reason names
    // which) falls through to the ORIGINAL v1-boundary branch below, byte-identical to before
    // this unit: RAW text to every view, named incomplete.
    if (b.kind === 'table') {
      const t = b.rows.map(r => r.join('\t')).join('\n');
      if (Array.isArray(b.originalRows) && Array.isArray(b.markupRows)) {
        original.push(b.originalRows.map(r => r.join('\t')).join('\n'));
        final.push(t);
        markup.push(b.markupRows.map(r => r.join('\t')).join('\n'));
        return;
      }
      original.push(t); final.push(t); markup.push(t);
      incompleteBlocks.push({ index, reason: 'table-not-revision-processed' });
      return;
    }
    if (b.kind === 'list') {
      const t = b.items.join('\n');
      if (Array.isArray(b.originalItems) && Array.isArray(b.markupItems)) {
        original.push(b.originalItems.join('\n'));
        final.push(t);
        markup.push(b.markupItems.join('\n'));
        return;
      }
      original.push(t); final.push(t); markup.push(t);
      incompleteBlocks.push({ index, reason: 'list-not-revision-processed' });
      return;
    }
    original.push(b.original !== undefined ? b.original : b.text);
    final.push(b.text);
    markup.push(b.markup !== undefined ? b.markup : b.text);
    // GH #468 review (point 1, the most important one): a block whose OWN exclusion was ambiguous
    // contributes its RAW text to `original`/`final` here (textOf never resolved it either) -- the
    // views must not silently imply a resolution that was never made. `incompleteBlocks` is that
    // signal, read from the SAME flags textOf already carries (`insertionTextAmbiguous`/
    // `revisionTextAmbiguous`), never re-derived.
    if (b.insertionTextAmbiguous) incompleteBlocks.push({ index, reason: 'insertion-ambiguous' });
    if (b.revisionTextAmbiguous) incompleteBlocks.push({ index, reason: 'deletion-ambiguous' });
  });
  return { original: original.join('\n\n'), final: final.join('\n\n'), markup: markup.join('\n\n'),
    complete: incompleteBlocks.length === 0, incompleteBlocks };
}

/** GH #470: CHANGE_TYPE_OF/locateChangeBlock/derivedChangeIdentifier/trackedChangesListOf moved to inventory.cjs (imported above). */

/** GH #428 B3: read_text's/read_formatting's own document-level summary -- lets a caller see a
 * document's write-protection state before issuing a write, without a separate read. `null` (not an
 * object with every field null) when the underlying read never attempted this at all
 * (inv.document.protection undefined) -- the SAME unobserved-vs-confirmed distinction
 * trackChangesSummaryOf makes above. `rawEdit` is included ONLY when `edit` is `'unknown'` -- the
 * four measured modes' own names already carry the meaning; the raw number matters only when the
 * name does not. */
function protectionSummaryOf(document) {
  const p = document && document.protection;
  if (p === undefined) return null;
  if (!p || typeof p !== 'object' || typeof p.present !== 'boolean') {
    return { present: null, edit: null, enforcement: null };
  }
  return { present: p.present, edit: p.edit, enforcement: p.enforcement, ...(p.edit === 'unknown' ? { rawEdit: p.rawEdit } : {}) };
}
/** GH #422 v4 -- read_text's own document-level TOC identification, the SAME "never confirmed
 * vs confirmed-present" convention trackChangesSummaryOf uses above: `inv.document.toc` is
 * already `{present:true,index,gallery}` or `null` (inventory.cjs's own tocOf -- never a guess
 * from PAGEREF text), so this is a direct pass-through, not a new read. */
const tocSummaryOf = document => (document ? (document.toc === undefined ? null : document.toc) : null);

const DOCX_PROJECTIONS = Object.freeze({
  read_text: inv => {
    const ctx = trackChangesContextOf(inv.document, inv.blocks);
    const blocks = inv.blocks.map(b => ({ kind: b.kind, ...(b.kind === 'heading' ? { level: b.level } : {}),
      ...(b.kind === 'list' ? { ordered: b.ordered, items: b.items.map(i => i.text) } : {}), ...textOf(b, ctx), fingerprint: b.locator.fingerprint }));
    // GH #468 v3: locatedRevisionsOf reads the ORIGINAL, unprojected inv.blocks (rawText), not the
    // serialized `blocks` above -- see its own doc comment for why that distinction matters.
    return { blocks, trackChanges: trackChangesSummaryOf(inv.document),
      views: trackChangesViewsOf(inv.document, blocks, locatedRevisionsOf(ctx, inv.blocks)), protection: protectionSummaryOf(inv.document),
      toc: tocSummaryOf(inv.document),
      crossReferenceRead: inv.document && inv.document.crossReferenceRead ? inv.document.crossReferenceRead : null,   // GH #423 U2: how the cross-references' cached results were read (null = not attempted)
      // Positional attach (tightening 1 of the design decision): named, document-wide, so a caller
      // can tell WHY a block's own null fields are null (positional attach not provable) rather
      // than inferring it. `attachModeReason` is null only when `attachMode` is 'positional'.
      attachMode: inv.attachMode, attachModeReason: inv.attachModeReason };
  },
  read_formatting: inv => ({ propertyRead: inv.propertyRead, defaultText: inv.document ? inv.document.defaultText : null, units: unitsOf(inv.blocks), protection: protectionSummaryOf(inv.document), attachMode: inv.attachMode, attachModeReason: inv.attachModeReason, noProofRead: inv.document ? inv.document.noProofRead : null }),
  // GH #371: per-cell gridSpan/rowSpan (table-grid-read.cjs). `merge` is `null` (never a guess) on
  // every cell when the document's grid cannot be reconciled; text/format are returned as before --
  // see table-grid-read.cjs for the document-wide granularity and its known limit.
  read_tables: (inv) => {
    if (!inv.document || !inv.document.tables) return { tables: null };
    const spans = tableCellSpansOf(inv);
    return { tables: inv.document.tables.map((t, ti) => ({
      rows: t.rows.map((row, ri) => row.map((c, ci) => cellOf(c, cellMergeOf(spans, ti, ri, ci)))),
      format: tableFormatOf(t, inv.document.tableStyles),
      // GH #417 U2: per-row { header, cantSplit } (parallel to `rows`), present only when the stored-package read ran (see readOnce)
      ...(t.rowProperties === undefined ? {} : { rowProperties: t.rowProperties }),
      // GH #417 U3b: the table's style resolution { styleSource, styleId, storedTblStyle, chain, tblLook, tblLookSource } | null + `effectiveReason`
      ...(t.effective === undefined ? {} : { effective: t.effective, ...(t.effectiveReason ? { effectiveReason: t.effectiveReason } : {}) }),
    })), ...(inv.document.rowCellPropertiesRead === undefined ? {} : { rowCellPropertiesRead: inv.document.rowCellPropertiesRead }),
      ...(inv.document.tableStyleEffectRead === undefined ? {} : { tableStyleEffectRead: inv.document.tableStyleEffectRead }) };
  },
  read_headers_footers: inv => ({ sections: inv.document && inv.document.sections ? inv.document.sections.map(x => ({ index: x.index, header: x.header, footer: x.footer })) : null }),
  // GH #223: a DEDICATED operation (not a read_headers_footers extension -- docs/GH223-DOCX-PAGE-
  // SETUP-READ-DECISION.md), a plain field-select over inventory.cjs's own per-section pageSetup
  // fields (already measured for the W11 WRITE side's own verifyPreservation; no new driver read).
  // titlePage/evenAndOdd are DELIBERATELY excluded -- a different, runtime-gated axis (B21/#227).
  read_page_setup: inv => ({ sections: inv.document && inv.document.sections ? inv.document.sections.map((x, i) => ({
    index: x.index, pageWidth: x.pageWidth, pageHeight: x.pageHeight, margins: x.margins,
    columnsCount: x.columnsCount, columnsSpaces: x.columnsSpaces, startPageNumber: x.startPageNumber,
    // GH #455 U2: the section's own break type (nextPage | continuous | evenPage | oddPage) -- the driver already reads it (GetType); a string verbatim or a named UNOBSERVABLE:<reason>, never a guessed default.
    type: x.type,
    // GH #464 U1c-b: the header / footer distance (twips) of the section, from the STORED <w:pgMar> (document order = section order): a number, `null` = the package does not state one (never a guessed default), or ONE named gap string when the stored package could not be read.
    ...distancesOf(inv.document, i),
    // GH #424 U1a: the stored `<w:pgNumType>` start / fmt of the section (`null` = not stated), and a NAMED flag for the live `startPageNumber: -1` -- the ENGINE's sentinel for "the package states no start" (measured GH #464 U0b / #424 U0b), never a negative page number.
    ...pageNumbersOf(inv.document, i), startPageNumberIsEngineSentinel: x.startPageNumber === -1,
  })) : null,
  // GH #455 U2: the manual page breaks (stored `<w:br w:type="page"/>`), ADDITIVE: absent when the read did not run, otherwise the list or ONE named gap string (readOnce's own read_page_setup attach).
  ...(inv.document && inv.document.pageBreaks !== undefined ? { pageBreaks: inv.document.pageBreaks } : {}) }),
  read_bookmarks: inv => ({ bookmarks: inv.document ? inv.document.bookmarks : null }),
  // GH #225: see the numberingUnitsOf/numberingOfUnit header comment above for the full field contract.
  read_numbering: inv => ({ items: numberingUnitsOf(inv.blocks || []) }),
  // GH #224: see stylesOfDocument's header comment below for the full field contract.
  read_styles: (inv, args) => stylesOfDocument(inv.document, args),
  // GH #268b: see imagesOfDocument's header comment below.
  read_images: inv => imagesOfDocument(inv.document),
  read_content_controls: inv => contentControlsOfDocument(inv.document),
  // GH #227: per-section titlePage/evenAndOdd, already normalized by inventory.cjs's variantFlag()
  // (boolean or a named UNAVAILABLE:<reason> string) -- a plain field-select, no new driver code.
  read_section_flags: inv => ({ sections: inv.document && inv.document.sections ? inv.document.sections.map(x => ({
    index: x.index, titlePage: x.titlePage, evenAndOdd: x.evenAndOdd,
  })) : null }),
  // GH #226 3: the notes' FULL text through the driver's GetNext() chain (decision doc docs/GH226-NOTES-READ-DECISION.md). ACTIVE since the read_notes status flip (PARTIAL -> ACCEPTED, the LIVE above) -- notesOfDocument is the plain field-select.
  read_notes: inv => notesOfDocument(inv.document),
  // GH #269b: the main document's comments (docs/GH269b-DOCX-READ-COMMENTS-DECISION.md). ACTIVE since the read_comments status flip (NOT_MEASURED -> ACCEPTED) (the status is the gate: only ACCEPTED operations
  // are offered/dispatched) -- commentsOfDocument is the plain field-select the status flip will serve, after the g269v1 LIVE probe is green.
  read_comments: inv => commentsOfDocument(inv.document),
  // GH #429: see coreOfDocument's own header comment above for the full field contract.
  read_core_properties: inv => coreOfDocument(inv.document),
  read_note_numbering: inv => noteNumberingOfDocument(inv.document),
  // GH #379: see shapesOfDocument/chartsOfDocument header comments above for the full field contract.
  read_shapes: inv => shapesOfDocument(inv.document),
  read_charts: inv => chartsOfDocument(inv.document),
  // GH #469: see trackedChangesListOf's own header comment for the full field contract.
  read_tracked_changes: inv => trackedChangesListOf(inv.document, inv.blocks),
});

module.exports = { DOCX_PROJECTIONS, cellFormatProjection, revisionInfoOf, trackChangesSummaryOf, trackChangesViewsOf, locatedRevisionsOf, protectionSummaryOf, tocSummaryOf };
