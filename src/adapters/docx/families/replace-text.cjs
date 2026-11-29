'use strict';

const { EXACT_PARAGRAPH_LOOKUP } = require('./paragraph-lookup.cjs');
const { norm, pendingRevisionCarryAt } = require('../inventory.cjs');
const { resolveStableTarget } = require('../resolver.cjs');

/**
 * DOCX `replace-text` family (GH #490): `replace_text`
 * { find, replace, occurrence }. A genuinely NEW capability (no source intent, no migration
 * oracle) -- registered in capabilities.cjs's NEW_INTENTS, not intents.cjs's 28/28 migration list.
 *
 * WHY THIS DID NOT EXIST BEFORE: GH #391 U2 (commit 1d522d3e, 2026-11-07) added an ergonomic
 * `UNKNOWN_INTENT_HINTS.replace_text` entry pointing a first-attempt caller at `rewrite_paragraph`
 * instead -- at the time, correctly, no in-place find/replace intent existed. That hint becomes
 * dead code once `replace_text` is on the allowlist (docxIntentRefusal's own allowlist check at
 * write-tools.cjs runs before the hint is ever consulted) and is removed in the same patch this
 * family lands in. It was never a technical veto on this shape, just a stale "not built yet" note.
 *
 * SCOPE, V1, NAMED (every boundary below is a stated limitation, not a silent gap):
 *   - whole document BODY only (the top-level paragraphs/headings, the items of a list, and the paragraphs of the cells of a top-level
 *     table). No selector -- a single-paragraph selector narrowing is a natural v2; v1 ships the primary, document-wide case the mechanism
 *     was proven on (GH #490 U1c-U1f LIVE rounds), now over lists and tables too (GH #490 U4a LIVE: the recursive walk and the
 *     GetAllParagraphs walk both return every paragraph in stored document order; the replace keeps run formatting, numbering and
 *     the table skeleton).
 *   - LISTS AND TABLES (GH #490 U4b): the observation's `blocks` array folds a whole list / table into ONE block, so a blocks[] index is
 *     not a paragraph index. classify() therefore works on the document-order PARAGRAPH UNITS (paragraphUnits()): a paragraph/heading
 *     block is one unit, a list block is `items.length` units, a table block is the cell paragraphs of `document.tables[i]`, row-major
 *     (a cell's own paragraphs from `paraFormats`). The engine script walks the SAME order (top-level elements, a table descended by
 *     GetRow/GetCell/GetContent) and, before any write, compares its own per-paragraph occurrence counts with the vector classify()
 *     derived (`replace-text-traversal-mismatch`, nothing written). A document without a list or a table sends no vector: its path is
 *     byte-for-byte the previous one. A table inside a table cell is refused (`replace-text-nested-table-unsupported`), as is a table
 *     whose cell grid or cell paragraphs the observation cannot account for (`replace-text-traversal-mismatch`).
 *   - a single occurrence of `find` that SPANS two paragraphs is never matched (each occurrence is
 *     found via ONE paragraph's own `GetText()`, never a cross-paragraph concatenation) --
 *     "tobb-bekezdeses talalat" out of scope, per the dispatching comment.
 *   - `find`/`replace` are literal, case-sensitive substrings (`doc.Search`'s own `MatchCase`
 *     convention elsewhere in this adapter) -- no regex.
 *   - `replace` must be non-empty (an empty replacement is a delete, not this intent's job --
 *     the SAME boundary track-replace.cjs's own replace_text_tracked already draws for itself).
 *   - header/footer/footnote/endnote PART scope is a later round (header-footer.cjs's own family
 *     covers section-global parts; this intent is body-only).
 *   - `document_create` with starting content is a different engine path entirely (U1's own
 *     caseBStatic(), already closed statically on this card) -- not this intent.
 *
 * FOUR NAMED FAIL_CLOSED GUARDS, never a silent partial-apply ("fail closed, never a silent
 * skip" -- if even ONE targeted occurrence's paragraph is unsafe, the WHOLE step refuses, nothing
 * is mutated):
 *   hyperlink            OBSERVATION-level, pre-dispatch (classify()): `block.hyperlinks` (the SAME
 *                        per-paragraph field text.cjs's own rewrite_paragraph already reads) --
 *                        a non-empty array on a targeted paragraph refuses before any engine call
 *                        at all. FIXED from an earlier (U2) version of this family that checked
 *                        this engine-side, inside commandBody, via EXACT_PARAGRAPH_LOOKUP's own
 *                        `holdsHyperlink(p)` (paragraph-lookup.cjs:79) -- a LIVE run on prod /10
 *                        measured that an engine-side-only refusal still counts as a DISPATCHED
 *                        callCommand, leaving the receipt at DISPATCHED_OUTCOME_UNKNOWN
 *                        (uncertainty DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH, "may persist")
 *                        even though the paragraph was provably never mutated. The engine-side
 *                        check stays in commandBody as a second, defense-in-depth refusal (same
 *                        reason string) for the case `block.hyperlinks` is null/unobservable.
 *   content control      OBSERVATION-level, pre-dispatch (classify()), the SAME fix and the SAME
 *                        reason as hyperlink above: `block.inline.includes('inlineLvlSdt')` (the
 *                        confirmed content-control tag, GH #422 S1 / GH #421's own fixtures) on a
 *                        targeted paragraph refuses before any engine call. The engine-side
 *                        `elementsOf(p).some(x => x.kind === 'inlineLvlSdt')` check (no standalone
 *                        exported predicate exists in this codebase to import instead) stays in
 *                        commandBody as the same defense-in-depth second check.
 *   note reference       OBSERVATION-level, pre-dispatch (classify()): `block.noteRefs` (the SAME
 *                        per-paragraph field notes.cjs's own read side already attaches) -- a
 *                        non-zero footnote/endnote reference count on a targeted paragraph refuses
 *                        before any engine call at all. No importable "isNoteReference(run)"
 *                        helper exists at the engine-script level (notes.cjs only ever counts
 *                        totals for ITS OWN intents' bookkeeping); this is the only place in this
 *                        codebase that measures the hazard, so it is checked at the only layer
 *                        that already carries the data, not re-derived engine-side.
 *   pending tracked      OBSERVATION-level, pre-dispatch (classify()): `pendingRevisionCarryAt`
 *   revision             (inventory.cjs, ALREADY exported and used this way by other families) --
 *                        `carries !== false` (i.e. true OR unresolvable) refuses, fail-closed on
 *                        uncertainty per that function's own documented contract.
 *   track-changes ON     NOT a guard this family writes at all: `replace_text` is deliberately
 *                        left OUT of every track-mode-exempt list (adapter.cjs's
 *                        TRACK_CHANGES_GATE_EXEMPT_INTENTS / TRACK_MODE_DEFERRED_TO_FAMILY_INTENTS
 *                        / PENDING_REVISIONS_DEFERRED_TO_FAMILY_INTENTS) -- the adapter's OWN
 *                        blanket `adapterTrackChangesGate` already refuses a track-mode-ON or
 *                        pending-revision-bearing document before this family's classify() is
 *                        ever reached (adapter.cjs classifyOperation, gate runs before
 *                        `familyFor(op).classify`). Named here as the recommended v1 choice, not
 *                        an oversight: it was explicitly left as an open scope question, and
 *                        "leave it unexempted" costs no new gate code at all.
 *
 * ENGINE MECHANISM (GH #490 U1c-U1f, LIVE-proven rounds, all four cases PASS): doc.Search() is
 * used ONLY to help classify() count occurrences from the OBSERVATION's
 * own `blocks[].text` (never engine-side); the commandBody itself never calls doc.Search() at
 * all -- it walks `doc.GetElement(i)`, computing every occurrence's PARAGRAPH-LOCAL offset from
 * `paragraph.GetText().indexOf(find, from)` (U1e's fix for U1d's finding that document-level
 * `doc.GetRange()` position units do not match `doc.Search()`'s own `GetStartPos()`). Per
 * occurrence: `exactRange(p, start, text)` = `p.GetRange(start, end)`, `end` padded -1..maxPad+1
 * where `maxPad` is the PARAGRAPH's CURRENT run count minus 1, computed FRESH inside exactRange on
 * EVERY call (U1f's fix for U1e's own stale, pre-insert `maxPad`) -- never the mutated
 * `doc.Search()`-style range object reused past an `AddText` call (U1d's own finding: it grows to
 * cover whatever was just inserted, 'before' OR 'after', which is exactly how U1c's original
 * replaceBody() corrupted both the new and old text). `AddText(replace, 'before')` on the
 * position-derived range, then a FRESH range re-derived by position for the inserted text
 * (`SetTextPr` from the OLD range's own captured `GetTextPr()` -- the match's STARTING run's
 * formatting, measured LIVE on the cross-run case: the new run keeps the first run's own
 * Bold, never guessed) and a second FRESH range for the OLD text's own post-insert offset, which
 * is then `Delete()`d. Multiple occurrences within ONE paragraph are processed in DESCENDING
 * paragraph-local offset order (U1c's own finding, "stayed consistent" through every later round)
 * so an earlier, still-unprocessed occurrence's captured offset never shifts under it.
 *
 * DIAGNOSTIC FIELDS NEVER CARRY A LIVE ENGINE OBJECT: U1f's own probe returned `write.result:
 * null` on every LIVE case -- the probe's own per-call diagnostic objects included the
 * live `Range` instance itself (`{ range: c, maxPadUsed, ... }`), which the callCommand bridge
 * cannot serialize back; this family's own commandBody below returns ONLY plain primitives
 * (numbers/strings/booleans) in every diagnostic field, confirmed by this file's own static test
 * (JSON.stringify round-trips the body's literal return shape) -- never repeating that defect.
 */

const INTENTS = Object.freeze(['replace_text']);
const MAX_LOOP_ITER = 2000; // bounded iteration guard, the SAME discipline every callCommand while-loop in this codebase now carries (GH #490 U1b/U1c's own finding)

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'find', 'replace', 'occurrence', 'scope'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  if (typeof step.find !== 'string' || !step.find) {
    return { ok: false, detail: `step ${index}: replace_text requires find (a non-empty, literal, case-sensitive string)` };
  }
  if (typeof step.replace !== 'string' || !step.replace) {
    return { ok: false, detail: `step ${index}: replace_text requires replace (a non-empty string; an empty replace is a delete, not this intent's job)` };
  }
  if (step.find === step.replace) {
    return { ok: false, detail: `step ${index}: replace_text requires find !== replace -- a no-op replacement is not a change` };
  }
  let occurrence = 'all';
  if (step.occurrence !== undefined) {
    if (step.occurrence === 'all') occurrence = 'all';
    else if (Number.isInteger(step.occurrence) && step.occurrence >= 1) occurrence = step.occurrence;
    else return { ok: false, detail: `step ${index}: replace_text's occurrence must be 'all' or a positive integer (1-based)` };
  }
  let scope;
  if (step.scope !== undefined) {
    const sc = scopeShape(step.scope);
    if (!sc.ok) return { ok: false, detail: `step ${index}: replace_text's scope ${sc.detail}` };
    scope = sc.scope;
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'replace_text', find: step.find, replace: step.replace, occurrence,
      ...(scope ? { scope } : {}),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- scope (GH #499 U1) -------------------------------------------------------------------------

const SCOPE_SECTION_KEYS = ['heading', 'level'];

/** the shape of a `scope`: exactly ONE of { paragraph: <paragraph selector> } | { section: { heading, level? } } | { table: <1-based integer> } */
function scopeShape(scope) {
  if (!scope || typeof scope !== 'object' || Array.isArray(scope)) return { ok: false, detail: 'must be an object with exactly one of paragraph / section / table' };
  const keys = Object.keys(scope);
  if (keys.length !== 1 || !['paragraph', 'section', 'table', 'header', 'footer', 'footnote', 'endnote'].includes(keys[0])) return { ok: false, detail: 'must name exactly one of paragraph / section / table / header / footer / footnote / endnote' };
  const kind = keys[0];
  const v = scope[kind];
  if (kind === 'table') {
    if (!Number.isInteger(v) || v < 1) return { ok: false, detail: 'table must be a positive integer (1-based, document order)' };
    return { ok: true, scope: { table: v } };
  }
  if (!v || typeof v !== 'object' || Array.isArray(v)) return { ok: false, detail: `${kind} must be an object` };
  // GH #499 U2: a header / footer PART (the SAME { section: { index, of }, variant? } identity edit_header/edit_footer already use) or a footnote / endnote (named by its OWN text, as edit_footnote/edit_endnote do)
  if (kind === 'header' || kind === 'footer') {
    if (Object.keys(v).some(k => !['section', 'variant'].includes(k))) return { ok: false, detail: `${kind} accepts only section { index, of } (+ optional variant title | even)` };
    const sec = v.section;
    if (!sec || typeof sec !== 'object' || Object.keys(sec).some(k => !['index', 'of'].includes(k)) || !Number.isInteger(sec.index) || sec.index < 0 || !Number.isInteger(sec.of) || sec.of < 1) return { ok: false, detail: `${kind}.section must be { index (integer >= 0), of (integer >= 1) }` };
    if (v.variant !== undefined && !['title', 'even'].includes(v.variant)) return { ok: false, detail: `${kind}.variant must be title or even (absent = the default part)` };
    return { ok: true, scope: { [kind]: { section: { index: sec.index, of: sec.of }, ...(v.variant !== undefined ? { variant: v.variant } : {}) } } };
  }
  if (kind === 'footnote' || kind === 'endnote') {
    if (Object.keys(v).some(k => k !== 'text')) return { ok: false, detail: `${kind} accepts only text (the note's own current text)` };
    if (typeof v.text !== 'string' || !v.text.trim()) return { ok: false, detail: `${kind} requires a non-empty text` };
    return { ok: true, scope: { [kind]: { text: v.text } } };
  }
  if (kind === 'section') {
    if (Object.keys(v).some(k => !SCOPE_SECTION_KEYS.includes(k))) return { ok: false, detail: 'section accepts only heading (+ optional level)' };
    if (typeof v.heading !== 'string' || !v.heading.trim()) return { ok: false, detail: 'section requires a non-empty heading text' };
    if (v.level !== undefined && !(Number.isInteger(v.level) && v.level >= 1 && v.level <= 9)) return { ok: false, detail: 'section.level must be an integer 1..9' };
    return { ok: true, scope: { section: { heading: v.heading, ...(v.level !== undefined ? { level: v.level } : {}) } } };
  }
  return { ok: true, scope: { paragraph: { ...v } } };
}

/** the kinds of scope that live in a PART other than the body (GH #499 U2) */
const PART_SCOPES = Object.freeze(['header', 'footer', 'footnote', 'endnote']);
const partKindOf = scope => PART_SCOPES.find(k => scope && scope[k] !== undefined) || null;
// GH #499 U2: the RUN technique, LIVE-proven on a header, a footer and a footnote (technique probe round 2, prod): in the plain run that holds the token ClearContent() + AddText(<the run's text
// with the token replaced>) -- the run's own formatting survives by construction (the body family's GetRange/AddText(before)/Delete route does NOT port: the notes' reference mark takes 2
// coordinate units, and a header's range route splits the text into new runs). One switch per part kind: a kind switched off is a named refusal before any dispatch
// (the endnote round of the probe timed out once -- `command-callback-timeout`, not yet repeated; flip this one entry to take it out of service).
const PART_SCOPE_ENABLED = Object.freeze({ header: true, footer: true, footnote: true, endnote: true });

/**
 * The paragraph units of the PART a scope names, from the observation: { ok:true, kind, units: [{ text, node }] } | { ok:false, reason, ... }.
 * header / footer: the part of document.sections[index] (the `of` the caller saw must be the section count -- never "the first one"), variant default when absent;
 * a missing part, a part holding a table, or a paragraph that is not plain runs is a named refusal. footnote / endnote: the note whose own (first-paragraph) text is
 * `text`, exactly one; v1 is the note's ONE paragraph (a multi-paragraph or an incompletely read chain is a named refusal).
 */
function partUnits(primary, scope) {
  const doc = (primary && primary.document) || null;
  const kind = partKindOf(scope);
  if (kind === 'header' || kind === 'footer') {
    const sel = scope[kind];
    const sections = doc && Array.isArray(doc.sections) ? doc.sections : null;
    if (!sections) return { ok: false, reason: 'replace-text-scope-parts-unreadable', scope: kind };
    if (sections.length !== sel.section.of) return { ok: false, reason: 'replace-text-scope-section-count-differs', scope: kind, sections: sections.length, of: sel.section.of };
    const sec = sections[sel.section.index];
    if (!sec) return { ok: false, reason: 'replace-text-scope-unresolved', scope: kind, ambiguity: 'NOT_FOUND', index: sel.section.index };
    const part = sec[kind] ? sec[kind][sel.variant || 'default'] : null;
    if (!part) return { ok: false, reason: 'replace-text-scope-part-missing', scope: kind, variant: sel.variant || 'default' };
    if (part.withTables === true || (Array.isArray(part.tables) && part.tables.length > 0)) return { ok: false, reason: 'replace-text-part-tables-unsupported', scope: kind };
    const units = [];
    for (const para of part.paras) {
      if (!Array.isArray(para.inline)) return { ok: false, reason: 'replace-text-part-paragraph-unobservable', scope: kind };
      if (para.inline.length > 0) return { ok: false, reason: 'replace-text-part-paragraph-not-plain', scope: kind, inline: para.inline.slice() };
      units.push({ text: para.text, node: para });
    }
    return { ok: true, kind, units, locator: { kind, section: { index: sel.section.index, of: sel.section.of }, variant: sel.variant || 'default' } };
  }
  // footnote / endnote
  const texts = doc ? doc[`${kind}s`] : null;
  const chains = doc ? doc[`${kind}Chains`] : null;
  if (!Array.isArray(texts) || !Array.isArray(chains)) return { ok: false, reason: 'replace-text-scope-parts-unreadable', scope: kind };
  const hits = []; texts.forEach((t, i) => { if (norm(t) === norm(scope[kind].text)) hits.push(i); });
  if (hits.length !== 1) return { ok: false, reason: 'replace-text-scope-unresolved', scope: kind, ambiguity: hits.length ? 'AMBIGUOUS' : 'NOT_FOUND', candidates: hits.length };
  const chain = chains[hits[0]];
  if (!chain || chain.complete !== true) return { ok: false, reason: 'replace-text-note-chain-unreadable', scope: kind };
  if (chain.paragraphs.length !== 1) return { ok: false, reason: 'replace-text-note-multi-paragraph-unsupported', scope: kind, paragraphs: chain.paragraphs.length };
  return { ok: true, kind, units: [{ text: chain.paragraphs[0], node: null }], locator: { kind, text: norm(scope[kind].text) }, noteIndex: hits[0] };
}

/**
 * The paragraph units a scope covers: { ok:true, lo, hi } (a contiguous unit range [lo, hi), document order) | { ok:false, reason, ... }.
 * A paragraph scope reuses the SHARED stable selector resolver (the same one rewrite_paragraph reads) and must name a paragraph/heading
 * block; a section scope is the heading's block through the block before the next heading of the same or a higher level (the heading's
 * own paragraph, the lists and the tables inside it included); a table scope is the cell paragraphs of the Nth table block.
 */
function scopeRange(primary, units, scope) {
  const blocks = (primary && primary.blocks) || [];
  let first = -1; let last = -1; // block index range, inclusive
  if (scope.paragraph) {
    const r = resolveStableTarget(primary, scope.paragraph);
    if (!r.ok) return { ok: false, reason: 'replace-text-scope-unresolved', scope: 'paragraph', ambiguity: r.ambiguity, ...(r.candidates !== undefined ? { candidates: r.candidates } : {}) };
    const bi = blocks.indexOf(r.target);
    if (bi < 0 || (r.target.kind !== 'paragraph' && r.target.kind !== 'heading')) return { ok: false, reason: 'replace-text-scope-not-a-paragraph', scope: 'paragraph' };
    first = bi; last = bi;
  } else if (scope.section) {
    const want = norm(scope.section.heading);
    const hits = [];
    blocks.forEach((b, i) => { if (b.kind === 'heading' && norm(b.text) === want && (scope.section.level === undefined || b.level === scope.section.level)) hits.push(i); });
    if (hits.length !== 1) return { ok: false, reason: 'replace-text-scope-unresolved', scope: 'section', ambiguity: hits.length ? 'AMBIGUOUS' : 'NOT_FOUND', candidates: hits.length };
    first = hits[0]; last = blocks.length - 1;
    for (let i = first + 1; i < blocks.length; i += 1) if (blocks[i].kind === 'heading' && blocks[i].level <= blocks[first].level) { last = i - 1; break; }
  } else {
    const tableBlocks = []; blocks.forEach((b, i) => { if (b.kind === 'table') tableBlocks.push(i); });
    if (scope.table > tableBlocks.length) return { ok: false, reason: 'replace-text-scope-unresolved', scope: 'table', ambiguity: 'NOT_FOUND', requested: scope.table, tables: tableBlocks.length };
    first = tableBlocks[scope.table - 1]; last = first;
  }
  let lo = -1; let hi = -1;
  units.forEach((u, i) => { if (u.blockIndex >= first && u.blockIndex <= last) { if (lo < 0) lo = i; hi = i + 1; } });
  // a scope that holds no paragraph unit (an empty cell grid, a list-less heading with no paragraph) is a hit-less range, not an error
  return lo < 0 ? { ok: true, lo: 0, hi: 0 } : { ok: true, lo, hi };
}

// ---- classify (document-wide, observation-level) ------------------------------------------------

/** Every occurrence of `find` in one text, as paragraph-local offsets */
function offsetsIn(text, find) {
  const out = [];
  let from = 0;
  for (let guard = 0; guard < MAX_LOOP_ITER; guard += 1) {
    const at = text.indexOf(find, from);
    if (at < 0) break;
    out.push(at);
    from = at + find.length;
  }
  return out;
}

/** Every occurrence of `find` across every eligible (`paragraph`/`heading`) block, in document
 * order: `[{ blockIndex, offset }]`. A block's own text is read exactly as the inventory already
 * normalized it (never re-trimmed here) -- `find` is matched literally, case-sensitive, against
 * `block.text` as-is (blockText()'s own CRLF/line-break convention, the SAME text every other
 * selector={text} family already compares against). List and table blocks are NOT looked into
 * here (see paragraphUnits); kept for callers that only ever see paragraph/heading blocks. */
function occurrencesAcrossBlocks(blocks, find) {
  const hits = [];
  blocks.forEach((b, blockIndex) => {
    if (b.kind !== 'paragraph' && b.kind !== 'heading') return;
    for (const offset of offsetsIn(typeof b.text === 'string' ? b.text : '', find)) hits.push({ blockIndex, offset });
  });
  return hits;
}

const mismatch = (detail, extra = {}) => ({ ok: false, reason: 'replace-text-traversal-mismatch', detail, ...extra });

/** the paragraph texts of one observed table cell, or null when the observation cannot account for each of them */
function cellParagraphTexts(cell) {
  if (Array.isArray(cell.paraFormats) && Number.isInteger(cell.paragraphs) && cell.paraFormats.length === cell.paragraphs && cell.paragraphs >= 1) return cell.paraFormats.map(p => (typeof p.text === 'string' ? p.text : ''));
  if (cell.paragraphs === 1 && typeof cell.text === 'string') return [cell.text];
  return null;
}

/**
 * The document-order PARAGRAPH units of an observation: { ok:true, units, structured } | { ok:false, reason, detail }. A unit is
 * { blockIndex, kind: 'paragraph' | 'list-item' | 'cell-paragraph', text, node } -- `node` is where the per-paragraph guard data
 * lives (the paragraph/heading block, the list item, or the observed table cell). `structured` = the document holds a list or a table.
 */
function paragraphUnits(primary) {
  const blocks = (primary && primary.blocks) || [];
  const tables = primary && primary.document && Array.isArray(primary.document.tables) ? primary.document.tables : null;
  const units = [];
  let structured = false;
  let tableIndex = 0;
  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex += 1) {
    const b = blocks[blockIndex];
    if (b.kind === 'paragraph' || b.kind === 'heading') {
      units.push({ blockIndex, kind: 'paragraph', text: typeof b.text === 'string' ? b.text : '', node: b });
    } else if (b.kind === 'list') {
      structured = true;
      (b.items || []).forEach((item, itemIndex) => units.push({ blockIndex, kind: 'list-item', itemIndex, text: typeof item.text === 'string' ? item.text : '', node: item }));
    } else if (b.kind === 'table') {
      structured = true;
      const ordinal = tableIndex; tableIndex += 1;
      const dt = tables ? tables[ordinal] : null;
      if (!dt || !Array.isArray(dt.rows)) return mismatch('table-observation-unavailable', { blockIndex });
      if (dt.rows.some(row => row.some(cell => cell && cell.nestedTables !== undefined))) return { ok: false, reason: 'replace-text-nested-table-unsupported', detail: 'a table cell holds a table', blockIndex };
      // the block's own cell grid (a gridAfter placeholder is a projection-only cell) must have the shape the engine read
      const blockRows = (b.rows || []).map(row => row.filter(cell => !(cell && cell.placeholder)));
      if (blockRows.length !== dt.rows.length || blockRows.some((row, r) => row.length !== dt.rows[r].length)) return mismatch('table-grid-differs-from-block', { blockIndex, blockRows: blockRows.length, observedRows: dt.rows.length });
      for (let r = 0; r < dt.rows.length; r += 1) {
        for (let c = 0; c < dt.rows[r].length; c += 1) {
          const cell = dt.rows[r][c];
          const texts = cell ? cellParagraphTexts(cell) : null;
          if (!texts) return mismatch('cell-paragraph-texts-unobservable', { blockIndex, row: r, col: c });
          texts.forEach((text, para) => units.push({ blockIndex, kind: 'cell-paragraph', row: r, col: c, para, text, node: cell }));
        }
      }
    }
  }
  if (tables && tableIndex !== tables.length) return mismatch('table-count-differs', { blocks: tableIndex, observed: tables.length });
  return { ok: true, units, structured };
}

/** Every occurrence of `find` across the paragraph units: [{ unitIndex, blockIndex, offset }], document order */
function occurrencesAcrossUnits(units, find) {
  const hits = [];
  units.forEach((u, unitIndex) => { for (const offset of offsetsIn(u.text, find)) hits.push({ unitIndex, blockIndex: u.blockIndex, offset }); });
  return hits;
}

/** the per-paragraph occurrence counts the engine script must reproduce (sent only for a document with a list or a table) */
function expectedCountsOf(primary, find, force = false) {
  const u = paragraphUnits(primary);
  return u.ok && (u.structured || force) ? u.units.map(x => offsetsIn(x.text, find).length) : null;
}

/** the guards of ONE targeted unit: null = clean, else the FAIL_CLOSED result */
function unitGuard(unit, primary) {
  const blocks = (primary && primary.blocks) || [];
  const document = (primary && primary.document) || null;
  const where = { blockIndex: unit.blockIndex, ...(unit.kind === 'list-item' ? { itemIndex: unit.itemIndex } : {}), ...(unit.kind === 'cell-paragraph' ? { row: unit.row, col: unit.col } : {}) };
  const node = unit.node;
  if (unit.kind === 'cell-paragraph') {
    // an observed cell carries `simple` (every paragraph made only of runs: a hyperlink, a note reference or a bookmark marker is a
    // non-run child) and the union of the non-plain content types of its paragraphs
    if (node.simple !== true) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-cell-not-simple', ...where } };
    if (!Array.isArray(node.inline)) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-cell-unobservable', ...where } };
    if (node.inline.includes('inlineLvlSdt')) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-content-control-refused', ...where } };
  } else {
    // GH #490 U2 review (LIVE on prod /10): the hyperlink/content-control guards MUST be checked HERE, observation-level, before any
    // dispatch -- the SAME reason text.cjs's own rewrite_paragraph refuses on `target.hyperlinks`/`target.inline` in classify(), never
    // inside its own commandBody: an engine-side-only guard (PHASE1 in this family's own commandBody, below) still COUNTS as a
    // dispatched callCommand, so a refusal found only there leaves the driver's receipt at DISPATCHED_OUTCOME_UNKNOWN (uncertain,
    // "may persist") even though the paragraph was provably never mutated. `node.hyperlinks`/`node.inline` are the SAME per-paragraph
    // observation fields rewrite_paragraph already reads (inventory.cjs, Wave 3 / GH #422 S1); `inline.includes('inlineLvlSdt')` is the
    // confirmed content-control tag. The engine-side PHASE1 check stays as a defense-in-depth second check.
    if (Array.isArray(node.hyperlinks) && node.hyperlinks.length > 0) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-hyperlink-refused', ...where, hyperlinks: node.hyperlinks.length } };
    }
    if (Array.isArray(node.inline) && node.inline.includes('inlineLvlSdt')) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-content-control-refused', ...where } };
    }
    const noteRefs = node && node.noteRefs;
    if (!noteRefs || typeof noteRefs !== 'object' || !Number.isInteger(noteRefs.footnote) || !Number.isInteger(noteRefs.endnote)) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-note-refs-unresolvable', ...where } };
    }
    if (noteRefs.footnote > 0 || noteRefs.endnote > 0) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-note-reference-refused', ...where, noteRefs } };
    }
  }
  const carry = pendingRevisionCarryAt(document, blocks, unit.blockIndex);
  if (carry.carries !== false) {
    return { state: 'FAIL_CLOSED', evidence: { reason: carry.carries === true ? 'replace-text-pending-revision-refused' : 'replace-text-pending-revision-unresolvable', ...where, carryReason: carry.reason } };
  }
  return null;
}

function classifyPart(primary, op) {
  if (!PART_SCOPE_ENABLED[partKindOf(op.scope)]) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-part-scope-not-released', scope: partKindOf(op.scope) } };
  const pu = partUnits(primary, op.scope);
  if (!pu.ok) return { state: 'FAIL_CLOSED', evidence: { reason: pu.reason, scope: pu.scope, ...Object.fromEntries(Object.entries(pu).filter(([k]) => !['ok', 'reason', 'scope'].includes(k))) } };
  const hits = occurrencesAcrossUnits(pu.units.map((x, i) => ({ ...x, blockIndex: i })), op.find);
  if (hits.length === 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-not-found-in-scope', scope: pu.kind } };
  if (op.occurrence !== 'all' && op.occurrence > hits.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-occurrence-exceeds-count', occurrence: op.occurrence, totalOccurrences: hits.length, scoped: true } };
  const targets = op.occurrence === 'all' ? hits : [hits[op.occurrence - 1]];
  return { state: 'APPLY', evidence: { find: op.find, replace: op.replace, occurrence: op.occurrence, totalOccurrences: hits.length, targets, scope: pu.kind } };
}

function classify(primary, op) {
  if (op.scope && partKindOf(op.scope)) return classifyPart(primary, op);
  const u = paragraphUnits(primary);
  if (!u.ok) return { state: 'FAIL_CLOSED', evidence: { reason: u.reason, detail: u.detail, ...(u.blockIndex !== undefined ? { blockIndex: u.blockIndex } : {}) } };
  let hits = occurrencesAcrossUnits(u.units, op.find);
  if (op.scope) {
    const sr = scopeRange(primary, u.units, op.scope);
    if (!sr.ok) return { state: 'FAIL_CLOSED', evidence: { reason: sr.reason, scope: sr.scope, ambiguity: sr.ambiguity, ...(sr.candidates !== undefined ? { candidates: sr.candidates } : {}) } };
    hits = hits.filter(h => h.unitIndex >= sr.lo && h.unitIndex < sr.hi);
  }
  if (hits.length === 0) return { state: 'FAIL_CLOSED', evidence: { reason: op.scope ? 'replace-text-not-found-in-scope' : 'replace-text-not-found' } };
  if (op.occurrence !== 'all' && op.occurrence > hits.length) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-occurrence-exceeds-count', occurrence: op.occurrence, totalOccurrences: hits.length, ...(op.scope ? { scoped: true } : {}) } };
  }
  const targets = op.occurrence === 'all' ? hits : [hits[op.occurrence - 1]];
  const targetUnitIndexes = [...new Set(targets.map(t => t.unitIndex))];
  for (const unitIndex of targetUnitIndexes) {
    const refused = unitGuard(u.units[unitIndex], primary);
    if (refused) return refused;
  }
  return { state: 'APPLY', evidence: { find: op.find, replace: op.replace, occurrence: op.occurrence, totalOccurrences: hits.length, targets } };
}

/** No selector: the operation's own scope IS the whole document body. A trivial, always-resolved
 * target -- the real target SET lives in classify()'s own evidence (`targets`), re-derived fresh
 * inside the engine script at dispatch time (the SAME classify-to-dispatch race-window discipline
 * every other family's commandBody already carries, never trusting classify()'s own snapshot for
 * the WRITE itself). */
function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  // a document with a list or a table: the per-paragraph occurrence counts the engine script must reproduce before it writes anything
  const expectedCounts = typeof op.find === 'string' && op.find ? expectedCountsOf(primary, op.find, !!op.scope) : null;
  // a scope: the paragraph-index range the engine script may touch (the vector above is always sent with it, so the engine's own walk is checked against the observation first)
  if (op.scope && partKindOf(op.scope)) {
    const pu = PART_SCOPE_ENABLED[partKindOf(op.scope)] ? partUnits(primary, op.scope) : { ok: false };
    if (!pu.ok) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
    return { ok: true, target: { kind: 'part-scope', part: pu.locator, expectedCounts: pu.units.map(x => offsetsIn(x.text, op.find).length) }, selector: null, ambiguity: null };
  }
  let unitRange = null;
  if (op.scope) {
    const u = paragraphUnits(primary);
    const sr = u.ok ? scopeRange(primary, u.units, op.scope) : null;
    if (!sr || !sr.ok) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
    unitRange = [sr.lo, sr.hi];
  }
  return { ok: true, target: { kind: 'document-body-scope', ...(expectedCounts ? { expectedCounts } : {}), ...(unitRange ? { unitRange } : {}) }, selector: null, ambiguity: null };
}

function preDispatchCheck() {
  return { ok: true };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'replace-text', action: 'replace', publicReceipt: true, find: op.find, replace: op.replace, occurrence: op.occurrence });
  const expectedCounts = target && Array.isArray(target.expectedCounts) ? target.expectedCounts : null;
  if (target && target.kind === 'part-scope') return { kind: 'callCommand', body: commandBodyPart(op.find, op.replace, op.occurrence, target.part, target.expectedCounts), meta };
  const unitRange = target && Array.isArray(target.unitRange) ? target.unitRange : null;
  return { kind: 'callCommand', body: commandBody(op.find, op.replace, op.occurrence, expectedCounts, unitRange), meta };
}

/**
 * Re-finds every occurrence FRESH, inside the script, immediately before dispatch -- the SAME
 * classify-to-dispatch race-window discipline track-replace.cjs's own commandBody uses. A mismatch
 * (occurrence count differs from what classify() saw) is a named refusal, never silently
 * re-targeted.
 *
 * TWO-PHASE, never a partial apply: PHASE 1 scans every selected target's own paragraph for a
 * hyperlink or content control (`${EXACT_PARAGRAPH_LOOKUP}`'s own `holdsHyperlink`/`elementsOf`) --
 * if ANY targeted paragraph is unsafe, the WHOLE step refuses here, before `AddText`/`Delete` is
 * EVER called on anything. PHASE 2 mutates only after every target passed PHASE 1.
 */
function commandBody(find, replace, occurrence, expectedCounts = null, unitRange = null) {
  // GH #499 U1: a scope narrows the engine's own hit list to the paragraphs of its range, BEFORE the count / occurrence are taken -- absent, this is the empty string and the script is byte-for-byte the previous one
  const scopeNarrow = unitRange ? `hits.splice(0, hits.length, ...hits.filter(h => h.paragraphIndex >= ${Number(unitRange[0])} && h.paragraphIndex < ${Number(unitRange[1])})); ` : '';
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
${EXACT_PARAGRAPH_LOOKUP}
  const FIND = ${JSON.stringify(find)};
  const REPLACE = ${JSON.stringify(replace)};
  const MAX = ${MAX_LOOP_ITER};
  const textOpts = { Numbering: false };

  // ---- discover: every paragraph-classed element, in document order (a top-level table descended row by row, cell by cell), with its own occurrences
  const paragraphs = [];
  let nestedTable = false;
  const walk = (container, depth) => {
    const n = container.GetElementsCount();
    for (let i = 0; i < n; i += 1) {
      const e = container.GetElement(i);
      const cls = e && typeof e.GetClassType === 'function' ? e.GetClassType() : null;
      if (cls === 'paragraph') paragraphs.push(e);
      else if (cls === 'table') {
        if (depth > 0) { nestedTable = true; continue; }
        for (let r = 0; r < e.GetRowsCount(); r += 1) {
          const row = e.GetRow(r);
          for (let c = 0; c < row.GetCellsCount(); c += 1) walk(row.GetCell(c).GetContent(), depth + 1);
        }
      }
    }
  };
  walk(doc, 0);
  if (nestedTable) return { ok: false, reason: 'replace-text-nested-table-unsupported', stage: 'DISCOVER' };
  const hits = [];
  const countsHere = [];
  for (let pi = 0; pi < paragraphs.length; pi += 1) {
    const text = String(paragraphs[pi].GetText(textOpts) || '');
    let from = 0;
    let own = 0;
    for (let guard = 0; guard < MAX; guard += 1) {
      const at = text.indexOf(FIND, from);
      if (at < 0) break;
      hits.push({ paragraphIndex: pi, offset: at });
      own += 1;
      from = at + FIND.length;
    }
    countsHere.push(own);
  }
  // a document with a list or a table: the engine's own walk must account for every paragraph exactly as the observation did, BEFORE any write
  const EXPECTED = ${JSON.stringify(expectedCounts)};
  if (EXPECTED !== null) {
    let firstDifference = -1;
    for (let k = 0; k < Math.max(EXPECTED.length, countsHere.length); k += 1) { if (EXPECTED[k] !== countsHere[k]) { firstDifference = k; break; } }
    if (firstDifference >= 0) return { ok: false, reason: 'replace-text-traversal-mismatch', stage: 'DISCOVER', paragraphs: paragraphs.length, expectedParagraphs: EXPECTED.length, firstDifference };
  }
  ${scopeNarrow}const totalOccurrencesBefore = hits.length;
  if (totalOccurrencesBefore === 0) return { ok: false, reason: 'replace-text-not-found', stage: 'DISCOVER' };
  const occurrence = ${JSON.stringify(occurrence)};
  if (occurrence !== 'all' && occurrence > totalOccurrencesBefore) {
    return { ok: false, reason: 'replace-text-occurrence-exceeds-count', stage: 'DISCOVER', occurrence, totalOccurrencesBefore };
  }
  const targets = occurrence === 'all' ? hits : [hits[occurrence - 1]];

  // ---- PHASE 1 (safety, no mutation): every targeted paragraph, exactly once
  const targetParagraphIndexes = [...new Set(targets.map(t => t.paragraphIndex))];
  for (const pi of targetParagraphIndexes) {
    const p = paragraphs[pi];
    let holdsLink = false; let holdsControl = false;
    try { holdsLink = holdsHyperlink(p); } catch (e) { return { ok: false, reason: 'replace-text-hyperlink-check-threw', stage: 'PHASE1', paragraphIndex: pi, error: String((e && e.message) || e) }; }
    if (holdsLink) return { ok: false, reason: 'replace-text-hyperlink-refused', stage: 'PHASE1', paragraphIndex: pi };
    try { holdsControl = elementsOf(p).some(x => x.kind === 'inlineLvlSdt'); } catch (e) { return { ok: false, reason: 'replace-text-content-control-check-threw', stage: 'PHASE1', paragraphIndex: pi, error: String((e && e.message) || e) }; }
    if (holdsControl) return { ok: false, reason: 'replace-text-content-control-refused', stage: 'PHASE1', paragraphIndex: pi };
  }

  // ---- PHASE 2 (mutate): per paragraph, DESCENDING offset order within that paragraph
  const exactRange = (p, start, text) => {
    const runCountAtCall = typeof p.GetElementsCount === 'function' ? p.GetElementsCount() : 1;
    const maxPadUsed = runCountAtCall > 1 ? runCountAtCall - 1 : 0;
    const baseEnd = start + text.length;
    for (let pad = -1; pad <= maxPadUsed + 1; pad += 1) {
      const end = baseEnd + pad;
      if (end < start) continue;
      try { const c = p.GetRange(start, end); if (c && String(c.GetText(textOpts) || '') === text) return c; } catch (e) {}
    }
    for (let startDelta = -2; startDelta <= 2; startDelta += 1) {
      if (startDelta === 0) continue;
      const s2 = start + startDelta;
      if (s2 < 0) continue;
      const baseEnd2 = s2 + text.length;
      for (let pad = -1; pad <= maxPadUsed + 1; pad += 1) {
        const end = baseEnd2 + pad;
        if (end < s2) continue;
        try { const c = p.GetRange(s2, end); if (c && String(c.GetText(textOpts) || '') === text) return c; } catch (e) {}
      }
    }
    return null;
  };
  const results = [];
  for (const pi of targetParagraphIndexes) {
    const p = paragraphs[pi];
    const own = targets.filter(t => t.paragraphIndex === pi).map(t => t.offset).sort((a, b) => b - a);
    for (const start of own) {
      const range = exactRange(p, start, FIND);
      if (!range) { results.push({ ok: false, reason: 'replace-text-target-not-found-by-position', paragraphIndex: pi, offset: start }); continue; }
      let foundText; try { foundText = String(range.GetText(textOpts) || ''); } catch (e) { foundText = null; }
      if (foundText !== FIND) { results.push({ ok: false, reason: 'replace-text-position-found-wrong-text', paragraphIndex: pi, offset: start }); continue; }
      let oldTextPr = null; try { oldTextPr = range.GetTextPr(); } catch (e) {}
      let added; try { added = range.AddText(REPLACE, 'before'); } catch (e) { added = false; }
      if (added !== true) { results.push({ ok: false, reason: 'replace-text-addtext-failed', paragraphIndex: pi, offset: start }); continue; }
      const inserted = exactRange(p, start, REPLACE);
      if (!inserted) { results.push({ ok: false, reason: 'replace-text-inserted-not-found-by-position', paragraphIndex: pi, offset: start }); continue; }
      let setPrOk = false;
      if (oldTextPr) { try { setPrOk = typeof inserted.SetTextPr === 'function' && inserted.SetTextPr(oldTextPr) != null; } catch (e) { setPrOk = false; } }
      const oldOffset = start + REPLACE.length;
      const freshOld = exactRange(p, oldOffset, FIND);
      if (!freshOld) { results.push({ ok: false, reason: 'replace-text-old-text-not-found-by-position', paragraphIndex: pi, offset: start, oldOffset }); continue; }
      let deleted; try { deleted = freshOld.Delete(); } catch (e) { deleted = false; }
      results.push({ ok: deleted === true, reason: deleted === true ? null : 'replace-text-delete-failed', paragraphIndex: pi, offset: start, setPrOk });
    }
  }
  const replacedCount = results.filter(r => r.ok).length;
  const allOk = results.length === targets.length && results.every(r => r.ok);
  return { ok: allOk, reason: allOk ? null : 'replace-text-partial-failure', stage: allOk ? 'DONE' : 'PHASE2', totalOccurrencesBefore, requestedOccurrence: occurrence, replacedCount, results };
} catch (err) { return { ok: false, reason: 'replace-text-threw', stage: 'UNEXPECTED', error: String((err && err.message) || err).slice(0, 300) }; }
`;
}

/**
 * GH #499 U2: the engine script of a PART scope (a header / footer part of one section's variant, or one footnote / endnote). The part is located FRESH (the section count must still be what
 * the plan saw; a note is re-found by its own text, exactly one), the per-paragraph occurrence counts are compared with the vector classify() derived BEFORE any write, a match that is not
 * wholly inside ONE plain run (spanning two runs, or reaching into the note's reference mark) refuses the WHOLE step, a targeted run holding a tab / line break or a paragraph holding a
 * non-run element (a field, a hyperlink -- the notes' observation cannot show those) refuses it too; only then each targeted run is rewritten IN PLACE (ClearContent + AddText of the run's text
 * with exactly the targeted occurrences replaced) and read back. Same two-phase shape as the body script: nothing is mutated before every target passed PHASE 1.
 */
function commandBodyPart(find, replace, occurrence, part, expectedCounts) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  const FIND = ${JSON.stringify(find)};
  const REPLACE = ${JSON.stringify(replace)};
  const PART = ${JSON.stringify(part)};
  const EXPECTED = ${JSON.stringify(expectedCounts)};
  const MAX = ${MAX_LOOP_ITER};
  const textOpts = { Numbering: false };
  const collapse = t => String(t || '').replace(/\\s+/g, ' ').replace(/^ /, '').replace(/ $/, '');
  const paragraphs = [];
  let first = 0;
  if (PART.kind === 'header' || PART.kind === 'footer') {
    const secs = doc.GetSections() || [];
    if (secs.length !== PART.section.of) return { ok: false, reason: 'replace-text-scope-section-count-differs', stage: 'DISCOVER', sections: secs.length };
    const sec = secs[PART.section.index];
    const holder = sec ? (PART.kind === 'header' ? sec.GetHeader(PART.variant, false) : sec.GetFooter(PART.variant, false)) : null;
    if (!holder) return { ok: false, reason: 'replace-text-scope-part-missing', stage: 'DISCOVER' };
    for (let i = 0; i < holder.GetElementsCount(); i += 1) {
      const e = holder.GetElement(i);
      if (!e || typeof e.GetClassType !== 'function' || e.GetClassType() !== 'paragraph') return { ok: false, reason: 'replace-text-part-tables-unsupported', stage: 'DISCOVER' };
      paragraphs.push(e);
    }
  } else {
    const firsts = (PART.kind === 'footnote' ? doc.GetFootnotesFirstParagraphs() : doc.GetEndNotesFirstParagraphs()) || [];
    const hits = firsts.filter(p => collapse(String(p.GetText(textOpts) || '').replace(/^\\s+|[\\r\\n]+$/g, '')) === PART.text);
    if (hits.length !== 1) return { ok: false, reason: 'replace-text-scope-unresolved', stage: 'DISCOVER', candidates: hits.length };
    let next = null; try { next = hits[0].GetNext(); } catch (e) { next = null; }
    if (next) return { ok: false, reason: 'replace-text-note-multi-paragraph-unsupported', stage: 'DISCOVER' };
    paragraphs.push(hits[0]);
    first = 1; // run index 0 of a note's anchor paragraph is the reference mark: never scanned, never touched
  }
  // discover: per paragraph, the runs that hold the token (own counts), the whole-paragraph count (a match spanning runs / reaching into the mark makes the two differ)
  const hits = [];
  const countsHere = [];
  const nonRun = [];
  const spans = [];
  for (let pi = 0; pi < paragraphs.length; pi += 1) {
    const p = paragraphs[pi];
    const whole = String(p.GetText(textOpts) || '').split(FIND).length - 1;
    let inRuns = 0;
    for (let j = first; j < p.GetElementsCount(); j += 1) {
      const el = p.GetElement(j);
      const cls = el && typeof el.GetClassType === 'function' ? el.GetClassType() : null;
      if (cls !== 'run') { nonRun.push(pi); continue; }
      const t = String(el.GetText(textOpts) || '');
      for (let k = 0, from = 0; k < MAX; k += 1) { const at = t.indexOf(FIND, from); if (at < 0) break; hits.push({ paragraphIndex: pi, runIndex: j, inRun: k }); inRuns += 1; from = at + FIND.length; }
    }
    if (inRuns !== whole) spans.push(pi);
    countsHere.push(inRuns);
  }
  if (EXPECTED !== null) {
    let firstDifference = -1;
    for (let k = 0; k < Math.max(EXPECTED.length, countsHere.length); k += 1) { if (EXPECTED[k] !== countsHere[k]) { firstDifference = k; break; } }
    if (firstDifference >= 0) return { ok: false, reason: 'replace-text-traversal-mismatch', stage: 'DISCOVER', paragraphs: paragraphs.length, expectedParagraphs: EXPECTED.length, firstDifference };
  }
  const totalOccurrencesBefore = hits.length;
  if (totalOccurrencesBefore === 0) return { ok: false, reason: 'replace-text-not-found-in-scope', stage: 'DISCOVER' };
  const occurrence = ${JSON.stringify(occurrence)};
  if (occurrence !== 'all' && occurrence > totalOccurrencesBefore) return { ok: false, reason: 'replace-text-occurrence-exceeds-count', stage: 'DISCOVER', occurrence, totalOccurrencesBefore };
  const targets = occurrence === 'all' ? hits : [hits[occurrence - 1]];
  // PHASE 1 (no mutation): every targeted paragraph / run
  const targetParagraphs = [...new Set(targets.map(t => t.paragraphIndex))];
  for (const pi of targetParagraphs) {
    if (spans.includes(pi)) return { ok: false, reason: 'replace-text-part-match-spans-runs', stage: 'PHASE1', paragraphIndex: pi };
    if (nonRun.includes(pi)) return { ok: false, reason: 'replace-text-part-paragraph-not-plain', stage: 'PHASE1', paragraphIndex: pi };
  }
  const targetRuns = [];
  for (const t of targets) { if (!targetRuns.some(r => r.paragraphIndex === t.paragraphIndex && r.runIndex === t.runIndex)) targetRuns.push({ paragraphIndex: t.paragraphIndex, runIndex: t.runIndex }); }
  for (const r of targetRuns) {
    const t = String(paragraphs[r.paragraphIndex].GetElement(r.runIndex).GetText(textOpts) || '');
    if (/[\\r\\n\\t]/.test(t)) return { ok: false, reason: 'replace-text-part-run-has-control-char', stage: 'PHASE1', paragraphIndex: r.paragraphIndex, runIndex: r.runIndex };
  }
  // PHASE 2 (mutate): each targeted run IN PLACE, exactly the targeted occurrences replaced; every run read back
  const results = [];
  for (const r of targetRuns) {
    const el = paragraphs[r.paragraphIndex].GetElement(r.runIndex);
    const t = String(el.GetText(textOpts) || '');
    const mine = new Set(targets.filter(x => x.paragraphIndex === r.paragraphIndex && x.runIndex === r.runIndex).map(x => x.inRun));
    let out = ''; let from = 0;
    for (let k = 0; k < MAX; k += 1) {
      const at = t.indexOf(FIND, from);
      if (at < 0) { out += t.slice(from); break; }
      out += t.slice(from, at) + (mine.has(k) ? REPLACE : FIND);
      from = at + FIND.length;
    }
    let cleared; try { cleared = el.ClearContent(); } catch (e) { cleared = false; }
    let added; try { added = el.AddText(out); } catch (e) { added = false; }
    let now = null; try { now = String(el.GetText(textOpts) || ''); } catch (e) {}
    const ok = now === out;
    results.push({ ok, reason: ok ? null : 'replace-text-part-run-write-readback-differs', paragraphIndex: r.paragraphIndex, runIndex: r.runIndex, cleared: cleared !== false, added: added !== false });
  }
  const replacedCount = results.filter(x => x.ok).length;
  const allOk = results.length === targetRuns.length && results.every(x => x.ok);
  return { ok: allOk, reason: allOk ? null : 'replace-text-partial-failure', stage: allOk ? 'DONE' : 'PHASE2', totalOccurrencesBefore, requestedOccurrence: occurrence, replacedRuns: replacedCount, results };
} catch (err) { return { ok: false, reason: 'replace-text-threw', stage: 'UNEXPECTED', error: String((err && err.message) || err).slice(0, 300) }; }
`;
}

// ---- verify ---------------------------------------------------------------------------------------

/** L1/L3 together, by direct reconstruction from the targets RE-DERIVED from the BEFORE
 * observation (classify()'s own evidence is never persisted onto `op` -- no family in this
 * codebase relies on that; `op` carries only its own planned fields, exactly as `plan()` returned
 * them, so verifyPrimitive/wholeTaskChecks independently re-run the SAME `paragraphUnits` /
 * `occurrencesAcrossUnits` classify() used, against `before`'s own observation -- the SAME "never trust the earlier snapshot,
 * re-derive from the fresh observation at hand" discipline every other family's verify side
 * already follows). Never a blanket "0 occurrences remain" scan (which a `replace` that happens to
 * CONTAIN `find` would legitimately fail -- the SAME "contains-mode" hazard text.cjs's own
 * wholeTaskChecks names for rewrite_paragraph). For each block that held a target: the expected
 * text is the ORIGINAL (before) text with ONLY the targeted offsets replaced, highest offset
 * first (so an earlier offset's own position is never shifted by a later substitution, mirroring
 * the engine's own descending-order mechanism) -- NOT a blind global replace of every occurrence
 * (occurrence: N must change only the ONE recorded occurrence, even if the block holds others).
 * Every block NOT in that set must be byte-identical before/after. */
function expectedBlockText(beforeText, targetsInBlock, find, replace) {
  const offsets = targetsInBlock.map(t => t.offset).sort((a, b) => b - a);
  let text = beforeText;
  for (const off of offsets) {
    if (text.slice(off, off + find.length) !== find) return null;
    text = text.slice(0, off) + replace + text.slice(off + find.length);
  }
  return text;
}

/** The SAME target selection classify() made, re-derived from an observation's paragraph units (`before`'s own, not
 * a stored snapshot): every occurrence of `op.find`, then narrowed to `op.occurrence`. */
function targetsFor(op, units, primary) {
  let hits = occurrencesAcrossUnits(units, op.find);
  if (op.scope) {
    const sr = scopeRange(primary, units, op.scope);
    hits = sr.ok ? hits.filter(h => h.unitIndex >= sr.lo && h.unitIndex < sr.hi) : [];
  }
  if (op.occurrence === 'all') return hits;
  return hits[op.occurrence - 1] !== undefined ? [hits[op.occurrence - 1]] : [];
}

const sameSlot = (a, b) => a.kind === b.kind && a.blockIndex === b.blockIndex && a.itemIndex === b.itemIndex && a.row === b.row && a.col === b.col && a.para === b.para;

/** every other paragraph of the document, as plain data: body unit texts, each section's header/footer part texts, every note chain (used to prove NOTHING outside a part scope moved) */
function partsSnapshot(primary) {
  const doc = (primary && primary.document) || {};
  const out = { body: null, parts: {}, notes: {} };
  const u = paragraphUnits(primary);
  out.body = u.ok ? u.units.map(x => x.text) : null;
  (Array.isArray(doc.sections) ? doc.sections : []).forEach((sec, i) => {
    for (const kind of ['header', 'footer']) for (const variant of ['default', 'even', 'title']) {
      const part = sec && sec[kind] ? sec[kind][variant] : null;
      out.parts[`${i}:${kind}:${variant}`] = part ? part.paras.map(x => x.text) : null;
    }
  });
  for (const kind of ['footnote', 'endnote']) out.notes[kind] = Array.isArray(doc[`${kind}Chains`]) ? doc[`${kind}Chains`].map(c => c.paragraphs.slice()) : null;
  return out;
}

function verifyPartPrimitive(op, before, after) {
  const bp = before && before.primary; const ap = after && after.primary;
  const pu = partUnits(bp, op.scope);
  if (!pu.ok) return { ok: false, evidence: { reason: pu.reason, side: 'before' } };
  const hits = occurrencesAcrossUnits(pu.units.map((x, i) => ({ ...x, blockIndex: i })), op.find);
  const targets = op.occurrence === 'all' ? hits : hits[op.occurrence - 1] ? [hits[op.occurrence - 1]] : [];
  if (targets.length === 0) return { ok: false, evidence: { reason: 'replace-text-no-targets-in-before-observation' } };
  const byUnit = new Map();
  for (const t of targets) { if (!byUnit.has(t.unitIndex)) byUnit.set(t.unitIndex, []); byUnit.get(t.unitIndex).push(t); }
  const wantTexts = pu.units.map((x, i) => (byUnit.has(i) ? expectedBlockText(x.text, byUnit.get(i), op.find, op.replace) : x.text));
  if (wantTexts.some(t => t === null)) return { ok: false, evidence: { reason: 'replace-text-expected-text-not-derivable' } };
  const b = partsSnapshot(bp); const a = partsSnapshot(ap);
  const mismatches = [];
  const same = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  if (!same(b.body, a.body)) mismatches.push({ where: 'body' });
  const kind = pu.kind;
  if (kind === 'header' || kind === 'footer') {
    const key = `${pu.locator.section.index}:${kind}:${pu.locator.variant}`;
    if (!same(a.parts[key], wantTexts)) mismatches.push({ where: key, expected: wantTexts, afterText: a.parts[key] });
    for (const k of Object.keys(b.parts)) if (k !== key && !same(b.parts[k], a.parts[k])) mismatches.push({ where: k, reason: 'untouched-part-changed' });
    for (const nk of ['footnote', 'endnote']) if (!same(b.notes[nk], a.notes[nk])) mismatches.push({ where: nk, reason: 'untouched-notes-changed' });
  } else {
    const other = kind === 'footnote' ? 'endnote' : 'footnote';
    const chainsB = b.notes[kind]; const chainsA = a.notes[kind];
    if (!chainsB || !chainsA || chainsB.length !== chainsA.length) mismatches.push({ where: kind, reason: 'note-count-changed' });
    else chainsB.forEach((c, i) => {
      const want = i === pu.noteIndex ? [wantTexts[0]] : c;
      if (!same(chainsA[i], want)) mismatches.push({ where: `${kind}:${i}`, expected: want, afterText: chainsA[i] });
    });
    if (!same(b.notes[other], a.notes[other])) mismatches.push({ where: other, reason: 'untouched-notes-changed' });
    for (const k of Object.keys(b.parts)) if (!same(b.parts[k], a.parts[k])) mismatches.push({ where: k, reason: 'untouched-part-changed' });
  }
  return mismatches.length === 0
    ? { ok: true, evidence: { scope: kind, targetUnits: [...byUnit.keys()], replaced: targets.length } }
    : { ok: false, evidence: { reason: 'replace-text-part-text-mismatch', mismatches } };
}

function verifyPrimitive(op, before, after) {
  if (op.scope && partKindOf(op.scope)) return verifyPartPrimitive(op, before, after);
  const beforeBlocks = (before && before.primary && before.primary.blocks) || [];
  const afterBlocks = (after && after.primary && after.primary.blocks) || [];
  const bu = paragraphUnits(before && before.primary);
  if (!bu.ok) return { ok: false, evidence: { reason: bu.reason, detail: bu.detail, side: 'before' } };
  const targets = targetsFor(op, bu.units, before && before.primary);
  if (targets.length === 0) return { ok: false, evidence: { reason: 'replace-text-no-targets-in-before-observation' } };
  if (beforeBlocks.length !== afterBlocks.length) return { ok: false, evidence: { reason: 'replace-text-block-count-changed', before: beforeBlocks.length, after: afterBlocks.length } };
  const au = paragraphUnits(after && after.primary);
  if (!au.ok) return { ok: false, evidence: { reason: au.reason, detail: au.detail, side: 'after' } };
  // the paragraph structure (every list item, every cell paragraph) is exactly the one before: same units, same slots, same order
  if (bu.units.length !== au.units.length || bu.units.some((u, i) => !sameSlot(u, au.units[i]))) {
    return { ok: false, evidence: { reason: 'replace-text-paragraph-structure-changed', before: bu.units.length, after: au.units.length } };
  }
  const byUnit = new Map();
  for (const t of targets) { if (!byUnit.has(t.unitIndex)) byUnit.set(t.unitIndex, []); byUnit.get(t.unitIndex).push(t); }
  const mismatches = [];
  bu.units.forEach((b, i) => {
    const a = au.units[i];
    if (byUnit.has(i)) {
      const expected = expectedBlockText(b.text, byUnit.get(i), op.find, op.replace);
      if (expected === null || a.text !== expected) mismatches.push({ blockIndex: b.blockIndex, unitIndex: i, kind: b.kind, expected, afterText: a.text });
    } else if (a.text !== b.text) {
      mismatches.push({ blockIndex: b.blockIndex, unitIndex: i, kind: b.kind, expected: b.text, afterText: a.text, reason: 'untouched-block-changed' });
    }
  });
  return mismatches.length === 0
    ? { ok: true, evidence: { targetBlocks: [...new Set(targets.map(t => t.blockIndex))], targetUnits: [...byUnit.keys()] } }
    : { ok: false, evidence: { reason: 'replace-text-block-text-mismatch', mismatches } };
}

function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2 (no `before` snapshot here, the SAME limitation track-replace.cjs's own wholeTaskChecks
 * states for itself: "cannot filter by novelty, only by location when one resolves") -- for
 * `occurrence: 'all'`, `find` must be gone everywhere UNLESS `replace` legitimately contains it
 * (the same contains-mode vacuous-pass reasoning as verifyPrimitive above); for a numbered
 * occurrence, only the weaker "replace appears somewhere" is checkable without a before/after
 * pair -- the PRECISE, per-occurrence proof already ran in verifyPrimitive (L1), which DOES have
 * both. */
function wholeTaskChecks(op, finalObservation) {
  const after = finalObservation && finalObservation.primary;
  const blocks = (after && after.blocks) || [];
  // GH #499 U1 v2 (LIVE run1): the replacement may live ONLY in a table cell or a list item (a scoped replace over one table) -- no paragraph BLOCK carries that text, the paragraph UNITS do
  const au = after ? paragraphUnits(after) : { ok: false };
  const snap = after ? partsSnapshot(after) : null;
  const inParts = !!snap && (Object.values(snap.parts).some(p => Array.isArray(p) && p.some(t => t.includes(op.replace))) || Object.values(snap.notes).some(l => Array.isArray(l) && l.some(c => c.some(t => t.includes(op.replace)))));
  const replacePresent = blocks.some(b => typeof b.text === 'string' && b.text.includes(op.replace)) || (au.ok && au.units.some(u => u.text.includes(op.replace))) || (partKindOf(op.scope) !== null && inParts);
  // a scope: the same text may legitimately remain OUTSIDE it, so "every occurrence is gone" is not checkable without the before snapshot (verifyPrimitive proves the scoped change AND that everything outside is byte-identical)
  if (op.occurrence !== 'all' || op.scope) {
    return [{ name: `${op.id}: replace is present somewhere in the final document`, ok: replacePresent }];
  }
  const findGone = !blocks.some(b => typeof b.text === 'string' && b.text.includes(op.find));
  const vacuous = typeof op.replace === 'string' && op.replace.includes(op.find);
  return [{ name: `${op.id}: every occurrence of find is gone (occurrence:'all') -- or replace legitimately contains find`, ok: findGone || vacuous },
    { name: `${op.id}: replace is present somewhere in the final document`, ok: replacePresent }];
}

function producedText(op) {
  return typeof op.replace === 'string' ? op.replace : null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, commandBodyPart, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, INTENTS, partUnits, occurrencesAcrossBlocks, paragraphUnits, occurrencesAcrossUnits, expectedCountsOf,
};
