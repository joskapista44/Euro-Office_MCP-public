'use strict';

// R3b U8: the DOCX WRITE contract of docx_execute_task -- the step schemas and constraints, the DOCX intent stages,
// the composition rules, toAdapterStep, validateDocxWriteRequest and inputSchema. Moved verbatim from
// docx-write-tools.cjs (which re-exports every public name with the same identity); no behaviour change.

/**
 * GH #219 2/2 (DOCX P0, Lane B) -- the product WRITE contract for `docx_execute_task` (owner decisions,
 * docs/GH219-DOCX-WRITE-CONTRACT-DESIGN.md section 9, decisions 2-4). GH #228 (RELEASED, owner GO 2026-10-19,
 * docs/GH228-DOCX-WRITE-RELEASE-GATE-PROPOSAL.md): DOCX_WRITE_ALLOWLIST = [rewrite_paragraph] and the tool is named in
 * tools.cjs EXPOSED_CAPABILITY_TOOLS; before the owner's GO the list is empty and the tool is not registered. This module owns the docx-specific pieces only; every format-neutral piece (schema
 * validator, the recursive security walk, the executor, the plan validator, the receipt projection) is
 * IMPORTED from `write-tools.cjs` / `read-tools.cjs` / `core/execution/*` -- `write-tools.cjs` itself gained
 * only export lines + one additive parameter (`mapExecutionResult`'s `toolName`) for this; its own behaviour
 * on the xlsx path is unchanged (test/acceptance/m11-4a1-write-handler.test.cjs stays green, unmodified).
 *
 * Intent inventory (GH #219 2/2, decision 1 -- the "33 vs 28" question, now measured): `docx/intents.cjs`'s
 * `INTENTS` (the M4 28/28 migration list) plus `docx/capabilities.cjs`'s `NEW_INTENTS` (5 post-M4 additions:
 * define_style, modify_style, set_page_setup, format_table, set_numbering -- the SAME two lists `adapter.cjs`'s
 * own `BY_INTENT` merges) give 28 + 5 = 33, matching the card's "33 adapter semantics". `docxRoutedIntents()`
 * below is the UNION of both lists' intent names -- the full docx-routed set, not just the 28.
 *
 * DOCX_WRITE_ALLOWLIST (write-tools.cjs) was EMPTY in GH #219 (every step was therefore refused REFUSED_NOT_ALLOWLISTED);
 * with the GH #228 proposal it is [rewrite_paragraph] and every OTHER routed docx intent is refused REFUSED_NOT_ALLOWLISTED (a known docx intent, not yet released) rather than
 * REFUSED_CROSS_FORMAT (the xlsx-side classification a docx intent gets today when offered to
 * xlsx_execute_task) -- this is the one behavioural difference this unit adds, and it is the GH #219
 * "unsupported intent" required-test category.
 */

const { docxAdapter } = require('../adapters/docx/adapter.cjs');
const { INTENTS } = require('../adapters/docx/intents.cjs');
const { NEW_INTENTS } = require('../adapters/docx/capabilities.cjs');
const imageIdXml = require('../adapters/docx/image-id-xml.cjs'); // structured image addressing: the structured image id (stored wp:docPr@id + part)
const pageSetupFamily = require('../adapters/docx/families/page-setup.cjs'); // GH #455 U2b: the stored verify of set_page_setup `type`
const chartDataFamily = require('../adapters/docx/families/chart-data.cjs'); // GH #453 D U2: set_chart_data
const FONT_PLAN = require('./docx-font-write-plan.cjs'); // GH #458 U1b: the pre-write named refusals + the post-save font statement (pure)
// GH #324 follow-up: the schema `pattern` string for every `language` field is DERIVED from this
// ONE regex (families/style-definition.cjs's own guard), the same way write-tools.cjs already
// reuses COMMENT_MAX_TEXT/PIVOT_FUNCTIONS from their owning family -- not a second, hand-kept copy.
const LANGUAGE_PATTERN_SOURCE = require('../adapters/docx/families/style-definition.cjs').LANGUAGE_PATTERN.source;
const { DASH_NAMES, STROKE_WIDTH_MIN_EMU, STROKE_WIDTH_MAX_EMU } = require('../adapters/docx/families/shape-insert.cjs'); // GH #443 U2: the SAME dash-name list / width range the planner checks
const shapeEditFamily = require('../adapters/docx/families/shape-edit.cjs');
const { ARROWHEAD_TYPE_NAMES, ARROWHEAD_SIZE_NAMES, AUTOFIT_NAMES } = shapeEditFamily; // GH #443 U2: the SAME arrowhead type/size name lists set_shape_line's planner checks; GH #441 U-AF2: the SAME autofit name list set_textbox_layout's planner checks
// GH #314: the border `space` allowlist is DERIVED from formatting.cjs's own write-side table (not
// a second, hand-kept copy) -- the same reuse convention LANGUAGE_PATTERN_SOURCE above already has.
const { BORDER_SPACE_POINTS } = require('../adapters/docx/families/formatting.cjs');
// R3b U3: the format-neutral WRITE primitives come from the shared modules, never from write-tools.cjs
// (that module is the XLSX WRITE implementation and loads the whole XLSX adapter graph).
const { refuse, toExecutorTask, MAX_STEPS, FILE_ID, ID, LINK_URL_PATTERN, checkWriteEnvelope, stepObjectRefusal, stepSchemaRefusal, stepShapeRefusal, stepPlanRefusal, taskPlanRefusal } = require('./write-contract.cjs');
const { classifyIntent } = require('./write-intent.cjs');
const { DOCX_WRITE_ALLOWLIST } = require('./docx-write-allowlist.cjs');


// ---- intent classification (the docx-side mirror of write-tools.cjs's intentRefusal) -------------------

const docxRoutedIntents = () => new Set([...INTENTS, ...NEW_INTENTS].map(i => i.intent));
const xlsxRoutedIntents = () => new Set(require('./tools.cjs').xlsxRoutedIntents());

// GH #391 U2 (2026-11-07): `replace_text` used to hint a first-attempt caller toward
// rewrite_paragraph, because no in-place find/replace intent existed yet. GH #490 (2026-11-21)
// shipped one -- the hint entry is removed here: `docxIntentRefusal`'s own allowlist check
// (below) now resolves `replace_text` before this map is ever consulted, so the entry would be
// dead code, and leaving it would misleadingly keep teaching the OLD "there is no such intent"
// line. The map is kept (empty today) for the next first-attempt-guess hint, not removed.
const UNKNOWN_INTENT_HINTS = Object.freeze({});

// R3b U7: the DOCX tool's own refusal stages, in order, between its allowlist and the shared READ-operation /
// unknown-intent tail (write-intent.cjs classifyIntent; the READ operations are the read-contract.cjs object
// read-tools.cjs re-exports).
const DOCX_INTENT_STAGES = Object.freeze([
  { code: 'REFUSED_NOT_ALLOWLISTED', has: intent => docxRoutedIntents().has(intent),
    reason: (intent, index) => `step ${index}: ${intent} is a routed DOCX intent outside the WRITE release allowlist (${DOCX_WRITE_ALLOWLIST.join(', ') || 'empty'})` },
  { code: 'REFUSED_CROSS_FORMAT', has: intent => xlsxRoutedIntents().has(intent),
    reason: (intent, index) => `step ${index}: ${intent} is an XLSX intent (this is the DOCX WRITE tool)` },
]);

/** The class of one step's intent in the DOCX WRITE tool: null = allowlisted, else the refusal. */
function docxIntentRefusal(intent, index) {
  return classifyIntent(intent, index, { allowlist: DOCX_WRITE_ALLOWLIST, stages: DOCX_INTENT_STAGES, unknownHint: name => UNKNOWN_INTENT_HINTS[name] });
}

// ---- schema (one step schema per allowlisted intent; additive, bounded by DOCX_WRITE_ALLOWLIST) -------

// GH #228 (RELEASED, owner GO 2026-10-19): rewrite_paragraph. The selector is the STABLE SEMANTIC one the shared resolver
// reads (resolver.cjs resolveStableTarget / field-contract.cjs SELECTOR_KEYS) -- physical locators (index / position / offset /
// paragraphIndex), bookmark / tableCell and `ref` are NOT in the schema, so they are refused pre-dispatch as UNKNOWN_FIELD
// (exact targeting; the planner would refuse them later with its own named reason). expectedPreservation is the OPTIONAL
// caller contract (families/text.cjs PRESERVED_PROPERTIES), nothing else.
const SEL_TEXT = Object.freeze({ type: 'string', minLength: 1, maxLength: 4096 });
// GH #320: the fingerprint / sectionHeading+paragraphOrdinal selector shapes are shared verbatim by
// rewrite_paragraph, insert_paragraph_before/after and delete_paragraph -- one definition, reused.
const FINGERPRINT = Object.freeze({ type: 'string', minLength: 1, maxLength: 256 });
const PARAGRAPH_ORDINAL = Object.freeze({ type: 'integer', minimum: 1, maximum: 100000 });
const PRECONDITION = Object.freeze({ type: 'object', properties: Object.freeze({ text: SEL_TEXT }), required: ['text'], additionalProperties: false });
// GH #307: a document reduced to its single, empty first paragraph has no text to name it by (every
// branch above keys off a TEXT); `emptyDocument` is a boolean sentinel, not a text anchor. ONLY
// `true` is accepted (`false` would just be a confusing way of saying "nothing"). Schema-shared with
// format_text (REWRITE_SELECTOR below), but scoped to rewrite_paragraph ONLY by field-contract.cjs
// SELECTOR_KEYS -- a format_text step naming it is refused there, named, pre-dispatch, 0 writes.
const EMPTY_DOCUMENT = Object.freeze({ const: true });
const REWRITE_SELECTOR = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    fingerprint: FINGERPRINT,
    heading: SEL_TEXT, level: Object.freeze({ type: 'integer', minimum: 1, maximum: 9 }),
    text: SEL_TEXT, contains: Object.freeze({ type: 'boolean' }), kind: Object.freeze({ enum: ['paragraph', 'heading'] }),
    headingPath: Object.freeze({ type: 'array', minItems: 1, maxItems: 9, items: Object.freeze({ type: 'object',
      properties: Object.freeze({ level: Object.freeze({ type: 'integer', minimum: 1, maximum: 9 }), text: SEL_TEXT }), required: ['level', 'text'], additionalProperties: false }) }),
    before: SEL_TEXT, after: SEL_TEXT,
    sectionHeading: SEL_TEXT, paragraphOrdinal: PARAGRAPH_ORDINAL,
    emptyDocument: EMPTY_DOCUMENT,
    precondition: PRECONDITION,
  }),
  additionalProperties: false,
});
// GH #233: insert_paragraph_before / _after. The anchor selector is NARROWER than rewrite's, each omission measured (docs/GH233-PARAGRAPH-
// INSERT-PRODUCT-DECISION.md section 2): a heading / headingPath / contains anchor APPLIES and then reports ok:false -- a failing receipt
// over a persisted change, so they stay out; `before` / `after` would be silently dropped by the insert resolver (the duplicate stays
// ambiguous); `ref` needs dependsOn.
// GH #320: `fingerprint` and `sectionHeading` + `paragraphOrdinal` are released here -- the SAME two extra branches rewrite_paragraph
// already has, alongside the existing `text` anchor (paragraphSelectorBranch below requires exactly one of the three). Both were
// ALREADY migrated at the field-contract layer (field-contract.cjs SELECTOR_KEYS) and already resolve through the shared resolver
// (resolver.cjs) and paragraph.cjs's own ordinalTerminal -- this is schema widening onto an existing, reused path, not a new resolver.
const INSERT_SELECTOR = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    text: SEL_TEXT, kind: Object.freeze({ enum: ['paragraph', 'heading'] }),
    fingerprint: FINGERPRINT, sectionHeading: SEL_TEXT, paragraphOrdinal: PARAGRAPH_ORDINAL,
    precondition: PRECONDITION,
  }),
  additionalProperties: false,
});
// GH #391 U3: a common first-attempt guess -- `style` on a single insert_paragraph_before/after step.
// There is no per-step style here; it belongs to insert_paragraphs' per-item shape instead -- named
// in the refusal itself rather than a bare "unknown field".
const INSERT_STYLE_HINT = 'style belongs to insert_paragraphs\' per-item shape ({ paragraphs: [{ text, style }] }), not a single insert_paragraph_before/after step';
// `fieldHints` is read by write-tools.cjs's check() only; it is NOT a JSON Schema keyword, so it is
// non-enumerable and never reaches the inputSchema a client receives (a strict validator may reject
// an unknown keyword).
const insertStepSchema = intent => Object.freeze(Object.defineProperty({
  type: 'object',
  properties: Object.freeze({
    intent: Object.freeze({ const: intent }), id: ID, selector: INSERT_SELECTOR,
    text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
  }),
  required: Object.freeze(['intent', 'selector', 'text']),
  additionalProperties: false,
}, 'fieldHints', { value: Object.freeze({ style: INSERT_STYLE_HINT }), enumerable: false }));
// GH #234: delete_paragraph. A deletion is proven by what SURVIVES it, so the TEXT-anchored form names the target by its exact text
// AND both neighbours: `before` / `after`, at most 80 characters (a PREFIX of the neighbour's text -- the adapter compares a
// neighbour's first 80 characters; a longer value finds nothing: fail-closed, 0 writes, measured). Without both, an already-deleted
// target cannot be told from a typo (the adapter answers FAILED delete-terminal-identity-insufficient-selector, so a lost reply could
// never be retried). GH #321: an empty `before` / `after` ('' = the document edge) names the first / last paragraph; the adapter
// proves the edge BEFORE dispatch (families/paragraph.cjs classifyDelete), so a wrong '' is refused with 0 writes -- and both empty
// (the document's only paragraph) stays refused.
// GH #320: `fingerprint` and `sectionHeading` + `paragraphOrdinal` are released as ALTERNATIVE branches to `text` -- NOT alongside it:
// `before` / `after` narrow the resolver's OWN text-branch matching (resolver.cjs) and are otherwise ignored by it, so field-contract.cjs
// refuses them beside a fingerprint/ordinal selector (the SAME exclusivity rewrite_paragraph already has -- "text would be ignored beside
// the fingerprint selector"); they are therefore required ONLY on the text branch (paragraphConstraintProblem below), never on the other
// two. `fingerprint` resolves and retries exactly like `text` (NOT_FOUND on a retry falls back to field-contract's own surviving-context
// proof when before/after are given on the text branch; a fingerprint-only retry is never SATISFIED -- safe, not idempotent, documented in
// paragraph.cjs). `sectionHeading` + `paragraphOrdinal` is accepted at THIS layer and at field-contract.cjs, and is ALWAYS refused one
// layer further in, by adapter.cjs's own ordinalAfterStructuralStep (named `ordinal-selector-on-count-changing-step`): a delete changes
// how many paragraphs its section holds, so an ordinal would not name the same paragraph on a retry -- the SAME reason insert_paragraph_*
// is the ONE count-changing intent exempted from that guard, and delete_paragraph deliberately is not. Widening the schema here still
// matters: the caller now gets that one, named, correct-layer reason instead of a pre-dispatch UNKNOWN_FIELD that looks like a typo.
// GH #391 U5: `before`/`after` are not schema `required` -- they are meaningful (and therefore
// required) ONLY on the `text` branch (see deleteSelectorProblem's own comment above this schema's
// first use, a few lines down); a fingerprint / sectionHeading+paragraphOrdinal selector never
// carries them. This minimal schema interpreter (write-tools.cjs's own `check()`) has no
// conditional-required (no JSON-Schema `if`/`then`/`dependentRequired`), so the branch-conditional
// rule stays where it already was measured correct: deleteSelectorProblem's own pre-dispatch check,
// one named reason, 0 writes. The description here states the requirement for a reader of the
// schema itself, which the bare `required` array cannot express for this selector.
const NEIGHBOUR_TEXT = Object.freeze({ type: 'string', minLength: 0, maxLength: 80, description: 'a substring of the surviving neighbour (empty string names the document edge)' });
const DELETE_SELECTOR = Object.freeze({
  type: 'object',
  description: 'Exactly one of: fingerprint | sectionHeading + paragraphOrdinal | text. When text is given, before AND after are REQUIRED '
    + '(the surviving-context proof this delete is verified by) -- refused, named, before any dispatch when either is missing.',
  properties: Object.freeze({
    text: SEL_TEXT, before: NEIGHBOUR_TEXT, after: NEIGHBOUR_TEXT, kind: Object.freeze({ enum: ['paragraph', 'heading'] }),
    fingerprint: FINGERPRINT, sectionHeading: SEL_TEXT, paragraphOrdinal: PARAGRAPH_ORDINAL,
    precondition: PRECONDITION,
  }),
  additionalProperties: false,
});
// GH #235: move_paragraph_before / _after. The moved paragraph is selected like the PRE-#320 insert anchor
// (text required, kind, precondition -- the same L2 defect for a heading / fingerprint / contains selector,
// measured on BOTH selectors of a move) and the destination is { text (required), kind? } (the contract has
// no precondition on a destination; before / after / headingPath are not honoured by the move resolver
// either). Kept as its OWN schema object, separate from insert_paragraph_*'s INSERT_SELECTOR: GH #320 is
// scoped to insert_paragraph_before/after and delete_paragraph only -- move was never asked for a fingerprint
// / sectionHeading+paragraphOrdinal source selector, and adapter.cjs's ordinalAfterStructuralStep refuses an
// ordinal on move_paragraph_* anyway (it is COUNT_CHANGING, not in ORDINAL_INSERT), so widening would only
// ever reach the SAME "refused, named" outcome delete_paragraph's ordinal branch does -- not worth sharing a
// mutable schema object across two intents outside this release's own stated scope.
const MOVE_SOURCE_SELECTOR = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    text: SEL_TEXT, kind: Object.freeze({ enum: ['paragraph', 'heading'] }),
    precondition: PRECONDITION,
  }),
  required: Object.freeze(['text']),
  additionalProperties: false,
});
const MOVE_DESTINATION = Object.freeze({
  type: 'object',
  properties: Object.freeze({ text: SEL_TEXT, kind: Object.freeze({ enum: ['paragraph', 'heading'] }) }),
  required: Object.freeze(['text']),
  additionalProperties: false,
});
const moveStepSchema = intent => Object.freeze({
  type: 'object',
  properties: Object.freeze({ intent: Object.freeze({ const: intent }), id: ID, selector: MOVE_SOURCE_SELECTOR, destinationSelector: MOVE_DESTINATION }),
  required: Object.freeze(['intent', 'selector', 'destinationSelector']),
  additionalProperties: false,
});
// GH #236: apply_list / set_list_level / set_list_type. The list family's own plan() accepts a selector of EXACTLY { text } (or { ref }), so the
// target is that and nothing else; type is bullet | numbered, level 0-8 (apply_list defaults to 0). These are the shapes the Wave 2 LIVE
// acceptance measured (docs/evidence/M4-W2-LIST-LIVE-ACCEPTANCE.md) -- a numbering's type is PER LEVEL and shared by every item on that
// numbering level. set_list_type was WITHHELD from this release: when it re-templates a level another item sits on, the family ends
// DISPATCHED_OUTCOME_UNKNOWN and the DS persists the unsaved edit on its own (LIVE g236v1 ROUND6 + guncprobe, 2026-10-19). GH #236b releases it WITH a pre-dispatch guard:
// the product always sends sharedDefinition: 'refuse' (toAdapterStep; a caller-supplied sharedDefinition is UNKNOWN_FIELD), so a level other items sit on fails closed BEFORE any dispatch.
// GH #391 U4 / GH #392: the common first-attempt guess -- several paragraphs' text as an array, one
// apply_list call for the whole bulleted/numbered run. That shape stays refused (no batched
// selector is accepted); the working one is several apply_list STEPS, same type+level, ADJACENT
// paragraphs, in ONE docx_execute_task call -- they grow ONE list (one numbering), via
// families/list.cjs's own continuation logic (continueFromText) plus the SOLO_INTENTS exception
// just below (`allApplyListSameTypeLevel`) and the adjacency check wired into that family's
// classify()/adapter.cjs's preflightDecisive. Mixed type/level, or apply_list mixed with any OTHER
// intent, stays refused (SOLO_INTENTS, unchanged).
const LIST_SELECTOR_TEXT = Object.freeze({ ...SEL_TEXT, hintOnWrongType: v => (Array.isArray(v) ? 'one paragraph per apply_list STEP, not a batched selector -- several apply_list steps (same type+level) in ONE docx_execute_task call grow one list across adjacent paragraphs' : undefined) });
const LIST_TARGET = Object.freeze({ type: 'object', properties: Object.freeze({ text: LIST_SELECTOR_TEXT }), required: Object.freeze(['text']), additionalProperties: false });
const LIST_TYPE = Object.freeze({ enum: ['bullet', 'numbered'] });
const LIST_LEVEL = Object.freeze({ type: 'integer', minimum: 0, maximum: 8 });
const listStepSchema = (intent, properties, required, description) => Object.freeze({
  type: 'object',
  ...(description ? { description } : {}),
  properties: Object.freeze({ intent: Object.freeze({ const: intent }), id: ID, selector: LIST_TARGET, ...properties }),
  required: Object.freeze(['intent', 'selector', ...required]),
  additionalProperties: false,
});
// GH #237: indent_list_item / outdent_list_item / remove_list. Same { text } target as the other list intents, no other fields. A RELATIVE step
// (indent / outdent) has a provable terminal level only after an ABSOLUTE step for the same target earlier in the SAME task (list.cjs header:
// the source silently assumed level 0; here a standalone relative step is FAILED list-relative-level-unprovable) -- so the product releases
// them only as the second step of [apply_list | set_list_level, indent | outdent] on one text (the Wave 2 LIVE shapes: apply + indent, apply + outdent).
// remove_list is the Bridge-backed removal (docx.paragraph.numbering.remove/v1, word /3 runtime only, no direct-internal fallback).
const listRelativeSchema = intent => listStepSchema(intent, {}, []);
// GH #249: replace_table_cell. The cell is named by TABLE identity + CELL identity (table.cjs cellSelector, owner W4a closure point 2): the cell's
// FULL normalized text (what read_tables returns as `text`; a merged multi-paragraph cell reads its paragraphs joined by a space), optionally with
// `tableAnchor` = the full text of ANOTHER cell that names exactly one table. Exactly that one canonical form is released: the bare { text } form
// (the rewrite_paragraph shape), the combined { tableCell, text } form, kind / precondition / heading / fingerprint / ref hints are NOT in the schema
// (UNKNOWN_FIELD / REFUSED_SHAPE pre-dispatch; the adapter refuses them as well -- measured, docs/GH249-...).
//
// GH #434 (P1, owner decision A): a SECOND, position-addressed shape --
// { tableCell: { tableAnchor, row, column, currentText } }, all four required. `row`/`column` are the
// SAME base read_tables' own `rows`/`cells` arrays use (0-based). `currentText` is the precondition
// (the cell's current normalized text; "" for a blank cell) -- a mismatch at dispatch time is
// FAIL_CLOSED, named (table-cell-precondition-mismatch, table.cjs). The two tableCell shapes are
// mutually exclusive by their own required/additionalProperties: false key sets (check() supports
// anyOf, not oneOf -- the SAME discipline PAGE_SETUP_SIZE above already uses; "at least one matches"
// = "exactly one matches" here because the TEXT shape disallows row/column/currentText and the
// POSITION shape disallows text).
const TABLE_CELL_TEXT_FORM = Object.freeze({
  type: 'object',
  properties: Object.freeze({ text: SEL_TEXT, tableAnchor: SEL_TEXT }),
  required: Object.freeze(['text']),
  additionalProperties: false,
});
const TABLE_CELL_ROW_COL = Object.freeze({ type: 'integer', minimum: 0, maximum: 100000, description: '0-based, the same index read_tables returns' });
// GH #434: currentText allows "" (a blank cell) -- SEL_TEXT's minLength: 1 would wrongly refuse that.
const TABLE_CELL_CURRENT_TEXT = Object.freeze({ type: 'string', maxLength: 4096, description: 'the cell\'s current normalized text as read_tables shows it; "" for an empty or whitespace-only cell; the write is refused if it differs' });
const TABLE_CELL_POSITION_FORM = Object.freeze({
  type: 'object',
  properties: Object.freeze({ tableAnchor: SEL_TEXT, row: TABLE_CELL_ROW_COL, column: TABLE_CELL_ROW_COL, currentText: TABLE_CELL_CURRENT_TEXT }),
  required: Object.freeze(['tableAnchor', 'row', 'column', 'currentText']),
  additionalProperties: false,
});
const CELL_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ tableCell: TABLE_CELL_TEXT_FORM }),
  required: Object.freeze(['tableCell']),
  additionalProperties: false,
});
// GH #434 (owner decision A): replace_table_cell ALONE (never insert_table_row_before/after, never
// format_table -- "HASZNALJA: replace_table_cell ES delete_table_row") also accepts the
// position-addressed tableCell shape. A SEPARATE schema node from the shared CELL_TARGET above
// (reused by rowInsertSchema and format_table), so those other CELL_TARGET callers are untouched --
// the same scoping discipline ANCHORED_CELL_TARGET_OR_POSITION below already uses for delete_table_row.
const CELL_TARGET_OR_POSITION = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    tableCell: Object.freeze({ anyOf: Object.freeze([TABLE_CELL_TEXT_FORM, TABLE_CELL_POSITION_FORM]) }),
  }),
  required: Object.freeze(['tableCell']),
  additionalProperties: false,
});
// GH #250: insert_table_row_before / insert_table_row_after. The target ROW is named by one of its cells with the #249 identity (CELL_TARGET: the full normalized cell
// text, optionally with tableAnchor = another cell that names exactly one table) -- the row the cell sits in. `terminalRowCount` (the target table's row count AFTER this
// operation, i.e. the read_tables count + 1) is REQUIRED: it is the retry proof (the adapter's SATISFIED needs the empty row on the declared side AND that count). The source's
// `terminalTableAnchor` alias, the bare { text } form and a position are not in the schema (one way to say each thing).
const ROW_COUNT = Object.freeze({ type: 'integer', minimum: 2, maximum: 1000 });
// GH #291 T-05 (owner decision): `extendMerge: true` is the EXPLICIT caller mode for an insert whose new row lands inside a
// vertical merge -- that merge grows by one row (LIVE, docs/evidence/gh291t5-row-insert-merge-probe-20261022.json). Without it the
// insert keeps refusing (the default does not change); with it an insert that cuts no merge is refused too (the flag would mean nothing).
// GH #434 (owner decision A): the new row's cells, matching its own width (checked at classify
// time -- the width is only known from a fresh read; the schema validates shape only). A falsy
// entry ('') keeps that cell blank, the pre-existing default.
const ROW_CELL_TEXTS = Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({ type: 'string', maxLength: 4096 }), description: "one string per cell of the new row, the row's width" });
const rowInsertSchema = intent => Object.freeze({
  type: 'object',
  properties: Object.freeze({ intent: Object.freeze({ const: intent }), id: ID, selector: CELL_TARGET, terminalRowCount: ROW_COUNT, extendMerge: Object.freeze({ const: true }), cellTexts: ROW_CELL_TEXTS }),
  required: Object.freeze(['intent', 'selector', 'terminalRowCount']),
  additionalProperties: false,
});
// GH #251: delete_table_row. The row is named like in #250 (a cell of the row, the #249 identity) but the surviving TABLE ANCHOR is REQUIRED: the delete's proof is "the target is absent from the anchor table
// and the row count is terminal" (table-row.cjs plan(): a delete without an anchor is refused), so the anchor must be a cell of a row that SURVIVES (an anchor in the target row is table-anchor-in-target-row).
// terminalRowCount = the table's row count AFTER the delete (read_tables count - 1), at least 1. The source's `terminalTableAnchor` alias is not in the schema.
const ANCHORED_CELL_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    tableCell: Object.freeze({
      type: 'object',
      properties: Object.freeze({ text: SEL_TEXT, tableAnchor: SEL_TEXT }),
      required: Object.freeze(['text', 'tableAnchor']),
      additionalProperties: false,
    }),
  }),
  required: Object.freeze(['tableCell']),
  additionalProperties: false,
});
// GH #434 (owner decision A): delete_table_row ALONE (never delete_table_column, never
// merge_table_cells -- "HASZNALJA: replace_table_cell ES delete_table_row") also accepts the
// position-addressed tableCell shape -- "a sor a cella sora". A SEPARATE schema node from the
// shared ANCHORED_CELL_TARGET above, so the other ANCHORED_CELL_TARGET callers are untouched.
const ANCHORED_CELL_TARGET_TEXT_FORM = Object.freeze({
  type: 'object',
  properties: Object.freeze({ text: SEL_TEXT, tableAnchor: SEL_TEXT }),
  required: Object.freeze(['text', 'tableAnchor']),
  additionalProperties: false,
});
const ANCHORED_CELL_TARGET_OR_POSITION = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    tableCell: Object.freeze({ anyOf: Object.freeze([ANCHORED_CELL_TARGET_TEXT_FORM, TABLE_CELL_POSITION_FORM]) }),
  }),
  required: Object.freeze(['tableCell']),
  additionalProperties: false,
});
const ROW_COUNT_AFTER_DELETE = Object.freeze({ type: 'integer', minimum: 1, maximum: 1000 });
// GH #252: insert_table_column_before / insert_table_column_after. The target COLUMN is the logical column of the named cell (the #249 identity, CELL_TARGET): the cell must sit in exactly ONE logical
// column; a cell that spans several columns (also several rows, GH #291 H3 / H3v) names the span's own edge: after = its right, before = its left. `terminalColumnCount` = the table's LOGICAL width after the insert (>= 2) -- the retry proof; the logical width is the
// cell count of any row WITHOUT a colspan (read_tables exposes no colspan; a short row reads as a trailing grid gap, GH #291 H4 / H5 -- other unequal widths are fail-closed uneven-logical-width). The source's `terminalTableAnchor` alias, the bare
// { text } form and a position are not in the schema.
const COLUMN_COUNT = Object.freeze({ type: 'integer', minimum: 2, maximum: 1000 });
// GH #253: delete_table_column. The column is named like in #252 (a cell of the column, the #249 identity) but the surviving TABLE ANCHOR is REQUIRED (ANCHORED_CELL_TARGET, as #251): the delete's proof is
// "the target is absent from the anchor table and the logical width is terminal" (table-column.cjs plan(): a delete without an anchor is refused), so the anchor must be a cell OUTSIDE the deleted column
// (an anchor in the target column is table-anchor-in-target-column). terminalColumnCount = the table's LOGICAL width AFTER the delete (read_tables width - 1), at least 1.
const COLUMN_COUNT_AFTER_DELETE = Object.freeze({ type: 'integer', minimum: 1, maximum: 1000 });
// GH #254: merge_table_cells. `selector` is the START corner (ANCHORED_CELL_TARGET: the #249 identity with the surviving TABLE ANCHOR REQUIRED -- a cell OUTSIDE the region, table-anchor-in-merge-region otherwise);
// `endSelector` is the region's other corner and carries NO anchor of its own (the table is the start corner's: the adapter's cross-table endSelector branch is not released). The region is the logical bounding
// rectangle of the two corners. `terminalMergedText` = the region's paragraphs in row-major order joined by a space (what read_tables returns for the merged cell) and `terminalMergedSpan` = the region's logical
// size { rows, cols } (rows * cols >= 2): the adapter derives both from the fresh read and fails closed (merge-terminal-contract-mismatch) when they differ; they are also the retry proof.
const END_CELL_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    tableCell: Object.freeze({
      type: 'object',
      properties: Object.freeze({ text: SEL_TEXT }),
      required: Object.freeze(['text']),
      additionalProperties: false,
    }),
  }),
  required: Object.freeze(['tableCell']),
  additionalProperties: false,
});
// GH #255: split_table_cell. The target is named like in #253/#254 (the #249 identity, the surviving TABLE ANCHOR REQUIRED: a cell OTHER than the target). splitRows / splitCols are the adapter's MEASURED
// geometry sets (table-merge-split.cjs SPLIT_ROWS_MEASURED [1..4] / SPLIT_COLS_MEASURED [1..7], W05 + GH #291 S2 / S2x + GH #504): the published schema says what is released, and any other
// value is REFUSED_SHAPE pre-dispatch (the acceptance pins these maxima to the adapter's constants). GH #504 LIVE-measured (prod DS /18, 2026-11-26) that on an AUTO-LAYOUT cell (no stored width) 7
// columns lands clean but 8 and 10 do not (the real engine's own ceiling on that shape) -- the unconditional membership set stays CONTINUOUS and FULLY PROVEN for that shape, no deliberate gap.
// GH #504 widens splitCols' published maximum to 10 for a DIFFERENT, narrower shape: a target table whose BEFORE package stores `<w:tblPr><w:tblLayout w:type="fixed">` (resolveStoredSplitColsSteps
// reads it before dispatch) allows up to 10 (table-merge-split.cjs splitColsCapGuard, reading the stored `storedSplitColsFixedLayout` flag); any other layout (autofit / absent / unreadable package) above
// 7 is FAIL_CLOSED pre-dispatch (named split-cols-above-7-needs-fixed-layout) -- never guessed, and the plain [1..7] auto-layout ceiling above is unchanged. A RESTORE must have rows x
// cols == the merged owner's span (GH #291 S3 / S3x: a merged owner may also split into fewer equal pieces of a measured shape); a 1 x 1 split is degenerate (the planner refuses it). The width of the
// new cells is out of the contract (W05-2).
// GH #258: format_table -- the `style` field ONLY. The table is named by ONE of its cells under the adapter's own `table` key (table-format.cjs STEP_KEYS), in the one released #249 form (CELL_TARGET:
// tableCell { text, tableAnchor? }; the cell itself is never touched). `style` is a table style NAME that must exist in the document's own table-style list (exact match, resolved by the adapter; unknown /
// ambiguous / unreadable -> fail closed, no style is created). borders / shading / cellMargins / indent / width are not in the schema (UNKNOWN_FIELD): the adapter supports them, the product does not release them here.
const SPLIT_ROWS = Object.freeze({ type: 'integer', minimum: 1, maximum: 4 });
const SPLIT_COLS = Object.freeze({ type: 'integer', minimum: 1, maximum: 10 });
const MERGED_SPAN = Object.freeze({
  type: 'object',
  properties: Object.freeze({ rows: Object.freeze({ type: 'integer', minimum: 1, maximum: 1000 }), cols: Object.freeze({ type: 'integer', minimum: 1, maximum: 1000 }) }),
  required: Object.freeze(['rows', 'cols']),
  additionalProperties: false,
});
const columnInsertSchema = intent => Object.freeze({
  type: 'object',
  properties: Object.freeze({ intent: Object.freeze({ const: intent }), id: ID, selector: CELL_TARGET, terminalColumnCount: COLUMN_COUNT }),
  required: Object.freeze(['intent', 'selector', 'terminalColumnCount']),
  additionalProperties: false,
});
const PRESERVED_VALUE = Object.freeze({ anyOf: [Object.freeze({ type: 'boolean' }), Object.freeze({ type: 'number' }), Object.freeze({ type: 'string', maxLength: 256 })] });
// GH #229 (format_text core run-formatting, PREPARATION, owner decision pending alongside #228 --
// docs/GH229-FORMAT-TEXT-PRODUCT-DECISION.md): the selector is the SAME stable-semantic shape as
// rewrite_paragraph (REWRITE_SELECTOR, reused verbatim) -- whole-paragraph targeting only. `format`
// accepts EXACTLY the seven run properties families/text.cjs's rewrite_paragraph already preserves
// (PRESERVED_PROPERTIES), plus (GH #230) color/highlight/vertAlign, plus (GH #231, below)
// alignment/spaceBefore/spaceAfter/indentLeft/indentRight/indentFirstLine/shading, plus (GH #232, below)
// tabs/borderTop/borderBottom/borderLeft/borderRight/keepNext/keepLines/pageBreakBefore/widowControl -- `style`
// (and lineSpacing, see #231) remain UNKNOWN_FIELD, a deliberate product-schema narrowing: the adapter itself
// can do more than this release allows.
// fontSize is in POINTS (test/fakes/fake-docx-driver.cjs's own pointSize()/*2 convention, matching
// the Builder's SetFontSize(points) call in formatting.cjs's commandBody); the upper bound (1638pt)
// mirrors the OOXML half-point ceiling (3276 half-points = 1638pt), not independently measured.
//
// GH #229 second slice (PREPARATION, owner decision pending alongside #228/#229): `matchText`
// (the adapter's OPTIONAL substring/range targeting -- families/formatting.cjs's `isRange` branch,
// docs/GH229-FORMAT-TEXT-PRODUCT-DECISION.md section 12) is now IN the schema -- a non-empty string
// naming the literal substring inside the resolved parent paragraph. The ambiguity/preservation
// contract is NOT re-implemented here: it is the adapter's own `plan()`/`rangeState`/`rangeTerminal`/
// `parentAddressable` (families/formatting.cjs:260-373), reused unchanged. Pre-dispatch this adds only
// a non-empty-string check (`plan()`'s own, plus this schema's `minLength:1`); the substring's
// uniqueness WITHIN the parent and the parent's own uniqueness in the WHOLE document are EXECUTION-time
// fail-closed classifications (`range-ambiguous-in-paragraph` / `format-parent-not-addressable`), the
// same way a `rewrite_paragraph`/whole-paragraph `format_text` selector's ambiguity is -- never a
// pre-dispatch REFUSED_SHAPE.
//
// GH #230 (PREPARATION, owner decision pending alongside #228/#229): color/highlight/vertAlign --
// EXACTLY the MEASURED W-08 value shapes (families/formatting.cjs's own `normalizeW08`/`HEX_RE`/
// `HIGHLIGHT_VALUES`/`VERT_ALIGN_VALUES`, :166-184; the write calls `range.SetColor(Api.HexColor(...))`/
// `SetHighlight`/`SetVertAlign`, :535-537), already LIVE-proven through this SAME product intent
// (docs/evidence/w08-color-highlight-vertalign-acc3-PASS-20261006.json, before this unit existed --
// this is productization of an already-working adapter capability, not new adapter behaviour).
// `color` accepts ONLY `#RRGGBB` -- no 'auto'/reset value is accepted, because no SetColor call shape
// for resetting to auto was ever measured (the header comment's `Api.AutoColor` constructor exists
// but was not the one the W-08 probe picked as working); READ can still observe 'auto' on a run that
// was never explicitly coloured (src/drivers/eurooffice/docx-driver.cjs's `colorHex`, :186-195:
// `null` -> 'auto', `IsAutoColor()` -> 'auto', else '#RRGGBB') -- this is an asymmetry, not an
// oversight: see docs/GH230-FORMAT-TEXT-COLOR-HIGHLIGHT-VERTALIGN-DECISION.md section 2.
//
// GH #231 (PREPARATION, owner decision pending alongside #228/#229/#230): the paragraph-level keys,
// shared by BOTH the whole-paragraph and the matchText/range write path (the SAME `paraPr` block,
// formatting.cjs:538-549 / :618-629) -- a paragraph-level key is NEVER refused for being combined
// with `matchText`; it writes the PARENT paragraph regardless, exactly as docs/W09-TABS-BORDERS-
// PAGINATION-DESIGN-20261007.md section 1 already documents for this family ("a PARAGRAFUS-szintu
// mezok a RANGE celzas eseten IS a SZULO bekezdesre irodnak"). `indentLeft`/`indentRight`/
// `indentFirstLine`/`shading` are LIVE-PROVEN through this SAME product intent
// (docs/evidence/w09-indent-shading-acc3-PASS-20261006.json, including the hanging-indent case --
// a NEGATIVE indentFirstLine, -12pt, measured APPLIED). `alignment`/`spaceBefore`/`spaceAfter` have
// the SAME simple points<->twips write/read convention (docx-driver.cjs:327-333) but NO equivalent
// LIVE evidence file through this product path -- shipped here as code-measured, flagged in
// docs/GH231-FORMAT-TEXT-PARAGRAPH-PROPS-DECISION.md section 4 for this unit's OWN LIVE harness to
// be the first to verify. `lineSpacing` is DELIBERATELY EXCLUDED: its READ conversion
// (docx-driver.cjs:334, `n>10 ? (n>=200 ? n/240 : (n+1)/100) : n`) is NOT a clean inverse of the
// WRITE's `*240` (formatting.cjs:543/623) for any value below 200/240≈0.833 -- a code-verified
// round-trip defect (write 0.5 -> read back 1.21), not merely unmeasured; see decision doc section 5.
// `shading` accepts ONLY a BARE 6-hex-digit string, NO leading '#' -- UNLIKE `color`/`FORMAT_TEXT_VALUE`'s
// own `#RRGGBB` convention: `normalizeShading` stores `hex.toUpperCase()` without a '#'
// (families/formatting.cjs:112-118) and the REAL driver's read side returns the SAME bare form
// (`h.toUpperCase()`, no '#', docx-driver.cjs:352-354) -- this schema matches the MEASURED shape so
// the written value round-trips character-for-character through read_formatting, not a cosmetic
// `#`-prefixed contract that would silently differ from what comes back. Same 'auto' asymmetry as
// `color`: no 'auto' write value (`SHADING_HEX_RE` is hex-only); READ can still observe 'auto'
// (docx-driver.cjs:348-350).
//
// GH #232 (PREPARATION, owner decision pending alongside #228..#231 -- docs/GH232-FORMAT-TEXT-TABS-BORDERS-PAGINATION-DECISION.md):
// tabs / per-side borders / pagination flags, the MEASURED W-09 axes (docs/W09-TABS-BORDERS-PAGINATION-DESIGN-20261007.md,
// docs/evidence/w09-3-live-acceptance-PASS-20261007.json), through the SAME paragraph-level `paraPr` block as #231. Every
// limit the adapter itself enforces is mirrored here so the refusal is PRE-DISPATCH (families/formatting.cjs:120-145,
// :218-226):
//   tabs        array of { pos (points, >= 0), align 'left' | 'right' | 'center' (GH #290) } -- NO leader, no decimal; [] removes
//               the paragraph's own tabs (GH #290 F-02, a style's tabs untouched)
//               (measured: decimal is silently stored as left, a leader argument is ignored).
//               The write REPLACES the whole list (W09-1e); the READ returns { pos, align } in the same points.
//   border*     { style 'single', size (points), color '#RRGGBB' } OR { style 'none' } (GH #290: removes the side) per side,
//               four independent sides (W09-1e); other styles refused (measured: silently stored as none). ASYMMETRY:
//               the adapter accepts the colour WITH the '#' (HEX_RE) but the driver READ returns it BARE ('FF0000', or
//               'auto') -- the OPPOSITE of `shading`; a caller comparing strings must strip the '#' (decision doc section 4).
//   pagination  keepNext/keepLines/pageBreakBefore/widowControl true or false (GH #290: false writes an explicit override, proven
//               by the read's paginationDirect; widowControl false measured 2026-10-23).
// The bounds on pos (<= 1000pt, the #231 indent bound), size (0.125..12pt) and the 32-entry tab cap are SCHEMA GUARDS, not
// measurements; what IS derived from the measured quantisation is the GRID check in DOCX_CONSTRAINTS.format_text below.
const TAB_STOP = Object.freeze({
  type: 'object',
  properties: Object.freeze({ pos: Object.freeze({ type: 'number', minimum: 0, maximum: 1000 }), align: Object.freeze({ enum: ['left', 'right', 'center'] }) }),
  required: Object.freeze(['pos', 'align']),
  additionalProperties: false,
});
// GH #290: a side is EITHER { style 'single', size, color } OR { style 'none' } (removes it: an explicit w:val="none").
const BORDER_SIDE = Object.freeze({ anyOf: Object.freeze([
  Object.freeze({
    type: 'object',
    properties: Object.freeze({
      style: Object.freeze({ const: 'single' }),
      size: Object.freeze({ type: 'number', minimum: 0.125, maximum: 12 }),
      color: Object.freeze({ type: 'string', pattern: '^#[0-9a-fA-F]{6}$' }),
      // GH #314 (LIVE-measured): optional, points -- deliberately NO
      // enum/range HERE -- measured: a bound at this schema layer is caught FIRST, with a generic
      // "unsupported value" that never reaches formatGridProblem's own, enumerated message below.
      // formatGridProblem is the SOLE authority on which numbers are acceptable (0..31 would be
      // just as wrong a bound as an enum: it would steal -1/32 from the same enumerated message).
      // The SAME split size/tabs already use (GH #232): a loose schema, a precise constraint fn.
      space: Object.freeze({ type: 'number' }),
    }),
    required: Object.freeze(['style', 'size', 'color']),
    additionalProperties: false,
  }),
  Object.freeze({ type: 'object', properties: Object.freeze({ style: Object.freeze({ const: 'none' }) }), required: Object.freeze(['style']), additionalProperties: false }),
]) });
// GH #290: keepNext / keepLines / pageBreakBefore / widowControl true OR false (false = an explicit override of the style).
const PAGINATION_FLAG = Object.freeze({ type: 'boolean' });
const FORMAT_TEXT_VALUE = Object.freeze({
  bold: Object.freeze({ type: 'boolean' }), italic: Object.freeze({ type: 'boolean' }),
  underline: Object.freeze({ type: 'boolean' }), strike: Object.freeze({ type: 'boolean' }),
  // GH #483 U4: schema-accepted so a caller gets the SPECIFIC named refusal (noproof-not-
  // preserved-by-engine, families/formatting.cjs's own normalizeWanted) instead of a generic
  // "unknown format properties" error -- never actually written, see that refusal's own comment.
  noProof: Object.freeze({ type: 'boolean' }),
  fontFamily: Object.freeze({ type: 'string', minLength: 1, maxLength: 128 }),
  fontSize: Object.freeze({ type: 'number', minimum: 1, maximum: 1638 }),
  // GH #324 follow-up: `SetLanguage` on an invalid-looking tag is a silent no-op at the engine
  // level (measured at the style layer, families/style-definition.cjs -- the run-level setter is
  // the SAME ApiTextPr call, families/formatting.cjs), so this field was previously unvalidated
  // and could look APPLIED while writing nothing. Pattern = LANGUAGE_PATTERN_SOURCE (imported
  // above), the SAME shape STYLE_TEXT.language uses, not a second copy.
  language: Object.freeze({ type: 'string', minLength: 1, maxLength: 35, pattern: LANGUAGE_PATTERN_SOURCE }),
  color: Object.freeze({ type: 'string', pattern: '^#[0-9a-fA-F]{6}$' }),
  highlight: Object.freeze({ enum: ['none', 'black', 'blue', 'cyan', 'darkBlue', 'darkCyan', 'darkGray', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'green', 'lightGray', 'magenta', 'red', 'white', 'yellow'] }),
  vertAlign: Object.freeze({ enum: ['baseline', 'subscript', 'superscript'] }),
  alignment: Object.freeze({ enum: ['left', 'right', 'center', 'justify'] }),
  spaceBefore: Object.freeze({ type: 'number', minimum: 0, maximum: 1000 }),
  spaceAfter: Object.freeze({ type: 'number', minimum: 0, maximum: 1000 }),
  indentLeft: Object.freeze({ type: 'number', minimum: -1000, maximum: 1000 }),
  indentRight: Object.freeze({ type: 'number', minimum: -1000, maximum: 1000 }),
  indentFirstLine: Object.freeze({ type: 'number', minimum: -1000, maximum: 1000 }),
  shading: Object.freeze({ type: 'string', pattern: '^[0-9a-fA-F]{6}$' }),
  tabs: Object.freeze({ type: 'array', minItems: 0, maxItems: 32, items: TAB_STOP }),
  borderTop: BORDER_SIDE, borderBottom: BORDER_SIDE, borderLeft: BORDER_SIDE, borderRight: BORDER_SIDE,
  keepNext: PAGINATION_FLAG, keepLines: PAGINATION_FLAG, pageBreakBefore: PAGINATION_FLAG, widowControl: PAGINATION_FLAG,
  // GH #231b (docs/GH231-FORMAT-TEXT-PARAGRAPH-PROPS-DECISION.md section 8.7): previously excluded
  // from GH231 due to a code-verified READ round-trip defect (docx-driver.cjs's GetSpacingLineValue
  // conversion), now fixed. Bounds are NOT independently LIVE-measured -- same, not-yet-measured-
  // bounds convention as fontSize's 1638pt ceiling above.
  lineSpacing: Object.freeze({ type: 'number', minimum: 0.1, maximum: 10 }),
  // GH #315 (LIVE-MEASURED -- the twips hypothesis AND the GetSpacingLineRule() getter both
  // confirmed, see docs/GH315-GH318-LINE-HEIGHT-CHARACTER-SPACING-PLAN.md section 3). lineSpacingRule +
  // lineHeight are a PAIR -- the family's own normalizeWanted() (families/formatting.cjs) enforces
  // "both or neither" and the mutual exclusion with `lineSpacing` above (same underlying property,
  // different rule); this schema only gates each field's own shape. Bounds NOT independently
  // LIVE-measured, same not-yet-measured-bounds convention as `lineSpacing`'s own ceiling above.
  lineSpacingRule: Object.freeze({ enum: ['exact', 'atLeast'] }),
  lineHeight: Object.freeze({ type: 'number', minimum: 1, maximum: 1000 }),
  // GH #318 (LIVE-MEASURED, same evidence as above): run-level, signed (OOXML allows condensed
  // text), no pairing requirement.
  characterSpacing: Object.freeze({ type: 'number', minimum: -1000, maximum: 1000 }),
});
const FORMAT_TEXT_FORMAT = Object.freeze({ type: 'object', properties: FORMAT_TEXT_VALUE, additionalProperties: false });
// GH #256 (PREPARATION, owner decision pending alongside #228..#232 -- docs/GH256-FORMAT-TABLE-BORDERS-SHADING-DECISION.md): format_table
// (families/table-format.cjs) released for the TABLE-LEVEL borders and shading axes -- plus (GH #257, below) cellMargins / indent / width; `style`
// stays UNKNOWN_FIELD. The table is named exactly like replace_table_cell's cell (CELL_TARGET, table.cjs cellSelector): the step key is `table` (the
// adapter's own, families/table-format.cjs STEP_KEYS), and only the one canonical { tableCell: { text [, tableAnchor] } } form is released.
// borders: any of the six edges (top/bottom/left/right/insideH/insideV), each EITHER { style:'single', size, color } -- size is an INTEGER in
// EIGHTHS OF A POINT (the adapter's and the editor's own unit, NOT points as in format_text's borders; 4 = 0.5pt, MEASURED) and color '#RRGGBB' --
// OR { style:'none' } alone (MEASURED: a 'none' write ignores size/color, so they are refused, not accepted-and-dropped). READ (read_tables
// table.format.borders) returns the SAME size in eighths under the name `sz`, the style under `value`, and the colour as { auto, r, g, b }.
// shading: '#RRGGBB'; the fixed 'clear' pattern is the adapter's constant (READ: { val:'clear', fill:{r,g,b}, color }). The 1..96 size range is a
// SCHEMA GUARD (96 eighths = 12pt), not a measurement; only 4 eighths (0.5pt) has LIVE evidence on the product-adapter path.
const TABLE_BORDER_EDGE = Object.freeze({ anyOf: Object.freeze([
  Object.freeze({
    type: 'object',
    properties: Object.freeze({ style: Object.freeze({ const: 'single' }), size: Object.freeze({ type: 'integer', minimum: 1, maximum: 96 }), color: Object.freeze({ type: 'string', pattern: '^#[0-9a-fA-F]{6}$' }) }),
    required: Object.freeze(['style', 'size', 'color']),
    additionalProperties: false,
  }),
  Object.freeze({ type: 'object', properties: Object.freeze({ style: Object.freeze({ const: 'none' }) }), required: Object.freeze(['style']), additionalProperties: false }),
]) });
// GH #257 (PREPARATION, owner decision pending alongside #228..#256 -- docs/GH257-FORMAT-TABLE-MARGINS-INDENT-WIDTH-DECISION.md): cellMargins / indent /
// width, the three TWIPS axes of table-format.cjs (validateCellMargins :83 / validateIndent :95 / validateWidth :98). The UNIT is TWIPS (1/20 pt) on WRITE
// (SetTableCellMargin{Top,Right,Bottom,Left}(n), SetTableInd(n), SetWidth('twips', n) -- the unit string is the adapter's fixed constant) and the READ returns
// the SAME twips ({ type:'dxa', w } for the margins and the width, a bare number for the indent) -- unlike format_text's indent*/space* keys, which are POINTS.
// cellMargins needs ALL FOUR edges (the adapter refuses fewer); each margin edge and the indent is a NON-NEGATIVE integer, the width a POSITIVE one.
// Percent / point units and a negative indent are NOT measured and NOT in the schema. The 0..31680 twip range (31680 = 22 inches) is a SCHEMA GUARD, not a
// measurement; LIVE evidence exists for margins 50/60/70/80, indent 100 and width 2000 (docs/evidence/docx-w04-table-format-live-acceptance-rebased-PASS-20261012.json),
// and (GH #257b) for an explicit ZERO on all four margin edges and on the indent through THIS product path (docs/GH257B-FORMAT-TABLE-ZERO-MARGIN-INDENT-DECISION.md).
// GH #257 refused zero pre-dispatch because the editor might drop an explicit 0 (read back UNSET = a failed L1 AFTER the write); the raw probe (g257v1 ROUND 6)
// measured it stored (indent 0, margin top { dxa, 0 }) and GH #257b lifted the refusal. A zero WIDTH stays refused: it was never probed or requested.
const TWIPS = Object.freeze({ type: 'integer', minimum: 0, maximum: 31680 });
const TABLE_CELL_MARGINS = Object.freeze({
  type: 'object',
  properties: Object.freeze({ top: TWIPS, right: TWIPS, bottom: TWIPS, left: TWIPS }),
  required: Object.freeze(['top', 'right', 'bottom', 'left']),
  additionalProperties: false,
});
const TABLE_BORDERS = Object.freeze({
  type: 'object',
  properties: Object.freeze(Object.fromEntries(['top', 'bottom', 'left', 'right', 'insideH', 'insideV'].map(e => [e, TABLE_BORDER_EDGE]))),
  additionalProperties: false,
});
// GH #451 U2: format_table_cell -- the CELL-level border edges (the four cell edges only; insideH / insideV are table-level), the SAME single|none edge value format_table's
// borders take (size in EIGHTHS of a point, colour #RRGGBB, 'none' alone). Cell margins: one to four edges, twips (the calls MERGE, GH #451 U1b; the planner refuses an empty object).
const CELL_MARGINS = Object.freeze({
  type: 'object',
  properties: Object.freeze({ top: TWIPS, right: TWIPS, bottom: TWIPS, left: TWIPS }),
  additionalProperties: false,
});
const CELL_BORDERS = Object.freeze({
  type: 'object',
  properties: Object.freeze(Object.fromEntries(['top', 'right', 'bottom', 'left'].map(e => [e, TABLE_BORDER_EDGE]))),
  additionalProperties: false,
});
// GH #265 (PREPARATION, owner decision pending alongside #228..#264 -- docs/GH265-DOCX-MODIFY-STYLE-DECISION.md): modify_style takes the SAME step shape and the SAME six fields as define_style
// (STYLE_NAME / STYLE_TEXT / STYLE_PARAGRAPH below) on an EXISTING style: a missing name fails closed (modify_style-name-does-not-exist), it never creates one; the retry IS idempotent
// (SATISFIED, 0 writes -- measured MODIFY_RETRY). The adapter's L3 proves every OTHER style and the body unchanged; it does NOT compare the modified style's own UNNAMED fields (the LIVE
// harness does, from the saved styles.xml). There is no way to RESET a field (no 'auto' colour, no unset): only a value can be written.
// GH #264 (PREPARATION, owner decision pending alongside #228..#257b -- docs/GH264-DOCX-DEFINE-STYLE-DECISION.md): define_style (families/style-definition.cjs) creates a
// NEW paragraph style by name -- the adapter's own intent name (the GitHub issue calls it define_paragraph_style). EXACTLY the six fields the family measured end to end
// (docs/evidence/docx-w10-style-definition-live-rebased-PASS-20261012.json): text { bold, size (points), color } and paragraph { align, indentLeft (points), spacingAfter (points) }.
// NOT the whole #229..#232 property set: highlight / spaceBefore / indentRight / tabs / borders / pagination have NO setter in the
// family and no measurement (italic / underline / fontFamily joined via GH #292, language via GH #324 -- see STYLE_TEXT.language below) -- they, `basedOn`
// (accepted-then-refused by the adapter: UNMEASURED) and a theme colour are UNKNOWN_FIELD. `color` is a BARE 6-hex string (no '#',
// the OPPOSITE of format_text's color, like shading). A name that already exists is decided by its CONTENT (GH #264): every requested field reads back as requested -> SATISFIED,
// nothing written (so a retry is our own retry, like every other intent's); a DIFFERENT field -> FAIL_CLOSED, OPERATION_FAILED, reason define_style-name-already-exists-with-different-fields:<name>:
// <differing group.key list>, never an overwrite (the adapter's classify, families/style-definition.cjs). READ-BACK: GH #224b gave read_styles a `names` argument -- the name-targeted
// doc.GetStyle read -- so a defined custom style, which the plain GetAllStyles enumeration is blind to (CUSTOM_STYLE_LISTED=false on DS 9.3.5, GH #224), IS readable through the product by name;
// the adapter also verifies the write through its own name-targeted read (adapter.cjs styleNamesOf).
// GUARDS, not measurements: name 1..128 printable characters; size on the 0.5-point grid and indentLeft / spacingAfter on the 0.25-point grid (float-safe: the L1 compares with
// strict equality after the editor's half-point / twip rounding); size 0.5..1638 (the format_text fontSize bound), indentLeft / spacingAfter 0..1000. Measured values: size 16, bold,
// color 2255AA, align center, indentLeft 18, spacingAfter 12.
const STYLE_NAME = Object.freeze({ type: 'string', minLength: 1, maxLength: 128, pattern: '^[^\\u0000-\\u001f\\u007f]+$' });
// GH #507 U19: modify_style.next / modify_style.link ALSO accept `null` -- CLEAR the field (word /19 Bridge WRITE
// docx.style.nextLink.clear/v1). anyOf, not oneOf (check() only supports anyOf -- the SAME discipline every other
// type-union in this file uses, e.g. CHART_FORMAT_SCALAR below). define_style never offers next/link at all (plan()'s
// own refusal), so this union is modify_style-only by construction, not by a schema branch here.
const STYLE_NAME_OR_CLEAR = Object.freeze({ anyOf: Object.freeze([STYLE_NAME, Object.freeze({ type: 'null' })]) });
const STYLE_TEXT = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    bold: Object.freeze({ type: 'boolean' }),
    size: Object.freeze({ type: 'number', minimum: 0.5, maximum: 1638, description: 'POINTS, a multiple of 0.5' }),
    color: Object.freeze({ type: 'string', pattern: '^([0-9a-fA-F]{6}|auto)$', description: 'BARE 6-hex-digit RGB, e.g. 2255AA -- NO leading #, UNLIKE format_text color (#RRGGBB); or "auto" (GH #292 S8)' }),
    // GH #292 S1 (LIVE, docs/evidence/gh292-style-definition-probe-20261021.json): stored on the style; the flags only as true (false not measured on a style)
    // GH #292 S8 (LIVE): false is an explicit off on the style (not a removal back to inherited)
    italic: Object.freeze({ type: 'boolean' }),
    underline: Object.freeze({ type: 'boolean' }),
    strike: Object.freeze({ type: 'boolean' }),
    fontFamily: Object.freeze({ type: 'string', minLength: 1, maxLength: 64, pattern: '^[^\\u0000-\\u001f\\u007f]+$' }),
    // GH #324 (LIVE, probe2.json): ApiTextPr.SetLanguage persists on a style (Normal + a fresh
    // custom one), read back via ToJSON() rPr.lang.val. The engine itself does NOT validate the
    // string (an unrecognized one silently writes nothing) -- this pattern is OUR OWN guard,
    // refusing pre-dispatch rather than letting a requested write silently do nothing. The pattern
    // itself is LANGUAGE_PATTERN_SOURCE (imported above from families/style-definition.cjs) -- the
    // SAME simplified BCP-47 shape format_text's own `language` field uses below.
    language: Object.freeze({ type: 'string', minLength: 1, maxLength: 35, pattern: LANGUAGE_PATTERN_SOURCE }),
  }),
  additionalProperties: false,
});
const STYLE_PARAGRAPH = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    align: Object.freeze({ enum: ['left', 'right', 'center', 'justify'] }),
    indentLeft: Object.freeze({ type: 'number', minimum: 0, maximum: 1000, description: 'POINTS, a multiple of 0.25' }),
    spacingAfter: Object.freeze({ type: 'number', minimum: 0, maximum: 1000, description: 'POINTS, a multiple of 0.25' }),
    // GH #292 S2 (LIVE, same evidence): stored on the style; the flags only as true
    spacingBefore: Object.freeze({ type: 'number', minimum: 0, maximum: 1000, description: 'POINTS, a multiple of 0.25' }),
    indentRight: Object.freeze({ type: 'number', minimum: 0, maximum: 1000, description: 'POINTS, a multiple of 0.25' }),
    indentFirstLine: Object.freeze({ type: 'number', minimum: -1000, maximum: 1000, description: 'POINTS, a multiple of 0.25; negative = a hanging indent' }),
    keepNext: Object.freeze({ type: 'boolean' }),
    keepLines: Object.freeze({ type: 'boolean' }),
    pageBreakBefore: Object.freeze({ type: 'boolean' }),
    // GH #466 U1-G10 (LIVE): modify_style AND define_style -- format_text's own names / units / ranges; lineSpacing a MULTIPLE (converted to 240ths, never stored raw), lineSpacingRule + lineHeight (points) a PAIR; the pairing is the family's
    lineSpacing: Object.freeze({ type: 'number', minimum: 0.1, maximum: 10, description: 'a MULTIPLE of the line (1.5 = one and a half lines), not with lineSpacingRule / lineHeight' }),
    lineSpacingRule: Object.freeze({ enum: ['exact', 'atLeast'], description: 'together with lineHeight' }),
    lineHeight: Object.freeze({ type: 'number', minimum: 1, maximum: 1000, description: 'POINTS, together with lineSpacingRule' }),
  }),
  additionalProperties: false,
});
// GH #266: add_link / add_bookmark. The link target field is `href`, NOT `url`: the shared security walk (write-tools.cjs ROUTE_FIELDS) refuses a field named `url` at any depth as a broker / Nextcloud route
// override, and that gate is not relaxed; validateDocxWriteRequest maps href -> the adapter's `url` (toAdapterStep) before the planner and the executor see the step. The selector is the PARENT unit's exact text ({ text } only: no ref, no physical locator); the optional matchText is the piece of that unit the link / bookmark
// covers and must occur exactly once in it (the format_text pattern). The link target is an absolute http(s) URL or a mailto: address -- every other scheme (javascript:, file:, data:, a
// relative path, a bare host) is refused pre-dispatch, because the editor stores whatever string it is given. The bookmark name is the editor's identifier shape (the adapter's BOOKMARK_NAME).
const LINK_TARGET_TEXT = Object.freeze({ type: 'object', properties: Object.freeze({ text: SEL_TEXT }), required: Object.freeze(['text']), additionalProperties: false });
const LINK_URL = Object.freeze({ type: 'string', minLength: 8, maxLength: 2048,
  pattern: LINK_URL_PATTERN,
  description: 'absolute http:// or https:// URL, or a mailto: address (lower-case scheme); no whitespace or control characters; every other scheme is refused' });
const BOOKMARK_NAME_SCHEMA = Object.freeze({ type: 'string', pattern: '^[A-Za-z_][A-Za-z0-9_]{0,39}$', description: 'letters, digits, underscore; must not start with a digit; at most 40 characters' });
// GH #248: set_numbering fine-tunes the numbering a list item ALREADY sits on (it never makes a list). Released: `code` (the six templates), `start`, `suffix`; `symbol` stays
// UNKNOWN_FIELD (open-ended format strings, not measured). The product step carries a POLICY the adapter's own default does not: a definition other items sit on (same numbering, same level)
// is NEVER written -- the step fails closed before dispatch with a named reason (toAdapterStep sets sharedDefinition: 'refuse'). `start` is bounded by the schema (1..9999), not by a measurement.
// GH #506 (candidate widening, PENDING LIVE confirmation by test/live/docx-gh506-numbering-custom-align-product.live.cjs on the
// REGISTERED docx_execute_task path): `custom` { format, text, align } is now released -- it carries the SAME `numbering.cjs`
// SetCustomType(numFmt, lvlText, align) call `code` uses internally, just with the caller naming the numFmt/lvlText/align directly
// instead of picking one of the six fixed templates. `align` mirrors the adapter's own MEASURED_ALIGN (left/center/right, GH #506
// round 1, LIVE-confirmed prod DS /18 2026-11-26) -- a hand-synced duplicate, like SPLIT_COLS/SPLIT_COLS_MEASURED above, not an
// import. `format` is an ENUM of the numFmt values this card's harness measures LIVE through the registered tool (decimal,
// upperRoman, lowerRoman, upperLetter, lowerLetter, decimalZero) -- any that does NOT land clean on that run is narrowed back
// out, exactly the SAME discipline GH #504 already applied to SPLIT_COLS_MEASURED. `text` is a SHAPE guard (no control
// characters, at most 20 characters, and at least one `%<digit>` numbering-level placeholder, the SAME convention the six
// CODE_TABLE templates already use for lvlText e.g. '%1.') -- it does NOT verify the digit matches the TARGET item's actual
// level (that is not knowable at schema-validation time, before the document is even read); a wrong-level placeholder is a
// content choice, not a shape the schema can catch. An unmeasured `format` value, or a `text` outside the shape guard, is
// REFUSED_SHAPE pre-dispatch, same as any other out-of-range field.
// GH #319: `bulletColor`/`bulletFont` released additively -- the bullet glyph's own colour/typeface, CODE:'bullet' required in the SAME step (families/numbering.cjs's plan(), same reasoning `symbol`'s own gate already applies).
const NUMBERING_START = Object.freeze({ type: 'integer', minimum: 1, maximum: 9999 });
// GH #293 L7 (owner GO B, 2026-10-22): `scope` -- 'item' (the default: the released semantics above, unchanged) or 'list' (EXPLICIT: every
// item of the target's list at its level changes, and the result names them in affectedItems). Both scopes take the affected set from the
// editor's own numbering collection through the word /5 Bridge (a table-cell item included); off /5, or when the set / its isolation is
// not provable, the step fails closed before any write. A definition another list shares is detached first (scope 'list' only, only
// when no count can flow between the lists).
const NUMBERING_SCOPE = Object.freeze({ enum: ['item', 'list'] });
// GH #319 (LIVE-measured, gh319-bulletcolorfont-probe-20261028): the bullet GLYPH's own colour
// and typeface -- through `level.GetTextPr()` (no direct setter on the level object). Schema-level
// this is type/shape only (the HEX_RE-equivalent pattern families/numbering.cjs's own plan() also
// re-checks); the CODE:'bullet'-in-the-same-step requirement is a cross-field rule this `anyOf`-
// free object schema cannot express, so it is enforced where `symbol`'s own identical requirement
// already is -- families/numbering.cjs's plan(), which this product schema dispatches into
// unchanged (a non-bullet code + either field is refused there, named, before any write).
const NUMBERING_BULLET_COLOR = Object.freeze({ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$', description: '#RRGGBB -- the bullet glyph\'s own colour, CODE: \'bullet\' required in the same step' });
const NUMBERING_BULLET_FONT = Object.freeze({ type: 'string', minLength: 1, maxLength: 128, description: 'a font family name -- the bullet glyph\'s own typeface, CODE: \'bullet\' required in the same step. The glyph is a character code in THIS font: a symbol font (Symbol, Wingdings) draws a different shape for the same character, so set `symbol` together with `bulletFont`' });
// GH #506: see the comment above `NUMBERING_START` for the full rationale and the narrowing discipline this enum is pending.
const NUMBERING_CUSTOM_FORMAT = Object.freeze({ enum: ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter', 'decimalZero'] });
// GH #506: `maxLength` carries the 20-character bound (checked independently of `pattern`, the SAME split STYLE_NAME above
// uses) -- a lookahead-free pattern cannot express "at most N characters AND contains X somewhere" in one regex without
// enumerating every split, and test/static/tool-schema-patterns-anchored.test.cjs refuses any served pattern with a group
// modifier ((?...)) at all (llama.cpp's GBNF grammar conversion cannot parse one). The pattern itself only needs: no
// control characters, and at least one %<1-9> placeholder somewhere -- both expressible without a lookahead.
const NUMBERING_CUSTOM_TEXT = Object.freeze({ type: 'string', maxLength: 20, pattern: '^[^\\u0000-\\u001f]*%[1-9][^\\u0000-\\u001f]*$', description: 'at most 20 characters, no control characters, and at least one %<1-9> numbering-level placeholder (the same lvlText convention as the six CODE templates, e.g. \'%1.\')' });
const NUMBERING_CUSTOM = Object.freeze({
  type: 'object',
  properties: Object.freeze({ format: NUMBERING_CUSTOM_FORMAT, text: NUMBERING_CUSTOM_TEXT, align: Object.freeze({ enum: ['left', 'center', 'right'] }) }),
  required: Object.freeze(['format', 'text', 'align']),
  additionalProperties: false,
});
// GH #262 (page setup margins + portrait size, product release, docs/GH262-PAGE-SETUP-WRITE-DECISION.md):
// the ONE-step product narrowing of families/page-setup.cjs's set_page_setup. The adapter's own `plan()`
// (page-setup.cjs) already accepts ANY positive-integer portrait size and ANY non-negative-integer margin
// (measured only the ARGUMENT ORDER and the write/read/reopen mechanics, with one arbitrary tuple chosen
// to be mutually distinguishable: size {11000,14000}, margins {top:1102,right:1203,bottom:1304,left:1001},
// docs/evidence/docx-w11-page-setup-live-acceptance-rebased-PASS-20261012.json -- NOT a claim that this
// specific tuple, or any OTHER specific tuple, is independently measured). This product schema narrows
// the mechanism-level acceptance to a bounded, named set, pre-dispatch, rather than pass an unmeasured
// shape through: `size` to a GRID of the two real-world portrait paper sizes a caller would plausibly
// want (US Letter / ISO A4 -- SetPageSize is a plain 2-int call, value-agnostic by the adapter's own
// measurement, so neither size is independently riskier than the other); `margins` to a per-side RANGE
// (0..2880 twips = 0..2in), not a full-tuple enum -- the measured tuple proved ARGUMENT ORDER with four
// distinct values, not "these four values are the only allowed ones", and the mechanism itself takes the
// four sides as independent arguments.
// GH #263 (columns + startPageNumber, docs/GH263-PAGE-SETUP-COLUMNS-STARTPAGE-DECISION.md): the same
// RANGE treatment as margins, not an enum -- neither field has a small, named, real-world set the way
// paper sizes do (any positive column count / any positive start page number is a legitimate caller
// intent), and the measured tuple (columns: {count:2, space:720}, startPageNumber:7, same evidence file
// above) proved argument order with ONE distinguishable tuple, not an exhaustive allowed set. Both caps
// below are this release's own choice, not a measured limit -- flagged for review in the decision doc.
const PAGE_SETUP_SIZES = Object.freeze([
  Object.freeze({ width: 12240, height: 15840 }), // US Letter, portrait (8.5in x 11in)
  Object.freeze({ width: 11906, height: 16838 }), // ISO A4, portrait (210mm x 297mm)
]);
// check() (write-tools.cjs) supports `anyOf`, not `oneOf` -- the two sizes are mutually exclusive by
// their own distinct const pairs, so "at least one matches" and "exactly one matches" coincide here.
// GH #466 U1-G1: a THIRD alternative beside the two preset pairs -- an arbitrary size { widthTwips, heightTwips } (portrait OR landscape; the engine derives w:orient from the ratio, measured), integers in the
// family's own SIZE_TWIPS_MIN..SIZE_TWIPS_MAX range. The three alternatives are mutually exclusive by their own keys (additionalProperties:false), so a mix of the two key sets matches none = refused before dispatch.
const PAGE_SETUP_SIZE_TWIPS = Object.freeze({ type: 'object',
  properties: Object.freeze({ widthTwips: Object.freeze({ type: 'integer', minimum: pageSetupFamily.SIZE_TWIPS_MIN, maximum: pageSetupFamily.SIZE_TWIPS_MAX }), heightTwips: Object.freeze({ type: 'integer', minimum: pageSetupFamily.SIZE_TWIPS_MIN, maximum: pageSetupFamily.SIZE_TWIPS_MAX }) }),
  required: Object.freeze(['widthTwips', 'heightTwips']), additionalProperties: false });
const PAGE_SETUP_SIZE = Object.freeze({
  anyOf: [...PAGE_SETUP_SIZES.map(s => Object.freeze({ type: 'object',
    properties: Object.freeze({ width: Object.freeze({ const: s.width }), height: Object.freeze({ const: s.height }) }),
    required: Object.freeze(['width', 'height']), additionalProperties: false })), PAGE_SETUP_SIZE_TWIPS],
});
const PAGE_SETUP_MARGIN_VALUE = Object.freeze({ type: 'integer', minimum: 0, maximum: 2880 });
const PAGE_SETUP_MARGINS = Object.freeze({
  type: 'object',
  properties: Object.freeze({ top: PAGE_SETUP_MARGIN_VALUE, right: PAGE_SETUP_MARGIN_VALUE, bottom: PAGE_SETUP_MARGIN_VALUE, left: PAGE_SETUP_MARGIN_VALUE }),
  required: Object.freeze(['top', 'right', 'bottom', 'left']),
  additionalProperties: false,
});
// GH #263: columns.count 1..12 (a practical cap -- the adapter's own plan() only requires >=1), columns.space
// 0..2880 twips (same convention as margins, since it is the same unit and the same "gap" semantics).
// GH #466 U1-G12: a SECOND alternative -- UNEQUAL columns { widths, spaces } (twips; 2..12 columns, exactly widths.length - 1 gaps, every entry a positive integer; the sum must fit the section's text width -- the planner / classify's
// named refusal, it needs the live page size). The two alternatives are mutually exclusive by their own keys (additionalProperties:false).
const PAGE_SETUP_COLUMNS_UNEQUAL = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    widths: Object.freeze({ type: 'array', minItems: 2, maxItems: 12, items: Object.freeze({ type: 'integer', minimum: 1, maximum: pageSetupFamily.SIZE_TWIPS_MAX }), description: 'twips: the width of EACH column, left to right' }),
    spaces: Object.freeze({ type: 'array', minItems: 1, maxItems: 11, items: Object.freeze({ type: 'integer', minimum: 1, maximum: 2880 }), description: 'twips: the gap AFTER each column except the last (exactly widths.length - 1 entries)' }),
  }),
  required: Object.freeze(['widths', 'spaces']),
  additionalProperties: false,
});
const PAGE_SETUP_COLUMNS = Object.freeze({ anyOf: [Object.freeze({
  type: 'object',
  properties: Object.freeze({
    count: Object.freeze({ type: 'integer', minimum: 1, maximum: 12 }),
    space: Object.freeze({ type: 'integer', minimum: 0, maximum: 2880 }),
  }),
  required: Object.freeze(['count', 'space']),
  additionalProperties: false,
}), PAGE_SETUP_COLUMNS_UNEQUAL] });
// GH #263: startPageNumber 1..9999 -- a generous practical cap (four digits covers any plausible printed
// page number), not a measured limit; the adapter's own plan() only requires a positive integer.
const PAGE_SETUP_START_PAGE_NUMBER = Object.freeze({ type: 'integer', minimum: 1, maximum: 9999, description: 'restart the page numbering of THIS section at this number (1..9999). 0 is refused: the engine stores a start of 0, it does not continue the previous section; an existing restart cannot be cleared through this tool. The saved package\'s <w:pgNumType w:start> is re-read after the save and must hold exactly this value on exactly this section.' });
// GH #455 U2b: how the addressed EXISTING section begins (OOXML w:type of THAT section). LIVE-measured (GH #455 U1b): lands on exactly that section's own type; an invalid value is swallowed by the engine, so the enum refuses it.
// GH #464 U1c-b: the header / footer distance in TWIPS (from the page edge to the header / footer of THIS section) -- a non-negative integer (0 is valid; the engine validates nothing, the range check is page-setup.cjs's own, incl. "not larger than the page height" at classify)
const PAGE_SETUP_DISTANCE = Object.freeze({ type: 'integer', minimum: 0, description: 'twips (1/20 pt): the distance from the page edge to the HEADER / FOOTER of this section. 0 is valid; a value larger than the section\'s page height is refused.' });
const PAGE_SETUP_TYPE = Object.freeze({ enum: Object.freeze(['nextPage', 'evenPage', 'oddPage', 'continuous']), description: 'how THIS section begins: nextPage (new page) | evenPage / oddPage (next even / odd page) | continuous (no page break). The break BEFORE the section, not after it.' });
// GH #424 WRITE: the page-number FORMAT and/or CONTINUE-FROM-PREVIOUS of THIS section's <w:pgNumType>, through the word /14 Bridge (no public setter exists for either field). At least one of
// format / continueFromPrevious is required; continueFromPrevious cannot be combined with startPageNumber in the SAME step (one clears the stored <w:pgNumType w:start>, the other sets a literal
// value). Readback is IN-SESSION only -- the saved package's <w:pgNumType> (read_page_setup's own pageNumberStart / pageNumberFormat, section-pgnum-xml.cjs) is re-read after the save and is the
// only proof this capability has.
const PAGE_SETUP_PAGE_NUMBERING = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    format: Object.freeze({ enum: Object.freeze(['decimal', 'lowerLetter', 'lowerRoman', 'none', 'upperLetter', 'upperRoman']), description: 'the page-number format of THIS section (OOXML <w:pgNumType w:fmt>). A name outside this closed list is refused, named, before dispatch.' }),
    continueFromPrevious: Object.freeze({ const: true, description: 'clears THIS section\'s own page-number restart, so numbering continues from the previous section (removes the stored <w:pgNumType w:start> attribute entirely -- distinct from startPageNumber, which sets a literal restart; the two cannot be combined in the same step).' }),
  }),
  additionalProperties: false,
});
// section is REQUIRED, explicit, no implicit section -- same discipline page-setup.cjs's own plan()
// already enforces (its own `s.of < 1 || s.index < 0 || s.index >= s.of` check); this schema's own
// minimum bounds are pre-dispatch, the adapter's own range check at execution is the second, authoritative
// layer (defense in depth, same pattern as REWRITE_SELECTOR's rewriteSelectorBranch below).
const PAGE_SETUP_SECTION = Object.freeze({
  type: 'object',
  properties: Object.freeze({ index: Object.freeze({ type: 'integer', minimum: 0 }), of: Object.freeze({ type: 'integer', minimum: 1 }) }),
  required: Object.freeze(['index', 'of']),
  additionalProperties: false,
});
// GH #289 paragraph mode (docs/GH289-HF-DOCUMENTED-LIMITS-DECISION.md, H-01): the paragraph of an EXISTING part whose
// text changes, its formatting kept; `of` = the part's paragraph count the caller read (read_headers_footers).
const HF_PARAGRAPH = Object.freeze({
  type: 'object',
  properties: Object.freeze({ index: Object.freeze({ type: 'integer', minimum: 0 }), of: Object.freeze({ type: 'integer', minimum: 1 }) }),
  required: Object.freeze(['index', 'of']),
  additionalProperties: false,
});
// GH #289 H-07a: the later sections that INHERIT the written part (they show it without one of their own), named by the
// caller exactly as the refusal / read lists them -- a write that changes what other sections show is never implicit.
const HF_INHERITED_BY = Object.freeze({ type: 'array', items: Object.freeze({ type: 'integer', minimum: 1 }), uniqueItems: true, maxItems: 1000 });
// GH #317 "lines" (step 3): an alternative to `text` -- a full-part write of N paragraphs.
// maxItems 200 is a SCHEMA bound (a header/footer realistically holds a handful of lines), not a
// measured limit -- header-footer.cjs's own plan() is the authority for the per-line text rules
// (non-empty, no tab/line break).
const HF_LINES = Object.freeze({ type: 'array', minItems: 1, maxItems: 200, items: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) });
// GH #487 U2: an alternative to `text`/`lines` -- a run-level replace-list for a multi-text-run
// paragraph (`paragraph` required alongside it; header-footer.cjs's own plan() is the authority
// for the cross-field rules: exactly one of text/lines/runs, runs requires paragraph, runs is
// mutually exclusive with format/pageNumber, index < runsOf, unique index, runsOf matches the
// paragraph's own text-run count). `runsOf` is the caller's own believed text-run count, the SAME
// "no implicit count" discipline `paragraph: {index, of}` above already uses.
const HF_RUN_ENTRY = Object.freeze({
  type: 'object',
  properties: Object.freeze({ index: Object.freeze({ type: 'integer', minimum: 0 }), text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }),
  required: Object.freeze(['index', 'text']),
  additionalProperties: false,
});
const HF_RUNS = Object.freeze({ type: 'array', minItems: 1, maxItems: 200, items: HF_RUN_ENTRY });
const HF_RUNS_OF = Object.freeze({ type: 'integer', minimum: 1 });
// GH #487 U4 (+ U6): the explicit acknowledgment that a table/image/field in the part is kept
// (and its position preserved) by a `lines` write -- the ONLY supported shape today is exactly
// ONE of the three kinds (never a combination -- header-footer.cjs's own keepDescriptor doc
// comment names that as a deliberate scope boundary); the schema mirrors it as closely as JSON
// Schema allows: a single-item array whose sole item is one of KEEP_KINDS.
const HF_KEEP = Object.freeze({ type: 'array', items: Object.freeze({ enum: ['table', 'image', 'field'] }), minItems: 1, maxItems: 1 });
const notesStepSchema = intent => Object.freeze({
  type: 'object',
  properties: Object.freeze({ intent: Object.freeze({ const: intent }), id: ID, selector: LIST_TARGET, text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }),
  required: Object.freeze(['intent', 'selector', 'text']),
  additionalProperties: false,
});
// GH #269e: the comment string shapes (the adapter's plan() refuses a blank text / author after this).
const COMMENT_TEXT = Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 });
const COMMENT_AUTHOR = Object.freeze({ type: 'string', minLength: 1, maxLength: 512 });
const COMMENT_QUOTE = Object.freeze({ type: 'string', maxLength: 32767 });
// Release 3 trim: the step schemas / constraints of EVERY routed DOCX intent stay defined here (_ALL); the PUBLISHED sets below are exactly the allowlist (a re-release is a one-line
// allowlist change in write-tools.cjs + tools.cjs, nothing is re-written).
// GH #268d: the target is named EXACTLY one of two ways, never by docPr.id/name (dropped from
// read_images entirely -- GH #268b, editor-session-local, measured LIVE). { paragraph, ordinal? } --
// the ordinal-th (1-based, default 1) image whose parent paragraph text equals `paragraph`, counted
// in document order; or { index } -- the document-level index read_images itself returns, valid for
// one read only. The family's own plan() (image.cjs) re-enforces the XOR and re-resolves against a
// FRESH read_images observation at classify/resolve time -- never a cached one.
// GH #485 U3 Unit C / G0 (review finding: the schema never named this field at
// all -- the family's own groupChildIndex selector (image.cjs's planGroupChildSelector) was
// UNREACHABLE through the registered tool, UNKNOWN_FIELD at this schema gate before the family
// or the runtime gate were ever consulted. Shape only, here: a non-negative integer, allowed on
// BOTH IMAGE_TARGET (set_image_size/set_image_wrap) and IMAGE_EDIT_TARGET (delete_image/
// replace_image, via the spread below) -- the per-intent XOR with index/ordinal, the paragraph-
// required rule, and the per-intent group_child_unsupported refusal (delete_image/set_image_wrap)
// all stay the family's own job (image.cjs's planSelector/planGroupChildSelector), unchanged.
const IMAGE_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    paragraph: SEL_TEXT,
    ordinal: Object.freeze({ type: 'integer', minimum: 1, maximum: 1000 }),
    index: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }),
    groupChildIndex: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }),
    // structured image addressing: the STRUCTURED id read_images returns per image (the stored wp:docPr@id + the part label: 'body#4', 'header:0:default#1'), exclusive with index / paragraph; idAnchor = the state fingerprint read_images returned beside the ids
    imageId: Object.freeze({ type: 'string', pattern: imageIdXml.ID_SCHEMA_PATTERN, maxLength: 64, description: "the image's own id as read_images returns it ('body#4', 'header:0:default#1') -- valid for ONE document state; exclusive with index / paragraph" }),
    idAnchor: Object.freeze({ type: 'string', pattern: imageIdXml.ANCHOR_RE.source, description: 'the imageIdRead.anchor of the read_images the id came from: when the document state changed since, the write is refused (named) instead of risking another image' }),
  }),
  additionalProperties: false,
});
// GH #466 U1-G9: set_image_size / set_image_position -- IMAGE_TARGET plus an OPTIONAL part scope { part: body | header | footer, section (0-based), kind }; without `part` the selector is the previous one, byte for byte
const IMAGE_PART_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    ...IMAGE_TARGET.properties,
    part: Object.freeze({ enum: ['body', 'header', 'footer'] }),
    section: Object.freeze({ type: 'integer', minimum: 0, maximum: 1000 }),
    kind: Object.freeze({ enum: ['default', 'title', 'even'] }),
  }),
  additionalProperties: false,
});
// GH #296: delete_image / replace_image -- IMAGE_TARGET plus an optional `part` assertion (the
// read_images row's own part label); the family's own plan() (image.cjs) re-checks the shape and
// fails closed on a mismatch, never re-targeting.
const IMAGE_EDIT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    ...IMAGE_TARGET.properties,
    part: Object.freeze({ type: 'string', pattern: '^(body|(header|footer):[0-9]+:(default|title|even))$', maxLength: 64 }),
  }),
  additionalProperties: false,
});
// GH #308: insert_table. The anchor is the unique body-level paragraph/heading the new table goes
// right after (table-insert.cjs's own resolveAnchor -- a table/list, or a text that only occurs
// inside a table cell, is refused the same way every other family's resolveStableTarget call
// already refuses it). rows/cols 1..50 mirrors the family's own MAX_DIM (a schema sanity cap, not a
// measured limit -- Api.CreateTable(0 or negative) returns null, measured). `cells`, when given,
// must be an array of exactly `rows` rows of exactly `cols` strings (the family's own plan() is the
// authority for the exact-size cross-check; this schema states only the per-dimension bound).
const TABLE_INSERT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
const TABLE_INSERT_DIM = Object.freeze({ type: 'integer', minimum: 1, maximum: 50 });
const TABLE_INSERT_CELLS = Object.freeze({
  type: 'array', minItems: 1, maxItems: 50,
  items: Object.freeze({ type: 'array', minItems: 1, maxItems: 50, items: Object.freeze({ type: 'string', maxLength: 32767 }) }),
});
// GH #313: insert_section_break. The anchor is the unique body-level paragraph/heading the new
// section boundary closes (section-break-insert.cjs's own resolveAnchor -- same contract as
// TABLE_INSERT_TARGET above). type is required: nextPage/continuous were LIVE-measured
// (test/live/docx-gh313-section-break-probe.live.cjs), evenPage/oddPage by the GH #455 U1 probe -- nextColumn is refused
// here rather than guessed, the same NEM-MÉRT discipline set_image_wrap's `tight` value uses.
const SECTION_BREAK_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
const SECTION_BREAK_TYPE = Object.freeze({ enum: ['nextPage', 'continuous', 'evenPage', 'oddPage'] });
// GH #306: insert_image. The anchor is the unique body-level paragraph/heading the new image goes
// relative to (image-insert.cjs's own resolveAnchor -- same contract as TABLE_INSERT_TARGET
// above). `source` is `data:image/png;base64,...` OR `data:image/jpeg;base64,...` ONLY -- an
// external URL is refused by the pattern itself, never fetched; maxLength 1,400,000 is the SAME
// 1 MiB margin the XLSX insert_image schema already uses (a 1 MiB PNG base64-encodes to exactly
// 1,398,126 characters with this prefix). widthEmu/heightEmu mirror set_image_size's own positive-
// integer convention. `position` ('after' default | 'end') is image-insert.cjs's own field --
// see that family's header comment for the measured difference and the RETRY IDENTITY limit.
//
// GH #306b 2. resz: the header/footer alternative shape, mutually exclusive with the body shape
// above by `additionalProperties: false` on both (check() supports `anyOf`, not `oneOf` -- same
// discipline PAGE_SETUP_SIZE above already uses, and "at least one matches" = "exactly one
// matches" here for the SAME reason: the two shapes require disjoint key sets). `section` reuses
// PAGE_SETUP_SECTION (the SAME { index, of } contract edit_header/edit_footer already use);
// `part` is header | footer; `variant` is default | title | even -- GH #296 part 3: title/even
// only on an ALREADY-EXISTING, ALREADY-ACTIVE part, never activated (image-insert.cjs's own header
// comment, LIVE-measured via docx-gh296-hf-title-even-image-insert-probe.live.cjs). `position` (below) picks
// 'end' (the part's own last/named paragraph's existing run flow, append -- the ORIGINAL, still the
// default) or 'start' (a fresh run inserted at index 0 of that SAME paragraph).
// GH #317 (step 3): optional `paragraph` -- the SAME HF_PARAGRAPH descriptor
// edit_header/edit_footer's own paragraph mode already uses, reused as-is; absent keeps the
// pre-existing last-paragraph behaviour.
// GH #317 (step 4): optional `position` -- `'start'|'end'` (default `'end'` = the pre-existing,
// unchanged behaviour), LIVE-measured via docx-gh317-image-start-of-paragraph-probe.live.cjs.
// Its OWN named enum, a DIFFERENT schema node from the body target's step-level `position`
// (IMAGE_INSERT_POSITION, 'after'|'end' -- a different contract entirely) -- the two never share a
// property, so this never widens the body shape.
const IMAGE_INSERT_HF_POSITION = Object.freeze({ enum: ['start', 'end'] });
const IMAGE_INSERT_HEADER_FOOTER_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ section: PAGE_SETUP_SECTION, part: Object.freeze({ enum: ['header', 'footer'] }), variant: Object.freeze({ enum: ['default', 'title', 'even'] }), paragraph: HF_PARAGRAPH, position: IMAGE_INSERT_HF_POSITION }),
  required: Object.freeze(['section', 'part']),
  additionalProperties: false,
});
const IMAGE_INSERT_TARGET = Object.freeze({
  anyOf: Object.freeze([
    Object.freeze({ type: 'object', properties: Object.freeze({ afterParagraph: SEL_TEXT }), required: Object.freeze(['afterParagraph']), additionalProperties: false }),
    IMAGE_INSERT_HEADER_FOOTER_TARGET,
    // GH #306 part 4: the table-cell target -- replace_table_cell's own { tableCell: { text, tableAnchor? } } cell identity (image-insert.cjs planCell)
    Object.freeze({ type: 'object', properties: Object.freeze({ tableCell: Object.freeze({ type: 'object', properties: Object.freeze({ text: SEL_TEXT, tableAnchor: SEL_TEXT }), required: Object.freeze(['text']), additionalProperties: false }) }), required: Object.freeze(['tableCell']), additionalProperties: false }),
  ]),
});
const IMAGE_INSERT_SOURCE = Object.freeze({ type: 'string', pattern: '^data:image/(png|jpeg);base64,[A-Za-z0-9+/]+=*$', maxLength: 1400000 });
const IMAGE_INSERT_EMU = Object.freeze({ type: 'integer', minimum: 1 });
const IMAGE_INSERT_POSITION = Object.freeze({ enum: ['after', 'end'] });
// GH #322: insert_paragraphs. The anchor is the SAME { afterParagraph } contract as
// IMAGE_INSERT_TARGET/TABLE_INSERT_TARGET above (paragraphs-insert.cjs's own resolveAnchor).
// `paragraphs` is 1..200 items (the LIVE-measured ceiling, docx-gh322-bulk-insert-probe.live.cjs:
// 200 in one callCommand still lands in 36 ms); `format` reuses FORMAT_TEXT_FORMAT as-is (ONE
// constant, not a second copy) -- paragraphs-insert.cjs's own plan() is the authority that narrows
// the accepted keys to its subset (PARAGRAPHS_FORMAT_KEYS), the SAME split edit_header/edit_footer
// already use for their own `format` field above.
const PARAGRAPHS_INSERT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
// GH #309: insert_shape. The anchor is the unique body-level paragraph/heading the new shape goes after (shape-insert.cjs's own resolveAnchor -- same contract as IMAGE_INSERT_TARGET above).
// `shape.type` is the two LIVE-measured presets only; widthMm/heightMm are integers (the measured sizes were whole millimetres, EMU = mm * 36000); fill/stroke are 6-digit hex; text is one plain
// line (no control characters) -- shape-insert.cjs plan() re-checks every one of these, the schema refuses the same shapes up front.
const SHAPE_INSERT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
// GH #323: insert_chart. The anchor is the unique body-level paragraph/heading the new chart goes after (chart-insert.cjs REUSES insert_shape's own resolveAnchor). `chart.type` is the
// LIVE-measured set only; series values are finite numbers, one per category; chart-insert.cjs plan() re-checks every one of these (and the pie/doughnut single-series rule, the one-value-per-
// category rule and unique series names, which a JSON schema cannot express), the schema refuses the same shapes up front.
const CHART_INSERT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
const CHART_LABEL = Object.freeze({ type: 'string', minLength: 1, maxLength: 100, pattern: '^[^\\u0000-\\u001f\\u007f]+$' });
const CHART_INSERT_CHART = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    type: Object.freeze({ enum: ['bar', 'barStacked', 'barStackedPercent', 'horizontalBar', 'horizontalBarStacked', 'area', 'areaStacked', 'pie', 'doughnut'] }),
    categories: Object.freeze({ type: 'array', minItems: 1, maxItems: 100, items: CHART_LABEL }),
    series: Object.freeze({
      type: 'array', minItems: 1, maxItems: 10,
      items: Object.freeze({
        type: 'object',
        properties: Object.freeze({ name: CHART_LABEL, values: Object.freeze({ type: 'array', minItems: 1, maxItems: 100, items: Object.freeze({ type: 'number' }) }) }),
        required: Object.freeze(['name', 'values']),
        additionalProperties: false,
      }),
    }),
    widthMm: Object.freeze({ type: 'integer', minimum: 10, maximum: 400 }),
    heightMm: Object.freeze({ type: 'integer', minimum: 10, maximum: 400 }),
    title: Object.freeze({ type: 'string', minLength: 1, maxLength: 200, pattern: '^[^\\u0000-\\u001f\\u007f]+$' }),
    legend: Object.freeze({ enum: ['bottom'] }),
  }),
  required: Object.freeze(['type', 'categories', 'series', 'widthMm', 'heightMm']),
  additionalProperties: false,
});
const PARAGRAPHS_INSERT_ITEM = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
    style: Object.freeze({ type: 'string', minLength: 1, maxLength: 255 }),
    format: FORMAT_TEXT_FORMAT,
  }),
  required: Object.freeze(['text']),
  additionalProperties: false,
});
const PARAGRAPHS_INSERT_LIST = Object.freeze({ type: 'array', minItems: 1, maxItems: 200, items: PARAGRAPHS_INSERT_ITEM });
// GH #309 part 3: the optional FLOATING placement -- exactly the measured combinations (shape-insert.cjs planPlacement re-checks every one; 'tight' is not offered, see there)
const SHAPE_OFFSET_MM = Object.freeze({ type: 'integer', minimum: 0, maximum: 400 });
const SHAPE_INSERT_PLACEMENT = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    wrap: Object.freeze({ enum: ['square', 'topAndBottom', 'inFront', 'behind'] }),
    horizontal: Object.freeze({ anyOf: Object.freeze([
      Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ const: 'margin' }), align: Object.freeze({ enum: ['left', 'center', 'right'] }) }), required: Object.freeze(['relativeTo', 'align']), additionalProperties: false }),
      Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ const: 'page' }), offsetMm: SHAPE_OFFSET_MM }), required: Object.freeze(['relativeTo', 'offsetMm']), additionalProperties: false }),
    ]) }),
    vertical: Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: ['paragraph', 'page'] }), offsetMm: SHAPE_OFFSET_MM }), required: Object.freeze(['relativeTo', 'offsetMm']), additionalProperties: false }),
  }),
  required: Object.freeze(['wrap', 'horizontal', 'vertical']),
  additionalProperties: false,
});
// GH #443 U2: insert_shape still has no arrowhead field AT INSERT TIME -- a hint on the unknown field, so the refusal names the field AND points at the working path (set it afterward with set_shape_line's headEnd/tailEnd, GH #443 U2) instead of the old, now-false "the engine has no public arrowhead setter" (GH #443 U1 was about the engine call this hint used to name; GH #443 U2 found the one that stores, on set_shape_line, never on insert_shape)
const ARROWHEAD_FIELD_HINT = 'arrowhead-not-supported-on-insert (insert the shape first, then set its arrowheads with set_shape_line\'s headEnd/tailEnd -- GH #443 U2; nothing is silently dropped)';
// GH #443 U2: the dash names PROVEN stored -- all eleven OOXML preset-dash names (shape-insert.cjs DASH_NAMES, the SAME list the planner checks) -- and the stroke-width guard range
const LINE_DASH_ENUM = Object.freeze({ enum: Object.freeze([...DASH_NAMES]) });
const LINE_WIDTH_EMU = Object.freeze({ type: 'integer', minimum: STROKE_WIDTH_MIN_EMU, maximum: STROKE_WIDTH_MAX_EMU });
// GH #443 U2: set_shape_line's headEnd / tailEnd -- the SAME type/size name lists the planner checks (shape-edit.cjs ARROWHEAD_TYPE_NAMES / ARROWHEAD_SIZE_NAMES); width/length default to 'med' there, not here.
const ARROW_END = Object.freeze({ type: 'object', properties: Object.freeze({ type: Object.freeze({ enum: Object.freeze([...ARROWHEAD_TYPE_NAMES]) }), width: Object.freeze({ enum: Object.freeze([...ARROWHEAD_SIZE_NAMES]) }), length: Object.freeze({ enum: Object.freeze([...ARROWHEAD_SIZE_NAMES]) }) }), required: Object.freeze(['type']), additionalProperties: false });
// `fieldHints` is non-enumerable (see insertStepSchema above): write-tools.cjs's check() reads it, a client never receives it as a schema keyword
const withArrowheadHint = schema => Object.freeze(Object.defineProperty(schema, 'fieldHints', { value: Object.freeze({ arrowhead: ARROWHEAD_FIELD_HINT }), enumerable: false }));
const SHAPE_INSERT_SHAPE = withArrowheadHint({
  type: 'object',
  properties: Object.freeze({
    type: Object.freeze({ enum: ['rect', 'flowChartProcess', 'roundRect', 'ellipse', 'triangle', 'trapezoid', 'flowChartDecision', 'flowChartTerminator', 'rightArrow', 'chevron', 'homePlate', 'line', 'straightConnector1'] }),
    widthMm: Object.freeze({ type: 'integer', minimum: 1, maximum: 400 }),
    heightMm: Object.freeze({ type: 'integer', minimum: 0, maximum: 400 }),
    fill: Object.freeze({ type: 'string', pattern: '^[0-9A-Fa-f]{6}$' }),
    stroke: Object.freeze({ type: 'string', pattern: '^[0-9A-Fa-f]{6}$' }),
    text: Object.freeze({ type: 'string', minLength: 1, maxLength: 500, pattern: '^[^\\u0000-\\u001f\\u007f]+$' }),
    placement: SHAPE_INSERT_PLACEMENT,
    strokeWidthEmu: LINE_WIDTH_EMU,
    strokeDash: LINE_DASH_ENUM,
    flipH: Object.freeze({ type: 'boolean' }),
    flipV: Object.freeze({ type: 'boolean' }),
  }),
  // fill / text are required for every preset EXCEPT the line presets (a line has neither) -- shape-insert.cjs plan() is the authority for that split and for heightMm >= 1 on a non-line
  required: Object.freeze(['type', 'widthMm', 'heightMm', 'stroke']),
  additionalProperties: false,
});
// GH #380: resize_shape / set_shape_fill / set_shape_line / delete_shape / resize_chart / delete_chart
// (routed + coded, UNRELEASED -- NEW_INTENTS capabilities.cjs; a dedicated LIVE probe). The EXISTING
// shape/chart is identified by { afterParagraph, ordinal? } -- drawing-resolve.cjs's own chain walk
// (the ordinal, default 1, counts in document order among same-kind drawings stacked at one anchor;
// the adapter's own families/shape-edit.cjs + chart-edit.cjs plan() stay the authority for the rest).
const DRAWING_EDIT_TARGET = Object.freeze({
  type: 'object',
  properties: Object.freeze({ afterParagraph: SEL_TEXT, ordinal: Object.freeze({ type: 'integer', minimum: 1 }) }),
  required: Object.freeze(['afterParagraph']),
  additionalProperties: false,
});
const DRAWING_EDIT_MM = Object.freeze({ type: 'integer', minimum: 1, maximum: 400 });
const WRAP_DISTANCE_EMU = Object.freeze({ type: 'integer', minimum: 0, maximum: 14400000 }); // GH #466 U1-G5
const WRAP_DISTANCES = Object.freeze({ type: 'object', properties: Object.freeze({ topEmu: WRAP_DISTANCE_EMU, bottomEmu: WRAP_DISTANCE_EMU, leftEmu: WRAP_DISTANCE_EMU, rightEmu: WRAP_DISTANCE_EMU }), required: Object.freeze(['topEmu', 'bottomEmu', 'leftEmu', 'rightEmu']), additionalProperties: false });
const DRAWING_EDIT_EMU = Object.freeze({ type: 'integer', minimum: 36000, maximum: 14400000 }); // GH #466 U1-G2: the EMU equivalent of 1..400 mm
// GH #439 U2: set_shape_position -- exactly ONE of offset | align per axis (anyOf, NOT oneOf: check() only knows anyOf).
// inside / outside / character / line references were not measured and are not offered.
const SHAPE_POS_OFFSET_MAX = 14400000;
const shapeAxisForms = (rels, aligns) => Object.freeze({ anyOf: Object.freeze([
  Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: Object.freeze(rels) }), offsetEmu: Object.freeze({ type: 'integer', minimum: -SHAPE_POS_OFFSET_MAX, maximum: SHAPE_POS_OFFSET_MAX }) }), required: Object.freeze(['relativeTo', 'offsetEmu']), additionalProperties: false }),
  Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: Object.freeze(rels) }), align: Object.freeze({ enum: Object.freeze(aligns) }) }), required: Object.freeze(['relativeTo', 'align']), additionalProperties: false }),
]) });
const SHAPE_POS_HORIZONTAL = shapeAxisForms(['page', 'margin', 'column'], ['left', 'center', 'right']);
const SHAPE_POS_VERTICAL = shapeAxisForms(['page', 'margin', 'paragraph'], ['top', 'center', 'bottom']);
const TEXTBOX_INSET = Object.freeze({ type: 'integer', minimum: 0, maximum: 14400000 });
const TEXTBOX_INSETS = Object.freeze({ type: 'object', properties: Object.freeze({ left: TEXTBOX_INSET, top: TEXTBOX_INSET, right: TEXTBOX_INSET, bottom: TEXTBOX_INSET }), required: Object.freeze(['left', 'top', 'right', 'bottom']), additionalProperties: false });
// GH #441 U4/U6: set_textbox_text paragraphs -- 1..50 items of { text, bold?, fontSizePt?, alignment?, list?, link? } or { table: { rows } }
const TEXTBOX_PARAGRAPH = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    text: Object.freeze({ type: 'string', minLength: 1, maxLength: 500, pattern: '^[^\\u0000-\\u001f\\u007f]+$' }),
    bold: Object.freeze({ type: 'boolean' }),
    fontSizePt: Object.freeze({ type: 'integer', minimum: 1, maximum: 400 }),
    alignment: Object.freeze({ enum: Object.freeze(['left', 'center', 'right']) }),
    // GH #441 U6: a list paragraph (consecutive items of one type share one numbering) and a hyperlink on the whole paragraph or on ONE piece of its text. The target field is `href` (the shared security walk refuses a field named `url` at any depth)
    list: Object.freeze({ type: 'object', properties: Object.freeze({ type: Object.freeze({ enum: Object.freeze(['bullet', 'numbered']) }), level: Object.freeze({ type: 'integer', minimum: 0, maximum: 8 }) }), required: Object.freeze(['type']), additionalProperties: false }),
    link: Object.freeze({ type: 'object', properties: Object.freeze({ href: Object.freeze({ type: 'string', minLength: 8, maxLength: 2048, pattern: LINK_URL_PATTERN }), text: Object.freeze({ type: 'string', minLength: 1, maxLength: 500, pattern: '^[^\\u0000-\\u001f\\u007f]+$' }) }), required: Object.freeze(['href']), additionalProperties: false }),
  }),
  required: Object.freeze(['text']),
  additionalProperties: false,
});
// GH #441 U6: a table item of the box -- equal-width rows of single-line cell texts (no merged cells); never the first or the last item (the family refuses that by name)
const TEXTBOX_CELL = Object.freeze({ type: 'string', maxLength: 200, pattern: '^[^\\u0000-\\u001f\\u007f]*$' });
const TEXTBOX_TABLE = Object.freeze({
  type: 'object',
  properties: Object.freeze({ table: Object.freeze({ type: 'object', properties: Object.freeze({ rows: Object.freeze({ type: 'array', minItems: 1, maxItems: 20, items: Object.freeze({ type: 'array', minItems: 1, maxItems: 8, items: TEXTBOX_CELL }) }) }), required: Object.freeze(['rows']), additionalProperties: false }) }),
  required: Object.freeze(['table']),
  additionalProperties: false,
});
const DRAWING_EDIT_HEX = Object.freeze({ type: 'string', pattern: '^[0-9A-Fa-f]{6}$' });
// GH #449 U2: set_shape_fill's opacity (percent) and gradient
const SHAPE_OPACITY = Object.freeze({ type: 'integer', minimum: 0, maximum: 100 });
const SHAPE_GRADIENT = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    type: Object.freeze({ enum: Object.freeze(['linear', 'radial']) }),
    angle: Object.freeze({ type: 'integer', minimum: 0, maximum: 359 }),
    stops: Object.freeze({ type: 'array', minItems: 2, maxItems: 10, items: Object.freeze({ type: 'object', properties: Object.freeze({ pos: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }), color: DRAWING_EDIT_HEX }), required: Object.freeze(['pos', 'color']), additionalProperties: false }) }),
  }),
  required: Object.freeze(['type', 'stops']),
  additionalProperties: false,
});
// GH #453 U2: format_chart -- the FORMATTING of an EXISTING chart (families/chart-format.cjs plan() stays the authority). The keys the family REFUSES BY NAME (chart data, axis scale, a chart type change, a chart-level data-label
// request) are accepted here as permissive values so the NAMED refusal (not a generic UNKNOWN_FIELD) is what the caller reads; top-level ones ride `fieldHints`, the series / axis ones are permissive properties.
const { REFUSAL: CHART_FORMAT_REFUSAL, MARKER_SYMBOLS, MIN_MARKER_SIZE_PT, MAX_MARKER_SIZE_PT } = require('../adapters/docx/families/chart-format.cjs');
const CHART_FORMAT_SCALAR = Object.freeze({ anyOf: Object.freeze([Object.freeze({ type: 'string' }), Object.freeze({ type: 'number' }), Object.freeze({ type: 'boolean' }), Object.freeze({ type: 'array', items: Object.freeze({ anyOf: Object.freeze([Object.freeze({ type: 'string' }), Object.freeze({ type: 'number' })]) }) })]) });
const CHART_FORMAT_TITLE = Object.freeze({ type: 'string', minLength: 1, maxLength: 200 });
const CHART_FORMAT_STROKE = Object.freeze({ type: 'object', properties: Object.freeze({ color: DRAWING_EDIT_HEX, widthEmu: LINE_WIDTH_EMU }), required: Object.freeze(['color']), additionalProperties: false });
const CHART_FORMAT_FLAG = Object.freeze({ type: 'boolean' });
const CHART_FORMAT_LABELS = Object.freeze({ type: 'object', properties: Object.freeze({ showVal: CHART_FORMAT_FLAG, showCatName: CHART_FORMAT_FLAG, showSerName: CHART_FORMAT_FLAG, showPercent: CHART_FORMAT_FLAG }), additionalProperties: false });
const CHART_FORMAT_SERIES_ITEM = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    index: Object.freeze({ type: 'integer', minimum: 0, maximum: 9 }), fill: DRAWING_EDIT_HEX, line: CHART_FORMAT_STROKE, dataLabels: CHART_FORMAT_LABELS,
    // GH #453 U2: symbol / sizePt -- word /11 Bridge only (docx.chart.series.marker.write/v1), gated at the family's own classify()/resolve() (chart-series-marker-symbol-size-write-runtime-not-proven on an unproven runtime); the schema accepts the shape on every runtime so that gate's own NAMED refusal is what the caller reads, never a generic UNKNOWN_FIELD.
    marker: Object.freeze({ type: 'object', properties: Object.freeze({ fill: DRAWING_EDIT_HEX, line: CHART_FORMAT_STROKE, symbol: Object.freeze({ enum: MARKER_SYMBOLS }), sizePt: Object.freeze({ type: 'integer', minimum: MIN_MARKER_SIZE_PT, maximum: MAX_MARKER_SIZE_PT }) }), additionalProperties: false }),
    name: CHART_FORMAT_SCALAR, values: CHART_FORMAT_SCALAR, categories: CHART_FORMAT_SCALAR,
  }),
  required: Object.freeze(['index']),
  additionalProperties: false,
});
const CHART_FORMAT_SCALE = { min: CHART_FORMAT_SCALAR, max: CHART_FORMAT_SCALAR, majorUnit: CHART_FORMAT_SCALAR, minorUnit: CHART_FORMAT_SCALAR };
// GH #453 C U2: the VALUE axis accepts a real number schema for the four scale keys (word /16 Bridge, docx.chart.axisScale.write/v1; majorUnit / minorUnit > 0 and min < max are the family's own plan() refusals); the CATEGORY axis keeps the permissive CHART_FORMAT_SCALE so its NAMED refusal (not a generic UNKNOWN_FIELD) is what the caller reads.
const CHART_FORMAT_VAL_SCALE = { min: Object.freeze({ type: 'number' }), max: Object.freeze({ type: 'number' }), majorUnit: Object.freeze({ type: 'number', exclusiveMinimum: 0 }), minorUnit: Object.freeze({ type: 'number', exclusiveMinimum: 0 }) };
const CHART_FORMAT_AXIS_CAT = Object.freeze({ type: 'object', properties: Object.freeze({ title: CHART_FORMAT_TITLE, tickLabelPosition: Object.freeze({ enum: Object.freeze(['none', 'nextTo', 'low', 'high']) }), majorGridlines: Object.freeze({ enum: Object.freeze([true]) }), ...CHART_FORMAT_SCALE }), additionalProperties: false });
const CHART_FORMAT_AXIS_VAL = Object.freeze({ type: 'object', properties: Object.freeze({ title: CHART_FORMAT_TITLE, numFmt: Object.freeze({ type: 'string', minLength: 1, maxLength: 60 }), orientation: Object.freeze({ enum: Object.freeze(['minMax', 'maxMin']) }), majorGridlines: Object.freeze({ enum: Object.freeze([true]) }), minorGridlines: Object.freeze({ enum: Object.freeze([true]) }), ...CHART_FORMAT_VAL_SCALE }), additionalProperties: false });
const CHART_FORMAT_STEP = Object.freeze(Object.defineProperty({
  type: 'object',
  description: 'Formats an EXISTING native chart (selector { afterParagraph, ordinal? }, the resize_chart chain walk) -- ONLY formatting, never the data: title; legend { position: bottom | right }; series [{ index, fill (6-digit hex), line { color, widthEmu? }, marker { fill?, line?, symbol?, sizePt? } (line charts only; symbol/sizePt need the word /11 Bridge, refused by name on an unproven runtime), dataLabels { showVal?, showCatName?, showSerName?, showPercent? } (every point of the series) }]; axes { cat { title, tickLabelPosition, majorGridlines }, val { title, numFmt, orientation, majorGridlines, minorGridlines, min, max, majorUnit, minorUnit } } (gridlines: true only; the value-axis scale numbers need the word /16 Bridge, majorUnit / minorUnit > 0, min < max, refused by name on an unproven runtime); markers { show } -- line charts only, needs the word /13 Bridge, refused by name on an unproven runtime; bar { gapWidth 0..500, overlap -100..100 } -- clustered column charts only, needs the word /16 Bridge, refused by name on an unproven runtime. Measured chart types only: a clustered column bar and a line chart. REFUSED BY NAME, nothing written: chart data (series values / names, categories -- the embedded workbook would desync), the category-axis scale and a top-level min / max / majorUnit / minorUnit / gapWidth / overlap, a chart type change, a chart-level dataLabels. A retry of an already stored request is SATISFIED; format_chart must be the first applied step of its task. Every requested part is verified from the STORED package after the save (CHART_FORMAT_NOT_STORED otherwise). PROVISIONAL: on the DOCX WRITE allowlist under the standing release GO, pending its own RELEASE-ACCEPTANCE harness LIVE PASS (test/live/docx-gh453-u2-format-chart-release-acceptance.live.cjs, not yet run).',
  properties: Object.freeze({
    intent: Object.freeze({ const: 'format_chart' }), id: ID, selector: DRAWING_EDIT_TARGET, title: CHART_FORMAT_TITLE,
    legend: Object.freeze({ type: 'object', properties: Object.freeze({ position: Object.freeze({ enum: Object.freeze(['bottom', 'right']) }) }), required: Object.freeze(['position']), additionalProperties: false }),
    series: Object.freeze({ type: 'array', minItems: 1, maxItems: 10, items: CHART_FORMAT_SERIES_ITEM }),
    axes: Object.freeze({ type: 'object', properties: Object.freeze({ cat: CHART_FORMAT_AXIS_CAT, val: CHART_FORMAT_AXIS_VAL }), additionalProperties: false }),
    // GH #453 "B": the chart-TYPE level group marker switch -- line charts only, word /13 Bridge
    // only (docx.chart.lineChart.showMarker.write/v1), gated at the family's own classify()/
    // resolve() (chart-linechart-showmarker-write-runtime-not-proven on an unproven runtime); the
    // schema accepts the shape on every runtime so that gate's own NAMED refusal is what the
    // caller reads, never a generic UNKNOWN_FIELD (the SAME reasoning the marker.symbol/sizePt
    // field above already uses).
    markers: Object.freeze({ type: 'object', properties: Object.freeze({ show: Object.freeze({ type: 'boolean' }) }), required: Object.freeze(['show']), additionalProperties: false }),
    // GH #453 C U2: the clustered-column group gap / overlap -- column charts only, word /16 Bridge only (docx.chart.barGap.write/v1), gated at the family's own classify()/resolve() (chart-bar-gap-write-runtime-not-proven on an unproven runtime; chart-format-bar-gap-needs-a-column-chart on a line chart).
    bar: Object.freeze({ type: 'object', properties: Object.freeze({ gapWidth: Object.freeze({ type: 'integer', minimum: 0, maximum: 500 }), overlap: Object.freeze({ type: 'integer', minimum: -100, maximum: 100 }) }), additionalProperties: false }),
  }),
  required: Object.freeze(['intent', 'selector']),
  additionalProperties: false,
}, 'fieldHints', { value: Object.freeze({
  categories: CHART_FORMAT_REFUSAL.DATA, values: CHART_FORMAT_REFUSAL.DATA, data: CHART_FORMAT_REFUSAL.DATA, seriesName: CHART_FORMAT_REFUSAL.DATA, seriesValues: CHART_FORMAT_REFUSAL.DATA, categoryNames: CHART_FORMAT_REFUSAL.DATA,
  gapWidth: CHART_FORMAT_REFUSAL.SCALE, overlap: CHART_FORMAT_REFUSAL.SCALE, min: CHART_FORMAT_REFUSAL.SCALE, max: CHART_FORMAT_REFUSAL.SCALE, majorUnit: CHART_FORMAT_REFUSAL.SCALE, minorUnit: CHART_FORMAT_REFUSAL.SCALE,
  chartType: CHART_FORMAT_REFUSAL.CHART_TYPE, type: CHART_FORMAT_REFUSAL.CHART_TYPE, dataLabels: CHART_FORMAT_REFUSAL.GROUP_LABELS,
}), enumerable: false }));
// GH #453 D U2: set_chart_data -- the DATA of an EXISTING native chart (series values / names, category labels) written so the saved cache AND the embedded workbook agree (families/chart-data.cjs plan() stays the authority; word /18 Bridge, refused by name on a runtime that does not prove it).
const CHART_DATA_SERIES_ITEM = Object.freeze({
  type: 'object',
  properties: Object.freeze({
    index: Object.freeze({ type: 'integer', minimum: 0, maximum: 9 }),
    values: Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({ type: 'number' }) }),
    name: Object.freeze({ type: 'string', minLength: 1, maxLength: 200 }),
  }),
  required: Object.freeze(['index']),
  additionalProperties: false,
});
const CHART_DATA_STEP = Object.freeze(Object.defineProperty({
  type: 'object',
  description: 'Writes the DATA of an EXISTING native chart (selector { afterParagraph, ordinal? }, the resize_chart chain walk) so the SAVED chart cache AND the SAVED embedded workbook agree: series [{ index, values? (finite numbers), name? (single-line text) }] and categories [single-line texts]. A request NEVER resizes the data: a values / categories array whose LENGTH differs from the stored point / category count, or a series index the chart does not have, is REFUSED BY NAME (chart-data-length-mismatch / chart-data-series-index-out-of-range), nothing written; adding / removing a series or a point is not offered. Measured chart types only: a clustered column bar and a line chart; a chart with no readable embedded workbook is refused. Needs the word /18 Bridge (refused by name on an unproven runtime: chart-data-write-runtime-not-proven -- never a cache-only write that would leave the workbook behind). A retry of an already stored request is SATISFIED; set_chart_data must be the first applied step of its task. Every requested part is verified from the STORED package after the save, the embedded workbook cell included (CHART_DATA_NOT_STORED otherwise). format_chart stays formatting-only.',
  properties: Object.freeze({
    intent: Object.freeze({ const: 'set_chart_data' }), id: ID, selector: DRAWING_EDIT_TARGET,
    series: Object.freeze({ type: 'array', minItems: 1, maxItems: 10, items: CHART_DATA_SERIES_ITEM }),
    categories: Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({ type: 'string', minLength: 1, maxLength: 200 }) }),
  }),
  required: Object.freeze(['intent', 'selector']),
  additionalProperties: false,
}, 'fieldHints', { value: Object.freeze({
  addSeries: chartDataFamily.REFUSAL.RESIZE, removeSeries: chartDataFamily.REFUSAL.RESIZE, seriesCount: chartDataFamily.REFUSAL.RESIZE, pointCount: chartDataFamily.REFUSAL.RESIZE, resize: chartDataFamily.REFUSAL.RESIZE, data: chartDataFamily.REFUSAL.RESIZE,
  chartType: chartDataFamily.REFUSAL.CHART_TYPE, type: chartDataFamily.REFUSAL.CHART_TYPE,
}), enumerable: false }));
// GH #455 U2: insert_page_break. The anchor is the unique body-level paragraph/heading whose END receives the break (page-break-insert.cjs's own resolveAnchor -- same contract as SECTION_BREAK_TARGET).
const PAGE_BREAK_STEP = Object.freeze({
  type: 'object',
  description: 'Inserts ONE manual page break at the END of the paragraph afterParagraph, so the content after it starts on the next page. Idempotent: a paragraph that already ends with a page break is left as it is. The saved package is re-read to confirm exactly one break was added to that paragraph.',
  properties: Object.freeze({ intent: Object.freeze({ const: 'insert_page_break' }), id: ID, selector: SECTION_BREAK_TARGET }),
  required: Object.freeze(['intent', 'selector']),
  additionalProperties: false,
});
// GH #445 U3: group_drawings / ungroup_drawing (families/drawing-group.cjs plan() stays the authority: the 2..10 member bound, the duplicate refusal, the extra-key refusals). Members / the group are
// addressed with the SAME `{ afterParagraph, ordinal? }` selector every drawing-write intent uses (dev-lead decision: no new read field, and NO caller-side `name` -- the docPr name is read from the STORED package).
const GROUP_DRAWINGS_STEP = Object.freeze({
  type: 'object',
  description: 'Groups 2..10 EXISTING floating SHAPES into ONE group. members: [{ afterParagraph, ordinal? } ...] (the drawing chain walk of resize_shape). Each member\'s stored docPr name is carried across the grouping (SetName before the group, GH #445 U2 N3); when it cannot be read the receipt says namesPreserved:false. Refused BEFORE any write, by name: fewer than 2 members, an INLINE member, a member already in a group, a duplicate member. Shapes only in v1 (no image / chart member). The SAVED package is re-judged after the save (one new group, exactly the members, their names, their page rectangles): a mismatch is DRAWING_GROUP_NOT_STORED, never a success. Must be the first applied step of its task.',
  properties: Object.freeze({ intent: Object.freeze({ const: 'group_drawings' }), id: ID, members: Object.freeze({ type: 'array', minItems: 1, maxItems: 10, items: DRAWING_EDIT_TARGET }) }),
  required: Object.freeze(['intent', 'members']),
  additionalProperties: false,
});
const UNGROUP_DRAWING_STEP = Object.freeze({
  type: 'object',
  description: 'Dissolves ONE existing floating group, ONE level (group: { afterParagraph, ordinal? }, the drawing chain walk). A group that holds a nested subgroup leaves that subgroup as a group -- the receipt names it, never a silent done. A target that is not a group is refused BEFORE the write, by name. The SAVED package is re-judged after the save (the target group gone): a mismatch is DRAWING_GROUP_NOT_STORED. Must be the first applied step of its task.',
  properties: Object.freeze({ intent: Object.freeze({ const: 'ungroup_drawing' }), id: ID, group: DRAWING_EDIT_TARGET }),
  required: Object.freeze(['intent', 'group']),
  additionalProperties: false,
});
const DOCX_STEP_SCHEMAS_ALL = Object.freeze({
  rewrite_paragraph: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'rewrite_paragraph' }), id: ID, selector: REWRITE_SELECTOR,
      text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
      expectedPreservation: Object.freeze({ type: 'object', additionalProperties: false,
        properties: Object.freeze(Object.fromEntries(['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'language'].map(k => [k, PRESERVED_VALUE]))) }),
    }),
    required: Object.freeze(['intent', 'selector', 'text']),
    additionalProperties: false,
  }),
  insert_paragraph_before: insertStepSchema('insert_paragraph_before'),
  insert_paragraph_after: insertStepSchema('insert_paragraph_after'),
  delete_paragraph: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_paragraph' }), id: ID, selector: DELETE_SELECTOR }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  move_paragraph_before: moveStepSchema('move_paragraph_before'),
  move_paragraph_after: moveStepSchema('move_paragraph_after'),
  apply_list: listStepSchema('apply_list', { type: LIST_TYPE, level: LIST_LEVEL }, ['type'],
    'Targets exactly ONE paragraph. For several paragraphs in ONE list: use several apply_list steps (same type and level) in ONE '
    + 'docx_execute_task call, for ADJACENT paragraphs in document order -- they grow one list, one numbering. apply_list mixed with any '
    + 'OTHER intent, a different type/level, or non-adjacent paragraphs stays refused (apply_list alone, or that run of apply_list steps, '
    + 'must then be the only content of its task).'),
  set_list_level: listStepSchema('set_list_level', { level: LIST_LEVEL }, ['level']),
  indent_list_item: listRelativeSchema('indent_list_item'),
  outdent_list_item: listRelativeSchema('outdent_list_item'),
  remove_list: listRelativeSchema('remove_list'),
  replace_table_cell: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'replace_table_cell' }), id: ID, selector: CELL_TARGET_OR_POSITION,
      text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
    }),
    required: Object.freeze(['intent', 'selector', 'text']),
    additionalProperties: false,
  }),
  format_text: Object.freeze({
    type: 'object',
    description: 'matchText targets a literal substring inside the selector\'s paragraph instead of the whole paragraph. If matchText occurs more than once in that paragraph, the step is refused unless occurrence (1-based) names which one -- the other occurrences are left untouched (GH #388).',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'format_text' }), id: ID, selector: REWRITE_SELECTOR, format: FORMAT_TEXT_FORMAT,
      // the parent's own literal substring (second slice, see the FORMAT_TEXT_VALUE comment above) --
      // reuses SEL_TEXT's bound, since matchText is itself a piece of paragraph text.
      matchText: SEL_TEXT,
      // GH #458 U1b: opt-in render check of the requested font / size / weight AFTER the save (never part of the write itself; fail-soft -- see runFontCheck)
      fontCheck: Object.freeze({ enum: ['render'] }),
      // GH #388: the SAME shape add_comment_on_match's own `occurrence` already uses -- only
      // meaningful together with matchText (formatting.cjs's plan() refuses it alone, named).
      occurrence: Object.freeze({ type: 'integer', minimum: 1, maximum: 100000 }),
    }),
    required: Object.freeze(['intent', 'selector', 'format']),
    additionalProperties: false,
  }),
  insert_table_row_before: rowInsertSchema('insert_table_row_before'),
  insert_table_row_after: rowInsertSchema('insert_table_row_after'),
  delete_table_row: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_table_row' }), id: ID, selector: ANCHORED_CELL_TARGET_OR_POSITION, terminalRowCount: ROW_COUNT_AFTER_DELETE }),
    required: Object.freeze(['intent', 'selector', 'terminalRowCount']),
    additionalProperties: false,
  }),
  insert_table_column_before: columnInsertSchema('insert_table_column_before'),
  insert_table_column_after: columnInsertSchema('insert_table_column_after'),
  delete_table_column: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_table_column' }), id: ID, selector: ANCHORED_CELL_TARGET, terminalColumnCount: COLUMN_COUNT_AFTER_DELETE }),
    required: Object.freeze(['intent', 'selector', 'terminalColumnCount']),
    additionalProperties: false,
  }),
  merge_table_cells: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'merge_table_cells' }), id: ID, selector: ANCHORED_CELL_TARGET, endSelector: END_CELL_TARGET, terminalMergedText: SEL_TEXT, terminalMergedSpan: MERGED_SPAN }),
    required: Object.freeze(['intent', 'selector', 'endSelector', 'terminalMergedText', 'terminalMergedSpan']),
    additionalProperties: false,
  }),
  split_table_cell: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'split_table_cell' }), id: ID, selector: ANCHORED_CELL_TARGET, splitRows: SPLIT_ROWS, splitCols: SPLIT_COLS }),
    required: Object.freeze(['intent', 'selector', 'splitRows', 'splitCols']),
    additionalProperties: false,
  }),
  format_table: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'format_table' }), id: ID, table: CELL_TARGET, borders: TABLE_BORDERS,
      shading: Object.freeze({ type: 'string', pattern: '^#[0-9a-fA-F]{6}$' }),
      style: SEL_TEXT,
      cellMargins: TABLE_CELL_MARGINS, indent: TWIPS, width: Object.freeze({ type: 'integer', minimum: 1, maximum: 31680 }),
      // GH #466 U1-G7 (LIVE: prod DS, GH #466 U1-G7 probe; judged from the SAVED package): the table's own alignment, and the STORED per-side cell spacing (twips; the engine is given twice the value -- the OOXML <w:tblCellSpacing> is per side)
      alignment: Object.freeze({ enum: Object.freeze(['left', 'center', 'right']) }), cellSpacingTwips: Object.freeze({ type: 'integer', minimum: 1, maximum: 15840 }),
    }),
    required: Object.freeze(['intent', 'table']),
    additionalProperties: false,
  }),
  // GH #451 U2 (LIVE: GH #451 U1 / U1b, prod DS /10): format_table_cell -- the CELL-level border / shading / inner margin of ONE table cell, named by the shared
  // { tableCell: { text [, tableAnchor] } } selector (0 or 2+ hits are a named refusal). borders: any of the four cell edges, each EITHER { style:'single', size, color } (size in EIGHTHS of a
  // point, colour #RRGGBB) OR { style:'none' } alone; shading '#RRGGBB'; margins: one to four edges, non-negative integer twips. At least one field. Only the requested fields are written
  // (a later cell write MERGES with the cell's existing properties, U1b). NOT in scope (named): a cell of a nested table, the rendered precedence over a table style.
  format_table_cell: Object.freeze({
    type: 'object',
    description: 'Formats ONE table cell: borders (top/right/bottom/left, each { style: single, size (eighths of a point), color #RRGGBB } or { style: none }), shading #RRGGBB and margins (one to four edges, twips), and verticalAlign (top | center | bottom; judged from the saved package, readback in the receipt as stored-package). The cell is named by selector { tableCell: { text [, tableAnchor] } } (its full normalized text; 0 or 2+ matches are refused, named). Only the named fields are written; every other cell, the table-level format and the cell\'s unnamed fields stay as they are. A cell of a nested table is refused, named.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'format_table_cell' }), id: ID, selector: CELL_TARGET, borders: CELL_BORDERS,
      shading: Object.freeze({ type: 'string', pattern: '^#[0-9a-fA-F]{6}$' }), margins: CELL_MARGINS,
      // GH #466 U1-G8 (LIVE: prod DS, GH #466 U1-G7 probe; judged from the SAVED package): the cell's vertical alignment
      verticalAlign: Object.freeze({ enum: Object.freeze(['top', 'center', 'bottom']) }),
    }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #417 U1: format_table_cell_text -- the CHARACTER format of the text inside ONE table cell: every paragraph of the cell, or ONE `contains` span. The cell is named by the shared
  // { tableCell: { text [, tableAnchor] } } selector (0 or 2+ hits refuse named). format: bold / italic / underline / strike (booleans), fontFamily, fontSize (points). The family's plan() is the
  // authority for the rest; colour and the paragraph properties other than alignment (GH #417 U5) are NOT part of this intent (named).
  format_table_cell_text: Object.freeze({
    type: 'object',
    description: 'Formats the TEXT inside ONE table cell: format { bold, italic, underline, strike (booleans), fontFamily, fontSize (points, 1-400, steps of 0.5), alignment (left | center | right | justify -- a PARAGRAPH property, applied to EVERY paragraph of the cell; it cannot be combined with `contains`, refused named alignment-with-contains-unsupported; alignment is read as the paragraph\'s EFFECTIVE alignment (own, paragraph style or table style) -- a cell that already shows the requested alignment is SATISFIED with no write) } -- every paragraph of the cell, or, with `contains`, ONE span of text inside the cell (exactly one occurrence in the cell, no tab / line break): only that span\'s runs change, the text before and after keeps its own format. Both are verified from the product\'s RUN-level cell read (every span character carries every requested property, every character outside the span and every NOT requested property of the span is unchanged); a span the run read cannot see (a hyperlink / field in the paragraph, more than 60 children, a run list that does not spell the paragraph text) is refused named span-runs-unobservable-<why> before any write. The cell is named by selector { tableCell: { text [, tableAnchor] } } (its full normalized text; tableAnchor = another cell naming exactly one table). At least one format property. GH #466 U1-G6: the format_text paragraph fields spaceBefore / spaceAfter (points), lineSpacing (a multiple) or lineSpacingRule (exact | atLeast) + lineHeight (points), indentLeft / indentRight / indentFirstLine (points) are a PARAGRAPH property of EVERY paragraph of the cell (like alignment; with `contains` refused named paragraph-field-with-contains-unsupported) and are judged again from the SAVED package (receipt readback: stored-package). Colour, highlight and the other paragraph properties are not part of this intent; the cell\'s own border / shading / margin is format_table_cell.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'format_table_cell_text' }), id: ID, selector: CELL_TARGET,
      format: Object.freeze({ type: 'object', properties: Object.freeze({ bold: Object.freeze({ type: 'boolean' }), italic: Object.freeze({ type: 'boolean' }), underline: Object.freeze({ type: 'boolean' }), strike: Object.freeze({ type: 'boolean' }), fontFamily: Object.freeze({ type: 'string', minLength: 1, maxLength: 64 }), fontSize: Object.freeze({ type: 'number', minimum: 1, maximum: 400 }), alignment: Object.freeze({ enum: ['left', 'center', 'right', 'justify'] }),
        // GH #466 U1-G6: the format_text paragraph fields, the SAME names / units (points) / ranges as format_text's own FORMAT_TEXT_VALUE; the pairing rules (lineSpacingRule + lineHeight together, not with lineSpacing) are the planner's (formatting.cjs normalizeWanted)
        spaceBefore: FORMAT_TEXT_VALUE.spaceBefore, spaceAfter: FORMAT_TEXT_VALUE.spaceAfter, lineSpacing: FORMAT_TEXT_VALUE.lineSpacing, lineSpacingRule: FORMAT_TEXT_VALUE.lineSpacingRule, lineHeight: FORMAT_TEXT_VALUE.lineHeight,
        indentLeft: FORMAT_TEXT_VALUE.indentLeft, indentRight: FORMAT_TEXT_VALUE.indentRight, indentFirstLine: FORMAT_TEXT_VALUE.indentFirstLine }), additionalProperties: false }),
      contains: SEL_TEXT,
    }),
    required: Object.freeze(['intent', 'selector', 'format']),
    additionalProperties: false,
  }),
  // GH #450 U2 (LIVE: GH #450 U1 / U1b, prod DS word /7): set_table_dimensions -- the row heights, column widths and layout of ONE table in physical units (twips). The table is named like
  // format_table's: by one of its cells (a { tableCell: { text [, tableAnchor] } } selector -- the ONLY accepted form, like format_table's; a bare { text } is an UNKNOWN_FIELD; 0 or 2+ matching tables are a named refusal). rowHeights: [{ row (0-based, the index
  // read_tables returns), height (twips), rule: atLeast | exact }] (rule exact needs the word /11 Bridge, docx.table.row.exactHeight.write/v1 -- refused by name, table-exact-height-write-runtime-not-proven, on an unproven runtime); columnWidths: one width (twips) per LOGICAL table column (a merged cell gets the sum of the columns it covers; a count that does
  // not match the table is a named refusal; once the word /11 grid-sync Bridge is proven, the stored column grid is ALSO reconciled -- best-effort, never a gate); layout: fixed | autofit. At least one field. NOT in scope (named): the table width (format_table width), percent / auto widths, a table whose rows
  // span different numbers of grid columns.
  set_table_dimensions: Object.freeze({
    type: 'object',
    description: 'Sets the physical dimensions of ONE table: rowHeights [{ row (0-based), height (twips), rule: atLeast | exact }] (exact needs the word /11 Bridge, refused by name on an unproven runtime), columnWidths (twips, exactly one per table column; a merged cell gets the sum of the columns it covers; every row is written; the stored column grid is reconciled too once the word /11 grid-sync Bridge is proven) and layout (fixed | autofit), and rowFlags [{ row (0-based), cantSplit (boolean) }] (the row may not break across pages; needs the word /13 Bridge, refused by name -- table-row-cantsplit-write-runtime-not-proven -- on an unproven runtime; verified from the SAVED package only, a rowFlags step must be the only applied table-property step of its task). The table is named by one of its cells (table: { tableCell: { text [, tableAnchor] } }; 0 or 2+ matching tables are refused, named). Only the named dimensions are written; every other table, the table-level format, the cell formats and every unnamed row / axis stay as they are. The table width is format_table\'s width; percent and auto widths are not supported.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_table_dimensions' }), id: ID, table: CELL_TARGET,
      rowHeights: Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({
        type: 'object',
        properties: Object.freeze({
          row: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }),
          height: Object.freeze({ type: 'integer', minimum: 1, maximum: 31680 }),
          rule: Object.freeze({ enum: Object.freeze(['atLeast', 'exact']) }),
        }),
        required: Object.freeze(['row', 'height', 'rule']),
        additionalProperties: false,
      }) }),
      columnWidths: Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({ type: 'integer', minimum: 1, maximum: 31680 }) }),
      layout: Object.freeze({ enum: Object.freeze(['fixed', 'autofit']) }),
      // GH #466 U1-G8: the row's w:trPr/w:cantSplit -- word /13 Bridge only, gated at the family's own classify()/resolve() (the schema accepts the shape on every runtime so the NAMED refusal is what the caller reads, never a generic UNKNOWN_FIELD)
      rowFlags: Object.freeze({ type: 'array', minItems: 1, maxItems: 1000, items: Object.freeze({
        type: 'object',
        properties: Object.freeze({
          row: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }),
          cantSplit: Object.freeze({ type: 'boolean' }),
        }),
        required: Object.freeze(['row', 'cantSplit']),
        additionalProperties: false,
      }) }),
    }),
    required: Object.freeze(['intent', 'table']),
    additionalProperties: false,
  }),
  define_style: Object.freeze({
    type: 'object',
    // GH #292 S3 (LIVE): basedOn = the NAME of an existing style of the same type (ApiStyle.SetBasedOn); define_style only
    // GH #292 S5 (LIVE): type 'character' creates a character style (text fields only); absent = 'paragraph'
    properties: Object.freeze({ intent: Object.freeze({ const: 'define_style' }), id: ID, name: STYLE_NAME, type: Object.freeze({ enum: ['paragraph', 'character'] }), basedOn: STYLE_NAME, text: STYLE_TEXT, paragraph: STYLE_PARAGRAPH }),
    required: Object.freeze(['intent', 'name']),
    additionalProperties: false,
  }),
  modify_style: Object.freeze({
    type: 'object',
    // GH #292 S4 (word /4 Bridge WRITE): next / link = the NAME of another style; next paragraph -> paragraph, link a paragraph and a
    // character style (both sides set). GH #507 U19 (word /19 Bridge WRITE): next / link = `null` CLEARS the field instead (next on
    // the named style alone; link on BOTH sides of the pair, the partner resolved by the Bridge, never a target name here).
    properties: Object.freeze({ intent: Object.freeze({ const: 'modify_style' }), id: ID, name: STYLE_NAME, next: STYLE_NAME_OR_CLEAR, link: STYLE_NAME_OR_CLEAR, text: STYLE_TEXT, paragraph: STYLE_PARAGRAPH }),
    required: Object.freeze(['intent', 'name']),
    additionalProperties: false,
  }),
  add_link: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'add_link' }), id: ID, selector: LINK_TARGET_TEXT, matchText: SEL_TEXT, href: LINK_URL, tooltip: Object.freeze({ type: 'string', minLength: 1, maxLength: 255 }) }),
    required: Object.freeze(['intent', 'selector', 'href']),
    additionalProperties: false,
  }),
  add_bookmark: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'add_bookmark' }), id: ID, selector: LINK_TARGET_TEXT, matchText: SEL_TEXT, name: BOOKMARK_NAME_SCHEMA }),
    required: Object.freeze(['intent', 'selector', 'name']),
    additionalProperties: false,
  }),
  set_numbering: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_numbering' }), id: ID, selector: LINK_TARGET_TEXT,
      code: Object.freeze({ enum: ['1.', '1)', 'a.', 'I.', 'bullet', 'none'] }), custom: NUMBERING_CUSTOM, start: NUMBERING_START, suffix: Object.freeze({ enum: ['tab', 'space', 'none'] }), scope: NUMBERING_SCOPE,
      bulletColor: NUMBERING_BULLET_COLOR, bulletFont: NUMBERING_BULLET_FONT }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  set_list_type: listStepSchema('set_list_type', { type: LIST_TYPE }, ['type']),
  set_page_setup: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_page_setup' }), id: ID,
      section: PAGE_SETUP_SECTION, size: PAGE_SETUP_SIZE, margins: PAGE_SETUP_MARGINS,
      columns: PAGE_SETUP_COLUMNS, startPageNumber: PAGE_SETUP_START_PAGE_NUMBER, type: PAGE_SETUP_TYPE,
      headerDistance: PAGE_SETUP_DISTANCE, footerDistance: PAGE_SETUP_DISTANCE,
      pageNumbering: PAGE_SETUP_PAGE_NUMBERING,
    }),
    required: Object.freeze(['intent', 'section']),
    additionalProperties: false,
  }),
  // GH #259 (common/default header text, docs/GH259-DOCX-EDIT-HEADER-COMMON-DECISION.md): the adapter's
  // own plan() (header-footer.cjs) accepts a `variant` field (default/title/even) and treats an ABSENT
  // variant as 'default'. This product schema deliberately does NOT expose `variant` at all --
  // additionalProperties:false therefore refuses it as UNKNOWN_FIELD, which pins every released step to
  // the default variant, the ONLY one with no B21-BRIDGE dependency (CORRECTED, per review: flagOn()
  // returns true unconditionally for 'default', but shapeGuard()'s variantStateGuard() still requires
  // every section's titlePage/evenAndOdd to be known for EVERY variant including 'default' -- that read
  // is the SAME inventory.cjs variantFlag() pass GH #227's own read_section_flags already exposes, not
  // a new or hidden one; only the __eoB21Variant runtime bridge call stays gated on variant !== 'default'.
  // The census (docs/evidence/m11-4a0/census.json) still lists edit_header under B21 for its title/even
  // bridge dependency). Same key-restricted-release shape as format_range's X-N01 precedent: the intent
  // stays in TEMPORARY_BOUNDARY (its other shape, title/even, #261's own scope), this release narrows to
  // the one sub-shape with no BRIDGE dependency. No `selector` either -- the target is section + part +
  // variant, not a text match (header-footer.cjs's own plan() already refuses a `selector` on this intent).
  // GH #261 1/2: `variant` is now exposed (title | even), additive to GH #259's default-only
  // shape above -- omitted still means 'default' (the adapter's own plan(), unchanged). GH #261c:
  // writing to an INACTIVE title/even variant now ACTIVATES it (the adapter's own public-API
  // SetTitlePage/SetEvenAndOddHdrFtr path, stored LIVE evidence #261b) -- not gated here either
  // way: the schema only names the two shapes this release knows about.
  // GH #316: `format` reuses the format_text schema object as-is (ONE constant, not a second copy)
  // -- header-footer.cjs's own plan() is the authority that narrows the accepted keys to its subset.
  edit_header: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'edit_header' }), id: ID,
      section: PAGE_SETUP_SECTION,
      text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
      lines: HF_LINES,
      variant: Object.freeze({ enum: ['title', 'even'] }),
      paragraph: HF_PARAGRAPH,
      inheritedBy: HF_INHERITED_BY,
      pageNumber: Object.freeze({ type: 'boolean' }),
      format: FORMAT_TEXT_FORMAT,
      // GH #487 U2: the run-level replace-list, an alternative to text/lines.
      runs: HF_RUNS,
      runsOf: HF_RUNS_OF,
      // GH #487 U4: the table-keeping acknowledgment, a modifier of `lines`.
      keep: HF_KEEP,
    }),
    // GH #317: neither `text` nor `lines` is schema-required -- exactly one of the two is
    // header-footer.cjs's own plan() rule (a schema anyOf would need to duplicate every OTHER
    // property into two branches; the cross-field check belongs with the family's other
    // mutual-exclusion rules, e.g. lines+paragraph, the SAME place they already live).
    // GH #487 U2: `runs` is a third alternative, same reasoning -- its own mutual-exclusion rules
    // (requires paragraph, excludes format/pageNumber) stay in header-footer.cjs's plan() too.
    // GH #487 U4: `keep` likewise -- requires lines, excludes format, validated in plan() too.
    required: Object.freeze(['intent', 'section']),
    additionalProperties: false,
  }),
  // GH #260: the SAME shape and the SAME reasoning as edit_header above (docs/GH259-DOCX-EDIT-
  // HEADER-COMMON-DECISION.md applies verbatim, mirrored onto `footer` -- header-footer.cjs's own
  // flagOn() treats header and footer identically, keyed only by `op.variant`, never by `op.part`).
  // GH #261 1/2: same `variant` addition as edit_header above.
  edit_footer: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'edit_footer' }), id: ID,
      section: PAGE_SETUP_SECTION,
      text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }),
      lines: HF_LINES,
      variant: Object.freeze({ enum: ['title', 'even'] }),
      paragraph: HF_PARAGRAPH,
      inheritedBy: HF_INHERITED_BY,
      pageNumber: Object.freeze({ type: 'boolean' }),
      format: FORMAT_TEXT_FORMAT,
      // GH #487 U2: the run-level replace-list, an alternative to text/lines (see edit_header above).
      runs: HF_RUNS,
      runsOf: HF_RUNS_OF,
      // GH #487 U4: the table-keeping acknowledgment (see edit_header above).
      keep: HF_KEEP,
    }),
    required: Object.freeze(['intent', 'section']),
    additionalProperties: false,
  }),
  // GH #267 B (docs/GH267-DOCX-NOTES-WRITE-DECISION.md; LIVE g267v1 PASS R1-R3): add_footnote / add_endnote. The target is the LIVE-measured { text } shape (ONE paragraph that
  // must resolve uniquely -- the adapter's notes.cjs inlineTarget; no { ref }, no fingerprint, no physical locator), the note is ONE paragraph of text (a multi-paragraph note WRITE and
  // REPLACING an existing note's text are NOT released: no routed replace intent, and a different text on the same target APPENDS a second note -- g267v1 ROUND4).
  add_footnote: notesStepSchema('add_footnote'),
  add_endnote: notesStepSchema('add_endnote'),
  // GH #268d (routed + coded, WITHHELD -- docs/GH268C-DOCX-IMAGE-SIZE-WRAP-WRITE-DECISION.md; LIVE
  // g268cv1 PASS through withSession+docxAdapter+createExecutor, NOT yet through this handler):
  // set_image_size / set_image_wrap. The target is EXACTLY one of { paragraph, ordinal? } or
  // { index } -- never docPr.id/name (editor-session-local, GH #268b's own drop-id-name commit).
  // The family's own plan() (image.cjs) is the authority for the XOR and the re-resolution against
  // a fresh read_images observation; this schema's job is only the field shapes and the wrap enum.
  set_image_size: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_image_size' }), id: ID, selector: IMAGE_PART_TARGET,
      widthEmu: Object.freeze({ type: 'integer', minimum: 1, maximum: 100000000 }),
      heightEmu: Object.freeze({ type: 'integer', minimum: 1, maximum: 100000000 }),
    }),
    required: Object.freeze(['intent', 'selector', 'widthEmu', 'heightEmu']),
    additionalProperties: false,
  }),
  // GH #268d: SetWrappingStyle, 'square' -- the one transition R4 LIVE-measured (inline -> anchor
  // via SetWrappingStyle('square')). GH #426 U1 LIVE (prod /7): +tight/through/topAndBottom/
  // behind/inFront, called directly on the engine on an already-anchored source too -- position
  // and the four wrap distances survive every one; re-wrapping an already-anchored image to any
  // of these six values is also now accepted (family's own commandBody re-check loosened
  // accordingly). Every other value refused here AND again inside the family's own commandBody
  // (NEM-MÉRT, never assumed) -- including 'inline': no supported value reverts anchor -> inline.
  set_image_wrap: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_image_wrap' }), id: ID, selector: IMAGE_TARGET,
      wrap: Object.freeze({ enum: ['square', 'tight', 'through', 'topAndBottom', 'behind', 'inFront'] }),
    }),
    required: Object.freeze(['intent', 'selector', 'wrap']),
    additionalProperties: false,
  }),
  // GH #440 U2 (RELEASED -- docs/evidence/gh426-image-wrap-distances-20261113, docs/evidence/
  // gh406-gh407-image-anchor-alttext-20261110, this unit's own U1 technique probe prod DS LIVE
  // PASS): set_image_position. Each axis is EXACTLY ONE of { relativeTo, offsetEmu } or
  // { relativeTo, align } (check() supports anyOf, not oneOf -- the SAME discipline PAGE_SETUP_
  // SIZE and SHAPE_INSERT_PLACEMENT above already use, and the GH #480 U4b kor6 lesson: a oneOf
  // here broke EVERY call, not only the ambiguous one). REQUIRES an already-floating image --
  // the family's own commandBody refuses an inline source NAMED, before any setter is called.
  // GH #440 U2 kor4 (decision A, zero, prod LIVE finding): 'inside'/'outside' removed from
  // BOTH axes' align enum -- the engine's setter returns true but silently stores a DIFFERENT
  // value (12/12 measured: horizontal -> 'left', vertical -> 'center'), never a refusal this
  // schema's own enum rejection could otherwise rely on. image.cjs's own plan() enforces the same
  // narrower set at the family layer; this schema-level enum is the FIRST gate a caller meets,
  // and must say the same thing, not a wider one that only the second gate catches.
  // GH #466 U1-G5: the four wrap distances of an already-floating image -- ALL FOUR required, integer EMU 0..14400000; the proof is the SAVED package
  set_image_wrap_distances: Object.freeze({
    type: 'object',
    description: 'Sets the four wrap distances (distT / distB / distL / distR, EMU) of an EXISTING FLOATING image: distances { topEmu, bottomEmu, leftEmu, rightEmu } -- all four required, integer EMU 0..14400000. An inline image is refused by name. The value is proven from the SAVED package (the receipt readback is the stored value, readbackSource stored-package); a difference is WRAP_DISTANCES_NOT_STORED. The wrap kind stays set_image_wrap.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_image_wrap_distances' }), id: ID, selector: IMAGE_TARGET, distances: WRAP_DISTANCES }),
    required: Object.freeze(['intent', 'selector', 'distances']),
    additionalProperties: false,
  }),
  set_image_position: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_image_position' }), id: ID, selector: IMAGE_PART_TARGET,
      horizontal: Object.freeze({ anyOf: Object.freeze([
        Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: ['page', 'margin', 'column'] }), offsetEmu: Object.freeze({ type: 'integer', minimum: -100000000, maximum: 100000000 }) }), required: Object.freeze(['relativeTo', 'offsetEmu']), additionalProperties: false }),
        Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: ['page', 'margin', 'column'] }), align: Object.freeze({ enum: ['left', 'center', 'right'] }) }), required: Object.freeze(['relativeTo', 'align']), additionalProperties: false }),
      ]) }),
      vertical: Object.freeze({ anyOf: Object.freeze([
        Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: ['page', 'margin', 'paragraph'] }), offsetEmu: Object.freeze({ type: 'integer', minimum: -100000000, maximum: 100000000 }) }), required: Object.freeze(['relativeTo', 'offsetEmu']), additionalProperties: false }),
        Object.freeze({ type: 'object', properties: Object.freeze({ relativeTo: Object.freeze({ enum: ['page', 'margin', 'paragraph'] }), align: Object.freeze({ enum: ['top', 'center', 'bottom'] }) }), required: Object.freeze(['relativeTo', 'align']), additionalProperties: false }),
      ]) }),
    }),
    required: Object.freeze(['intent', 'selector', 'horizontal', 'vertical']),
    additionalProperties: false,
  }),
  // GH #269e (routed + coded, WITHHELD -- docs/GH269e-DOCX-COMMENTS-PRODUCT-SCHEMAS-DECISION.md; the adapter side is #269c/#269d, offline-green, LIVE through the executor): the
  // three comment intents. The shapes are the ADAPTER's own contract (families/comments.cjs, comment-write.cjs plan()), which stays the authority for the rest. A comment is identified
  // by text + author + quote TOGETHER (all three REQUIRED: `quote` may be '' for a comment with no quoted range). resolve_comment's flag is `resolved` (default true), NOT `solved`.
  // reply_comment / add_comment_on_match have NO `author` field at all (the author is the editor session identity -- an owner decision): additionalProperties:false makes it
  // UNKNOWN_FIELD; `target.author` on a reply IDENTIFIES the existing comment, it is not the author of the reply.
  resolve_comment: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'resolve_comment' }), id: ID,
      text: COMMENT_TEXT, author: COMMENT_AUTHOR, quote: COMMENT_QUOTE,
      resolved: Object.freeze({ type: 'boolean' }),
    }),
    required: Object.freeze(['intent', 'text', 'author', 'quote']),
    additionalProperties: false,
  }),
  reply_comment: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'reply_comment' }), id: ID,
      target: Object.freeze({
        type: 'object',
        properties: Object.freeze({ text: COMMENT_TEXT, author: COMMENT_AUTHOR, quote: COMMENT_QUOTE }),
        required: Object.freeze(['text', 'author', 'quote']),
        additionalProperties: false,
      }),
      text: COMMENT_TEXT,
    }),
    required: Object.freeze(['intent', 'target', 'text']),
    additionalProperties: false,
  }),
  add_comment_on_match: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'add_comment_on_match' }), id: ID,
      matchText: COMMENT_TEXT, text: COMMENT_TEXT,
      occurrence: Object.freeze({ type: 'integer', minimum: 1, maximum: 100000 }),
    }),
    required: Object.freeze(['intent', 'matchText', 'text']),
    additionalProperties: false,
  }),
  // GH #376 (routed + coded, RELEASE-ACCEPTANCE harness LIVE PASS 9/9 -- docs/GH269-DOCX-COMMENTS-READ-WRITE-RESEARCH.md
  // 3., the GH #376 LIVE probe + test/live/docx-edit-delete-comment-product.live.cjs): edit_comment / delete_comment. The adapter's own contract
  // (families/comments.cjs plan()) stays the authority for the rest. The EXISTING comment is identified by
  // text + author + quote TOGETHER (all three REQUIRED, same as resolve_comment); edit_comment's `newText` is
  // the replacement. UNLIKE resolve_comment, both are author-SCOPED: only the session user's OWN comment
  // (GetUserId() === the signed editorConfig.user.id) may be edited or deleted -- a foreign author, a
  // userId-less comment, or (delete only) a foreign reply in the thread refuses before dispatch, named.
  edit_comment: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'edit_comment' }), id: ID,
      text: COMMENT_TEXT, author: COMMENT_AUTHOR, quote: COMMENT_QUOTE, newText: COMMENT_TEXT,
    }),
    required: Object.freeze(['intent', 'text', 'author', 'quote', 'newText']),
    additionalProperties: false,
  }),
  delete_comment: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'delete_comment' }), id: ID,
      text: COMMENT_TEXT, author: COMMENT_AUTHOR, quote: COMMENT_QUOTE,
    }),
    required: Object.freeze(['intent', 'text', 'author', 'quote']),
    additionalProperties: false,
  }),
  // GH #308 (routed + coded; LIVE-measured, test/live/docx-gh308-create-table-probe.live.cjs;
  // table-insert.cjs's own plan() is the authority for the rows/cols vs cells exact-size cross-check): insert_table.
  insert_table: Object.freeze({
    type: 'object',
    description: 'Inserts a new table right after afterParagraph. If afterParagraph is the document\'s last body paragraph, the engine cannot end the body on a table and writes one empty paragraph after the new table (measured; this is not an error).',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_table' }), id: ID, selector: TABLE_INSERT_TARGET,
      rows: TABLE_INSERT_DIM, cols: TABLE_INSERT_DIM, cells: TABLE_INSERT_CELLS,
    }),
    required: Object.freeze(['intent', 'selector', 'rows', 'cols']),
    additionalProperties: false,
  }),
  // GH #313 (routed + coded; LIVE-measured, test/live/docx-gh313-section-break-probe.live.cjs):
  // insert_section_break. Columns are NOT a field here -- set_page_setup addresses the new
  // section by {index, of} once the break exists.
  insert_section_break: Object.freeze({
    type: 'object',
    description: 'Inserts a new section break right after afterParagraph (nextPage starts the following content on a new page; continuous does not; evenPage / oddPage start it on the next even / odd numbered page). To set columns or other page-setup fields for the new section, use set_page_setup afterward, addressing it by its new section index. When afterParagraph is the document\'s LAST paragraph, an EMPTY trailing paragraph is appended at the end of the document first (a named property of this shape: the new final section needs a body element to start in), then the break is made after afterParagraph; a retry on the same anchor is satisfied without a second append.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_section_break' }), id: ID, selector: SECTION_BREAK_TARGET,
      type: SECTION_BREAK_TYPE,
    }),
    required: Object.freeze(['intent', 'selector', 'type']),
    additionalProperties: false,
  }),
  // GH #306 (routed + coded; LIVE-measured, test/live/docx-gh306-insert-image-probe.live.cjs,
  // commit 749a4f607): insert_image. GH #306b 2. resz adds the header/footer selector shape below.
  insert_image: Object.freeze({
    type: 'object',
    description: 'Inserts a new image. selector is { afterParagraph } (position \'after\' default puts it in a new paragraph right after afterParagraph; position \'end\' appends it to the end of afterParagraph\'s own paragraph) OR { section: {index, of}, part: \'header\'|\'footer\', variant?: \'default\'|\'title\'|\'even\', paragraph?: {index, of}, position?: \'start\'|\'end\' } (targets the part\'s own last paragraph, or the named one -- the part must already exist; a title/even part must also already be active (titlePage / evenAndOdd on), it is never activated; selector.position \'end\' [default] appends to that paragraph\'s existing runs, \'start\' inserts a fresh run with the image BEFORE them) OR { tableCell: { text, tableAnchor? } } (the top-level table cell whose full text is text, unique -- inside the one table that has a cell with exactly tableAnchor, if given; the image is appended inline to the cell\'s last paragraph; only a cell of plain paragraphs). source is a data:image/png or data:image/jpeg base64 URI (no external URL). widthEmu/heightEmu may round-trip ±1 EMU off the requested value (measured engine rounding). Optional placement (body target with position \'after\' only) makes the image floating: wrap square | topAndBottom | inFront | behind, horizontal { relativeTo: margin, align: left | center | right } or { relativeTo: page, offsetMm }, vertical { relativeTo: paragraph | page, offsetMm } (whole millimetres 0..400); without it the image is inline.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_image' }), id: ID, selector: IMAGE_INSERT_TARGET,
      source: IMAGE_INSERT_SOURCE, widthEmu: IMAGE_INSERT_EMU, heightEmu: IMAGE_INSERT_EMU, position: IMAGE_INSERT_POSITION,
      // GH #306 part 4: the SAME floating placement insert_shape takes (image-insert.cjs reuses shape-insert.cjs planPlacement); the planner allows it only with the body target, position 'after'
      placement: SHAPE_INSERT_PLACEMENT,
    }),
    required: Object.freeze(['intent', 'selector', 'source', 'widthEmu', 'heightEmu']),
    additionalProperties: false,
  }),
  // GH #322 (routed + coded; LIVE-measured, test/live/docx-gh322-bulk-insert-probe.live.cjs,
  // commit 48afe5074): insert_paragraphs.
  insert_paragraphs: Object.freeze({
    type: 'object',
    description: 'Inserts N paragraphs (1..200) right after afterParagraph, in ONE call, in the given order. Each item may name an existing paragraph style and/or a format (a subset of format_text\'s own keys: bold, italic, underline, strike, fontFamily, fontSize, color, alignment, spaceBefore, spaceAfter). All-or-nothing: an unknown style name refuses the whole batch, nothing written.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_paragraphs' }), id: ID, selector: PARAGRAPHS_INSERT_TARGET,
      paragraphs: PARAGRAPHS_INSERT_LIST,
    }),
    required: Object.freeze(['intent', 'selector', 'paragraphs']),
    additionalProperties: false,
  }),
  // GH #309 (routed + coded; LIVE-measured, test/live/docx-gh309-shape-probe.live.cjs + docx-gh309-shape-read-probe.live.cjs): insert_shape.
  insert_shape: Object.freeze({
    type: 'object',
    description: 'Inserts a new inline shape with its own text in a new paragraph right after afterParagraph. shape.type is one of rect, flowChartProcess, roundRect, ellipse, triangle, trapezoid, flowChartDecision, flowChartTerminator, rightArrow, chevron, homePlate (the measured presets) or the LINE presets line | straightConnector1; widthMm / heightMm are whole millimetres (1..400; a LINE may have heightMm 0 = a horizontal line, made by sizing it to height 0 after creation; a zero width is refused); fill / stroke are 6-digit hex colours (RRGGBB); text is one plain line of at most 500 characters. A LINE has NO text and NO fill (both are refused by name); its direction is set with the optional flipH / flipV (booleans, line presets only). The stroke width defaults to 1.5 pt (19050 EMU); the optional strokeWidthEmu (integer 3175..1270000) sets it and the optional strokeDash (one of the eleven OOXML preset-dash names: solid | dot | dash | lgDash | dashDot | lgDashDot | lgDashDotDot | sysDash | sysDot | sysDashDot | sysDashDotDot) sets the dash pattern, on any preset. An ARROWHEAD (shape.arrowhead) is refused by name at insert time: arrowhead-not-supported-no-engine-setter -- set it afterward with set_shape_line headEnd/tailEnd (GH #443 U2); nothing is silently dropped. Optional shape.placement makes it floating: wrap square | topAndBottom | inFront | behind, horizontal { relativeTo: margin, align: left | center | right } or { relativeTo: page, offsetMm }, vertical { relativeTo: paragraph | page, offsetMm } (whole millimetres 0..400); without it the shape is inline. Not offered: tight / through wrap, header / footer / table-cell targets, multi-paragraph shape text.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'insert_shape' }), id: ID, selector: SHAPE_INSERT_TARGET, shape: SHAPE_INSERT_SHAPE }),
    required: Object.freeze(['intent', 'selector', 'shape']),
    additionalProperties: false,
  }),
  // GH #323 (routed + coded; LIVE-measured, test/live/docx-gh323-native-chart-probe.live.cjs + -chart-readback-and-types-probe + -chart-tojson-series-probe): insert_chart.
  insert_chart: Object.freeze({
    type: 'object',
    description: 'Inserts a new inline native chart, carrying its own data, in a new paragraph right after afterParagraph. chart.type is bar, barStacked, barStackedPercent, horizontalBar, horizontalBarStacked, area, areaStacked, pie or doughnut (the measured set; pie and doughnut take exactly one series); categories are the category labels; series is a list of { name, values } with one number per category; widthMm / heightMm are whole millimetres (10..400); title is optional; legend may be bottom. Not offered: line, scatter, stock and 3D charts, editing an existing chart, table-cell / header / footer targets, floating placement, number formats, colours.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'insert_chart' }), id: ID, selector: CHART_INSERT_TARGET, chart: CHART_INSERT_CHART }),
    required: Object.freeze(['intent', 'selector', 'chart']),
    additionalProperties: false,
  }),
  // GH #296 (routed + coded; LIVE-measured, test/live/docx-gh296-image-replace-delete-probe.live.cjs, run p296-r1 6/6): delete_image / replace_image.
  delete_image: Object.freeze({
    type: 'object',
    description: 'Deletes one existing image -- body, header or footer (default / title / even). selector is { paragraph, ordinal? } or { index } (the index read_images returns, valid for one read only), plus an optional part (\'body\' or \'header|footer:<section>:<default|title|even>\', the read_images row\'s own part label) that must match or the step is refused. The paragraph text around the image stays.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_image' }), id: ID, selector: IMAGE_EDIT_TARGET }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  replace_image: Object.freeze({
    type: 'object',
    description: 'Replaces the picture of one existing image -- body, header or footer (default / title / even) -- keeping its position and placement (inline, or floating with its wrap). selector as delete_image. source is a data:image/png or data:image/jpeg base64 URI (no external URL). widthEmu / heightEmu together set a new size; omit both to keep the current size (a requested size may round-trip ±1 EMU).',
    properties: Object.freeze({ intent: Object.freeze({ const: 'replace_image' }), id: ID, selector: IMAGE_EDIT_TARGET, source: IMAGE_INSERT_SOURCE, widthEmu: IMAGE_INSERT_EMU, heightEmu: IMAGE_INSERT_EMU }),
    required: Object.freeze(['intent', 'selector', 'source']),
    additionalProperties: false,
  }),
  // Notes edit/delete (routed + coded, UNRELEASED -- NEW_INTENTS capabilities.cjs; a dedicated LIVE
  // probe, two rounds). The EXISTING note is identified by its first paragraph's full text alone
  // (the SAME { text } shape add_footnote/add_endnote already use, notesStepSchema above) -- never a
  // selector object (the adapter's own direct content lookup, same discipline as comments.cjs's
  // edit_comment/delete_comment). edit_*'s `newText` is the replacement. The adapter's own contract
  // (families/notes.cjs plan()) stays the authority for the rest: identification, the chain
  // read/write (v2, GH #482 U3 -- multi-paragraph notes are now a valid edit target), and the
  // note(list)<->reference(body) map's own consistency precondition (delete only), none of which
  // can run here (they all need the LIVE document).
  // GH #482 U3 (LANDED, LIVE-confirmed): `newLines` (the HF_LINES shape header-footer.cjs's own
  // "lines" mode already uses) is an ALTERNATIVE to `newText`, mutually exclusive -- neither is
  // schema-required (the family's own plan() enforces exactly-one, the SAME place
  // header-footer.cjs's text/lines check already lives). `newLines` with more than one entry
  // carries the full, multi-paragraph write all the way to dispatch (notes.cjs plan()/lower()) --
  // this schema only accepts the SHAPE, the family owns the capability.
  edit_footnote: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'edit_footnote' }), id: ID, text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }), newText: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }), newLines: HF_LINES }),
    required: Object.freeze(['intent', 'text']),
    additionalProperties: false,
  }),
  edit_endnote: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'edit_endnote' }), id: ID, text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }), newText: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }), newLines: HF_LINES }),
    required: Object.freeze(['intent', 'text']),
    additionalProperties: false,
  }),
  delete_footnote: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_footnote' }), id: ID, text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }),
    required: Object.freeze(['intent', 'text']),
    additionalProperties: false,
  }),
  delete_endnote: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_endnote' }), id: ID, text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }),
    required: Object.freeze(['intent', 'text']),
    additionalProperties: false,
  }),
  // GH #378: no selector, no matchText -- a bookmark's identity IS its name (families/rich.cjs's own plan() is the authority for the reserved-`_` and BOOKMARK_NAME-shape refusals).
  remove_bookmark: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'remove_bookmark' }), id: ID, name: BOOKMARK_NAME_SCHEMA }),
    required: Object.freeze(['intent', 'name']),
    additionalProperties: false,
  }),
  // GH #380 (routed + coded, UNRELEASED): resize_shape / set_shape_fill / set_shape_line / delete_shape /
  // resize_chart / delete_chart -- editing/removing an EXISTING shape/chart (DRAWING_EDIT_TARGET above).
  // The adapter's own families/shape-edit.cjs + chart-edit.cjs plan() stay the authority for the chain-
  // walk resolution, which cannot run here (it needs the LIVE document).
  resize_shape: Object.freeze({
    type: 'object',
    description: 'GH #466 U1-G2: the size in ONE unit -- widthMm + heightMm (integer mm, 1..400) OR widthEmu + heightEmu (integer EMU, 36000..14400000; finer than a whole millimetre, 1 mm = 36000 EMU). Both units in one step, or one dimension alone, is refused by name.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'resize_shape' }), id: ID, selector: DRAWING_EDIT_TARGET, widthMm: DRAWING_EDIT_MM, heightMm: DRAWING_EDIT_MM, widthEmu: DRAWING_EDIT_EMU, heightEmu: DRAWING_EDIT_EMU }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  set_shape_fill: Object.freeze({
    type: 'object',
    description: 'Fills an EXISTING shape: EITHER fill (a 6-digit hex solid colour) OR gradient { type: linear | radial, angle? (linear only, integer degrees 0..359), stops: [{ pos 0..100000, color hex }] } (2..10 stops, strictly increasing pos); optional opacity (integer 0..100 percent, 100 = opaque) applies to either: ONE value for the whole fill / gradient (the same alpha on every stop) -- there is no per-stop opacity. The gradient kind / angle and the opacity are proven in the STORED document, not in the in-session read.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_shape_fill' }), id: ID, selector: DRAWING_EDIT_TARGET, fill: DRAWING_EDIT_HEX, opacity: SHAPE_OPACITY, gradient: SHAPE_GRADIENT }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  set_shape_corner_radius: Object.freeze({
    type: 'object',
    description: 'Sets the corner radius of an EXISTING roundRect shape: adj = the roundRect adjustment, an integer 0..50000 (0 square, 16667 the default, 50000 fully round). Any other preset is refused by name.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_shape_corner_radius' }), id: ID, selector: DRAWING_EDIT_TARGET, adj: Object.freeze({ type: 'integer', minimum: 0, maximum: 50000 }) }),
    required: Object.freeze(['intent', 'selector', 'adj']),
    additionalProperties: false,
  }),
  set_shape_line: Object.freeze({
    type: 'object',
    description: 'Sets the line (outline) of an EXISTING shape or line: stroke = the 6-digit hex colour; optional widthEmu (integer 3175..1270000) and dash (one of the eleven OOXML preset-dash names: solid | dot | dash | lgDash | dashDot | lgDashDot | lgDashDotDot | sysDash | sysDot | sysDashDot | sysDashDotDot) -- these three need stroke in the SAME call (they ride its colour-rewrite). An OMITTED widthEmu / dash is PRESERVED from the existing stroke (a colour-only call keeps the current width and dash); if the existing width / dash cannot be read, or the line carries an arrowhead / a custom dash the write could not keep, the step is refused by name (line-...-cannot-preserve) and nothing is changed -- give widthEmu/dash explicitly to change them on such a line instead of relying on preservation. The live shape read does not show the dash, so the proof of a dash is the stored a:prstDash, not the in-session read. Optional opacity (integer 0..100 percent, 100 = opaque; omitted = an opaque line, needs stroke too) sets the alpha of the line, proven in the STORED a:ln, not in the in-session read. GH #443 U2: optional headEnd / tailEnd, each { type: none | arrow | diamond | oval | stealth | triangle, width?: sm | med | lg, length?: sm | med | lg } (width/length default med) -- sets the arrowhead(s) through the shape\'s own stored line descriptor; at least ONE of stroke or headEnd/tailEnd is required. A headEnd/tailEnd-only call (stroke omitted) touches ONLY the arrowhead -- the existing colour/width/dash/opacity are left exactly as they were. Neither headEnd nor tailEnd is read back in-session (no such field on the live shape row) -- the value is proven from the SAVED package (the target line\'s a:headEnd/a:tailEnd type/w/len exactly match the request, the other end and every other line unchanged; the receipt readback is { headEnd, tailEnd }, readbackSource stored-package); a mismatch is the named LINE_ENDS_NOT_STORED, never a silent success. The field named literally `arrowhead` (singular, no type/width/length shape) is a DIFFERENT, dead name and stays refused by name: arrowhead-not-supported-no-engine-setter.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_shape_line' }), id: ID, selector: DRAWING_EDIT_TARGET, stroke: DRAWING_EDIT_HEX, widthEmu: LINE_WIDTH_EMU, dash: LINE_DASH_ENUM, opacity: SHAPE_OPACITY, headEnd: ARROW_END, tailEnd: ARROW_END }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  set_shape_wrap_distances: Object.freeze({
    type: 'object',
    description: 'Sets the four wrap distances (distT / distB / distL / distR, EMU) of an EXISTING FLOATING shape (selector: afterParagraph + optional ordinal): distances { topEmu, bottomEmu, leftEmu, rightEmu } -- all four required, integer EMU 0..14400000. An inline shape is refused by name. The value is proven from the SAVED package (readbackSource stored-package); a difference is WRAP_DISTANCES_NOT_STORED.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_shape_wrap_distances' }), id: ID, selector: DRAWING_EDIT_TARGET, distances: WRAP_DISTANCES }),
    required: Object.freeze(['intent', 'selector', 'distances']),
    additionalProperties: false,
  }),
  set_shape_position: Object.freeze({
    type: 'object',
    description: 'Moves an existing FLOATING shape (selector: afterParagraph + optional ordinal). Each axis takes EITHER { relativeTo, offsetEmu } OR { relativeTo, align }: horizontal relativeTo page|margin|column, align left|center|right; vertical relativeTo page|margin|paragraph, align top|center|bottom. inside / outside are not offered: the engine does not store them (it writes left / center instead). An inline shape is refused by name (shape-position-requires-floating-source) -- make it floating first. Verification: an offset is checked against the re-read anchor (+-1 EMU); for an align axis only the reference frame is verified (the engine reads a stored top back as outside), so a retry is answered SATISFIED only for an all-offset request.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_shape_position' }), id: ID, selector: DRAWING_EDIT_TARGET, horizontal: SHAPE_POS_HORIZONTAL, vertical: SHAPE_POS_VERTICAL }),
    required: Object.freeze(['intent', 'selector', 'horizontal', 'vertical']),
    additionalProperties: false,
  }),
  // GH #441 U2: at least one of insetsEmu / verticalAlign / autofit (a plain object schema, so every published step keeps `properties.intent.const`; the at-least-one rule is in DOCX_CONSTRAINTS_ALL + plan())
  // GH #441 U-AF2: autofit added -- none/shrinkText/resizeShape, the
  // product's own names (mapped to noAutofit/normAutofit/spAutoFit by the Bridge /13 handler,
  // never here).
  set_textbox_layout: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_textbox_layout' }), id: ID, selector: DRAWING_EDIT_TARGET, insetsEmu: TEXTBOX_INSETS, verticalAlign: Object.freeze({ enum: Object.freeze(['top', 'center', 'bottom']) }), autofit: Object.freeze({ enum: Object.freeze([...AUTOFIT_NAMES]) }) }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #441 U4: replace ALL paragraphs of an existing text box
  set_textbox_text: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_textbox_text' }), id: ID, selector: DRAWING_EDIT_TARGET, paragraphs: Object.freeze({ type: 'array', minItems: 1, maxItems: 50, items: Object.freeze({ anyOf: Object.freeze([TEXTBOX_PARAGRAPH, TEXTBOX_TABLE]) }) }) }),
    required: Object.freeze(['intent', 'selector', 'paragraphs']),
    additionalProperties: false,
  }),
  delete_shape: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_shape' }), id: ID, selector: DRAWING_EDIT_TARGET }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #466 U1-G3: set_chart_position -- the wrap and the anchor position of an EXISTING native chart (the chart twin of set_shape_position; the saved package is the proof)
  set_chart_position: Object.freeze({
    type: 'object',
    description: 'Floats and/or moves an EXISTING native chart (selector: afterParagraph + optional ordinal). `wrap` (square | topAndBottom | inFront | behind are measured, GH #505; any other kind is refused by name, chart-wrap-not-measured) and/or `horizontal` / `vertical` -- each axis EITHER { relativeTo, offsetEmu } OR { relativeTo, align } (horizontal relativeTo page|margin|column, align left|center|right; vertical relativeTo page|margin|paragraph, align top|center|bottom); at least one field. A position request with no wrap on an INLINE chart makes it floating first: the product sets wrap square (implied by the position) and the receipt readback says so (wrap square, wrapSource implied-by-position); an explicit wrap always wins and a chart that already floats keeps its wrap. The chart row has no placement, so the SAVED package is the proof (persistence.chartPositionStored: the target chart holds the request, every other drawing and every text is unchanged); a retry is repeated and judged the same way.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_chart_position' }), id: ID, selector: DRAWING_EDIT_TARGET, wrap: Object.freeze({ enum: Object.freeze(['square', 'topAndBottom', 'inFront', 'behind']) }), horizontal: SHAPE_POS_HORIZONTAL, vertical: SHAPE_POS_VERTICAL }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #466 U1-G4: set_group_position -- the wrap, the anchor position and the frame size of an EXISTING floating drawing group (a group has no live row, so it is its own intent; the saved package is the proof)
  set_group_position: Object.freeze({
    type: 'object',
    description: 'Moves, wraps and/or resizes an EXISTING floating drawing GROUP (selector: afterParagraph + optional ordinal -- the same chain ungroup_drawing uses: the anchor paragraph, then `ordinal` empty paragraphs each holding exactly one group). `wrap` (square | topAndBottom | inFront | behind are measured, GH #505; any other kind is refused by name, group-wrap-not-measured), `horizontal` / `vertical` -- each axis EITHER { relativeTo, offsetEmu } OR { relativeTo, align } (horizontal relativeTo page|margin|column, align left|center|right; vertical relativeTo page|margin|paragraph, align top|center|bottom) -- and/or `size` { widthEmu, heightEmu } (the frame; integer EMU 36000..14400000; the member shapes keep their own child extents, which the receipt RECORDS in stored.memberExtents and does not judge -- whether they look proportional is a render question); at least one field. An inline group, or a target that does not resolve, is refused BEFORE any session by name. The group has no live row, so the SAVED package is the proof (persistence.groupPositionStored: the target group holds the request, every other drawing and every text is unchanged); a retry is repeated and judged the same way.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'set_group_position' }), id: ID, selector: DRAWING_EDIT_TARGET, wrap: Object.freeze({ enum: Object.freeze(['square', 'topAndBottom', 'inFront', 'behind']) }), horizontal: SHAPE_POS_HORIZONTAL, vertical: SHAPE_POS_VERTICAL, size: Object.freeze({ type: 'object', properties: Object.freeze({ widthEmu: DRAWING_EDIT_EMU, heightEmu: DRAWING_EDIT_EMU }), required: Object.freeze(['widthEmu', 'heightEmu']), additionalProperties: false }) }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  resize_chart: Object.freeze({
    type: 'object',
    description: 'GH #466 U1-G2: the size in ONE unit -- widthMm + heightMm (integer mm, 1..400) OR widthEmu + heightEmu (integer EMU, 36000..14400000; finer than a whole millimetre, 1 mm = 36000 EMU). Both units in one step, or one dimension alone, is refused by name.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'resize_chart' }), id: ID, selector: DRAWING_EDIT_TARGET, widthMm: DRAWING_EDIT_MM, heightMm: DRAWING_EDIT_MM, widthEmu: DRAWING_EDIT_EMU, heightEmu: DRAWING_EDIT_EMU }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  delete_chart: Object.freeze({
    type: 'object',
    properties: Object.freeze({ intent: Object.freeze({ const: 'delete_chart' }), id: ID, selector: DRAWING_EDIT_TARGET }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #453 U2: format_chart (see CHART_FORMAT_STEP above)
  format_chart: CHART_FORMAT_STEP,
  // GH #453 D U2: set_chart_data (see CHART_DATA_STEP above)
  set_chart_data: CHART_DATA_STEP,
  // GH #455 U2: insert_page_break (see PAGE_BREAK_STEP above)
  insert_page_break: PAGE_BREAK_STEP,
  // GH #445 U3: group_drawings / ungroup_drawing (see GROUP_DRAWINGS_STEP above)
  group_drawings: GROUP_DRAWINGS_STEP,
  ungroup_drawing: UNGROUP_DRAWING_STEP,
  // GH #378 U2b-2 (routed + coded, RELEASED -- word /6 Bridge, production 1.2.0-378c2b77cf5d;
  // test/live/docx-gh378-remove-link-product.live.cjs LIVE PASS 6/6): remove_link. The add_link
  // selector shape (selector names the parent unit's exact text; matchText, when given, is the
  // EXISTING link's own displayed text -- not a substring of the paragraph, unlike add_link's own
  // matchText). The adapter's own families/hyperlink-remove.cjs plan() is the authority for the rest.
  remove_link: Object.freeze({
    type: 'object',
    description: 'Removes a hyperlink, leaving its text in place (unwrapped). A link containing a footnote/endnote reference is refused, named (docx-link-contains-note-reference-unsupported) -- the reference run survives only if the hyperlink itself is never touched. A recognised field-code (HYPERLINK-field) link is not supported: it is not represented in the live read this family uses, so it refuses target-not-found rather than reaching a dedicated refusal. Runtime-gated to word /6 only.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'remove_link' }), id: ID, selector: LINK_TARGET_TEXT, matchText: SEL_TEXT }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #382 U4-U6 (routed + coded, RELEASED -- test/live/docx-gh382-section-break-removal-
  // product.live.cjs LIVE PASS 4/4): remove_section_break. The section-global {index, of} shape
  // set_page_setup already uses (PAGE_SETUP_SECTION, reused unchanged here -- the planner's own
  // plan() enforces the stricter of>=2 / index<=of-2 bound this family needs, the same discipline
  // insert_table/insert_section_break defer their own sanity checks to the planner).
  remove_section_break: Object.freeze({
    type: 'object',
    description: 'Removes the section break between section index and index+1 (section: {index, of}, of = the live section count). The TEXT of the closing paragraph survives, now in a plain paragraph with no section break of its own; for a plain closing paragraph its own run formatting and paragraph style do NOT survive (a named limit), while a closing HEADING keeps its paragraph style (and a bold first run) in the clone (LIVE-measured). The surviving (merged) section keeps the LATER section\'s own page-setup/columns/footer. A list-item closing paragraph is refused, named -- only a plain paragraph or a heading may close the boundary. No implicit retry: any live section count that disagrees with the caller\'s `of` is refused, named (section-descriptor-mismatch), never guessed satisfied.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'remove_section_break' }), id: ID, section: PAGE_SETUP_SECTION }),
    required: Object.freeze(['intent', 'section']),
    additionalProperties: false,
  }),
  // GH #470 (Track Changes 3/10, routed + coded, RELEASED -- GH #480 U4b kor6,
  // owner "ami kesz azt zarjuk" (owner decision 2026-11-13): the Bridge build (docx.revision.single.write/v1,
  // word /8+) landed and the prod runtime is /10 (GH #479 zaro komment, 2026-11-21) -- the word
  // Bridge condition the ORIGINAL withholding named is satisfied. RELEASE-ACCEPTANCE:
  // test/live/docx-gh480-u4b-accept-reject-release-acceptance.live.cjs, LIVE PASS through the
  // REGISTERED docx_execute_task (test/live's own writeViaProductMcp, GH #480 U4b kor5's pattern),
  // three rounds (identifier on a plain paragraph -- GH #470's own original shape; stableKey on a
  // table cell; stableKey on a list item) + a retry round (the SAME stableKey a second time ->
  // named refusal, never guessed SATISFIED). The selector is now EITHER a value previously
  // returned by read_tracked_changes (#469) -- `identifier` -- OR GH #480 U4b's own `stableKey`,
  // the ONLY way to target a table-cell/list-item change (its own #469 identifier is always
  // null) -- exactly ONE of the two, enforced here by the schema's own `anyOf` of two forms that are
  // mutually exclusive by `required` + `additionalProperties: false` (check() in write-tools.cjs
  // supports `anyOf`, not `oneOf` -- the same discipline PAGE_SETUP_SIZE uses) (not just the
  // family's plan(), which was all that enforced it before this intent reached the allowlist --
  // see this unit's own card comment for why that gap mattered: DOCX_STEP_SCHEMAS only resolves
  // for an ALLOWLISTED intent, so this schema was dead code until today, and had it stayed
  // identifier-only, releasing it would have SILENTLY broken every stableKey call GH #480 U4b
  // kor1-kor5 built).
  accept_change: Object.freeze({
    type: 'object',
    description: 'Accepts exactly one pending tracked change. The selector is EITHER { identifier }, a value a prior read_tracked_changes call returned, OR { stableKey } -- the only way to target a table-cell/list-item change, since its own identifier is always null -- exactly one of the two. 0 or 2+ matches fails closed, named, before any change; a stableKey that no longer matches (e.g. a retry after a prior success) refuses the SAME way, never guessed already-done. RELEASED: on the DOCX WRITE allowlist, LIVE PASS (identifier + both stableKey shapes + a retry round) through the registered docx_execute_task on production word /10.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'accept_change' }), id: ID, selector: Object.freeze({ anyOf: Object.freeze([
      Object.freeze({ type: 'object', properties: Object.freeze({ identifier: Object.freeze({ type: 'string', minLength: 1, maxLength: 64 }) }), required: Object.freeze(['identifier']), additionalProperties: false }),
      Object.freeze({ type: 'object', properties: Object.freeze({ stableKey: Object.freeze({ type: 'string', minLength: 1, maxLength: 64 }) }), required: Object.freeze(['stableKey']), additionalProperties: false }),
    ]) }) }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #471 (Track Changes 4/10, routed + coded, RELEASED -- GH #480 U4b kor6, the SAME family/
  // Bridge/release as accept_change above). IDENTICAL selector shape (including the anyOf) --
  // only the intent const and the description differ.
  reject_change: Object.freeze({
    type: 'object',
    description: 'Rejects exactly one pending tracked change. The selector is EITHER { identifier }, a value a prior read_tracked_changes call returned, OR { stableKey } -- the only way to target a table-cell/list-item change, since its own identifier is always null -- exactly one of the two. 0 or 2+ matches fails closed, named, before any change; a stableKey that no longer matches (e.g. a retry after a prior success) refuses the SAME way, never guessed already-done. RELEASED: the SAME Bridge capability and WRITE allowlist entry as accept_change, LIVE PASS (identifier + both stableKey shapes + a retry round) through the registered docx_execute_task on production word /10.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'reject_change' }), id: ID, selector: Object.freeze({ anyOf: Object.freeze([
      Object.freeze({ type: 'object', properties: Object.freeze({ identifier: Object.freeze({ type: 'string', minLength: 1, maxLength: 64 }) }), required: Object.freeze(['identifier']), additionalProperties: false }),
      Object.freeze({ type: 'object', properties: Object.freeze({ stableKey: Object.freeze({ type: 'string', minLength: 1, maxLength: 64 }) }), required: Object.freeze(['stableKey']), additionalProperties: false }),
    ]) }) }),
    required: Object.freeze(['intent', 'selector']),
    additionalProperties: false,
  }),
  // GH #472 (Track Changes 5/10, routed + coded, RELEASED -- test/live/docx-gh472-accept-all-
  // changes-product.live.cjs LIVE PASS on production word /7, docs/evidence/gh472-accept-all-
  // 20261112/live-prod-ds7-accept-all-changes.json; see families/track-changes-accept-all.cjs's
  // own header comment). NO selector at all -- unlike accept_change/reject_change, this targets
  // every pending change at once, by definition.
  accept_all_changes: Object.freeze({
    type: 'object',
    description: 'Accepts EVERY pending tracked change in the document in one call. `expectedCount` is the caller\'s own precondition proof (the count a prior read_tracked_changes call reported); a mismatch fails closed, named, 0 dispatch -- never a partial accept. 0 pending changes is SATISFIED/no-op regardless of expectedCount. RELEASED: on the DOCX WRITE allowlist, LIVE PASS on production word /7.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'accept_all_changes' }), id: ID, expectedCount: Object.freeze({ type: 'integer', minimum: 0, description: 'the exact number of pending tracked changes the caller expects right now (from a prior read_tracked_changes); a mismatch refuses the write, named, before any change' }) }),
    required: Object.freeze(['intent', 'expectedCount']),
    additionalProperties: false,
  }),
  // GH #473 (Track Changes 6/10, routed + coded, RELEASED -- test/live/docx-gh473-reject-all-
  // changes-product.live.cjs LIVE PASS on production word /7, docs/evidence/gh473-reject-all-
  // 20261112/live-prod-ds7-reject-all-changes.json). SAME family module and shape as
  // accept_all_changes above -- see families/track-changes-accept-all.cjs's own header comment.
  reject_all_changes: Object.freeze({
    type: 'object',
    description: 'Rejects EVERY pending tracked change in the document in one call. `expectedCount` is the caller\'s own precondition proof (the count a prior read_tracked_changes call reported); a mismatch fails closed, named, 0 dispatch -- never a partial reject. 0 pending changes is SATISFIED/no-op regardless of expectedCount. RELEASED: on the DOCX WRITE allowlist, LIVE PASS on production word /7.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'reject_all_changes' }), id: ID, expectedCount: Object.freeze({ type: 'integer', minimum: 0, description: 'the exact number of pending tracked changes the caller expects right now (from a prior read_tracked_changes); a mismatch refuses the write, named, before any change' }) }),
    required: Object.freeze(['intent', 'expectedCount']),
    additionalProperties: false,
  }),
  // GH #474 (Track Changes 7/10, routed + coded, RELEASED -- test/live/docx-gh474-insert-text-
  // tracked-product.live.cjs + its repeat-probe, LIVE PASS 5/5 on production word /7,
  // docs/evidence/gh474-insert-tracked-20261113/live-prod-ds7-insert-text-tracked-v11-repeat5.
  // json; see families/track-insert.cjs's own header comment). NO author/user field -- the
  // w:ins author comes from the DRIVER's own signed-session mechanism (meta.sessionAuthor),
  // never the caller; the pre-existing identity-field denylist (broker-config-source.cjs/
  // read-tools.cjs/write-tools.cjs) would refuse one anyway if sent.
  insert_text_tracked: Object.freeze({
    type: 'object',
    description: 'Appends `insertText` to the END of the one existing paragraph whose CURRENT, full text equals `selector.text`, as a TRACKED insertion (w:ins). The author is the authenticated Nextcloud session user -- never settable by this request. 0/2+ matching paragraphs fails closed, named, before any change. RELEASED: on the DOCX WRITE allowlist, LIVE PASS (5/5 repeat) on production word /7.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_text_tracked' }), id: ID,
      selector: Object.freeze({ type: 'object', properties: Object.freeze({ text: Object.freeze({ type: 'string', minLength: 1 }) }), required: Object.freeze(['text']), additionalProperties: false }),
      insertText: Object.freeze({ type: 'string', minLength: 1, description: 'the text appended to the target paragraph\'s end, as a tracked insertion' }),
    }),
    required: Object.freeze(['intent', 'selector', 'insertText']),
    additionalProperties: false,
  }),
  // GH #475 (Track Changes 8/10, routed + coded, RELEASED -- test/live/docx-gh475-delete-text-
  // tracked-product.live.cjs + its repeat-probe, LIVE PASS 5/5x2 on production word /7,
  // docs/evidence/gh475-delete-tracked-20261113/live-prod-ds7-delete-text-tracked-v2-repeat5x2.
  // json; see families/track-delete.cjs's own header comment). NO author/user field -- the
  // w:del author comes from the DRIVER's own signed-session mechanism (meta.sessionAuthor),
  // never the caller; the pre-existing identity-field denylist would refuse one anyway if sent.
  delete_text_tracked: Object.freeze({
    type: 'object',
    description: 'Deletes the ONE unambiguous occurrence of `deleteText` inside the one existing paragraph whose CURRENT, full text equals `selector.text`, as a TRACKED deletion (w:del). The author is the authenticated Nextcloud session user -- never settable by this request. 0/2+ matching paragraphs, or 0/2+ occurrences of `deleteText`, or an occurrence that is already a pending deletion, fails closed, named, before any change. RELEASED: on the DOCX WRITE allowlist, LIVE PASS (5/5x2 repeat) on production word /7.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'delete_text_tracked' }), id: ID,
      selector: Object.freeze({ type: 'object', properties: Object.freeze({ text: Object.freeze({ type: 'string', minLength: 1 }) }), required: Object.freeze(['text']), additionalProperties: false }),
      deleteText: Object.freeze({ type: 'string', minLength: 1, description: 'the ONE unambiguous occurrence of this text, inside the target paragraph, deleted as a tracked deletion' }),
    }),
    required: Object.freeze(['intent', 'selector', 'deleteText']),
    additionalProperties: false,
  }),
  // GH #476 (Track Changes 9/10, routed + coded, RELEASED -- test/live/docx-gh476-replace-text-
  // tracked-product.live.cjs + its repeat-probe, LIVE PASS 5/5 plain + 5/5 bold-run on
  // production word /7, docs/evidence/gh476-replace-tracked-20261113/live-prod-ds7-replace-
  // text-tracked-repeat5x2.json; see families/track-replace.cjs's own header comment). NO
  // author/user field -- the w:del/w:ins authors come from the DRIVER's own signed-session
  // mechanism (meta.sessionAuthor), never the caller; the pre-existing identity-field denylist
  // would refuse one anyway if sent.
  replace_text_tracked: Object.freeze({
    type: 'object',
    description: 'Replaces the ONE unambiguous occurrence of `findText` inside the one existing paragraph whose CURRENT, full text equals `selector.text` with `replaceText`, as a TRACKED deletion-then-insertion (w:del + w:ins). The author is the authenticated Nextcloud session user -- never settable by this request. 0/2+ matching paragraphs, 0/2+ occurrences of `findText`, an occurrence that is already a pending deletion, an empty `replaceText`, or `findText === replaceText`, fails closed, named, before any change. RELEASED: on the DOCX WRITE allowlist, LIVE PASS (5/5 plain + 5/5 bold-run repeat) on production word /7.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'replace_text_tracked' }), id: ID,
      selector: Object.freeze({ type: 'object', properties: Object.freeze({ text: Object.freeze({ type: 'string', minLength: 1 }) }), required: Object.freeze(['text']), additionalProperties: false }),
      findText: Object.freeze({ type: 'string', minLength: 1, description: 'the ONE unambiguous occurrence of this text, inside the target paragraph, replaced as a tracked change' }),
      replaceText: Object.freeze({ type: 'string', minLength: 1, description: 'the text findText is replaced with, as a tracked insertion -- must differ from findText' }),
    }),
    required: Object.freeze(['intent', 'selector', 'findText', 'replaceText']),
    additionalProperties: false,
  }),
  // GH #490: document-wide, NON-tracked literal find/replace -- no selector (the whole document
  // body is the scope; a single-paragraph selector narrowing is a v2, not shipped here). `find`/
  // `replace` are literal, case-sensitive, non-empty (an empty replace is a delete, not this
  // intent's job -- families/replace-text.cjs plan() enforces find !== replace too, a cross-field
  // check this schema cannot express). `occurrence`: 'all' or a 1-based positive integer -- a
  // number exceeding the actual count refuses named at classify/dispatch time, never clamped.
  replace_text: Object.freeze({
    type: 'object',
    description: "Replaces every (or the Nth) occurrence of `find` with `replace` across the WHOLE document body, or -- with the optional `scope` -- one paragraph / one heading's section / one table (literal, case-sensitive). `occurrence`: 'all' (default) or a 1-based integer naming one specific occurrence in document order. FAIL_CLOSED, named, before any change, on: a document containing any list/table block; a targeted paragraph holding a hyperlink, a content control, a footnote/endnote reference, or a pending tracked revision; `occurrence` exceeding the actual count; `find` not present; `find === replace`; an empty `replace`. The inserted text inherits the matched occurrence's own starting run's formatting. PROVISIONAL: on the DOCX WRITE allowlist under the standing release GO, pending its own RELEASE-ACCEPTANCE harness's LIVE PASS (test/live/docx-gh490-replace-text-product.live.cjs, not yet run).",
    properties: Object.freeze({
      intent: Object.freeze({ const: 'replace_text' }), id: ID,
      find: Object.freeze({ type: 'string', minLength: 1, description: 'the literal, case-sensitive text to find' }),
      replace: Object.freeze({ type: 'string', minLength: 1, description: 'the text find is replaced with -- must differ from find' }),
      occurrence: Object.freeze({ anyOf: [Object.freeze({ const: 'all' }), Object.freeze({ type: 'integer', minimum: 1 })], description: "'all' (default) or a 1-based integer naming one specific occurrence, in document order" }),
      scope: Object.freeze({
        description: "OPTIONAL (GH #499 U1): narrows the replacement to ONE region of the BODY -- exactly one of { paragraph: <the same stable selector rewrite_paragraph takes: text / fingerprint / heading / sectionHeading+paragraphOrdinal ...> } | { section: { heading, level? } } (a heading's section: the heading through the block before the next heading of the same or a higher level, its lists and tables included) | { table: N } (the Nth table, 1-based, document order). `occurrence` then counts INSIDE the scope; the same text outside it is left byte-identical. A scope that does not resolve to exactly one region is refused named (replace-text-scope-unresolved / -not-a-paragraph), before any write. Absent: the whole-body behaviour, unchanged.",
        anyOf: Object.freeze([
          Object.freeze({ type: 'object', properties: Object.freeze({ paragraph: REWRITE_SELECTOR }), required: Object.freeze(['paragraph']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ section: Object.freeze({ type: 'object', properties: Object.freeze({ heading: SEL_TEXT, level: Object.freeze({ type: 'integer', minimum: 1, maximum: 9 }) }), required: Object.freeze(['heading']), additionalProperties: false }) }), required: Object.freeze(['section']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ table: Object.freeze({ type: 'integer', minimum: 1, maximum: 10000 }) }), required: Object.freeze(['table']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ header: Object.freeze({ type: 'object', properties: Object.freeze({ section: PAGE_SETUP_SECTION, variant: Object.freeze({ enum: ['title', 'even'] }) }), required: Object.freeze(['section']), additionalProperties: false }) }), required: Object.freeze(['header']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ footer: Object.freeze({ type: 'object', properties: Object.freeze({ section: PAGE_SETUP_SECTION, variant: Object.freeze({ enum: ['title', 'even'] }) }), required: Object.freeze(['section']), additionalProperties: false }) }), required: Object.freeze(['footer']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ footnote: Object.freeze({ type: 'object', properties: Object.freeze({ text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }), required: Object.freeze(['text']), additionalProperties: false }) }), required: Object.freeze(['footnote']), additionalProperties: false }),
          Object.freeze({ type: 'object', properties: Object.freeze({ endnote: Object.freeze({ type: 'object', properties: Object.freeze({ text: Object.freeze({ type: 'string', minLength: 1, maxLength: 32767 }) }), required: Object.freeze(['text']), additionalProperties: false }) }), required: Object.freeze(['endnote']), additionalProperties: false }),
        ]),
      }),
    }),
    required: Object.freeze(['intent', 'find', 'replace']),
    additionalProperties: false,
  }),
  // GH #423 U1: insert_cross_reference -- a REF / PAGEREF field at the END of the host paragraph (selector.text), pointing at a bookmark or a heading. The target is exactly one of the two
  // (a footnote / endnote target is NOT released: its NOTEREF caches `Error! Bookmark not defined.` on the public path); the numbered types are not released either. The family's plan()
  // is the authority for the cross-field rules.
  insert_cross_reference: Object.freeze({
    type: 'object',
    description: "Inserts a cross-reference FIELD at the END of the host paragraph (selector.text = its exact text), pointing at a bookmark (target.bookmark, a name read_bookmarks lists) or a heading (target.heading.text, one heading). type: text (the target's text) | pageNumber (its page) | aboveBelow ('above' / 'below'). link (default true) makes it a hyperlink. A target that does not exist is refused named (insert_cross_reference-target-not-found), before any write. A page-number reference refreshes every field of the document. NOT released: the numbered types, a footnote / endnote target, a position other than the end.",
    properties: Object.freeze({
      intent: Object.freeze({ const: 'insert_cross_reference' }), id: ID,
      selector: Object.freeze({ type: 'object', properties: Object.freeze({ text: SEL_TEXT }), required: Object.freeze(['text']), additionalProperties: false }),
      position: Object.freeze({ const: 'end' }),
      target: Object.freeze({ anyOf: Object.freeze([
        Object.freeze({ type: 'object', properties: Object.freeze({ bookmark: BOOKMARK_NAME_SCHEMA }), required: Object.freeze(['bookmark']), additionalProperties: false }),
        Object.freeze({ type: 'object', properties: Object.freeze({ heading: Object.freeze({ type: 'object', properties: Object.freeze({ text: SEL_TEXT, level: Object.freeze({ type: 'integer', minimum: 1, maximum: 9 }) }), required: Object.freeze(['text']), additionalProperties: false }) }), required: Object.freeze(['heading']), additionalProperties: false }),
      ]) }),
      type: Object.freeze({ enum: ['text', 'pageNumber', 'aboveBelow'] }),
      link: Object.freeze({ type: 'boolean' }),
    }),
    required: Object.freeze(['intent', 'selector', 'target', 'type']),
    additionalProperties: false,
  }),
  // GH #429: document-global, like set_page_setup -- no `selector` (docProps/
  // core.xml has exactly one copy per document). title/subject/keywords only: creator/
  // lastModifiedBy are a deliberate product-level narrowing against identity spoofing (the
  // engine permits SetCreator, this release does not expose it) and created/modified are
  // server-stamped, never settable. Each field minLength:1 -- clearing a field is not part of
  // this intent (families/core-properties.cjs plan() refuses an empty string with that reason;
  // the schema-level bound just fails it one step earlier). The cross-field "at least one of"
  // rule is below, in DOCX_CONSTRAINTS_ALL (not expressible as a plain JSON-schema bound here).
  // PROVISIONAL on its own RELEASE-ACCEPTANCE harness (test/live/docx-gh429-core-properties-
  // product.live.cjs) passing before landing -- see write-tools.cjs's DOCX_WRITE_ALLOWLIST
  // comment for the current state of that run.
  set_core_properties: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_core_properties' }), id: ID,
      title: Object.freeze({ type: 'string', minLength: 1 }),
      subject: Object.freeze({ type: 'string', minLength: 1 }),
      keywords: Object.freeze({ type: 'string', minLength: 1 }),
    }),
    required: Object.freeze(['intent']),
    additionalProperties: false,
  }),
  // GH #447 U2/U3c: moves an EXISTING floating image/shape to the front OR back of the
  // document's floating layer (Copy()+AddDrawing()+Delete(), kor1-kor5 LIVE technique; 'back'
  // refreshes every OTHER floating object instead of the target, GH #447 U3c). `kind`
  // names which selector shape applies: 'image' reuses IMAGE_TARGET (paragraph/ordinal/index --
  // no groupChildIndex, families/z-order.cjs's own plan() refuses one before this schema is ever
  // consulted further); 'shape' reuses DRAWING_EDIT_TARGET (afterParagraph/ordinal, the SAME chain
  // selector set_shape_position/format_chart already use). `to` offers 'front' and 'back';
  // forward/backward (one step within the stack) are a NAMED, DELIBERATE scope boundary
  // (capabilities.cjs's own NEW_INTENTS row names it -- out of scope, not unmeasured).
  set_z_order: Object.freeze({
    type: 'object',
    description: "Moves an EXISTING floating image or shape to the FRONT or BACK of the document's floating layer (highest/lowest relativeHeight among every floating object, images and shapes sharing one stacking space). kind:'image' + selector { paragraph, ordinal? } | { index }; kind:'shape' + selector { afterParagraph, ordinal? }. Requires an already-floating source (z-order-requires-floating-source) -- anchor it first with set_image_wrap('square') / it is created floating by insert_shape. Retry: already at the requested end is SATISFIED, never re-applied. to:'back' refreshes every OTHER floating object (both kinds) so the target becomes the lowest; a chart or a drawing group is never part of the tracked population, for either direction (see capabilities.cjs's own note). forward/backward (one step within the stack) are NOT offered.",
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_z_order' }), id: ID,
      kind: Object.freeze({ enum: ['image', 'shape'] }),
      selector: Object.freeze({ anyOf: Object.freeze([IMAGE_TARGET, DRAWING_EDIT_TARGET]) }),
      to: Object.freeze({ enum: ['front', 'back'] }),
    }),
    required: Object.freeze(['intent', 'kind', 'selector', 'to']),
    additionalProperties: false,
  }),
  // GH #421 (parent #370): selector.tag names the content control by its own identity (the same
  // field read_content_controls already reports) -- never a paragraph text unit. `value` is a
  // boolean (checkbox) or a YYYY-MM-DD string (date) -- the family's own plan() (families/
  // content-control-value.cjs) refuses a non-date-shaped string here too, before dispatch;
  // dropdown value write is NOT implemented this round (see that file's header comment), so no
  // schema shape for it is offered. PROVISIONAL on its own RELEASE-ACCEPTANCE harness (test/live/
  // docx-gh421-content-control-value-product.live.cjs) passing before landing -- see this file's
  // own DOCX_WRITE_ALLOWLIST comment for the current state of that run.
  set_content_control_value: Object.freeze({
    type: 'object',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_content_control_value' }), id: ID,
      selector: Object.freeze({
        type: 'object',
        properties: Object.freeze({ tag: Object.freeze({ type: 'string', minLength: 1 }) }),
        required: Object.freeze(['tag']),
        additionalProperties: false,
      }),
      value: Object.freeze({ anyOf: [Object.freeze({ type: 'boolean' }), Object.freeze({ type: 'string', minLength: 1 })] }),
    }),
    required: Object.freeze(['intent', 'selector', 'value']),
    additionalProperties: false,
  }),
  // GH #481 U2 (parent #370): footnote/endnote numbering write, through the word /10 Document
  // Server Bridge (docx.notes.numbering.write/v1) -- there is no public-API path (GH #412 LIVE
  // CONFIRMED: zero public footnote/endnote-numbering setter on ApiDocument or ApiSection, at
  // either level). `scope` selects section (by sectionIndex) or document (every section, the
  // measured SetFootnotePr/SetEndnotePr(sample, true) override mechanism) -- the planner (families/
  // note-numbering-write.cjs plan()) enforces sectionIndex required-only-for-scope-'section',
  // numFmt/numRestart against their measured/supported value sets, and pos against the kind-scoped
  // ST_FtnPos/ST_EdnPos value set (none of that is expressible in this JSON Schema alone).
  set_note_numbering: Object.freeze({
    type: 'object',
    description: 'Writes footnote/endnote numbering (numFmt/numStart/numRestart/pos) at section or document scope, via the word /10 Bridge (no public-API path, GH #412). Requires the Bridge runtime to be proven (DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_ENTRIES) -- refuses gh481-notes-numbering-write-runtime-not-proven, named, otherwise. No live-read confirmation from this call (GH #412); call read_note_numbering afterward to confirm.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_note_numbering' }), id: ID,
      scope: Object.freeze({ enum: ['section', 'document'] }),
      sectionIndex: Object.freeze({ type: 'integer', minimum: 0, maximum: 1000 }),
      kind: Object.freeze({ enum: ['footnote', 'endnote'] }),
      numFmt: Object.freeze({ enum: ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'] }),
      numStart: Object.freeze({ type: 'integer', minimum: 1, maximum: 100000 }),
      numRestart: Object.freeze({ enum: ['continuous', 'eachSect', 'eachPage'] }),
      pos: Object.freeze({ type: 'string', minLength: 1 }),
    }),
    required: Object.freeze(['intent', 'scope', 'kind']),
    additionalProperties: false,
  }),
  // GH #488 U2 (parent #370/#426): one image's own docPr alt/title, via the word /11 Document
  // Server Bridge (docx.image.docPr.altTitle.write/v1) -- there is no public-API path (GH #426 U1
  // LIVE CONFIRMED: zero alt/title-shaped setter on ApiDrawing). `image` is the SAME 0-based
  // doc.GetAllImages() index the already-landed read_images capability uses. At least one of
  // alt/title required -- the planner (families/image-alt-text-write.cjs plan()) enforces this
  // and the string-type check on whichever is present (none of that is expressible in this JSON
  // Schema alone, the SAME reason set_note_numbering above states its own fields loosely here).
  set_image_alt_text: Object.freeze({
    type: 'object',
    description: 'Writes an image\'s own docPr alt/title, via the word /11 Bridge (no public-API path, GH #426). image is the same 0-based doc.GetAllImages() index read_images uses. Requires the Bridge runtime to be proven (DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_ENTRIES) -- refuses gh488-image-alttitle-write-runtime-not-proven, named, otherwise. No live-read confirmation from this call; call read_images afterward to confirm.',
    properties: Object.freeze({
      intent: Object.freeze({ const: 'set_image_alt_text' }), id: ID,
      image: Object.freeze({ type: 'integer', minimum: 0, maximum: 100000 }),
      alt: Object.freeze({ type: 'string', maxLength: 10000 }),
      title: Object.freeze({ type: 'string', maxLength: 10000 }),
    }),
    required: Object.freeze(['intent', 'image']),
    additionalProperties: false,
  }),
  // GH #422 v10: no fields beyond intent/id -- refreshes whichever single identifiable TOC the
  // document carries (document.toc, a content control's own docPartObj/docPartGallery marker,
  // never inferred from PAGEREF text), with the engine's own zero-argument AddTableOfContents()
  // call. No document carrying no identifiable TOC refuses toc-not-identifiable (families/
  // table-of-contents.cjs classify()) rather than creating a new one. No TOC-creation, no
  // TOC-style/options change, no caller-supplied selector -- there is exactly one TOC to target.
  update_table_of_contents: Object.freeze({
    type: 'object',
    description: 'Refreshes the document\'s single identifiable Table of Contents from the current heading set (the engine\'s own AddTableOfContents() re-call, zero arguments -- never a new TOC, never a style change). Refuses toc-not-identifiable if the document carries no content control exposing the TOC marker.',
    properties: Object.freeze({ intent: Object.freeze({ const: 'update_table_of_contents' }), id: ID }),
    required: Object.freeze(['intent']),
    additionalProperties: false,
  }),
});
const releasedOnly = (all, what) => Object.freeze(Object.fromEntries(DOCX_WRITE_ALLOWLIST.map(i => {
  if (!(i in all)) throw new TypeError(`${what}: no entry for the allowlisted intent ${i}`);
  return [i, all[i]];
})));
const DOCX_STEP_SCHEMAS = releasedOnly(DOCX_STEP_SCHEMAS_ALL, 'DOCX_STEP_SCHEMAS');
// the selector must name ONE resolvable branch (fingerprint | heading | text | sectionHeading + paragraphOrdinal | GH #307 emptyDocument);
// a selector with only qualifiers (kind / before / precondition ...) would resolve to UNSUPPORTED_SELECTOR at execution -- refused here
// instead, pre-dispatch. Shared with format_text (below); field-contract.cjs's SELECTOR_KEYS is what actually keeps emptyDocument out of
// format_text's reach (its own selector names there would be refused field-unsupported, one step later, still 0 writes).
const rewriteSelectorBranch = sel => (sel.fingerprint !== undefined || sel.heading !== undefined || sel.text !== undefined
  || sel.emptyDocument === true || (sel.sectionHeading !== undefined && sel.paragraphOrdinal !== undefined));
// GH #320: insert_paragraph_before/after / delete_paragraph -- the selector must name ONE of fingerprint, text or
// sectionHeading + paragraphOrdinal (the same "at least one" contract rewriteSelectorBranch enforces, minus `heading`:
// out of scope for this release, GH #233's own measured anchor omissions above still apply to it here).
const paragraphSelectorBranch = sel => (sel.fingerprint !== undefined || sel.text !== undefined
  || (sel.sectionHeading !== undefined && sel.paragraphOrdinal !== undefined));
// GH #320: delete_paragraph's `before` / `after` are the surviving-context proof (GH #234) -- meaningful, and therefore
// required, ONLY on the `text` branch: the resolver ignores them on a fingerprint / sectionHeading+paragraphOrdinal
// selector (field-contract.cjs refuses them there as "would be ignored beside" that branch), so requiring them
// unconditionally would make those two branches impossible to ever satisfy (required by this schema, then refused
// by field-contract for being present).
const usesTextAnchor = sel => sel.fingerprint === undefined && !(sel.sectionHeading !== undefined && sel.paragraphOrdinal !== undefined);
function deleteSelectorProblem(s) {
  if (!paragraphSelectorBranch(s.selector)) return 'selector must name fingerprint, text or sectionHeading + paragraphOrdinal';
  if (usesTextAnchor(s.selector) && (typeof s.selector.before !== 'string' || typeof s.selector.after !== 'string')) {
    return 'selector requires before and after (the surviving-context proof) when it names text';
  }
  return null;
}
// GH #233: the inserted text is ONE paragraph with something visible in it -- a blank text is refused by the planner anyway; a line break is
// NOT measured on the real editor (AddText of '\n' may split, drop or keep it), so it is refused here rather than guessed.
const insertTextProblem = s => (!paragraphSelectorBranch(s.selector) ? 'selector must name fingerprint, text or sectionHeading + paragraphOrdinal'
  : (!/\S/.test(s.text) ? 'text must contain a non-whitespace character'
  : (/[\r\n]/.test(s.text) ? 'text must be a single paragraph (no line break)' : null)));
const listTargetProblem = s => (/\S/.test(s.selector.text) ? null : 'selector.text must contain a non-whitespace character');
const moveSameParagraph = s => (s.selector.text === s.destinationSelector.text ? 'the moved paragraph and its destination are the same paragraph' : null);
// GH #232: a tab position and a border size are written on an integer grid -- twips (pos * 20) and eighth-points (size * 8), each
// ROUNDED by the adapter (formatting.cjs commandBody) -- and read back divided by the same factor, then compared within 0.01pt
// (formatting.cjs tabsEqual / borderSideEqual). A value that does not land on its grid (within that tolerance) would be written
// rounded, read back different, and end as a failed L1 AFTER the write was dispatched; refusing it here keeps it pre-dispatch.
// Tab positions must also be STRICTLY ASCENDING: tabsEqual compares index by index and whether the editor re-sorts or de-duplicates
// the list was NEVER measured, so the one order the read-back can prove regardless is sorted + unique.
const gridProblem = (v, factor, tolerancePt) => Math.abs(v * factor - Math.round(v * factor)) > tolerancePt * factor + 1e-9;
function formatGridProblem(format) {
  if (format.tabs !== undefined) {
    for (const [i, t] of format.tabs.entries()) {
      if (gridProblem(t.pos, 20, 0.01)) return `format.tabs[${i}].pos ${t.pos} is not on the 1/20-point (twip) grid the editor stores (it would be written rounded and read back different)`;
      if (i > 0 && !(t.pos > format.tabs[i - 1].pos)) return `format.tabs[${i}].pos must be strictly greater than the previous stop (ascending, no duplicates -- whether the editor re-orders the list is not measured)`;
    }
  }
  for (const k of ['borderTop', 'borderBottom', 'borderLeft', 'borderRight']) {
    if (format[k] !== undefined && gridProblem(format[k].size, 8, 0.01)) return `format.${k}.size ${format[k].size} is not on the 1/8-point grid the editor stores (it would be written rounded and read back different)`;
    // GH #314: space is NOT a grid (no tolerance makes sense) -- only 12 discrete point-values are
    // exactly reachable (the DS's own silent mm-rounding, formatting.cjs's own header comment); the
    // write side already translates through BORDER_SPACE_WRITE_INPUT, so anything outside this list
    // is refused here, enumerated, rather than silently landing on an unrequested value.
    if (format[k] !== undefined && format[k].space !== undefined && !BORDER_SPACE_POINTS.includes(format[k].space)) {
      return `format.${k}.space ${format[k].space} is not one of the only point-values the editor can store exactly: ${BORDER_SPACE_POINTS.join(', ')}`;
    }
  }
  return null;
}
// GH #264: the adapter's plan() (style-definition.cjs) refuses a blank name and an empty text / paragraph object; stated here pre-dispatch with the reason named, together with
// the float-safe grid guards (size 0.5 pt, indentLeft / spacingAfter 0.25 pt -- binary-exact, so the strict-equality L1 cannot disagree with the editor's rounding).
function styleProblem(s) {
  if (!/\S/.test(s.name)) return 'name must contain a non-whitespace character';
  if (s.basedOn !== undefined && !/\S/.test(s.basedOn)) return 'basedOn must contain a non-whitespace character';
  if (s.basedOn !== undefined && s.basedOn === s.name) return 'basedOn names the style itself';
  if (s.type === 'character' && s.paragraph !== undefined) return 'paragraph is not allowed on a character style (type character: text fields only)';
  for (const f of ['next', 'link']) if (s[f] !== undefined && !/\S/.test(s[f])) return `${f} must contain a non-whitespace character`;
  if (s.link !== undefined && s.link === s.name) return 'link names the style itself';
  if (s.text === undefined && s.paragraph === undefined && s.basedOn === undefined && s.next === undefined && s.link === undefined) return s.intent === 'define_style' ? 'define_style must name at least one of text, paragraph, basedOn' : 'modify_style must name at least one of text, paragraph, next, link';
  if (s.text !== undefined && Object.keys(s.text).length === 0) return 'text must name at least one of bold, size, color, italic, underline, strike, fontFamily, language';
  if (s.paragraph !== undefined && Object.keys(s.paragraph).length === 0) return 'paragraph must name at least one of align, indentLeft, spacingAfter, spacingBefore, indentRight, indentFirstLine, keepNext, keepLines, pageBreakBefore, lineSpacing, lineSpacingRule + lineHeight';
  if (s.text && s.text.fontFamily !== undefined && !/\S/.test(s.text.fontFamily)) return 'text.fontFamily must contain a non-whitespace character';
  if (s.text && s.text.size !== undefined && !Number.isInteger(s.text.size * 2)) return `text.size ${s.text.size} is not on the 0.5-point grid`;
  for (const k of ['indentLeft', 'spacingAfter', 'spacingBefore', 'indentRight', 'indentFirstLine']) {
    if (s.paragraph && s.paragraph[k] !== undefined && !Number.isInteger(s.paragraph[k] * 4)) return `paragraph.${k} ${s.paragraph[k]} is not on the 0.25-point grid`;
  }
  return null;
}
/** add_link / add_bookmark: the parent text and a matchText must carry something visible. */
const richProblem = s => (!s.selector.text.trim() ? 'selector.text must not be blank' : (s.matchText !== undefined && !s.matchText.trim() ? 'matchText must not be blank' : null));
// GH #466 U1-G9: the optional part scope of set_image_size / set_image_position (the planner repeats the checks and is the authority)
const imagePartConstraint = s => {
  const sel = s.selector || {};
  if (sel.part === undefined) return sel.section !== undefined || sel.kind !== undefined ? 'selector.section / selector.kind need selector.part' : null;
  if (sel.part === 'body') return sel.section !== undefined || sel.kind !== undefined ? "selector.part 'body' takes no section / kind" : null;
  return sel.section === undefined ? `selector.part '${sel.part}' requires selector.section (0-based)` : null;
};
// GH #466 U1-G2: resize_shape / resize_chart take the size in exactly ONE unit (mm pair OR EMU pair), never both and never a half pair (the planner repeats the range checks)
const sizeUnitConstraint = s => {
  const mm = ['widthMm', 'heightMm'].filter(k => s[k] !== undefined); const emu = ['widthEmu', 'heightEmu'].filter(k => s[k] !== undefined);
  if (mm.length && emu.length) return `the size takes ONE unit -- widthMm + heightMm OR widthEmu + heightEmu, not both (got ${[...mm, ...emu].join(', ')})`;
  if (mm.length === 2 || emu.length === 2) return null;
  return 'the size needs both widthMm + heightMm OR both widthEmu + heightEmu';
};
const DOCX_CONSTRAINTS_ALL = Object.freeze({
  rewrite_paragraph: s => (!rewriteSelectorBranch(s.selector) ? 'selector must name fingerprint, heading, text, sectionHeading + paragraphOrdinal or emptyDocument'
    : (s.expectedPreservation !== undefined && Object.keys(s.expectedPreservation).length === 0 ? 'expectedPreservation must name at least one property' : null)),
  insert_paragraph_before: insertTextProblem,
  insert_paragraph_after: insertTextProblem,
  delete_paragraph: deleteSelectorProblem,
  move_paragraph_before: moveSameParagraph,
  move_paragraph_after: moveSameParagraph,
  apply_list: listTargetProblem,
  set_list_level: listTargetProblem,
  indent_list_item: listTargetProblem,
  outdent_list_item: listTargetProblem,
  remove_list: listTargetProblem,
  // the planner (table.cjs plan(), run on the step alone right after this) is the authority: a blank / tab / line-break text, a text equal to the cell
  // text, a tableAnchor equal to the old or the new text -- each REFUSED_SHAPE with its own detail (measured, docs/GH249-...)
  replace_table_cell: () => null,
  format_text: s => (!rewriteSelectorBranch(s.selector) ? 'selector must name fingerprint, heading, text or sectionHeading + paragraphOrdinal'
    : (Object.keys(s.format).length === 0 ? 'format must name at least one property'
      : (s.fontCheck !== undefined && ['fontFamily', 'fontSize', 'bold', 'italic'].every(k => s.format[k] === undefined) ? 'fontCheck needs at least one of format.fontFamily, fontSize, bold, italic to check' : formatGridProblem(s.format)))),
  // the planner (table-row.cjs plan()) is the authority: an anchor equal to the target cell's text, a terminalRowCount below 2 -- REFUSED_SHAPE with its own detail
  insert_table_row_before: () => null,
  insert_table_row_after: () => null,
  // the planner (table-row.cjs plan()) is the authority: an anchor equal to the target cell's text, a terminalRowCount below 1 -- REFUSED_SHAPE with its own detail
  delete_table_row: () => null,
  // the planner (table-column.cjs plan()) is the authority: an anchor equal to the target cell's text, a terminalColumnCount below 2 -- REFUSED_SHAPE with its own detail
  insert_table_column_before: () => null,
  insert_table_column_after: () => null,
  // the planner (table-column.cjs plan()) is the authority: an anchor equal to the target cell's text, a terminalColumnCount below 1 -- REFUSED_SHAPE with its own detail
  delete_table_column: () => null,
  // the planner (table-merge-split.cjs plan()) is the authority: equal corners, an anchor equal to a corner or to the merged text, a merged text equal to a corner, rows * cols < 2 -- REFUSED_SHAPE with its own detail
  merge_table_cells: () => null,
  // the planner (table-merge-split.cjs plan()) is the authority: a 1 x 1 split, an anchor equal to the target -- REFUSED_SHAPE with its own detail
  split_table_cell: () => null,
  // the planner (table-format.cjs plan()) is the authority for the rest; the style NAME is resolved against the document's table-style list at execution (table-style-not-found / -ambiguous / -list-unobservable).
  // A BLANK tableAnchor is refused here: the planner would carry it as '' (not as "no anchor") and the table scope would then match any table that holds an EMPTY cell.
  // At least one axis must be named (the adapter's plan() refuses the same case; stated here so the refusal is pre-dispatch with the reason named); an empty borders object names no edge.
  format_table: s => {
    const a = s.table && s.table.tableCell && s.table.tableCell.tableAnchor;
    if (typeof a === 'string' && a.trim() === '') return 'a tableAnchor must be a non-empty cell text (a blank one would name any table that has an empty cell)';
    if (['borders', 'shading', 'cellMargins', 'indent', 'width', 'style', 'alignment', 'cellSpacingTwips'].every(k => s[k] === undefined)) return 'format_table must name at least one of borders, shading, cellMargins, indent, width, style, alignment, cellSpacingTwips';
    return s.borders !== undefined && Object.keys(s.borders).length === 0 ? 'borders must name at least one edge' : null;
  },
  // GH #451 U2: the planner (families/table-cell-format.cjs plan()) is the authority for the rest. A BLANK tableAnchor is refused here for the reason format_table gives; at least one field must be named.
  format_table_cell: s => {
    const a = s.selector && s.selector.tableCell && s.selector.tableCell.tableAnchor;
    if (typeof a === 'string' && a.trim() === '') return 'a tableAnchor must be a non-empty cell text (a blank one would name any table that has an empty cell)';
    if (['borders', 'shading', 'margins', 'verticalAlign'].every(k => s[k] === undefined)) return 'format_table_cell must name at least one of borders, shading, margins, verticalAlign';
    return s.borders !== undefined && Object.keys(s.borders).length === 0 ? 'borders must name at least one edge' : null;
  },
  // GH #417 U1: the planner (families/table-cell-text-format.cjs plan()) is the authority for the rest. A BLANK tableAnchor is refused here for the reason format_table_cell gives; at least one format property.
  format_table_cell_text: s => {
    const a = s.selector && s.selector.tableCell && s.selector.tableCell.tableAnchor;
    if (typeof a === 'string' && a.trim() === '') return 'a tableAnchor must be a non-empty cell text (a blank one would name any table that has an empty cell)';
    return s.format && Object.keys(s.format).length === 0 ? 'format must name at least one property' : null;
  },
  // GH #450 U2: the planner (families/table-dimensions.cjs plan()) is the authority for the rest (duplicate rows, bounds). A BLANK tableAnchor is refused here for the reason format_table gives; at least one field must be named.
  set_table_dimensions: s => {
    const a = s.table && s.table.tableCell && s.table.tableCell.tableAnchor;
    if (typeof a === 'string' && a.trim() === '') return 'a tableAnchor must be a non-empty cell text (a blank one would name any table that has an empty cell)';
    if (['rowHeights', 'columnWidths', 'layout', 'rowFlags'].every(k => s[k] === undefined)) return 'set_table_dimensions must name at least one of rowHeights, columnWidths, layout, rowFlags';
    return null;
  },
  define_style: s => styleProblem(s),
  modify_style: s => styleProblem(s),
  add_link: s => richProblem(s),
  add_bookmark: s => richProblem(s),
  set_numbering: s => (!s.selector.text.trim() ? 'selector.text must not be blank' : (s.code === undefined && s.custom === undefined && s.start === undefined && s.suffix === undefined ? 'set_numbering must name at least one of code, custom, start, suffix' : (s.code !== undefined && s.custom !== undefined ? 'set_numbering code and custom are mutually exclusive' : null))),
  set_list_type: listTargetProblem,
  // GH #262/#263: same "at least one field" discipline as format_text above -- page-setup.cjs's own
  // plan() requires at least one of its FOUR fields; this mirrors that rule now that the schema exposes
  // all four.
  set_page_setup: s => {
    if (s.size === undefined && s.margins === undefined && s.columns === undefined && s.startPageNumber === undefined && s.type === undefined && s.headerDistance === undefined && s.footerDistance === undefined && s.pageNumbering === undefined)
      return 'set_page_setup requires at least one of size, margins, columns, startPageNumber, type, headerDistance, footerDistance, pageNumbering';
    // GH #424 WRITE: continueFromPrevious and startPageNumber both write the section's <w:pgNumType w:start> attribute with opposite intent -- refused together here too (the schema layer cannot express a cross-field exclusion; page-setup.cjs's own plan() carries the SAME check for the adapter path).
    if (s.pageNumbering && s.pageNumbering.continueFromPrevious === true && s.startPageNumber !== undefined) return 'set_page_setup pageNumbering.continueFromPrevious and startPageNumber both write the section\'s <w:pgNumType w:start> attribute -- one clears it, the other sets a literal value; request only one';
    return null;
  },
  // GH #259: the planner (header-footer.cjs plan(), run on the step alone right after this) is the
  // authority for the tab/line-break shape check (measured, docs/GH259-DOCX-EDIT-HEADER-COMMON-DECISION.md)
  // -- same discipline as replace_table_cell above. GH #316: the same planner is also the authority
  // for `format`'s accepted-key subset and its validation (normalizeWanted, reused from formatting.cjs).
  edit_header: () => null,
  // GH #260: same discipline, mirrored onto footer.
  edit_footer: () => null,
  // GH #267 B: a non-blank target, and ONE paragraph of non-blank note text (a line break in AddText is not measured on the real editor, as insertTextProblem).
  add_footnote: s => listTargetProblem(s) || insertTextProblem(s),
  add_endnote: s => listTargetProblem(s) || insertTextProblem(s),
  // GH #268d: the planner (image.cjs plan(), run on the step alone right after this) is the
  // authority for the selector-shape (exactly one of index/paragraph) and the wrap-value (NEM-MÉRT
  // values refused) checks -- same discipline as replace_table_cell/edit_header above.
  set_image_size: imagePartConstraint,
  set_image_wrap: () => null,
  set_image_position: imagePartConstraint,
  set_image_wrap_distances: () => null,
  set_shape_wrap_distances: () => null,
  // GH #269e: a blank text / author / matchText would identify (or write) nothing visible; the planners (comments.cjs, comment-write.cjs plan(), run on the step alone right after
  // this) stay the authority for the rest (an unknown key inside `target` is the schema's job, a malformed target object the planner's).
  resolve_comment: s => (!s.text.trim() ? 'text must not be blank' : (!s.author.trim() ? 'author must not be blank' : null)),
  reply_comment: s => (!s.text.trim() ? 'text must not be blank' : (!s.target.text.trim() ? 'target.text must not be blank' : (!s.target.author.trim() ? 'target.author must not be blank' : null))),
  add_comment_on_match: s => (!s.matchText.trim() ? 'matchText must not be blank' : (!s.text.trim() ? 'text must not be blank' : null)),
  // GH #376: the planner (comments.cjs plan(), run on the step alone right after this) stays the authority for the rest (the ownership check, which needs the LIVE document, cannot run here).
  edit_comment: s => (!s.text.trim() ? 'text must not be blank' : (!s.author.trim() ? 'author must not be blank' : (!s.newText.trim() ? 'newText must not be blank' : null))),
  delete_comment: s => (!s.text.trim() ? 'text must not be blank' : (!s.author.trim() ? 'author must not be blank' : null)),
  // GH #308: the planner (table-insert.cjs plan(), run on the step alone right after this) is the
  // authority for the blank-anchor and the cells-exact-size-match checks -- same discipline as
  // replace_table_cell/edit_header above.
  insert_table: () => null,
  // GH #313: the planner (section-break-insert.cjs plan(), run on the step alone right after
  // this) is the authority for the blank-anchor check; the schema's enum already refuses an
  // unmeasured type -- same discipline as insert_table above.
  insert_section_break: () => null,
  // GH #306: the planner (image-insert.cjs plan(), run on the step alone right after this) is the
  // authority for the blank-anchor check; the schema's pattern/enum already refuse a malformed
  // source and an unmeasured position -- same discipline as insert_table/insert_section_break above.
  insert_image: () => null,
  insert_paragraphs: () => null,
  // GH #309: the planner (shape-insert.cjs plan(), run on the step alone right after this) is the authority for the blank-anchor / text checks; the schema already refuses an unmeasured preset,
  // a non-integer size and a malformed colour -- same discipline as insert_image above.
  insert_shape: () => null,
  // GH #323: the planner (chart-insert.cjs plan()) is the authority for the blank-anchor, one-value-per-category, single-series and unique-name checks; the schema already refuses an
  // unmeasured type, a non-integer size and a non-number value -- same discipline as insert_shape above.
  insert_chart: () => null,
  // GH #296: the planner (image.cjs plan()) is the authority for the index/paragraph XOR and the widthEmu+heightEmu pairing; the schema already refuses a malformed part and a non-data: source.
  delete_image: () => null,
  replace_image: () => null,
  // Notes edit/delete (routed + coded, UNRELEASED -- NEW_INTENTS capabilities.cjs; a dedicated LIVE
  // probe, two rounds): edit_footnote / edit_endnote / delete_footnote / delete_endnote. The planner
  // (notes.cjs plan(), run on the step alone right after this) is the authority for the rest (the
  // identification, the reference-map precondition and the chain check all need the LIVE document,
  // which cannot run here). GH #482 (U3, LANDED): `newText`/`newLines` is now an exactly-one-of pair
  // (the SAME mutual-exclusion the planner already enforces) -- this cheap pre-check moved fully
  // into the planner too, `() => null` here, same discipline as edit_header/edit_footer above
  // (a `.trim()` on the ABSENT side of the pair would throw, not refuse).
  edit_footnote: () => null,
  edit_endnote: () => null,
  delete_footnote: s => (!s.text.trim() ? 'text must not be blank' : null),
  delete_endnote: s => (!s.text.trim() ? 'text must not be blank' : null),
  // the planner (families/rich.cjs plan()) is the authority: the reserved-`_` and BOOKMARK_NAME-shape refusals -- REFUSED_SHAPE with its own detail
  remove_bookmark: () => null,
  // GH #380 (routed + coded, UNRELEASED): the planner (families/shape-edit.cjs / chart-edit.cjs plan(),
  // run on the step alone right after this) is the authority for the chain-walk resolution and the
  // ordinal-ambiguity refusals -- both need the LIVE document, which cannot run here.
  resize_shape: sizeUnitConstraint,
  set_shape_fill: s => ((s.fill === undefined) === (s.gradient === undefined) ? 'exactly one of fill / gradient is required' : null),
  set_shape_corner_radius: () => null,
  // GH #443 U2: stroke is required UNLESS headEnd/tailEnd is given; widthEmu/dash/opacity only ever ride the colour-rewrite, so they need stroke too -- the family's own plan() (shape-edit.cjs) enforces the SAME two rules, stated here so the refusal is pre-dispatch with the reason named
  set_shape_line: s => (s.stroke === undefined && s.headEnd === undefined && s.tailEnd === undefined ? 'set_shape_line needs stroke, or headEnd / tailEnd'
    : (s.stroke === undefined && (s.widthEmu !== undefined || s.dash !== undefined || s.opacity !== undefined) ? 'set_shape_line widthEmu/dash/opacity need stroke too (a headEnd/tailEnd-only call does not touch them)' : null)),
  set_shape_position: () => null,
  // GH #466 U1-G3: at least one of wrap / horizontal / vertical (the chart-position planner is the authority for the rest)
  set_chart_position: s => (['wrap', 'horizontal', 'vertical'].every(k => s[k] === undefined) ? 'set_chart_position must name at least one of wrap, horizontal, vertical' : null),
  // GH #466 U1-G4: at least one of wrap / horizontal / vertical / size (the group-position planner is the authority for the rest)
  set_group_position: s => (['wrap', 'horizontal', 'vertical', 'size'].every(k => s[k] === undefined) ? 'set_group_position must name at least one of wrap, horizontal, vertical, size' : null),
  set_textbox_text: () => null,
  set_textbox_layout: s => (s.insetsEmu === undefined && s.verticalAlign === undefined && s.autofit === undefined ? 'at least one of insetsEmu / verticalAlign / autofit is required' : null),
  delete_shape: () => null,
  resize_chart: sizeUnitConstraint,
  delete_chart: () => null,
  insert_page_break: () => null, // families/page-break-insert.cjs plan() is the authority (exactly { afterParagraph }, no extra field)
  group_drawings: () => null, // families/drawing-group.cjs plan() is the authority (>=2 members, duplicates, extra keys)
  ungroup_drawing: () => null,
  set_chart_data: () => null, // families/chart-data.cjs plan() is the authority (length / index / resize refusals, at-least-one part)
  format_chart: () => null, // families/chart-format.cjs plan() is the authority (the named refusals of chart data / scale / type / chart-level labels, at-least-one part, series index range)
  // the planner (families/hyperlink-remove.cjs plan()) is the authority for the rest -- a blank
  // selector.text / matchText is schema-level ({minLength:1} via SEL_TEXT), so nothing is left here.
  remove_link: () => null,
  // GH #382 U4: the planner (families/section-break-remove.cjs plan()) is the authority for the
  // of>=2 / index<=of-2 bound -- the schema's own PAGE_SETUP_SECTION only checks the shape (two
  // non-negative integers), same discipline insert_table/insert_section_break defer to the planner.
  remove_section_break: () => null,
  // GH #470: the planner (families/track-changes-accept.cjs plan()) is the authority for the
  // rest -- exactly-one-of-identifier/stableKey is already schema-level (the anyOf above), a
  // blank value either way is already minLength:1, so nothing is left here. RELEASED (GH #480
  // U4b kor6, see the schema entry above): releasedOnly() below now KEEPS this entry.
  accept_change: () => null,
  // GH #471: the SAME family/planner, same reasoning, same RELEASED status.
  reject_change: () => null,
  // GH #472: the planner (families/track-changes-accept-all.cjs plan()) is the authority for the
  // rest -- expectedCount's own non-negative-integer bound is already schema-level (minimum: 0),
  // nothing left here. RELEASED (see the schema entry above): releasedOnly() below now KEEPS
  // this entry.
  accept_all_changes: () => null,
  // GH #473: the SAME planner/family, same reasoning, same RELEASED status.
  reject_all_changes: () => null,
  // GH #474: the planner (families/track-insert.cjs plan()) is the authority for the rest --
  // selector.text/insertText's own non-empty-string bounds are already schema-level (minLength:
  // 1), nothing left here. RELEASED (see the schema entry above): releasedOnly() below now
  // KEEPS this entry.
  insert_text_tracked: () => null,
  // GH #475: the SAME planner/family reasoning as insert_text_tracked -- selector.text/
  // deleteText's own non-empty-string bounds are already schema-level. RELEASED.
  delete_text_tracked: () => null,
  // GH #476: the SAME planner/family reasoning -- selector.text/findText/replaceText's own
  // non-empty-string bounds are already schema-level; the planner (families/track-replace.cjs
  // plan()) is the authority for findText !== replaceText, a cross-field check schema-level
  // minLength cannot express. RELEASED.
  replace_text_tracked: () => null,
  // GH #490: the schema's own minLength:1 on find/replace already refuses an empty string; the
  // planner (families/replace-text.cjs plan()) is the authority for find !== replace and for
  // occurrence's own shape, cross-field checks schema-level minLength/anyOf cannot fully express.
  replace_text: () => null,
  // GH #423 U1: the schema's own required/anyOf already refuses a missing or double target; the family's plan() (families/cross-reference-insert.cjs) is the authority.
  insert_cross_reference: () => null,
  // GH #429: the schema's own minLength:1 on each field already refuses an empty string; the
  // one thing schema-level bounds cannot express is the cross-field "at least one of" rule --
  // the family's own plan() (families/core-properties.cjs) enforces it too, but this fails it
  // one step earlier, before dispatch, same discipline as set_page_setup above.
  set_core_properties: s => (s.title === undefined && s.subject === undefined && s.keywords === undefined
    ? 'set_core_properties requires at least one of title, subject, keywords' : null),
  // GH #421: the schema's own `required` already covers selector.tag and value; the ONE thing
  // schema-level bounds cannot express is the date-shape check on a string value (a plain
  // JSON-schema pattern would also need to apply to the boolean branch, which anyOf does not let
  // us express per-branch here) -- the family's own plan() (families/content-control-value.cjs)
  // is the authority for that, same discipline as replace_text_tracked above.
  set_content_control_value: () => null,
  // GH #430 (parent #370): UNCONDITIONAL refusal, in the validator, pre-dispatch, zero session/write
  // -- there is no `families/note-numbering.cjs` and this intent is never registered with the
  // adapter; this constraint is the ONLY authority, and it never returns null. GH #412 LIVE
  // GH #481 U2: the planner (families/note-numbering-write.cjs plan()) is the authority -- scope/
  // kind required, sectionIndex required only for scope 'section', numFmt/numRestart against their
  // measured/supported value sets, pos against the kind-scoped value set -- each REFUSED_SHAPE with
  // its own detail. (Through GH #430, this intent was refused unconditionally here -- GH #412 LIVE
  // CONFIRMED zero public setter -- until GH #481 U1-U1d measured an INTERNAL write path and U2
  // wired it through the word /10 Bridge; see capabilities.cjs's own entry for the full history.)
  set_note_numbering: () => null,
  // GH #488 U2 (parent #370/#426): the planner (families/image-alt-text-write.cjs plan()) is the
  // sole authority -- at least one of alt/title required, each a string, image a non-negative
  // integer, and the field-unsupported check on any other key.
  set_image_alt_text: () => null,
  // GH #422 v10: no fields beyond intent/id -- the planner (families/table-of-contents.cjs plan())
  // is the sole authority (toc-not-identifiable, the field-unsupported check on any OTHER key).
  update_table_of_contents: () => null,
  // GH #447 U2: the planner (families/z-order.cjs plan()) is the sole authority -- kind/to
  // membership, the per-kind selector shape (image's own paragraph/ordinal XOR vs index, or the
  // shape chain's afterParagraph/ordinal), and the field-unsupported check on any other key; the
  // schema already refuses an unmeasured kind/to value and a selector naming neither shape.
  set_z_order: () => null,
});
const DOCX_CONSTRAINTS = releasedOnly(DOCX_CONSTRAINTS_ALL, 'DOCX_CONSTRAINTS');
const INSERT_INTENTS = Object.freeze(['insert_paragraph_before', 'insert_paragraph_after']);
/** A delete_paragraph / move_paragraph_* / list / replace_table_cell / insert_table_row_* / delete_table_row / insert_table_column_* / delete_table_column / merge_table_cells / split_table_cell / format_table task is that ONE step. Its proof is a property of the FINAL document (a delete: the named
 * neighbours adjacent; a move: the moved paragraph directly on its side of the destination; a list step: the item's type and level, on a
 * numbering whose levels other items share), so any other step in the task can move what it names: measured -- a delete whose neighbours a
 * later insert separates, two moves onto the same destination, a destination moved by a later step are each APPLIED and saved, then the task
 * reports ok:false; and a list step the adapter CANNOT prove (a set_list_type that would re-template a level another item sits on) is
 * refused as uncertain on its own, but next to a verified step the save of that verified step carries the unproven change with it.
 * Several such changes are several calls, each of them retryable on its own.
 * GH #392: `apply_list` is the ONE exception, scoped by `allApplyListSameTypeLevel` below -- several
 * apply_list steps, same type+level, grow ONE list (deliberately, not "any other step can move what
 * it names" above, which stays true for every OTHER member of this set, and for apply_list mixed
 * with any OTHER intent or a different type/level). */
const SOLO_INTENTS = Object.freeze(['delete_paragraph', 'move_paragraph_before', 'move_paragraph_after', 'apply_list', 'set_list_level', 'set_list_type', 'remove_list', 'replace_table_cell', 'insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell', 'format_table', 'define_style', 'modify_style', 'add_link', 'add_bookmark', 'set_numbering']);
const LIST_ANCHORS = Object.freeze(['apply_list', 'set_list_level']);
const LIST_RELATIVES = Object.freeze(['indent_list_item', 'outdent_list_item']);
/** The one released multi-step list shape: [absolute anchor, relative step] on the SAME text. null = not that shape. */
const anchorThenRelative = steps => (steps.length === 2 && LIST_ANCHORS.includes(steps[0].intent) && LIST_RELATIVES.includes(steps[1].intent)
  && steps[0].selector.text === steps[1].selector.text ? { anchor: steps[0], relative: steps[1] } : null);
// GH #392: the SECOND released multi-step list shape -- several apply_list steps, all the SAME
// type and level, grow ONE list across their paragraphs (families/list.cjs's own annotateTask
// continuation + adapter.cjs's preflightDecisive, which refuses the WHOLE task, 0 dispatch, if the
// named paragraphs turn out not to be adjacent -- a fact only the live document can prove, so it is
// NOT checked here). This check is purely SHAPE: same intent, same type/level; nothing about this
// task's steps can tell whether the text is a batch, GH #391 U4's own "no batch form" case still
// applies to a single-step attempt with an array -- that refusal is unaffected, it never reaches here.
const allApplyListSameTypeLevel = steps => steps.every(s => s.intent === 'apply_list')
  && steps.every(s => s.type === steps[0].type && (s.level === undefined ? 0 : s.level) === (steps[0].level === undefined ? 0 : steps[0].level));
function deleteNotAlone(steps) {
  const rel = steps.findIndex(s => LIST_RELATIVES.includes(s.intent));
  if (rel >= 0) {
    const pair = anchorThenRelative(steps);
    if (!pair) return `step ${rel}: ${steps[rel].intent} needs an absolute anchor -- its task must be exactly [apply_list | set_list_level, ${steps[rel].intent}] on the SAME text (a standalone relative step has no provable terminal level)`;
    const level = pair.anchor.level === undefined ? 0 : pair.anchor.level;
    return pair.relative.intent === 'indent_list_item' && level >= 8 ? 'step 1: indent_list_item beyond level 8 (the anchor already puts the item on level 8)' : null;
  }
  if (steps.length > 1 && allApplyListSameTypeLevel(steps)) return null; // GH #392
  const i = steps.findIndex(s => SOLO_INTENTS.includes(s.intent));
  return i >= 0 && steps.length > 1 ? `step ${i}: ${steps[i].intent} must be the only step of its task (its proof is the final position, which any other step can change)` : null;
}
/** Two inserts on the same anchor and the SAME side in one task: the second pushes the first off its anchor, so the first's whole-task
 * adjacency check fails AFTER both were applied and saved (measured: ok:false over a persisted change). Refused pre-dispatch. */
function duplicateInsertSlot(steps) {
  const seen = new Set();
  for (const [i, s] of steps.entries()) {
    if (!INSERT_INTENTS.includes(s.intent)) continue;
    const slot = `${s.intent}\u0000${s.selector.text}`;
    if (seen.has(slot)) return `step ${i}: ${s.intent} on the same anchor as an earlier step -- the earlier insert would no longer sit directly on its anchor`;
    seen.add(slot);
  }
  return null;
}

/** The MCP inputSchema shape -- an intentionally UNSATISFIABLE `oneOf: []` while the allowlist is empty
 * (no step can ever validate against it); this tool is not registered on the MCP surface in this unit
 * (decision 3), so no caller ever sees this schema yet -- it exists for the same reason the xlsx one does:
 * a single source of truth for `createDocxWriteTool`'s `description`/`inputSchema`.
 * GH #76 MODEL 1 DOCX port (owner decision "A", the owner channel, 2026-10-19): `verifyStoredContent` is the
 * SAME field, SAME description shape as write-tools.cjs's own `inputSchema()` -- one source of truth for the
 * flag's wire shape, two tools. */
function inputSchema() {
  return {
    type: 'object',
    properties: {
      fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of the target DOCX file' },
      task: { type: 'object', properties: { id: ID, steps: { type: 'array', minItems: 1, maxItems: MAX_STEPS,
        items: { oneOf: DOCX_WRITE_ALLOWLIST.map(i => DOCX_STEP_SCHEMAS[i]) } },
        verifyStoredContent: { type: 'boolean', description: 'after a confirmed save, verify the stored content via a fresh, independent read before returning (default false; adds ~11-13.5s)' } },
        required: ['steps'], additionalProperties: false },
    },
    required: ['fileId', 'task'],
    additionalProperties: false,
  };
}

/** GH #266: the product add_link carries `href`; the adapter's field is `url` (see the LINK_URL comment). GH #248: set_numbering gets the refuse-shared policy. Every other step passes through untouched. */
const toAdapterStep = s0 => {
  const { fontCheck, ...s } = s0; // GH #458 U1b: fontCheck is the product's own post-save check, never an adapter field
  if (s.intent === 'set_numbering' || s.intent === 'set_list_type') return { ...s, sharedDefinition: 'refuse' }; // GH #248 / #236b: the product never writes a definition other items sit on
  if (s.intent !== 'add_link' || s.href === undefined) return s;
  const { href, ...rest } = s;
  return { ...rest, url: href };
};

// ---- preflight: whole-task validation before any dispatch (the docx mirror of validateWriteRequest) -----

/**
 * validateDocxWriteRequest(args) -> { ok:true, fileId, task } | refusal (never throws). Structurally
 * identical to write-tools.cjs's validateWriteRequest: TASK_SCHEMA_KEYS is shared, now UNFILTERED (GH #76
 * MODEL 1 DOCX port, owner decision "A", the owner channel, 2026-10-19) -- `verifyStoredContent` is a
 * recognised docx task field, the SAME boolean-type check write-tools.cjs's own validateWriteRequest uses.
 */
function validateDocxWriteRequest(args) {
  // the shared envelope; this tool checks task.verifyStoredContent BEFORE task.id (the XLSX tool after it)
  const envelope = checkWriteEnvelope(args, { verifyStoredContentFirst: true });
  if (envelope.refusal) return envelope.refusal;
  const { task } = envelope;
  for (const [i, s] of task.steps.entries()) {
    const notObject = stepObjectRefusal(s, i);
    if (notObject) return notObject;
    const cls = docxIntentRefusal(s.intent, i);
    if (cls) return cls;
    // unreachable while DOCX_WRITE_ALLOWLIST is empty (docxIntentRefusal above always refuses first) --
    // guarded anyway so a future child-issue that forgets to add a DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS
    // entry alongside its allowlist addition fails loudly in its own tests, not here with a TypeError.
    if (s.intent === 'format_text') { const fr = FONT_PLAN.refuseFontRequest(s.format); if (fr) return refuse(fr.code, `step ${i}: format_text -- ${fr.reason}`, { stepIndex: i, intent: s.intent }); }
    const schema = DOCX_STEP_SCHEMAS[s.intent];
    if (schema) { const schemaRefusal = stepSchemaRefusal(schema, s, i); if (schemaRefusal) return schemaRefusal; }
    const constraintFn = DOCX_CONSTRAINTS[s.intent];
    const shapeRefusal = stepShapeRefusal(s, i, constraintFn ? constraintFn(s) : null);
    if (shapeRefusal) return shapeRefusal;
    // the canonical planner on the step ALONE (pure) -- the same discipline write-tools.cjs's
    // validateWriteRequest uses for xlsx; unreachable today for the same reason as above.
    const planRefusal = stepPlanRefusal(s, i, docxAdapter.planOperations({ steps: [toAdapterStep(s)] }));
    if (planRefusal) return planRefusal;
  }
  const lone = deleteNotAlone(task.steps);
  if (lone) return refuse('REFUSED_SHAPE', lone);
  const slot = duplicateInsertSlot(task.steps);
  if (slot) return refuse('REFUSED_SHAPE', slot);
  // the canonical planner, pre-dispatch (pure: no session) -- the same call the executor makes in-session
  const adapterTask = { ...task, steps: task.steps.map(toAdapterStep) };
  const planned = docxAdapter.planOperations(adapterTask);
  const composition = taskPlanRefusal(planned);
  if (composition) return composition;
  const fontChecks = task.steps.map((st, i) => ({ st, i })).filter(({ st }) => st.intent === 'format_text' && st.fontCheck === 'render')
    .map(({ st, i }) => ({ stepIndex: i, id: st.id || `s${i}`, selector: st.selector, ...(st.matchText !== undefined ? { matchText: st.matchText } : {}), format: st.format }));
  return Object.freeze({ ok: true, fileId: args.fileId, task: toExecutorTask(adapterTask), plannedOperations: planned.operations.length, ...(fontChecks.length ? { fontCheckSteps: Object.freeze(fontChecks) } : {}) });
}

module.exports = {
  DOCX_CONSTRAINTS, DOCX_CONSTRAINTS_ALL, DOCX_STEP_SCHEMAS, DOCX_STEP_SCHEMAS_ALL, docxIntentRefusal, docxRoutedIntents, inputSchema, validateDocxWriteRequest,
};
