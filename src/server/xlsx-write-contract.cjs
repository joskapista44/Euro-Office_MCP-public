'use strict';

/**
 * R3b U5 -- the XLSX WRITE contract of `xlsx_execute_task`: the step schemas (the SAME objects validate and are
 * published as inputSchema), the supported-shape constraints, the composition rules, the intent classes and
 * validateWriteRequest / inputSchema. Moved verbatim from write-tools.cjs (which re-exports every name with the
 * same identity and keeps the execution); the one change is that the DOCX intent catalogue is loaded lazily,
 * only by the cross-format refusal.
 */

const { xlsxAdapter } = require('../adapters/xlsx/adapter.cjs');
const { parseRange, colNum } = require('../adapters/xlsx/a1.cjs');
const { bareNameProblem, sheetNameProblem } = require('../adapters/xlsx/sheet-name.cjs');
const { MAX_STEPS, ID, WS_NON_C0, LINK_URL_PATTERN, refuse, FILE_ID, toExecutorTask, checkWriteEnvelope, stepObjectRefusal, stepSchemaRefusal, stepShapeRefusal, stepPlanRefusal, taskPlanRefusal } = require('./write-contract.cjs');
const { classifyIntent } = require('./write-intent.cjs');
const { XLSX_WRITE_ALLOWLIST } = require('./xlsx-write-allowlist.cjs');

// X-N01 (owner decision: number format is a CAPABILITY, value and number format are separate semantics):
// format_range is released with its PUBLIC numberFormat key ONLY (SetNumberFormat / GetNumberFormat, W4a); every other
// format key stays behind the temporary direct-internal boundary B05-WRITE and is refused before dispatch, named.
// GitHub #81 (owner request via the owner channel, NAD A80:F87): + border, modes 'cells' / 'outline' / 'inside' /
// 'all' with the four originally measured styles (W4c) -- PUBLIC SetBorders writes, the read is the W4c-gated cell
// reader (format.cjs). 'remove' / the diagonals stay out (not requested); a border step carries no other
// format key (CONSTRAINTS.format_range: exactly one of numberFormat / border).
// GitHub #88 (owner: the cell background color blocks the work, release it first): + fill '#RRGGBB' -- the PUBLIC
// SetFillColor write, read back on the public fill reader (format.cjs, X-F08 measured). fill 'none' (owner request:
// cell colour REMOVAL must also work) -- the ClearFormats + explicit-restore composite (format-fill-clear.cjs,
// X-F08, m7-s15-probe4 LIVE-accepted) -- is released too: same key, same schema pattern, same one-format-key-per-step
// rule. Three refusal classes stay as format-fill-clear.cjs's own module comment already documents: an unobservable
// kept axis, a diagonal border on the target, and a target whose border side faces a readable neighbour (that third
// class is UNMEASURED on this product surface -- whether the restore's SetBorders() disturbs the shared edge is a
// separate, follow-up measurement, not assumed here either way).
// GitHub #89 (owner request via the owner channel, paired with #88): + font, a nested object { color?, bold?,
// italic? }, at least one key -- PUBLIC SetFontColor / SetBold / SetItalic (X-F01/X-F02/X-F03, all CLOSED_PROVEN:
// bold/italic/color are measured on every cell shape the family supports, including a formula cell, no font axis
// is refused any more). name / size: released by L-02/1 (see FORMAT_FONT); font.bold / font.italic accept true or
// false (false targets the SAME already-measured internal cell reader the canonical planner already consumes for
// the true-case drift check, X-F01/S07 -- a new consumer, not a new dependency).
// GitHub #93 (owner request via the owner channel, a NAD F80:F84 centering case): + align, a nested object
// { horizontal?, vertical? } -- PUBLIC SetAlignHorizontal / SetAlignVertical, read through the SAME range.
// appearance.read/v1 bridge capability border already uses (B04 cutover). horizontal: left/center/right/justify;
// vertical: bottom/center/distributed/justify/top (format-maps.cjs H/V, every key the canonical planner's own
// alignExpectation already accepts). rotation / readingOrder / indent / shrink: released by L-03/2 (see FORMAT_ALIGN).
// L-01 (owner GO 2026-10-14, inventory row L-01): + wrap, a boolean -- the PUBLIC SetWrap write, read back on the public GetWrapText reader
// (format.cjs wrap axis, W4a; the family already planned, wrote and verified it, only this product schema held it back).
// true / false are both released; a non-boolean is a schema refusal (REFUSED_SHAPE); a wrap step carries no other format key.
const FORMAT_RANGE_RELEASED_KEYS = Object.freeze(['numberFormat', 'border', 'fill', 'font', 'align', 'wrap']);
// The temporary direct-internal boundaries (M10 legacy set, M11.5 migrates them): refused by name, never routed here.
// GH #138 U4 (2026-10-17): the 8 print.cjs B10 entries REMOVED -- M11.5b.4 already migrated the family's write
// path to the DS Bridge WRITE sheet.printSettings.write/v1 (/7+, print.cjs's own header comment), the SAME
// migration that let set_page_layout (GH #138 U3) drop out of this object before it. The census row these 8
// still carry (docs/evidence/m11-4a0/census.json, TEMPORARY_BOUNDARY/B10) predates that migration and is stale
// for the SAME reason set_page_layout's was -- see test/acceptance/gh138-u4-print-family-release.test.cjs and
// the TEMPORARY_BOUNDARY test's exclusion list in m11-4a1-write-handler.test.cjs.
const TEMPORARY_BOUNDARY = Object.freeze({
  format_range: 'B05-WRITE',
  remove_list: 'B18', outdent_list_item: 'B18', edit_header: 'B21', edit_footer: 'B21',
});

const MAX_CELLS = 1000; // = the write_range / unmerge_range planner ceiling (cells.cjs / merge.cjs)
const MAX_TEXT = 32767; // = the write_range planner text ceiling (cells.cjs)

// ---- the step schemas (JSON Schema subset; the SAME objects validate and are published as inputSchema) ----

// a sheet named only to ADDRESS cells (write_range / unmerge_range): any valid worksheet name
const SHEET_ADDRESS = Object.freeze({ type: 'string', pattern: '^[^\\u0000-\\u001f\\[\\]:*?/\\\\]{1,31}$' });
// a sheet that a name-only / rename intent names (structure shift, rename, freeze, chart): L-21/2. The schema stays as wide as
// SHEET_ADDRESS on purpose -- the released class (the MEASURED one: letters incl. accents, digits, underscore, single spaces)
// and the NAMED refusal of an apostrophe name are one shared rule, sheetNameProblem (adapters/xlsx/sheet-name.cjs), applied in
// CONSTRAINTS and, again, by the family planners; a narrower pattern here would only hide that reason behind a generic one.
const SHEET_NAME = SHEET_ADDRESS;
// GH #138 U1: a defined-name identifier (names.cjs NAME); cell-reference-shaped names are refused by the family's plan()
// GH #140 U4: a pivot name and the bare (needs-no-quoting) source sheet name, exactly the pivot-refresh family's own NAME / SHEET patterns (families/pivots.cjs)
const PIVOT_NAME = Object.freeze({ type: 'string', pattern: '^[A-Za-z_][A-Za-z0-9_.]{0,99}$' });
const PIVOT_SOURCE_SHEET = Object.freeze({ type: 'string', pattern: '^[A-Za-z_][A-Za-z0-9_]*$' });
const DEFINED_NAME = Object.freeze({ type: 'string', pattern: '^[A-Za-z_\\\\][A-Za-z0-9_.]{0,254}$' });
// GH #140 U3: create_pivot's `name` uses the SAME PIVOT_NAME above (pivots.cjs NAME, the family's own grammar exactly).
const RANGE = Object.freeze({ type: 'string', pattern: '^[A-Z]{1,3}[1-9][0-9]{0,6}(:[A-Z]{1,3}[1-9][0-9]{0,6})?$' });
// GH #137 U2: a single A1 cell, no colon alternative -- the SAME bare-cell pattern copy_range/move_range's own
// `target` already uses inline, named here since format_run's `cell` is its own top-level field, not a target.
const CELL = Object.freeze({ type: 'string', pattern: '^[A-Z]{1,3}[1-9][0-9]{0,6}$' });
// X-T01: { text } is the explicit string typing (the native Text cell type): the exact string, whitespace and number- /
// date- / formula-looking content included, never coerced; a plain string stays the untyped shape (coercible text refused)
const CELL_VALUE = Object.freeze({ anyOf: [
  { type: 'string', minLength: 1, maxLength: MAX_TEXT }, // edge whitespace / coercible text: the planner refuses it with the exact reason
  { type: 'number' },
  { type: 'object', properties: { text: { type: 'string', minLength: 1, maxLength: MAX_TEXT } }, required: ['text'], additionalProperties: false },
] });
// W1a: a formula string (cells.cjs formulaProblem: '=' first, <= MAX_FORMULA chars) or null (no formula at this
// position -- the matching `values` cell carries the value instead); external [book] refs / parse failures stay
// with the "alone" planner call in validateWriteRequest, not duplicated here.
const MAX_FORMULA = 8192; // = the write_range planner formula ceiling (cells.cjs)
// GH #300 K2: the comment text. The comments family's own ceiling (comments.cjs MAX_TEXT = 2000, LIVE-measured at
// exactly 2000) is enforced by the family's plan(), NOT by a schema `maxLength`: llama.cpp's JSON-schema-to-grammar
// converter rejects a `maxLength` of 2000 inside a step alternative ("failed to parse grammar", Loki, MEASURED
// 2026-11-01: 1999 -> 200, 2000 -> 400), and lowering the bound to 1999 would refuse a LIVE-proven 2000-char text.
// Gate: test/static/tool-schema-grammar-safe-maxlength.test.cjs.
const COMMENT_TEXT = Object.freeze({ type: 'string', minLength: 1, description: 'at most 2000 characters (the plan refuses a longer text, named)' });
// GH #302 G4: a shape's paragraph list (shape-text.cjs MAX_PARAGRAPHS / MAX_CHARS)
const SHAPE_TEXT = Object.freeze({ type: 'array', minItems: 1, maxItems: require('../adapters/xlsx/shape-text.cjs').MAX_PARAGRAPHS, items: { type: 'string', maxLength: require('../adapters/xlsx/shape-text.cjs').MAX_CHARS } });
// '=' first, then anything -- the same set as the bare '^=' it replaces (`.` + the four line terminators `.` skips
// under 'u' = every code point), but anchored at both ends: llama.cpp's tool-schema grammar converter refuses a
// pattern that does not start with '^' and end with '$' ("JSON schema conversion failed", HTTP 400 on every request).
const FORMULA_PATTERN = '^=(.|[\\n\\r\\u2028\\u2029])*$';
const FORMULA_CELL = Object.freeze({ anyOf: [{ type: 'string', minLength: 1, maxLength: MAX_FORMULA, pattern: FORMULA_PATTERN }, { type: 'null' }] });

const COLUMN_LETTER = Object.freeze({ type: 'string', pattern: '^[A-Z]{1,3}$' });
const COLUMNS_SPAN = Object.freeze({ type: 'string', pattern: '^[A-Z]{1,3}(:[A-Z]{1,3})?$' });
const ROWS_SPAN = Object.freeze({ type: 'string', pattern: '^[1-9][0-9]{0,6}(:[1-9][0-9]{0,6})?$' });
const HEX_COLOR = Object.freeze({ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' });
// GH #138 U3: a page margin in millimetres (page.cjs MAX_MARGIN_MM)
const PAGE_MARGIN = Object.freeze({ type: 'number', minimum: 0, maximum: 200 });
// GitHub #81: format_range border, edge modes; `sides` only means something with 'outline' (format.cjs refuses
// it with 'inside' / 'all', and a duplicate side, in the planner -- surfaced as REFUSED_SHAPE).
// + 'cells' (every target cell gets the named sides; `sides` REQUIRED by the planner): the one border mode that is
// BOUNDED-eligible on a large workbook (format.cjs boundedEligible, X-L13/8) -- the shared-edge modes above stay
// full-observation only, so on a book over the 45000-cell read bound they refuse xlsx-observation-truncated (LIVE,
// owner's NAD file 2026-10-14); 'cells' with all four sides draws the same inner + outer grid.
// Owner GO (the owner channel): + border mode 'remove' -- X-B04 (format-remove.cjs), the named sides gone, the
// composite running on BOTH cells of every removed shared edge (LIVE-confirmed, P2.0). `style` / `color` are NOT
// required for 'remove' (nothing is drawn; the canonical planner's own `removeExpectation` refuses them as
// extra keys if sent) -- the two kept-required fields for every OTHER mode (style, color) are enforced by the
// canonical planner's `borderExpectation`, not by this static schema, the same way `sides` already is.
// Owner GO (same card, unit 5): + the other 9 measured border styles (X-B06, format-maps.cjs STYLE/API_STYLE,
// CLOSED_PROVEN: m7-b06-probe1 measured all 9 with distinct, collision-free, reopen-stable style codes;
// m7-p47-live2 LIVE-accepted double/hair/dashDot specifically, APPLIED + retry 0/0) -- the original four
// (thin/medium/thick/dashed) stay first in the list, unchanged order.
const FORMAT_BORDER = Object.freeze({ type: 'object', properties: {
  mode: { enum: ['cells', 'outline', 'inside', 'all', 'remove'] },
  style: { enum: ['thin', 'medium', 'thick', 'dashed', 'double', 'hair', 'dashDotDot', 'dashDot', 'dotted', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed'] },
  color: { anyOf: [HEX_COLOR, { const: 'auto' }] },
  sides: { type: 'array', minItems: 1, maxItems: 4, items: { enum: ['top', 'bottom', 'left', 'right'] } },
}, required: ['mode'], additionalProperties: false });
// GitHub #89: format_range font -- { color?, bold?, italic? }, at least one key (CONSTRAINTS.format_range names a
// fully-empty font object). All are boundedEligible (same rule as fill/border 'cells'/numberFormat).
// L-02/1 (owner GO 2026-10-14, inventory row L-02): + name and size -- the PUBLIC SetFontName / SetFontSize writes, read back on the
// public GetCharacters(1, len).GetFont() reader (format.cjs FONT_VALUES, X-F02/X-F03; the family already planned, wrote and verified them).
// MEASURED (m7-s22-probe1, session + two reopens): a fractional size (10.5 / 10.25 / 11.3) and a font name the machine does not have round-trip
// byte-exact (the engine neither rounds nor substitutes). size: a number in [1, 409] (the family's own bound). name: 1..31 characters -- the
// xlsx font-name limit, MEASURED by the L-02/1 LIVE probe: a 100-character name reads 100 in the session and is cut to 31 AFTER the reopen, so a
// longer name is refused here instead of being silently shortened. No control character and no leading / trailing white space (the value reaches
// the editor as a JSON string literal, never as code).
const FONT_NAME = Object.freeze({ type: 'string', minLength: 1, maxLength: 31, pattern: `^[^\\u0000-\\u001f\\u007f${WS_NON_C0}]([^\\u0000-\\u001f\\u007f]{0,29}[^\\u0000-\\u001f\\u007f${WS_NON_C0}])?$` });
// L-02/2 (owner GO 2026-10-14, inventory row L-02): + underline and strikeout -- the PUBLIC range-level SetUnderline / SetStrikeout writes, read
// back on the public GetCharacters(1, len).GetFont() reader (format-font-effects.cjs, X-F05; the family already planned, wrote and verified them).
// underline: the five MEASURED types (S21 probes + the product path m7-f05-live1); strikeout: a boolean (true reads true, false reads null -- the same
// null/false ambiguity bold / italic have). The write key is `strikeout` (the family's own name); read_range reports it as font.strike.
// subscript / superscript stay UNRELEASED (not requested here; text-cell only and a cross-script rule the family guards).
const FORMAT_FONT = Object.freeze({ type: 'object', properties: {
  color: HEX_COLOR, bold: { type: 'boolean' }, italic: { type: 'boolean' }, name: FONT_NAME, size: { type: 'number', minimum: 1, maximum: 409 },
  underline: { enum: ['single', 'singleAccounting', 'double', 'doubleAccounting', 'none'] }, strikeout: { type: 'boolean' },
}, additionalProperties: false });
// GitHub #93: format_range align -- { horizontal?, vertical? }, at least one key (the canonical planner's own
// alignExpectation names a fully-empty align object, 'align must be a non-empty object'). rotation /
// readingOrder / indent / shrink are NOT released. BoundedEligible (same rule as fill/font/border 'cells'/
// numberFormat).
// L-03/2 (owner GO 2026-10-14, inventory row L-03; LIVE measurement of the four axes on the prod DS /11):
//   rotation      an integer in [-90, 90] or exactly 255 (vertical text) -- the PUBLIC SetOrientation / GetOrientation; any other value silently resets
//                 to 0 in the engine (S24), so it is refused BEFORE the write (format-rotation.cjs). MEASURED WRITABLE (6/6) on /11.
//   readingOrder  'context' | 'ltr' | 'rtl' -- the PUBLIC SetReadingOrder write, read back on the bridge range.alignmentExt.read/v1. MEASURED WRITABLE (4/4).
//   indent        an integer in [0, 15], ONLY together with horizontal 'left' or 'right' IN THE SAME STEP (every other alignment silently zeroes it:
//                 the family refuses it, REFUSED_SHAPE) -- the DS Bridge WRITE (the alignment-ext write capability).
//   shrink        a boolean -- the same Bridge WRITE.
// indent / shrink are written on the runtimes of XLSX_B05_BRIDGE_WRITE_RUNTIME_ENTRIES only (a runtime off that list answers FAIL_CLOSED
// 'xlsx-align-ext-bridge-write-runtime-not-proven', 0 writes). That list was stale at /6 /7 /8 while the handler is byte-identical through /11
// (test/static/b05-write-handler-identity.test.cjs is the warrant for every entry): the prod DS /11 refused indent / shrink 3/3 + 3/3 until it was extended.
const FORMAT_ALIGN = Object.freeze({ type: 'object', properties: {
  horizontal: { enum: ['left', 'center', 'right', 'justify'] },
  vertical: { enum: ['bottom', 'center', 'distributed', 'justify', 'top'] },
  rotation: { anyOf: [{ type: 'integer', minimum: -90, maximum: 90 }, { const: 255 }] },
  readingOrder: { enum: ['context', 'ltr', 'rtl'] },
  indent: { type: 'integer', minimum: 0, maximum: 15 },
  shrink: { type: 'boolean' },
}, additionalProperties: false });

// W1a: add_conditional_format's `rule` -- one object schema per measured rule type (cf.cjs ruleOf / *Rule),
// additionalProperties false on every variant. A value-level detail the planner itself checks (bounds, exact hex
// parsing, the 'xl3Arrows' engine defect) stays with the "alone" planner call, not duplicated here -- the enum
// lists below already exclude the one measured-unsupported icon set by omission.
const CF_OPERAND = Object.freeze({ anyOf: [{ type: 'string', minLength: 1, maxLength: 1024, pattern: '^[^=\\n\\r\\u2028\\u2029].*$' }, { type: 'number' }] });
const cfRule = (type, properties = {}, required = []) => Object.freeze({
  type: 'object', properties: Object.freeze({ type: { const: type }, ...properties }), required: Object.freeze(['type', ...required]), additionalProperties: false,
});
const CF_RULE = Object.freeze({ anyOf: [
  cfRule('cellValue', { operator: { enum: ['greater', 'less', 'equal'] }, formula1: CF_OPERAND, fill: HEX_COLOR }, ['operator', 'formula1']),
  cfRule('cellValue', { operator: { enum: ['between', 'notBetween'] }, formula1: CF_OPERAND, formula2: CF_OPERAND, fill: HEX_COLOR }, ['operator', 'formula1', 'formula2']),
  cfRule('expression', { formula: { type: 'string', minLength: 2, maxLength: 1024, pattern: FORMULA_PATTERN }, fill: HEX_COLOR }, ['formula', 'fill']),
  cfRule('aboveAverage', { above: { type: 'boolean' }, numStdDev: { enum: [0, 1] } }, ['above']),
  cfRule('top10', { rank: { type: 'integer', minimum: 1, maximum: 1000 }, percent: { type: 'boolean' }, bottom: { type: 'boolean' } }, ['rank', 'percent', 'bottom']),
  cfRule('unique', { dupe: { const: false } }),
  cfRule('colorScale', { colors: { type: 'array', minItems: 3, maxItems: 3, items: HEX_COLOR } }),
  cfRule('databar', { barColor: HEX_COLOR, barFillType: { enum: ['solid', 'gradient'] }, direction: { enum: ['context', 'rightToLeft'] }, showValue: { type: 'boolean' }, axisPosition: { enum: ['automatic', 'none'] } }),
  cfRule('iconSet', { iconSet: { enum: ['xl3ArrowsGray', 'xl3Flags', 'xl3TrafficLights1', 'xl3TrafficLights2', 'xl3Signs', 'xl3Symbols', 'xl3Symbols2', 'xl4Arrows', 'xl4ArrowsGray', 'xl4RedToBlack', 'xl4CRV', 'xl4TrafficLights', 'xl5Arrows', 'xl5ArrowsGray', 'xl5CRV', 'xl5Quarters', 'xl3Stars', 'xl3Triangles', 'xl5Boxes'] }, reverseOrder: { type: 'boolean' }, showIconOnly: { type: 'boolean' } }),
] });

// W1d: a chart name (set_chart_title already used this pattern inline; rename_chart/set_chart_axis_title reuse it)
// GH #336 / #337: an Excel table name (letters, digits, underscore, dot; may not start with a digit), and the integer fields of a table row / column step
const TABLE_NAME = Object.freeze({ type: 'string', pattern: '^[A-Za-z_\\\\][A-Za-z0-9_.]{0,254}$' });
const TABLE_INDEX = Object.freeze({ type: 'integer', minimum: 1, maximum: 1000000 });
const TABLE_COUNT = Object.freeze({ type: 'integer', minimum: 1, maximum: 100 });
const TABLE_STYLE = Object.freeze({ type: 'string', pattern: '^TableStyle(Light([1-9]|1[0-9]|2[01])|Medium([1-9]|1[0-9]|2[0-8])|Dark([1-9]|10|11))$' });
const TABLE_FLAG = Object.freeze({ enum: Object.freeze(['rowStripes', 'columnStripes', 'firstColumn', 'lastColumn']) });
const CHART_NAME = Object.freeze({ type: 'string', pattern: '^[A-Za-z_][A-Za-z0-9_. -]{0,99}$' });
// GH #478 (a user's own first LIVE call, PRE_DISPATCH REFUSED_SHAPE on a Hungarian workbook): the
// SAME shape as CHART_NAME (a drawing's own name), but Unicode-letter-aware -- the default shape
// name Hungarian Excel gives (and read_drawings' own output returns) is "Téglalap N", accented,
// never matched by CHART_NAME's ASCII-only pattern. Scoped to the two intents this was actually
// measured against (set_shape_text, replace_shape_text); CHART_NAME itself is untouched -- every
// chart/image intent, and set_shape_rotation (shape-rotation.cjs carries the SAME ASCII-only
// regex at its own family level, unfixed here, same scope boundary), keeps the narrower pattern.
// \p{L}/\p{N} (what the family's own, non-served NAME regex uses, and the shape the review's own fix
// named) are NOT grammar-safe (tool-schema-patterns-anchored.test.cjs's own grammar subset has no
// \p escape -- llama.cpp's GBNF converter does not know it) -- caught by that test, not assumed.
// À-ɏ is an EXPLICIT range (Latin-1 Supplement + Latin Extended-A/B), grammar-safe, and
// covers the measured need (Hungarian) plus every other Latin-script accented letter (French,
// German, Czech, Polish, Romanian, ...); narrower than \p{L} (no Cyrillic/Greek/CJK/etc.), but the
// family's own plan() is the authoritative, fully \p{L}-aware second gate every value still passes
// through -- this schema-level pattern only needs to not reject what the family will accept, not
// to BE the family's own class. Digits stay ASCII (0-9): the measured default name's own digit
// ("Téglalap 1") is ASCII, and \p{N} was never part of what was actually broken.
const SHAPE_NAME = Object.freeze({ type: 'string', pattern: '^[A-Za-z_\\u00C0-\\u024F][A-Za-z0-9_\\u00C0-\\u024F. -]{0,99}$', description: 'a drawing (shape) name: letters (accented Latin-script letters, e.g. Hungarian, are supported), digits, _ . - space; starting with a letter or _' });
const CHART_TITLE = Object.freeze({ type: 'string', minLength: 1, maxLength: 255, pattern: '^[^\\r\\n]+$' });
// GH #140 U3: one of create_pivot's rows/columns/sum fields -- a source header name, one line (pivots.cjs oneLine());
// the "three DIFFERENT names" correlation is the family's own PLAN_CHECKS, not expressible in this schema.
const PIVOT_FIELD_HEADER = Object.freeze({ type: 'string', minLength: 1, maxLength: 255, pattern: '^[^\\r\\n]+$' });
// GH #302 G3: = pivots-v2.cjs FUNCTIONS (the public ApiPivotDataField.SetFunction values the #302 matrix P-03 lists)
const PIVOT_FUNCTIONS = require('../adapters/xlsx/families/pivots-v2.cjs').FUNCTIONS;

// W1d (census ACCEPTED_WRITE): set_validation's fields are FLAT on the step (validation.cjs plan() FIELDS list --
// unlike add_conditional_format's nested `rule`), so the shape here is loose per field; the cross-field
// correlation (which type takes operator+min/max/value vs type 'list' takes items XOR listRange, min<=max,
// items shape) stays with CONSTRAINTS.set_validation + the "alone" planner call, not this schema.
// date was refused pre-dispatch by omission from the type enum (the source reads it back as locale text); L-22d releases it for the dates
// whose read-back text names one serial in every locale (validation.cjs's own comment).
// L-22a (allowed EURO GO; L-22 probe test/live/xlsx-l22-validation-types-probe.live.cjs, MEASURED_OK): + 'time'.
// L-22b (same standing GO; the same probe, custom, MEASURED): + 'custom' -- ABSOLUTE-reference formula only.
// L-22d: + 'date' -- ISO 'YYYY-MM-DD' bounds, only dates that read back unambiguously (the family's dateRule() owns that).
const VALIDATION_TYPE = Object.freeze({ enum: ['wholeNumber', 'decimal', 'textLength', 'list', 'time', 'date', 'custom'] });
const VALIDATION_ALERT = Object.freeze({ enum: ['stop', 'warning', 'information'] });
// GH #301 D1: + equal, notEqual, less, greaterEqual -- the remaining four ONE-axis operators (validation.cjs's own
// ONE table owns the type/value cross-field shape; this enum only gates which strings reach it).
const VALIDATION_OPERATOR = Object.freeze({ enum: ['between', 'notBetween', 'greater', 'lessEqual', 'equal', 'notEqual', 'less', 'greaterEqual'] });
const VALIDATION_ITEM = Object.freeze({ type: 'string', minLength: 1, maxLength: 255 });
// L-22a: min/max/value stay a plain number for every other type; type 'time' takes 24-hour zero-padded
// 'HH:MM' | 'HH:MM:SS' text instead -- the family's own timeRule() owns the authoritative shape and min <= max
// check (this schema only accepts the right JS type per field, never re-derives the ordering).
// L-22d: type 'date' takes ISO 'YYYY-MM-DD' text; calendar validity, the 1900-03-01 floor and the unambiguous-read-back rule are the family's dateRule().
const VALIDATION_BOUND = Object.freeze({ anyOf: [{ type: 'number' }, { type: 'string', pattern: '^([01][0-9]|2[0-3]):[0-5][0-9](:[0-5][0-9])?$' }, { type: 'string', pattern: '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' }] });
// L-22b/e: type 'custom' takes `formula` instead of operator/min/max/value -- a '=' prefix only here; the
// bare-same-sheet-reference shape (relative/mixed/absolute all accepted since L-22e) and its reference
// classification are the family's own bareSameSheetRefProblem(), never re-derived at this schema/constraints
// layer (the SAME split as time's day-fraction order, above).
const VALIDATION_FORMULA = Object.freeze({ type: 'string', minLength: 2, maxLength: 1024, pattern: FORMULA_PATTERN });

// GH #338-#342: the 15 sheet.protection.read/v1 flags, in the read order (protection-write.cjs FLAGS)
const PROTECTION_FLAGS = Object.freeze(['objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells']);
const step = (intent, properties, required) => Object.freeze({
  type: 'object',
  properties: Object.freeze({ intent: { const: intent }, id: ID, ...properties }),
  required: Object.freeze(['intent', ...required]),
  additionalProperties: false,
});

// Owner decision B (2026-11-02, owner channel): a DELETE carries a second, required witness of the same shape as the
// anchor -- the value of the FIRST REMOVED row (column) as it reads NOW (at `at`); the anchor stays the first SURVIVING one
// (at `at + count`). Together they bracket the block, both read before the first write (structure.cjs classifyDelete).
const MARK_VALUE = { anyOf: [{ type: 'string', minLength: 1, maxLength: 255 }, { type: 'number' }] };
const ROW_MARK = { type: 'object', properties: { column: { type: 'string', pattern: '^[A-Z]{1,3}$' }, value: MARK_VALUE },
  required: ['column', 'value'], additionalProperties: false };
const COL_MARK = { type: 'object', properties: { row: { type: 'integer', minimum: 1, maximum: 1048576 }, value: MARK_VALUE },
  required: ['row', 'value'], additionalProperties: false };
const withWitness = (intent, mark) => (intent.startsWith('delete') ? { witness: mark } : {});
const markFields = intent => ['sheet', 'at', 'count', 'anchor', ...(intent.startsWith('delete') ? ['witness'] : [])];

const ROWS = (intent) => step(intent, {
  sheet: SHEET_NAME,
  at: { type: 'integer', minimum: 1, maximum: 1048576 },
  count: { type: 'integer', minimum: 1, maximum: 100 },
  anchor: ROW_MARK,
  ...withWitness(intent, ROW_MARK),
}, markFields(intent));

// L-04: the column twin of ROWS -- `at` a column letter, the anchor a ROW number plus the value found there
const COLS = (intent) => step(intent, {
  sheet: SHEET_NAME,
  at: COLUMN_LETTER,
  count: { type: 'integer', minimum: 1, maximum: 100 },
  anchor: COL_MARK,
  ...withWitness(intent, COL_MARK),
}, markFields(intent));

const DELETE_CELLS_MARK = { type: 'object', properties: { column: { type: 'string', pattern: '^[A-Z]{1,3}$' }, row: { type: 'integer', minimum: 1, maximum: 1048576 },
  value: MARK_VALUE }, required: ['value'], additionalProperties: false };

const STEP_SCHEMAS = Object.freeze({
  write_range: step('write_range', { sheet: SHEET_ADDRESS, range: RANGE,
    values: { type: 'array', minItems: 1, maxItems: MAX_CELLS, items: { type: 'array', minItems: 1, maxItems: MAX_CELLS, items: CELL_VALUE } },
    // W1a scope +1 (GitHub #74): write_range's own `formulas` field, same shape as values -- at
    // least one of values/formulas is required (CONSTRAINTS.write_range), both may be given together (per-cell,
    // exactly one of a formula or a value; the "alone" planner call checks that correlation)
    formulas: { type: 'array', minItems: 1, maxItems: MAX_CELLS, items: { type: 'array', minItems: 1, maxItems: MAX_CELLS, items: FORMULA_CELL } },
    // GitHub #79: a cell already holding a formula is replaced by a DIFFERENT formula only with this
    // explicit flag (cells.cjs gate); without it today's xlsx-write-over-formula-refused stands. `values`
    // never overwrites a formula, flag or not -- the flag only widens the `formulas` path.
    replaceFormulas: { type: 'boolean' } },
  ['sheet', 'range']),
  insert_rows: ROWS('insert_rows'),
  delete_rows: ROWS('delete_rows'),
  rename_sheet: step('rename_sheet', { sheet: SHEET_NAME, name: SHEET_NAME }, ['sheet', 'name']),
  unmerge_range: step('unmerge_range', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
  set_chart_title: step('set_chart_title', { sheet: SHEET_NAME, name: { type: 'string', pattern: '^[A-Za-z_][A-Za-z0-9_. -]{0,99}$' },
    title: { type: 'string', minLength: 1, maxLength: 255, pattern: '^[^\\r\\n]+$' } }, ['sheet', 'name', 'title']),
  format_range: step('format_range', { sheet: SHEET_ADDRESS, range: RANGE,
    // exactly ONE of numberFormat / border / fill / font / align / wrap per step (CONSTRAINTS.format_range names a missing / second key)
    format: { type: 'object', properties: { numberFormat: { type: 'string', minLength: 1, maxLength: 255 }, border: FORMAT_BORDER,
      fill: { type: 'string', pattern: '^(#[0-9A-Fa-f]{6}|none)$' }, font: FORMAT_FONT, align: FORMAT_ALIGN, wrap: { type: 'boolean' } }, additionalProperties: false } },
  ['sheet', 'range', 'format']),
  // W1a (census ACCEPTED_WRITE): merge_range (merge.cjs) -- `across` optional (merge_range only; unmerge_range needs none)
  merge_range: step('merge_range', { sheet: SHEET_ADDRESS, range: RANGE, across: { type: 'boolean' } }, ['sheet', 'range']),
  // W1a (census ACCEPTED_WRITE): sort_range (sort.cjs), one key column; GH #301 D3: OR `keys` (1..3 keys) instead of
  // keyColumn + order -- exactly one of the two shapes (CONSTRAINTS.sort_range)
  sort_range: step('sort_range', { sheet: SHEET_ADDRESS, range: RANGE, keyColumn: COLUMN_LETTER, order: { enum: ['asc', 'desc'] },
    keys: { type: 'array', minItems: 1, maxItems: 3, items: { type: 'object', properties: { column: COLUMN_LETTER, order: { enum: ['asc', 'desc'] } }, required: ['column', 'order'], additionalProperties: false } },
    hasHeaders: { type: 'boolean' } },
  ['sheet', 'range', 'hasHeaders']),
  // W1a (census ACCEPTED_WRITE): add_conditional_format (cf.cjs) -- the measured rule shapes only (CF_RULE)
  add_conditional_format: step('add_conditional_format', { sheet: SHEET_ADDRESS, range: RANGE, rule: CF_RULE }, ['sheet', 'range', 'rule']),
  // W1a (census ACCEPTED_WRITE): set_print_area (names.cjs) -- exactly one of range (one rectangle) / areas (2+,
  // CONSTRAINTS.set_print_area); the family has no cell-count ceiling on a print area, unlike write_range/merge/sort
  // X-P01: `replaces` = the CURRENT area the step overwrites (one range, or its ranges in the stored order) -- a compare-and-swap, names.cjs
  set_print_area: step('set_print_area', { sheet: SHEET_ADDRESS, range: RANGE, areas: { type: 'array', minItems: 2, maxItems: MAX_STEPS, items: RANGE }, replaces: { anyOf: [RANGE, { type: 'array', minItems: 1, maxItems: MAX_STEPS, items: RANGE }] } }, ['sheet']),
  // W1a (census ACCEPTED_WRITE): layout_range (layout.cjs) -- exactly one of columns/rows, exactly one of
  // width/height/hidden/autofit (CONSTRAINTS.layout_range); width/height bounds are exclusive-min, checked there too
  layout_range: step('layout_range', { sheet: SHEET_ADDRESS, columns: COLUMNS_SPAN, rows: ROWS_SPAN, width: { type: 'number' }, height: { type: 'number' }, hidden: { type: 'boolean' }, autofit: { const: true } }, ['sheet']),
  // W1d (census ACCEPTED_WRITE): freeze_panes (freeze.cjs) -- at least one of rows/columns (CONSTRAINTS.freeze_panes)
  freeze_panes: step('freeze_panes', { sheet: SHEET_NAME, rows: { type: 'integer', minimum: 1, maximum: 100000 }, columns: { type: 'integer', minimum: 1, maximum: 1000 } }, ['sheet']), // X-L09: freeze.cjs MAX_ROWS / MAX_COLS
  unfreeze_panes: step('unfreeze_panes', { sheet: SHEET_NAME }, ['sheet']),
  // W1d (census ACCEPTED_WRITE): set_validation (validation.cjs) -- flat fields, loose here; CONSTRAINTS.set_validation
  // enforces which fields belong together (type wholeNumber/decimal/textLength + operator + min/max or value; type
  // list + items XOR listRange)
  // GH #96: `replace` (optional, default false) -- an explicit opt-in to replace an EXISTING, DIFFERENT
  // validation on (or overlapping) the target with the requested one (Delete then Add); without it, today's
  // fail-closed refusal stands unchanged (no silent Modify).
  // L-22c: `items`' real ceiling is the family's own combined list-source LITERAL LENGTH (<=255 chars, the
  // documented Excel "List Source" field limit -- validation.cjs MAX_LIST_LITERAL_CHARS), a cross-field
  // correlation this flat schema cannot express. maxItems here is only the loose, DoS-shaped upper bound
  // (validation.cjs MAX_LIST_ITEMS) -- it must never be SMALLER than the family's own ceiling, or a valid
  // short-item list could be refused here before the family ever sees it.
  set_validation: step('set_validation', { sheet: SHEET_ADDRESS, range: RANGE, type: VALIDATION_TYPE, operator: VALIDATION_OPERATOR, alertStyle: VALIDATION_ALERT,
    min: VALIDATION_BOUND, max: VALIDATION_BOUND, value: VALIDATION_BOUND,
    items: { type: 'array', minItems: 1, maxItems: 128, items: VALIDATION_ITEM }, listRange: RANGE, replace: { type: 'boolean' },
    formula: VALIDATION_FORMULA },
  ['sheet', 'range', 'type', 'alertStyle']),
  clear_validation: step('clear_validation', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
  // W1d (census ACCEPTED_WRITE): delete_conditional_format (cf.cjs) -- SAME shape as add_conditional_format
  // (the rule identifies WHICH of possibly several CF rules on the range to delete)
  delete_conditional_format: step('delete_conditional_format', { sheet: SHEET_ADDRESS, range: RANGE, rule: CF_RULE }, ['sheet', 'range', 'rule']),
  // W1d (census ACCEPTED_WRITE): clear_filter (filter.cjs) -- same sheet/range shape as filter_range, no criteria
  clear_filter: step('clear_filter', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
  // W1d (census ACCEPTED_WRITE): clear_print_area (names.cjs) -- sheet only, no range/areas (unlike set_print_area)
  clear_print_area: step('clear_print_area', { sheet: SHEET_ADDRESS }, ['sheet']),
  // W1d (census ACCEPTED_WRITE): create_sheet (sheets.cjs) -- the SAME released no-quote name class as rename_sheet
  // (sheets.cjs's own nameProblem() also accepts a wider quoted/unicode class; that wider class stays unreleased)
  create_sheet: step('create_sheet', { name: SHEET_NAME }, ['name']),
  // W1d (census ACCEPTED_WRITE): rename_chart (charts.cjs) -- newName != name enforced in CONSTRAINTS.rename_chart
  rename_chart: step('rename_chart', { sheet: SHEET_NAME, name: CHART_NAME, newName: CHART_NAME }, ['sheet', 'name', 'newName']),
  // W1d (census ACCEPTED_WRITE): set_chart_axis_title (charts.cjs) -- axis 'horizontal' | 'vertical'
  set_chart_axis_title: step('set_chart_axis_title', { sheet: SHEET_NAME, name: CHART_NAME, axis: { enum: ['horizontal', 'vertical'] }, title: CHART_TITLE }, ['sheet', 'name', 'axis', 'title']),
  // GH #106: clear_range -- CONTENT only, one A1 range on one sheet (the clear_validation shape)
  // L-14 / L-17: `scope` = what the clear removes -- 'contents' (default, the value only) | 'formats' (formatting, value kept) | 'all' (both); clear.cjs
  clear_range: step('clear_range', { sheet: SHEET_ADDRESS, range: RANGE, scope: { enum: ['contents', 'formats', 'all'] } }, ['sheet', 'range']),
  // X-O04/11: target restricted to the two released targets at the SCHEMA level already (the other
  // six internal targets are refused by omission, same enum-based refusal CHART_TYPES/legend already
  // use) -- seriesIndex/axis both optional here because WHICH one applies depends on target,
  // enforced by CONSTRAINTS.set_chart_style, not the schema.
  // X-O05/3: + gapOverlap/seriesOrder (same enum-based release pattern). gapWidth/overlap carry
  // their LIVE-measured range here (0..500 / -100..100) -- the schema layer, not CONSTRAINTS,
  // same division HEX_COLOR/outline.width already use above. order's own range (0..length-1) and
  // uniqueness are value-dependent (the length comes from the array itself) and are a
  // CONSTRAINTS-layer check, same as charts.cjs's own plan()/classify() split.
  // X-O05/5-C: + markerSymbol/lineStyle (same enum-based release pattern). symbol/dash carry
  // their own measured enum here -- the schema layer, same division gapWidth/overlap already
  // use above; size's range (2..72) is likewise schema-layer, same as outline.width's own bound.
  // GH #346 AUTO-REPAIR Egyseg 3 (see docs/GH346-DPT-AUTO-REPAIR-DESIGN-20261104.md Dontesi
  // pont 5): + `dataPoint` -- the ONE write-only
  // original target this release opens, now that the idx-correct Bridge write
  // (chart.series.dataPoint.style.write/v1, B29, /27-ONLY) replaces the position-based public
  // setter entirely (GH #346's own root cause). `dataPointIndex` joins `seriesIndex` here (both
  // required for this ONE target, enforced by CONSTRAINTS.set_chart_style, not the schema).
  set_chart_style: step('set_chart_style', { sheet: SHEET_NAME, name: CHART_NAME, target: { enum: ['marker', 'gridlines', 'gapOverlap', 'seriesOrder', 'markerSymbol', 'lineStyle', 'dataPoint'] },
    fill: HEX_COLOR, outline: { type: 'object', properties: { width: { type: 'number' }, color: HEX_COLOR }, required: ['width', 'color'], additionalProperties: false },
    seriesIndex: { type: 'integer', minimum: 0 }, dataPointIndex: { type: 'integer', minimum: 0 }, axis: { enum: ['vertical', 'horizontal'] },
    gapWidth: { type: 'number', minimum: 0, maximum: 500 }, overlap: { type: 'number', minimum: -100, maximum: 100 },
    order: { type: 'array', items: { type: 'integer', minimum: 0 }, minItems: 1 },
    symbol: { enum: ['circle', 'dash', 'diamond', 'dot', 'none', 'plus', 'square', 'star', 'triangle', 'x'] },
    size: { type: 'integer', minimum: 2, maximum: 72 },
    dash: { enum: ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot'] },
    smooth: { type: 'boolean' } },
  ['sheet', 'name', 'target']),
  // L-04: insert_columns / delete_columns
  insert_columns: COLS('insert_columns'),
  delete_columns: COLS('delete_columns'),
  // L-05: delete_sheet (sheets.cjs) -- sheet only; the SAME released sheet-name class as rename_sheet / create_sheet
  delete_sheet: step('delete_sheet', { sheet: SHEET_NAME }, ['sheet']),
  // L-05/2: move_sheet (sheets.cjs) -- `sheet` goes before OR after the reference sheet (exactly one of before / after: CONSTRAINTS)
  move_sheet: step('move_sheet', { sheet: SHEET_NAME, before: SHEET_NAME, after: SHEET_NAME }, ['sheet']),
  // L-07: set_chart (charts.cjs) -- the series reference is built unquoted, so the sheet is a BARE name (CONSTRAINTS); the range needs a header row, a category column and data
  set_chart: step('set_chart', { sheet: SHEET_NAME, name: CHART_NAME, range: RANGE,
    type: { type: 'string', enum: ['bar', 'lineNormal', 'area', 'pie', 'doughnut', 'radar', 'stock'] },
    title: { type: 'string', minLength: 1, maxLength: 255, pattern: '^[^\\r\\n]+$' },
    orientation: { type: 'string', enum: ['columns', 'rows'] } }, ['sheet', 'name', 'range', 'type', 'title']),
  // L-07: set_chart_legend (charts.cjs) -- the position the editor accepts; an unsupported one is refused here, before any dispatch
  set_chart_legend: step('set_chart_legend', { sheet: SHEET_NAME, name: CHART_NAME, legend: { type: 'string', enum: ['bottom', 'top', 'left', 'right', 'none'] } }, ['sheet', 'name', 'legend']),
  // L-06: copy_range (range.cjs) -- the source block, the ONE-cell top-left of the target, an optional other sheet; the released sheet-name class on both sheets
  copy_range: step('copy_range', { sheet: SHEET_NAME, range: RANGE, target: { type: 'string', pattern: '^[A-Z]{1,3}[1-9][0-9]{0,6}$' }, targetSheet: SHEET_NAME }, ['sheet', 'range', 'target']),
  // X-O07/4b: copy_chart -- sheet/name are the DESTINATION (charts.cjs's own plan() convention);
  // sourceSheet/sourceName name what to copy FROM; `at` is REQUIRED (never a guessed placement).
  copy_chart: step('copy_chart', { sheet: SHEET_NAME, name: CHART_NAME, sourceSheet: SHEET_NAME, sourceName: CHART_NAME,
    at: { type: 'object', properties: { col: { type: 'integer', minimum: 0 }, row: { type: 'integer', minimum: 0 } }, required: ['col', 'row'], additionalProperties: false } },
  ['sheet', 'name', 'sourceSheet', 'sourceName', 'at']),
  // L-05/3: copy_sheet (sheets.cjs) -- the source sheet and the NEW name; the released sheet-name class on both (CONSTRAINTS: not the same name, case-insensitively)
  copy_sheet: step('copy_sheet', { sheet: SHEET_NAME, name: SHEET_NAME }, ['sheet', 'name']),
  // L-06/b: move_range -- the SAME shape as copy_range, no `expect` field (classify() builds it server-side, see the
  // XLSX_WRITE_ALLOWLIST comment above).
  move_range: step('move_range', { sheet: SHEET_NAME, range: RANGE, target: { type: 'string', pattern: '^[A-Z]{1,3}[1-9][0-9]{0,6}$' }, targetSheet: SHEET_NAME }, ['sheet', 'range', 'target']),
  // X-O07/3 (census not applicable -- same non-census release convention set_chart_style
  // above uses): delete_chart -- just sheet/name, no further fields.
  delete_chart: step('delete_chart', { sheet: SHEET_NAME, name: CHART_NAME }, ['sheet', 'name']),
  // L-11/2: filter_range (filter.cjs) -- sheet + range + the 1-based column inside the range + EXACTLY ONE criteria (CONSTRAINTS.filter_range names a missing /
  // second one). The measured shapes only: one plain value, two different plain values (xlOr), or two numeric comparisons (xlAnd).
  // GH #344 (internal tracker, docs/DS-9.3.5-COLOR-FILTER-WRITE-PROPOSAL.md §3): + colour { kind, rgb } -- the sixth,
  // mutually-exclusive alternative (filter.cjs's own criteriaProblem() enforces "exactly one"); no theme/tint/
  // indexed input in v1.
  filter_range: step('filter_range', { sheet: SHEET_ADDRESS, range: RANGE, field: { type: 'integer', minimum: 1, maximum: 18278 },
    value: { anyOf: [{ type: 'string', minLength: 1, maxLength: 255 }, { type: 'number' }] },
    // GH #301 D2: values 2..10 (3+ reads back as an xlFilterValues list); top n items; dynamic above / below average
    values: { type: 'array', minItems: 2, maxItems: 10, items: { anyOf: [{ type: 'string', minLength: 1, maxLength: 255 }, { type: 'number' }] } },
    and: { type: 'array', minItems: 2, maxItems: 2, items: { type: 'string', pattern: '^[<>]-?[0-9]+([.][0-9]+)?$' } },
    top: { type: 'integer', minimum: 1, maximum: 500 },
    dynamic: { enum: ['aboveAverage', 'belowAverage'] },
    colour: { type: 'object', properties: { kind: { enum: ['cellColor', 'fontColor'] }, rgb: { type: 'array', minItems: 3, maxItems: 3, items: { type: 'integer', minimum: 0, maximum: 255 } } }, required: ['kind', 'rgb'], additionalProperties: false } },
  ['sheet', 'range', 'field']),
  // GH #138 U1: set_defined_name / delete_defined_name (names.cjs) -- name + (set) an ABSOLUTE refersTo ('=Sheet!$A$1' / '=Sheet!$A$1:$B$2', quoted
  // sheet names) + optional scope; the identifier grammar, the reserved names and the reference shape are re-checked by the family's plan().
  set_defined_name: step('set_defined_name', { name: DEFINED_NAME, refersTo: { type: 'string', minLength: 2, maxLength: 300, pattern: FORMULA_PATTERN }, scope: SHEET_ADDRESS }, ['name', 'refersTo']),
  delete_defined_name: step('delete_defined_name', { name: DEFINED_NAME, scope: SHEET_ADDRESS }, ['name']),
  // L-18/1: delete_cells (delete-cells.cjs) -- the block to delete, the shift direction, and a retry-safety anchor
  // (the SAME { column|row, value } shape structure.cjs's insert/delete_rows/columns already uses, scoped to the
  // block's own band -- CONSTRAINTS does not check which of column/row is required for which shift; the family's
  // own plan() does, since it also enforces the anchor lying WITHIN the block's band). anchor.value is the value
  // of the cell DIRECTLY BELOW the block (shift 'up') / DIRECTLY TO ITS RIGHT (shift 'left'), in a column/row
  // that falls within the block's own band (the same 'NOW'-position convention as ROWS/COLS above, not the
  // 'at+count' insert-side one) -- it must be UNIQUE within that column/row, or the step refuses, named, rather
  // than guessing which occurrence was meant. If the block is at the very end of the sheet's data (nothing
  // below/right to name as an anchor), there is nothing to anchor on at all: the step refuses, named
  // (`xlsx-delete-cells-anchor-not-found`), by design -- this is not a gap to fill later.
  // Owner decision A (2026-11-02, owner channel): + a required `witness`, the same shape -- the value of the FIRST cell the
  // delete REMOVES (the block's first row for 'up' / first column for 'left'), in a column/row within the band.
  delete_cells: step('delete_cells', { sheet: SHEET_NAME, range: RANGE, shift: { enum: ['up', 'left'] },
    anchor: DELETE_CELLS_MARK, witness: DELETE_CELLS_MARK },
  ['sheet', 'range', 'shift', 'anchor', 'witness']),
  // GH #138 U2: set_print_titles / clear_print_titles (names.cjs planPrint) -- at least one of rows/columns for the set (CONSTRAINTS.set_print_titles);
  // the exact 'n:m' / 'A:B' two-part form, the reserved-name and another-scope rules are re-checked by the family's plan().
  set_print_titles: step('set_print_titles', { sheet: SHEET_ADDRESS, rows: ROWS_SPAN, columns: COLUMNS_SPAN }, ['sheet']),
  clear_print_titles: step('clear_print_titles', { sheet: SHEET_ADDRESS }, ['sheet']),
  // GH #138 U3: set_page_layout (page.cjs) -- sheet + at least one field (CONSTRAINTS.set_page_layout); margins in millimetres, the family's 200 mm cap
  set_page_layout: step('set_page_layout', { sheet: SHEET_ADDRESS, orientation: { enum: ['portrait', 'landscape'] }, printGridlines: { type: 'boolean' }, printHeadings: { type: 'boolean' },
    topMargin: PAGE_MARGIN, bottomMargin: PAGE_MARGIN, leftMargin: PAGE_MARGIN, rightMargin: PAGE_MARGIN }, ['sheet']),
  // GH #139 U2: move_chart (charts.cjs) -- the SAME `at` shape copy_chart already uses (cell-aligned,
  // offset always 0 at this boundary); the family's plan() re-checks the chart exists / is unambiguous.
  move_chart: step('move_chart', { sheet: SHEET_NAME, name: CHART_NAME,
    at: { type: 'object', properties: { col: { type: 'integer', minimum: 0 }, row: { type: 'integer', minimum: 0 } }, required: ['col', 'row'], additionalProperties: false } },
  ['sheet', 'name', 'at']),
  // GH #139 U3: insert_shape / insert_image (drawings-insert.cjs) -- geometry restricted to 'rect' (the family's
  // own GEOMETRIES, v1 scope); fill required, stroke OPTIONAL (v2, width the measured readable axis, colour
  // write-only -- both validated here so a malformed value fails at plan time, not silently written). `at` is the
  // SAME cell-aligned shape move_chart/copy_chart already use. `size` is points, a plain number here (the same
  // division layout_range's width/height and set_chart_style's outline.width already use -- this minimal
  // validator has no exclusiveMinimum; the family's own sizeProblem() is the layer that refuses <= 0, same
  // split everywhere else in this family).
  insert_shape: step('insert_shape', { sheet: SHEET_NAME, name: CHART_NAME, geometry: { enum: ['rect'] },
    at: { type: 'object', properties: { col: { type: 'integer', minimum: 0 }, row: { type: 'integer', minimum: 0 } }, required: ['col', 'row'], additionalProperties: false },
    size: { type: 'object', properties: { width: { type: 'number' }, height: { type: 'number' } }, required: ['width', 'height'], additionalProperties: false },
    fill: HEX_COLOR,
    stroke: { type: 'object', properties: { width: { type: 'number' }, color: HEX_COLOR }, required: ['width', 'color'], additionalProperties: false },
    // GH #302 G4: an optional paragraph list (shape-text.cjs owns the line-break / control / non-empty rules)
    text: SHAPE_TEXT },
  ['sheet', 'name', 'geometry', 'at', 'size', 'fill']),
  // GH #139 U3: insert_image -- PNG data URI ONLY (an http(s):// URL is refused at plan time by the family's own
  // plan(), never fetched; this schema's pattern already excludes it, so the refusal is REFUSED_SHAPE here, before
  // even reaching the family). maxLength: a 1 MiB PNG base64-encodes (with this prefix) to 1,398,126 characters
  // exactly -- 1,400,000 leaves a small, named margin, not an unbounded field.
  insert_image: step('insert_image', { sheet: SHEET_NAME, name: CHART_NAME,
    at: { type: 'object', properties: { col: { type: 'integer', minimum: 0 }, row: { type: 'integer', minimum: 0 } }, required: ['col', 'row'], additionalProperties: false },
    size: { type: 'object', properties: { width: { type: 'number' }, height: { type: 'number' } }, required: ['width', 'height'], additionalProperties: false },
    source: { type: 'string', pattern: '^data:image/png;base64,[A-Za-z0-9+/]+=*$', maxLength: 1400000 } },
  ['sheet', 'name', 'at', 'size', 'source']),
  // GH #137 U2: format_run (format-run.cjs) -- `runs` is the SAME { start, length, font } shape the family's
  // own plan() validates (start/length 1-based integers >= 1, maxItems 1024 matching RUN_MAP_CHAR_CEILING --
  // a run cannot be shorter than 1 character, so more than 1024 runs could not fit anyway; GH #364 raised
  // both this schema cap and RUN_MAP_CHAR_CEILING together from the prior 256). `font` carries
  // ONLY the family's 5 measured axes (bold, italic, name maxLength 100 -- the family's own cap, NOT
  // FORMAT_FONT's 31-char sheet-safe one, since a font name here is never used as a sheet/file name; size
  // [1,409]; color HEX_COLOR). The schema allows an EMPTY font object per run -- this minimal validator has
  // no "at least one of" keyword; the family's own runFontWant() refuses that, named, before dispatch (the
  // SAME split write_range's values/formulas correlation already uses).
  format_run: step('format_run', { sheet: SHEET_NAME, cell: CELL,
    runs: { type: 'array', minItems: 1, maxItems: 1024, items: {
      type: 'object',
      properties: { start: { type: 'integer', minimum: 1 }, length: { type: 'integer', minimum: 1 },
        font: { type: 'object', properties: { bold: { type: 'boolean' }, italic: { type: 'boolean' }, name: { type: 'string', minLength: 1, maxLength: 100 }, size: { type: 'number', minimum: 1, maximum: 409 }, color: HEX_COLOR }, additionalProperties: false } },
      required: ['start', 'length', 'font'], additionalProperties: false } } },
  ['sheet', 'cell', 'runs']),
  // GH #138 U4: set_print_fit (print.cjs) -- both numbers required together (the family's own wantBase() --
  // fitToWidth=fitToHeight=0 is fit-OFF, every other pair is fit-ON).
  set_print_fit: step('set_print_fit', { sheet: SHEET_NAME, fitToWidth: { type: 'integer', minimum: 0, maximum: 100 }, fitToHeight: { type: 'integer', minimum: 0, maximum: 100 } },
  ['sheet', 'fitToWidth', 'fitToHeight']),
  // set_header_footer: slot one of the family's 6 measured HF_SLOTS (headerWant()); value a non-empty code
  // (<=255 chars, the family's own cap) or null to clear the slot.
  set_header_footer: step('set_header_footer', { sheet: SHEET_NAME, slot: { enum: ['oddHeader', 'oddFooter', 'firstHeader', 'firstFooter', 'evenHeader', 'evenFooter'] },
    value: { anyOf: [{ type: 'string', minLength: 1, maxLength: 255 }, { type: 'null' }] } },
  ['sheet', 'slot', 'value']),
  // set_page_break: `at` accepts either shape here (a row number or a column letter) -- the family's own
  // breakWant() re-checks the axis<->at correlation and refuses a mismatched one, named ('at must be a row
  // number ... or a column letter'). `remove`, when given, must be exactly `true` (the family's own gate).
  set_page_break: step('set_page_break', { sheet: SHEET_NAME, axis: { enum: ['row', 'column'] },
    at: { anyOf: [{ type: 'integer', minimum: 1, maximum: 1048576 }, { type: 'string', pattern: '^[A-Z]{1,3}$' }] }, remove: { const: true } },
  ['sheet', 'axis', 'at']),
  // set_first_page_number: a positive integer (<=32767, the family's own cap) or null to clear the number.
  set_first_page_number: step('set_first_page_number', { sheet: SHEET_NAME, value: { anyOf: [{ type: 'integer', minimum: 1, maximum: 32767 }, { type: 'null' }] } },
  ['sheet', 'value']),
  // set_print_centering: exactly one of horizontal/vertical -- neither is required at THIS layer (CONSTRAINTS.
  // set_print_centering refuses zero or both, the SAME split set_page_layout's "at least one of" uses).
  set_print_centering: step('set_print_centering', { sheet: SHEET_NAME, horizontal: { type: 'boolean' }, vertical: { type: 'boolean' } },
  ['sheet']),
  // set_print_scale: the family's own pageWant() range (fit-OFF + this percentage, UI asc_SetPrintScale).
  set_print_scale: step('set_print_scale', { sheet: SHEET_NAME, scale: { type: 'integer', minimum: 10, maximum: 400 } },
  ['sheet', 'scale']),
  // set_paper_size: the EXACT editor menu the family's own PAPER table lists (owner OD-C/OD-A) -- any other
  // name is REFUSED_SHAPE here, before the family's own exact-mm lookup even runs.
  set_paper_size: step('set_paper_size', { sheet: SHEET_NAME, paper: { enum: ['US Letter', 'US Legal', 'A4', 'A5', 'B5', 'Envelope #10', 'Envelope DL', 'Tabloid', 'A3', 'Tabloid Oversize', 'ROC 16K', 'Envelope Choukei 3', 'Super B/A3'] } },
  ['sheet', 'paper']),
  // set_header_footer_flag: flag one of the family's 2 measured HF_FLAGS (pageWant()).
  set_header_footer_flag: step('set_header_footer_flag', { sheet: SHEET_NAME, flag: { enum: ['differentFirst', 'differentOddEven'] }, value: { type: 'boolean' } },
  ['sheet', 'flag', 'value']),
  // GH #140 U4: refresh_pivot (families/pivot-refresh.cjs FIELDS: pivot / sourceSheet / sourceRange) -- no layout, no aggregation key exists; the family's plan() re-checks the
  // range (a header row, 1..50 data rows, at least three columns)
  refresh_pivot: step('refresh_pivot', { pivot: PIVOT_NAME, sourceSheet: PIVOT_SOURCE_SHEET, sourceRange: RANGE }, ['pivot', 'sourceSheet', 'sourceRange']),
  // GH #140 U3: create_pivot (pivots.cjs) -- `name`: PIVOT_NAME, the family's own workbook-wide identity grammar.
  // `sheet`/`pivotSheet`: SHEET_NAME -- the family's own narrower "needs no quoting" grammar (pivots.cjs SHEET) is
  // re-checked by plan(), REFUSED_SHAPE, the SAME split every other sheet-carrying intent here already uses.
  // `range`: RANGE; the header-row/data-row-count/column-count shape (1..MAX_DATA_ROWS rows, >=3 columns) is the
  // family's own plan() territory, not duplicated here. rows/columns/sum: PIVOT_FIELD_HEADER. `at`: CELL -- the
  // family's own parseRange(at).count===1 check this already satisfies by construction.
  // GH #302 G3 (create_pivot v2, pivots-v2.cjs): rows / columns may be header LISTS, + pages (a list), data (1..4
  // { field, function }), layout, style; `columns` and `sum` are no longer schema-required -- the family's plan() owns
  // which shape is v1 (rows + columns + sum, one each) and which is v2 (data, no sum), and refuses a mix by name.
  create_pivot: step('create_pivot', { name: PIVOT_NAME, sheet: SHEET_NAME, range: RANGE,
    rows: { anyOf: [PIVOT_FIELD_HEADER, { type: 'array', minItems: 1, maxItems: 4, items: PIVOT_FIELD_HEADER }] },
    columns: { anyOf: [PIVOT_FIELD_HEADER, { type: 'array', minItems: 0, maxItems: 3, items: PIVOT_FIELD_HEADER }] },
    pages: { type: 'array', minItems: 0, maxItems: 3, items: PIVOT_FIELD_HEADER },
    sum: PIVOT_FIELD_HEADER,
    data: { type: 'array', minItems: 1, maxItems: 4, items: { type: 'object', properties: { field: PIVOT_FIELD_HEADER, function: { enum: PIVOT_FUNCTIONS } }, required: ['field', 'function'], additionalProperties: false } },
    layout: { enum: ['Compact', 'Outline', 'Tabular'] },
    style: { type: 'string', pattern: '^PivotStyle(Light|Medium|Dark)([1-9]|1[0-9]|2[0-8])$' },
    pivotSheet: SHEET_NAME, at: CELL },
  ['name', 'sheet', 'range', 'rows', 'pivotSheet', 'at']),
  // GH #301 D4: write_array_formula (array-formula.cjs) -- one formula over the area, the write_range formula rules
  write_array_formula: step('write_array_formula', { sheet: SHEET_ADDRESS, range: RANGE, formula: { type: 'string', minLength: 1, maxLength: MAX_FORMULA, pattern: FORMULA_PATTERN } }, ['sheet', 'range', 'formula']),
  // GH #300 K2: add_comment (comments.cjs) -- sheet, ONE cell, the text; NO author field (the session user is the author)
  add_comment: step('add_comment', { sheet: SHEET_ADDRESS, cell: CELL, text: COMMENT_TEXT }, ['sheet', 'cell', 'text']),
  // GH #348 / #349: edit_comment (the new text) / delete_comment (no text) -- sheet + ONE cell; NO author field either
  edit_comment: step('edit_comment', { sheet: SHEET_ADDRESS, cell: CELL, text: COMMENT_TEXT }, ['sheet', 'cell', 'text']),
  delete_comment: step('delete_comment', { sheet: SHEET_ADDRESS, cell: CELL }, ['sheet', 'cell']),
  // GH #350 / #351: reply_to_comment (the reply text; NO author field) / set_comment_resolved (a boolean)
  reply_to_comment: step('reply_to_comment', { sheet: SHEET_ADDRESS, cell: CELL, text: COMMENT_TEXT }, ['sheet', 'cell', 'text']),
  set_comment_resolved: step('set_comment_resolved', { sheet: SHEET_ADDRESS, cell: CELL, resolved: { type: 'boolean' } }, ['sheet', 'cell', 'resolved']),
  // GH #302 G4: set_shape_text (shape-text family) -- the whole text of one named shape, a paragraph list
  set_shape_text: step('set_shape_text', { sheet: SHEET_NAME, name: SHAPE_NAME, text: SHAPE_TEXT }, ['sheet', 'name', 'text']),
  // GH #433 U2: replace_shape_text (shape-text-replace family) -- a PARTIAL find/replace on one named
  // shape's text; expectedCount is the caller's own precondition proof (the family's plan()/schema
  // own the exact length/character ceilings, same discipline as replace_table_cell's currentText).
  // GH #433 U2 v2 (the review's own boundary, named in the description so a caller sees it before
  // writing, not after a surprising count mismatch): find is a literal SUBSTRING match, not a
  // whole-word one -- "80 pont" also matches inside "180 pontos". expectedCount guards against an
  // unexpected extra match, but the caller should pick a find text specific enough to avoid it.
  replace_shape_text: step('replace_shape_text', {
    sheet: SHEET_NAME, name: SHAPE_NAME,
    find: { type: 'string', minLength: 1, description: 'a literal SUBSTRING match (not whole-word) -- "80 pont" also matches inside "180 pontos"; pick text specific enough to avoid an unintended extra match, and let expectedCount catch any that slip through' },
    replace: { type: 'string' },
    expectedCount: { type: 'integer', minimum: 1, description: 'the exact number of times find must occur in the shape\'s text right now; a mismatch refuses the write, named, before any change' },
  }, ['sheet', 'name', 'find', 'replace', 'expectedCount']),
  // GH #302 G5: set_chart_point_data_label (chart-point-labels family) -- one point's four flags, read_charts' own names
  set_chart_point_data_label: step('set_chart_point_data_label', { sheet: SHEET_NAME, name: CHART_NAME,
    series: { type: 'integer', minimum: 0 }, point: { type: 'integer', minimum: 0 },
    labels: { type: 'object', properties: { showSerName: { type: 'boolean' }, showCatName: { type: 'boolean' }, showVal: { type: 'boolean' }, showPercent: { type: 'boolean' } },
      required: ['showSerName', 'showCatName', 'showVal', 'showPercent'], additionalProperties: false } },
  ['sheet', 'name', 'series', 'point', 'labels']),
  // GH #302 G7: set_shape_rotation (shape-rotation family) -- degrees, 0 <= rotation < 360 (read_drawings' own field name)
  set_shape_rotation: step('set_shape_rotation', { sheet: SHEET_NAME, name: CHART_NAME, rotation: { type: 'number', minimum: 0, exclusiveMaximum: 360 } }, ['sheet', 'name', 'rotation']),
  // GH #303 R1: set_sheet_visibility (sheet-visibility family) -- read_sheet_state's own two values
  set_sheet_visibility: step('set_sheet_visibility', { sheet: SHEET_NAME, visibility: { enum: ['visible', 'hidden'] } }, ['sheet', 'visibility']),
  // GH #300 L2: set_hyperlink / remove_hyperlink (hyperlinks-write.cjs) -- `cell` is ONE A1 cell. GH #353: the schema takes the
  // RANGE shape too (the pattern used to refuse a range with a nameless error); the family's plan() refuses it, named
  // (xlsx-hyperlink-range-unsupported -- the engine's SetHyperlink on a range is a silent no-op). GH #352: `address` (external) OR
  // `location` (internal: "Ref" / "Sheet!Ref" / "'Sheet'!Ref", LIVE-measured 2026-10-30) -- exactly one; both together
  // and neither are the family's own named refusals (the engine drops a location given next to an address).
  set_hyperlink: step('set_hyperlink', { sheet: SHEET_ADDRESS, cell: RANGE,
    // the link target is an absolute http(s) URL or a mailto: address -- the SAME pattern docx_execute_task's add_link
    // `href` enforces (docx-write-tools.cjs LINK_URL): every other scheme (javascript:, file: incl. UNC shares, data:,
    // a relative path, a bare host) is refused pre-dispatch, because the engine stores whatever string it is given
    // NO schema maxLength on address / location / tooltip: the family's plan() enforces its 2000 ceiling (MAX_ADDRESS /
    // MAX_LOCATION / MAX_TOOLTIP); a schema maxLength of 2000 breaks llama.cpp grammar parsing (see COMMENT_TEXT above)
    address: { type: 'string', minLength: 8,
      pattern: LINK_URL_PATTERN,
      description: 'absolute http:// or https:// URL, or a mailto: address (lower-case scheme), at most 2000 characters; no whitespace or control characters; every other scheme is refused' },
    location: { type: 'string', minLength: 1, description: 'at most 2000 characters' },
    tooltip: { type: 'string', minLength: 1, description: 'at most 2000 characters' } }, ['sheet', 'cell']),
  remove_hyperlink: step('remove_hyperlink', { sheet: SHEET_ADDRESS, cell: RANGE }, ['sheet', 'cell']),
  // GH #510: replace_cell_text (replace-text family) -- find / replace in the text of one range; matchCase / wholeCell are the only options the engine honours
  replace_cell_text: step('replace_cell_text', { sheet: SHEET_ADDRESS, range: RANGE, find: { type: 'string', minLength: 1, maxLength: 255 }, replace: { type: 'string', minLength: 1, maxLength: 255 }, matchCase: { type: 'boolean' }, wholeCell: { type: 'boolean' } }, ['sheet', 'range', 'find', 'replace']),
  // GH #298 D: create_table (tables-write.cjs) -- the range's first row is the header; name / style are not parameters
  create_table: step('create_table', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
  // GH #336 / #337: the table by NAME; at = the 1-based data row (rows) / column (columns) inside the table; current* = the table's current size (retry guard)
  insert_table_rows: step('insert_table_rows', { sheet: SHEET_ADDRESS, table: TABLE_NAME, at: TABLE_INDEX, count: TABLE_COUNT, currentRows: TABLE_INDEX }, ['sheet', 'table', 'at', 'count', 'currentRows']),
  delete_table_rows: step('delete_table_rows', { sheet: SHEET_ADDRESS, table: TABLE_NAME, at: TABLE_INDEX, count: TABLE_COUNT, currentRows: TABLE_INDEX }, ['sheet', 'table', 'at', 'count', 'currentRows']),
  insert_table_columns: step('insert_table_columns', { sheet: SHEET_ADDRESS, table: TABLE_NAME, at: TABLE_INDEX, count: TABLE_COUNT, currentColumns: TABLE_INDEX }, ['sheet', 'table', 'at', 'count', 'currentColumns']),
  delete_table_columns: step('delete_table_columns', { sheet: SHEET_ADDRESS, table: TABLE_NAME, at: TABLE_INDEX, count: TABLE_COUNT, currentColumns: TABLE_INDEX }, ['sheet', 'table', 'at', 'count', 'currentColumns']),
  // GH #332-#335: ONE property of one table by NAME (Bridge /19); header OFF and per-column totals functions are not offered.
  // GH #335 remainder: totals row value is now a plain boolean at the schema level -- the editor-level OFF round-trip
  // measured clean on LIVE (docs/evidence/gh335-totals-header-live-1-20261102.json), but the PRODUCT path stays gated:
  // the Bridge itself refuses value !== true on every revision shipped today (table-props.cjs classify()).
  set_table_style: step('set_table_style', { sheet: SHEET_ADDRESS, table: TABLE_NAME, style: TABLE_STYLE }, ['sheet', 'table', 'style']),
  set_table_flag: step('set_table_flag', { sheet: SHEET_ADDRESS, table: TABLE_NAME, flag: TABLE_FLAG, value: { type: 'boolean' } }, ['sheet', 'table', 'flag', 'value']),
  set_table_totals_row: step('set_table_totals_row', { sheet: SHEET_ADDRESS, table: TABLE_NAME, value: { type: 'boolean' } }, ['sheet', 'table', 'value']),
  rename_table: step('rename_table', { sheet: SHEET_ADDRESS, table: TABLE_NAME, name: TABLE_NAME }, ['sheet', 'table', 'name']),
  resize_table: step('resize_table', { sheet: SHEET_ADDRESS, table: TABLE_NAME, ref: RANGE }, ['sheet', 'table', 'ref']),
  // GH #354: set_header_footer_margin -- slot header | footer, millimetres in the family's own [0, 200] (layoutWant())
  set_header_footer_margin: step('set_header_footer_margin', { sheet: SHEET_NAME, slot: { enum: ['header', 'footer'] }, value: { type: 'number', minimum: 0, maximum: 200 } },
  ['sheet', 'slot', 'value']),
  // GH #355: set_page_order -- the two ST_PageOrder values of the model, in its own words
  set_page_order: step('set_page_order', { sheet: SHEET_NAME, order: { enum: ['downThenOver', 'overThenDown'] } },
  ['sheet', 'order']),
  // GH #338 / #342: protect_sheet -- passwordless; forbids names any of the 15 protection-read flags (true = forbidden), the rest the Excel default
  protect_sheet: step('protect_sheet', { sheet: SHEET_NAME, forbids: { type: 'object', properties: Object.freeze(Object.fromEntries(PROTECTION_FLAGS.map(f => [f, { type: 'boolean' }]))), additionalProperties: false } },
  ['sheet']),
  // GH #339: unprotect_sheet -- passwordless only (a credential-protected sheet is refused)
  unprotect_sheet: step('unprotect_sheet', { sheet: SHEET_NAME }, ['sheet']),
  // GH #340 / #341: set_cell_protection -- the xf locked and / or hidden of a range of an unprotected sheet
  set_cell_protection: step('set_cell_protection', { sheet: SHEET_NAME, range: RANGE, locked: { type: 'boolean' }, hidden: { type: 'boolean' } },
  ['sheet', 'range']),
  // GH #338-#342 remainder: protect_workbook / unprotect_workbook -- workbook-scoped, no args at all
  protect_workbook: step('protect_workbook', {}, []),
  unprotect_workbook: step('unprotect_workbook', {}, []),
  // autofilter/3: set_autofilter_range / remove_autofilter -- the SAME sheet/range shape as clear_filter, no criteria
  set_autofilter_range: step('set_autofilter_range', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
  remove_autofilter: step('remove_autofilter', { sheet: SHEET_ADDRESS, range: RANGE }, ['sheet', 'range']),
});

// ---- the supported-shape constraints a JSON Schema cannot state (each returns null or why) ----


function rangeProblem(range) {
  const g = parseRange(range);
  if (!g) return 'range must be a plain A1 range, top-left first';
  return g.count > MAX_CELLS ? `range has ${g.count} cells, over the ${MAX_CELLS} ceiling` : null;
}

/** A plain A1 range, no MAX_CELLS ceiling (set_print_area has none in the family, unlike write_range/merge/sort). */
const rangeShapeProblem = range => (parseRange(range) ? null : 'range must be a plain A1 range, top-left first');

const CONSTRAINTS = Object.freeze({
  write_range(s) {
    if (s.values === undefined && s.formulas === undefined) return 'values or formulas is required';
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    const fits = m => m === undefined || (m.length === g.rows && m.every(row => row.length === g.cols));
    if (!fits(s.values)) return `values must be a ${g.rows}x${g.cols} matrix matching ${s.range}`;
    if (!fits(s.formulas)) return `formulas must be a ${g.rows}x${g.cols} matrix matching ${s.range}`;
    return null;
  },
  insert_rows: s => sheetNameProblem(s.sheet),
  delete_rows: s => sheetNameProblem(s.sheet),
  rename_sheet: s => sheetNameProblem(s.sheet) || sheetNameProblem(s.name)
    || (s.name.toLowerCase() === s.sheet.toLowerCase() ? 'the new name equals the old one, case-insensitively' : null),
  unmerge_range: s => rangeProblem(s.range),
  set_chart_title: s => sheetNameProblem(s.sheet),
  format_range: s => rangeProblem(s.range)
    || (Object.keys(s.format).length !== 1 ? 'format must carry exactly one of numberFormat / border / fill / font / align / wrap (one key per step)' : null)
    || ('font' in s.format && Object.keys(s.format.font).length === 0 ? 'format.font must carry at least one of color, bold, italic, name, size, underline, strikeout' : null),
  merge_range(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    if (g.count < 2) return 'merge_range needs at least two cells';
    return s.across === true && g.cols < 2 ? 'merge_range across:true needs at least two columns (a single-column row has nothing to merge within itself)' : null;
  },
  sort_range(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    const single = s.keyColumn !== undefined || s.order !== undefined;
    if (single && s.keys !== undefined) return 'give either keys or keyColumn + order, not both';
    if (!single && s.keys === undefined) return 'sort_range needs keyColumn + order, or keys';
    if (single && (s.keyColumn === undefined || s.order === undefined)) return 'keyColumn and order go together';
    const cols = single ? [s.keyColumn] : s.keys.map(k => k.column);
    if (cols.some(c => colNum(c) < g.c1 || colNum(c) > g.c2)) return single ? 'keyColumn must be a column letter inside the range' : 'every key column must be a column letter inside the range';
    if (new Set(cols).size !== cols.length) return 'a key column may appear only once';
    const first = g.r1 + (s.hasHeaders ? 1 : 0);
    return g.r2 - first < 1 ? 'fewer than two data rows' : null;
  },
  // the family has no MAX_CELLS ceiling on the range; the rule's own value-level shape is checked by the schema
  // (CF_RULE) and, for anything the schema cannot express, the "alone" planner call
  add_conditional_format: () => null,
  set_print_area(s) {
    if (('range' in s) === ('areas' in s)) return 'exactly one of range or areas is required';
    const rep = s.replaces === undefined ? null : [].concat(s.replaces).map(rangeShapeProblem).find(Boolean);
    if (rep) return `replaces: ${rep}`;
    return s.range !== undefined ? rangeShapeProblem(s.range) : null;
  },
  layout_range(s) {
    if (('columns' in s) === ('rows' in s)) return 'requires exactly one of columns or rows';
    const props = ['width', 'height', 'hidden', 'autofit'].filter(k => k in s);
    if (props.length !== 1) return 'requires exactly one of width, height, hidden, autofit';
    const kind = 'columns' in s ? 'columns' : 'rows';
    const prop = props[0];
    if (prop === 'width' && kind !== 'columns') return 'width applies to columns';
    if (prop === 'height' && kind !== 'rows') return 'height applies to rows';
    if (prop === 'width' && !(s.width > 0 && s.width <= 255)) return 'width must be a number in (0, 255]';
    if (prop === 'height' && !(s.height > 0 && s.height <= 409)) return 'height must be a number in (0, 409]';
    return null;
  },
  // W1d (census ACCEPTED_WRITE)
  freeze_panes: s => (s.rows === undefined && s.columns === undefined ? 'requires rows and / or columns' : sheetNameProblem(s.sheet)),
  unfreeze_panes: s => sheetNameProblem(s.sheet),
  set_validation(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    if (s.type === 'list') {
      for (const k of ['operator', 'min', 'max', 'value']) if (k in s) return `type list does not take ${k}`;
      if (('items' in s) === ('listRange' in s)) return 'type list takes exactly one of items | listRange';
      if ('listRange' in s && !parseRange(s.listRange)) return 'listRange must be a plain A1 range';
      return null;
    }
    // L-22b/e: custom -- `formula` only; the bare-same-sheet-reference shape and its classification are the
    // family's own bareSameSheetRefProblem() call, at the "alone" planner step (not re-derived here).
    if (s.type === 'custom') {
      for (const k of ['operator', 'min', 'max', 'value', 'items', 'listRange']) if (k in s) return `type custom does not take ${k}`;
      if (s.formula === undefined) return 'type custom requires formula';
      return null;
    }
    for (const k of ['items', 'listRange', 'formula']) if (k in s) return `${k} belongs to type ${k === 'formula' ? 'custom' : 'list'}`;
    if (s.operator === undefined) return 'operator is required for type wholeNumber / decimal / textLength / time / date';
    if (['between', 'notBetween'].includes(s.operator)) {
      if ('value' in s) return `operator ${s.operator} takes min and max, not value`;
      if (s.min === undefined || s.max === undefined) return `operator ${s.operator} requires min and max`;
      // L-22a: min/max ORDER for type 'time' is the family's own timeRule() call (a day-fraction compare, not
      // this layer's string/number one) -- a bad order still refuses, just at the "alone" planner step below.
      if (!['time', 'date'].includes(s.type) && s.min > s.max) return 'min must be <= max';
    } else {
      if ('min' in s || 'max' in s) return `operator ${s.operator} takes value, not min / max`;
      if (s.value === undefined) return `operator ${s.operator} requires value`;
    }
    if (s.type === 'textLength' && [s.min, s.max, s.value].some(n => n !== undefined && n < 0)) return 'textLength bounds must be non-negative';
    if (!['decimal', 'time', 'date'].includes(s.type) && [s.min, s.max, s.value].some(n => n !== undefined && !Number.isInteger(n))) return `${s.type} bounds must be integers`;
    // L-22a: type 'time' must carry its bounds as the 24-hour TEXT the schema's VALIDATION_BOUND also accepts
    // (a plain number here would mean a different type was meant) -- the family's timeRule() re-checks the shape.
    if (s.type === 'time' && [s.min, s.max, s.value].some(n => n !== undefined && typeof n !== 'string')) return 'time bounds must be HH:MM or HH:MM:SS text';
    // L-22d: type 'date' must carry ISO 'YYYY-MM-DD' text; the family's dateRule() re-checks the calendar and the read-back rule.
    if (s.type === 'date' && [s.min, s.max, s.value].some(n => n !== undefined && typeof n !== 'string')) return 'date bounds must be YYYY-MM-DD text';
    if (!['time', 'date'].includes(s.type) && [s.min, s.max, s.value].some(n => typeof n === 'string')) return `${s.type} bounds must be numbers, not text`;
    return null;
  },
  clear_validation: s => rangeProblem(s.range),
  // the rule's own value-level shape is checked by the schema (CF_RULE), same as add_conditional_format
  delete_conditional_format: () => null,
  clear_filter(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    return g.r2 - g.r1 < 1 ? 'range requires a header row and at least one data row' : null;
  },
  clear_print_area: s => bareNameProblem(s.sheet),
  create_sheet: s => sheetNameProblem(s.name),
  rename_chart: s => sheetNameProblem(s.sheet) || (s.newName === s.name ? 'newName must be a chart name different from name' : null),
  set_chart_axis_title: s => sheetNameProblem(s.sheet),
  clear_range: s => rangeProblem(s.range),
  // X-O04/11: the schema enum already excludes the six internal-only targets; the released
  // targets diverge in shape from here on (gridlines: no fill, outline+axis required, no
  // seriesIndex; marker: seriesIndex required, at least one of fill/outline) -- the SAME per-target
  // divergence charts.cjs's own styleProblem() enforces, mirrored here because this is the schema
  // the product surface sees BEFORE the step ever reaches charts.cjs's plan().
  // X-O05/3: + gapOverlap (bar-only, checked later by classifyStyle against live chart data --
  // this layer only knows the shape) and seriesOrder (order is the whole permutation; its upper
  // bound and uniqueness are checked here since they are a self-contained array property, but its
  // LENGTH against the chart's actual series count is live-dependent, same split as charts.cjs's
  // own plan()/classify()).
  set_chart_style(s) {
    const why = sheetNameProblem(s.sheet);
    if (why) return why;
    if (s.target === 'gridlines') {
      if (s.fill !== undefined) return 'gridlines has no fill, only outline';
      if (s.outline === undefined) return 'outline is required for target gridlines';
      if (s.axis === undefined) return 'axis is required for target gridlines';
      if (s.seriesIndex !== undefined) return 'seriesIndex is not accepted for target gridlines';
      return null;
    }
    if (s.target === 'gapOverlap') {
      if (s.fill !== undefined || s.outline !== undefined) return 'gapOverlap has no fill/outline';
      if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
      if (s.seriesIndex !== undefined) return 'seriesIndex is not accepted for target gapOverlap';
      if (s.order !== undefined) return 'order is not accepted for target gapOverlap';
      if (s.gapWidth === undefined && s.overlap === undefined) return 'at least one of gapWidth/overlap is required';
      return null;
    }
    if (s.target === 'seriesOrder') {
      if (s.fill !== undefined || s.outline !== undefined) return 'seriesOrder has no fill/outline';
      if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
      if (s.seriesIndex !== undefined) return 'seriesIndex is not accepted for target seriesOrder -- order is the whole permutation';
      if (s.gapWidth !== undefined || s.overlap !== undefined) return 'gapWidth/overlap are not accepted for target seriesOrder';
      if (s.order === undefined) return 'order is required for target seriesOrder';
      if (!s.order.every(v => v < s.order.length)) return 'order must contain only integers in 0..length-1';
      if (new Set(s.order).size !== s.order.length) return 'order must not repeat a value (it must be a permutation)';
      return null;
    }
    // X-O05/5-C: markerSymbol/lineStyle are the SAME "own shape, return before the marker
    // fallback" pattern gapOverlap/seriesOrder already established -- both indexed (seriesIndex
    // required), neither has fill/outline/axis/gapWidth/overlap/order.
    if (s.target === 'markerSymbol') {
      if (s.fill !== undefined || s.outline !== undefined) return 'markerSymbol has no fill/outline';
      if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
      if (s.gapWidth !== undefined || s.overlap !== undefined || s.order !== undefined) return 'gapWidth/overlap/order are not accepted for target markerSymbol';
      if (s.dash !== undefined || s.smooth !== undefined) return 'dash/smooth are not accepted for target markerSymbol';
      if (s.seriesIndex === undefined) return 'seriesIndex is required for target markerSymbol';
      if (s.symbol === undefined && s.size === undefined) return 'at least one of symbol/size is required';
      return null;
    }
    if (s.target === 'lineStyle') {
      if (s.fill !== undefined || s.outline !== undefined) return 'lineStyle has no fill/outline';
      if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
      if (s.gapWidth !== undefined || s.overlap !== undefined || s.order !== undefined) return 'gapWidth/overlap/order are not accepted for target lineStyle';
      if (s.symbol !== undefined || s.size !== undefined) return 'symbol/size are not accepted for target lineStyle';
      if (s.seriesIndex === undefined) return 'seriesIndex is required for target lineStyle';
      if (s.dash === undefined && s.smooth === undefined) return 'at least one of dash/smooth is required';
      return null;
    }
    // GH #346 AUTO-REPAIR Egyseg 3: `dataPoint` is the SAME "own shape, return before the marker
    // fallback" pattern as markerSymbol/lineStyle above -- indexed TWICE over (seriesIndex AND
    // dataPointIndex, unlike every other indexed target here), at least one of fill/outline
    // required (the SAME shape `marker` below already has).
    if (s.target === 'dataPoint') {
      if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
      if (s.gapWidth !== undefined || s.overlap !== undefined || s.order !== undefined) return 'gapWidth/overlap/order are not accepted for target dataPoint';
      if (s.symbol !== undefined || s.size !== undefined || s.dash !== undefined || s.smooth !== undefined) return 'symbol/size/dash/smooth are not accepted for target dataPoint';
      if (s.seriesIndex === undefined) return 'seriesIndex is required for target dataPoint';
      if (s.dataPointIndex === undefined) return 'dataPointIndex is required for target dataPoint';
      if (s.fill === undefined && s.outline === undefined) return 'at least one of fill/outline is required';
      return null;
    }
    // target === 'marker' (the only remaining enum value after the six returns above)
    if (s.axis !== undefined) return 'axis is only accepted for target gridlines';
    if (s.symbol !== undefined || s.size !== undefined || s.dash !== undefined || s.smooth !== undefined) return 'symbol/size/dash/smooth are only accepted for target markerSymbol/lineStyle';
    if (s.dataPointIndex !== undefined) return 'dataPointIndex is only accepted for target dataPoint';
    if (s.seriesIndex === undefined) return 'seriesIndex is required for target marker';
    if (s.fill === undefined && s.outline === undefined) return 'at least one of fill/outline is required';
    return null;
  },
  // L-04: the column pair (the family's own gate carries every other refusal, named)
  // the same L-21 sheet-name rule as insert_rows / delete_rows (this release merged after L-21 retired SHEET_BARE here)
  insert_columns: s => sheetNameProblem(s.sheet),
  delete_columns: s => sheetNameProblem(s.sheet),
  // L-05: the family's own gate carries every other refusal, named (a sheet a formula names, an unreadable dependent axis)
  delete_sheet: s => sheetNameProblem(s.sheet),
  // L-05/2: the family's own gate carries the rest, named (xlsx-move-reference-not-found, a sheet that is not there)
  move_sheet(s) {
    const why = sheetNameProblem(s.sheet);
    if (why) return why;
    if ((s.before !== undefined) === (s.after !== undefined)) return 'exactly one of before / after must name the reference sheet';
    const ref = s.before !== undefined ? s.before : s.after;
    return sheetNameProblem(ref) || (ref.toLowerCase() === s.sheet.toLowerCase() ? 'a sheet cannot be moved relative to itself' : null);
  },
  // L-07: the family's own gate carries the rest, named (a chart of that name with another identity, a chart that is not there, an unmeasured data shape)
  set_chart(s) {
    const why = bareNameProblem(s.sheet) || rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    return g.r2 - g.r1 < 1 || g.c2 - g.c1 < 1 ? 'range requires a header row, a category column and data' : null;
  },
  set_chart_legend: s => sheetNameProblem(s.sheet),
  // L-06: the family's own gate carries the rest, named (an overlap on the same sheet, an occupied target, a merged cell, a formula that leaves the sheet, a dependent reaching a block)
  copy_range: s => sheetNameProblem(s.sheet) || (s.targetSheet === undefined ? null : sheetNameProblem(s.targetSheet)) || rangeProblem(s.range),
  // X-O07/4b: the family's own plan()/intentProblem() carries every other refusal (source
  // ambiguity, dest==source, at bounds) -- this re-checks both sheet names at the SAME
  // "alone" planner layer insert_columns/delete_columns above already use.
  copy_chart: s => sheetNameProblem(s.sheet) || sheetNameProblem(s.sourceSheet),
  // L-05/3: the family's own gate carries the rest, named (a target name that exists and differs, an image / shape source, a pivot, an unproven runtime)
  copy_sheet: s => sheetNameProblem(s.sheet) || sheetNameProblem(s.name)
    || (s.name.toLowerCase() === s.sheet.toLowerCase() ? 'the copy name equals the source name, case-insensitively' : null),
  // L-06/b: the SAME shape as copy_range's own constraint -- the family's own gate/classify() carry
  // every other refusal (overlap, occupied target, merged cell, a formula that leaves the sheet, a
  // dependent reaching a block, a blank source with nothing to build a fresh expectation from).
  move_range: s => sheetNameProblem(s.sheet) || (s.targetSheet === undefined ? null : sheetNameProblem(s.targetSheet)) || rangeProblem(s.range),
  // X-O07/3: no further cross-field shape to check -- the ambiguous/not-found/runtime-gate
  // checks are all live-dependent (charts.cjs's own classifyDelete), same split plan()/classify()
  // already uses throughout this family.
  delete_chart: s => bareNameProblem(s.sheet),
  // L-11/2: only the range shape here; the family's plan() (which validateWriteRequest runs next) owns the cross-field rules -- a header row and a data row,
  // `field` inside the range columns, exactly one of value / values / and, plain values -- so they are not duplicated.
  filter_range: s => rangeProblem(s.range),
  // GH #138 U1: the scope (a sheet name) only; the family's plan() owns the name grammar, the reserved names and the ABSOLUTE-reference rule
  set_defined_name: s => ('scope' in s ? bareNameProblem(s.scope) : null),
  delete_defined_name: s => ('scope' in s ? bareNameProblem(s.scope) : null),
  // L-18/1: only the sheet/range shape here; the family's own plan() (the "alone" planner call) owns the cross-field
  // rules -- shift enum, anchor.column/row matching shift, anchor within the block's own band, anchor.value shape.
  delete_cells: s => sheetNameProblem(s.sheet) || rangeProblem(s.range),
  // GH #138 U2: at least one of rows/columns for the set (freeze_panes' own CONSTRAINTS pattern); clear takes sheet only
  set_print_titles: s => (s.rows === undefined && s.columns === undefined ? 'requires at least one of rows or columns' : sheetNameProblem(s.sheet)),
  clear_print_titles: s => sheetNameProblem(s.sheet),
  // GH #138 U3: at least one field; the family's plan() re-checks the values
  set_page_layout: s => (['orientation', 'printGridlines', 'printHeadings', 'topMargin', 'bottomMargin', 'leftMargin', 'rightMargin'].some(k => s[k] !== undefined) ? sheetNameProblem(s.sheet) : 'requires orientation, printGridlines, printHeadings and / or a margin'),
  // GH #139 U2: sheet only -- the schema's { col, row } shape already rules out a non-integer / negative
  // coordinate (copy_chart's own CONSTRAINTS does not re-check `at` either, for the same reason).
  move_chart: s => sheetNameProblem(s.sheet),
  // GH #139 U3: sheet only -- the schema's enum/pattern/{col,row}/{width,height} shapes already rule out an
  // unsupported geometry, a malformed colour or a non-positive size is left to the family's own plan()
  // (sizeProblem), the SAME split move_chart's CONSTRAINTS uses for `at`.
  insert_shape: s => sheetNameProblem(s.sheet),
  insert_image: s => sheetNameProblem(s.sheet),
  // GH #137 U2: sheet only -- the schema's integer/enum/HEX_COLOR shapes already rule out a malformed run;
  // overlap between runs, an out-of-text-bounds run and an empty font object are all the family's own
  // plan()/gate() territory (the "alone" planner call), never re-derived here.
  format_run: s => sheetNameProblem(s.sheet),
  // GH #138 U4: sheet only for 7 of the 8 -- the schema's enum/integer/const shapes already require every
  // other field together where the family needs them (set_print_fit's both numbers, set_header_footer's
  // slot+value, set_page_break's axis+at, set_first_page_number's value, set_print_scale's scale,
  // set_paper_size's paper, set_header_footer_flag's flag+value). The axis<->at type correlation and the
  // exact-mm paper lookup stay the family's own plan()/pageWant() territory, never re-derived here.
  set_print_fit: s => sheetNameProblem(s.sheet),
  set_header_footer: s => sheetNameProblem(s.sheet),
  set_page_break: s => sheetNameProblem(s.sheet),
  set_first_page_number: s => sheetNameProblem(s.sheet),
  // set_print_centering: exactly one of horizontal/vertical -- the ONE correlation this family's shape needs
  // that the other 7 don't (centerWant()'s own "give exactly one of" refusal, mirrored here at REFUSED_SHAPE
  // so a zero- or both-given step fails before any dispatch, not just at the family's own gate).
  set_print_centering: s => sheetNameProblem(s.sheet) || (['horizontal', 'vertical'].filter(k => s[k] !== undefined).length !== 1 ? 'set_print_centering requires exactly one of horizontal / vertical' : null),
  set_print_scale: s => sheetNameProblem(s.sheet),
  set_paper_size: s => sheetNameProblem(s.sheet),
  set_header_footer_flag: s => sheetNameProblem(s.sheet),
  // GH #140 U4: the range shape only; the family's plan() owns the header / data-row / column-count rules, and its classify() the pivot lookup + the header match
  refresh_pivot: s => rangeProblem(s.sourceRange),
  // GH #140 U3: sheet AND pivotSheet (two sheet-carrying fields, unlike every other entry here) -- the schema's
  // string/pattern shapes already rule out a malformed name/range/field/cell; the family's own plan() (PLAN_CHECKS)
  // owns the cross-field correlations (three distinct header names, the "needs no quoting" sheet grammar, the
  // range's row/column-count shape, `at` being exactly one cell).
  create_pivot: s => sheetNameProblem(s.sheet) || sheetNameProblem(s.pivotSheet),
  // GH #301 D4: the sheet/range shape here; the family's own plan() owns the area size and the formula rules
  write_array_formula: s => rangeProblem(s.range),
  // GH #300 K2: the family's own plan() owns the text rules (printable + line breaks, the ceiling)
  add_comment: s => sheetNameProblem(s.sheet),
  edit_comment: s => sheetNameProblem(s.sheet),
  delete_comment: s => sheetNameProblem(s.sheet),
  reply_to_comment: s => sheetNameProblem(s.sheet),
  set_comment_resolved: s => sheetNameProblem(s.sheet),
  set_shape_text: s => sheetNameProblem(s.sheet),
  // GH #433 U2: the sheet-name shape only; the family's own plan() owns find/replace length + control-
  // character rules and the expectedCount ceiling.
  replace_shape_text: s => sheetNameProblem(s.sheet),
  set_chart_point_data_label: s => sheetNameProblem(s.sheet),
  set_shape_rotation: s => sheetNameProblem(s.sheet),
  set_sheet_visibility: s => sheetNameProblem(s.sheet),
  // GH #300 L2: the sheet-name shape only; the family's own plan() owns the single-cell/address-required/
  // location-vs-address and the occupied-cell rules
  set_hyperlink: s => sheetNameProblem(s.sheet),
  remove_hyperlink: s => sheetNameProblem(s.sheet),
  // GH #510: the range and sheet-name shapes; the family's own plan() owns the find / replace rules
  replace_cell_text: s => rangeProblem(s.range) || sheetNameProblem(s.sheet),
  // GH #298 D: the range and sheet-name shapes; the family's own plan() owns the header-row / ceiling rules
  create_table: s => rangeProblem(s.range) || sheetNameProblem(s.sheet),
  // GH #336 / #337: the sheet-name shape; the family's own plan() owns the table-name / index / count / size rules
  insert_table_rows: s => sheetNameProblem(s.sheet),
  delete_table_rows: s => sheetNameProblem(s.sheet),
  insert_table_columns: s => sheetNameProblem(s.sheet),
  delete_table_columns: s => sheetNameProblem(s.sheet),
  // GH #332-#335: the sheet-name shape (and the new range's shape); the family's own plan() owns the style / flag / name / ref rules
  set_table_style: s => sheetNameProblem(s.sheet),
  set_table_flag: s => sheetNameProblem(s.sheet),
  set_table_totals_row: s => sheetNameProblem(s.sheet),
  rename_table: s => sheetNameProblem(s.sheet),
  resize_table: s => rangeProblem(s.ref) || sheetNameProblem(s.sheet),
  // GH #354/#355: sheet only -- the schema's enum/number bounds already require the rest; layoutWant() re-checks
  set_header_footer_margin: s => sheetNameProblem(s.sheet),
  set_page_order: s => sheetNameProblem(s.sheet),
  protect_sheet: s => sheetNameProblem(s.sheet),
  unprotect_sheet: s => sheetNameProblem(s.sheet),
  set_cell_protection: s => rangeProblem(s.range) || sheetNameProblem(s.sheet) || (s.locked === undefined && s.hidden === undefined ? 'set_cell_protection needs locked and / or hidden' : null),
  protect_workbook: () => null,
  unprotect_workbook: () => null,
  // autofilter/3: the SAME shape check as clear_filter -- a plain A1 range with a header row and at least one data row
  set_autofilter_range(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    return g.r2 - g.r1 < 1 ? 'range requires a header row and at least one data row' : null;
  },
  remove_autofilter(s) {
    const why = rangeProblem(s.range);
    if (why) return why;
    const g = parseRange(s.range);
    return g.r2 - g.r1 < 1 ? 'range requires a header row and at least one data row' : null;
  },
});

// a step that changes the coordinates / sheet graph the other steps would be resolved against: the only step.
// L-19 C (owner-decision C, 2026-10-17): delete_rows is the one exception -- it may repeat within a task, each
// step's anchor read against the state the task's own earlier steps already produced (adapter.cjs planOperations
// carries the same homogeneity rule; the BATCHED_REPEATABLE check right below refuses any OTHER mix).
const SOLE_STEP = Object.freeze(['protect_sheet', 'unprotect_sheet', 'set_cell_protection', 'protect_workbook', 'unprotect_workbook', 'set_table_style', 'set_table_flag', 'set_table_totals_row', 'rename_table', 'resize_table', 'insert_rows', 'insert_columns', 'delete_columns', 'rename_sheet', 'create_sheet', 'delete_sheet', 'move_sheet', 'copy_range', 'copy_sheet', 'move_range', 'delete_cells', 'write_array_formula', 'add_comment', 'edit_comment', 'delete_comment', 'reply_to_comment', 'set_comment_resolved', 'insert_table_rows', 'delete_table_rows', 'insert_table_columns', 'delete_table_columns', 'set_sheet_visibility', 'replace_cell_text']);

// the only intent allowed to repeat within one task (L-19 C): every OTHER step of a multi-step task must be the
// same intent, or the task is refused -- delete_rows may not share a task with any other intent, including itself
// mixed with a structural sibling (insert_rows etc., already caught by SOLE_STEP above).
const BATCHED_REPEATABLE = Object.freeze(['delete_rows']);

// ---- the refusal stages ----

const xlsxRouted = () => new Set(require('./tools.cjs').xlsxRoutedIntents());
// R3b U5: the DOCX intent catalogue is loaded only by this cross-format refusal, never on a normal XLSX call.
const docxRouted = () => { const docxIntents = require('../adapters/docx/intents.cjs'); return new Set(Array.isArray(docxIntents.INTENTS) ? docxIntents.INTENTS.map(r => r.intent) : Object.keys(docxIntents.INTENTS)); };
// R3b U7: the XLSX tool's own refusal stages, in order, between its allowlist and the shared READ-operation /
// unknown-intent tail (write-intent.cjs classifyIntent).
const XLSX_INTENT_STAGES = Object.freeze([
  { code: 'REFUSED_TEMPORARY_BOUNDARY', has: intent => Object.prototype.hasOwnProperty.call(TEMPORARY_BOUNDARY, intent),
    reason: (intent, index) => `step ${index}: ${intent} depends on the temporary direct-internal boundary ${TEMPORARY_BOUNDARY[intent]} (migrated in M11.5, not released)` },
  { code: 'REFUSED_NOT_ALLOWLISTED', has: intent => xlsxRouted().has(intent),
    reason: (intent, index) => `step ${index}: ${intent} is a routed XLSX intent outside the first WRITE release allowlist` },
  { code: 'REFUSED_CROSS_FORMAT', has: intent => docxRouted().has(intent),
    reason: (intent, index) => `step ${index}: ${intent} is a DOCX intent (DOCX_WRITE_ACCEPTED is empty; docx_execute_task is withheld)` },
]);

/** The class of one step's intent in the XLSX WRITE tool: null = allowlisted, else the refusal. */
function intentRefusal(intent, index) {
  return classifyIntent(intent, index, { allowlist: XLSX_WRITE_ALLOWLIST, stages: XLSX_INTENT_STAGES });
}

/**
 * validateWriteRequest(args) -> { ok:true, fileId, task, plannedOperations } | refusal (never throws).
 * Every refusal is PRE_DISPATCH and refuses the WHOLE task. Codes: INVALID_ARGS | CREDENTIAL_FIELD |
 * REQUESTER_OVERRIDE | ROUTE_OVERRIDE | UNKNOWN_FIELD | MALFORMED_TASK | EMPTY_TASK | LIMIT | REFUSED_UNKNOWN_INTENT |
 * REFUSED_NOT_ALLOWLISTED | REFUSED_TEMPORARY_BOUNDARY | REFUSED_CROSS_FORMAT | REFUSED_READ_OPERATION | REFUSED_SHAPE |
 * REFUSED_COMPOSITION.
 */
function validateWriteRequest(args) {
  // the shared envelope: task.id before task.verifyStoredContent (GH #76 MODEL 1, owner decision 2026-10-18: opt-in,
  // task-level, default false -- see docs/GH76-VERIFY-STORED-CONTENT-OPTION-DESIGN.md)
  const envelope = checkWriteEnvelope(args);
  if (envelope.refusal) return envelope.refusal;
  const { task } = envelope;
  for (const [i, s] of task.steps.entries()) {
    const notObject = stepObjectRefusal(s, i);
    if (notObject) return notObject;
    const cls = intentRefusal(s.intent, i);
    if (cls) return cls;
    if (s.intent === 'format_range' && s.format && typeof s.format === 'object' && !Array.isArray(s.format)) {
      const held = Object.keys(s.format).filter(k => !FORMAT_RANGE_RELEASED_KEYS.includes(k));
      if (held.length) return refuse('REFUSED_TEMPORARY_BOUNDARY', `step ${i}: format_range -- format.${held.join(', format.')} is not released on the product surface (format_range is released with format.numberFormat, format.border, format.fill, format.font, format.align and format.wrap only; the rest of format_range stays behind the release boundary ${TEMPORARY_BOUNDARY.format_range})`, { stepIndex: i, intent: s.intent });
    }
    const schemaRefusal = stepSchemaRefusal(STEP_SCHEMAS[s.intent], s, i);
    if (schemaRefusal) return schemaRefusal;
    const shapeRefusal = stepShapeRefusal(s, i, CONSTRAINTS[s.intent](s));
    if (shapeRefusal) return shapeRefusal;
    // the canonical planner on the step ALONE (pure): its per-value refusals (e.g. formula-like / number-like text)
    // are shape refusals too -- the single source of those rules stays the adapter
    const planRefusal = stepPlanRefusal(s, i, xlsxAdapter.planOperations({ steps: [s] }));
    if (planRefusal) return planRefusal;
  }
  const sole = task.steps.findIndex(s => SOLE_STEP.includes(s.intent));
  if (sole >= 0 && task.steps.length > 1) return refuse('REFUSED_COMPOSITION', `step ${sole}: ${task.steps[sole].intent} must be the only step of its task`, { stepIndex: sole, intent: task.steps[sole].intent });
  if (task.steps.length > 1) {
    const batched = task.steps.findIndex(s => BATCHED_REPEATABLE.includes(s.intent));
    if (batched >= 0 && task.steps.some(s => s.intent !== task.steps[batched].intent)) {
      return refuse('REFUSED_COMPOSITION', `step ${batched}: ${task.steps[batched].intent} may only share a task with other ${task.steps[batched].intent} steps`, { stepIndex: batched, intent: task.steps[batched].intent });
    }
  }
  // the canonical planner, pre-dispatch (pure: no session) -- the same call the executor makes in-session
  const planned = xlsxAdapter.planOperations(task);
  const composition = taskPlanRefusal(planned);
  if (composition) return composition;
  return Object.freeze({ ok: true, fileId: args.fileId, task: toExecutorTask(task), plannedOperations: planned.operations.length });
}

/** The MCP inputSchema: fileId + the canonical task, each step one of the six explicit step schemas. */
function inputSchema() {
  return {
    type: 'object',
    properties: {
      fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of the target XLSX file' },
      task: { type: 'object', properties: { id: ID, steps: { type: 'array', minItems: 1, maxItems: MAX_STEPS,
        items: { oneOf: XLSX_WRITE_ALLOWLIST.map(i => STEP_SCHEMAS[i]) } },
        // GH #76 MODEL 1 (owner decision 2026-10-18): opt-in post-close stored-content verification, default false
        verifyStoredContent: { type: 'boolean', description: 'after a confirmed save, verify the stored content via a fresh, independent read before returning (default false; adds ~11-13.5s)' } },
        required: ['steps'], additionalProperties: false },
    },
    required: ['fileId', 'task'],
    additionalProperties: false,
  };
}

module.exports = { FORMAT_RANGE_RELEASED_KEYS, TEMPORARY_BOUNDARY, STEP_SCHEMAS, CONSTRAINTS, SOLE_STEP, BATCHED_REPEATABLE, validateWriteRequest, intentRefusal, inputSchema };
