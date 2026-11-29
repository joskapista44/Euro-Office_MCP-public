'use strict';

const { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal } = require('./paragraph-lookup.cjs');
const { norm, blockText, resolveTextUnit, pendingRevisionCarryAt, selectorTextOverlapsPendingChange, trackedChangesListOf } = require('../inventory.cjs');
const { resolveStableTarget } = require('../resolver.cjs');
// GH #324/follow-up: the SAME language-tag shape define_style/modify_style already refuses pre-
// dispatch (style-definition.cjs) -- ONE constant, not a second copy, so the two families cannot
// drift apart on what counts as a valid tag.
const { LANGUAGE_PATTERN } = require('./style-definition.cjs');

/**
 * DOCX `formatting` family: format_text (M4 Wave 1).
 *
 * EXTRACT_SEMANTICS from the source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   wanted      docx-session-formatting.cjs normalizeWanted / semanticMatches (same keys, same
 *               comparison rules: case-insensitive names, 0.01 numeric tolerance)
 *   lower       coedit-docx-formatting.cjs:45 (exact unique range; run properties on the range,
 *               paragraph properties on its paragraph, style only if the document has it)
 *   L1          docx-session-formatting.cjs:98-102 the wanted formatting is observed
 *   integral    docx-session-formatting.cjs:103-108 PRIMITIVE_INTEGRAL (preservation audit): the
 *               target text is still there exactly once AND the live round-trip is safe
 *               (docx-round-trip-safety.cjs verifyLiveRoundTrip: every OTHER paragraph/heading
 *               survives, table shapes and images survive). NOT the rewrite's seven run properties.
 *
 * W1.1 -- a substring target (`matchText`, source docx-agent-w012-live-lowering.cjs:36-43):
 *   target      the PARENT paragraph/heading by the semantic selector (or ref), then the LITERAL
 *               matchText exactly once inside it. More than once in the parent -> FAIL_CLOSED (the
 *               source has no occurrence parameter). The owner's contract (W1.1 point 9) replaces
 *               the source's global-uniqueness rule: the paragraph context discriminates, so the
 *               same text in ANOTHER paragraph is not an ambiguity -- but the parent paragraph's own
 *               text must be addressable once in the whole document (the write finds it by Search).
 *   observe     the needle-free run list of the fresh LIVE read (inventory block.runs): the range's
 *               formatting is the composition of the runs it overlaps. Runs that disagree = MIXED
 *               (a definite, not-terminal state); a run whose property is unread = UNKNOWN
 *               (not provable -> FAIL_CLOSED). No run list (a non-run child) -> FAIL_CLOSED.
 *   write       one callCommand through the common dispatch: the parent by its exact text, then
 *               ApiParagraph.Search(matchText) exactly once; text properties on that range,
 *               paragraph properties on the paragraph (source coedit-docx-formatting.cjs:45 parity).
 *   L1 / L2     the range itself, from the runs -- never a whole-paragraph property.
 *   L3          the whole-paragraph integral set above, PLUS per character: outside the range all
 *               seven text properties unchanged, inside it every NON-requested one unchanged, and
 *               every other paragraph's run formatting unchanged. (Stronger than the source, which
 *               checks text only -- W1.1 point 11 / 13.)
 *
 * W-08 (zero internal tracker, this session): font colour / highlight / vertical alignment (sub-
 * /superscript) added to the SAME pipeline as the other TEXT_KEYS -- measured PUBLIC r/w on both
 * ApiRun and run.GetTextPr() (ApiTextPr): SetColor/GetColor, SetHighlight/GetHighlight,
 * SetVertAlign/GetVertAlign. The call is direct on `range`, the SAME way SetBold/SetFontFamily
 * already are (not through GetTextPr()) -- both paths exist per the measurement, this one matches
 * the existing style.
 *
 * CORRECTED after the FIRST LIVE acceptance: the first attempt's SetColor argument
 * used `Api.CreateColorFromRGB`, cross-referenced from an XLSX probe (xlsx-m7-s22-font-values-
 * probe.live.cjs) -- that constructor DOES NOT EXIST on the DOCX Builder (measured: TypeError).
 * LIVE-measured DOCX colour constructors: Api.RGB, Api.RGBA, Api.HexColor, Api.CreateRGBColor,
 * Api.AutoColor, Api.ThemeColor, Api.CreatePresetColor; `range.SetColor(Api.HexColor('RRGGBB'))`
 * is the one actually measured working (docx-w08-getcolor-shape-probe, w08-colorshape2). Whether
 * ApiRange.SetColor accepts anything beyond this is NOT-MEASURED and not assumed.
 *
 * GetColor's return shape is ALSO now measured, not hypothesized: on a run with no explicit colour
 * it returns `null` (a definite, observable state -- 'auto', not "unobservable"); after a write it
 * returns an ApiColor object whose GetHex() gives '#RRGGBB' and IsAutoColor() a boolean. GetRGB()
 * returns an {r,g,b} OBJECT, not a number or string -- the first hypothesis's speculative branches
 * (GetRGB as number/string, GetR/GetG/GetB, bare r/g/b properties) were all unmeasured guesses and
 * are removed; colorHex now reads exactly the measured shape (null -> 'auto', IsAutoColor() -> same,
 * else GetHex()). Highlight and vertAlign's plain-string hypothesis was CONFIRMED correct by the
 * same LIVE run (GetHighlight()/GetVertAlign() echo back what was set; the fixture's own default is
 * 'none' / 'baseline').
 * W-09 (indentation + shading, implementation phase + the matrix probe it asked for):
 *   indentLeft/indentRight/indentFirstLine, like spaceBefore/spaceAfter, are POINTS externally and
 *   twips (`* 20` / `/ 20`) at the Builder boundary -- not a new unit family, the existing one
 *   (measured: `SetIndLeft(720)` round-trips as 720 in the saved `<w:ind>`, i.e. the Builder's own
 *   unit is twips already). A negative indentFirstLine is accepted as-is (hanging indent); the
 *   Builder itself stores it as `w:hanging` in the file -- the adapter does not special-case it.
 *   shading is a 6-digit hex string (e.g. "FFFF00"), rejected otherwise -- measured: the ONLY
 *   call shape that does not silently write the wrong colour is `SetShd('clear', r, g, b)` with
 *   r/g/b as separate integers; every hex-string variant of SetShd wrote black (or white) WITHOUT
 *   throwing, so the hex-to-RGB split happens here, never passed through as a string.
 */

const BOOLEAN_KEYS = Object.freeze(['bold', 'italic', 'underline', 'strike']);
const NUMBER_KEYS = Object.freeze(['fontSize', 'spaceBefore', 'spaceAfter', 'lineSpacing', 'indentLeft', 'indentRight', 'indentFirstLine', 'characterSpacing']);
// lineHeight is NOT in NUMBER_KEYS -- it is handled exclusively by the lineSpacingRule pairing check
// below (normalizeWanted), which also enforces the cross-field rule NUMBER_KEYS' uniform loop cannot.
const NAME_KEYS = Object.freeze(['fontFamily', 'style', 'language']);
const ALIGNMENTS = Object.freeze(['left', 'right', 'center', 'justify']);
const HEX_RE = /^#[0-9a-fA-F]{6}$/;
const HIGHLIGHT_VALUES = Object.freeze(['none', 'black', 'blue', 'cyan', 'darkBlue', 'darkCyan', 'darkGray', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'green', 'lightGray', 'magenta', 'red', 'white', 'yellow']);
const VERT_ALIGN_VALUES = Object.freeze(['baseline', 'subscript', 'superscript']);
const SHADING_KEY = 'shading';
const SHADING_HEX_RE = /^[0-9a-fA-F]{6}$/;
// W-09 (tabs / per-side border / pagination flags, W09-1a..1e MEASURED):
// tab align and border style are each restricted to the ONE value this session's own LIVE probes
// measured -- 'center'/'decimal' tab alignment and any border style other than 'single' are
// explicitly NOT MEASURED (the design doc's own point 4) and refused, not guessed.
// GH #290 (docs/evidence/gh290-paragraph-format-public-api-20261021.json): 'center' is stored and survives a reopen ->
// released; 'decimal' (and an unknown value) is silently stored as 'left', and SetTabs ignores a leader -> still refused.
// Border 'none' writes an explicit w:val="none" (the other sides unchanged) -> released; double/dotted/dashed/thick are
// silently stored as 'none' (the border disappears) -> still refused.
const TAB_ALIGNS = Object.freeze(['left', 'right', 'center']);
const BORDER_STYLES = Object.freeze(['single', 'none']);
const BORDER_SIDES = Object.freeze(['Top', 'Bottom', 'Left', 'Right']);
const BORDER_KEYS = Object.freeze(BORDER_SIDES.map(s => `border${s}`));
// GH #314 (LIVE-measured): a paragraph border's `space` (the gap between the
// border line and the text) is stored by the DS rounded DOWN to whole millimeters first, then
// rounded to the nearest point for the OOXML attribute -- round(floor(requested * 25.4/72) * 72/25.4),
// silently (no call ever throws), confirmed by a full 0..31 sweep + the earlier 4/32/-1 probe. Only
// 12 point-values are exactly reachable this way (0..11mm); sending a TARGET value directly often
// lands on a DIFFERENT one (e.g. 12 -> 11). BORDER_SPACE_WRITE_INPUT maps each reachable target to
// the MEASURED, smallest input that round-trips to exactly that target -- the write side always
// sends the INPUT (SPACE_WRITE_INPUT[requested]), never the requested value itself. Keys and values
// are both points; the keys are the only values `format.border<Side>.space` accepts (enforced in
// docx-write-tools.cjs's formatGridProblem, which imports BORDER_SPACE_POINTS from here so the
// accepted list and the write-side table can never drift apart).
const BORDER_SPACE_WRITE_INPUT = Object.freeze({ 0: 0, 3: 3, 6: 6, 9: 9, 11: 12, 14: 15, 17: 18, 20: 20, 23: 23, 26: 26, 28: 29, 31: 32 });
const BORDER_SPACE_POINTS = Object.freeze(Object.keys(BORDER_SPACE_WRITE_INPUT).map(Number));
// PAGINATION_KEYS do NOT join BOOLEAN_KEYS: that loop blindly coerces any value with Boolean(),
// which would silently accept `false` as a request -- clearing (false) is explicitly NOT
// MEASURED (design doc point 4) and must be refused with a named reason, not silently no-op'd.
const PAGINATION_KEYS = Object.freeze(['keepNext', 'keepLines', 'pageBreakBefore', 'widowControl']);
// GH #315: `lineSpacingRule` ('exact' | 'atLeast') + `lineHeight` (points) -- paragraph-level, the
// SAME `paraPr.SetSpacingLine` call the existing `lineSpacing` (GH #231b, 'auto' rule only) already
// uses, with a DIFFERENT rule argument. Deliberately MUTUALLY EXCLUSIVE with `lineSpacing`: both set
// the SAME underlying property, and a request naming both would be ambiguous about which rule wins
// (plan() refuses the combination, named, rather than picking one silently). `lineSpacingRule` is
// NOT accepted as 'auto' here -- that case is `lineSpacing`'s own, existing, measured path; this pair
// exists ONLY for the two rules `lineSpacing` cannot express.
// LIVE-MEASURED: the twips hypothesis (ECMA-376 §17.3.1.33, w:spacing/@w:line twentieths-of-a-point
// whenever lineRule != 'auto') HOLDS -- GetSpacingLineValue() == written-points*20 for all 10 tested
// (value, rule) pairs, AND GetSpacingLineRule() returns exactly the written rule string. See
// docx-driver.cjs's READ side and docs/GH315-GH318-LINE-HEIGHT-CHARACTER-SPACING-PLAN.md section 3.
const LINE_SPACING_RULES = Object.freeze(['exact', 'atLeast']);
// GH #318: `characterSpacing` (points, may be negative -- OOXML allows condensed text) -- RUN-level,
// via `range.GetTextPr().SetSpacing()`. Unlike color/highlight/vertAlign (measured to work BOTH
// directly on `range` and via `GetTextPr()`), `SetSpacing`/`GetSpacing` are only LIVE-confirmed to
// EXIST on ApiTextPr (docs/evidence/gh292s8-style-unset-probe-20261022.json, "ZQ292e textpr methods")
// -- never measured directly on ApiRange, so this always goes through GetTextPr(), the SAME
// defensive path `language` already uses for the identical reason (SetLanguage is ApiTextPr-only too).
// LIVE-MEASURED (same evidence as above): the twips hypothesis (ECMA-376 §17.3.2.34, w:spacing/
// @w:val) HOLDS -- GetSpacing() == written-points*20 across all 5 tested points, negative and
// explicit-zero included.
// GH #483 U4: `noProof` is a KNOWN key (schema-accepted, see docx-write-tools.cjs's own
// FORMAT_TEXT_VALUE) but NEVER one normalizeWanted() below lets through to a write -- it is listed
// here only so the generic `unknown format properties` branch never fires for it, letting the
// DEDICATED, named rejection below run instead.
const KNOWN_KEYS = Object.freeze([...BOOLEAN_KEYS, ...NUMBER_KEYS, ...NAME_KEYS, 'alignment', 'color', 'highlight', 'vertAlign', SHADING_KEY, 'tabs', ...BORDER_KEYS, ...PAGINATION_KEYS, 'lineSpacingRule', 'lineHeight', 'noProof']);
// shading compares like a NAME_KEY (case-insensitive string) without joining NAME_KEYS itself --
// NAME_KEYS also drives normalizeWanted's blind trim-and-accept loop, and shading must instead be
// format-validated (SHADING_HEX_RE) and rejected outright when malformed (measured: a malformed
// SetShd argument silently writes the wrong colour instead of throwing -- the adapter must not
// repeat that at its own boundary).
const CASE_INSENSITIVE_KEYS = Object.freeze([...NAME_KEYS, SHADING_KEY]);
const FORMATTABLE_KINDS = Object.freeze(['paragraph', 'heading']);
// GH #318 (CANDIDATE): characterSpacing is run-level (ApiTextPr.SetSpacing), the same bucket as
// color/highlight/vertAlign -- this list is what splitWanted() uses to route a matchText (range)
// write's keys to the text-run compare (rangeState/charFormats) instead of the paragraph compare.
const TEXT_KEYS = Object.freeze(['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'language', 'color', 'highlight', 'vertAlign', 'characterSpacing']);
// W-09's new fields, for L3's own extension below -- every OTHER paragraph's state on these
// keys must be unchanged (the whole-paragraph L3 previously only checked TEXT/EXISTENCE
// survival of other paragraphs, never their format -- this is new coverage, scoped to exactly
// these new keys, not a retroactive fix of the pre-existing fields).
const NEW_PARA_LEVEL_KEYS = Object.freeze(['tabs', ...BORDER_KEYS, ...PAGINATION_KEYS]);
// GH #290: L3 on the OTHER paragraphs also compares the explicit (direct) pagination state -- a stray explicit `false`
// reads exactly like an absent flag through the boolean keys
const L3_PARA_LEVEL_KEYS = Object.freeze([...NEW_PARA_LEVEL_KEYS, 'paginationDirect']);

/** W-09 shading: absent -> nothing; else exactly six hex digits (an optional leading '#'), upper-cased. */
function normalizeShading(value) {
  if (value == null) return { ok: true, value: undefined };
  const hex = String(value).trim().replace(/^#/, '');
  if (!SHADING_HEX_RE.test(hex)) return { ok: false, detail: 'shading must be a 6-digit hex colour (e.g. "FFFF00")' };
  return { ok: true, value: hex.toUpperCase() };
}

/** W-09 tabs: an array of {pos (points, >= 0), align}. align restricted to TAB_ALIGNS -- a tab
 * leader is NOT accepted at all (the MEASURED write never passes one; NOT MEASURED for v1).
 * GH #290 F-02 (docs/evidence/gh290-paragraph-format-public-api-20261021.json P3): an EMPTY list removes the paragraph's own
 * tabs (SetTabs([], []) -- no w:tabs stored, the read gives []); a tab the paragraph's style defines is not touched. */
function normalizeTabs(value) {
  if (value == null) return { ok: true, value: undefined };
  if (!Array.isArray(value)) return { ok: false, detail: 'tabs must be an array of {pos, align} ([] removes the paragraph\'s own tabs)' };
  const out = [];
  for (const t of value) {
    if (!t || typeof t !== 'object') return { ok: false, detail: 'each tabs entry must be an object {pos, align}' };
    const pos = Number(t.pos);
    if (!Number.isFinite(pos) || pos < 0) return { ok: false, detail: 'tabs[].pos must be a non-negative number (points)' };
    const align = String(t.align == null ? '' : t.align).trim();
    if (!TAB_ALIGNS.includes(align)) return { ok: false, detail: `tabs[].align must be one of ${TAB_ALIGNS.join(', ')} (decimal is silently stored as left by the editor -- refused)` };
    out.push({ pos, align });
  }
  return { ok: true, value: out };
}

/** W-09 border side: {style (restricted to BORDER_STYLES), size (points, > 0), color (#RRGGBB)}. */
function normalizeBorderSide(key, value) {
  if (value == null) return { ok: true, value: undefined };
  if (!value || typeof value !== 'object' || Array.isArray(value)) return { ok: false, detail: `${key} must be an object {style, size, color}` };
  const style = String(value.style == null ? '' : value.style).trim();
  if (!BORDER_STYLES.includes(style)) return { ok: false, detail: `${key}.style must be one of ${BORDER_STYLES.join(', ')} (double/dotted/dashed/thick are silently stored as none by the editor -- refused)` };
  // GH #290: 'none' removes the side (an explicit w:val="none", which also overrides a border the style defines)
  if (style === 'none') {
    if (Object.keys(value).some(k => k !== 'style')) return { ok: false, detail: `${key} {style: 'none'} takes no size or color` };
    return { ok: true, value: { style: 'none', size: 0, color: '000000' } };
  }
  const size = Number(value.size);
  if (!Number.isFinite(size) || size <= 0) return { ok: false, detail: `${key}.size must be a positive number (points)` };
  // stored WITHOUT the leading '#' -- matches both the driver read's own shape (borderSideFormat
  // builds a bare 6-hex-digit string from r/g/b) and the write site's slice(0,2)/slice(2,4)/
  // slice(4,6) RGB split (SetTopBorder etc. take separate r/g/b ints, like SetShd already does)
  const color = String(value.color == null ? '' : value.color);
  if (!HEX_RE.test(color)) return { ok: false, detail: `${key}.color must be #RRGGBB` };
  const out = { style, size, color: color.replace(/^#/, '').toUpperCase() };
  // GH #314: optional, points -- the exact 12-value allowlist is enforced at the MCP tool layer
  // (docx-write-tools.cjs's formatGridProblem, the quantization-artifact convention GH #232
  // already uses for size/tabs); here only basic shape is refused, the same split that size's
  // own positivity check (above) already has against the 1/8-point grid check at that same layer.
  if (value.space !== undefined) {
    const space = Number(value.space);
    if (!Number.isFinite(space) || space < 0) return { ok: false, detail: `${key}.space must be a non-negative number (points)` };
    out.space = space;
  }
  return { ok: true, value: out };
}

/** W-09 tabs deep-equality: same length, each entry's pos within 0.01pt and align exact. */
function tabsEqual(actual, wanted) {
  if (!Array.isArray(actual) || actual.length !== wanted.length) return false;
  return wanted.every((w, i) => actual[i] && Number.isFinite(Number(actual[i].pos)) && Math.abs(Number(actual[i].pos) - w.pos) < 0.01 && actual[i].align === w.align);
}

/** W-09 border side deep-equality: style exact, size within 0.01pt, color case-insensitive.
 * GH #314 R1 review (LIVE-measured): `space`, when requested, matches EITHER of the two MEASURED
 * states a read can land on -- the requested value R itself (the stored, post-reopen value, once
 * BORDER_SPACE_WRITE_INPUT[R] has round-tripped through the DS's own mm-rounding), OR
 * BORDER_SPACE_WRITE_INPUT[R] (the IN-SESSION value: ParaPr.ToJSON() echoes the raw input sent to
 * SetTopBorder/etc BEFORE a save+reopen, never the rounded one -- LIVE-measured, R1 review: a real
 * write of space 11 verified L1 FAIL in-session while the saved XML already read "11" correctly).
 * verifyPrimitive runs in BOTH shapes depending on when it is called relative to a save, and this
 * is the only way it can be right in both. Any OTHER value is a genuine mismatch. */
function borderSideEqual(actual, wanted) {
  if (!actual || typeof actual !== 'object') return false;
  // GH #290: a removed side is an explicit 'none' (size / colour carry nothing); an ABSENT side is not proof -- the
  // paragraph's style may define a border there
  if (wanted.style === 'none') return actual.style === 'none';
  const base = actual.style === wanted.style && Number.isFinite(Number(actual.size)) && Math.abs(Number(actual.size) - wanted.size) < 0.01 && String(actual.color || '').toUpperCase() === wanted.color.toUpperCase();
  if (!base || wanted.space === undefined) return base;
  // typeof-gated, NOT Number(actual.space): borderSideFormat reports an unreadable/absent space as
  // `null`, and Number(null) is 0 -- coercing it would make a requested space of 0 false-match an
  // UNKNOWN value instead of correctly failing as unproven.
  if (typeof actual.space !== 'number' || !Number.isFinite(actual.space)) return false;
  const preRoundtripInput = BORDER_SPACE_WRITE_INPUT[wanted.space];
  return actual.space === wanted.space || (preRoundtripInput !== undefined && actual.space === preRoundtripInput);
}

/** Source normalizeWanted, plus an explicit refusal of anything it would silently drop. */
/** W-08's three new keys, split out to keep normalizeWanted's own complexity down (
 * the same remedy X-P02 used). Mutates `out`; returns an error detail string, or null on success. */
function normalizeW08(format, out) {
  if (format.color != null) {
    const c = String(format.color);
    if (!HEX_RE.test(c)) return 'color must be #RRGGBB';
    out.color = c.toUpperCase();
  }
  if (format.highlight != null) {
    const h = String(format.highlight);
    if (!HIGHLIGHT_VALUES.includes(h)) return `highlight must be one of ${HIGHLIGHT_VALUES.join(', ')}`;
    out.highlight = h;
  }
  if (format.vertAlign != null) {
    const v = String(format.vertAlign);
    if (!VERT_ALIGN_VALUES.includes(v)) return `vertAlign must be one of ${VERT_ALIGN_VALUES.join(', ')}`;
    out.vertAlign = v;
  }
  return null;
}

function normalizeWanted(format) {
  if (!format || typeof format !== 'object' || Array.isArray(format)) return { ok: false, detail: 'format must be an object' };
  // GH #483 U4: `noProof` is REFUSED here, unconditionally, BEFORE any engine call is even
  // attempted -- not a defensive "no such setter" check like `language`'s own pattern above (U1
  // already confirmed there is no SetNoProof at all, LIVE), and not something a successful-looking
  // call could silently undo either: U2c (LIVE, a write to a DIFFERENT paragraph) and the
  // follow-up x2t-only round-trip (docx -> internal binary -> docx, the JS editor never touched)
  // both confirmed the document server's own converter drops EVERY existing `w:noProof`
  // mark on EVERY save, independent of what this write does or whether it even reaches the engine.
  // A write here would therefore never be a genuine, lasting primitive -- refused, named, never a
  // silent no-op (the whole `format` object is refused, the SAME "one bad field refuses the whole
  // step" discipline every other check in this function already follows, e.g. lineSpacingRule/
  // lineHeight above).
  if ('noProof' in format) return { ok: false, detail: 'noproof-not-preserved-by-engine: the document server silently discards any noProof mark on save (confirmed at the converter level, independent of this write) -- never written' };
  const unknown = Object.keys(format).filter(k => !KNOWN_KEYS.includes(k));
  if (unknown.length) return { ok: false, detail: `unknown format properties: ${unknown.join(', ')}` };
  const out = {};
  for (const k of BOOLEAN_KEYS) if (k in format) out[k] = Boolean(format[k]);
  for (const k of NUMBER_KEYS) {
    if (format[k] == null) continue;
    const n = Number(format[k]);
    if (!Number.isFinite(n)) return { ok: false, detail: `${k} must be a number` };
    out[k] = n;
  }
  for (const k of NAME_KEYS) if (format[k] != null) out[k] = String(format[k]).trim();
  // GH #324 follow-up: `language` is a NAME_KEY (trimmed above like fontFamily/style), but unlike
  // those two it has an engine-enforced shape -- SetLanguage on an invalid-looking tag is a silent
  // no-op (measured at the style layer; the run-level setter is the SAME ApiTextPr call, see the
  // module comment above), so an unchecked write here would look APPLIED and do nothing.
  if (out.language != null && !LANGUAGE_PATTERN.test(out.language)) return { ok: false, detail: `language must be a BCP-47-ish language tag (e.g. 'hu-HU', 'en')` };
  if (format.alignment != null) {
    const a = String(format.alignment).toLowerCase();
    if (!ALIGNMENTS.includes(a)) return { ok: false, detail: `alignment must be one of ${ALIGNMENTS.join(', ')}` };
    out.alignment = a;
  }
  // GH #315: lineSpacingRule + lineHeight are a PAIR -- neither means anything alone (the rule with
  // no height, or a height with an implicit, ambiguous rule). Mutually exclusive with `lineSpacing`
  // (GH #231b): both write the SAME paraPr.SetSpacingLine call, and naming both would leave it
  // undefined which rule/value actually lands.
  if (format.lineSpacingRule != null || format.lineHeight != null) {
    if ('lineSpacing' in format) return { ok: false, detail: 'lineSpacingRule/lineHeight cannot be combined with lineSpacing -- they set the same property with a different rule' };
    if (format.lineSpacingRule == null || format.lineHeight == null) return { ok: false, detail: 'lineSpacingRule and lineHeight must be given together' };
    const r = String(format.lineSpacingRule);
    if (!LINE_SPACING_RULES.includes(r)) return { ok: false, detail: `lineSpacingRule must be one of ${LINE_SPACING_RULES.join(', ')}` };
    const h = Number(format.lineHeight);
    if (!Number.isFinite(h)) return { ok: false, detail: 'lineHeight must be a number' };
    out.lineSpacingRule = r;
    out.lineHeight = h;
  }
  const w08err = normalizeW08(format, out);
  if (w08err) return { ok: false, detail: w08err };
  const shading = normalizeShading(format.shading);
  if (!shading.ok) return shading;
  if (shading.value !== undefined) out.shading = shading.value;
  const tabsR = normalizeTabs(format.tabs);
  if (!tabsR.ok) return tabsR;
  if (tabsR.value !== undefined) out.tabs = tabsR.value;
  for (const k of BORDER_KEYS) {
    const r = normalizeBorderSide(k, format[k]);
    if (!r.ok) return r;
    if (r.value !== undefined) out[k] = r.value;
  }
  // W-09 pagination flags: a real boolean only (never coerced). GH #290: `false` is released -- SetKeepNext(false) etc.
  // write an explicit w:val="false", which overrides a style that sets the flag (Heading 1 keepNext, measured). GH #290 F-07
  // (LIVE, docs/evidence/gh289-290-remaining-probe-20261023.json): SetWidowControl(false) the same (stored, kept after a reopen).
  for (const k of PAGINATION_KEYS) {
    if (format[k] == null) continue;
    if (typeof format[k] !== 'boolean') return { ok: false, detail: `${k} must be a boolean` };
    out[k] = format[k];
  }
  if (Object.keys(out).length === 0) return { ok: false, detail: 'empty format' };
  return { ok: true, wanted: Object.freeze(out) };
}

/**
 * Source semanticMatches. A wanted property the live read did not return AT ALL (undefined) is
 * UNOBSERVABLE, not a mismatch. W-09 (tabs / border sides): `null` here is a DEFINITE "not set"
 * state (no w:tabs / no that pBdr side), not unobservable -- UNLIKE every other field here,
 * where `null` still means unreadable. Checked BEFORE the generic null-is-unobservable branch.
 */
function compare(actual, wanted) {
  const missing = [];
  const unobservable = [];
  for (const [k, v] of Object.entries(wanted)) {
    // GH #315: lineHeight only MEANS something when the rule in play (the wanted/preserved pairing)
    // is exact/atLeast -- on an 'auto' rule it is simply not applicable, same as how a preservation
    // re-check of an untouched paragraph carries its BEFORE-state's own 'auto' rule as `wanted`.
    // Checked BEFORE the generic undefined-is-unobservable gate right below, the same way
    // PAGINATION_KEYS' false-flag case is (its own comment above: "checked BEFORE the generic
    // null-is-unobservable branch"). A DIFFERENT observed rule than requested already proves a
    // mismatch without needing the paired height value to be independently readable.
    if (k === 'lineHeight') {
      if (wanted.lineSpacingRule !== 'exact' && wanted.lineSpacingRule !== 'atLeast') continue; // not applicable -- no verdict
      const observedRule = actual && actual.lineSpacingRule;
      if (observedRule !== wanted.lineSpacingRule) { missing.push({ property: k, expected: v, actual: actual ? actual[k] : undefined }); continue; }
      if (!actual || actual[k] === undefined) { unobservable.push(k); continue; }
      if (!Number.isFinite(Number(actual[k])) || Math.abs(Number(actual[k]) - Number(v)) > 0.01) missing.push({ property: k, expected: v, actual: actual[k] });
      continue;
    }
    if (!actual || actual[k] === undefined) { unobservable.push(k); continue; }
    if (k === 'tabs') {
      if (!tabsEqual(actual[k], v)) missing.push({ property: k, expected: v, actual: actual[k] });
      continue;
    }
    if (BORDER_KEYS.includes(k)) {
      if (!borderSideEqual(actual[k], v)) missing.push({ property: k, expected: v, actual: actual[k] });
      continue;
    }
    // GH #290: a `false` flag is proven only by an EXPLICIT direct false (the driver's paginationDirect) -- an absent
    // flag reads false but the paragraph's style may set it (Heading 1 keepNext), so it is not the requested state
    if (PAGINATION_KEYS.includes(k) && v === false) {
      const dv = actual.paginationDirect ? actual.paginationDirect[k] : undefined;
      if (dv === undefined) unobservable.push(k);
      else if (dv !== false) missing.push({ property: k, expected: false, actual: dv === null ? 'absent (the style may set it)' : dv });
      continue;
    }
    if (actual[k] === null) { unobservable.push(k); continue; }
    if (CASE_INSENSITIVE_KEYS.includes(k)) {
      if (String(actual[k]).trim().toLowerCase() !== String(v).trim().toLowerCase()) missing.push({ property: k, expected: v, actual: actual[k] });
    } else if (NUMBER_KEYS.includes(k)) {
      if (!Number.isFinite(Number(actual[k])) || Math.abs(Number(actual[k]) - Number(v)) > 0.01) missing.push({ property: k, expected: v, actual: actual[k] });
    } else if (actual[k] !== v) {
      missing.push({ property: k, expected: v, actual: actual[k] });
    }
  }
  return { ok: missing.length === 0 && unobservable.length === 0, missing, unobservable };
}

function plan(step, index) {
  let matchText;
  if (step.matchText !== undefined) {
    if (typeof step.matchText !== 'string' || step.matchText === '' || !step.matchText.trim()) return { ok: false, detail: `step ${index}: matchText must be a non-empty string` };
    matchText = step.matchText;
  }
  // GH #388: targets ONE of several occurrences of matchText in the SAME paragraph (1-based, the
  // SAME shape comment-write.cjs's add_comment_on_match already ships). Meaningless without
  // matchText (there is no "occurrence" of a whole-paragraph target) -- refused, named.
  let occurrence;
  if (step.occurrence !== undefined) {
    if (matchText === undefined) return { ok: false, detail: `step ${index}: occurrence requires matchText` };
    if (!Number.isInteger(step.occurrence) || step.occurrence < 1) return { ok: false, detail: `step ${index}: occurrence must be a positive integer (1-based)` };
    occurrence = step.occurrence;
  }
  if (!step.selector || typeof step.selector !== 'object') return { ok: false, detail: `step ${index}: format_text requires a selector${matchText !== undefined ? ' (the parent paragraph of matchText)' : ''}` };
  if (step.selector.contains === true) return { ok: false, detail: `step ${index}: format_text on a contained substring is not migrated in M4 Wave 1` };
  const w = normalizeWanted(step.format);
  if (!w.ok) return { ok: false, detail: `step ${index}: ${w.detail}` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: 'format_text',
      selector: step.selector,
      ...(matchText !== undefined ? { matchText } : {}),
      ...(occurrence !== undefined ? { occurrence } : {}),
      format: w.wanted,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

/**
 * The selector this operation resolves by. A ref names an earlier operation's semantic result; the
 * adapter planner records that operation's planned semantic text as `op.refText` (adapter.cjs), and
 * resolve() cross-checks it against the ref's actual evidence.
 */
function effectiveSelector(op) {
  if (op.selector && op.selector.ref !== undefined) return typeof op.refText === 'string' ? { text: op.refText } : null;
  return op.selector;
}

function resolveFormattable(primary, selector) {
  if (!selector) return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
  const r = resolveStableTarget(primary, selector);
  if (r.ok && !FORMATTABLE_KINDS.includes(r.target.kind)) {
    return { ok: false, target: null, selector, ambiguity: 'UNSUPPORTED_TARGET_KIND', kind: r.target.kind };
  }
  return r;
}

/**
 * GH #479 U3 (reusing the U1 mechanism text.cjs's own rewrite_paragraph already has, past its
 * resolution-independent core -- inventory.cjs's `pendingRevisionCarryAt`, never a new
 * mechanism): does this format_text op's own target -- the SAME block `classifyInner` already
 * resolves via `resolveFormattable(primary, effectiveSelector(op))`, whether the op formats the
 * WHOLE block or a range inside it (a range's target IS the containing block; the range itself
 * is a sub-selection within it, not a different resolution) -- carry one of the document's
 * pending revisions. `carries: null` (never guessed into `false`) when the target cannot be
 * resolved this way at all -- SCOPED, NAMED, NOT silently widened: a list-item target (resolved
 * instead via `successorUnit`, a different path that never produces a top-level blockIndex) is
 * NOT covered here, so it stays at the unconditional blanket refusal below, exactly as before
 * this round -- a known, named boundary, not a guess.
 */
function diagnosePendingRevisionGate(primary, op) {
  const selector = effectiveSelector(op);
  const r = resolveFormattable(primary, selector);
  // GH #479 U3 v3 (a LIVE finding): a selector that does not
  // resolve here (e.g. the target paragraph the pending revision itself altered, GH #393DEL's
  // own live text) previously ALWAYS reported `target-unresolved`, letting adapter.cjs's r7 rule
  // override the public reason with this family's own generic not-found message, masking the
  // pending-revisions cause entirely -- the SAME overlap check text.cjs's own
  // selectorOverlapsPendingChange already did for rewrite_paragraph, reused here verbatim via
  // inventory.cjs's `selectorTextOverlapsPendingChange` (never a new mechanism).
  const selText = selector && typeof selector.text === 'string' ? selector.text : '';
  const overlapReason = () => (selectorTextOverlapsPendingChange(primary.document, primary.blocks, selText) ? 'target-in-pending-change' : 'target-unresolved');
  if (!r.ok) return { carries: null, reason: overlapReason() };
  const blockIndex = (primary.blocks || []).indexOf(r.target);
  if (blockIndex < 0) return { carries: null, reason: overlapReason() };
  return pendingRevisionCarryAt(primary.document, primary.blocks, blockIndex);
}

function rewriteTargetCarriesPendingRevision(primary, op) {
  return diagnosePendingRevisionGate(primary, op).carries;
}

const isRange = op => typeof op.matchText === 'string';
const splitWanted = wanted => ({
  text: Object.fromEntries(Object.entries(wanted).filter(([k]) => TEXT_KEYS.includes(k))),
  para: Object.fromEntries(Object.entries(wanted).filter(([k]) => !TEXT_KEYS.includes(k))),
});
const occurrences = (hay, needle) => (needle ? String(hay).split(needle).length - 1 : 0);

/** The effective text formatting of every character of a covered block (from its runs). */
function charFormats(block) {
  if (!block || !Array.isArray(block.runs) || typeof block.liveText !== 'string') return null;
  const out = [];
  for (const r of block.runs) for (let i = r.start; i < r.end; i += 1) out[i] = r.format;
  return out.length === block.liveText.length ? out : null;
}

/** The start index of the `n`-th (1-based) NON-OVERLAPPING occurrence of `needle` in `hay` -- the
 * SAME left-to-right, non-overlapping match `occurrences()` above already counts (so the two never
 * disagree on what "occurrence n of n" means). -1 if there is no such occurrence. */
function nthOccurrenceStart(hay, needle, n) {
  let at = 0;
  for (let i = 1; i <= n; i += 1) {
    const idx = hay.indexOf(needle, at);
    if (idx < 0) return -1;
    if (i === n) return idx;
    at = idx + needle.length;
  }
  return -1;
}

/**
 * The formatting of the exact range `matchText` inside `block`, composed from the runs it overlaps.
 * Per text key: `format[k]` when every character agrees; `mixed` when they disagree; `unknown` when
 * any character's run did not return the property.
 *
 * GH #388: `occurrence` (1-based, optional) targets ONE of several occurrences in the same
 * paragraph -- without it, more than one is still refused, named (now naming the escape hatch);
 * with it, out-of-range is refused, named, the SAME shape comment-write.cjs's add_comment_on_match
 * already uses for the identical situation.
 */
function rangeState(block, matchText, occurrence) {
  const chars = charFormats(block);
  if (!chars) return { ok: false, reason: 'range-format-unobservable' };
  const n = occurrences(block.liveText, matchText);
  if (n === 0) return { ok: false, reason: 'range-absent' };
  if (occurrence === undefined) {
    if (n > 1) return { ok: false, reason: 'range-ambiguous-in-paragraph-use-occurrence', occurrences: n };
  } else if (occurrence > n) {
    return { ok: false, reason: `occurrence-out-of-range:${occurrence}/${n}`, occurrences: n };
  }
  const start = nthOccurrenceStart(block.liveText, matchText, occurrence === undefined ? 1 : occurrence);
  const end = start + matchText.length;
  const format = {};
  const mixed = [];
  const unknown = [];
  for (const k of TEXT_KEYS) {
    const vals = chars.slice(start, end).map(f => f[k]);
    if (vals.some(v => v === undefined || v === null)) unknown.push(k);
    else if (vals.every(v => JSON.stringify(v) === JSON.stringify(vals[0]))) format[k] = vals[0];
    else mixed.push(k);
  }
  return { ok: true, start, end, format, mixed, unknown, chars };
}

/** The parent must be addressable by its text exactly once in the whole document (the write's Search). */
function parentAddressable(primary, block) {
  const t = norm(block.text);
  let n = 0;
  for (const b of (primary && primary.blocks) || []) {
    if (b.kind === 'table') for (const row of b.rows || []) for (const c of row) n += occurrences(norm(c.text), t);
    else if (b.kind === 'list') for (const it of b.items || []) n += occurrences(norm(it.text), t);
    else n += occurrences(norm(b.text), t);
  }
  return n === 1;
}

/** Range classification / verification core: {state, evidence} with state HOLDS | NOT_TERMINAL | FAIL_CLOSED. */
function rangeTerminal(primary, block, op) {
  if (!parentAddressable(primary, block)) return { state: 'FAIL_CLOSED', evidence: { reason: 'format-parent-not-addressable', text: block.text } };
  const r = rangeState(block, op.matchText, op.occurrence);
  if (!r.ok) return { state: 'FAIL_CLOSED', evidence: { reason: r.reason, text: block.text, matchText: op.matchText, occurrence: op.occurrence, occurrences: r.occurrences } };
  const w = splitWanted(op.format);
  const unknown = Object.keys(w.text).filter(k => r.unknown.includes(k));
  if (unknown.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'range-terminal-property-unobservable', properties: unknown } };
  const para = compare(block.format, w.para);
  if (para.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'format-terminal-property-unobservable', properties: para.unobservable } };
  const mixed = Object.keys(w.text).filter(k => r.mixed.includes(k));
  const text = compare(r.format, Object.fromEntries(Object.entries(w.text).filter(([k]) => !mixed.includes(k))));
  const holds = mixed.length === 0 && text.ok && para.ok;
  return {
    state: holds ? 'HOLDS' : 'NOT_TERMINAL',
    evidence: { text: block.text, matchText: op.matchText, range: [r.start, r.end], observed: r.format, mixed, missing: [...text.missing, ...para.missing] },
    range: r,
  };
}

/**
 * Fresh LIVE classification (owner brief Wave 1 point 4):
 *   target ambiguous / absent / not formattable            -> FAIL_CLOSED
 *   formatting state unreadable                            -> FAIL_CLOSED
 *   a wanted property the live read cannot observe         -> FAIL_CLOSED (terminal not provable)
 *   every wanted property already holds                    -> SATISFIED (0 command, 0 write)
 *   otherwise (none or part of it holds)                   -> APPLY
 */
/**
 * W2.1: under a declared later list step, the formatted paragraph may already be a list item. The
 * postcondition is then read from that TEXT UNIT (pure text / ref selectors only). HOLDS -> the
 * terminal state is proven; anything else fails closed -- a format is never re-applied blind onto a
 * representation a successor already transformed.
 */
function successorUnit(primary, op) {
  const sel = effectiveSelector(op);
  if (!Array.isArray(op.successorTransforms) || !op.successorTransforms.length || !sel || Object.keys(sel).some(k => k !== 'text')) return null;
  const u = resolveTextUnit(primary, sel.text);
  return u.ok && ['paragraph', 'list_item'].includes(u.unit.kind) ? u.unit : { missing: true, reason: u.reason || 'not-a-text-unit' };
}

function successorHolds(primary, node, op) {
  if (isRange(op)) return rangeTerminal(primary, node, op).state === 'HOLDS';
  const m = node.format ? compare(node.format, op.format) : { ok: false };
  return m.ok;
}

/**
 * W-10-9: `primary.document.styles` lists every style the observation could read --
 * an unknown `wanted.style` name is refused PRE-DISPATCH, with a NAMED reason, the SAME way every
 * other unobservable/ambiguous classification in this family already fails closed.
 *
 * CORRECTED (LIVE regression): the W10-9 comment here claimed "format_text never
 * creates a style, so this family needs none of style-definition.cjs's GetAllStyles-blindness
 * workaround" -- MEASURED FALSE. `doc.GetAllStyles()` does not see ANY custom style, not only a
 * freshly-created one in the same task (the reviewer's own LIVE diagnostic: a `define_style`'d custom
 * style, APPLIED, was then invisible to a `format_text` step requesting that SAME, genuinely
 * existing style -- a case that WORKED before this family's W10-9 fix, because the old bare
 * `doc.GetStyle(name)` call found it directly). `styleNamesOf` below (the SAME shape as
 * style-definition.cjs's own export) lets `docxAdapter.observationRequestFor` (adapter.cjs)
 * include this family's own `format.style` names in the SAME targeted-read request W10-8 already
 * wires through -- the docx-driver merges a targeted hit into `document.styles`, winning over any
 * same-named (or absent) `GetAllStyles()` entry.
 *
 * CORRECTED AGAIN (a SECOND LIVE regression, from W10-10): `buildTargetedStyleQuery`
 * writes `out[name] = null` for a name it was asked for but could not find (docx-driver.cjs) --
 * `readLive`'s union merge then adds that name as a KEY of `document.styles`, with a `null`
 * VALUE. Checking key-presence alone (the ORIGINAL W10-9 shape) therefore now also matches a
 * genuinely MISSING name, once W10-10 started requesting it -- the exact inversion of the pre-
 * dispatch refusal this function exists for. `style-definition.cjs`'s `styleAt` already treats a
 * `null` value the SAME as "not a key at all" (`s.st !== null` is its own existence test) -- this
 * function now does the SAME: a key counts only with a non-null value.
 */
function styleExists(primary, name) {
  const styles = primary && primary.document && primary.document.styles;
  if (!styles || typeof styles !== 'object') return false;
  const want = String(name).trim().toLowerCase();
  return Object.entries(styles).some(([k, v]) => k.trim().toLowerCase() === want && v !== null);
}

/** W-10-10: the style names this task's own `format_text` steps request -- exported
 * so `docxAdapter.observationRequestFor` can merge them with style-definition.cjs's own
 * `styleNamesOf(task)` into one targeted-read request. */
function styleNamesOf(task) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const names = steps.filter(s => s && s.intent === 'format_text' && s.format && typeof s.format.style === 'string').map(s => String(s.format.style).trim());
  return [...new Set(names)];
}

/**
 * GH #418 v2: a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from this family's own
 * classifyInner() (e.g. a feature-specific unreadable-list refusal) always wins -- the
 * document-wide tracked-changes check only overrides a result that was about to let a
 * write through (APPLY/SATISFIED). This still refuses EVERY dispatch on a document whose
 * track-changes state is unobservable or carries a pending revision (paragraph-lookup.cjs's
 * own header comment has the full reasoning), it just never masks a MORE specific existing
 * refusal with the generic one.
 */
function classify(primary, op) {
  const result = classifyInner(primary, op);
  // GH #479 U3 (reusing the U1 pattern verbatim -- text.cjs's own classify(), the SAME
  // reasoning): SATISFIED means classifyInner already proved the terminal state holds -- ZERO
  // dispatch, so the pending-revisions gate below (which exists to protect a WRITE from landing
  // on an unproven target) has nothing to protect here.
  if (result.state === 'SATISFIED') return result;
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    if (trackGate) {
      const reason = trackGate.evidence && trackGate.evidence.reason;
      // GH #479 U5b (a LIVE finding -- the FAZIS 1 ROUND_R/S diagnostic is in):
      // `document-track-changes-on-unsupported` is deferred to this family's own
      // classifyUnderTrackMode for a RANGE-TARGETED format_text ONLY (op.matchText present, the
      // SAME `isRange(op)` this family already uses to pick rangeCommandBody over commandBody) --
      // a WHOLE-PARAGRAPH format_text target stays at the UNCONDITIONAL blanket refusal below,
      // out of this round's own scope (see trackedRangeCommandBody's own header comment for why
      // this round is scoped to the range-level Builder primitives the LIVE diagnostic above
      // measured, never the whole-paragraph ones commandBody issues). `revision-state-
      // unobservable` stays the blanket refusal too, unaffected.
      if (reason === 'document-track-changes-on-unsupported') {
        if (isRange(op)) return classifyUnderTrackMode(primary, op, result);
        return trackGate;
      }
      if (reason !== 'document-has-pending-revisions') return trackGate;
      const diagnosis = diagnosePendingRevisionGate(primary, op);
      if (diagnosis.carries === false) return result;
      const diagnosisFields = { ...diagnosis };
      delete diagnosisFields.carries;
      return { ...trackGate, evidence: { ...trackGate.evidence, targetRevisionGate: diagnosisFields } };
    }
  }
  return result;
}

/**
 * GH #479 U5b (a LIVE finding -- the FAZIS 1 ROUND_R/S diagnostic is in): reached only
 * when classifyInner() already said APPLY, track mode is on, AND op is RANGE-targeted (classify()'s
 * own check, above -- a whole-paragraph target never reaches here).
 *
 * GH #479 U5b v2 (a code-review finding on v1, not LIVE): a RANGE-targeted format_text may STILL carry
 * PARAGRAPH-level keys via `splitWanted()` (alignment/spacing/indent/shading/tabs/the four
 * border sides/keepNext/keepLines/pageBreakBefore/widowControl/style -- `rangeCommandBody`'s own
 * paraPr/SetStyle calls apply to the PARAGRAPH, never the matched run). v1's own `trackedRangeCommandBody`
 * would still WRITE these under track mode, but this engine's own tracking for a paragraph-level
 * property is NOT MEASURED here (ParaPr/pPrChange, or untracked entirely) -- `verifyFormatTracked`
 * only ever looks for a new TextPr change, so a para-key write under track mode would mutate the
 * LIVE document while verify reports FAIL, a dangerous asymmetry (a FAIL response hides a REAL
 * side effect). Refused here, named, BEFORE the pending-revisions check (the SAME unconditional
 * boundary the whole-paragraph case already has, classify()'s own check above) -- 0 dispatch, the
 * document never touched.
 *
 * Otherwise, reuses diagnosePendingRevisionGate verbatim -- the SAME U1/U3 mechanism this family
 * already has for track mode OFF, applied unconditionally here too (the SAME mechanism as track
 * mode OFF, never a new gate): a target that carries one of the document's EXISTING pending
 * revisions stays refused (document-has-pending-revisions); a target that could not be resolved
 * at all stays refused too (carries === null, the SAME fail-closed direction every other
 * U1-descended check in this card takes). Otherwise (a provably clean, TEXT-KEYS-ONLY target),
 * classifyInner's OWN already-computed APPLY is returned verbatim -- resolve()/lower() (below)
 * separately detect track mode is on and route the dispatch through this family's own tracked
 * write mechanism (trackedRangeCommandBody), LIVE-measured to fit (the FAZIS 1 ROUND_R/S
 * diagnostic).
 */
function classifyUnderTrackMode(primary, op, result) {
  const unsupportedUnderTrackMode = Object.keys(splitWanted(op.format).para);
  if (unsupportedUnderTrackMode.length) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-track-changes-on-unsupported', unsupportedUnderTrackMode } };
  }
  const diagnosis = diagnosePendingRevisionGate(primary, op);
  if (diagnosis.carries !== false) {
    const diagnosisFields = { ...diagnosis };
    delete diagnosisFields.carries;
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-has-pending-revisions', targetRevisionGate: diagnosisFields } };
  }
  return result;
}

/** GH #479 U5b: the SAME field paragraph-lookup.cjs's own `trackChangesRefusal` reads
 * (`primary.document.trackChanges.trackModeOn`), duplicated here rather than imported -- neither
 * this family nor paragraph.cjs/text.cjs export it (paragraph.cjs's own `isTrackModeOn` header
 * comment explains why: a shared helper across unrelated families is not any one round's own
 * scope). */
function isTrackModeOn(primary) {
  return !!(primary && primary.document && primary.document.trackChanges && primary.document.trackChanges.trackModeOn === true);
}

/** GH #479 U5b: the target's own `engineInternalId`, when it resolves to a real one (never
 * 'UNOBSERVABLE:...') -- the SAME paragraph-binding paragraph.cjs's own `engineIdOf` already uses
 * (U5a/U5c), duplicated here for the SAME reason `isTrackModeOn` above is. */
function engineIdOf(target) {
  return target && typeof target.engineInternalId === 'string' && target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0 ? target.engineInternalId : null;
}

function trackedListOf(primary) {
  return trackedChangesListOf((primary && primary.document) || null, (primary && primary.blocks) || []);
}

/**
 * Positional attach (write gate) (the review of the first version, narrowing it in this round): EVEN when
 * inventory.cjs's own document-wide positional attach (Positional attach) resolved `target.format`
 * (no longer null for a duplicate-text paragraph, positional mode proven), the WRITE chain past
 * classifyInner() -- `rangeTerminal()`/`parentAddressable()` (document-wide text-uniqueness,
 * BELOW) and `verifyPrimitive()` (formatting.cjs, the post-dispatch re-resolution; see its own
 * comment) -- is STILL purely text-based and knows nothing about `attachMode`. Dispatching here
 * regardless would land on an UNPROVEN occurrence under track mode, or (measured, offline) come
 * back `VERIFY_CANNOT_PROVE_TERMINAL_STATE` after already mutating -- WORSE than today's clean,
 * zero-dispatch refusal. So this check stands INDEPENDENTLY of `attachMode`, for BOTH
 * whole-paragraph and range targeting, and runs AFTER the `!r.target.format` check above (that
 * check already catches every case where position was NOT provable -- a length mismatch, or any
 * failed pair -- with its own, unchanged `format-state-unreadable` reason; this one is reached
 * ONLY when `target.format` is non-null, i.e. ONLY the newly-unblocked positional-rescue case).
 * Binding the write chain itself to position (U3, a LATER, separate unit) is what will lift this.
 */
function formattableTextOccurrences(primary, text) {
  return ((primary && primary.blocks) || []).filter(b => FORMATTABLE_KINDS.includes(b.kind) && norm(b.text) === norm(text)).length;
}

function classifyInner(primary, op) {

  if (op.format && op.format.style !== undefined && !styleExists(primary, op.format.style)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `format-style-does-not-exist:${op.format.style}` } };
  }
  const su = successorUnit(primary, op);
  if (su && !su.missing && su.kind === 'list_item') {
    if (successorHolds(primary, su.node, op)) return { state: 'SATISFIED', evidence: { text: su.text, format: op.format, proof: 'fresh-live-format-terminal-on-text-unit', successors: op.successorTransforms } };
    return { state: 'FAIL_CLOSED', evidence: { reason: 'format-target-transformed-by-successor-not-terminal', text: su.text } };
  }
  const r = resolveFormattable(primary, effectiveSelector(op));
  if (!r.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `format-target-${String(r.ambiguity).toLowerCase()}` } };
  if (!r.target.format) return { state: 'FAIL_CLOSED', evidence: { reason: 'format-state-unreadable', text: r.target.text } };
  if (formattableTextOccurrences(primary, r.target.text) > 1) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'format-target-text-not-unique-write-unverifiable', text: r.target.text } };
  }
  if (isRange(op)) {
    const t = rangeTerminal(primary, r.target, op);
    if (t.state === 'FAIL_CLOSED') return t;
    if (t.state === 'HOLDS') return { state: 'SATISFIED', evidence: { ...t.evidence, format: op.format, proof: 'fresh-live-range-format-already-terminal' } };
    return { state: 'APPLY', evidence: t.evidence };
  }
  const m = compare(r.target.format, op.format);
  if (m.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'format-terminal-property-unobservable', properties: m.unobservable } };
  if (m.ok) return { state: 'SATISFIED', evidence: { text: r.target.text, format: op.format, proof: 'fresh-live-format-already-terminal' } };
  return { state: 'APPLY', evidence: { text: r.target.text, missing: m.missing } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation || {};
  let r;
  if (selector && selector.ref !== undefined) {
    const ref = ctx.refs && ctx.refs[selector.ref];
    const text = ref && ref.evidence && ref.evidence.text;
    if (typeof text !== 'string') return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
    if (typeof op.refText === 'string' && norm(op.refText) !== norm(text)) {
      return { ok: false, target: null, selector, ambiguity: 'REF_RESULT_MISMATCH' };
    }
    r = resolveFormattable(primary, { text });
  } else {
    r = resolveFormattable(primary, selector);
  }
  // GH #479 U5b: tag the resolved target so lower() (which has no `primary` of its own) can pick
  // the tracked write path -- the SAME `__trackedWrite` convention paragraph.cjs's own resolve()
  // already uses (U5a/U5c), re-derived here at the EXECUTION-time resolution path. Scoped to a
  // RANGE-targeted op (isRange(op)) ONLY -- a whole-paragraph format_text never reaches APPLY
  // under track mode in the first place (classify()'s own check, above), so this branch is
  // correctly unreachable for it in practice; checked here too, defensively, the SAME "never
  // trust a prior stage's own gate alone" discipline this file's own diagnosePendingRevisionGate
  // pairing already follows elsewhere.
  if (r.ok && isRange(op) && isTrackModeOn(primary)) {
    return { ...r, target: { ...r.target, __trackedWrite: true } };
  }
  return r;
}

function preDispatchCheck(op, target) {
  if (!target.format) return { ok: false, dispatched: false, detail: 'format-state-unreadable' };
  if (isRange(op) && !target.runs) return { ok: false, dispatched: false, detail: 'range-format-unobservable' };
  return { ok: true };
}

function lower(op, target) {
  if (isRange(op)) {
    const parentText = String(target.liveText);
    // GH #388: the planned occurrence (1-based, default 1 -- the pre-existing single-occurrence
    // case) and the planned total count -- the command re-counts live and writes ONLY when its own
    // count still matches (comment-write.cjs's addBody does the same drift guard for the same reason).
    const occurrence = op.occurrence === undefined ? 1 : op.occurrence;
    const total = occurrences(parentText, op.matchText);
    // GH #479 U5b: resolve()'s own `__trackedWrite` tag -- dispatch via this family's own tracked
    // range primitive (trackedRangeCommandBody, below), never the untracked rangeCommandBody.
    if (target.__trackedWrite === true) {
      return {
        kind: 'callCommand',
        body: trackedRangeCommandBody(parentText, op.matchText, op.format, occurrence, total),
        meta: Object.freeze({ family: 'formatting', action: 'formatTracked', targetText: parentText, matchText: op.matchText, occurrence, total, format: op.format, sessionAuthor: true, publicReceipt: true }),
      };
    }
    return {
      kind: 'callCommand',
      body: rangeCommandBody(parentText, op.matchText, op.format, occurrence, total),
      meta: Object.freeze({ family: 'formatting', action: 'format', targetText: parentText, matchText: op.matchText, occurrence, total, format: op.format }),
    };
  }
  const targetText = String(target.text || '');
  return {
    kind: 'callCommand',
    body: commandBody(targetText, op.format),
    meta: Object.freeze({ family: 'formatting', action: 'format', targetText, format: op.format }),
  };
}

/** Source coedit-docx-formatting.cjs:45 re-expressed: the same API calls, in the same order. */
function commandBody(targetText, wanted) {
  return `
try {
  const targetText = ${JSON.stringify(targetText)};
  const wanted = ${JSON.stringify(wanted)};
  const SPACE_WRITE_INPUT = ${JSON.stringify(BORDER_SPACE_WRITE_INPUT)}; // GH #314, see this family's own header comment
  const doc = Api.GetDocument();
  if (!doc || !targetText) return;
${EXACT_PARAGRAPH_LOOKUP}
  const paragraph = exactParagraphOf(targetText);
  if (!paragraph) return;
  // a run+link unit gets its range: formatting over a link it covers whole keeps the link (measured, see paragraph-lookup.cjs)
  const range = unitRangeOf(targetText, true);
  if (!range || String(range.GetText({ Numbering: false }) || '') !== targetText) return;
  let requestedStyle = null;
  // W-10-9 (the SAME bug class as style-definition.cjs's commandBody, W10-7):
  // doc.GetStyle(<unknown name>) falls back to the 'Normal' style object instead of null -- a
  // match is only valid when the returned style's own GetName() equals the REQUESTED name.
  if (Object.prototype.hasOwnProperty.call(wanted, 'style')) {
    const rawStyle = doc.GetStyle(wanted.style);
    requestedStyle = rawStyle && typeof rawStyle.GetName === 'function' && rawStyle.GetName() === wanted.style ? rawStyle : null;
    if (!requestedStyle) return;
  }
  if ('bold' in wanted) range.SetBold(wanted.bold);
  if ('italic' in wanted) range.SetItalic(wanted.italic);
  if ('underline' in wanted) range.SetUnderline(wanted.underline);
  if ('strike' in wanted) range.SetStrikeout(wanted.strike);
  if ('fontFamily' in wanted) range.SetFontFamily(wanted.fontFamily);
  if ('fontSize' in wanted) range.SetFontSize(wanted.fontSize);
  if ('language' in wanted) { const textPr = range.GetTextPr(); if (!textPr || typeof textPr.SetLanguage !== 'function') return; textPr.SetLanguage(wanted.language); }
  if ('color' in wanted) range.SetColor(Api.HexColor(wanted.color.replace('#', '')));
  if ('highlight' in wanted) range.SetHighlight(wanted.highlight);
  if ('vertAlign' in wanted) range.SetVertAlign(wanted.vertAlign);
  // GH #318: LIVE-MEASURED twips hypothesis (see this family's own header comment). SetSpacing is
  // ApiTextPr-only, the SAME defensive GetTextPr() path 'language' above uses.
  if ('characterSpacing' in wanted) { const textPr = range.GetTextPr(); if (!textPr || typeof textPr.SetSpacing !== 'function') return; textPr.SetSpacing(Math.round(wanted.characterSpacing * 20)); }
  const paraPr = paragraph.GetParaPr();
  if (!paraPr) return;
  if ('alignment' in wanted) paraPr.SetJc(wanted.alignment === 'justify' ? 'both' : wanted.alignment);
  if ('spaceBefore' in wanted) paraPr.SetSpacingBefore(wanted.spaceBefore * 20, false);
  if ('spaceAfter' in wanted) paraPr.SetSpacingAfter(wanted.spaceAfter * 20, false);
  if ('lineSpacing' in wanted) paraPr.SetSpacingLine(wanted.lineSpacing * 240, 'auto');
  // GH #315: LIVE-MEASURED twips hypothesis (see this family's own header comment). The SAME
  // SetSpacingLine call as 'auto' above, with the 'exact'/'atLeast' rule argument this family's
  // write side has NEVER used before (decision doc GH231 section 8.8 names this as the open
  // extension point).
  if ('lineSpacingRule' in wanted) paraPr.SetSpacingLine(Math.round(wanted.lineHeight * 20), wanted.lineSpacingRule);
  if ('indentLeft' in wanted) paraPr.SetIndLeft(wanted.indentLeft * 20);
  if ('indentRight' in wanted) paraPr.SetIndRight(wanted.indentRight * 20);
  if ('indentFirstLine' in wanted) paraPr.SetIndFirstLine(wanted.indentFirstLine * 20);
  if ('shading' in wanted) {
    const hex = wanted.shading;
    paraPr.SetShd('clear', parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16));
  }
  if ('tabs' in wanted) {
    const t = wanted.tabs;
    paraPr.SetTabs(t.map(x => Math.round(x.pos * 20)), t.map(x => x.align));
  }
  // GH #314: space, when requested, goes through SPACE_WRITE_INPUT (see this family's own header
  // comment) -- never the requested value directly, which the DS would silently store rounded to a
  // DIFFERENT point value. Unrequested: 0, the prior behaviour, unchanged.
  if ('borderTop' in wanted) {
    const b = wanted.borderTop;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetTopBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderBottom' in wanted) {
    const b = wanted.borderBottom;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetBottomBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderLeft' in wanted) {
    const b = wanted.borderLeft;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetLeftBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderRight' in wanted) {
    const b = wanted.borderRight;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetRightBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('keepNext' in wanted) paraPr.SetKeepNext(wanted.keepNext);
  if ('keepLines' in wanted) paraPr.SetKeepLines(wanted.keepLines);
  if ('pageBreakBefore' in wanted) paraPr.SetPageBreakBefore(wanted.pageBreakBefore);
  if ('widowControl' in wanted) paraPr.SetWidowControl(wanted.widowControl);
  if (requestedStyle) paragraph.SetStyle(requestedStyle);
} catch (_) {}
`;
}

/**
 * The substring write: the parent by its exact text (one hit), then the matchText occurrence'th
 * literal occurrence INSIDE that paragraph (ApiParagraph.Search, measured live: paragraph-scoped
 * counts 2 vs 1). Text properties on the range, paragraph properties on the paragraph -- the
 * source's split. GH #388: writes ONLY when the live re-count still equals the planned `total` (the
 * SAME drift guard comment-write.cjs's addBody uses) -- a paragraph edited between plan and dispatch
 * could otherwise land on the WRONG occurrence silently.
 */
function rangeCommandBody(parentText, matchText, wanted, occurrence, total) {
  return `
try {
  const parentText = ${JSON.stringify(parentText)};
  const matchText = ${JSON.stringify(matchText)};
  const occurrence = ${JSON.stringify(occurrence)};
  const total = ${JSON.stringify(total)};
  const wanted = ${JSON.stringify(wanted)};
  const SPACE_WRITE_INPUT = ${JSON.stringify(BORDER_SPACE_WRITE_INPUT)}; // GH #314, see this family's own header comment
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc || !parentText || !matchText) return;
${EXACT_PARAGRAPH_LOOKUP}
  const paragraph = exactParagraphOf(parentText);
  if (!paragraph || typeof paragraph.Search !== 'function') return;
  const hits = (paragraph.Search(matchText, true) || []).filter(r => String(r.GetText(textOpts) || '') === matchText);
  if (hits.length !== total) return;
  const range = hits[occurrence - 1];
  if (!range) return;
  let requestedStyle = null;
  // W-10-9: the SAME GetName()===name guard as commandBody above -- see its comment.
  if (Object.prototype.hasOwnProperty.call(wanted, 'style')) {
    const rawStyle = doc.GetStyle(wanted.style);
    requestedStyle = rawStyle && typeof rawStyle.GetName === 'function' && rawStyle.GetName() === wanted.style ? rawStyle : null;
    if (!requestedStyle) return;
  }
  if ('bold' in wanted) range.SetBold(wanted.bold);
  if ('italic' in wanted) range.SetItalic(wanted.italic);
  if ('underline' in wanted) range.SetUnderline(wanted.underline);
  if ('strike' in wanted) range.SetStrikeout(wanted.strike);
  if ('fontFamily' in wanted) range.SetFontFamily(wanted.fontFamily);
  if ('fontSize' in wanted) range.SetFontSize(wanted.fontSize);
  if ('language' in wanted) { const textPr = range.GetTextPr(); if (!textPr || typeof textPr.SetLanguage !== 'function') return; textPr.SetLanguage(wanted.language); }
  if ('color' in wanted) range.SetColor(Api.HexColor(wanted.color.replace('#', '')));
  if ('highlight' in wanted) range.SetHighlight(wanted.highlight);
  if ('vertAlign' in wanted) range.SetVertAlign(wanted.vertAlign);
  // GH #318: LIVE-MEASURED twips hypothesis (see this family's own header comment). SetSpacing is
  // ApiTextPr-only, the SAME defensive GetTextPr() path 'language' above uses.
  if ('characterSpacing' in wanted) { const textPr = range.GetTextPr(); if (!textPr || typeof textPr.SetSpacing !== 'function') return; textPr.SetSpacing(Math.round(wanted.characterSpacing * 20)); }
  const paraPr = paragraph.GetParaPr();
  if (!paraPr) return;
  if ('alignment' in wanted) paraPr.SetJc(wanted.alignment === 'justify' ? 'both' : wanted.alignment);
  if ('spaceBefore' in wanted) paraPr.SetSpacingBefore(wanted.spaceBefore * 20, false);
  if ('spaceAfter' in wanted) paraPr.SetSpacingAfter(wanted.spaceAfter * 20, false);
  if ('lineSpacing' in wanted) paraPr.SetSpacingLine(wanted.lineSpacing * 240, 'auto');
  // GH #315: LIVE-MEASURED twips hypothesis (see this family's own header comment). The SAME
  // SetSpacingLine call as 'auto' above, with the 'exact'/'atLeast' rule argument this family's
  // write side has NEVER used before (decision doc GH231 section 8.8 names this as the open
  // extension point).
  if ('lineSpacingRule' in wanted) paraPr.SetSpacingLine(Math.round(wanted.lineHeight * 20), wanted.lineSpacingRule);
  if ('indentLeft' in wanted) paraPr.SetIndLeft(wanted.indentLeft * 20);
  if ('indentRight' in wanted) paraPr.SetIndRight(wanted.indentRight * 20);
  if ('indentFirstLine' in wanted) paraPr.SetIndFirstLine(wanted.indentFirstLine * 20);
  if ('shading' in wanted) {
    const hex = wanted.shading;
    paraPr.SetShd('clear', parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16));
  }
  if ('tabs' in wanted) {
    const t = wanted.tabs;
    paraPr.SetTabs(t.map(x => Math.round(x.pos * 20)), t.map(x => x.align));
  }
  // GH #314: space, when requested, goes through SPACE_WRITE_INPUT (see this family's own header
  // comment) -- never the requested value directly, which the DS would silently store rounded to a
  // DIFFERENT point value. Unrequested: 0, the prior behaviour, unchanged.
  if ('borderTop' in wanted) {
    const b = wanted.borderTop;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetTopBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderBottom' in wanted) {
    const b = wanted.borderBottom;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetBottomBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderLeft' in wanted) {
    const b = wanted.borderLeft;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetLeftBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('borderRight' in wanted) {
    const b = wanted.borderRight;
    const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
    paraPr.SetRightBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
  }
  if ('keepNext' in wanted) paraPr.SetKeepNext(wanted.keepNext);
  if ('keepLines' in wanted) paraPr.SetKeepLines(wanted.keepLines);
  if ('pageBreakBefore' in wanted) paraPr.SetPageBreakBefore(wanted.pageBreakBefore);
  if ('widowControl' in wanted) paraPr.SetWidowControl(wanted.widowControl);
  if (requestedStyle) paragraph.SetStyle(requestedStyle);
} catch (_) {}
`;
}

/**
 * GH #479 U5b (a LIVE finding -- the FAZIS 1 ROUND_R/S diagnostic already measured the
 * mechanism): the SAME property-writes `rangeCommandBody` above
 * already issues (`range.SetBold`/SetItalic/.../paraPr), wrapped in the SAME document-global
 * `SetTrackRevisions(true)->op->restore` bracket paragraph.cjs's own `trackedInsertBody`/
 * `trackedDeleteBody` (U5a/U5c) already prove LIVE -- not a new engine mechanism, one structural
 * level DOWN from those (a run/range-level write, the SAME granularity track-insert.cjs/
 * track-delete.cjs already use, but calling THIS family's own formatting primitives directly,
 * never delegating to those modules' text-insert/-delete commands, which write TEXT content,
 * never a property change). MEASURED LIVE: the engine records a NEW `w:rPrChange` on the target
 * run (carrying the OLD values), bound by the change's own `reviewedElement` -- never
 * `object.engineInternalId` alone, even though the same diagnostic found it DOES resolve here
 * (unlike a pending-deletion paragraph, paragraph.cjs's own `verifyDeleteTracked` header comment);
 * `verifyFormatTracked` below binds the SAME way, for the SAME reason.
 *
 * Every property-write line below is BYTE-IDENTICAL to `rangeCommandBody`'s own (never
 * re-derived, to guarantee the two can never silently drift on which properties this family
 * supports) -- the ONLY difference is the track-mode bracket around them, the style/occurrence
 * pre-checks happening BEFORE the bracket (an unresolvable style or a drifted occurrence count is
 * refused before track mode is ever toggled, the SAME ordering `rangeCommandBody`'s own silent
 * `return` already uses), and a `{ok, reason, stage}` receipt replacing the original's silent
 * `try {} catch (_) {}` (the SAME `publicReceipt` discipline every other tracked primitive in
 * this adapter already follows -- a drift/style/write failure is NAMED here, never a silent
 * no-op). This round is scoped to the RANGE-targeted shape only (classify()'s own `isRange(op)`
 * check) -- a whole-paragraph format_text under track mode stays at the unconditional blanket
 * refusal, out of scope (every LIVE round this unit measured is range-targeted:
 * a matchText word, never a bare paragraph target).
 *
 * GH #479 U5b v2 (a code-review finding, not LIVE): `classifyUnderTrackMode` (above `classify()`) now
 * refuses, named, BEFORE track mode is ever reached, whenever `op.format` carries a
 * PARAGRAPH-level key (`splitWanted(op.format).para` non-empty) -- so the paraPr/SetStyle branches
 * below are UNREACHABLE in practice with any `wanted` object this round's own dispatch path can
 * ever produce. Left in, byte-identical to `rangeCommandBody`, rather than stripped: this function
 * is a template-string GENERATOR, never executed by this harness itself (only the LIVE editor
 * runs the text it returns) -- removing the paragraph-level branches here would diverge the two
 * bodies for no live-measured benefit, and the actual safety boundary is the classify()-level
 * gate, not this function's own shape.
 *
 * GH #479 U5b v4 (a LIVE finding: ROUND_T2A/T2B isolated the two halves of a combined
 * italic+color request -- EACH alone APPLIES and lands live; ROUND_T2's own COMBINED request
 * dispatches two writes onto the SAME `range` object fetched once, and the SECOND write (color)
 * never reaches the live document, even though the engine still records a new `w:rPrChange` for
 * it -- `freshFormatHolds` catches exactly this, correctly, reading `color:auto` after the write).
 * v4's OWN fix (re-fetching a fresh range immediately before every individual write) was ITSELF
 * measured wrong by a FOLLOW-UP LIVE run: the refusal still fired (`format-text-tracked-range-
 * lost`), because the cause is not a stale `range` HANDLE -- it is that `paragraph.Search
 * (matchText)` itself no longer reliably returns the SAME match-set (count or text) after a
 * FIRST tracked property write, a precedent this adapter already names elsewhere (rich.cjs:365-
 * 367, "the in-paragraph search [does not find] the text again" after `add_link`). Re-searching
 * a SECOND time therefore does not help; v4's own `freshRange()` mechanism is REMOVED below.
 *
 * GH #479 U5b v5 (the fix that follows from that LIVE finding): every requested TEXT-KEY is
 * written through ONE, single `range.SetTextPr(tp)` call on a FRESH `Api.CreateTextPr()`
 * instance (`tp`), never through N separate `range.SetX()`/`range.GetTextPr().SetX()` calls --
 * there is exactly ONE engine-visible mutation of the range's own formatting per dispatch, so a
 * second write can never observe a search result the first write already moved. Every requested
 * setter's EXISTENCE on `tp` is checked BEFORE track mode is ever toggled (the SAME ordering the
 * style/occurrence pre-checks already use) -- a missing setter refuses named
 * (`format-text-tracked-textpr-setter-unavailable`), 0 dispatch, document never touched.
 * `range.SetTextPr(tp)` itself is skipped entirely when NO text key was requested (an op carrying
 * ONLY paragraph-level keys) -- calling it with an untouched `tp` is NOT measured and is not
 * risked here. Whether this single write MERGES onto the run's existing formatting or RESETS
 * every UNREQUESTED text property to the engine's own defaults is this round's own open LIVE
 * question (ROUND_T2/T4's own new `unrequested_properties_unchanged` check, plus the T2C/T2D/T2E
 * diagnostic-only rounds) -- NOT assumed here either way. The paraPr/SetStyle branches are
 * UNCHANGED (they write through `paragraph`, never `range`/`tp`, and are unreachable in practice
 * regardless, per the v2 paragraph above) -- "byte-identical to `rangeCommandBody`" from here on
 * describes ONLY those paraPr/SetStyle lines; the TEXT-KEY lines intentionally diverge from
 * `rangeCommandBody` (which has no tracked-write ordering hazard to guard against, per this
 * round's own scope -- `rangeCommandBody` itself is UNCHANGED).
 *
 * GH #479 U5b v6 (a LIVE finding): v5's own open question (above) is answered -- the single
 * `SetTextPr(tp)` write MERGES, it does not reset unrequested properties (ROUND_T2's own
 * `unrequested_properties_unchanged` check PASSED). ROUND_T4 still failed, on `fontSize` alone:
 * `ApiRange.SetFontSize` (the direct `range` call `rangeCommandBody` above uses) takes POINTS,
 * but `ApiTextPr.SetFontSize` (this `tp` instance) takes HALF-POINTS -- MEASURED, a request of
 * 16 read back as 8 after the write (and the v5 raw-script T2C diagnostic shows the SAME
 * doubling the OTHER direction: an existing 11-point run reads as 22 inside the script). `* 2` on
 * write below. LIVE-confirmed on `tp` with track mode on (ROUND_T/T2/T4/T5): bold, italic, color,
 * underline, fontSize (after this fix), highlight, strike, fontFamily, vertAlign, language.
 * characterSpacing (SetSpacing, twentieths of a point) is LIVE-confirmed on this path too
 * (ROUND_T6), once the per-run read carries the run's spacing (docx-driver.cjs, GH #318).
 */
function trackedRangeCommandBody(parentText, matchText, wanted, occurrence, total) {
  return `
try {
  const parentText = ${JSON.stringify(parentText)};
  const matchText = ${JSON.stringify(matchText)};
  const occurrence = ${JSON.stringify(occurrence)};
  const total = ${JSON.stringify(total)};
  const wanted = ${JSON.stringify(wanted)};
  const SPACE_WRITE_INPUT = ${JSON.stringify(BORDER_SPACE_WRITE_INPUT)}; // GH #314, see this family's own header comment
  const TEXT_KEYS = ${JSON.stringify(TEXT_KEYS)}; // GH #479 U5b v5, see this function's own header comment
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  if (!parentText || !matchText) return { ok: false, reason: 'format-text-tracked-missing-target', stage: 'PREFLIGHT' };
${EXACT_PARAGRAPH_LOOKUP}
  const paragraph = exactParagraphOf(parentText);
  if (!paragraph || typeof paragraph.Search !== 'function') return { ok: false, reason: 'format-text-tracked-parent-not_found', stage: 'TARGET' };
  const hits = (paragraph.Search(matchText, true) || []).filter(r => String(r.GetText(textOpts) || '') === matchText);
  if (hits.length !== total) return { ok: false, reason: 'format-text-tracked-occurrence-drift', stage: 'TARGET', hitCount: hits.length, expectedTotal: total };
  const range = hits[occurrence - 1];
  if (!range) return { ok: false, reason: 'format-text-tracked-occurrence-not_found', stage: 'TARGET' };
  let requestedStyle = null;
  // W-10-9: the SAME GetName()===name guard rangeCommandBody's own comment explains -- checked
  // BEFORE track mode is ever toggled, the SAME ordering rangeCommandBody already uses.
  if (Object.prototype.hasOwnProperty.call(wanted, 'style')) {
    const rawStyle = doc.GetStyle(wanted.style);
    requestedStyle = rawStyle && typeof rawStyle.GetName === 'function' && rawStyle.GetName() === wanted.style ? rawStyle : null;
    if (!requestedStyle) return { ok: false, reason: 'format-text-tracked-style-not_found', stage: 'TARGET' };
  }
  // GH #479 U5b v5 (see this function's own header comment, a LIVE finding): a FRESH ApiTextPr,
  // and every requested setter's EXISTENCE on it, checked BEFORE track mode is ever toggled --
  // the SAME ordering the style/occurrence checks above already use.
  let tp = null;
  if (Object.keys(wanted).some(k => TEXT_KEYS.includes(k))) {
    if (typeof Api.CreateTextPr !== 'function') return { ok: false, reason: 'format-text-tracked-createtextpr-unavailable', stage: 'PREFLIGHT' };
    tp = Api.CreateTextPr();
    if (!tp) return { ok: false, reason: 'format-text-tracked-createtextpr-unavailable', stage: 'PREFLIGHT' };
    let missingSetter = null;
    if ('bold' in wanted && typeof tp.SetBold !== 'function') missingSetter = 'bold';
    if (!missingSetter && 'italic' in wanted && typeof tp.SetItalic !== 'function') missingSetter = 'italic';
    if (!missingSetter && 'underline' in wanted && typeof tp.SetUnderline !== 'function') missingSetter = 'underline';
    if (!missingSetter && 'strike' in wanted && typeof tp.SetStrikeout !== 'function') missingSetter = 'strike';
    if (!missingSetter && 'fontFamily' in wanted && typeof tp.SetFontFamily !== 'function') missingSetter = 'fontFamily';
    if (!missingSetter && 'fontSize' in wanted && typeof tp.SetFontSize !== 'function') missingSetter = 'fontSize';
    if (!missingSetter && 'language' in wanted && typeof tp.SetLanguage !== 'function') missingSetter = 'language';
    if (!missingSetter && 'color' in wanted && typeof tp.SetColor !== 'function') missingSetter = 'color';
    if (!missingSetter && 'highlight' in wanted && typeof tp.SetHighlight !== 'function') missingSetter = 'highlight';
    if (!missingSetter && 'vertAlign' in wanted && typeof tp.SetVertAlign !== 'function') missingSetter = 'vertAlign';
    if (!missingSetter && 'characterSpacing' in wanted && typeof tp.SetSpacing !== 'function') missingSetter = 'characterSpacing';
    if (missingSetter) return { ok: false, reason: 'format-text-tracked-textpr-setter-unavailable', stage: 'PREFLIGHT', missingSetter };
  }
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  let fmtOk = true; let fmtReason = null; let fmtStage = null; let fmtError = null;
  const appliedProperties = [];
  // GH #479 U5b v5 (see this function's own header comment, a LIVE finding): every requested
  // TEXT_KEY is set on the ONE pre-flight-checked 'tp' instance, then written through ONE
  // range.SetTextPr(tp) call -- never a direct range.SetX()/range.GetTextPr().SetX() call. tp is
  // null when no TEXT_KEY was requested (the pre-flight above never created one), so the
  // SetTextPr call itself is skipped in that case.
  try {
    window.__eoCommandPhase = 'format';
    if (tp) {
      if ('bold' in wanted) { tp.SetBold(wanted.bold); appliedProperties.push('bold'); }
      if ('italic' in wanted) { tp.SetItalic(wanted.italic); appliedProperties.push('italic'); }
      if ('underline' in wanted) { tp.SetUnderline(wanted.underline); appliedProperties.push('underline'); }
      if ('strike' in wanted) { tp.SetStrikeout(wanted.strike); appliedProperties.push('strike'); }
      if ('fontFamily' in wanted) { tp.SetFontFamily(wanted.fontFamily); appliedProperties.push('fontFamily'); }
      // GH #479 U5b v6 (a LIVE finding): ApiRange.SetFontSize takes POINTS, but ApiTextPr.SetFontSize
      // (this 'tp' instance) takes HALF-POINTS -- measured: an unconverted request of 16 read back as 8.
      if ('fontSize' in wanted) { tp.SetFontSize(wanted.fontSize * 2); appliedProperties.push('fontSize'); }
      if ('language' in wanted) { tp.SetLanguage(wanted.language); appliedProperties.push('language'); }
      if ('color' in wanted) { tp.SetColor(Api.HexColor(wanted.color.replace('#', ''))); appliedProperties.push('color'); }
      if ('highlight' in wanted) { tp.SetHighlight(wanted.highlight); appliedProperties.push('highlight'); }
      if ('vertAlign' in wanted) { tp.SetVertAlign(wanted.vertAlign); appliedProperties.push('vertAlign'); }
      // GH #318: LIVE-MEASURED twips hypothesis (see rangeCommandBody's own header comment).
      if ('characterSpacing' in wanted) { tp.SetSpacing(Math.round(wanted.characterSpacing * 20)); appliedProperties.push('characterSpacing'); }
      range.SetTextPr(tp);
    }
    if (fmtOk) {
      const paraPr = paragraph.GetParaPr();
      if (!paraPr) { fmtOk = false; fmtReason = 'format-text-tracked-para-pr-unavailable'; fmtStage = 'FORMAT'; }
      else {
        if ('alignment' in wanted) paraPr.SetJc(wanted.alignment === 'justify' ? 'both' : wanted.alignment);
        if ('spaceBefore' in wanted) paraPr.SetSpacingBefore(wanted.spaceBefore * 20, false);
        if ('spaceAfter' in wanted) paraPr.SetSpacingAfter(wanted.spaceAfter * 20, false);
        if ('lineSpacing' in wanted) paraPr.SetSpacingLine(wanted.lineSpacing * 240, 'auto');
        // GH #315: LIVE-MEASURED twips hypothesis (see rangeCommandBody's own header comment).
        if ('lineSpacingRule' in wanted) paraPr.SetSpacingLine(Math.round(wanted.lineHeight * 20), wanted.lineSpacingRule);
        if ('indentLeft' in wanted) paraPr.SetIndLeft(wanted.indentLeft * 20);
        if ('indentRight' in wanted) paraPr.SetIndRight(wanted.indentRight * 20);
        if ('indentFirstLine' in wanted) paraPr.SetIndFirstLine(wanted.indentFirstLine * 20);
        if ('shading' in wanted) {
          const hex = wanted.shading;
          paraPr.SetShd('clear', parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16));
        }
        if ('tabs' in wanted) {
          const t = wanted.tabs;
          paraPr.SetTabs(t.map(x => Math.round(x.pos * 20)), t.map(x => x.align));
        }
        // GH #314: space, when requested, goes through SPACE_WRITE_INPUT (see rangeCommandBody's
        // own header comment).
        if ('borderTop' in wanted) {
          const b = wanted.borderTop;
          const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
          paraPr.SetTopBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
        }
        if ('borderBottom' in wanted) {
          const b = wanted.borderBottom;
          const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
          paraPr.SetBottomBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
        }
        if ('borderLeft' in wanted) {
          const b = wanted.borderLeft;
          const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
          paraPr.SetLeftBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
        }
        if ('borderRight' in wanted) {
          const b = wanted.borderRight;
          const space = 'space' in b ? SPACE_WRITE_INPUT[b.space] : 0;
          paraPr.SetRightBorder(b.style, Math.round(b.size * 8), space, parseInt(b.color.slice(0, 2), 16), parseInt(b.color.slice(2, 4), 16), parseInt(b.color.slice(4, 6), 16));
        }
        if ('keepNext' in wanted) paraPr.SetKeepNext(wanted.keepNext);
        if ('keepLines' in wanted) paraPr.SetKeepLines(wanted.keepLines);
        if ('pageBreakBefore' in wanted) paraPr.SetPageBreakBefore(wanted.pageBreakBefore);
        if ('widowControl' in wanted) paraPr.SetWidowControl(wanted.widowControl);
      }
    }
    if (fmtOk && requestedStyle) paragraph.SetStyle(requestedStyle);
  } catch (err) {
    fmtOk = false; fmtReason = 'format-text-tracked-write-threw'; fmtStage = 'FORMAT'; fmtError = String(err).slice(0, 200);
  }
  // The restore ALWAYS runs here, whatever fmtOk says -- the SAME never-skipped,
  // never-silently-swallowed restore discipline every other tracked primitive's commandBody uses.
  window.__eoCommandPhase = 'track-restore';
  let restoreError = null;
  let trackAfterRestore = null;
  try {
    doc.SetTrackRevisions(wasTrackOn);
    trackAfterRestore = doc.IsTrackRevisions();
  } catch (err) {
    restoreError = String(err).slice(0, 200);
  }
  if (restoreError !== null || trackAfterRestore !== wasTrackOn) {
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, formatOk: fmtOk, formatReason: fmtReason };
  }
  window.__eoCommandPhase = 'done';
  return fmtOk ? { ok: true } : { ok: false, reason: fmtReason, stage: fmtStage, error: fmtError, appliedProperties };
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

function targetTextOf(before, op) {
  const t = before ? resolveFormattable(before.primary, effectiveSelector(op)).target : null;
  return t ? t.text : null;
}

/** L1: the target, found again by its text in the FRESH after-state, carries the wanted
 * formatting. GH #479 U5b: track mode on, RANGE-targeted (the SAME `isRange(op)` scoping
 * classify()/resolve() already use) routes to `verifyFormatTracked` instead -- the SAME
 * `isTrackModeOn(before.primary)` read paragraph.cjs's own `verifyPrimitive` already relies on,
 * re-derived at verify-time rather than cached (never trusting a flag the dispatch side set). A
 * whole-paragraph format_text is never dispatched as `__trackedWrite` in the first place
 * (resolve()'s own comment), so `isRange(op)` alone, without a further check here, is the
 * correct, sufficient discriminator -- the SAME shape paragraph.cjs's own INSERT branch already
 * uses, unconditionally. */
function verifyPrimitive(op, before, after) {
  if (isTrackModeOn(before.primary) && isRange(op)) return verifyFormatTracked(op, before, after);
  const text = targetTextOf(before, op);
  if (text === null) return { ok: false, evidence: { reason: 'target not resolvable in the before-state' } };
  const now = resolveFormattable(after.primary, { text });
  if (!now.ok) return { ok: false, evidence: { text, reason: `target-after-${String(now.ambiguity).toLowerCase()}` } };
  if (isRange(op)) {
    const t = rangeTerminal(after.primary, now.target, op);
    return { ok: t.state === 'HOLDS', evidence: { ...t.evidence, format: op.format, level: 'RANGE' } };
  }
  const m = compare(now.target.format, op.format);
  return { ok: m.ok, evidence: { text, format: op.format, observed: now.target.format, missing: m.missing, unobservable: m.unobservable } };
}

/**
 * GH #479 U5b (a LIVE finding -- the FAZIS 1 ROUND_R/S diagnostic already measured the
 * mechanism): the mirror image of paragraph.cjs's own
 * `verifyInsertTracked`/`verifyDeleteTracked`, for a run/range-level tracked FORMAT instead of a
 * whole-paragraph tracked insert/delete. Proven from the FRESH after-state, TWO things together
 * (either alone would also pass a mechanism that only pended the change without ever making it
 * live, or only wrote it live without ever tracking it):
 *   (a) at least one NEW, unresolved-type 'other'/'TextPr' change (inventory.cjs's own
 *       CHANGE_TYPE_OF only maps TextAdd/TextRem -- a formatting change surfaces as rawType
 *       'TextPr', located by `reviewedElement`, the SAME r4 mechanism GH #479 U1 already
 *       measured) is present, not already there before this operation ran (the SAME before/after
 *       novelty discipline `verifyInsertTracked`/`verifyDeleteTracked` already use), bound to the
 *       target paragraph's own `engineInternalId` when that resolves (`reviewedElement` primary
 *       -- per the U5c lesson, `object.engineInternalId` is never trusted ALONE, even though the
 *       same diagnostic found it DOES resolve here, unlike a pending-deletion paragraph), falling
 *       back to `object.blockIndex === beforeIndex` the SAME way `verifyDeleteTracked`'s own
 *       `boundTo` does, AND zero NEW 'other' changes that are NOT bound to this target;
 *   (b) the SAME fresh, registered `rangeTerminal` check the untracked branch above already uses,
 *       on the after-state -- a tracked write is STILL a REAL property change the reader must
 *       see live (the same diagnostic's own measurement: `read_formatting bold:true` right after the
 *       tracked write, before any accept/reject), never merely a pending-change-list entry.
 *
 * GH #479 U5b v2 (a code-review finding on v1, not LIVE): v1 required EXACTLY one new bound
 * TextPr match (`=== 1`). Too strict by construction: when the matched range spans more than one
 * pre-existing run with DIFFERING formatting, the engine is EXPECTED to write ONE `w:rPrChange`
 * PER RUN it touches -- a SINGLE correct operation can legitimately produce 2+ new, target-bound
 * TextPr changes (this specific multi-run shape itself was never LIVE-measured; it is a
 * deduction from the engine's own per-run tracking model, GH #479 U5b v4's own header comment
 * above has the finding that WAS LIVE-measured for this function). `>= 1` (not `=== 1`) for the
 * bound count; the UNBOUND count (any new 'other' change this operation did NOT touch) must
 * still be exactly 0 -- an unrelated new pending formatting change elsewhere must never be
 * silently absorbed into this operation's own proof.
 */
function verifyFormatTracked(op, before, after) {
  const beforeTarget = resolveFormattable(before.primary, effectiveSelector(op));
  if (!beforeTarget.ok) return { ok: false, evidence: { reason: 'target not resolvable in the before-state' } };
  const text = beforeTarget.target.text;
  const targetEngineId = engineIdOf(beforeTarget.target);
  const paragraphBound = targetEngineId !== null;
  const beforeIndex = (before.primary.blocks || []).indexOf(beforeTarget.target);

  const now = resolveFormattable(after.primary, { text });
  if (!now.ok) return { ok: false, evidence: { text, reason: `target-after-${String(now.ambiguity).toLowerCase()}` } };

  const beforeList = trackedListOf(before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable' } };
  const afterList = trackedListOf(after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } };
  const beforeOtherSignatures = new Set(beforeList.changes.filter(c => c.type === 'other').map(c => `${c.rawType}\u0000${c.author}\u0000${String(c.date)}\u0000${c.reviewedElement}`));

  const boundTo = c => {
    if (paragraphBound && c.reviewedElement !== null && c.reviewedElement !== undefined && String(c.reviewedElement) === String(targetEngineId)) return true;
    return beforeIndex >= 0 && !!c.object && c.object.blockIndex === beforeIndex;
  };

  const newOtherChanges = afterList.changes.filter(c => c.type === 'other'
    && !beforeOtherSignatures.has(`${c.rawType}\u0000${c.author}\u0000${String(c.date)}\u0000${c.reviewedElement}`));
  const boundTextPrMatches = newOtherChanges.filter(c => c.rawType === 'TextPr' && boundTo(c));
  const unboundMatches = newOtherChanges.filter(c => !boundTo(c));
  const boundCount = boundTextPrMatches.length;
  const unboundNewCount = unboundMatches.length;

  const t = rangeTerminal(after.primary, now.target, op);
  const freshFormatHolds = t.state === 'HOLDS';

  const ok = boundCount >= 1 && unboundNewCount === 0 && freshFormatHolds;
  return { ok, evidence: { text, format: op.format, paragraphBound, beforeIndex, boundCount, unboundNewCount, freshFormatHolds, level: 'RANGE_TRACKED' } };
}

const paragraphKey = b => (FORMATTABLE_KINDS.includes(b.kind) ? `${b.kind}|${b.level || ''}|${norm(b.text)}` : null);
const tableKey = b => JSON.stringify((b.rows || []).map(r => r.map(c => norm(c.text))));
const imageKey = i => JSON.stringify({ src: i.src || null, alt: i.alt || null, title: i.title || null });

function containsMultiset(haystack, needles) {
  const h = new Map();
  for (const v of haystack) h.set(v, (h.get(v) || 0) + 1);
  const missing = [];
  const need = new Map();
  for (const v of needles) need.set(v, (need.get(v) || 0) + 1);
  for (const [k, n] of need) if ((h.get(k) || 0) < n) missing.push({ key: k, expected: n, actual: h.get(k) || 0 });
  return { ok: missing.length === 0, missing };
}

/**
 * L3, PRIMITIVE_INTEGRAL (source docx-session-formatting.cjs:103-108 + verifyLiveRoundTrip):
 * the target text is still there exactly once, every OTHER paragraph/heading of the fresh
 * pre-mutation state survives (kind|level|text multiset), table shapes and images survive.
 */
/**
 * W-09 (design doc point 3): "every OTHER paragraph's ParaPr unchanged" for the
 * NEW fields -- the pre-existing whole-paragraph L3 above only ever checked OTHER paragraphs'
 * TEXT/EXISTENCE survival (`paragraphKey`/`containsMultiset`), never their FORMAT. This is NEW
 * coverage, scoped to exactly `NEW_PARA_LEVEL_KEYS` (tabs / the four border sides / the four
 * pagination flags) -- not a retroactive fix of the pre-existing fields, which this unit was not
 * asked to touch. A paragraph matched by text more than once (ambiguous) is skipped here, same
 * as `rangePreservation`'s own "text survival is the multiset check elsewhere" rule.
 */
function otherParagraphsNewFieldsUnchanged(target, before, after) {
  const changed = [];
  for (const blk of (before.primary.blocks || [])) {
    if (blk === target || !FORMATTABLE_KINDS.includes(blk.kind)) continue;
    const hits = (after.primary.blocks || []).filter(x => FORMATTABLE_KINDS.includes(x.kind) && norm(x.text) === norm(blk.text));
    if (hits.length !== 1) continue;
    for (const k of L3_PARA_LEVEL_KEYS) {
      const bv = blk.format ? blk.format[k] : undefined;
      const av = hits[0].format ? hits[0].format[k] : undefined;
      if (JSON.stringify(bv) !== JSON.stringify(av)) changed.push({ text: norm(blk.text).slice(0, 60), property: k, before: bv, after: av });
    }
  }
  return { ok: changed.length === 0, changed: changed.slice(0, 20) };
}

function verifyPreservation(op, before, after) {
  const target = before ? resolveFormattable(before.primary, effectiveSelector(op)).target : null;
  if (!target) return { ok: false, evidence: { reason: 'no before-target' } };
  const afterBlocks = after.primary.blocks || [];
  const targetCount = afterBlocks.filter(b => FORMATTABLE_KINDS.includes(b.kind) && norm(b.text) === norm(target.text)).length;
  const preserve = (before.primary.blocks || []).map(paragraphKey).filter(Boolean);
  const own = preserve.indexOf(paragraphKey(target));
  if (own >= 0) preserve.splice(own, 1);
  const text = containsMultiset(afterBlocks.map(paragraphKey).filter(Boolean), preserve);
  const tables = containsMultiset(afterBlocks.filter(b => b.kind === 'table').map(tableKey), (before.primary.blocks || []).filter(b => b.kind === 'table').map(tableKey));
  const images = containsMultiset((after.primary.images || []).map(imageKey), (before.primary.images || []).map(imageKey));
  const range = isRange(op) ? rangePreservation(op, target, before, after) : null;
  const otherNewFields = otherParagraphsNewFieldsUnchanged(target, before, after);
  const ok = targetCount === 1 && text.ok && tables.ok && images.ok && (!range || range.ok) && otherNewFields.ok;
  return { ok, evidence: { targetText: target.text, targetCount, untouchedText: text, tables, images, otherNewFields, ...(range ? { range } : {}), expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/**
 * The substring part of L3, per character from the runs of the fresh before- and after-states:
 * outside the range all seven text properties unchanged; inside it every property the operation
 * did NOT request unchanged; every other covered paragraph's run formatting unchanged.
 */
function rangePreservation(op, target, before, after) {
  const now = resolveFormattable(after.primary, { text: target.text });
  const b = rangeState(target, op.matchText, op.occurrence);
  const a = now.ok ? rangeState(now.target, op.matchText, op.occurrence) : { ok: false, reason: 'target-after-unresolved' };
  if (!b.ok || !a.ok) return { ok: false, reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` };
  if (b.start !== a.start || b.chars.length !== a.chars.length) return { ok: false, reason: 'range-position-changed' };
  const requested = Object.keys(op.format).filter(k => TEXT_KEYS.includes(k));
  const changed = [];
  for (let i = 0; i < b.chars.length; i += 1) {
    const inside = i >= b.start && i < b.end;
    for (const k of TEXT_KEYS) {
      if (inside && requested.includes(k)) continue;
      if (JSON.stringify(b.chars[i][k]) !== JSON.stringify(a.chars[i][k])) changed.push({ at: i, inside, property: k, before: b.chars[i][k], after: a.chars[i][k] });
    }
  }
  const others = [];
  for (const blk of (before.primary.blocks || [])) {
    if (blk === target || !FORMATTABLE_KINDS.includes(blk.kind) || !blk.runs) continue;
    const hits = (after.primary.blocks || []).filter(x => FORMATTABLE_KINDS.includes(x.kind) && norm(x.text) === norm(blk.text));
    if (hits.length !== 1) continue; // text survival is the multiset check above
    const cb = charFormats(blk);
    const ca = charFormats(hits[0]);
    if (!ca || JSON.stringify(cb) !== JSON.stringify(ca)) others.push(norm(blk.text).slice(0, 60));
  }
  return { ok: changed.length === 0 && others.length === 0, changedInTarget: changed.slice(0, 20), changedCount: changed.length, otherParagraphsChanged: others };
}

/** L2: in the final state the target is found once by its text and carries the wanted formatting. */
function wholeTaskChecks(op, finalObservation) {
  const sel = effectiveSelector(op);
  let text = sel && typeof sel.text === 'string' ? sel.text : null;
  // M5 sectionHeading + paragraphOrdinal: a formatting write keeps the paragraph count and text, so
  // the ordinal names the same paragraph in the final state -- its text is read from there
  if (text === null && sel && sel.sectionHeading !== undefined) {
    const r = resolveStableTarget(finalObservation.primary, sel);
    text = r.ok ? r.target.text : null;
  }
  if (text === null) return [{ name: `${op.id}: format target text known`, ok: false }];
  // W2.1: a later list step of this task declaredly turned the formatted paragraph into a list item
  // (planner metadata). The formatting postcondition is checked on that TEXT UNIT -- exactly one,
  // with its own format/run read -- not on a stale block kind.
  if (Array.isArray(op.successorTransforms) && op.successorTransforms.length) {
    const u = resolveTextUnit(finalObservation.primary, text);
    const node = u.ok && ['paragraph', 'list_item'].includes(u.unit.kind) ? u.unit.node : null;
    const holds = !!node && successorHolds(finalObservation.primary, node, op);
    return [
      { name: `${op.id}: format target present once (as a text unit; declared successor ${op.successorTransforms.join(', ')})`, ok: !!node },
      { name: `${op.id}: final ${isRange(op) ? 'RANGE ' : ''}formatting holds`, ok: holds },
    ];
  }
  const r = resolveFormattable(finalObservation.primary, { text });
  if (isRange(op)) {
    const t = r.ok ? rangeTerminal(finalObservation.primary, r.target, op) : { state: 'FAIL_CLOSED' };
    return [
      { name: `${op.id}: format parent present once`, ok: r.ok },
      { name: `${op.id}: final RANGE formatting holds`, ok: r.ok && t.state === 'HOLDS' },
    ];
  }
  const m = r.ok ? compare(r.target.format, op.format) : { ok: false };
  return [
    { name: `${op.id}: format target present once`, ok: r.ok },
    { name: `${op.id}: final formatting holds`, ok: r.ok && m.ok },
  ];
}

/** The semantic text this operation leaves behind (for a later operation's ref). */
function producedText(op) {
  const sel = effectiveSelector(op);
  return sel && typeof sel.text === 'string' ? sel.text : null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, normalizeWanted, compare, blockText, rangeState, rangeCommandBody,
  styleNamesOf, BORDER_SPACE_WRITE_INPUT, BORDER_SPACE_POINTS, formattableTextOccurrences,
  // GH #479 U5b: track mode ON, RANGE-targeted format_text -- offline tests call these directly,
  // the SAME shape paragraph.cjs's own U5a/U5c exports already follow.
  classifyUnderTrackMode, isTrackModeOn, trackedRangeCommandBody, verifyFormatTracked,
  // GH #479 U3: the family-interface methods adapterTrackChangesGate (adapter.cjs) reads --
  // the SAME {carries, reason} / boolean-or-null contract text.cjs's own rewrite_paragraph
  // already exposes.
  diagnosePendingRevisionGate, rewriteTargetCarriesPendingRevision,
  // GH #317: header-footer.cjs's own `format` field reuses these AS-IS (one validator/comparator,
  // not a second copy) to add `tabs` support -- the SAME W-09 shape this family already ships for
  // body paragraphs (points, align restricted to TAB_ALIGNS).
  normalizeTabs, tabsEqual, TAB_ALIGNS,
};
