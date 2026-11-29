'use strict';

const { norm, normKeepTabs: hfNorm, textUnits, tablesContent } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');
const { isExemptPart, partHostsOf, pendingRevisionTargetGate, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
// GH #316: the SAME validation formatting.cjs's own format_text already enforces -- ONE constant,
// not a second copy, so the two families cannot drift apart on what a format value means.
const { normalizeWanted, tabsEqual } = require('./formatting.cjs');
const { PARAGRAPH_KEYS } = require('./paragraph-props-stored.cjs'); // GH #466 U1-G11: the format_text paragraph spacing / indent fields
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets, trackedTextShape } = require('./track-on-bracket.cjs');

/**
 * GH #317 (real tab character): inventory.cjs's own norm() treats EVERY whitespace run, tab
 * included, as collapsible padding -- correct for the rest of the codebase, where a tab was always
 * forbidden input, but wrong HERE now that a literal `\t` is allowed content (a REAL `<w:tab/>`
 * element on write, LIVE-measured in the card's own probe). hfNorm keeps
 * every tab exactly where it is and otherwise behaves exactly like norm(): runs of SPACE-LIKE
 * whitespace collapse to one space, and only plain spaces at the ends are trimmed (a leading or
 * trailing TAB is content, not padding, and must survive the terminal-state comparison below).
 * Used for every exact text/lines comparison in this family; the plain emptiness checks in plan()
 * below intentionally keep using the PLAIN norm() -- a tab-only string has nothing to align after
 * it and stays rejected as empty, unchanged from before this card.
 */
// hfNorm is inventory.cjs's normKeepTabs (imported above): the inventory's own header/footer paragraph
// text uses the SAME function, so a tab written here is the tab read back there.

/**
 * DOCX `header-footer` family (M4 Wave 5): edit_header, edit_footer (P1, PRIMITIVE_INTEGRAL).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   registry    docx-agent-capabilities.cjs:33-34 (rich_structure set_header / set_footer;
 *               requires fresh_live_preflight + single_section)
 *   planner     docx-agent-planner.cjs:30 (section-global, NO selector), :66 (text required;
 *               variant default | even | title, default when absent)
 *   lower       docx-session-rich-structures.cjs:10-58 -- frame.evaluate on the INTERNAL logic
 *               document (the backdoor the owner brief forbids): more than one section ->
 *               'header-footer-multisection-not-live-accepted'; Get_/Set_<Kind>_<Variant>, a missing
 *               part created (Create_SectionHdrFtr); ClearContent() + AddText(text) = the WHOLE
 *               content replaced by one plain paragraph; even -> the DOCUMENT-wide even/odd flag;
 *               title -> the section's title-page flag; Set_CurHdrFtr(hf) leaves the cursor in the part
 *   retry/L2    docx-agent-idempotency.cjs:175-179, docx-agent-whole-verify.cjs:76,
 *               docx-rich-structures.cjs:94-100 (the part's normalized text equals the text; nothing else)
 *   source LIVE default header and footer on a ONE-section document (DOCX-WORD-POWER-USER-CAPABILITY-
 *               AUDIT.md:362); even/title session-level only
 *
 * Measured live before migrating (test/live/docx-header-footer-probe*.live.cjs, 2026-09-25):
 *   - the public API reads and writes every part: ApiDocument.GetSections / CreateSection,
 *     ApiSection.GetHeader(v, create) / GetFooter(v, create); with create=false a missing part is
 *     null. The HTML projection shows NO header/footer text (probe 1, 0 of 11), so the driver reads
 *     the parts itself. The section object is a new wrapper per call: the identity is the INDEX;
 *   - a section without a part of its own reads null; creating one writes ONLY that section (probe 1
 *     W5/W6: the others unchanged by the read);
 *   - RemoveAllElements leaves ONE (reset) paragraph; AddText into it gives exactly one plain
 *     paragraph: the text, default run properties, left alignment -- the old formatting is NOT
 *     kept (probe 2 Q1/Q4, a formatted and a two-paragraph part) = the source's semantics;
 *   - the public writes leave the cursor in the main body (internal docPosType 0 after every step,
 *     read-only control; a body write right after a header write landed in the body, probe 2 Q2);
 *   - the title-page and even/odd flags are WRITE-only in the public API (no getter); the title
 *     flag is readable only internally, the even/odd flag not even there (probe 2 Q5/Q6).
 *
 * Where the target differs from the source, stated:
 *   identity    section + kind + variant, explicit: `section: { index, of }` -- `of` is the
 *               section count the caller saw; a different count -> FAIL_CLOSED (never "the first").
 *               The source took the final section of a one-section document implicitly.
 *   variants    default, title, even: SUPPORTED (M5, owner decision after 28799 / 28808, option A).
 *               The flags that make a variant visible (title page: per section; even/odd: document-
 *               wide, target probe 2) have no public getter: they are read READ ONLY from the internal
 *               section (EO_INTERNAL_DEPENDENCY READ; unread -> FAIL_CLOSED ...-flag-unobservable).
 *               The write uses the public API only: GetHeader/GetFooter(variant, true) + the content,
 *               then SetTitlePage(true) / SetEvenAndOddHdrFtr(true) when the flag was off. Turning a
 *               flag on switches UNREQUESTED slots too (title: the other kind of that section's first
 *               page; even: both kinds on the even pages of every section) -- allowed only when each
 *               of them is PROVABLY unchanged (both provably empty, or both own parts with identical
 *               content); unknown / inherited -> FAIL_CLOSED before dispatch. No slot is created or
 *               copied. The terminal state is the part AND its flag on; L3 also requires every other
 *               flag unchanged. Re-measure the internal readers after every Euro-Office release
 *               (test/live/docx-hf-variant-target-probe.live.cjs).
 *   sections    more than one section is SUPPORTED when it is safe (the source refused it):
 *               a part is inherited by the following sections that have none of their own, so a
 *               write where a LATER section has no own part of the same kind+variant ->
 *               FAIL_CLOSED_UNSUPPORTED_SHAPE:later-section-inherits-this-part:<sections> (GH #289 H-07a: written when
 *               the caller names exactly those sections in `inheritedBy`); a missing part on a
 *               section that has a previous one would break the link ->
 *               FAIL_CLOSED_UNSUPPORTED_SHAPE:linked-to-previous. A one-section document keeps the
 *               source's create-if-missing.
 *   content     a part holding anything but paragraphs of runs (a field, a table, an image) is
 *               refused (the replacement would destroy it silently).
 *   L1          the part holds exactly one paragraph with the text (the source compared the text).
 *   L3 (P1)     the body (text units in order, tables, notes, bookmarks, images) and EVERY other part
 *               of every section unchanged, the section count unchanged -- owner W5 points 11/21/22.
 *               The source audit placed these intents P0; the target is P1 by the owner brief.
 *   retry       SATISFIED from the fresh part (one paragraph, the text), never from the old text.
 *   text        non-empty, no tab or line break (one paragraph).
 *
 * GH #289 H-04b: `pageNumber: true` (full mode only) puts a PAGE field after the text in the one paragraph (public
 * AddPageNumber, LIVE probe 1 W4); L1/retry: the paragraph holds the text AND exactly one PAGE field.
 *
 * GH #289 paragraph mode (docs/GH289-HF-DOCUMENTED-LIMITS-DECISION.md, H-01): `paragraph: { index, of }` changes the
 * text of ONE paragraph of an EXISTING part instead of replacing the part. `of` is the part's paragraph count the
 * caller saw (a different count -> FAIL_CLOSED, never "the nearest"). Measured LIVE (probe 1 W1/W2/W3/W6, kept after a
 * fresh reopen): the text of the paragraph's ONE text run is changed in place (ClearContent + AddText on that run), so
 * the paragraph style (e.g. the built-in Header), the alignment, the run's bold / font / size, and every run with no
 * text -- a PAGE field, an image -- are kept. The part must hold only paragraphs of runs (a table in the part: refused);
 * the paragraph must have exactly ONE run with text (two differently formatted runs: refused -- which format the new
 * text takes would be a guess). No part is created and no variant is activated in this mode. L1: that paragraph holds
 * the text, the count unchanged. L3: that paragraph's style, alignment, run properties and inline content unchanged,
 * every other paragraph of the part unchanged, plus everything the full mode compares (every other part, the body,
 * the flags). Retry: SATISFIED from the fresh paragraph text.
 *
 * GH #316 (optional `format`): the header/footer text could not be formatted (edit_header/edit_footer
 * took no selector; format_text's own selector is a body-text lookup that never searches a header/footer part).
 * LIVE-measured first (test/live/docx-gh316-header-footer-format-probe.live.cjs, probe1.json): the public API formats
 * a header/footer run exactly the way it formats a body run, and the write round-trips through a fresh reopen. The
 * accepted keys are a SUBSET of format_text's own TEXT_KEYS plus `alignment` -- HF_FORMAT_KEYS below -- reusing
 * formatting.cjs's own normalizeWanted (no second validator). The write applies to the run.GetRange() (NOT the bare
 * run) for every key: the LIVE probe measured that a bare run.SetFontSize(n) takes HALF-POINTS (probe1.json, WRITE
 * via the raw run); the SAME call on run.GetRange() takes POINTS instead (format_text's own convention,
 * formatting.cjs's commandBody) -- measured by THIS candidate's own product harness
 * (test/live/docx-gh316-header-footer-format-product.live.cjs, GH #316 review R1, LIVE: 28pt stored as
 * w:sz="56"), not by the probe (which never called GetRange()). Calling SetFontSize directly on the bare run would
 * silently write half the requested size. Alignment is paragraph-level (ApiParagraph.SetJc,
 * the SAME sugar the M4 Wave 5 setup probe already used). L1 re-reads the SAME run/paragraph the write targeted, from
 * read_headers_footers: run-level keys (bold/italic/underline/strike/fontFamily/color) from `paras[idx].runs[0]`,
 * `fontSize` from the PARAGRAPH-level `paras[idx].format.fontSize` instead -- the LIVE probe measured that
 * `runs[0].fontSize` carries the RAW half-point value (docx-driver.cjs's header/footer run reader has no `/2`, unlike
 * its body-run sibling two reads above it in the same file) while `format.fontSize` is already correctly halved; that
 * asymmetry is a pre-existing, narrower gap (flagged separately, NOT fixed by this card -- the explicit ask was
 * "+color a runs-ban", not a fontSize fix) and this family's own L1 works around it by reading the field that is
 * already correct rather than the field that is not.
 *
 * GH #317 "lines": an optional `lines: string[]` instead of `text` -- a FULL-PART write
 * of N paragraphs, mutually exclusive with `text` (exactly one of the two) and with `paragraph` (lines IS a
 * full-replacement mode, like text, never a single-existing-paragraph edit). Every paragraph shares the SAME
 * optional `format` (tabs included) -- there is no per-line format in this release. MECHANISM
 * (LIVE-measured, the card's own 2b probe): RemoveAllElements leaves ONE reset paragraph (line 0,
 * via the SAME GetElement(0)+AddText the single-text mode already uses); every further line is a NEW paragraph
 * via `hf.Push` (a header/footer part has Push but no AddElement -- measured in the card's FIRST probe). L1
 * (`linesTerminal`): the part holds exactly `lines.length` paragraphs, each one's text matching its own line, in
 * order, AND (if `format` is given) every paragraph's format -- not just the first. Loss-checking before a
 * replacement (`replacementLossLines`): generalizes the single-paragraph `replacementLoss` over EVERY existing
 * paragraph, since RemoveAllElements destroys all of them regardless of the new line count -- a part with N
 * existing paragraphs written with M lines is checked on its N paragraphs, exactly like the M5 gate 6 safety
 * boundary already does for the single-paragraph case, just not count-restricted to 1. `pageNumber` is not
 * supported with `lines` (no measured round for a PAGE field inside a multi-paragraph part).
 *
 * GH #317 "real tab character" (CANDIDATE, built on the card's own real-tab-character LIVE probe,
 * NOT YET LIVE-confirmed by this candidate itself): a literal `\t` in `text`/`lines` is now ALLOWED (`\r`/`\n`
 * remain forbidden). WRITE mechanism (LIVE-measured by the probe): `AddText` carrying a literal `\t`
 * lowers to a REAL `<w:tab/>` run-content element, not a literal character -- the simplest of the two
 * measured paths (the alternative, `ApiParagraph.AddTabStop()` before `AddText`, produces the SAME
 * element; this candidate keeps the single-call AddText path, unchanged from every other write here).
 * READ: the probe found the per-RUN text (`paras[i].runs[j].text`) already carries the tab, but the
 * PARAGRAPH's own `GetText()` drops it -- docx-driver.cjs's header/footer paragraph reader now builds
 * `paras[i].text` by JOINING the run texts (when every child is a run and the runs read did not
 * throw) instead of trusting the paragraph object's own GetText(); this is a HYPOTHESIS about the
 * root cause, not yet LIVE-confirmed -- verify with a LIVE run of this candidate.
 * COMPARISON: a tab is CONTENT here, not collapsible padding -- every exact
 * text/lines comparison in this family (`terminal`, `linesTerminal`, `paragraphTerminal`, the
 * paragraph-mode structural check, and the paragraph-mode old-text re-check inside commandBody's own
 * generated script) uses `hfNorm` (below) instead of inventory.cjs's own `norm`, which would silently
 * strip every tab before comparing. LOSS GUARD: `replacementLoss`/`replacementLossLines` no longer
 * count a `tab` inline marker as a loss -- it is part of the text the new text/lines carries, not
 * content a full replacement destroys; every OTHER inline type (image, PAGE field, ...) is unchanged.
 */

const KIND = Object.freeze({ edit_header: 'header', edit_footer: 'footer' });
// GH #316: the format_text TEXT_KEYS run-level subset this family supports + `alignment` (paragraph-level). NOT the
// full TEXT_KEYS set (language/highlight/vertAlign/characterSpacing are NOT part of the owner-decided candidate).
// GH #317: + 'tabs' -- the SAME W-09 shape format_text already ships for body paragraphs
// (points, align restricted to formatting.cjs's own TAB_ALIGNS), reused as-is (normalizeWanted
// already validates it; formatMatches/replacementLoss/commandBody below add the paragraph-level
// handling, the same place 'alignment' already lives).
// GH #466 U1-G11: + the format_text PARAGRAPH spacing / indent fields (points: spaceBefore | spaceAfter | lineSpacing | lineSpacingRule + lineHeight | indentLeft | indentRight | indentFirstLine), the SAME names / units / ranges / pairing as
// format_text (normalizeWanted below validates them), written on the paragraph's own ParaPr next to `alignment`, read back from the part's paragraph format, and judged again from the SAVED package (paragraph-props-stored.cjs).
const HF_FORMAT_KEYS = Object.freeze(['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'color', 'alignment', 'tabs', ...PARAGRAPH_KEYS]);
const VARIANTS = Object.freeze(['default', 'even', 'title']);
// M5 (owner decision after 28799 / 28808, option A): title and even are supported. Their visibility
// flags (title page: per section; even/odd: document-wide) are read internally, READ ONLY
// (EO_INTERNAL_DEPENDENCY READ -- the driver's section read); an unread flag refuses the write.
const SUPPORTED_VARIANTS = Object.freeze(['default', 'title', 'even']);

/** GH #289 H-07a: the optional `inheritedBy` acknowledgement -> null (absent) | a frozen ascending list | false (malformed). */
function inheritedByDescriptor(v, section) {
  if (v === undefined) return null;
  if (!Array.isArray(v) || !v.every(Number.isInteger)) return false;
  const ok = v.every((x, i) => x > section.index && x < section.of && (i === 0 || x > v[i - 1]));
  return ok ? Object.freeze([...v]) : false;
}

/**
 * GH #289 H-07a: the sections that SHOW this part without having one of their own -- the later sections, in order, up
 * to the first one with its own part of the same kind + variant (ECMA-376: a section without a header/footer reference
 * inherits the previous section's). A write to the part changes what these sections show.
 */
function inheritingSections(sections, op) {
  const out = [];
  for (let j = op.sectionIndex + 1; j < sections.length && !partAt(sections, j, op.part, op.variant); j += 1) out.push(j);
  return out;
}

/** GH #289 H-07a: an inheriting set is written only when the caller named it exactly (never implicit). */
function inheritanceGuard(s, op) {
  const aff = inheritingSections(s.sections, op);
  const named = op.inheritedBy || null;
  // the reason NAMES the set (the receipt carries the reason, not the evidence): the caller acknowledges it by inheritedBy
  if (named === null) return aff.length ? `FAIL_CLOSED_UNSUPPORTED_SHAPE:later-section-inherits-this-part:${aff.join(',')}` : null;
  return JSON.stringify(aff) === JSON.stringify(named) ? null : `FAIL_CLOSED:inherited-by-mismatch:${aff.join(',') || 'none'}`;
}

/** GH #289: the optional `paragraph` descriptor -> null (absent) | { index, of } | false (malformed). */
function paragraphDescriptor(q) {
  if (q === undefined) return null;
  const valid = q && typeof q === 'object' && Object.keys(q).sort().join(',') === 'index,of' && Number.isInteger(q.index) && Number.isInteger(q.of);
  return valid && q.of >= 1 && q.index >= 0 && q.index < q.of ? Object.freeze({ index: q.index, of: q.of }) : false;
}

/** GH #487 U2: the optional `runs` run-level replace-list -> null (absent) | a frozen array of
 * {index,text} | false (malformed). Requires paragraph mode (checked by the caller in plan());
 * mutually exclusive with text/lines/format/pageNumber. */
function runsDescriptor(v, runsOf) {
  if (v === undefined) return null;
  if (!Number.isInteger(runsOf) || runsOf < 1) return false;
  if (!Array.isArray(v) || v.length < 1 || v.length > runsOf) return false;
  const seen = new Set();
  for (const item of v) {
    if (!item || typeof item !== 'object' || Object.keys(item).sort().join(',') !== 'index,text') return false;
    if (!Number.isInteger(item.index) || item.index < 0 || item.index >= runsOf) return false;
    if (seen.has(item.index)) return false;
    seen.add(item.index);
    if (typeof item.text !== 'string' || !norm(item.text) || /[\r\n]/.test(item.text)) return false;
  }
  return Object.freeze(v.map(x => Object.freeze({ index: x.index, text: x.text })));
}

/** GH #487 U4 (+ U6): the optional `keep` acknowledgment -> null (absent) | the frozen `['table']` |
 * `['image']` | `['field']` | false (malformed). SUPPORTED today: exactly one of the three kinds
 * (never a combination -- GH #487 U6's own card leaves `['table','image']` etc. to a future round,
 * conditional on whether this round's mechanism turns out to generalize that far; the technique
 * probe this round ran did not exercise a combination). `['table']` -- LIVE-measured (U4/U4-b/U4-c):
 * a part holding exactly ONE table, where the caller's `lines` count matches the part's own
 * non-table paragraph count exactly, can be written by reusing each EXISTING paragraph's OWN text
 * run in place (ClearContent + AddText), never removing or creating any element -- so the table
 * (and its position) is structurally untouched, no engine auto-appended paragraph can occur (that
 * artifact is triggered specifically by removal, LIVE-confirmed separately: U4-b's own N1).
 * `['image']` / `['field']` -- LIVE-measured (U6's own technique probe, kor2): a part holding
 * exactly one IMAGE-only or PAGE-FIELD-only paragraph (no text run) can be written the SAME way,
 * reusing every OTHER (plain-text) paragraph's own run in place and structurally skipping the kept
 * one (never reused, never deleted, never an insertion target) -- UNLIKE a kept table, leaving the
 * kept paragraph as the part's own last element does NOT trigger the engine's "never end on a
 * table" auto-append (U6 kor2's own IMG_DEL/FLD_DEL rounds, LIVE: no extra empty paragraph) --
 * that quirk is specific to `<w:tbl>`, an ordinary `<w:p>` is never subject to it, whatever it
 * holds. */
const KEEP_KINDS = Object.freeze(['table', 'image', 'field']);
function keepDescriptor(v) {
  if (v === undefined) return null;
  return Array.isArray(v) && v.length === 1 && KEEP_KINDS.includes(v[0]) ? Object.freeze([v[0]]) : false;
}
/** GH #487 U6: the inline-type tags docx-driver.cjs's own inlineTypesOf() surfaces for an inline
 * image (image-insert.cjs's own 'hasDrawing' check already keys on this exact set) and for a
 * PAGE-shaped field -- the existing FIELD_INLINE_TYPES (complex: fldChar/instrText) plus the
 * simple-field marker 'pgNum' this family's own pageNumberOk() already reads. */
const IMAGE_INLINE_TYPES = Object.freeze(['blipFill', 'image', 'paraDrawing']);

function plan(step, index) {
  const kind = KIND[step.intent];
  if (!kind) return { ok: false, detail: `step ${index}: ${step.intent} is not a header-footer intent` };
  const variant = step.variant === undefined || step.variant === null ? 'default' : String(step.variant);
  if (!VARIANTS.includes(variant)) return { ok: false, detail: `step ${index}: ${step.intent} variant must be one of ${VARIANTS.join(', ')}` };
  const s = step.section;
  if (!s || typeof s !== 'object' || Object.keys(s).sort().join(',') !== 'index,of' || !Number.isInteger(s.index) || !Number.isInteger(s.of) || s.of < 1 || s.index < 0 || s.index >= s.of) {
    return { ok: false, detail: `step ${index}: ${step.intent} requires section: { index, of } (integers, 0 <= index < of = the section count) -- no implicit section` };
  }
  if (step.selector !== undefined) return { ok: false, detail: `step ${index}: ${step.intent} takes no text selector (the target is section + kind + variant)` };
  // GH #317 "lines": a full-part write of N paragraphs, instead of the one `text` paragraph --
  // mutually exclusive with `text` (exactly one of the two), and with `paragraph` (lines REPLACES
  // the whole part, the same way the single-text full mode does; it never targets one EXISTING
  // paragraph). Measured LIVE (the 2b probe): RemoveAllElements +
  // GetElement(0) for line 0, Push for every further line -- generalizing the SAME mechanism the
  // single-paragraph full-replacement path below already uses for its one reset paragraph.
  const hasText = typeof step.text === 'string';
  const hasLines = step.lines !== undefined;
  // GH #487 U2: `runs` is a THIRD alternative to text/lines -- a run-level replace-list for a
  // multi-text-run paragraph (the formatting of each named run stays unchanged, never guessed).
  const hasRuns = step.runs !== undefined;
  if ([hasText, hasLines, hasRuns].filter(Boolean).length !== 1) return { ok: false, detail: `step ${index}: ${step.intent} requires exactly one of text, lines, or runs` };
  if (hasLines && (!Array.isArray(step.lines) || step.lines.length < 1 || !step.lines.every(x => typeof x === 'string' && norm(x)))) {
    return { ok: false, detail: `step ${index}: ${step.intent} lines must be a non-empty array of non-empty strings` };
  }
  // GH #317 (real tab character): a literal `\t` is now ALLOWED (a real <w:tab/>, LIVE-measured);
  // `\r`/`\n` remain forbidden (still "one paragraph", never a line break).
  if (hasLines && step.lines.some(x => /[\r\n]/.test(x))) return { ok: false, detail: `step ${index}: ${step.intent} each line must not contain a line break (one paragraph per line)` };
  if (hasText) {
    if (!norm(step.text)) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty text` };
    if (/[\r\n]/.test(step.text)) return { ok: false, detail: `step ${index}: ${step.intent} text must not contain a line break (one paragraph)` };
  }
  const para = paragraphDescriptor(step.paragraph);
  const inheritedBy = inheritedByDescriptor(step.inheritedBy, s);
  if (step.pageNumber !== undefined && typeof step.pageNumber !== 'boolean') return { ok: false, detail: `step ${index}: ${step.intent} pageNumber must be a boolean` };
  if (step.pageNumber === true && para) return { ok: false, detail: `step ${index}: ${step.intent} pageNumber is a full-part write (it cannot be combined with paragraph)` };
  if (step.pageNumber === true && hasLines) return { ok: false, detail: `step ${index}: ${step.intent} pageNumber cannot be combined with lines` };
  if (hasLines && para) return { ok: false, detail: `step ${index}: ${step.intent} lines cannot be combined with paragraph (lines replaces the whole part, like text)` };
  if (inheritedBy === false) return { ok: false, detail: `step ${index}: ${step.intent} inheritedBy must be an ascending list of the later section indexes (> section.index, < section.of)` };
  if (para === false) return { ok: false, detail: `step ${index}: ${step.intent} paragraph must be { index, of } (integers, 0 <= index < of = the part's paragraph count)` };
  // GH #487 U2: `runs` targets ONE existing paragraph's text runs, by their own index among the
  // paragraph's text-bearing runs -- it requires paragraph mode, never formatting (per-run
  // formatting is a later, separate ask), and never pageNumber.
  if (hasRuns && !para) return { ok: false, detail: `step ${index}: ${step.intent} runs requires paragraph (it targets one existing paragraph's text runs)` };
  if (hasRuns && step.format !== undefined) return { ok: false, detail: `step ${index}: ${step.intent} runs cannot be combined with format (per-run formatting is not requested; each run's own formatting stays unchanged)` };
  if (step.pageNumber === true && hasRuns) return { ok: false, detail: `step ${index}: ${step.intent} pageNumber cannot be combined with runs` };
  const runs = hasRuns ? runsDescriptor(step.runs, step.runsOf) : null;
  if (hasRuns && runs === false) return { ok: false, detail: `step ${index}: ${step.intent} runs must be a non-empty array of {index, text} (integer 0 <= index < runsOf, unique, text non-empty with no line break), and runsOf must be a positive integer naming the paragraph's own text-run count` };
  // GH #487 U4: `keep` is the explicit acknowledgment that a table in the part is to be KEPT (and
  // its position preserved) -- it requires `lines` (the full-part mode this modifies), never
  // `format` (per-paragraph formatting is never requested in this mode, the SAME discipline `runs`
  // above already uses). Without `keep`, a table-holding part is still refused by shapeGuard's own
  // `!simple` check, unchanged.
  const hasKeep = step.keep !== undefined;
  if (hasKeep && !hasLines) return { ok: false, detail: `step ${index}: ${step.intent} keep requires lines (it acknowledges a table kept by the full-part lines write)` };
  if (hasKeep && step.format !== undefined) return { ok: false, detail: `step ${index}: ${step.intent} keep cannot be combined with format (per-paragraph formatting is not requested; each paragraph's own formatting stays unchanged)` };
  const keep = hasKeep ? keepDescriptor(step.keep) : null;
  if (hasKeep && keep === false) return { ok: false, detail: `step ${index}: ${step.intent} keep must be exactly ['table'] -- the only acknowledged shape today` };
  // GH #316: optional run/paragraph formatting on the ONE paragraph this intent writes -- a subset
  // of format_text's own keys (HF_FORMAT_KEYS), validated by the SAME normalizeWanted it uses.
  let format;
  if (step.format !== undefined) {
    if (!step.format || typeof step.format !== 'object' || Array.isArray(step.format)) return { ok: false, detail: `step ${index}: ${step.intent} format must be an object` };
    const unknown = Object.keys(step.format).filter(k => !HF_FORMAT_KEYS.includes(k));
    if (unknown.length) return { ok: false, detail: `step ${index}: ${step.intent} format properties are limited to ${HF_FORMAT_KEYS.join(', ')} -- unknown: ${unknown.join(', ')}` };
    const w = normalizeWanted(step.format);
    if (!w.ok) return { ok: false, detail: `step ${index}: ${w.detail}` };
    format = w.wanted;
  }
  const selector = Object.freeze({ section: Object.freeze({ index: s.index, of: s.of }), part: kind, variant, ...(para ? { paragraph: para } : {}) });
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector, part: kind, variant, sectionIndex: s.index, sectionCount: s.of,
    ...(hasLines ? { lines: Object.freeze([...step.lines]) } : hasRuns ? {} : { text: step.text }),
    ...(para ? { paragraphIndex: para.index, paragraphCount: para.of } : {}), ...(inheritedBy ? { inheritedBy } : {}), ...(step.pageNumber === true ? { pageNumber: true } : {}),
    ...(format ? { format } : {}), ...(runs ? { runs, runsOf: step.runsOf } : {}), ...(keep ? { keep } : {}), preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

// ---- the observation ----------------------------------------------------------------------------

const partAt = (sections, i, kind, variant) => (sections[i] && sections[i][kind] ? sections[i][kind][variant] : null);
// GH #317: hfNorm, not norm -- a tab in `text` must still match a tab in the read-back p.text.
const terminal = (part, text) => !!part && part.paragraphs === 1 && part.paras.length === 1 && part.paras[0].text === hfNorm(text);
// GH #317 "lines": the N-paragraph analogue of `terminal` above -- the part holds EXACTLY `lines.length`
// paragraphs, each one's text matching the corresponding line, in order.
const linesTerminal = (part, lines) => !!part && part.paragraphs === lines.length && part.paras.length === lines.length && part.paras.every((p, i) => p.text === hfNorm(lines[i]));
// GH #289 H-04b: with pageNumber the one paragraph also holds exactly one PAGE field (the public ToJSON names it pgNum) and
// nothing else; without it the paragraph holds no field (a stale field from an earlier write is not the requested state)
const pageNumberOk = (part, op) => { const inl = part && part.paras[0] && part.paras[0].inline; return Array.isArray(inl) && JSON.stringify(inl) === JSON.stringify(op.pageNumber ? ['pgNum'] : []); };
const paragraphMode = op => Number.isInteger(op.paragraphIndex);
const linesMode = op => Array.isArray(op.lines);
// GH #487 U2: the run-level replace-list mode (a THIRD paragraph-mode sub-mode, alongside the
// existing single-text one).
const runsMode = op => Array.isArray(op.runs);
// GH #289 H-05 (LIVE, docs/evidence/gh289-290-remaining-probe-20261023.json): in a part that also holds tables the paragraph mode
// counts the part's OWN paragraphs (a table and the paragraphs inside its cells are not counted) and leaves every table as it is
const paragraphCountOf = part => (part.withTables ? part.paras.length : part.paragraphs);
// GH #289 paragraph mode: the part still holds the caller's paragraph count, and the named paragraph holds the text
// GH #317: hfNorm, not norm -- same reason as terminal()/linesTerminal() above.
const paragraphTerminal = (part, op) => !!part && paragraphCountOf(part) === op.paragraphCount && part.paras.length === op.paragraphCount && part.paras[op.paragraphIndex].text === hfNorm(op.text);
/** GH #487 U2: the paragraph's own text-bearing runs, in order (never the raw run list -- a
 * field/image run with no text is not a "run" a caller can target or count). */
function textRunsOf(part, paragraphIndex) {
  const p = part && part.paras && part.paras[paragraphIndex];
  return p && Array.isArray(p.runs) ? p.runs.filter(r => r.text !== '') : null;
}
/** GH #487 U2: done iff the text-run count matches the caller's own runsOf AND every requested
 * index already reads the requested text (hfNorm -- tab-preserving, same reason every other
 * exact comparison in this family uses it). */
const runsTerminal = (part, op) => {
  const tr = textRunsOf(part, op.paragraphIndex);
  return !!tr && tr.length === op.runsOf && op.runs.every(r => hfNorm(tr[r.index].text) === hfNorm(r.text));
};
// GH #487 U4: the table-keeping full-part mode (a THIRD `lines`-family sub-mode, alongside the
// existing destructive `lines` rebuild).
const keepTableMode = op => Array.isArray(op.keep);
/** GH #487 U4: done iff the part's own non-table paragraph count matches `lines.length` (GH #289
 * H-05's own `paragraphCountOf`, not the raw `part.paragraphs`) AND every paragraph's text already
 * reads its own line, in order (hfNorm -- same tab-preserving comparison as everywhere else). */
// GH #487 U5 (LIVE-measured, round 2): when lines.length differs from the part's
// pre-write paragraph count, the write is a structural mutation (insert/delete) -- if it leaves
// the table as the part's own last element, the engine re-asserts its own "never ends on a table"
// invariant AT SAVE, appending exactly ONE empty trailing paragraph (LIVE-confirmed: an in-session
// Delete() of it is itself undone again by the same save). The terminal state therefore accepts
// EITHER an exact match OR an exact match plus that one, genuinely-empty, trailing paragraph --
// never more, and never a non-empty one (that would be a REAL loss, not the known engine artifact).
const keepTableTerminal = (part, op) => {
  if (!part || paragraphCountOf(part) !== part.paras.length) return false;
  const n = part.paras.length;
  const want = op.lines.length;
  if (n === want) return part.paras.every((p, i) => p.text === hfNorm(op.lines[i]));
  if (n === want + 1) return part.paras[n - 1].text === '' && part.paras.slice(0, want).every((p, i) => p.text === hfNorm(op.lines[i]));
  return false;
};
const OTHER_KIND = Object.freeze({ header: 'footer', footer: 'header' });

/**
 * GH #316: whether the target paragraph's observed format matches `op.format` (true if op.format is
 * absent -- every existing caller's `done` check is unaffected). Run-level keys (bold/italic/
 * underline/strike/fontFamily/color) read from the ONE run's own `runs[0]`; `fontSize` reads from the
 * PARAGRAPH-level `format.fontSize` instead (see this family's module comment: `runs[0].fontSize`
 * carries the driver's un-halved raw value, `format.fontSize` is already correct).
 */
function formatMatches(part, idx, wanted) {
  if (!wanted) return true;
  const para = part && part.paras && part.paras[idx];
  if (!para) return false;
  const run = Array.isArray(para.runs) && para.runs.length === 1 ? para.runs[0] : null;
  for (const k of Object.keys(wanted)) {
    if (k === 'alignment') { if (!para.format || para.format.alignment !== wanted.alignment) return false; continue; }
    // GH #466 U1-G11: the paragraph spacing / indent fields have NO live read on a header / footer paragraph (the shared paragraphFormat reader -- docx-driver.cjs, also the table-cell reader -- carries the character
    // format, style, alignment and tabs only; LIVE, GH #466 U1-G11 round 1: the write STORED, the live L1 could not read it back -> DISPATCHED_OUTCOME_UNKNOWN). They are STORED-ONLY: never judged here, the saved package decides
    // (paragraph-props-stored.cjs, run by docx-write-tools.cjs), and partState never lets a request that names one be satisfied-before-dispatch.
    if (PARAGRAPH_KEYS.includes(k)) continue;
    if (k === 'fontSize') { if (!para.format || typeof para.format.fontSize !== 'number' || Math.abs(para.format.fontSize - wanted.fontSize) > 0.01) return false; continue; }
    // GH #317: tabs are PARAGRAPH-level, like alignment -- read from para.format.tabs, never run[k].
    if (k === 'tabs') { if (!para.format || !tabsEqual(para.format.tabs, wanted.tabs)) return false; continue; }
    if (!run) return false;
    if (k === 'color') { if (typeof run.color !== 'string' || run.color.toUpperCase() !== String(wanted.color).toUpperCase()) return false; continue; }
    if (run[k] !== wanted[k]) return false;
  }
  return true;
}

/** The even/odd flag is document-wide: every section must report the same readable value, else null (unknown). */
function evenFlag(sections) {
  const values = sections.map(s => s.evenAndOdd);
  return values.length && values.every(v => v === values[0] && typeof v === 'boolean') ? values[0] : null;
}

/** Is the variant's visibility flag on? true | false | null (unread / inconsistent). default: always visible. */
function flagOn(sections, op) {
  if (op.variant === 'title') { const v = sections[op.sectionIndex] && sections[op.sectionIndex].titlePage; return typeof v === 'boolean' ? v : null; }
  if (op.variant === 'even') return evenFlag(sections);
  return true;
}

/** The state that decides classification, resolution and verification, from ONE observation. */
function partState(primary, op) {
  const d = primary && primary.document;
  const sections = d ? d.sections : null;
  if (!Array.isArray(sections)) return { ok: false, reason: 'sections-unreadable' };
  if (sections.length !== op.sectionCount) return { ok: false, reason: 'FAIL_CLOSED:section-descriptor-mismatch', sectionCount: sections.length };
  const part = partAt(sections, op.sectionIndex, op.part, op.variant);
  const flag = flagOn(sections, op);
  // GH #316: formatMatches is a no-op (returns true) when op.format is absent -- every pre-existing op unaffected.
  // GH #317 "lines": N-paragraph analogue of the single-text full mode -- every paragraph must match
  // its own line AND (if op.format is present) every paragraph's format, not just one.
  // GH #487 U6: keepTableTerminal stays the exact table-mode check (zero regression risk); any
  // other keep kind goes to the new, general keepSpecialTerminal.
  const textDone = paragraphMode(op) ? (runsMode(op) ? runsTerminal(part, op) : paragraphTerminal(part, op)) : linesMode(op) ? (keepTableMode(op) ? (op.keep[0] === 'table' ? keepTableTerminal(part, op) : keepSpecialTerminal(part, op)) : linesTerminal(part, op.lines)) : terminal(part, op.text) && (!op.pageNumber || pageNumberOk(part, op));
  const formatOk = linesMode(op) ? !!part && part.paras.every((_, i) => formatMatches(part, i, op.format)) : formatMatches(part, paragraphMode(op) ? op.paragraphIndex : 0, op.format);
  const liveDone = textDone && flag === true && formatOk;
  // GH #466 U1-G11: a request that names a stored-only paragraph field is NEVER satisfied-before-dispatch (the live read cannot see it): the idempotent write is repeated and the saved package judges it
  const storedOnlyAsked = !!op.format && PARAGRAPH_KEYS.some(k => Object.prototype.hasOwnProperty.call(op.format, k));
  const done = liveDone && !storedOnlyAsked;
  return { ok: true, sections, part, flag, defaultText: d.defaultText || null, done, liveDone, storedOnlyAsked };
}

/**
 * What a slot SHOWS, provably: OWN (the section's own part; key = its content), NONE (no own part and
 * no earlier section has one of this kind + variant: provably empty) or INHERITED (no own part but an
 * earlier section has one -- what it shows is not observable through the API: fail closed).
 */
function slotState(sections, i, kind, variant) {
  const own = partAt(sections, i, kind, variant);
  if (own) return { state: 'OWN', key: JSON.stringify([own.paragraphs, own.simple, own.paras.map(x => [x.text, x.format]), own.tables]) };
  for (let j = 0; j < i; j += 1) if (partAt(sections, j, kind, variant)) return { state: 'INHERITED' };
  return { state: 'NONE' };
}

/**
 * Turning a variant's flag ON makes the variant slot shown instead of the default one -- on the first
 * page of THAT section (title) or on the even pages of EVERY section (even/odd is document-wide), for
 * BOTH kinds. Owner decision (option A): activate only if every unrequested slot that switches is
 * PROVABLY unchanged -- both provably empty, or both own parts with identical content. The target
 * slot itself is the requested change. Nothing is created or copied.
 */
function activationGuard(s, op) {
  const pairs = op.variant === 'title'
    ? [[op.sectionIndex, OTHER_KIND[op.part]]]
    : s.sections.flatMap((_, i) => ['header', 'footer'].map(k => [i, k])).filter(([i, k]) => !(i === op.sectionIndex && k === op.part));
  for (const [i, k] of pairs) {
    const shown = slotState(s.sections, i, k, 'default');
    const after = slotState(s.sections, i, k, op.variant);
    const where = `section-${i}-${k}`;
    if (shown.state === 'INHERITED' || after.state === 'INHERITED') return `FAIL_CLOSED_UNSUPPORTED_SHAPE:${op.variant}-activation-inherited-${where}`;
    const same = (shown.state === 'NONE' && after.state === 'NONE') || (shown.state === 'OWN' && after.state === 'OWN' && shown.key === after.key);
    if (!same) return `FAIL_CLOSED_UNSUPPORTED_SHAPE:${op.variant}-activation-changes-unrequested-${where}`;
  }
  return null;
}

/** Why a write here is unsafe, or null (owner W5 points 12-14, 29-30). */
function flagGuard(s, op) {
  if (s.flag !== null) return null;
  return op.variant === 'even' && s.sections.some(x => typeof x.evenAndOdd === 'boolean')
    ? 'FAIL_CLOSED_UNSUPPORTED_SHAPE:even-flag-inconsistent-across-sections'
    : `FAIL_CLOSED_UNSUPPORTED_SHAPE:variant-${op.variant}-flag-unobservable`;
}

/** B21: every section's variant state must be KNOWN (true/false) -- the preservation check compares it before/after, and
 * an unavailable state (unverified runtime, reader missing/threw) is never taken as a real one. */
function variantStateGuard(s) {
  const unknown = s.sections.findIndex(x => typeof x.titlePage !== 'boolean' || typeof x.evenAndOdd !== 'boolean');
  return unknown >= 0 ? `FAIL_CLOSED_UNSUPPORTED_SHAPE:section-variant-state-unavailable-section-${unknown}` : null;
}

const variantGuard = op => (SUPPORTED_VARIANTS.includes(op.variant) ? null : `FAIL_CLOSED_UNSUPPORTED_SHAPE:variant-${op.variant}-unsupported`);

function shapeGuard(s, op) {
  const early = variantGuard(op) || flagGuard(s, op) || variantStateGuard(s);
  if (early) return early;
  if (paragraphMode(op)) return paragraphGuard(s, op);
  const inherited = inheritanceGuard(s, op);
  if (inherited) return inherited;
  if (!s.part && op.sectionIndex > 0) return 'FAIL_CLOSED_UNSUPPORTED_SHAPE:linked-to-previous';
  // GH #487 U4 (+ U5): `keep` lifts the generic `!simple` refusal below -- ONLY
  // when the part's actual shape matches what the caller acknowledged (one table; every REUSED or
  // to-be-DELETED paragraph field-free; every REUSED one single-run -- the count itself may now
  // differ from lines.length, see keepTableGuard's own doc). Checked BEFORE the generic refusal,
  // same ordering discipline paragraphGuard already uses for its own guards.
  // GH #487 U6: a single-kind dispatch, NOT a rename -- keepTableGuard stays verbatim (byte-for-
  // byte, zero regression risk on the already-LIVE-measured U4/U5 table path), and only a
  // keep:['image']/['field'] call reaches the NEW generalized guard below.
  if (keepTableMode(op)) return op.keep[0] === 'table' ? keepTableGuard(s, op) : keepSpecialGuard(s, op);
  if (s.part && !s.part.simple) return 'header-footer-not-plain-paragraphs-of-runs';
  if (s.flag === false) { const a = activationGuard(s, op); if (a) return a; }
  return s.part ? (linesMode(op) ? replacementLossLines(s.part, s.defaultText, op.format) : replacementLoss(s.part, s.defaultText, op.format)) : null;
}

/**
 * GH #289 paragraph mode: an existing, shown part of paragraphs of runs (no later section inheriting it), the caller's
 * paragraph count, and a target paragraph with exactly ONE run that holds text. Returns the refusal or null.
 */
// GH #487 U2a (LIVE finding on a prior deployed build: paragraph mode
// APPLIED a write targeting a PAGE-field-only footer paragraph, with the new text landing inside
// the field's own cached-result run -- the field is re-evaluated on the next recalc/open, so the
// caller's text is silently lost, a FALSE success, not the paragraph's own data loss).
// COMPLEX fields only (<w:fldChar>+<w:instrText>, surfacing BOTH 'fldChar' and 'instrText' in the
// ToJSON-derived `inline[]` -- the SAME type tags families/text.cjs's own rewrite_paragraph field
// guard already keys on, reused, not re-guessed): docx-driver.cjs's own measured comment on a
// complex field's cached-result run is that it DOES carry readable text once calculated (the
// LIVE bug: textRunsCount was 1, not 0) -- that run can masquerade as "the one text run"
// paragraphGuard looks for. A SIMPLE field (<w:fldSimple>, GH #289's own 'pgNum' ToJSON class)
// is DELIBERATELY EXCLUDED: the SAME source comment measures that a simple field's run carries
// NO readable text ("no readable instruction text either"), so a `pgNum`-tagged paragraph with
// exactly one real text run is always a genuinely SEPARATE literal run next to an empty field
// placeholder -- the EXACT, already-accepted, already-tested shape
// (test/acceptance/gh289-docx-hf-paragraph-mode.test.cjs: a "Page <PAGE>" footer whose literal
// run changes while the field run and `inline: ['pgNum']` are kept). Refusing `pgNum` here too
// would have broken that working case for a risk that cannot occur on this field kind.
const FIELD_INLINE_TYPES = Object.freeze(['fldChar', 'instrText']);
const fieldKindOf = () => 'complex';
// GH #487 U6: the set used to find a KEPT field-only paragraph (keep: ['field']) -- the complex
// tags above PLUS 'pgNum' (a simple field, e.g. the PAGE field AddPageNumber() writes -- U6's own
// technique probe seeded this exact shape and LIVE-confirmed its inline[] carries 'pgNum').
const FIELD_SPECIAL_INLINE_TYPES = Object.freeze([...FIELD_INLINE_TYPES, 'pgNum']);
/** GH #487 U6: every paragraph index in `part.paras` whose `inline[]` intersects `types` -- the
 * Node-side, read-only counterpart of the DS-script's own ordinal scan (commandBody's keep-mode
 * branch), used both to find the one paragraph `keep: ['image']`/`['field']` acknowledges and, on
 * the OBSERVATION side (keepSpecialTerminal/targetPartChangesKeepSpecial), to re-find it fresh. */
function specialParagraphIndices(part, types) {
  if (!part || !Array.isArray(part.paras)) return [];
  const out = [];
  part.paras.forEach((p, i) => { if (Array.isArray(p.inline) && p.inline.some(t => types.includes(t))) out.push(i); });
  return out;
}
const SPECIAL_INLINE_TYPES_OF = Object.freeze({ image: IMAGE_INLINE_TYPES, field: FIELD_SPECIAL_INLINE_TYPES });

// GH #487 U2a2 (LIVE measurement on the deployed product, same card, next round): the
// `has-field` check above never fired on the engine's own read of the exact PAGE field that
// caused the bug -- the SAME complex field's `inline[]` came back `[]` on this engine/document
// (5 runs: 4 empty + 1 holding the cached result "1"; measured `read_headers_footers`), not
// `['fldChar', 'instrText']`. The tag-based check and the LIVE engine's own ToJSON walk share one
// blind spot (the SAME class of gap GH #481/#485 already found between a driver's row and a
// family's test fixture -- here between the driver's inline-tag projection and what the engine's
// ToJSON tree actually exposes for THIS field). A second, structural signal closes it: when
// NOTHING in `inline[]` explains a multi-run paragraph having exactly one text-bearing run, that
// shape itself is the field-serialization artifact -- no OTHER multi-run content leaves `inline`
// empty while still having only one textful run. An image run's own placement is measured to
// always leave a non-empty `inline` ('paraDrawing'/'image'/'blipFill', confirmed by the LIVE GH
// #289 "text next to the image" acceptance round, h3.paras[1] kept its own inline tags while its
// NEIGHBOUR paragraph's text changed); a simple field leaves `pgNum`. Only when `inline` is
// PROVABLY empty (not unreadable -- the earlier `!Array.isArray` check above already refused
// that) is the run-count shape itself unexplained, and refused rather than guessed safe.
const runShapeSuspectsField = p => p.inline.length === 0 && p.runs.length > 1;

function paragraphGuard(s, op) {
  const P = 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-';
  const inherited = inheritanceGuard(s, op);
  const part = s.part;
  const p = part && part.paras.length === op.paragraphCount ? part.paras[op.paragraphIndex] : null;
  const textRuns = p && Array.isArray(p.runs) ? p.runs.filter(r => r.text !== '') : [];
  // in order: the first one that holds is the refusal. Shared by BOTH paragraph-mode sub-modes
  // (single-text and GH #487 U2's runs) -- including the U2a/U2a2 field guards, which MUST run
  // before any run-count check regardless of mode.
  const checks = [
    [!!inherited, inherited],
    [!part, `${P}mode-needs-an-existing-part`],
    [() => s.flag !== true, `${P}mode-variant-not-shown`],
    [() => !part.simple && !part.withTables, 'header-footer-not-plain-paragraphs-of-runs'],
    [() => paragraphCountOf(part) !== op.paragraphCount || !p, 'FAIL_CLOSED:paragraph-descriptor-mismatch'],
    [() => !Array.isArray(p.runs), 'header-footer-run-format-unreadable'],
    [() => !Array.isArray(p.inline), 'header-footer-inline-content-unreadable'],
    // GH #487 U2a: BEFORE the text-run count below -- a field-bearing paragraph is refused by its
    // own name, never allowed to fall through to a textRuns count that a field's cached-result run
    // can satisfy by accident (the LIVE finding: textRunsCount was 1, not 0, for a complex field).
    [() => p.inline.some(t => FIELD_INLINE_TYPES.includes(t)), () => `${P}has-field:${fieldKindOf(p.inline)}`],
    // GH #487 U2a2: the SAME before-text-run-count ordering, for the shape the tag-based check
    // above cannot see (see runShapeSuspectsField's own comment).
    [() => runShapeSuspectsField(p) && textRuns.length === 1, `${P}run-shape-suspect-field`],
  ];
  // GH #487 U2: the mode-specific tail. runs mode checks the text-run COUNT against the caller's
  // own runsOf (no implicit count, same discipline as paragraph: {index, of}); it never does the
  // single-text "all the text sits in one run" check below, since by definition it targets
  // multiple runs.
  if (runsMode(op)) {
    checks.push([() => textRuns.length !== op.runsOf, () => `${P}runs-count-mismatch:${textRuns.length}`]);
  } else {
    checks.push(
      [() => textRuns.length !== 1, () => `${P}text-runs:${textRuns.length}`],
      // GH #317: hfNorm, not norm -- an already-tabbed paragraph's one run carries the tab (the SAME
      // raw value p.text now carries, since docx-driver.cjs builds p.text by joining the run texts);
      // plain norm() would strip the tab from this side only and refuse every tabbed paragraph here.
      [() => hfNorm(textRuns[0].text) !== p.text, `${P}text-not-in-one-run`],
    );
  }
  const hit = checks.find(([c]) => (typeof c === 'function' ? c() : c));
  if (!hit) return null;
  return typeof hit[1] === 'function' ? hit[1]() : hit[1];
}

/**
 * GH #487 U4: `keep: ['table']` on a `lines` write -- LIVE-measured (U4/U4-b/U4-c probes): a part
 * holding EXACTLY ONE table can be written by reusing EXISTING paragraphs' own single text run in
 * place (ClearContent + AddText).
 *
 * GH #487 U5 (LIVE-measured technique probe + its round 2): the caller's
 * `lines.length` MAY now differ from the part's own existing non-table paragraph count --
 *   MORE lines than existing: the EXTRA ones are inserted via `ApiParagraph.Copy()` (of the
 *     structurally LAST existing paragraph -- format inheritance, LIVE-confirmed the copy carries
 *     the source's own pPr/rPr) + `AddElement(index, copy)`, right after the previously placed one.
 *   FEWER lines than existing: the EXCESS ones are removed via `ApiParagraph.Delete()` on each
 *     (LIVE-confirmed: the container-level `RemoveElement` this card's own FIRST probe round
 *     guessed by analogy with document-body sibling families throws here -- `Delete()` on the
 *     paragraph itself is the established, LIVE-proven mechanism this family's commandBody now
 *     uses, matching paragraph.cjs's own deleteBody/moveBody).
 * BOTH directions are a STRUCTURAL mutation (AddElement or Delete, never present in the SAME-count
 * path above) -- and LIVE-measured (kor2, D1/I1): if that mutation leaves the table as the part's
 * own LAST element, the engine re-asserts (ON SAVE, not just in-session -- an in-session Delete()
 * of the engine's own trailing empty paragraph is itself re-added at save) that the part cannot end
 * on a table, by appending an EMPTY trailing paragraph. This is NOT specific to removal (U4-b's own
 * finding was narrower than the truth): kor2's own D2 negative control (the table never becomes
 * trailing) shows NO such paragraph, isolating the mechanism to table-ending state, not to which
 * operation produced it. The product therefore does not fight this (the kor2 "cleanup" attempt
 * proved futile against the engine's own save-time invariant) -- the EXPECTED, verified terminal
 * state simply INCLUDES it when applicable (keepTableTerminal/targetPartChangesKeepTable below).
 *
 * Per-paragraph checks mirror paragraphGuard's own (inline/runs readability, the U2a/U2a2 field
 * guards BEFORE the run-count check) -- scoped to exactly the paragraphs this write TOUCHES:
 * the REUSED prefix (rewritten in place, needs exactly one text run, same as before) and, new in
 * U5, the to-be-DELETED suffix (needs only the field guards -- removing a field-bearing paragraph
 * would silently destroy it, refused by name; its own run-count is irrelevant, it is never reused).
 * Newly INSERTED paragraphs need no guard of their own: they are fresh Copy()s of an
 * already-guarded source, never user-supplied content with its own unknown shape.
 */
function keepTableGuard(s, op) {
  const P = 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-';
  const part = s.part;
  if (!part) return `${P}mode-needs-an-existing-part`;
  if (s.flag !== true) return `${P}mode-variant-not-shown`;
  if (!part.withTables) return `${P}no-table-present`;
  if (!Array.isArray(part.tables) || part.tables.length !== 1) return `${P}table-count:${Array.isArray(part.tables) ? part.tables.length : 'unreadable'}`;
  if (!Array.isArray(part.paras) || paragraphCountOf(part) !== part.paras.length) {
    return `${P}paragraph-count-mismatch:${Array.isArray(part.paras) ? paragraphCountOf(part) : 'unreadable'}`;
  }
  const existingCount = part.paras.length;
  const want = op.lines.length;
  const reusedCount = Math.min(existingCount, want);
  for (let i = 0; i < reusedCount; i += 1) {
    const p = part.paras[i];
    if (!Array.isArray(p.runs)) return `${P}run-format-unreadable:${i}`;
    if (!Array.isArray(p.inline)) return `${P}inline-content-unreadable:${i}`;
    const textRuns = p.runs.filter(r => r.text !== '');
    // GH #487 U2a/U2a2 ordering, generalized: the field guards run BEFORE the text-run-count check,
    // on EVERY reused paragraph, same reasoning as paragraphGuard's own single-paragraph version.
    if (p.inline.some(t => FIELD_INLINE_TYPES.includes(t))) return `${P}has-field:${i}:${fieldKindOf(p.inline)}`;
    if (runShapeSuspectsField(p) && textRuns.length === 1) return `${P}run-shape-suspect-field:${i}`;
    if (textRuns.length !== 1) return `${P}text-runs:${i}:${textRuns.length}`;
  }
  // GH #487 U5: the EXCESS suffix, about to be REMOVED (fewer lines than existing) -- refused by
  // name if deleting it would silently destroy a field, same ordering as the reused prefix above.
  for (let i = want; i < existingCount; i += 1) {
    const p = part.paras[i];
    if (!Array.isArray(p.inline)) return `${P}delete-inline-content-unreadable:${i}`;
    if (p.inline.some(t => FIELD_INLINE_TYPES.includes(t))) return `${P}delete-has-field:${i}:${fieldKindOf(p.inline)}`;
    const textRuns = Array.isArray(p.runs) ? p.runs.filter(r => r.text !== '') : [];
    if (runShapeSuspectsField(p) && textRuns.length === 1) return `${P}delete-run-shape-suspect-field:${i}`;
  }
  return null;
}

/**
 * GH #487 U6: `keep: ['image']` / `['field']` on a `lines` write -- LIVE-measured (U6's own
 * technique probe, kor2). A part holding exactly ONE image-only or field-only paragraph (zero
 * readable text, `inline[]` matching SPECIAL_INLINE_TYPES_OF[kind]) can be written the SAME way
 * keepTableGuard already proved for a table: every OTHER paragraph's own single text run reused
 * in place, insert/delete exactly as U5 already does, the kept paragraph structurally SKIPPED
 * (ordinal position, never its own index -- see commandBody's own skip loop) rather than ever
 * reused, deleted, or targeted by an insertion. The per-paragraph checks on the text-bearing
 * paragraphs mirror keepTableGuard's own (field guards before the run-count check, both on the
 * REUSED prefix and the to-be-DELETED suffix) -- only the COUNT the table-mode version derives
 * from `part.paras.length` directly is here derived from `part.paras.length` minus the ONE
 * special paragraph (which IS one of `part.paras`, unlike a table, which never is).
 */
function keepSpecialGuard(s, op) {
  const kind = op.keep[0];
  const P = `FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-shape-${kind}-`;
  const part = s.part;
  if (!part) return `${P}mode-needs-an-existing-part`;
  if (s.flag !== true) return `${P}mode-variant-not-shown`;
  if (!Array.isArray(part.paras) || paragraphCountOf(part) !== part.paras.length) {
    return `${P}paragraph-count-mismatch:${Array.isArray(part.paras) ? paragraphCountOf(part) : 'unreadable'}`;
  }
  // GH #487 U6: a combination (a table ALSO present) is not yet supported -- the probe this round
  // ran never exercised it (see keepDescriptor's own doc comment); the generic `!simple` refusal
  // this mode normally lifts must still fire on a table-holding part.
  if (part.withTables) return `${P}table-also-present-unsupported`;
  const found = specialParagraphIndices(part, SPECIAL_INLINE_TYPES_OF[kind]);
  if (found.length !== 1) return `${P}count:${found.length}`;
  const specialIndex = found[0];
  const textIndices = part.paras.map((_, i) => i).filter(i => i !== specialIndex);
  const existingCount = textIndices.length;
  const want = op.lines.length;
  const reusedCount = Math.min(existingCount, want);
  for (let k = 0; k < reusedCount; k += 1) {
    const i = textIndices[k];
    const p = part.paras[i];
    if (!Array.isArray(p.runs)) return `${P}run-format-unreadable:${i}`;
    if (!Array.isArray(p.inline)) return `${P}inline-content-unreadable:${i}`;
    const textRuns = p.runs.filter(r => r.text !== '');
    if (p.inline.some(t => FIELD_INLINE_TYPES.includes(t))) return `${P}has-field:${i}:${fieldKindOf(p.inline)}`;
    if (runShapeSuspectsField(p) && textRuns.length === 1) return `${P}run-shape-suspect-field:${i}`;
    if (textRuns.length !== 1) return `${P}text-runs:${i}:${textRuns.length}`;
  }
  for (let k = want; k < existingCount; k += 1) {
    const i = textIndices[k];
    const p = part.paras[i];
    if (!Array.isArray(p.inline)) return `${P}delete-inline-content-unreadable:${i}`;
    if (p.inline.some(t => FIELD_INLINE_TYPES.includes(t))) return `${P}delete-has-field:${i}:${fieldKindOf(p.inline)}`;
    const textRuns = Array.isArray(p.runs) ? p.runs.filter(r => r.text !== '') : [];
    if (runShapeSuspectsField(p) && textRuns.length === 1) return `${P}delete-run-shape-suspect-field:${i}`;
  }
  return null;
}

/** GH #487 U6: done iff the part's own non-special paragraph count matches `lines.length` AND
 * every one of THOSE paragraphs' text already reads its own line, in order (hfNorm) AND the ONE
 * kept special paragraph is still present exactly once (re-found fresh, never assumed at its old
 * index). UNLIKE keepTableTerminal, no "+1 trailing empty" tolerance: U6's own technique probe
 * measured NO auto-append when an image/field paragraph ends the part (kor2, IMG_DEL/FLD_DEL) --
 * an unexplained extra paragraph here is refused, never guessed to be the same quirk a table gets. */
const keepSpecialTerminal = (part, op) => {
  if (!part || paragraphCountOf(part) !== part.paras.length) return false;
  // GH #487 U6 REGRESSION GUARD (own test 7, caught before delivery): a table-also-present part
  // must be refused on EVERY path, not only the not-yet-done one shapeGuard/keepSpecialGuard
  // cover -- without this, a part that HAPPENS to already read as the requested shape would be
  // declared SATISFIED here, in a combination this round's own keepDescriptor never accepts.
  if (part.withTables) return false;
  const kind = op.keep[0];
  const found = specialParagraphIndices(part, SPECIAL_INLINE_TYPES_OF[kind]);
  if (found.length !== 1) return false;
  const specialIndex = found[0];
  const textParas = part.paras.filter((_, i) => i !== specialIndex);
  return textParas.length === op.lines.length && textParas.every((p, i) => p.text === hfNorm(op.lines[i]));
};

/**
 * M5 gate 6 (owner decision 1 after Talk 28947, internal tracker): the full replacement yields ONE
 * paragraph with NO paragraph style, left alignment, and runs in the document's DEFAULT text
 * properties without bold / italic / underline / strike (header/footer probe 2 Q1, 2026-09-25). An
 * EXISTING part is replaced only when that result loses nothing the part holds -- the built-in
 * 'Header' / 'Footer' paragraph style included (the replacement drops it, so a part carrying it is NOT
 * "unformatted"). Anything else -> refused before dispatch, the lost property named. A MISSING part
 * (create) is a separate scope: there is nothing to lose. This is a SAFETY BOUNDARY narrower than the
 * source (which replaces any plain-runs part and drops its formatting) -- owner-accepted, not PARITY
 * and not an EO_LIMIT. The in-command re-check covers the STRUCTURAL guards only; this one is
 * evaluated on the fresh observation right before the dispatch.
 */
const LOSS = 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-replacement-would-drop-';
// GH #316: a property this guard would otherwise refuse on is NOT a silent loss when the caller's
// OWN `format` names that exact property -- the caller is explicitly setting a new value, not
// having an unnoticed one dropped. `style`/`inline` stay hard refusals (neither is in
// HF_FORMAT_KEYS, so a caller can never acknowledge losing them).
function replacementLoss(part, defaults, format) {
  const named = k => !!format && Object.prototype.hasOwnProperty.call(format, k);
  if (part.paragraphs !== 1 || part.paras.length !== 1) return `${LOSS}paragraphs`;
  const p = part.paras[0];
  // GH #289: a field (PAGE ...) or an image reads as runs with no text -- the replacement would drop it silently
  if (!Array.isArray(p.inline)) return 'header-footer-inline-content-unreadable';
  // GH #317: a `tab` inline marker is NOT a loss -- it is part of the TEXT the new text/lines
  // carries (a real <w:tab/>, LIVE-measured), not a structure the plain-text replacement destroys.
  // Every OTHER inline type (image, PAGE field, ...) remains a loss exactly as before.
  const nonTabInline = p.inline.filter(t => t !== 'tab');
  if (nonTabInline.length) return `${LOSS}inline:${nonTabInline.join(',')}`;
  const f = p.format || {};
  if (f.style) return `${LOSS}style:${f.style}`;
  if (!named('alignment') && f.alignment !== undefined && f.alignment !== 'left') return `${LOSS}alignment:${f.alignment}`;
  // GH #317: tabs are PARAGRAPH-level, like alignment -- a part with its own existing tab stops,
  // dropped silently by a full replacement unless the caller's own format names 'tabs'.
  if (!named('tabs') && Array.isArray(f.tabs) && f.tabs.length) return `${LOSS}tabs`;
  if (!Array.isArray(p.runs)) return 'header-footer-run-format-unreadable';
  if (!defaults) return 'header-footer-default-text-format-unreadable';
  for (const r of p.runs.filter(x => x.text !== '')) {
    for (const k of ['bold', 'italic', 'underline', 'strike']) if (!named(k) && r[k] !== false) return `${LOSS}run-${k}`;
    if (!named('fontFamily') && r.fontFamily !== defaults.fontFamily) return `${LOSS}run-font-family`;
    if (!named('fontSize') && r.fontSize !== defaults.fontSize) return `${LOSS}run-font-size`;
    // GH #316 review R1 (LIVE): `color` is now readable on a header/footer run (docx-driver.cjs) -- an
    // explicitly-coloured run (not 'auto', not unread) the caller's format does not name would be silently
    // decolourised by the plain-run replacement, the SAME class of loss as fontFamily/fontSize above.
    if (!named('color') && typeof r.color === 'string' && r.color !== 'auto') return `${LOSS}run-color`;
  }
  return null;
}

/**
 * GH #317 "lines": the N-paragraph analogue of replacementLoss above. A full replacement
 * (RemoveAllElements) destroys EVERY paragraph the existing part holds, regardless of how many new
 * lines the caller is writing -- so each existing paragraph is checked the SAME way
 * replacementLoss checks its one, independent of lines.length (a 2-paragraph existing part written
 * with 3 lines, or a 3-paragraph one written with 2, both lose exactly as much as a mismatched
 * count would for the single-text case; this checks the loss directly instead of hard-refusing on
 * a count mismatch, since "replace N paragraphs with M" is the whole point of this mode). The
 * single-text `replacementLoss` is intentionally UNCHANGED -- its own `paragraphs !== 1` hard
 * refusal is a separate, owner-accepted safety boundary (M5 gate 6) that this mode does not alter.
 */
function replacementLossLines(part, defaults, format) {
  const named = k => !!format && Object.prototype.hasOwnProperty.call(format, k);
  if (!Array.isArray(part.paras) || part.paras.length !== part.paragraphs) return `${LOSS}paragraphs`;
  for (const p of part.paras) {
    if (!Array.isArray(p.inline)) return 'header-footer-inline-content-unreadable';
    // GH #317: see the single-paragraph replacementLoss above -- a `tab` inline marker is text, not loss.
    const nonTabInline = p.inline.filter(t => t !== 'tab');
    if (nonTabInline.length) return `${LOSS}inline:${nonTabInline.join(',')}`;
    const f = p.format || {};
    if (f.style) return `${LOSS}style:${f.style}`;
    if (!named('alignment') && f.alignment !== undefined && f.alignment !== 'left') return `${LOSS}alignment:${f.alignment}`;
    if (!named('tabs') && Array.isArray(f.tabs) && f.tabs.length) return `${LOSS}tabs`;
    if (!Array.isArray(p.runs)) return 'header-footer-run-format-unreadable';
    if (!defaults) return 'header-footer-default-text-format-unreadable';
    for (const r of p.runs.filter(x => x.text !== '')) {
      for (const k of ['bold', 'italic', 'underline', 'strike']) if (!named(k) && r[k] !== false) return `${LOSS}run-${k}`;
      if (!named('fontFamily') && r.fontFamily !== defaults.fontFamily) return `${LOSS}run-font-family`;
      if (!named('fontSize') && r.fontSize !== defaults.fontSize) return `${LOSS}run-font-size`;
      if (!named('color') && typeof r.color === 'string' && r.color !== 'auto') return `${LOSS}run-color`;
    }
  }
  return null;
}

// ---- classify / resolve -------------------------------------------------------------------------

function classifyCore(primary, op) {
  const s = partState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, sectionCount: s.sectionCount } };
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    // GH #487 U2: a runs-mode SATISFIED proof names which run(s) hold the text, distinctly from the
    // single-text paragraph-mode proof (same "fresh-live", never the old text).
    // GH #487 U4: a keep-table SATISFIED proof names the kept table explicitly, distinct from the
    // destructive lines-rebuild proof -- the mechanism (reuse in place) is different, not just the shape.
    const proof = paragraphMode(op) ? (runsMode(op) ? 'fresh-live-paragraph-runs-hold-the-text' : 'fresh-live-paragraph-holds-the-text') : linesMode(op) ? (keepTableMode(op) ? 'fresh-live-part-paragraphs-hold-the-lines-table-kept' : 'fresh-live-part-holds-exactly-the-lines') : 'fresh-live-part-holds-exactly-one-paragraph-with-the-text';
    // GH #317: hfNorm, not norm, in the reported evidence too -- a tab in the evidence should read
    // back the same tab the terminal-state check above actually matched on.
    return { state: 'SATISFIED', evidence: { section: op.sectionIndex, part: op.part, variant: op.variant, ...(linesMode(op) ? { lines: op.lines.map(hfNorm), ...(keepTableMode(op) ? { keep: op.keep } : {}) } : runsMode(op) ? { runs: op.runs.map(r => ({ index: r.index, text: hfNorm(r.text) })) } : { text: hfNorm(op.text) }), proof } };
  }
  const guard = shapeGuard(s, op);
  const aff = inheritingSections(s.sections, op);
  // H-07a: the preflight NAMES the sections a write would change, refused or not -- the caller acknowledges them by inheritedBy
  if (guard) return { state: 'FAIL_CLOSED', evidence: { reason: guard, ...(aff.length || op.inheritedBy ? { inheritingSections: aff } : {}) } };
  // GH #487 U2: the runs-mode APPLY evidence names the paragraph + the run-level replace-list, not
  // a single `from` text (there is no single "old text" for a multi-run replace).
  // GH #487 U4: the keep-table APPLY evidence names the acknowledgment, not create/activate (keep
  // mode never creates a part or activates a variant -- it requires an EXISTING, shown part).
  const how = paragraphMode(op) ? (runsMode(op) ? { paragraph: op.paragraphIndex, runs: op.runs } : { paragraph: op.paragraphIndex, from: s.part.paras[op.paragraphIndex].text }) : keepTableMode(op) ? { keep: op.keep } : { create: !s.part, activate: s.flag === false };
  return { state: 'APPLY', evidence: { section: op.sectionIndex, part: op.part, variant: op.variant, ...how, ...(aff.length ? { inheritingSections: aff } : {}) } };
}

/** GH #479 U10.11: a write on a header / footer part with a pending change located in THAT part (or any unlocated one) is refused BEFORE dispatch, named -- see pendingRevisionTargetGate. */
function classify(primary, op) {
  const result = classifyCore(primary, op);
  // GH #479 U12.2b: under track mode ON only the measured shape is opened (see trackedShapeOpen); every other edit_header shape keeps the refusal the adapter gate used to give it, by the SAME name.
  if (result.state === 'APPLY' && isTrackModeOn(primary) && !trackedShapeOpen(primary, op)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-track-changes-on-unsupported', detail: `${op.intent} under track mode ON is opened only for the whole-part single-text write on an existing, shown part (no lines, no paragraph mode, no pageNumber, no format, nothing to create or activate)` } };
  }
  if (result.state !== 'APPLY' || !isExemptPart(op)) return result;
  return pendingRevisionTargetGate(primary, op, [], partHostsOf(op)) || result;
}

/**
 * GH #479 U12.2b (track mode ON): the opened shape of edit_header -- the WHOLE-PART single-text write (`text`, the family's own default mode) on an EXISTING part whose visibility flag is already on (nothing is created, nothing
 * is activated), no `pageNumber`, no `format`. U12.2a measured the technique (the header paragraph's own range Delete = a TRACKED deletion + ApiRange.AddText(new, 'after')) REVERSIBLE for this shape. Every safety
 * guard of the untracked write (shapeGuard: one plain paragraph, nothing the replacement would drop) is evaluated BEFORE this and applies to both modes alike.
 */
function trackedShapeOpen(primary, op) {
  if (!op || !['edit_header', 'edit_footer'].includes(op.intent) || paragraphMode(op) || linesMode(op) || op.pageNumber || op.format !== undefined) return false;
  const s = partState(primary, op);
  return s.ok && !!s.part && s.flag === true;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !KIND[op.intent]) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = partState(primary, op);
  const up = r => r.toUpperCase().replace(/-/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  const guard = s.done ? null : shapeGuard(s, op);
  if (guard) return { ok: false, target: null, selector, ambiguity: up(guard) };
  const para = paragraphMode(op) && s.part ? { paragraphIndex: op.paragraphIndex, paragraphCount: op.paragraphCount, oldText: s.part.paras[op.paragraphIndex].text } : {};
  // GH #487 U5: keep-table mode's own dispatch-time re-check needs the EXISTING non-table
  // paragraph count observed HERE (fresh-live-preflight), the SAME discipline paragraphMode's own
  // `paragraphCount`/`oldText` already follow -- never re-derived at commandBody() time from a
  // possibly-stale assumption.
  // GH #487 U6: a kept image/field paragraph IS one of `part.paras` (unlike a table, which never
  // is) -- re-found HERE, fresh (the SAME discipline the comment above already states), and
  // subtracted from the count passed on to commandBody's own re-check.
  const keepExisting = keepTableMode(op) && s.part
    ? (op.keep[0] === 'table' ? { keepExistingCount: s.part.paras.length } : (() => {
      const found = specialParagraphIndices(s.part, SPECIAL_INLINE_TYPES_OF[op.keep[0]]);
      return found.length === 1 ? { keepExistingCount: s.part.paras.length - 1, keepSpecialIndex: found[0] } : { keepExistingCount: -1 };
    })())
    : {};
  // GH #479 U12.2b: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read the adapter gate relies on.
  return { ok: true, target: { kind: 'section_part', sectionIndex: op.sectionIndex, sectionCount: op.sectionCount, part: op.part, variant: op.variant, create: !s.part, activate: s.flag === false, inheritedBy: inheritingSections(s.sections, op), ...para, ...keepExisting, ...(isTrackModeOn(primary) && trackedShapeOpen(primary, op) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

/** GH #289: a paragraph-mode target names the same paragraph, its old text, and neither creates nor activates; a full-mode target names no paragraph. */
function sameParagraphTarget(op, target) {
  if (!paragraphMode(op)) return target.paragraphIndex === undefined;
  return target.paragraphIndex === op.paragraphIndex && target.paragraphCount === op.paragraphCount && typeof target.oldText === 'string' && target.create === false && target.activate === false;
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'section_part' && target.sectionIndex === op.sectionIndex && target.sectionCount === op.sectionCount
    && target.part === op.part && target.variant === op.variant && SUPPORTED_VARIANTS.includes(op.variant) && sameParagraphTarget(op, target)
    && Array.isArray(target.inheritedBy) && JSON.stringify(target.inheritedBy) === JSON.stringify(op.inheritedBy || []);
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'header-footer-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'headerFooter', action: 'headerFooter', part: target.part, variant: target.variant, sectionIndex: target.sectionIndex, sectionCount: target.sectionCount, create: target.create, activate: target.activate === true,
    ...(linesMode(op) ? { lines: op.lines, ...(keepTableMode(op) ? { keep: op.keep, keepExistingCount: target.keepExistingCount, ...(target.keepSpecialIndex !== undefined ? { keepSpecialIndex: target.keepSpecialIndex } : {}) } : {}) } : { text: op.text }),
    ...(paragraphMode(op) ? { mode: 'paragraph', paragraphIndex: target.paragraphIndex, paragraphCount: target.paragraphCount, oldText: target.oldText, ...(runsMode(op) ? { runs: op.runs, runsOf: op.runsOf } : {}) } : {}),
    inheritedBy: target.inheritedBy,
    ...(op.pageNumber ? { pageNumber: true } : {}),
    ...(op.format ? { format: op.format } : {}),
    // M11.5e.4: a title/even command re-reads the variant state through the word /3 Bridge READ -- the driver prepends
    // its prelude and the second line refuses it off /3, before anything is sent
    ...(target.variant !== 'default' ? { bridgeSectionVariantRead: true } : {}) });
  // GH #479 U12.2b: under track mode ON the family's tracked body (commandBody's `m.tracked` branch) runs inside the family-neutral track bracket (track-on-bracket.cjs); the meta carries the `tracked` mark and the
  // session-identity gate every tracked write carries.
  if (target.__trackedWrite === true) {
    const tracked = Object.freeze({ ...meta, tracked: true, sessionAuthor: true });
    return { kind: 'callCommand', body: trackedBracketBody(commandBody(tracked), { receiptOnUndefined: true, writeFailureReason: `${hfName(op)}-tracked-write-threw` }), meta: tracked };
  }
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand, public API only (header/footer probes 1-2). It re-checks what the plan decided:
 * the section count; that the part exists exactly when it is not being created; with more than one
 * section, that every LATER section has its own part of the same kind + variant, and that a
 * created part is on the first section; that the part holds only paragraphs of runs. Then the whole
 * content is replaced: RemoveAllElements (one reset paragraph remains, probe 2) + AddText on it.
 * Any guard miss returns unchanged. No cursor call: the public write leaves it in the body.
 *
 * GH #316: when `m.format` is present, applied to the text run AFTER AddText (both modes) -- run-level
 * keys via `run.GetRange()` (NOT the bare run: the LIVE probe measured run.SetFontSize(n) takes
 * HALF-POINTS, run.GetRange().SetFontSize(n) takes POINTS, the SAME convention format_text uses),
 * `alignment` via ApiParagraph.SetJc (paragraph-level, no range needed).
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  // GH #316: run-level keys through run.GetRange() (points, not the bare run's half-points); alignment
  // on the paragraph directly (ApiParagraph.SetJc).
  const applyFormat = (run, para) => {
    if (!m.format) return;
    const range = run.GetRange();
    if (range) {
      if ('bold' in m.format) range.SetBold(m.format.bold);
      if ('italic' in m.format) range.SetItalic(m.format.italic);
      if ('underline' in m.format) range.SetUnderline(m.format.underline);
      if ('strike' in m.format) range.SetStrikeout(m.format.strike);
      if ('fontFamily' in m.format) range.SetFontFamily(m.format.fontFamily);
      if ('fontSize' in m.format) range.SetFontSize(m.format.fontSize);
      if ('color' in m.format) range.SetColor(Api.HexColor(m.format.color.replace('#', '')));
    }
    if ('alignment' in m.format) para.SetJc(m.format.alignment === 'justify' ? 'both' : m.format.alignment);
    // GH #466 U1-G11: the format_text paragraph fields, the SAME public ParaPr calls as the body path (formatting.cjs commandBody): points * 20 twips, line * 240 for the 'auto' multiple, lineHeight * 20 for exact / atLeast
    {
      const pp = typeof para.GetParaPr === 'function' ? para.GetParaPr() : null;
      if (pp) {
        if ('spaceBefore' in m.format && typeof pp.SetSpacingBefore === 'function') pp.SetSpacingBefore(m.format.spaceBefore * 20, false);
        if ('spaceAfter' in m.format && typeof pp.SetSpacingAfter === 'function') pp.SetSpacingAfter(m.format.spaceAfter * 20, false);
        if ('lineSpacing' in m.format && typeof pp.SetSpacingLine === 'function') pp.SetSpacingLine(m.format.lineSpacing * 240, 'auto');
        if ('lineSpacingRule' in m.format && typeof pp.SetSpacingLine === 'function') pp.SetSpacingLine(Math.round(m.format.lineHeight * 20), m.format.lineSpacingRule);
        if ('indentLeft' in m.format && typeof pp.SetIndLeft === 'function') pp.SetIndLeft(m.format.indentLeft * 20);
        if ('indentRight' in m.format && typeof pp.SetIndRight === 'function') pp.SetIndRight(m.format.indentRight * 20);
        if ('indentFirstLine' in m.format && typeof pp.SetIndFirstLine === 'function') pp.SetIndFirstLine(m.format.indentFirstLine * 20);
      }
    }
    // GH #317: tabs are PARAGRAPH-level, via ParaPr (the SAME object + call shape formatting.cjs's
    // own body-paragraph commandBody already uses: paraPr.SetTabs(posInTwips[], align[])).
    if ('tabs' in m.format) {
      const paraPr = typeof para.GetParaPr === 'function' ? para.GetParaPr() : null;
      if (paraPr && typeof paraPr.SetTabs === 'function') {
        const t = m.format.tabs;
        paraPr.SetTabs(t.map(x => Math.round(x.pos * 20)), t.map(x => x.align));
      }
    }
  };
  const doc = Api.GetDocument();
  const secs = doc.GetSections() || [];
  if (secs.length !== m.sectionCount) return;
  const get = (sec, create) => (m.part === 'header' ? sec.GetHeader(m.variant, create) : sec.GetFooter(m.variant, create));
  const sec = secs[m.sectionIndex];
  if (!sec) return;
  // M11.5e.4: the variant's flag re-checked through the word /3 Bridge READ (__eoB21Variant, the driver's prelude);
  // a changed or unavailable state -> unchanged
  if (m.variant !== 'default') {
    const v = __eoB21Variant(m.sectionIndex);
    if (!v) return;
    const on = m.variant === 'title' ? v.titlePage : v.evenAndOdd;
    if (on === m.activate) return;
  }
  const existing = get(sec, false);
  if (!!existing === m.create) return;
  if (secs.length > 1) {
    // H-07a: the sections inheriting this part, re-read -- they must be exactly the ones the plan named
    const aff = [];
    for (let j = m.sectionIndex + 1; j < secs.length && !get(secs[j], false); j += 1) aff.push(j);
    if (JSON.stringify(aff) !== JSON.stringify(m.inheritedBy)) return;
    if (m.create && m.sectionIndex > 0) return;
  }
  // GH #289 paragraph mode: the text of the named paragraph's ONE text run, changed in place -- the paragraph, its
  // style and alignment, the run's properties and every run without text (a field, an image) stay as they are
  if (m.mode === 'paragraph') {
    if (!existing) return;
    // GH #317: tab-preserving, like header-footer.cjs's own node-side hfNorm -- m.oldText (the
    // paragraph's own read-side text, which now carries a real tab verbatim) must still match this
    // on-page re-read when the paragraph holds one.
    const norm = t => String(t || '').replace(/[^\\S\\t]+/g, ' ').replace(/^ +/, '').replace(/ +$/, '');
    const paras = [];
    for (let i = 0; i < existing.GetElementsCount(); i += 1) {
      const e = existing.GetElement(i);
      // GH #289 H-05: a table is left as it is (not counted, not entered)
      if (e && e.GetClassType() === 'table') continue;
      if (!e || e.GetClassType() !== 'paragraph') return;
      for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') return; }
      paras.push(e);
    }
    if (paras.length !== m.paragraphCount) return;
    const p = paras[m.paragraphIndex];
    if (norm(p.GetText({ Numbering: false })) !== m.oldText) return;
    const textRuns = [];
    for (let j = 0; j < p.GetElementsCount(); j += 1) { const ch = p.GetElement(j); if (String(ch.GetText({ Numbering: false }) || '') !== '') textRuns.push(ch); }
    // GH #487 U2: the run-level replace-list -- each named text run gets its OWN new text, in
    // place, with NO formatting call (per-run formatting is never requested/changed in this mode).
    if (Array.isArray(m.runs)) {
      if (textRuns.length !== m.runsOf) return;
      for (const r of m.runs) {
        const run = textRuns[r.index];
        if (!run) return;
        run.ClearContent();
        run.AddText(r.text);
      }
      return;
    }
    if (textRuns.length !== 1) return;
    textRuns[0].ClearContent();
    textRuns[0].AddText(m.text);
    applyFormat(textRuns[0], p);
    return;
  }
  // GH #487 U4: m.keep acknowledges a table in the part -- the structural re-check below (every
  // element a plain paragraph of runs) is SKIPPED only for this mode, which has its own,
  // table-tolerant re-check further down, right where it writes.
  if (existing && !(Array.isArray(m.lines) && Array.isArray(m.keep))) {
    for (let i = 0; i < existing.GetElementsCount(); i += 1) {
      const e = existing.GetElement(i);
      if (!e || e.GetClassType() !== 'paragraph') return;
      for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') return; }
    }
  }
  // GH #479 U12.2b (track mode ON): the TRACKED whole-part single-text write. The untracked path below removes the old content STRUCTURALLY (RemoveAllElements: no review record, so reject_all could not bring the old text
  // back). The U12.2a-measured technique: every paragraph's own range Delete (a TRACKED deletion; the paragraph-end line break the read adds is cut first) and ApiRange.AddText(new, 'after') on the FIRST paragraph's deleted
  // range. The part exists (a tracked target never creates one), nothing is activated; the guards above already ran. Runs inside the track bracket (lower()).
  if (m.tracked === true) {
    if (!existing) return;
    const textOpts = { Numbering: false };
    const cutEol = x => String(x || '').replace(/[\\r\\n]+$/, '');
    let inserted = false;
    for (let i = existing.GetElementsCount() - 1; i >= 0; i -= 1) {
      const e = existing.GetElement(i);
      const t = cutEol(e.GetText(textOpts));
      if (t.length === 0) continue;
      const range = e.GetRange(0, t.length);
      if (!range || range.Delete() !== true) return { ok: false, reason: m.part + '-tracked-delete-failed', stage: 'DELETE', paragraph: i };
      if (i === 0) {
        if (range.AddText(m.text, 'after') === false) return { ok: false, reason: m.part + '-tracked-insert-failed', stage: 'ADD-TEXT' };
        inserted = true;
      }
    }
    if (!inserted) {
      const p0 = existing.GetElement(0);
      if (!p0 || p0.GetClassType() !== 'paragraph') return;
      p0.AddText(m.text);
    }
    return;
  }
  // GH #487 U4: m.keep = ['table'] -- LIVE-measured (U4/U4-b/U4-c probes): reuse EACH EXISTING
  // non-table paragraph's own single text run IN PLACE (ClearContent + AddText), skipping the
  // table entirely.
  // GH #487 U5 (LIVE-measured): m.lines.length MAY differ from the part's own
  // existing non-table paragraph count. MORE: Copy() the structurally LAST existing paragraph
  // (format inheritance) + AddElement, right after the previously placed one. FEWER: Delete() the
  // excess existing paragraphs (already field-checked by keepTableGuard before dispatch). Either
  // direction is a structural mutation; if it leaves the table as the part's own last element, the
  // engine re-asserts its own "never ends on a table" invariant at save (an extra trailing empty
  // paragraph) -- NOT fought here (kor2's own in-session cleanup attempt is undone again at save,
  // LIVE-confirmed futile), accounted for instead by keepTableTerminal/targetPartChangesKeepTable.
  if (Array.isArray(m.lines) && Array.isArray(m.keep)) {
    if (!existing) return;
    // GH #487 U5 round 2 FIX (a LIVE finding): paragraphIndices captured HERE, in
    // the SAME scan that builds paragraphs[] -- an identity walk AFTERWARDS
    // (existing.GetElement(i) === source) can never match: this engine's own DS wrapper hands
    // back a NEW object on every GetElement() call (the SAME documented fact image-insert.cjs/
    // table-insert.cjs already cite for the body), so source (captured earlier) is never ===
    // anything GetElement() returns later. v1's own identity walk always failed silently
    // (insertAt stayed -1), AFTER the reused prefix had already been rewritten -- see fix 2 below
    // for why that half-mutation itself was also wrong, independent of this bug.
    // GH #487 U6: a kept IMAGE/FIELD paragraph (m.keepSpecialIndex, present only for those two
    // kinds -- a kept TABLE needs no entry here, it is already excluded by GetClassType() !==
    // 'paragraph') is skipped by ITS OWN ORDINAL among paragraph-class elements -- the SAME
    // ordinal numbering the Node-side read (part.paras) already uses, so the index this family's
    // plan/resolve/guard computed from that read lines up exactly with what this loop counts.
    const paragraphs = []; const paragraphIndices = [];
    let _ordinal = 0;
    for (let i = 0; i < existing.GetElementsCount(); i += 1) {
      const e = existing.GetElement(i);
      if (e && e.GetClassType() === 'paragraph') {
        if (_ordinal !== m.keepSpecialIndex) { paragraphs.push(e); paragraphIndices.push(i); }
        _ordinal += 1;
      }
    }
    // re-checked, never trusted from the plan-time read (fresh-live-preflight discipline, the SAME
    // reason paragraph mode re-checks m.oldText/m.paragraphCount against the live document).
    if (paragraphs.length !== m.keepExistingCount) return;
    const textRunsOfP = p => {
      const rs = [];
      for (let j = 0; j < p.GetElementsCount(); j += 1) { const ch = p.GetElement(j); if (ch && String(ch.GetText({ Numbering: false }) || '') !== '') rs.push(ch); }
      return rs;
    };
    const reusedCount = Math.min(paragraphs.length, m.lines.length);
    // GH #487 U5 round 2 FIX (a LIVE finding): EVERY precondition for EVERY branch,
    // checked BEFORE any mutation at all -- v1 rewrote the reused prefix first, then could still
    // fail a later precondition (insertAt, AddElement/Delete existence, a run-count mismatch) and
    // return with the document ALREADY half-mutated. Copy() itself mutates nothing (the clone is
    // a free-standing object until AddElement actually inserts it), so it is safe to do here, in
    // this same precondition pass -- the reused prefix's own rewrite happens strictly AFTER every
    // check below has already held.
    for (let i = 0; i < reusedCount; i += 1) {
      if (textRunsOfP(paragraphs[i]).length !== 1) return;
    }
    let pendingInserts = null;
    if (m.lines.length > paragraphs.length) {
      if (paragraphs.length === 0 || typeof existing.AddElement !== 'function') return;
      const source = paragraphs[paragraphs.length - 1];
      pendingInserts = [];
      for (let k = paragraphs.length; k < m.lines.length; k += 1) {
        const copy = source.Copy();
        if (!copy) return;
        const copyRuns = textRunsOfP(copy);
        if (copyRuns.length !== 1) return;
        pendingInserts.push({ copy, run: copyRuns[0], text: m.lines[k] });
      }
    } else if (m.lines.length < paragraphs.length) {
      for (let i = m.lines.length; i < paragraphs.length; i += 1) {
        if (typeof paragraphs[i].Delete !== 'function') return;
      }
    }
    // ---- every precondition held -- mutate now, never before this point -------------------------
    for (let i = 0; i < reusedCount; i += 1) {
      const textRuns = textRunsOfP(paragraphs[i]);
      textRuns[0].ClearContent();
      textRuns[0].AddText(m.lines[i]);
    }
    if (pendingInserts) {
      let insertAt = paragraphIndices[paragraphs.length - 1] + 1;
      for (const ins of pendingInserts) {
        ins.run.ClearContent();
        ins.run.AddText(ins.text);
        if (existing.AddElement(insertAt, ins.copy) === false) return;
        insertAt += 1;
      }
    } else if (m.lines.length < paragraphs.length) {
      for (let i = paragraphs.length - 1; i >= m.lines.length; i -= 1) {
        paragraphs[i].Delete();
      }
    }
    return;
  }
  const hf = existing || get(sec, true);
  if (!hf) return;
  hf.RemoveAllElements();
  if (Array.isArray(m.lines)) {
    // GH #317 "lines" (LIVE-measured, the 2b probe): paragraph 0 via the ONE reset
    // paragraph RemoveAllElements leaves, every further line via Push -- each own text + format
    // (tabs included, the SAME applyFormat the single-paragraph mode above already uses).
    const p0 = hf.GetElement(0);
    if (!p0 || p0.GetClassType() !== 'paragraph') return;
    p0.AddText(m.lines[0]);
    applyFormat(p0.GetElement(0), p0);
    for (let i = 1; i < m.lines.length; i += 1) {
      if (typeof hf.Push !== 'function') return;
      const np = Api.CreateParagraph();
      np.AddText(m.lines[i]);
      hf.Push(np);
      applyFormat(np.GetElement(0), np);
    }
    if (m.activate && m.variant === 'title') sec.SetTitlePage(true);
    if (m.activate && m.variant === 'even') doc.SetEvenAndOddHdrFtr(true);
    return;
  }
  const p = hf.GetElement(0);
  if (!p || p.GetClassType() !== 'paragraph') return;
  p.AddText(m.text);
  applyFormat(p.GetElement(0), p);
  // GH #289 H-04b: a PAGE field after the text (public ApiParagraph.AddPageNumber, LIVE probe 1 W4)
  if (m.pageNumber) p.AddPageNumber();
  // activation AFTER the part holds its text (public API): title page per section, even/odd document-wide
  if (m.activate && m.variant === 'title') sec.SetTitlePage(true);
  if (m.activate && m.variant === 'even') doc.SetEvenAndOddHdrFtr(true);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** Every part of every section except the target, as a comparable key (null parts included). */
function otherParts(sections, op) {
  const out = {};
  sections.forEach((s, i) => ['header', 'footer'].forEach(k => VARIANTS.forEach(v => {
    if (i === op.sectionIndex && k === op.part && v === op.variant) return;
    const p = s[k][v];
    out[`${i}:${k}:${v}`] = p ? JSON.stringify([p.paragraphs, p.simple, p.paras.map(x => [x.text, x.format]), p.tables]) : null;
  })));
  return out;
}

/**
 * M5: every visibility flag except the requested one must be unchanged; the requested one may only go
 * off -> on (the activation), never on -> off. title: the target section's title page; even: the
 * document-wide even/odd flag (reported per section).
 */
const unknownStates = (b, a, i) => ['titlePage', 'evenAndOdd'].filter(k => typeof b[k] !== 'boolean' || typeof a[k] !== 'boolean').map(k => `${i}:${k}-unknown`);

function flagChanges(before, after, op) {
  const out = [];
  before.forEach((b, i) => {
    const a = after[i] || {};
    const title = op.variant === 'title' && i === op.sectionIndex;
    // B21: an unknown state on either side is not a preserved one
    out.push(...unknownStates(b, a, i));
    if (b.titlePage !== a.titlePage && !(title && b.titlePage === false && a.titlePage === true)) out.push(`${i}:titlePage`);
    if (b.evenAndOdd !== a.evenAndOdd && !(op.variant === 'even' && b.evenAndOdd === false && a.evenAndOdd === true)) out.push(`${i}:evenAndOdd`);
  });
  return out;
}

/** The main body as the reads see it: text units in order, tables, notes, bookmarks, images, and whether the cursor is in it. */
function bodyKey(primary) {
  const d = (primary && primary.document) || {};
  return JSON.stringify({ units: textUnits(primary).map(u => [u.kind, norm(u.text)]), tables: tablesContent(d.tables), footnotes: d.footnotes || null, endnotes: d.endnotes || null, bookmarks: d.bookmarks || null, images: ((primary && primary.images) || []).length, inMainBody: d.inMainBody === undefined ? null : d.inMainBody });
}

/** L1: the target part holds exactly one paragraph with the text; the section count unchanged. */
function verifyPrimitive(op, before, after) {
  if (isTrackModeOn(before && before.primary)) return verifyPrimitiveTracked(op, before, after);
  const b = partState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = partState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const part = a.part;
  // GH #466 U1-G11: with a stored-only paragraph field in the request the live proof is the text / format part alone (the field itself is judged from the saved package)
  const ok = a.storedOnlyAsked ? a.liveDone : (!b.done && a.done);
  return { ok, evidence: { section: op.sectionIndex, part: op.part, variant: op.variant, created: !b.part, paragraphs: part ? part.paragraphs : null, text: part ? part.paras.map(x => x.text) : null } };
}

/**
 * L3, PRIMITIVE_INTEGRAL (owner W5 points 11, 21, 22): the body unchanged; every other part of every
 * section unchanged (text, paragraphs, format; a missing part stays missing); the section count
 * unchanged. The replaced part's own old formatting is NOT claimed (full replacement, probe 2).
 */
function verifyPreservationCore(op, before, after) {
  const b = partState(before && before.primary, op);
  const a = partState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const pb = otherParts(b.sections, op);
  const pa = otherParts(a.sections, op);
  const changedParts = Object.keys(pb).filter(k => pb[k] !== pa[k]);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const flags = flagChanges(b.sections, a.sections, op);
  const inPart = paragraphMode(op) ? targetPartChanges(b.part, a.part, op) : keepTableMode(op) ? (op.keep[0] === 'table' ? targetPartChangesKeepTable(b.part, a.part, op) : targetPartChangesKeepSpecial(b.part, a.part, op)) : [];
  const ok = changedParts.length === 0 && sameBody && flags.length === 0 && inPart.length === 0;
  return { ok, evidence: { changedParts, bodyUnchanged: sameBody, unrequestedFlagChanges: flags, ...(paragraphMode(op) || keepTableMode(op) ? { targetPartChanges: inPart } : {}), sectionCount: a.sections.length, expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/** GH #479 U10.11: the L3 above, plus the pending-revision set must be exactly the same before and after the write (the same re-proof the other opened families carry). */
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  // GH #479 U12.2b: a tracked write ADDS revisions, so the untracked "pending set exactly unchanged" proof cannot hold; its tracked counterpart is "every before-state revision is still there" and "every new revision sits in the
  // target part", on top of the unchanged body / other parts / flags core. The failure carries its own `reason` + `detail` (the whitelisted receipt fields) -- the two halves are named apart.
  const t = trackedProof(op, before, after);
  if (t) {
    const ok = core.ok && t.ok;
    const ce = core.evidence || {};
    const reason = !core.ok ? `${hfName(op)}-tracked-core-preservation-failed` : !t.ok ? revisionReasonOf(t.evidence, op) : null;
    const detail = `core=${core.ok};changedParts=${JSON.stringify(ce.changedParts === undefined ? null : ce.changedParts)};bodyUnchanged=${ce.bodyUnchanged};unrequestedFlagChanges=${JSON.stringify(ce.unrequestedFlagChanges === undefined ? null : ce.unrequestedFlagChanges)};coreReason=${ce.reason || 'none'};bound=${t.ok};newRevisions=${t.evidence.newRevisions};unbound=${t.evidence.unboundNewRevisions};lost=${t.evidence.lostRevisions}`;
    return { ok, evidence: { ...ce, tracked: true, priorRevisionsKept: t.evidence.lostRevisions === 0, ...t.evidence, ...(ok ? {} : { reason, detail }) } };
  }
  return isExemptPart(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

// ---- GH #479 U12.2b: the tracked write's own proof -------------------------------------------------------------------------------------------------------------------

// the failure reasons name the PART ('header-tracked-...' / 'footer-tracked-...'): the same checks, the part the user edited
const hfName = op => (op && op.part === 'footer' ? 'footer' : 'header');
const revisionReasonOf = (ev, op) => ev.reason || (ev.lostRevisions > 0 ? `${hfName(op)}-tracked-prior-revision-lost` : ev.newRevisions === 0 ? `${hfName(op)}-tracked-no-new-revision` : ev.unboundNewRevisions > 0 ? `${hfName(op)}-tracked-revisions-unbound` : `${hfName(op)}-tracked-revisions-unproven`);
/** The revision proof of a tracked write: the before-state's OWN track flag decides (re-read, never a dispatch-side flag); every new revision must sit in the target header part. null when the write was not tracked. */
function trackedProof(op, before, after) {
  if (!isTrackModeOn(before && before.primary)) return null;
  return newRevisionsBoundToTargets(before, after, [], { allowParts: partHostsOf(op), level: 'HEADER_EDIT_TRACKED' });
}
const joinedTextOf = part => (part && Array.isArray(part.paras) ? part.paras.map(p => norm(p.text)).join(' ') : null);
/**
 * L1 of a tracked write: the target part reads the new text -- final only, or the deleted old text with the new one (the NAMED shapes of track-on-bracket.cjs trackedTextShape) -- the paragraph count is one or the original one,
 * the variant is still shown, and the new revisions are proven bound to the target part (never an untracked silent write). The four proofs are carried SEPARATELY, and on a failure ALSO as the whitelisted `reason` (the FIRST
 * failing proof) + `detail` (the compact diagnosis): on the DISPATCHED_OUTCOME_UNKNOWN branch the receipt keeps only those scalars.
 */
function verifyPrimitiveTracked(op, before, after) {
  const b = partState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = partState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const bText = joinedTextOf(b.part); const aText = joinedTextOf(a.part);
  const textShape = b.part && a.part ? trackedTextShape(aText, bText, op.text) : null;
  const paragraphsOk = !!a.part && !!b.part && (a.part.paragraphs === 1 || a.part.paragraphs === b.part.paragraphs);
  const flagOk = a.flag === true;
  const proof = trackedProof(op, before, after);
  const revisionsOk = !!proof && proof.ok === true;
  const ok = !!a.part && !!b.part && textShape !== null && paragraphsOk && flagOk && revisionsOk;
  const pev = proof ? proof.evidence : { reason: 'tracked-proof-unavailable' };
  const failReason = !a.part || !b.part ? `${hfName(op)}-tracked-part-missing` : textShape === null ? `${hfName(op)}-tracked-text-not-matched` : !paragraphsOk ? `${hfName(op)}-tracked-paragraph-count` : !flagOk ? `${hfName(op)}-tracked-variant-not-shown` : !revisionsOk ? revisionReasonOf(pev, op) : null;
  const clip = x => String(x).replace(/\s+/g, ' ').slice(0, 120);
  const diag = `textShape=${textShape};partText=${aText === null ? 'none' : clip(aText)};oldText=${bText === null ? 'none' : clip(bText)};newText=${clip(op.text)};paragraphs=${a.part ? a.part.paragraphs : 'none'}/${b.part ? b.part.paragraphs : 'none'};flagOn=${flagOk};revisionsBound=${revisionsOk};newRevisions=${pev.newRevisions};unbound=${pev.unboundNewRevisions};lost=${pev.lostRevisions};types=${(pev.types || []).join('|')}${Array.isArray(pev.unboundDetail) ? `;unboundDetail=${JSON.stringify(pev.unboundDetail).slice(0, 300)}` : ''}`;
  return { ok, evidence: { section: op.sectionIndex, part: op.part, variant: op.variant, paragraphs: a.part ? a.part.paragraphs : null, paragraphsBefore: b.part ? b.part.paragraphs : null, text: a.part ? a.part.paras.map(x => x.text) : null, textShape, textMatched: textShape !== null, paragraphsOk, flagOn: flagOk, bound: revisionsOk, tracked: true, ...pev, ...(failReason ? { reason: failReason, detail: diag } : {}) } };
}

/**
 * GH #289 paragraph mode, L3 inside the target part: the paragraph count; every OTHER paragraph (text, format, runs,
 * inline content); the target paragraph's format, its run properties (every run, in order, text aside) and its inline
 * content. Only the target paragraph's text may change.
 *
 * GH #316: when `op.format` is present, the target paragraph's own format/run-properties are the
 * REQUESTED change, not an unrequested one -- L1 (formatMatches) already proves they land correctly;
 * this check is skipped for the target paragraph only. Every OTHER paragraph, and the target's own
 * inline content, are checked exactly as before.
 */
function targetPartChanges(b, a, op) {
  if (!b || !a) return ['target-part-missing'];
  if (b.paragraphs !== a.paragraphs || b.paras.length !== a.paras.length) return ['paragraph-count'];
  // GH #289 H-05: every table of the part (where it sits, every cell's text) unchanged
  if (JSON.stringify(b.tables) !== JSON.stringify(a.tables)) return ['tables'];
  const runProps = runs => (Array.isArray(runs) ? runs.map(r => Object.fromEntries(Object.entries(r).filter(([k]) => k !== 'text'))) : null);
  // GH #487 U2: for the runs-mode target ONLY -- compare just the TEXT-BEARING runs' own
  // properties (never their text). The engine's own save-time artifact (a trailing empty
  // <w:r></w:r>, LIVE-measured) carries no text and was never named by the caller; it must not
  // count as a lost formatting property. The EXISTING single-text path below is UNCHANGED --
  // this filtering is NEW, scoped to runs mode only, so the already-shipped single-run case
  // cannot regress even if this reasoning about the artifact turns out wrong.
  const textOnlyProps = runs => (Array.isArray(runs) ? runProps(runs.filter(r => r.text !== '')) : null);
  const out = [];
  b.paras.forEach((x, i) => {
    const y = a.paras[i];
    if (i !== op.paragraphIndex) { if (JSON.stringify([x.text, x.format, x.runs, x.inline]) !== JSON.stringify([y.text, y.format, y.runs, y.inline])) out.push(`paragraph-${i}`); return; }
    if (runsMode(op)) {
      if (JSON.stringify(x.format) !== JSON.stringify(y.format)) out.push(`paragraph-${i}-format`);
      if (textOnlyProps(x.runs) === null || JSON.stringify(textOnlyProps(x.runs)) !== JSON.stringify(textOnlyProps(y.runs))) out.push(`paragraph-${i}-run-properties`);
    } else if (!op.format) {
      if (JSON.stringify(x.format) !== JSON.stringify(y.format)) out.push(`paragraph-${i}-format`);
      if (runProps(x.runs) === null || JSON.stringify(runProps(x.runs)) !== JSON.stringify(runProps(y.runs))) out.push(`paragraph-${i}-run-properties`);
    }
    if (!Array.isArray(x.inline) || JSON.stringify(x.inline) !== JSON.stringify(y.inline)) out.push(`paragraph-${i}-inline-content`);
  });
  return out;
}

/**
 * GH #487 U4, L3 inside the target part for `keep` mode: the table (content + its own raw-element
 * position, both carried by `tables[].at`/`rows`) unchanged; EVERY REUSED paragraph's own
 * format/run-properties unchanged (text aside -- that is the requested change on every one of
 * them, unlike paragraphMode's single target).
 *
 * GH #487 U5 round 3 FIX (a LIVE finding, round 2's own ROUND_INS verify failure): U4's own
 * table check compared the ENTIRE `tables[]` BYTE-FOR-BYTE, `at` included -- correct for the
 * SAME-count case (nothing ever moves), but round 2 never changed it even though U5 inserts/
 * deletes paragraphs ON EITHER SIDE of the table. Inserting paragraphs BEFORE the table shifts its
 * own `at` forward by exactly that many (LIVE-confirmed: a single-paragraph table-last part,
 * at=1 originally, 2 inserted before it -> at=3) -- the OLD check read that expected, requested
 * shift as an unexplained "the table moved" and failed preservation on a round that was otherwise
 * entirely correct (ROUND_INS's own stored shape, texts and format-inheritance all matched).
 * Deleting paragraphs before the table shifts it the OTHER way; deleting/inserting AFTER the table
 * never moves it at all (ROUND_DEL's own shape, where the removed paragraph sits after the table,
 * is why that round's L3 passed even on the UNFIXED check -- it was never exercising the bug).
 * FIXED: the table's own CONTENT (every field but `at`) must be byte-identical; `at` must equal
 * before.at + (paragraphs inserted BEFORE the table) - (paragraphs deleted FROM before the table)
 * -- derived from the part's own shape alone (how many of its `before` paragraphs sit ahead of
 * `before.tables[0].at`, the ONLY table, since keepTableGuard already enforces exactly one and
 * nothing else in the part but paragraphs), never from op's own insert/delete branch choice (so a
 * future change to WHERE new paragraphs land cannot silently desync this check from reality).
 * Anything else -- a table that is not exactly ONE both before and after, a content change, an
 * `at` away from the derived expectation -- is named individually, never collapsed into one
 * generic 'tables' the way U4's own check did.
 *
 * GH #487 U5: the before/after paragraph count may now legitimately differ
 * (insert/delete). Three disjoint groups, each checked for what it CAN be checked against:
 *   REUSED prefix (min(before, op.lines.length) positions)  -- format/run-properties/inline vs the
 *     SAME position's own before-image, exactly like U4's single-count case.
 *   INSERTED paragraphs (after.length > before.length, positions [before.length, want))  -- no
 *     before-image exists; checked instead against the format they were REQUIRED to inherit (the
 *     source paragraph's own, Copy()'d from the part's pre-write last paragraph) -- a mismatch
 *     here is a real regression of the card's own inheritance requirement, not an absent check.
 *   The ENGINE'S OWN trailing empty paragraph (round 2, LIVE-measured: appears exactly when the
 *     write leaves the table as the part's last element) -- accepted ONLY as a single, genuinely
 *     empty extra at the very end; anything else at an unexpected count is named, never guessed.
 * DELETED paragraphs need no check here: their own removal is the requested change, and
 * keepTableTerminal (L1) already proves they are gone by proving the exact remaining text.
 */
function targetPartChangesKeepTable(b, a, op) {
  if (!b || !a) return ['target-part-missing'];
  const out = [];
  const want = op.lines.length;
  const existingCount = b.paras.length;
  if (!Array.isArray(b.tables) || b.tables.length !== 1 || !Array.isArray(a.tables) || a.tables.length !== 1) {
    out.push(`table-count:before=${Array.isArray(b.tables) ? b.tables.length : 'unreadable'},after=${Array.isArray(a.tables) ? a.tables.length : 'unreadable'}`);
  } else {
    const tableBefore = b.tables[0]; const tableAfter = a.tables[0];
    const contentOf = t => { const { at, ...rest } = t; return rest; };
    if (JSON.stringify(contentOf(tableBefore)) !== JSON.stringify(contentOf(tableAfter))) out.push('table-content');
    // how many of the BEFORE paragraphs sit ahead of the table, derived from the part's own
    // shape (never from which branch op took) -- see the doc comment above for the full reasoning.
    const parasBeforeTable = tableBefore.at;
    const insertedBeforeTable = (want > existingCount && parasBeforeTable === existingCount) ? (want - existingCount) : 0;
    const removedBeforeTable = (want < existingCount) ? Math.max(0, parasBeforeTable - want) : 0;
    const expectedAt = tableBefore.at + insertedBeforeTable - removedBeforeTable;
    if (tableAfter.at !== expectedAt) out.push(`table-position:expected=${expectedAt},got=${tableAfter.at}`);
  }
  const runProps = runs => (Array.isArray(runs) ? runs.map(r => Object.fromEntries(Object.entries(r).filter(([k]) => k !== 'text'))) : null);
  const reusedCount = Math.min(b.paras.length, want);
  for (let i = 0; i < reusedCount; i += 1) {
    const x = b.paras[i]; const y = a.paras[i];
    if (JSON.stringify(x.format) !== JSON.stringify(y.format)) out.push(`paragraph-${i}-format`);
    if (runProps(x.runs) === null || JSON.stringify(runProps(x.runs)) !== JSON.stringify(runProps(y.runs))) out.push(`paragraph-${i}-run-properties`);
    if (!Array.isArray(x.inline) || JSON.stringify(x.inline) !== JSON.stringify(y.inline)) out.push(`paragraph-${i}-inline-content`);
  }
  if (want > b.paras.length && b.paras.length > 0) {
    const sourceFormat = JSON.stringify(b.paras[b.paras.length - 1].format);
    for (let i = b.paras.length; i < want && i < a.paras.length; i += 1) {
      if (JSON.stringify(a.paras[i].format) !== sourceFormat) out.push(`paragraph-${i}-format-not-inherited`);
    }
  }
  const extra = a.paras.length - want;
  if (extra === 1) {
    if (a.paras[a.paras.length - 1].text !== '') out.push('unexpected-trailing-paragraph-not-empty');
  } else if (extra !== 0) {
    out.push(`unexpected-paragraph-count:before=${b.paras.length},requested=${want},after=${a.paras.length}`);
  }
  return out;
}

/**
 * GH #487 U6, L3 for `keep: ['image']`/`['field']` -- the special paragraph's own CONTENT
 * (inline-type tags + run properties, the SAME granularity targetPartChangesKeepTable already
 * uses for an untouched paragraph -- a raw-XML byte compare is the LIVE harness's own job, not
 * this family's) unchanged, and its own ORDINAL shift derived the SAME way a kept table's `at`
 * shift is (targetPartChangesKeepTable's own doc comment): since keepSpecialGuard enforces
 * EXACTLY one special paragraph, every index below it is, by construction, a text paragraph --
 * so its own index directly IS "how many text paragraphs sit ahead of it", no separate `at` field
 * needed the way a table (a non-paragraph sibling) requires one.
 *
 * UNLIKE targetPartChangesKeepTable, no "+1 trailing empty" tolerance: U6's own technique probe
 * (kor2) measured NO engine auto-append when an image/field paragraph ends the part -- an
 * unexplained extra text paragraph here is named, never guessed to be the same quirk a table gets.
 */
function targetPartChangesKeepSpecial(b, a, op) {
  if (!b || !a) return ['target-part-missing'];
  const kind = op.keep[0];
  const types = SPECIAL_INLINE_TYPES_OF[kind];
  const want = op.lines.length;
  const foundB = specialParagraphIndices(b, types);
  const foundA = specialParagraphIndices(a, types);
  if (foundB.length !== 1 || foundA.length !== 1) return [`${kind}-count:before=${foundB.length},after=${foundA.length}`];
  const idxB = foundB[0]; const idxA = foundA[0];
  const out = [];
  const specialBefore = b.paras[idxB]; const specialAfter = a.paras[idxA];
  const runProps = runs => (Array.isArray(runs) ? runs.map(r => Object.fromEntries(Object.entries(r).filter(([k]) => k !== 'text'))) : null);
  if (!Array.isArray(specialBefore.inline) || JSON.stringify(specialBefore.inline) !== JSON.stringify(specialAfter.inline)) out.push(`${kind}-inline-content`);
  if (runProps(specialBefore.runs) === null || JSON.stringify(runProps(specialBefore.runs)) !== JSON.stringify(runProps(specialAfter.runs))) out.push(`${kind}-run-properties`);
  const existingTextCount = b.paras.length - 1;
  const insertedBefore = (want > existingTextCount && idxB === existingTextCount) ? (want - existingTextCount) : 0;
  const removedBefore = (want < existingTextCount) ? Math.max(0, idxB - want) : 0;
  const expectedIdx = idxB + insertedBefore - removedBefore;
  if (idxA !== expectedIdx) out.push(`${kind}-position:expected=${expectedIdx},got=${idxA}`);

  const textB = b.paras.filter((_, i) => i !== idxB);
  const textA = a.paras.filter((_, i) => i !== idxA);
  const reusedCount = Math.min(textB.length, want);
  for (let i = 0; i < reusedCount; i += 1) {
    const x = textB[i]; const y = textA[i];
    if (JSON.stringify(x.format) !== JSON.stringify(y.format)) out.push(`paragraph-${i}-format`);
    if (runProps(x.runs) === null || JSON.stringify(runProps(x.runs)) !== JSON.stringify(runProps(y.runs))) out.push(`paragraph-${i}-run-properties`);
    if (!Array.isArray(x.inline) || JSON.stringify(x.inline) !== JSON.stringify(y.inline)) out.push(`paragraph-${i}-inline-content`);
  }
  if (want > textB.length && textB.length > 0) {
    const sourceFormat = JSON.stringify(textB[textB.length - 1].format);
    for (let i = textB.length; i < want && i < textA.length; i += 1) {
      if (JSON.stringify(textA[i].format) !== sourceFormat) out.push(`paragraph-${i}-format-not-inherited`);
    }
  }
  const extra = textA.length - want;
  if (extra !== 0) out.push(`unexpected-paragraph-count:before=${textB.length},requested=${want},after=${textA.length}`);
  return out;
}

/** L2: the final part (section + kind + variant) holds exactly one paragraph with the text; the section count as declared. */
// GH #317: hfNorm, not norm, in these reported names too -- same reason as the evidence above.
function wholeTaskChecks(op, finalObservation) {
  const s = partState(finalObservation.primary, op);
  // GH #479 U12.2b: under track mode ON the final read may still carry the pending-deleted old text next to the new one, so "exactly one paragraph with the text" is not claimable; the whole-task check is "the target part
  // reads the new text exactly once" (the exact old/new shape proof is L1's, which has the before-state).
  if (isTrackModeOn(finalObservation && finalObservation.primary) && !paragraphMode(op) && !linesMode(op)) {
    const t = s.ok ? joinedTextOf(s.part) : null; const n = norm(op.text);
    const once = t !== null && n !== '' && t.split(n).length === 2;
    return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} ${op.part} (${op.variant}) reads the new text "${hfNorm(op.text)}" exactly once (tracked)`, ok: s.ok && once && s.flag === true }];
  }
  if (paragraphMode(op)) return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} ${op.part} (${op.variant}) paragraph ${op.paragraphIndex}/${op.paragraphCount} = "${hfNorm(op.text)}"`, ok: s.ok && s.liveDone }];
  // GH #487 U4 (+ U6): keep mode's own wording -- "exactly N paragraphs" would be misleading (the
  // part ALSO holds the kept table/image/field, which is deliberately not recounted here).
  if (linesMode(op) && keepTableMode(op)) return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} ${op.part} (${op.variant}) = its own ${op.lines.length} paragraphs ${JSON.stringify(op.lines.map(hfNorm))}, ${op.keep[0]} kept`, ok: s.ok && s.liveDone }];
  if (linesMode(op)) return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} ${op.part} (${op.variant}) = exactly ${op.lines.length} paragraphs ${JSON.stringify(op.lines.map(hfNorm))}`, ok: s.ok && s.liveDone }];
  return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} ${op.part} (${op.variant}) = exactly one paragraph "${hfNorm(op.text)}"${op.pageNumber ? ' + a PAGE field' : ''}`, ok: s.ok && s.liveDone }];
}

// refs: none -- the header/footer text is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = { replacementLoss, replacementLossLines, paragraphGuard, targetPartChanges, plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, partState, shapeGuard, otherParts, bodyKey, slotState, activationGuard, flagChanges, SUPPORTED_VARIANTS, HF_FORMAT_KEYS, formatMatches, paragraphDescriptor, linesMode, runsMode, runsDescriptor, textRunsOf, runsTerminal, keepTableMode, keepDescriptor, keepTableGuard, keepTableTerminal, targetPartChangesKeepTable, keepSpecialGuard, keepSpecialTerminal, targetPartChangesKeepSpecial, specialParagraphIndices, IMAGE_INLINE_TYPES, FIELD_SPECIAL_INLINE_TYPES, SPECIAL_INLINE_TYPES_OF, KEEP_KINDS };
