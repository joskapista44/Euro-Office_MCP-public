'use strict';

/**
 * Direct ONLYOFFICE internal-model dependency guard -- the rules (owner decision, owner channel 2026-10-08, point 7).
 *
 * A "direct internal" use is a call or property on the editor's INTERNAL model (sheet/document model objects, the
 * `asc_*` editor methods that reach into it, the internal paragraph/print/pivot classes), as opposed to the public
 * builder API or the DS Bridge. Every such use in src/ must be covered by a grandfathered legacy entry. Anything else
 * is a NEW direct internal dependency and fails the gate.
 *
 * The legacy set is FROZEN at the groups still under migration (DS-BRIDGE-INTERNAL-MIGRATION-20261006.md):
 * B03 B10 B18 (Wave B READ removed B09, B13 and B05's READ half; the M11.5a.4 Bridge WRITE cutover removed B05's WRITE half; the B15 /5
 * RUNTIME_HYDRATION cutover removed B15 -- owner GO owner channel 2026-10-09 msg 33257). These four are the M10
 * TEMPORARY_RC_BOUNDARY set (docs/M10-ACCEPTED-DIRECT-INTERNAL-BOUNDARIES.md), POST_M10_MIGRATION_REQUIRED=YES. A migration
 * REMOVES its entry (the exact counts force that); the set may only shrink.
 * Growing it is an owner decision and has to edit KNOWN_LEGACY_SET below -- visibly, in review, never silently.
 *
 * Kept pure (no file walk) so the same rules can be shown to go red on a synthetic fixture.
 */

// B21 (owner decision M11.3a.1, after owner channel): the DOCX section variant state READ (ApiSection's internal
// Section.Get_TitlePage / IsEvenAndOdd), in src/ since 2026-09-25 (bc1c0ed) but missed by this register until then --
// an INVENTORY_DEFECT, not a new dependency. Runtime-gated like B18; migration = M11.5e.
// M11.5a.4 (owner GO owner channel, internal tracker): the B05-WRITE cutover to range.alignmentExt.write/v1 removed
// the last B05 use, so the SOURCE register drops it (the exact counts force that). Two separate notions (owner decision):
//   SOURCE_LEGACY_REGISTER (KNOWN_LEGACY_SET below)   what is physically in src/ -- 4
//   ACCEPTED_OPERATIONAL_LEGACY_SET                  the canonical operational status -- B05 stayed in it until the
//                                                    D-state (cutover product + DS /6) LIVE acceptance PASS
// M11.5a.5 (owner: M11.5a.4 CLOSED/PASS, D-state release 9e3a57f + DS /6 af42c232; final integrated acceptance PASS):
// B05-WRITE = REMOVED_FROM_LEGACY, so the operational set equals the source register again -- 4.
// M11.5b.4 (M11.5 continuous mandate, internal tracker): the B10 Bridge WRITE cutover (sheet.printSettings.write/v1)
// removed every B10 use, so the SOURCE register drops it -- 3. The accepted operational set keeps B10 until the D-state
// (cutover product + DS /7) LIVE acceptance PASS.
// M11.5b.5 (release 4a4fef4 + DS /7 3a73042b: D-state, product and DS rollback/forward LIVE PASS): B10-WRITE =
// REMOVED_FROM_LEGACY, so the operational set equals the source register again -- 3.
// M11.5c.4 (same mandate): the B03 Bridge WRITE cutover (worksheet.copy/v1) removed every B03 use, so the SOURCE register
// drops it -- 2. The accepted operational set keeps B03 until the D-state (cutover product + DS /8) LIVE acceptance PASS.
// M11.5c.5 (release d47a42c + DS /8 73c9211d: D-state, B03 retry/interrupted, product and DS rollback/forward LIVE PASS):
// B03-WRITE = REMOVED_FROM_LEGACY, so the operational set equals the source register again -- 2.
// M11.5d.4 (same mandate): the B18 Bridge WRITE cutover (docx.paragraph.numbering.remove/v1, word /2) removed every B18 use,
// so the SOURCE register drops it -- 1. The accepted operational set keeps B18 until the D-state (cutover product + DS
// word /2) LIVE acceptance PASS.
// M11.5d.5 (release ea5b2f8 + DS word /2 acd8fa14: D-state, product and DS rollback/forward LIVE PASS):
// B18-WRITE = REMOVED_FROM_LEGACY, so the operational set equals the source register again -- 1.
// M11.5e.4 (same mandate): the B21 Bridge READ cutover (docx.section.variantState.read/v1, word /3) removed every B21
// use, so the SOURCE register drops it -- 0. The accepted operational set kept B21 until the D-state (cutover product
// + DS word /3) LIVE acceptance PASS -- the two sets were ASYMMETRIC at that mid-migration step (0 vs 1), unlike every
// prior cutover's own mid-migration step.
// M11.5e.5 (release 870f3ac67cb6 + DS word /3 7aeb04e9: D-state, product and DS rollback/forward LIVE PASS):
// B21-READ = REMOVED_FROM_LEGACY, so the operational set equals the source register again -- 0 (both sets empty).
// B22 (internal tracker, mero-hezag; owner-equivalent decision zero, the assignment, tracker comment #ref, 2026-11-21):
// the FIRST GROWTH of this set since it was created (every entry before this one only ever shrank it) -- the
// register was blind to `.private_GetImpl(` until this card's own patch added the pattern, and that pattern
// immediately caught a PRE-EXISTING, reviewed, shipped READ use (docx-images-read.cjs, GH #485 U2, the
// image-group raw-Drawing fallback) that predates the register -- an INVENTORY_DEFECT, the SAME shape as B21's
// own genesis (comment above), not a new dependency. Runtime-gated like every prior entry; migration = card
// 0d29d275 (docx-images-read private_GetImpl -> word Bridge READ), planned, maintainer's own queue. Symmetric from
// the start (KNOWN == ACCEPTED == ['B22']): there is no mid-migration operational-vs-source asymmetry yet,
// because the entry did not arrive via a Bridge cutover shrinking the source side first (every prior entry's
// genesis was the OPPOSITE direction -- a migration REMOVING a use, never a register ADDING a pre-existing one).
const KNOWN_LEGACY_SET = Object.freeze(['B22']);
const ACCEPTED_OPERATIONAL_LEGACY_SET = Object.freeze(['B22']);

// The internal-model markers. A token is the matched text, normalised (whitespace and the `(` removed).
const INTERNAL_PATTERNS = Object.freeze([
  /\.asc_[A-Za-z]+(?=\s*\()/g,         // asc_* editor/model methods
  /\bwbModel\b/g,                      // the workbook model
  /\bAscCommon[A-Za-z]*\b/g,           // internal namespaces (history, ...)
  /\.worksheet\b/g,                    // ApiWorksheet -> internal sheet model
  /\.getWorksheet(?=\s*\()/g,          // the internal workbook view
  /\bPagePrintOptions\b/g,             // the internal print model
  /\bCParagraph\b/g, /\bRemoveNumPr\b/g, // internal Word paragraph model
  /\b(?:getReadingOrder|getIndent|getShrinkToFit|setIndent|setShrinkToFit)\b/g, // internal alignment accessors
  // B21: ApiSection's internal section object, and the internal (underscore / Is*) getter names -- also as the STRING a
  // dynamic `inner[name]()` call takes, so the dynamic form cannot slip past the register
  /\.Section\b/g, /\b(?:Get|Set|Is|Has)_[A-Z]\w*\b/g, /\bIsEvenAndOdd\b/g,
  // GH #481 (parent #370): set_note_numbering's own internal write path (section/document raw
  // object SetFootnoteNumFormat/NumStart/NumRestart/Pos + Endnote pair, Get/SetFootnotePr/
  // Get/SetEndnotePr) is a MEASURED, REAL capability now -- it ships ONLY inside the word /10
  // Document Server Bridge (capabilities.cjs's own words: "a direct internal engine call cannot
  // ship in MCP product code -- it lives in the ... Bridge ... instead"), never in src/ itself.
  // internal tracker (mero-hezag, #ref): INTERNAL_PATTERNS had no entry for this family at all --
  // a synthetic source calling these directly (the exact shape a future product change could add
  // by mistake, bypassing the Bridge) read as countInternal() = {} before this entry.
  // Dot-prefixed (property-access) form, like `.asc_*`/`.worksheet`/`.getWorksheet`/`.Section`
  // above, NOT the bare-word form B21 used: this codebase's own evidence/note/detail STRING
  // literals (capabilities.cjs's set_note_numbering entry, note-numbering-write.cjs's header doc
  // and its own scope-mismatch detail message) name these setters in free-text PROSE, un-prefixed
  // -- a bare-word pattern matched that prose as a false "new direct internal" (measured: 6 hits
  // across 2 files, none of them a call). A real call is always `raw.SetFootnoteNumFormat(...)` /
  // `rawObj[setFmt](...)`; prose never writes the leading dot. NAMED GAP, not fixed here: unlike
  // B21's single, short, unambiguous `'IsEvenAndOdd'` string, these longer compound names collide
  // with this codebase's own prose style, so the quoted-string dynamic-dispatch form (`raw[v]()`,
  // `v` holding one of these names) is NOT covered either -- catching it would need distinguishing
  // a documentation string from a dispatch-table string, which codeLines() cannot do today.
  /\.SetFootnote(?:NumFormat|NumStart|NumRestart|Pos|Pr)\b/g, /\.GetFootnotePr\b/g,
  /\.SetEndnote(?:NumFormat|NumStart|NumRestart|Pos|Pr)\b/g, /\.GetEndnotePr\b/g,
  // The two enum namespaces (Asc.c_oAscNumberingFormat / Asc.c_oAscFootnoteRestart) the setters'
  // values resolve against are DELIBERATELY NOT added as a pattern, ACCEPTED by a maintainer (the
  // assignment, #ref): unlike the setters above, the namespace name is ALWAYS dot-qualified -- in
  // real code AND in this same prose (capabilities.cjs: "the engine's live
  // Asc.c_oAscNumberingFormat enum") -- so the dot-prefix fix that separates prose from code for
  // the setters does not separate them here; measured, src/ has 0 chained-member-access uses
  // (`Asc.c_oAscNumberingFormat.<Value>`) today, because the real resolution is a dynamic bracket
  // lookup by PascalCase key (the same reason `.private_GetImpl`'s own dynamic-dispatch form,
  // `raw[v]()`, is named but not covered below) -- a literal pattern here would only ever match
  // the prose it cannot tell apart from code, for zero added coverage. The setters/getters alone
  // close the actual mutation risk the card names.
  // B22 (internal tracker, a maintainer's decision #ref): `.private_GetImpl(` ITSELF -- the raw-object
  // escape hatch the setters above are reached through. Unlike the setters/enums, this one HAS a
  // pre-existing, reviewed, shipped use (docx-images-read.cjs, GH #485 U2, count 1, grandfathered
  // below as B22) -- a maintainer's own reasoning: "a direct engine read in product code is EXACTLY why
  // the guard should SEE it; a guard is not resolved by its own blindness." The dynamic-dispatch
  // form (`raw[v]()`, `v` a variable holding 'private_GetImpl') is NOT covered -- the SAME
  // structural gap as the enum namespaces above (codeLines() cannot tell a dispatch-table string
  // from a documentation string), named rather than guessed at.
  /\.private_GetImpl(?=\s*\()/g,
  // internal tracker (a maintainer, mero-hezag, a 0d29d275 utan): the public wrapper's own CAPITALISED
  // internal-instance property -- ApiTable's `.Table`, ApiTableRow's `.Row`, ApiTableCell's
  // `.Cell` (source-confirmed, agents/an internal branch/ds-9.3.5-sdk/sdkjs/word/sdk-all.js:
  // `function ApiTable(Table){this.Table=Table;...}` and the SAME shape for ApiTableRow/
  // ApiTableCell) -- the EXACT same structural gap `.Section\b` already closes for ApiSection,
  // now closed for the table family too. Measured (a maintainer, main 9f1f7a66): src/ has 0 uses of any
  // of the three today, so this widening adds no false positive now; it exists to catch a FUTURE
  // table-dimension write/read that reaches `t.Table.SetTableGrid(...)` / `row.Row.Pr` /
  // `cell.Cell.GetW()` directly instead of through a public setter or the DS Bridge (the exact
  // shape GH #450's own U1/U1b technique probes measured as the ONLY route for exact row height
  // and tblGrid reconciliation -- #450 U2 deliberately stayed on the public API and refused those
  // two sub-features by name, internal tracker comment #ref, precisely because this gate did not
  // see the internal route yet). Dot-prefixed, so `.Table\b` matches `t.Table.SetTableGrid(` (the
  // SECOND dot starts a new token, already inside the match's own `\b`) but never bare prose
  // ("a table", "the row") -- same discipline as every other dot-prefixed pattern above.
  /\.Table\b/g, /\.Row\b/g, /\.Cell\b/g,
]);

/**
 * The grandfathered uses: { id, file, token, count } -- `count` is EXACT. A migration that removes uses must lower
 * (or delete) the entry in the same change; a new use of an existing token in the same file breaks the count.
 */
const LEGACY = Object.freeze([
  // M11.5e.4: B21 cut over to the word /3 Bridge READ -- no direct internal use is left to grandfather.
  // B22 (internal tracker): the image-group raw-Drawing fallback (GH #485 U2) -- migration = card
  // 0d29d275 (docx-images-read private_GetImpl -> word Bridge READ).
  { id: 'B22', file: 'drivers/eurooffice/docx-images-read.cjs', token: '.private_GetImpl', count: 1 },
]);

/**
 * NOT internal-model uses, listed so they cannot grow silently either: the editor SESSION API the core lifecycle
 * reads (save state), which touches no document model.
 */
// owner GO owner channel (2026-11-11), GH #478b U7: autosave-off single-session save.
// asc_Save(true, true) is the single-person, autosave-off save-trigger nudge in forceSave()
// (xlsx-driver.cjs + docx-driver.cjs, the SAME shape both files already use for
// `.asc_isDocumentCanSave` above) -- LIVE-measured (not assumed) to start the save cycle where
// the public Api.Save() does not (test/live/gh478b-u7-autosave-off-single-session-probe.live.cjs's
// own ASC_SAVE round, card comments #ref/#ref/#ref). It touches no document model, the
// same as the session-state read above it.
const EDITOR_SESSION = Object.freeze([
  { file: 'drivers/eurooffice/xlsx-driver.cjs', token: '.asc_isDocumentCanSave', count: 1 },
  { file: 'drivers/eurooffice/docx-driver.cjs', token: '.asc_isDocumentCanSave', count: 1 },
  { file: 'drivers/eurooffice/xlsx-driver.cjs', token: '.asc_Save', count: 1 },
  { file: 'drivers/eurooffice/docx-driver.cjs', token: '.asc_Save', count: 1 },
  // READ-REWRITES-STORED U6 (internal tracker) -- OWNER-GO REQUIRED BEFORE LANDING THIS LINE: asc_undoAllChanges() is the read tool's safety net (a read script that dirtied the editor is undone, so the DS never
  // re-saves the stored package). LIVE-measured, U5 P6h: undo right after the read script -> canSave false, stored bytes UNCHANGED. It is NOT a pure session-state read like the entries above: it acts on the
  // document's undo history, and it is only ever called when the editor was measured CLEAN before the read.
  { file: 'drivers/eurooffice/docx-driver.cjs', token: '.asc_undoAllChanges', count: 1 },
]);

/** Strip comments line by line (block-comment lines and `//` tails), keep code and string bodies. */
function codeLines(source) {
  return source.split('\n').filter(l => !/^\s*(\/\*|\*)/.test(l)).map(l => l.replace(/(^|[^:'"`\\])\/\/.*$/, '$1'));
}

/** Count the internal tokens per file: { [file]: { [token]: n } }. `modules`: [{ file, source }]. */
function countInternal(modules) {
  const out = {};
  for (const { file, source } of modules) {
    for (const line of codeLines(source)) {
      for (const re of INTERNAL_PATTERNS) {
        for (const m of line.match(re) || []) {
          const token = m.replace(/\s+/g, '');
          out[file] = out[file] || {};
          out[file][token] = (out[file][token] || 0) + 1;
        }
      }
    }
  }
  return out;
}

/** The verdict: { newDirectInternal: [...], staleLegacy: [...], unknownIds: [...] }. */
function judge(modules, legacy = LEGACY, session = EDITOR_SESSION, known = KNOWN_LEGACY_SET) {
  const counts = countInternal(modules);
  const allowed = {};
  for (const e of [...legacy, ...session]) {
    allowed[e.file] = allowed[e.file] || {};
    allowed[e.file][e.token] = (allowed[e.file][e.token] || 0) + e.count;
  }
  const newDirectInternal = []; const staleLegacy = [];
  for (const [file, toks] of Object.entries(counts)) {
    for (const [token, n] of Object.entries(toks)) {
      const a = (allowed[file] && allowed[file][token]) || 0;
      if (n > a) newDirectInternal.push({ file, token, found: n, grandfathered: a });
      else if (n < a) staleLegacy.push({ file, token, found: n, grandfathered: a });
    }
  }
  for (const [file, toks] of Object.entries(allowed)) {
    for (const [token, a] of Object.entries(toks)) if (!(counts[file] && counts[file][token])) staleLegacy.push({ file, token, found: 0, grandfathered: a });
  }
  const unknownIds = [...new Set(legacy.map(e => e.id))].filter(id => !known.includes(id));
  return { newDirectInternal, staleLegacy, unknownIds, legacyIds: [...new Set(legacy.map(e => e.id))].sort() };
}

module.exports = { KNOWN_LEGACY_SET, ACCEPTED_OPERATIONAL_LEGACY_SET, INTERNAL_PATTERNS, LEGACY, EDITOR_SESSION, countInternal, judge, codeLines };
