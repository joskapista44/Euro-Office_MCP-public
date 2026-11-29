'use strict';

// R3b U8: the post-save checks of docx_execute_task -- every stored-package verify / warning / preservation check,
// the fresh-session (reject-all / pending-revision) and stored-content verifies, the font check, and the stored
// package byte readers they share with the pre-write census. Moved verbatim from docx-write-tools.cjs; the ORDER
// they run in stays in createDocxWriteExecution (docx-write-execution.cjs). No behaviour change.

const { storedVerifyEnvelope, withStoredVerifyRead } = require('./write-stored-verify.cjs');
const { textRunDiffs, productParagraphOf } = require('../adapters/docx/stored-content.cjs');
const { connectorBindingsOf, engineSaveLossOf } = require('../adapters/docx/connector-bindings.cjs'); // GH #444 U3
const pageBreakFamily = require('../adapters/docx/families/page-break-insert.cjs'); // GH #455 U2: the post-save stored verify of insert_page_break
const { storedPageBreaks } = require('../adapters/docx/page-break-xml.cjs');
const { storedSectionTypes } = require('../adapters/docx/section-type-xml.cjs'); // GH #455 U2b
const { storedSectionDistances } = require('../adapters/docx/section-distance-xml.cjs'); // GH #464 U1c-b
const tableDimensionsFamily = require('../adapters/docx/families/table-dimensions.cjs'); // GH #466 U1-G8: the planner of the stored-only rowFlags field
const tableFormatFamily = require('../adapters/docx/families/table-format.cjs'); // GH #466 U1-G7: the planner of the stored-only table fields
const tableCellFormatFamily = require('../adapters/docx/families/table-cell-format.cjs'); // GH #466 U1-G8
const tablePropsStoredFamily = require('../adapters/docx/families/table-props-stored.cjs'); const { storedTablePropsVerify } = tablePropsStoredFamily; // GH #466 U1-G7 / G8: the stored verify of table alignment / cell spacing / cell vertical alignment
const paragraphPropsFamily = require('../adapters/docx/families/paragraph-props-stored.cjs'); // GH #466 U1-G6 / U1-G11
const tableCellTextFormatFamily = require('../adapters/docx/families/table-cell-text-format.cjs');
const headerFooterFamily = require('../adapters/docx/families/header-footer.cjs');
const { storedHfParagraphs } = require('../adapters/docx/hf-paragraphs-stored-xml.cjs');
const { storedStyles } = require('../adapters/docx/style-stored-xml.cjs'); // GH #466 U1-G10: the stored pPr of every style (word/styles.xml)
const styleDefinitionFamily = require('../adapters/docx/families/style-definition.cjs');
const { storedTableProps } = require('../adapters/docx/table-props-stored-xml.cjs'); // GH #466 U1-G7 / G8: the stored tblPr jc / tblCellSpacing / tcPr vAlign of every top-level table
const { storedSectionColumns } = require('../adapters/docx/section-cols-xml.cjs'); // GH #466 U1-G12: the stored <w:cols> of every section
const { storedSectionSizes } = require('../adapters/docx/section-size-xml.cjs'); // GH #466 U1-G1: the stored <w:pgSz> / <w:pgMar> of every section
const { storedSectionPageNumbers } = require('../adapters/docx/section-pgnum-xml.cjs'); // GH #424 U1d
const pageSetupFamily = require('../adapters/docx/families/page-setup.cjs');
const drawingGroupFamily = require('../adapters/docx/families/drawing-group.cjs'); // GH #445 U3: the post-save stored verify of group_drawings / ungroup_drawing
const zOrderFamily = require('../adapters/docx/families/z-order.cjs'); // GH #447 U2h: the post-save stored verify of set_z_order (relativeHeight, stored-package-only)
const { storedGroups } = require('../adapters/docx/group-stored-xml.cjs');
const { storedAnchorNames } = require('../adapters/docx/shape-docpr-name-xml.cjs'); // GH #445 U3b: the group's own PAGE anchor offset (the reader's pageRect is in the group's frame) // GH #445 U3: the GH #446 reader, on the SAVED package
const { storedChartFormats, storedChartIndexByAnchor } = require('../adapters/docx/chart-stored-xml.cjs'); // GH #453 U2: the post-save stored verify of format_chart (the GH #454 reader); GH #453 "B" : the pre-dispatch no-op hold's own anchor->index resolver
const chartFormatFamily = require('../adapters/docx/families/chart-format.cjs');
const chartDataFamily = require('../adapters/docx/families/chart-data.cjs');
const { extractZipEntry } = require('../adapters/docx/core-xml.cjs'); // GH #483 U4: the noProof-dropped warning's own pre-write stored read, SAME helper read-tools.cjs already uses for read_core_properties/read_note_numbering/read_formatting
const { storedRunsIn } = require('../adapters/docx/noproof-xml.cjs');
const { partCensus, partNameOf, storedImagePartVerify } = require('../adapters/docx/image-part-xml.cjs'); // GH #466 U1-G9
const { storedWrapAnchors, storedWrapDistanceVerify } = require('../adapters/docx/wrap-distance-xml.cjs'); // GH #466 U1-G5
const { storedChartChain, storedDrawingChain } = require('../adapters/docx/chart-chain-xml.cjs'); // GH #466 U1-G3: the stored mirror of the live chart chain walk (PRE-dispatch target resolution)
const groupPositionFamily = require('../adapters/docx/families/group-position.cjs'); // GH #466 U1-G4: set_group_position
const { storedGroupDrawings, storedGroupPositionVerify } = require('../adapters/docx/group-position-xml.cjs');
const { storedChartDrawings, storedChartPositionVerify } = require('../adapters/docx/chart-position-xml.cjs'); // GH #466 U1-G3: the stored wrap / position of a native chart
const { storedLineRowsByAnchor, storedLineEndsVerify } = require('../adapters/docx/line-ends-xml.cjs'); // GH #443 U2b
const { storedTextboxAutofitByAnchor, storedTextboxAutofitVerify, AUTOFIT_OOXML_OF, NOT_A_TEXTBOX } = require('../adapters/docx/textbox-stored-xml.cjs'); // GH #441 U-AF2: the post-save stored verify's own anchor+ordinal reader
const FONT_PLAN = require('./docx-font-write-plan.cjs');
const { imageRelationships, resolveMediaPartName, zipEntryExists, blipRelationshipIds, zipEntryNames, partRelsPath } = require('../adapters/docx/linked-image-relations.cjs'); // GH #485 U2/U2d: pre-write external-image census + post-save loss check, SAME stored-read discipline as countStoredNoProofMarks
const { productDriver, readOnce, FORMATS, validateReadRequest } = require('./read-tools.cjs');
const { mapExecutionResult, applyStoredContentVerify, WRITE_ERRORS, timingOf } = require('./write-result.cjs');
const { productWriteDriver, warmSessionOptions, awaitKeyRotation } = require('./write-session.cjs');
const { PENDING_REVISIONS_EXEMPT_ALL_INTENTS, revisionSignatureOf } = require('../adapters/docx/families/doc-level-revision-exemption.cjs');
// the intents whose APPLIED steps are judged by the post-save STORED verify (the GH #454 reader): the family's own plan() + storedMismatches() are the SAME functions its classify already used
const CHART_STORED_FAMILIES = Object.freeze({ format_chart: chartFormatFamily, set_chart_data: chartDataFamily });

// ---- GH #458 U1b: the opt-in post-save FONT CHECK of format_text (`fontCheck: 'render'`) ----------------------------------------------------------------------------------------------
const FONT_CHECK_KEYS = Object.freeze(['fontFamily', 'fontSize', 'bold', 'italic']);
const FONT_CHECK_SOURCE_REASONS = Object.freeze({ FONTS_UNAVAILABLE: 'FONTS_UNAVAILABLE', DOCUMENT_TOO_LARGE: 'DOCUMENT_TOO_LARGE' });
/**
 * runFontCheck({ fontCheckSource, v, r, final }) -> null | [{ stepIndex, status: 'CHECKED', warnings, runCount, runStatuses } | { stepIndex, status: 'NOT_CHECKED', reason, detail? }]. FAIL-SOFT: it never changes the write's own `ok`.
 * `fontCheckSource({ fileId })` is the GH #459 `docx_effective_fonts` answer of the SAVED document (the render of the bytes just stored). Each requested step is located in that answer by its own text (matchText, else the selector's
 * text / heading): exactly ONE paired paragraph must hold it, else TARGET_NOT_PAIRED (never a guessed run). Returns null when no step asked for the check, the write failed, or no checked step applied.
 */
async function runFontCheck({ fontCheckSource, v, r, final }) {
  const reqs = v && Array.isArray(v.fontCheckSteps) ? v.fontCheckSteps : null;
  if (!reqs || reqs.length === 0 || !r || r.ok !== true) return null;
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const todo = reqs.filter(q => entries.find(x => x && x.operationId === q.id && x.status === 'APPLIED'));
  if (todo.length === 0) return null;
  const all = (reason, detail) => todo.map(q => ({ stepIndex: q.stepIndex, status: 'NOT_CHECKED', reason, ...(detail ? { detail } : {}) }));
  if (typeof fontCheckSource !== 'function') return all('RENDER_UNAVAILABLE', 'no-font-check-source');
  if (!r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return all('RENDER_UNAVAILABLE', 'write-not-confirmed-saved');
  let ans;
  try { ans = await fontCheckSource({ fileId: v.fileId }); } catch (err) { return all('RENDER_UNAVAILABLE', `font-check-source-threw: ${String(err && err.message).slice(0, 120)}`); }
  if (!ans || ans.ok !== true) return all(FONT_CHECK_SOURCE_REASONS[ans && ans.code] || 'RENDER_UNAVAILABLE', ans && ans.code ? `source-code:${ans.code}` : 'no-answer');
  const paras = (Array.isArray(ans.elements) ? ans.elements : []).filter(e => e && e.kind === 'paragraph' && e.status === 'PAIRED' && Array.isArray(e.runs));
  return todo.map(q => {
    const needle = q.matchText !== undefined ? q.matchText : (q.selector && (q.selector.text !== undefined ? q.selector.text : q.selector.heading));
    if (typeof needle !== 'string' || !needle) return { stepIndex: q.stepIndex, status: 'NOT_CHECKED', reason: 'TARGET_NOT_PAIRED', detail: 'selector-has-no-text-to-locate-by' };
    const key = needle.slice(0, 80);
    const hit = paras.filter(p => (q.matchText !== undefined ? p.runs.some(x => String(x.text).includes(key)) : p.runs.map(x => x.text).join('').includes(key)));
    if (hit.length !== 1) return { stepIndex: q.stepIndex, status: 'NOT_CHECKED', reason: 'TARGET_NOT_PAIRED', detail: `${hit.length}-paragraphs-hold-the-text` };
    const runs = q.matchText !== undefined ? hit[0].runs.filter(x => String(x.text).includes(key)) : hit[0].runs;
    const request = Object.fromEntries(FONT_CHECK_KEYS.filter(k => q.format && q.format[k] !== undefined).map(k => [k, q.format[k]]));
    const rows = runs.map(x => FONT_PLAN.fontCheckOfRun(request, x));
    const bad = rows.find(x => !x.checked);
    if (!rows.length || bad) return { stepIndex: q.stepIndex, status: 'NOT_CHECKED', reason: 'TARGET_NOT_PAIRED', detail: bad ? bad.reason : 'no-run' };
    return { stepIndex: q.stepIndex, status: 'CHECKED', warnings: [...new Set(rows.flatMap(x => x.warnings))], runCount: rows.length, runStatuses: rows.map(x => x.status) };
  });
}

/** merges runFontCheck()'s answer into the receipt: `fontCheck` (the per-step list) + named `warnings`; `ok` / `code` are NEVER touched. null changes nothing. */
function applyFontCheck(receipt, checks) {
  if (!checks || !receipt) return receipt;
  const warnings = Array.isArray(receipt.warnings) ? receipt.warnings.slice() : [];
  for (const c of checks) {
    if (c.status === 'NOT_CHECKED') warnings.push(`font-check-not-checked:step${c.stepIndex}:${c.reason}`);
    else for (const w of c.warnings) warnings.push(`font-check:step${c.stepIndex}:${w}`);
  }
  return { ...receipt, fontCheck: Object.freeze(checks), ...(warnings.length ? { warnings: Object.freeze(warnings) } : {}) };
}

// ---- stored-content verify (GH #76 MODEL 1 DOCX port -- owner decision "A", the owner channel, 2026-10-19;
// docs/UNCERTAIN-READBACK-DESIGN.md) -----------------------------------------------------------------------

/**
 * expectedParagraphsFromSteps(task) -> { targets: [{text, bold?}, ...], notProven: [...] }. The docx mirror of
 * write-tools.cjs's `expectedCellsFromSteps`: the ONE comparable intent today is `rewrite_paragraph`
 * (DOCX_WRITE_ALLOWLIST) -- its own requested post-state is `{text: step.text}`, plus `bold` when the caller
 * named it in `expectedPreservation` (the ONE field `stored-content.cjs`'s comparator covers, per decision doc
 * section 4; every OTHER `expectedPreservation` key is simply not comparable here and is never claimed to be).
 * Any OTHER intent is named in `notProven`, never guessed at -- unreachable today while DOCX_WRITE_ALLOWLIST
 * holds only rewrite_paragraph, the SAME "unreachable, guarded anyway" discipline this file already uses for
 * DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS.
 */
function expectedParagraphsFromSteps(task) {
  const targets = []; const notProven = [];
  for (const step of (task && task.steps) || []) {
    if (step.intent !== 'rewrite_paragraph') { notProven.push(`${step.intent}-verify-not-implemented`); continue; }
    targets.push({ text: step.text, ...(step.expectedPreservation && step.expectedPreservation.bold !== undefined ? { bold: step.expectedPreservation.bold } : {}) });
  }
  return { targets, notProven };
}

/**
 * GH #422 v3: `tocMayBeStale` / `remedy` receipt augmentation (owner acceptance, verbatim: "the TOC
 * is never silently left stale"). Additive, the SAME pattern `applyStoredContentVerify` (write-
 * tools.cjs) already uses to merge onto an already-built `mapExecutionResult()` receipt -- this is
 * a DOCX-only concern (XLSX has no TOC concept), so it lives here, never in the shared
 * write-tools.cjs the two formats' receipts are otherwise built from.
 *
 * Two pieces of evidence, both already carried by `final` (the raw `withSession()` return, read
 * BEFORE `mapExecutionResult()`'s own curated projection drops everything it does not name):
 *   - whether ANY applied rewrite_paragraph/delete_paragraph step's own L1 verifyPrimitive evidence
 *     names its resolved target's kind as 'heading' (text.cjs / paragraph.cjs's own targetKind,
 *     added alongside this feature -- classify()'s evidence is NOT this source: the executor
 *     discards it once dispatch succeeds, keeping only the L1 verifier's own evidence instead).
 *   - the document's own post-task TOC identifiability, from the NAMED
 *     'toc-identifiability-after-task' wholeTaskVerification check (docxAdapter's own
 *     verifyWholeTask, GH #422 v3) -- read by NAME, never by assuming it is the only/first check.
 *
 * THREE outcomes, never a fourth: no heading-level write at all -> the field is OMITTED (nothing
 * to report, not "confirmed not stale" -- a document that already had a stale TOC before this task
 * ran is not this task's concern); a heading write + an identifiable TOC -> tocMayBeStale: true,
 * remedy: 'update_table_of_contents'; a heading write + a TOC that could not be confirmed ->
 * tocMayBeStale: null (unconfirmed, never guessed into false), no remedy (there is nothing named
 * to recommend running against an unidentified TOC).
 */
/**
 * GH #483 U4 (part 3): counts genuinely-ON (`noProofOf() === true`, see noproof-xml.cjs's own
 * ST_OnOff rules) direct-run `w:noProof` marks in the STORED package, read BEFORE this write's own
 * execution starts (the caller passes `fileId`, not a session -- this is a plain broker read,
 * independent of and sequenced before the DS session this task is about to open). Best-effort: `null`
 * on ANY failure (no `corePropertiesSource`, broker read failure, missing/unreadable
 * `word/document.xml`) -- this is a diagnostic pre-check, never a gate, so a failure here must never
 * block or alter the write itself. `'unrecognized-val'` runs are NOT counted (a genuinely ambiguous
 * ST_OnOff value is a separate, not-yet-named case -- this count is only for marks a save is KNOWN,
 * LIVE-confirmed (U2c, plus the follow-up x2t-only round-trip), to silently drop).
 */
/** GH #485 U2b: the pure counting part of countStoredNoProofMarks, extracted so a caller that
 * already holds the package bytes (countDocxPrewriteCensus, below) never pays a second fetch for
 * it -- no I/O, byte-identical logic to what countStoredNoProofMarks itself ran inline before. */
function noProofMarksInPackageBytes(bytes) {
  const documentXml = extractZipEntry(bytes, 'word/document.xml');
  if (documentXml === null) return null;
  let count = 0;
  for (const p of storedRunsIn(documentXml)) for (const r of p.runs) if (r.noProof === true) count += 1;
  return count;
}

async function countStoredNoProofMarks(corePropertiesSource, fileId) {
  if (!corePropertiesSource) return null;
  try {
    const pkg = await corePropertiesSource.readPackage(fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return null;
    return noProofMarksInPackageBytes(pkg.bytes);
  } catch { return null; }
}

/**
 * GH #483 U4 (part 3): additive-only, the SAME "onto an already-built receipt" discipline as
 * applyTocMayBeStale/applyFreshSessionVerify above -- but UNLIKE applyFreshSessionVerify, this
 * NEVER flips `ok`/`code`: it is a pure signal, because the loss it reports (U2c, plus the
 * follow-up x2t-only round-trip: the document server's converter drops EVERY existing noProof mark
 * on EVERY save, regardless of what this write touched) is not something this task caused or could
 * have avoided -- refusing the write would not prevent the loss (the SAME loss already happens on
 * any other save of this document) and would only block unrelated, legitimate work.
 * `preNoProofCount` is the count MEASURED BEFORE this write's own execution began
 * (`countStoredNoProofMarks`, called once per task, not once per operation -- the cost boundary the
 * card itself named); `null`/`0` adds nothing. Only runs on an already-successful receipt (`ok:
 * true`) -- a write that never reached a save cannot have dropped anything new.
 */
function applyNoProofDroppedWarning(receipt, preNoProofCount) {
  if (!receipt || receipt.ok !== true) return receipt;
  if (!Number.isInteger(preNoProofCount) || preNoProofCount <= 0) return receipt;
  const warnings = Array.isArray(receipt.warnings) ? receipt.warnings.slice() : [];
  warnings.push(`noproof-marks-dropped-on-save:${preNoProofCount}`);
  return { ...receipt, warnings: Object.freeze(warnings) };
}

/**
 * GH #485 U2: counts externally-linked (`TargetMode=
 * "External"`) image relationships in the STORED package, read BEFORE this write's own execution
 * starts -- the SAME pattern `countStoredNoProofMarks` already uses (its own `fileId`-only, plain
 * broker read, sequenced before the DS session opens). Best-effort: `null` on ANY failure (no
 * `corePropertiesSource`, broker read failure, missing/unreadable `word/_rels/document.xml.rels`)
 * -- this is a diagnostic pre-check, never a gate, so a failure here must never block or alter the
 * write itself. A missing rels part is treated as ZERO, never `null`: a document with no
 * relationships at all (no images, no hyperlinks) legitimately has none, the SAME "optional part"
 * reasoning read-tools.cjs's own read_note_numbering branch already gives `word/settings.xml`.
 *
 * GH #485 U2e: widened to EVERY document-text part that can
 * carry an image (`word/document.xml` + every `word/headerN.xml`/`footerN.xml` actually present,
 * via `zipEntryNames`, never assumed), each part's OWN rels file (`partRelsPath` -- the SAME
 * per-part id-namespace reasoning `runLinkedImageLossCheck`'s own U2d header comment already
 * gives). Keeping this scoped to document.xml only, while the LOSS-check (U2d) already covers
 * headers/footers, meant a linked image living ONLY in a header/footer produced census:0 and the
 * loss-check never even ran -- a silent, un-measured loss the review caught.
 */
/** GH #485 U2b/U2e: the pure counting part of countExternalImageRelationships, extracted for the
 * SAME reason as noProofMarksInPackageBytes above -- no I/O, byte-identical per-part logic to
 * runLinkedImageLossCheck's own missing-relationship scan, just counting EXTERNAL rather than
 * missing-internal ones. */
function externalImageRelationshipCountInPackageBytes(bytes) {
  const headerFooterParts = zipEntryNames(bytes).filter(n => /^word\/(header|footer)\d+\.xml$/.test(n)).sort();
  let count = 0;
  for (const partName of ['word/document.xml', ...headerFooterParts]) {
    const relsXml = extractZipEntry(bytes, partRelsPath(partName));
    if (relsXml === null) continue; // this part has no rels at all -- a legitimate "carries no relationship"
    count += imageRelationships(relsXml).filter(rel => rel.external === true).length;
  }
  return count;
}

async function countExternalImageRelationships(corePropertiesSource, fileId) {
  if (!corePropertiesSource) return null;
  try {
    const pkg = await corePropertiesSource.readPackage(fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return null;
    return externalImageRelationshipCountInPackageBytes(pkg.bytes);
  } catch { return null; }
}

/**
 * GH #485 U2: additive-only, the SAME "onto an already-built receipt" discipline as
 * applyNoProofDroppedWarning above -- a pure signal, never flips `ok`/`code` (the CONFIRMED-loss
 * case is `applyLinkedImageLossCheck`, below, which does). `preExternalImageCount` is the count
 * MEASURED BEFORE this write's own execution began (`countExternalImageRelationships`); `null`/`0`
 * adds nothing. Only runs on an already-successful receipt (`ok: true`).
 */
function applyLinkedImageWarning(receipt, preExternalImageCount) {
  if (!receipt || receipt.ok !== true) return receipt;
  if (!Number.isInteger(preExternalImageCount) || preExternalImageCount <= 0) return receipt;
  const warnings = Array.isArray(receipt.warnings) ? receipt.warnings.slice() : [];
  warnings.push(`linked-images-present-before-write:${preExternalImageCount}`);
  return { ...receipt, warnings: Object.freeze(warnings) };
}

/**
 * GH #485 U2, U2d: the DEFINITIVE
 * post-save check for a document that held at least one externally-linked image BEFORE this write
 * (`preExternalImageCount > 0`) -- the DS is KNOWN (GH #485 U1 LIVE) to resolve such a link on open
 * and re-embed it on save; when the link's own target was unreachable the re-embed never happens
 * and the save silently leaves a dangling (now-internal) image relationship behind. UNLIKE
 * `runDocxStoredContentVerify` this needs no DS session at all -- it is a plain, post-close broker
 * package read (the SAME `corePropertiesSource.readPackage` the pre-write census above already
 * uses), so no `gate`/`driver` is involved. Only runs when `preExternalImageCount > 0` (never an
 * unconditional extra fetch on the common "no linked images" case) AND the write actually saved
 * (`r.persistence.state === 'FORCESAVE_CONFIRMED'` -- nothing was saved under a confirmed
 * forceSave otherwise, so there is no new stored version to check).
 *
 * U2d: `lostCount` counts IMAGES (blip occurrences), never distinct relationships -- U2's own LIVE
 * run found the DS collapses several external relationships that share the SAME
 * target URL onto ONE internal relationship on save (three blips ended up sharing one now-dangling
 * rId), so a relationship-count of 1 undercounted the user-visible loss of three images. For EACH
 * document-text part that can carry an image (`word/document.xml` + every `word/headerN.xml` /
 * `word/footerN.xml` actually present in the saved package, discovered via `zipEntryNames` -- never
 * assumed), this reads THAT part's OWN rels file (`partRelsPath`: a header/footer's relationship
 * ids are a SEPARATE namespace from the document's own, ECMA-376 part 1, 9.3 -- a part's blip is
 * only ever resolved against ITS OWN rels), finds that part's internal image relationships whose
 * target is a missing media part, then counts how many of THAT SAME part's own blips
 * (`blipRelationshipIds`) reference one of those missing ids. Summed across every part.
 *
 * Returns `{ status, lostCount, overheadMs, failureReason } | null`:
 *   null        preExternalImageCount is 0/null, or nothing was saved -- NOT_APPLICABLE, no entry
 *   'PRESERVED' no blip, in any scanned part, resolves to a missing media part -- lostCount: 0
 *   'LOST'      at least one does -- named, CERTAIN, never NOT_MEASURED; lostCount > 0
 *   'NOT_MEASURED' the saved package could not be read back at all -- a known-possible loss that
 *               could not be confirmed either way (never silently reported as PASS)
 */
async function runLinkedImageLossCheck({ corePropertiesSource, v, r, preExternalImageCount, now = Date.now }) {
  if (!Number.isInteger(preExternalImageCount) || preExternalImageCount <= 0) return null;
  if (r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now();
  if (!corePropertiesSource) return { status: 'NOT_MEASURED', lostCount: null, overheadMs: now() - t0, failureReason: 'no-broker-package-source' };
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) {
      return { status: 'NOT_MEASURED', lostCount: null, overheadMs: now() - t0, failureReason: (pkg && pkg.detail) || 'package read failed' };
    }
    const documentRelsXml = extractZipEntry(pkg.bytes, 'word/_rels/document.xml.rels');
    if (documentRelsXml === null) {
      // every pre-existing external image relationship vanished along with the WHOLE rels part --
      // as certain a loss as a dangling target: named LOST, never a silent PRESERVED.
      // GH #485 U2e NOTE (named, not fixed here): `preExternalImageCount` can now include
      // header/footer-sourced external images too (countExternalImageRelationships's own widened
      // scope) -- if ONLY word/document.xml.rels vanished while a header/footer's own rels is
      // intact and its images survived, this still reports the FULL preExternalImageCount as
      // lostCount, which over-counts in that specific (degenerate: a whole rels part vanishing)
      // scenario. Left as the existing, coarser fallback rather than widened further here --
      // flagged to the owner rather than decided unilaterally.
      return { status: 'LOST', lostCount: preExternalImageCount, overheadMs: now() - t0, failureReason: null };
    }
    const headerFooterParts = zipEntryNames(pkg.bytes).filter(n => /^word\/(header|footer)\d+\.xml$/.test(n)).sort();
    let lostCount = 0;
    for (const partName of ['word/document.xml', ...headerFooterParts]) {
      const relsXml = partName === 'word/document.xml' ? documentRelsXml : extractZipEntry(pkg.bytes, partRelsPath(partName));
      if (relsXml === null) continue; // this part has no rels at all -- nothing it carries can be missing
      const missingRids = new Set();
      for (const rel of imageRelationships(relsXml)) {
        if (rel.external === true) continue; // still external (preserved as a link) -- not a loss
        const mediaPart = resolveMediaPartName(rel.target);
        if (!mediaPart || !zipEntryExists(pkg.bytes, mediaPart)) missingRids.add(rel.id);
      }
      if (missingRids.size === 0) continue;
      const partXml = extractZipEntry(pkg.bytes, partName) || '';
      for (const rid of blipRelationshipIds(partXml)) if (missingRids.has(rid)) lostCount += 1;
    }
    return lostCount > 0
      ? { status: 'LOST', lostCount, overheadMs: now() - t0, failureReason: null }
      : { status: 'PRESERVED', lostCount: 0, overheadMs: now() - t0, failureReason: null };
  } catch (err) {
    return { status: 'NOT_MEASURED', lostCount: null, overheadMs: now() - t0, failureReason: `zip read threw: ${err.message}` };
  }
}

/** Merges runLinkedImageLossCheck()'s result into an already-built mapExecutionResult() receipt
 * (additive; LOST and NOT_MEASURED both flip `ok`/`code` -- the SAME "a completed-or-unresolvable
 * proof is never reported as success" decision applyStoredContentVerify's own header comment makes
 * for MISMATCH). `llc === null` changes nothing. */
function applyLinkedImageLossCheck(receipt, llc) {
  if (!llc) return receipt;
  const persistence = { ...receipt.persistence, linkedImageLoss: llc };
  if (llc.status === 'LOST') {
    return { ...receipt, ok: false, code: WRITE_ERRORS.LINKED_IMAGE_LOST, reason: `${llc.lostCount} externally-linked image(s) present before this write no longer resolve to a media part in the saved document`, persistence };
  }
  if (llc.status === 'NOT_MEASURED') {
    return { ...receipt, ok: false, code: WRITE_ERRORS.LINKED_IMAGE_LOSS_NOT_MEASURED, reason: `could not confirm whether externally-linked image(s) present before this write survived the save: ${llc.failureReason}`, persistence };
  }
  return { ...receipt, persistence };
}

/**
 * GH #497 U2: merges restoreLinkedImagesAfterWrite()'s result into the receipt (additive; the LINKED_IMAGE_LOST decision stays with runLinkedImageLossCheck, which now reads the package AFTER the restore).
 * `lir === null` changes nothing. RESTORED / NOT_NEEDED / NOT_RESTORED are all NAMED in `persistence.linkedImageRestore`; a restore that did not happen also adds a warning, so it is never silent.
 */
function applyLinkedImageRestore(receipt, lir) {
  if (!lir || !receipt || !receipt.persistence) return receipt;
  const persistence = { ...receipt.persistence, linkedImageRestore: lir };
  const warnings = Array.isArray(receipt.warnings) ? receipt.warnings.slice() : [];
  if (lir.status === 'RESTORED') warnings.push(`linked-images-restored:${lir.restoredImages}`);
  else if (lir.status === 'NOT_RESTORED') warnings.push(`linked-images-not-restored:${lir.code}`);
  return { ...receipt, persistence, warnings: Object.freeze(warnings) };
}

/**
 * GH #444 U3: the engine drops every stored connector binding (a:stCxn / a:endCxn) when it saves -- GH #444 U1 O6 -- so a write on a document holding a bound connector loses it silently.
 * `runConnectorBindingsCheck` reads the BEFORE package (the bytes the pre-write census already fetched -- no extra broker call) and, only when it holds a binding and the write saved, reads the saved
 * package back (one broker read) to OBSERVE whether the bindings are gone. Never a gate: a pure signal named in `preservation.engineSaveLosses`; the binding cannot be restored (a package patch outside the DS
 * architecture is forbidden). A before-package that cannot be read is the NAMED `connector-bindings-unknown`, never a silent skip. Returns null when there is nothing to name or nothing was saved.
 */
async function runConnectorBindingsCheck({ corePropertiesSource, v, r, prePackageBytes }) {
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const pre = prePackageBytes ? connectorBindingsOf(extractZipEntryOrNull(prePackageBytes, 'word/document.xml')) : { ok: false, reason: 'before-package-unreadable' };
  if (pre.ok === true && pre.count === 0) return null;
  if (pre.ok !== true) return engineSaveLossOf(pre, null, null);
  if (!corePropertiesSource) return engineSaveLossOf(pre, null, 'no-broker-package-source');
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return engineSaveLossOf(pre, null, (pkg && pkg.detail) || 'after-package-read-failed');
    return engineSaveLossOf(pre, connectorBindingsOf(extractZipEntryOrNull(pkg.bytes, 'word/document.xml')), null);
  } catch (err) { return engineSaveLossOf(pre, null, `after-package-read-threw: ${err.message}`); }
}

/**
 * GH #453 U2: the post-save STORED verify of every APPLIED format_chart step. The setter's return value proves nothing (GH #453 U1: a setter can land where the reader sees nothing); the SAVED package does. For each applied step the
 * requested parts are re-judged by chart-format.cjs `storedMismatches` against the saved chart's `format` (the GH #454 reader, the chart located by the index the step's own L1 evidence carries), and the WITNESS is judged on the
 * FORMAT of every OTHER chart (before vs after) and the chart count -- the format, not the raw xml: GH #453 U1 S01 measured the other chart's RAW xml changing on the first save while its format stayed identical (an engine re-serialisation).
 * Returns null when there is nothing to verify (no applied format_chart step, or nothing was saved); else { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', checked, mismatches, witness, overheadMs, failureReason }.
 */
async function runChartFormatStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || !CHART_STORED_FAMILIES[st.intent]) return;
    const planned = CHART_STORED_FAMILIES[st.intent].plan(st, i); if (!planned.ok) return;
    const id = planned.operation.id; const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED');
    if (e) applied.push({ op: planned.operation, chartIndex: e.evidence && e.evidence.evidence && Number.isInteger(e.evidence.evidence.chartIndex) ? e.evidence.evidence.chartIndex : null });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.op.id), intents: [...new Set(applied.map(a => a.op.intent))], mismatches: [], witness: null, overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const after = storedChartFormats(pkg.bytes);
    if (!Array.isArray(after.charts)) return out('NOT_MEASURED', { failureReason: after.gap || 'saved-chart-formats-unreadable' });
    const before = prePackageBytes ? storedChartFormats(prePackageBytes) : null;
    const mismatches = []; const targets = new Set();
    for (const a of applied) {
      const f = a.chartIndex === null ? null : after.charts[a.chartIndex];
      if (!f || typeof f !== 'object') return out('NOT_MEASURED', { failureReason: `chart-${a.chartIndex}-not-located-in-the-saved-package` });
      targets.add(a.chartIndex);
      for (const m of CHART_STORED_FAMILIES[a.op.intent].storedMismatches(a.op, f)) mismatches.push({ op: a.op.id, ...m });
    }
    let witness = { checked: false, reason: 'no-before-package' };
    if (before && Array.isArray(before.charts)) {
      const moved = []; const sameCount = before.charts.length === after.charts.length;
      if (sameCount) after.charts.forEach((f, i) => { if (!targets.has(i) && JSON.stringify(f) !== JSON.stringify(before.charts[i])) moved.push(i); });
      witness = { checked: true, chartCountSame: sameCount, otherChartsFormatMoved: moved };
    }
    const witnessBroken = witness.checked === true && (witness.chartCountSame !== true || witness.otherChartsFormatMoved.length > 0);
    return out(mismatches.length === 0 && !witnessBroken ? 'VERIFIED' : 'MISMATCH', { mismatches, witness });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `chart-format verify threw: ${err.message}` });
  }
}

/**
 * GH #445 U3: the post-save STORED verify of every APPLIED group_drawings / ungroup_drawing step. Neither the setter's return value nor the live rows prove the grouping landed (GH #445 U2: the group takes the GRAPHIC-OBJECT
 * name, not the docPr); the SAVED package does, through the GH #446 groups reader: group_drawings -> exactly ONE new group with exactly the requested members, their names (the stored docPr names carried by SetName, N3)
 * and their page rectangles unchanged (EMU tolerance, named); ungroup_drawing -> the target group (by its docPr id) is gone, the nested groups that remain are NAMED. Returns null when nothing applies.
 */
async function runDrawingGroupStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || (st.intent !== 'group_drawings' && st.intent !== 'ungroup_drawing')) return;
    const planned = drawingGroupFamily.plan(st, i); if (!planned.ok) return;
    const id = planned.operation.id; const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED');
    if (e) applied.push({ op: planned.operation, evidence: (e.evidence && e.evidence.evidence) || {} });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.op.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const docXml = bytes => extractZipEntryOrNull(bytes, 'word/document.xml');
    const groupsOf = bytes => { const x = docXml(bytes); return x === null ? null : storedGroups(x).groups; };
    const before = groupsOf(prePackageBytes); const after = groupsOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-groups-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-group-steps-in-one-task (a group intent must be the first applied step of its task)' });
    const a = applied[0]; const ev = a.evidence;
    const res = drawingGroupFamily.storedGroupVerify(a.op, before, after, { names: ev.memberNames, rects: ev.memberRects, groupDocPrId: ev.groupDocPrId, groupSignature: ev.groupSignature, afterGroupAnchors: drawingGroupFamily.groupAnchorOffsets(after, storedAnchorNames(docXml(pkg.bytes))) });
    // the family's OWN reason travels on the top level (it used to stay only in `detail`, so the receipt said `null`): a swallowed cause is a defect
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `drawing-group verify threw: ${err.message}` });
  }
}

/**
 * GH #455 U2: the post-save STORED verify of every APPLIED insert_page_break step. The live view cannot see a run-level break, so the SAVED package decides: the anchor paragraph gained EXACTLY one page break,
 * it ends the paragraph, and no other paragraph's break count moved (page-break-insert.cjs storedPageBreakVerify, over the page-break-xml.cjs reader, run on the package BEFORE the write and the saved one).
 * Returns null when nothing applies.
 */
async function runPageBreakStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'insert_page_break') return;
    const planned = pageBreakFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const parasOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : storedPageBreaks(x).paragraphs; };
    const before = parasOf(prePackageBytes); const after = parasOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-page-breaks-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-page-break-steps-in-one-task (a page-break intent must be the only applied page-break step of its task)' });
    const res = pageBreakFamily.storedPageBreakVerify(applied[0], before, after);
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `page-break verify threw: ${err.message}` });
  }
}

/** merges runPageBreakStoredVerify()'s result into the receipt (`persistence.pageBreakStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyPageBreakStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), pageBreakStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.PAGE_BREAK_NOT_STORED, reason: `the saved package does not hold the requested page break: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.PAGE_BREAK_VERIFY_NOT_MEASURED, reason: `could not confirm the page break from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #455 U2b: the post-save STORED verify of every APPLIED set_page_setup step that asked for a `type`. The addressed section's own `<w:type>` is read from the SAVED package (section-type-xml.cjs, document
 * order: the n-th sectPr is the n-th section) and compared with the package BEFORE the write: exactly the requested section holds the requested type, every other section keeps its own, the count did not move
 * (page-setup.cjs storedSectionTypeVerify). Returns null when nothing applies.
 */
async function runSectionTypeStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || st.type === undefined) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const typesOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = storedSectionTypes(typeof x === 'string' ? x : x.toString('utf8')); return t.sections ? t.sections.map(q => q.type) : null; };
    const before = typesOf(prePackageBytes); const after = typesOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-section-types-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-section-type-steps-in-one-task (a set_page_setup type request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionTypeVerify(applied[0], before, after);
    // GH #466 U1-G0: the STORED value of the addressed section (the receipt's readback) -- only when the saved package has that section
    const storedType = after[applied[0].sectionIndex] !== undefined ? { stored: { type: after[applied[0].sectionIndex] } } : {};
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...storedType });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `section-type verify threw: ${err.message}` });
  }
}

/** merges runSectionTypeStoredVerify()'s result into the receipt (`persistence.sectionTypeStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applySectionTypeStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionTypeStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_TYPE_NOT_STORED, reason: `the saved package does not hold the requested section break type: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_TYPE_VERIFY_NOT_MEASURED, reason: `could not confirm the section break type from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #464 U1c-b: the post-save STORED verify of every APPLIED set_page_setup step that asked for a `headerDistance` / `footerDistance` -- the SAME shape as runSectionTypeStoredVerify above: the saved package's `<w:pgMar>` header / footer (section-distance-xml.cjs, document order)
 * before vs after the write; the addressed section holds exactly the requested value(s), every other distance and the count unchanged (page-setup.cjs storedSectionDistanceVerify). Returns null when nothing applies.
 */
async function runSectionDistanceStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || (st.headerDistance === undefined && st.footerDistance === undefined)) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const distOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = storedSectionDistances(typeof x === 'string' ? x : x.toString('utf8')); return t.sections || null; };
    const before = distOf(prePackageBytes); const after = distOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-section-distances-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-section-distance-steps-in-one-task (a set_page_setup distance request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionDistanceVerify(applied[0], before, after);
    // GH #466 U1-G0: the STORED distance(s) of the addressed section the step asked for (the receipt's readback)
    const sec = after[applied[0].sectionIndex];
    const storedDist = sec ? { stored: Object.fromEntries(['headerDistance', 'footerDistance'].filter(f => applied[0].fields[f] !== undefined).map(f => [f, sec[f]])) } : {};
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...storedDist });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `section-distance verify threw: ${err.message}` });
  }
}

/** merges runSectionDistanceStoredVerify()'s result into the receipt (`persistence.sectionDistanceStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applySectionDistanceStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionDistanceStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_DISTANCE_NOT_STORED, reason: `the saved package does not hold the requested header / footer distance: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_DISTANCE_VERIFY_NOT_MEASURED, reason: `could not confirm the header / footer distance from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G1: the post-save STORED verify of every APPLIED set_page_setup step that asked for an arbitrary `size` ({ widthTwips, heightTwips }) -- the SAME shape as runSectionDistanceStoredVerify above: the saved package's `<w:pgSz>` / `<w:pgMar>`
 * (section-size-xml.cjs, document order) before vs after the write, judged by VALUE; the addressed section holds the requested w / h and the orientation the ratio implies, margins and every other section unchanged (page-setup.cjs storedSectionSizeVerify).
 * `stored` = the addressed section's own stored size (the receipt's readback: { size: { widthTwips, heightTwips, orientation } }). Returns null when nothing applies.
 */
async function runSectionSizeStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || !st.size || st.size.widthTwips === undefined) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const sizesOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = storedSectionSizes(typeof x === 'string' ? x : x.toString('utf8')); return t.sections || null; };
    const before = sizesOf(prePackageBytes); const after = sizesOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-section-sizes-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-section-size-steps-in-one-task (a set_page_setup size request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionSizeVerify(applied[0], before, after);
    const sec = after[applied[0].sectionIndex];
    const storedSize = sec ? { stored: { size: { widthTwips: sec.widthTwips, heightTwips: sec.heightTwips, orientation: sec.orientation } } } : {};
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...storedSize });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `section-size verify threw: ${err.message}` });
  }
}

/** merges runSectionSizeStoredVerify()'s result into the receipt (`persistence.sectionSizeStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applySectionSizeStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionSizeStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_SIZE_NOT_STORED, reason: `the saved package does not hold the requested page size: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_SIZE_VERIFY_NOT_MEASURED, reason: `could not confirm the page size from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G12: the post-save STORED verify of every APPLIED set_page_setup step that asked for `columns` -- the SAME shape as runSectionSizeStoredVerify above: the saved package's <w:cols> (section-cols-xml.cjs) and page size /
 * margins of every section, before vs after the write, by VALUE (pageSetupFamily.storedSectionColumnsVerify). An UNEQUAL request ({ widths, spaces }) gets a verdict (the stored widths and gaps); an EQUAL one ({ count, space }) is not judged
 * (no behaviour change for its callers) but a stale-<w:col>-children warning is recorded on `persistence.sectionColumnsStored.warnings` -- the receipt stays ok. `stored` = the requested layout as read back (the receipt readback).
 */
async function runSectionColumnsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || !st.columns) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], warnings: [], overheadMs: now() - t0, failureReason: null, ...extra });
  const equalOnly = applied.every(o => !o.fields.columns.widths);
  // an equal request has no verdict to lose: a missing source / package there is NOT a failure of the write (today's behaviour), only the warning is unmeasured
  if (!corePropertiesSource) return equalOnly ? null : out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return equalOnly ? null : out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return equalOnly ? null : out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const stateOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = typeof x === 'string' ? x : x.toString('utf8'); const c = storedSectionColumns(t).sections; const z = storedSectionSizes(t).sections; return c && z ? { cols: c, sizes: z } : null; };
    const before = stateOf(prePackageBytes); const after = stateOf(pkg.bytes);
    if (!before || !after) return equalOnly ? null : out('NOT_MEASURED', { failureReason: 'stored-section-columns-unreadable' });
    if (applied.length > 1) return equalOnly ? null : out('NOT_MEASURED', { failureReason: 'several-columns-steps-in-one-task (a set_page_setup columns request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionColumnsVerify(applied[0], before, after);
    return out(res.status, { mismatches: res.mismatches || [], warnings: res.warnings || [], failureReason: res.failureReason || null, detail: res, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return equalOnly ? null : out('NOT_MEASURED', { failureReason: `section-columns verify threw: ${err.message}` });
  }
}

/** merges runSectionColumnsStoredVerify()'s result into the receipt (`persistence.sectionColumnsStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`; a warning never does). null changes nothing. */
function applySectionColumnsStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionColumnsStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_COLUMNS_NOT_STORED, reason: `the saved package does not hold the requested column layout: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_COLUMNS_VERIFY_NOT_MEASURED, reason: `could not confirm the column layout from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G7 / U1-G8: the post-save STORED verify of every APPLIED format_table step that asked for an `alignment` / `cellSpacingTwips`, every APPLIED format_table_cell step that asked for a `verticalAlign` and (GH #466 U1-G8) every APPLIED set_table_dimensions step that asked for `rowFlags` -- the SAME shape as
 * runSectionSizeStoredVerify above: the saved package's top-level tables (table-props-stored-xml.cjs) before vs after the write, judged by VALUE; the target table / cell holds EXACTLY the request, every other stored table property and cell text
 * is unchanged (families/table-props-stored.cjs storedTablePropsVerify). `stored` = the target's own stored values (the receipt's readback). Returns null when nothing applies.
 */
async function runTablePropsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st) return;
    const asked = st.intent === 'format_table' ? (st.alignment !== undefined || st.cellSpacingTwips !== undefined) : (st.intent === 'set_table_dimensions' ? st.rowFlags !== undefined : (st.intent === 'format_table_cell' && st.verticalAlign !== undefined));
    if (!asked) return;
    const planned = (st.intent === 'format_table' ? tableFormatFamily : st.intent === 'set_table_dimensions' ? tableDimensionsFamily : tableCellFormatFamily).plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const tablesOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; return storedTableProps(typeof x === 'string' ? x : x.toString('utf8')).tables || null; };
    const before = tablesOf(prePackageBytes); const after = tablesOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-tables-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-table-property-steps-in-one-task (a stored-only table property request must be the only applied one of its task)' });
    const res = storedTablePropsVerify(applied[0], before, after);
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `table-properties verify threw: ${err.message}` });
  }
}

/** merges runTablePropsStoredVerify()'s result into the receipt (`persistence.tablePropsStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyTablePropsStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), tablePropsStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.TABLE_PROPS_NOT_STORED, reason: `the saved package does not hold the requested table property: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.TABLE_PROPS_VERIFY_NOT_MEASURED, reason: `could not confirm the table property from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G6 / U1-G11: the post-save STORED verify of every APPLIED format_table_cell_text / edit_header / edit_footer step that asked for a format_text PARAGRAPH field (spaceBefore, spaceAfter, lineSpacing | lineSpacingRule + lineHeight,
 * indentLeft, indentRight, indentFirstLine) -- the SAME shape as runTablePropsStoredVerify above: the saved package's w:pPr values of the target paragraph(s) before vs after the write, by VALUE (families/paragraph-props-stored.cjs); the cell
 * from document.xml's top-level tables, the header / footer from the part the section's sectPr names (hf-paragraphs-stored-xml.cjs, by ROLE -- the engine may rename a part). `stored` = the requested fields as read back (the receipt readback).
 */
async function runParagraphPropsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (st && (st.intent === 'modify_style' || st.intent === 'define_style')) { // GH #466 U1-G10: a style's line spacing -- judged on the SAVED styles.xml
      if (!st.paragraph || typeof st.paragraph !== 'object' || !styleDefinitionFamily.LINE_KEYS.some(k => st.paragraph[k] !== undefined)) return;
      const planned = styleDefinitionFamily.plan(st, i); if (!planned.ok) return;
      const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
      if (e) applied.push(planned.operation);
      return;
    }
    if (!st || !['format_table_cell_text', 'edit_header', 'edit_footer'].includes(st.intent) || !st.format || typeof st.format !== 'object') return;
    if (!paragraphPropsFamily.pickKeys(st.format).length) return;
    const planned = (st.intent === 'format_table_cell_text' ? tableCellTextFormatFamily : headerFooterFamily).plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-paragraph-property-steps-in-one-task (a stored paragraph-field request must be the only applied one of its task)' });
    const text = (bytes, name) => { const x = extractZipEntryOrNull(bytes, name); return x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); };
    const op = applied[0]; let res;
    if (op.intent === 'modify_style' || op.intent === 'define_style') {
      const stylesOf = bytes => storedStyles(text(bytes, 'word/styles.xml'));
      res = paragraphPropsFamily.storedStyleParagraphVerify(op, stylesOf(prePackageBytes), stylesOf(pkg.bytes));
    } else if (op.intent === 'format_table_cell_text') {
      const tablesOf = bytes => { const x = text(bytes, 'word/document.xml'); return x === null ? null : storedTableProps(x).tables || null; };
      res = paragraphPropsFamily.storedCellParagraphVerify(op, tablesOf(prePackageBytes), tablesOf(pkg.bytes));
    } else {
      const partsOf = bytes => { const d = text(bytes, 'word/document.xml'); const rels = text(bytes, 'word/_rels/document.xml.rels'); return d === null ? null : storedHfParagraphs(d, rels === null ? undefined : rels, name => text(bytes, name)); };
      res = paragraphPropsFamily.storedHeaderFooterParagraphVerify(op, partsOf(prePackageBytes), partsOf(pkg.bytes));
    }
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `paragraph-properties verify threw: ${err.message}` });
  }
}

/** merges runParagraphPropsStoredVerify()'s result into the receipt (`persistence.paragraphPropsStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyParagraphPropsStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), paragraphPropsStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.PARAGRAPH_PROPS_NOT_STORED, reason: `the saved package does not hold the requested paragraph properties: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.PARAGRAPH_PROPS_VERIFY_NOT_MEASURED, reason: `could not confirm the paragraph properties from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #424 U1d: the post-save STORED verify of every APPLIED set_page_setup step that asked for a `startPageNumber` -- the SAME shape as runSectionDistanceStoredVerify above: the saved package's `<w:pgNumType>` start / fmt / chapStyle (section-pgnum-xml.cjs, document order) before vs after the write;
 * the addressed section holds exactly the requested start, everything else and the count unchanged (page-setup.cjs storedSectionStartVerify). Returns null when nothing applies.
 */
async function runSectionStartStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || st.startPageNumber === undefined) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const numsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = storedSectionPageNumbers(typeof x === 'string' ? x : x.toString('utf8')); return t.sections || null; };
    const before = numsOf(prePackageBytes); const after = numsOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-section-page-numbers-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-start-page-number-steps-in-one-task (a set_page_setup startPageNumber request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionStartVerify(applied[0], before, after);
    // GH #466 U1-G0: the STORED start of the addressed section (the receipt's readback)
    const storedStart = after[applied[0].sectionIndex] ? { stored: { startPageNumber: after[applied[0].sectionIndex].start } } : {};
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...storedStart });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `section-start verify threw: ${err.message}` });
  }
}

/** merges runSectionStartStoredVerify()'s result into the receipt (`persistence.sectionStartStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applySectionStartStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionStartStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_START_NOT_STORED, reason: `the saved package does not hold the requested page-number start: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.SECTION_START_VERIFY_NOT_MEASURED, reason: `could not confirm the page-number start from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #424 WRITE: the post-save STORED verify of every APPLIED set_page_setup step that asked for a `pageNumbering` -- the SAME shape as runSectionStartStoredVerify above, since it reads the SAME <w:pgNumType>
 * element: the saved package's start / fmt / chapStyle (section-pgnum-xml.cjs, document order) before vs after the write; the addressed section holds exactly the requested format and/or a cleared start
 * (page-setup.cjs storedSectionPageNumberingVerify). This is the ONLY proof this capability has -- the Bridge write itself has no live readback (build-rev14.py's own design). Returns null when nothing applies.
 */
async function runSectionPageNumberingStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_page_setup' || st.pageNumbering === undefined) return;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return;
    const e = entries.find(x => x && x.operationId === planned.operation.id && x.status === 'APPLIED');
    if (e) applied.push(planned.operation);
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(o => o.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const numsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); if (x === null) return null; const t = storedSectionPageNumbers(typeof x === 'string' ? x : x.toString('utf8')); return t.sections || null; };
    const before = numsOf(prePackageBytes); const after = numsOf(pkg.bytes);
    if (!Array.isArray(before) || !Array.isArray(after)) return out('NOT_MEASURED', { failureReason: 'stored-section-page-numbers-unreadable' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-pageNumbering-steps-in-one-task (a set_page_setup pageNumbering request must be the only applied one of its task)' });
    const res = pageSetupFamily.storedSectionPageNumberingVerify(applied[0], before, after);
    const storedPn = after[applied[0].sectionIndex] ? { stored: { format: after[applied[0].sectionIndex].format, start: after[applied[0].sectionIndex].start } } : {};
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, detail: res, ...storedPn });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `section-pageNumbering verify threw: ${err.message}` });
  }
}

/** merges runSectionPageNumberingStoredVerify()'s result into the receipt (`persistence.sectionPageNumberingStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applySectionPageNumberingStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), sectionPageNumberingStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (pv.failureReason) bits.push(pv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.PAGE_NUMBERING_NOT_STORED, reason: `the saved package does not hold the requested page numbering: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.PAGE_NUMBERING_VERIFY_NOT_MEASURED, reason: `could not confirm the page numbering from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G5: the post-save STORED verify of every APPLIED set_image_wrap_distances / set_shape_wrap_distances step. The live image row rounds the distances by one EMU and the shape row has none, so the
 * saved package's <wp:anchor> list (word/document.xml, document order) before vs after the write is the proof (wrap-distance-xml.cjs storedWrapDistanceVerify): the target anchor -- found by the live extent the
 * step's own L1 evidence carried -- holds the four requested distances, every OTHER anchor and every other attribute of the target are byte-identical, the anchor count did not move. Returns null when nothing applies.
 */
async function runWrapDistancesStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const l1s = (final && final.execution && final.execution.primitiveVerification) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || (st.intent !== 'set_image_wrap_distances' && st.intent !== 'set_shape_wrap_distances')) return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    const l1 = l1s.find(x => x && x.evidence && x.evidence.operationId === id);
    const fam = (l1 && l1.evidence && l1.evidence.evidence) || {};
    applied.push({ id, distances: st.distances, extent: { widthEmu: fam.widthEmu, heightEmu: fam.heightEmu } });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-wrap-distance-steps-in-one-task (a wrap-distances request must be the only applied one of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const anchorsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : storedWrapAnchors(typeof x === 'string' ? x : x.toString('utf8')); };
    const res = storedWrapDistanceVerify(applied[0].distances, applied[0].extent, anchorsOf(prePackageBytes), anchorsOf(pkg.bytes));
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `wrap-distances verify threw: ${err.message}` });
  }
}

/** merges runWrapDistancesStoredVerify()'s result into the receipt (`persistence.wrapDistancesStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyWrapDistancesStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), wrapDistancesStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.WRAP_DISTANCES_NOT_STORED, reason: `the saved package does not hold the requested wrap distances: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.WRAP_DISTANCES_VERIFY_NOT_MEASURED, reason: `could not confirm the wrap distances from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G4: the post-save STORED verify of an APPLIED set_group_position step -- the SAME shape as runChartPositionStoredVerify above, but the target is found by its document-order drawing index, resolved from the BEFORE package by the
 * stored chain walk (a group has no live row to carry an extent). The saved package's drawing list before vs after: the target group holds the requested wrap / position / size, every OTHER drawing and every body text is unchanged
 * by value, the drawing count did not move; the members' own extents are RECORDED (stored.memberExtents), never judged. Returns null when nothing applies.
 */
async function runGroupPositionStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_group_position') return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    const planned = groupPositionFamily.plan(st, i); if (!planned.ok) return;
    const op = planned.operation;
    applied.push({ id, anchor: String(op.selector.afterParagraph).replace(/\s+/g, ' ').trim(), ordinal: op.selector.ordinal, req: { ...(op.wrap !== undefined ? { wrap: op.wrap } : {}), ...(op.horizontal ? { horizontal: op.horizontal } : {}), ...(op.vertical ? { vertical: op.vertical } : {}), ...(op.size ? { size: op.size } : {}) } });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-group-position-steps-in-one-task (a group-position request must be the only applied one of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const textOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); };
    const beforeXml = textOf(prePackageBytes); const afterXml = textOf(pkg.bytes);
    if (beforeXml === null || afterXml === null) return out('NOT_MEASURED', { failureReason: 'stored-drawings-unreadable' });
    const walk = storedDrawingChain(beforeXml, applied[0].anchor, applied[0].ordinal, 'group');
    if (walk.ok !== true) return out('NOT_MEASURED', { failureReason: `before-package-group-target-${walk.ok === null ? 'unreadable' : walk.reason}` });
    const res = storedGroupPositionVerify(applied[0].req, walk.drawingIndex, storedGroupDrawings(beforeXml), storedGroupDrawings(afterXml));
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `group-position verify threw: ${err.message}` });
  }
}

/** merges runGroupPositionStoredVerify()'s result into the receipt (`persistence.groupPositionStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyGroupPositionStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), groupPositionStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.GROUP_POSITION_NOT_STORED, reason: `the saved package does not hold the requested group wrap / position / size: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.GROUP_POSITION_VERIFY_NOT_MEASURED, reason: `could not confirm the group wrap / position / size from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
/**
 * GH #466 U1-G3: the post-save STORED verify of an APPLIED set_chart_position step. The live chart row carries no placement, so the saved package's drawing list (word/document.xml, document order) before vs after
 * the write is the proof (chart-position-xml.cjs storedChartPositionVerify): the target chart -- found by the live extent the step's own L1 evidence carried -- holds the requested wrap / position (an implied wrap
 * included), every OTHER drawing and every body text is unchanged by value, the drawing count did not move. Returns null when nothing applies.
 */
async function runChartPositionStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const l1s = (final && final.execution && final.execution.primitiveVerification) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_chart_position') return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    const l1 = l1s.find(x => x && x.evidence && x.evidence.operationId === id);
    const fam = (l1 && l1.evidence && l1.evidence.evidence) || {};
    applied.push({ id, req: { ...(st.wrap !== undefined ? { wrap: st.wrap } : {}), ...(st.horizontal !== undefined ? { horizontal: st.horizontal } : {}), ...(st.vertical !== undefined ? { vertical: st.vertical } : {}) }, extent: { widthEmu: fam.widthEmu, heightEmu: fam.heightEmu } });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-chart-position-steps-in-one-task (a chart-position request must be the only applied one of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const drawingsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : storedChartDrawings(typeof x === 'string' ? x : x.toString('utf8')); };
    const res = storedChartPositionVerify(applied[0].req, applied[0].extent, drawingsOf(prePackageBytes), drawingsOf(pkg.bytes));
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `chart-position verify threw: ${err.message}` });
  }
}

/** merges runChartPositionStoredVerify()'s result into the receipt (`persistence.chartPositionStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyChartPositionStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), chartPositionStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.CHART_POSITION_NOT_STORED, reason: `the saved package does not hold the requested chart wrap / position: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.CHART_POSITION_VERIFY_NOT_MEASURED, reason: `could not confirm the chart wrap / position from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #466 U1-G9: the post-save STORED verify of an APPLIED part-addressed set_image_size / set_image_position step (selector.part given). The addressed part is mapped from the SAVED package (the section's own
 * header / footer reference of that kind via word/_rels/document.xml.rels; body = word/document.xml); the proof (image-part-xml.cjs storedImagePartVerify): ONLY that part changed between the package read before the
 * write and the saved one, and its image of the target extent holds the requested size / position. A step without selector.part is not judged here. Returns null when nothing applies.
 */
async function runImagePartStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const l1s = (final && final.execution && final.execution.primitiveVerification) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || (st.intent !== 'set_image_size' && st.intent !== 'set_image_position') || !st.selector || st.selector.part === undefined) return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    const l1 = l1s.find(x => x && x.evidence && x.evidence.operationId === id);
    const fam = (l1 && l1.evidence && l1.evidence.evidence) || {};
    applied.push({ id, step: st, extent: { widthEmu: fam.widthEmu, heightEmu: fam.heightEmu } });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-part-addressed-image-steps-in-one-task (a part-addressed image step must be the only applied one of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const text = (bytes, name) => { const x = extractZipEntryOrNull(bytes, name); return x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); };
    const partsOf = bytes => { const o = {}; for (const n of zipEntryNames(bytes)) if (/^word\/(document|header\d+|footer\d+)\.xml$/.test(n)) { const x = text(bytes, n); if (x !== null) o[n] = x; } return o; };
    const afterParts = partsOf(pkg.bytes); const beforeParts = partsOf(prePackageBytes);
    const a = applied[0]; const sc = a.step.selector;
    const kind = sc.kind === undefined ? 'default' : sc.kind;
    const mapped = partNameOf(afterParts['word/document.xml'], text(pkg.bytes, 'word/_rels/document.xml.rels'), sc.part, sc.section, kind);
    const size = a.step.intent === 'set_image_size';
    const job = { partName: mapped.name, partReason: mapped.reason, what: size ? 'size' : 'position',
      target: size ? { widthEmu: a.step.widthEmu, heightEmu: a.step.heightEmu } : a.extent,
      want: size ? null : a.step.position || { hRel: a.step.horizontal && a.step.horizontal.relativeTo, hAlign: a.step.horizontal && a.step.horizontal.align, hOffsetEmu: a.step.horizontal && a.step.horizontal.offsetEmu, vRel: a.step.vertical && a.step.vertical.relativeTo, vAlign: a.step.vertical && a.step.vertical.align, vOffsetEmu: a.step.vertical && a.step.vertical.offsetEmu } };
    const res = storedImagePartVerify(job, partCensus(beforeParts), partCensus(afterParts));
    return out(res.status, { part: job.partName || null, mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `image-part verify threw: ${err.message}` });
  }
}

/** merges runImagePartStoredVerify()'s result into the receipt (`persistence.imagePartStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyImagePartStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), imagePartStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.IMAGE_PART_NOT_STORED, reason: `the saved package does not show the image change only in the addressed part: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.IMAGE_PART_VERIFY_NOT_MEASURED, reason: `could not confirm the part-addressed image change from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #443 U2b: the post-save STORED verify of an APPLIED set_shape_line headEnd/tailEnd step --
 * the SAME `runXxxStoredVerify` shape as `runWrapDistancesStoredVerify` above, but keyed by the
 * step's own `selector.afterParagraph` (line-ends-xml.cjs's storedLineRowsByAnchor) rather than an
 * extent match, since the text-anchor addressing is exactly what shape-edit.cjs's own chain-walk
 * already resolves the target by. Review finding (LIVE, the rev12 candidate): the Bridge /12
 * handler's own readback-mismatch re-reads the RUNNING SESSION's spPr.ln right after setLn(),
 * which is engine in-memory state -- a request field never reaching the handler (the review's
 * width/length vs w/len mismatch) still passes it trivially, because both sides of that
 * comparison derive from the SAME (wrongly-defaulted) request. Only the SAVED package proves what
 * Document.Save() actually wrote.
 */
async function runLineEndsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_shape_line' || (st.headEnd === undefined && st.tailEnd === undefined)) return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    applied.push({ id, afterParagraph: st.selector && st.selector.afterParagraph, headEnd: st.headEnd, tailEnd: st.tailEnd });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-line-ends-steps-in-one-task (a headEnd/tailEnd request must be the only applied set_shape_line step of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const rowsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : storedLineRowsByAnchor(typeof x === 'string' ? x : x.toString('utf8')); };
    const before = rowsOf(prePackageBytes); const after = rowsOf(pkg.bytes);
    const a = applied[0];
    if (!a.afterParagraph) return out('NOT_MEASURED', { failureReason: 'target-anchor-unknown' });
    const res = storedLineEndsVerify({ afterParagraph: a.afterParagraph, ...(a.headEnd !== undefined ? { headEnd: a.headEnd } : {}), ...(a.tailEnd !== undefined ? { tailEnd: a.tailEnd } : {}) }, before, after);
    // readback only reports the end(s) THIS step actually requested (docx-readback.cjs's own
    // discipline: "the value the document holds NOW for the field(s) the step set") -- the
    // verify's `stored` always carries both for the untouched-end mismatch check above, so it is
    // filtered here, never left to leak the other, unrequested end into the receipt.
    const stored = res.stored ? Object.fromEntries(Object.entries(res.stored).filter(([k]) => (k === 'headEnd' ? a.headEnd !== undefined : a.tailEnd !== undefined))) : null;
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(stored && Object.keys(stored).length ? { stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `line-ends verify threw: ${err.message}` });
  }
}

/** merges runLineEndsStoredVerify()'s result into the receipt (`persistence.lineEndsStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyLineEndsStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), lineEndsStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.LINE_ENDS_NOT_STORED, reason: `the saved package does not hold the requested line end(s): ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.LINE_ENDS_VERIFY_NOT_MEASURED, reason: `could not confirm the line end(s) from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #441 U-AF2: the post-save STORED verify of an APPLIED
 * set_textbox_layout autofit step -- the SAME `runXxxStoredVerify` shape as
 * `runLineEndsStoredVerify` above, keyed by the step's own `selector.afterParagraph`/`ordinal`
 * (textbox-stored-xml.cjs's storedTextboxAutofitByAnchor) rather than an extent match. Autofit
 * has NO in-session live read at all (shape-edit.cjs's own layoutMatches never considers it, by
 * design), so this is the ONLY place the write is actually judged -- fontScale/lnSpcReduction
 * (shrinkText's own engine-computed sub-fields) are RECORDED in `stored`, never compared.
 */
async function runTextboxAutofitStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_textbox_layout' || st.autofit === undefined) return;
    const id = st.id || `s${i}`;
    const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED'); if (!e) return;
    applied.push({ id, afterParagraph: st.selector && st.selector.afterParagraph, ordinal: (st.selector && st.selector.ordinal) || 1, autofit: st.autofit });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.id), mismatches: [], overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  if (!prePackageBytes) return out('NOT_MEASURED', { failureReason: 'no-before-package' });
  try {
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-autofit-steps-in-one-task (an autofit request must be the only applied set_textbox_layout step of its task)' });
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    const rowsOf = bytes => { const x = extractZipEntryOrNull(bytes, 'word/document.xml'); return x === null ? null : storedTextboxAutofitByAnchor(typeof x === 'string' ? x : x.toString('utf8')); };
    const before = rowsOf(prePackageBytes); const after = rowsOf(pkg.bytes);
    const a = applied[0];
    if (!a.afterParagraph) return out('NOT_MEASURED', { failureReason: 'target-anchor-unknown' });
    if (!before || !after) return out('NOT_MEASURED', { failureReason: 'stored-rows-unreadable' });
    const res = storedTextboxAutofitVerify({ afterParagraph: a.afterParagraph, ordinal: a.ordinal, autofit: a.autofit }, before, after);
    return out(res.status, { mismatches: res.mismatches || [], failureReason: res.failureReason || null, ...(res.stored ? { stored: res.stored } : {}) });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `textbox autofit verify threw: ${err.message}` });
  }
}

/** merges runTextboxAutofitStoredVerify()'s result into the receipt (`persistence.textboxAutofitStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyTextboxAutofitStoredVerify(receipt, pv) {
  if (!pv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), textboxAutofitStored: pv };
  if (pv.status === 'MISMATCH') {
    const bits = (pv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    return { ...receipt, ok: false, code: WRITE_ERRORS.TEXTBOX_AUTOFIT_NOT_STORED, reason: `the saved package does not hold the requested autofit: ${bits.join('; ')}`, persistence };
  }
  if (pv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.TEXTBOX_AUTOFIT_VERIFY_NOT_MEASURED, reason: `could not confirm the autofit from the saved package: ${pv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/**
 * GH #447 U2h: the post-save STORED verify of every APPLIED set_z_order step -- the SAME
 * `runXxxStoredVerify` pattern as `runChartFormatStoredVerify`/`runDrawingGroupStoredVerify`
 * above, but z-order.cjs's own `verifyPrimitive` (L1) no longer reads relativeHeight at all (its
 * own header comment: a same-session read of it is structurally unreliable), so THIS is the
 * ONLY place relativeHeight gets checked at all. Reads ONLY the saved package's document.xml
 * (`storedFrontVerify`, z-order.cjs's own exported judge function, image-shape-zorder-xml.cjs's
 * `storedAnchorZOrder` underneath) zipped against the APPLIED operation's OWN L1 evidence
 * (`positionInFamily`/`liveFamilyCount`, captured while a live read of them was still possible --
 * the SAME "carry the identifying evidence forward from L1" convention
 * `runChartFormatStoredVerify` already uses for `chartIndex`). No `prePackageBytes` needed: unlike
 * drawing-group's structural judge, z-order's target is confirmed by its OWN L1 evidence, not by
 * comparing to a before-snapshot here.
 */
async function runZOrderStoredVerify({ corePropertiesSource, v, r, final, now = Date.now }) {
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const entries = (final && final.execution && final.execution.appliedOperations) || [];
  const applied = [];
  steps.forEach((st, i) => {
    if (!st || st.intent !== 'set_z_order') return;
    const planned = zOrderFamily.plan(st, i); if (!planned.ok) return;
    const id = planned.operation.id; const e = entries.find(x => x && x.operationId === id && x.status === 'APPLIED');
    if (e) applied.push({ op: planned.operation, evidence: (e.evidence && e.evidence.evidence) || {} });
  });
  if (applied.length === 0) return null;
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return null;
  const t0 = now(); const out = (status, extra = {}) => ({ status, checked: applied.map(a => a.op.id), relativeHeight: null, targetRelativeHeight: null, overheadMs: now() - t0, failureReason: null, ...extra });
  if (!corePropertiesSource) return out('NOT_MEASURED', { failureReason: 'no-broker-package-source' });
  try {
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return out('NOT_MEASURED', { failureReason: (pkg && pkg.detail) || 'package read failed' });
    if (applied.length > 1) return out('NOT_MEASURED', { failureReason: 'several-z-order-steps-in-one-task' });
    const a = applied[0];
    const afterDocumentXml = extractZipEntryOrNull(pkg.bytes, 'word/document.xml');
    const res = zOrderFamily.storedFrontVerify(a.op, a.evidence, afterDocumentXml);
    return out(res.status, { relativeHeight: res.relativeHeight, targetRelativeHeight: res.targetRelativeHeight, failureReason: res.failureReason });
  } catch (err) {
    return out('NOT_MEASURED', { failureReason: `z-order verify threw: ${err.message}` });
  }
}

/** merges runZOrderStoredVerify()'s result into the receipt (`persistence.zOrderStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyZOrderStoredVerify(receipt, zv) {
  if (!zv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), zOrderStored: zv };
  if (zv.status === 'MISMATCH') {
    return { ...receipt, ok: false, code: WRITE_ERRORS.Z_ORDER_NOT_STORED, reason: `the saved package does not show the target at the requested end of the document's relativeHeight stack (stored ${zv.relativeHeight}, wanted ${zv.targetRelativeHeight})`, persistence };
  }
  if (zv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.Z_ORDER_VERIFY_NOT_MEASURED, reason: `could not confirm the z-order state from the saved package: ${zv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/** merges runDrawingGroupStoredVerify()'s result into the receipt (`persistence.drawingGroupStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code`). null changes nothing. */
function applyDrawingGroupStoredVerify(receipt, gv) {
  if (!gv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), drawingGroupStored: gv };
  if (gv.status === 'MISMATCH') {
    const bits = (gv.mismatches || []).slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (gv.failureReason) bits.push(gv.failureReason);
    return { ...receipt, ok: false, code: WRITE_ERRORS.DRAWING_GROUP_NOT_STORED, reason: `the saved package does not hold the requested group state: ${bits.join('; ')}`, persistence };
  }
  if (gv.status === 'NOT_MEASURED') return { ...receipt, ok: false, code: WRITE_ERRORS.DRAWING_GROUP_VERIFY_NOT_MEASURED, reason: `could not confirm the group state from the saved package: ${gv.failureReason}`, persistence };
  return { ...receipt, persistence };
}

/** merges runChartFormatStoredVerify()'s result into the receipt (`persistence.chartFormatStored`; MISMATCH and NOT_MEASURED both flip `ok` / `code` -- a completed-or-unresolvable proof is never reported as success). null changes nothing. */
function applyChartFormatStoredVerify(receipt, cv) {
  if (!cv || !receipt) return receipt;
  const persistence = { ...(receipt.persistence || {}), chartFormatStored: cv };
  if (cv.status === 'MISMATCH') {
    const bits = cv.mismatches.slice(0, 6).map(m => `${m.part} (want ${JSON.stringify(m.want)}, stored ${JSON.stringify(m.have)})`);
    if (cv.witness && cv.witness.checked && (cv.witness.chartCountSame !== true || cv.witness.otherChartsFormatMoved.length)) bits.push(`witness: charts ${cv.witness.chartCountSame ? '' : 'count changed; '}other charts' format moved: [${cv.witness.otherChartsFormatMoved.join(',')}]`);
    const dataOnly = Array.isArray(cv.intents) && cv.intents.length > 0 && cv.intents.every(i => i === 'set_chart_data');
    return { ...receipt, ok: false, code: dataOnly ? WRITE_ERRORS.CHART_DATA_NOT_STORED : WRITE_ERRORS.CHART_FORMAT_NOT_STORED, reason: dataOnly ? `the saved package does not hold the requested chart data (cache AND embedded workbook): ${bits.join('; ')}` : `the saved package does not hold the requested chart format: ${bits.join('; ')}`, persistence };
  }
  if (cv.status === 'NOT_MEASURED') { const dataOnly = Array.isArray(cv.intents) && cv.intents.length > 0 && cv.intents.every(i => i === 'set_chart_data'); return { ...receipt, ok: false, code: dataOnly ? WRITE_ERRORS.CHART_DATA_VERIFY_NOT_MEASURED : WRITE_ERRORS.CHART_FORMAT_VERIFY_NOT_MEASURED, reason: `could not confirm the chart ${dataOnly ? 'data' : 'format'} from the saved package: ${cv.failureReason}`, persistence }; }
  return { ...receipt, persistence };
}

function extractZipEntryOrNull(bytes, name) { try { return extractZipEntry(bytes, name); } catch { return null; } }

/** merges runConnectorBindingsCheck()'s entry into the receipt's `preservation.engineSaveLosses` (additive; never flips ok / code). `entry === null` changes nothing. */
function applyConnectorBindingsLoss(receipt, entry) {
  if (!receipt || !entry) return receipt;
  const preservation = { ...(receipt.preservation || {}), engineSaveLosses: Object.freeze([...((receipt.preservation && receipt.preservation.engineSaveLosses) || []), entry]) };
  return { ...receipt, preservation };
}

function applyTocMayBeStale(receipt, final) {
  const ops = (final && final.execution && final.execution.appliedOperations) || [];
  const headingTouched = ops.some(e => e.status === 'APPLIED' && e.evidence && e.evidence.evidence && e.evidence.evidence.targetKind === 'heading');
  if (!headingTouched) return receipt;
  const checks = (final.execution.wholeTaskVerification && final.execution.wholeTaskVerification.evidence && final.execution.wholeTaskVerification.evidence.checks) || [];
  const tocCheck = checks.find(c => c && c.name === 'toc-identifiability-after-task');
  const tocIdentifiable = !!(tocCheck && tocCheck.detail && tocCheck.detail.tocIdentifiable === true);
  return tocIdentifiable
    ? { ...receipt, tocMayBeStale: true, remedy: 'update_table_of_contents' }
    : { ...receipt, tocMayBeStale: null };
}

/**
 * GH #479 U8.2 v2 (code review): the comment family's own `verifyPreservation` (comments.cjs /
 * comment-write.cjs) attaches `pendingRevisionPreservation: {unmeasured: true, reason, ...}` to its
 * L3 evidence when the document's pending-revision count itself could not be read on either side
 * (never a regression on its own -- see those files' own comments) -- but `mapExecutionResult`'s
 * generic `l3Scope`/`semanticsNotProven` plumbing (write-tools.cjs) has no reason to single this
 * one nested field out from the rest of a family's own L3 evidence. This is the SAME additive
 * pattern `applyTocMayBeStale` (above) and `applyFreshSessionVerify` (below) already use to merge
 * onto an already-built `mapExecutionResult()` receipt, reading `final.execution.
 * preservationVerification` (the orchestrator's own array, ONE entry per operation that ran an L3
 * check; `runHook`'s own `evidence: {...out, ...context}` is why `entry.evidence.evidence` is the
 * family's own verifyPreservation() evidence object, and `entry.evidence.operationId` the step id --
 * `write-tools.cjs`'s own `l3Scope`/`layer` read the SAME two fields).
 *
 * Lives here, not in write-tools.cjs: `pendingRevisionPreservation` is a DOCX-only concept (XLSX
 * has no track-changes revisions), the SAME reasoning `applyTocMayBeStale`'s own comment gives for
 * TOC staleness.
 */
function applyCommentPendingRevisionNotMeasured(receipt, final) {
  const entries = (final && final.execution && final.execution.preservationVerification) || [];
  const operations = (receipt.operations || []).map(op => {
    const entry = entries.find(e => e && e.evidence && e.evidence.operationId === op.id);
    const rev = entry && entry.evidence && entry.evidence.evidence && entry.evidence.evidence.pendingRevisionPreservation;
    if (!rev || rev.unmeasured !== true) return op;
    const marker = `pending-revision-preservation-not-measured:${rev.reason}`;
    const existing = op.semanticsNotProven || [];
    return { ...op, semanticsNotProven: [...new Set([...existing, marker])] };
  });
  return { ...receipt, operations };
}

/**
 * GH #479 U10: a measured pending-revision check (the exempt write families' `withPendingRevisionPreservation`) puts its counts on the
 * operation's receipt entry as `pendingRevisionPreservation: { reason, beforeCount, afterCount }` (scalars only), so a LIVE round can show
 * what the in-session L3 compared. The not-measured case keeps its own `semanticsNotProven` marker (above) and adds nothing here.
 */
function applyPendingRevisionPreservationEvidence(receipt, final) {
  const entries = (final && final.execution && final.execution.preservationVerification) || [];
  const operations = (receipt.operations || []).map(op => {
    const entry = entries.find(e => e && e.evidence && e.evidence.operationId === op.id);
    const rev = entry && entry.evidence && entry.evidence.evidence && entry.evidence.evidence.pendingRevisionPreservation;
    if (!rev || rev.unmeasured === true || typeof rev.reason !== 'string') return op;
    const pick = (k) => (Number.isInteger(rev[k]) ? { [k]: rev[k] } : {});
    return { ...op, pendingRevisionPreservation: { reason: rev.reason, ...pick('beforeCount'), ...pick('afterCount') } };
  });
  return { ...receipt, operations };
}

/**
 * runDocxStoredContentVerify({ v, r, preKey, configSource, createDriver, loadPlaywright, gate, now, keyRotation })
 * -> the docx mirror of write-tools.cjs's `runStoredContentVerify`, byte-identical in SHAPE and STATUS SET
 * (VERIFIED | MISMATCH | UNCERTAIN | NOT_APPLICABLE -- decision doc section 3: the four-outcome model this
 * unit's own first draft proposed is WITHDRAWN; GH #76's status set is the one in force). Only the comparator
 * differs: `stored-content.cjs`'s `textRunDiffs`/`productParagraphOf` (paragraph text + the single run-level
 * `bold` field) instead of xlsx's cell-level `cellDiffs`/`productCells`, and the read is `read_formatting`
 * (docx) instead of `read_range` (xlsx). Same rule, same bound (`awaitKeyRotation`, imported unchanged), same
 * "never while held" sequencing -- see `createDocxWriteExecution`'s own call site for why.
 */
async function runDocxStoredContentVerify({ v, r, preKey, configSource, createDriver, loadPlaywright, gate, now = Date.now, keyRotation = {}, timeoutMs, commandTimeoutMs }) {
  if (v.task.verifyStoredContent !== true) return null;
  const { unresolved, resolved } = storedVerifyEnvelope(r);
  // requested, but nothing was saved under a confirmed forceSave: there is no new stored version to verify.
  // GH #513: an OPEN_FAILED receipt carries no persistence object at all -- read it guarded, so this is NOT_APPLICABLE and not a TypeError
  const savedState = r.persistence ? r.persistence.state : undefined;
  if (savedState !== 'FORCESAVE_CONFIRMED') return unresolved('NOT_APPLICABLE', `no-confirmed-save:${savedState || 'none'}`, 0);
  const t0 = now();
  const { targets, notProven: skipped } = expectedParagraphsFromSteps(v.task);
  if (targets.length === 0) return unresolved('UNCERTAIN', 'read-incomplete', now() - t0, skipped);
  const rotation = await awaitKeyRotation(configSource, v.fileId, preKey, keyRotation);
  if (!rotation.rotated) return unresolved('UNCERTAIN', 'key-not-rotated', now() - t0, skipped);
  const verification = await withStoredVerifyRead({
    format: 'docx', fileId: v.fileId, configSource, createDriver, loadPlaywright, gate, now, timeoutMs, commandTimeoutMs,
    read: async driver => {
      let units = null; let incomplete = false;
      const vr = validateReadRequest('docx', { fileId: v.fileId, operation: 'read_formatting' });
      if (!vr.ok) { incomplete = true; }
      else {
        const out = await readOnce(FORMATS.docx, driver, vr, 'docx');
        if (!out.ok) incomplete = true; else units = out.result.units;
      }
      return { units, incomplete };
    },
  });
  if (!verification.opened) return unresolved('UNCERTAIN', 'open-failed', verification.at - t0, skipped);
  const { units, incomplete } = verification.value;
  const overheadMs = now() - t0;
  if (incomplete || units === null) return unresolved('UNCERTAIN', 'read-incomplete', overheadMs, skipped);
  const diffs = [];
  for (const t of targets) diffs.push(...textRunDiffs(t, productParagraphOf(units, t.text), 'product'));
  if (diffs.length) return resolved('MISMATCH', overheadMs, skipped, diffs);
  return resolved('VERIFIED', overheadMs, skipped);
}

/**
 * GH #479 U6 (owner-approved plan, four conditions reviewed and applied): the DEFINITIVE post-state
 * check for a reject_all_changes step, run in a FRESH, independently-opened session, STRICTLY
 * AFTER the write's own lease is released -- the SAME "never while held" sequencing
 * runDocxStoredContentVerify's own header comment documents (MAX_ACTIVE_SESSIONS_PER_PROCESS=1
 * forbids a second, concurrent session). UNLIKE runDocxStoredContentVerify this is NOT opt-in:
 * a reject_all_changes step's own in-session verify is KNOWN unreliable (a LIVE finding --
 * see track-changes-accept-all.cjs's verifyPrimitive/wholeTaskChecks header comments), so this
 * runs whenever the task dispatched one, unconditionally. Scoped (condition 1) to
 * reject_all_changes -- and, since GH #479 U11.1b-9, ALSO to an accept_all_changes step, but ONLY one whose own L1 deferred to this check (track-changes-accept-all.cjs verifyPrimitive: a readable NON-ZERO
 * in-session after-read, the SAME lagging read U6 measured for reject, LIVE on a TOC document -- evidence `verifiedBy: 'fresh-session-pending'`); an ordinary accept (in-session count 0) never reaches
 * here. A task that carries neither returns null, so the receipt's `persistence.freshSessionVerify` field stays entirely absent (no behaviour change for any other task).
 *
 * Returns { status: 'VERIFIED'|'MISMATCH'|'UNCERTAIN', freshSessionCount, overheadMs,
 * failureReason } | null:
 *
 *   VERIFIED   the fresh session's own read_tracked_changes sees 0 pending changes
 *   MISMATCH   it sees freshSessionCount > 0 -- condition 2: named, CERTAIN, never UNCERTAIN
 *   UNCERTAIN  the fresh session could not be opened or read at all -- condition 2: the ONLY
 *              case this status is used for; a read that ran and saw a number is never UNCERTAIN
 */
async function runRejectAllFreshSessionVerify({ v, final, configSource, createDriver, loadPlaywright, gate, now = Date.now, timeoutMs, commandTimeoutMs }) {
  const steps = Array.isArray(v.task.steps) ? v.task.steps : [];
  const bulkSteps = steps.map((s, i) => ({ id: (s && s.id) || `s${i}`, intent: s && s.intent })).filter(x => x.intent === 'reject_all_changes' || x.intent === 'accept_all_changes');
  if (bulkSteps.length === 0) return null;
  const appliedOps = (final && final.execution && final.execution.appliedOperations) || [];
  // GH #479 U11.1b-9: an accept_all_changes step is fresh-session-verified ONLY when its own L1 deferred to it (the evidence the family sets for a non-zero in-session read); a reject step always is (U6, unchanged).
  const deferredToFresh = e => !!(e && e.evidence && e.evidence.evidence && e.evidence.evidence.verifiedBy === 'fresh-session-pending');
  const runStep = x => appliedOps.some(e => e.status === 'APPLIED' && e.operationId === x.id && (x.intent === 'reject_all_changes' || deferredToFresh(e)));
  const rejectStepIds = new Set(bulkSteps.filter(runStep).map(x => x.id));
  const acceptDeferred = bulkSteps.filter(x => x.intent === 'accept_all_changes' && runStep(x)).length > 0;
  const intentsOf = acceptDeferred ? { intents: [...new Set(bulkSteps.filter(runStep).map(x => x.intent))] } : {};
  // a review fix (point 1): WHICH step(s) this result is about travels WITH the result -- the
  // caller (applyFreshSessionVerify) attaches UNCERTAIN to that step's OWN operations[].
  // semanticsNotProven (an L1/write-semantics axis), never to receipt.preservation (L3).
  const operationIds = [...rejectStepIds];
  if (operationIds.length === 0) return null;

  const t0 = now();
  let lease;
  try {
    lease = gate.tryEnter();
  } catch {
    // a review fix: a THROWING gate must not escape this function either -- it is
    // never the caller's job to guard a step that runs strictly after an already-successful write.
    return { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'fresh-session-threw', operationIds, ...intentsOf };
  }
  if (!lease) return { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'open-failed', operationIds, ...intentsOf };
  let out;
  try {
    const driver = createDriver('docx', { configSource, loadPlaywright, timeoutMs, commandTimeoutMs });
    lease.track(driver);
    const opened = (await driver.open({ fileId: v.fileId, operation: 'READ' })) || {};
    if (!opened.ok) { out = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'open-failed' }; }
    else {
      try {
        const vr = validateReadRequest('docx', { fileId: v.fileId, operation: 'read_tracked_changes' });
        if (!vr.ok) { out = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'read-request-invalid' }; }
        else {
          const read = await readOnce(FORMATS.docx, driver, vr, 'docx');
          if (!read.ok || !read.result || !Array.isArray(read.result.changes)) {
            out = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'read-incomplete' };
          } else {
            const count = read.result.changes.length;
            out = count === 0
              ? { status: 'VERIFIED', freshSessionCount: 0, overheadMs: now() - t0, failureReason: null }
              : { status: 'MISMATCH', freshSessionCount: count, overheadMs: now() - t0, failureReason: 'fresh-session-sees-remaining-tracked-changes' };
          }
        }
      } finally {
        await driver.close().catch(() => {});
      }
    }
  } catch {
    // a review fix: createDriver()/driver.open()/readOnce() throwing (e.g. a runtime
    // check inside createDriver) must NOT escape createDocxWriteExecution -- that would discard
    // an already-successful write's own receipt entirely. The error's own message is never
    // carried (the SAME "no raw error text" discipline the review asked for); the named reason
    // alone is enough for a caller to see that this step, specifically, could not run.
    out = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: now() - t0, failureReason: 'fresh-session-threw' };
  } finally {
    lease.release();
  }
  return { ...out, operationIds, ...intentsOf };
}

/** Merges runRejectAllFreshSessionVerify()'s result into an already-built mapExecutionResult()
 * receipt (additive; MISMATCH is the one case that also flips `ok`/`code`, the SAME decision
 * applyStoredContentVerify's own header comment makes for its own MISMATCH). UNCERTAIN leaves
 * `ok` untouched -- a review fix (condition 2: "SOHA sima ok:true" -- a plain,
 * unqualified ok:true is never enough on its own): the caller did not opt in to this check (unlike
 * GH #76 MODEL 1's own verifyStoredContent, which is a caller-requested read-back), so UNCERTAIN
 * must not read as a silent, fully-confirmed success either.
 *
 * A SECOND review fix: the named entry (`reject-all-post-state-not-measured:<failureReason>`)
 * goes on the reject_all_changes STEP's OWN `operations[i].semanticsNotProven` (identified by
 * `fsv.operationIds`, appended/deduped, created if absent) -- NEVER `receipt.preservation`.
 * `preservation` is write-tools.cjs's own L3 axis ("did everything ELSE stay unchanged"); this
 * is an L1/write-semantics gap ("was THIS step's own effect measured"), the SAME axis
 * `semanticsNotProven`/X-O08-7 already carries for other families' own whole-task checks --
 * `mapExecutionResult`'s own comment there says it explicitly: "NEVER merged into l3Scope's
 * notProven ... a different axis". A second symptom the old placement produced: `preservation`
 * only legitimately carries `notProven` when `scope === 'BOUNDED'` (mapExecutionResult's own
 * X-N01b convention) -- on a `scope: 'FULL'` receipt (this family's own PRIMITIVE_INTEGRAL mode
 * never sets BOUNDED) the old code manufactured a self-contradicting `{scope:'FULL',
 * notProven:[...]}` shape. `fsv === null` changes nothing. */
function applyFreshSessionVerify(receipt, fsv) {
  if (!fsv) return receipt;
  const persistence = { ...receipt.persistence, freshSessionVerify: fsv };
  // GH #479 U11.1b-9: an accept_all_changes step took part (only when `intents` says so; a reject-only result carries no `intents` and keeps its exact pre-existing messages and codes).
  const acceptInvolved = Array.isArray(fsv.intents) && fsv.intents.includes('accept_all_changes');
  const rejectInvolved = !Array.isArray(fsv.intents) || fsv.intents.includes('reject_all_changes');
  const verbs = [rejectInvolved ? 'reject_all_changes' : null, acceptInvolved ? 'accept_all_changes' : null].filter(Boolean).join(' / ');
  if (fsv.status === 'MISMATCH') {
    const code = rejectInvolved ? WRITE_ERRORS.FRESH_SESSION_REJECT_MISMATCH : WRITE_ERRORS.FRESH_SESSION_ACCEPT_MISMATCH;
    return { ...receipt, ok: false, code, reason: `fresh session sees ${fsv.freshSessionCount} remaining tracked change(s) after ${verbs}`, persistence };
  }
  if (fsv.status === 'UNCERTAIN') {
    const targetIds = Array.isArray(fsv.operationIds) ? fsv.operationIds : [];
    const entry = `${acceptInvolved && !rejectInvolved ? 'accept' : 'reject'}-all-post-state-not-measured:${fsv.failureReason}`;
    const operations = (receipt.operations || []).map(op => {
      if (!targetIds.includes(op.id)) return op;
      const existing = op.semanticsNotProven || [];
      return { ...op, semanticsNotProven: [...new Set([...existing, entry])] };
    });
    // an accept step is FAIL-CLOSED: its acceptance was never proven in a fresh session, so the receipt is not a success (a reject step keeps its U6 behaviour: ok untouched, the gap named)
    if (acceptInvolved) return { ...receipt, ok: false, code: WRITE_ERRORS.FRESH_SESSION_ACCEPT_UNPROVEN, reason: `fresh session could not verify accept_all_changes: ${fsv.failureReason}`, persistence, operations };
    return { ...receipt, persistence, operations };
  }
  return { ...receipt, persistence };
}

/** Does the task carry a step of an intent that is exempt from the pending-revision refusal (U10.2-U10.6)? */
const taskHasPendingRevisionExemptStep = task => Array.isArray(task && task.steps) && task.steps.some(s => s && PENDING_REVISIONS_EXEMPT_ALL_INTENTS.includes(s.intent));

/**
 * GH #479 U10.7: the DEFINITIVE pending-revision preservation check for the exempt write families, run in a FRESH, independently-opened
 * session after the save, strictly after the write's own lease is released (the same "never while held" sequencing as
 * runRejectAllFreshSessionVerify). The in-session L3 compares two reads of the SAME session and has been seen to report an unchanged count
 * while the stored set changed (27 -> 25); this reads the stored result back and compares it with the set measured BEFORE the write.
 *
 * Runs only for a task with an exempt-intent step whose in-session L3 measured a non-empty before-set (`beforeSignatures` on that step's
 * pendingRevisionPreservation evidence); returns null otherwise (no behaviour change for any other task). Comparison identity = type + author +
 * SECOND-precision date + value (a save/reload narrows ms dates; reviewedElement is per-session and never part of it).
 *
 *   VERIFIED       the fresh set equals the before set
 *   MISMATCH       it does not -- named: missing / added signatures (counts + a short sample), never UNCERTAIN
 *   UNCERTAIN      the check could not run (no key rotation, no lease, unreadable, throw) -- named failureReason
 *   NOT_APPLICABLE no confirmed forceSave: there is no new stored version to read
 */
async function runPendingRevisionFreshSessionVerify({ v, r, final, preKey, configSource, createDriver, loadPlaywright, gate, now = Date.now, keyRotation = {}, timeoutMs, commandTimeoutMs }) {
  if (!taskHasPendingRevisionExemptStep(v.task)) return null;
  const exec = (final && final.execution) || {};
  // the L3 layer, and (GH #479 U10.11) the primitive layer: update_table_of_contents has no separate preservation layer, its re-proof rides on the primitive verification
  const entries = [...(exec.preservationVerification || []), ...(exec.primitiveVerification || [])];
  const applied = (exec.appliedOperations || []).filter(e => e && e.status === 'APPLIED');
  const sigsOf = e => { const en = entries.find(x => x && x.evidence && x.evidence.operationId === e.operationId); const rev = en && en.evidence && en.evidence.evidence && en.evidence.evidence.pendingRevisionPreservation; return rev && Array.isArray(rev.beforeSignatures) ? rev.beforeSignatures : null; };
  const targets = applied.map(e => ({ id: e.operationId, sigs: sigsOf(e) })).filter(t => t.sigs);
  if (targets.length === 0) return null;
  const operationIds = targets.map(t => t.id);
  const expected = [...targets[0].sigs].sort();
  const t0 = now();
  const base = { expectedCount: expected.length, operationIds };
  const out = (status, failureReason, extra = {}) => ({ status, ...base, freshCount: null, overheadMs: now() - t0, failureReason, ...extra });
  if (!r || !r.persistence || r.persistence.state !== 'FORCESAVE_CONFIRMED') return out('NOT_APPLICABLE', `no-confirmed-save:${(r && r.persistence && r.persistence.state) || 'none'}`);
  if (!preKey) return out('UNCERTAIN', 'key-not-rotated');
  let rotation;
  try { rotation = await awaitKeyRotation(configSource, v.fileId, preKey, keyRotation); } catch { return out('UNCERTAIN', 'fresh-session-threw'); }
  if (!rotation.rotated) return out('UNCERTAIN', 'key-not-rotated');
  let lease;
  try { lease = gate.tryEnter(); } catch { return out('UNCERTAIN', 'fresh-session-threw'); }
  if (!lease) return out('UNCERTAIN', 'open-failed');
  let result;
  try {
    const driver = createDriver('docx', { configSource, loadPlaywright, timeoutMs, commandTimeoutMs });
    lease.track(driver);
    const opened = (await driver.open({ fileId: v.fileId, operation: 'READ' })) || {};
    if (!opened.ok) result = out('UNCERTAIN', 'open-failed');
    else {
      try {
        const vr = validateReadRequest('docx', { fileId: v.fileId, operation: 'read_tracked_changes' });
        if (!vr.ok) result = out('UNCERTAIN', 'read-request-invalid');
        else {
          const read = await readOnce(FORMATS.docx, driver, vr, 'docx');
          if (!read.ok || !read.result || !Array.isArray(read.result.changes)) result = out('UNCERTAIN', 'read-incomplete');
          else {
            const fresh = read.result.changes.map(revisionSignatureOf).sort();
            const remaining = new Map();
            for (const s of expected) remaining.set(s, (remaining.get(s) || 0) + 1);
            const added = [];
            for (const s of fresh) { const n = remaining.get(s) || 0; if (n > 0) remaining.set(s, n - 1); else added.push(s); }
            const missing = [];
            for (const [s, n] of remaining) for (let i = 0; i < n; i += 1) missing.push(s);
            const sample = list => list.slice(0, 5).map(s => { try { const [type, author, date] = JSON.parse(s); return { type, author, date }; } catch { return null; } });
            result = missing.length === 0 && added.length === 0
              ? out('VERIFIED', null, { freshCount: fresh.length })
              : out('MISMATCH', 'fresh-session-pending-revision-set-differs', { freshCount: fresh.length, missingCount: missing.length, addedCount: added.length, missingSample: sample(missing), addedSample: sample(added) });
          }
        }
      } finally {
        await driver.close().catch(() => {});
      }
    }
  } catch {
    result = out('UNCERTAIN', 'fresh-session-threw');
  } finally {
    lease.release();
  }
  return result;
}

/**
 * Merges runPendingRevisionFreshSessionVerify()'s result into the receipt (additive, `persistence.pendingRevisionFreshSession`). MISMATCH flips
 * `ok`/`code` (never a silent pass); UNCERTAIN / NOT_APPLICABLE leave `ok` alone but put the named marker
 * `pending-revision-fresh-session-not-measured:<reason>` on each covered step's own `semanticsNotProven`. `fsv === null` changes nothing.
 */
function applyPendingRevisionFreshSession(receipt, fsv) {
  if (!fsv) return receipt;
  const { operationIds, ...shown } = fsv;
  const persistence = { ...receipt.persistence, pendingRevisionFreshSession: shown };
  if (fsv.status === 'MISMATCH') {
    return { ...receipt, ok: false, code: WRITE_ERRORS.FRESH_SESSION_REVISION_MISMATCH, reason: `fresh session sees ${fsv.freshCount} pending revision(s), ${fsv.expectedCount} expected before the write (${fsv.missingCount} missing, ${fsv.addedCount} added)`, persistence };
  }
  if (fsv.status === 'UNCERTAIN' || fsv.status === 'NOT_APPLICABLE') {
    const entry = `pending-revision-fresh-session-not-measured:${fsv.failureReason}`;
    const ids = Array.isArray(operationIds) ? operationIds : [];
    const operations = (receipt.operations || []).map(op => (ids.includes(op.id) ? { ...op, semanticsNotProven: [...new Set([...(op.semanticsNotProven || []), entry])] } : op));
    return { ...receipt, persistence, operations };
  }
  return { ...receipt, persistence };
}

module.exports = {
  applyChartFormatStoredVerify, applyChartPositionStoredVerify, applyCommentPendingRevisionNotMeasured, applyConnectorBindingsLoss, applyDrawingGroupStoredVerify, applyFontCheck, applyFreshSessionVerify, applyGroupPositionStoredVerify,
  applyImagePartStoredVerify, applyLineEndsStoredVerify, applyLinkedImageLossCheck, applyLinkedImageRestore, applyLinkedImageWarning, applyNoProofDroppedWarning, applyPageBreakStoredVerify, applyParagraphPropsStoredVerify,
  applyPendingRevisionFreshSession, applyPendingRevisionPreservationEvidence, applySectionColumnsStoredVerify, applySectionDistanceStoredVerify, applySectionPageNumberingStoredVerify, applySectionSizeStoredVerify, applySectionStartStoredVerify, applySectionTypeStoredVerify,
  applyTablePropsStoredVerify, applyTextboxAutofitStoredVerify, applyTocMayBeStale, applyWrapDistancesStoredVerify, applyZOrderStoredVerify, externalImageRelationshipCountInPackageBytes, extractZipEntryOrNull, noProofMarksInPackageBytes,
  runChartFormatStoredVerify, runChartPositionStoredVerify, runConnectorBindingsCheck, runDocxStoredContentVerify, runDrawingGroupStoredVerify, runFontCheck, runGroupPositionStoredVerify, runImagePartStoredVerify,
  runLineEndsStoredVerify, runLinkedImageLossCheck, runPageBreakStoredVerify, runParagraphPropsStoredVerify, runPendingRevisionFreshSessionVerify, runRejectAllFreshSessionVerify, runSectionColumnsStoredVerify, runSectionDistanceStoredVerify,
  runSectionPageNumberingStoredVerify, runSectionSizeStoredVerify, runSectionStartStoredVerify, runSectionTypeStoredVerify, runTablePropsStoredVerify, runTextboxAutofitStoredVerify, runWrapDistancesStoredVerify, runZOrderStoredVerify,
  taskHasPendingRevisionExemptStep, countExternalImageRelationships, countStoredNoProofMarks, expectedParagraphsFromSteps,
};
