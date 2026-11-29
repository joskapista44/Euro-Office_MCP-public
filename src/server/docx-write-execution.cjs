'use strict';

// R3b U8: the DOCX WRITE execution of docx_execute_task -- createDocxWriteExecution (admission, the pre-write census
// and stored-target resolution, the session, the save, then every post-save stage in its fixed order) and the
// pre-dispatch stored-package readers it runs before any session opens. Moved verbatim from docx-write-tools.cjs;
// no behaviour change.
const { applyChartFormatStoredVerify, applyChartPositionStoredVerify, applyCommentPendingRevisionNotMeasured, applyConnectorBindingsLoss, applyDrawingGroupStoredVerify, applyFontCheck, applyFreshSessionVerify, applyGroupPositionStoredVerify, applyImagePartStoredVerify, applyLineEndsStoredVerify, applyLinkedImageLossCheck, applyLinkedImageRestore, applyLinkedImageWarning, applyNoProofDroppedWarning, applyPageBreakStoredVerify, applyParagraphPropsStoredVerify, applyPendingRevisionFreshSession, applyPendingRevisionPreservationEvidence, applySectionColumnsStoredVerify, applySectionDistanceStoredVerify, applySectionPageNumberingStoredVerify, applySectionSizeStoredVerify, applySectionStartStoredVerify, applySectionTypeStoredVerify, applyTablePropsStoredVerify, applyTextboxAutofitStoredVerify, applyTocMayBeStale, applyWrapDistancesStoredVerify, applyZOrderStoredVerify, externalImageRelationshipCountInPackageBytes, extractZipEntryOrNull, noProofMarksInPackageBytes, runChartFormatStoredVerify, runChartPositionStoredVerify, runConnectorBindingsCheck, runDocxStoredContentVerify, runDrawingGroupStoredVerify, runFontCheck, runGroupPositionStoredVerify, runImagePartStoredVerify, runLineEndsStoredVerify, runLinkedImageLossCheck, runPageBreakStoredVerify, runParagraphPropsStoredVerify, runPendingRevisionFreshSessionVerify, runRejectAllFreshSessionVerify, runSectionColumnsStoredVerify, runSectionDistanceStoredVerify, runSectionPageNumberingStoredVerify, runSectionSizeStoredVerify, runSectionStartStoredVerify, runSectionTypeStoredVerify, runTablePropsStoredVerify, runTextboxAutofitStoredVerify, runWrapDistancesStoredVerify, runZOrderStoredVerify, taskHasPendingRevisionExemptStep } = require('./docx-write-verify.cjs');
const { docxAdapter } = require('../adapters/docx/adapter.cjs');
const tableDimensionsFamily = require('../adapters/docx/families/table-dimensions.cjs');
const tablePropsStoredFamily = require('../adapters/docx/families/table-props-stored.cjs'); const { storedTablePropsVerify } = tablePropsStoredFamily;
const tableMergeSplitFamily = require('../adapters/docx/families/table-merge-split.cjs'); // GH #504: resolveStoredSplitColsSteps() needs the family's own plan()
const imageIdXml = require('../adapters/docx/image-id-xml.cjs');
const { storedTableProps } = require('../adapters/docx/table-props-stored-xml.cjs');
const { storedSectionPageNumbers } = require('../adapters/docx/section-pgnum-xml.cjs');
const pageSetupFamily = require('../adapters/docx/families/page-setup.cjs');
const { storedChartFormats, storedChartIndexByAnchor } = require('../adapters/docx/chart-stored-xml.cjs');
const chartFormatFamily = require('../adapters/docx/families/chart-format.cjs');
const chartDataFamily = require('../adapters/docx/families/chart-data.cjs');
const { storedChartChain, storedDrawingChain } = require('../adapters/docx/chart-chain-xml.cjs');
const chartPositionFamily = require('../adapters/docx/families/chart-position.cjs');
const groupPositionFamily = require('../adapters/docx/families/group-position.cjs');
const { storedTextboxAutofitByAnchor, AUTOFIT_OOXML_OF, NOT_A_TEXTBOX } = require('../adapters/docx/textbox-stored-xml.cjs');
const { applyReadback, applyStoredReadback } = require('./docx-readback.cjs'); // GH #466 U1-G0: the additive per-operation readback / readbackSource
const { restoreLinkedImagesAfterWrite } = require('./docx-linked-image-restore-step.cjs'); // GH #497 U2
const shapeEditFamily = require('../adapters/docx/families/shape-edit.cjs'); // GH #441 U-AF2: resolveStoredTextboxAutofitSteps() needs the family's own plan()
const { withSession } = require('../core/session/lifecycle.cjs');
const { createExecutor } = require('../core/execution/executor.cjs');
const { createBrowserRuntime } = require('./browser-runtime.cjs');
const { createSessionGate } = require('./session-gate.cjs');
const { productDriver } = require('./read-tools.cjs');
const { mapExecutionResult, applyStoredContentVerify, WRITE_ERRORS, timingOf } = require('./write-result.cjs');
const { productWriteDriver, warmSessionOptions } = require('./write-session.cjs');

/**
 * GH #485 U2b: merges
 * countStoredNoProofMarks's (GH #483 U4) own pre-write package fetch and
 * countExternalImageRelationships's (GH #485 U2) own pre-write package fetch into ONE
 * `corePropertiesSource.readPackage()` call, run once per docx write instead of twice -- the TWO
 * reviewed functions above are left entirely intact (same signature, same exported behaviour, same
 * tests), they simply are no longer the call site `createDocxWriteExecution` uses for this; their
 * own pure counting logic (noProofMarksInPackageBytes / externalImageRelationshipCountInPackageBytes)
 * is reused here UNCHANGED. Error semantics unchanged: best-effort, both counts `null` on ANY
 * failure (no `corePropertiesSource`, broker read failure, thrown error) -- never surfaced as a
 * write failure, never blocks or alters the write itself.
 */
async function countDocxPrewriteCensus(corePropertiesSource, fileId) {
  const { preNoProofCount, preExternalImageCount } = await countDocxPrewriteCensusWithPackage(corePropertiesSource, fileId);
  return { preNoProofCount, preExternalImageCount };
}

/**
 * GH #497 U2: the SAME one-fetch census, ALSO handing back the pre-write package's own bytes (`prePackageBytes`, null when unread) -- the restore step needs the original external relationships
 * (Id + Target), not just their count, and reading the package a second time would be a second fetch of a file the write may already be changing.
 */
async function countDocxPrewriteCensusWithPackage(corePropertiesSource, fileId) {
  const none = { preNoProofCount: null, preExternalImageCount: null, prePackageBytes: null };
  if (!corePropertiesSource) return none;
  try {
    const pkg = await corePropertiesSource.readPackage(fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return none;
    return { preNoProofCount: noProofMarksInPackageBytes(pkg.bytes), preExternalImageCount: externalImageRelationshipCountInPackageBytes(pkg.bytes), prePackageBytes: pkg.bytes };
  } catch { return none; }
}

/**
 * GH #466 U1-G3 N2: a set_chart_position target that CANNOT resolve (no / several anchor paragraphs, an ordinal slot that is not an empty paragraph holding exactly one chart) used to be found only INSIDE the editor
 * session (OPERATION_FAILED chart-position-drawing-chain-broken) -- and the session close then saved something: the file was not byte-identical. The SAME walk is asked of the BEFORE package this write already holds
 * (chart-chain-xml.cjs), so a definite failure is a named refusal BEFORE any session opens. Only when EVERY step of the task is a set_chart_position (no step can create or move a chart before it, so the saved package IS the state the live
 * walk will see); an unreadable package / body, an unplannable step or any other task shape -> null (the live walk decides, exactly as before). Returns null | { stepIndex, reason }.
 */
function checkStoredChartPositionTargets(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  if (!packageBytes || steps.length === 0 || !steps.every(st => st && st.intent === 'set_chart_position')) return null;
  let xml = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); xml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); } catch { xml = null; }
  if (xml === null) return null;
  for (let i = 0; i < steps.length; i += 1) {
    const planned = chartPositionFamily.plan(steps[i], i); if (!planned.ok) return null;
    const sel = planned.operation.selector;
    const walk = storedChartChain(xml, String(sel.afterParagraph).replace(/\s+/g, ' ').trim(), sel.ordinal);
    if (walk.ok === null) return null;
    if (walk.ok === false) return { stepIndex: i, reason: `chart-position-target-unresolved-in-saved-package (${walk.reason})` };
  }
  return null;
}

/**
 * GH #466 U1-G8 (live /18 finding): a set_table_dimensions request naming a row the table does NOT have (rowFlags / rowHeights) was refused by the Bridge (`table-row-not-found`, no write) -- but only INSIDE the editor session,
 * and the live DS re-saves the file when that session closes, so the file was no longer byte-identical after a refusal. The row count is asked of the BEFORE package this write already holds, so the refusal is NAMED
 * (`table-row-out-of-range`) BEFORE any session opens (the SAME pre-dispatch class as GH #441's not-a-textbox). Only a task made purely of set_table_dimensions steps is judged (another step kind could change the row
 * count before this one runs); any doubt (no package, unreadable XML, table not found / ambiguous, a step that does not plan) returns null, so the ordinary path runs exactly as before -- it never guesses.
 */
function checkStoredTableRowTargets(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  if (!packageBytes || steps.length === 0 || !steps.every(st => st && st.intent === 'set_table_dimensions')) return null;
  let tables = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); tables = x === null ? null : (storedTableProps(typeof x === 'string' ? x : x.toString('utf8')).tables || null); } catch { tables = null; }
  if (!Array.isArray(tables)) return null;
  for (let i = 0; i < steps.length; i += 1) {
    const planned = tableDimensionsFamily.plan(steps[i], i); if (!planned.ok) return null;
    const f = planned.operation.fields;
    const asked = [...(f.rowFlags || []), ...(f.rowHeights || [])]; if (asked.length === 0) continue;
    const at = tablePropsStoredFamily.locate(tables, planned.operation); if (!at.ok) return null;
    const rowCount = tables[at.ti].rows.length;
    const bad = asked.find(a => a.row >= rowCount);
    if (bad) return { stepIndex: i, reason: `table-row-out-of-range (row ${bad.row} requested, the stored table has ${rowCount} row(s))` };
  }
  return null;
}

/**
 * GH #441 U-AF2 no-op retry: a set_textbox_layout step that asks ONLY
 * `autofit` (never mixed with insetsEmu/verticalAlign) has NO live read at all
 * (shape-edit.cjs's own layoutMatches never considers it), so classify() always said APPLY for
 * it too -- and a RETRY of an already-stored request wrote nothing, so the save barrier waited
 * for a version change that cannot come (the SAME task-persistence-barrier-failed class GH #466
 * U1-G8's storedRowFlagsHold already fixed elsewhere for set_table_dimensions rowFlags-only
 * steps). Here the BEFORE package this write already holds (the pre-write census read) is asked:
 * the step's own anchor/ordinal is resolved PURELY from the stored document.xml
 * (storedTextboxAutofitByAnchor, textbox-stored-xml.cjs -- never a live read), and when the
 * resolved slot's stored autofit type ALREADY equals the requested one (AUTOFIT_OOXML_OF), the
 * step is marked storedTextboxAutofitHold (INTERNAL) and the family classifies it SATISFIED --
 * the existing pre-dispatch SATISFIED path, no session write, no barrier. Any doubt (no package,
 * unreadable XML, ambiguous/broken anchor chain, the slot not found, a different stored type)
 * leaves the step UNTOUCHED, so the ordinary APPLY path runs exactly as before -- it never guesses.
 *
 * SECOND GATE (a LATER /17 LIVE round): the LIVE Bridge handler's OWN
 * "not-a-textbox" check (does the raw shape expose setTextFitType/getTextFitType) never actually
 * discriminates -- EVERY wps:wsp shape has those methods, text box or not -- so a write on a
 * non-text-box shape WROTE (APPLIED, readback matched) and only failed AFTER the fact, on the
 * post-save stored-verify (TEXTBOX_AUTOFIT_NOT_STORED). The SAME resolved slot that drives the
 * hold above is asked a SECOND, DEFINITIVE question from the stored package -- does its wps:wsp
 * carry a wps:txbx at all (storedTextboxAutofitByAnchor's own NOT_A_TEXTBOX sentinel, textbox-
 * stored-xml.cjs) -- and when it does not, the step is marked storedTextboxAutofitNotATextbox
 * (INTERNAL) so the family refuses NAMED pre-dispatch, no session write, no Bridge call at all.
 * The Bridge-level check remains a SECOND line of defence for whatever this stored-side read
 * cannot resolve (ambiguous/broken chain -- never a guess there either).
 */
function resolveStoredTextboxAutofitSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const only = st => !!st && st.intent === 'set_textbox_layout' && st.autofit !== undefined && st.insetsEmu === undefined && st.verticalAlign === undefined && st.storedTextboxAutofitHold === undefined && st.storedTextboxAutofitNotATextbox === undefined;
  if (!packageBytes || !steps.some(only)) return task;
  let documentXml = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); documentXml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); } catch { documentXml = null; }
  if (documentXml === null) return task;
  let rows = null;
  try { rows = storedTextboxAutofitByAnchor(documentXml); } catch { rows = null; }
  if (!rows || typeof rows !== 'object') return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!only(st)) return st;
    const planned = shapeEditFamily.plan(st, i); if (!planned.ok) return st;
    const op = planned.operation;
    const key = `${op.selector.afterParagraph}\u0000${op.selector.ordinal}`;
    const stored = rows[key];
    if (stored === undefined) return st; // the slot does not resolve from the stored document -- never a guess
    if (stored === NOT_A_TEXTBOX) { changed = true; return { ...st, storedTextboxAutofitNotATextbox: true }; }
    const wantType = AUTOFIT_OOXML_OF[op.autofit];
    if (!stored || stored.type !== wantType) return st;
    changed = true; return { ...st, storedTextboxAutofitHold: true };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * Structured image addressing: every image intent of a task that names its image by the STRUCTURED id (selector.imageId) is resolved HERE, against the saved package the write starts from -- the id is the stored wp:docPr@id + the part, so the
 * resolution is (part, n-th image of the part, count, extent), set on the selector as the internal `imageRef` the image family confirms against the FRESH live read (image.cjs targetRow). An id that is malformed / unknown / not unique,
 * a part the package does not hold, an unreadable package and a changed document state (`idAnchor`) are NAMED refusals BEFORE any session opens. Steps without an imageId are returned untouched (same objects).
 * -> { ok: true, task } | { ok: false, stepIndex, intent, reason }
 */
const IMAGE_ID_INTENTS = Object.freeze(['set_image_size', 'set_image_position', 'set_image_wrap', 'set_image_wrap_distances', 'delete_image', 'replace_image', 'set_z_order']);
const hasImageIdSelector = st => !!st && IMAGE_ID_INTENTS.includes(st.intent) && !!st.selector && typeof st.selector === 'object' && st.selector.imageId !== undefined;
function resolveImageIdSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  if (!steps.some(hasImageIdSelector)) return { ok: true, task };
  let stored = null;
  if (packageBytes) {
    const text = name => { const x = extractZipEntryOrNull(packageBytes, name); return x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); };
    const doc = text('word/document.xml'); const rels = text('word/_rels/document.xml.rels');
    stored = imageIdXml.storedImageParts(doc, rels === null ? undefined : rels, text);
  }
  const out = [];
  for (let i = 0; i < steps.length; i += 1) {
    const st = steps[i];
    if (!hasImageIdSelector(st)) { out.push(st); continue; }
    const res = packageBytes ? imageIdXml.resolveImageId(stored, st.selector.imageId, st.selector.idAnchor) : { ok: false, reason: 'image-id-needs-the-saved-package: no broker package source / before-package' };
    if (!res.ok) return { ok: false, stepIndex: i, intent: st.intent, reason: res.reason };
    out.push({ ...st, selector: { ...st.selector, imageRef: res.ref } });
  }
  return { ok: true, task: { ...task, steps: out } };
}

/**
 * GH #466 U1-G8 retry: a set_table_dimensions step that asks ONLY rowFlags has no live read, so its classify always said APPLY -- and a RETRY of an already-stored request wrote nothing, so the save barrier waited for a
 * version change that cannot come (LIVE: 'task-persistence-barrier-failed'). Here the BEFORE package this write already holds (the pre-write census read) is asked: when the target table is found exactly once and EVERY requested row's stored
 * w:cantSplit already equals the request, the step is marked storedRowFlagsHold (INTERNAL) and the family classifies it SATISFIED -- the existing pre-dispatch SATISFIED path, no session write, no barrier. Any doubt (no package, unreadable
 * XML, table not found / ambiguous, a row out of range, any value different) leaves the step UNTOUCHED, so the ordinary APPLY path runs exactly as before -- it never guesses.
 */
function resolveStoredRowFlagsSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const only = st => !!st && st.intent === 'set_table_dimensions' && st.rowFlags !== undefined && st.rowHeights === undefined && st.columnWidths === undefined && st.layout === undefined && st.storedRowFlagsHold === undefined;
  if (!packageBytes || !steps.some(only)) return task;
  let tables = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); tables = x === null ? null : (storedTableProps(typeof x === 'string' ? x : x.toString('utf8')).tables || null); } catch { tables = null; }
  if (!Array.isArray(tables)) return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!only(st)) return st;
    const planned = tableDimensionsFamily.plan(st, i); if (!planned.ok) return st;
    const at = tablePropsStoredFamily.locate(tables, planned.operation); if (!at.ok) return st;
    const rows = tables[at.ti].rows;
    const holds = planned.operation.fields.rowFlags.every(f => rows[f.row] && (rows[f.row].cantSplit === true) === f.cantSplit);
    if (!holds) return st;
    changed = true; return { ...st, storedRowFlagsHold: true };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * GH #504 FINAL ROUND, follow-up (LIVE finding, release-acceptance round against the deployed
 * engine): the published above-7 split_table_cell refusal (`split-cols-above-7-needs-fixed-
 * layout`, table-merge-split.cjs's splitColsCapGuard) is reached from classify(), INSIDE the
 * editor session -- the SAME re-save-on-refusal class GH #466 U1-G8's checkStoredTableRowTargets
 * already fixed for set_table_dimensions: the live engine re-saves the file when that session
 * closes even though nothing changed, so a FAIL_CLOSED refusal was no longer byte-identical
 * (measured twice, both runs: key_not_rotated=false AND file_byte_identical=false). The
 * determination resolveStoredSplitColsSteps already makes before dispatch (is the target TABLE's
 * stored layout `fixed`?) is asked a SECOND time here, from the SAME BEFORE package, and when it
 * is DEFINITELY not fixed AND the request is not already satisfied by the stored grid (the SAME
 * shape table-merge-split.cjs's own splitClaim checks live, mirrored here on the stored cell
 * text), the step is refused PRE_DISPATCH, named, before any session opens.
 *
 * Narrow by construction, never a guess: the located target table's OWN top-level `<w:tbl>`
 * element (never another table in the document -- a merge elsewhere does not move this table's
 * logical columns, and the function's own first try refused that case too broadly: the harness's
 * own earlier rounds leave a `w:gridSpan` behind on an UNRELATED table from an earlier split's
 * reflow, which blinded the later round's refusal entirely) must carry NO `w:gridSpan` and NO
 * `w:vMerge` anywhere in ITS OWN slice -- without that guarantee, a cell's PHYSICAL position in
 * its row is not provably its LOGICAL grid column there, and this function has no live grid
 * reader to tell a never-merged cell from a merged one; it defers (returns null) instead of
 * guessing. An unreadable package / document.xml ALSO defers (unlike the live classify() read,
 * which comes from the open session, not from this package, an unreadable stored copy says
 * nothing about what the live read would find) -- the ordinary CLASSIFICATION-stage path remains
 * the authoritative check for every case this function declines to answer: an ambiguous or
 * not-found table/target cell, a request already within SPLIT_COLS_MEASURED, a fixed-layout
 * table, or a request the stored grid already satisfies (every one of the requested new cells
 * already exists, empty, following the target -- the idempotent-retry case, which this function
 * must never refuse away).
 */
function topLevelTableSlice(documentXml, ti) {
  const toks = [...documentXml.matchAll(/<w:tbl(?=[\s>])[^>]*>|<\/w:tbl>/g)];
  let depth = 0; let idx = -1; let start = null;
  for (const tok of toks) {
    if (tok[0].charAt(1) === '/') {
      depth -= 1;
      if (depth === 0 && idx === ti) return documentXml.slice(start, tok.index + tok[0].length);
    } else {
      if (depth === 0) { idx += 1; if (idx === ti) start = tok.index; }
      depth += 1;
    }
  }
  return null;
}
function checkStoredSplitColsCeiling(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  if (!packageBytes || steps.length === 0 || !steps.every(st => st && st.intent === 'split_table_cell')) return null;
  let documentXml = null; let tables = null;
  try {
    const x = extractZipEntryOrNull(packageBytes, 'word/document.xml');
    documentXml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8'));
    tables = documentXml === null ? null : (storedTableProps(documentXml).tables || null);
  } catch { documentXml = null; tables = null; }
  if (documentXml === null || !Array.isArray(tables)) return null;
  for (let i = 0; i < steps.length; i += 1) {
    const planned = tableMergeSplitFamily.plan(steps[i], i); if (!planned.ok) return null;
    const op = planned.operation;
    if (op.splitCols === 1 || tableMergeSplitFamily.SPLIT_COLS_MEASURED.includes(op.splitCols)) continue;
    const at = tablePropsStoredFamily.locate(tables, { tableAnchor: op.tableAnchor, anchorText: op.targetText, intent: 'format_table' });
    if (!at.ok) return null;
    const t = tables[at.ti];
    if (t.layout === 'fixed') continue;
    const slice = topLevelTableSlice(documentXml, at.ti);
    if (slice === null || slice.includes('<w:gridSpan') || slice.includes('<w:vMerge')) return null;
    const hits = [];
    t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => { if (c.text === op.targetText) hits.push([ri, ci]); }));
    if (hits.length !== 1) return null;
    const [ri0, ci0] = hits[0];
    let satisfied = true;
    for (let dr = 0; dr < op.splitRows && satisfied; dr += 1) {
      for (let dc = 0; dc < op.splitCols; dc += 1) {
        if (dr === 0 && dc === 0) continue;
        const row = t.rows[ri0 + dr];
        const cell = row ? row.cells[ci0 + dc] : null;
        if (!cell || cell.text !== '') { satisfied = false; break; }
      }
    }
    if (satisfied) return null;
    return { stepIndex: i, reason: `split-cols-above-7-needs-fixed-layout (${op.splitCols} column split requested, the stored table is not fixed-layout)` };
  }
  return null;
}

/**
 * GH #504, FINAL ROUND: split_table_cell's new-split column ceiling above the plain [1..7] set,
 * from the BEFORE package's stored TABLE-level layout. The published splitCols maximum is widened
 * to 10 (docx-write-tools.cjs SPLIT_COLS), but table-merge-split.cjs's own W05-3 new-split guard
 * (SPLIT_COLS_MEASURED, [1..7]) is UNCHANGED for an auto-layout table -- a value above 7 only ever
 * APPLYs when the target table's BEFORE package stores `<w:tblPr><w:tblLayout w:type="fixed">`.
 * (An earlier round modeled this as a per-cell stored-width cap; that model measured a numeric
 * threshold that the LIVE evidence never actually exercised -- ApiTable.SetWidth stores the
 * TABLE's own width, not any cell's `w:tcW` -- and a follow-up LIVE round showed the real
 * determinant is the layout mode, not a width: a fixed-layout table cut cleanly from 585 twips/
 * column up to 10 columns, with no measured failure at any width. Retired per the owner's
 * standing "no arbitrary limit" instruction.) Here the BEFORE package this write already holds
 * (the pre-write census read) is asked, exactly once per step: when the target TABLE resolves (by
 * its tableAnchor + the target cell's full text, the same identity the family's own plan() uses),
 * the step is annotated with `storedSplitColsFixedLayout` -- true when the stored layout is
 * exactly `fixed`, else false. The family's classifySplit() reads this flag (never a caller-
 * supplied value: STEP_KEYS there treats it as INTERNAL) and APPLYs above 7 only when it is true,
 * FAIL_CLOSEd named (`split-cols-above-7-needs-fixed-layout`) otherwise, BEFORE any session opens.
 * Any doubt (no package, unreadable XML, a step that does not plan, the table not found/
 * ambiguous) leaves the step UNTOUCHED (`storedSplitColsFixedLayout` stays undefined), so the
 * ordinary [1..7] path runs exactly as before -- it never guesses.
 */
function resolveStoredSplitColsSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const only = st => !!st && st.intent === 'split_table_cell' && st.storedSplitColsFixedLayout === undefined;
  if (!packageBytes || !steps.some(only)) return task;
  let tables = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); tables = x === null ? null : (storedTableProps(typeof x === 'string' ? x : x.toString('utf8')).tables || null); } catch { tables = null; }
  if (!Array.isArray(tables)) return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!only(st)) return st;
    const planned = tableMergeSplitFamily.plan(st, i); if (!planned.ok) return st;
    const op = planned.operation;
    const at = tablePropsStoredFamily.locate(tables, { tableAnchor: op.tableAnchor, anchorText: op.targetText, intent: 'format_table' });
    if (!at.ok) return st;
    changed = true; return { ...st, storedSplitColsFixedLayout: tables[at.ti].layout === 'fixed' };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * GH #424 WRITE no-op retry (a second LIVE testing window): a set_page_setup step that asks ONLY `pageNumbering` has no live read (pageNumbering has no public getter), so classify always said APPLY -- and a
 * NO-OP (the requested format already the stored one, or continueFromPrevious already true with no stored start) wrote nothing, so the save barrier waited for a version change that cannot come (LIVE:
 * 'task-persistence-barrier-failed') -- the SAME class GH #466 U1-G8's rowFlags retry already fixed above. Here the BEFORE package this write already holds (the pre-write census read) is asked: when the target
 * section's stored <w:pgNumType> ALREADY holds exactly the requested format (section-pgnum-xml.cjs's own `format: null` meaning NO fmt attribute = the engine's no-attribute-means-decimal contract, GH #424 WRITE's
 * own F1 fix) AND/OR ALREADY has no stored start (when continueFromPrevious is requested), the step is marked storedPageNumberingHold (INTERNAL) and the family classifies it SATISFIED -- the existing pre-dispatch
 * SATISFIED path, no session write, no barrier. Any doubt (no package, unreadable XML, section count mismatch, a requested sub-field NOT already matching) leaves the step UNTOUCHED, so the ordinary APPLY path runs
 * exactly as before -- it never guesses.
 */
function resolveStoredPageNumberingSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const only = st => !!st && st.intent === 'set_page_setup' && st.pageNumbering !== undefined && st.size === undefined && st.margins === undefined && st.columns === undefined && st.startPageNumber === undefined && st.type === undefined && st.headerDistance === undefined && st.footerDistance === undefined && st.storedPageNumberingHold === undefined;
  if (!packageBytes || !steps.some(only)) return task;
  let sections = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); sections = x === null ? null : (storedSectionPageNumbers(typeof x === 'string' ? x : x.toString('utf8')).sections || null); } catch { sections = null; }
  if (!Array.isArray(sections)) return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!only(st)) return st;
    const planned = pageSetupFamily.plan(st, i); if (!planned.ok) return st;
    const op = planned.operation;
    if (sections.length !== op.sectionCount || op.sectionIndex < 0 || op.sectionIndex >= sections.length) return st;
    const sec = sections[op.sectionIndex];
    const pn = op.fields.pageNumbering;
    if (pn.format !== undefined && (sec.format === null ? 'decimal' : sec.format) !== pn.format) return st;
    if (pn.continueFromPrevious === true && sec.start !== null) return st;
    changed = true; return { ...st, storedPageNumberingHold: true };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * GH #453 "B" no-op retry (a LIVE finding): a format_chart
 * step that asks ONLY `markers` (the group marker switch) and/or series[].marker (symbol/sizePt
 * -- never fill/line/dataLabels, which DO carry live-session semantics of their own) has NO live
 * read for either field (chart-format.cjs's own "RECORDED, never judged" commandBody discipline),
 * so classify always said APPLY for it too -- and a RETRY of an already-stored request wrote
 * nothing, so the save barrier waited for a version change that cannot come (LIVE:
 * 'task-persistence-barrier-failed'/'forceSave-unavailable', the SAME class GH #466 U1-G8's
 * rowFlags retry and GH #424 WRITE's pageNumbering F1/F4 already fixed above). Here the BEFORE
 * package this write already holds (the pre-write census read) is asked: the step's own anchor/
 * ordinal is resolved to a chart index PURELY from the stored document.xml
 * (storedChartIndexByAnchor, never a live read), and the chart's own stored format is re-judged
 * by the family's OWN storedMismatches -- the SAME function classify and the post-save verify
 * already use, so there is no separate comparison semantic to drift. When every requested part
 * ALREADY matches (storedMismatches returns []), the step is marked storedChartMarkerHold
 * (INTERNAL) and the family classifies it SATISFIED -- the existing pre-dispatch SATISFIED path,
 * no session write, no barrier. Any doubt (no package, unreadable XML, ambiguous/broken anchor
 * chain, an unresolvable chart format, any part NOT already matching) leaves the step UNTOUCHED,
 * so the ordinary APPLY path runs exactly as before -- it never guesses.
 */
function resolveStoredChartMarkerSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const markerOnlySeries = s => s && typeof s === 'object' && s.marker !== undefined && s.fill === undefined && s.line === undefined && s.dataLabels === undefined;
  const only = st => {
    if (!st || st.intent !== 'format_chart' || st.storedChartMarkerHold !== undefined) return false;
    if (st.title !== undefined || st.legend !== undefined) return false;
    // GH #453 C U2: a value-axis-SCALE-only axes block (min / max / majorUnit / minorUnit) and the clustered-column `bar` are Bridge-only, no-live-read fields exactly like markers -- a retry whose request the saved package already stores is a no-op SATISFIED, never a write that cannot advance the version.
    const scaleOnlyAxes = st.axes !== undefined && st.axes && typeof st.axes === 'object' && Object.keys(st.axes).every(k => k === 'val') && st.axes.val && typeof st.axes.val === 'object' && Object.keys(st.axes.val).length > 0 && Object.keys(st.axes.val).every(k => ['min', 'max', 'majorUnit', 'minorUnit'].includes(k));
    if (st.axes !== undefined && !scaleOnlyAxes) return false;
    const series = Array.isArray(st.series) ? st.series : [];
    if (st.markers === undefined && series.length === 0 && !scaleOnlyAxes && st.bar === undefined) return false;
    return series.every(markerOnlySeries);
  };
  if (!steps.some(only)) return task;
  const stored = storedChartFormats(packageBytes);
  if (!stored || !Array.isArray(stored.charts)) return task;
  let documentXml = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); documentXml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); } catch { documentXml = null; }
  if (documentXml === null) return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!only(st)) return st;
    const planned = chartFormatFamily.plan(st, i); if (!planned.ok) return st;
    const op = planned.operation;
    const chartIndex = storedChartIndexByAnchor(documentXml, op.selector.afterParagraph, op.selector.ordinal);
    if (chartIndex === null || chartIndex < 0 || chartIndex >= stored.charts.length) return st;
    const format = stored.charts[chartIndex];
    if (!format || typeof format !== 'object') return st; // a named gap string -- never treated as a match
    if (chartFormatFamily.storedMismatches(op, format).length !== 0) return st;
    changed = true; return { ...st, storedChartMarkerHold: true };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * GH #453 D U2: the SAME no-op retry hold as resolveStoredChartMarkerSteps above, for set_chart_data: a data write the SAVED BEFORE package already stores (every requested cache part AND the embedded workbook agreeing, the family's
 * OWN storedMismatches) is marked storedChartDataHold (INTERNAL) and classifies SATISFIED before any dispatch -- a no-op write never advances the document version, so the persistence barrier that waits for one cannot succeed.
 * Any doubt (no package, unreadable XML, an ambiguous anchor, an unreadable format, any part NOT already matching) leaves the step UNTOUCHED -- the ordinary APPLY path runs exactly as before; it never guesses.
 */
function resolveStoredChartDataSteps(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  const wanted = st => !!st && st.intent === 'set_chart_data' && st.storedChartDataHold === undefined;
  if (!steps.some(wanted)) return task;
  const stored = storedChartFormats(packageBytes);
  if (!stored || !Array.isArray(stored.charts)) return task;
  let documentXml = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); documentXml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); } catch { documentXml = null; }
  if (documentXml === null) return task;
  let changed = false;
  const out = steps.map((st, i) => {
    if (!wanted(st)) return st;
    const planned = chartDataFamily.plan(st, i); if (!planned.ok) return st;
    const op = planned.operation;
    const chartIndex = storedChartIndexByAnchor(documentXml, op.selector.afterParagraph, op.selector.ordinal);
    if (chartIndex === null || chartIndex < 0 || chartIndex >= stored.charts.length) return st;
    const format = stored.charts[chartIndex];
    if (!format || typeof format !== 'object') return st; // a named gap string -- never treated as a match
    if (chartDataFamily.storedMismatches(op, format).length !== 0) return st;
    changed = true; return { ...st, storedChartDataHold: true };
  });
  return changed ? { ...task, steps: out } : task;
}

/**
 * GH #466 U1-G4: the SAME pre-dispatch discipline for a set_group_position target: the stored chain walk (chart-chain-xml.cjs storedDrawingChain, class 'group') over the BEFORE package this write already
 * holds -- a target that cannot resolve, and a group that is not FLOATING (only floating groups were measured), is a named refusal BEFORE any session opens, the file byte-identical. Only when EVERY step is a set_group_position
 * (no step can create / move / dissolve a group before it); any doubt (no package, unreadable body, unplannable step) -> null and the live walk decides. Returns null | { stepIndex, reason }.
 */
function checkStoredGroupPositionTargets(task, packageBytes) {
  const steps = (task && Array.isArray(task.steps)) ? task.steps : [];
  if (!packageBytes || steps.length === 0 || !steps.every(st => st && st.intent === 'set_group_position')) return null;
  let xml = null;
  try { const x = extractZipEntryOrNull(packageBytes, 'word/document.xml'); xml = x === null ? null : (typeof x === 'string' ? x : x.toString('utf8')); } catch { xml = null; }
  if (xml === null) return null;
  for (let i = 0; i < steps.length; i += 1) {
    const planned = groupPositionFamily.plan(steps[i], i); if (!planned.ok) return null;
    const sel = planned.operation.selector;
    const walk = storedDrawingChain(xml, String(sel.afterParagraph).replace(/\s+/g, ' ').trim(), sel.ordinal, 'group');
    if (walk.ok === null) return null;
    if (walk.ok === false) return { stepIndex: i, reason: `group-position-target-unresolved-in-saved-package (${walk.reason})` };
    if (walk.placement !== 'anchor') return { stepIndex: i, reason: `group-position-requires-floating-group (the stored group is ${walk.placement === null ? 'of an unreadable placement' : walk.placement})` };
  }
  return null;
}

// ---- execution (the docx mirror of createWriteExecution) -------------------------------------------------

// GH #261 2/2 (RELEASED by #261c): the header-footer family's own resolve() (via
// docxAdapter.resolveTarget) already classifies a flag-off title/even write as safely
// activatable -- shapeGuard()'s activationGuard() (families/header-footer.cjs:146-159) proves
// every UNREQUESTED slot it would also switch is provably unchanged first, and the activation
// write itself (SetTitlePage/SetEvenAndOddHdrFtr, header-footer.cjs:306-308) goes through the
// SAME __eoB21Variant bridge call (commandBody, header-footer.cjs:279-286) the write-side
// re-check already uses for the already-active case. #261 (this file's prior state) refused the
// OFF -> ON transition here with a resolveTarget wrapper (withActivationRefused) pending a
// stored LIVE PASS for that bridge path -- #261b supplied it
// (test/live/docx-hf-activation-bridge-readback-probe.live.cjs, g261bv2: the bridge reports the
// new state immediately after activation, persists across save+reopen, and matches the raw
// internal getter exactly, on both the activated section and an untouched one). The wrapper is
// therefore removed: `docxAdapter` is passed to `withSession` unwrapped, and the adapter's own,
// owner-approved (M5) activation rule is the only gate left -- unchanged, since header-footer.cjs
// itself was never modified by #261 or #261c.

/**
 * createDocxWriteExecution({ configSource, browsersPath, gate, runtime, loadPlaywright, createDriver, reuse,
 * keyRotation }) -> execute(v). GH #220 1/2: the GH #100 warm-session path is wired the SAME way
 * write-tools.cjs's createWriteExecution wires it for xlsx -- `warmSessionOptions` (write-tools.cjs, exported
 * unchanged for this reuse, GH #220 design doc section 3) builds the `reuse` object `withSession` consumes;
 * absent (the default, `reuse: null`) or with a disabled registry, nothing below changes from the pre-#220
 * shape: no health/documentKey/release call, no extra config fetch, every call opens and closes its own
 * session exactly as before -- a caller that never passes `reuse` sees NO behaviour change.
 * GH #76 MODEL 1 DOCX port (owner decision "A", docs/UNCERTAIN-READBACK-DESIGN.md): `verifyStoredContent`
 * wired the SAME way write-tools.cjs's createWriteExecution wires it for xlsx -- `preKey` is fetched ONLY on a
 * verifying call (never an unconditional extra config fetch: `test/acceptance/gh220-docx-write-lifecycle.
 * test.cjs`'s own config-fetch-count assertions depend on this), a verifying call never offers or takes a warm
 * session (the SAME race xlsx's own comment names), and `runDocxStoredContentVerify` runs strictly AFTER the
 * write's own lease is released (never two sessions on the same file at once).
 * `gate`/`runtime` are shared, single process-wide limits with the xlsx path when the caller passes the
 * SAME objects (design doc section 5: "egyetlen folyamat-szintű korlát mindkét formátumra"); `reuse.registry`
 * is a THIRD object a future wiring unit may or may not share across formats -- see the design doc's own
 * section on the reuse-key safety of doing so.
 */
function createDocxWriteExecution({ configSource, browsersPath, gate = createSessionGate(), runtime = null, loadPlaywright = null, createDriver = productDriver, reuse = null, keyRotation = {}, timeoutMs, commandTimeoutMs, corePropertiesSource = null, restoreStepOptions = null, onTiming = null, fontCheckSource = null } = {}) {
  const rt = runtime || (loadPlaywright ? { check: () => ({ ok: true }), load: loadPlaywright } : createBrowserRuntime({ browsersPath }));
  return async function execute(v) {
    const verifying = v.task.verifyStoredContent === true;
    // GH #479 U10.7: a task with an exempt-intent step is read back in a fresh session after the save (like a verifying call: preKey, no warm session)
    const pendingFsv = taskHasPendingRevisionExemptStep(v.task);
    const lease = gate.tryEnter();
    if (!lease) return Object.freeze({ ok: false, stage: 'ADMISSION', code: 'BUSY', reason: `an editor session is active (MAX_ACTIVE_SESSIONS_PER_PROCESS=${gate.max}); retry after it closes`, dispatched: false });
    let r; let preKey = null; let final = null;
    // GH #483 U4 (part 3) + GH #485 U2b: read BEFORE the session below opens / the task's own save
    // happens, so this is genuinely the PRE-write count -- ONE broker fetch for BOTH censuses (see
    // countDocxPrewriteCensus's own header comment for why a failure here is swallowed, never
    // surfaced as a write failure).
    const { preNoProofCount, preExternalImageCount, prePackageBytes } = await countDocxPrewriteCensusWithPackage(corePropertiesSource, v.fileId);
    try {
      // structured image addressing: a structured image id is resolved against the saved package this write starts from, BEFORE any session opens (a named refusal, nothing dispatched)
      const idRes = resolveImageIdSteps(v.task, prePackageBytes);
      if (!idRes.ok) return Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code: WRITE_ERRORS.REFUSED_PRE_MUTATION, reason: `step ${idRes.stepIndex}: ${idRes.intent} ${idRes.reason}`, dispatched: false, wholeTask: true, stepIndex: idRes.stepIndex, intent: idRes.intent });
      if (idRes.task !== v.task) v = Object.freeze({ ...v, task: idRes.task });
      { const gp = checkStoredGroupPositionTargets(v.task, prePackageBytes); if (gp) return Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code: WRITE_ERRORS.REFUSED_PRE_MUTATION, reason: `step ${gp.stepIndex}: set_group_position ${gp.reason}`, dispatched: false, wholeTask: true, stepIndex: gp.stepIndex, intent: 'set_group_position' }); }
      { const cp = checkStoredChartPositionTargets(v.task, prePackageBytes); if (cp) return Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code: WRITE_ERRORS.REFUSED_PRE_MUTATION, reason: `step ${cp.stepIndex}: set_chart_position ${cp.reason}`, dispatched: false, wholeTask: true, stepIndex: cp.stepIndex, intent: 'set_chart_position' }); }
      { const tr = checkStoredTableRowTargets(v.task, prePackageBytes); if (tr) return Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code: WRITE_ERRORS.REFUSED_PRE_MUTATION, reason: `step ${tr.stepIndex}: set_table_dimensions ${tr.reason}`, dispatched: false, wholeTask: true, stepIndex: tr.stepIndex, intent: 'set_table_dimensions' }); }
      { const sc = checkStoredSplitColsCeiling(v.task, prePackageBytes); if (sc) return Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code: WRITE_ERRORS.REFUSED_PRE_MUTATION, reason: `step ${sc.stepIndex}: split_table_cell ${sc.reason}`, dispatched: false, wholeTask: true, stepIndex: sc.stepIndex, intent: 'split_table_cell' }); } // GH #504 follow-up: the stored-layout split-column ceiling refusal, moved before any session opens
      { const hold = resolveStoredRowFlagsSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); }
      { const hold = resolveStoredSplitColsSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); } // GH #504: the stored-table-layout split-column ceiling
      { const hold = resolveStoredPageNumberingSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); }
      { const hold = resolveStoredChartMarkerSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); }
      { const hold = resolveStoredChartDataSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); } // GH #453 D U2
      // GH #441 U-AF2: the SAME no-op retry hold class as GH #466 U1-G8 /
      // GH #424 WRITE -- an autofit-ONLY request the BEFORE package already stores is marked
      // SATISFIED before any session opens, never dispatched, so the save barrier never waits
      // for a version change a true no-op cannot produce.
      { const hold = resolveStoredTextboxAutofitSteps(v.task, prePackageBytes); if (hold !== v.task) v = Object.freeze({ ...v, task: hold }); }
      const ready = rt.check();
      if (!ready.ok) return { ok: false, stage: 'RUNTIME', code: ready.code || 'BROWSER_RUNTIME_UNAVAILABLE', reason: ready.detail, dispatched: false };
      if ((verifying || pendingFsv) && configSource && typeof configSource.getEditorConfig === 'function') {
        try { const cfg = await configSource.getEditorConfig({ fileId: v.fileId, operation: 'WRITE' }); preKey = cfg && cfg.document ? cfg.document.key : null; } catch { preKey = null; }
      }
      // GH #480 U4b kor2 (review point 4): the SAME corePropertiesSource this
      // function already uses above for countDocxPrewriteCensusWithPackage, now also threaded
      // into the driver so enrichObservation's package read uses the SAME broker transport, not
      // the document.url fetch the LIVE run measured as never-proven -- the two reads stay
      // separate calls (this fix does not merge them), only their source is now shared.
      const driver = productWriteDriver(createDriver('docx', { configSource, loadPlaywright: rt.load, timeoutMs, commandTimeoutMs, corePropertiesSource }));
      lease.track(driver);
      const warm = (verifying || pendingFsv) ? null : warmSessionOptions(reuse, configSource, v.fileId, lease);
      const options = { driver, fileId: v.fileId, ...(warm ? { reuse: warm } : {}) };
      final = await withSession(options, docxAdapter, createExecutor(v.task, { strategy: 'batch' }));
      // GH #416 U1: a timing hook must never change the answer -- it is called after the result
      // exists and its failure is swallowed, the SAME discipline write-tools.cjs's own xlsx path
      // already follows for its GH #76 onTiming. Absent (the default) changes nothing below.
      if (onTiming) { try { onTiming(timingOf(final, v)); } catch { /* best-effort */ } }
      r = mapExecutionResult(final, v, 'docx_execute_task');
      // GH #466 U1-G0: the live-verify readback of every operation (additive); the saved-package values overlay it below
      r = applyReadback(r, final, v);
    } finally {
      lease.release();
    }
    r = applyTocMayBeStale(r, final);
    r = applyCommentPendingRevisionNotMeasured(r, final);
    r = applyPendingRevisionPreservationEvidence(r, final);
    r = applyPendingRevisionFreshSession(r, await runPendingRevisionFreshSessionVerify({ v, r, final, preKey, configSource, createDriver, loadPlaywright: rt.load, gate, keyRotation, timeoutMs, commandTimeoutMs }));
    const fsv = await runRejectAllFreshSessionVerify({ v, final, configSource, createDriver, loadPlaywright: rt.load, gate, timeoutMs, commandTimeoutMs });
    r = applyFreshSessionVerify(r, fsv);
    const sv = await runDocxStoredContentVerify({ v, r, preKey, configSource, createDriver, loadPlaywright: rt.load, gate, keyRotation, timeoutMs, commandTimeoutMs });
    r = applyNoProofDroppedWarning(applyStoredContentVerify(r, sv), preNoProofCount);
    r = applyLinkedImageWarning(r, preExternalImageCount);
    // GH #497 U2: put the linked images back (in place), THEN check what is stored -- a restore that did not happen leaves the loss check to name what the save left
    const lir = await restoreLinkedImagesAfterWrite({ source: corePropertiesSource, fileId: v.fileId, preBytes: prePackageBytes, persistenceState: r.persistence && r.persistence.state, ...(restoreStepOptions || {}) });
    r = applyLinkedImageRestore(r, lir);
    const llc = await runLinkedImageLossCheck({ corePropertiesSource, v, r, preExternalImageCount });
    r = applyLinkedImageLossCheck(r, llc);
    // GH #444 U3: name the connector bindings the engine's save drops (observed from the saved package, never derived)
    r = applyConnectorBindingsLoss(r, await runConnectorBindingsCheck({ corePropertiesSource, v, r, prePackageBytes }));
    // GH #453 U2: every requested chart format part is re-judged from the SAVED package (and the other charts' format must not have moved)
    r = applyChartFormatStoredVerify(r, await runChartFormatStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #445 U3: the group / ungroup state is re-judged from the SAVED package (the GH #446 groups reader), names and page rectangles included
    r = applyDrawingGroupStoredVerify(r, await runDrawingGroupStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #455 U2: the page break is re-judged from the SAVED package (exactly one new break at the end of the anchor; no other paragraph moved)
    r = applyPageBreakStoredVerify(r, await runPageBreakStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #455 U2b: a set_page_setup `type` is re-judged from the SAVED package (the addressed section holds the requested type; every other section's type and the count unchanged)
    r = applySectionTypeStoredVerify(r, await runSectionTypeStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #464 U1c-b: a set_page_setup `headerDistance` / `footerDistance` is re-judged from the SAVED package (the addressed section's own <w:pgMar> header / footer; every other distance and the count unchanged)
    r = applySectionDistanceStoredVerify(r, await runSectionDistanceStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G1: a set_page_setup arbitrary `size` ({ widthTwips, heightTwips }) is re-judged from the SAVED package (the addressed section's own <w:pgSz> w / h / orient; margins and every other section unchanged, by value)
    r = applySectionSizeStoredVerify(r, await runSectionSizeStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G12: a set_page_setup unequal `columns` is re-judged from the SAVED package (the addressed section holds num / equalWidth 0 / the widths and gaps; every other section's cols and the size / margins unchanged); an equal layout that keeps stale <w:col> children is WARNED, never refused
    r = applySectionColumnsStoredVerify(r, await runSectionColumnsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G7 / U1-G8: a format_table `alignment` / `cellSpacingTwips` and a format_table_cell `verticalAlign` are re-judged from the SAVED package (the target table / cell holds the request; every other stored table property and text unchanged)
    r = applyTablePropsStoredVerify(r, await runTablePropsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G6 / U1-G11: the format_text paragraph fields of a table-cell text / a header / a footer write are re-judged from the SAVED package (the target paragraph(s) hold the request; every other paragraph unchanged)
    r = applyParagraphPropsStoredVerify(r, await runParagraphPropsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #424 U1d: a set_page_setup `startPageNumber` is re-judged from the SAVED package (the addressed section's own <w:pgNumType w:start>; every other start / fmt and the count unchanged)
    r = applySectionStartStoredVerify(r, await runSectionStartStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #424 WRITE: a set_page_setup `pageNumbering` is re-judged from the SAVED package (the SAME <w:pgNumType> element -- the addressed section's own fmt and/or a cleared start; every other start / fmt and the count unchanged). The ONLY proof this capability has (no live readback).
    r = applySectionPageNumberingStoredVerify(r, await runSectionPageNumberingStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G5: the wrap distances are re-judged from the SAVED package (the target anchor holds the four values; every other anchor unchanged)
    r = applyWrapDistancesStoredVerify(r, await runWrapDistancesStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G3: a set_chart_position wrap / position is re-judged from the SAVED package (the target chart holds the request; every other drawing and text unchanged)
    r = applyChartPositionStoredVerify(r, await runChartPositionStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G4: a set_group_position wrap / position / size is re-judged from the SAVED package (the target group holds the request; every other drawing and text unchanged)
    r = applyGroupPositionStoredVerify(r, await runGroupPositionStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G9: a part-addressed image size / position is re-judged from the SAVED package (only the addressed part changed; its image holds the request)
    r = applyImagePartStoredVerify(r, await runImagePartStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #443 U2b: a set_shape_line headEnd/tailEnd write is re-judged from the SAVED package (the target line's a:headEnd/a:tailEnd type/w/len match the request; the other end, the line's own colour/width, and every other line unchanged)
    r = applyLineEndsStoredVerify(r, await runLineEndsStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    r = applyTextboxAutofitStoredVerify(r, await runTextboxAutofitStoredVerify({ corePropertiesSource, v, r, final, prePackageBytes }));
    // GH #466 U1-G0: the saved-package values of the section and wrap-distance verifies above replace the live readback of the same fields
    r = applyStoredReadback(r);
    // GH #447 U2h: the "at front" relativeHeight claim -- never provable in-session (z-order.cjs's own module header) -- is re-judged from the SAVED package
    r = applyZOrderStoredVerify(r, await runZOrderStoredVerify({ corePropertiesSource, v, r, final }));
    // GH #458 U1b: LAST -- the render must read the bytes AFTER the save and the linked-image restore; fail-soft, never changes ok
    return applyFontCheck(r, await runFontCheck({ fontCheckSource, v, r, final }));
  };
}

module.exports = {
  IMAGE_ID_INTENTS, checkStoredChartPositionTargets, checkStoredGroupPositionTargets, checkStoredSplitColsCeiling, checkStoredTableRowTargets, countDocxPrewriteCensus, countDocxPrewriteCensusWithPackage, createDocxWriteExecution,
  resolveImageIdSteps, resolveStoredChartDataSteps, resolveStoredChartMarkerSteps, resolveStoredPageNumberingSteps, resolveStoredRowFlagsSteps, resolveStoredSplitColsSteps, resolveStoredTextboxAutofitSteps,
};
