'use strict';

// R3b U8: the DOCX WRITE entry point -- createDocxWriteTool and every public name of the DOCX WRITE tool, with the
// identity it had before the split: the contract lives in docx-write-contract.cjs, the post-save checks in
// docx-write-verify.cjs and the execution in docx-write-execution.cjs.
const { DOCX_CONSTRAINTS, DOCX_CONSTRAINTS_ALL, DOCX_STEP_SCHEMAS, DOCX_STEP_SCHEMAS_ALL, docxIntentRefusal, docxRoutedIntents, inputSchema, validateDocxWriteRequest } = require('./docx-write-contract.cjs');
const { applyChartFormatStoredVerify, applyChartPositionStoredVerify, applyCommentPendingRevisionNotMeasured, applyConnectorBindingsLoss, applyDrawingGroupStoredVerify, applyFontCheck, applyFreshSessionVerify, applyGroupPositionStoredVerify, applyImagePartStoredVerify, applyLineEndsStoredVerify, applyLinkedImageLossCheck, applyLinkedImageRestore, applyLinkedImageWarning, applyNoProofDroppedWarning, applyPageBreakStoredVerify, applyParagraphPropsStoredVerify, applyPendingRevisionFreshSession, applyPendingRevisionPreservationEvidence, applySectionColumnsStoredVerify, applySectionDistanceStoredVerify, applySectionPageNumberingStoredVerify, applySectionSizeStoredVerify, applySectionStartStoredVerify, applySectionTypeStoredVerify, applyTablePropsStoredVerify, applyTextboxAutofitStoredVerify, applyTocMayBeStale, applyWrapDistancesStoredVerify, applyZOrderStoredVerify, countExternalImageRelationships, countStoredNoProofMarks, expectedParagraphsFromSteps, externalImageRelationshipCountInPackageBytes, noProofMarksInPackageBytes, runChartFormatStoredVerify, runChartPositionStoredVerify, runConnectorBindingsCheck, runDocxStoredContentVerify, runDrawingGroupStoredVerify, runFontCheck, runGroupPositionStoredVerify, runImagePartStoredVerify, runLineEndsStoredVerify, runLinkedImageLossCheck, runPageBreakStoredVerify, runParagraphPropsStoredVerify, runPendingRevisionFreshSessionVerify, runRejectAllFreshSessionVerify, runSectionColumnsStoredVerify, runSectionDistanceStoredVerify, runSectionPageNumberingStoredVerify, runSectionSizeStoredVerify, runSectionStartStoredVerify, runSectionTypeStoredVerify, runTablePropsStoredVerify, runTextboxAutofitStoredVerify, runWrapDistancesStoredVerify, runZOrderStoredVerify, taskHasPendingRevisionExemptStep } = require('./docx-write-verify.cjs');
const { IMAGE_ID_INTENTS, checkStoredChartPositionTargets, checkStoredGroupPositionTargets, checkStoredSplitColsCeiling, checkStoredTableRowTargets, countDocxPrewriteCensus, countDocxPrewriteCensusWithPackage, createDocxWriteExecution, resolveImageIdSteps, resolveStoredChartDataSteps, resolveStoredChartMarkerSteps, resolveStoredPageNumberingSteps, resolveStoredRowFlagsSteps, resolveStoredSplitColsSteps, resolveStoredTextboxAutofitSteps } = require('./docx-write-execution.cjs');
const { DOCX_WRITE_ALLOWLIST } = require('./docx-write-allowlist.cjs');

/** createDocxWriteTool({ execute, ...createDocxWriteExecution options }) -> { description, inputSchema, handler(args) }.
 * NOT wired into server-tools.cjs / tools.cjs EXPOSED_CAPABILITY_TOOLS in this unit (decision 3) -- calling
 * this function builds a working handler object, but nothing in the product today constructs or exposes it. */
function createDocxWriteTool({ execute = null, ...wiring } = {}) {
  const run = execute || createDocxWriteExecution(wiring);
  return {
    description: `DOCX WRITE task on a Nextcloud file as the calling requester (own credential via the broker): the canonical task { id?, steps }, run by the canonical executor. Supported intents: ${DOCX_WRITE_ALLOWLIST.join(', ') || '(none yet -- the initial release allowlist is empty)'}; any other intent or shape is refused before dispatch. A dispatched write CANNOT be cancelled: once the call is accepted it RUNS TO COMPLETION on the server even if the client times out, disconnects or sends notifications/cancelled, and its reply is still written to the connection later (a client that stopped listening never sees it). A client-side timeout therefore does NOT mean the write failed -- before resending, READ the document (docx_read) and check whether the change is already there. A resend while the first call is still running in the SAME server process is refused BUSY at once (no queue). A resend after it finished (LIVE-measured for these two intents only; for any other intent read first): an insert_paragraph_after step is answered SATISFIED and does not insert twice, while a rewrite_paragraph whose selector is only { text } and whose old text is already gone is REFUSED (rewrite-terminal-identity-insufficient-selector), NOT answered SATISFIED -- only a rewrite whose selector carries structural anchors (kind / before / after / headingPath) can be recognised as already applied. CONNECTOR BINDINGS (GH #444 U3): the editor engine does not see a connector's attachment (a:stCxn / a:endCxn in the stored word/document.xml) and drops it on EVERY save, whatever the intent. When the stored document held a bound connector before a saved write, the receipt names it in preservation.engineSaveLosses: [{ kind: 'connector-bindings-dropped-by-engine-save', count, shapes: [index, as read_shapes lists them], observed: true | false | null, remaining }] -- observed is READ from the saved package (true: fewer bound connectors are stored now; false: none were lost; null: the saved package could not be read, named in reason), never derived; a before-package that cannot be read is the named kind 'connector-bindings-unknown'. A document with no bound connector gets no such entry. The attachment is NOT restored by this tool.`,
    inputSchema: inputSchema(),
    async handler(args) {
      const v = validateDocxWriteRequest(args);
      if (!v.ok) return v;
      return run(v);
    },
  };
}

module.exports = {
  docxRoutedIntents, docxIntentRefusal, DOCX_STEP_SCHEMAS, DOCX_CONSTRAINTS, DOCX_STEP_SCHEMAS_ALL, DOCX_CONSTRAINTS_ALL, inputSchema,
  validateDocxWriteRequest, createDocxWriteExecution, createDocxWriteTool,
  // GH #76 MODEL 1 DOCX port: exported for direct, pure/narrow testing separately from the full end-to-end
  // tool handler, the same reason write-tools.cjs exports its own xlsx equivalents.
  expectedParagraphsFromSteps, runDocxStoredContentVerify, applyTocMayBeStale,
  // GH #479 U6 (owner-approved plan, four conditions reviewed and applied): exported for direct, pure/narrow
  // testing separately from the full end-to-end tool handler, the SAME reason as the GH #76 exports above.
  runRejectAllFreshSessionVerify, applyFreshSessionVerify,
  // GH #479 U8.2 v2 (code review): same reason as the exports above.
  applyCommentPendingRevisionNotMeasured,
  // GH #483 U4: same reason as the exports above.
  countStoredNoProofMarks, applyNoProofDroppedWarning,
  // GH #485 U2: same reason as the exports above.
  countExternalImageRelationships, applyLinkedImageWarning, runLinkedImageLossCheck, applyLinkedImageLossCheck,
  // GH #485 U2b: same reason as the exports above.
  noProofMarksInPackageBytes, externalImageRelationshipCountInPackageBytes, countDocxPrewriteCensus, countDocxPrewriteCensusWithPackage, applyLinkedImageRestore,
  applyPendingRevisionPreservationEvidence,
  runConnectorBindingsCheck, applyConnectorBindingsLoss, // GH #444 U3
  runChartFormatStoredVerify, applyChartFormatStoredVerify, // GH #453 U2
  runDrawingGroupStoredVerify, applyDrawingGroupStoredVerify, // GH #445 U3
  runPageBreakStoredVerify, applyPageBreakStoredVerify, // GH #455 U2
  runSectionTypeStoredVerify, applySectionTypeStoredVerify, // GH #455 U2b
  runSectionDistanceStoredVerify, applySectionDistanceStoredVerify, // GH #464 U1c-b
  runSectionSizeStoredVerify, applySectionSizeStoredVerify, // GH #466 U1-G1
  runSectionColumnsStoredVerify, applySectionColumnsStoredVerify, // GH #466 U1-G12
  resolveImageIdSteps, checkStoredChartPositionTargets, checkStoredGroupPositionTargets, checkStoredTableRowTargets, checkStoredSplitColsCeiling, resolveStoredRowFlagsSteps, resolveStoredSplitColsSteps, resolveStoredPageNumberingSteps, resolveStoredChartMarkerSteps, resolveStoredChartDataSteps, resolveStoredTextboxAutofitSteps, IMAGE_ID_INTENTS, // structured image addressing
  runTablePropsStoredVerify, applyTablePropsStoredVerify, // GH #466 U1-G7 / U1-G8
  runParagraphPropsStoredVerify, applyParagraphPropsStoredVerify, // GH #466 U1-G6 / U1-G11
  runSectionStartStoredVerify, applySectionStartStoredVerify, // GH #424 U1d
  runSectionPageNumberingStoredVerify, applySectionPageNumberingStoredVerify, // GH #424 WRITE
  runWrapDistancesStoredVerify, applyWrapDistancesStoredVerify, // GH #466 U1-G5
  runChartPositionStoredVerify, applyChartPositionStoredVerify, // GH #466 U1-G3
  runGroupPositionStoredVerify, applyGroupPositionStoredVerify, // GH #466 U1-G4
  runImagePartStoredVerify, applyImagePartStoredVerify, // GH #466 U1-G9
  runLineEndsStoredVerify, applyLineEndsStoredVerify, // GH #443 U2b
  runTextboxAutofitStoredVerify, applyTextboxAutofitStoredVerify, // GH #441 U-AF2
  runZOrderStoredVerify, applyZOrderStoredVerify, // GH #447 U2h
  runFontCheck, applyFontCheck, // GH #458 U1b
  runPendingRevisionFreshSessionVerify, applyPendingRevisionFreshSession, taskHasPendingRevisionExemptStep,
};
