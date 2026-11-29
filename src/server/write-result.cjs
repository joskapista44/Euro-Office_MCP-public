'use strict';

// R3b U2: the format-neutral WRITE result / error mapping shared by xlsx_execute_task and docx_execute_task
// (FinalTaskResult -> MCP result, the open-failure and per-step failure projections, the stored-content
// receipt merge and the phase timings). Moved verbatim from write-tools.cjs; no behaviour change.

// ---- result and error mapping (FinalTaskResult -> MCP result; no new outcome taxonomy) ----

// the write-denial names and WHERE they are decided (M11.4a.1: mapping only, no storage probing)
const WRITE_ERRORS = Object.freeze({
  ACCESS_DENIED: 'ACCESS_DENIED', // broker 403 PRODUCT_OCS_CONFIG_DENY_LEVEL/AUTHZ/... (broker-config-source.cjs), stage OPEN
  TARGET_READ_ONLY: 'TARGET_READ_ONLY', // an open WRITE config without permissions.edit, stage OPEN (before the first dispatch)
  STORAGE_WRITE_REJECTED: 'STORAGE_WRITE_REJECTED', // save completion success:false ('completion-not-successful'), stage PERSIST
  // X-M01: an EXECUTED task that did not succeed always names why (operations[].failure carries the per-step reason)
  OPERATION_FAILED: 'OPERATION_FAILED', // a step stopped the task after the session opened (the applied prefix is in operations[])
  REFUSED_PRE_MUTATION: 'REFUSED_PRE_MUTATION', // a step refused on the planning observation, before ANY dispatch (dispatch 0)
  EXECUTION_FAILED: 'EXECUTION_FAILED', // no single step failed (plan / observation / persistence stage): `reason` = the outcome
  // GH #76 MODEL 1 (owner decision 2026-10-18): verifyStoredContent:true read back the stored file and it did not
  // hold the requested post-state -- a completed proof, never reported as success (decision 3)
  STORED_CONTENT_MISMATCH: 'STORED_CONTENT_MISMATCH',
  // GH #479 U6 (owner-approved plan, four conditions reviewed and applied): a reject_all_changes step's
  // own in-session verify is known unreliable; the DEFINITIVE post-close, fresh-session read
  // (docx-write-tools.cjs's runRejectAllFreshSessionVerify) saw remaining tracked change(s) -- a
  // completed proof, never reported as success, the SAME "MISMATCH flips ok" decision
  // STORED_CONTENT_MISMATCH above already makes.
  FRESH_SESSION_REJECT_MISMATCH: 'FRESH_SESSION_REJECT_MISMATCH',
  // GH #479 U11.1b-9: the SAME definitive post-save, fresh-session read, now also for accept_all_changes steps whose in-session after-read was non-zero (the lagging read U6 measured for reject, LIVE on a TOC document):
  // the fresh session saw remaining tracked change(s) (MISMATCH, a completed proof) or could not be read at all (UNPROVEN, fail-closed: an unverified acceptance is never reported as success).
  FRESH_SESSION_ACCEPT_MISMATCH: 'FRESH_SESSION_ACCEPT_MISMATCH',
  FRESH_SESSION_ACCEPT_UNPROVEN: 'FRESH_SESSION_ACCEPT_UNPROVEN',
  // GH #479 U10.7: a step on a document with pending tracked changes passed its in-session L3, but the DEFINITIVE post-save, fresh-session read
  // (docx-write-tools.cjs's runPendingRevisionFreshSessionVerify) found the pending-revision set CHANGED against the one measured before the write --
  // a completed proof, never reported as success (the SAME "MISMATCH flips ok" decision as above).
  FRESH_SESSION_REVISION_MISMATCH: 'FRESH_SESSION_REVISION_MISMATCH',
  // GH #485 U2: the document held an externally-linked (TargetMode=External) image relationship
  // BEFORE this write, and the SAVED package's own equivalent, now-internal relationship resolves
  // to a media part that does not exist (docx-write-tools.cjs's runLinkedImageLossCheck) -- the DS
  // is KNOWN to resolve such a link on open and re-embed it on save (GH #485 U1 LIVE), and when the
  // target was unreachable the re-embed never happens: a completed proof, never reported as
  // success, the SAME "MISMATCH flips ok" decision STORED_CONTENT_MISMATCH above already makes.
  LINKED_IMAGE_LOST: 'LINKED_IMAGE_LOST',
  // GH #485 U2: the SAME pre-existing external image relationship as above, but the SAVED
  // package itself could not be read back at all -- a known-possible loss that could not be
  // CONFIRMED either way is never silently reported as success either (owner decision: "ha a
  // mentett csomag nem olvashato, NEM-MERT, nevezd meg, ne PASS").
  LINKED_IMAGE_LOSS_NOT_MEASURED: 'LINKED_IMAGE_LOSS_NOT_MEASURED',
  // GH #453 U2: a format_chart write that saved, but whose SAVED package does not hold a requested part (docx-write-tools.cjs runChartFormatStoredVerify, the GH #454 reader) -- the setter's return value
  // proves nothing, the stored chartN.xml does: a completed proof, never reported as success, the SAME "MISMATCH flips ok" decision STORED_CONTENT_MISMATCH / LINKED_IMAGE_LOST already make.
  CHART_FORMAT_NOT_STORED: 'CHART_FORMAT_NOT_STORED',
  // GH #453 U2: the SAVED package could not be read back at all (or the chart could not be located in it) -- the format could not be CONFIRMED either way: never silently reported as success.
  CHART_FORMAT_VERIFY_NOT_MEASURED: 'CHART_FORMAT_VERIFY_NOT_MEASURED',
  // GH #453 D U2: a set_chart_data write that saved, but whose SAVED package does not hold a requested data part (the stored chart cache) OR whose embedded workbook disagrees with it -- a completed proof, never reported as success; and its NOT_MEASURED twin.
  CHART_DATA_NOT_STORED: 'CHART_DATA_NOT_STORED',
  CHART_DATA_VERIFY_NOT_MEASURED: 'CHART_DATA_VERIFY_NOT_MEASURED',
  // GH #445 U3: a group_drawings / ungroup_drawing write that saved, but whose SAVED package (the GH #446 groups reader) does not hold the requested group state (one new group, exactly the requested members, their names, their page
  // rectangles; the target group gone) -- a completed proof, never reported as success. And the NOT_MEASURED twin: the saved package could not be read back / the target group id was unknown.
  DRAWING_GROUP_NOT_STORED: 'DRAWING_GROUP_NOT_STORED',
  DRAWING_GROUP_VERIFY_NOT_MEASURED: 'DRAWING_GROUP_VERIFY_NOT_MEASURED',
  // GH #455 U2: an insert_page_break write that saved, but whose SAVED package (the page-break-xml.cjs reader) does not hold exactly ONE new page break at the end of the anchor paragraph (or another paragraph's
  // break count moved) -- a completed proof, never reported as success. And the NOT_MEASURED twin: the saved package could not be read back.
  PAGE_BREAK_NOT_STORED: 'PAGE_BREAK_NOT_STORED',
  PAGE_BREAK_VERIFY_NOT_MEASURED: 'PAGE_BREAK_VERIFY_NOT_MEASURED',
  // GH #455 U2b: a set_page_setup `type` write that saved, but whose SAVED package (the section-type-xml.cjs reader) does not hold the requested break type on exactly the requested section (or another
  // section's type / the section count moved) -- a completed proof, never reported as success. And the NOT_MEASURED twin: the saved package could not be read back.
  SECTION_TYPE_NOT_STORED: 'SECTION_TYPE_NOT_STORED',
  SECTION_TYPE_VERIFY_NOT_MEASURED: 'SECTION_TYPE_VERIFY_NOT_MEASURED',
  // GH #464 U1c-b: a set_page_setup `headerDistance` / `footerDistance` write that saved, but whose SAVED package (the section-distance-xml.cjs reader) does not hold the requested value on exactly the requested section (or another distance / the section count moved) -- a completed
  // proof, never reported as success. And the NOT_MEASURED twin: the saved package could not be read back.
  SECTION_DISTANCE_NOT_STORED: 'SECTION_DISTANCE_NOT_STORED',
  SECTION_DISTANCE_VERIFY_NOT_MEASURED: 'SECTION_DISTANCE_VERIFY_NOT_MEASURED',
  // GH #466 U1-G1: a set_page_setup arbitrary `size` write that saved, but whose SAVED package (the section-size-xml.cjs reader) does not hold the requested w / h / orientation on exactly the requested section (or moved a margin / another section) is never reported as success; + the NOT_MEASURED twin.
  SECTION_SIZE_NOT_STORED: 'SECTION_SIZE_NOT_STORED',
  SECTION_SIZE_VERIFY_NOT_MEASURED: 'SECTION_SIZE_VERIFY_NOT_MEASURED',
  SECTION_COLUMNS_NOT_STORED: 'SECTION_COLUMNS_NOT_STORED',
  SECTION_COLUMNS_VERIFY_NOT_MEASURED: 'SECTION_COLUMNS_VERIFY_NOT_MEASURED',
  // GH #466 U1-G7 / U1-G8: a format_table `alignment` / `cellSpacingTwips` or a format_table_cell `verticalAlign` write that saved, but whose SAVED package (the table-props-stored-xml.cjs reader) does not hold the requested value on exactly the target table / cell (or moved another table property / a cell text) is never reported as success. And the NOT_MEASURED twin.
  TABLE_PROPS_NOT_STORED: 'TABLE_PROPS_NOT_STORED',
  TABLE_PROPS_VERIFY_NOT_MEASURED: 'TABLE_PROPS_VERIFY_NOT_MEASURED',
  // GH #466 U1-G6 / U1-G11: a format_table_cell_text / edit_header / edit_footer write with format_text PARAGRAPH fields that saved, but whose SAVED package does not hold the requested w:pPr values on the target paragraph(s) (or moved another paragraph) is never reported as success. And the NOT_MEASURED twin.
  PARAGRAPH_PROPS_NOT_STORED: 'PARAGRAPH_PROPS_NOT_STORED',
  PARAGRAPH_PROPS_VERIFY_NOT_MEASURED: 'PARAGRAPH_PROPS_VERIFY_NOT_MEASURED',
  // GH #424 U1d: a set_page_setup `startPageNumber` write that saved, but whose SAVED package (the section-pgnum-xml.cjs reader) does not hold the requested start on exactly the requested section (or another section's start / fmt / chapStyle or the section count moved) -- a completed proof,
  // never reported as success. And the NOT_MEASURED twin: the saved package could not be read back.
  SECTION_START_NOT_STORED: 'SECTION_START_NOT_STORED',
  SECTION_START_VERIFY_NOT_MEASURED: 'SECTION_START_VERIFY_NOT_MEASURED',
  // GH #424 WRITE: a set_page_setup `pageNumbering` write that dispatched, but whose SAVED package (the section-pgnum-xml.cjs reader) does not hold the requested format / continue-from-previous on exactly the requested section
  // (or another section's start / fmt / chapStyle or the section count moved) -- the ONLY proof this capability has (build-rev14.py's own design: readback is in-session only). And the NOT_MEASURED twin.
  PAGE_NUMBERING_NOT_STORED: 'PAGE_NUMBERING_NOT_STORED',
  PAGE_NUMBERING_VERIFY_NOT_MEASURED: 'PAGE_NUMBERING_VERIFY_NOT_MEASURED',
  // GH #466 U1-G5: a set_image_wrap_distances / set_shape_wrap_distances write saved but the saved package does not hold the four distances on the target anchor (or another anchor moved)
  WRAP_DISTANCES_NOT_STORED: 'WRAP_DISTANCES_NOT_STORED',
  WRAP_DISTANCES_VERIFY_NOT_MEASURED: 'WRAP_DISTANCES_VERIFY_NOT_MEASURED',
  // GH #466 U1-G3: a set_chart_position write saved but the saved package does not hold the requested wrap / position on the target chart (or another drawing / a text moved) -- never reported as success; the NOT_MEASURED twin: the saved package could not be read back
  CHART_POSITION_NOT_STORED: 'CHART_POSITION_NOT_STORED',
  CHART_POSITION_VERIFY_NOT_MEASURED: 'CHART_POSITION_VERIFY_NOT_MEASURED',
  // GH #466 U1-G4: a set_group_position write saved but the saved package does not hold the requested wrap / position / size on the target group (or another drawing / a text moved); the NOT_MEASURED twin: the saved package could not be read back
  GROUP_POSITION_NOT_STORED: 'GROUP_POSITION_NOT_STORED',
  GROUP_POSITION_VERIFY_NOT_MEASURED: 'GROUP_POSITION_VERIFY_NOT_MEASURED',
  // GH #466 U1-G9: a part-addressed set_image_size / set_image_position saved but the saved package does not show the change ONLY in the addressed part (or not at the requested size / position)
  IMAGE_PART_NOT_STORED: 'IMAGE_PART_NOT_STORED',
  IMAGE_PART_VERIFY_NOT_MEASURED: 'IMAGE_PART_VERIFY_NOT_MEASURED',
  // GH #447 U2h: a set_z_order write that saved (L1 proved the live-provable half -- the target's
  // content now exists exactly once -- which is all that is possible in-session, module header),
  // but whose SAVED package (image-shape-zorder-xml.cjs's storedAnchorZOrder) does not show the
  // target at the document's own relativeHeight max -- a completed proof, never reported as
  // success. And the NOT_MEASURED twin: the saved package could not be read back, or the floating
  // population it shows no longer matches what L1 saw live (named, never a guessed position).
  Z_ORDER_NOT_STORED: 'Z_ORDER_NOT_STORED',
  Z_ORDER_VERIFY_NOT_MEASURED: 'Z_ORDER_VERIFY_NOT_MEASURED',
  // GH #443 U2b: a set_shape_line headEnd / tailEnd write that saved, but whose SAVED package (line-ends-xml.cjs's
  // storedLineEndsVerify) does not hold the requested type/width/length on the target line (or the OTHER end /
  // the line's own colour-width / another line moved) -- a completed proof, never reported as success. The
  // Bridge receipt's own applied/readback-mismatch check is engine in-session state, not the saved file (the
  // review finding this closes: a width/length name mismatch defaulted silently to "med" and still reported
  // APPLIED). And the NOT_MEASURED twin: the saved package could not be read back.
  LINE_ENDS_NOT_STORED: 'LINE_ENDS_NOT_STORED',
  LINE_ENDS_VERIFY_NOT_MEASURED: 'LINE_ENDS_VERIFY_NOT_MEASURED',
  // GH #441 U-AF2: the saved package's own wps:bodyPr autofit child did
  // not hold the requested type (noAutofit/normAutofit/spAutoFit) -- a completed proof, never
  // reported as success (the SAME deferred-field discipline LINE_ENDS_NOT_STORED above uses: no
  // in-session live read exists for this field at all). And the NOT_MEASURED twin: the saved
  // package could not be read back.
  TEXTBOX_AUTOFIT_NOT_STORED: 'TEXTBOX_AUTOFIT_NOT_STORED',
  TEXTBOX_AUTOFIT_VERIFY_NOT_MEASURED: 'TEXTBOX_AUTOFIT_VERIFY_NOT_MEASURED',
});

// the broker's answer to a WRITE request Nextcloud can serve only with a VIEW config (broker-config-source.cjs maps it to
// ACCESS_DENIED and keeps the broker code in the detail): for the WRITE tool this is the read-only target
const BROKER_READ_ONLY = 'PRODUCT_OCS_CONFIG_DENY_CONFIG_BELOW_REQUEST';

/** The open-stage error class: the driver/broker code as-is; a VIEW-only answer to a WRITE request is TARGET_READ_ONLY. */
function mapOpenFailure(openFailure) {
  const f = openFailure || {};
  if (f.code === WRITE_ERRORS.TARGET_READ_ONLY || String(f.detail || '').includes(BROKER_READ_ONLY)) return WRITE_ERRORS.TARGET_READ_ONLY;
  return typeof f.code === 'string' && f.code !== '' ? f.code : 'OPEN_FAILED';
}

// the canonical save reason carries its stage ('barrier:<reason>' | 'close:<reason>'): the completion is the same signal
const storageRejected = reason => /(^|:)completion-not-successful$/.test(String(reason || ''));

// X-M01 (owner: an empty or uninterpretable failure reason is not acceptable): every operation that did not end APPLIED /
// SATISFIED carries a `failure` with a stable, non-empty `reason` code taken from the canonical register's own evidence
// (the classifier / resolver / authority gate / verifier that stopped it) -- never a fresh guess here.
const SCALAR = v => v === null || ['string', 'number', 'boolean'].includes(typeof v);
const pickScalars = (o, keys) => Object.fromEntries(keys.filter(k => o && SCALAR(o[k]) && o[k] !== null && o[k] !== '').map(k => [k, o[k]]));
const nonEmpty = (...xs) => xs.find(x => typeof x === 'string' && x !== '') || null;
// GH #96: an xlsx-observation-unreadable-getters refusal names WHICH reader failed only in the observation's
// `unsupported` list ([{ field, reason }]) -- not a scalar, so pickScalars dropped it. Carried bounded: at most 10
// entries, scalar field / reason only, each reason cut to 160 characters, plus the total when it was cut.
const MAX_UNSUPPORTED = 10;
function unsupportedOf(o) {
  const u = o && Array.isArray(o.unsupported) ? o.unsupported.filter(x => x && typeof x === 'object') : [];
  if (!u.length) return {};
  const list = u.slice(0, MAX_UNSUPPORTED).map(x => ({ field: String(x.field === undefined ? '' : x.field), reason: String(x.reason === undefined ? '' : x.reason).slice(0, 160) }));
  return { unsupported: list, ...(u.length > MAX_UNSUPPORTED ? { unsupportedTotal: u.length } : {}) };
}

// L-18/1 review: the SAME gap as GH
// #96's `unsupported`, a different shape -- a classification refusal's `unobservable` list (dependencies.cjs's
// own `{ axis, why, host }` entries, already carried by at least two families -- delete-cells.cjs's
// dependentGuard and charts.cjs's drawing/chart-source guards) is an ARRAY, so pickScalars silently dropped
// it too; a caller only ever saw the bare reason code, never WHICH axis was unobservable. Carried bounded,
// the same way: at most 10 entries, scalar fields only, `why` cut to 160 characters.
const MAX_UNOBSERVABLE = 10;
function unobservableOf(o) {
  const u = o && Array.isArray(o.unobservable) ? o.unobservable.filter(x => x && typeof x === 'object') : [];
  if (!u.length) return {};
  const list = u.slice(0, MAX_UNOBSERVABLE).map(x => ({ axis: String(x.axis === undefined ? '' : x.axis), why: String(x.why === undefined ? '' : x.why).slice(0, 160), ...(x.host !== undefined && x.host !== null && x.host !== '' ? { host: String(x.host) } : {}) }));
  return { unobservable: list, ...(u.length > MAX_UNOBSERVABLE ? { unobservableTotal: u.length } : {}) };
}

// GH488 U9 (zero LIVE finding): table-dimensions.cjs's own GH488 U8 `fieldDiagnostics`
// (per-field expected/observed/matches on a verifyPrimitive FAIL) is an OBJECT of nested row/cell
// arrays -- the SAME gap as `unsupported`/`unobservable` above, caught the same way: flattened into a
// bounded list of scalar-only entries, never the raw matrix. `observed`/`expected` are coerced through
// `scalarOf`, since the family's own per-cell shape ({w, type} for a width, {rule, height} for a row
// height) is itself not a scalar -- only the field named inside it is.
const MAX_FIELD_DIAGNOSTICS = 10;
// a row height's own observed shape is `{ rule, twips }` (table-dimensions.cjs's rowHeightMatches),
// a cell width's is `{ type, w }` -- neither is itself a scalar, only one named field inside it is.
const scalarOf = v => (SCALAR(v) ? v : (v && typeof v === 'object' ? (SCALAR(v.w) ? v.w : (SCALAR(v.twips) ? v.twips : (SCALAR(v.height) ? v.height : null))) : null));
// GH488 U10 (zero LIVE finding): the grid entry's own `expected`/`observed` are themselves ARRAYS
// (one entry per logical column, twips), not scalars -- U9's `expectedCount` named only the size,
// never the values, so a FAIL still left the caller reconstructing the mismatch by hand. Carried
// bounded the SAME way as the other GH #96/L-18/1 lists above: at most 64 integer entries (a
// column grid is bounded far below that in practice), plus the total when truncated. `observed`
// can ALSO be `dimGridOf()`'s own named UNOBSERVABLE string (docx-driver.cjs) or `null` (read
// clean, grid genuinely absent) -- neither is an array, so each is carried its own way, never
// coerced into one.
const MAX_GRID_ENTRIES = 64;
function intArrayOf(v) {
  if (!Array.isArray(v)) return null;
  const ints = v.filter(Number.isInteger);
  if (ints.length !== v.length) return null; // not a uniform int array -- not this shape, say nothing rather than guess
  return { values: ints.slice(0, MAX_GRID_ENTRIES), ...(ints.length > MAX_GRID_ENTRIES ? { total: ints.length } : {}) };
}
function fieldDiagnosticsOf(o) {
  const fd = o && typeof o.fieldDiagnostics === 'object' && o.fieldDiagnostics !== null ? o.fieldDiagnostics : null;
  if (!fd) return {};
  const entries = [];
  if (fd.columnWidths && typeof fd.columnWidths === 'object') {
    const rows = Array.isArray(fd.columnWidths.rows) ? fd.columnWidths.rows : [];
    rows.forEach((row, r) => Array.isArray(row) && row.forEach((c, i) => {
      if (c && typeof c === 'object') entries.push({ field: 'columnWidths', row: r, col: i, expected: scalarOf(c.expected), observed: scalarOf(c.observed), matches: c.matches === true });
    }));
    const g = fd.columnWidths.grid;
    if (g && typeof g === 'object') {
      const exp = intArrayOf(g.expected);
      const obs = intArrayOf(g.observed);
      entries.push({
        field: 'columnWidths.grid',
        matches: g.matches === true,
        ...(exp ? { expected: exp.values, ...(exp.total ? { expectedTotal: exp.total } : {}) } : {}),
        ...(obs ? { observed: obs.values, ...(obs.total ? { observedTotal: obs.total } : {}) }
             : (typeof g.observed === 'string' && g.observed !== '' ? { observedUnobservable: g.observed.slice(0, 160) } : {})),
      });
    }
  }
  if (Array.isArray(fd.rowHeights)) {
    fd.rowHeights.forEach(h => {
      if (h && typeof h === 'object') entries.push({ field: 'rowHeights', row: scalarOf(h.row), expected: scalarOf(h.expected && h.expected.height), observed: scalarOf(h.observed), matches: h.matches === true });
    });
  }
  if (fd.layout && typeof fd.layout === 'object') entries.push({ field: 'layout', expected: scalarOf(fd.layout.expected), observed: scalarOf(fd.layout.observed), matches: fd.layout.matches === true });
  if (!entries.length) return {};
  return { fieldDiagnostics: entries.slice(0, MAX_FIELD_DIAGNOSTICS), ...(entries.length > MAX_FIELD_DIAGNOSTICS ? { fieldDiagnosticsTotal: entries.length } : {}) };
}

// The SAME gap again: a structure step's drawing refusal (structure.cjs drawingGuard) names WHICH drawing and WHY
// (anchor mode / size / rotation / anchor read) only in its `drawings` list ([{ name, why? }]) -- not a scalar, so the
// public failure carried the bare reason. Carried bounded like the two above: name / why only, why cut to 160 characters.
const MAX_DRAWINGS = 10;
function drawingsOf(o) {
  const u = o && Array.isArray(o.drawings) ? o.drawings.filter(x => x && typeof x === 'object') : [];
  if (!u.length) return {};
  const list = u.slice(0, MAX_DRAWINGS).map(x => ({ name: String(x.name === undefined ? '' : x.name), ...(x.why !== undefined && x.why !== null && x.why !== '' ? { why: String(x.why).slice(0, 160) } : {}) }));
  return { drawings: list, ...(u.length > MAX_DRAWINGS ? { drawingsTotal: u.length } : {}) };
}

// GH #377: notes.cjs's `docx-note-reference-map-unverified` classify evidence (refTotal/listLength/
// unreadable, docx/families/notes.cjs classify()) carries the SAME gap as the three helpers above --
// `refTotal` is legitimately `null` (the unreadable-paragraph cause), so pickScalars's own null-drop
// would erase exactly the value that distinguishes "unreadable" from "map count mismatch", and
// `unreadable` is a nested object, never a scalar. Carried bounded like the others: only for this one reason.
function noteRefMapOf(o) {
  if (!o || o.reason !== 'docx-note-reference-map-unverified') return {};
  // GH #377 (notes.cjs fix5): `refTotalRaw` -- the raw-paragraph fallback sum notes.cjs tried before
  // refusing -- is the SAME legitimately-null shape as `refTotal`, carried the same way.
  const out = { refTotal: typeof o.refTotal === 'number' ? o.refTotal : null, refTotalRaw: typeof o.refTotalRaw === 'number' ? o.refTotalRaw : null, listLength: typeof o.listLength === 'number' ? o.listLength : null };
  const u = o.unreadable;
  if (u && typeof u === 'object') {
    out.unreadable = {
      blockIndex: typeof u.blockIndex === 'number' ? u.blockIndex : null,
      blockKind: typeof u.blockKind === 'string' ? u.blockKind : null,
      noteRefsValue: SCALAR(u.noteRefsValue) ? u.noteRefsValue : (u.noteRefsValue == null ? null : JSON.stringify(u.noteRefsValue).slice(0, 160)),
    };
  }
  return out;
}

// GH #479 U1 r3 (a LIVE finding): text.cjs's own diagnosePendingRevisionGate
// (adapter.cjs's adapterTrackChangesGate, the ONLY path this card's own narrowed
// document-has-pending-revisions refusal reaches the receipt through, per #418 v3's
// `preflightDecisive` -- see the `case 'preflight'` branch below) is an OBJECT, the SAME gap the
// four helpers above already name for their own callers: pickScalars's own SCALAR() guard drops
// it silently. LIVE-measured: the raw receipt carried 0 occurrences of `targetRevisionGate`
// before this fix. Carried the SAME bounded, named-fields-only way; `unresolvedIndexes` capped at
// 50 (there is no engine-measured upper bound on pending-revision count, so this is a defensive
// ceiling, not a measured one).
function targetRevisionGateOf(o) {
  const g = o && typeof o.targetRevisionGate === 'object' && o.targetRevisionGate !== null ? o.targetRevisionGate : null;
  if (!g || typeof g.reason !== 'string' || g.reason === '') return {};
  const out = { reason: g.reason };
  if (typeof g.listChangesCount === 'number') out.listChangesCount = g.listChangesCount;
  if (typeof g.pendingRevisionCount === 'number') out.pendingRevisionCount = g.pendingRevisionCount;
  if (typeof g.unresolvedCount === 'number') out.unresolvedCount = g.unresolvedCount;
  if (Array.isArray(g.unresolvedIndexes)) out.unresolvedIndexes = g.unresolvedIndexes.filter(x => typeof x === 'number').slice(0, 50);
  if (typeof g.matchIndex === 'number') out.matchIndex = g.matchIndex;
  if (typeof g.blockIndex === 'number') out.blockIndex = g.blockIndex;
  return { targetRevisionGate: out };
}

// GH #479 U1 r6 (a LIVE finding on r5's own retry round): adapterTrackChangesGate's
// own `familyClassify` diagnostic (the family's classify() state+reason, WHY it did not reach
// SATISFIED on this op) is a SIBLING object on the SAME evidence `targetRevisionGate` lives on --
// the SAME pickScalars gap, caught the SAME way, named fields only.
function familyClassifyOf(o) {
  const g = o && typeof o.familyClassify === 'object' && o.familyClassify !== null ? o.familyClassify : null;
  if (!g || typeof g.state !== 'string' || g.state === '') return {};
  const out = { state: g.state };
  if (typeof g.reason === 'string' && g.reason !== '') out.reason = g.reason;
  return { familyClassify: out };
}

// GH #479 U10: the dispatch-before pending-revision target gate's own FAIL_CLOSED evidence (doc-level-revision-exemption.cjs
// pendingRevisionTargetGate) -- computed, then dropped before the receipt, so a refusal on a clean target could not show WHICH block it
// matched or WHICH pending changes the locator could not place. Scalars / short scalar lists only, and ONLY for the gate's own two reasons;
// every other CLASSIFICATION branch is unchanged.
const PENDING_REVISION_GATE_REASONS = Object.freeze(['target-in-pending-change', 'pending-revision-location-unproven']);
function pendingRevisionTargetGateOf(o) {
  if (!o || typeof o !== 'object' || !PENDING_REVISION_GATE_REASONS.includes(o.reason)) return {};
  const out = {};
  for (const k of ['blockIndex', 'pendingRevisionCount', 'unresolvedCount']) if (Number.isInteger(o[k])) out[k] = o[k];
  for (const k of ['changeType', 'author', 'firstUnresolvedReason', 'detail']) if (typeof o[k] === 'string' && o[k] !== '') out[k] = o[k].slice(0, 120);
  if (Array.isArray(o.hostBlockIndexes)) out.hostBlockIndexes = o.hostBlockIndexes.filter(Number.isInteger).slice(0, 50);
  if (Array.isArray(o.unresolved)) {
    out.unresolved = o.unresolved.slice(0, 5).map(u => (u && typeof u === 'object' ? Object.fromEntries(['type', 'rawType', 'author', 'reason', 'reviewedElement'].filter(k => typeof u[k] === 'string').map(k => [k, u[k].slice(0, 80)])) : null)).filter(Boolean);
  }
  return Object.keys(out).length ? { evidence: out } : {};
}

// GH #479 U10.6: the table row / column / merge-split families' own FAIL_CLOSED classification evidence (what the family's classifier compared:
// live row / column counts vs the plan's terminal counts, the target row / column, candidate counts, the derived vs declared merge text and span)
// was computed and dropped before the receipt. Scalars only, and ONLY for those families' own reasons; every other CLASSIFICATION branch is unchanged.
const TABLE_FAMILY_REASON = /^(table-row-|table-column-|table-cell-precondition-mismatch$|delete-target-present-but-|split-target-|merge-(cell-ambiguous|conflicting|terminal|corner)|group-final-state-without-this-operation-claim$)/;
function tableFamilyEvidenceOf(o) {
  if (!o || typeof o !== 'object' || typeof o.reason !== 'string' || !TABLE_FAMILY_REASON.test(o.reason)) return {};
  const out = {};
  for (const k of ['rows', 'terminalRowCount', 'groupFinalRowCount', 'targetRow', 'columns', 'terminalColumnCount', 'groupFinalColumnCount', 'targetColumn', 'candidates', 'start', 'end', 'merged', 'expected', 'got']) {
    if (Number.isInteger(o[k])) out[k] = o[k];
  }
  for (const k of ['derivedText', 'declaredText']) if (typeof o[k] === 'string') out[k] = o[k].slice(0, 120);
  for (const k of ['derivedSpan', 'declaredSpan']) if (o[k] && typeof o[k] === 'object' && Number.isInteger(o[k].rows) && Number.isInteger(o[k].cols)) out[k] = { rows: o[k].rows, cols: o[k].cols };
  return Object.keys(out).length ? { evidence: out } : {};
}

// GH #466 U1-G9: the part-less image selector's own FAIL_CLOSED evidence (families/image.cjs, reason image-selector-ambiguous-across-parts) -- the parts the host text matched, the
// match count and the `part` hint were computed, then dropped before the receipt, so the caller learnt THAT the selector was ambiguous but not between WHICH parts nor that `part` is
// the way out. Strings / one integer only, bounded, and ONLY for that one reason; every other CLASSIFICATION branch is unchanged.
const IMAGE_PART_AMBIGUITY_REASON = 'image-selector-ambiguous-across-parts';
function imagePartAmbiguityOf(o) {
  if (!o || typeof o !== 'object' || o.reason !== IMAGE_PART_AMBIGUITY_REASON) return {};
  const out = {};
  if (Array.isArray(o.parts)) out.parts = o.parts.filter(x => typeof x === 'string' && x !== '').slice(0, 20).map(x => x.slice(0, 80));
  if (Number.isInteger(o.matchCount)) out.matchCount = o.matchCount;
  if (typeof o.hint === 'string' && o.hint !== '') out.hint = o.hint.slice(0, 200);
  return Object.keys(out).length ? { evidence: out } : {};
}

function failureOf(e, verdicts) {
  const ev = e.evidence || {};
  if (e.status === 'SKIPPED_DUE_TO_PRIOR_FAILURE') return { stage: 'NOT_ATTEMPTED', reason: 'skipped-due-to-prior-failure', ...(ev.stoppedAt ? { stoppedAt: ev.stoppedAt } : {}) };
  if (e.status === 'DISPATCHED_OUTCOME_UNKNOWN') {
    // GH #433 U2 v2 (the review's own LIVE finding: a family-named refusal that happened BEFORE any
    // mutation -- e.g. shape-text-replace.cjs's own 'match-spans-runs' -- still lands here, because
    // classifyDispatchAttempt()'s own "dispatched" flag is set by the session's mutation
    // generation bumping BEFORE the driver call, unconditionally, not by whether the command itself
    // chose to mutate (core/execution/uncertainty.cjs's own doc comment states this is intentional,
    // shared by every adapter -- NOT changed here). The generic `reason` stays the uncertainty
    // classifier's own code (DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH, DISPATCH_THREW, ...); the
    // family's OWN named stage, when the dispatch result carried one, is additive -- never replacing
    // the generic reason, so an existing caller reading only `reason` is unaffected.
    // GH #433 U2 v3 (the review's own LIVE finding): for an XLSX "plain" command (anything not wrapped by a Bridge-write
    // *DispatchResult helper, e.g. shape-text-replace's own lower()), dispatchEvidence's own `stage`
    // was previously only reachable one level down, at dispatchEvidence.evidence.stage -- it was
    // promoted into dispatchEvidence.outcome (prefixed 'script-') but never carried at this
    // object's own top level, so the `de.stage` check below never matched for THIS adapter's plain
    // dispatch path. Fixed at the source instead of here: xlsx-driver.cjs's plainDispatchResult()
    // now also carries a top-level `stage` when the script's own result named one -- additive there
    // too, so this check needs no change; left verbatim so the fix is traceable to its real cause.
    const de = e.uncertainty && e.uncertainty.dispatchEvidence;
    // GH #470 U2 (card gh470b): a b18-routed family's own *DispatchResult wrapper (b18DispatchResult
    // and its siblings in docx-driver.cjs) nests the raw command-body result under `evidence`,
    // never promoting `stage`/`mutation` to ITS OWN top level the way xlsx-driver.cjs's
    // plainDispatchResult() does (see the GH #433 U2 v3 comment above) -- so for a Bridge-write
    // refusal that happened BEFORE any mutation (e.g. track-changes-accept.cjs's accept_change,
    // reason BRIDGE:unsupported-property -- ds-bridge.cjs's __eoBridgeRevisionSingleWrite already
    // computes `mutation: 'NONE'`/`'UNKNOWN'` correctly, per its own PRE-reason allowlist), neither
    // field ever reached the receipt: `de.stage` was always undefined for these families, and
    // `mutation` was never read at all. Fixed the SAME way as the GH #433/#434 case above --
    // additively, one level down at `de.evidence` -- WITHOUT touching the shared b18DispatchResult
    // or uncertainty.cjs: DISPATCHED_OUTCOME_UNKNOWN stays the status (the generation-based proof
    // this rests on is unchanged), but the receipt can now show the SAME mutation:'NONE' the Bridge
    // write client already proved, instead of looking fully uncertain about something the product
    // already knew for certain.
    const deInner = de && de.evidence && typeof de.evidence === 'object' ? de.evidence : null;
    // GH #478b (LIVE finding): when L1 ran (the dispatch reported ok:true, so the generic reason
    // here is VERIFY_CANNOT_PROVE_TERMINAL_STATE), its own evidence -- e.g. shape-text-replace.cjs's
    // verifyPrimitive() findCount/replaceCount/expectedCount, or its own gate-failure reason -- was
    // computed and then discarded at this branch's own early return, leaving a receipt that named
    // only the generic uncertainty reason and nothing about what the fresh read actually found.
    // `verifyEvidence.reason` is kept SEPARATE from this object's own top-level `reason` (the
    // uncertainty classifier's code) -- they answer different questions, and flattening them would
    // silently overwrite one with the other.
    // GH #474 v7 review fix (prod LIVE): track-insert.cjs's own verifyPrimitive names its
    // expectation under `expected` (the SAME word findCount/replaceCount/expectedCount's own
    // family is scoped to is a COUNT, not a value -- `expected` carries the inserted text this
    // family actually looked for), and it never reached the receipt for the SAME reason
    // findCount/replaceCount/expectedCount did before GH #478b's own fix below: `pickScalars`'s
    // whitelist did not name it. Additive, scalar-only, the SAME discipline as the three fields
    // already there -- a family whose evidence has no `expected` field is unaffected.
    // GH #474 v9 review fix (prod LIVE): when `reason` is 'observation-unavailable'
    // (executor.cjs's own new sub-reason for an l1 that never ran because the round's post-dispatch
    // read itself failed), the SAME object also carries `outcome` (observe.cjs's own named failure --
    // e.g. 'observation-live-read-failed') and, when the underlying read threw or refused with a
    // message, `detail` (truncated) -- neither reached the receipt before this, for the SAME reason
    // `expected` did not before the v7 fix above: `pickScalars`'s whitelist did not name them.
    const verifyInner = ev.evidence && typeof ev.evidence === 'object' ? ev.evidence : {};
    const verifyEvidence = pickScalars(verifyInner, ['findCount', 'replaceCount', 'expectedCount', 'expected', 'outcome', 'detail']);
    if (typeof verifyInner.reason === 'string' && verifyInner.reason !== '') verifyEvidence.reason = verifyInner.reason;
    // GH488 U9 (zero LIVE finding): table-dimensions.cjs's own GH488 U8
    // `fieldDiagnostics` (per-field expected/observed/matches, keyed by field name with nested
    // row/cell arrays) is the SAME pickScalars gap GH #96's `unsupported` and L-18/1's
    // `unobservable` already hit -- an object of nested arrays, so the scalar-only whitelist
    // above drops it whole, and a receipt carrying `l1: FAIL` names only the generic
    // VERIFY_CANNOT_PROVE_TERMINAL_STATE with no hint which cell/row/axis disagreed. Flattened
    // the SAME bounded way: a list of scalar-only entries, never the raw matrix, so a family
    // whose fieldDiagnostics is absent (every family but table-dimensions.cjs today) is unaffected.
    Object.assign(verifyEvidence, fieldDiagnosticsOf(verifyInner));
    // The `deInner` fallback below is gated on `mutation` ALSO being a string, not `stage` alone:
    // the ds-bridge.cjs write-client wrappers (__eoBridgeRevisionSingleWrite and its siblings)
    // always set `stage`+`mutation` TOGETHER on a refusal, so requiring both targets exactly that
    // shape. Gating on `stage` alone would ALSO fire on an unrelated, already-fixed shape a sibling
    // test (gh434-dispatch-stage-reaches-receipt.test.cjs's own RED CONTROL) uses to prove the
    // ABSENCE of this exact promotion for a different, pre-fix family shape that carries `stage`
    // but no `mutation` -- this condition leaves that test's assertion intact.
    // GH #453 B L1 (internal tracker, LIVE finding): the GENERIC dispatch path's own return
    // (docx-driver.cjs dispatch(), the chart-format / showMarker route -- never wrapped by a
    // b18DispatchResult-style helper, so its fields sit directly on `de`, not one level down at
    // `de.evidence` the way the GH #470 U2 case above needed) carries `outcome`/`error`/`reason`/
    // `reasonDetail`/`showMarker`, and NONE of them reached the receipt before this: `de.stage` and
    // `deInner.mutation` were the only two fields this function ever promoted. Additive, the SAME
    // discipline as every fix above -- a family whose dispatch result carries none of these is
    // unaffected. `dispatchReason` is a SEPARATE key from this object's own top-level `reason`
    // (the uncertainty classifier's generic code) -- flattening them would silently overwrite one.
    const dispatchScalars = de && typeof de === 'object' ? pickScalars(de, ['outcome', 'error', 'reason', 'reasonDetail']) : {};
    const dispatchExtra = {};
    if (de && typeof de === 'object' && typeof de.ok === 'boolean') dispatchExtra.dispatchOk = de.ok;
    if (dispatchScalars.outcome !== undefined) dispatchExtra.dispatchOutcome = dispatchScalars.outcome;
    if (dispatchScalars.error !== undefined) dispatchExtra.dispatchError = dispatchScalars.error;
    if (dispatchScalars.reason !== undefined) dispatchExtra.dispatchReason = dispatchScalars.reason;
    if (dispatchScalars.reasonDetail !== undefined) dispatchExtra.dispatchReasonDetail = dispatchScalars.reasonDetail;
    if (de && de.showMarker && typeof de.showMarker === 'object' && typeof de.showMarker.ok === 'boolean') dispatchExtra.showMarker = { ...pickScalars(de.showMarker, ['stage', 'reason', 'mutation']), ok: de.showMarker.ok };
    // GH #453 C U2: the SAME lift for the two word /16 chart writes (the driver's chartScaleGapLiftOf re-shapes them to ok/stage/reason/mutation).
    for (const k of ['axisScale', 'barGap', 'chartData']) if (de && de[k] && typeof de[k] === 'object' && typeof de[k].ok === 'boolean') dispatchExtra[k] = { ...pickScalars(de[k], ['stage', 'reason', 'mutation']), ok: de[k].ok };
    return { stage: 'DISPATCH', reason: nonEmpty(e.uncertainty && e.uncertainty.reason, 'dispatched-outcome-unknown'),
      ...(de && typeof de === 'object' && typeof de.stage === 'string' ? { dispatchStage: de.stage }
          : (deInner && typeof deInner.mutation === 'string' && typeof deInner.stage === 'string' ? { dispatchStage: deInner.stage } : {})),
      ...(deInner && typeof deInner.mutation === 'string' ? { mutation: deInner.mutation } : {}),
      ...dispatchExtra,
      ...(Object.keys(verifyEvidence).length ? { verifyEvidence } : {}) };
  }
  const inner = ev.evidence && typeof ev.evidence === 'object' ? ev.evidence : {};
  switch (ev.stage) {
    case 'classification':
      // GH #470 v9 (a LIVE finding): 'runtime'/'revisionAcceptBridge'/'documentProtectionBridge'
      // added alongside the other named classification evidence fields, same convention as GH
      // #428 B4 v2's own 'editType' addition -- track-changes-accept.cjs's own runtime-not-proven
      // refusal attaches them, and without a whitelist entry here they never left the server.
      // GH #479 U1 r9 (a LIVE finding): the owner's own r7 decision (adapter.cjs's
      // adapterTrackChangesGate, target-unresolved passthrough to the family's own named reason)
      // returns a FAIL_CLOSED straight from classifyOperation, which the executor wraps under
      // THIS stage ('classification'), not 'preflight' -- the SAME pickScalars gap r3/r6 already
      // closed for the preflight branch left this one blind to targetRevisionGate/familyClassify.
      return { stage: 'CLASSIFICATION', reason: nonEmpty(inner.reason, inner.threw ? 'classifier-threw' : null, `classification-${String(ev.state || 'fail-closed').toLowerCase().replace(/_/g, '-')}`),
        ...pickScalars(inner, ['cell', 'mergeArea', 'formula', 'detail', 'why', 'runtime', 'revisionAcceptBridge', 'documentProtectionBridge']), ...unsupportedOf(inner), ...unobservableOf(inner), ...drawingsOf(inner), ...noteRefMapOf(inner), ...targetRevisionGateOf(inner), ...familyClassifyOf(inner), ...pendingRevisionTargetGateOf(inner), ...tableFamilyEvidenceOf(inner), ...imagePartAmbiguityOf(inner) };
    case 'resolve': return { stage: 'TARGET_RESOLUTION', reason: nonEmpty(ev.ambiguity, 'target-resolution-failed'), ...pickScalars(ev, ['detail']) };
    case 'targeting-authority': return { stage: 'TARGETING_AUTHORITY', reason: nonEmpty(ev.gate && ev.gate.outcome, 'targeting-authority-failed') };
    case 'targeting-observation': return { stage: 'TARGETING_OBSERVATION', reason: nonEmpty(ev.outcome, 'targeting-observation-failed') };
    case 'ref': return { stage: 'REFERENCE', reason: nonEmpty(ev.reason, 'reference-unresolved') };
    case 'plan-validation': return { stage: 'PLAN', reason: 'plan-invalid' };
    // GH #428 B4 v2 (the review decision's own LIVE check, point 1): adapterProtectionGate's own
    // evidence names `editType` (paragraph-lookup.cjs's protectionRefusal) -- it was computed but
    // never left the server, since this whitelist did not carry it. Added alongside the other
    // named preflight evidence fields, same convention.
    case 'preflight': return { stage: 'PREFLIGHT', reason: nonEmpty(inner.reason, `preflight-${String(ev.state || 'fail-closed').toLowerCase().replace(/_/g, '-')}`),
      // GH #479 U1 r3: `pendingRevisionCount` (paragraph-lookup.cjs's trackChangesRefusal, a plain
      // scalar) was ALSO silently dropped by this same whitelist -- unrelated to the
      // targetRevisionGate gap above, but the same shape of bug, caught alongside it.
      ...pickScalars(inner, ['cell', 'mergeArea', 'formula', 'detail', 'why', 'editType', 'pendingRevisionCount']), ...unsupportedOf(inner), ...targetRevisionGateOf(inner), ...familyClassifyOf(inner), ...(ev.blocking ? { dispatched: false } : {}) };
    default: break;
  }
  if (ev.threw) return { stage: 'DISPATCH', reason: 'dispatch-threw', ...pickScalars(ev, ['detail']) };
  // NAMED-NO-WRITE CERTAINTY v3 (an owner-authorized core decision's own v3, a LIVE finding): this evidence
  // shape carries NO `ev.stage` at all (classifyDispatchAttempt's own CERTAIN_NONE/FAILED branch
  // never sets one) and L1 genuinely ran and failed -- one of that branch's own two required
  // conditions -- so without this check the generic `verdicts.l1` fallback below fires first,
  // reporting the uncertainty classifier's own generic VERIFICATION/l1-fail instead of the
  // family's own named no-write reason the caller actually needs to act on. Checked BEFORE the
  // generic fallback, named explicitly, never inferred from the absence of other fields alone.
  if (ev.mutationCertainty === 'CERTAIN' && typeof ev.reason === 'string' && ev.reason !== '') {
    return { stage: 'DISPATCH', reason: ev.reason, mutationCertainty: 'CERTAIN', ...(typeof ev.reasonDetail === 'string' && ev.reasonDetail !== '' ? { detail: ev.reasonDetail } : {}) };
  }
  if (verdicts.l1 && verdicts.l1 !== 'PASS') return { stage: 'VERIFICATION', reason: `l1-${String(verdicts.l1).toLowerCase()}` };
  if (verdicts.l3 && verdicts.l3 !== 'PASS') return { stage: 'PRESERVATION', reason: `l3-${String(verdicts.l3).toLowerCase()}` };
  return { stage: 'DISPATCH', reason: nonEmpty(ev.reason, ev.outcome, ev.code, `operation-${String(e.status).toLowerCase()}`), ...pickScalars(ev, ['detail']) };
}

/** Merges a runStoredContentVerify() result into an already-built mapExecutionResult() receipt (additive;
 * MISMATCH is the one case that also flips `ok`/`code` -- decision 3: a completed proof the stored file
 * does not hold the requested post-state is never reported as success). `sv === null` changes nothing. */
function applyStoredContentVerify(receipt, sv) {
  if (!sv) return receipt;
  const persistence = { ...receipt.persistence, storedContent: sv, storedContentVerified: sv.status === 'VERIFIED' };
  if (sv.status === 'MISMATCH') {
    return { ...receipt, ok: false, code: WRITE_ERRORS.STORED_CONTENT_MISMATCH, reason: `stored content does not hold the requested post-state: ${sv.notProven.filter(x => x.startsWith('stored-poststate-mismatch:')).join(', ')}`, persistence };
  }
  return { ...receipt, persistence };
}

/** mapExecutionResult(final, v) -> the MCP result of an executed task (canonical statuses only). */
/** X-N01b: a step's L3 scope as its adapter reported it ({ scope, notProven? }), or null when it reported none. */
function l3Scope(list, id) {
  const v = (list || []).find(x => x.evidence && x.evidence.operationId === id);
  const ev = v && v.evidence && v.evidence.evidence;
  if (!ev || (ev.preservationScope !== 'FULL' && ev.preservationScope !== 'BOUNDED')) return null;
  return ev.preservationScope === 'BOUNDED' ? { scope: 'BOUNDED', proven: ev.proven || [], notProven: ev.notProven || [] } : { scope: 'FULL' };
}

/** X-O08-7 v2: a step's L2/whole-task `notProven` ([field, ...]), or null when its
 * check reported none, or no check opted in with an `operationId` (most families do not --
 * `notProven` is an L1/write-semantics axis, DIFFERENT from l3Scope's L3/preservation axis above;
 * the two must never be merged into one list, a FAIL on one says nothing about the other). A step
 * with multiple whole-task checks (should not happen today) unions every matching check's list. */
function semanticsNotProven(checks, id) {
  const matches = (checks || []).filter(c => c.operationId === id && Array.isArray(c.notProven) && c.notProven.length);
  if (!matches.length) return null;
  return [...new Set(matches.flatMap(c => c.notProven))];
}

/**
 * GH #293 L7: the items an operation names -- `affectedItems` (a done list-scope numbering write: every item it changed, or covers on a
 * no-op) and `conflictingItems` (a refused write: the other items it would have changed -- co-members, another list on the definition,
 * a label quoting the level). Strings only, as the family named them; absent when the family named none.
 * GH #349: a SATISFIED step's named `observation` too (delete_comment on a cell with no comment: 'no-comment-at-cell' -- the call cannot
 * tell an earlier delete from a mistyped cell, the caller can), a string only, absent otherwise.
 */
function namedItemsOf(e, done) {
  const ev = e.evidence && typeof e.evidence === 'object' ? e.evidence : {};
  const strs = v => (Array.isArray(v) && v.every(x => typeof x === 'string') ? v : null);
  if (done) {
    const a = strs(ev.affectedItems) || strs(ev.evidence && ev.evidence.affectedItems);
    const obs = e.status === 'SATISFIED' && typeof ev.observation === 'string' ? { observation: ev.observation } : {};
    return { ...(a ? { affectedItems: a } : {}), ...obs };
  }
  const inner = ev.evidence && typeof ev.evidence === 'object' ? ev.evidence : {};
  const c = [...new Set([...(strs(inner.coMembers) || []), ...(strs(inner.otherListItems) || []), ...(strs(inner.referencedBy) || [])])];
  return c.length ? { conflictingItems: c } : {};
}

function mapExecutionResult(final, v, toolName = 'xlsx_execute_task') {
  const base = { tool: toolName, fileId: v.fileId, taskId: v.task.id === undefined ? null : v.task.id };
  if (final.openFailure) {
    // GH #431 U2: `diagnostics` (the review decision #1) -- additive, only on this failure path.
    // `final.openFailure` is whatever the driver's open() returned (open.cjs:25), so a `diagnostics` field
    // the driver attached rides along automatically; `|| null` covers diagnosticsEnabled:false and any path
    // that produced no diagnostics.
    return { ok: false, stage: 'OPEN', code: mapOpenFailure(final.openFailure), reason: final.openFailure.detail || 'open failed', dispatched: false, diagnostics: final.openFailure.diagnostics || null, ...base };
  }
  const exec = final.execution || {};
  const reason = final.saveEvidence ? final.saveEvidence.reason : null;
  const rejected = storageRejected(reason);
  const layer = (list, id) => { const v = (list || []).find(x => x.evidence && x.evidence.operationId === id); return v ? v.verdict : null; };
  const checks = exec.wholeTaskVerification && exec.wholeTaskVerification.evidence && exec.wholeTaskVerification.evidence.checks;
  const operations = (exec.appliedOperations || []).map(e => {
    const l1 = layer(exec.primitiveVerification, e.operationId);
    const l3 = layer(exec.preservationVerification, e.operationId);
    const scope = l3Scope(exec.preservationVerification, e.operationId);
    // X-O08-7 v2: L1/write-semantics gaps (e.g. a shape's fill/stroke colour, written but never
    // publicly readable back) -- additive, NEVER merged into l3Scope's notProven above (L3/
    // preservation is a different axis: "did everything ELSE stay the same", not "was this field's
    // OWN write verified"). APPLIED/SATISFIED is unaffected -- this names a limit, not a failure.
    const semantics = semanticsNotProven(checks, e.operationId);
    const done = e.status === 'APPLIED' || e.status === 'SATISFIED';
    const named = namedItemsOf(e, done);
    return { id: e.operationId, status: e.status, verification: e.verification || null, l1, l3, ...(scope ? { l3Scope: scope } : {}), ...named,
      ...(semantics ? { semanticsNotProven: semantics } : {}),
      ...(e.uncertainty && e.uncertainty.reason ? { uncertainty: e.uncertainty.reason } : {}),
      ...(done ? {} : { failure: failureOf(e, { l1, l3 }) }) };
  });
  const ok = final.ok === true && !rejected;
  // X-N01b: the task's L3 proof scope -- BOUNDED if ANY step's L3 is bounded (never FULL then), FULL if every step's that
  // reported one is full, null when no step reported a scope (e.g. a write-free retry)
  const scopes = operations.map(o => o.l3Scope).filter(Boolean);
  const preservationScope = scopes.some(x => x.scope === 'BOUNDED') ? 'BOUNDED' : scopes.length ? 'FULL' : null;
  const notProven = [...new Set(scopes.flatMap(x => x.notProven || []))];
  const firstFailed = operations.find(o => o.failure && o.status !== 'SKIPPED_DUE_TO_PRIOR_FAILURE');
  const failCode = rejected ? WRITE_ERRORS.STORAGE_WRITE_REJECTED
    : ok ? null
      : firstFailed ? (firstFailed.failure.stage === 'PREFLIGHT' ? WRITE_ERRORS.REFUSED_PRE_MUTATION : WRITE_ERRORS.OPERATION_FAILED)
        : WRITE_ERRORS.EXECUTION_FAILED;
  const failReason = ok ? null
    : firstFailed ? `operation ${firstFailed.id}: ${firstFailed.failure.reason}` : nonEmpty(final.outcome, final.persistenceOutcome, reason, 'execution-failed');
  // GH #480 U4b kor2 (review point 3): a TASK-level failure (no operation ever
  // existed to carry its own `failure.reason`/detail -- plan-threw, plan-failed, plan-invalid,
  // preflight-fail-closed, or now the planning-observation enrichment-required refusal) has its own
  // detail string on `exec.stopDetail` (executor.cjs's own `finish({ detail })`), but nothing here
  // ever surfaced it -- the caller saw only the generic outcome string. Scoped to exactly the branch
  // with no per-operation failure to defer to, so an existing operation-level `detail` (already
  // exposed inside that operation's own `failure` object) is never shadowed.
  const taskLevelDetail = !ok && !firstFailed && typeof exec.stopDetail === 'string' && exec.stopDetail !== '' ? exec.stopDetail : null;
  // GH #480 U4b kor3 (review point 5): "az enrichment APPLIED -- lathatodjon
  // a receipt/observation evidence-ben" -- executor.cjs's own finish() now carries
  // `exec.enrichmentState` (APPLIED/DEGRADED/FAILED/SKIPPED/NOT_IMPLEMENTED) for the observation
  // that actually governed this result, on BOTH outcomes (a stableKey write's SUCCESS receipt
  // needed this just as much as its failure one already got in pont 3 -- otherwise a successful
  // accept/reject and one that happened to succeed WITHOUT ever resolving enrichment would be the
  // same receipt). Present only when the planning observation actually carried an enrichment
  // policy other than nothing-to-report; absent is unchanged behaviour for every non-stableKey task.
  const enrichmentState = typeof exec.enrichmentState === 'string' && exec.enrichmentState !== '' ? exec.enrichmentState : null;
  return {
    ok,
    stage: 'EXECUTED',
    ...(failCode ? { code: failCode, reason: failReason } : {}),
    ...(taskLevelDetail !== null ? { detail: taskLevelDetail } : {}),
    ...(enrichmentState !== null ? { enrichmentState } : {}),
    ...base,
    outcome: final.outcome,
    editOk: final.editOk === true,
    documentOutcome: final.documentOutcome,
    mutationCertainty: final.mutationCertainty,
    authority: final.authority,
    noOp: final.noOp === true,
    // GH #478b U8: the view-mode fail-fast's own diagnostic scalars (autoSaveGap/canUnlockDocument/
    // isViewMode/collaborative/customizationAutosave/mode) -- additive, present ONLY on that
    // refusal (exec.editorState is null on every other outcome, including every ordinary task).
    ...(exec.editorState && typeof exec.editorState === 'object' ? { editorState: exec.editorState } : {}),
    operations,
    wholeTask: exec.wholeTaskVerification ? exec.wholeTaskVerification.verdict : null, // L2
    preservation: { scope: preservationScope, ...(preservationScope === 'BOUNDED' ? { notProven } : {}) }, // L3 scope (X-N01b)
    operationAccounting: exec.operationAccounting || null,
    persistence: {
      outcome: final.persistenceOutcome,
      state: final.persistenceState,
      reason,
      // UNCERTAIN_MAY_PERSIST only: what the state means for the caller (the edit may become durable on its own -- re-read the document)
      ...(final.persistenceState === 'UNCERTAIN_MAY_PERSIST' && final.saveEvidence ? { meaning: final.saveEvidence.meaning } : {}),
      storedContentVerified: false,
      // EDITOR_CLEAN is the barrier's own fresh canSave poll after the forceSave (the editor reports nothing left to
      // save) -- never a forceSave request or timeout; a timeout is a FAILED barrier
      editorCleanSource: final.persistenceState === 'EDITOR_CLEAN' && final.persistence && final.persistence.editorClean === true ? 'fresh-canSave-poll-after-forceSave' : null,
      // GH #478b (LIVE finding): on a FAILED barrier (e.g. forceSave-unavailable) `final.persistence`
      // already carries the driver's own forceSave confirmation (barrier.cjs's confirmationOf()) --
      // state ('confirmed'/'unconfirmed') and its own named reason -- but nothing here read it, so a
      // FAILED persistence reported its outcome/reason and nothing about WHY the forceSave itself was
      // never confirmed. Additive: present only when the barrier result carries one.
      ...(final.persistence && final.persistence.confirmation && typeof final.persistence.confirmation === 'object' ? { confirmation: final.persistence.confirmation } : {}),
      // GH #478b (LIVE finding, priority swap -- this is what the review's own root-cause work on
      // the real failing shape needs): `confirmation` answers "was the save confirmed" -- on a
      // forceSave-unavailable failure the request was never SENT, and save-ack.cjs's own
      // precondition check (barrier.cjs's preconditionOf()) is the only thing naming WHY (one of
      // anomaly / save-outstanding / save-cycle-open / editor-has-unsent-changes /
      // last-send-not-an-acked-final / mutated-without-observed-save / timeout), with `waitedMs`.
      ...(final.persistence && final.persistence.precondition && typeof final.persistence.precondition === 'object' ? { precondition: final.persistence.precondition } : {}),
      // GH #478b U7 point 3 (owner GO, 2026-11-11 -- see direct-internal-rules.cjs's own
      // EDITOR_SESSION entry for the citation): whether the driver's forceSave() nudged the
      // editor's own internal asc_Save() before entering the precondition wait -- the receipt is
      // the place that says the PRODUCT (not the user, not autosave) started this save. Additive,
      // the SAME discipline confirmation/precondition above follow: present only when the
      // barrier result carries a boolean; the reason only when it actually fired.
      ...(final.persistence && typeof final.persistence.saveTriggered === 'boolean' ? { saveTriggered: final.persistence.saveTriggered } : {}),
      ...(final.persistence && final.persistence.saveTriggered === true && typeof final.persistence.saveTriggerReason === 'string' ? { saveTriggerReason: final.persistence.saveTriggerReason } : {}),
      // GH #478b U10 (LIVE finding on the deployed U9 binary): barrier.cjs's own
      // viewModeTimelineOf() (atReady/afterDispatch/underBarrierFirstTrueAtMs) already rides on
      // the barrier result as `persistence.viewModeTimeline` (the SAME additive shape as
      // confirmation/precondition/saveTriggered above) -- but nothing here read it, so the one
      // thing that names WHEN the editor switched to view mode never reached the tool receipt.
      // Additive: present only when the barrier result carries the object.
      ...(final.persistence && final.persistence.viewModeTimeline && typeof final.persistence.viewModeTimeline === 'object' ? { viewModeTimeline: final.persistence.viewModeTimeline } : {}),
      error: rejected ? WRITE_ERRORS.STORAGE_WRITE_REJECTED : null,
    },
    cleanupOutcome: final.cleanupOutcome,
  };
}

/** GH #76: the phase timings of one write (numbers only -- no content, no ids beyond the fileId), for the log. */
function timingOf(final, v) {
  const m = (final && final.metrics) || {};
  const pick = k => (typeof m[k] === 'number' ? m[k] : null);
  return { fileId: v.fileId, steps: (v.task && v.task.steps || []).length, ok: !!(final && final.ok), persistence: (final && final.persistenceState) || null,
    sessionOpenMs: pick('sessionOpenMs'), readyMs: pick('readyMs'), taskElapsedMs: pick('taskElapsedMs'), totalElapsedMs: pick('totalElapsedMs'),
    // GH #416 U1: additive -- persistMs/closeMs are the two new M1-owned spans (null when the span
    // never closed, e.g. persistMs on a write-free task), phaseMs is the M3 executor-internal
    // breakdown of taskElapsedMs (observe/plan/preDispatch/dispatch/verify L1/L2/L3). Every
    // existing key above is read exactly as before this unit -- nothing here changes their value.
    persistMs: pick('persistMs'), closeMs: pick('closeMs'),
    phaseMs: m.phaseMs && typeof m.phaseMs === 'object' ? { ...m.phaseMs } : null,
    // GH #416 U2: additive -- the per-observeFresh-call list (reason/seq/ms/ok/outcome/timing),
    // in call order. Absent (null) on a `final.metrics` that never carries one (e.g. the F1
    // open-failure path, where executeTask never ran at all).
    readCalls: Array.isArray(m.readCalls) ? m.readCalls.map(c => ({ ...c })) : null,
    freshReads: pick('freshReads'), commands: pick('commands'), persistencePolls: pick('persistencePolls') };
}

module.exports = { WRITE_ERRORS, BROKER_READ_ONLY, mapOpenFailure, failureOf, applyStoredContentVerify, mapExecutionResult, timingOf };
