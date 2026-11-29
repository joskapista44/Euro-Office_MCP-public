'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { isExemptObjectEdit, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const { planDrawingSize, SIZE_KEYS } = require('./drawing-size-fields.cjs'); // GH #466 U1-G2
const { resolveAnchor, shapeRows, sizeMatches, EMU_PER_MM, MAX_MM, STROKE_WIDTH_EMU, DASH_NAMES, ARROWHEAD_REFUSAL, isStrokeWidthEmu, STROKE_WIDTH_MIN_EMU, STROKE_WIDTH_MAX_EMU } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { chartRows } = require('./chart-insert.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { planSelector, resolveDrawingChain, chainFinderSource, fieldReadable } = require('./drawing-resolve.cjs');

/**
 * DOCX `shape-edit` family (GH #380 U2b, NEW_CAPABILITY): resize_shape, set_shape_fill, set_shape_line,
 * set_shape_position, delete_shape -- editing/removing an EXISTING shape, the sibling of shape-insert.cjs (which only ever
 * creates a NEW one). Addressing, chain-walk semantics and the ordinal/stacking limit: drawing-resolve.cjs
 * (shared with chart-edit.cjs).
 *
 * Source: no joskapista44 oracle (a genuinely new capability, like shape-insert.cjs itself). GH #380 U1
 * source-read: ApiDrawing.prototype.Delete() / SetSize(widthEmu, heightEmu) are PUBLIC and common to
 * ApiShape AND ApiChart (both ApiDrawing-based); ApiShape.prototype.SetFill(oFill) / SetLine(oStroke) are
 * PUBLIC and already write-measured by shape-insert.cjs's own commandBody -- but never before on an
 * EXISTING, previously-saved shape. The U2a review fixed the v1 scope to these three edits plus delete
 * (text-, series-, title/legend- and preset/type-changes are a LATER unit) and added the host-paragraph-
 * removal correction below.
 *
 * GH #380 U2a LIVE (test/live/docx-gh380-shape-chart-edit-delete-probe.live.cjs, round 1): SetSize /
 * SetFill / SetLine / Delete() on a saved, freshly reopened shape all land in the stored OOXML (wp:extent /
 * wps:spPr solidFill+ln) exactly as shape-insert.cjs's own write side already measured for a brand-new
 * shape; the ordinal chain-walk (R6) resolved to the document-order second slot as designed (drawing-
 * resolve.cjs module doc); a repeated delete (R7) is a safe no-op. NEM-MERT, and CORRECTED HERE: the
 * probe's own (b) variant (Delete() + host-paragraph removal WHEN `GetElementsCount() === 0`) never fired
 * -- LIVE, the host paragraph keeps ONE element after Delete() (an empty run or paragraph mark, not zero),
 * so this family's own commandBody checks TEXT EMPTINESS + the ABSENCE of any other drawing
 * (`GetAllDrawingObjects()` empty) instead, per the LIVE review's own correction. If that cannot be cleanly
 * read, the paragraph is LEFT as an empty paragraph -- a NAMED, ACCEPTED limit, never guessed into removing
 * it; L1/L3 below therefore accept EITHER end state (the host paragraph gone, or present-and-empty), the
 * same dual-outcome discipline notes.cjs's delete_footnote/delete_endnote already use for their own
 * in-session staleness. This specific corrected condition is UNMEASURED LIVE as of this patch -- the
 * release-acceptance harness (GH #380 U2c, not this unit) is where it gets its own direct check, named
 * rather than claimed.
 *
 * SELECTOR / ORDINAL: drawing-resolve.cjs (shared doc comment there -- the chain-walk, its ambiguity
 * refusals and the shape-vs-chart stacking limit apply here unchanged).
 */

const HEX_RE = /^[0-9A-Fa-f]{6}$/;
const MIN_MM = 1;
const isMm = v => Number.isInteger(v) && v >= MIN_MM && v <= MAX_MM;

// ---- GH #449 U2: gradient / opacity on set_shape_fill, set_shape_corner_radius ------------------------------------------------------------------------
// MEASURED (GH #449 U1c / U1d LIVE, stored word/document.xml after a real reopen): the geometry / fill getters return COPIES, so a corner radius is written as
// `g = shape.GetGeometry(); g.SetAdjValue('adj', v); shape.SetGeometry(g)` (stored prstGeom avLst `val 16667` -> `val 5000`); a gradient as
// `Api.CreateGradientStop(color, pos)` x N + `Api.CreateLinearGradientFill(stops, angle)` + `shape.SetFill(grad)` (stored gradFill, stops 0 / 100000, lin ang); an OPACITY as the fill's own
// ToJSON with the top-level `transparent` (0..255, 255 = opaque) edited -> `Api.FromJSON` -> `shape.SetFill` (stored a:alpha = transparent / 255 * 100000: 128 -> 50196). NOT measured: the
// linear angle SCALE (the API takes 60000ths of a degree -- the harness proves the stored a:lin ang), the radial constructor, and whether `transparent` reaches a gradFill (so opacity
// together with a gradient is a NAMED refusal, never a guess).
const GRAD_TYPES = Object.freeze(['linear', 'radial']);
const GRAD_MIN_STOPS = 2;
const GRAD_MAX_STOPS = 10;
const GRAD_POS_MAX = 100000;
const CORNER_ADJ_MAX = 50000;
/** the normalised gradient of a step, or { detail } -- frozen, colours upper-case */
function planGradient(g, index) {
  const bad = why => ({ detail: `step ${index}: set_shape_fill gradient ${why}` });
  if (!g || typeof g !== 'object' || Array.isArray(g)) return bad('must be { type: linear | radial, angle?, stops: [{ pos, color }] }');
  if (Object.keys(g).some(k => !['type', 'angle', 'stops'].includes(k))) return bad('must be { type: linear | radial, angle?, stops: [{ pos, color }] } (no other keys)');
  if (!GRAD_TYPES.includes(g.type)) return bad(`type must be one of ${GRAD_TYPES.join(' | ')}`);
  if (g.angle !== undefined && (g.type !== 'linear' || !Number.isInteger(g.angle) || g.angle < 0 || g.angle > 359)) return bad('angle is a linear-only integer 0..359 (degrees)');
  if (!Array.isArray(g.stops) || g.stops.length < GRAD_MIN_STOPS || g.stops.length > GRAD_MAX_STOPS) return bad(`stops must be an array of ${GRAD_MIN_STOPS}..${GRAD_MAX_STOPS} items`);
  const stops = [];
  for (const [i, st] of g.stops.entries()) {
    if (!st || typeof st !== 'object' || Array.isArray(st) || Object.keys(st).some(k => !['pos', 'color'].includes(k))) return bad(`stops[${i}] must be { pos, color }`);
    if (!Number.isInteger(st.pos) || st.pos < 0 || st.pos > GRAD_POS_MAX) return bad(`stops[${i}].pos must be an integer 0..${GRAD_POS_MAX}`);
    if (typeof st.color !== 'string' || !HEX_RE.test(st.color)) return bad(`stops[${i}].color must be a 6-digit hex colour (RRGGBB)`);
    if (i > 0 && st.pos <= g.stops[i - 1].pos) return bad('stops must have strictly increasing pos');
    stops.push(Object.freeze({ pos: st.pos, color: st.color.toUpperCase() }));
  }
  return { gradient: Object.freeze({ type: g.type, ...(g.angle !== undefined ? { angle: g.angle } : {}), stops: Object.freeze(stops) }) };
}
/** the transparent field (0..255, 255 opaque) for an opacity percent */
const transparentOf = opacity => Math.round(opacity * 255 / 100);

const INTENTS = Object.freeze(['resize_shape', 'set_shape_fill', 'set_shape_corner_radius', 'set_shape_line', 'set_shape_position', 'set_shape_wrap_distances', 'set_textbox_layout', 'set_textbox_text', 'delete_shape']);

// ---- GH #443 U2: set_shape_line headEnd / tailEnd ----------------------------------------------------
// The arrowhead type/width/length NAMES this family validates against -- the numeric CODES an
// EndArrow instance actually carries live ONLY in the word Bridge /12 handler (owner decision,
// direct-internal-guard, 2026-10-08 point 7: private_GetImpl stays out of src/ family adapters; the
// Bridge is the sanctioned place for the engine-internal spPr.ln write, GH #443 U2 / docx.shape.
// lineEnds.write/v1). This file sends NAMES (never codes) to the Bridge, the SAME "args.symbolName is
// a string, the handler owns the enum" discipline docx.chart.series.marker.write/v1 already uses --
// never a namespace-table lookup here either (an earlier /12 probe round's own lesson: a 'triangle'
// name match once pointed at an UNRELATED SmartArt-layout enum, AscCommon.ST_LayoutShapeType -- a name
// coincidence without a structural anchor is not trustworthy; the MEASURED code table itself lives in
// documentserver-patches/.../rev12-candidate/build-rev12.py).
const ARROWHEAD_TYPE_NAMES = Object.freeze(['none', 'arrow', 'diamond', 'oval', 'stealth', 'triangle']);
const ARROWHEAD_SIZE_NAMES = Object.freeze(['sm', 'med', 'lg']);
const ARROWHEAD_SIZE_DEFAULT = 'med';
/** The normalised { type, width, length } of a headEnd/tailEnd request, or { detail } -- width/length default to 'med' (the OOXML default), frozen. */
function planArrowEnd(spec, fieldName, index) {
  if (spec === undefined) return { value: undefined };
  const bad = why => ({ detail: `step ${index}: set_shape_line ${fieldName} ${why}` });
  if (!spec || typeof spec !== 'object' || Array.isArray(spec) || Object.keys(spec).some(k => !['type', 'width', 'length'].includes(k))) return bad('must be { type, width?, length? } (no other keys)');
  if (!ARROWHEAD_TYPE_NAMES.includes(spec.type)) return bad(`type must be one of ${ARROWHEAD_TYPE_NAMES.join(' | ')}`);
  if (spec.width !== undefined && !ARROWHEAD_SIZE_NAMES.includes(spec.width)) return bad(`width must be one of ${ARROWHEAD_SIZE_NAMES.join(' | ')}`);
  if (spec.length !== undefined && !ARROWHEAD_SIZE_NAMES.includes(spec.length)) return bad(`length must be one of ${ARROWHEAD_SIZE_NAMES.join(' | ')}`);
  return { value: Object.freeze({ type: spec.type, width: spec.width || ARROWHEAD_SIZE_DEFAULT, length: spec.length || ARROWHEAD_SIZE_DEFAULT }) };
}
const { planWrapDistances } = require('./wrap-distances-fields.cjs'); // GH #466 U1-G5
const { setDistancesArgs } = require('../wrap-distance-xml.cjs'); // GH #466 U1-G5

// ---- set_textbox_layout (GH #441 U2) -----------------------------------------------------------------
// The inner margins (all FOUR together, EMU -- ApiShape.SetPaddings takes the four at once) and/or the vertical alignment of an EXISTING text box.
// Measured live (GH #441 U1): SetPaddings / SetVerticalTextAlign exist on ApiShape, and every value lands EXACTLY in the stored wps:bodyPr (lIns/tIns/rIns/bIns EMU, anchor t/ctr/b).
// The live read has neither inset nor anchor, so this family cannot judge the stored layout: the stored proof
// is read_shapes' `textbox` (the stored package) in the release-acceptance harness.
// GH #441 U-AF2: autofit (none/shrinkText/resizeShape) IS now writable --
// the public SetPaddings/SetVerticalTextAlign above have no autofit setter at all (the OLD claim
// this comment made), but the shape's own raw rawShape.setTextFitType(<AscFormat.text_fit_*>) is
// (AF1 v1-v4 LIVE, prod DS): the Bridge, word /13 (docx.shape.textbox.autofit.write/v1), the SAME
// "no public setter -> the Bridge" discipline set_shape_line's headEnd/tailEnd already uses. The
// engine computes fontScale/lnSpcReduction (shrinkText's own sub-fields) itself -- never written,
// never live-matched here, only RECORDED by the stored readback (textbox-stored-xml.cjs).
const TB_V_ALIGN = Object.freeze(['top', 'center', 'bottom']);
const TB_INSET_KEYS = Object.freeze(['left', 'top', 'right', 'bottom']);
const AUTOFIT_NAMES = Object.freeze(['none', 'shrinkText', 'resizeShape']);
// the live row's layout (ToJSON bodyPr -- measured FAITHFUL to the stored xml, GH #441 U1b): a requested inset / align is matched EXACTLY (EMU are exact), an unreadable or null field never matches
const layoutReadable = (row, op) => (op.insetsEmu ? ['lIns', 'tIns', 'rIns', 'bIns'].every(k => fieldReadable(row[k])) : true) && (op.verticalAlign ? fieldReadable(row.bodyAnchor) : true);
// GH #441 U-AF2: autofit is deliberately OUTSIDE layoutMatches' own field set -- it has NO
// in-session live read at all (AF1 LIVE: the shape's own getTextFitType() exists, but this
// family never reads the live row for it; the live `row` observation itself carries no
// textFitType field). layoutMatches/layoutReadable therefore judge insetsEmu/verticalAlign
// ONLY, exactly as before this unit -- the SAME narrow scope verifyPrimitive below relies on for
// its own live L1 check. Whether a `set_textbox_layout` REQUEST that also names autofit can be
// SATISFIED before dispatch is a SEPARATE question, answered at the two call sites below (never
// via this function), the SAME deferred-field discipline pageNumbering's own fieldMatches uses.
function layoutMatches(row, op) {
  if (!layoutReadable(row, op)) return false;
  if (op.insetsEmu && !(row.lIns === op.insetsEmu.left && row.tIns === op.insetsEmu.top && row.rIns === op.insetsEmu.right && row.bIns === op.insetsEmu.bottom)) return false;
  if (op.verticalAlign && row.bodyAnchor !== op.verticalAlign) return false;
  return true;
}
// ---- set_textbox_text (GH #441 U4) ---------------------------------------------------------------------------------------------------------------
// Replaces ALL paragraphs of an EXISTING text box: paragraphs[] = [{ text, bold?, fontSizePt?, alignment? }]. MECHANISM (measured, GH #441 U3 LIVE): the FIRST paragraph is rewritten IN PLACE
// (RemoveAllElements + AddText -- EXACT), every other existing paragraph is removed (RemoveElement, last to first) and the new ones are Pushed; NEVER clear-all + Push (that leaves an EMPTY
// first paragraph). A formatting field is applied with SetBold / SetFontSize(2 * pt: the engine takes HALF-points) / SetJc; a paragraph that names none keeps what it has -- the first paragraph its
// existing formatting (it is edited in place), every pushed one the default. The box layout (insets, anchor) and size are NOT touched.
const TT_MAX_PARAGRAPHS = 50;
const TT_MAX_TEXT = 500;
const TT_ALIGN = Object.freeze(['left', 'center', 'right']);
const TT_PLAIN = /^[^\u0000-\u001f\u007f]+$/;
const TT_KEYS = Object.freeze(['text', 'bold', 'fontSizePt', 'alignment', 'list', 'link']);
// GH #441 U6: a paragraph item may also carry `list` / `link`, and an item may be a TABLE ({ table: { rows } }). MEASURED LIVE by the U5 probe (stored word/document.xml after a real reopen): a list
// (CreateNumbering + SetNumbering(GetLevel(0))) lands as w:numPr with a defined numId, a table (Api.CreateTable + cell runs + the box DocContent Push) lands as ONE w:tbl in the w:txbxContent, a link
// (ApiParagraph.AddHyperlink / ApiRange.AddHyperlink on a Search hit) lands as w:hyperlink + an external relationship. NOT measured: list level > 0, link / table inside a grouped box, autofit (no setter).
const TT_LIST_TYPES = Object.freeze(['bullet', 'numbered']);
const TT_LIST_MAX_LEVEL = 8;
const TT_TABLE_MAX_ROWS = 20;
const TT_TABLE_MAX_COLS = 8;
const TT_CELL_MAX = 200;
const TT_CELL = /^[^\u0000-\u001f\u007f]*$/;
const TT_LINK_URL_MAX = 2048;
// the same shape as the add_link `href` (write-tools.cjs LINK_URL_PATTERN): an absolute http(s) URL or a mailto: address, no whitespace / control characters, every other scheme refused
const TT_LINK_URL = /^(https?:\/\/[^\s\u0000-\u001f/?#]+[^\s\u0000-\u001f]*|mailto:[^\s\u0000-\u001f]+)$/;
const isTable = p => !!p && typeof p === 'object' && p.table !== undefined;
// a table item has no text of its own: null at its index (the live read carries null for a non-paragraph element)
const paragraphTextsOf = op => op.paragraphs.map(p => (isTable(p) ? null : p.text));
const hasStructure = op => op.paragraphs.some(p => isTable(p) || p.list !== undefined || p.link !== undefined);
const hasFormatting = op => op.paragraphs.some(p => p.bold !== undefined || p.fontSizePt !== undefined || p.alignment !== undefined) || hasStructure(op);
const isInsetEmu = v => Number.isInteger(v) && v >= 0 && v <= MAX_MM * EMU_PER_MM;

// ---- set_shape_position (GH #439 U2) -----------------------------------------------------------------
// A floating shape's anchor position: exactly ONE of { relativeTo, offsetEmu } | { relativeTo, align } per axis.
// Only the measured reference frames / alignments are offered (inside / outside / character / line were not measured).
const POS_H_REL = Object.freeze(['page', 'margin', 'column']);
const POS_V_REL = Object.freeze(['page', 'margin', 'paragraph']);
const POS_H_ALIGN = Object.freeze(['left', 'center', 'right']);
const POS_V_ALIGN = Object.freeze(['top', 'center', 'bottom']);
const MAX_OFFSET_EMU = MAX_MM * EMU_PER_MM;
const OFFSET_TOLERANCE_EMU = 1; // the live ToJSON read rounds a fractional-mm offset by one EMU; the STORED value is exact
const isOffsetEmu = v => Number.isInteger(v) && v >= -MAX_OFFSET_EMU && v <= MAX_OFFSET_EMU;
const plainKeys = (o, keys) => !!o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).length === keys.length && keys.every(k => Object.prototype.hasOwnProperty.call(o, k));

/** One axis -> a frozen { relativeTo, offsetEmu } | { relativeTo, align }, or { detail }. */
function planAxis(axis, name, rels, aligns, step, index) {
  const fail = why => ({ detail: `step ${index}: ${step.intent} ${name} ${why}` });
  if (plainKeys(axis, ['relativeTo', 'offsetEmu'])) {
    if (!rels.includes(axis.relativeTo)) return fail(`relativeTo must be one of ${rels.join(' | ')}`);
    if (!isOffsetEmu(axis.offsetEmu)) return fail(`offsetEmu must be an integer within +-${MAX_OFFSET_EMU}`);
    return { value: Object.freeze({ relativeTo: axis.relativeTo, offsetEmu: axis.offsetEmu }) };
  }
  if (plainKeys(axis, ['relativeTo', 'align'])) {
    if (!rels.includes(axis.relativeTo)) return fail(`relativeTo must be one of ${rels.join(' | ')}`);
    if (!aligns.includes(axis.align)) return fail(`align must be one of ${aligns.join(' | ')}`);
    return { value: Object.freeze({ relativeTo: axis.relativeTo, align: axis.align }) };
  }
  return fail('must be exactly { relativeTo, offsetEmu } or { relativeTo, align }');
}

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a shape-edit intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const base = { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'delete_shape') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (delete_shape).${extra[0]}` };
    return { ok: true, operation: base };
  }
  if (step.intent === 'resize_shape') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', ...SIZE_KEYS].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (resize_shape).${extra[0]}` };
    const size = planDrawingSize(step, index, 'resize_shape', MIN_MM, MAX_MM); // GH #466 U1-G2: mm pair OR EMU pair, exactly one unit
    if (!size.ok) return size;
    return { ok: true, operation: { ...base, widthEmu: size.widthEmu, heightEmu: size.heightEmu } };
  }
  if (step.intent === 'set_textbox_layout') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'insetsEmu', 'verticalAlign', 'autofit', 'storedTextboxAutofitHold', 'storedTextboxAutofitNotATextbox'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_textbox_layout).${extra[0]}` };
    if (step.insetsEmu === undefined && step.verticalAlign === undefined && step.autofit === undefined) return { ok: false, detail: `step ${index}: set_textbox_layout needs at least one of insetsEmu / verticalAlign / autofit` };
    const out = {};
    if (step.insetsEmu !== undefined) {
      const ins = step.insetsEmu;
      if (!plainKeys(ins, TB_INSET_KEYS) || !TB_INSET_KEYS.every(k => isInsetEmu(ins[k]))) return { ok: false, detail: `step ${index}: set_textbox_layout insetsEmu must be exactly { left, top, right, bottom }, each an integer 0..${MAX_MM * EMU_PER_MM} EMU` };
      out.insetsEmu = Object.freeze({ left: ins.left, top: ins.top, right: ins.right, bottom: ins.bottom });
    }
    if (step.verticalAlign !== undefined) {
      if (!TB_V_ALIGN.includes(step.verticalAlign)) return { ok: false, detail: `step ${index}: set_textbox_layout verticalAlign must be one of ${TB_V_ALIGN.join(' | ')}` };
      out.verticalAlign = step.verticalAlign;
    }
    if (step.autofit !== undefined) {
      if (!AUTOFIT_NAMES.includes(step.autofit)) return { ok: false, detail: `step ${index}: set_textbox_layout autofit must be one of ${AUTOFIT_NAMES.join(' | ')}` };
      out.autofit = step.autofit;
    }
    // GH #441 U-AF2: storedTextboxAutofitHold is internal-only and only valid beside a
    // SOLE autofit request (never mixed with insetsEmu/verticalAlign) -- a caller-supplied hold,
    // or one beside the wrong fields, is a named refusal, never silently ignored.
    if (step.storedTextboxAutofitHold !== undefined) {
      if (step.storedTextboxAutofitHold !== true || step.autofit === undefined || step.insetsEmu !== undefined || step.verticalAlign !== undefined) {
        return { ok: false, detail: `step ${index}: storedTextboxAutofitHold is internal and only valid beside a sole autofit request` };
      }
      out.storedTextboxAutofitHolds = true;
    }
    // GH #441 U-AF2: the SAME internal-only, sole-autofit-request
    // constraint, for the PRE_DISPATCH not-a-textbox refusal set by resolveStoredTextboxAutofitSteps.
    if (step.storedTextboxAutofitNotATextbox !== undefined) {
      if (step.storedTextboxAutofitNotATextbox !== true || step.autofit === undefined || step.insetsEmu !== undefined || step.verticalAlign !== undefined) {
        return { ok: false, detail: `step ${index}: storedTextboxAutofitNotATextbox is internal and only valid beside a sole autofit request` };
      }
      out.storedTextboxAutofitNotATextboxes = true;
    }
    return { ok: true, operation: { ...base, ...out } };
  }
  if (step.intent === 'set_textbox_text') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'paragraphs'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_textbox_text).${extra[0]}` };
    const ps = step.paragraphs;
    if (!Array.isArray(ps) || ps.length < 1 || ps.length > TT_MAX_PARAGRAPHS) return { ok: false, detail: `step ${index}: set_textbox_text paragraphs must be an array of 1..${TT_MAX_PARAGRAPHS} items` };
    const out = [];
    for (const [i, p] of ps.entries()) {
      const bad = why => ({ ok: false, detail: `step ${index}: set_textbox_text paragraphs[${i}] ${why}` });
      if (!p || typeof p !== 'object' || Array.isArray(p)) return bad('must be { text, bold?, fontSizePt?, alignment?, list?, link? } or { table: { rows } }');
      if (p.table !== undefined) {
        if (Object.keys(p).length !== 1) return bad('a table item carries ONLY the table key');
        const t = p.table;
        if (!t || typeof t !== 'object' || Array.isArray(t) || Object.keys(t).length !== 1 || !Array.isArray(t.rows)) return bad('table must be exactly { rows: [[text, ...], ...] }');
        if (t.rows.length < 1 || t.rows.length > TT_TABLE_MAX_ROWS) return bad(`table.rows must have 1..${TT_TABLE_MAX_ROWS} rows (an empty table is refused)`);
        const cols = Array.isArray(t.rows[0]) ? t.rows[0].length : -1;
        if (cols < 1 || cols > TT_TABLE_MAX_COLS) return bad(`table rows must have 1..${TT_TABLE_MAX_COLS} cells`);
        for (const row of t.rows) {
          if (!Array.isArray(row) || row.length !== cols) return bad('every table row must have the same number of cells (no merged / ragged cells)');
          if (!row.every(c => typeof c === 'string' && c.length <= TT_CELL_MAX && TT_CELL.test(c))) return bad(`every table cell must be a single-line string of at most ${TT_CELL_MAX} characters (no control characters; empty is allowed)`);
        }
        out.push(Object.freeze({ table: Object.freeze({ rows: Object.freeze(t.rows.map(r => Object.freeze([...r]))) }) }));
        continue;
      }
      if (Object.keys(p).some(k => !TT_KEYS.includes(k))) return bad('must be { text, bold?, fontSizePt?, alignment?, list?, link? } or { table: { rows } }');
      if (typeof p.text !== 'string' || !norm(p.text) || p.text.length > TT_MAX_TEXT || !TT_PLAIN.test(p.text)) return { ok: false, detail: `step ${index}: set_textbox_text paragraphs[${i}].text must be a non-empty single-line string of at most ${TT_MAX_TEXT} characters (no control characters)` };
      if (p.bold !== undefined && typeof p.bold !== 'boolean') return { ok: false, detail: `step ${index}: set_textbox_text paragraphs[${i}].bold must be a boolean` };
      if (p.fontSizePt !== undefined && !(Number.isInteger(p.fontSizePt) && p.fontSizePt >= 1 && p.fontSizePt <= 400)) return { ok: false, detail: `step ${index}: set_textbox_text paragraphs[${i}].fontSizePt must be an integer 1..400` };
      if (p.alignment !== undefined && !TT_ALIGN.includes(p.alignment)) return { ok: false, detail: `step ${index}: set_textbox_text paragraphs[${i}].alignment must be one of ${TT_ALIGN.join(' | ')}` };
      let list;
      if (p.list !== undefined) {
        const l = p.list;
        if (!l || typeof l !== 'object' || Array.isArray(l) || Object.keys(l).some(k => k !== 'type' && k !== 'level')) return bad('list must be { type: bullet | numbered, level? }');
        if (!TT_LIST_TYPES.includes(l.type)) return bad(`list.type must be one of ${TT_LIST_TYPES.join(' | ')} (an unknown list type is refused)`);
        if (l.level !== undefined && !(Number.isInteger(l.level) && l.level >= 0 && l.level <= TT_LIST_MAX_LEVEL)) return bad(`list.level must be an integer 0..${TT_LIST_MAX_LEVEL}`);
        list = Object.freeze({ type: l.type, ...(l.level !== undefined ? { level: l.level } : {}) });
      }
      let link;
      if (p.link !== undefined) {
        const k = p.link;
        if (!k || typeof k !== 'object' || Array.isArray(k) || Object.keys(k).some(x => x !== 'href' && x !== 'text')) return bad('link must be { href, text? } (the target field is `href`, as in add_link)');
        if (typeof k.href !== 'string' || k.href.length > TT_LINK_URL_MAX || !TT_LINK_URL.test(k.href)) return bad('link.href must be an absolute http:// or https:// URL or a mailto: address (no whitespace / control characters; every other scheme is refused)');
        if (k.text !== undefined) {
          if (typeof k.text !== 'string' || !k.text || k.text.length > TT_MAX_TEXT || !TT_PLAIN.test(k.text)) return bad('link.text must be a non-empty single-line string');
          if (p.text.split(k.text).length - 1 !== 1) return bad('link.text must occur exactly once in the paragraph text (zero or several matches are refused, never a guessed one)');
        }
        link = Object.freeze({ href: k.href, ...(k.text !== undefined ? { text: k.text } : {}) });
      }
      out.push(Object.freeze({ text: p.text, ...(p.bold !== undefined ? { bold: p.bold } : {}), ...(p.fontSizePt !== undefined ? { fontSizePt: p.fontSizePt } : {}), ...(p.alignment !== undefined ? { alignment: p.alignment } : {}), ...(list ? { list } : {}), ...(link ? { link } : {}) }));
    }
    // the first paragraph of the box is rewritten IN PLACE (it stays a paragraph), and a table needs a paragraph after it: a box content that ends in a table is not measured
    if (isTable(out[0])) return { ok: false, detail: `step ${index}: set_textbox_text paragraphs[0] must be a text paragraph (the box's first paragraph is rewritten in place)` };
    if (out.some((x, i) => isTable(x) && isTable(out[i + 1]))) return { ok: false, detail: `step ${index}: set_textbox_text a table must be followed by a text paragraph (two adjacent tables are not measured)` };
    if (isTable(out[out.length - 1])) return { ok: false, detail: `step ${index}: set_textbox_text the LAST item must be a text paragraph (a table is never the last element of the box -- not measured)` };
    return { ok: true, operation: { ...base, paragraphs: Object.freeze(out) } };
  }
  if (step.intent === 'set_shape_wrap_distances') {
    // GH #466 U1-G5: the four wrap distances of an already-floating shape (ApiDrawing.SetDistances, argument order MEASURED (left, top, right, bottom)); no other field
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'distances'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_shape_wrap_distances).${extra[0]}` };
    const d = planWrapDistances(step, index);
    if (d.detail) return { ok: false, detail: d.detail };
    return { ok: true, operation: { ...base, distances: d.distances } };
  }
  if (step.intent === 'set_shape_position') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'horizontal', 'vertical'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_shape_position).${extra[0]}` };
    const h = planAxis(step.horizontal, 'horizontal', POS_H_REL, POS_H_ALIGN, step, index);
    if (h.detail) return { ok: false, detail: h.detail };
    const v = planAxis(step.vertical, 'vertical', POS_V_REL, POS_V_ALIGN, step, index);
    if (v.detail) return { ok: false, detail: v.detail };
    return { ok: true, operation: { ...base, horizontal: h.value, vertical: v.value } };
  }
  if (step.intent === 'set_shape_corner_radius') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'adj'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_shape_corner_radius).${extra[0]}` };
    if (!Number.isInteger(step.adj) || step.adj < 0 || step.adj > CORNER_ADJ_MAX) return { ok: false, detail: `step ${index}: set_shape_corner_radius adj must be an integer 0..${CORNER_ADJ_MAX} (the roundRect adjustment: 0 square .. 50000 fully round)` };
    return { ok: true, operation: { ...base, adj: step.adj } };
  }
  if (step.intent === 'set_shape_fill') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'fill', 'gradient', 'opacity'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_shape_fill).${extra[0]}` };
    const hasFill = step.fill !== undefined; const hasGrad = step.gradient !== undefined;
    if (hasFill && hasGrad) return { ok: false, detail: `step ${index}: set_shape_fill takes EITHER fill (a solid colour) OR gradient, not both` };
    if (!hasGrad && (typeof step.fill !== 'string' || !HEX_RE.test(step.fill))) return { ok: false, detail: `step ${index}: set_shape_fill fill must be a 6-digit hex colour (RRGGBB)` };
    if (step.opacity !== undefined && (!Number.isInteger(step.opacity) || step.opacity < 0 || step.opacity > 100)) return { ok: false, detail: `step ${index}: set_shape_fill opacity must be an integer 0..100 (percent, 100 = opaque)` };
    // GH #449 U4 (LIVE U3: the gradient fill JSON's top-level transparent stores the SAME a:alpha on EVERY stop): ONE opacity for the whole gradient, never per stop
    if (hasGrad) { const g = planGradient(step.gradient, index); if (g.detail) return { ok: false, detail: g.detail }; return { ok: true, operation: { ...base, gradient: g.gradient, ...(step.opacity !== undefined ? { opacity: step.opacity } : {}) } }; }
    return { ok: true, operation: { ...base, fill: step.fill.toUpperCase(), ...(step.opacity !== undefined ? { opacity: step.opacity } : {}) } };
  }
  const field = 'stroke';
  // GH #443 U2: set_shape_line also takes an optional widthEmu + dash + headEnd/tailEnd; `arrowhead` is accepted ONLY to be refused by name (that NAME has no engine setter -- GH #443 U1; headEnd/tailEnd is the DIFFERENT, working field, GH #443 U2)
  const lineKeys = step.intent === 'set_shape_line' ? ['widthEmu', 'dash', 'arrowhead', 'opacity', 'headEnd', 'tailEnd'] : [];
  if (step.intent === 'set_shape_line' && 'arrowhead' in step) return { ok: false, detail: `step ${index}: set_shape_line arrowhead: ${ARROWHEAD_REFUSAL} (the engine has no public arrowhead setter -- GH #443 U1)` };
  const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', field, ...lineKeys].includes(k));
  if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${extra[0]}` };
  if (step.intent === 'set_shape_line') {
    // GH #443 U2: stroke (colour) is required UNLESS headEnd/tailEnd is given -- a headEnd/tailEnd-only
    // call writes ONLY the arrowhead, the existing colour/width/dash/opacity are untouched (owner decision)
    const hasEnds = step.headEnd !== undefined || step.tailEnd !== undefined;
    if (step[field] === undefined && !hasEnds) return { ok: false, detail: `step ${index}: set_shape_line needs ${field}, or headEnd / tailEnd` };
    // widthEmu/dash/opacity only ever reach the engine inside the colour-rewrite path (commandBody), so a
    // headEnd/tailEnd-only call (stroke omitted) naming one of them would be silently ignored -- refused by name instead
    if (step[field] === undefined && (step.widthEmu !== undefined || step.dash !== undefined || step.opacity !== undefined)) return { ok: false, detail: `step ${index}: set_shape_line widthEmu/dash/opacity need ${field} too (a headEnd/tailEnd-only call does not touch them)` };
    if (step[field] !== undefined && (typeof step[field] !== 'string' || !HEX_RE.test(step[field]))) return { ok: false, detail: `step ${index}: ${step.intent} ${field} must be a 6-digit hex colour (RRGGBB)` };
    if (step.widthEmu !== undefined && !isStrokeWidthEmu(step.widthEmu)) return { ok: false, detail: `step ${index}: set_shape_line widthEmu must be an integer ${STROKE_WIDTH_MIN_EMU}..${STROKE_WIDTH_MAX_EMU} EMU` };
    if (step.dash !== undefined && !DASH_NAMES.includes(step.dash)) return { ok: false, detail: `step ${index}: set_shape_line dash must be one of ${DASH_NAMES.join(' | ')} (the OOXML preset-dash names)` };
    // GH #449 U4 (LIVE U3: a solid fill with the top-level transparent edited -> Api.FromJSON -> Api.CreateStroke -> SetLine stores a:alpha in a:ln): the line's opacity, an integer percent, 100 = opaque
    if (step.opacity !== undefined && (!Number.isInteger(step.opacity) || step.opacity < 0 || step.opacity > 100)) return { ok: false, detail: `step ${index}: set_shape_line opacity must be an integer 0..100 (percent, 100 = opaque)` };
    const head = planArrowEnd(step.headEnd, 'headEnd', index);
    if (head.detail) return { ok: false, detail: head.detail };
    const tail = planArrowEnd(step.tailEnd, 'tailEnd', index);
    if (tail.detail) return { ok: false, detail: tail.detail };
    return { ok: true, operation: { ...base, ...(step[field] !== undefined ? { stroke: step[field].toUpperCase() } : {}), ...(step.widthEmu !== undefined ? { widthEmu: step.widthEmu } : {}), ...(step.dash !== undefined ? { dash: step.dash } : {}), ...(step.opacity !== undefined ? { opacity: step.opacity } : {}), ...(head.value !== undefined ? { headEnd: head.value } : {}), ...(tail.value !== undefined ? { tailEnd: tail.value } : {}) } };
  }
  return { ok: true, operation: { ...base, [field]: step[field].toUpperCase() } };
}

// ---- the observation ------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];

/** The requested fill, as the docx-shapes-read.cjs projection would show it for a plain solid colour. */
const fillMatches = (row, hex) => fieldReadable(row.fill) && row.fill && typeof row.fill === 'object' && row.fill.type === 'solid'
  && row.fill.color && row.fill.color.type === 'srgb' && row.fill.color.color === hex;

/** GH #449 U2: the requested gradient as the live row shows it (type 'gradient', stops [{ pos, color }]): the stop count, every pos and every colour. The linear angle / radial kind is NOT readable from the row. */
const gradientMatches = (row, g) => fieldReadable(row.fill) && !!row.fill && typeof row.fill === 'object' && row.fill.type === 'gradient' && Array.isArray(row.fill.stops) && row.fill.stops.length === g.stops.length
  && g.stops.every((st, i) => row.fill.stops[i] && row.fill.stops[i].pos === st.pos && row.fill.stops[i].color && row.fill.stops[i].color.type === 'srgb' && row.fill.stops[i].color.color === st.color);
/** GH #449 U2: the set_shape_fill request as the row can confirm it -- a gradient by its stops; a solid by its colour (an opacity below 100 is NOT readable in-session, the stored a:alpha is the proof) */
const fillRequestMatches = (row, op) => (op.gradient ? gradientMatches(row, op.gradient) : fillMatches(row, op.fill));
/** GH #449 U4: does a read fill / stroke object SHOW an alpha (a colour alpha != 255, or a `transparent` field below 255)? -- an opaque request is never satisfied by one that does */
const hasAlpha = o => !!o && typeof o === 'object' && ((o.color && o.color.alpha !== undefined) || (typeof o.transparent === 'number' && o.transparent !== 255));
const cornerReadable = row => row.preset === 'roundRect' && typeof row.cornerAdj === 'number';

/** The requested line colour; GH #443 U2: and, when the step asks for one, the stroke WIDTH (an omitted width keeps shape-insert.cjs's one measured STROKE_WIDTH_EMU and is not compared). The DASH is not
 *  readable from the live row -- see classify / verifyPrimitive. */
const lineMatches = (row, hex, widthEmu) => fieldReadable(row.stroke) && row.stroke && typeof row.stroke === 'object'
  && row.stroke.color && row.stroke.color.type === 'srgb' && row.stroke.color.color === hex
  && (widthEmu === undefined || (fieldReadable(row.stroke.widthEmu) && row.stroke.widthEmu === widthEmu));

/** One axis of the requested position against the read row: the reference frame + (align string | offset within +-1 EMU). */
function axisMatches(rel, align, offset, want, judgeAlign) {
  if (rel !== want.relativeTo) return false;
  // a HORIZONTAL align is NOT judged on the read-back value: the live ToJSON / reader can return a different align string than the stored one and that alias is not measured -- only the reference
  // frame is checked; the stored OOXML is the proof (acceptance harness). GH #439 U3: the VERTICAL align IS judged -- its one known alias (a stored top read as outside) is mapped back in
  // docx-shapes-read.cjs (liveVerticalAlignToStored), so the row this verify sees equals the stored value (center / bottom were always read correctly)
  if (want.align !== undefined) return judgeAlign === true ? align === want.align : true;
  return !align && typeof offset === 'number' && Math.abs(offset - want.offsetEmu) <= OFFSET_TOLERANCE_EMU;
}

const positionReadable = row => ['drawingType', 'hRel', 'hAlign', 'hOffset', 'vRel', 'vAlign', 'vOffset'].every(k => fieldReadable(row[k]));

const positionMatches = (row, op) => positionReadable(row) && row.drawingType === 'anchor'
  && axisMatches(row.hRel, row.hAlign, row.hOffset, op.horizontal) && axisMatches(row.vRel, row.vAlign, row.vOffset, op.vertical, true);

/** The one row op.selector's chain resolves to, from a FRESH read -- never cached across calls. */
function targetRow(primary, op) {
  const anchor = resolveAnchor(primary, op.selector.afterParagraph);
  if (!anchor.ok) return { ok: false, reason: `anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` };
  const rows = shapeRows(primary);
  if (rows === null) return { ok: false, reason: 'shapes-unreadable' };
  const chain = resolveDrawingChain(rows, anchor.target.text, op.selector.ordinal);
  if (!chain.ok) return { ok: false, reason: chain.reason, step: chain.step, count: chain.count };
  return { ok: true, row: chain.row, anchorText: anchor.target.text };
}

// ---- classify / resolve ----------------------------------------------------------------------------

function classifyCore(primary, op) {
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `shape-edit-${t.reason}`, ...(t.step !== undefined ? { step: t.step } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  const row = t.row;
  if (op.intent === 'set_textbox_text') {
    const pt = row.paragraphTexts;
    if (!Array.isArray(pt)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-textbox-text-unreadable' } };
    // a box that already holds a NON-PARAGRAPH element (the live read has a null there) is refused BY NAME before anything is dispatched, unless the request itself carries a table (a re-apply of the same
    // structure replaces it). The callCommand body refuses the same state, but a refusal INSIDE the body only reaches the receipt as an unproven outcome -- this one is the named, dispatch-free answer.
    if (pt.some(t => t === null) && !op.paragraphs.some(isTable)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-textbox-has-non-paragraph-content' } };
    // the live read has the paragraph TEXTS, not their formatting: a request that names formatting is never SATISFIED (the same idempotent rewrite is repeated); a text-only request is
    if (!hasFormatting(op) && JSON.stringify(pt) === JSON.stringify(paragraphTextsOf(op))) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, paragraphs: pt.length } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (op.intent === 'set_textbox_layout') {
    // GH #441 U-AF2: the storedTextboxAutofitHolds no-op retry (same class as GH #466 U1-G8 /
    // GH #424 WRITE / GH #453 B's chart-marker hold) is handled in classify() ITSELF, before
    // this function is even called -- a true no-op does not need the runtime-write gate the
    // caller (classify()) checks right after it, so it must short-circuit earlier than this
    // family-generic core.
    if (!layoutReadable(row, op)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-layout-unreadable' } };
    // autofit has no live read at all (layoutMatches never considers it) -- a request naming it
    // can therefore NEVER be satisfied by the live insets/verticalAlign comparison alone, even
    // when those already match; only the pre-dispatch hold above (or the stored verify after a
    // real write) can prove it.
    if (op.autofit === undefined && layoutMatches(row, op)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, lIns: row.lIns, tIns: row.tIns, rIns: row.rIns, bIns: row.bIns, bodyAnchor: row.bodyAnchor } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  // GH #466 U1-G5: an INLINE shape has no wrap distances (SetDistances would store nothing) -- refused NAMED, the setter never called. Never SATISFIED: the shape row carries no distance field, so only the
  // SAVED package can say they already hold (the stored verify is the proof); the idempotent write is simply repeated.
  if (op.intent === 'set_shape_wrap_distances') {
    if (!fieldReadable(row.drawingType)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-wrap-distances-drawingtype-unreadable' } };
    if (row.drawingType !== 'anchor') return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-wrap-distances-requires-floating-source', drawingType: row.drawingType } };
    if (!fieldReadable(row.widthEmu) || !fieldReadable(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-size-unreadable' } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (op.intent === 'set_shape_position') {
    if (!positionReadable(row)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-position-unreadable' } };
    // an INLINE shape takes the setters silently (they return true, nothing is stored) -- refused NAMED, the setter never called
    if (row.drawingType !== 'anchor') return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-position-requires-floating-source', drawingType: row.drawingType } };
    // an align axis cannot be confirmed from the read path, so it is never SATISFIED -- the idempotent write is simply repeated
    if (op.horizontal.align === undefined && op.vertical.align === undefined && positionMatches(row, op)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, hRel: row.hRel, hAlign: row.hAlign, hOffset: row.hOffset, vRel: row.vRel, vAlign: row.vAlign, vOffset: row.vOffset } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (op.intent === 'delete_shape') return { state: 'APPLY', evidence: { anchor: t.anchorText, ordinal: op.selector.ordinal } };
  if (op.intent === 'resize_shape') {
    if (!fieldReadable(row.widthEmu) || !fieldReadable(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-size-unreadable' } };
    if (sizeMatches(row, op)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (op.intent === 'set_shape_corner_radius') {
    if (row.preset !== 'roundRect') return { state: 'FAIL_CLOSED', evidence: { reason: typeof row.preset === 'string' && !row.preset.startsWith('UNOBSERVABLE') ? 'shape-edit-corner-radius-requires-roundrect' : 'shape-edit-preset-unreadable', preset: row.preset } };
    if (!cornerReadable(row)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-corner-adj-unreadable' } };
    if (row.cornerAdj === op.adj) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, adj: row.cornerAdj } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (op.intent === 'set_shape_fill') {
    if (!fieldReadable(row.fill)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-fill-unreadable' } };
    // GH #449 U2: a gradient (its kind / angle) and an opacity below 100 are not readable from the live row -- never SATISFIED on them: the write is idempotent, the stored XML is the proof
    const unprovable = !!op.gradient || (op.opacity !== undefined && op.opacity < 100);
    if (!unprovable && fillMatches(row, op.fill) && !hasAlpha(row.fill)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, fill: op.fill } };
    return { state: 'APPLY', evidence: { anchor: t.anchorText } };
  }
  if (!fieldReadable(row.stroke)) return { state: 'FAIL_CLOSED', evidence: { reason: 'shape-edit-line-unreadable' } };
  // GH #443 U2: a requested DASH can not be proven from the live row (no dash field there) -- never SATISFIED on it: the write is idempotent, the stored XML is the proof. An omitted width / dash is
  // PRESERVED from the existing stroke (GH #443 U2 round 2), so a colour-only request is satisfied exactly when the colour matches
  // GH #449 U4: an opacity below 100 is not provable from the live row -- never SATISFIED on it; an OPAQUE request is not satisfied by a line the row shows with an alpha
  // GH #443 U2: a requested headEnd/tailEnd is NEVER SATISFIED from the live row either (no such field there) -- same discipline as dash; a stroke-less (headEnd/tailEnd-only) request has no op.stroke to match, so it never reaches SATISFIED here at all
  if (op.stroke !== undefined && op.headEnd === undefined && op.tailEnd === undefined && op.dash === undefined && !(op.opacity !== undefined && op.opacity < 100) && lineMatches(row, op.stroke, op.widthEmu) && !hasAlpha(row.stroke)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, stroke: op.stroke } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText } };
}

/**
 * GH #479 U10.v3: a delete of an object that is itself a pending change (or lives in a paragraph that is) is refused BEFORE
 * dispatch, named -- see pendingRevisionTargetGate. Only an APPLY decision is subject to it (a SATISFIED retry writes nothing).
 */
const hasLineEnds = op => op.intent === 'set_shape_line' && (op.headEnd !== undefined || op.tailEnd !== undefined);
const LINE_ENDS_WRITE_GATE_REASON = 'shape-line-ends-write-runtime-not-proven';
const lineEndsWriteProven = primary => !!(primary && primary.internalGate && primary.internalGate.lineEndsWriteBridge === true);
// GH #441 U-AF2: the SAME hard-gate shape headEnd/tailEnd above uses --
// set_textbox_layout's public SetPaddings/SetVerticalTextAlign have no autofit setter at all
// (AF1 v1-v4 LIVE, prod DS), so an unproven runtime refuses named rather than falling through.
const hasAutofit = op => op.intent === 'set_textbox_layout' && op.autofit !== undefined;
const AUTOFIT_WRITE_GATE_REASON = 'shape-textbox-autofit-write-runtime-not-proven';
// GH #441 U-AF2: the resolved slot's wps:wsp has NO wps:txbx in the
// stored package -- a CONFIRMED non-text-box, named pre-dispatch (the Bridge's own setTextFitType/
// getTextFitType check never actually discriminates: every wps:wsp shape has both methods).
const AUTOFIT_NOT_A_TEXTBOX_GATE_REASON = 'shape-textbox-autofit-not-a-textbox';
const autofitWriteProven = primary => !!(primary && primary.internalGate && primary.internalGate.textboxAutofitWriteBridge === true);

/**
 * GH #443 U2: the runtime gate for a headEnd/tailEnd request is checked FIRST, before any
 * target-matching or state-read -- the SAME gate-order table-dimensions.cjs's own classify() uses
 * for the word /11 exact-height write (docx.table.row.exactHeight.write/v1): the public API has no
 * arrowhead setter at all, so an unproven runtime refuses named rather than falling through to a
 * shape-not-found-shaped FAIL_CLOSED that would misname the real reason.
 */
function classify(primary, op) {
  if (hasLineEnds(op) && !lineEndsWriteProven(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: LINE_ENDS_WRITE_GATE_REASON } };
  // GH #441 U-AF2 no-op retry (the SAME class as GH #466 U1-G8 / GH #424
  // WRITE / GH #453 B's chart-marker hold): a SOLE autofit request the BEFORE package
  // already stores (op.storedTextboxAutofitHolds, set by docx-write-tools.cjs
  // resolveStoredTextboxAutofitSteps() from the saved package, never by a caller) is SATISFIED
  // before any dispatch -- checked BEFORE the runtime-write gate below: a true no-op needs no
  // Bridge proof, since nothing is written. The single-field guard (not just the flag): a mixed
  // op (insetsEmu/verticalAlign ALSO requested) is never granted SATISFIED this way, even if the
  // internal flag were somehow forced.
  if (op.storedTextboxAutofitHolds === true && op.insetsEmu === undefined && op.verticalAlign === undefined && op.autofit !== undefined) {
    return { state: 'SATISFIED', evidence: { anchor: op.selector && op.selector.afterParagraph, proof: 'stored-before-package-holds-the-requested-autofit' } };
  }
  // GH #441 U-AF2: the SAME SOLE-autofit-request guard, for a CONFIRMED
  // non-text-box slot (op.storedTextboxAutofitNotATextboxes, set ONLY from the saved package's
  // own wps:txbx check) -- refused NAMED here, BEFORE the Bridge runtime gate below, so nothing
  // is ever written on a shape the stored package already proves is not a text box.
  if (op.storedTextboxAutofitNotATextboxes === true && op.insetsEmu === undefined && op.verticalAlign === undefined && op.autofit !== undefined) {
    return { state: 'FAIL_CLOSED', evidence: { reason: AUTOFIT_NOT_A_TEXTBOX_GATE_REASON, anchor: op.selector && op.selector.afterParagraph } };
  }
  if (hasAutofit(op) && !autofitWriteProven(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: AUTOFIT_WRITE_GATE_REASON } };
  const result = classifyCore(primary, op);
  if (result.state !== 'APPLY') return result;
  const t = targetRow(primary, op);
  const blocks = blocksOf(primary);
  const anchorIdx = t.ok ? blocks.findIndex(b => b.kind === 'paragraph' && norm(b.text) === norm(t.anchorText)) : -1;
  const hosts = anchorIdx >= 0 && op.selector && Number.isInteger(op.selector.ordinal) ? [anchorIdx + op.selector.ordinal] : [];
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (hasLineEnds(op) && !lineEndsWriteProven(primary)) return { ok: false, target: null, selector, ambiguity: 'SHAPE_LINE_ENDS_WRITE_RUNTIME_NOT_PROVEN' };
  if (hasAutofit(op) && !autofitWriteProven(primary)) return { ok: false, target: null, selector, ambiguity: 'SHAPE_TEXTBOX_AUTOFIT_WRITE_RUNTIME_NOT_PROVEN' };
  const t = targetRow(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  return { ok: true, target: { kind: 'shape_edit', anchorText: t.anchorText, ordinal: op.selector.ordinal }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'shape_edit' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'shape-edit-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({
    family: 'shape-edit', action: op.intent, anchorText: target.anchorText, ordinal: target.ordinal,
    ...(op.intent === 'resize_shape' ? { widthEmu: op.widthEmu, heightEmu: op.heightEmu } : {}),
    ...(op.intent === 'set_shape_fill' ? { ...(op.fill !== undefined ? { fill: op.fill } : {}), ...(op.gradient ? { gradient: op.gradient } : {}), ...(op.opacity !== undefined ? { opacity: op.opacity, transparent: transparentOf(op.opacity) } : {}) } : {}),
    ...(op.intent === 'set_shape_corner_radius' ? { adj: op.adj } : {}),
    ...(op.intent === 'set_textbox_text' ? { paragraphs: op.paragraphs } : {}),
    // GH #441 U-AF2: autofit travels as its OWN product name (never mapped to the OOXML/AscFormat
    // name here -- the Bridge /13 handler owns that mapping, resolved BY NAME at call time, the
    // SAME "the Bridge owns the code table" discipline set_shape_line's headEnd/tailEnd uses above).
    ...(op.intent === 'set_textbox_layout' ? { ...(op.insetsEmu ? { insetsEmu: op.insetsEmu } : {}), ...(op.verticalAlign ? { verticalAlign: op.verticalAlign } : {}), ...(op.autofit !== undefined ? { autofit: op.autofit, bridgeTextboxAutofitWrite: true } : {}) } : {}),
    ...(op.intent === 'set_shape_wrap_distances' ? { distArgs: setDistancesArgs(op.distances) } : {}),
    ...(op.intent === 'set_shape_position' ? { horizontal: op.horizontal, vertical: op.vertical, tolerance: OFFSET_TOLERANCE_EMU } : {}),
    // GH #443 U2: headEnd/tailEnd travel as NAMES (type/width/length strings) -- the Bridge /12 handler owns the code table, never this file (see the module doc comment above)
    ...(op.intent === 'set_shape_line' ? { ...(op.stroke !== undefined ? { stroke: op.stroke } : {}), ...(op.widthEmu !== undefined ? { strokeWidthEmu: op.widthEmu } : {}), ...(op.dash !== undefined ? { dash: op.dash } : {}), ...(op.opacity !== undefined ? { opacity: op.opacity, transparent: transparentOf(op.opacity) } : {}), ...(op.headEnd !== undefined ? { headEnd: op.headEnd } : {}), ...(op.tailEnd !== undefined ? { tailEnd: op.tailEnd } : {}), ...(op.headEnd !== undefined || op.tailEnd !== undefined ? { bridgeLineEndsWrite: true } : {}) } : {}),
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand. Re-walks the chain live (drawing-resolve.cjs's chainFinderSource, dsClassType
 * 'shape') -- the SAME re-resolution discipline every other DOCX edit family uses, never a cached
 * paragraph/shape reference. Returns a RECEIPT: `{ ok: true, ... }` only when every guard passed AND
 * the engine call returned a truthy result; anything else is a failed write the core re-reads
 * (the driver's publicReceipt rule, image.cjs's own convention).
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const textOpts = { Numbering: false };
  ${chainFinderSource('shape')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const shape = objs.find(d => { try { return d.GetClassType() === 'shape'; } catch (_e) { return false; } });
  if (!shape) return { ok: false, reason: 'shape-gone-live' };
  if (m.action === 'set_textbox_text') {
    if (typeof shape.GetDocContent !== 'function') return { ok: false, reason: 'no-GetDocContent' };
    const content = shape.GetDocContent();
    if (!content || typeof content.GetElementsCount !== 'function' || typeof content.GetElement !== 'function' || typeof content.RemoveElement !== 'function' || typeof content.Push !== 'function') return { ok: false, reason: 'no-paragraph-operations' };
    const clean = e => String(e.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '');
    const count = content.GetElementsCount();
    // refuse BEFORE touching anything: an empty box, or content that is not paragraphs only (a table / list / drawing inside is not measured)
    if (count < 1) return { ok: false, reason: 'textbox-empty-content' };
    // an existing TABLE is replaced only by a request that itself carries a table (a re-apply of the same structure); a text-only request never silently drops one
    const wantsTable = m.paragraphs.some(x => x.table !== undefined);
    for (let q = 0; q < count; q += 1) { const el = content.GetElement(q); const cls = el ? el.GetClassType() : null; if (cls !== 'paragraph' && !(cls === 'table' && wantsTable)) return { ok: false, reason: 'textbox-has-non-paragraph-content' }; }
    const first = content.GetElement(0);
    if (first.GetClassType() !== 'paragraph') return { ok: false, reason: 'textbox-first-element-not-paragraph' };
    if (typeof first.RemoveAllElements !== 'function' || typeof first.AddText !== 'function') return { ok: false, reason: 'no-paragraph-edit' };
    // the box's EXPLICIT text colour is read BEFORE the first paragraph is cleared and set on every run written below: a fresh run has no w:color and takes the shape style colour (lt1, white), so an
    // explicitly black box turned invisible. ONLY the colour is carried (LIVE: the range text-pr also answers the INHERITED size, and writing it back stored a new explicit w:sz on every run) -- a read
    // that gives no explicit colour keeps the plain AddText path, byte for byte as before.
    const rgbOfTextPr = tp => {
      if (!tp) return null;
      try { let j = typeof tp.ToJSON === 'function' ? tp.ToJSON() : null; if (typeof j === 'string') j = JSON.parse(j); const c = j && j.color; if (c && c.auto === false && [c.r, c.g, c.b].every(n => Number.isInteger(n) && n >= 0 && n <= 255)) return [c.r, c.g, c.b]; } catch (_e) { /* fall through to the getter */ }
      try { const col = typeof tp.GetColor === 'function' ? tp.GetColor() : null; if (col && typeof col.IsAutoColor === 'function' && !col.IsAutoColor() && typeof col.GetHex === 'function') { const h = String(col.GetHex() || '').replace('#', ''); if (/^[0-9a-fA-F]{6}$/.test(h)) return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; } } catch (_e) { /* no readable colour */ }
      return null;
    };
    let inheritedRgb = null;
    try {
      for (let j = 0; j < first.GetElementsCount() && !inheritedRgb; j += 1) { const ch = first.GetElement(j); if (ch && ch.GetClassType() === 'run' && typeof ch.GetTextPr === 'function' && String(ch.GetText(textOpts) || '') !== '') inheritedRgb = rgbOfTextPr(ch.GetTextPr()); }
    } catch (_e) { inheritedRgb = null; }
    const canColour = !!inheritedRgb && typeof Api.CreateRun === 'function';
    const writeText = (paragraph, text) => {
      if (canColour && typeof paragraph.AddElement === 'function') { const run = Api.CreateRun(); run.AddText(text); if (typeof run.SetColor === 'function') run.SetColor(inheritedRgb[0], inheritedRgb[1], inheritedRgb[2], false); paragraph.AddElement(run); return; }
      paragraph.AddText(text);
    };
    first.RemoveAllElements();
    writeText(first, m.paragraphs[0].text);
    for (let q = count - 1; q >= 1; q -= 1) { if (content.RemoveElement(q) === false) return { ok: false, reason: 'remove-element-false' }; }
    // removing a LAST-position table can make the engine put an EMPTY paragraph after the first one (the content must end in a paragraph): whatever is left beyond the first paragraph is removed too, so a re-apply
    // starts from exactly ONE paragraph (a no-op, with nothing logged, on the plain U4 path)
    for (let left = content.GetElementsCount(); left > 1;) {
      if (content.RemoveElement(left - 1) === false) return { ok: false, reason: 'remove-element-false' };
      const now = content.GetElementsCount(); if (now >= left) break; // a removal that changed nothing cannot loop; the final read-back names the failure (text-not-applied-live)
      left = now;
    }
    // a table item: Api.CreateTable(cols, rows), the cell texts written through the cell's first paragraph (the box colour carried like every other run), then Pushed (U5 LIVE); AddElement at the end is the named fallback
    const buildTable = spec => {
      if (typeof Api.CreateTable !== 'function') return { reason: 'no-CreateTable' };
      const rowsN = spec.rows.length; const colsN = spec.rows[0].length;
      const t = Api.CreateTable(colsN, rowsN);
      if (!t || typeof t.GetRow !== 'function') return { reason: 'create-table-falsy' };
      // a fresh table has NO borders (LIVE: it read as tabbed text, not a table): ONE single border on all six sides (outer + inner), 0.5 pt (the size is in 1/8 pt), in the box text colour (black when the box names none)
      const bc = inheritedRgb || [0, 0, 0];
      for (const side of ['SetTableBorderTop', 'SetTableBorderBottom', 'SetTableBorderLeft', 'SetTableBorderRight', 'SetTableBorderInsideH', 'SetTableBorderInsideV']) {
        if (typeof t[side] !== 'function') return { reason: 'no-table-borders-api' };
        if (t[side]('single', 4, 0, bc[0], bc[1], bc[2]) === false) return { reason: 'setter-false-table-borders' };
      }
      for (let r = 0; r < rowsN; r += 1) for (let c = 0; c < colsN; c += 1) {
        const text = spec.rows[r][c];
        if (text === '') continue;
        const cp = t.GetRow(r).GetCell(c).GetContent().GetElement(0);
        if (!cp) return { reason: 'table-cell-paragraph-missing' };
        writeText(cp, text);
      }
      return { table: t };
    };
    // the engine keeps a document content ending in a paragraph: a table Pushed at the END may bring an EMPTY paragraph after it. That paragraph is REUSED for the next text item (never a ghost
    // empty paragraph between the table and the next text) -- a plan() rule guarantees a text item always follows a table.
    let autoPara = null;
    for (let k = 1; k < m.paragraphs.length; k += 1) {
      const item = m.paragraphs[k];
      if (item.table !== undefined) {
        const built = buildTable(item.table);
        if (!built.table) return { ok: false, reason: built.reason };
        const beforeN = content.GetElementsCount();
        let pushed = content.Push(built.table);
        if (pushed === false) { try { pushed = content.AddElement(content.GetElementsCount(), built.table); } catch (_e) { pushed = false; } }
        if (pushed === false) return { ok: false, reason: 'push-false' };
        const afterN = content.GetElementsCount();
        if (afterN === beforeN + 2) { const tail = content.GetElement(afterN - 1); if (tail && tail.GetClassType() === 'paragraph' && clean(tail) === '') autoPara = tail; }
        continue;
      }
      if (autoPara) { const reuse = autoPara; autoPara = null; writeText(reuse, item.text); continue; }
      const np = Api.CreateParagraph(); writeText(np, item.text); if (content.Push(np) === false) return { ok: false, reason: 'push-false' };
    }
    // consecutive list paragraphs of ONE type share ONE numbering (a numbered list counts on); any other paragraph or a table ends the run
    let curNum = null; let curType = null; let numSerial = 0; const markerDone = {};
    for (let k = 0; k < m.paragraphs.length; k += 1) {
      const pf = m.paragraphs[k];
      if (pf.table !== undefined) { curNum = null; curType = null; continue; }
      const para = content.GetElement(k);
      if (pf.bold !== undefined) { if (typeof para.SetBold !== 'function') return { ok: false, reason: 'no-SetBold' }; if (para.SetBold(pf.bold) === false) return { ok: false, reason: 'setter-false-bold' }; }
      if (pf.fontSizePt !== undefined) { if (typeof para.SetFontSize !== 'function') return { ok: false, reason: 'no-SetFontSize' }; if (para.SetFontSize(pf.fontSizePt * 2) === false) return { ok: false, reason: 'setter-false-font-size' }; }
      if (pf.alignment !== undefined) { if (typeof para.SetJc !== 'function') return { ok: false, reason: 'no-SetJc' }; if (para.SetJc(pf.alignment) === false) return { ok: false, reason: 'setter-false-alignment' }; }
      if (pf.list !== undefined) {
        if (typeof doc.CreateNumbering !== 'function' || typeof para.SetNumbering !== 'function') return { ok: false, reason: 'no-numbering-api' };
        if (!curNum || curType !== pf.list.type) { curNum = doc.CreateNumbering(pf.list.type); curType = pf.list.type; numSerial += 1; }
        if (!curNum || typeof curNum.GetLevel !== 'function') return { ok: false, reason: 'create-numbering-falsy' };
        const lvl = curNum.GetLevel(pf.list.level || 0);
        if (!lvl) return { ok: false, reason: 'numbering-level-falsy' };
        // the MARKER (bullet / number) has its OWN run properties (the numbering level's): a marker without an explicit colour takes the shape style colour (white) -- LIVE: every marker was in the text layer and
        // invisible on the page. The box text colour is set on the LEVEL (once per numbering and level), and read back where the engine answers it; an engine that cannot set it is a NAMED refusal, never a list the user cannot see.
        if (inheritedRgb && !markerDone[numSerial + ':' + (pf.list.level || 0)]) {
          const lvlPr = () => (typeof lvl.GetTextPr === 'function' ? lvl.GetTextPr() : null);
          const ltp = lvlPr();
          if (!ltp || typeof ltp.SetColor !== 'function') return { ok: false, reason: 'list-marker-colour-unavailable' };
          if (ltp.SetColor(inheritedRgb[0], inheritedRgb[1], inheritedRgb[2], false) === false) return { ok: false, reason: 'setter-false-marker-colour' };
          const back = rgbOfTextPr(lvlPr());
          if (back && back.join() !== inheritedRgb.join()) return { ok: false, reason: 'list-marker-colour-not-applied-live' };
          markerDone[numSerial + ':' + (pf.list.level || 0)] = true;
        }
        if (para.SetNumbering(lvl) === false) return { ok: false, reason: 'setter-false-numbering' };
      } else { curNum = null; curType = null; }
      if (pf.link !== undefined) {
        if (pf.link.text === undefined) {
          if (typeof para.AddHyperlink !== 'function') return { ok: false, reason: 'no-AddHyperlink' };
          if (para.AddHyperlink(pf.link.href, pf.link.href) === false) return { ok: false, reason: 'setter-false-link' };
        } else {
          if (typeof para.Search !== 'function') return { ok: false, reason: 'no-Search' };
          const hits = para.Search(pf.link.text, true) || [];
          if (hits.length !== 1) return { ok: false, reason: hits.length === 0 ? 'link-text-not-found-live' : 'link-text-ambiguous-live' };
          if (typeof hits[0].AddHyperlink !== 'function') return { ok: false, reason: 'no-range-AddHyperlink' };
          if (hits[0].AddHyperlink(pf.link.href, pf.link.href) === false) return { ok: false, reason: 'setter-false-link' };
        }
      }
    }
    // read the TEXTS back from the box itself: a return value proves nothing (GH #439), the paragraph list does
    const afterCount = content.GetElementsCount();
    if (afterCount !== m.paragraphs.length) return { ok: false, reason: 'text-not-applied-live' };
    for (let k = 0; k < afterCount; k += 1) {
      const el = content.GetElement(k); const want = m.paragraphs[k];
      if (want.table !== undefined) {
        if (!el || el.GetClassType() !== 'table') return { ok: false, reason: 'table-not-applied-live' };
        // the in-session proof of the table (the STORED w:tbl is the harness's): the row / cell counts and every cell text, where the engine answers them
        if (typeof el.GetRowsCount === 'function' && el.GetRowsCount() !== want.table.rows.length) return { ok: false, reason: 'table-not-applied-live' };
        if (typeof el.GetRow === 'function') {
          for (let r = 0; r < want.table.rows.length; r += 1) for (let c = 0; c < want.table.rows[0].length; c += 1) {
            const cell = el.GetRow(r).GetCell(c); const cp = cell && cell.GetContent().GetElement(0);
            if (!cp || clean(cp) !== want.table.rows[r][c]) return { ok: false, reason: 'table-not-applied-live' };
          }
        }
        continue;
      }
      if (clean(el) !== want.text) return { ok: false, reason: 'text-not-applied-live' };
    }
    return { ok: true };
  }
  if (m.action === 'set_textbox_layout') {
    // the setters answer true even where nothing is stored (GH #439), so a return value proves nothing: the layout is read BACK from the shape itself (ToJSON bodyPr, measured faithful, GH #441 U1b)
    const readLayout = () => { try { const j = JSON.parse(shape.ToJSON(false, false)); const findObj = (o, name, depth) => { if (!o || typeof o !== 'object' || depth > 8) return null; for (const k of Object.keys(o)) { if (k === name && o[k] && typeof o[k] === 'object') return o[k]; const r = findObj(o[k], name, depth + 1); if (r) return r; } return null; }; const findVal = (o, name, depth) => { if (!o || typeof o !== 'object' || depth > 8) return null; for (const k of Object.keys(o)) { const v = o[k]; if (k === name && v !== null && typeof v !== 'object') return v; if (v && typeof v === 'object') { const r = findVal(v, name, depth + 1); if (r !== null) return r; } } return null; }; const root = findObj(j, 'bodyPr', 0) || j; const a = findVal(root, 'anchor', 0); const nv = x => (x === null ? null : Number(x)); return { l: nv(findVal(root, 'lIns', 0)), t: nv(findVal(root, 'tIns', 0)), r: nv(findVal(root, 'rIns', 0)), b: nv(findVal(root, 'bIns', 0)), a: typeof a === 'string' ? ({ t: 'top', ctr: 'center', b: 'bottom' }[a] || a) : null }; } catch (_e) { return null; } };
    if (m.insetsEmu) {
      if (typeof shape.SetPaddings !== 'function') return { ok: false, reason: 'no-SetPaddings' };
      if (shape.SetPaddings(m.insetsEmu.left, m.insetsEmu.top, m.insetsEmu.right, m.insetsEmu.bottom) === false) return { ok: false, reason: 'setter-false-insets' };
    }
    if (m.verticalAlign) {
      if (typeof shape.SetVerticalTextAlign !== 'function') return { ok: false, reason: 'no-SetVerticalTextAlign' };
      if (shape.SetVerticalTextAlign(m.verticalAlign) === false) return { ok: false, reason: 'setter-false-vertical-align' };
    }
    // GH #441 U-AF2: the readback above (and its 'layout-unreadable-live'/'layout-not-applied-live'
    // checks) is for insetsEmu/verticalAlign ONLY -- an autofit-only request has neither, and must
    // not require this read to succeed for a field it never touches.
    if (m.insetsEmu || m.verticalAlign) {
      const after = readLayout();
      if (!after) return { ok: false, reason: 'layout-unreadable-live' };
      if (m.insetsEmu && !(after.l === m.insetsEmu.left && after.t === m.insetsEmu.top && after.r === m.insetsEmu.right && after.b === m.insetsEmu.bottom)) return { ok: false, reason: 'layout-not-applied-live' };
      if (m.verticalAlign && after.a !== m.verticalAlign) return { ok: false, reason: 'layout-not-applied-live' };
    }
    if (m.autofit !== undefined) {
      // GH #441 U-AF2: no public setter exists for autofit at all (AF1 v1-v4 LIVE) -- the one path
      // that DOES store it (the shape's own raw rawShape.setTextFitType(...), a LIVE probe round)
      // needs private_GetImpl(), an engine-internal call the direct-internal-guard owner decision
      // (2026-10-08, point 7) forbids in a family adapter. It lives in the word Bridge /13
      // (docx.shape.textbox.autofit.write/v1) instead; this re-resolves the target by the SAME
      // anchor/ordinal the chain-walk above already used, never trusting the already-resolved
      // 'shape' reference across the Bridge boundary (the SAME re-resolution discipline
      // set_shape_line's headEnd/tailEnd write above already uses).
      if (typeof __eoGh441Af2TextboxAutofitWrite !== 'function') return { ok: false, reason: 'no-textbox-autofit-write-bridge' };
      const r = __eoGh441Af2TextboxAutofitWrite({ afterParagraph: m.anchorText, ordinal: m.ordinal, autofit: m.autofit });
      if (r.ok !== true) return { ok: false, reason: r.reason };
    }
    return { ok: true };
  }
  if (m.action === 'set_shape_wrap_distances') {
    // GH #466 U1-G5 (prod LIVE): ApiDrawing.SetDistances(left, top, right, bottom) on an already-placed FLOATING shape stores all four distances. Re-checked inside the sandbox: still anchored, the setter exists and does not
    // refuse. The value is proven from the SAVED package (the shape row has no distance field), not here.
    let dt = null; try { dt = JSON.parse(shape.ToJSON(false, false)).drawingType; } catch (_e) {}
    if (dt !== 'anchor') return { ok: false, reason: 'shape-inline-live' };
    if (typeof shape.SetDistances !== 'function') return { ok: false, reason: 'no-SetDistances' };
    if (shape.SetDistances(m.distArgs[0], m.distArgs[1], m.distArgs[2], m.distArgs[3]) === false) return { ok: false, reason: 'setter-false-distances' };
    return { ok: true };
  }
  if (m.action === 'set_shape_position') {
    const readPos = () => { try { const j = JSON.parse(shape.ToJSON(false, false)); return { dt: j.drawingType, h: j.positionH || {}, v: j.positionV || {} }; } catch (_e) { return null; } };
    const axisOk = (a, w) => a.relativeFrom === w.relativeTo && (w.align !== undefined ? true : (!a.align && typeof a.posOffset === 'number' && Math.abs(a.posOffset - w.offsetEmu) <= m.tolerance));
    const before = readPos();
    if (!before || before.dt !== 'anchor') return { ok: false, reason: 'shape-inline-live' };
    if (typeof shape.SetHorPosition !== 'function' || typeof shape.SetVerPosition !== 'function' || typeof shape.SetHorAlign !== 'function' || typeof shape.SetVerAlign !== 'function') return { ok: false, reason: 'no-position-setter' };
    const hr = m.horizontal.align !== undefined ? shape.SetHorAlign(m.horizontal.relativeTo, m.horizontal.align) : shape.SetHorPosition(m.horizontal.relativeTo, m.horizontal.offsetEmu);
    if (hr === false) return { ok: false, reason: 'setter-false-horizontal' };
    const vr = m.vertical.align !== undefined ? shape.SetVerAlign(m.vertical.relativeTo, m.vertical.align) : shape.SetVerPosition(m.vertical.relativeTo, m.vertical.offsetEmu);
    if (vr === false) return { ok: false, reason: 'setter-false-vertical' };
    const after = readPos();
    if (!after || after.dt !== 'anchor' || !axisOk(after.h, m.horizontal) || !axisOk(after.v, m.vertical)) return { ok: false, reason: 'position-not-applied-live' };
    return { ok: true };
  }
  if (m.action === 'resize_shape') {
    if (typeof shape.SetSize !== 'function') return { ok: false, reason: 'no-SetSize' };
    return { ok: shape.SetSize(m.widthEmu, m.heightEmu) !== false };
  }
  if (m.action === 'set_shape_corner_radius') {
    // GH #449 U1c LIVE: GetGeometry() answers a COPY -- the mutated copy goes back through SetGeometry (stored prstGeom avLst val). The preset is re-checked live; the value is read back in-session.
    if (typeof shape.GetGeometry !== 'function' || typeof shape.SetGeometry !== 'function') return { ok: false, reason: 'no-geometry-api' };
    const g = shape.GetGeometry();
    if (!g || typeof g.GetPreset !== 'function' || g.GetPreset() !== 'roundRect') return { ok: false, reason: 'not-roundrect-live' };
    if (typeof g.SetAdjValue !== 'function') return { ok: false, reason: 'no-SetAdjValue' };
    if (g.SetAdjValue('adj', m.adj) === false) return { ok: false, reason: 'setter-false-adj' };
    if (shape.SetGeometry(g) === false) return { ok: false, reason: 'setter-false-geometry' };
    const back = shape.GetGeometry();
    if (!back || typeof back.GetAdjValue !== 'function' || back.GetAdjValue('adj') !== m.adj) return { ok: false, reason: 'corner-radius-not-applied-live' };
    return { ok: true };
  }
  if (m.action === 'set_shape_fill') {
    if (typeof shape.SetFill !== 'function' || typeof Api.CreateSolidFill !== 'function' || typeof Api.CreateRGBColor !== 'function') return { ok: false, reason: 'no-SetFill' };
    const toRgb = h => Api.CreateRGBColor(parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16));
    if (m.gradient) {
      // GH #449 U1c LIVE: CreateGradientStop(color, pos 0..100000) x N + CreateLinearGradientFill(stops, angle in 60000ths of a degree) + shape.SetFill(grad) store a gradFill with the stops
      const ctor = m.gradient.type === 'radial' ? 'CreateRadialGradientFill' : 'CreateLinearGradientFill';
      if (typeof Api.CreateGradientStop !== 'function') return { ok: false, reason: 'no-CreateGradientStop' };
      if (typeof Api[ctor] !== 'function') return { ok: false, reason: 'no-' + ctor };
      const stops = m.gradient.stops.map(st => Api.CreateGradientStop(toRgb(st.color), st.pos));
      const grad = m.gradient.type === 'radial' ? Api.CreateRadialGradientFill(stops) : Api.CreateLinearGradientFill(stops, (m.gradient.angle || 0) * 60000);
      if (!grad) return { ok: false, reason: 'gradient-fill-falsy' };
      if (shape.SetFill(grad) === false) return { ok: false, reason: 'setter-false-fill' };
      let n = -1;
      try { const j = JSON.parse(String(shape.GetFill().ToJSON())); const inner = j && j.type === 'fill' && j.fill && typeof j.fill === 'object' ? j.fill : j; n = inner && Array.isArray(inner.gsLst) ? inner.gsLst.length : -1; } catch (_e) { n = -1; }
      if (n !== m.gradient.stops.length) return { ok: false, reason: 'gradient-not-applied-live' };
      if (m.opacity === undefined || m.opacity >= 100) return { ok: true };
      // GH #449 U4 (LIVE U3): the gradient fill's own ToJSON with the top-level transparent field edited -> Api.FromJSON -> SetFill stores the SAME a:alpha on EVERY stop (the stops, colours and angle stay)
      if (typeof Api.FromJSON !== 'function') return { ok: false, reason: 'no-FromJSON' };
      const cur = typeof shape.GetFill === 'function' ? shape.GetFill() : null;
      let gj = null;
      try { gj = cur && typeof cur.ToJSON === 'function' ? JSON.parse(String(cur.ToJSON())) : null; } catch (_e) { gj = null; }
      if (!gj || typeof gj !== 'object') return { ok: false, reason: 'opacity-fill-json-unreadable' };
      if (!('transparent' in gj)) return { ok: false, reason: 'opacity-field-missing' };
      gj.transparent = m.transparent;
      const fadedGrad = Api.FromJSON(JSON.stringify(gj));
      if (!fadedGrad) return { ok: false, reason: 'opacity-fill-falsy' };
      if (shape.SetFill(fadedGrad) === false) return { ok: false, reason: 'setter-false-fill' };
      let n2 = -1;
      try { const j2 = JSON.parse(String(shape.GetFill().ToJSON())); const in2 = j2 && j2.type === 'fill' && j2.fill && typeof j2.fill === 'object' ? j2.fill : j2; n2 = in2 && Array.isArray(in2.gsLst) ? in2.gsLst.length : -1; } catch (_e) { n2 = -1; }
      if (n2 !== m.gradient.stops.length) return { ok: false, reason: 'gradient-not-applied-live' };
      return { ok: true };
    }
    const solid = Api.CreateSolidFill(toRgb(m.fill));
    if (m.opacity === undefined || m.opacity >= 100) return { ok: shape.SetFill(solid) !== false };
    // GH #449 U1d LIVE: the fill's own ToJSON with the top-level transparent field (0..255, 255 opaque) edited -> Api.FromJSON -> SetFill stores a:alpha = transparent / 255 * 100000
    if (typeof Api.FromJSON !== 'function') return { ok: false, reason: 'no-FromJSON' };
    if (shape.SetFill(solid) === false) return { ok: false, reason: 'setter-false-fill' };
    const cur = typeof shape.GetFill === 'function' ? shape.GetFill() : null;
    let j = null;
    try { j = cur && typeof cur.ToJSON === 'function' ? JSON.parse(String(cur.ToJSON())) : null; } catch (_e) { j = null; }
    if (!j || typeof j !== 'object') return { ok: false, reason: 'opacity-fill-json-unreadable' };
    if (!('transparent' in j)) return { ok: false, reason: 'opacity-field-missing' };
    j.transparent = m.transparent;
    const faded = Api.FromJSON(JSON.stringify(j));
    if (!faded) return { ok: false, reason: 'opacity-fill-falsy' };
    return { ok: shape.SetFill(faded) !== false };
  }
  if (m.action === 'set_shape_line') {
    if (m.stroke !== undefined) {
      if (typeof shape.SetLine !== 'function' || typeof Api.CreateStroke !== 'function' || typeof Api.CreateSolidFill !== 'function' || typeof Api.CreateRGBColor !== 'function') return { ok: false, reason: 'no-SetLine' };
      const rgb = Api.CreateRGBColor(parseInt(m.stroke.slice(0, 2), 16), parseInt(m.stroke.slice(2, 4), 16), parseInt(m.stroke.slice(4, 6), 16));
      // GH #443 U2 round 2 (owner decision): an OMITTED widthEmu / dash is PRESERVED from the EXISTING stroke, never silently reset. The existing stroke is read from shape.GetLine(): ToJSON first
      // (w, prstDash), then GetWidth / GetDashType; a value that cannot be read -- or a stroke carrying an arrowhead / a custom dash this write could not keep -- is a NAMED refusal, the document untouched.
      let width = m.strokeWidthEmu; let dash = m.dash;
      if (width === undefined || dash === undefined) {
        const cur = typeof shape.GetLine === 'function' ? shape.GetLine() : null;
        if (!cur) return { ok: false, reason: 'line-unreadable-cannot-preserve' };
        let j = null; try { j = typeof cur.ToJSON === 'function' ? JSON.parse(String(cur.ToJSON())) : null; } catch (_) { j = null; }
        const find = (o, k, d) => { if (!o || typeof o !== 'object' || d > 6) return undefined; for (const key of Object.keys(o)) { if (key === k && o[key] !== null && typeof o[key] !== 'object') return o[key]; const r = find(o[key], k, d + 1); if (r !== undefined) return r; } return undefined; };
        const ends = o => { if (!o || typeof o !== 'object') return false; for (const key of Object.keys(o)) { if ((key === 'headEnd' || key === 'tailEnd') && o[key] && typeof o[key] === 'object' && o[key].type && o[key].type !== 'none') return true; if (key === 'custDash' && o[key]) return true; if (ends(o[key])) return true; } return false; };
        // GH #443 U2: this refusal STAYS unconditional even now that an arrowhead can be written (below) --
        // find() is a generic deep search for a 'w' / 'prstDash' key, and an EndArrow instance has its OWN
        // 'w' field (width, GH #443 U3's own code table); on a line that already carries one, find could
        // silently return the ARROWHEAD's width instead of the LINE's. A caller that wants to change the
        // arrowhead on such a line supplies widthEmu/dash EXPLICITLY in the same call (skipping this read
        // entirely), never relying on preservation here.
        if (j && ends(j)) return { ok: false, reason: 'line-has-arrowhead-or-custom-dash-cannot-preserve' };
        if (width === undefined) {
          let w = j ? find(j, 'w') : undefined;
          if (typeof w !== 'number') { try { w = typeof cur.GetWidth === 'function' ? cur.GetWidth() : undefined; } catch (_) { w = undefined; } }
          if (typeof w !== 'number' || !isFinite(w) || w <= 0) return { ok: false, reason: 'line-width-unreadable-cannot-preserve' };
          width = w;
        }
        if (dash === undefined) {
          const known = ${JSON.stringify(DASH_NAMES)};
          let d = j ? find(j, 'prstDash') : undefined;
          if (typeof d !== 'string') { try { d = typeof cur.GetDashType === 'function' ? cur.GetDashType() : undefined; } catch (_) { d = undefined; } }
          // strict: only a KNOWN preset-dash NAME is kept; an absent / numeric / unknown value is a named refusal, never a silent "solid"
          if (typeof d === 'string' && known.includes(d)) dash = d;
          else return { ok: false, reason: 'line-dash-unreadable-cannot-preserve' };
        }
      }
      let strokeFill = Api.CreateSolidFill(rgb);
      if (m.opacity !== undefined && m.opacity < 100) {
        // GH #449 U4 (LIVE U3): a solid fill with the top-level transparent field edited -> Api.FromJSON -> Api.CreateStroke -> SetLine stores a:alpha in a:ln. The fill is built from a FRESH solid fill (its ToJSON
        // carries the transparent field, LIVE U1d), never from the shape's own fill -- the shape's fill is not touched.
        if (typeof Api.FromJSON !== 'function' || typeof strokeFill.ToJSON !== 'function') return { ok: false, reason: 'no-FromJSON' };
        let lj = null;
        try { lj = JSON.parse(String(strokeFill.ToJSON())); } catch (_e) { lj = null; }
        if (!lj || typeof lj !== 'object') return { ok: false, reason: 'opacity-fill-json-unreadable' };
        if (!('transparent' in lj)) return { ok: false, reason: 'opacity-field-missing' };
        lj.transparent = m.transparent;
        strokeFill = Api.FromJSON(JSON.stringify(lj));
        if (!strokeFill) return { ok: false, reason: 'opacity-fill-falsy' };
      }
      if (shape.SetLine(dash ? Api.CreateStroke(width, strokeFill, dash) : Api.CreateStroke(width, strokeFill)) === false) return { ok: false };
    }
    if (m.headEnd !== undefined || m.tailEnd !== undefined) {
      // GH #443 U2: the arrowhead is NOT reachable through shape.SetLine()/Api.CreateStroke() (that path
      // builds a brand-new line object with no arrowhead setter at all), and the one path that DOES store
      // it (the shape's OWN raw spPr.ln, a LIVE probe round) needs private_GetImpl() -- an engine-internal
      // call the direct-internal-guard owner decision (2026-10-08, point 7) forbids in a family adapter.
      // It lives in the word Bridge /12 (docx.shape.lineEnds.write/v1) instead; this re-resolves the
      // target by the SAME anchor/ordinal the chain-walk above already used, never trusting the
      // already-resolved 'shape' reference across the Bridge boundary (the SAME re-resolution discipline
      // docx.revision.single.write/v1 already uses).
      if (typeof __eoGh443U2LineEndsWrite !== 'function') return { ok: false, reason: 'no-line-ends-write-bridge' };
      // GH #443 U2b review finding (LIVE, the rev12 candidate): this file's own m.headEnd / m.tailEnd
      // carry the PRODUCT schema's field names (type/width/length, planArrowEnd above) -- the Bridge
      // /12 handler's contract (documentserver-patches/.../rev12-candidate/build-rev12.py,
      // eoLineEndsBuildEndArrow) reads type/w/len (the OOXML wire-attribute names, the SAME layer
      // storedEndAttrs() already uses). Sending width/length straight through left w/len undefined on
      // every call, so the handler silently defaulted BOTH to med -- the type landed (same key name
      // both layers), the requested size never did, and the Bridge receipt still reported APPLIED
      // because it only checks which setter names ran, never the values. Renamed HERE, at the ONE
      // place the Bridge-args are built, so the DS-block contract (and its rev12 build / sha) stays
      // untouched.
      const lineEndArgOf = e => ({ type: e.type, w: e.width, len: e.length });
      const r = __eoGh443U2LineEndsWrite({ afterParagraph: m.anchorText, ordinal: m.ordinal, ...(m.headEnd !== undefined ? { headEnd: lineEndArgOf(m.headEnd) } : {}), ...(m.tailEnd !== undefined ? { tailEnd: lineEndArgOf(m.tailEnd) } : {}) });
      if (r.ok !== true) return { ok: false, reason: r.reason };
    }
    return { ok: true };
  }
  // delete_shape -- GH #380 U2a LIVE review: remove the host paragraph too, but
  // ONLY when, after Delete(), its text is empty AND it carries no other drawing (NEVER
  // GetElementsCount() === 0 -- LIVE-measured one element remains, a named, corrected condition).
  if (typeof shape.Delete !== 'function') return { ok: false, reason: 'no-Delete' };
  const deleteRet = shape.Delete();
  if (deleteRet !== true) return { ok: false, reason: 'delete-returned-false' };
  let hostRemoved = null;
  try {
    const after = doc.GetElement(__targetParaIndex);
    const text = after ? String(after.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '') : null;
    let otherDrawings = null;
    try { otherDrawings = typeof after.GetAllDrawingObjects === 'function' ? (after.GetAllDrawingObjects() || []).length : null; } catch (_e3) { otherDrawings = null; }
    if (text === '' && otherDrawings === 0 && typeof after.Delete === 'function') hostRemoved = after.Delete();
    else hostRemoved = false;
  } catch (_e4) { hostRemoved = null; }
  return { ok: true, hostRemoved };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

function verifyPrimitive(op, before, after) {
  if (op.intent === 'delete_shape') {
    const b = targetRow(before && before.primary, op);
    if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
    const afterShapes = shapeRows(after && after.primary);
    if (afterShapes === null) return { ok: false, evidence: { reason: 'after-shapes-unreadable' } };
    // NOT "the same selector no longer resolves": when the host paragraph is removed (outcome
    // 'removed', verifyPreservation below), a LATER drawing in the same chain shifts into this
    // ordinal slot and the selector would resolve again -- to something else. The proof instead is
    // the DELETED shape's own CONTENT fingerprint (position-independent: no `previous`/`paragraph`,
    // both of which legitimately shift for a surviving neighbour) no longer present anywhere.
    const twins = afterShapes.filter(r => shapeContentKey(r) === shapeContentKey(b.row)).length;
    const gone = twins === 0;
    // a FAIL names WHY the content proof did not hold (additive, the verdict is unchanged): a shape of IDENTICAL content still present after the delete -- the target not
    // removed, or an identical-content twin that this position-independent key cannot tell from it
    if (!gone) return { ok: false, evidence: { anchor: b.anchorText, reason: `target-content-still-present:identical-rows=${twins}:before=${(shapeRows(before.primary) || []).length}:after=${afterShapes.length}` } };
    return { ok: true, evidence: { anchor: b.anchorText } };
  }
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const row = a.row;
  if (op.intent === 'resize_shape') return { ok: sizeMatches(row, op), evidence: { anchor: a.anchorText, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
  if (op.intent === 'set_shape_corner_radius') return { ok: cornerReadable(row) && row.cornerAdj === op.adj, evidence: { anchor: a.anchorText, preset: row.preset, cornerAdj: row.cornerAdj } };
  if (op.intent === 'set_shape_fill') return { ok: fillRequestMatches(row, op), evidence: { anchor: a.anchorText, fill: row.fill, ...(op.gradient ? { gradientKindAngleReadBackInSession: false } : {}), ...(op.opacity !== undefined && op.opacity < 100 ? { opacityReadBackInSession: false, note: 'the stored a:alpha in word/document.xml is the proof' } : {}) } };
  if (op.intent === 'set_textbox_text') return { ok: Array.isArray(row.paragraphTexts) && JSON.stringify(row.paragraphTexts) === JSON.stringify(paragraphTextsOf(op)), evidence: { anchor: a.anchorText, paragraphs: Array.isArray(row.paragraphTexts) ? row.paragraphTexts.length : null, formattingProvenInSession: false } };
  if (op.intent === 'set_textbox_layout') return { ok: layoutMatches(row, op), evidence: { anchor: a.anchorText, lIns: row.lIns, tIns: row.tIns, rIns: row.rIns, bIns: row.bIns, bodyAnchor: row.bodyAnchor } };
  // GH #466 U1-G5: the shape row has NO distance field, so the VALUE is not judged here -- the SAVED package is the proof (persistence.wrapDistancesStored). L1: the target is still a floating shape of the SAME
  // size; the size rides in the evidence (the stored verify finds the target anchor by its extent).
  if (op.intent === 'set_shape_wrap_distances') {
    const bb = targetRow(before && before.primary, op);
    const sizeKept = fieldReadable(row.widthEmu) && fieldReadable(row.heightEmu) && bb.ok && bb.row.widthEmu === row.widthEmu && bb.row.heightEmu === row.heightEmu;
    return { ok: row.drawingType === 'anchor' && sizeKept, evidence: { anchor: a.anchorText, drawingType: row.drawingType, widthEmu: row.widthEmu, heightEmu: row.heightEmu, sizeKept: !!sizeKept } };
  }
  if (op.intent === 'set_shape_position') return { ok: positionMatches(row, op), evidence: { anchor: a.anchorText, drawingType: row.drawingType, hRel: row.hRel, hAlign: row.hAlign, hOffset: row.hOffset, vRel: row.vRel, vAlign: row.vAlign, vOffset: row.vOffset } };
  // GH #443 U2: the dash is NOT read back in-session (the live row has no dash field) -- named here; the STORED a:prstDash is the proof (release-acceptance). An omitted width is PRESERVED: the
  // after-width must equal the BEFORE row's width (the live row carries stroke.widthEmu), so a silent width reset fails the verify
  const b = targetRow(before && before.primary, op);
  // GH #443 U2: a headEnd/tailEnd-only call (op.stroke undefined) touches NEITHER colour nor width/dash/
  // opacity (plan() requires stroke whenever any of those is given) -- the live row's stroke must stay
  // BYTE-IDENTICAL to the before state; the arrowhead itself is never read back in-session (the stored
  // a:ln a:headEnd/a:tailEnd is the proof, release-acceptance harness).
  if (op.stroke === undefined) {
    const strokeUnchanged = b.ok && fieldReadable(b.row.stroke) && fieldReadable(row.stroke) && JSON.stringify(row.stroke) === JSON.stringify(b.row.stroke);
    return { ok: strokeUnchanged, evidence: { anchor: a.anchorText, stroke: row.stroke, strokeUnchanged, headEndReadBackInSession: false, tailEndReadBackInSession: false, note: 'the stored a:ln a:headEnd/a:tailEnd in word/document.xml is the proof' } };
  }
  const keptWidth = op.widthEmu !== undefined || !b.ok || !fieldReadable(b.row.stroke) || !b.row.stroke || typeof b.row.stroke !== 'object' || !fieldReadable(b.row.stroke.widthEmu)
    || (row.stroke && typeof row.stroke === 'object' && row.stroke.widthEmu === b.row.stroke.widthEmu);
  return { ok: lineMatches(row, op.stroke, op.widthEmu) && keptWidth, evidence: { anchor: a.anchorText, stroke: row.stroke, ...(op.opacity !== undefined && op.opacity < 100 ? { opacityReadBackInSession: false, opacityNote: 'the stored a:alpha inside a:ln in word/document.xml is the proof' } : {}), ...(op.widthEmu === undefined ? { widthPreserved: keptWidth } : {}), ...(op.dash !== undefined ? { dashReadBackInSession: false, dashNote: 'the dash is not part of the live shape read; the stored a:prstDash in word/document.xml is the proof' } : {}), ...(op.headEnd !== undefined ? { headEndReadBackInSession: false } : {}), ...(op.tailEnd !== undefined ? { tailEndReadBackInSession: false } : {}) } };
}

/** Every OTHER shape's richer identity (text/size/paragraph/preset/fill/stroke/placement -- everything
 * an edit intent in this family could touch, deliberately NOT shape-insert.cjs's own narrower shapeKey,
 * which omits fill/stroke/preset and would therefore be blind to this family's own writes landing on
 * the wrong shape). */
const shapeEditKey = r => JSON.stringify([r.text, r.widthEmu, r.heightEmu, r.paragraph, r.previous, r.drawingType, r.wrapType, r.behindDoc, r.hRel, r.hAlign, r.hOffset, r.vRel, r.vAlign, r.vOffset, r.preset, r.cornerAdj, r.fill, r.stroke, r.lIns, r.tIns, r.rIns, r.bIns, r.bodyAnchor, r.paragraphTexts]);

/** The SAME identity, WITHOUT `paragraph`/`previous` -- position-independent, for comparisons that
 * must survive a legitimate position shift (a surviving neighbour's `previous` moves when the host
 * paragraph between it and the anchor is removed; a NAMED, accepted limit: two shapes with otherwise
 * identical content are indistinguishable by this key, the same class shape-insert.cjs's own RETRY
 * IDENTITY already accepts). */
const shapeContentKey = r => JSON.stringify([r.text, r.widthEmu, r.heightEmu, r.drawingType, r.wrapType, r.behindDoc, r.hRel, r.hAlign, r.hOffset, r.vRel, r.vAlign, r.vOffset, r.preset, r.fill, r.stroke]);

const { multisetPreserved } = require('../../../shared/multiset.cjs');

/** The body as blocks, excluding `exceptIndex` (the target's own host paragraph, which THIS family's
 * own write may legitimately remove) -- every block's canonicalBlock, in order. */
function bodyKeyExcept(primary, exceptIndex) {
  return JSON.stringify(blocksOf(primary).filter((_, i) => i !== exceptIndex).map(b => canonicalBlock(b)));
}

function verifyPreservationCore(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const beforeShapes = shapeRows(before.primary);
  const afterShapes = shapeRows(after && after.primary);
  if (beforeShapes === null || afterShapes === null) return { ok: false, evidence: { reason: 'the shape list is unobservable (before or after)' } };
  const beforeCharts = chartRows(before.primary) || [];
  const afterCharts = chartRows(after && after.primary) || [];
  const chartsOk = beforeCharts.length === afterCharts.length;
  const beforeImages = imageRows(before.primary) || [];
  const afterImages = imageRows(after && after.primary) || [];
  const imagesOk = beforeImages.length === afterImages.length;

  if (op.intent === 'delete_shape') {
    // shapeContentKey (position-independent), not shapeEditKey: a surviving neighbour's `previous`
    // legitimately shifts when the host paragraph between it and the anchor is removed (module doc,
    // verifyPrimitive above carries the fuller reasoning).
    const isTarget = r => r === b.row;
    const shapesOk = afterShapes.length === beforeShapes.length - 1 && multisetPreserved(beforeShapes, afterShapes, shapeContentKey, isTarget);
    // the host paragraph: EITHER unchanged (present, empty) OR removed (one block fewer) -- the
    // LIVE review's own dual-outcome correction (module doc above), never assumed either way.
    const anchorBefore = blocksOf(before.primary).findIndex(blk => blk.kind === 'paragraph' && norm(blk.text) === norm(b.anchorText));
    const targetBlockIndex = anchorBefore >= 0 ? anchorBefore + op.selector.ordinal : -1;
    const beforeBlocks = blocksOf(before.primary);
    const afterBlocks = blocksOf(after && after.primary);
    const paraPresent = targetBlockIndex >= 0 && beforeBlocks[targetBlockIndex] && afterBlocks[targetBlockIndex]
      && afterBlocks[targetBlockIndex].kind === 'paragraph' && norm(afterBlocks[targetBlockIndex].text) === '' && afterBlocks.length === beforeBlocks.length
      && bodyKeyExcept(before.primary, targetBlockIndex) === bodyKeyExcept(after.primary, targetBlockIndex);
    const paraRemoved = targetBlockIndex >= 0 && afterBlocks.length === beforeBlocks.length - 1
      && JSON.stringify(beforeBlocks.slice(0, targetBlockIndex).map(canonicalBlock)) === JSON.stringify(afterBlocks.slice(0, targetBlockIndex).map(canonicalBlock))
      && JSON.stringify(beforeBlocks.slice(targetBlockIndex + 1).map(canonicalBlock)) === JSON.stringify(afterBlocks.slice(targetBlockIndex).map(canonicalBlock));
    const bodyOk = paraPresent || paraRemoved;
    return { ok: shapesOk && chartsOk && imagesOk && bodyOk, evidence: { shapesOk, chartsOk, imagesOk, hostParagraphOutcome: paraPresent ? 'present' : (paraRemoved ? 'removed' : 'neither') } };
  }

  // an edit (resize/fill/line): the target's OWN row is expected to change, so it cannot be matched
  // by reference across two separate observations -- exclude it from EACH side by its own, freshly
  // re-resolved identity in that observation, then compare the REMAINING rows as a multiset.
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const othersBefore = beforeShapes.filter(r => r !== b.row);
  const othersAfter = afterShapes.filter(r => r !== a.row);
  const shapesOk = othersAfter.length === othersBefore.length && multisetPreserved(othersBefore, othersAfter, shapeEditKey, () => false);
  const sameBody = JSON.stringify(blocksOf(before.primary).map(bl => canonicalBlock(bl))) === JSON.stringify(blocksOf(after && after.primary).map(bl => canonicalBlock(bl)));
  // a set_textbox_text step must leave ITS OWN box's size and layout (insets, anchor) exactly as they were
  const ownLayoutOk = op.intent !== 'set_textbox_text' || (['widthEmu', 'heightEmu'].every(k => (b.row[k] === a.row[k])) && ['lIns', 'tIns', 'rIns', 'bIns', 'bodyAnchor'].every(k => b.row[k] === a.row[k]));
  return { ok: shapesOk && chartsOk && imagesOk && sameBody && ownLayoutOk, evidence: { shapesOk, chartsOk, imagesOk, sameBody, ...(op.intent === 'set_textbox_text' ? { ownLayoutOk } : {}) } };
}

function wholeTaskChecks(op, finalObservation) {
  if (op.intent === 'delete_shape') {
    // NOT "the selector no longer resolves" -- this layer has no `before`, and when the host
    // paragraph is removed a surviving neighbour legitimately shifts into the same ordinal slot
    // (verifyPrimitive's own module doc). The per-operation L1 (which DOES have `before`) is the
    // real proof -- the SAME deferral image.cjs's own wholeTaskChecks uses for delete_image.
    const rows = shapeRows(finalObservation && finalObservation.primary);
    return [{ name: `${op.id}: delete_shape -- shapes readable after the task`, ok: Array.isArray(rows) }];
  }
  const t = targetRow(finalObservation.primary, op);
  if (op.intent === 'resize_shape') return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" is ${op.widthEmu}x${op.heightEmu} EMU`, ok: t.ok && sizeMatches(t.row, op) }];
  if (op.intent === 'set_textbox_text') return [{ name: `${op.id}: the text box after "${op.selector.afterParagraph}" holds exactly the requested paragraphs`, ok: t.ok && Array.isArray(t.row.paragraphTexts) && JSON.stringify(t.row.paragraphTexts) === JSON.stringify(paragraphTextsOf(op)), operationId: op.id, ...(hasFormatting(op) ? { notProven: [...(op.paragraphs.some(p => p.bold !== undefined || p.fontSizePt !== undefined || p.alignment !== undefined) ? ['paragraph-formatting-not-read-back-in-session'] : []), ...(hasStructure(op) ? ['paragraph-structure-not-read-back-in-session'] : [])] } : {}) }];
  if (op.intent === 'set_textbox_layout') return [{ name: `${op.id}: the text box after "${op.selector.afterParagraph}" has the requested layout`, ok: t.ok && layoutMatches(t.row, op) }];
  if (op.intent === 'set_shape_wrap_distances') return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" is still a floating shape (the distances are proven from the saved package)`, ok: t.ok && t.row.drawingType === 'anchor' }];
  if (op.intent === 'set_shape_position') return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" is at the requested position`, ok: t.ok && positionMatches(t.row, op) }];
  if (op.intent === 'set_shape_corner_radius') return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" has corner radius adj ${op.adj}`, ok: t.ok && cornerReadable(t.row) && t.row.cornerAdj === op.adj }];
  if (op.intent === 'set_shape_fill') return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" fill is ${op.gradient ? `a ${op.gradient.type} gradient of ${op.gradient.stops.length} stops` : `#${op.fill}${op.opacity !== undefined && op.opacity < 100 ? ` at ${op.opacity}% opacity (not read back in-session)` : ''}`}`, ok: t.ok && fillRequestMatches(t.row, op) }];
  // GH #443 U2 review finding (LIVE, the rev12 candidate): a headEnd/tailEnd-ONLY request has op.stroke
  // undefined -- the fallback below used to call lineMatches(t.row, op.stroke, ...) anyway, which
  // compares the row's REAL, already-stored colour against `undefined` and always fails. headEnd/
  // tailEnd are not read back in-session at all (verifyPrimitive's own established discipline
  // above), so there is nothing live to assert here beyond the row staying readable; the stored
  // a:headEnd/a:tailEnd is the proof, the same division of labour every other not-read-back-in-
  // session field on this intent already uses (dash, opacity).
  if (op.stroke === undefined) return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" line end(s) written (not read back in-session -- the stored a:headEnd/a:tailEnd in word/document.xml is the proof)`, ok: t.ok, notProven: ['lineEnds-not-read-back-in-session'] }];
  return [{ name: `${op.id}: the shape after "${op.selector.afterParagraph}" line colour is #${op.stroke}${op.widthEmu !== undefined ? ` and width ${op.widthEmu} EMU` : ''}${op.dash !== undefined ? ' (the dash is not read back in-session)' : ''}${op.opacity !== undefined && op.opacity < 100 ? ` at ${op.opacity}% opacity (not read back in-session)` : ''}`, ok: t.ok && lineMatches(t.row, op.stroke, op.widthEmu) }];
}

// refs: none -- a shape's edit/delete is not a body text unit a later step can name
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptObjectEdit(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  targetRow, fillMatches, gradientMatches, fillRequestMatches, planGradient, transparentOf, lineMatches, positionMatches, layoutMatches, shapeEditKey, shapeContentKey, multisetPreserved, INTENTS, HEX_RE, MIN_MM,
  ARROWHEAD_TYPE_NAMES, ARROWHEAD_SIZE_NAMES, AUTOFIT_NAMES,
};
