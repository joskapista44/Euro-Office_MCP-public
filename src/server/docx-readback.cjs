'use strict';

/**
 * GH #466 U1-G0: an additive `readback` on every docx_execute_task operation of the receipt -- the value the document holds NOW for the field(s) the step set,
 * so a caller measuring a layout correction (position / size / spacing) reads the stored value off the receipt instead of re-reading the document.
 *
 *   readback        { field: value } | null   -- ONLY a value an existing verify already read (never derived from the request, never a guess)
 *   readbackSource  'stored-package' | 'live-verify' | 'none' | 'mixed'
 *   readbackReason  (source none) the named reason there is no value
 *   readbackFieldSources  (source mixed) { field: 'stored-package' | 'live-verify' }
 *
 * No new read tool and no new editor call: `live-verify` is lifted from the L1 evidence the family's own verifyPrimitive already returned (the engine's in-session
 * read after the write); `stored-package` comes from the saved-package verifies docx-write-tools.cjs already runs (section distance / start / type) and OVERRIDES the
 * live value of the same field (the stored package is the stronger proof). Only an APPLIED step with a PASSing L1 carries a live readback; every other step is `none` + reason.
 */

const LIVE = 'live-verify';
const STORED = 'stored-package';
const NONE = 'none';

const isObj = x => x !== null && typeof x === 'object' && !Array.isArray(x);
const has = (o, k) => isObj(o) && o[k] !== undefined;

/** { k: o[k] } for every key; null when any key is missing (a partial readback would read as complete). */
function pickAll(o, keys) {
  if (!isObj(o)) return null;
  const out = {};
  for (const k of keys) { if (o[k] === undefined) return null; out[k] = o[k]; }
  return out;
}

/** OOXML EMU is an integer; the engine's live value can carry floating-point noise (1800001.0000000002 -- stored in mm, scaled back). An EMU field is rounded; a non-number (an UNOBSERVABLE marker) is left as read. */
const emuInt = v => (typeof v === 'number' && Number.isFinite(v) ? Math.round(v) : v);
const withEmuInt = (o, keys) => { if (!o) return o; const out = { ...o }; for (const k of keys) if (k in out) out[k] = emuInt(out[k]); return out; };

const SHAPE_SIZE = ev => withEmuInt(pickAll(ev, ['widthEmu', 'heightEmu']), ['widthEmu', 'heightEmu']);
const POSITION = ev => withEmuInt(pickAll(ev, ['hRel', 'hAlign', 'hOffset', 'vRel', 'vAlign', 'vOffset']), ['hOffset', 'vOffset']);

function pageSetupReadback(ev) {
  const sec = ev && ev.sectionReadAfter; const fields = ev && ev.fields;
  if (!isObj(sec) || !isObj(fields)) return null;
  const out = {};
  for (const f of Object.keys(fields)) {
    if (f === 'size') { const s = pickAll(sec, ['pageWidth', 'pageHeight']); if (!s) return null; out.size = fields.size && fields.size.form === 'twips' ? { widthTwips: s.pageWidth, heightTwips: s.pageHeight } : { width: s.pageWidth, height: s.pageHeight }; } // GH #466 U1-G1: the arbitrary-size form reads back in its own keys (the stored value adds the orientation)
    else if (f === 'margins') { if (!isObj(sec.margins)) return null; out.margins = { ...sec.margins }; }
    else if (f === 'columns') { if (!has(sec, 'columnsCount')) return null; out.columns = { count: sec.columnsCount, ...(has(sec, 'columnsSpaces') ? { spaces: sec.columnsSpaces } : {}), ...(fields.columns && fields.columns.widths && has(sec, 'columnsWidths') ? { widths: sec.columnsWidths } : {}) }; }
    else if (['startPageNumber', 'type', 'headerDistance', 'footerDistance'].includes(f)) { if (!has(sec, f)) return null; out[f] = sec[f]; }
    else return null;
  }
  return Object.keys(out).length ? out : null;
}

function tableDimensionsReadback(ev) {
  const dims = ev && ev.dimensionsAfter; const fields = ev && ev.fields;
  if (!isObj(dims) || !isObj(fields) || !Array.isArray(dims.rows)) return null;
  const out = {};
  if (fields.rowHeights) {
    out.rowHeights = [];
    for (const h of fields.rowHeights) { const row = dims.rows[h.row]; if (!row || row.height === undefined) return null; out.rowHeights.push({ row: h.row, height: row.height }); }
  }
  if (fields.columnWidths) {
    out.columnWidths = dims.rows.map(r => (r && Array.isArray(r.cells) ? r.cells.map(c => (c ? c.width : undefined)) : null));
    if (out.columnWidths.some(r => r === null || r.some(w => w === undefined))) return null;
    if (dims.grid !== undefined) out.grid = dims.grid;
  }
  if (fields.layout !== undefined) { if (dims.layout === undefined) return null; out.layout = dims.layout; }
  return Object.keys(out).length ? out : null;
}

function formatTextReadback(ev) {
  if (!isObj(ev) || !isObj(ev.observed) || !isObj(ev.format)) return null;
  const out = {};
  for (const k of Object.keys(ev.format)) { if (ev.observed[k] === undefined) return null; out[k] = ev.observed[k]; }
  return Object.keys(out).length ? out : null;
}

/** intent -> extractor over the family's own L1 evidence; null = the evidence does not carry the value (named, never guessed). */
const EXTRACTORS = Object.freeze({
  resize_shape: SHAPE_SIZE,
  resize_chart: SHAPE_SIZE,
  set_shape_position: POSITION,
  set_textbox_layout: ev => withEmuInt(pickAll(ev, ['lIns', 'tIns', 'rIns', 'bIns', 'bodyAnchor']), ['lIns', 'tIns', 'rIns', 'bIns']),
  set_image_size: SHAPE_SIZE,
  set_image_position: POSITION,
  set_table_dimensions: tableDimensionsReadback,
  set_page_setup: pageSetupReadback,
  format_text: formatTextReadback,
});

const none = reason => ({ readback: null, readbackSource: NONE, readbackReason: reason });

/** the readback of ONE operation: { readback, readbackSource, readbackReason? }. */
function readbackOfOperation(op, step, l1) {
  const intent = step && step.intent;
  const extract = EXTRACTORS[intent];
  if (!extract) return none(`no-readback-extractor:${intent || 'unknown-intent'}`);
  if (!op || op.status !== 'APPLIED') return none(op && op.status === 'SATISFIED' ? 'satisfied-before-dispatch:no-post-write-read' : 'step-not-applied');
  if (!l1 || l1.verdict !== 'PASS') return none('l1-verification-not-passed');
  const fam = l1.evidence && l1.evidence.evidence;
  const value = extract(fam);
  if (!value) return none('l1-evidence-lacks-the-requested-field');
  return { readback: value, readbackSource: LIVE };
}

/** the step of an operation id: the planner names an op `step.id || s<index>` (page-setup.cjs plan, the same in every docx family). */
function stepOfOperation(steps, opId) {
  for (let i = 0; i < steps.length; i++) { const st = steps[i]; if (st && (st.id || `s${i}`) === opId) return st; }
  return null;
}

/** adds `readback` / `readbackSource` (/ `readbackReason`) to every receipt operation. Pure; a receipt without operations is returned unchanged. */
function applyReadback(receipt, final, v) {
  if (!receipt || !Array.isArray(receipt.operations)) return receipt;
  const steps = (v && v.task && Array.isArray(v.task.steps)) ? v.task.steps : [];
  const exec = (final && final.execution) || {};
  const l1s = Array.isArray(exec.primitiveVerification) ? exec.primitiveVerification : [];
  const operations = receipt.operations.map(op => {
    const l1 = l1s.find(x => x && x.evidence && x.evidence.operationId === op.id) || null;
    return { ...op, ...readbackOfOperation(op, stepOfOperation(steps, op.id), l1) };
  });
  return { ...receipt, operations };
}

/** STORED values the saved-package verifies read, by the persistence key docx-write-tools.cjs uses: { key: 'sectionDistanceStored' ... } -> pv.stored { field: value }. */
const STORED_KEYS = Object.freeze(['sectionTypeStored', 'sectionDistanceStored', 'sectionStartStored', 'sectionSizeStored', 'sectionColumnsStored', 'tablePropsStored', 'paragraphPropsStored', 'wrapDistancesStored', 'chartPositionStored', 'groupPositionStored', 'imagePartStored', 'lineEndsStored']);

/** overlays the saved-package values over the live readback of the operations a stored verify checked (a stored value replaces the live one of the same field). */
function applyStoredReadback(receipt) {
  if (!receipt || !Array.isArray(receipt.operations) || !receipt.persistence) return receipt;
  let operations = receipt.operations;
  for (const key of STORED_KEYS) {
    const pv = receipt.persistence[key];
    if (!pv || !isObj(pv.stored) || !Array.isArray(pv.checked)) continue;
    operations = operations.map(op => {
      if (!pv.checked.includes(op.id)) return op;
      const live = isObj(op.readback) ? op.readback : {};
      const prior = isObj(op.readbackFieldSources) ? op.readbackFieldSources : Object.fromEntries(Object.keys(live).map(k => [k, op.readbackSource]));
      const merged = { ...live, ...pv.stored };
      const sources = { ...prior, ...Object.fromEntries(Object.keys(pv.stored).map(k => [k, STORED])) };
      const uniform = [...new Set(Object.values(sources))];
      const { readbackReason, readbackFieldSources, ...rest } = op;
      return { ...rest, readback: merged, readbackSource: uniform.length === 1 ? uniform[0] : 'mixed', ...(uniform.length === 1 ? {} : { readbackFieldSources: sources }) };
    });
  }
  return operations === receipt.operations ? receipt : { ...receipt, operations };
}

module.exports = { applyReadback, applyStoredReadback, readbackOfOperation, EXTRACTORS, LIVE, STORED, NONE };
