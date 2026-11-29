'use strict';

/**
 * GH #443 U2b: the STORED side of the line headEnd/tailEnd write (set_shape_line headEnd/tailEnd).
 * The Bridge /12 handler's own in-session readback (build-rev12.py's readback-mismatch) re-reads
 * the RUNNING session's spPr.ln right after setLn() -- that is the engine's in-memory state, not
 * what Document.Save() actually serialises. The SAVED package (word/document.xml, a:ln's own
 * a:headEnd / a:tailEnd) is the proof, judged here on the SAME {afterParagraph} keying the LIVE
 * acceptance harness (test/live/docx-gh443-u2b-line-ends-product.live.cjs) already uses -- a line
 * drawing is addressed by the text of its immediately preceding anchor paragraph, the SAME
 * addressing shape-edit.cjs's own chain-walk uses to resolve the target live. Pure, no I/O.
 */

/** a single a:headEnd / a:tailEnd tag's own type/w/len attributes out of an a:ln block. */
function storedEndAttrs(lnXml, tag) {
  const m = String(lnXml || '').match(new RegExp(`<a:${tag}\\b([^>]*?)\\/?>`));
  if (!m) return { present: false };
  const a = {}; for (const mm of String(m[1] || '').matchAll(/([A-Za-z]+)="([^"]*)"/g)) a[mm[1]] = mm[2];
  return { present: true, type: a.type || null, w: a.w || null, len: a.len || null };
}

/** one drawing's own stored a:ln: colour, width (the witness this verify must leave untouched), headEnd, tailEnd. */
function storedLineRow(drawingXml) {
  const ln = (String(drawingXml).match(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>|<a:ln\b[^>]*\/>/) || [''])[0];
  const color = (ln.match(/<a:srgbClr\b[^>]*?val="([0-9A-Fa-f]{6})"/) || [])[1] || null;
  const w = (ln.match(/<a:ln\b[^>]*?\bw="(\d+)"/) || [])[1] || null;
  return { lnXml: ln, color: color ? color.toUpperCase() : null, w, headEnd: storedEndAttrs(ln, 'headEnd'), tailEnd: storedEndAttrs(ln, 'tailEnd') };
}

/** every wps:wsp line drawing in the document, keyed by the text of its PRECEDING anchor paragraph
 * -- a drawing-holding paragraph not immediately preceded by a text anchor is not represented. */
function storedLineRowsByAnchor(documentXml) {
  const out = {}; let lastAnchorText = null;
  for (const m of String(documentXml || '').matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)) {
    const text = (m[1].match(/<w:t\b[^>]*>([^<]*)<\/w:t>/g) || []).map(t => t.replace(/<\/?w:t[^>]*>/g, '')).join('');
    const drawings = m[1].match(/<w:drawing\b[\s\S]*?<\/w:drawing>/g) || [];
    const wsp = drawings.filter(d => /<wps:wsp\b/.test(d));
    if (text) { lastAnchorText = text; continue; }
    if (wsp.length === 1 && lastAnchorText) { out[lastAnchorText] = storedLineRow(wsp[0]); lastAnchorText = null; }
  }
  return out;
}

/** the stored end -> the readback shape the caller gets back (the PRODUCT schema's own names, type/width/length -- never the OOXML w/len wire names). null for an absent end. */
const endOf = s => (s && s.present === true ? { type: s.type, width: s.w, length: s.len } : null);

/** does a stored end match a REQUESTED end (the product schema's own {type, width?, length?}, defaults applied the SAME way planArrowEnd (shape-edit.cjs) does: width/length default to "med")?
 * 'none' is special: the engine WRITES type="none" explicitly (GH #443 U2b LIVE, ROUND B2) but an absent tag is accepted too, never required -- w/len are not meaningful for 'none' and are not compared. */
function endMatches(stored, requested) {
  if (requested.type === 'none') return !stored || stored.present !== true || stored.type === 'none';
  if (!stored || stored.present !== true) return false;
  const w = requested.width || 'med'; const len = requested.length || 'med';
  return stored.type === requested.type && stored.w === w && stored.len === len;
}

const sameEnd = (a, b) => JSON.stringify(a) === JSON.stringify(b);

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `op` = { afterParagraph, headEnd?, tailEnd? } (the PRODUCT
 * schema's names -- type/width/length, never w/len; omit a field entirely for "not requested").
 * `before` / `after` = storedLineRowsByAnchor() of the SAME document read before / after the
 * write. VERIFIED needs: the target row exists after the write; every REQUESTED end matches
 * type/width/length exactly; the end NOT requested (if the other one was) is byte-identical to
 * before; the target's own colour/width is byte-identical to before; every OTHER anchor key's row
 * is byte-identical to before. Anything else is a named MISMATCH, never a success.
 */
function storedLineEndsVerify(op, before, after) {
  if (!before || typeof before !== 'object' || !after || typeof after !== 'object') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-rows-unreadable', stored: null };
  const key = op.afterParagraph;
  const b = before[key] || null; const a = after[key];
  if (!a) return { status: 'MISMATCH', mismatches: [{ part: 'target-row', want: `a line after "${key}"`, have: 'none' }], failureReason: null, stored: null };
  const mismatches = [];
  if (op.headEnd !== undefined && !endMatches(a.headEnd, op.headEnd)) mismatches.push({ part: 'headEnd', want: op.headEnd, have: a.headEnd });
  if (op.tailEnd !== undefined && !endMatches(a.tailEnd, op.tailEnd)) mismatches.push({ part: 'tailEnd', want: op.tailEnd, have: a.tailEnd });
  if (op.headEnd === undefined && b && !sameEnd(a.headEnd, b.headEnd)) mismatches.push({ part: 'headEnd-untouched', want: b.headEnd, have: a.headEnd });
  if (op.tailEnd === undefined && b && !sameEnd(a.tailEnd, b.tailEnd)) mismatches.push({ part: 'tailEnd-untouched', want: b.tailEnd, have: a.tailEnd });
  if (b && (a.color !== b.color || a.w !== b.w)) mismatches.push({ part: 'target-colour-or-width', want: { color: b.color, w: b.w }, have: { color: a.color, w: a.w } });
  for (const k of Object.keys(after)) {
    if (k === key) continue;
    if (!sameEnd(after[k], (before || {})[k])) mismatches.push({ part: `other-row:${k}`, want: 'unchanged', have: 'changed' });
  }
  for (const k of Object.keys(before || {})) {
    if (k === key || Object.prototype.hasOwnProperty.call(after, k)) continue;
    mismatches.push({ part: `other-row:${k}`, want: 'present', have: 'missing' });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: { headEnd: endOf(a.headEnd), tailEnd: endOf(a.tailEnd) } };
}

module.exports = { storedEndAttrs, storedLineRow, storedLineRowsByAnchor, endMatches, storedLineEndsVerify };
