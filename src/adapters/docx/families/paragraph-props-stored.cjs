'use strict';

/**
 * GH #466 U1-G6 / U1-G11: the STORED verify of the paragraph fields format_table_cell_text.format and edit_header / edit_footer `format` now take beside format_text -- spaceBefore, spaceAfter, lineSpacing |
 * lineSpacingRule + lineHeight, indentLeft, indentRight, indentFirstLine (points, as format_text) and, for the cell, `alignment` -- judged on the SAVED package's paragraph properties (w:pPr: w:spacing, w:ind, w:jc), before vs
 * after the write, BY VALUE (the engine re-serialises parts of a real write).
 *
 *   cell    (format_table_cell_text): EVERY paragraph of the target cell holds the requested values; every other paragraph of every table (text and w:pPr values), every other cell property and the table structure unchanged.
 *   header / footer (edit_header / edit_footer): the TARGET paragraph(s) of the addressed part -- the one paragraph (a text write), every line (a `lines` write), the named paragraph (a `paragraph` edit) -- hold the requested values;
 *           every other part (by ROLE: section, header | footer, variant), the body and, in the target part, every non-target paragraph unchanged by value; an in-place paragraph edit also leaves the target's NON-requested
 *           properties as they were (a full replacement resets the paragraph, so it does not).
 * Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches: [{ part, want, have }], failureReason, stored }. `stored` = the requested fields as read back, in the request's own units (points / multiples).
 */

const PARAGRAPH_KEYS = Object.freeze(['spaceBefore', 'spaceAfter', 'lineSpacing', 'lineSpacingRule', 'lineHeight', 'indentLeft', 'indentRight', 'indentFirstLine']);
const tw = pt => String(Math.round(Number(pt) * 20));
const pickKeys = format => Object.keys(format || {}).filter(k => PARAGRAPH_KEYS.includes(k));

/** the stored pPr facts a request means: { key: [accepted values] } -- every accepted value is the string OOXML attribute (null = the attribute absent) */
function expectedPr(format) {
  const f = format || {}; const out = {};
  if ('spaceBefore' in f) out.before = [tw(f.spaceBefore)];
  if ('spaceAfter' in f) out.after = [tw(f.spaceAfter)];
  if ('lineSpacing' in f) { out.line = [String(Math.round(Number(f.lineSpacing) * 240))]; out.lineRule = ['auto']; }
  if ('lineSpacingRule' in f) { out.line = [tw(f.lineHeight)]; out.lineRule = [f.lineSpacingRule]; }
  if ('indentLeft' in f) out.left = [tw(f.indentLeft)];
  if ('indentRight' in f) out.right = [tw(f.indentRight)];
  if ('indentFirstLine' in f) {
    const v = Number(f.indentFirstLine);
    if (v > 0) { out.firstLine = [tw(v)]; out.hanging = [null]; } else if (v < 0) { out.hanging = [tw(-v)]; out.firstLine = [null]; } else { out.firstLine = [null, '0']; out.hanging = [null, '0']; }
  }
  if ('alignment' in f) out.jc = f.alignment === 'justify' ? ['both'] : f.alignment === 'left' ? [null, 'left', 'start'] : f.alignment === 'right' ? ['right', 'end'] : [f.alignment];
  return out;
}
/** the keys of ONE stored pr that differ from the expectation: [{ key, want, have }] */
function prMismatches(pr, exp) { return Object.keys(exp).filter(k => !exp[k].includes(pr[k])).map(k => ({ key: k, want: exp[k].length === 1 ? exp[k][0] : exp[k], have: pr[k] })); }
/** the requested fields read back in the request's own units (null where a value is absent) */
function storedReadback(pr, format) {
  const f = format || {}; const n = (v, d) => (v === null || v === undefined || !/^-?\d+$/.test(String(v)) ? null : Number(v) / d); const out = {};
  if ('spaceBefore' in f) out.spaceBefore = n(pr.before, 20);
  if ('spaceAfter' in f) out.spaceAfter = n(pr.after, 20);
  if ('lineSpacing' in f) out.lineSpacing = n(pr.line, 240);
  if ('lineSpacingRule' in f) { out.lineSpacingRule = pr.lineRule; out.lineHeight = n(pr.line, 20); }
  if ('indentLeft' in f) out.indentLeft = n(pr.left, 20);
  if ('indentRight' in f) out.indentRight = n(pr.right, 20);
  if ('indentFirstLine' in f) out.indentFirstLine = pr.hanging !== null && pr.hanging !== '0' ? (n(pr.hanging, 20) === null ? null : -n(pr.hanging, 20)) : n(pr.firstLine === null ? '0' : pr.firstLine, 20);
  if ('alignment' in f) out.alignment = pr.jc === 'both' ? 'justify' : pr.jc === null || pr.jc === 'start' ? 'left' : pr.jc === 'end' ? 'right' : pr.jc;
  return out;
}
/** `jc` left and an absent w:jc are the SAME effective value everywhere a non-target is compared */
const prKey = pr => JSON.stringify({ ...pr, jc: pr.jc === null || pr.jc === 'left' || pr.jc === 'start' ? 'left' : pr.jc === 'end' ? 'right' : pr.jc });
const REQUESTED_PR_KEYS = format => Object.keys(expectedPr(format));

function notMeasured(reason) { return { status: 'NOT_MEASURED', mismatches: [], failureReason: reason, stored: null }; }
const sameStored = rows => rows.every(r => JSON.stringify(r) === JSON.stringify(rows[0]));

// ---- the cell ------------------------------------------------------------------------------------------------------------------------------------------------------------------------

const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const hasText = (t, text) => t.rows.some(r => r.cells.some(c => c.text === text));
function locateCell(tables, op) {
  const anchor = op.tableAnchor === null || op.tableAnchor === undefined ? null : norm(op.tableAnchor); const text = norm(op.anchorText);
  let scoped = tables.map((t, ti) => ({ t, ti }));
  if (anchor !== null) { scoped = scoped.filter(x => hasText(x.t, anchor)); if (scoped.length !== 1) return { ok: false, reason: scoped.length ? 'stored-table-anchor-ambiguous' : 'stored-table-anchor-not-found' }; }
  const hits = [];
  for (const { t, ti } of scoped) t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => { if (c.text === text) hits.push({ ti, ri, ci }); }));
  return hits.length === 1 ? { ok: true, ...hits[0] } : { ok: false, reason: hits.length ? 'stored-cell-ambiguous' : 'stored-cell-not-found' };
}
function cellFacts(tables) {
  const o = {};
  tables.forEach((t, ti) => {
    o[`t${ti}.jc`] = t.jc === null || t.jc === 'left' ? 'left' : t.jc; o[`t${ti}.cellSpacing`] = JSON.stringify(t.cellSpacing); o[`t${ti}.rows`] = t.rows.length;
    t.rows.forEach((r, ri) => { o[`t${ti}.r${ri}.cells`] = r.cells.length; r.cells.forEach((c, ci) => { const k = `t${ti}.r${ri}c${ci}`; o[`${k}.vAlign`] = c.vAlign; o[`${k}.text`] = c.text; o[`${k}.paras`] = c.paras.length; c.paras.forEach((p, pi) => { o[`${k}p${pi}.text`] = p.text; o[`${k}p${pi}.pr`] = prKey(p.pr); }); }); });
  });
  return o;
}
function storedCellParagraphVerify(op, before, after) {
  const asked = pickKeys(op && op.format);
  if (!op || op.intent !== 'format_table_cell_text' || !asked.length) return notMeasured('no-stored-paragraph-request');
  if (!Array.isArray(before) || !Array.isArray(after)) return notMeasured('stored-tables-unreadable');
  const at = locateCell(before, op); if (!at.ok) return notMeasured(`before-${at.reason}`);
  if (after.length !== before.length) return { status: 'MISMATCH', mismatches: [{ part: 'table-count', want: before.length, have: after.length }], failureReason: null, stored: null };
  const post = locateCell(after, op); if (!post.ok) return notMeasured(`after-${post.reason}`);
  const exp = expectedPr(op.format); const mismatches = [];
  const cell = after[at.ti].rows[at.ri].cells[at.ci]; const cellBefore = before[at.ti].rows[at.ri].cells[at.ci];
  if (post.ti !== at.ti || post.ri !== at.ri || post.ci !== at.ci) mismatches.push({ part: 'target-position', want: at, have: post });
  if (cell.paras.length !== cellBefore.paras.length) mismatches.push({ part: 'target-cell.paragraph-count', want: cellBefore.paras.length, have: cell.paras.length });
  cell.paras.forEach((p, pi) => { for (const m of prMismatches(p.pr, exp)) mismatches.push({ part: `t${at.ti}.r${at.ri}c${at.ci}p${pi}.${m.key}`, want: m.want, have: m.have }); });
  const want = cellFacts(before); const have = cellFacts(after); const k0 = `t${at.ti}.r${at.ri}c${at.ci}`; const requested = new Set(REQUESTED_PR_KEYS(op.format));
  for (const k of new Set([...Object.keys(want), ...Object.keys(have)])) {
    if (want[k] === have[k]) continue;
    const m = /^(.*)p(\d+)\.pr$/.exec(k);
    if (m && m[1] === k0) { // the target cell's paragraph: only the NON-requested keys must hold their value
      const b = JSON.parse(want[k]); const a = JSON.parse(have[k]); const bad = Object.keys(b).filter(x => !requested.has(x) && b[x] !== a[x]);
      if (bad.length === 0) continue;
      mismatches.push({ part: `${k} (${bad.join(',')} must not change)`, want: b, have: a }); continue;
    }
    mismatches.push({ part: `${k} (must not change)`, want: want[k], have: have[k] });
  }
  const readbacks = cell.paras.map(p => storedReadback(p.pr, op.format));
  const stored = sameStored(readbacks) ? readbacks[0] : null;
  if (stored === null && !mismatches.length) mismatches.push({ part: 'target-cell.paragraphs-differ', want: 'one value on every paragraph', have: readbacks });
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored };
}

// ---- the header / footer -------------------------------------------------------------------------------------------------------------------------------------------------------------

const roleOf = op => `s${op.sectionIndex}.${op.part}.${op.variant}`;
const hfFacts = d => {
  const o = {}; (d.body || []).forEach((p, i) => { o[`body#${i}.text`] = p.text; o[`body#${i}.pr`] = prKey(p.pr); });
  for (const [role, ps] of Object.entries(d.parts || {})) { o[`${role}.count`] = ps === null ? null : ps.length; (ps || []).forEach((p, i) => { o[`${role}#${i}.text`] = p.text; o[`${role}#${i}.pr`] = prKey(p.pr); }); }
  return o;
};
function storedHeaderFooterParagraphVerify(op, before, after) {
  const asked = pickKeys(op && op.format);
  if (!op || !['edit_header', 'edit_footer'].includes(op.intent) || !asked.length) return notMeasured('no-stored-paragraph-request');
  if (!before || !after || !before.parts || !after.parts || !Array.isArray(before.body) || !Array.isArray(after.body)) return notMeasured('stored-paragraphs-unreadable');
  const role = roleOf(op); const mismatches = [];
  const ps = after.parts[role];
  if (!(role in after.parts)) return notMeasured('after-stored-part-role-not-found');
  if (!Array.isArray(ps)) return notMeasured('after-stored-part-unreadable');
  if (Object.keys(after.parts).sort().join() !== Object.keys(before.parts).concat(role in before.parts ? [] : [role]).sort().join()) mismatches.push({ part: 'part-roles', want: Object.keys(before.parts), have: Object.keys(after.parts) });
  const exp = expectedPr(op.format); const requested = new Set(Object.keys(exp));
  const inPlace = op.paragraphIndex !== undefined;
  let targets;
  if (Array.isArray(op.lines)) targets = ps.map((_, i) => i); else if (inPlace) targets = [op.paragraphIndex]; else targets = [0];
  if (Array.isArray(op.lines) && ps.length !== op.lines.length) mismatches.push({ part: `${role}.paragraph-count`, want: op.lines.length, have: ps.length });
  if (!Array.isArray(op.lines) && !inPlace && ps.length !== 1) mismatches.push({ part: `${role}.paragraph-count`, want: 1, have: ps.length });
  if (inPlace && (!Array.isArray(before.parts[role]) || before.parts[role].length !== ps.length)) mismatches.push({ part: `${role}.paragraph-count (must not change)`, want: (before.parts[role] || []).length, have: ps.length });
  const tset = new Set(targets);
  for (const i of targets) { if (!ps[i]) { mismatches.push({ part: `${role}#${i}`, want: 'a paragraph', have: null }); continue; } for (const m of prMismatches(ps[i].pr, exp)) mismatches.push({ part: `${role}#${i}.${m.key}`, want: m.want, have: m.have }); }
  const want = hfFacts(before); const have = hfFacts(after);
  for (const k of new Set([...Object.keys(want), ...Object.keys(have)])) {
    if (want[k] === have[k]) continue;
    const m = /^(.*)#(\d+)\.(pr|text)$/.exec(k); const isTarget = !!m && m[1] === role && tset.has(Number(m[2]));
    if (isTarget && Array.isArray(op.lines)) continue;                        // a full replacement rewrites the target paragraphs (text and properties)
    if (isTarget && m[3] === 'text') continue;                                // edit_header / edit_footer always write the target's text -- that is the request
    if (isTarget && m[3] === 'pr') { if (want[k] === undefined) continue; /* a CREATED part: no before-paragraph, nothing to preserve (LIVE v2: JSON.parse(undefined) threw) */ const b = JSON.parse(want[k]); const a = JSON.parse(have[k]); const bad = Object.keys(b).filter(x => !requested.has(x) && b[x] !== a[x]); if (!inPlace || bad.length === 0) continue; mismatches.push({ part: `${k} (${bad.join(',')} must not change)`, want: b, have: a }); continue; }
    if (k === `${role}.count` && (Array.isArray(op.lines) || !inPlace)) continue; // the paragraph count of a full replacement is checked above
    if (m && m[1] === role && !isTarget && (Array.isArray(op.lines) || !inPlace)) continue; // a full replacement rewrites the whole part
    mismatches.push({ part: `${k} (must not change)`, want: want[k], have: have[k] });
  }
  const readbacks = targets.filter(i => ps[i]).map(i => storedReadback(ps[i].pr, op.format));
  const stored = readbacks.length && sameStored(readbacks) ? readbacks[0] : null;
  if (stored === null && !mismatches.length) mismatches.push({ part: `${role}.paragraphs-differ`, want: 'one value on every target paragraph', have: readbacks });
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored };
}

// ---- the style (modify_style) ------------------------------------------------------------------------------------------------------------------------------------------------------------

/** the stored style of a name: exact first, else a UNIQUE case-insensitive twin (OOXML writes the built-in `heading 1` where the task says `Heading 1`); { ok, key } | { ok: false, reason } */
function locateStyle(styles, name) {
  if (Object.prototype.hasOwnProperty.call(styles, name)) return { ok: true, key: name };
  const twins = Object.keys(styles).filter(k => k.toLowerCase() === String(name).toLowerCase());
  return twins.length === 1 ? { ok: true, key: twins[0] } : { ok: false, reason: twins.length ? 'stored-style-name-ambiguous' : 'stored-style-not-found' };
}
/**
 * GH #466 U1-G10: modify_style.paragraph `lineSpacing` | `lineSpacingRule` + `lineHeight`, judged on the SAVED styles.xml, before vs after the write, BY VALUE. The target style holds EXACTLY the requested line / lineRule; every OTHER stored
 * pPr fact of the target (spacing before / after, indent, jc, keepNext, keepLines, pageBreakBefore, outlineLvl) is unchanged (the MERGE: measured M1 / M4); every OTHER style's stored pPr facts are equal BY VALUE (not the raw block: the engine re-serialises styles.xml on a real write, a pre-write original is not byte-comparable) and no style appeared or vanished. The cascade
 * onto paragraphs that USE the style is NOT part of this verify (W10-2 "NOT independently verified") -- the receipt says so, it is never asserted here. `before` / `after` = storedStyles() results.
 */
function storedStyleParagraphVerify(op, before, after) {
  const asked = pickKeys(op && op.fields && op.fields.paragraph).filter(k => ['lineSpacing', 'lineSpacingRule', 'lineHeight'].includes(k));
  if (!op || (op.intent !== 'modify_style' && op.intent !== 'define_style') || !asked.length) return notMeasured('no-stored-style-line-spacing-request');
  if (!before || !after || !before.styles || !after.styles) return notMeasured('stored-styles-unreadable');
  if ((before.duplicates || []).length || (after.duplicates || []).length) return notMeasured('stored-style-name-duplicated');
  // define_style: the style does not exist before the write (the planner / classify refuse an existing name) -- the new style is the ONLY one allowed to appear; a modify needs it on both sides
  const b = locateStyle(before.styles, op.name); const fresh = op.intent === 'define_style' && !b.ok && b.reason === 'stored-style-not-found';
  if (!b.ok && !fresh) return notMeasured(`before-${b.reason}`);
  const a = locateStyle(after.styles, op.name); if (!a.ok) return notMeasured(`after-${a.reason}`);
  // the style's own field names -> format_text's (spacingAfter -> spaceAfter ...): EVERY requested paragraph field is judged, not only the line (a beside-field of the same step is requested, never a false `must not change`)
  const RENAME = { spacingBefore: 'spaceBefore', spacingAfter: 'spaceAfter', align: 'alignment' }; const fmt = {}; const lineFmt = {};
  for (const [k, v] of Object.entries(op.fields.paragraph)) { if (['keepNext', 'keepLines', 'pageBreakBefore'].includes(k)) continue; fmt[RENAME[k] || k] = v; if (['lineSpacing', 'lineSpacingRule', 'lineHeight'].includes(k)) lineFmt[k] = v; }
  const exp = expectedPr(fmt); const requested = new Set([...Object.keys(exp), ...['keepNext', 'keepLines', 'pageBreakBefore'].filter(k => k in op.fields.paragraph)]); const mismatches = [];
  const sa = after.styles[a.key]; const sb = fresh ? null : before.styles[b.key];
  for (const m of prMismatches(sa.pr, exp)) mismatches.push({ part: `style:${op.name}.${m.key}`, want: m.want, have: m.have });
  const bad = fresh ? [] : Object.keys(sb.pr).filter(k => !requested.has(k) && sb.pr[k] !== sa.pr[k]);
  if (bad.length) mismatches.push({ part: `style:${op.name} (${bad.join(',')} must not change)`, want: Object.fromEntries(bad.map(k => [k, sb.pr[k]])), have: Object.fromEntries(bad.map(k => [k, sa.pr[k]])) });
  const names = new Set([...Object.keys(before.styles), ...Object.keys(after.styles)]);
  for (const n of names) {
    if (n === b.key || n === a.key) continue; // b.key is undefined for a fresh define: only the new style (a.key) is exempt
    if (!(n in before.styles)) { mismatches.push({ part: `style:${n} (must not appear)`, want: null, have: 'a new style' }); continue; }
    if (!(n in after.styles)) { mismatches.push({ part: `style:${n} (must not vanish)`, want: 'present', have: null }); continue; }
    if (JSON.stringify(before.styles[n].pr) !== JSON.stringify(after.styles[n].pr)) mismatches.push({ part: `style:${n} (must not change)`, want: before.styles[n].pr, have: after.styles[n].pr });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: storedReadback(sa.pr, lineFmt), cascade: 'NOT independently verified (W10-2): the paragraphs that use the style are not read' };
}

module.exports = { PARAGRAPH_KEYS, expectedPr, prMismatches, storedReadback, storedCellParagraphVerify, storedHeaderFooterParagraphVerify, storedStyleParagraphVerify, pickKeys };
