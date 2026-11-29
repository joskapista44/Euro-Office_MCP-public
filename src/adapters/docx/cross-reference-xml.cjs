'use strict';

/**
 * GH #423 U2: READ a cross-reference field (REF | PAGEREF | NOTEREF) by name -- the type, the target, the switches (live, from the field instruction the driver already reads), the CACHED
 * RESULT and the target's RESOLUTION (from the STORED package, the same pattern as noproof-xml.cjs / comment-anchor-xml.cjs: the live engine's ToJSON gives the instruction but NEVER the cached
 * result -- GH #423 U2 probe, LIVE prod: technique A matched the stored instruction on every host, its `result` was always ""; the run-based technique B failed on every host).
 *
 * Pure functions only (no I/O): the caller (read-tools.cjs) reads word/document.xml from the stored package and hands it in.
 *
 * The contract, fail-closed like the noProof read: a result is assigned ONLY when the live paragraphs that hold fields and the stored body-level paragraphs that hold field code reconcile
 * (same count, and at every position the same instruction list); otherwise EVERY cross-reference keeps `result: null` with the named reason -- never a guess. The numbered types (a paragraph /
 * heading number: switches \r \n \w) and NOTEREF are NAMED NOT-MEASURED for the VALUE (the probe: a cached 0 on an unnumbered target, `Error! Bookmark not defined.` on a note reference); their
 * type / target / switches are still read.
 *
 * RESOLUTION scope: the stored MAIN DOCUMENT BODY only (word/document.xml). A target bookmark found there -> `resolved` with the paragraph it sits in; a name found nowhere in that part ->
 * `target-missing`, with `scope: 'document-body'` stated (a bookmark that lives in a footnote / header part is out of this scope; NOTEREF is therefore `not-measured`, never `target-missing`).
 */

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const NUMBERED_SWITCHES = Object.freeze(['r', 'n', 'w']);

/** `REF Name \h` / ` PAGEREF _Ref12 \h \p` -> { type, target, switches } ; null when the instruction is not a cross-reference (DATE, TOC, HYPERLINK, ...) or has no target */
function parseCrossReferenceInstr(instr) {
  if (typeof instr !== 'string') return null;
  const m = /^\s*(REF|PAGEREF|NOTEREF)\s+("([^"]+)"|[^\s\\]+)(.*)$/i.exec(instr);
  if (!m) return null;
  const target = m[3] !== undefined ? m[3] : m[2];
  const switches = [...m[4].matchAll(/\\([A-Za-z*])/g)].map(x => x[1]).filter(s => s !== '*');
  return { type: m[1].toUpperCase(), target, switches: [...new Set(switches)] };
}

/** is the VALUE of this reference read? false = NAMED not-measured (a numbered type / a note reference) */
function resultMeasured(parsed) {
  return !(parsed.type === 'NOTEREF' || parsed.switches.some(s => NUMBERED_SWITCHES.includes(s.toLowerCase())));
}

/** per body-level (non-table) paragraph that holds field code, in document order: its fields { instr, result } -- complex fields via begin/separate/end (nested ones too, listed by their `begin` order), simple ones via w:fldSimple */
function storedFieldParagraphsIn(documentXml) {
  const xml = String(documentXml || '');
  const tableRanges = [...xml.matchAll(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g)].map(m => [m.index, m.index + m[0].length]);
  const inTable = idx => tableRanges.some(([s, e]) => idx >= s && idx < e);
  const out = [];
  for (const m of xml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)) {
    if (inTable(m.index)) continue;
    const p = m[0];
    if (!/<w:fldChar\b|<w:instrText\b|<w:fldSimple\b/.test(p)) continue;
    const fields = [];
    const stack = [];
    for (const tok of p.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"|<w:instrText(?: [^>]*)?>([^<]*)<\/w:instrText>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:fldSimple\b[^>]*w:instr="([^"]*)"[^>]*>([\s\S]*?)<\/w:fldSimple>/g)) {
      if (tok[1] === 'begin') { const f = { instr: '', result: '', stage: 'instr' }; fields.push(f); stack.push(f); }
      else if (tok[1] === 'separate') { if (stack.length) stack[stack.length - 1].stage = 'result'; }
      else if (tok[1] === 'end') { stack.pop(); }
      else if (tok[2] !== undefined) { if (stack.length && stack[stack.length - 1].stage === 'instr') stack[stack.length - 1].instr += unescapeXml(tok[2]); }
      else if (tok[3] !== undefined) { if (stack.length && stack[stack.length - 1].stage === 'result') stack[stack.length - 1].result += unescapeXml(tok[3]); }
      else if (tok[4] !== undefined) fields.push({ instr: unescapeXml(tok[4]), result: unescapeXml([...String(tok[5]).matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join('')), stage: 'simple' });
    }
    out.push({ fields: fields.map(f => ({ instr: f.instr, result: f.result })) });
  }
  return out;
}

/** bookmark name -> { text, styleId } for every bookmarkStart in the stored body (the paragraph it opens in: its plain text and its pStyle id) */
function bookmarkTargetsIn(documentXml) {
  const map = new Map();
  for (const m of String(documentXml || '').matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)) {
    const p = m[0];
    const names = [...p.matchAll(/<w:bookmarkStart\b[^>]*\bw:name="([^"]*)"/g)].map(x => unescapeXml(x[1]));
    if (!names.length) continue;
    const text = unescapeXml([...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join(''));
    const style = /<w:pStyle\b[^>]*w:val="([^"]*)"/.exec(p);
    for (const n of names) if (!map.has(n)) map.set(n, { text, styleId: style ? style[1] : null });
  }
  return map;
}

/** the live holders (paragraph / heading blocks and list items) whose `fields` array is non-empty, in document order -- the SAME holders the stored side's field paragraphs must pair with */
function liveFieldHolders(blocks) {
  const out = [];
  const take = h => { if (h && Array.isArray(h.fields) && h.fields.length > 0) out.push(h); };
  for (const b of blocks || []) {
    if (b.kind === 'list') { for (const it of b.items || []) take(it); }
    else if (b.kind === 'paragraph' || b.kind === 'heading') take(b);
  }
  return out;
}

/** positional + instruction-by-instruction reconcile of the live field holders against the stored field paragraphs: { ok, reason } */
function reconcileFieldHolders(holders, storedParas) {
  if (holders.length !== storedParas.length) return { ok: false, reason: `live-document-differs-from-stored-package: field-paragraph-count live=${holders.length} stored=${storedParas.length}` };
  for (let i = 0; i < holders.length; i += 1) {
    const live = holders[i].fields; const st = storedParas[i].fields;
    if (live.length !== st.length) return { ok: false, reason: `live-document-differs-from-stored-package: field-count paragraph=${i} live=${live.length} stored=${st.length}` };
    for (let j = 0; j < live.length; j += 1) {
      if (typeof live[j].instr === 'string' && norm(live[j].instr) !== norm(st[j].instr)) return { ok: false, reason: `live-document-differs-from-stored-package: instruction paragraph=${i} field=${j} live=${JSON.stringify(norm(live[j].instr).slice(0, 40))} stored=${JSON.stringify(norm(st[j].instr).slice(0, 40))}` };
    }
  }
  return { ok: true, reason: null };
}

function crossReferenceOf(parsed, stored, targets, reconciled, reason) {
  const measured = resultMeasured(parsed);
  let result = null; let resultState;
  if (!measured) resultState = 'not-measured';
  else if (!reconciled) resultState = 'unreconciled';
  else { result = stored.result; resultState = 'stored'; }
  let resolution;
  if (parsed.type === 'NOTEREF') resolution = { state: 'not-measured', reason: 'a note bookmark lives in the footnote / endnote part, not the document body' };
  else if (!reconciled || !targets) resolution = { state: 'unreconciled' };
  else { const t = targets.get(parsed.target); resolution = t ? { state: 'resolved', text: t.text, styleId: t.styleId, scope: 'document-body' } : { state: 'target-missing', scope: 'document-body' }; }
  return Object.freeze({ type: parsed.type, target: parsed.target, switches: Object.freeze(parsed.switches.slice()), result, resultState, ...(resultState === 'unreconciled' ? { resultReason: reason } : {}), ...(resultState === 'not-measured' ? { resultReason: 'not-measured: a numbered type / a note reference (the cached value is not released)' } : {}), resolution: Object.freeze(resolution) });
}

/**
 * Attaches `crossReference` to every cross-reference field entry of `blocks` (an already-built inventory; paragraph / heading blocks and list items). `documentXml` null / unreadable ->
 * every result stays null and `reconciled` is false with the named reason; the type / target / switches (live) are attached regardless. Returns { blocks, reconciled, reason, count }.
 */
function attachCrossReferences(blocks, documentXml, unavailableReason) {
  const holders = liveFieldHolders(blocks);
  let reconciled = false; let reason = unavailableReason || null; let stored = null; let targets = null;
  if (typeof documentXml === 'string') {
    stored = storedFieldParagraphsIn(documentXml);
    const rec = reconcileFieldHolders(holders, stored);
    reconciled = rec.ok; reason = rec.reason;
    if (reconciled) targets = bookmarkTargetsIn(documentXml);
  } else if (!reason) reason = 'stored-read-unavailable';
  let count = 0;
  const enrichHolder = (h, idx) => {
    if (!h || !Array.isArray(h.fields) || h.fields.length === 0) return h;
    let changed = false;
    const fields = h.fields.map((f, j) => {
      const parsed = parseCrossReferenceInstr(f.instr);
      if (!parsed) return f;
      changed = true; count += 1;
      return Object.freeze({ ...f, crossReference: crossReferenceOf(parsed, reconciled && stored && stored[idx] ? stored[idx].fields[j] : null, targets, reconciled, reason) });
    });
    return changed ? Object.freeze({ ...h, fields: Object.freeze(fields) }) : h;
  };
  const index = new Map(holders.map((h, i) => [h, i]));
  const newBlocks = (blocks || []).map(b => {
    if (b.kind === 'list') return Object.freeze({ ...b, items: Object.freeze((b.items || []).map(it => (index.has(it) ? enrichHolder(it, index.get(it)) : it))) });
    if ((b.kind === 'paragraph' || b.kind === 'heading') && index.has(b)) return enrichHolder(b, index.get(b));
    return b;
  });
  return { blocks: Object.freeze(newBlocks), reconciled, reason, count };
}

module.exports = { parseCrossReferenceInstr, resultMeasured, storedFieldParagraphsIn, bookmarkTargetsIn, reconcileFieldHolders, attachCrossReferences };
