'use strict';

/**
 * GH #459 U1b (design: docs/GH459-U0-EFFECTIVE-FONT-METRICS-DESIGN-20261124.md sections 5, 7): `docx_effective_fonts` -- the HANDLER. A SAVED docx (by Nextcloud fileId) is rendered through ROUTE_II ONCE (`acquirePdf`); on those PDF bytes poppler reads the font table (`pdffonts`), the spans with their font
 * (`pdftohtml -xml`) and the word boxes (`pdftotext -bbox`); from the package itself the DECLARED font of every run is read (run rFonts -> character style -> paragraph style chain -> document defaults); the pure core of U1a (src/server/docx-effective-fonts.cjs)
 * joins the two and names the status of each run. READ-ONLY: the document is never edited and no PDF is written; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U1d).
 * The ONLY path that reaches the filesystem is `target.path` (a new local .json); the document comes from `fileId` through the requester's own-token source, never from a caller-given path.
 *
 * Pairing (named, sequential): the text tokens of a paragraph are looked up, in order, in the token stream of the render (the spans of pdftohtml in reading order); the search cursor only moves forward, so a repeated paragraph pairs with its next occurrence (ORDER_ONLY when an earlier-looking copy
 * is skipped is NOT claimed: the pairing is order-only by construction). A paragraph whose tokens are not found is UNPAIRED with its first missing token, never a guessed span. Headers, footers and text boxes are not body paragraphs and are skipped by the cursor. A tab, a hyphenated line break or a footnote mark
 * changes the rendered tokens: such a paragraph is UNPAIRED (named), not repaired. Tables and content controls are NOT_READ in this unit.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { parsePdffonts, parsePdftohtmlXml } = require('./pdf-layout.cjs');
const { bodyOf } = require('./docx-body-structure.cjs');
const { extractZipEntry } = require('../adapters/docx/core-xml.cjs');
const Fonts = require('./docx-effective-fonts.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, engineOf, pathProblem, popplerFailedOr: malformedOr } = require('./pdf-read-common.cjs');

const MAX_BODY_ELEMENTS = 3000; // (start) a body larger than this is DOCUMENT_TOO_LARGE, named, never a partial read
const MAX_ELEMENT_SELECTION = 500;
const INLINE_MAX_BYTES = 200000;
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');
const { decodeXmlEntities: unesc } = require('../shared/xml-entities.cjs');
const attr = (tag, name) => { const m = new RegExp(`w:${name}="([^"]*)"`).exec(tag || ''); return m ? unesc(m[1]) : null; };

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'elements', 'target']); if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  let elements = null;
  if (args.elements !== undefined) {
    const e = args.elements;
    if (!Array.isArray(e) || e.length < 1 || e.length > MAX_ELEMENT_SELECTION) return bad(`elements must be an array of 1..${MAX_ELEMENT_SELECTION} entries`);
    for (let i = 0; i < e.length; i += 1) { if (!Number.isInteger(e[i]) || e[i] < 0) return bad('elements must be integers >= 0'); if (i > 0 && e[i] <= e[i - 1]) return bad('elements must be ascending and unique'); }
    elements = e.slice();
  }
  let target = null;
  if (args.target !== undefined) { const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t); const p = pathProblem(args.target.path); if (p) return bad(p); target = { path: args.target.path }; }
  return { ok: true, fileId: args.fileId, elements, target };
}

// ---- the DECLARED side, read from the stored package ---------------------------------------------------------------------------------------------------------------------------------
const rFontsOf = xml => { const m = /<w:rFonts\b[^>]*\/?>/.exec(xml || ''); return m ? Object.fromEntries(['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'].map(k => [k, attr(m[0], k)]).filter(([, v]) => v !== null)) : null; };
const flagOf = (xml, tag) => { const m = new RegExp(`<w:${tag}\\b([^>]*)/?>`).exec(xml || ''); if (!m) return null; const v = attr(m[1], 'val'); return !(v === '0' || v === 'false' || v === 'off'); };

/** styles.xml -> { byId: { id: { type, basedOn, isDefault, fonts, bold, italic } }, docDefaults: rFonts|null } (a missing styles.xml is an empty map, named by the caller) */
function stylesOf(stylesXml) {
  const byId = {};
  for (const m of String(stylesXml || '').matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const id = attr(m[1], 'styleId'); if (!id) continue;
    const rpr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(m[2]); const based = /<w:basedOn\b([^>]*)\/?>/.exec(m[2]);
    byId[id] = { type: attr(m[1], 'type'), isDefault: attr(m[1], 'default') === '1', basedOn: based ? attr(based[1], 'val') : null, fonts: rFontsOf(rpr && rpr[1]), bold: flagOf(rpr && rpr[1], 'b'), italic: flagOf(rpr && rpr[1], 'i') };
  }
  const dd = /<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(String(stylesXml || ''));
  return { byId, docDefaults: dd ? rFontsOf(dd[0]) : null };
}
/** a style id -> its chain, nearest first, following basedOn (a cycle or a missing parent ends the chain) */
function chainOf(styles, id) { const out = []; const seen = new Set(); let cur = id; while (cur && styles.byId[cur] && !seen.has(cur)) { seen.add(cur); out.push(styles.byId[cur]); cur = styles.byId[cur].basedOn; } return out; }

/** the top-level body children of document.xml -> [{ kind: 'p'|'tbl'|'sdt', xml }] in order (a depth-aware scan; unbalanced -> null) */
function bodyChildrenOf(documentXml) {
  const body = /<w:body>([\s\S]*)<\/w:body>/.exec(documentXml); if (!body) return null;
  const re = /<(\/?)(w:p|w:tbl|w:sdt)\b([^>]*?)(\/?)>/g; const out = []; let depth = 0; let startAt = -1; let kind = null; let m;
  const xml = body[1];
  while ((m = re.exec(xml))) {
    const [, close, name, , self] = m;
    if (self) { if (depth === 0) out.push({ kind: name.slice(2), xml: m[0] }); continue; }
    if (!close) { if (depth === 0) { startAt = m.index; kind = name.slice(2); } depth += 1; } else { depth -= 1; if (depth < 0) return null; if (depth === 0) out.push({ kind, xml: xml.slice(startAt, m.index + m[0].length) }); }
  }
  return depth === 0 ? out : null;
}

/** one paragraph xml -> { runs: [{ text, fonts, rStyle, bold, italic }], pStyle } -- the runs of a text box / fallback inside the paragraph are not the paragraph's own and are cut first */
function runsOfParagraph(pXml) {
  const own = pXml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, '').replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '');
  const ppr = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(own); const ps = ppr ? /<w:pStyle\b([^>]*)\/?>/.exec(ppr[1]) : null;
  const runs = [];
  for (const m of own.matchAll(/<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g)) {
    const inner = m[1]; const rpr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(inner); const rs = rpr ? /<w:rStyle\b([^>]*)\/?>/.exec(rpr[1]) : null;
    const text = [...inner.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>|<w:delText\b[^>]*>([^<]*)<\/w:delText>|<w:tab\s*\/>/g)].map(x => (x[0].startsWith('<w:tab') ? ' ' : unesc(x[1] !== undefined ? x[1] : x[2]))).join('');
    runs.push({ text, fonts: rFontsOf(rpr && rpr[1]), rStyle: rs ? attr(rs[1], 'val') : null, bold: flagOf(rpr && rpr[1], 'b'), italic: flagOf(rpr && rpr[1], 'i') });
  }
  return { runs, pStyle: ps ? attr(ps[1], 'val') : null };
}

/**
 * the package -> { ok, children: [{ kind, paragraph?: { runs: [{ text, declared }] } }] } | { ok:false, code, reason }. `declared` = resolveDeclared + bold / italic (a style level sets them when the run does not).
 * The count and kinds must equal the body reader's own (the `docx_read` identity), else DOCX_STRUCTURE_UNREADABLE -- the two readers must agree on what element N is.
 */
function declaredRunsOf(pkg) {
  const documentXml = extractZipEntry(pkg, 'word/document.xml'); const stylesXml = extractZipEntry(pkg, 'word/styles.xml');
  const kids = documentXml ? bodyChildrenOf(documentXml) : null; const body = bodyOf(pkg);
  if (!kids || !body || kids.length !== body.length || kids.some((k, i) => (k.kind === 'tbl' ? 'table' : k.kind === 'sdt' ? 'sdt' : 'paragraph') !== body[i].kind)) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'word/document.xml is missing, unbalanced, or its body children do not match the body reader; nothing is read partially');
  const styles = stylesOf(stylesXml); const defaultPara = Object.values(styles.byId).find(s => s.type === 'paragraph' && s.isDefault) || null;
  const children = kids.map((k, i) => {
    if (k.kind !== 'p') return { index: i, kind: body[i].kind };
    const { runs, pStyle } = runsOfParagraph(k.xml); const pChain = [...chainOf(styles, pStyle), ...(defaultPara && !chainOf(styles, pStyle).includes(defaultPara) ? [defaultPara] : [])];
    const sp = /<w:pPr>[\s\S]*?<w:spacing\b([^>]*)\/?>/.exec(k.xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, ''));
    return { index: i, kind: 'paragraph', pStyle, spacing: sp && attr(sp[1], 'line') !== null ? { line: Number(attr(sp[1], 'line')), lineRule: attr(sp[1], 'lineRule') || 'auto' } : null, runs: runs.map(r => {
      const cChain = chainOf(styles, r.rStyle); const levels = [...cChain, ...pChain];
      const d = Fonts.resolveDeclared({ run: r.fonts, styleChain: levels.map(s => s.fonts).filter(Boolean), docDefaults: styles.docDefaults });
      const first = (key, own) => (own !== null ? own : (levels.find(s => s[key] !== null) || {})[key] ?? false);
      return { text: r.text, declared: { ...d, bold: first('bold', r.bold), italic: first('italic', r.italic) } };
    }) };
  });
  return { ok: true, children, hasStyles: !!stylesXml };
}

// ---- the RENDERED side ------------------------------------------------------------------------------------------------------------------------------------------------------------------
const tokensOf = text => [...String(text).normalize('NFC').replace(/[ ­]/g, ' ').matchAll(/\S+/g)].map(m => ({ tok: m[0], start: m.index, end: m.index + m[0].length }));

/**
 * pdftohtml pages + word-box pages -> the token stream of the render: [{ tok, page, spans: [{ key, text, font }], wordBox | null }].
 * PRIMARY (aligned): the WORDS are poppler's own (pdftotext -bbox, with their float boxes); both readers walk the SAME non-whitespace characters of the page in the same order, so each word takes the spans its characters come from -- a word drawn with TWO font faces
 * (a script split: "Árvíztűrő" = Carlito + Liberation Mono letters, cut by pdftohtml into several spans) carries ALL its spans, with no geometry guessed. When the two character sequences DIFFER (a scrambled symbol-font text layer, a missing word-box page), the page is listed in `unaligned`
 * and its tokens come from the span texts alone (a token is joined across a span boundary only when no whitespace is there, the spans sit on one line within 2 pt and the gap is < 1 pt: a space measured 2 pt, intra-word gaps <= 0), with NO word boxes.
 */
function renderStream(htmlPages, wordPages) {
  const stream = []; const unaligned = []; const nfc = x => String(x).normalize('NFC');
  const fontById = {}; for (const hp of htmlPages) for (const f of hp.fonts) fontById[f.id] = { family: f.family, size: f.size, color: f.color };
  for (const hp of htmlPages) {
    const refs = hp.spans.map((sp, si) => ({ key: `${hp.number}|${si}`, text: sp.text, font: fontById[sp.fontId] || null }));
    const wp = (wordPages || []).find(w => w.number === hp.number) || (wordPages || [])[hp.number - 1] || null; const words = wp ? wp.words : null;
    const chars = []; hp.spans.forEach((sp, si) => { for (const ch of Array.from(nfc(sp.text))) if (!/\s/.test(ch)) chars.push({ ch, si }); });
    const aligned = !!words && chars.map(c => c.ch).join('') === words.map(w => nfc(w.text).replace(/\s+/g, '')).join('');
    if (aligned) {
      let at = 0;
      for (const w of words) { const n = Array.from(nfc(w.text).replace(/\s+/g, '')).length; const sis = [...new Set(chars.slice(at, at + n).map(c => c.si))]; at += n; stream.push({ tok: nfc(w.text), page: hp.number, spans: sis.map(i => refs[i]), wordBox: w }); }
      continue;
    }
    unaligned.push(hp.number);
    let open = null; let prev = null;
    hp.spans.forEach((sp, si) => {
      const adjacent = prev && Math.abs(sp.topPt - prev.topPt) <= 2 && sp.leftPt - (prev.leftPt + prev.widthPt) < 1 && !/\s$/.test(prev.text) && !/^\s/.test(sp.text);
      let first = true;
      for (const t of tokensOf(sp.text)) {
        if (first && t.start === 0 && adjacent && open) { open.tok += t.tok; if (!open.spans.some(x => x.key === refs[si].key)) open.spans.push(refs[si]); } else { open = { tok: t.tok, page: hp.number, spans: [refs[si]], wordBox: null }; stream.push(open); }
        first = false;
      }
      prev = sp;
    });
  }
  return { stream, unaligned };
}

/**
 * the measures of the tokens of a run: the INK width of its words (the sum of the word boxes, spaces excluded -- independent of where the lines break), the tallest word box (a font-FACE property, NOT leading) and, for a run that spans >= 2 lines, the LINE PITCH = the median gap between
 * the distinct line tops (the leading the render shows). MEASURED (DS 9.3.5): a single-size paragraph repeats its pitch exactly (Liberation Sans 11 pt 12.65 pt, Carlito 13.43 pt, "auto 1.5" = 1.5 x the natural 18.97 pt, "exact 15 pt" = 15.00 pt). A line that mixes two FONT FACES has word tops that differ by the faces'
 * ascents (3.09 pt on a Carlito / Liberation Mono line), which would read as a line: such a run gets the named status, never a pitch.
 */
function measuresOf(toks, familyCount) {
  const boxes = toks.map(t => t.wordBox); if (!boxes.length || boxes.some(b => !b)) return { status: 'UNOBSERVABLE:WORD_BOXES_NOT_ALIGNED' };
  const r2 = v => Math.round(v * 100) / 100;
  const tops = boxes.map(b => b.yMin).sort((a, b) => a - b).reduce((acc, y) => { if (!acc.length || y - acc[acc.length - 1] > 2) acc.push(y); return acc; }, []);
  const pitches = tops.slice(1).map((y, i) => r2(y - tops[i])); const sorted = [...pitches].sort((a, b) => a - b);
  const linePitch = familyCount > 1 ? { status: 'UNOBSERVABLE:MIXED_FONT_LINE_TOPS', lineTops: tops.length }
    : tops.length < 2 ? { status: 'ONE_LINE', lineCount: tops.length } : { lineCount: tops.length, linePitchPt: sorted[Math.floor(sorted.length / 2)], pitchesPt: pitches };
  return { wordCount: boxes.length, wordInkWidthPt: r2(boxes.reduce((sum, b) => sum + (b.xMax - b.xMin), 0)), lineBoxHeightPt: r2(Math.max(...boxes.map(b => b.yMax - b.yMin))), ...linePitch };
}

/**
 * assemble({ v, src, declared (declaredRunsOf), htmlPages, wordPages, fontRows, engine }) -> the contract result | a refusal. PURE: the validated request, the acquirePdf answer, the declared side and the poppler reads come in, plain objects go out.
 * The pairing runs on EVERY element in order (the cursor needs the whole body); the selection only narrows what is reported.
 */
function assemble({ v, src, declared, htmlPages, wordPages, fontRows, engine }) {
  const n = declared.children.length;
  if (v.elements && v.elements[v.elements.length - 1] >= n) return bad(`the document has ${n} body element(s) (indexes 0..${Math.max(0, n - 1)}); elements names ${v.elements[v.elements.length - 1]}`);
  const { stream, unaligned } = renderStream(htmlPages, wordPages); let cursor = 0;
  const all = declared.children.map(ch => {
    if (ch.kind !== 'paragraph') return { index: ch.index, kind: ch.kind, status: 'NOT_READ', flags: ['KIND_NOT_READ_IN_THIS_UNIT'], runs: [] };
    const full = ch.runs.map(r => r.text).join(''); const toks = tokensOf(full);
    if (!toks.length) return { index: ch.index, kind: 'paragraph', status: 'NO_TEXT', flags: [], runs: [] };
    let at = -1;
    for (let i = cursor; i + toks.length <= stream.length; i += 1) { if (toks.every((t, k) => stream[i + k].tok === t.tok)) { at = i; break; } }
    if (at < 0) {
      let firstMissing = toks[0].tok; for (let k = 0; k < toks.length; k += 1) { if (!stream.slice(cursor).some(s => s.tok === toks[k].tok)) { firstMissing = toks[k].tok; break; } }
      return { index: ch.index, kind: 'paragraph', status: 'UNPAIRED', flags: ['TEXT_NOT_FOUND_IN_RENDER'], firstMissingToken: firstMissing, runs: [] };
    }
    cursor = at + toks.length;
    let off = 0; const runs = [];
    ch.runs.forEach((r, ri) => {
      const rs = off; const re = off + r.text.length; off = re;
      const own = toks.map((t, k) => ({ t, k })).filter(({ t }) => t.start < re && t.end > rs);
      if (!own.length) return;
      const rt = own.map(({ k }) => stream[at + k]); const split = own.some(({ t }) => t.start < rs || t.end > re);
      const spans = []; const seen = new Set();
      for (const s of rt) for (const sp of s.spans) { if (!seen.has(sp.key)) { seen.add(sp.key); spans.push({ text: sp.text, font: sp.font }); } }
      const ans = Fonts.effectiveFontsOfRun({ declared: r.declared, text: r.text, spans, fontRows, table: Fonts.SUBSTITUTION_TABLE });
      const measures = ans.ok ? measuresOf(rt, new Set(ans.rendered.map(x => x.family)).size) : null;
      // the TRUE size where pdftohtml rounds to an integer: only a single REGULAR face with a MEASURED box ratio (never a guessed one)
      const rendered = ans.ok ? ans.rendered.map(x => { const sz = ans.rendered.length === 1 && measures && measures.lineBoxHeightPt ? Fonts.sizeFromBox(x.family, x.style, measures.lineBoxHeightPt) : null; return sz ? { ...x, sizePtFromBox: sz } : x; }) : null;
      const row = ans.ok ? { runIndex: ri, text: r.text.slice(0, 80), page: rt[0].page, ...(split ? { flags: ['WORD_SPLIT_ACROSS_RUNS'] } : {}), declared: ans.declared, rendered, status: ans.status, ...(ans.evidence ? { evidence: ans.evidence } : {}), ...(ans.styleMatchesDeclared !== undefined ? { styleMatchesDeclared: ans.styleMatchesDeclared } : {}), measures }
        : { runIndex: ri, text: r.text.slice(0, 80), page: rt[0].page, status: `UNOBSERVABLE:${ans.code}`, evidence: { reason: ans.reason, ...(ans.candidates ? { candidates: ans.candidates } : {}) } };
      runs.push(row);
    });
    return { index: ch.index, kind: 'paragraph', status: runs.length ? 'PAIRED' : 'NO_TEXT', flags: [], ...(ch.spacing ? { directLineSpacing: ch.spacing } : {}), runs };
  });
  return {
    ok: true, fileId: v.fileId, sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, ...(src.engine ? { renderEngine: src.engine } : {}), pageCount: src.pageCount, unit: 'pt',
    substitutionTable: { version: Fonts.SUBSTITUTION_TABLE.version, host: Fonts.SUBSTITUTION_TABLE.host, source: Fonts.SUBSTITUTION_TABLE.source, fallback: Fonts.SUBSTITUTION_TABLE.fallback, pairs: Fonts.SUBSTITUTION_TABLE.pairs },
    engine, bodyElementCount: n, ...(declared.hasStyles ? {} : { stylesPart: 'ABSENT' }), pagesWithoutAlignedWordBoxes: unaligned,
    elements: all.filter(e => !v.elements || v.elements.includes(e.index)),
    limits: ['SIZE_IS_INTEGER_POINTS_FROM_PDFTOHTML_THE_TRUE_SIZE_IS_RECOVERED_ONLY_FOR_A_REGULAR_FACE_WITH_A_MEASURED_BOX_RATIO','LINE_SPACING_IS_THE_PARAGRAPHS_DIRECT_PROPERTY_ONLY_A_STYLE_LEVEL_SPACING_IS_NOT_RESOLVED', 'LINE_BOX_HEIGHT_IS_A_FONT_DESCRIPTOR_PROPERTY_NOT_LEADING', 'PAIRING_IS_SEQUENTIAL_TEXT_MATCH_TAB_HYPHEN_BREAK_AND_FOOTNOTE_MARK_PARAGRAPHS_ARE_UNPAIRED', 'TABLES_AND_CONTENT_CONTROLS_ARE_NOT_READ_IN_THIS_UNIT',
      'THE_SUBSTITUTION_TABLE_IS_THE_DATA_OF_ONE_MEASURED_HOST', 'WHY_A_SUBSTITUTE_WAS_CHOSEN_IS_NOT_IN_THE_PDF', 'EAST_ASIAN_AND_COMPLEX_SCRIPT_RUNS_ARE_NOT_CLASSIFIED'],
  };
}

/** the three poppler reads of the acquired PDF bytes (no second render, no second source read) */
async function readRender(ctx, src) {
  return ctx.poppler.withTempPdf(src.bytes, async file => {
    const words = await ctx.poppler.run('pdftotext', ['-bbox', file, '-']); if (!words.ok) return malformedOr(words, 'pdftotext');
    const wordPages = parseBboxXml(words.stdout).pages.map((p, i) => ({ ...p, number: i + 1 }));
    const fonts = await ctx.poppler.run('pdffonts', [file]); if (!fonts.ok) return fonts.code === 'POPPLER_UNAVAILABLE' ? refuse('VALIDATE', 'FONTS_UNAVAILABLE', 'pdffonts is not available on this host; no font is guessed') : malformedOr(fonts, 'pdffonts');
    const html = await ctx.poppler.run('pdftohtml', ['-xml', '-stdout', '-i', '-zoom', '1', file]);
    if (!html.ok) return html.code === 'POPPLER_UNAVAILABLE' ? refuse('VALIDATE', 'FONTS_UNAVAILABLE', 'pdftohtml is not available on this host; the font of a span is not read') : malformedOr(html, 'pdftohtml');
    const htmlPages = parsePdftohtmlXml(html.stdout); if (!htmlPages) return refuse('VALIDATE', 'PDF_NO_TEXT_LAYER', 'pdftohtml produced no pages with text: an image-only PDF has no spans; an empty answer is NOT "no fonts"');
    return { ok: true, wordPages, htmlPages, fontRows: parsePdffonts(fonts.stdout) };
  });
}

async function docxEffectiveFonts(ctx, args) {
  const v = validateRequest(args); if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId); if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX side to compare the fonts with; pdf_page_geometry reads the fonts of a PDF');
  const limit = checkPageLimit(src.pageCount, null, ctx.limits.maxPages); if (limit) return limit;
  const declared = declaredRunsOf(src.sourceBytes); if (!declared.ok) return declared;
  if (declared.children.length > MAX_BODY_ELEMENTS) return refuse('VALIDATE', 'DOCUMENT_TOO_LARGE', `the body has ${declared.children.length} elements, the limit is ${MAX_BODY_ELEMENTS}; nothing is read partially`);
  const rd = await readRender(ctx, src); if (!rd.ok) return rd;
  const result = assemble({ v, src, declared, htmlPages: rd.htmlPages, wordPages: rd.wordPages, fontRows: rd.fontRows, engine: { pdftotext: await engineOf(ctx.poppler, 'pdftotext') } });
  if (!result.ok) return result;
  const cap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) { const size = Buffer.byteLength(JSON.stringify(result)); return size > cap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${cap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result; }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8'); const written = writeLocal(ctx.fs, v.target.path, bytes); if (!written.ok) return written;
  return { ...result, elements: result.elements.map(e => ({ index: e.index, kind: e.kind, status: e.status, flags: e.flags, runCount: e.runs.length, runStatuses: e.runs.map(r => r.status) })), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a SAVED docx (a PDF is refused: there is no DOCX side to compare the fonts with)' },
    elements: { type: 'array', minItems: 1, maxItems: MAX_ELEMENT_SELECTION, items: { type: 'integer', minimum: 0 }, description: 'Optional 0-based body-child indexes (the docx_read order), ascending and unique; default all. The pairing always runs on the whole body' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createDocxEffectiveFontsTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxEffectiveFontsTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (by Nextcloud fileId) report, per run of every body paragraph, the font the document DECLARES (run, character style, paragraph style chain, document defaults; a theme font is named unresolved) next to the font the render ACTUALLY used (family, bold / italic from the font table, embedded, integer-point size and the true half-point size where the face has a measured box ratio, the word ink width, the line-box height and, for a run of two or more lines, the line pitch) and the status of the pair: EXACT, SUBSTITUTED:METRIC_COMPATIBLE, SUBSTITUTED:FALLBACK, SUBSTITUTED:UNMEASURED_PAIR, SPLIT_BY_SCRIPT (ascii and hAnsi letters drawn with two families) or a named UNOBSERVABLE:<reason>. '
      + 'LIMITS: the substitution table is the MEASURED data of ONE render host (DS 9.3.5) and is echoed with its version; FALLBACK is claimed ONLY with the declared side (a missing font and Arial are the SAME bytes in the PDF); TABLES and content controls are NOT_READ; a declared bold drawn with a regular face is flagged (styleMatchesDeclared false) -- a synthetic emboldening and a missing bold face are NOT told apart by the PDF font table; a paragraph with a tab, a hyphenated line end or a footnote mark is UNPAIRED (never repaired); an unsaved editor state is invisible. '
      + 'The document is never edited; writes only an optional NEW local .json.',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxEffectiveFonts(ctx, args),
  };
}

module.exports = { createDocxEffectiveFontsTool, docxEffectiveFonts, validateRequest, assemble, declaredRunsOf, bodyChildrenOf, stylesOf, renderStream, tokensOf, MAX_BODY_ELEMENTS };
