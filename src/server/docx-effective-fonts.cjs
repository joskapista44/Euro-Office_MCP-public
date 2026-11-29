'use strict';

/**
 * GH #459 U1a (design: docs/GH459-U0-EFFECTIVE-FONT-METRICS-DESIGN-20261124.md sections 2, 2b, 5): the PURE core of `docx_effective_fonts` -- the font a run was DECLARED to use next to the font the render ACTUALLY used, and
 * the status of the pair. NO process is spawned and nothing is read from disk: plain arrays / objects come in, plain objects go out. The handler, the pairing of a run to its rendered line and the registration are U1b / U1d.
 *
 * MEASURED facts this code stands on (the REAL Euro Office / DS 9.3.5 render, capture of 2026-11-24, 4 documents, 15 markers; fixtures: test/fixtures/gh459-effective-fonts/):
 *   pdftohtml's span `family` KEEPS the 6-letter subset prefix ("CAAAAA+Liberation Sans") and DROPS the last style suffix of the pdffonts name ("CAAAAA+Liberation Sans-Bold") -> the exact join key between a span and a pdffonts row is the
 *     SUBSET PREFIX, inside ONE pdf; a name-containment join returns ALL four "Liberation Sans*" rows for an Arial marker. The prefix letters are per-PDF, so the prefix is a join key and NEVER an identity in the answer;
 *   bold / italic are readable ONLY from the pdffonts row suffix ("-Bold", "-Italic", "-Italic-Bold"), not from the pdftohtml family and not from the glyph width (an italic advance equals the regular one);
 *   the DS draws Arial as Liberation Sans, Times New Roman as Liberation Serif, Courier New as Liberation Mono, Calibri as Carlito, Cambria as Caladea (each embedded + subsetted); a font that does not exist (and an unresolved theme font)
 *     is drawn as Liberation Sans, so by NAME and by width a missing font is the same as Arial -- only the DECLARED side tells them apart;
 *   the DS honours the paragraph style and the document defaults (a run with no font under docDefaults "Cambria" is drawn as Caladea).
 * The substitution table is DATA of ONE measured host (SUBSTITUTION_TABLE.host / version are echoed): a pair is a measurement, not a rule, and a declared font that is not in the table is `UNMEASURED_PAIR`, never a guessed class.
 */

const SUBSTITUTION_TABLE = Object.freeze({
  version: 'ds-9.3.5-capture-20261124',
  host: 'DS 9.3.5 (the dispatcher\'s prod render host, one host)',
  source: 'GH #459 U0 v2 capture, pdffonts of the real render (docs/GH459-U0-EFFECTIVE-FONT-METRICS-DESIGN-20261124.md section 2b)',
  fallback: 'Liberation Sans',
  pairs: Object.freeze({ arial: 'Liberation Sans', timesnewroman: 'Liberation Serif', couriernew: 'Liberation Mono', calibri: 'Carlito', cambria: 'Caladea' }),
});

/**
 * The word-box height is a property of the RENDERED FONT FACE (its ascent + descent), constant across sizes: height = ratio x size. MEASURED on the DS render (2026-11-24): Liberation Sans regular 1.9222 / 1.9219 / 1.9218 / 1.9216 at 9.5 / 10.5 / 11 / 12.5 pt (and 1.9221 at 14 pt),
 * Carlito regular 2.0482 at 11 and 14 pt. A face is listed ONLY when measured at two sizes or more; the bold / italic faces differ from the regular one (Liberation Mono 18.05 regular-size-11 vs 18.97 bold, Liberation Sans italic 21.08 vs 21.14) and are NOT listed.
 * With it the TRUE size of a run is recoverable where pdftohtml rounds it to an integer (9.5 -> 10, 10.5 -> 11, 12.5 -> 13): size = height / ratio.
 */
const BOX_RATIOS = Object.freeze({
  'liberation sans|regular': Object.freeze({ ratio: 1.9218, sizesMeasured: Object.freeze([9.5, 10.5, 11, 12.5, 14]) }),
  'carlito|regular': Object.freeze({ ratio: 2.0482, sizesMeasured: Object.freeze([11, 14]) }),
});
/** (rendered family, style, tallest word box in pt) -> { sizePt (0.05 pt grid), ratio, basis } | null when the face has no measured ratio -- never a guessed one */
function sizeFromBox(family, style, boxHeightPt) {
  const row = Object.prototype.hasOwnProperty.call(BOX_RATIOS, `${String(family).toLowerCase()}|${style}`) ? BOX_RATIOS[`${String(family).toLowerCase()}|${style}`] : null;
  if (!row || typeof boxHeightPt !== 'number' || !Number.isFinite(boxHeightPt) || boxHeightPt <= 0) return null;
  return { sizePt: Math.round((boxHeightPt / row.ratio) * 20) / 20, ratio: row.ratio, basis: 'word-box-height / measured face ratio' };
}

const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
const norm = s => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
const SUBSET = /^([A-Z]{6})\+/;
const prefixOf = n => { const m = SUBSET.exec(String(n || '')); return m ? m[1] : null; };
const stripPrefix = n => String(n || '').replace(SUBSET, '');
const refuse = (code, reason, extra = {}) => ({ ok: false, code, reason, ...extra });

/** the style suffixes MEASURED on the DS render, longest first; an unknown suffix is NOT guessed (style null, the whole name stays the family) */
const STYLE_SUFFIXES = Object.freeze([['-Italic-Bold', 'bold-italic'], ['-Bold-Italic', 'bold-italic'], ['-Bold', 'bold'], ['-Italic', 'italic']]);
/** a pdffonts / pdftohtml font name -> { family (prefix and the measured style suffix cut), style: 'regular'|'bold'|'italic'|'bold-italic'|null } */
function styleOfPdfFont(name) {
  const bare = stripPrefix(name);
  for (const [suffix, style] of STYLE_SUFFIXES) if (bare.endsWith(suffix) && bare.length > suffix.length) return { family: bare.slice(0, -suffix.length), style };
  return { family: bare, style: STYLE_SUFFIXES.some(([s]) => bare.includes(s)) ? null : 'regular' };
}

/**
 * span -> its pdffonts row. `span.font.family` is the pdftohtml family; `fontRows` the parsed pdffonts rows OF THE SAME PDF (and page range).
 * A prefixed family joins by the SUBSET PREFIX (exact); an un-prefixed one (a non-embedded base-14 font) joins by the normalised NAME, exact. No row, or more than one, is FONT_ROW_AMBIGUOUS: named, never the first hit.
 * -> { ok: true, row } | { ok: false, code: 'FONT_ROW_AMBIGUOUS', reason, candidates }
 */
function joinSpanToFontRow(span, fontRows) {
  const family = isObj(span) && isObj(span.font) ? span.font.family : null;
  if (typeof family !== 'string' || !family) return refuse('FONT_ROW_AMBIGUOUS', 'the span carries no font family', { candidates: [] });
  if (!Array.isArray(fontRows)) return refuse('FONT_ROW_AMBIGUOUS', 'the pdffonts rows are missing', { candidates: [] });
  const key = prefixOf(family);
  const hits = key ? fontRows.filter(r => prefixOf(r.name) === key) : fontRows.filter(r => !prefixOf(r.name) && norm(r.name) === norm(family));
  if (hits.length !== 1) return refuse('FONT_ROW_AMBIGUOUS', `${hits.length} pdffonts rows match the span's font "${family}" (key: ${key ? `subset prefix ${key}` : 'exact name'}); exactly one is required`, { candidates: hits.map(r => r.name) });
  return { ok: true, row: hits[0] };
}

const LEVEL_KEYS = Object.freeze(['ascii', 'hAnsi', 'eastAsia', 'cs']);
const THEME_OF = Object.freeze({ ascii: 'asciiTheme', hAnsi: 'hAnsiTheme', eastAsia: 'eastAsiaTheme', cs: 'cstheme' });
/**
 * the DECLARED font of a run, per attribute, from the nearest level that sets it: the run's own rFonts -> the paragraph style chain (nearest style first) -> the document defaults.
 * A level that names a THEME font for an attribute (and no literal name) WINS that attribute and resolves to nothing here (no theme part is read): `theme-unresolved`, never the next level (the DS drew the default, not the defaults' font).
 * input: { run: rFonts|null, styleChain: [rFonts], docDefaults: rFonts|null } -- each rFonts a plain { ascii, hAnsi, eastAsia, cs, asciiTheme, hAnsiTheme, ... } object
 * -> { source: 'run'|'style'|'docDefaults'|'theme-unresolved'|'none', ascii, hAnsi, eastAsia, cs, themeUnresolved: [attribute] } (a name is a string or null)
 */
function resolveDeclared({ run = null, styleChain = [], docDefaults = null } = {}) {
  const levels = [['run', run], ...(Array.isArray(styleChain) ? styleChain : []).map(s => ['style', s]), ['docDefaults', docDefaults]].filter(([, f]) => isObj(f));
  const out = { source: 'none', ascii: null, hAnsi: null, eastAsia: null, cs: null, themeUnresolved: [] }; const where = {};
  for (const k of LEVEL_KEYS) {
    for (const [lvl, f] of levels) {
      if (typeof f[k] === 'string' && f[k]) { out[k] = f[k]; where[k] = lvl; break; }
      if (typeof f[THEME_OF[k]] === 'string' && f[THEME_OF[k]]) { out.themeUnresolved.push(k); where[k] = 'theme-unresolved'; break; }
    }
  }
  out.source = where.ascii || where.hAnsi || 'none';
  return out;
}

/** the names a run's TEXT can draw with: ASCII letters use `ascii`, every other letter uses `hAnsi` (eastAsia / cs scripts are not exercised by the capture and are NOT classified here) */
function declaredNamesFor(declared, text) {
  const t = String(text == null ? '' : text); const names = [];
  if (/[A-Za-z0-9]/.test(t) && declared.ascii) names.push(declared.ascii);
  if (/[^\x00-\x7f]/.test(t) && declared.hAnsi) names.push(declared.hAnsi);
  if (!names.length && declared.ascii) names.push(declared.ascii);
  return [...new Set(names)];
}

/**
 * ONE declared name against ONE rendered family (prefix and style suffix already cut) -> { status, evidence }.
 *   EXACT                       the normalised names are equal
 *   SUBSTITUTED:METRIC_COMPATIBLE   (declared, rendered) is a row of the substitution table
 *   SUBSTITUTED:FALLBACK        the declared font is NOT in the table and the render shows the table's fallback family
 *   SUBSTITUTED:UNMEASURED_PAIR any other pair (a declared font not in the table drawn as something else, or a table font drawn as something the table does not say): named, no class guessed
 */
function classifyPair(declaredName, renderedFamily, table = SUBSTITUTION_TABLE) {
  const d = norm(declaredName); const r = norm(renderedFamily);
  if (d && d === r) return { status: 'EXACT', evidence: { declared: declaredName, rendered: renderedFamily } };
  const row = Object.prototype.hasOwnProperty.call(table.pairs, d) ? table.pairs[d] : null;
  if (row) {
    if (norm(row) === r) return { status: 'SUBSTITUTED:METRIC_COMPATIBLE', evidence: { declared: declaredName, rendered: renderedFamily, tableRow: `${declaredName} -> ${row}`, tableVersion: table.version } };
    return { status: 'SUBSTITUTED:UNMEASURED_PAIR', evidence: { declared: declaredName, rendered: renderedFamily, tableRow: `${declaredName} -> ${row}`, note: 'the table row for this declared font does not match the render', tableVersion: table.version } };
  }
  if (r === norm(table.fallback)) return { status: 'SUBSTITUTED:FALLBACK', evidence: { declared: declaredName, rendered: renderedFamily, fallback: table.fallback, note: 'the declared font is not in the substitution table; the render shows the fallback', tableVersion: table.version } };
  return { status: 'SUBSTITUTED:UNMEASURED_PAIR', evidence: { declared: declaredName, rendered: renderedFamily, note: 'the declared font is not in the substitution table and the render is not the fallback', tableVersion: table.version } };
}

/** the rendered side of the spans of ONE run: one row per distinct (font family, size) with the style from the pdffonts row. -> { ok, rendered: [...] } | the join refusal */
function renderedOfSpans(spans, fontRows) {
  const rows = []; const seen = new Set();
  for (const s of Array.isArray(spans) ? spans : []) {
    const j = joinSpanToFontRow(s, fontRows); if (!j.ok) return j;
    const f = styleOfPdfFont(j.row.name); const size = isObj(s.font) && typeof s.font.size === 'number' ? s.font.size : null;
    const key = `${f.family}|${f.style}|${size}`; if (seen.has(key)) continue; seen.add(key);
    rows.push({ family: f.family, style: f.style, embedded: j.row.emb === true, subsetted: j.row.sub === true, sizePt: size, sizePrecision: 'integer-pt' });
  }
  return { ok: true, rendered: rows };
}

/**
 * ONE run -> the answer row.
 *   declared  the object `resolveDeclared` returns, plus optional { bold, italic } (the run's own properties), or null for a PDF-ONLY call (no DOCX side)
 *   text      the run's text (picks ascii / hAnsi)
 *   spans     the rendered spans of the run's line: [{ text, font: { family, size } }] (pdftohtml)
 *   fontRows  the pdffonts rows of the same pdf
 * A PDF-ONLY call (declared null) answers with the rendered side and `UNOBSERVABLE:DECLARED_SIDE_MISSING`: the PDF alone cannot tell Arial from a missing font (same family, same width), so it NEVER claims FALLBACK.
 * -> { ok:true, status, declared, rendered, evidence?, styleMatchesDeclared? } | { ok:false, code, reason }
 */
function effectiveFontsOfRun({ declared = null, text = '', spans = [], fontRows = [], table = SUBSTITUTION_TABLE } = {}) {
  if (!Array.isArray(spans) || spans.length === 0) return refuse('SPAN_NOT_FOUND', 'no rendered span was given for the run');
  const r = renderedOfSpans(spans, fontRows); if (!r.ok) return r;
  const base = { ok: true, rendered: r.rendered, substitutionTable: { version: table.version, host: table.host } };
  if (!isObj(declared)) return { ...base, status: 'UNOBSERVABLE:DECLARED_SIDE_MISSING', declared: null, evidence: { note: 'a PDF-only call cannot separate a substituted font from a missing one' } };
  const dOut = { source: declared.source, ascii: declared.ascii, hAnsi: declared.hAnsi, eastAsia: declared.eastAsia, cs: declared.cs, ...(declared.bold !== undefined ? { bold: declared.bold } : {}), ...(declared.italic !== undefined ? { italic: declared.italic } : {}) };
  const names = declaredNamesFor(declared, text);
  const style = (() => { const st = r.rendered[0] && r.rendered[0].style; if (declared.bold === undefined && declared.italic === undefined) return undefined; const want = declared.bold && declared.italic ? 'bold-italic' : declared.bold ? 'bold' : declared.italic ? 'italic' : 'regular'; return st === want; })();
  const withStyle = o => (style === undefined ? o : { ...o, styleMatchesDeclared: style });
  if (!names.length) {
    if (Array.isArray(declared.themeUnresolved) && declared.themeUnresolved.length) return withStyle({ ...base, status: 'UNOBSERVABLE:DECLARED_THEME_UNRESOLVED', declared: dOut, evidence: { themeUnresolved: declared.themeUnresolved, rendered: r.rendered.map(x => x.family), note: 'the run names a theme font and no theme part is read; the render shows the family above' } });
    return withStyle({ ...base, status: 'UNOBSERVABLE:NO_DECLARED_FONT', declared: dOut, evidence: { rendered: r.rendered.map(x => x.family) } });
  }
  const families = [...new Set(r.rendered.map(x => x.family))];
  if (names.length > 1 && families.length > 1) {
    // MEASURED (DS 9.3.5): ASCII letters are drawn with the `ascii` font and every other letter (accented Latin, Greek, Cyrillic) with the `hAnsi` font, so a script-split run shows alternating spans of two families
    const byScript = { ascii: new Set(), hAnsi: new Set() }; let mixed = false;
    for (const sp of spans) { const fam = styleOfPdfFont((joinSpanToFontRow(sp, fontRows).row || {}).name).family; const t = String(sp.text == null ? '' : sp.text); const hi = /[^\x00-\x7f]/.test(t); const lo = /[A-Za-z0-9]/.test(t); if (hi && lo) mixed = true; (hi ? byScript.hAnsi : byScript.ascii).add(fam); }
    if (!mixed && byScript.ascii.size === 1 && byScript.hAnsi.size === 1 && declared.ascii && declared.hAnsi) {
      const parts = ['ascii', 'hAnsi'].map(sc => ({ script: sc, declared: declared[sc], rendered: [...byScript[sc]][0], ...classifyPair(declared[sc], [...byScript[sc]][0], table) }));
      return withStyle({ ...base, status: 'SPLIT_BY_SCRIPT', declared: dOut, evidence: { parts: parts.map(x => ({ script: x.script, declared: x.declared, rendered: x.rendered, status: x.status, evidence: x.evidence })) } });
    }
  }
  if (names.length > 1 && families.length === 1) return withStyle({ ...base, status: 'UNOBSERVABLE:PER_SCRIPT_SPLIT', declared: dOut, evidence: { declaredNames: names, renderedFamily: families[0], note: 'the scripts of the run name different fonts, the render shows ONE family: the split cannot be separated' } });
  if (families.length > 1) return withStyle({ ...base, status: 'UNOBSERVABLE:MULTIPLE_RENDERED_FAMILIES', declared: dOut, evidence: { declaredNames: names, renderedFamilies: families, note: 'the run is drawn with more than one family (a per-script split or a run that spans spans of different fonts); no single verdict is claimed' } });
  const first = classifyPair(names[0], families[0], table);
  return withStyle({ ...base, status: first.status, declared: dOut, evidence: first.evidence });
}

module.exports = { BOX_RATIOS, sizeFromBox, SUBSTITUTION_TABLE, styleOfPdfFont, joinSpanToFontRow, resolveDeclared, declaredNamesFor, classifyPair, renderedOfSpans, effectiveFontsOfRun };
