'use strict';

/**
 * GH #458 U1a (design: docs/GH458-U0-FONT-WRITE-DESIGN-20261124.md sections 4-6): the PURE core of the font-write PROOF -- two functions and the table of what the engine probe decided. NO process, nothing read from disk, no write: a request and an answer of the GH #459 reader come in, plain objects go out.
 *
 *   refuseFontRequest(format)      the PRE-write named refusals for what the engine cannot store the way the request says (decided by the U1-probe on the real editor, 2026-11-24).
 *   fontCheckOfRun(request, run)   the POST-write statement: what the requested font / size / weight became in the render, from the #459 run row (src/server/docx-effective-fonts-tool.cjs `assemble`), as a status plus NAMED warnings. It never changes the write's own ok.
 *
 * MEASURED facts this code stands on (the U1-probe raw evidence, docs/GH458-U0-FONT-WRITE-DESIGN-20261124.md section 9):
 *   `range.SetFontFamily(name, 'ascii')` stored { ascii, hAnsi, cs } with eastAsia ABSENT: ascii and hAnsi move together -> a per-script request cannot be honoured; `range.SetFontFamily({ ascii, hAnsi })` stored NOTHING;
 *   `SetFontFamily('+mn-lt')` / `('minorHAnsi')` stored the string LITERALLY as the family (ascii = hAnsi = cs = "+mn-lt"): the product would write a font that does not exist;
 *   `GetDefaultTextPr().SetFontFamily / SetFontSize` stores into docDefaults and the render draws it; 9.5 / 10.5 / 12.5 pt are stored exactly (w:sz 19 / 21 / 25) on the range and the text-properties paths.
 * The re-measured probe (U1b, styles read by name) decided the last two: the style-level half-point size is SUPPORTED (no refusal), a font held by a character style is a NOT_CHECKED limit (no refusal).
 */

const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
const norm = s => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');

const REFUSAL_CODES = Object.freeze(['PER_SCRIPT_FONT_NOT_SUPPORTED', 'THEME_FONT_NOT_SUPPORTED']);

/** what each probe question decided, and what a request may rely on. `status`: MEASURED (the refusal / permission below is a measured fact) | PENDING_REPROBE (the first live run is NOT trusted for it -- no refusal is built on it) */
const DECISIONS = Object.freeze({
  perScriptFamily: Object.freeze({ status: 'MEASURED', answer: 'PARTIAL', basis: 'range.SetFontFamily(name, "ascii") stored ascii + hAnsi + cs, eastAsia absent; the object form stored nothing; the TextPr has no per-attribute setter (reflection: GetFontFamily / GetFontSize / SetFontFamily / SetFontSize only)', refusal: 'PER_SCRIPT_FONT_NOT_SUPPORTED' }),
  themeFont: Object.freeze({ status: 'MEASURED', answer: 'NO', basis: '"+mn-lt" and "minorHAnsi" are stored as LITERAL family names (ascii = hAnsi = cs); no theme attribute was stored by any attempt; no theme method exists on the TextPr or the document', refusal: 'THEME_FONT_NOT_SUPPORTED' }),
  documentDefaults: Object.freeze({ status: 'MEASURED', answer: 'YES', basis: 'GetDefaultTextPr().SetFontFamily / SetFontSize are stored in styles.xml docDefaults (all four script attributes, w:sz in half-points) and the render draws the family', refusal: null }),
  halfPointSizeRunPaths: Object.freeze({ status: 'MEASURED', answer: 'YES', basis: '9.5 / 10.5 / 12.5 pt stored as w:sz 19 / 21 / 25 by range.SetFontSize(points) and by tp.SetFontSize(half-points)', refusal: null }),
  halfPointSizeStylePath: Object.freeze({ status: 'MEASURED', answer: 'YES', basis: 'the re-measured probe (styles read BY NAME, the engine renames the saved styleIds) stored 9.5 / 10.5 / 12.5 pt on the style path too (style.GetTextPr().SetFontSize); the first run style:null was a probe judge artifact', refusal: null }),
  characterStyleFont: Object.freeze({ status: 'MEASURED', answer: 'NO', basis: 'the re-measured probe: a character style block STORES the font, but the run gets it as a PARAGRAPH-style reference (pStyle) and no rStyle -- the product has no run-level character-style application; this is NOT_CHECKED territory (a limit), never a refusal', refusal: null }),
});

// the theme-font spellings the probe stored literally (DrawingML "+mn-lt" / "+mj-ea" / "+mn-cs" and the OOXML theme-font names)
const THEME_NAME = /^(\+(mn|mj)-(lt|ea|cs)|(minor|major)(hansi|eastasia|bidi|ascii))$/i;
const PER_SCRIPT_KEYS = Object.freeze(['ascii', 'hAnsi', 'eastAsia', 'cs', 'fontFamilyAscii', 'fontFamilyHAnsi', 'fontFamilyEastAsia', 'fontFamilyCs']);

/** the PRE-write refusals: null (nothing to refuse here -- the schema's own validation still runs) | { code, reason }. `format` is the request's format object (fontFamily, fontSize, ...). */
function refuseFontRequest(format) {
  if (!isObj(format)) return null;
  const f = format.fontFamily;
  const perScriptKey = PER_SCRIPT_KEYS.find(k => Object.prototype.hasOwnProperty.call(format, k));
  if (isObj(f) || Array.isArray(f) || perScriptKey) {
    return { code: 'PER_SCRIPT_FONT_NOT_SUPPORTED', reason: `a per-script font request (${perScriptKey ? `format.${perScriptKey}` : 'fontFamily as an object / list'}) cannot be honoured: the engine writes ascii, hAnsi and cs together (only eastAsia can be left out) and stores the object form as nothing; name ONE family string` };
  }
  if (typeof f === 'string' && THEME_NAME.test(f.trim())) {
    return { code: 'THEME_FONT_NOT_SUPPORTED', reason: `"${f.trim()}" names a THEME font; the engine stores it as a LITERAL family name (a font that does not exist) and has no theme-font write; name a concrete family` };
  }
  return null;
}

const STATUS_WARNING = Object.freeze({ 'SUBSTITUTED:FALLBACK': 'FONT_SUBSTITUTED_FALLBACK', 'SUBSTITUTED:UNMEASURED_PAIR': 'FONT_SUBSTITUTED_UNMEASURED_PAIR', SPLIT_BY_SCRIPT: 'FONT_SPLIT_BY_SCRIPT_UNEXPECTED' });

/**
 * request: { fontFamily?, fontSize?, bold?, italic? } (what the write asked for -- an undefined key was not asked)
 * run:     a row of the #459 answer (`elements[].runs[]`): { status, declared, rendered: [{ family, style, sizePt, sizePtFromBox? }], evidence?, styleMatchesDeclared? }
 * -> { checked: true, status, warnings: [...], requested, rendered, evidence? } | { checked: false, reason }
 * The declared side of the #459 answer is READ FROM THE SAVED DOCUMENT, so it must equal the request: a difference (DECLARED_DIFFERS_FROM_REQUEST) means the render does not belong to this write.
 */
function fontCheckOfRun(request, run) {
  if (!isObj(request)) return { checked: false, reason: 'REQUEST_MISSING' };
  if (!isObj(run) || typeof run.status !== 'string') return { checked: false, reason: 'RUN_ROW_MISSING' };
  const warnings = [];
  const asked = { family: request.fontFamily !== undefined, size: request.fontSize !== undefined, bold: request.bold !== undefined, italic: request.italic !== undefined };
  if (asked.family) {
    const declared = isObj(run.declared) ? run.declared.ascii : null;
    if (norm(declared) !== norm(request.fontFamily)) warnings.push('DECLARED_DIFFERS_FROM_REQUEST');
    if (STATUS_WARNING[run.status]) warnings.push(STATUS_WARNING[run.status]);
    else if (run.status.startsWith('UNOBSERVABLE:')) warnings.push(`FONT_NOT_OBSERVABLE:${run.status.slice('UNOBSERVABLE:'.length)}`);
  }
  const faces = Array.isArray(run.rendered) ? run.rendered : [];
  const face = faces.length === 1 ? faces[0] : null;
  if (asked.bold || asked.italic) {
    if (!face || !face.style) warnings.push('STYLE_NOT_OBSERVABLE');
    else {
      const got = face.style;
      const hasBold = s => s === 'bold' || s === 'bold-italic'; const hasItalic = s => s === 'italic' || s === 'bold-italic';
      if (asked.bold && request.bold === true && !hasBold(got)) warnings.push('BOLD_NOT_DRAWN_AS_BOLD_FACE');
      if (asked.italic && request.italic === true && !hasItalic(got)) warnings.push('ITALIC_NOT_DRAWN_AS_ITALIC_FACE');
      if ((asked.bold && request.bold === false && hasBold(got)) || (asked.italic && request.italic === false && hasItalic(got))) warnings.push('STYLE_DRAWN_AGAINST_REQUEST');
    }
  }
  if (asked.size) {
    const req = request.fontSize;
    if (!face) warnings.push('SIZE_NOT_OBSERVABLE');
    else if (face.sizePtFromBox && typeof face.sizePtFromBox.sizePt === 'number') { if (Math.abs(face.sizePtFromBox.sizePt - req) > 0.1) warnings.push('SIZE_DIFFERS_FROM_REQUEST'); }
    else if (Number.isInteger(req)) { if (face.sizePt !== req) warnings.push('SIZE_DIFFERS_FROM_REQUEST'); }
    else warnings.push('SIZE_NOT_OBSERVABLE');
  }
  return { checked: true, status: run.status, warnings, requested: request, rendered: faces, ...(run.evidence ? { evidence: run.evidence } : {}) };
}

module.exports = { DECISIONS, REFUSAL_CODES, refuseFontRequest, fontCheckOfRun, THEME_NAME };
