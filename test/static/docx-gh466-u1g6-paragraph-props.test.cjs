'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #466 U1-G6 / U1-G11 (offline): format_table_cell_text.format and edit_header / edit_footer `format` take the format_text PARAGRAPH fields (spaceBefore, spaceAfter, lineSpacing | lineSpacingRule + lineHeight, indentLeft, indentRight,
 * indentFirstLine -- points, the SAME names / ranges / pairing as format_text). LIVE-measured premise (the U1-G6 technique probe, prod DS): the public paraPr setters take on a table-cell paragraph, a header paragraph and a body paragraph and
 * store exactly; nothing else moves. The new fields are read back through the live paragraph format (L1) AND judged again from the SAVED package by VALUE (the engine re-serialises parts of a real write).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const tcf = require('../../src/adapters/docx/families/table-cell-text-format.cjs');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const PP = require('../../src/adapters/docx/families/paragraph-props-stored.cjs');
const X = require('../../src/adapters/docx/table-props-stored-xml.cjs');
const H = require('../../src/adapters/docx/hf-paragraphs-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
const cstep = (format, extra = {}) => ({ intent: 'format_table_cell_text', selector: { tableCell: { text: 'CELLTARGET' } }, format, ...extra });
const cop = (format) => tcf.plan(cstep(format), 0).operation;
const SPEC = { spaceBefore: 12, spaceAfter: 6, lineSpacing: 1.5, indentLeft: 18, indentRight: 9, indentFirstLine: 12 };
const WANT_PR = { before: '240', after: '120', line: '360', lineRule: 'auto', left: '360', right: '180', firstLine: '240', hanging: null };
const pr = (over = {}) => ({ before: null, after: null, line: null, lineRule: null, left: null, right: null, firstLine: null, hanging: null, jc: null, ...over });
const PPR = '<w:spacing w:before="240" w:after="120" w:line="360" w:lineRule="auto"/><w:ind w:left="360" w:right="180" w:firstLine="240"/>';

// ---- the stored readers ------------------------------------------------------------------------------------------------------------------------------------------------------------

test('reader: a paragraph\'s own pPr (spacing, ind start/end/hanging, jc) is read; a run-level / later pPr never leaks; the cell carries its paragraphs', () => {
  const ps = X.storedParagraphs(`<w:p><w:pPr>${PPR}<w:jc w:val="center"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:pPr><w:ind w:start="100" w:end="50" w:hanging="30"/></w:pPr><w:r><w:t>two &amp; three</w:t></w:r></w:p><w:p><w:r><w:t>x</w:t></w:r><w:r><w:pPr><w:jc w:val="right"/></w:pPr></w:r></w:p>`);
  assert.deepEqual(ps[0].pr, pr({ ...WANT_PR, jc: 'center' })); assert.equal(ps[1].text, 'two & three');
  assert.deepEqual([ps[1].pr.left, ps[1].pr.right, ps[1].pr.hanging, ps[1].pr.firstLine], ['100', '50', '30', null]); assert.equal(ps[2].pr.jc, null, 'a pPr after the first run is not the paragraph\'s own');
  const t = X.storedTableProps(`<w:document><w:body><w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:pPr>${PPR}</w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`).tables;
  assert.deepEqual(t[0].rows[0].cells[0].paras.map(p => p.text), ['A', 'B']); assert.equal(t[0].rows[0].cells[0].text, 'A B'); assert.equal(t[0].rows[0].cells[0].paras[0].pr.line, '360');
  assert.deepEqual(X.storedParagraphs('<w:body/>'), []);
});
const REL = (id, target) => `<Relationship Id="${id}" Type="x" Target="${target}"/>`;
const rels = (...x) => `<Relationships>${x.join('')}</Relationships>`;
const sect = (...refs) => `<w:sectPr>${refs.join('')}<w:pgSz w:w="1" w:h="2"/></w:sectPr>`;
const ref = (kind, type, id) => `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`;
const hpart = (...texts) => `<w:hdr>${texts.map(t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('')}</w:hdr>`;
test('reader (header / footer): the parts are keyed by ROLE (section order, header | footer, default | title(=first) | even), a renamed part keeps its role, a tracked sectPrChange is cut out, a missing relationship is a null part', () => {
  const doc = `<w:document><w:body><w:p><w:pPr>${sect(ref('header', 'default', 'rA'), ref('footer', 'first', 'rB'))}</w:pPr></w:p><w:p><w:r><w:t>body</w:t></w:r></w:p>${sect(ref('header', 'even', 'rC'), ref('header', 'default', 'rZ'))}</w:body></w:document>`;
  const rl = rels(REL('rA', 'header7.xml'), REL('rB', 'footer2.xml'), REL('rC', 'header9.xml'));
  const files = { 'word/header7.xml': hpart('H0'), 'word/footer2.xml': hpart('F0'), 'word/header9.xml': hpart('E1') };
  const r = H.storedHfParagraphs(doc, rl, n => (n in files ? files[n] : null));
  assert.deepEqual(Object.keys(r.parts).sort(), ['s0.footer.title', 's0.header.default', 's1.header.default', 's1.header.even']);
  assert.deepEqual([r.parts['s0.header.default'][0].text, r.parts['s0.footer.title'][0].text, r.parts['s1.header.even'][0].text], ['H0', 'F0', 'E1']);
  assert.equal(r.parts['s1.header.default'], null, 'a reference with no relationship is a null part, not an empty one'); assert.equal(r.sectionCount, 2); assert.deepEqual(r.body.map(p => p.text), ['', 'body']);
  const renamed = H.storedHfParagraphs(doc, rels(REL('rA', 'header1.xml'), REL('rB', 'footer1.xml'), REL('rC', 'header2.xml')), n => ({ 'word/header1.xml': hpart('H0'), 'word/footer1.xml': hpart('F0'), 'word/header2.xml': hpart('E1') }[n] || null));
  assert.deepEqual(Object.keys(renamed.parts).sort(), Object.keys(r.parts).sort()); assert.equal(renamed.parts['s0.header.default'][0].text, 'H0');
  const tracked = `<w:document><w:body>${sect(ref('header', 'default', 'rA'))}</w:body></w:document>`.replace('<w:pgSz w:w="1" w:h="2"/>', '<w:sectPrChange w:id="1"><w:sectPr><w:headerReference w:type="default" r:id="rOLD"/></w:sectPr></w:sectPrChange>');
  assert.deepEqual(H.storedHfRoles(tracked, rels(REL('rA', 'header1.xml'))).roles, [{ role: 's0.header.default', target: 'word/header1.xml' }], 'the OLD references of a tracked change are not a role');
  assert.equal(H.storedHfParagraphs('', rl, () => null).parts, null); assert.equal(H.storedHfParagraphs(doc, undefined, () => null).reason, 'document-rels-unreadable');
});

// ---- the request: plan, schema -----------------------------------------------------------------------------------------------------------------------------------------------------

test('plan (cell text): every paragraph field is accepted with format_text\'s own rules; the pairing / exclusion rules and `contains` are named refusals; the old keys are unchanged', () => {
  assert.deepEqual(cop(SPEC).format, SPEC);
  assert.deepEqual(cop({ bold: true, spaceBefore: 6, lineSpacingRule: 'exact', lineHeight: 18 }).format, { bold: true, spaceBefore: 6, lineSpacingRule: 'exact', lineHeight: 18 });
  assert.equal(cop({ alignment: 'center', indentFirstLine: -12 }).format.indentFirstLine, -12);
  for (const [fmt, re] of [[{ lineSpacingRule: 'exact' }, /given together/], [{ lineHeight: 14 }, /given together/], [{ lineSpacing: 1.2, lineSpacingRule: 'exact', lineHeight: 14 }, /cannot be combined/], [{ lineSpacingRule: 'both', lineHeight: 14 }, /lineSpacingRule must be one of/], [{ spaceBefore: 'x' }, /spaceBefore must be a number/], [{ keepNext: true }, /field-unsupported/]]) {
    const r = tcf.plan(cstep(fmt), 0); assert.equal(r.ok, false, JSON.stringify(fmt)); assert.match(r.detail, re, JSON.stringify(fmt));
  }
  const c = tcf.plan(cstep({ spaceBefore: 12 }, { contains: 'x' }), 0); assert.equal(c.ok, false); assert.match(c.detail, /^paragraph-field-with-contains-unsupported/);
  assert.match(tcf.plan(cstep({ alignment: 'center' }, { contains: 'x' }), 0).detail, /^alignment-with-contains-unsupported/, 'today\'s refusal keeps its name');
  assert.equal(tcf.plan(cstep({ bold: true }, { contains: 'x' }), 0).ok, true);
  for (const k of PP.PARAGRAPH_KEYS) assert.ok(tcf.KEYS.includes(k) && hf.HF_FORMAT_KEYS.includes(k), k);
});
test('schema: the paragraph fields validate for the cell text and the header / footer; an out-of-range value / an unknown field is refused BEFORE dispatch', () => {
  for (const s of [cstep(SPEC), cstep({ lineSpacingRule: 'atLeast', lineHeight: 14, indentLeft: -5 }), { intent: 'edit_header', section: { index: 0, of: 1 }, text: 'H', format: { spaceAfter: 3, indentLeft: 10 } }, { intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'F', format: { lineSpacing: 1.15 } }]) assert.equal(check(s).ok, true, JSON.stringify(s));
  for (const s of [cstep({ spaceBefore: -1 }), cstep({ spaceBefore: 1001 }), cstep({ lineSpacing: 11 }), cstep({ indentLeft: 1001 }), cstep({ spaceBefore: 'a' }), cstep({ keepNext: true })]) { const r = check(s); assert.equal(r.ok, false, JSON.stringify(s)); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.dispatched, false); }
  assert.match(D.DOCX_STEP_SCHEMAS.format_table_cell_text.description, /U1-G6/);
});
test('plan (header / footer): the paragraph fields ride in `format` next to alignment; format_text\'s pairing rules apply; an unknown key is still refused', () => {
  const step = f => ({ intent: 'edit_header', section: { index: 0, of: 1 }, text: 'H', format: f });
  assert.equal(hf.plan(step({ spaceBefore: 6, alignment: 'center' }), 0).ok, true);
  assert.deepEqual(hf.plan(step({ lineSpacingRule: 'exact', lineHeight: 12 }), 0).operation.format, { lineSpacingRule: 'exact', lineHeight: 12 });
  assert.match(hf.plan(step({ lineSpacingRule: 'exact' }), 0).detail, /given together/); assert.match(hf.plan(step({ keepNext: true }), 0).detail, /limited to/);
  // the paragraph fields are STORED-ONLY (the shared paragraph-format reader carries no spacing / indent): formatMatches never judges them, partState never calls such a request satisfied
  const m = hf.formatMatches; const part = f => ({ paras: [{ runs: [{ text: 'H', bold: true }], format: f }] });
  assert.equal(m(part({}), 0, { spaceBefore: 6 }), true, 'not a live key: ignored'); assert.equal(m(part({}), 0, { spaceBefore: 6, bold: false }), false, 'a live key beside it is still judged');
  const prim = (paraFormat) => ({ document: { sections: [{ titlePage: false, header: { default: { paragraphs: 1, simple: true, paras: [{ text: 'H', format: paraFormat, runs: [{ text: 'H' }], inline: [] }], tables: [] } }, footer: {} }], defaultText: null } });
  const op = hf.plan(step({ spaceBefore: 6 }), 0).operation; const st = hf.partState(prim({ alignment: 'left' }), op);
  assert.deepEqual([st.ok, st.liveDone, st.storedOnlyAsked, st.done], [true, true, true, false], 'the text is there, the stored-only field is unknowable -> never SATISFIED');
  const plainOp = hf.plan(step({ alignment: 'left' }), 0).operation; assert.equal(hf.partState(prim({ alignment: 'left' }), plainOp).done, true, 'a live-only request keeps today\'s SATISFIED');
  assert.equal(hf.verifyPrimitive(op, { primary: prim({}) }, { primary: prim({}) }).ok, true, 'L1 of a stored-only request: the text / live part decides, the saved package judges the field');
  assert.equal(hf.wholeTaskChecks(op, { primary: prim({}) })[0].ok, true);
  for (const extra of [{ paragraph: { index: 0, of: 1 } }, { lines: ['H'] }]) {
    const o = hf.plan({ intent: 'edit_header', section: { index: 0, of: 1 }, ...(extra.lines ? {} : { text: 'H' }), ...extra, format: { spaceBefore: 6 } }, 0).operation;
    assert.equal(hf.partState(prim({}), o).done, false, JSON.stringify(extra)); assert.equal(hf.wholeTaskChecks(o, { primary: prim({}) })[0].ok, true, `${JSON.stringify(extra)}: L2 does not look at the stored-only field`);
  }
});

// ---- the executor body (fake public API) --------------------------------------------------------------------------------------------------------------------------------------------

function fakeCellApi({ missing = null, paragraphs = 2 } = {}) {
  const log = [];
  const para = i => ({ GetClassType: () => 'paragraph', GetRange: () => ({ SetTextPr: () => log.push(['SetTextPr', i]) }), GetParaPr: () => new Proxy({}, { get: (_, n) => (n === missing ? undefined : (...a) => log.push([`p${i}.${String(n)}`, ...a])) }) });
  const paras = Array.from({ length: paragraphs }, (_, i) => para(i));
  const cell = { GetContent: () => ({ GetText: () => 'CELLTARGET', GetElementsCount: () => paras.length, GetElement: i => paras[i] }) };
  const table = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => cell }) };
  return { log, Api: { GetDocument: () => ({ GetAllTables: () => [table] }), CreateTextPr: () => ({ SetBold: () => {} }) } };
}
const runCell = (op, api) => { const target = { kind: 'table_cell_text_format', tableAnchor: null, anchorText: 'CELLTARGET', contains: null, occurrences: null, format: op.format }; return new Function('Api', tcf.lower(op, target).body)(api.Api); };
test('execute (cell text): every paragraph gets the format_text ParaPr calls (points * 20, line * 240 for auto, lineHeight * 20 for exact); a missing setter writes NOTHING (named setter-missing)', () => {
  let api = fakeCellApi(); runCell(cop(SPEC), api);
  const per = i => api.log.filter(x => x[0].startsWith(`p${i}.`)).map(x => [x[0].slice(3), ...x.slice(1)]);
  assert.deepEqual(per(0), [['SetSpacingBefore', 240, false], ['SetSpacingAfter', 120, false], ['SetSpacingLine', 360, 'auto'], ['SetIndLeft', 360], ['SetIndRight', 180], ['SetIndFirstLine', 240]]); assert.deepEqual(per(1), per(0), 'the SECOND paragraph too');
  api = fakeCellApi(); runCell(cop({ lineSpacingRule: 'atLeast', lineHeight: 14 }), api); assert.deepEqual(api.log, [['p0.SetSpacingLine', 280, 'atLeast'], ['p1.SetSpacingLine', 280, 'atLeast']]);
  api = fakeCellApi(); runCell(cop({ bold: true, spaceBefore: 12 }), api); assert.deepEqual(api.log.map(x => x[0]), ['SetTextPr', 'SetTextPr', 'p0.SetSpacingBefore', 'p1.SetSpacingBefore'], 'a character key still goes through ONE SetTextPr per range');
  api = fakeCellApi({ missing: 'SetIndRight' }); assert.equal(runCell(cop({ spaceBefore: 12, indentRight: 9 }), api), 'setter-missing'); assert.deepEqual(api.log, [], 'NEG: atomic -- nothing written');
  api = fakeCellApi(); runCell(cop({ alignment: 'center' }), api); assert.deepEqual(api.log, [['p0.SetJc', 'center'], ['p1.SetJc', 'center']], 'a request without the new fields calls none of them');
});
test('execute (header / footer): the paragraph fields are written on the paragraph\'s own ParaPr beside alignment (the SAME calls)', () => {
  const body = hf.commandBody({ part: 'header', variant: 'default', sectionIndex: 0, sectionCount: 1, format: { alignment: 'center', spaceBefore: 6, lineSpacingRule: 'exact', lineHeight: 12, indentFirstLine: -3 } });
  const from = body.indexOf('const applyFormat'); const to = body.indexOf('const doc = Api.GetDocument()'); assert.ok(from > 0 && to > from);
  const log = []; const para = { SetJc: v => log.push(['SetJc', v]), GetParaPr: () => new Proxy({}, { get: (_, n) => (...a) => log.push([String(n), ...a]) }) };
  const m = { format: { alignment: 'center', spaceBefore: 6, lineSpacingRule: 'exact', lineHeight: 12, indentFirstLine: -3 } };
  new Function('m', 'Api', `${body.slice(from, to)}; return applyFormat;`)(m, {})({ GetRange: () => null }, para);
  assert.deepEqual(log, [['SetJc', 'center'], ['SetSpacingBefore', 120, false], ['SetSpacingLine', 240, 'exact'], ['SetIndFirstLine', -60]]);
});

// ---- the stored verify (pure) -------------------------------------------------------------------------------------------------------------------------------------------------------

const cellDoc = (pprs, neighbour = '') => `<w:document><w:body><w:tbl><w:tblPr/><w:tr><w:tc>${pprs.map((p, i) => `<w:p>${p ? `<w:pPr>${p}</w:pPr>` : ''}<w:r><w:t>${i ? '' : 'CELLTARGET'}</w:t></w:r></w:p>`).join('')}</w:tc><w:tc><w:p>${neighbour ? `<w:pPr>${neighbour}</w:pPr>` : ''}<w:r><w:t>CELLNEIGH</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`;
const tables = xml => X.storedTableProps(xml).tables;
test('cell verify: EVERY paragraph of the target cell holds the request; the neighbour cell and every unrequested property are unchanged; the readback is the stored value in the request\'s own units', () => {
  const op = cop(SPEC); const NB = '<w:jc w:val="right"/>';
  const before = tables(cellDoc(['', ''], NB));
  const ok = PP.storedCellParagraphVerify(op, before, tables(cellDoc([PPR, PPR], NB))); assert.equal(ok.status, 'VERIFIED'); assert.deepEqual(ok.stored, SPEC);
  const one = PP.storedCellParagraphVerify(op, before, tables(cellDoc([PPR, ''], NB))); assert.equal(one.status, 'MISMATCH'); assert.ok(one.mismatches.some(m => m.part.startsWith('t0.r0c0p1.')), 'the SECOND paragraph did not take');
  assert.equal(PP.storedCellParagraphVerify(op, before, before).status, 'MISMATCH', 'NEG: nothing stored');
  assert.deepEqual(PP.storedCellParagraphVerify(op, before, tables(cellDoc([PPR, PPR], '<w:spacing w:before="240"/><w:jc w:val="right"/>'))).mismatches.map(m => m.part), ['t0.r0c1p0.pr (must not change)'], 'the neighbour cell moved');
  assert.equal(PP.storedCellParagraphVerify(op, before, tables(cellDoc([`${PPR}<w:jc w:val="center"/>`, PPR], NB))).status, 'MISMATCH', 'an alignment nobody asked for moved on the target');
  assert.equal(PP.storedCellParagraphVerify(cop({ ...SPEC, alignment: 'center' }), before, tables(cellDoc([`${PPR}<w:jc w:val="center"/>`, `${PPR}<w:jc w:val="center"/>`], NB))).status, 'VERIFIED', 'a requested alignment is judged with the rest');
  const wrongNum = PP.storedCellParagraphVerify(op, before, tables(cellDoc([PPR.replace('w:before="240"', 'w:before="120"'), PPR], NB))); assert.deepEqual([wrongNum.status, wrongNum.mismatches[0].part, wrongNum.mismatches[0].want, wrongNum.mismatches[0].have], ['MISMATCH', 't0.r0c0p0.before', '240', '120']);
  assert.equal(PP.storedCellParagraphVerify(op, before, tables(cellDoc([PPR, PPR], NB).replace('CELLNEIGH', 'CELLNEIGX'))).status, 'MISMATCH', 'a text moved');
  assert.equal(PP.storedCellParagraphVerify(op, before, before.concat(before)).status, 'MISMATCH', 'the table count moved');
  assert.equal(PP.storedCellParagraphVerify(cop({ bold: true }), before, before).failureReason, 'no-stored-paragraph-request'); assert.equal(PP.storedCellParagraphVerify(op, null, before).status, 'NOT_MEASURED');
  const gone = PP.storedCellParagraphVerify({ ...op, anchorText: 'ZZZ' }, before, before); assert.deepEqual([gone.status, gone.failureReason], ['NOT_MEASURED', 'before-stored-cell-not-found']);
});
test('expected values: the units, the line rules, a negative first line is a hanging, zero accepts an absent / 0 attribute, the left alignment accepts an absent w:jc', () => {
  assert.deepEqual(PP.expectedPr({ lineSpacingRule: 'exact', lineHeight: 12.5 }), { line: ['250'], lineRule: ['exact'] });
  assert.deepEqual(PP.expectedPr({ lineSpacing: 1.15 }), { line: ['276'], lineRule: ['auto'] }); assert.deepEqual(PP.expectedPr({ indentFirstLine: -6 }), { hanging: ['120'], firstLine: [null] });
  assert.deepEqual(PP.expectedPr({ indentFirstLine: 0 }), { firstLine: [null, '0'], hanging: [null, '0'] }); assert.deepEqual(PP.expectedPr({ spaceBefore: 0 }), { before: ['0'] });
  assert.deepEqual(PP.prMismatches(pr({ hanging: '120' }), PP.expectedPr({ indentFirstLine: -6 })), []); assert.equal(PP.prMismatches(pr({ firstLine: '120' }), PP.expectedPr({ indentFirstLine: -6 })).length, 2, 'a positive first line is not a hanging');
  assert.deepEqual(PP.prMismatches(pr(), PP.expectedPr({ alignment: 'left' })), []); assert.equal(PP.prMismatches(pr({ jc: 'center' }), PP.expectedPr({ alignment: 'left' })).length, 1); assert.deepEqual(PP.prMismatches(pr({ jc: 'both' }), PP.expectedPr({ alignment: 'justify' })), []);
  assert.deepEqual(PP.storedReadback(pr({ before: '240', hanging: '120', line: '250', lineRule: 'exact' }), { spaceBefore: 1, indentFirstLine: 1, lineSpacingRule: 'exact', lineHeight: 1 }), { spaceBefore: 12, indentFirstLine: -6, lineSpacingRule: 'exact', lineHeight: 12.5 });
  assert.deepEqual(PP.storedReadback(pr(), { spaceBefore: 1, alignment: 'left' }), { spaceBefore: null, alignment: 'left' }, 'an absent attribute reads back null, never a guess');
});

const hfDoc = (extraBody = '') => `<w:document><w:body><w:p><w:r><w:t>body</w:t></w:r></w:p>${extraBody}${sect(ref('header', 'default', 'rA'), ref('footer', 'default', 'rB'))}</w:body></w:document>`;
const hfRels = (a = 'header1.xml', b = 'footer1.xml') => rels(REL('rA', a), REL('rB', b));
const part = (...ps) => `<w:hdr>${ps.map(([t, p]) => `<w:p>${p ? `<w:pPr>${p}</w:pPr>` : ''}<w:r><w:t>${t}</w:t></w:r></w:p>`).join('')}</w:hdr>`;
const pkgOf = ({ header, footer = part(['FOOT', '']), doc = hfDoc(), a = 'header1.xml', b = 'footer1.xml' }) => zipParts({ '[Content_Types].xml': 'x', 'word/document.xml': doc, 'word/_rels/document.xml.rels': hfRels(a, b), [`word/${a}`]: header, [`word/${b}`]: footer });
const stateOf = (o) => { const files = { [`word/${o.a || 'header1.xml'}`]: o.header, [`word/${o.b || 'footer1.xml'}`]: o.footer || part(['FOOT', '']) }; return H.storedHfParagraphs(o.doc || hfDoc(), hfRels(o.a, o.b), n => files[n] || null); };
const hop = (extra, f = { spaceBefore: 12, indentLeft: 18 }) => { const p = hf.plan({ intent: 'edit_header', section: { index: 0, of: 1 }, ...extra, format: f }, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
test('header verify: a text write -- the one paragraph holds the request, the footer / body are unchanged by ROLE (a renamed part is the same role); a stale value, a moved footer, a second paragraph are MISMATCH', () => {
  const op = hop({ text: 'NEW' }); const HP = '<w:spacing w:before="240"/><w:ind w:left="360"/>';
  const before = stateOf({ header: part(['OLD', '']) });
  const ok = PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['NEW', HP]), a: 'header3.xml' })); assert.equal(ok.status, 'VERIFIED'); assert.deepEqual(ok.stored, { spaceBefore: 12, indentLeft: 18 });
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['NEW', '']) })).status, 'MISMATCH', 'NEG: nothing stored');
  assert.deepEqual(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['NEW', HP]), footer: part(['FOOT', '<w:jc w:val="right"/>']) })).mismatches.map(m => m.part), ['s0.footer.default#0.pr (must not change)']);
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['NEW', HP], ['EXTRA', '']) })).status, 'MISMATCH', 'a second paragraph appeared');
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['NEW', HP]), doc: hfDoc('<w:p><w:r><w:t>sneak</w:t></w:r></w:p>') })).status, 'MISMATCH', 'a body paragraph appeared');
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, { ...stateOf({ header: part(['NEW', HP]) }), parts: { 's0.footer.default': [] } }).status, 'NOT_MEASURED', 'the header role is not in the saved package');
  assert.equal(PP.storedHeaderFooterParagraphVerify(hop({ text: 'NEW' }, { bold: true }), before, before).failureReason, 'no-stored-paragraph-request');
});
test('header verify: a part that did NOT exist before (created by the write) is legitimate -- the new paragraph holds the request, every other role is unchanged; no throw', () => {
  const HP = '<w:spacing w:before="240"/><w:ind w:left="360"/>'; const noFooter = (h) => { const st = stateOf({ header: h }); delete st.parts['s0.footer.default']; return st; };
  const text = { intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'FOOTNEW', format: { spaceBefore: 12, indentLeft: 18 } }; const op = hf.plan(text, 0).operation;
  const before = noFooter(part(['H', ''])); const after = stateOf({ header: part(['H', '']), footer: part(['FOOTNEW', HP]) });
  const ok = PP.storedHeaderFooterParagraphVerify(op, before, after); assert.deepEqual([ok.status, ok.stored], ['VERIFIED', { spaceBefore: 12, indentLeft: 18 }]);
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['H', '']), footer: part(['FOOTNEW', '']) })).status, 'MISMATCH', 'NEG: the created paragraph lacks the request');
  assert.equal(PP.storedHeaderFooterParagraphVerify(op, before, stateOf({ header: part(['H', '<w:jc w:val="center"/>']), footer: part(['FOOTNEW', HP]) })).status, 'MISMATCH', 'NEG: another role moved');
  const lines = hf.plan({ ...text, text: undefined, lines: ['A', 'B'] }, 0).operation; assert.equal(PP.storedHeaderFooterParagraphVerify(lines, before, stateOf({ header: part(['H', '']), footer: part(['A', HP], ['B', HP]) })).status, 'VERIFIED');
});
test('header verify: lines write -- EVERY line holds the request, the count is the lines\' count; in-place paragraph edit -- the named paragraph holds it and the OTHER paragraphs and the target\'s unrequested properties stay', () => {
  const lines = hop({ lines: ['L1', 'L2'] }); const HP = '<w:spacing w:before="240"/><w:ind w:left="360"/>';
  const before = stateOf({ header: part(['A', ''], ['B', '']) });
  assert.equal(PP.storedHeaderFooterParagraphVerify(lines, before, stateOf({ header: part(['L1', HP], ['L2', HP]) })).status, 'VERIFIED');
  assert.equal(PP.storedHeaderFooterParagraphVerify(lines, before, stateOf({ header: part(['L1', HP], ['L2', '']) })).status, 'MISMATCH', 'the second line did not take');
  assert.equal(PP.storedHeaderFooterParagraphVerify(lines, before, stateOf({ header: part(['L1', HP]) })).status, 'MISMATCH', 'a line is missing');
  const para = hop({ text: 'NEW', paragraph: { index: 1, of: 2 } }); const keepJc = '<w:jc w:val="center"/>';
  const b2 = stateOf({ header: part(['A', '<w:spacing w:after="60"/>'], ['B', keepJc]) });
  assert.equal(PP.storedHeaderFooterParagraphVerify(para, b2, stateOf({ header: part(['A', '<w:spacing w:after="60"/>'], ['NEW', `${HP}${keepJc}`]) })).status, 'VERIFIED');
  assert.equal(PP.storedHeaderFooterParagraphVerify(para, b2, stateOf({ header: part(['A', '<w:spacing w:after="90"/>'], ['NEW', `${HP}${keepJc}`]) })).status, 'MISMATCH', 'the OTHER paragraph moved');
  assert.deepEqual(PP.storedHeaderFooterParagraphVerify(para, b2, stateOf({ header: part(['A', '<w:spacing w:after="60"/>'], ['NEW', HP]) })).mismatches.map(m => m.part.replace(/ .*/, '')), ['s0.header.default#1.pr'], 'the in-place edit lost the target\'s alignment');
  assert.equal(PP.storedHeaderFooterParagraphVerify(para, b2, stateOf({ header: part(['A', '<w:spacing w:after="60"/>'], ['CHANGED TEXT SAME', `${HP}${keepJc}`]) })).status, 'VERIFIED', 'the text of the edited paragraph is the edit');
});


// ---- classify / L1 on the live paragraph format (the SAME reader as the body) ---------------------------------------------------------------------------------------------------------

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const BARE = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
const lpara = (text, format = {}) => ({ text, format: { bold: false, ...format }, runs: [{ text, format: { bold: false, ...format } }] });
function obsOf(paras) {
  const target = { text: paras.map(p => p.text).join(' '), paragraphs: paras.length, simple: true, format: {}, paraFormats: paras, cellFormat: BARE() };
  const o = lpara('other cell', { spaceBefore: 0 }); const other = { text: o.text, paragraphs: 1, simple: true, format: {}, paraFormats: [o], cellFormat: BARE() };
  return { primary: normalizeInventory({ html: '<table><tr><td>x</td><td>y</td></tr></table>', document: { tables: [{ rows: [[other, target]], gridCalc: null, format: {} }], tableStyles: [] } }) };
}
const opFor = (paras, format) => tcf.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: paras.map(p => p.text).join(' ') } }, format }, 0).operation;
test('classify / L1 (cell text): the paragraph fields have no live read -> a request naming one is ALWAYS APPLY and L1 / L2 do not look at it; a live key beside it is still judged live; a character-only request is unchanged', () => {
  const before = [lpara('cell', { bold: false }), lpara('one', { bold: false })]; const op = opFor(before, { spaceBefore: 12, indentLeft: 18 });
  assert.equal(tcf.classify(obsOf(before).primary, op).state, 'APPLY');
  assert.equal(tcf.classify(obsOf([lpara('cell', { spaceBefore: 12, indentLeft: 18 }), lpara('one', { spaceBefore: 12, indentLeft: 18 })]).primary, op).state, 'APPLY', 'even a read that CLAIMS the value never makes it satisfied');
  assert.equal(tcf.verifyPrimitive(op, obsOf(before), obsOf(before)).ok, true, 'L1: nothing live to prove -- the saved package decides'); assert.equal(tcf.wholeTaskChecks(op, obsOf(before))[0].ok, true);
  const mixed = opFor(before, { bold: true, spaceBefore: 12 }); const boldDone = [lpara('cell', { bold: true }), lpara('one', { bold: true })];
  assert.equal(tcf.classify(obsOf(boldDone).primary, mixed).state, 'APPLY', 'the bold already holds, the paragraph field is unknowable -> write again');
  assert.equal(tcf.verifyPrimitive(mixed, obsOf(before), obsOf(boldDone)).ok, true); assert.equal(tcf.verifyPrimitive(mixed, obsOf(before), obsOf(before)).ok, false, 'NEG: the live key did not take');
  assert.equal(tcf.verifyPrimitive(mixed, obsOf(boldDone), obsOf(boldDone)).ok, true, 'a retry whose live key already held is not a false L1 failure'); assert.equal(tcf.wholeTaskChecks(mixed, obsOf(before))[0].ok, false);
  const bold = opFor(before, { bold: true }); assert.equal(tcf.classify(obsOf(boldDone).primary, bold).state, 'SATISFIED'); assert.equal(tcf.verifyPrimitive(bold, obsOf(boldDone), obsOf(boldDone)).ok, false, 'a live-only request that already held is not "applied"');
});
test('verify / header null part: a saved role whose part is unreadable is NOT_MEASURED; a neighbour whose absent w:jc reads as `left` is the SAME value', () => {
  const HP = '<w:spacing w:before="240"/><w:ind w:left="360"/>'; const op = hop({ text: 'NEW' });
  const before = stateOf({ header: part(['OLD', '']) });
  assert.deepEqual([PP.storedHeaderFooterParagraphVerify(op, before, { ...stateOf({ header: part(['NEW', HP]) }), parts: { 's0.header.default': null, 's0.footer.default': [{ text: 'FOOT', pr: pr() }] } }).status], ['NOT_MEASURED']);
  const NB = [PP.storedHeaderFooterParagraphVerify(op, stateOf({ header: part(['OLD', '']), footer: part(['FOOT', '']) }), stateOf({ header: part(['NEW', HP]), footer: part(['FOOT', '<w:jc w:val="left"/>']) }))];
  assert.equal(NB[0].status, 'VERIFIED', 'absent jc == left, never a false MISMATCH on an untouched neighbour');
});

// ---- the handler functions, the receipt and the readback --------------------------------------------------------------------------------------------------------------------------

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const docPkg = xml => zipParts({ '[Content_Types].xml': 'x', 'word/document.xml': xml });
test('run / apply (cell text): the stored values are the readback (stored-package), MISMATCH -> PARAGRAPH_PROPS_NOT_STORED, NOT_MEASURED -> PARAGRAPH_PROPS_VERIFY_NOT_MEASURED; a request without a paragraph field is not touched', async () => {
  const s = cstep(SPEC); const o = tcf.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = docPkg(cellDoc(['', ''])); const post = docPkg(cellDoc([PPR, PPR]));
  const pv = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, SPEC);
  const live = { id: o.id, status: 'APPLIED', readback: null, readbackSource: 'none', readbackReason: 'no-readback-extractor:format_table_cell_text' };
  const done = R.applyStoredReadback(D.applyParagraphPropsStoredVerify({ ...okReceipt, operations: [live] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback, done.operations[0].readbackSource], [SPEC, 'stored-package']);
  const bad = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(bad.status, 'MISMATCH'); const rb = D.applyParagraphPropsStoredVerify({ ...okReceipt }, bad); assert.deepEqual([rb.ok, rb.code], [false, W.WRITE_ERRORS.PARAGRAPH_PROPS_NOT_STORED]); assert.match(rb.reason, /does not hold the requested paragraph properties/);
  const nm = await D.runParagraphPropsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); const rn = D.applyParagraphPropsStoredVerify({ ...okReceipt }, nm); assert.deepEqual([rn.ok, rn.code], [false, W.WRITE_ERRORS.PARAGRAPH_PROPS_VERIFY_NOT_MEASURED]);
  assert.equal((await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'FAILED' }] } }, prePackageBytes: pre }), null);
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: finalOf(o), prePackageBytes: pre }), null);
  const plain = cstep({ bold: true }); const po = tcf.plan(plain, 0).operation;
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [plain] } }, r: okReceipt, final: finalOf(po), prePackageBytes: pre }), null, 'a character-only step keeps today\'s behaviour');
  const s1 = { ...s, id: 'one' }; const s2 = cstep({ spaceAfter: 3 }); s2.id = 'two'; s2.selector = { tableCell: { text: 'CELLNEIGH' } };
  const two = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [s1, s2] } }, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: 'one', status: 'APPLIED' }, { operationId: 'two', status: 'APPLIED' }] } }, prePackageBytes: pre });
  assert.equal(two.status, 'NOT_MEASURED'); assert.match(two.failureReason, /several-paragraph-property-steps/);
  assert.equal(D.applyParagraphPropsStoredVerify(okReceipt, null), okReceipt);
});
test('run / apply (header): the saved header part is found through the sectPr reference + the relationship (a renamed part included); the stored values are the readback', async () => {
  const s = { intent: 'edit_header', section: { index: 0, of: 1 }, text: 'NEW', format: { spaceBefore: 12 } }; const o = hf.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkgOf({ header: part(['OLD', '']) }); const post = pkgOf({ header: part(['NEW', '<w:spacing w:before="240"/>']), a: 'header5.xml' });
  const pv = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.deepEqual([pv.status, pv.stored], ['VERIFIED', { spaceBefore: 12 }]);
  const bad = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(pkgOf({ header: part(['NEW', '']) })), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(bad.status, 'MISMATCH');
  const noRels = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(docPkg(hfDoc())), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(noRels.status, 'NOT_MEASURED');
});

test('run / apply (footer created): the saved footer part did not exist in the before-package -> VERIFIED, and the stored readback is on the receipt (edit_footer has no live extractor)', async () => {
  const s = { intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'FOOTNEW', format: { spaceBefore: 12 } }; const o = hf.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const noFooterDoc = hfDoc().replace(ref('footer', 'default', 'rB'), '');
  const pre = zipParts({ '[Content_Types].xml': 'x', 'word/document.xml': noFooterDoc, 'word/_rels/document.xml.rels': rels(REL('rA', 'header1.xml')), 'word/header1.xml': part(['H', '']) });
  const post = pkgOf({ header: part(['H', '']), footer: part(['FOOTNEW', '<w:spacing w:before="240"/>']) });
  const pv = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.deepEqual([pv.status, pv.stored, pv.failureReason], ['VERIFIED', { spaceBefore: 12 }, null]);
  const live = { id: o.id, status: 'APPLIED', readback: null, readbackSource: 'none', readbackReason: 'no-readback-extractor:edit_footer' };
  const done = R.applyStoredReadback(D.applyParagraphPropsStoredVerify({ ...okReceipt, operations: [live] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback, done.operations[0].readbackSource, done.operations[0].readbackReason], [{ spaceBefore: 12 }, 'stored-package', undefined]);
});

test('WRITE_ERRORS carries both codes; the stored-readback key is registered; the handler judges the paragraph properties BEFORE the stored readback overlay (structural)', () => {
  assert.equal(W.WRITE_ERRORS.PARAGRAPH_PROPS_NOT_STORED, 'PARAGRAPH_PROPS_NOT_STORED'); assert.equal(W.WRITE_ERRORS.PARAGRAPH_PROPS_VERIFY_NOT_MEASURED, 'PARAGRAPH_PROPS_VERIFY_NOT_MEASURED');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8'); const at = t => { const i = src.indexOf(t); assert.notEqual(i, -1, t); return i; };
  assert.ok(at('r = applyParagraphPropsStoredVerify(') < at('r = applyStoredReadback(r);'));
  assert.match(fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-readback.cjs'), 'utf8'), /'paragraphPropsStored'/);
});
