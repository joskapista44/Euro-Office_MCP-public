'use strict';

/**
 * GH #423 U2: the cross-reference READ -- cross-reference-xml.cjs (pure: instruction parser, stored field paragraphs, bookmark targets, the fail-closed reconcile) and read-tools.cjs's
 * readOnce `read_text` wiring (stored package failure modes). Every fixture uses the REAL stored shapes the GH #423 U2 probe and the U1 harness saw: ` REF NAME  \h` with the engine's
 * own spacing, a complex field's begin / instrText / separate / result / end runs, the hidden `_Ref<n>` bookmark on a heading.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const xr = require('../../src/adapters/docx/cross-reference-xml.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

function minimalStoredZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const { name, data } of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const localEntry = Buffer.concat([local, nameBuf, data]);
    localParts.push(localEntry);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(0, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(Buffer.concat([central, nameBuf]));
    offset += localEntry.length;
  }
  const localBuf = Buffer.concat(localParts);
  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(localBuf.length, 16);
  return Buffer.concat([localBuf, centralBuf, eocd]);
}


const fld = (instr, result) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const P = (inner, style) => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}${inner}</w:p>`;
const txt = t => `<w:r><w:t>${t}</w:t></w:r>`;
const bm = (id, name, inner) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;
const DOC = body => `<w:document><w:body>${body}</w:body></w:document>`;
const STORED = DOC([
  P(bm(1, 'T_PARA', txt('target paragraph'))),
  P(bm(2, '_Ref77', txt('Heading One')), 'Heading1'),
  P(txt('HOST-a#') + fld('REF T_PARA  \\h', 'target paragraph')),
  P(txt('HOST-b#') + fld('PAGEREF _Ref77 \\h', '2')),
  P(txt('HOST-c#') + fld('REF GONE \\h', 'Error! Reference source not found.')),
  P(txt('HOST-d#') + fld('REF T_PARA \\p', 'above') + txt(' / ') + fld('PAGEREF T_PARA \\h', '1')),
  P(txt('HOST-e#') + fld('REF T_PARA \\r \\h', '0')),
  P(txt('HOST-f#') + fld('NOTEREF NOTE_BM \\h', 'Error! Bookmark not defined.')),
  P(txt('HOST-g#') + fld('DATE \\@ "yyyy"', '2026')),
  P(txt('plain paragraph')),
].join(''));

// ---- the instruction parser ---------------------------------------------------------------------------------------------------------------------

test('parse: REF / PAGEREF / NOTEREF -> type, target (a bookmark or a hidden _Ref), the switches; the engine\'s own spacing and a quoted name', () => {
  assert.deepEqual(xr.parseCrossReferenceInstr(' REF ZQ423_P  \\h'), { type: 'REF', target: 'ZQ423_P', switches: ['h'] });
  assert.deepEqual(xr.parseCrossReferenceInstr('PAGEREF _Ref12 \\h \\p'), { type: 'PAGEREF', target: '_Ref12', switches: ['h', 'p'] });
  assert.deepEqual(xr.parseCrossReferenceInstr('REF X \\r \\n \\w \\f'), { type: 'REF', target: 'X', switches: ['r', 'n', 'w', 'f'] });
  assert.deepEqual(xr.parseCrossReferenceInstr('NOTEREF N1 \\f \\h'), { type: 'NOTEREF', target: 'N1', switches: ['f', 'h'] });
  assert.deepEqual(xr.parseCrossReferenceInstr('ref "My Mark" \\h'), { type: 'REF', target: 'My Mark', switches: ['h'] });
  assert.deepEqual(xr.parseCrossReferenceInstr('REF X \\* MERGEFORMAT \\h'), { type: 'REF', target: 'X', switches: ['h'] });   // the general-format switch is not a cross-reference switch
  assert.deepEqual(xr.parseCrossReferenceInstr('REF X \\h \\h').switches, ['h']);
});
test('parse RED: a non-cross-reference field, a REF without a target, a non-string -> null (never a half-typed field)', () => {
  for (const x of ['DATE \\@ "yyyy"', 'TOC \\o "1-3"', 'HYPERLINK "http://x"', 'REF', 'REF \\h', '', null, undefined, 42]) assert.equal(xr.parseCrossReferenceInstr(x), null, String(x));
  assert.equal(xr.parseCrossReferenceInstr('REFERENCE X'), null);   // a longer word is not REF
});
test('resultMeasured: a numbered type (\\r \\n \\w) and NOTEREF are NAMED not-measured; plain REF / PAGEREF / \\p are read', () => {
  const m = i => xr.resultMeasured(xr.parseCrossReferenceInstr(i));
  assert.equal(m('REF X \\h'), true); assert.equal(m('PAGEREF X \\h'), true); assert.equal(m('REF X \\p'), true);
  assert.equal(m('REF X \\r'), false); assert.equal(m('REF X \\N'), false); assert.equal(m('REF X \\w'), false); assert.equal(m('NOTEREF X'), false);
});

// ---- the stored side ----------------------------------------------------------------------------------------------------------------------------

test('stored: per field paragraph the instruction + cached result in order; a field-less paragraph and a TABLE paragraph are not listed', () => {
  const sp = xr.storedFieldParagraphsIn(STORED);
  assert.equal(sp.length, 7);
  assert.deepEqual(sp[0].fields.map(f => [f.instr.trim(), f.result]), [['REF T_PARA  \\h', 'target paragraph']]);
  assert.deepEqual(sp[3].fields.map(f => [f.instr.trim(), f.result]), [['REF T_PARA \\p', 'above'], ['PAGEREF T_PARA \\h', '1']]);   // two fields in ONE paragraph, in order
  const withTable = DOC(`<w:tbl><w:tr><w:tc>${P(txt('in table') + fld('REF X \\h', 'cell'))}</w:tc></w:tr></w:tbl>${P(txt('b') + fld('REF Y \\h', 'y'))}`);
  assert.equal(xr.storedFieldParagraphsIn(withTable).length, 1);
  const simple = DOC(`<w:p><w:r><w:t>a</w:t></w:r><w:fldSimple w:instr=" PAGEREF X \\h "><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>`);
  assert.deepEqual(xr.storedFieldParagraphsIn(simple)[0].fields, [{ instr: ' PAGEREF X \\h ', result: '3' }]);
});
test('bookmarkTargets: name -> { text, styleId } of the paragraph the bookmark opens in (a heading carries its style id); a deleted name is absent', () => {
  const t = xr.bookmarkTargetsIn(STORED);
  assert.deepEqual(t.get('T_PARA'), { text: 'target paragraph', styleId: null });
  assert.deepEqual(t.get('_Ref77'), { text: 'Heading One', styleId: 'Heading1' });
  assert.equal(t.has('GONE'), false);
});

// ---- the reconcile + attach ----------------------------------------------------------------------------------------------------------------------

const liveField = (instr) => ({ kind: 'complex', instr: ` ${instr} `, result: null });
const holder = (text, instrs) => ({ kind: 'paragraph', text, fields: instrs.map(liveField), locator: {} });
const LIVE = () => [
  { kind: 'paragraph', text: 'target paragraph', fields: [] },
  { kind: 'heading', text: 'Heading One', fields: [] },
  holder('HOST-a#target paragraph', ['REF T_PARA  \\h']),
  holder('HOST-b#2', ['PAGEREF _Ref77 \\h']),
  holder('HOST-c#Error', ['REF GONE \\h']),
  holder('HOST-d#', ['REF T_PARA \\p', 'PAGEREF T_PARA \\h']),
  holder('HOST-e#0', ['REF T_PARA \\r \\h']),
  holder('HOST-f#Error', ['NOTEREF NOTE_BM \\h']),
  holder('HOST-g#2026', ['DATE \\@ "yyyy"']),
  { kind: 'paragraph', text: 'plain paragraph', fields: [] },
];
const xrOf = (blocks, i, j = 0) => blocks[i].fields[j].crossReference;

test('attach: a reconciled read gives type / target / switches / the CACHED result / the resolution -- bookmark, hidden _Ref heading, two fields in one paragraph', () => {
  const r = xr.attachCrossReferences(LIVE(), STORED);
  assert.equal(r.reconciled, true); assert.equal(r.reason, null); assert.equal(r.count, 7);
  const a = xrOf(r.blocks, 2);
  assert.deepEqual({ type: a.type, target: a.target, switches: [...a.switches], result: a.result, state: a.resultState }, { type: 'REF', target: 'T_PARA', switches: ['h'], result: 'target paragraph', state: 'stored' });
  assert.deepEqual({ ...a.resolution }, { state: 'resolved', text: 'target paragraph', styleId: null, scope: 'document-body' });
  const b = xrOf(r.blocks, 3);
  assert.equal(b.type, 'PAGEREF'); assert.equal(b.result, '2'); assert.deepEqual({ ...b.resolution }, { state: 'resolved', text: 'Heading One', styleId: 'Heading1', scope: 'document-body' });
  assert.equal(xrOf(r.blocks, 5, 0).result, 'above'); assert.equal(xrOf(r.blocks, 5, 1).result, '1'); assert.deepEqual([...xrOf(r.blocks, 5, 0).switches], ['p']);
});
test('attach: a deleted target -> target-missing (the cached error text is the stored result); the other fields in the document are unaffected', () => {
  const r = xr.attachCrossReferences(LIVE(), STORED);
  const c = xrOf(r.blocks, 4);
  assert.deepEqual({ ...c.resolution }, { state: 'target-missing', scope: 'document-body' });
  assert.equal(c.result, 'Error! Reference source not found.');
});
test('attach: a numbered type and NOTEREF -> type / target / switches ARE read, the VALUE and the note target are NAMED not-measured (never a number, never target-missing)', () => {
  const r = xr.attachCrossReferences(LIVE(), STORED);
  const e = xrOf(r.blocks, 6); const f = xrOf(r.blocks, 7);
  assert.deepEqual({ type: e.type, switches: [...e.switches], result: e.result, state: e.resultState }, { type: 'REF', switches: ['r', 'h'], result: null, state: 'not-measured' });
  assert.equal(f.type, 'NOTEREF'); assert.equal(f.result, null); assert.equal(f.resultState, 'not-measured'); assert.equal(f.resolution.state, 'not-measured');
  assert.equal(e.resolution.state, 'resolved');   // the numbered REF's TARGET is still resolved
});
test('attach: a non-cross-reference field (DATE) and a field-less paragraph are returned UNCHANGED (same object)', () => {
  const live = LIVE(); const r = xr.attachCrossReferences(live, STORED);
  assert.equal(r.blocks[8], live[8]); assert.equal(r.blocks[0], live[0]); assert.equal(r.blocks[9], live[9]);
  assert.equal(r.blocks[8].fields[0].crossReference, undefined);
});
test('attach RED: the live document DIFFERS from the stored one (count / instruction) -> NOTHING is assigned, every result null with the named reason, type / target / switches still read', () => {
  const live = LIVE(); live.splice(2, 1);                                                  // one live field paragraph fewer
  const r = xr.attachCrossReferences(live, STORED);
  assert.equal(r.reconciled, false); assert.match(r.reason, /field-paragraph-count live=6 stored=7/);
  const x = r.blocks[2].fields[0].crossReference;
  assert.equal(x.type, 'PAGEREF'); assert.equal(x.target, '_Ref77'); assert.equal(x.result, null); assert.equal(x.resultState, 'unreconciled'); assert.match(x.resultReason, /field-paragraph-count/); assert.equal(x.resolution.state, 'unreconciled');
  const edited = LIVE(); edited[3] = holder('HOST-b#2', ['PAGEREF OTHER \\h']);          // a live instruction edited since the save
  const r2 = xr.attachCrossReferences(edited, STORED);
  assert.equal(r2.reconciled, false); assert.match(r2.reason, /instruction paragraph=1 field=0/); assert.equal(r2.blocks[3].fields[0].crossReference.result, null);
  const fewer = LIVE(); fewer[5] = holder('HOST-d#', ['REF T_PARA \\p']);               // a live field fewer in one paragraph
  assert.match(xr.attachCrossReferences(fewer, STORED).reason, /field-count paragraph=3 live=1 stored=2/);
});
test('attach RED: no stored document (null) -> unreconciled with the caller\'s reason (or a default); the instruction fields are still typed', () => {
  const r = xr.attachCrossReferences(LIVE(), null, 'stored-read-unavailable: denied');
  assert.equal(r.reconciled, false); assert.equal(r.reason, 'stored-read-unavailable: denied');
  assert.equal(xrOf(r.blocks, 2).result, null); assert.equal(xrOf(r.blocks, 2).type, 'REF');
  assert.equal(xr.attachCrossReferences(LIVE(), null).reason, 'stored-read-unavailable');
});
test('attach: a live field with an UNREADABLE instruction (a simple field, instr null) does not break the positional reconcile; list items are enriched', () => {
  const live = [{ kind: 'paragraph', text: 'p', fields: [{ kind: 'simple', instr: null, result: null }, liveField('REF T_PARA \\h')] }, { kind: 'list', ordered: false, items: [holder('li', [])] }];
  const stored = DOC(P(txt('p') + '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>' + fld('REF T_PARA \\h', 'target paragraph')) + P(bm(1, 'T_PARA', txt('target paragraph'))));
  const r = xr.attachCrossReferences(live, stored);
  assert.equal(r.reconciled, true); assert.equal(r.blocks[0].fields[1].crossReference.result, 'target paragraph'); assert.equal(r.blocks[0].fields[0].crossReference, undefined);
  const withList = [{ kind: 'list', ordered: false, items: [holder('li', ['REF T_PARA \\h'])] }];
  const r2 = xr.attachCrossReferences(withList, DOC(P(txt('li') + fld('REF T_PARA \\h', 'v')) + P(bm(1, 'T_PARA', txt('x')))));
  assert.equal(r2.blocks[0].items[0].fields[0].crossReference.result, 'v');
});

// ---- the readOnce wiring ------------------------------------------------------------------------------------------------------------------------

const paraRow = (text, fields) => ({ text, props: null, runs: [], nonRunChildren: 1, runsCoverText: false, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['fldChar', 'instrText'], fields });
function fakeDriver() {
  return { readLive: async () => ({ ok: true, payload: {
    html: '<p>target paragraph</p><p>HOST-a#target paragraph</p><p>plain</p>',
    paragraphs: [paraRow('target paragraph', []), paraRow('HOST-a#target paragraph', [{ kind: 'complex', instr: ' REF T_PARA  \\h ', result: null }]), paraRow('plain', [])],
    document: {},
  } }) };
}
const STORED_WIRE = DOC(P(bm(1, 'T_PARA', txt('target paragraph'))) + P(txt('HOST-a#') + fld('REF T_PARA  \\h', 'target paragraph')) + P(txt('plain')));
const v = (operation) => ({ operation, fileId: 'f1', args: {} });
const hostBlock = r => r.result.blocks.find(b => b.text.startsWith('HOST-a#'));

test('readOnce/read_text: a stored package -> the field carries crossReference with the cached result + resolution; crossReferenceRead names the source and says reconciled', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: minimalStoredZip([{ name: 'word/document.xml', data: Buffer.from(STORED_WIRE, 'utf8') }]) }) };
  const r = await readOnce(FORMATS.docx, fakeDriver(), v('read_text'), 'docx', src);
  assert.equal(r.ok, true);
  const x = hostBlock(r).fields[0].crossReference;
  assert.equal(x.type, 'REF'); assert.equal(x.target, 'T_PARA'); assert.equal(x.result, 'target paragraph'); assert.equal(x.resolution.state, 'resolved');
  assert.deepEqual({ ...r.result.crossReferenceRead }, { source: 'stored-package', scope: 'document-body', reconciled: true, reason: null, count: 1 });
});
test('readOnce/read_text: no package source / ok:false / a throw / a zip without document.xml -> the read still succeeds, every result null, the reason NAMED; type / target still read', async () => {
  const cases = [
    [null, /stored-read-unavailable: no broker package source configured/],
    [{ readPackage: async () => ({ ok: false, detail: 'denied' }) }, /stored-read-unavailable: denied/],
    [{ readPackage: async () => { throw new Error('broker down'); } }, /stored-read-unavailable: broker threw: broker down/],
    [{ readPackage: async () => ({ ok: true, bytes: minimalStoredZip([{ name: 'docProps/core.xml', data: Buffer.from('<x/>') }]) }) }, /stored-read-unavailable: word\/document\.xml missing/],
  ];
  for (const [src, want] of cases) {
    const r = await readOnce(FORMATS.docx, fakeDriver(), v('read_text'), 'docx', src);
    assert.equal(r.ok, true);
    const x = hostBlock(r).fields[0].crossReference;
    assert.equal(x.result, null); assert.equal(x.type, 'REF'); assert.equal(x.resultState, 'unreconciled');
    assert.equal(r.result.crossReferenceRead.reconciled, false); assert.match(r.result.crossReferenceRead.reason, want);
  }
});
test('readOnce/read_text: a stored document that DIFFERS from the live one (an extra field paragraph) -> unreconciled, result null (never the stored value)', async () => {
  const stale = DOC(P(bm(1, 'T_PARA', txt('target paragraph'))) + P(txt('HOST-a#') + fld('REF T_PARA \\h', 'target paragraph')) + P(txt('HOST-z#') + fld('REF T_PARA \\h', 'extra')));
  const src = { readPackage: async () => ({ ok: true, bytes: minimalStoredZip([{ name: 'word/document.xml', data: Buffer.from(stale, 'utf8') }]) }) };
  const r = await readOnce(FORMATS.docx, fakeDriver(), v('read_text'), 'docx', src);
  assert.equal(hostBlock(r).fields[0].crossReference.result, null);
  assert.match(r.result.crossReferenceRead.reason, /field-paragraph-count live=1 stored=2/);
});
test('readOnce: another operation (read_formatting) never fetches the package for cross-references', async () => {
  let called = 0;
  const src = { readPackage: async () => { called += 1; return { ok: true, bytes: minimalStoredZip([{ name: 'word/document.xml', data: Buffer.from(STORED_WIRE, 'utf8') }]) }; } };
  const r = await readOnce(FORMATS.docx, fakeDriver(), v('read_text'), 'docx', src);
  assert.equal(called, 1); assert.equal(r.ok, true);
});
