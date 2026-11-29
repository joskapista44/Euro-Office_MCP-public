'use strict';

/**
 * R2 regression guard for SWALLOWED programming errors. readOnce, the DOCX stored-package step and several projections
 * turn an exception into a named result (READ_FAILED, or an additive 'UNOBSERVABLE:...: <message>' gap) -- that is the
 * contract, and it stays. The cost of that contract: a programming error (a dropped import -> ReferenceError, a wrong
 * destructuring -> TypeError) surfaces as a plausible gap string instead of a crash, exactly how the R2b defect hid.
 *
 * This guard runs EVERY accepted operation of both formats through the real READ handler, against every stored-package
 * shape (none / broker throws / refused / no detail / not a zip / no document.xml / a rich package), and asserts that no
 * result, gap or refusal anywhere carries the text of a JavaScript programming error. It does not change the error
 * semantics; it makes a swallowed programming error a test failure.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const rt = require('../../src/server/read-tools.cjs');
const { createStore: docxStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { createStore: xlsxStore, createFakeXlsxDriver } = require('../fakes/fake-xlsx-driver.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

const FILE = '1302148';
const BROKER = { kind: 'BROKER' };
// the messages V8 gives the programming errors a try/catch could turn into a value
const PROGRAMMING_ERROR = /\b(?:is not defined|is not a function|is not iterable|is not a constructor|Cannot read propert(?:y|ies) of|Cannot destructure|Cannot access '[^']+' before initialization|Assignment to constant variable|Maximum call stack size exceeded)\b/;

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const sect = (pg, h, f) => `<w:sectPr>${pg}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="${h}" w:footer="${f}" w:gutter="0"/></w:sectPr>`;
const DOC_XML = `<w:document ${W}><w:body><w:p><w:r><w:t>Heading</w:t></w:r></w:p><w:p><w:r><w:t>Chapter one end</w:t><w:br w:type="page"/></w:r><w:pPr>${sect('<w:pgNumType w:start="7" w:fmt="upperRoman"/>', 360, 540)}</w:pPr></w:p>`
  + `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>c1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
  + `<w:p><w:commentRangeStart w:id="0"/><w:r><w:rPr><w:noProof/></w:rPr><w:t>Body first.</w:t></w:r><w:commentRangeEnd w:id="0"/></w:p>${sect('<w:pgNumType w:start="23" w:fmt="decimal"/>', 720, 720)}</w:body></w:document>`;
const RICH = new Map([['word/document.xml', Buffer.from(DOC_XML)],
  ['word/styles.xml', Buffer.from(`<w:styles ${W}><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style></w:styles>`)],
  ['word/comments.xml', Buffer.from(`<w:comments ${W}><w:comment w:id="0" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>`)],
  ['word/settings.xml', Buffer.from(`<w:settings ${W}/>`)],
  ['docProps/core.xml', Buffer.from('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></cp:coreProperties>')]]);
const SOURCES = {
  none: null,
  throws: { readPackage: async () => { throw new Error('broker down'); } },
  refused: { readPackage: async () => ({ ok: false, detail: 'broker ACCESS_DENIED' }) },
  noDetail: { readPackage: async () => ({ ok: false }) },
  notAZip: { readPackage: async () => ({ ok: true, bytes: Buffer.from('PK-not-a-zip') }) },
  noDocumentXml: { readPackage: async () => ({ ok: true, bytes: writeZipEntries(new Map([...RICH].filter(([k]) => k !== 'word/document.xml'))) }) },
  rich: { readPackage: async () => ({ ok: true, bytes: writeZipEntries(RICH) }) },
};
const SEC = { pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, columnsCount: 1, columnsSpaces: [], startPageNumber: 1 };
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const accepted = format => Object.entries(rt.OPERATIONS[format]).filter(([, o]) => o.status === rt.STATUS.ACCEPTED).map(([k]) => k);
const clean = (label, r) => {
  const text = JSON.stringify(r);
  const m = PROGRAMMING_ERROR.exec(text);
  assert.equal(m, null, `${label}: a swallowed programming error surfaced in the result: ...${m ? text.slice(Math.max(0, m.index - 160), m.index + 80) : ''}...`);
};

test('docx_read: no accepted operation, under any stored-package shape, returns a swallowed programming error as a value', async () => {
  const ops = accepted('docx');
  assert.ok(ops.length >= 15);
  let runs = 0;
  for (const [srcName, src] of Object.entries(SOURCES)) {
    for (const op of ops) {
      for (const extra of op === 'read_shapes' ? [{}, { renderOverflow: true }] : op === 'read_styles' ? [{}, { names: ['Normal'] }] : [{}]) {
        const store = docxStore([{ text: 'Heading', level: 1, props: { ...PLAIN } }, { text: 'Chapter one end', props: { ...PLAIN } }, { text: 'Body first.', props: { ...PLAIN } }], { doc: { sections: [{ ...SEC }, { ...SEC }] } });
        const tool = rt.createReadTool('docx', { configSource: BROKER, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, {}), corePropertiesSource: src });
        const r = await tool.handler({ fileId: FILE, operation: op, ...extra });
        clean(`${srcName} ${op} ${JSON.stringify(extra)}`, r);
        runs += 1;
      }
    }
  }
  assert.ok(runs > 100, `expected the whole operation x package matrix, ran ${runs}`);
});

test('docx readOnce with a LIVE comment row (the read_comments / read_formatting stored joins actually run): no programming error under any package shape', async () => {
  const rows = [{ id: '1', text: 'a remark', author: 'Jane', userId: 'u1', timeUtc: 5, quote: 'anchored', solved: false, replies: [] }];
  const driver = { readLive: async () => ({ ok: true, payload: { html: '<p>anchored text</p>', paragraphs: [], document: { comments: rows } } }) };
  for (const [srcName, src] of Object.entries(SOURCES)) {
    for (const op of ['read_comments', 'read_formatting', 'read_text', 'read_tracked_changes']) clean(`${srcName} ${op}`, await rt.readOnce(rt.FORMATS.docx, driver, { fileId: FILE, operation: op, args: {} }, 'docx', src));
  }
});

test('xlsx_read: no accepted operation returns a swallowed programming error as a value', async () => {
  const ARGS = { read_runs: { sheet: 'S', cell: 'A1' }, read_protection: { sheet: 'S' } };
  for (const op of accepted('xlsx')) {
    const spec = rt.OPERATIONS.xlsx[op];
    const args = ARGS[op] || Object.fromEntries(Object.keys(spec.args).filter(k => !(spec.optional || []).includes(k)).map(k => [k, k === 'sheet' ? 'S' : k === 'range' ? 'A1:B2' : k === 'cell' ? 'A1' : true]));
    const store = xlsxStore([{ name: 'S', cells: { A1: { v: '1', count: 1 }, B2: { f: '=A1', v: '1', count: 1 } }, merges: [] }]);
    const tool = rt.createReadTool('xlsx', { configSource: BROKER, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeXlsxDriver(store, {}) });
    clean(`${op} ${JSON.stringify(args)}`, await tool.handler({ fileId: FILE, operation: op, ...args }));
  }
});
