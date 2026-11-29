'use strict';

/**
 * GH #466 U1-G8 retry, CORE-FREE: a rowFlags-ONLY set_table_dimensions step whose requested w:cantSplit values the BEFORE package already STORES is marked (internal storedRowFlagsHold) by the write tool and
 * classified SATISFIED by the family BEFORE any dispatch -- the existing SATISFIED path (no write, no save barrier). Every doubt leaves the step untouched (the ordinary APPLY path). A caller can never send the marker.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const td = require('../../src/adapters/docx/families/table-dimensions.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const ANCHOR = 'A0';
const tcell = text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const trow = (cells, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const tbl = rows => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const T0 = (r0 = '', r1 = '') => tbl([trow([tcell('A0'), tcell('A1')], r0), trow([tcell('A2'), tcell('A3')], r1)]);
const docOf = (...tables) => `<w:document><w:body>${tables.join('<w:p><w:r><w:t>between</w:t></w:r></w:p>')}</w:body></w:document>`;
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const CS = '<w:cantSplit/>';
const step = (rowFlags, extra = {}) => ({ intent: 'set_table_dimensions', table: { tableCell: { text: ANCHOR } }, rowFlags, ...extra });
const task = (...steps) => ({ id: 't', steps });
const hold = (t, bytes) => D.resolveStoredRowFlagsSteps(t, bytes);

test('resolve: every requested row already stored -> the step is marked; the marked step plans with storedHolds', () => {
  const t = task(step([{ row: 0, cantSplit: true }, { row: 1, cantSplit: false }]));
  const out = hold(t, pkg(docOf(T0(CS, ''))));
  assert.notEqual(out, t); assert.equal(out.steps[0].storedRowFlagsHold, true);
  assert.equal(td.plan(out.steps[0], 0).operation.storedHolds, true);
  assert.equal('storedHolds' in td.plan(t.steps[0], 0).operation, false, 'NEG: an unmarked step carries nothing');
});
test('resolve NEG: any difference / any doubt leaves the SAME task object (the ordinary APPLY path)', () => {
  const same = (t, bytes, why) => assert.equal(hold(t, bytes), t, why);
  same(task(step([{ row: 0, cantSplit: true }])), pkg(docOf(T0('', ''))), 'stored false, request true');
  same(task(step([{ row: 0, cantSplit: false }])), pkg(docOf(T0(CS, ''))), 'stored true, request false');
  same(task(step([{ row: 0, cantSplit: true }, { row: 1, cantSplit: true }])), pkg(docOf(T0(CS, ''))), 'one of two rows differs');
  same(task(step([{ row: 5, cantSplit: false }])), pkg(docOf(T0())), 'row out of range');
  same(task(step([{ row: 0, cantSplit: true }])), null, 'no before-package');
  same(task(step([{ row: 0, cantSplit: true }])), Buffer.from('not a zip'), 'unreadable package');
  same(task(step([{ row: 0, cantSplit: true }])), pkg('<w:document><w:body/></w:document>'), 'table not found');
  same(task(step([{ row: 0, cantSplit: true }])), pkg(docOf(T0(CS, ''), T0(CS, ''))), 'the anchor text is in TWO tables: ambiguous, never a guess');
  same(task(step([{ row: 0, cantSplit: true }], { layout: 'fixed' })), pkg(docOf(T0(CS, ''))), 'a MIXED step has a live write to do');
  same(task({ id: 't', steps: [{ intent: 'format_text', text: 'x' }] }), pkg(docOf(T0(CS, ''))), 'another intent');
});
test('only the step that holds is marked in a multi-step task', () => {
  const t = task(step([{ row: 0, cantSplit: true }]), step([{ row: 1, cantSplit: true }]));
  const out = hold(t, pkg(docOf(T0(CS, ''))));
  assert.deepEqual(out.steps.map(s => s.storedRowFlagsHold === true), [true, false]);
});

test('the marker is INTERNAL: a caller\'s request carrying it is refused before any dispatch; plan() accepts it only as true beside rowFlags', () => {
  const v = D.validateDocxWriteRequest({ fileId: '1', task: task(step([{ row: 0, cantSplit: true }], { storedRowFlagsHold: true })) });
  assert.equal(v.ok, false, JSON.stringify(v).slice(0, 200));
  assert.equal(td.plan(step([{ row: 0, cantSplit: true }], { storedRowFlagsHold: false }), 0).ok, false);
  assert.equal(td.plan({ intent: 'set_table_dimensions', table: { tableCell: { text: ANCHOR } }, layout: 'fixed', storedRowFlagsHold: true }, 0).ok, false);
});

const cellD = w => ({ width: { type: 'dxa', w } });
const dims = () => ({ rows: [{ height: null, cells: [1134, 1134, 1134].map(cellD) }, { height: null, cells: [1134, 1134, 1134].map(cellD) }], layout: null, grid: [1134, 1134, 1134] });
function obsOf(gate) {
  const cell = text => ({ text, paragraphs: 1, simple: true, format: {} });
  const rows = [[cell(ANCHOR), cell('A1')], [cell('A2'), cell('A3')]];
  const html = `<table><tr><td>${ANCHOR}</td><td>A1</td></tr><tr><td>A2</td><td>A3</td></tr></table>`;
  return { primary: normalizeInventory({ html, document: { tables: [{ rows, gridCalc: null, format: {}, dimensions: dims() }], tableStyles: [] }, ...(gate || {}) }) };
}
const GATE = { runtime: { internalGate: { tableRowCantSplitWriteBridge: true } } };
test('classify: storedHolds + a rowFlags-only op -> SATISFIED (stored proof); unmarked -> APPLY; the runtime gate is STILL checked first (unchanged refusal); a mixed op never SATISFIED', () => {
  const marked = td.plan(step([{ row: 0, cantSplit: true }], { storedRowFlagsHold: true }), 0).operation;
  const plain = td.plan(step([{ row: 0, cantSplit: true }]), 0).operation;
  const s = td.classify(obsOf(GATE).primary, marked);
  assert.equal(s.state, 'SATISFIED'); assert.equal(s.evidence.proof, 'stored-before-package-holds-every-requested-rowFlag');
  assert.equal(td.classify(obsOf(GATE).primary, plain).state, 'APPLY');
  assert.deepEqual([td.classify(obsOf(null).primary, marked).state, td.classify(obsOf(null).primary, marked).evidence.reason], ['FAIL_CLOSED', td.ROW_CANTSPLIT_GATE_REASON]);
  const mixed = td.plan(step([{ row: 0, cantSplit: true }], { layout: 'fixed', storedRowFlagsHold: true }), 0).operation;
  assert.notEqual(td.classify(obsOf(GATE).primary, mixed).state, 'SATISFIED');
});
