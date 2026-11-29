'use strict';

/**
 * GH #466 U1-G3 N2: the chart target chain walk is mirrored on the SAVED before-package, so an unresolvable set_chart_position target is a named PRE_DISPATCH refusal -- no editor session, so nothing to save and the
 * file stays byte-identical (LIVE: OPERATION_FAILED 'chart-position-drawing-chain-broken' came from INSIDE the session, whose close then saved something). The mirror refuses only a DEFINITE failure; every doubt falls through to the live walk.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const X = require('../../src/adapters/docx/chart-chain-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const P = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const CHART = '<w:drawing><wp:inline><wp:extent cx="5400000" cy="3000000"/><a:graphic><a:graphicData><c:chart r:id="rId9"/></a:graphicData></a:graphic></wp:inline></w:drawing>';
const PC = (n = 1) => `<w:p><w:r>${CHART.repeat(n)}</w:r></w:p>`;
const IMG = '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const doc = (...els) => `<w:document><w:body>${els.join('')}<w:sectPr><w:pgSz w:w="11906"/></w:sectPr></w:body></w:document>`;
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });

test('chain: the anchor paragraph then ONE empty paragraph holding exactly one chart resolves; ordinal 2 walks two such slots', () => {
  assert.deepEqual(X.storedChartChain(doc(P('A'), PC()), 'A', 1), { ok: true, index: 1 });
  assert.deepEqual(X.storedChartChain(doc(P('x'), P('A'), PC(), PC(), P('end')), 'A', 2), { ok: true, index: 3 });
  assert.deepEqual(X.storedChartChain(doc(P('A'), '<w:bookmarkStart w:id="0" w:name="b"/>', PC(), '<w:bookmarkEnd w:id="0"/>'), 'A', 1), { ok: true, index: 1 }, 'body-level bookmark markers are not elements');
});
test('chain NEG: every definite failure is NAMED (the live walk\'s own failure modes)', () => {
  const why = (xml, a, o = 1) => X.storedChartChain(xml, a, o).reason;
  assert.equal(why(doc(P('B'), PC()), 'A'), 'anchor-paragraph-not-found');
  assert.equal(why(doc(P('A'), P('A'), PC()), 'A'), 'anchor-paragraph-ambiguous');
  assert.equal(why(doc(P('A')), 'A'), 'slot-1-missing');
  assert.equal(why(doc(P('A'), P('text'), PC()), 'A'), 'slot-1-not-empty');
  assert.equal(why(doc(P('A'), P('')), 'A'), 'slot-1-chart-count-0');
  assert.equal(why(doc(P('A'), PC(2)), 'A'), 'slot-1-chart-count-2');
  assert.equal(why(doc(P('A'), IMG), 'A'), 'slot-1-chart-count-0', 'a picture is not a chart');
  assert.equal(why(doc(P('A'), '<w:tbl><w:tr><w:tc>' + P('c') + '</w:tc></w:tr></w:tbl>'), 'A'), 'slot-1-not-a-paragraph');
  assert.equal(why(doc(P('A'), PC(), P('gap'), PC()), 'A', 2), 'slot-2-not-empty');
  assert.equal(why(doc(P('x'), P('A')), 'A'), 'slot-1-missing');
});
test('chain: a table / sdt is ONE body element (its inner paragraphs are not body elements); an unreadable body is { ok: null }, never a verdict', () => {
  const tbl = '<w:tbl><w:tr><w:tc>' + P('A') + '</w:tc></w:tr></w:tbl>';
  assert.equal(X.storedChartChain(doc(tbl, PC()), 'A', 1).reason, 'anchor-paragraph-not-found', 'a paragraph inside a table cell is not a top-level anchor');
  assert.deepEqual(X.storedBodyElements(doc(P('a'), tbl, '<w:sdt><w:sdtContent>' + P('s') + '</w:sdtContent></w:sdt>')).map(e => e.kind), ['p', 'tbl', 'sdt']);
  assert.deepEqual(X.storedChartChain('<w:document>no body</w:document>', 'A', 1), { ok: null });
  assert.deepEqual(X.storedChartChain('<w:document><w:body><w:p></w:body></w:document>', 'A', 1), { ok: null });
});

const step = (afterParagraph, extra = {}) => ({ intent: 'set_chart_position', selector: { afterParagraph }, horizontal: { relativeTo: 'margin', offsetEmu: 457200 }, ...extra });
const task = (...steps) => ({ id: 't', steps });
test('check: an unresolvable target -> { stepIndex, reason }; a resolvable one, an unreadable package or a mixed-intent task -> null (the live walk decides)', () => {
  const bytes = pkg(doc(P('witness'), P('A'), PC()));
  assert.equal(D.checkStoredChartPositionTargets(task(step('A')), bytes), null, 'POS: resolves');
  const r = D.checkStoredChartPositionTargets(task(step('witness')), bytes); assert.equal(r.stepIndex, 0); assert.match(r.reason, /chart-position-target-unresolved-in-saved-package \(slot-1-not-empty\)/);
  assert.match(D.checkStoredChartPositionTargets(task(step('A'), step('nope')), bytes).reason, /anchor-paragraph-not-found/);
  assert.equal(D.checkStoredChartPositionTargets(task(step('witness')), null), null);
  assert.equal(D.checkStoredChartPositionTargets(task(step('witness')), Buffer.from('not a zip')), null);
  assert.equal(D.checkStoredChartPositionTargets(task({ intent: 'insert_chart', selector: { afterParagraph: 'x' } }, step('witness')), bytes), null, 'another step might create the chart first');
  assert.equal(D.checkStoredChartPositionTargets(task({ ...step('witness'), wrap: 'tight' }), bytes), null, 'an unplannable step is the planner\'s refusal, not this one');
});

test('END TO END through the REAL write tool: an unresolvable chart target is refused PRE_DISPATCH -- the driver factory is NEVER called (no session), the package was read once', async () => {
  let created = 0; let reads = 0; const bytes = pkg(doc(P('witness'), P('A'), PC()));
  const tool = D.createDocxWriteTool({ configSource: { kind: 'BROKER' }, loadPlaywright: () => ({ ok: true }), createDriver: () => { created += 1; throw new Error('must not be reached'); }, corePropertiesSource: { readPackage: async () => { reads += 1; return { ok: true, bytes }; } } });
  const out = await tool.handler({ fileId: '42', task: task(step('witness')) });
  assert.equal(out.ok, false); assert.equal(out.stage, 'PRE_DISPATCH'); assert.equal(out.dispatched, false); assert.equal(out.stepIndex, 0); assert.match(out.reason, /chart-position-target-unresolved-in-saved-package/);
  assert.equal(created, 0, 'no session, no driver'); assert.equal(reads, 1);
  const ok = await tool.handler({ fileId: '42', task: task(step('A')) }).catch(e => ({ threw: e.message }));
  assert.equal(created, 1, 'POS: a resolvable target goes on to the (live) path and reaches the driver factory');
  assert.ok(ok);
});
