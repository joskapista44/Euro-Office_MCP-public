'use strict';

/**
 * GH #441 U6 (offline): set_textbox_text paragraph items grow a LIST (`list: { type, level? }`), a HYPERLINK (`link: { href, text? }`) and a TABLE item (`{ table: { rows } }`) -- plan / classify / verify /
 * the callCommand body on scripted box stand-ins / schema / the live row. What the real editor stores is MEASURED by the GH #441 U5 probe (list -> w:numPr + defined numId, table -> one w:tbl, link ->
 * w:hyperlink + external rel) and proven by the release-acceptance harness (test/live/docx-gh441-u6-*); here only the CALL SEQUENCE and every named refusal are proven.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

const ANCHOR = 'GH441U6 anchor';
const MM = 36000;
const URL1 = 'https://docs.invalid/guide';
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };
const step = paragraphs => ({ intent: 'set_textbox_text', selector: { afterParagraph: ANCHOR }, paragraphs });
const planOf = paragraphs => { const p = se.plan(step(paragraphs), 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const refused = paragraphs => { const p = se.plan(step(paragraphs), 0); assert.equal(p.ok, false, JSON.stringify(paragraphs).slice(0, 100)); return p.detail; };
const TABLE = { table: { rows: [['a', 'b'], ['c', 'd']] } };

// ---- plan -------------------------------------------------------------------------------------

test('plan: list { type, level? }, link { href, text? } and a table item are accepted and frozen; bullet / numbered only; level 0..8', () => {
  const op = planOf([{ text: 'one', list: { type: 'bullet' } }, { text: 'two', list: { type: 'numbered', level: 2 }, bold: true }, { text: 'see the guide here', link: { href: URL1, text: 'guide' } }, { text: 'whole', link: { href: 'mailto:a@b.invalid' } }, TABLE, { text: 'end' }]);
  assert.deepEqual(op.paragraphs[0], { text: 'one', list: { type: 'bullet' } });
  assert.deepEqual(op.paragraphs[1].list, { type: 'numbered', level: 2 });
  assert.deepEqual(op.paragraphs[2].link, { href: URL1, text: 'guide' });
  assert.deepEqual(op.paragraphs[4], TABLE);
  assert.equal(Object.isFrozen(op.paragraphs[0].list) && Object.isFrozen(op.paragraphs[2].link) && Object.isFrozen(op.paragraphs[4].table.rows[0]), true);
  planOf([{ text: 'x', list: { type: 'bullet', level: 0 } }]); planOf([{ text: 'x', list: { type: 'bullet', level: 8 } }]);
});

test('plan: RED -- an unknown list type, a bad level, an extra list / link key, a `url` key, a non-http(s)/mailto scheme, a link text that is absent or repeated are each refused BY NAME', () => {
  assert.match(refused([{ text: 'x', list: { type: 'roman' } }]), /list\.type must be one of bullet \| numbered/);
  refused([{ text: 'x', list: { type: 'bullet', level: 9 } }]); refused([{ text: 'x', list: { type: 'bullet', level: -1 } }]); refused([{ text: 'x', list: { type: 'bullet', level: 1.5 } }]);
  refused([{ text: 'x', list: {} }]); refused([{ text: 'x', list: 'bullet' }]); refused([{ text: 'x', list: { type: 'bullet', start: 3 } }]);
  assert.match(refused([{ text: 'x', link: { url: URL1 } }]), /link must be \{ href, text\? \}/);
  for (const bad of ['javascript:alert(1)', 'file:///etc/passwd', 'data:text/html,x', 'ftp://h.invalid/x', '//h.invalid/x', 'docs.invalid/x', 'https://', 'https://a b.invalid/x', `${URL1}\u0001`]) assert.match(refused([{ text: 'x', link: { href: bad } }]), /link\.href must be an absolute http/, bad);
  assert.match(refused([{ text: 'x', link: { href: `https://docs.invalid/${'a'.repeat(2048)}` } }]), /link\.href/);
  assert.match(refused([{ text: 'one two', link: { href: URL1, text: 'three' } }]), /exactly once/);
  assert.match(refused([{ text: 'go go', link: { href: URL1, text: 'go' } }]), /exactly once/);
  refused([{ text: 'x', link: { href: URL1, text: '' } }]); refused([{ text: 'x', link: { href: URL1, text: 'x\ny' } }]);
});

test('plan: RED -- a table: empty / ragged / too big / a multi-line or over-long cell / extra keys / wrong shape, and never the first or the last item', () => {
  const t = rows => [{ text: 'a' }, { table: { rows } }, { text: 'b' }];
  assert.match(refused(t([])), /empty table is refused/);
  refused(t([[]])); refused(t([['a'], ['b', 'c']])); refused(t([['a', 'b'], ['c']])); refused(t([['a', 1]])); refused(t('rows')); refused(t([['a\nb']])); refused(t([['x'.repeat(201)]]));
  refused(t(Array.from({ length: 21 }, () => ['x']))); refused(t([Array.from({ length: 9 }, () => 'x')]));
  planOf(t(Array.from({ length: 20 }, () => Array.from({ length: 8 }, () => 'x'.repeat(200))))); planOf(t([['', '']]));
  refused([{ text: 'a' }, { table: { rows: [['x']], header: true } }, { text: 'b' }]);
  refused([{ text: 'a' }, { table: { rows: [['x']] }, text: 'also text' }, { text: 'b' }]);
  assert.match(refused([TABLE, { text: 'b' }]), /paragraphs\[0\] must be a text paragraph/);
  assert.match(refused([{ text: 'a' }, TABLE]), /LAST item must be a text paragraph/);
  assert.match(refused([TABLE]), /paragraphs\[0\] must be a text paragraph/);
  assert.match(refused([{ text: 'a' }, TABLE, TABLE, { text: 'b' }]), /must be followed by a text paragraph/);
  planOf([{ text: 'a' }, TABLE, { text: 'b' }, TABLE, { text: 'c' }]);
});

test('plan: the U4 forms are unchanged (a text-only item list, an unknown key, a colour key still refused)', () => {
  assert.deepEqual(planOf([{ text: 'a' }, { text: 'b', bold: true }]).paragraphs, [{ text: 'a' }, { text: 'b', bold: true }]);
  refused([{ text: 'x', color: 'red' }]); refused([{}]); refused(['plain']);
});

// ---- classify / verify ------------------------------------------------------------------------

const shapeRow = (over = {}) => ({ index: 0, text: 'a', cx: 60 * MM, cy: 25 * MM, paragraph: '', previous: ANCHOR, preset: 'rect', fill: null, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, lIns: 36000, tIns: 72000, rIns: 108000, bIns: 144000, bodyAnchor: 'b', paragraphTexts: ['a'], ...over });
const obs = shapes => ({ primary: normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } }) });

test('classify: a list / link / table request is NEVER SATISFIED from the text read (the structure is not on it), even when every text already matches; a text-only request still is', () => {
  const at = texts => obs([shapeRow({ paragraphTexts: texts })]).primary;
  assert.equal(se.classify(at(['a', 'b']), planOf([{ text: 'a' }, { text: 'b' }])).state, 'SATISFIED');
  assert.equal(se.classify(at(['a', 'b']), planOf([{ text: 'a', list: { type: 'bullet' } }, { text: 'b' }])).state, 'APPLY');
  assert.equal(se.classify(at(['a', 'b']), planOf([{ text: 'a', link: { href: URL1 } }, { text: 'b' }])).state, 'APPLY');
  assert.equal(se.classify(at(['a', null, 'b']), planOf([{ text: 'a' }, TABLE, { text: 'b' }])).state, 'APPLY', 'the null of the table index equals the null of the request -- still not proof of the cells');
});

test('classify / verify: a box that already holds a table reads as a list with a null at the table index -- readable, not a gap; the verify compares it with the request', () => {
  const op = planOf([{ text: 'a' }, TABLE, { text: 'b' }]);
  const rowWithTable = shapeRow({ paragraphTexts: ['a', null, 'b'] });
  const textOnly = se.classify(obs([rowWithTable]).primary, planOf([{ text: 'z' }]));
  assert.deepEqual([textOnly.state, textOnly.evidence.reason], ['FAIL_CLOSED', 'shape-edit-textbox-has-non-paragraph-content'], 'a text-only request over a table box is refused BY NAME before any dispatch');
  assert.equal(se.classify(obs([rowWithTable]).primary, planOf([{ text: 'a' }, TABLE, { text: 'b' }])).state, 'APPLY', 'a request that carries a table re-applies over it');
  const before = obs([shapeRow({ paragraphTexts: ['old'] })]);
  assert.equal(se.verifyPrimitive(op, before, obs([rowWithTable])).ok, true);
  assert.equal(se.verifyPrimitive(op, before, obs([shapeRow({ paragraphTexts: ['a', 'b'] })])).ok, false, 'the table is missing on the fresh read');
  assert.equal(se.verifyPrimitive(op, before, obs([shapeRow({ paragraphTexts: ['a', 'x', 'b'] })])).ok, false, 'a paragraph where the table should be');
});

test('wholeTaskChecks: the list / link / table request NAMES the structure as not proven in session; a bold-only request names only the formatting', () => {
  const ok = texts => obs([shapeRow({ text: 'a', paragraphTexts: texts })]);
  const s = se.wholeTaskChecks(planOf([{ text: 'a', list: { type: 'bullet' } }]), ok(['a']))[0];
  assert.equal(s.ok, true); assert.deepEqual(s.notProven, ['paragraph-structure-not-read-back-in-session']);
  const both = se.wholeTaskChecks(planOf([{ text: 'a', bold: true, link: { href: URL1 } }]), ok(['a']))[0];
  assert.deepEqual(both.notProven, ['paragraph-formatting-not-read-back-in-session', 'paragraph-structure-not-read-back-in-session']);
  assert.deepEqual(se.wholeTaskChecks(planOf([{ text: 'a', bold: true }]), ok(['a']))[0].notProven, ['paragraph-formatting-not-read-back-in-session']);
  assert.equal(se.wholeTaskChecks(planOf([{ text: 'a' }]), ok(['a']))[0].notProven, undefined);
  const t = se.wholeTaskChecks(planOf([{ text: 'a' }, TABLE, { text: 'b' }]), ok(['a', null, 'b']))[0];
  assert.equal(t.ok, true); assert.ok(t.notProven.includes('paragraph-structure-not-read-back-in-session'));
});

// ---- the callCommand body ---------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const hostPara = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });

/** a scripted text box: real paragraph / table lists, every call logged with the element's CURRENT index, so the order of the calls is what is asserted */
function boxOf(log, { texts = ['old one', 'old two'], existing = [], autoParaAfterTable = false, autoParaOnTableLast = false, pushFalse = false, addElementFalse = false, applyNothing = false, noNumbering = false, hits = null, noCreateTable = false, levelTp = null, borderSetters = true, borderFalse = false } = {}) {
  const els = [];
  const idx = o => els.indexOf(o);
  const mkPara = t => {
    const o = { kind: 'paragraph', t, name: 'new' };
    o.GetClassType = () => 'paragraph'; o.GetText = () => `${o.t}\r\n`;
    o.RemoveAllElements = () => { if (!applyNothing) o.t = ''; return true; };
    o.AddText = x => { if (!applyNothing) o.t += x; return true; };
    o.AddElement = r => { if (!applyNothing) o.t += r.t; return true; };
    o.SetBold = b => { log.push(`SetBold(${idx(o)},${b})`); return true; };
    o.SetNumbering = l => { log.push(`SetNumbering(${idx(o)},${l})`); return true; };
    o.AddHyperlink = (u, tip) => { log.push(`AddHyperlink(${idx(o)},${u},${tip})`); return true; };
    o.Search = x => { const n = hits !== null ? hits : o.t.split(x).length - 1; return Array.from({ length: n }, (_v, i) => ({ AddHyperlink: (u, tip) => { log.push(`range.AddHyperlink(${idx(o)},${x},${u},${tip})`); return true; }, i })); };
    return o;
  };
  const mkTable = (cols, rows) => {
    const t = { kind: 'table', cols, rows, cells: Array.from({ length: rows }, () => Array.from({ length: cols }, () => mkPara(''))) };
    t.GetClassType = () => 'table'; t.GetRowsCount = () => rows;
    t.GetRow = r => ({ GetCell: c => ({ GetContent: () => ({ GetElement: () => t.cells[r][c] }) }) });
    if (borderSetters) for (const nm of ['SetTableBorderTop', 'SetTableBorderBottom', 'SetTableBorderLeft', 'SetTableBorderRight', 'SetTableBorderInsideH', 'SetTableBorderInsideV']) t[nm] = (...a) => { log.push(`${nm}(${a.join(',')})`); return !borderFalse; };
    return t;
  };
  for (const [i, x] of texts.entries()) els.push(existing[i] === 'table' ? Object.assign(mkTable(1, 1), { cells: [[mkPara('cell')]] }) : mkPara(x));
  const content = {
    GetElementsCount: () => els.length, GetElement: i => els[i],
    RemoveElement: i => { log.push(`RemoveElement(${i})`); if (!applyNothing) { els.splice(i, 1); if (autoParaOnTableLast && els.length && els[els.length - 1].kind === 'table') els.push(mkPara('')); } return true; },
    Push: p => { log.push(`Push(${p.kind === 'table' ? `table ${p.cols}x${p.rows}` : p.t})`); if (pushFalse) return false; if (!applyNothing) { els.push(p); if (autoParaAfterTable && p.kind === 'table') els.push(mkPara('')); } return true; },
    AddElement: (i, p) => { log.push(`AddElement(${i})`); if (addElementFalse) return false; els.push(p); return true; },
  };
  const shape = { GetClassType: () => 'shape', GetDocContent: () => content };
  const Api = {
    CreateParagraph: () => mkPara(''),
    ...(noCreateTable ? {} : { CreateTable: (cols, rows) => { log.push(`CreateTable(${cols},${rows})`); return mkTable(cols, rows); } }),
    GetDocument: () => ({
      GetElementsCount: () => 2, GetElement: i => [hostPara(ANCHOR), hostPara('', [shape])][i],
      ...(noNumbering ? {} : { CreateNumbering: type => { log.push(`CreateNumbering(${type})`); return { GetLevel: n => ({ toString: () => `${type}-L${n}`, ...(levelTp ? { GetTextPr: () => levelTp(type, n) } : {}) }) }; } }),
    }),
  };
  return { Api, els };
}
const bodyOf = op => se.lower(op, sel).body;
const textsOf = els => els.map(e => (e.kind === 'table' ? '<table>' : e.t));

test('body: RED -- a list paragraph: ONE CreateNumbering per consecutive run of the same type (a numbered list counts on), a new one after a different type / a plain paragraph; the level reaches GetLevel', () => {
  const log = []; const box = boxOf(log);
  const op = planOf([{ text: 'n1', list: { type: 'numbered' } }, { text: 'n2', list: { type: 'numbered' } }, { text: 'plain' }, { text: 'n3', list: { type: 'numbered', level: 1 } }, { text: 'b1', list: { type: 'bullet' } }]);
  assert.deepEqual(run(bodyOf(op), box.Api), { ok: true });
  assert.deepEqual(log.filter(x => /^(CreateNumbering|SetNumbering)/.test(x)), ['CreateNumbering(numbered)', 'SetNumbering(0,numbered-L0)', 'SetNumbering(1,numbered-L0)', 'CreateNumbering(numbered)', 'SetNumbering(3,numbered-L1)', 'CreateNumbering(bullet)', 'SetNumbering(4,bullet-L0)']);
  assert.deepEqual(textsOf(box.els), ['n1', 'n2', 'plain', 'n3', 'b1']);
});

test('body: a missing numbering API or a falsy CreateNumbering is named, before anything is claimed ok', () => {
  assert.deepEqual(run(bodyOf(planOf([{ text: 'a', list: { type: 'bullet' } }])), boxOf([], { noNumbering: true }).Api), { ok: false, reason: 'no-numbering-api' });
  const box = boxOf([]); const doc = box.Api.GetDocument; box.Api.GetDocument = () => ({ ...doc(), CreateNumbering: () => null });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'a', list: { type: 'bullet' } }])), box.Api), { ok: false, reason: 'create-numbering-falsy' });
});

test('body: RED -- a link: no `text` = the WHOLE paragraph (AddHyperlink on the paragraph), a `text` = ONE Search hit (isMatchCase true) of the paragraph; none / several hits are named, never a guessed one', () => {
  const l1 = []; const b1 = boxOf(l1);
  assert.deepEqual(run(bodyOf(planOf([{ text: 'whole line', link: { href: URL1 } }, { text: 'a guide b', link: { href: URL1, text: 'guide' } }])), b1.Api), { ok: true });
  assert.deepEqual(l1.filter(x => /Hyperlink/.test(x)), [`AddHyperlink(0,${URL1},${URL1})`, `range.AddHyperlink(1,guide,${URL1},${URL1})`]);
  assert.deepEqual(run(bodyOf(planOf([{ text: 'a guide b', link: { href: URL1, text: 'guide' } }])), boxOf([], { hits: 0 }).Api), { ok: false, reason: 'link-text-not-found-live' });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'a guide b', link: { href: URL1, text: 'guide' } }])), boxOf([], { hits: 2 }).Api), { ok: false, reason: 'link-text-ambiguous-live' });
});

test('body: RED -- a table item: Api.CreateTable(COLS, ROWS), every non-empty cell written through the cell paragraph, Pushed, and read back (rows + cell texts); the box keeps paragraph / table / paragraph', () => {
  const log = []; const box = boxOf(log);
  assert.deepEqual(run(bodyOf(planOf([{ text: 'head' }, { table: { rows: [['a', 'b', 'c'], ['d', '', 'f']] } }, { text: 'tail' }])), box.Api), { ok: true });
  assert.deepEqual(log.filter(x => /^(CreateTable|Push)/.test(x)), ['CreateTable(3,2)', 'Push(table 3x2)', 'Push(tail)']);
  assert.deepEqual(textsOf(box.els), ['head', '<table>', 'tail']);
  assert.deepEqual(box.els[1].cells.map(r => r.map(c => c.t)), [['a', 'b', 'c'], ['d', '', 'f']]);
});

test('body: a table whose Push answers false falls back to AddElement(end); both false is push-false; a missing CreateTable is named; an edit the box does not show is NOT ok', () => {
  const l1 = []; assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), boxOf(l1, { pushFalse: true }).Api).ok, false, 'Push(false) also refuses the trailing paragraph');
  const tableFirst = boxOf([], { texts: ['old'], pushFalse: false });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), tableFirst.Api), { ok: true });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), boxOf([], { noCreateTable: true }).Api), { ok: false, reason: 'no-CreateTable' });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), boxOf([], { applyNothing: true }).Api), { ok: false, reason: 'text-not-applied-live' });
  const fb = []; const r = run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), (() => { const x = boxOf(fb); const c = x.Api.GetDocument().GetElement(1).GetAllDrawingObjects()[0].GetDocContent(); const p = c.Push; c.Push = e => { return e.kind === 'table' ? false : p(e); }; return x.Api; })());
  assert.deepEqual(r, { ok: true }); assert.ok(fb.some(x => x.startsWith('AddElement(')), 'the table went in through AddElement');
});

test('body: RED -- an existing TABLE is replaced ONLY by a request that carries a table; a text-only request on a table box is refused BEFORE anything is touched; a table as the first element is named', () => {
  const l1 = []; const b1 = boxOf(l1, { texts: ['first', 'cell-holder', 'last'], existing: [null, 'table', null] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'x' }, { text: 'y' }])), b1.Api), { ok: false, reason: 'textbox-has-non-paragraph-content' });
  assert.deepEqual(l1, [], 'nothing was called');
  const l2 = []; const b2 = boxOf(l2, { texts: ['first', 'cell-holder', 'last'], existing: [null, 'table', null] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'x' }, TABLE, { text: 'y' }])), b2.Api), { ok: true });
  assert.deepEqual(textsOf(b2.els), ['x', '<table>', 'y'], 're-applying the same structure replaces the old table');
  const b3 = boxOf([], { texts: ['t', 'p'], existing: ['table', null] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'x' }, TABLE, { text: 'y' }])), b3.Api), { ok: false, reason: 'textbox-first-element-not-paragraph' });
  const b4 = boxOf([], { texts: ['p'] }); b4.els.push({ GetClassType: () => 'drawing' });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'x' }, TABLE, { text: 'y' }])), b4.Api), { ok: false, reason: 'textbox-has-non-paragraph-content' }, 'a drawing inside is still refused, table request or not');
});

test('body: a list + a link + bold on ONE paragraph, then a table, all in the request order (formatting, then numbering, then link; the table ends a list run)', () => {
  const log = []; const box = boxOf(log, { texts: ['old'] });
  const op = planOf([{ text: 'first line', bold: true, list: { type: 'bullet' }, link: { href: URL1, text: 'line' } }, { text: 'second', list: { type: 'bullet' } }, TABLE, { text: 'third', list: { type: 'bullet' } }]);
  assert.deepEqual(run(bodyOf(op), box.Api), { ok: true });
  assert.deepEqual(log.filter(x => /^(SetBold|CreateNumbering|SetNumbering|range\.AddHyperlink)/.test(x)), ['SetBold(0,true)', 'CreateNumbering(bullet)', 'SetNumbering(0,bullet-L0)', `range.AddHyperlink(0,line,${URL1},${URL1})`, 'SetNumbering(1,bullet-L0)', 'CreateNumbering(bullet)', 'SetNumbering(3,bullet-L0)']);
  assert.deepEqual(textsOf(box.els), ['first line', 'second', '<table>', 'third']);
});

test('body: the box colour (an explicit black seed) is carried onto the CELL runs too -- a fresh cell run has no w:color and would turn the table text white', () => {
  const log = []; const box = boxOf(log, { texts: ['old'] });
  const seed = box.els[0]; const run0 = { GetClassType: () => 'run', GetText: () => 'old', GetTextPr: () => ({ ToJSON: () => JSON.stringify({ color: { auto: false, r: 0, g: 0, b: 0 } }) }) };
  seed.GetElementsCount = () => 1; seed.GetElement = () => run0;
  const colourCalls = [];
  box.Api.CreateRun = () => { const r = { t: '' }; r.AddText = x => { r.t += x; return true; }; r.SetColor = (...a) => { colourCalls.push(a.join(',')); return true; }; return r; };
  assert.deepEqual(run(bodyOf(planOf([{ text: 'a' }, { table: { rows: [['x', 'y']] } }, { text: 'b' }])), box.Api), { ok: true });
  assert.equal(colourCalls.length, 4, 'first paragraph + two cells + the pushed paragraph');
  assert.ok(colourCalls.every(c => c === '0,0,0,false'));
});

// ---- schema / registration --------------------------------------------------------------------

test('schema: the published step schema takes list / link / table items and refuses the rest pre-dispatch (the link field is `href`, never `url`)', () => {
  const problem = paragraphs => check(D.DOCX_STEP_SCHEMAS.set_textbox_text, JSON.parse(JSON.stringify(step(paragraphs))), 'step');
  for (const ok of [[{ text: 'a', list: { type: 'bullet' } }], [{ text: 'a', list: { type: 'numbered', level: 3 } }], [{ text: 'a b', link: { href: URL1, text: 'b' } }], [{ text: 'a' }, TABLE, { text: 'b' }], [{ text: 'a', link: { href: 'mailto:a@b.invalid' } }]]) assert.equal(problem(ok), null, JSON.stringify(ok).slice(0, 80));
  for (const bad of [[{ text: 'a', link: { url: URL1 } }], [{ text: 'a', link: { href: 'javascript:alert(1)' } }], [{ text: 'a', list: { type: 'roman' } }], [{ text: 'a', list: { type: 'bullet', level: 9 } }], [{ text: 'a' }, { table: { rows: [] } }, { text: 'b' }], [{ text: 'a' }, { table: { rows: [[]] } }, { text: 'b' }], [{ text: 'a' }, { table: { rows: [['x']], extra: 1 } }, { text: 'b' }], [{ text: 'a' }, { table: { rows: [['x']] }, text: 'also' }, { text: 'b' }], [{ text: 'a', color: 'red' }]]) assert.notEqual(problem(bad), null, JSON.stringify(bad).slice(0, 80));
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [step([{ text: 'a', list: { type: 'bullet' } }, { text: 'b b', link: { href: URL1, text: 'b b' } }, { text: 'c' }, TABLE, { text: 'd' }])] } }).ok, true);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [step([{ text: 'a', link: { url: URL1 } }])] } }).ok, false);
});

// ---- the live row ------------------------------------------------------------------------------

function liveRows(contentOf) {
  const drawing = { GetClassType: () => 'shape', GetDocContent: contentOf, GetWidth: () => 2160000, GetHeight: () => 900000, ToJSON: () => JSON.stringify({ drawingType: 'anchor' }) };
  const doc = { GetAllShapes: () => [drawing], GetElementsCount: () => 2, GetElement: i => [hostPara(ANCHOR), hostPara('', [drawing])][i] };
  const info = {}; readShapesInto(doc, info);
  return info.shapes;
}

test('live row: a TABLE inside the box is a null at its index -- the paragraph list stays READABLE (it used to become one UNOBSERVABLE gap); the inventory keeps the null; a throwing content is still a named gap', () => {
  const p = t => ({ GetClassType: () => 'paragraph', GetText: () => `${t}\r\n` });
  const tableEl = { GetClassType: () => 'table', GetText: () => { throw new Error('a table has no paragraph text'); } };
  const rows = liveRows(() => ({ GetElementsCount: () => 3, GetElement: i => [p('a'), tableEl, p('b')][i] }));
  assert.deepEqual(rows[0].paragraphTexts, ['a', null, 'b']);
  assert.equal(rows[0].text, 'a');
  const inv = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: rows, charts: [] } }).document.shapes[0];
  assert.deepEqual([...inv.paragraphTexts], ['a', null, 'b']);
  assert.match(liveRows(() => { throw new Error('no content'); })[0].paragraphTexts, /^UNOBSERVABLE:/);
  const noClass = { GetText: () => 'x\r\n' };
  assert.deepEqual(liveRows(() => ({ GetElementsCount: () => 1, GetElement: () => noClass }))[0].paragraphTexts, ['x'], 'an element without GetClassType keeps the old paragraph read');
});

test('body: RED -- the engine\'s EMPTY paragraph after a Pushed table is REUSED for the next text item (no ghost empty paragraph between the table and the text, the count matches the request); without such a paragraph the same request pushes as before', () => {
  const log = []; const box = boxOf(log, { texts: ['old'], autoParaAfterTable: true });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'head' }, TABLE, { text: 'tail', bold: true }, TABLE, { text: 'end' }])), box.Api), { ok: true });
  assert.deepEqual(textsOf(box.els), ['head', '<table>', 'tail', '<table>', 'end'], 'no empty paragraph survives');
  assert.deepEqual(log.filter(x => /^Push\(/.test(x)), ['Push(table 2x2)', 'Push(table 2x2)'], 'the text items were written INTO the engine\'s paragraphs, not pushed again');
  assert.ok(log.includes('SetBold(2,true)'), 'the formatting still addresses the reused paragraph by its index');
  const plain = []; const b2 = boxOf(plain, { texts: ['old'] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'head' }, TABLE, { text: 'tail' }])), b2.Api), { ok: true });
  assert.deepEqual(plain.filter(x => /^Push\(/.test(x)), ['Push(table 2x2)', 'Push(tail)']);
});

test('live row: ANY non-paragraph class (a table, whatever the engine names it) is a null; an element with no class keeps the plain paragraph read', () => {
  const p = t => ({ GetClassType: () => 'paragraph', GetText: () => `${t}\r\n` });
  const odd = { GetClassType: () => 'tableCell', GetText: () => { throw new Error('no text'); } };
  assert.deepEqual(liveRows(() => ({ GetElementsCount: () => 3, GetElement: i => [p('a'), odd, p('b')][i] }))[0].paragraphTexts, ['a', null, 'b']);
});

test('body: RED -- a RE-APPLY over a box [first, table, tail] ends with EXACTLY the requested elements: removing the table while it is last makes the engine leave an EMPTY paragraph, and that leftover is removed too (no ghost paragraph before the new table)', () => {
  const log = []; const box = boxOf(log, { texts: ['head', 'cell-holder', 'tail'], existing: [null, 'table', null], autoParaOnTableLast: true, autoParaAfterTable: true });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'head2' }, TABLE, { text: 'tail2' }])), box.Api), { ok: true });
  assert.deepEqual(textsOf(box.els), ['head2', '<table>', 'tail2'], 'no empty paragraph before the table');
  assert.ok(log.filter(x => /^RemoveElement/.test(x)).length >= 3, 'the leftover paragraph was removed after the table and the tail');
  const plain = []; const b2 = boxOf(plain, { texts: ['a', 'b', 'c'] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'x' }])), b2.Api), { ok: true });
  assert.deepEqual(plain.filter(x => /^RemoveElement/.test(x)), ['RemoveElement(2)', 'RemoveElement(1)'], 'the U4 path is unchanged: no extra removal when nothing is left over');
});

test('body: a RemoveElement that answers true but removes nothing cannot loop -- it is a refusal, not a hang', () => {
  const box = boxOf([], { texts: ['head', 'x', 'y'], applyNothing: true });
  assert.equal(run(bodyOf(planOf([{ text: 'z' }])), box.Api).ok, false);
});

// ---- U6 v4: the list MARKER colour and the table BORDERS ---------------------------------------------------------------

const BLACK_JSON = JSON.stringify({ color: { auto: false, r: 0, g: 0, b: 0 } });
/** a box whose first paragraph holds an EXPLICIT black run (the box text colour the body carries) */
function blackBox(log, opts = {}) {
  const box = boxOf(log, { texts: ['old'], ...opts });
  const run0 = { GetClassType: () => 'run', GetText: () => 'old', GetTextPr: () => ({ ToJSON: () => BLACK_JSON }) };
  const seed = box.els[0]; seed.GetElementsCount = () => 1; seed.GetElement = () => run0;
  box.Api.CreateRun = () => { const r = { t: '' }; r.AddText = x => { r.t += x; return true; }; r.SetColor = () => true; return r; };
  return box;
}
/** the level text-pr stand-in: SetColor logged per (type, level); GetColor read-back controlled by `back` */
const levelTpOf = (log, { back = 'same', noSetColor = false, setFalse = false } = {}) => { const store = {}; return (type, n) => ({
  ...(noSetColor ? {} : { SetColor: (r, g, b, auto) => { log.push(`marker.SetColor(${type}-L${n},${r},${g},${b},${auto})`); store[`${type}${n}`] = [r, g, b]; return !setFalse; } }),
  ToJSON: () => { if (back === 'unreadable') throw new Error('no json'); const c = back === 'same' ? store[`${type}${n}`] : [255, 255, 255]; return JSON.stringify({ color: { auto: false, r: c[0], g: c[1], b: c[2] } }); },
}); };
const BUL = (t, extra = {}) => ({ text: t, list: { type: 'bullet' }, ...extra });

test('body: RED -- the list MARKER gets the box text colour ON THE NUMBERING LEVEL, ONCE per numbering and level (two consecutive bullets share it), BEFORE the paragraph is numbered; a new numbering / a deeper level colours its own', () => {
  const log = []; const box = blackBox(log, { levelTp: (t, n) => levelTpOf(log)(t, n) });
  assert.deepEqual(run(bodyOf(planOf([BUL('b1'), BUL('b2'), { text: 'plain' }, { text: 'n1', list: { type: 'numbered' } }, { text: 'n2', list: { type: 'numbered', level: 1 } }])), box.Api), { ok: true });
  assert.deepEqual(log.filter(x => /^(marker\.SetColor|CreateNumbering|SetNumbering)/.test(x)), [
    'CreateNumbering(bullet)', 'marker.SetColor(bullet-L0,0,0,0,false)', 'SetNumbering(0,bullet-L0)', 'SetNumbering(1,bullet-L0)',
    'CreateNumbering(numbered)', 'marker.SetColor(numbered-L0,0,0,0,false)', 'SetNumbering(3,numbered-L0)', 'marker.SetColor(numbered-L1,0,0,0,false)', 'SetNumbering(4,numbered-L1)']);
});

test('body: RED -- no explicit box colour -> the marker is NOT touched (it inherits the text, as before); an engine that cannot set the level colour is a NAMED refusal, a falsy setter / a different colour read back are named, an unreadable read-back is tolerated', () => {
  const l0 = []; const plain = boxOf(l0, { texts: ['old'], levelTp: levelTpOf(l0) });
  assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), plain.Api), { ok: true }); assert.equal(l0.filter(x => x.startsWith('marker.')).length, 0);
  assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), blackBox([], {}).Api), { ok: false, reason: 'list-marker-colour-unavailable' }, 'no GetTextPr on the level');
  const l1 = []; assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), blackBox(l1, { levelTp: levelTpOf(l1, { noSetColor: true }) }).Api), { ok: false, reason: 'list-marker-colour-unavailable' });
  const l2 = []; assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), blackBox(l2, { levelTp: levelTpOf(l2, { setFalse: true }) }).Api), { ok: false, reason: 'setter-false-marker-colour' });
  const l3 = []; assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), blackBox(l3, { levelTp: levelTpOf(l3, { back: 'white' }) }).Api), { ok: false, reason: 'list-marker-colour-not-applied-live' });
  const l4 = []; assert.deepEqual(run(bodyOf(planOf([BUL('b1')])), blackBox(l4, { levelTp: levelTpOf(l4, { back: 'unreadable' }) }).Api), { ok: true });
});

test('body: RED -- a TABLE gets ONE single border on all SIX sides, 0.5 pt (size 4, 1/8 pt), in the box text colour (black when the box names none); a missing / falsy border setter is a NAMED refusal BEFORE the table is pushed', () => {
  const l1 = []; const b1 = blackBox(l1);
  assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), b1.Api), { ok: true });
  assert.deepEqual(l1.filter(x => /^SetTableBorder/.test(x)), ['Top', 'Bottom', 'Left', 'Right', 'InsideH', 'InsideV'].map(n => `SetTableBorder${n}(single,4,0,0,0,0)`));
  assert.ok(l1.indexOf('SetTableBorderInsideV(single,4,0,0,0,0)') < l1.indexOf('Push(table 2x2)'), 'the borders are set BEFORE the table is pushed');
  const l2 = []; const b2 = boxOf(l2, { texts: ['old'] });
  assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), b2.Api), { ok: true }); assert.ok(l2.includes('SetTableBorderTop(single,4,0,0,0,0)'), 'black when the box names no colour');
  const l3 = []; assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), boxOf(l3, { texts: ['old'], borderSetters: false }).Api), { ok: false, reason: 'no-table-borders-api' }); assert.equal(l3.filter(x => /^Push/.test(x)).length, 0, 'nothing was pushed');
  const l4 = []; assert.deepEqual(run(bodyOf(planOf([{ text: 'h' }, TABLE, { text: 't' }])), boxOf(l4, { texts: ['old'], borderFalse: true }).Api), { ok: false, reason: 'setter-false-table-borders' });
});
