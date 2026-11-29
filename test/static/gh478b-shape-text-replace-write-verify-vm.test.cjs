'use strict';

/**
 * GH #478b (LIVE finding on a real workbook): the REAL `replace_shape_text` commandBody
 * (families/shape-text-replace.cjs's own `lower()`) runs via vm against a fake shape whose
 * run.ClearContent()/AddText() can be made to refuse, throw, or silently no-op (report success
 * while leaving the run's text unchanged) -- exactly the measured shape: a dispatch that reports
 * `ok: true`, and a later fresh-read verify (L1) that FAILS, with the stored file left untouched
 * only because of an unrelated downstream guard (fail-closed on persistence), not because this
 * command ever named the failure itself.
 *
 * The RED CONTROL below runs the PRE-GH-#478b body (the code as it shipped: clearOk/addOk
 * captured, never checked, no readback) against the SAME fake, and shows it reports `ok: true`
 * on a run that was never actually rewritten -- the shape this fix closes.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const fam = require('../../src/adapters/xlsx/families/shape-text-replace.cjs');

/**
 * paragraphs: array of arrays of run texts. faults: a map keyed 'pi:ri' -> one of
 * 'addtext-refused' | 'addtext-silent-noop' | 'addtext-throws' | 'clearcontent-refused' | 'clearcontent-throws'.
 */
function fakeSheet(paragraphs, faults = {}) {
  const data = paragraphs.map(p => p.map(t => ({ text: t })));
  const mkRun = (pi, ri) => ({
    GetClassType: () => 'run',
    GetText: () => data[pi][ri].text,
    ClearContent: () => {
      const f = faults[`${pi}:${ri}`];
      if (f === 'clearcontent-refused') return false;
      if (f === 'clearcontent-throws') throw new Error('boom-clear');
      data[pi][ri].text = '';
      return true;
    },
    AddText: t => {
      const f = faults[`${pi}:${ri}`];
      if (f === 'addtext-refused') return false; // refused: the ClearContent already ran, text stays ''
      if (f === 'addtext-throws') throw new Error('boom-add');
      if (f === 'addtext-silent-noop') return true; // reports success but the run's text does not change
      data[pi][ri].text = t;
      return true;
    },
  });
  const mkPara = pi => ({
    GetText: () => data[pi].map(r => r.text).join(''),
    GetElementsCount: () => data[pi].length,
    GetElement: ri => mkRun(pi, ri),
  });
  const content = { GetElementsCount: () => data.length, GetElement: pi => mkPara(pi) };
  const shape = { GetName: () => 'Box 1', GetContent: () => content };
  const sheet = { GetName: () => 'S', GetAllDrawings: () => [shape], GetAllShapes: () => [shape] };
  return { Api: { GetSheet: () => sheet }, data, texts: () => data.map(p => p.map(r => r.text)) };
}

const opOf = (extra = {}) => { const p = fam.plan({ intent: 'replace_shape_text', sheet: 'S', name: 'Box 1', find: '80', replace: '50', expectedCount: 1, ...extra }, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

function run(paragraphs, faults, op) {
  const e = fakeSheet(paragraphs, faults);
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.lower(op).body} })()`, sandbox);
  return { result, e };
}

test('clean replace: one run, no fault -> ok, replacedCount 1, the run text is actually rewritten', () => {
  const { result, e } = run([['Price: 80 pont']], {}, opOf());
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.equal(result.replacedCount, 1);
  assert.deepEqual(e.texts(), [['Price: 50 pont']]);
});

test('GH #478b LIVE reproduction: AddText refused on the only target run -> named, not ok:true; the run is left EMPTY (ClearContent already ran), not silently kept as a success', () => {
  const { result, e } = run([['Price: 80 pont']], { '0:0': 'addtext-refused' }, opOf());
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'addtext-refused');
  assert.equal(result.paragraphIndex, 0);
  assert.equal(result.runIndex, 0);
  assert.equal(result.partiallyApplied, false);
  assert.deepEqual(e.texts(), [['']], 'ClearContent ran, AddText refused -- the run is empty, matching the LIVE-measured shape');
});

test('GH #478b: AddText reports success but does not actually write (the readback catches it -- the exact measured shape)', () => {
  const { result } = run([['Price: 80 pont']], { '0:0': 'addtext-silent-noop' }, opOf());
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'run-readback-mismatch');
  assert.equal(result.expectedLength, 'Price: 50 pont'.length);
  assert.equal(result.actualLength, 0, 'the run never actually changed');
  assert.equal('newText' in result, false, 'no shape text content leaks into the diagnostic');
  assert.equal('runText' in result, false);
});

test('partiallyApplied: a 2nd run in the SAME shape fails after the 1st one already succeeded', () => {
  // two paragraphs, each one run, so the scan finds two independent targets in a fixed order
  const { result, e } = run([['80 here'], ['80 there']], { '1:0': 'addtext-refused' }, opOf({ expectedCount: 2 }));
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'addtext-refused');
  assert.equal(result.paragraphIndex, 1);
  assert.equal(result.partiallyApplied, true, 'the first paragraph\'s run already succeeded before this one failed');
  assert.deepEqual(e.texts()[0], ['50 here'], 'the first run WAS rewritten -- this is the partial-apply case, not a clean refusal');
});

test('clearcontent-refused and clearcontent-throws are both named, with position, before AddText ever runs', () => {
  const refused = run([['Price: 80 pont']], { '0:0': 'clearcontent-refused' }, opOf());
  assert.equal(refused.result.ok, false);
  assert.equal(refused.result.stage, 'clearcontent-refused');
  const threw = run([['Price: 80 pont']], { '0:0': 'clearcontent-throws' }, opOf());
  assert.equal(threw.result.ok, false);
  assert.equal(threw.result.stage, 'clearcontent-threw');
  assert.match(threw.result.error, /boom-clear/);
});

test('addtext-threw is still named (the pre-existing try/catch, unchanged)', () => {
  const { result } = run([['Price: 80 pont']], { '0:0': 'addtext-throws' }, opOf());
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'addtext-threw');
  assert.match(result.error, /boom-add/);
});

test('RED CONTROL: the PRE-GH-#478b body (clearOk/addOk captured, never checked, no readback) reports ok:true on a run that was never rewritten', () => {
  const op = opOf();
  const preFixBody = `
try {
  const ws = Api.GetSheet("S");
  if (!ws || ws.GetName() !== "S") return { ok: false, stage: 'sheet-identity' };
  const nm = d => { try { return d.GetName(); } catch (e) { return null; } };
  const all = (ws.GetAllDrawings() || []).filter(d => nm(d) === "Box 1");
  const shapes = (ws.GetAllShapes() || []).filter(d => nm(d) === "Box 1");
  if (all.length !== 1 || shapes.length !== 1) return { ok: false, stage: 'shape-identity' };
  const c = shapes[0].GetContent();
  const find = "80"; const replace = "50";
  const textOpts = {};
  const count = (s, needle) => { let n = 0; let i = 0; while (true) { const at = s.indexOf(needle, i); if (at < 0) break; n += 1; i = at + needle.length; } return n; };
  const paraCount = c.GetElementsCount();
  const targets = []; let total = 0;
  for (let pi = 0; pi < paraCount; pi += 1) {
    const p = c.GetElement(pi);
    const paraText = String(p.GetText(textOpts) || '');
    const fullCount = count(paraText, find);
    if (fullCount === 0) continue;
    const runCount = p.GetElementsCount();
    for (let ri = 0; ri < runCount; ri += 1) {
      const run = p.GetElement(ri);
      const runText = String(run.GetText(textOpts) || '');
      const rc = count(runText, find);
      if (rc > 0) targets.push({ run, runText });
    }
    total += fullCount;
  }
  for (const t of targets) {
    const newText = t.runText.split(find).join(replace);
    let clearOk; try { clearOk = t.run.ClearContent(); } catch (e) { return { ok: false, stage: 'clearcontent-threw', error: String(e) }; }
    let addOk; try { addOk = t.run.AddText(newText); } catch (e) { return { ok: false, stage: 'addtext-threw', error: String(e) }; }
  }
  return { ok: true, replacedCount: total };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`;
  const e = fakeSheet([['Price: 80 pont']], { '0:0': 'addtext-refused' });
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${preFixBody} })()`, sandbox);
  assert.equal(result.ok, true, 'the pre-fix body never checks AddText\'s own return value');
  assert.equal(result.replacedCount, 1, 'and reports the run replaced, though it is still empty');
  assert.deepEqual(e.texts(), [['']], 'the LIVE-measured shape: the stored run is left empty, reported as a success');
});
