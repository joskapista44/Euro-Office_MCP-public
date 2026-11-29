'use strict';

/**
 * Bridge /15, capability docx.paragraph.fieldSpans.read/v1 (GH #422 U7 READ) -- the REAL built block
 * (rev15-candidate/bridge-block.js, derived from the pinned rev14-candidate /14 block by
 * build-rev15.py) run in a fake-engine vm. Offline gate only: the paragraph addressing, the
 * field-span derivation from the raw containers' marker objects (found by REFERENCE IDENTITY inside
 * a raw run), the kind from the instruction TYPE, the named unresolved cases, nesting, every named
 * refusal, no write, and the build's determinism and pin. Whether the REAL engine behaves this way
 * is the LIVE harness's own question -- the U6 probe (prod /11) is the measured basis.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V14 = path.join(DIR, 'rev14-candidate/bridge-block.js');
const V15 = path.join(DIR, 'rev15-candidate/bridge-block.js');
const ID = 'docx.paragraph.fieldSpans.read/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

const Instr = { DATE: class CFieldInstructionDATE {}, PAGEREF: class CFieldInstructionPAGEREF {}, Odd: class Something {}, Mixed: class CFieldInstructionPageRef {} };

/** a raw run: carries its markers as an ARRAY-valued own property (`Content`, the measured shape) or as itself (top-level identity) */
const rawRun = (content = []) => ({ Content: content });

/** fields: [{ cls, begin, sep, end }] with run indexes; builds `n` raw runs and the containers whose Begin/Separate/EndChar objects sit INSIDE those runs */
function paragraphOf({ n, fields, topLevel = false, throwGetAll = false, omit = {} }) {
  const runs = Array.from({ length: n }, () => rawRun([]));
  const containers = fields.map((f, i) => {
    const mk = name => ({ marker: name + i });
    const B = mk('begin'); const S = mk('sep'); const E = mk('end');
    if (topLevel) { runs[f.begin] = B; runs[f.sep] = S; runs[f.end] = E; } else { runs[f.begin].Content.push(B); runs[f.sep].Content.push(S); runs[f.end].Content.push(E); }
    const c = { GetInstruction: () => new (f.cls || Instr.DATE)(), BeginChar: B, SeparateChar: S, EndChar: E };
    for (const k of Object.keys(omit)) if (omit[k] === i) delete c[k];
    return c;
  });
  const raw = { GetAllFields: (_flag, items) => { if (throwGetAll) throw new Error('boom'); for (const c of containers) items.push(c); }, GetElementsCount: () => n, GetElement: i => runs[i] };
  return { GetClassType: () => 'paragraph', GetElementsCount: () => n, Paragraph: raw, raw, runs, containers };
}

function engineOf(paragraphs) {
  const doc = { GetElementsCount: () => paragraphs.length, GetElement: i => paragraphs[i] };
  return { GetDocument: () => doc };
}
function bridgeOf(apiObj) { const src = fs.readFileSync(V15, 'utf8'); new vm.Script('(function(Api){' + src + '})').runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); }
const read = (paragraphs, args) => JSON.parse(JSON.stringify(bridgeOf(engineOf(paragraphs)).read(ID, args)));

// the U6 prod fixture: 0 plain | DATE 1 b, 2 instr, 3 sep, 4 result, 5 end | 6 middle | PAGEREF 7 b, 8 instr, 9 sep, 10 result, 11 end | 12 after
const U6 = () => paragraphOf({ n: 13, fields: [{ cls: Instr.DATE, begin: 1, sep: 3, end: 5 }, { cls: Instr.PAGEREF, begin: 7, sep: 9, end: 11 }] });

test('build: deterministic, pinned /14 input, /15 patchVersion, exactly one new READ capability on top of /14, the rev14-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev15-candidate/build-rev15.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V15));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev15-candidate/build-rev15.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V15)), after1);
  assert.equal(sha(fs.readFileSync(V14)), JSON.parse(out1).v14_block_sha, 'the rev14-candidate block is untouched');
  const api = {}; const m = bridgeOf(api).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/15');
  const caps = m.capabilities.filter(c => c.id === ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'READ'); assert.equal(caps[0].mutation, 'NO');
  const v14Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V14, 'utf8') + '})').runInNewContext({})(v14Api);
  const old = v14Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 1);
});

test('GREEN (the U6 prod shape): two complex fields -> public run indexes, code/result runs, kind from the instruction TYPE, no nesting', () => {
  const r = read([U6()], { paragraph: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { paragraph: 0, runCount: 13, fields: [
    { index: 0, kind: 'DATE', beginRun: 1, separateRun: 3, endRun: 5, codeRuns: [2], resultRuns: [4], nestedIn: null },
    { index: 1, kind: 'PAGEREF', beginRun: 7, separateRun: 9, endRun: 11, codeRuns: [8], resultRuns: [10], nestedIn: null },
  ] });
});

test('markers are found by REFERENCE IDENTITY both inside a run (array-valued own property) and as a top-level raw element', () => {
  const r = read([paragraphOf({ n: 7, topLevel: true, fields: [{ begin: 1, sep: 3, end: 5 }] })], { paragraph: 0 });
  assert.equal(r.ok, true); assert.deepEqual([r.value.fields[0].beginRun, r.value.fields[0].separateRun, r.value.fields[0].endRun], [1, 3, 5]);
});

test('a marker held DIRECTLY as an own property of a raw run (not in an array) is found too', () => {
  const p = paragraphOf({ n: 7, fields: [{ begin: 1, sep: 3, end: 5 }] });
  for (const i of [1, 3, 5]) { const m = p.runs[i].Content.pop(); p.runs[i].Char = m; }
  const f = read([p], { paragraph: 0 }).value.fields[0];
  assert.deepEqual([f.beginRun, f.separateRun, f.endRun], [1, 3, 5]);
});

test('nesting order independence: containers listed innermost-first still resolve each to its SMALLEST container', () => {
  const p = paragraphOf({ n: 24, fields: [{ begin: 5, sep: 6, end: 10 }, { begin: 3, sep: 4, end: 20 }, { begin: 1, sep: 2, end: 22 }] });
  assert.deepEqual(read([p], { paragraph: 0 }).value.fields.map(x => x.nestedIn), [1, 2, null]);
});

test('kind: the CFieldInstruction* suffix upper-cased; a type NOT of that shape is UNKNOWN, never guessed from text', () => {
  const p = paragraphOf({ n: 14, fields: [{ cls: Instr.Odd, begin: 0, sep: 2, end: 4 }, { cls: Instr.Mixed, begin: 6, sep: 8, end: 10 }] });
  const r = read([p], { paragraph: 0 });
  assert.deepEqual(r.value.fields.map(f => f.kind), ['UNKNOWN', 'PAGEREF']);
});

test('NEG (a paragraph with no field): an empty fields list, ok -- the witness; and the paragraph index addresses the right element', () => {
  const none = paragraphOf({ n: 3, fields: [] });
  assert.deepEqual(read([none], { paragraph: 0 }).value, { paragraph: 0, runCount: 3, fields: [] });
  const r = read([none, U6()], { paragraph: 1 });
  assert.equal(r.value.fields.length, 2); assert.equal(r.value.paragraph, 1);
});

test('unresolved, named, never guessed: a missing marker; markers out of order; two markers in ONE run', () => {
  const noEnd = paragraphOf({ n: 7, fields: [{ begin: 1, sep: 3, end: 5 }], omit: { EndChar: 0 } });
  assert.deepEqual(read([noEnd], { paragraph: 0 }).value.fields, [{ index: 0, kind: 'DATE', unresolved: 'marker-not-found' }]);
  const order = paragraphOf({ n: 7, fields: [{ begin: 5, sep: 3, end: 1 }] });
  assert.deepEqual(read([order], { paragraph: 0 }).value.fields, [{ index: 0, kind: 'DATE', unresolved: 'marker-order' }]);
  const share = paragraphOf({ n: 7, fields: [{ begin: 1, sep: 1, end: 5 }] });
  assert.deepEqual(read([share], { paragraph: 0 }).value.fields, [{ index: 0, kind: 'DATE', unresolved: 'markers-share-a-run' }]);
  const mixed = paragraphOf({ n: 14, fields: [{ begin: 1, sep: 3, end: 5 }, { begin: 7, sep: 9, end: 11 }], omit: { SeparateChar: 1 } });
  const f = read([mixed], { paragraph: 0 }).value.fields;
  assert.equal(f[0].beginRun, 1); assert.equal(f[1].unresolved, 'marker-not-found', 'one unresolved field does not poison the resolved one');
});

test('nesting is REPORTED (nestedIn: the smallest containing field), not resolved', () => {
  const p = paragraphOf({ n: 14, fields: [{ begin: 1, sep: 3, end: 12 }, { begin: 5, sep: 7, end: 9 }] });
  const f = read([p], { paragraph: 0 }).value.fields;
  assert.deepEqual([f[0].nestedIn, f[1].nestedIn], [null, 0]);
  const deep = paragraphOf({ n: 24, fields: [{ begin: 1, sep: 2, end: 22 }, { begin: 3, sep: 4, end: 20 }, { begin: 5, sep: 6, end: 10 }] });
  assert.deepEqual(read([deep], { paragraph: 0 }).value.fields.map(x => x.nestedIn), [null, 0, 1], 'the SMALLEST containing field, not the outermost');
});

test('named refusals: bad-args, out of range, not-a-paragraph, internal-missing, run-count-mismatch, getAllFields-threw, unsupported-property -- and no throw escapes', () => {
  const ok = U6();
  for (const bad of [undefined, null, {}, { paragraph: -1 }, { paragraph: 1.5 }, { paragraph: '0' }]) assert.equal(read([ok], bad).reason, 'bad-args', JSON.stringify(bad));
  assert.equal(read([ok], { paragraph: 3 }).reason, 'paragraph-out-of-range');
  assert.equal(read([{ GetClassType: () => 'table' }], { paragraph: 0 }).reason, 'not-a-paragraph');
  const noRaw = U6(); noRaw.Paragraph = null; assert.equal(read([noRaw], { paragraph: 0 }).reason, 'internal-missing');
  const noGet = U6(); delete noGet.raw.GetAllFields; assert.equal(read([noGet], { paragraph: 0 }).reason, 'internal-missing');
  const mism = U6(); mism.GetElementsCount = () => 12; assert.equal(read([mism], { paragraph: 0 }).reason, 'run-count-mismatch');
  assert.equal(read([paragraphOf({ n: 7, fields: [{ begin: 1, sep: 3, end: 5 }], throwGetAll: true })], { paragraph: 0 }).reason, 'getAllFields-threw');
  assert.equal(read([ok], { paragraph: 0, extra: 1 }).reason, 'unsupported-property');
});

test('READ only: the capability is not callable as a write, and the read leaves the fake engine untouched', () => {
  const p = U6(); const before = JSON.stringify(p.runs);
  const api = engineOf([p]); const b = bridgeOf({ ...api, GetDocument: api.GetDocument });
  assert.equal(JSON.parse(JSON.stringify(b.write(ID, { paragraph: 0 }))).reason, 'capability-not-advertised');
  b.read(ID, { paragraph: 0 }); assert.equal(JSON.stringify(p.runs), before);
});
