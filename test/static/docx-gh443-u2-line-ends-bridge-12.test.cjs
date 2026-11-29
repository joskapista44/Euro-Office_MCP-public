'use strict';

/**
 * Bridge /12, capability docx.shape.lineEnds.write/v1 (parent GH #370 / GH #443 U2) -- the REAL
 * built block (rev12-candidate/bridge-block.js, derived from the pinned rev11-candidate /11 block
 * by build-rev12.py) run in a fake-engine vm. Offline gate only: addressing (the SAME
 * {afterParagraph, ordinal} walk shape-edit.cjs's own non-Bridge commandBody already uses for
 * every other set_shape_line field, reproduced independently here), the measured write path
 * (spPr.ln, never the shape's own computed pen), the measured code table (type/w/len), every
 * named refusal, the readback, and the build's determinism and pin. Whether the REAL engine
 * behaves this way is the LIVE harness's question (a disposable the production host window) -- nothing here
 * claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V11 = path.join(DIR, 'rev11-candidate/bridge-block.js');
const V12 = path.join(DIR, 'rev12-candidate/bridge-block.js');
const LINE_ENDS_ID = 'docx.shape.lineEnds.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

function FakeEndArrow(type, w, len) { this.type = type; this.w = w; this.len = len; }

// an ln-shaped object -- the SAME shape both spPr.ln and the shape's own computed `pen` carry
// (headEnd/tailEnd as plain fields, setHeadEnd/setTailEnd mutate them, createDuplicate returns an
// INDEPENDENT clone -- never the same reference, so a witness drawing's own ln is never disturbed
// by a write through a DIFFERENT drawing's clone).
function makeLn(headEnd = null, tailEnd = null) {
  const ln = { headEnd, tailEnd };
  ln.setHeadEnd = x => { ln.headEnd = x; };
  ln.setTailEnd = x => { ln.tailEnd = x; };
  ln.createDuplicate = () => makeLn(ln.headEnd, ln.tailEnd);
  return ln;
}

function makeRawShape(opts = {}) {
  const pen = opts.noPen ? null : makeLn(opts.penHead ?? null, opts.penTail ?? null);
  const spPrState = { ln: opts.spPrLn === undefined ? null : opts.spPrLn };
  const spPr = opts.noSpPr ? null : {
    get ln() { return spPrState.ln; },
  };
  if (spPr && !opts.noSetLn) spPr.setLn = ln => { spPrState.ln = ln; };
  return { raw: { pen, spPr }, spPrState };
}

function makeApiShape(rawShape, opts = {}) {
  return {
    GetClassType: () => 'shape',
    private_GetImpl: opts.noImpl ? undefined : () => rawShape.raw,
  };
}

function makeParagraph(text, drawings = []) {
  return {
    GetClassType: () => 'paragraph',
    GetText: () => text,
    GetAllDrawingObjects: () => drawings,
  };
}

function makeDoc(elements) {
  return { GetElementsCount: () => elements.length, GetElement: i => elements[i] };
}

function bridgeOf(extraGlobals = {}) {
  const src = fs.readFileSync(V12, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext(extraGlobals)(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callLineEnds = (apiObj, args, extraGlobals) => { const r = bridgeOf(extraGlobals)(apiObj).write(LINE_ENDS_ID, args); return JSON.parse(JSON.stringify(r)); };

// the standard fixture: anchor paragraph "anchor", one empty paragraph hosting one line shape.
function standardDoc(rawShape) {
  const anchor = makeParagraph('anchor');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  return makeDoc([anchor, shapePara]);
}

test('build: deterministic, pinned /11 input, /12 patchVersion, ONE new capability advertised, the rev11-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev12-candidate/build-rev12.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V12));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev12-candidate/build-rev12.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V12)), after1);
  const v11Sha = JSON.parse(out1).v11_block_sha;
  assert.equal(sha(fs.readFileSync(V11)), v11Sha, 'the rev11-candidate block is untouched');

  const src = fs.readFileSync(V12, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/12');
  const caps = m.capabilities.filter(c => c.id === LINE_ENDS_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');

  const v11Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V11, 'utf8') + '})').runInNewContext({})(v11Api);
  const old = v11Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 1, 'the /12 build adds exactly one new capability');
});

test('CODE TABLE: a headEnd-only write builds the EndArrow with the exact measured codes (type triangle=5, w/len default med=1)', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) }); // pen already carries an EndArrow instance, so the ctor is discoverable
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied, ['line-head-end-set']);
  assert.equal(rawShape.spPrState.ln.headEnd.type, 5);
  assert.equal(rawShape.spPrState.ln.headEnd.w, 1);
  assert.equal(rawShape.spPrState.ln.headEnd.len, 1);
  assert.equal(rawShape.spPrState.ln.tailEnd, null, 'tailEnd untouched when only headEnd was requested');
});

test('CODE TABLE: every named type and every named size resolves to the measured numeric code, never guessed or alphabetical', () => {
  const TYPE = { none: 0, arrow: 1, diamond: 2, oval: 3, stealth: 4, triangle: 5 };
  const SIZE = { lg: 0, med: 1, sm: 2 };
  for (const [name, code] of Object.entries(TYPE)) {
    const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
    const eng = standardDoc(rawShape);
    const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: name, w: 'sm', len: 'lg' } });
    assert.equal(r.ok, true, `${name}: ${JSON.stringify(r)}`);
    assert.equal(rawShape.spPrState.ln.headEnd.type, code, name);
    assert.equal(rawShape.spPrState.ln.headEnd.w, SIZE.sm);
    assert.equal(rawShape.spPrState.ln.headEnd.len, SIZE.lg);
  }
  for (const [name, code] of Object.entries(SIZE)) {
    const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
    const eng = standardDoc(rawShape);
    const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'oval', w: name, len: name } });
    assert.equal(r.ok, true, `${name}: ${JSON.stringify(r)}`);
    assert.equal(rawShape.spPrState.ln.headEnd.w, code, name);
    assert.equal(rawShape.spPrState.ln.headEnd.len, code, name);
  }
});

test('width/length default to "med" (code 1) when omitted', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape.spPrState.ln.headEnd.w, 1);
  assert.equal(rawShape.spPrState.ln.headEnd.len, 1);
});

test('both headEnd and tailEnd in one call: both land, independently coded', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle', w: 'sm' }, tailEnd: { type: 'none', w: 'lg' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied.sort(), ['line-head-end-set', 'line-tail-end-set']);
  assert.equal(rawShape.spPrState.ln.headEnd.type, 5); assert.equal(rawShape.spPrState.ln.headEnd.w, 2);
  assert.equal(rawShape.spPrState.ln.tailEnd.type, 0); assert.equal(rawShape.spPrState.ln.tailEnd.w, 0);
});

test('an EXISTING spPr.ln is cloned (createDuplicate), never mutated in place -- the original ln object is untouched', () => {
  const originalLn = makeLn(new FakeEndArrow(3, 1, 1), null); // oval, pre-existing
  const rawShape = makeRawShape({ spPrLn: originalLn });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.notEqual(rawShape.spPrState.ln, originalLn, 'spPr.ln is now the CLONE, not the original object');
  assert.equal(originalLn.headEnd.type, 3, 'the ORIGINAL ln object is untouched (oval, unchanged)');
  assert.equal(rawShape.spPrState.ln.headEnd.type, 5, 'the new ln on the shape carries the written triangle');
});

test('WITNESS: a sibling shape two paragraphs away is completely untouched by a write on the target', () => {
  const targetRaw = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const witnessLn = makeLn(new FakeEndArrow(2, 1, 1), null); // diamond, pre-existing
  const witnessRaw = makeRawShape({ spPrLn: witnessLn });
  const anchor = makeParagraph('anchor');
  const targetPara = makeParagraph('', [makeApiShape(targetRaw)]);
  const witnessPara = makeParagraph('', [makeApiShape(witnessRaw)]);
  const eng = makeDoc([anchor, targetPara, witnessPara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(witnessRaw.spPrState.ln, witnessLn, 'the witness spPr.ln reference is untouched');
  assert.equal(witnessLn.headEnd.type, 2, 'the witness still carries its own, unrelated diamond arrowhead');
});

test('when spPr.ln is null, the new ln is built from the shape own computed pen (createDuplicate), never a namespace lookup', () => {
  const rawShape = makeRawShape({ spPrLn: null, penHead: new FakeEndArrow(1, 0, 2), penTail: new FakeEndArrow(4, 2, 0) });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, tailEnd: { type: 'none' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.notEqual(rawShape.spPrState.ln, null);
  assert.equal(rawShape.spPrState.ln.tailEnd.type, 0, 'the written value landed');
});

test('ANCHOR RESOLUTION: ambiguous anchor text (two matching paragraphs) refuses drawing-not-found-live, never guesses', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const a1 = makeParagraph('dup'); const a2 = makeParagraph('dup');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  const eng = makeDoc([a1, a2, shapePara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'dup', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ANCHOR RESOLUTION: anchor not found at all -- drawing-not-found-live', () => {
  const eng = standardDoc(makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) }));
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'does-not-exist', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ORDINAL WALK: a non-empty paragraph in between breaks the walk -- drawing-not-found-live, never skipping past it', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const anchor = makeParagraph('anchor');
  const notEmpty = makeParagraph('not empty');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  const eng = makeDoc([anchor, notEmpty, shapePara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 2, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ORDINAL WALK: a slot hosting TWO drawings (not exactly one) breaks the walk', () => {
  const rawShape1 = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const rawShape2 = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const anchor = makeParagraph('anchor');
  const twoShapesPara = makeParagraph('', [makeApiShape(rawShape1), makeApiShape(rawShape2)]);
  const eng = makeDoc([anchor, twoShapesPara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('not-a-line-shape: a resolved shape with no spPr at all', () => {
  const rawShape = makeRawShape({ noSpPr: true, penHead: new FakeEndArrow(0, 1, 1) });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'not-a-line-shape');
});

test('internal-missing: no raw object at all (private_GetImpl absent, no property fallback)', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const anchor = makeParagraph('anchor');
  const shapePara = makeParagraph('', [makeApiShape(rawShape, { noImpl: true })]);
  const eng = makeDoc([anchor, shapePara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('internal-missing NEG CONTROL: no existing-instance constructor AND no AscFormat.EndArrow global either -- never inventing a constructor', () => {
  const rawShape = makeRawShape({ spPrLn: null }); // no penHead/penTail either, no AscFormat injected
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

// GH #443 U2a review finding: the MAIN #443 case -- "put an arrow on a line that has none" -- has
// no existing EndArrow instance ANYWHERE to steal a constructor from. The fallback resolves the
// bare-identifier global AscFormat.EndArrow, CONSTRUCTOR-identity only (never a VALUE-name lookup
// -- that is the SmartArt-layout false-positive risk, a different axis entirely).
test('FALLBACK: a line with NO existing arrowhead at all resolves the EndArrow constructor from the bare AscFormat.EndArrow global, structurally confirmed (constructable, type/w/len fields present)', () => {
  const rawShape = makeRawShape({ spPrLn: null });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } }, { AscFormat: { EndArrow: FakeEndArrow } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape.spPrState.ln.headEnd.type, 5);
  assert.equal(rawShape.spPrState.ln.headEnd.w, 1);
  assert.equal(rawShape.spPrState.ln.headEnd.len, 1);
});

test('FALLBACK NEG CONTROL: the SAME no-existing-arrowhead line with AscFormat present but EndArrow NOT a function still refuses internal-missing', () => {
  const rawShape = makeRawShape({ spPrLn: null });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } }, { AscFormat: { EndArrow: 'not-a-function' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('FALLBACK NEG CONTROL: a constructor that builds an object missing a type/w/len field is rejected (structural check), not trusted on name alone', () => {
  function ShapelessCtor() { this.somethingElse = 1; }
  const rawShape = makeRawShape({ spPrLn: null });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } }, { AscFormat: { EndArrow: ShapelessCtor } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('FALLBACK: when the freshly-constructed instance exposes setType/setW/setLen, those setters are called (preferred over direct field assignment)', () => {
  function SetterEndArrow() { this.type = undefined; this.w = undefined; this.len = undefined; this.calls = []; }
  SetterEndArrow.prototype.setType = function (v) { this.type = v; this.calls.push('setType'); };
  SetterEndArrow.prototype.setW = function (v) { this.w = v; this.calls.push('setW'); };
  SetterEndArrow.prototype.setLen = function (v) { this.len = v; this.calls.push('setLen'); };
  const rawShape = makeRawShape({ spPrLn: null });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'oval', w: 'sm', len: 'lg' } }, { AscFormat: { EndArrow: SetterEndArrow } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape.spPrState.ln.headEnd.type, 3);
  assert.equal(rawShape.spPrState.ln.headEnd.w, 2);
  assert.equal(rawShape.spPrState.ln.headEnd.len, 0);
  assert.deepEqual(rawShape.spPrState.ln.headEnd.calls.sort(), ['setLen', 'setType', 'setW']);
});

test('internal-missing: no createDuplicate available on EITHER spPr.ln or the pen', () => {
  const brokenLn = { headEnd: new FakeEndArrow(0, 1, 1), tailEnd: null, setHeadEnd() {}, setTailEnd() {} }; // no createDuplicate
  const rawShape = { raw: { pen: brokenLn, spPr: { get ln() { return null; }, setLn() {} } } };
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('internal-missing: the duplicate has no setHeadEnd/setTailEnd', () => {
  const noSetterLn = { headEnd: new FakeEndArrow(0, 1, 1), tailEnd: null, createDuplicate() { return { headEnd: this.headEnd, tailEnd: this.tailEnd, createDuplicate: this.createDuplicate }; } };
  const rawShape = { raw: { pen: noSetterLn, spPr: { get ln() { return null; }, setLn() {} } } };
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('internal-missing: spPr has no setLn setter', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1), noSetLn: true });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('write-threw: the duplicated ln setHeadEnd throws', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const origCreateDup = makeLn;
  const anchor = makeParagraph('anchor');
  const throwingLn = { headEnd: new FakeEndArrow(0, 1, 1), tailEnd: null, createDuplicate() { return { headEnd: this.headEnd, tailEnd: this.tailEnd, setHeadEnd() { throw new Error('boom'); }, setTailEnd() {} }; } };
  const raw2 = { raw: { pen: throwingLn, spPr: { get ln() { return null; }, setLn() {} } } };
  const shapePara = makeParagraph('', [makeApiShape(raw2)]);
  const eng = makeDoc([anchor, shapePara]);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('readback-mismatch: a setLn that is accepted (no throw) but never actually persists the new ln', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  rawShape.raw.spPr.setLn = () => { /* accepted, but never actually stored -- the bug this readback exists to catch */ };
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'triangle' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.headEnd, null, 'spPr.ln was never actually updated, so the re-read sees nothing');
});

test('bad-args: missing afterParagraph/ordinal, neither headEnd nor tailEnd, bad types -- never any engine call', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const eng = standardDoc(rawShape);
  const cases = [
    {},
    { afterParagraph: 'anchor' },
    { afterParagraph: 'anchor', ordinal: 1 },
    { afterParagraph: 'anchor', ordinal: 0, headEnd: { type: 'arrow' } },
    { afterParagraph: 'anchor', ordinal: 1.5, headEnd: { type: 'arrow' } },
    { afterParagraph: '', ordinal: 1, headEnd: { type: 'arrow' } },
    { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'not-a-real-type' } },
    { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow', w: 'huge' } },
    { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow', len: 'huge' } },
    { afterParagraph: 'anchor', ordinal: 1, headEnd: 'not-an-object' },
    { afterParagraph: 'anchor', ordinal: 1, headEnd: {} },
  ];
  for (const args of cases) {
    const r = callLineEnds({ GetDocument: () => eng }, args);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.equal(rawShape.spPrState.ln, null, 'no write happened across any bad-args attempt');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const rawShape = makeRawShape({ penHead: new FakeEndArrow(0, 1, 1) });
  const eng = standardDoc(rawShape);
  const r = callLineEnds({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' }, extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(rawShape.spPrState.ln, null);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing the required methods', () => {
  const r1 = callLineEnds({ GetDocument: () => { throw new Error('boom'); } }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callLineEnds({ GetDocument: () => ({}) }, { afterParagraph: 'anchor', ordinal: 1, headEnd: { type: 'arrow' } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});
