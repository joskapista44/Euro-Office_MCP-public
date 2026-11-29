'use strict';

/**
 * Bridge /17, capability docx.shape.textbox.autofit.write/v1 (parent GH #441 U-AF1/U-AF2) --
 * the REAL built block (rev17-candidate/bridge-block.js, derived from the
 * pinned rev16-candidate /16 block by build-rev17.py) run in a fake-engine vm. Offline gate only:
 * addressing (the SAME {afterParagraph, ordinal} walk shape-edit.cjs's own non-Bridge commandBody
 * already uses for every other set_textbox_layout field, reproduced independently here), the
 * measured write path (rawShape.setTextFitType, the AscFormat enum resolved BY NAME at call time,
 * never hardcoded), every named refusal, the readback, and the build's determinism and pin.
 * Whether the REAL engine behaves this way is the LIVE harness's question (a disposable,
 * dispatcher-run window) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V16 = path.join(DIR, 'rev16-candidate/bridge-block.js');
const V17 = path.join(DIR, 'rev17-candidate/bridge-block.js');
const AUTOFIT_ID = 'docx.shape.textbox.autofit.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

// the GH #441 AF1 v3 LIVE-measured enum VALUES: AscFormat.text_fit_No=0 / text_fit_Auto=1 /
// text_fit_NormAuto=2. The product NAME -> enum-KEY pairing (FIXED, the production host LIVE #ref -- the
// table was SWAPPED on shrinkText/resizeShape until this fix) is text_fit_No/text_fit_NormAuto/
// text_fit_Auto for none/shrinkText/resizeShape respectively: AF1 v4 probe Q_B_ROUNDS measured
// text_fit_Auto storing spAutoFit (= resizeShape) and text_fit_NormAuto storing normAutofit
// (= shrinkText).
const ASCFORMAT = Object.freeze({ text_fit_No: 0, text_fit_Auto: 1, text_fit_NormAuto: 2 });

function makeRawShape(opts = {}) {
  const state = { textFitType: opts.initial === undefined ? null : opts.initial };
  const raw = {};
  if (!opts.noSetter) raw.setTextFitType = v => { if (!opts.writeNoOp) state.textFitType = v; };
  if (!opts.noGetter) raw.getTextFitType = () => state.textFitType;
  if (opts.setterThrows) raw.setTextFitType = () => { throw new Error('boom'); };
  return { raw, state };
}

function makeApiShape(rawShape, opts = {}) {
  return {
    GetClassType: () => 'shape',
    private_GetImpl: opts.noImpl ? undefined : () => rawShape.raw,
    Drawing: opts.viaDrawing ? rawShape.raw : undefined,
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
  const src = fs.readFileSync(V17, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext(extraGlobals)(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callAutofit = (apiObj, args, extraGlobals) => { const r = bridgeOf(extraGlobals)(apiObj).write(AUTOFIT_ID, args); return JSON.parse(JSON.stringify(r)); };

// the standard fixture: anchor paragraph "anchor", one empty paragraph hosting one text-box
// shape, AscFormat injected as the global the manifest/handler itself looks up BY NAME.
function standardDoc(rawShape) {
  const anchor = makeParagraph('anchor');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  return makeDoc([anchor, shapePara]);
}
const withAscFormat = { AscFormat: ASCFORMAT };

test('build: deterministic, pinned /16 input, /17 patchVersion, ONE new capability advertised, the rev16-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev17-candidate/build-rev17.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V17));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev17-candidate/build-rev17.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V17)), after1);
  const v16Sha = JSON.parse(out1).v16_block_sha;
  assert.equal(sha(fs.readFileSync(V16)), v16Sha, 'the rev16-candidate block is untouched');

  const src = fs.readFileSync(V17, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/17');
  const caps = m.capabilities.filter(c => c.id === AUTOFIT_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');

  const v12Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V16, 'utf8') + '})').runInNewContext({})(v12Api);
  const old = v12Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 1, 'the /17 build adds exactly one new capability');
});

test('CODE TABLE: every product autofit name resolves the AscFormat enum BY NAME, never a hardcoded number', () => {
  const NAME_TO_ENUM = { none: 0, shrinkText: 2, resizeShape: 1 };
  for (const [name, code] of Object.entries(NAME_TO_ENUM)) {
    const rawShape = makeRawShape();
    const eng = standardDoc(rawShape);
    const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: name }, withAscFormat);
    assert.equal(r.ok, true, `${name}: ${JSON.stringify(r)}`);
    assert.deepEqual(r.value.applied, ['textbox-autofit-set']);
    assert.equal(r.value.autofit, name);
    assert.equal(rawShape.state.textFitType, code, name);
  }
});

test('CODE TABLE NEG CONTROL: a DIFFERENT numbering (not the measured 0/1/2) is still resolved correctly BY NAME, proving the lookup is never positional', () => {
  const shuffled = { text_fit_No: 9, text_fit_Auto: 7, text_fit_NormAuto: 5 };
  const rawShape = makeRawShape();
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'shrinkText' }, { AscFormat: shuffled });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape.state.textFitType, 5, 'resolved text_fit_NormAuto by name, not the GH #441 AF1 v3 measured value 2');
});

test('ANCHOR RESOLUTION: ambiguous anchor text (two matching paragraphs) refuses drawing-not-found-live, never guesses', () => {
  const rawShape = makeRawShape();
  const a1 = makeParagraph('dup'); const a2 = makeParagraph('dup');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  const eng = makeDoc([a1, a2, shapePara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'dup', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ANCHOR RESOLUTION: anchor not found at all -- drawing-not-found-live', () => {
  const eng = standardDoc(makeRawShape());
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'does-not-exist', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ORDINAL WALK: a non-empty paragraph in between breaks the walk -- drawing-not-found-live, never skipping past it', () => {
  const rawShape = makeRawShape();
  const anchor = makeParagraph('anchor');
  const notEmpty = makeParagraph('not empty');
  const shapePara = makeParagraph('', [makeApiShape(rawShape)]);
  const eng = makeDoc([anchor, notEmpty, shapePara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 2, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ORDINAL WALK: a slot hosting TWO drawings (not exactly one) breaks the walk', () => {
  const rawShape1 = makeRawShape(); const rawShape2 = makeRawShape();
  const anchor = makeParagraph('anchor');
  const twoShapesPara = makeParagraph('', [makeApiShape(rawShape1), makeApiShape(rawShape2)]);
  const eng = makeDoc([anchor, twoShapesPara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'drawing-not-found-live');
});

test('ORDINAL WALK: ordinal 2 correctly skips past a FIRST matching slot to the second', () => {
  const rawShape1 = makeRawShape(); const rawShape2 = makeRawShape();
  const anchor = makeParagraph('anchor');
  const slot1 = makeParagraph('', [makeApiShape(rawShape1)]);
  const slot2 = makeParagraph('', [makeApiShape(rawShape2)]);
  const eng = makeDoc([anchor, slot1, slot2]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 2, autofit: 'shrinkText' }, withAscFormat);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape1.state.textFitType, null, 'ordinal 1 shape untouched');
  assert.equal(rawShape2.state.textFitType, 2, 'ordinal 2 shape written');
});

test('FALLBACK: the raw object is reached via the Drawing property when private_GetImpl is absent (the GH #441 AF1 probe own measured source)', () => {
  const rawShape = makeRawShape();
  const anchor = makeParagraph('anchor');
  const shapePara = makeParagraph('', [makeApiShape(rawShape, { noImpl: true, viaDrawing: true })]);
  const eng = makeDoc([anchor, shapePara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'resizeShape' }, withAscFormat);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(rawShape.state.textFitType, 1);
});

test('internal-missing: no raw object at all (private_GetImpl absent, no property fallback matches)', () => {
  const rawShape = makeRawShape();
  const anchor = makeParagraph('anchor');
  const shapePara = makeParagraph('', [makeApiShape(rawShape, { noImpl: true })]);
  const eng = makeDoc([anchor, shapePara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('not-a-textbox: the resolved raw object has no setTextFitType/getTextFitType at all', () => {
  const rawShape = makeRawShape({ noSetter: true, noGetter: true });
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'not-a-textbox');
});

test('internal-missing: AscFormat global is absent entirely -- never invented, never falls back to a string', () => {
  const rawShape = makeRawShape();
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }); // no extraGlobals
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
  assert.equal(rawShape.state.textFitType, null, 'no write happened');
});

test('internal-missing: AscFormat is present but the named enum property is not a number (e.g. undefined, or a string)', () => {
  const rawShape = makeRawShape();
  const eng = standardDoc(rawShape);
  const r1 = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'shrinkText' }, { AscFormat: {} });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'internal-missing');
  const r2 = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'shrinkText' }, { AscFormat: { text_fit_Auto: 'normAutofit' } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'internal-missing');
});

test('write-threw: setTextFitType throws', () => {
  const rawShape = makeRawShape({ setterThrows: true });
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('readback-mismatch: setTextFitType is accepted (no throw) but never actually persists the new value', () => {
  const rawShape = makeRawShape({ writeNoOp: true, initial: 2 }); // starts as shrinkText (text_fit_NormAuto), write is a silent no-op
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(r.observed.textFitType, 2, 'the re-read sees the UNCHANGED prior value, never a guessed success');
});

test('WITNESS: a sibling text box two paragraphs away is completely untouched by a write on the target', () => {
  const targetRaw = makeRawShape();
  const witnessRaw = makeRawShape({ initial: 1 }); // pre-existing resizeShape (text_fit_Auto)
  const anchor = makeParagraph('anchor');
  const targetPara = makeParagraph('', [makeApiShape(targetRaw)]);
  const witnessPara = makeParagraph('', [makeApiShape(witnessRaw)]);
  const eng = makeDoc([anchor, targetPara, witnessPara]);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(witnessRaw.state.textFitType, 1, 'the witness shape is unchanged');
});

test('bad-args: missing afterParagraph/ordinal/autofit, bad types, an unknown autofit name -- never any engine call', () => {
  const rawShape = makeRawShape();
  const eng = standardDoc(rawShape);
  const cases = [
    {},
    { afterParagraph: 'anchor' },
    { afterParagraph: 'anchor', ordinal: 1 },
    { afterParagraph: 'anchor', ordinal: 0, autofit: 'none' },
    { afterParagraph: 'anchor', ordinal: 1.5, autofit: 'none' },
    { afterParagraph: '', ordinal: 1, autofit: 'none' },
    { afterParagraph: 'anchor', ordinal: 1, autofit: 'not-a-real-name' },
    { afterParagraph: 'anchor', ordinal: 1, autofit: 'normAutofit' }, // the OOXML name, not the product's own
    { afterParagraph: 'anchor', ordinal: 1, autofit: 1 },
    { afterParagraph: 'anchor', ordinal: 1 }, // autofit entirely absent
  ];
  for (const args of cases) {
    const r = callAutofit({ GetDocument: () => eng }, args, withAscFormat);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.equal(rawShape.state.textFitType, null, 'no write happened across any bad-args attempt');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const rawShape = makeRawShape();
  const eng = standardDoc(rawShape);
  const r = callAutofit({ GetDocument: () => eng }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none', extra: 1 }, withAscFormat);
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(rawShape.state.textFitType, null);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing the required methods', () => {
  const r1 = callAutofit({ GetDocument: () => { throw new Error('boom'); } }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callAutofit({ GetDocument: () => ({}) }, { afterParagraph: 'anchor', ordinal: 1, autofit: 'none' }, withAscFormat);
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});
