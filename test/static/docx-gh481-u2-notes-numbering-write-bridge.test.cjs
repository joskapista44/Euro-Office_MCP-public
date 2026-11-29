'use strict';

/**
 * GH #481 U2 (parent #370): the word /10 Bridge capability docx.notes.numbering.write/v1 -- the
 * REAL built block (rev10c-candidate/bridge-block.js, derived from the pinned rev10b-candidate /10
 * block by build-rev10c.py) run in a fake-engine vm. Offline gate only: section vs document scope
 * dispatch to the right raw setters, enum resolution against the engine's OWN Asc.* objects (never
 * a hardcoded number), the readback self-check, every named refusal, the build's determinism and
 * pin. Whether the REAL engine behaves this way is the LIVE harness's question (prod /7 refusal +
 * the the production host /10 window for the real write) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V10B = path.join(DIR, 'rev10b-candidate/bridge-block.js');
const V10C = path.join(DIR, 'rev10c-candidate/bridge-block.js');
const ID = 'docx.notes.numbering.write/v1';
const READ_ID = 'docx.notes.numbering.read/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

const FAKE_ASC = {
  c_oAscNumberingFormat: { Decimal: 0, UpperRoman: 1, LowerRoman: 2, UpperLetter: 3, LowerLetter: 4 },
  c_oAscFootnoteRestart: { Continuous: 0, EachSect: 1, EachPage: 2 },
  // GH #481 U2f (LIVE-measured, production DS /7): a SHARED enum across both kinds, but its own
  // DocEnd=1 does NOT describe endnote's measured behaviour (1 persists as endnote 'sectEnd', not
  // 'docEnd') -- the fixture carries it for completeness/documentation only; the fake engine below
  // does not consult it (the real engine's own Set/GetFootnotePos/EndnotePos never did either --
  // the write/read mapping is the MEASURED table, not a lookup against this enum).
  c_oAscFootnotePos: { BeneathText: 0, DocEnd: 1, PageBottom: 2, SectEnd: 3 },
};

const NOTE_SETTER_FIELDS = [
  ['SetFootnoteNumFormat', 'GetFootnoteNumFormat', 'FootnoteNumFormat'],
  ['SetFootnoteNumStart', 'GetFootnoteNumStart', 'FootnoteNumStart'],
  ['SetFootnoteNumRestart', 'GetFootnoteNumRestart', 'FootnoteNumRestart'],
  ['SetFootnotePos', 'GetFootnotePos', 'FootnotePos'],
  ['SetEndnoteNumFormat', 'GetEndnoteNumFormat', 'EndnoteNumFormat'],
  ['SetEndnoteNumStart', 'GetEndnoteNumStart', 'EndnoteNumStart'],
  ['SetEndnoteNumRestart', 'GetEndnoteNumRestart', 'EndnoteNumRestart'],
  ['SetEndnotePos', 'GetEndnotePos', 'EndnotePos'],
];

function makeSectionRaw(idx, log, opts = {}) {
  const state = {};
  for (const [, , key] of NOTE_SETTER_FIELDS) state[key] = `orig-${key}`;
  const raw = {};
  for (const [setName, getName, key] of NOTE_SETTER_FIELDS) {
    if (opts.missing !== setName) {
      raw[setName] = v => {
        log.push(`sec${idx}.${setName}(${JSON.stringify(v)})`);
        if (opts.throwOn === setName) throw new Error('boom');
        state[key] = opts.readbackWrongOn === setName ? '__WRONG__' : v;
      };
    }
    if (opts.missing !== getName) raw[getName] = () => state[key];
  }
  return raw;
}

function makeDocRaw(log, opts = {}) {
  const state = { footnote: { NumFormat: -1, NumStart: -1, NumRestart: -1, Pos: 'orig-fn' }, endnote: { NumFormat: -1, NumStart: -1, NumRestart: -1, Pos: 'orig-en' } };
  const raw = {};
  for (const kind of ['Footnote', 'Endnote']) {
    const getName = `Get${kind}Pr`, setName = `Set${kind}Pr`;
    if (opts.missing !== getName) raw[getName] = () => { log.push(`doc.${getName}()`); return Object.assign({}, state[kind.toLowerCase()]); };
    if (opts.missing !== setName) {
      raw[setName] = (sample, all) => {
        log.push(`doc.${setName}(${JSON.stringify(sample)},${all})`);
        if (opts.throwOn === setName) throw new Error('boom');
        if (opts.readbackWrongOn === setName) return; // silently does not persist -- the readback must catch this
        state[kind.toLowerCase()] = Object.assign({}, sample);
      };
    }
  }
  return raw;
}

function fakeEngine({ sectionCount = 2, sectionOpts = {}, docOpts = {}, noPrivateGetImpl = false } = {}) {
  const log = [];
  const sections = [];
  for (let i = 0; i < sectionCount; i += 1) {
    const raw = makeSectionRaw(i, log, sectionOpts);
    sections.push(noPrivateGetImpl ? { Section: raw } : { private_GetImpl: () => raw });
  }
  const docRaw = makeDocRaw(log, docOpts);
  const doc = { GetSections: () => sections, private_GetImpl: () => docRaw };
  const api = { GetDocument: () => doc };
  return { Api: api, Asc: FAKE_ASC, log, sections, docRaw };
}

function bridgeOf(eng) {
  const src = fs.readFileSync(V10C, 'utf8');
  new vm.Script('(function(Api, Asc){' + src + '})').runInNewContext({})(eng.Api, eng.Asc);
  return eng.Api.GetEuroOfficeBridge();
}
const call = (eng, args) => { const r = bridgeOf(eng).write(ID, args); return JSON.parse(JSON.stringify(r)); };
const readCall = (eng, args) => { const r = bridgeOf(eng).read(READ_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, pinned input, /10 patchVersion unchanged, TWO new capabilities advertised (WRITE + its U2b companion READ), the rev10b files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev10c-candidate/build-rev10c.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V10C));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev10c-candidate/build-rev10c.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V10C)), after1);
  const v10bSha = JSON.parse(out1).v10b_block_sha;
  assert.equal(sha(fs.readFileSync(V10B)), v10bSha, 'the rev10b block is untouched');
  const m = bridgeOf(fakeEngine()).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/10');
  const caps = m.capabilities.filter(c => c.id === ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');
  const readCaps = m.capabilities.filter(c => c.id === READ_ID);
  assert.equal(readCaps.length, 1); assert.equal(readCaps[0].kind, 'READ'); assert.equal(readCaps[0].mutation, 'NO');
  const v10bIds = new vm.Script('(function(Api){' + fs.readFileSync(V10B, 'utf8') + '})');
  const A = { GetDocument: () => null }; v10bIds.runInNewContext({})(A);
  const old = A.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 2, 'the extended build adds exactly two new capabilities');
});

test('section scope, footnote: all four fields -- the section raw setters are called with the enum-resolved codes, readback matches, applied/fields correct', () => {
  const eng = fakeEngine();
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 1, fields: { numFmt: 'upperRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied, ['note-numbering-section-set']);
  assert.deepEqual(r.value.fields.sort(), ['numFmt', 'numRestart', 'numStart', 'pos']);
  assert.ok(eng.log.includes('sec1.SetFootnoteNumFormat(1)'), eng.log.join(' | ')); // UpperRoman = 1 in FAKE_ASC
  assert.ok(eng.log.includes('sec1.SetFootnoteNumStart(3)'));
  assert.ok(eng.log.includes('sec1.SetFootnoteNumRestart(1)')); // EachSect = 1
  assert.ok(eng.log.includes('sec1.SetFootnotePos(0)'), eng.log.join(' | ')); // GH #481 U2f: beneathText -> 0 (measured)
  assert.equal(eng.log.some(l => l.indexOf('Endnote') >= 0), false, 'footnote scope never touches the Endnote setters');
  assert.equal(eng.log.some(l => l.indexOf('sec0.') >= 0), false, 'only the targeted section (1) is touched -- section 0 is untouched');
});

test('section scope, endnote: the Endnote setter family is used, never Footnote', () => {
  const eng = fakeEngine();
  const r = call(eng, { scope: 'section', kind: 'endnote', sectionIndex: 0, fields: { numFmt: 'decimal', pos: 'docEnd' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.ok(eng.log.includes('sec0.SetEndnoteNumFormat(0)')); // Decimal = 0
  assert.ok(eng.log.includes('sec0.SetEndnotePos(0)'), eng.log.join(' | ')); // GH #481 U2f: endnote docEnd -> 0 (measured -- NOT the shared enum's DocEnd=1)
  assert.equal(eng.log.some(l => l.indexOf('Footnote') >= 0), false);
});

// ---- GH #481 U2f (LIVE-measured, production DS /7): pos resolves to a MEASURED numeric code,
// kind-dependent -- a raw OOXML string passed straight through (the pre-fix behaviour) echoes
// back faithfully in-session but never survives the save/serialize step. RED/GREEN per kind,
// write side first. ----

test('RED/GREEN, footnote pos: both valid values resolve to their measured numeric code (beneathText->0, pageBottom->2), never the raw string', () => {
  const eng1 = fakeEngine();
  call(eng1, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { pos: 'beneathText' } });
  assert.ok(eng1.log.includes('sec0.SetFootnotePos(0)'), eng1.log.join(' | '));
  const eng2 = fakeEngine();
  call(eng2, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { pos: 'pageBottom' } });
  assert.ok(eng2.log.includes('sec0.SetFootnotePos(2)'), eng2.log.join(' | '));
});

test('RED/GREEN, endnote pos: both valid values resolve to their measured numeric code (docEnd->0, sectEnd->3) -- docEnd is 0, NOT the shared enum\'s DocEnd=1 (the engine\'s own divergence, named)', () => {
  const eng1 = fakeEngine();
  call(eng1, { scope: 'section', kind: 'endnote', sectionIndex: 0, fields: { pos: 'docEnd' } });
  assert.ok(eng1.log.includes('sec0.SetEndnotePos(0)'), eng1.log.join(' | '));
  const eng2 = fakeEngine();
  call(eng2, { scope: 'section', kind: 'endnote', sectionIndex: 0, fields: { pos: 'sectEnd' } });
  assert.ok(eng2.log.includes('sec0.SetEndnotePos(3)'), eng2.log.join(' | '));
});

test('NEGATIVE CONTROL: a pos value that is valid for the OTHER kind (footnote "beneathText" requested for endnote, or endnote "sectEnd" requested for footnote) is unsupported-pos-value, refused BEFORE any engine write -- never a guessed code', () => {
  const eng1 = fakeEngine();
  const r1 = call(eng1, { scope: 'section', kind: 'endnote', sectionIndex: 0, fields: { pos: 'beneathText' } });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'unsupported-pos-value');
  assert.equal(eng1.log.length, 0, 'no engine call was made before the refusal');
  const eng2 = fakeEngine();
  const r2 = call(eng2, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { pos: 'sectEnd' } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'unsupported-pos-value');
  assert.equal(eng2.log.length, 0);
});

test('document scope, pos: the plain-data sample\'s Pos is set to the measured numeric code too, not the raw string', () => {
  const eng = fakeEngine();
  const r = call(eng, { scope: 'document', kind: 'endnote', fields: { pos: 'sectEnd' } });
  assert.equal(r.ok, true, JSON.stringify(r));
  const setCall = eng.log.find(l => l.startsWith('doc.SetEndnotePr('));
  assert.match(setCall, /"Pos":3/, setCall);
});

test('read, pos: the SAME numeric code resolves to a DIFFERENT name per kind (code 1 -> footnote "docEnd", endnote "sectEnd") -- the measured divergence, not the shared enum\'s own naming', () => {
  const eng = fakeEngine();
  eng.sections[0].private_GetImpl().GetFootnotePos = () => 1;
  eng.sections[0].private_GetImpl().GetEndnotePos = () => 1;
  const r = readCall(eng, { scope: 'section', sectionIndex: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.footnote.pos, 'docEnd');
  assert.equal(r.value.endnote.pos, 'sectEnd');
});

test('NEGATIVE CONTROL: read, pos -- an out-of-range numeric code (4) or a non-number resolves to null, never a guessed name, for either kind', () => {
  const eng = fakeEngine();
  eng.sections[0].private_GetImpl().GetFootnotePos = () => 4;
  eng.sections[0].private_GetImpl().GetEndnotePos = () => 'not-a-number';
  const r = readCall(eng, { scope: 'section', sectionIndex: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.footnote.pos, null);
  assert.equal(r.value.endnote.pos, null);
});

test('document scope: the plain-data sample is mutated and passed to Set{Footnote,Endnote}Pr(sample, true) -- the measured apply-to-every-section mechanism', () => {
  const eng = fakeEngine();
  const r = call(eng, { scope: 'document', kind: 'footnote', fields: { numFmt: 'lowerRoman', numStart: 5 } });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied, ['note-numbering-document-set']);
  const setCall = eng.log.find(l => l.startsWith('doc.SetFootnotePr('));
  assert.ok(setCall, eng.log.join(' | '));
  assert.match(setCall, /"NumFormat":2/); // LowerRoman = 2
  assert.match(setCall, /"NumStart":5/);
  assert.match(setCall, /,true\)$/, 'the second argument is true -- apply to every section');
  assert.equal(eng.log.some(l => l.indexOf('Endnote') >= 0), false);
});

test('scope "section" without sectionIndex, or scope "document" with one, is bad-args (product-schema-level refusal is a different layer -- this handler refuses it too, defensively)', () => {
  const eng1 = fakeEngine();
  assert.equal(call(eng1, { scope: 'section', kind: 'footnote', fields: { numFmt: 'decimal' } }).reason, 'bad-args');
  const eng2 = fakeEngine();
  assert.equal(call(eng2, { scope: 'document', sectionIndex: 0, kind: 'footnote', fields: { numFmt: 'decimal' } }).reason, 'bad-args');
});

test('an unresolvable numFmt/numRestart value is refused BEFORE any engine write -- never a guessed code', () => {
  const eng1 = fakeEngine();
  const r1 = call(eng1, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numFmt: 'ordinalText' } });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'unsupported-numfmt-value');
  assert.equal(eng1.log.length, 0, 'no engine call was made before the refusal');
  const eng2 = fakeEngine();
  const r2 = call(eng2, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numRestart: 'bogus' } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'unsupported-numrestart-value');
  assert.equal(eng2.log.length, 0);
});

test('an out-of-range sectionIndex is refused, named, before touching any section', () => {
  const eng = fakeEngine({ sectionCount: 2 });
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 5, fields: { numStart: 1 } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'section-index-out-of-range');
  assert.equal(eng.log.length, 0);
});

test('a missing setter on the raw object is internal-missing, named -- never silently skipped', () => {
  const eng = fakeEngine({ sectionOpts: { missing: 'SetFootnoteNumStart' } });
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 2 } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
});

test('the raw object is truly unreachable (no private_GetImpl AND none of the fallback properties) -- internal-missing, both scopes', () => {
  const eng1 = fakeEngine();
  eng1.sections[0] = {}; // neither private_GetImpl nor Section/Pr/SectPr/Internal
  const r1 = call(eng1, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 1 } });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'internal-missing');
  const eng2 = fakeEngine();
  eng2.Api.GetDocument = () => ({ GetSections: () => [{}] }); // the document itself has no raw-access path at all
  const r2 = call(eng2, { scope: 'document', kind: 'footnote', fields: { numStart: 1 } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'internal-missing');
});
test('a fallback property (no private_GetImpl, but a named fallback IS present) still resolves -- the fallback chain is not decorative', () => {
  const eng = fakeEngine({ noPrivateGetImpl: true });
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 4 } });
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('a setter that throws is write-threw, named (fail-closed: some fields may already be written)', () => {
  const eng = fakeEngine({ sectionOpts: { throwOn: 'SetFootnotePos' } });
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { pos: 'pageBottom' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('a readback mismatch (the engine silently did not persist the write) is readback-mismatch, named -- never a false SATISFIED', () => {
  const eng1 = fakeEngine({ sectionOpts: { readbackWrongOn: 'SetFootnoteNumStart' } });
  const r1 = call(eng1, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 7 } });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'readback-mismatch');
  const eng2 = fakeEngine({ docOpts: { readbackWrongOn: 'SetFootnotePr' } });
  const r2 = call(eng2, { scope: 'document', kind: 'footnote', fields: { numStart: 7 } });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'readback-mismatch');
});

test('a getter missing on the raw object does NOT fail the readback check for that field -- it is simply not checkable, not a mismatch (the write itself already succeeded or threw on its own terms)', () => {
  const eng = fakeEngine({ sectionOpts: { missing: 'GetFootnoteNumStart' } });
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 9 } });
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('an unsupported top-level arg field is unsupported-property (the IMPL wrapper allowlist, defensive -- the product schema is the primary gate)', () => {
  const eng = fakeEngine();
  const r = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 1 }, bogus: 'x' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
});

test('malformed args (missing scope/kind/fields, an unknown field name inside fields, a non-integer numStart) are all bad-args, before any engine call', () => {
  const cases = [
    { kind: 'footnote', sectionIndex: 0, fields: { numStart: 1 } }, // missing scope
    { scope: 'section', sectionIndex: 0, fields: { numStart: 1 } }, // missing kind
    { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: {} }, // empty fields
    { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { bogus: 1 } }, // unknown field key
    { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 1.5 } }, // not an integer
    { scope: 'section', kind: 'footnote', sectionIndex: 0, fields: { numStart: 0 } }, // not positive
  ];
  for (const args of cases) {
    const eng = fakeEngine();
    const r = call(eng, args);
    assert.equal(r.ok, false, JSON.stringify(args));
    assert.equal(r.reason, 'bad-args', JSON.stringify(args));
    assert.equal(eng.log.length, 0, JSON.stringify(args));
  }
});

test('read, section scope: a write then a read round-trips the enum-resolved names (REVERSE of the write side PascalCase lookup)', () => {
  const eng = fakeEngine();
  const w = call(eng, { scope: 'section', kind: 'footnote', sectionIndex: 1, fields: { numFmt: 'upperRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' } });
  assert.equal(w.ok, true, JSON.stringify(w));
  const r = readCall(eng, { scope: 'section', sectionIndex: 1 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.footnote, { numFmt: 'upperRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' });
  assert.equal(r.value.endnote.numFmt, null, 'the untouched endnote fields read null, never a guessed default');
});

test('read, document scope: a write then a read round-trips through the plain-data Get{Footnote,Endnote}Pr() sample', () => {
  const eng = fakeEngine();
  const w = call(eng, { scope: 'document', kind: 'endnote', fields: { numFmt: 'lowerLetter', numStart: 9 } });
  assert.equal(w.ok, true, JSON.stringify(w));
  const r = readCall(eng, { scope: 'document' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.endnote.numFmt, 'lowerLetter');
  assert.equal(r.value.endnote.numStart, 9);
});

test('read: an enum code with no matching key resolves to null, never a guessed name', () => {
  const eng = fakeEngine();
  eng.sections[0].private_GetImpl().GetFootnoteNumFormat = () => 999; // no such key in FAKE_ASC
  const r = readCall(eng, { scope: 'section', sectionIndex: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.footnote.numFmt, null);
});

test('read: bad-args, section-index-out-of-range, internal-missing, and an unsupported top-level field -- all named, before any mutation (read makes none anyway)', () => {
  const eng1 = fakeEngine();
  assert.equal(readCall(eng1, { scope: 'bogus' }).reason, 'bad-args');
  assert.equal(readCall(eng1, { scope: 'section' }).reason, 'bad-args'); // missing sectionIndex
  assert.equal(readCall(eng1, { scope: 'document', sectionIndex: 0 }).reason, 'bad-args');
  const eng2 = fakeEngine({ sectionCount: 2 });
  assert.equal(readCall(eng2, { scope: 'section', sectionIndex: 9 }).reason, 'section-index-out-of-range');
  const eng3 = fakeEngine();
  eng3.sections[0] = {};
  assert.equal(readCall(eng3, { scope: 'section', sectionIndex: 0 }).reason, 'internal-missing');
  const eng4 = fakeEngine();
  assert.equal(readCall(eng4, { scope: 'section', sectionIndex: 0, bogus: 'x' }).reason, 'unsupported-property');
});
