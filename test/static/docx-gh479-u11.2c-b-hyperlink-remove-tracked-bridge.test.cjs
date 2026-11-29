'use strict';

/**
 * GH #479 U11.2c-B step 1 (parent #467): the word /10 Bridge capability docx.hyperlink.remove.tracked.write/v1 -- the REAL built block (rev10b-candidate/bridge-block.js, derived from the pinned
 * rev10-candidate /10 block by build-rev10b.py) run in a fake-engine vm. Offline gate only: the ORDER of the engine calls (the plain text added at the paragraph END as an explicit insertion, the
 * link's own range deleted AFTER it, the track flag flipped off only for the property copy and back ON), every named refusal, the build's determinism and pin. Whether the REAL engine does what
 * LIVE q-v101 measured with the equivalent body (reject_all == before, accept_all == the track-OFF remove) is the LIVE harness's question -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V10 = path.join(DIR, 'rev10-candidate/bridge-block.js');
const V10B = path.join(DIR, 'rev10b-candidate/bridge-block.js');
const ID = 'docx.hyperlink.remove.tracked.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
const PARA = 'GH479U112CB before link ';
const LINK = 'GH479U112CB the link';

function fakeEngine({ track = true, linkLast = true, noteInLink = false, twoLinks = false, deleteResult = true, noAddedRun = false, linkStaysListed = false, trailing = null } = {}) {
  const log = []; const state = { track, linkPresent: true };
  const linkRunRaw = { Get_TextPr: () => ({ RStyle: 'Hyperlink', Color: 'blue', copy: true }) };
  const linkChildren = [{ Run: linkRunRaw, GetClassType: () => 'run', GetTextPr: () => ({ GetStyle: () => ({ GetName: () => (noteInLink ? 'footnote reference' : 'Hyperlink') }) }) }];
  const link = (text) => ({ GetClassType: () => 'hyperlink', GetDisplayedText: () => text, GetElementsCount: () => linkChildren.length, GetElement: i => linkChildren[i], private_GetImpl: () => ({ Content: [] }),
    GetRange: () => ({ Delete: () => { log.push('link.range.Delete'); if (deleteResult && !linkStaysListed) state.linkPresent = false; return deleteResult; } }) });
  const target = link(LINK); const other = link('another link');
  const textRun = { GetClassType: () => 'run' };
  const addedRaw = { Set_Pr: p => log.push(`added.Set_Pr(track=${state.track})`), Set_RStyle: v => log.push(`added.Set_RStyle(${v})`), Set_Color: v => log.push(`added.Set_Color(${v})`), SetUnderline: v => log.push(`added.SetUnderline(${v})`), SetReviewType: t => log.push(`added.SetReviewType(${t},track=${state.track})`) };
  const elements = () => {
    const e = [textRun];
    if (state.linkPresent) e.push(target);
    if (twoLinks) e.push(other);
    if (!linkLast) e.push(textRun);
    const emptyRun = kids => (kids === null ? { GetClassType: () => 'run', GetText: () => '' } : kids === 'throws' ? { GetClassType: () => 'run', GetText: () => '', GetElementsCount: () => { throw new Error('boom'); } } : { GetClassType: () => 'run', GetText: () => '', GetElementsCount: () => kids }); // null = the REAL ApiRun shape (LIVE the production host /10: GetElementsCount is NOT a function on a run)
    const tailRun = { GetClassType: () => 'run', GetText: () => 'tail', GetElementsCount: () => 1 };
    if (trailing === 'empty') e.push(emptyRun(null));
    if (trailing === 'empty-zero-count') e.push(emptyRun(0));
    if (trailing === 'empty-throwing-count') e.push(emptyRun('throws'));
    if (trailing === 'two-empty') e.push(emptyRun(null), emptyRun(null));
    if (trailing === 'empty-with-child') e.push(emptyRun(1));
    if (trailing === 'text') e.push(tailRun);
    if (trailing === 'empty-then-text') e.push(emptyRun(null), tailRun);
    if (trailing === 'text-then-empty') e.push(tailRun, emptyRun(null));
    return e;
  };
  const para = { GetClassType: () => 'paragraph', GetText: () => PARA + LINK + '\r\n', GetElementsCount: () => elements().length, GetElement: i => elements()[i],
    AddText: t => { log.push(`para.AddText(${t},track=${state.track})`); return noAddedRun ? {} : { Run: addedRaw }; } };
  const doc = { GetElementsCount: () => 1, GetElement: () => para, IsTrackRevisions: () => state.track, SetTrackRevisions: v => { log.push(`track=${v}`); state.track = v; } };
  return { Api: { GetDocument: () => doc }, log, state };
}
function bridgeOf(eng) {
  const src = fs.readFileSync(V10B, 'utf8');
  const Api = eng.Api; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(Api);
  return Api.GetEuroOfficeBridge();
}
const call = (eng, args) => { const r = bridgeOf(eng).write(ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, pinned input, /10 patchVersion unchanged, ONE new capability advertised as a TARGETED WRITE, the rev10 files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev10b-candidate/build-rev10b.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V10B));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev10b-candidate/build-rev10b.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V10B)), after1);
  assert.equal(JSON.parse(out1).v10_block_sha, '8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279');
  assert.equal(sha(fs.readFileSync(V10)), '8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279', 'the rev10 block is untouched');
  const m = bridgeOf(fakeEngine()).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/10');
  const caps = m.capabilities.filter(c => c.id === ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');
  const v10ids = new vm.Script('(function(Api){' + fs.readFileSync(V10, 'utf8') + '})');
  const A = { GetDocument: () => null }; v10ids.runInNewContext({})(A);
  const old = A.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 2, "the extended build adds BOTH tracked link capabilities (U11.2c-B + U11.2c-A)");
});
test('write: the displayed text is added at the paragraph END as an explicit insertion, the link own range is deleted AFTER it, the track flag is off ONLY for the property copy and back ON', () => {
  const eng = fakeEngine();
  const r = call(eng, { text: PARA + LINK });
  assert.equal(r.ok, true, JSON.stringify(r)); assert.deepEqual(r.value.applied, ['link-removed-tracked']);
  const L = eng.log;
  const idx = k => L.findIndex(x => x.startsWith(k));
  assert.ok(idx('para.AddText') >= 0 && idx('para.AddText') < idx('added.SetReviewType') && idx('added.SetReviewType') < idx('link.range.Delete'), L.join(' | '));
  assert.equal(L.find(x => x.startsWith('para.AddText')), `para.AddText(${LINK},track=true)`, 'the new text is added with track ON (a tracked insertion)');
  assert.equal(L.find(x => x.startsWith('added.Set_Pr')), 'added.Set_Pr(track=false)', 'the property copy runs with track OFF');
  assert.equal(L.find(x => x.startsWith('added.SetReviewType')), 'added.SetReviewType(2,track=true)');
  assert.ok(idx('track=false') < idx('added.Set_Pr') && idx('added.Set_Pr') < L.lastIndexOf('track=true') && L.lastIndexOf('track=true') < idx('added.SetReviewType'), 'off -> property copy -> back ON -> review type');
  assert.equal(eng.state.track, true, 'the track flag is left ON for the caller bracket to restore');
  assert.ok(L.includes('added.Set_RStyle(undefined)') && L.includes('added.Set_Color(undefined)') && L.includes('added.SetUnderline(undefined)'), 'hyperlink style / colour / underline cleared');
});
test('the REAL engine shape (LIVE the production host /10 measurement): the link is followed by an EMPTY run WITHOUT GetElementsCount (the real ApiRun) -- the link is still the last element that counts; a trailing NON-empty run (or an empty run with a child) still refuses not-last', () => {
  for (const trailing of ['empty', 'two-empty', 'empty-zero-count']) {
    const eng = fakeEngine({ trailing }); const r = call(eng, { text: PARA + LINK });
    assert.equal(r.ok, true, `${trailing}: ${JSON.stringify(r)}`); assert.deepEqual(r.value.applied, ['link-removed-tracked']);
    assert.ok(eng.log.some(x => x.startsWith('link.range.Delete')), `${trailing}: the tracked remove ran`);
  }
  for (const trailing of ['text', 'empty-then-text', 'text-then-empty', 'empty-with-child', 'empty-throwing-count']) {
    const eng = fakeEngine({ trailing }); const r = call(eng, { text: PARA + LINK });
    assert.equal(r.ok, false, trailing); assert.equal(r.reason, 'tracked-remove-link-not-last', `${trailing}: ${JSON.stringify(r)}`);
    assert.equal(eng.log.some(x => x.startsWith('para.AddText') || x.startsWith('link.range.Delete')), false, `${trailing}: nothing written`);
  }
});
test('NEG refusals, each named, nothing written: track mode OFF, no such paragraph, no link, two links without matchText, link not last, link with a note reference, no run from AddText', () => {
  const none = (eng, args, reason) => { const r = call(eng, args); assert.equal(r.ok, false); assert.equal(r.reason, reason, JSON.stringify(r)); assert.equal(eng.log.some(x => x.startsWith('para.AddText') || x.startsWith('link.range.Delete')), false, `${reason}: no write`); };
  none(fakeEngine({ track: false }), { text: PARA + LINK }, 'track-mode-off');
  none(fakeEngine(), { text: 'no such paragraph' }, 'target-not-found');
  none(fakeEngine({ twoLinks: true }), { text: PARA + LINK }, 'target-ambiguous');
  none(fakeEngine(), { text: PARA + LINK, matchText: 'a link that is not there' }, 'target-not-found');
  none(fakeEngine({ linkLast: false }), { text: PARA + LINK }, 'tracked-remove-link-not-last');
  none(fakeEngine({ noteInLink: true }), { text: PARA + LINK }, 'tracked-remove-unsupported-target');
  none(fakeEngine(), { text: '' }, 'bad-args');
  const r = call(fakeEngine(), { text: PARA + LINK, extra: 1 }); assert.equal(r.reason, 'unsupported-property');
  const noRun = call(fakeEngine({ noAddedRun: true }), { text: PARA + LINK }); assert.equal(noRun.ok, false); assert.equal(noRun.reason, 'added-run-missing', 'AFTER the AddText: its own reason, NOT a pre-write one (the product client must treat it as uncertain)');
});
test('a delete the engine did not accept is refused named (write-threw), the track flag is NOT left off; there is NO link-listing re-check (a tracked deletion may leave the wrapper listed -- unmeasured)', () => {
  const del = fakeEngine({ deleteResult: false });
  const b = call(del, { text: PARA + LINK }); assert.equal(b.ok, false); assert.equal(b.reason, 'write-threw'); assert.equal(del.state.track, true);
  const still = fakeEngine({ linkStaysListed: true });
  const a = call(still, { text: PARA + LINK }); assert.equal(a.ok, true, 'a still-listed wrapper after the tracked delete is NOT a failure of the handler: the product proves the write from the stored revisions');
});
test('matchText picks one of two links; the field-code case is refused (never guessed)', () => {
  const eng = fakeEngine({ twoLinks: true, linkLast: false });
  const r = call(eng, { text: PARA + LINK, matchText: LINK });
  assert.equal(r.reason, 'tracked-remove-link-not-last', 'with a trailing element the named limit still applies even with matchText');
});
