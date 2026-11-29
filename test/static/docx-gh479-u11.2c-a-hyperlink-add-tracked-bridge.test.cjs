'use strict';

/**
 * GH #479 U11.2c-A step 1 (parent #467): the word /10 Bridge capability docx.hyperlink.add.tracked.write/v1 -- the REAL built block (rev10b-candidate/bridge-block.js) run in a fake-engine vm. Offline gate only: the
 * ORDER of the engine calls (the paragraph selected, the tracked deletion BEFORE the new linked run, the compiled-Pr restore with the track flag OFF and back ON, the explicit insertion mark, the restore once more),
 * the Lang carried with its Val ONLY on a COPY, every named refusal BEFORE the first write, the build's determinism. Whether the REAL engine does what LIVE q-v121 measured with the equivalent body
 * (reject_all == before, accept_all == the track-OFF link) is the LIVE harness's question -- nothing here claims it.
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
const ID = 'docx.hyperlink.add.tracked.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
const PARA = 'GH479U112CA the whole paragraph';
const URL = 'https://example.test/add';

function fakeEngine({ track = true, selected = PARA, noFirstRun = false, noCompiled = false, linkNull = false, removeThrows = false, twoParas = false, noParaPr = false } = {}) {
  const log = []; const state = { track };
  const lang = { Val: 'en-US', EastAsia: 'en-US', Bidi: 'ar-SA', Copy() { return Object.assign({}, this); } };
  const compiled = { Copy() { return Object.assign({}, this); }, Bold: false, Lang: lang, FontFamily: 'Arial', CS: false, RFonts: 'Arial' };
  const direct = { Copy() { return this; }, RFonts: 'Arial' };
  const firstRaw = { Get_TextPr: () => direct, ...(noCompiled ? {} : { Get_CompiledPr: () => compiled }) };
  const firstEl = { GetClassType: () => 'run', GetText: () => PARA, Run: firstRaw };
  const range = { Select: () => log.push('range.Select'), };
  const runs = [{ Set_Pr: p => log.push(`link.Set_Pr(track=${state.track},lang.val=${p.Lang && p.Lang.Val},eastAsia=${p.Lang && p.Lang.EastAsia},bidi=${p.Lang && p.Lang.Bidi},family=${p.FontFamily})`), Set_RStyle: v => log.push(`link.Set_RStyle(${v})`) }];
  const link = { Content: runs, SetReviewType: (t, b) => log.push(`link.SetReviewType(${t},${b},track=${state.track})`) };
  const D = { Remove: (...a) => { if (removeThrows) throw new Error('boom'); log.push(`D.Remove(${a.join(',')},track=${state.track})`); }, GetSelectedText: () => selected, Get_Styles: () => ({ GetDefaultHyperlink: () => 'HLSTYLE' }),
    Controller: { AddHyperlink: p => { log.push(`AddHyperlink(${p.Value}|${p.ToolTip}|${p.Text}|textPr=${p.TextPr === direct ? 'direct' : 'other'},track=${state.track})`); return linkNull ? null : link; } } };
  const para = { GetClassType: () => 'paragraph', GetText: () => PARA + '\r\n', GetRange: (a, b) => { log.push(`para.GetRange(${a},${b})`); return range; }, GetElementsCount: () => (noFirstRun ? 0 : 1), GetElement: () => firstEl,
    Paragraph: { Get_TextPr: () => { if (noParaPr) throw new Error('no pr'); return direct; }, Get_ParaContentPos: () => ({}) } };
  const els = twoParas ? [para, para] : [para];
  const doc = { Document: D, GetElementsCount: () => els.length, GetElement: i => els[i], IsTrackRevisions: () => state.track, SetTrackRevisions: v => { log.push(`track=${v}`); state.track = v; } };
  return { Api: { GetDocument: () => doc }, log, state, lang };
}
function bridgeOf(eng) { const src = fs.readFileSync(V10B, 'utf8'); new vm.Script('(function(Api){' + src + '})').runInNewContext({})(eng.Api); return eng.Api.GetEuroOfficeBridge(); }
const call = (eng, args) => JSON.parse(JSON.stringify(bridgeOf(eng).write(ID, args)));

test('build: deterministic, pinned input, /10 patchVersion unchanged, BOTH tracked link capabilities advertised as TARGETED WRITEs, every earlier capability still advertised', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev10b-candidate/build-rev10b.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V10B));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev10b-candidate/build-rev10b.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V10B)), after1);
  assert.equal(JSON.parse(out1).v10_block_sha, '8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279');
  const m = bridgeOf(fakeEngine()).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/10');
  for (const id of [ID, 'docx.hyperlink.remove.tracked.write/v1']) { const c = m.capabilities.filter(x => x.id === id); assert.equal(c.length, 1, id); assert.equal(c[0].kind, 'WRITE'); assert.equal(c[0].mutation, 'TARGETED'); }
  const A = { GetDocument: () => null }; new vm.Script('(function(Api){' + fs.readFileSync(path.join(DIR, 'rev10-candidate/bridge-block.js'), 'utf8') + '})').runInNewContext({})(A);
  const old = A.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 2);
});
test('write: the paragraph is selected, the tracked deletion comes BEFORE the new linked run, the compiled-Pr restore runs with track OFF (Lang with its Val ONLY, FontFamily dropped), the insertion mark with track ON, the restore once more', () => {
  const eng = fakeEngine();
  const r = call(eng, { text: PARA, url: URL });
  assert.equal(r.ok, true, JSON.stringify(r)); assert.deepEqual(r.value.applied, ['link-added-tracked']);
  const L = eng.log; const idx = k => L.findIndex(x => x.startsWith(k));
  assert.ok(idx('range.Select') < idx('D.Remove') && idx('D.Remove') < idx('AddHyperlink') && idx('AddHyperlink') < idx('link.Set_Pr') && idx('link.Set_Pr') < idx('link.SetReviewType'), L.join(' | '));
  assert.equal(L.find(x => x.startsWith('D.Remove')), 'D.Remove(1,false,false,true,track=true)', 'the deletion is a TRACKED one');
  assert.equal(L.find(x => x.startsWith('AddHyperlink')), `AddHyperlink(${URL}|${URL}|${PARA}|textPr=direct,track=true)`, 'the tooltip defaults to the url, the text properties are the first run direct ones');
  const sets = L.filter(x => x.startsWith('link.Set_Pr'));
  assert.equal(sets.length, 2, 'the restore runs before AND after the insertion mark');
  for (const s of sets) assert.ok(s.includes('track=false') && s.includes('lang.val=en-US') && s.includes('eastAsia=undefined') && s.includes('bidi=undefined') && s.includes('family=undefined'), s);
  assert.equal(L.find(x => x.startsWith('link.SetReviewType')), 'link.SetReviewType(2,true,track=true)');
  assert.equal(eng.state.track, true, 'the track flag is left ON for the caller bracket');
  assert.equal(eng.lang.EastAsia, 'en-US', 'the run\'s OWN compiled Lang object is never touched (the filter works on a copy)');
  assert.ok(L.includes('link.Set_RStyle(HLSTYLE)'));
});
test('a tooltip is passed through; the property restore falls back to the direct Pr when no compiled Pr exists', () => {
  const eng = fakeEngine({ noCompiled: true });
  const r = call(eng, { text: PARA, url: URL, tooltip: 'tip' }); assert.equal(r.ok, true);
  assert.ok(eng.log.some(x => x.startsWith(`AddHyperlink(${URL}|tip|`)));
});
test('NEG refusals, each named, BEFORE the first write: track mode OFF, bad args, no such paragraph, two such paragraphs, no text properties readable at all, a selection that does not equal the target', () => {
  const none = (eng, args, reason) => { const r = call(eng, args); assert.equal(r.ok, false); assert.equal(r.reason, reason, JSON.stringify(r)); assert.equal(eng.log.some(x => x.startsWith('D.Remove') || x.startsWith('AddHyperlink')), false, `${reason}: no write`); };
  none(fakeEngine({ track: false }), { text: PARA, url: URL }, 'track-mode-off');
  none(fakeEngine(), { text: '', url: URL }, 'bad-args'); none(fakeEngine(), { text: PARA }, 'bad-args'); none(fakeEngine(), { text: PARA, url: URL, tooltip: 5 }, 'bad-args');
  none(fakeEngine(), { text: 'no such paragraph', url: URL }, 'target-not-found');
  none(fakeEngine({ twoParas: true }), { text: PARA, url: URL }, 'target-ambiguous');
  none(fakeEngine({ noFirstRun: true, noParaPr: true }), { text: PARA, url: URL }, 'internal-missing');
  none(fakeEngine({ selected: 'something else' }), { text: PARA, url: URL }, 'selection-mismatch');
  assert.equal(call(fakeEngine(), { text: PARA, url: URL, extra: 1 }).reason, 'unsupported-property');
});
test('post-write failures are named and the track flag is never left off: a throwing Remove, a null link', () => {
  const t = fakeEngine({ removeThrows: true }); const a = call(t, { text: PARA, url: URL });
  assert.equal(a.ok, false); assert.equal(a.reason, 'write-threw'); assert.equal(t.state.track, true);
  const n = fakeEngine({ linkNull: true }); const b = call(n, { text: PARA, url: URL });
  assert.equal(b.ok, false); assert.equal(b.reason, 'add-hyperlink-null'); assert.equal(n.state.track, true);
});
test('no usable first run is NOT a refusal by itself: the paragraph-position text properties are the fallback (the measured technique does the same); the compiled restore then falls back to them too', () => {
  const eng = fakeEngine({ noFirstRun: true });
  const r = call(eng, { text: PARA, url: URL }); assert.equal(r.ok, true, JSON.stringify(r));
  assert.ok(eng.log.some(x => x.startsWith('AddHyperlink(') && x.includes('textPr=direct')));
});
