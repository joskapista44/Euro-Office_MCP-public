'use strict';

/**
 * GH #483 U2b: offline tests for src/adapters/docx/noproof-xml.cjs -- a PURE, stored-package-only
 * parser (never a live-engine call), modeled on note-numbering-xml.cjs. v2 (a review finding): v1
 * was presence-only, correct for THIS product's own writes but WRONG for an arbitrary stored
 * document -- `w:noProof` is an ECMA-376 ST_OnOff flag, so `<w:noProof w:val="0"/>` is a genuine,
 * valid OFF. The RED CONTROL below proves the v1 mistake's own direction: it would have silently
 * inverted exactly this case.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { noProofOf, storedRunsIn, bodyLevelStoredRunsIn, findRunNoProof, reconcileRunNoProof } = require('../../src/adapters/docx/noproof-xml.cjs');

const docXml = (...paras) => `<w:document><w:body>${paras.join('')}</w:body></w:document>`;
const para = (...runs) => `<w:p>${runs.join('')}</w:p>`;
const runWithRPr = (text, rPrInner) => `<w:r><w:rPr>${rPrInner}</w:rPr><w:t>${text}</w:t></w:r>`;
const run = (text, { noProof = false } = {}) => runWithRPr(text, noProof ? '<w:noProof/>' : '');
const runNoRPr = text => `<w:r><w:t>${text}</w:t></w:r>`;

test('noProofOf: no <w:noProof> tag at all -> false', () => {
  assert.equal(noProofOf('<w:b/>'), false);
  assert.equal(noProofOf(''), false);
  assert.equal(noProofOf(undefined), false);
});

test('noProofOf: <w:noProof/> with NO w:val -> true (the ECMA-376 "present, no val" default)', () => {
  assert.equal(noProofOf('<w:noProof/>'), true);
});

test('noProofOf: w:val in 1/true/on (case-insensitive) -> true', () => {
  for (const v of ['1', 'true', 'TRUE', 'on', 'ON']) {
    assert.equal(noProofOf(`<w:noProof w:val="${v}"/>`), true, v);
  }
});

test('noProofOf: w:val in 0/false/off (case-insensitive) -> false -- the exact case the v1 presence-only reader got backwards', () => {
  for (const v of ['0', 'false', 'FALSE', 'off', 'OFF']) {
    assert.equal(noProofOf(`<w:noProof w:val="${v}"/>`), false, v);
  }
});

test('noProofOf: an unrecognized w:val -> the named sentinel "unrecognized-val", never silently coerced to true or false', () => {
  assert.equal(noProofOf('<w:noProof w:val="maybe"/>'), 'unrecognized-val');
});

test('storedRunsIn: a run with no <w:rPr> at all reads noProof:false, never a guessed true', () => {
  const xml = docXml(para(runNoRPr('plain')));
  const r = storedRunsIn(xml);
  assert.equal(r.length, 1);
  assert.deepEqual(r[0], { text: 'plain', runs: [{ text: 'plain', noProof: false, kind: 'text' }] });
});

test('storedRunsIn: a run whose rPr carries <w:noProof/> (no w:val) reads noProof:true', () => {
  const xml = docXml(para(run('marked', { noProof: true })));
  const r = storedRunsIn(xml);
  assert.equal(r[0].runs[0].noProof, true);
});

test('storedRunsIn: TWO runs in the SAME paragraph are read independently, in document order', () => {
  const xml = docXml(para(run('first', { noProof: true }), run('second', { noProof: false })));
  const r = storedRunsIn(xml);
  assert.equal(r.length, 1);
  assert.deepEqual(r[0].runs, [{ text: 'first', noProof: true, kind: 'text' }, { text: 'second', noProof: false, kind: 'text' }]);
  assert.equal(r[0].text, 'firstsecond', 'the paragraph\'s own text is every run\'s text, joined');
});

test('storedRunsIn: TWO paragraphs are read in document order, each with its own run list', () => {
  const xml = docXml(para(run('p1', { noProof: false })), para(run('p2', { noProof: true })));
  const r = storedRunsIn(xml);
  assert.equal(r.length, 2);
  assert.equal(r[0].runs[0].noProof, false);
  assert.equal(r[1].runs[0].noProof, true);
});

test('findRunNoProof: finds the run by its OWN text (not the paragraph\'s), across multiple runs/paragraphs', () => {
  const xml = docXml(para(run('alpha', { noProof: false }), run('beta', { noProof: true })), para(run('gamma', { noProof: false })));
  assert.equal(findRunNoProof(xml, 'alpha'), false);
  assert.equal(findRunNoProof(xml, 'beta'), true);
  assert.equal(findRunNoProof(xml, 'gamma'), false);
});

test('findRunNoProof: a run text that does not exist anywhere returns null, never a guessed false', () => {
  const xml = docXml(para(run('alpha', { noProof: false })));
  assert.equal(findRunNoProof(xml, 'does-not-exist'), null);
});

test('findRunNoProof: an empty/absent documentXml returns null (no paragraphs to search), never throws', () => {
  assert.equal(findRunNoProof('', 'anything'), null);
  assert.equal(findRunNoProof(undefined, 'anything'), null);
});

test('findRunNoProof: an unrecognized w:val surfaces through to the caller as "unrecognized-val", not coerced', () => {
  const xml = docXml(para(runWithRPr('odd', '<w:noProof w:val="maybe"/>')));
  assert.equal(findRunNoProof(xml, 'odd'), 'unrecognized-val');
});

// RED CONTROL: a REAL, valid ECMA-376 shape -- <w:noProof w:val="0"/> (e.g. a style-inherited
// noProof explicitly turned OFF on one run) -- must read false. A presence-only reader (this
// module's own v1 shape) would have read this as true, inverting a genuine OFF into an ON; this
// is the exact mistake the review caught, now pinned down by this test.
test('RED CONTROL: <w:noProof w:val="0"/> (a genuine, valid ECMA-376 OFF) reads false, never true -- presence alone must NOT decide it', () => {
  const xml = docXml(para(runWithRPr('oddly-attributed', '<w:noProof w:val="0"/>')));
  assert.equal(findRunNoProof(xml, 'oddly-attributed'), false, 'a real OFF value must read false, not be inverted by a presence-only check');
});

// NEG CONTROL: the untouched neighbor in GH #427's own injection fixture shape -- proves the
// parser does not leak a true from one run onto another in the same paragraph.
test('NEG CONTROL: a genuinely noProof-free neighbor run next to a marked one reads false, not leaked', () => {
  const xml = docXml(para(run('GH427 noProof injection target', { noProof: true }), run('GH427 noProof injection neighbor', { noProof: false })));
  assert.equal(findRunNoProof(xml, 'GH427 noProof injection target'), true);
  assert.equal(findRunNoProof(xml, 'GH427 noProof injection neighbor'), false);
});

/**
 * GH #483 U4: reconcileRunNoProof -- joins an ALREADY-BUILT read_formatting `blocks` array (the
 * SAME shape inventory.cjs's own attachTo() produces: paragraph/heading blocks with `.runs`, list
 * blocks with `.items`, each item itself carrying `.runs`) to the stored package's own run
 * sequence, POSITIONALLY, with a strict same-count-same-text check (no ordinal-per-text guessing).
 */
const liveRun = (text, format = {}) => ({ text, start: 0, end: text.length, format });
const paraBlock = (kind, ...runs) => ({ kind, runs });
const listBlock = (...itemRunLists) => ({ kind: 'list', items: itemRunLists.map(runs => ({ text: runs.map(r => r.text).join(''), runs })) });
const tableBlock = () => ({ kind: 'table', rows: [] });

test('reconcileRunNoProof: full positional match -- every run.format.noProof patched from the stored package', () => {
  const stored = docXml(para(run('alpha', { noProof: true })), para(run('beta', { noProof: false })));
  const blocks = [paraBlock('paragraph', liveRun('alpha', { bold: true })), paraBlock('heading', liveRun('beta'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.equal(rec.reason, null);
  assert.equal(rec.blocks[0].runs[0].format.noProof, true);
  assert.equal(rec.blocks[0].runs[0].format.bold, true, 'other format fields survive the patch untouched');
  assert.equal(rec.blocks[1].runs[0].format.noProof, false);
});

test('reconcileRunNoProof: list items are patched the SAME way as paragraph/heading blocks', () => {
  const stored = docXml(para(run('item one', { noProof: true })));
  const blocks = [listBlock([liveRun('item one')])];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.equal(rec.blocks[0].items[0].runs[0].format.noProof, true);
});

test('reconcileRunNoProof: a table block (no .runs, no .items with .runs) is passed through, never consulted for matching', () => {
  const stored = docXml(para(run('alpha', { noProof: true })));
  const blocks = [tableBlock(), paraBlock('paragraph', liveRun('alpha'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.deepEqual(rec.blocks[0], tableBlock(), 'the table block is carried through unchanged');
  assert.equal(rec.blocks[1].runs[0].format.noProof, true);
});

test('reconcileRunNoProof: an uncovered paragraph (runs: null, inventory.cjs\'s own "not provably covered" state) is skipped, never crashes', () => {
  const stored = docXml(para(run('alpha', { noProof: true })));
  const blocks = [{ kind: 'paragraph', runs: null }, paraBlock('paragraph', liveRun('alpha'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.equal(rec.blocks[0].runs, null);
  assert.equal(rec.blocks[1].runs[0].format.noProof, true);
});

// GH #483 U4 v2 (a maintainer's LIVE finding #ref): a table block (no .runs, no .items with .runs) is
// never consulted for matching -- and its OWN cell text is a real `<w:p>` nested inside `<w:tbl>`
// in the stored package, which `bodyLevelStoredRunsIn` now excludes so the counts still line up.
// v1 used the UNFILTERED `storedRunsIn` here, so any document containing a table reported a
// spurious `reconciled: false` -- this is that exact LIVE finding, fixed.
const tblCell = (...runs) => '<w:tbl><w:tr><w:tc>' + para(...runs) + '</w:tc></w:tr></w:tbl>';

test('reconcileRunNoProof: a table block is passed through unchanged, and its stored cell paragraph does not count against the match', () => {
  const stored = `<w:document><w:body>${tblCell(run('cell text', { noProof: true }))}${para(run('alpha', { noProof: true }))}</w:body></w:document>`;
  const blocks = [tableBlock(), paraBlock('paragraph', liveRun('alpha'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.deepEqual(rec.blocks[0], tableBlock(), 'the table block is carried through unchanged');
  assert.equal(rec.blocks[1].runs[0].format.noProof, true);
});

test('reconcileRunNoProof: a field-code stored paragraph (zero\'s other named risk) does not count against the match either', () => {
  const fieldPara = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
  const stored = `<w:document><w:body>${fieldPara}${para(run('alpha', { noProof: true }))}</w:body></w:document>`;
  // the field's own paragraph is uncovered live-side (attachTo() never trusts a non-run child), so
  // it never enters liveHolders either -- consistent with the field-code exclusion on the stored side.
  const blocks = [{ kind: 'paragraph', runs: null }, paraBlock('paragraph', liveRun('alpha'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.equal(rec.blocks[1].runs[0].format.noProof, true);
});

test('bodyLevelStoredRunsIn: excludes every <w:p> nested inside <w:tbl> and every <w:p> containing a field code, keeps the rest in document order', () => {
  const fieldPara = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>x</w:t></w:r></w:p>';
  const xml = `<w:document><w:body>${para(run('before'))}${tblCell(run('cell text'))}${fieldPara}${para(run('after'))}</w:body></w:document>`;
  const paras = bodyLevelStoredRunsIn(xml);
  assert.deepEqual(paras.map(p => p.text), ['before', 'after']);
});

test('reconcileRunNoProof: STRICT -- a run COUNT mismatch (an unsaved live edit added a run) refuses to patch ANYTHING, returns the SAME blocks reference, names both run-counts', () => {
  const stored = docXml(para(run('alpha', { noProof: true })));
  const blocks = [paraBlock('paragraph', liveRun('alpha'), liveRun('extra, unsaved'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, false);
  assert.match(rec.reason, /^live-document-differs-from-stored-package: run-count live=2 stored=1 first-diff-index=1 live-text="extra, unsaved" stored-text=<absent>$/);
  assert.equal(rec.blocks, blocks, 'no new allocation on a mismatch -- the exact input reference comes back');
});

test('reconcileRunNoProof: STRICT -- SAME count but a text mismatch at one position ALSO refuses (never a partial/ordinal-guessed patch), names the index and both texts', () => {
  const stored = docXml(para(run('alpha', { noProof: true }), run('beta', { noProof: false })));
  const blocks = [paraBlock('paragraph', liveRun('alpha'), liveRun('CHANGED since save'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, false);
  assert.match(rec.reason, /^live-document-differs-from-stored-package: run-count live=2 stored=2 first-diff-index=1 live-text="CHANGED since save" stored-text="beta"$/);
});

test('reconcileRunNoProof: a text mismatch longer than 40 chars is clipped in the reason, never the full string', () => {
  const longLive = 'x'.repeat(60);
  const stored = docXml(para(run('y'.repeat(60), { noProof: true })));
  const blocks = [paraBlock('paragraph', liveRun(longLive))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, false);
  assert.ok(rec.reason.includes(JSON.stringify('x'.repeat(40))), rec.reason);
  assert.ok(!rec.reason.includes(longLive), 'the full 60-char text must not appear unclipped');
});

test('reconcileRunNoProof: duplicate-text runs are matched by POSITION, not by a wrong first-match guess', () => {
  const stored = docXml(para(run('same', { noProof: true }), run('same', { noProof: false })));
  const blocks = [paraBlock('paragraph', liveRun('same'), liveRun('same'))];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true);
  assert.equal(rec.blocks[0].runs[0].format.noProof, true, 'first "same" run gets the first stored noProof value');
  assert.equal(rec.blocks[0].runs[1].format.noProof, false, 'second "same" run gets the second, independently');
});

test('reconcileRunNoProof: empty blocks array -- vacuously reconciled, nothing to patch', () => {
  const rec = reconcileRunNoProof(docXml(), []);
  assert.equal(rec.reconciled, true);
  assert.deepEqual(rec.blocks, []);
});

// ---- GH #483 U4 v3 (a maintainer's LIVE finding #ref): non-text runs (tab/br/fldChar/drawing/sym/ -------
// rsid-only) are real `<w:p>` content with NO <w:t> -- the live side never surfaces one of these
// as a holder's own `.runs` entry either, so v1 counted them on the STORED side only, inflating
// the run count with no live counterpart on every document that had one anywhere in its body. -----

const paraWith = (...rawRuns) => `<w:p>${rawRuns.join('')}${run('anchor text')}</w:p>`;
const tabRun = '<w:r><w:tab/></w:r>';
const brRun = '<w:r><w:br/></w:r>';
const fldCharRun = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
const drawingRun = '<w:r><w:drawing><wp:inline/></w:drawing></w:r>';
const symRun = '<w:r><w:sym w:font="Symbol" w:char="F0E0"/></w:r>';
const rsidOnlyRun = '<w:r><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:r>'; // no <w:t>, no recognized non-text element

test('classifyEmptyRun (via storedRunsIn): tab/br/fldChar/drawing/sym/rsid-only each get their OWN named kind, never lumped together', () => {
  const cases = [[tabRun, 'tab'], [brRun, 'br'], [fldCharRun, 'fldChar'], [drawingRun, 'drawing'], [symRun, 'sym'], [rsidOnlyRun, 'rsid-only']];
  for (const [rawRun, expectedKind] of cases) {
    const xml = docXml(paraWith(rawRun));
    const r = storedRunsIn(xml);
    assert.equal(r[0].runs[0].kind, expectedKind, rawRun);
    assert.equal(r[0].runs[0].text, '', 'every one of these has no <w:t> -- empty text');
  }
});

test('storedRunsIn: a run WITH text is always kind:"text", regardless of other rPr content', () => {
  const xml = docXml(para(run('hello', { noProof: true })));
  assert.equal(storedRunsIn(xml)[0].runs[0].kind, 'text');
});

// NOTE: fldChar is deliberately NOT mixed into these two tests -- a paragraph containing
// <w:fldChar> anywhere already triggers the EXISTING, separate whole-paragraph exclusion
// (hasFieldCode, v2) -- that is correct, unrelated behavior, not this test's own subject. The
// classification itself (fldChar -> kind:'fldChar') IS covered above, via plain `storedRunsIn`.

test('bodyLevelStoredRunsIn: excludes non-text runs (tab/br/drawing/sym/rsid-only) WITHIN an otherwise-kept paragraph, keeps the text runs, keeps the paragraph\'s own joined text unchanged', () => {
  const xml = docXml(`<w:p>${run('before ')}${tabRun}${brRun}${drawingRun}${symRun}${rsidOnlyRun}${run('after')}</w:p>`);
  const paras = bodyLevelStoredRunsIn(xml);
  assert.equal(paras.length, 1);
  assert.deepEqual(paras[0].runs.map(r => r.text), ['before ', 'after'], 'only the two text runs survive');
  assert.equal(paras[0].text, 'before after', 'the paragraph text is unchanged -- the excluded runs contributed nothing to it anyway');
});

test('reconcileRunNoProof: a document with tab/br/drawing/sym/rsid-only runs interspersed reconciles normally -- the EXACT shape of zero\'s LIVE finding #ref', () => {
  const stored = docXml(`<w:p>${run('alpha', { noProof: true })}${tabRun}${brRun}${drawingRun}${symRun}${rsidOnlyRun}${run('beta', { noProof: false })}</w:p>`);
  const blocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }, { text: 'beta', start: 5, end: 9, format: {} }] }];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true, rec.reason);
  assert.equal(rec.evidence, null);
  assert.equal(rec.blocks[0].runs[0].format.noProof, true);
  assert.equal(rec.blocks[0].runs[1].format.noProof, false);
});

// ---- internal tracker v2 (a maintainer's own LIVE finding, surfaced via a sibling harness's verifyDiag): ----
// `h.runs` (the RAW live holder run list `patchHolder` iterates) is NOT the same array `liveFlat`
// filters for the `samePositions` check -- a live EMPTY-text run (the module's own header comment
// named this "never observed" on the live side, but production proved otherwise) has no stored
// counterpart, yet v1's `patchHolder` consumed `storedFlat[i++]` for it anyway, shifting every
// later run's index and eventually reading `.noProof` off `undefined` -- a thrown exception, not a
// named refusal, in `read_formatting` on ANY live document with one.
test('RED CONTROL (internal tracker v2): a live holder whose .runs carries an empty-text entry, reverted to the pre-fix patchHolder, throws reading .noProof off undefined', () => {
  const stored = docXml(para(run('alpha', { noProof: true }), run('beta', { noProof: false })));
  const blocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }, { text: '', start: 5, end: 5, format: {} }, { text: 'beta', start: 5, end: 9, format: {} }] }];
  const src = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/noproof-xml.cjs'), 'utf8');
  const unfixed = src.replace(
    "const patchHolder = h => ({ ...h, runs: Object.freeze(h.runs.map(r => (r.text !== '' ? Object.freeze({ ...r, format: Object.freeze({ ...r.format, noProof: storedFlat[i++].noProof }) }) : r))) });",
    "const patchHolder = h => ({ ...h, runs: Object.freeze(h.runs.map(r => Object.freeze({ ...r, format: Object.freeze({ ...r.format, noProof: storedFlat[i++].noProof }) }))) });",
  );
  assert.notEqual(unfixed, src, 'the control must actually rewrite the module (the fixed line must be present verbatim)');
  const path = require('node:path'); const os = require('node:os');
  const tmp = path.join(os.tmpdir(), `noproof-xml-unfixed-${process.pid}-${Date.now()}.cjs`);
  // R3c: the module now requires a sibling (../../shared/xml-entities.cjs); the copy lives in the tmpdir, so its
  // relative requires are bound to the real module directory -- the rewritten patchHolder is the only change
  const dir = path.dirname(require.resolve('../../src/adapters/docx/noproof-xml.cjs'));
  require('node:fs').writeFileSync(tmp, unfixed.replace(/require\('(\.[^']+)'\)/g, (_m, r) => `require(${JSON.stringify(path.resolve(dir, r))})`));
  try {
    const { reconcileRunNoProof: unfixedReconcile } = require(tmp);
    assert.throws(() => unfixedReconcile(stored, blocks), /Cannot read propert(y|ies) of undefined/, 'the pre-fix shape throws on this exact input -- proves the RED is real, not assumed');
  } finally { require('node:fs').unlinkSync(tmp); delete require.cache[tmp]; }
});

test('reconcileRunNoProof: a live holder with an empty-text run (internal tracker v2, the fixed shape) reconciles the TEXT runs correctly and leaves the empty run\'s own format untouched', () => {
  const stored = docXml(para(run('alpha', { noProof: true }), run('beta', { noProof: false })));
  const blocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }, { text: '', start: 5, end: 5, format: { color: 'FF0000' } }, { text: 'beta', start: 5, end: 9, format: {} }] }];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true, rec.reason);
  assert.equal(rec.blocks[0].runs[0].format.noProof, true, 'alpha gets the FIRST stored run\'s noProof');
  assert.equal(rec.blocks[0].runs[1].format.noProof, undefined, 'the empty run is never assigned a noProof -- no stored run was ever counted for it');
  assert.equal(rec.blocks[0].runs[1].format.color, 'FF0000', 'the empty run\'s own, already-live-read format survives untouched');
  assert.equal(rec.blocks[0].runs[2].format.noProof, false, 'beta still gets the SECOND stored run\'s noProof, not shifted by the empty run');
});

test('reconcileRunNoProof: TWO empty-text runs in the same holder, interspersed, consume no storedFlat slots either -- the fix is not a one-empty-run special case', () => {
  const stored = docXml(para(run('alpha', { noProof: true }), run('beta', { noProof: false })));
  const blocks = [{ kind: 'paragraph', runs: [{ text: '', start: 0, end: 0, format: {} }, { text: 'alpha', start: 0, end: 5, format: {} }, { text: '', start: 5, end: 5, format: {} }, { text: 'beta', start: 5, end: 9, format: {} }] }];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, true, rec.reason);
  assert.equal(rec.blocks[0].runs[0].format.noProof, undefined);
  assert.equal(rec.blocks[0].runs[1].format.noProof, true);
  assert.equal(rec.blocks[0].runs[2].format.noProof, undefined);
  assert.equal(rec.blocks[0].runs[3].format.noProof, false);
});

test('reconcileRunNoProof: evidence.extraStoredRuns names up to 20 of the stored side\'s extra runs (paragraphIndex, clipped text, kind) when the stored side is genuinely longer', () => {
  // the live side never saw the SECOND paragraph at all (a genuine structural edit) -- a REAL
  // mismatch this fix must still catch, now with evidence pointing at exactly what's extra.
  const stored = docXml(para(run('alpha', { noProof: true })), para(run('a genuinely new paragraph the live side never saw', { noProof: false })));
  const blocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }] }];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, false);
  assert.ok(rec.evidence && Array.isArray(rec.evidence.extraStoredRuns));
  assert.equal(rec.evidence.extraStoredRuns.length, 1);
  assert.equal(rec.evidence.extraStoredRuns[0].paragraphIndex, 1);
  assert.equal(rec.evidence.extraStoredRuns[0].kind, 'text');
  assert.ok(rec.evidence.extraStoredRuns[0].text.length <= 42, 'clipped to 40 chars (plus the two JSON quote chars)');
});

test('reconcileRunNoProof: evidence.extraStoredRuns is capped at 20 entries, never unbounded', () => {
  const extraParas = Array.from({ length: 25 }, (_, i) => para(run(`extra paragraph number ${i}`, { noProof: false })));
  const stored = docXml(para(run('alpha', { noProof: true })), ...extraParas);
  const blocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }] }];
  const rec = reconcileRunNoProof(stored, blocks);
  assert.equal(rec.reconciled, false);
  assert.equal(rec.evidence.extraStoredRuns.length, 20);
});

test('reconcileRunNoProof: evidence is null when reconciled is true, and null on a same-length TEXT mismatch (nothing "extra" to list there)', () => {
  const okStored = docXml(para(run('alpha', { noProof: true })));
  const okBlocks = [{ kind: 'paragraph', runs: [{ text: 'alpha', start: 0, end: 5, format: {} }] }];
  assert.equal(reconcileRunNoProof(okStored, okBlocks).evidence, null);

  const mismatchStored = docXml(para(run('alpha', { noProof: true })));
  const mismatchBlocks = [{ kind: 'paragraph', runs: [{ text: 'CHANGED', start: 0, end: 7, format: {} }] }];
  const rec = reconcileRunNoProof(mismatchStored, mismatchBlocks);
  assert.equal(rec.reconciled, false);
  assert.equal(rec.evidence, null, 'equal counts, differing text -- nothing "extra" to enumerate');
});
