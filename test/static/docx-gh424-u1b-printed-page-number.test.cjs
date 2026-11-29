'use strict';

// GH #424 U1b (offline): the PRINTED page number of `docx_rendered_objects` (`pageIndex[].pageNumber`: what the render's PAGE field printed vs what the SAVED package predicts from the section start + stored pgNumType start / fmt) and its join in `docx_reference_map`
// (`pageNumbers`, PAGE_NUMBER_DIFFERS). Fed with the REAL capture of the GH #424 U0b / U1a run (test/fixtures/gh424-u1b/<doc>/: the saved parts the reader needs -- document, relationships, settings, footers, notes -- and the word boxes of the real DS render).
// Every expected PRINTED token is derived HERE from the raw words (the token after `Page` on the marker line), every expected PREDICTED number is the documented numbering of the document -- never from the code under test.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { bodyOf, readFurniture } = require('../../src/server/docx-body-structure.cjs');
const Layout = require('../../src/server/docx-furniture-layout.cjs');
const { pairRendered } = require('../../src/server/docx-rendered-objects.cjs');
const { mapReference } = require('../../src/server/docx-reference-map.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh424-u1b');
const pkgOf = k => { const parts = { '[Content_Types].xml': 'x', '_rels/.rels': 'x' }; for (const n of fs.readFileSync(path.join(FX, k, 'parts.txt'), 'utf8').split('\n').filter(Boolean)) parts[n] = fs.readFileSync(path.join(FX, k, `part-${n.replace(/\//g, '__')}`)); return zipParts(parts); };
const wordsOf = k => JSON.parse(fs.readFileSync(path.join(FX, k, 'words.json'), 'utf8')).pages;
const MARKERS = ['PNFTRDEF', 'PNFTRTITLE', 'PNFTREVEN', 'PNFTRCPX', 'PNFTRFMT'];
/** the token after `Page` on the marker line of ONE page, from the raw words */
const rawPrinted = ws => { const hit = ws.find(w => MARKERS.some(m => String(w.text).startsWith(m))); if (!hit) return null; const line = ws.filter(w => Math.abs(w.yMin - hit.yMin) <= 2).sort((a, b) => a.xMin - b.xMin).map(w => String(w.text)); const at = line.indexOf('Page'); return at >= 0 && line[at + 1] !== undefined ? line[at + 1] : null; };
const answer = (k, wordPages = wordsOf(k)) => {
  const pkg = pkgOf(k); const pages = wordPages.map((p, i) => ({ page: i + 1, words: p.words, images: [], paths: [] }));
  return pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages, layout: Layout.layoutOf(pkg) });
};
const numbers = r => r.pageIndex.map(p => p.pageNumber);

// the documented numbering of each capture document (page by page)
const EXPECT = { pn_default: ['1', '2', '3'], pn_restart: ['1', '2', '1', '2'], pn_start7: ['7', '8', '9'], pn_titlepg: ['1', '2', '3', '1', '2'], pn_evenodd_restart: ['1', '2', '2', '3', '4'], pn_complex_field: ['1', '2'], pn_format: ['1', '2', 'i', 'ii'], pn_continue: ['1', '2', '5', '6'] };

test('the eight capture documents: printed (from the render) == the raw footer token, predicted (from the package) == the documented numbering, equal true, source render+package', () => {
  for (const [k, want] of Object.entries(EXPECT)) {
    const ns = numbers(answer(k)); assert.equal(ns.length, want.length, k);
    ns.forEach((n, i) => {
      assert.equal(n.printed, rawPrinted(wordsOf(k)[i].words), `${k} p${i + 1} printed`); assert.equal(n.printed, want[i], `${k} p${i + 1} printed vs documented`);
      assert.equal(n.predicted, want[i], `${k} p${i + 1} predicted`); assert.equal(n.equal, true, `${k} p${i + 1}`); assert.equal(n.source, 'render+package');
    });
  }
});

test('the format and the restart are carried: pn_format page 3 is the roman `i` (predictedNumber 1, format lowerRoman), pn_start7 page 1 is 7 (predictedNumber 7, no format)', () => {
  const f = numbers(answer('pn_format'))[2]; assert.deepEqual([f.printed, f.predicted, f.predictedNumber, f.format], ['i', 'i', 1, 'lowerRoman']);
  const s = numbers(answer('pn_start7'))[0]; assert.deepEqual([s.printed, s.predicted, s.predictedNumber, s.format], ['7', '7', 7, null]);
});

test('NEGATIVE: a footer that prints another number than the package predicts is equal:false on THAT page only (page 2 of pn_continue printed 9)', () => {
  const wp = JSON.parse(JSON.stringify(wordsOf('pn_continue'))); const w = wp[1].words; const hit = w.findIndex(x => x.text === 'Page'); assert.ok(hit >= 0 && /^\d+$/.test(w[hit + 1].text)); w[hit + 1].text = '9';
  const ns = numbers(answer('pn_continue', wp)); assert.deepEqual(ns.map(n => n.equal), [true, false, true, true]); assert.equal(ns[1].printed, '9'); assert.equal(ns[1].predicted, '2');
});

test('NEGATIVE: a page whose footer shows NO PAGE field has printed null + printedReason (not guessed), source package, equal null', () => {
  const wp = JSON.parse(JSON.stringify(wordsOf('pn_default'))); wp[0].words = wp[0].words.filter(x => !MARKERS.some(m => String(x.text).startsWith(m)) && x.text !== 'Page' && !/^\d+$/.test(x.text) || /^PNS/.test(x.text));
  const n = numbers(answer('pn_default', wp))[0]; assert.equal(n.printed, null); assert.equal(n.printedReason, 'NO_PAGE_FIELD_CLAIMED'); assert.equal(n.source, 'package'); assert.equal(n.equal, null); assert.equal(n.predicted, '1');
});

test('no layout read: the answer carries no pageNumber at all (absent, not a guess)', () => {
  const pkg = pkgOf('pn_default'); const pages = wordsOf('pn_default').map((p, i) => ({ page: i + 1, words: p.words, images: [], paths: [] }));
  const r = pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages }); assert.equal(r.pageIndex.every(p => !('pageNumber' in p)), true);
});

test('layout: pageNumbers continues without a start, restarts with one, formats per section; an undecided page -> section map or an unread package is a NAMED reason; formatPageNumber knows decimal / roman / letters and refuses the rest', () => {
  const lay = (...ss) => ({ sections: ss.map((s, i) => ({ index: i, ...s })) });
  const ok = { ok: true, startPage: [1, 3] };
  assert.deepEqual(Layout.pageNumbers(lay({ pgNumStartValue: null, pgNumFmt: null }, { pgNumStartValue: null, pgNumFmt: null }), ok, 4).pages.map(p => p.number), [1, 2, 3, 4]);
  assert.deepEqual(Layout.pageNumbers(lay({ pgNumStartValue: null, pgNumFmt: null }, { pgNumStartValue: 1, pgNumFmt: 'upperRoman' }), ok, 4).pages.map(p => p.formatted), ['1', '2', 'I', 'II']);
  assert.deepEqual(Layout.pageNumbers(lay({ pgNumStartValue: null, pgNumFmt: null }), { ok: false, reason: 'SECTION_BREAK_TYPE_CONTINUOUS' }, 2), { ok: false, reason: 'SECTION_BREAK_TYPE_CONTINUOUS' });
  assert.deepEqual(Layout.pageNumbers(lay({ pgNumFmt: null }), { ok: true, startPage: [1] }, 1), { ok: false, reason: 'PGNUM_NOT_READ' });
  assert.equal(Layout.pageNumbers(lay({ pgNumStartValue: null, pgNumFmt: 'chicago' }), { ok: true, startPage: [1] }, 1).pages[0].formatted, null);
  assert.deepEqual([4, 9, 14].map(n => Layout.formatPageNumber(n, 'lowerRoman')), ['iv', 'ix', 'xiv']); assert.deepEqual([1, 27].map(n => Layout.formatPageNumber(n, 'upperLetter')), ['A', 'AA']);
  assert.equal(Layout.formatPageNumber(0, null), null); assert.equal(Layout.formatPageNumber(3, 'bogus'), null);
});

// ---- the reference map join ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
const side = printed => ({ ok: true, bodyElementCount: 0, pageCount: printed.length, elements: [], pictures: [], drawings: [], furniture: [], unpairedRenderWords: { count: 0, words: [] }, pageIndex: printed.map((p, i) => ({ page: i + 1, pageNumber: { printed: p, predicted: p === null ? null : p, source: 'render', equal: null } })) });
const map = (ref, tgt) => mapReference({ body: [], docxTables: [], reference: side(ref), target: side(tgt) });

test('reference map: identical printed numbers are SAME; a deliberately shifted reference is DIFFERS with PAGE_NUMBER_DIFFERS on that page only; a side without the number is NOT_MEASURED', () => {
  const same = map(['1', '2', '3'], ['1', '2', '3']); assert.deepEqual(same.pageNumbers.map(x => x.status), ['SAME', 'SAME', 'SAME']); assert.equal(same.pageNumbers.some(x => x.flags), false);
  const shifted = map(['1', '3', '3'], ['1', '2', '3']); assert.deepEqual(shifted.pageNumbers.map(x => x.status), ['SAME', 'DIFFERS', 'SAME']); assert.deepEqual(shifted.pageNumbers[1], { page: 2, reference: '3', target: '2', targetPredicted: '2', status: 'DIFFERS', flags: ['PAGE_NUMBER_DIFFERS'] });
  const half = map(['1', null], ['1', '2']); assert.deepEqual(half.pageNumbers.map(x => x.status), ['SAME', 'NOT_MEASURED']);
});

test('reference map: no printed number on either side -> no pageNumbers key (the digest of a document without a PAGE field is unchanged); a roman reference vs a decimal target DIFFERS', () => {
  assert.equal('pageNumbers' in map([null, null], [null, null]), false);
  assert.equal(map(['i'], ['1']).pageNumbers[0].status, 'DIFFERS');
});
