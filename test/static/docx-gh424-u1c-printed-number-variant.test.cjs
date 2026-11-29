'use strict';

// GH #424 U1c (offline): the even / odd header-footer variant of a page is decided by the PRINTED page NUMBER (the stored pgNumType restart), not the physical page index (Layout.pageRule + docx_rendered_objects furniture `expectedVariant`).
// The real capture pn_evenodd_restart (test/fixtures/gh424-u1b/) stores NO even footer and NO evenAndOddHeaders, so the variant switch is DERIVED here from it, and says so: the package gets `evenAndOddHeaders` + an `even` footer part (footer2), and the word boxes of the pages whose PRINTED number is even
// show the even marker instead of the default one -- what a renderer that follows the printed number draws. The expected variants are derived from the documented numbering (1 2 | 2 3 4), never from the code under test.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { bodyOf, readFurniture } = require('../../src/server/docx-body-structure.cjs');
const Layout = require('../../src/server/docx-furniture-layout.cjs');
const { pairRendered } = require('../../src/server/docx-rendered-objects.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh424-u1b', 'pn_evenodd_restart');
const rd = f => fs.readFileSync(path.join(FX, f), 'utf8');
const NUMBERS = [1, 2, 2, 3, 4]; // the printed number of physical pages 1..5 (section 0: 1 2, section 1 restarts at 2: 2 3 4)

/** the fixture package; `evenSwitch` adds evenAndOddHeaders + an even footer part referenced by section 0 (inherited by section 1) */
function pkgOf(evenSwitch) {
  const parts = { '[Content_Types].xml': 'x', '_rels/.rels': 'x' };
  for (const n of rd('parts.txt').split('\n').filter(Boolean)) parts[n] = rd(`part-${n.replace(/\//g, '__')}`);
  if (evenSwitch) {
    parts['word/settings.xml'] = parts['word/settings.xml'].replace('</w:settings>', '<w:evenAndOddHeaders/></w:settings>');
    parts['word/document.xml'] = parts['word/document.xml'].replace('<w:footerReference w:type="default" r:id="rId8"/>', '<w:footerReference w:type="default" r:id="rId8"/><w:footerReference w:type="even" r:id="rId99"/>');
    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels'].replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/></Relationships>');
    parts['word/footer2.xml'] = parts['word/footer1.xml'].replace(/PNFTRDEF/g, 'PNFTREVEN');
  }
  return zipParts(parts);
}
/** the word pages of the render: the default marker on odd printed numbers, the EVEN marker where the printed number is even */
function wordPages(evenOnPrintedEven) {
  const pages = JSON.parse(rd('words.json')).pages;
  return pages.map((p, i) => ({ page: i + 1, images: [], paths: [], words: p.words.map(w => (evenOnPrintedEven && NUMBERS[i] % 2 === 0 && w.text === 'PNFTRDEF' ? { ...w, text: 'PNFTREVEN' } : w)) }));
}
const run = (pkg, pages) => pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages, layout: Layout.layoutOf(pkg) });
const footers = r => r.furniture.filter(f => f.kind === 'footer').sort((a, b) => a.page - b.page);

test('the restarted section: the PRINTED number decides even / odd -- physical pages 2, 3, 5 (printed 2, 2, 4) are `even`, 1 and 4 (printed 1, 3) are `default`; the claimed part agrees, no VARIANT_UNEXPECTED, no variantReason', () => {
  const f = footers(run(pkgOf(true), wordPages(true)));
  assert.deepEqual(f.map(x => x.expectedVariant), NUMBERS.map(n => (n % 2 === 0 ? 'even' : 'default')));
  assert.deepEqual(f.map(x => x.variant), f.map(x => x.expectedVariant)); assert.equal(f.some(x => x.flags || x.variantReason), false);
});

test('NEGATIVE (the physical-index rule would be wrong here): physical page 3 is ODD but its printed number is even -> `even`; physical page 4 is EVEN but printed 3 -> `default`', () => {
  const f = footers(run(pkgOf(true), wordPages(true)));
  assert.equal(f[2].expectedVariant, 'even'); assert.equal(f[3].expectedVariant, 'default');
});

test('NEGATIVE: a render that follows the PHYSICAL index (even marker on physical pages 2 and 4) is flagged VARIANT_UNEXPECTED exactly where it disagrees with the printed-number rule (pages 3, 4, 5)', () => {
  const pages = JSON.parse(rd('words.json')).pages.map((p, i) => ({ page: i + 1, images: [], paths: [], words: p.words.map(w => ((i + 1) % 2 === 0 && w.text === 'PNFTRDEF' ? { ...w, text: 'PNFTREVEN' } : w)) }));
  const f = footers(run(pkgOf(true), pages));
  assert.deepEqual(f.map(x => !!(x.flags && x.flags.includes('VARIANT_UNEXPECTED'))), [false, false, true, true, true]); // p2 agrees; p3, p4, p5 disagree
});

test('without the even switch the restarting package is decided (default everywhere) -- the PAGE_NUMBER_START reason is gone where the numbers are decidable; the real capture itself carries no even footer', () => {
  const f = footers(run(pkgOf(false), wordPages(false)));
  assert.deepEqual(f.map(x => x.expectedVariant), ['default', 'default', 'default', 'default', 'default']); assert.equal(f.some(x => x.variantReason), false);
});

test('pageRule: a restarting package WITHOUT `numbers` stays undecided PAGE_NUMBER_START; a `numbers` answer that is not ok hands over ITS reason; a package with no stated start is decided by the physical page as before', () => {
  const sec = (o = {}) => ({ header: {}, footer: {}, titlePg: false, type: null, pgNumStart: false, ...o });
  const restart = { sections: [sec(), sec({ pgNumStart: true })], evenAndOdd: true }; const starts = { ok: true, startPage: [1, 3] };
  assert.deepEqual(Layout.pageRule(restart, starts, 3), { section: null, variant: null, reason: 'PAGE_NUMBER_START' });
  assert.deepEqual(Layout.pageRule(restart, starts, 3, { ok: false, reason: 'PGNUM_NOT_READ' }), { section: null, variant: null, reason: 'PGNUM_NOT_READ' });
  const plain = { sections: [sec()], evenAndOdd: true }; assert.equal(Layout.pageRule(plain, { ok: true, startPage: [1] }, 2).variant, 'even'); assert.equal(Layout.pageRule(plain, { ok: true, startPage: [1] }, 3).variant, 'default');
  const nums = { ok: true, pages: [{ number: 1 }, { number: 2 }, { number: 2 }, { number: 3 }] }; assert.equal(Layout.pageRule(restart, starts, 3, nums).variant, 'even'); assert.equal(Layout.pageRule(restart, starts, 4, nums).variant, 'default');
});

test('titlePg stays decided by the section start, not the number: the first page of a restarting section is `first` even when its printed number is odd or even', () => {
  const sec = (o = {}) => ({ header: {}, footer: {}, titlePg: false, type: null, pgNumStart: false, ...o });
  const lay = { sections: [sec(), sec({ pgNumStart: true, titlePg: true })], evenAndOdd: true }; const nums = { ok: true, pages: [{ number: 1 }, { number: 2 }, { number: 2 }, { number: 3 }] };
  assert.equal(Layout.pageRule(lay, { ok: true, startPage: [1, 3] }, 3, nums).variant, 'first'); assert.equal(Layout.pageRule(lay, { ok: true, startPage: [1, 3] }, 4, nums).variant, 'default');
});
