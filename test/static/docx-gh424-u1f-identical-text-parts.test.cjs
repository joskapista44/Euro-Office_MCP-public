'use strict';

// GH #424 U1f (offline): `docx_rendered_objects` furniture rows when TWO header / footer parts carry IDENTICAL text (two sections with their OWN, same-worded footers). The first-match claim used to name the FIRST part for every page (footer1 / footer2 on section 1's pages, which point at footer3 / footer4) and the
// variant came out `null` with NO reason. Fed with the REAL capture of the GH #424 U1e run (test/fixtures/gh424-u1f/pn_evenodd_restart/: the saved parts -- document, relationships, settings, footer1..4 -- and the word boxes of the real DS render; the render picks the variant by the PRINTED number: physical pages 1..5 =
// default, even, even, default, even). The expected parts are derived HERE from the document's own section / reference structure (section 0 -> footer1 / footer2, section 1 -> footer3 / footer4), never from the code under test.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { bodyOf, readFurniture } = require('../../src/server/docx-body-structure.cjs');
const Layout = require('../../src/server/docx-furniture-layout.cjs');
const { pairRendered } = require('../../src/server/docx-rendered-objects.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh424-u1f', 'pn_evenodd_restart');
const rd = f => fs.readFileSync(path.join(FX, f), 'utf8');
function pkgOf(edit = parts => parts) {
  const parts = { '[Content_Types].xml': 'x', '_rels/.rels': 'x' };
  for (const n of rd('parts.txt').split('\n').filter(Boolean)) parts[n] = rd(`part-${n.replace(/\//g, '__')}`);
  return zipParts(edit(parts));
}
const pages = () => JSON.parse(rd('words.json')).pages.map((p, i) => ({ page: i + 1, words: p.words, images: [], paths: [] }));
const run = (pkg, { layout = true } = {}) => pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages: pages(), ...(layout ? { layout: Layout.layoutOf(pkg) } : {}) });
const footers = r => r.furniture.filter(f => f.kind === 'footer').sort((a, b) => a.page - b.page);

test('the real capture: the pages of section 1 name section 1\'s OWN parts (footer4 / footer3 / footer4), variants even / default / even; section 0 keeps footer1 / footer2; the candidate set is named, resolved by the section slot', () => {
  const f = footers(run(pkgOf()));
  assert.deepEqual(f.map(x => x.part), ['word/footer1.xml', 'word/footer2.xml', 'word/footer4.xml', 'word/footer3.xml', 'word/footer4.xml']);
  assert.deepEqual(f.map(x => x.variant), ['default', 'even', 'even', 'default', 'even']); assert.deepEqual(f.map(x => x.variant), f.map(x => x.expectedVariant));
  assert.deepEqual(f.map(x => x.section), [0, 0, 1, 1, 1]); assert.equal(f.some(x => x.variantReason || x.flags), false);
  assert.deepEqual(f.map(x => x.partResolvedBy), Array(5).fill('SECTION_SLOT')); assert.deepEqual(f[2].candidateParts, ['word/footer2.xml', 'word/footer4.xml']);
});

test('NEGATIVE (the section map does not decide: section 1 begins CONTINUOUS): every row is variantReason AMBIGUOUS_PART_TEXT with the candidate parts and the map\'s own reason -- no part is silently chosen, the variant is null', () => {
  const f = footers(run(pkgOf(p => { assert.equal(p['word/document.xml'].split('<w:type w:val="nextPage"').length, 2); return { ...p, 'word/document.xml': p['word/document.xml'].replace('<w:type w:val="nextPage"', '<w:type w:val="continuous"') }; })));
  assert.equal(f.length, 5);
  for (const x of f) { assert.equal(x.variantReason, 'AMBIGUOUS_PART_TEXT'); assert.equal(x.variant, null); assert.equal(x.sectionMapReason, 'SECTION_BREAK_TYPE_CONTINUOUS'); assert.equal(x.candidateParts.length, 2); assert.equal(x.partResolvedBy, undefined); }
});

test('NEGATIVE: without a layout nothing is resolved and nothing is invented -- the candidate set stays on the row', () => {
  const f = footers(run(pkgOf(), { layout: false }));
  assert.equal(f.length, 5); assert.equal(f.every(x => x.candidateParts && x.candidateParts.length === 2), true); assert.equal(f.some(x => 'variantReason' in x || 'partResolvedBy' in x), false);
});

test('a part claimed on a page whose SECTION does not show it is a NAMED reason, not a silent null: section 1\'s own footers reworded, the render still shows the old words -> only footer1 / footer2 match, section 1 expects footer4 / footer3 -> PART_NOT_IN_PAGE_SECTION', () => {
  const f = footers(run(pkgOf(p => ({ ...p, 'word/footer3.xml': p['word/footer3.xml'].replace(/PNFTRDEF/g, 'PNFTRSECONE'), 'word/footer4.xml': p['word/footer4.xml'].replace(/PNFTREVEN/g, 'PNFTRSECONEEVEN') }))));
  assert.deepEqual(f.slice(0, 2).map(x => x.variantReason), [undefined, undefined]); // section 0: its own parts, decided
  for (const x of f.slice(2)) { assert.equal(x.variantReason, 'PART_NOT_IN_PAGE_SECTION'); assert.equal(x.variant, null); assert.equal(x.candidateParts, undefined); }
});

test('an UNAMBIGUOUS document is unchanged: no candidateParts, no partResolvedBy, no reason (the GH #424 U1b pn_default capture)', () => {
  const dir = path.join(__dirname, '..', 'fixtures', 'gh424-u1b', 'pn_default'); const parts = { '[Content_Types].xml': 'x', '_rels/.rels': 'x' };
  for (const n of fs.readFileSync(path.join(dir, 'parts.txt'), 'utf8').split('\n').filter(Boolean)) parts[n] = fs.readFileSync(path.join(dir, `part-${n.replace(/\//g, '__')}`));
  const pkg = zipParts(parts); const pg = JSON.parse(fs.readFileSync(path.join(dir, 'words.json'), 'utf8')).pages.map((p, i) => ({ page: i + 1, words: p.words, images: [], paths: [] }));
  const r = pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages: pg, layout: Layout.layoutOf(pkg) });
  for (const x of r.furniture.filter(q => q.kind === 'footer')) { assert.equal('candidateParts' in x, false); assert.equal('partResolvedBy' in x, false); assert.equal('variantReason' in x, false); assert.equal(x.variant, 'default'); }
});

test('the same holds for HEADERS of identical text: a header twin of every footer (own default + even per section) -- section 1\'s pages name header3 / header4, the NEGATIVE (continuous break) is AMBIGUOUS_PART_TEXT', () => {
  const NUMBERS = ['1', '2', '2', '3', '4']; // the printed numbers of physical pages 1..5 (documented numbering, section 1 restarts at 2)
  const derive = (p, brk) => {
    const out = { ...p };
    for (let i = 1; i <= 4; i += 1) out[`word/header${i}.xml`] = p[`word/footer${i}.xml`].replace(/<w:ftr\b/g, '<w:hdr').replace(/<\/w:ftr>/g, '</w:hdr>').replace(/PNFTR/g, 'PNHDR');
    const ref = (type, rid) => `<w:headerReference w:type="${type}" r:id="${rid}"/>`;
    let k = 0; out['word/document.xml'] = p['word/document.xml'].replace(/<w:sectPr>/g, () => { k += 1; return `<w:sectPr>${k === 1 ? ref('default', 'rIdH1') + ref('even', 'rIdH2') : ref('default', 'rIdH3') + ref('even', 'rIdH4')}`; });
    if (brk) out['word/document.xml'] = out['word/document.xml'].replace('<w:type w:val="nextPage"', '<w:type w:val="continuous"');
    out['word/_rels/document.xml.rels'] = p['word/_rels/document.xml.rels'].replace('</Relationships>', [1, 2, 3, 4].map(i => `<Relationship Id="rIdH${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header${i}.xml"/>`).join('') + '</Relationships>');
    return out;
  };
  const wp = () => pages().map((p, i) => { const mk = NUMBERS[i] % 2 === 0 ? 'PNHDREVEN' : 'PNHDRDEF'; const w = (text, x) => ({ text, xMin: x, yMin: 30, xMax: x + 20, yMax: 40 }); return { ...p, words: [w(mk, 72), w('Page', 100), w(NUMBERS[i], 130), ...p.words] }; });
  const hdrs = brk => { const pkg = pkgOf(p => derive(p, brk)); const r = pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages: wp(), layout: Layout.layoutOf(pkg) }); return r.furniture.filter(x => x.kind === 'header').sort((a, b) => a.page - b.page); };
  const ok = hdrs(false);
  assert.deepEqual(ok.map(x => x.part), ['word/header1.xml', 'word/header2.xml', 'word/header4.xml', 'word/header3.xml', 'word/header4.xml']); assert.deepEqual(ok.map(x => x.variant), ['default', 'even', 'even', 'default', 'even']);
  const amb = hdrs(true); assert.equal(amb.length, 5); assert.equal(amb.every(x => x.variantReason === 'AMBIGUOUS_PART_TEXT' && x.variant === null && x.candidateParts.length === 2), true);
});
