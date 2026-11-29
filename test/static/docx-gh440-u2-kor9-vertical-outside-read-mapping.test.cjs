'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { readImagesInto } = require('../../src/drivers/eurooffice/docx-images-read.cjs');

/**
 * GH #440 U2 kor9: a measured table (3 vertical relativeFrom frames x 5 requested aligns, image,
 * LIVE, after a real reopen) found the live ToJSON() vertical align 'outside' reachable ONLY
 * through a stored 'top' in every observed case. The former kor7 fix point-fixed this inside
 * verifyPrimitive/set_image_position with a before/after discriminator -- that branch has been
 * removed. This moves the normalization to the row read itself (docx-images-read.cjs), so
 * read_images, verifyPrimitive AND wholeTaskChecks see the SAME, already-mapped value, without
 * each needing their own alias logic.
 *
 * EMPIRICAL: readImagesInto() is a plain, requirable function (not the generated-string body a
 * live sandbox injects elsewhere in this file) -- run directly here against a fake `doc`, the
 * SAME pattern test/static/docx-gh485-u3c-group-child-image-resize.test.cjs already uses for the
 * group-child size fields.
 */

// a single floating image, body paragraph, docPr.id=1 on both the GetAllImages() side and the
// walked (paragraph.GetAllDrawingObjects()) side, so the id-join resolves without a part gap.
function fakeDocWithOneFloatingImage({ vAlign, hAlign = null } = {}) {
  const PARA_TEXT = 'kor9 host';
  const json = {
    docPr: { id: 1, descr: null, title: null },
    extent: { cx: 1143000, cy: 914400 },
    drawingType: 'picture',
    wrapType: 'square',
    behindDoc: false,
    positionH: { relativeFrom: 'page', align: hAlign, posOffset: hAlign === null ? 65000 : null },
    positionV: { relativeFrom: 'page', align: vAlign, posOffset: vAlign === null ? 40000 : null },
  };
  const toJson = () => JSON.stringify(json);
  const drawing = {
    GetClassType: () => 'image',
    ToJSON: toJson,
    GetParentParagraph: () => ({ GetText: () => PARA_TEXT + '\r\n' }),
  };
  const para = { GetClassType: () => 'paragraph', GetText: () => PARA_TEXT + '\r\n', GetAllDrawingObjects: () => [drawing] };
  return { GetAllImages: () => [drawing], GetElementsCount: () => 1, GetElement: () => para, GetSections: () => [] };
}

function readOneRow(opts) {
  const docInfo = {};
  readImagesInto(fakeDocWithOneFloatingImage(opts), docInfo);
  assert.ok(Array.isArray(docInfo.images) && docInfo.images.length === 1, JSON.stringify(docInfo.images));
  return docInfo.images[0];
}

test('readImagesInto: a live vertical "outside" is normalized to "top" at the row -- the id-join itself resolves (part is "body", not an UNOBSERVABLE gap)', () => {
  const r = readOneRow({ vAlign: 'outside' });
  assert.equal(r.part, 'body', JSON.stringify(r));
  assert.equal(r.vAlign, 'top');
});

test('readImagesInto: every other vertical align passes through unchanged -- the mapping is "outside"-only, not a general normalization', () => {
  for (const v of ['top', 'center', 'bottom', 'inside', null]) {
    const r = readOneRow({ vAlign: v });
    assert.equal(r.vAlign, v, `vAlign=${JSON.stringify(v)}`);
  }
});

test('readImagesInto: the mapping is VERTICAL-ONLY -- a horizontal "outside" is untouched', () => {
  const r = readOneRow({ vAlign: 'top', hAlign: 'outside' });
  assert.equal(r.hAlign, 'outside', JSON.stringify(r));
  assert.equal(r.vAlign, 'top');
});

test('readImagesInto: an offset-based vertical (align absent) is untouched by the mapping', () => {
  const r = readOneRow({ vAlign: null });
  assert.equal(r.vAlign, null);
  assert.equal(r.vOffset, 40000);
});
