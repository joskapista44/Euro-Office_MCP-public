'use strict';

/**
 * GH #447 U2c (the LIVE review of U2b): the LIVE acceptance run found (a) `imageFront` /
 * `imageFrontRetry` refused at dispatch with `DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH`,
 * `drawing-not-found-live`-class evidence -- the image's own `imgs[m.imageIndex]` lookup never
 * found the image at dispatch time, even though the SAME image resolved fine moments earlier at
 * classify/resolve time (and `set_image_position`'s own commandBody, same convention, finds the
 * same image fine); (b) `shapeFront` DID write (the stored relativeHeight moved to the document
 * max) but `verifyPrimitive` could not re-find the target afterwards (`VERIFY_CANNOT_PROVE_
 * TERMINAL_STATE`) -- a LATER, fresh observation (the retry round) finds it correctly.
 *
 * This file tests ONLY fix (1), the image dispatch's LIVE re-walk fallback (by `expectedParagraph`
 * + `ordinal`) when the exact-index lookup misses at dispatch time -- mirroring the resilience the
 * SHAPE path already had via `chainFinderSource`'s live anchor-chain walk. This fix is unrelated
 * to verify and is UNAFFECTED by anything below.
 *
 * Fix (2) -- the shape VERIFY-side fallback (`shapeRowAtMaxInChain`, a relativeHeight-keyed,
 * chain-independent lookup) -- is SUPERSEDED by GH #447 U2h: relativeHeight
 * cannot be read reliably in the SAME session at all (LIVE-measured: the saved package stayed at
 * its pre-dispatch value for 12.5s after dispatch returned, every time -- a structural
 * consequence of `core/persistence/verified-writes.cjs`'s own save policy colliding with GH #448's
 * "relativeHeight is stored-package-only" limit, not a bug in this file). `shapeRowAtMaxInChain`
 * no longer exists; `verifyPrimitive` now proves ONLY a LIVE content-identity match (never
 * relativeHeight), and a SEPARATE, POST-SAVE `storedFrontVerify` confirms the "at front" claim
 * from the saved package once the save has actually happened. See z-order.cjs's own module header
 * and `verifyPrimitive`'s own comment for the full chain of reasoning, and
 * `test/static/gh447-u2h-zorder-live-identity-and-stored-front-verify.test.cjs` for its tests --
 * the shape-verify-fallback tests that used to live below this point moved there.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

// ---- 1. image dispatch: the live re-walk fallback -----------------------------------------------

/** a minimal GetAllImages()-shaped Api stub: each image knows its own parent-paragraph text. */
function makeImagesApi(paragraphTexts) {
  const calls = [];
  const imgs = paragraphTexts.map((text, i) => {
    const im = {
      __text: text,
      GetParentParagraph() { return box; },
      Copy() { calls.push(['Copy', i]); return { __copyOf: i }; },
      Delete() { calls.push(['Delete', i]); return true; },
    };
    const box = { GetText: () => `${text}\r\n`, AddDrawing: copy => { calls.push(['AddDrawing', i, copy]); return true; } };
    return im;
  });
  const Api = { GetDocument: () => ({ GetAllImages: () => imgs }) };
  return { Api, calls };
}

function runImageCommand(meta, apiStub) {
  const body = zOrder.commandBody({ family: 'z-order', action: 'zOrderFront', publicReceipt: true, kind: 'image', ...meta });
  return vm.runInNewContext(`(function(){ ${body} })()`, { Api: apiStub });
}

test('image dispatch: the fast path (index hits, paragraph matches) is UNCHANGED -- no fallback needed, no behaviour change for the common case', () => {
  const { Api, calls } = makeImagesApi(['HOST A', 'HOST B']);
  const out = runImageCommand({ imageIndex: 0, expectedParagraph: 'HOST A', ordinal: 1 }, Api);
  assert.equal(out.ok, true);
  assert.deepEqual(calls.filter(c => c[0] === 'Copy'), [['Copy', 0]]);
});

test('image dispatch: a bare `index` selector (ordinal null, no paragraph to re-walk by) keeps the OLD strict behaviour -- a stale index is a named refusal, no fallback attempted', () => {
  const { Api } = makeImagesApi(['HOST A', 'HOST B']);
  const out = runImageCommand({ imageIndex: 5, expectedParagraph: null, ordinal: null }, Api);
  assert.equal(out.ok, false);
  assert.equal(out.reason, 'z-order-image-not-found-live');
});

test('U2c FIX: a shifted index (the EXACT live-run symptom -- the image that was at m.imageIndex is no longer the one at that paragraph) is found by the LIVE re-walk fallback via expectedParagraph + ordinal, and the write proceeds on the RIGHT image', () => {
  // simulate the shift: at dispatch time, position 0 now holds a DIFFERENT image (as if
  // something inserted/removed an image between resolve-time and dispatch-time) -- the TARGET
  // (originally resolved at index 0, paragraph 'HOST A') is now actually at index 1.
  const { Api, calls } = makeImagesApi(['SOME OTHER HOST', 'HOST A']);
  const out = runImageCommand({ imageIndex: 0, expectedParagraph: 'HOST A', ordinal: 1 }, Api);
  assert.equal(out.ok, true);
  assert.deepEqual(calls.filter(c => c[0] === 'Copy'), [['Copy', 1]]); // the RIGHT image, not index 0
});

test('image dispatch: the fallback respects ordinal among SEVERAL images sharing the same paragraph text, and still refuses (named) when even the fallback finds nothing', () => {
  const { Api: apiTwo, calls: callsTwo } = makeImagesApi(['HOST A', 'HOST A']);
  const outOrdinal2 = runImageCommand({ imageIndex: 99, expectedParagraph: 'HOST A', ordinal: 2 }, apiTwo);
  assert.equal(outOrdinal2.ok, true);
  assert.deepEqual(callsTwo.filter(c => c[0] === 'Copy'), [['Copy', 1]]);

  const { Api: apiNone } = makeImagesApi(['HOST A']);
  const outGone = runImageCommand({ imageIndex: 99, expectedParagraph: 'HOST B', ordinal: 1 }, apiNone);
  assert.equal(outGone.ok, false);
  assert.equal(outGone.reason, 'z-order-image-not-found-live');
});

test('RED: without the fallback (the live-run bug reproduced verbatim), a shifted index returns the OLD, undifferentiated refusal and never finds the right image', () => {
  // the OLD body, reconstructed inline (no fallback, two separate named reasons) -- proves the
  // fix is not vacuous: the SAME input that the fix now resolves correctly used to refuse.
  const oldBody = `
try {
  const m = ${JSON.stringify({ imageIndex: 0, expectedParagraph: 'HOST A' })};
  const doc = Api.GetDocument();
  const imgs = doc.GetAllImages() || [];
  const im = imgs[m.imageIndex];
  if (!im) return { ok: false, reason: 'z-order-image-index-gone' };
  if (m.expectedParagraph !== null) {
    let pText = null;
    try { pText = im.GetParentParagraph().GetText().replace(/[\\r\\n]+$/, ''); } catch (e) {}
    if (pText !== m.expectedParagraph) return { ok: false, reason: 'z-order-image-paragraph-mismatch' };
  }
  return { ok: true, reason: 'should-not-reach-here' };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
  const { Api } = makeImagesApi(['SOME OTHER HOST', 'HOST A']);
  const out = vm.runInNewContext(`(function(){ ${oldBody} })()`, { Api });
  assert.equal(out.ok, false);
  assert.equal(out.reason, 'z-order-image-paragraph-mismatch');
});

