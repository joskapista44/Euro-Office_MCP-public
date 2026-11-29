'use strict';

/**
 * GH #447 U2f: the LIVE-confirmed root cause of the `imageFront` dispatch refusal (the LIVE
 * review's own diagnostic round, U2e). `resolve()`'s own target discriminator (`target.kind`,
 * `'z-order-image'` | `'z-order-shape'` -- read directly by `preDispatchCheck`) and the
 * operation's own `kind` (`op.kind`, `'image'` | `'shape'` -- the field `commandBody` switches
 * on) share the SAME property name `kind`. `lower()`'s object literal used to put `kind: op.kind`
 * BEFORE `...target`, so the spread's OWN `target.kind` silently won: `meta.kind` ended up
 * `'z-order-image'`/`'z-order-shape'`, NEVER `'image'`/`'shape'`.
 *
 * Consequence, confirmed by the LIVE round's own raw evidence (`drawing-not-found-live` --
 * `chainFinderSource`'s SHAPE-branch error reason, never `z-order-image-not-found-live`, the
 * IMAGE branch's own): `commandBody`'s `meta.kind === 'image'` check was ALWAYS false, so EVERY
 * image dispatch fell through to the SHAPE branch (`chainFinderSource('shape')`), which can never
 * find an image (wrong `GetClassType()`), and refused with the shape branch's own reason -- the
 * EXACT reason string the LIVE round reported. Shape dispatch happened to still land on the
 * correct (only remaining) branch regardless, since `'z-order-shape' !== 'image'` lands on the
 * same ELSE either way -- which is why only the image side visibly broke, and why U2c's own image
 * re-walk fallback (added INSIDE the image branch) never got a chance to run at all on the LIVE
 * round: that whole branch was dead code for every image dispatch.
 *
 * The fix (z-order.cjs's own `lower()`): spread `...target` FIRST, `kind: op.kind` LAST, so the
 * operation's own kind always wins in `meta` without touching `target`'s own discriminator
 * (`preDispatchCheck` still reads it straight off `target`, never off `meta`).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

test("lower(): an image operation's meta.kind is 'image' (op.kind), never 'z-order-image' (target.kind) -- the exact collision that routed every image dispatch into the shape branch", () => {
  const op = { kind: 'image', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 2, expectedParagraph: 'HOST', ordinal: 1 };
  const lowered = zOrder.lower(op, target);
  assert.equal(lowered.meta.kind, 'image');
  // every OTHER field from target still travels through to meta, untouched by the kind fix
  assert.equal(lowered.meta.imageIndex, 2);
  assert.equal(lowered.meta.expectedParagraph, 'HOST');
  assert.equal(lowered.meta.ordinal, 1);
});

test("lower(): a shape operation's meta.kind is 'shape' (op.kind), not 'z-order-shape' (target.kind) -- shape dispatch happened to still work before the fix (anything !== 'image' lands on the same branch), but meta.kind should name the TRUE kind regardless", () => {
  const op = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 2 } };
  const target = { kind: 'z-order-shape', anchorText: 'ANCHOR', ordinal: 2 };
  const lowered = zOrder.lower(op, target);
  assert.equal(lowered.meta.kind, 'shape');
  assert.equal(lowered.meta.anchorText, 'ANCHOR');
  assert.equal(lowered.meta.ordinal, 2);
});

test('lower(): commandBody picks the IMAGE branch for an image op (its own named refusal reason appears in the generated body, the SHAPE branch\'s does not)', () => {
  const op = { kind: 'image', selector: { paragraph: 'HOST', ordinal: 1 } };
  const target = { kind: 'z-order-image', imageIndex: 0, expectedParagraph: 'HOST', ordinal: 1 };
  const lowered = zOrder.lower(op, target);
  assert.ok(lowered.body.includes('z-order-image-not-found-live'), 'image branch own refusal reason must be present');
  assert.ok(!lowered.body.includes('drawing-not-found-live'), 'the SHAPE branch\'s refusal reason must NOT be reachable for an image dispatch');
});

test('lower(): commandBody picks the SHAPE branch for a shape op (its own named refusal reason appears, the IMAGE branch\'s does not)', () => {
  const op = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const target = { kind: 'z-order-shape', anchorText: 'ANCHOR', ordinal: 1 };
  const lowered = zOrder.lower(op, target);
  assert.ok(lowered.body.includes('drawing-not-found-live'), 'shape branch own refusal reason must be present');
  assert.ok(!lowered.body.includes('z-order-image-not-found-live'), 'the IMAGE branch\'s refusal reason must NOT be reachable for a shape dispatch');
});

test("preDispatchCheck is UNAFFECTED by the fix: it reads target.kind directly (never meta.kind), so its own 'z-order-image'/'z-order-shape' discrimination keeps working exactly as before", () => {
  const imgTarget = { kind: 'z-order-image', imageIndex: 0 };
  const shpTarget = { kind: 'z-order-shape', anchorText: 'X' };
  assert.deepEqual(zOrder.preDispatchCheck({ kind: 'image' }, imgTarget), { ok: true });
  assert.deepEqual(zOrder.preDispatchCheck({ kind: 'shape' }, shpTarget), { ok: true });
});

test('RED: reproducing the EXACT pre-fix object-literal order confirms the collision -- target.kind silently overrides a preceding kind: op.kind, proving the bug was real and the fix is not vacuous', () => {
  const op = { kind: 'image' };
  const target = { kind: 'z-order-image', imageIndex: 0 };
  // the OLD order, reconstructed verbatim (not imported -- this IS the bug, not a copy of the fix)
  const oldMeta = Object.freeze({ family: 'z-order', action: 'zOrderFront', publicReceipt: true, kind: op.kind, ...target });
  assert.equal(oldMeta.kind, 'z-order-image');
  assert.notEqual(oldMeta.kind, 'image');
  // the FIXED order, from the real function, gives the opposite result on the SAME inputs
  const fixed = zOrder.lower(op, target);
  assert.equal(fixed.meta.kind, 'image');
});
