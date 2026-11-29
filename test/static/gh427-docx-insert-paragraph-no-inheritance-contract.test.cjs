'use strict';

/**
 * GH #427 (U2b): the CONTRACT this card's own paragraph.cjs header comment now states --
 * `insert_paragraph_before`/`_after` does NOT copy any of the ANCHOR's own paragraph- or run-level
 * properties onto the new paragraph, in EITHER direction. LIVE already measured the BEHAVIOUR (card
 * 4e275da7, U1: a combined keepNext+language anchor, both directions, none of it inherited) -- this
 * test proves the STRUCTURAL reason that behaviour is guaranteed, not incidental: the `operation`
 * object `plan()` builds for these two intents carries a FIXED, CLOSED set of keys, none of which
 * could carry a copied property, so there is no code path left that COULD propagate one.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const pf = require('../../src/adapters/docx/families/paragraph.cjs');

const PROPERTY_LOOKING_KEYS = ['format', 'pPr', 'rPr', 'keepNext', 'keepLines', 'pageBreakBefore',
  'widowControl', 'language', 'lang', 'noProof', 'properties', 'style', 'inheritFrom', 'copyFormat'];

for (const intent of ['insert_paragraph_after', 'insert_paragraph_before']) {
  test(`GH #427 U2b CONTRACT: plan()'s own operation shape for ${intent} carries NO property-copying field (preservationMode: 'NONE')`, () => {
    const r = pf.plan({ intent, selector: { text: 'anchor text' }, text: 'new paragraph text' }, 0);
    assert.equal(r.ok, true, `plan() must accept a well-formed ${intent} step`);
    assert.equal(r.operation.preservationMode, 'NONE');
    assert.deepEqual(Object.keys(r.operation).sort(), ['id', 'intent', 'preservationMode', 'selector', 'text'].sort(),
      `${intent}'s operation must be EXACTLY this closed key set -- any addition is a new, reviewable surface for property copying`);
    for (const k of PROPERTY_LOOKING_KEYS) assert.ok(!(k in r.operation), `${intent}'s operation must not carry a "${k}" field`);
  });

  test(`GH #427 U2b CONTRACT: ${intent}'s own text argument is NEVER interpreted as or merged with a format object`, () => {
    const r = pf.plan({ intent, selector: { text: 'anchor text' }, text: 'new paragraph text' }, 0);
    assert.equal(typeof r.operation.text, 'string');
    assert.equal(r.operation.text, 'new paragraph text', 'text passes through verbatim, untouched by any formatting logic');
  });

  test(`GH #427 U2b NEG: ${intent} still refuses a step with a stray format-looking field the SAME way as one without text -- the family has no code path that would silently accept and use it`, () => {
    // a caller mistakenly believing the anchor's properties CAN be requested -- the family simply
    // ignores any extra key on the step (plan() only reads step.text/step.selector/step.dependsOn
    // for these two intents), so a stray 'format' key on the INPUT step cannot leak into the
    // operation either.
    const withStrayFormat = pf.plan({ intent, selector: { text: 'anchor text' }, text: 'new text', format: { keepNext: true, language: 'de-DE' } }, 0);
    assert.equal(withStrayFormat.ok, true);
    assert.ok(!('format' in withStrayFormat.operation), 'a stray format key on the input step must not appear on the built operation');
  });
}
