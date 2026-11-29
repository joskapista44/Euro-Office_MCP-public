'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const { PROPERTY_QUERY, buildTargetedStyleQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * The driver's LIVE read runs a constant editor query. A read must never mutate, so the query may
 * call only getters and the Search it needs to find the exact range.
 */
const MUTATING = /\.(Add\w*|Delete|Remove\w*|Insert\w*|Set\w*|Merge\w*|Split\w*|Push|Paste\w*|Replace\w*|Move\w*|Apply\w*)\s*\(/;

test('the property query calls no mutating editor method', () => {
  assert.doesNotMatch(PROPERTY_QUERY, MUTATING);
  const calls = [...PROPERTY_QUERY.matchAll(/\.([A-Z]\w*)\s*\(/g)].map(m => m[1]);
  assert.ok(calls.length >= 5, 'positive control: the extractor sees the query calls');
  // W-08: IsAutoColor() is a pure boolean query (ApiColor), the same read-only class
  // as Get*/Search -- it never matches MUTATING above, so allowing exactly this one name (not every Is*) does not weaken the gate.
  // W-09 (shading) reads through the same single exception.
  // W-09-3: ToJSON() is a pure serialization query (ParaPr) -- the only reader for
  // tabs/per-side border/pagination flags, called with no arguments, never matches MUTATING above.
  // Same narrow, named exception as IsAutoColor; not every *Json/*JSON-shaped name, just this one.
  // W04 (table-format, #ref/#ref MEASURED): ToJSON() is a pure serialization read on a
  // table or a style object -- never a mutation (confirmed across every W04 LIVE probe: a
  // dedicated read-only round calls it after the write round, and a write-free control table's
  // ToJSON() is called the same way with nothing to show for it). Same precedent as IsAutoColor
  // above: one named exception, not every *JSON name.
  // W-07 (M7 backlog, numbering pattern/start, #ref): ToJSON() on ApiNumbering is the SAME
  // read-only class -- a pure serialization query, never matches MUTATING -- allowing exactly
  // this one name does not weaken the gate either.
  // W-10 (style DEFINITIONS, #ref): ToJSON() on an ApiStyle is the SAME read-only class -- a
  // pure serialization query, never matches MUTATING -- allowing exactly this one name does not
  // weaken the gate either (the W07 numbering precedent for this exact exception).
  // GH #418: IsTrackRevisions() is a pure boolean query on ApiDocument, the SAME read-only class
  // as IsAutoColor() above -- it never matches MUTATING, so allowing exactly this one name (not
  // every Is*) does not weaken the gate. GetReviewReport() already matches Get\w* and needs no
  // new exception; its own .ToJSON() call is the already-allowed ToJSON exception, reused.
  // GH #420 U2: IsCheckBoxChecked() and IsDropDownList() are pure boolean type-probe queries on a
  // content control (ApiContentControl), the SAME read-only class as IsAutoColor() / IsTrackRevisions()
  // above -- IsCheckBoxChecked() throws on a non-checkbox control (caught in the driver, never
  // avoided by a pre-check) but never mutates either way. Two named exceptions, not every Is*.
  // GH #486 U2a: ToString() on a field instruction (FieldInstructionBase)
  // is a pure field-code serialization query -- the SAME read-only class as ToJSON() above, called
  // with no arguments to identify a field as HYPERLINK by content (source-confirmed, sdk-all.js:
  // it returns a string built from the instruction's own stored code, never mutates). One named
  // exception, not every ToString-shaped name on every object.
  for (const c of calls) assert.match(c, /^(Get\w*|IsAutoColor|IsTrackRevisions|IsCheckBoxChecked|IsDropDownList|ToJSON|ToString|Search)$/, `unexpected editor call in a read: ${c}`);
});

test('NEGATIVE CONTROL: the pattern catches a mutation smuggled into a read', () => {
  assert.match("const r = doc.Search('x')[0]; r.Delete();", MUTATING);
  assert.match('p.SetBold(true);', MUTATING);
});

// W-10: the SEPARATE, name-targeted style query (buildTargetedStyleQuery) is a
// SECOND read path, outside PROPERTY_QUERY's own constant string -- it needs the SAME audit.
test('the targeted style query calls no mutating editor method either, for any requested names', () => {
  for (const names of [[], ['X'], ['X', 'Y'], ["weird'name"]]) {
    const q = buildTargetedStyleQuery(names);
    assert.doesNotMatch(q, MUTATING, JSON.stringify(names));
    const calls = [...q.matchAll(/\.([A-Z]\w*)\s*\(/g)].map(m => m[1]);
    assert.ok(calls.length >= 3, 'positive control: the extractor sees the query calls');
    for (const c of calls) assert.match(c, /^(Get\w*|ToJSON)$/, `unexpected editor call in a targeted read: ${c}`);
  }
});
