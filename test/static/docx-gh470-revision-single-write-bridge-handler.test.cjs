'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, a maintainer's decision) -- the word /8 Bridge
 * capability docx.revision.single.write/v1 (documentserver-patches/9.3.5.0/euro-office-bridge-
 * word-v1/rev8-candidate, built by build-rev8.py). Held here, offline:
 *  - /8 is /7 plus exactly that one capability and its helper: removing the entry, the handler
 *    and the helper from /8, and putting the /7 patchVersion back, gives the /7 block byte for
 *    byte (every /7 capability unchanged);
 *  - the contract, run in a vm against a fake engine model built from GH #394 U1's own measured
 *    shape (test/live/docx-gh394-accept-reject-boundary-probe.live.cjs's individualRoundBody):
 *    doc.GetReviewReport() (sanitized, per-author) and doc.Document.Api.
 *    asc_GetTrackRevisionsReportByAuthors() (raw, same per-author index alignment) name the SAME
 *    change at the SAME index within one author's array; doc.Document.AcceptRevisionChange(oChange)/
 *    RejectRevisionChange(oChange) take the raw object.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const WRITE = 'docx.revision.single.write/v1';
const V7 = fs.readFileSync(path.join(DIR, 'rev7-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');
const V8 = fs.readFileSync(path.join(DIR, 'rev8-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

/** the index of the `}` closing the `{` at `open`; strings, regex-free code assumed except the one known literal, escapes skipped */
function closingBrace(src, open) {
  let depth = 0; let quote = null;
  for (let k = open; k < src.length; k += 1) {
    const c = src[k];
    if (quote) { if (c === '\\') k += 1; else if (c === quote) quote = null; continue; }
    if (c === '"' || c === '\'' || c === '`') quote = c;
    else if (c === '{') depth += 1;
    else if (c === '}') { depth -= 1; if (depth === 0) return k; }
  }
  return -1;
}
const entryOf = (src, cap) => { const e = src.indexOf(`{ id: "${cap}"`); assert.ok(e > 0, `manifest entry ${cap}`); return src.slice(e, closingBrace(src, e) + 1) + ', '; };
const handlerOf = (src, cap) => { const h = src.indexOf(`"${cap}": function (args) {`); assert.ok(h > 0, `handler ${cap}`); return src.slice(h, closingBrace(src, src.indexOf('{', h + cap.length + 13)) + 1) + ', '; };

test('/8 = /7 + the one capability and its helper: without them, and with the /7 patchVersion, /8 IS the /7 block', () => {
  const h = V8.indexOf('function eoRevisionSingleWrite(args) {'); assert.ok(h > 0, 'helper');
  const helper = V8.slice(h, closingBrace(V8, V8.indexOf('{', h)) + 1) + ' ';
  const parts = [entryOf(V8, WRITE), handlerOf(V8, WRITE), helper];
  for (const p of parts) assert.equal(V8.split(p).length, 2, 'each part exactly once');
  let back = V8; for (const p of parts) back = back.replace(p, '');
  back = back.replace('word-v1/9.3.5.0/8"', 'word-v1/9.3.5.0/7"');
  assert.equal(back, V7);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev8-candidate', 'old.txt'), 'utf8'), V7);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev8-candidate', 'new.txt'), 'utf8'), V8);
});

// ---- the fake engine: per-author sanitized + raw report arrays, index-aligned, the SAME shape ----
// ---- GH #394's own individualRoundBody measured (sanitized built from raw by a forward push loop). ----

/** entries: [{author, Type, Value, Date, ReviewedElement}, ...] -- builds BOTH the sanitized report
 * (doc.GetReviewReport()) and the raw report (doc.Document.Api.asc_GetTrackRevisionsReportByAuthors()),
 * grouped by author, in the SAME per-author order, so index i names the same change in both --
 * exactly the alignment GH #394 U1 measured. Each raw entry is its own `oChange`-shaped object with
 * an IsValid() that flips to false once Accept/RejectRevisionChange is called on it (and the
 * accepted/rejected entry is removed from the fake document's OWN tracked-changes state, so a
 * fresh GetReviewReport() after the call no longer lists it -- the SAME "re-check after write"
 * shape the handler itself performs).
 */
function fakeEngine(entries, { acceptThrows = false, rejectThrows = false, noDocumentKey = false, noAscMethod = false, misalignedRaw = false } = {}) {
  let live = entries.map(e => ({ ...e }));
  const byAuthor = list => {
    const out = {};
    for (const e of list) { (out[e.author] = out[e.author] || []).push(e); }
    return out;
  };
  function sanitizedReport() {
    const grouped = byAuthor(live);
    const out = {};
    for (const author of Object.keys(grouped)) out[author] = grouped[author].map(e => ({ Type: e.Type, Value: e.Value, Date: e.Date, ReviewedElement: e.ReviewedElement }));
    return out;
  }
  function rawReport() {
    const grouped = byAuthor(live);
    const out = {};
    for (const author of Object.keys(grouped)) {
      out[author] = grouped[author].map(e => {
        const handle = { __entry: e, IsValid: () => live.includes(e) };
        return handle;
      });
      if (misalignedRaw) out[author] = out[author].slice(1); // deliberately break the index alignment
    }
    return out;
  }
  const remove = e => { live = live.filter(x => x !== e); };
  const logicDoc = {
    AcceptRevisionChange(oChange) { if (acceptThrows) throw new Error('boom'); remove(oChange.__entry); },
    RejectRevisionChange(oChange) { if (rejectThrows) throw new Error('boom'); remove(oChange.__entry); },
    Api: noAscMethod ? {} : { asc_GetTrackRevisionsReportByAuthors: () => rawReport() },
  };
  const doc = {
    GetReviewReport: () => sanitizedReport(),
    ...(noDocumentKey ? {} : { Document: logicDoc }),
  };
  const ctx = { Api: { GetDocument: () => doc } };
  const bridge = vm.runInNewContext(`(function(){ ${V8.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  const plain = r => JSON.parse(JSON.stringify(r));
  return {
    bridge: { manifest: () => plain(bridge.manifest()), write: (c, x) => plain(bridge.write(c, x)) },
    liveEntries: () => live.map(e => ({ ...e })),
  };
}

test('manifest: the capability is advertised as WRITE/TARGETED on word /8', () => {
  const e = fakeEngine([{ author: 'ReviewerA', Type: 'TextAdd', Value: 'x', Date: 1, ReviewedElement: 'p1' }]);
  assert.equal(e.bridge.manifest().patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/8');
  const cap = e.bridge.manifest().capabilities.find(c => c.id === WRITE);
  assert.equal(cap.kind, 'WRITE'); assert.equal(cap.mutation, 'TARGETED');
});

const ENTRY_A = { author: 'ReviewerA', Type: 'TextAdd', Value: ' tracked-added', Date: 1700000000, ReviewedElement: 'p1' };
const ENTRY_B = { author: 'ReviewerA', Type: 'TextRem', Value: 'DELETEME', Date: 1700000001, ReviewedElement: 'p1' };
const ENTRY_WITNESS = { author: 'ReviewerB', Type: 'TextAdd', Value: ' extra', Date: 1700000002, ReviewedElement: 'p2' };

test('accept: the one matching change disappears, every other entry survives, byte-identical', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_B, ENTRY_WITNESS]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied, ['accept-revision-change']);
  const rest = e.liveEntries();
  assert.equal(rest.length, 2);
  assert.deepEqual(rest.sort((a, b) => a.Date - b.Date), [ENTRY_B, ENTRY_WITNESS].sort((a, b) => a.Date - b.Date));
});

test('reject: the one matching change disappears, every other entry survives', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_B, ENTRY_WITNESS]);
  const r = e.bridge.write(WRITE, { action: 'reject', author: 'ReviewerA', type: 'TextRem', value: 'DELETEME' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value.applied, ['reject-revision-change']);
  const rest = e.liveEntries();
  assert.equal(rest.length, 2);
  assert.ok(rest.every(x => x !== ENTRY_B));
});

test('date/reviewedElement narrow the match -- a correct date disambiguates two same author+type+value entries', () => {
  const dup1 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 1, ReviewedElement: 'p1' };
  const dup2 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 2, ReviewedElement: 'p2' };
  const e = fakeEngine([dup1, dup2]);
  // without date: ambiguous
  const amb = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'same text' });
  assert.equal(amb.ok, false); assert.equal(amb.reason, 'target-ambiguous');
  // with date: unique
  const ok = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'same text', date: 1 });
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.deepEqual(e.liveEntries(), [dup2]);
});

test('target-not-found: no entry matches', () => {
  const e = fakeEngine([ENTRY_A]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'nope' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.equal(e.liveEntries().length, 1);
});

// GH #470 v7 fix (zero LIVE finding, card comment #ref): target-not-found now carries a
// per-field CUMULATIVE narrowing count (author -> +type -> +value -> +date -> +reviewedElement,
// counts only, never the field's own value), so a caller can tell WHICH field zeroed the
// candidate set, rather than only that it did.

test('counts: the wrong type zeros the count right after the type filter -- author count stays the real population', () => {
  const e = fakeEngine([ENTRY_A]); // ReviewerA, TextAdd only -- no TextRem entry exists at all
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextRem', value: ' tracked-added' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.deepEqual(r.counts, { author: 1, type: 0, value: 0 }, 'the pipeline keeps reporting every field, not just the first that zeroed');
});

test('counts: type matches, value does not -- counts stop narrowing one step later', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_B]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'ZZZ-cannot-exist-ZZZ' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.deepEqual(r.counts, { author: 2, type: 1, value: 0 });
});

test('counts: author/type/value match two entries, a given date narrows to zero -- date is the field that excluded them', () => {
  const dup1 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 1, ReviewedElement: 'p1' };
  const dup2 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 2, ReviewedElement: 'p2' };
  const e = fakeEngine([dup1, dup2]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'same text', date: 99 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.deepEqual(r.counts, { author: 2, type: 2, value: 2, date: 0 });
});

test('counts: a correct date narrows to one, a wrong reviewedElement then narrows that one to zero', () => {
  const dup1 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 1, ReviewedElement: 'p1' };
  const dup2 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 2, ReviewedElement: 'p2' };
  const e = fakeEngine([dup1, dup2]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'same text', date: 1, reviewedElement: 'zzz-not-p1' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.deepEqual(r.counts, { author: 2, type: 2, value: 2, date: 1, reviewedElement: 0 });
});

test('counts: never present on target-ambiguous -- the ambiguity path keeps its own count field, unchanged', () => {
  const dup1 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 1, ReviewedElement: 'p1' };
  const dup2 = { author: 'ReviewerA', Type: 'TextAdd', Value: 'same text', Date: 2, ReviewedElement: 'p2' };
  const e = fakeEngine([dup1, dup2]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'same text' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-ambiguous');
  assert.equal(r.count, 2);
  assert.equal(r.counts, undefined, 'the per-field diagnostic is target-not-found-only, by design');
});

test('RED CONTROL: counts never leak the entries\' own content -- only integers, under the four known keys', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_B]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'nope', date: 1, reviewedElement: 'p1' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  for (const [k, v] of Object.entries(r.counts)) {
    assert.ok(['author', 'type', 'value', 'date', 'reviewedElement'].includes(k), `unexpected key ${k}`);
    assert.equal(typeof v, 'number', `${k} must be a count, not content`);
  }
});

test('RED CONTROL: a value that cannot exist -- target-not-found, never guessed into a match', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_B, ENTRY_WITNESS]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'ZZZ-cannot-exist-ZZZ' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
  assert.equal(e.liveEntries().length, 3, 'nothing moved under the red control');
});

for (const [field, bad] of [['action', 'delete'], ['author', ''], ['author', 5], ['type', 'Formatting'], ['value', 5]]) {
  test(`bad-args: ${field}=${JSON.stringify(bad)} refuses before any engine call`, () => {
    const e = fakeEngine([ENTRY_A]);
    const args = { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' };
    args[field] = bad;
    const r = e.bridge.write(WRITE, args);
    assert.equal(r.ok, false); assert.equal(r.reason, 'bad-args');
    assert.equal(e.liveEntries().length, 1);
  });
}

test('unsupported-property: an unknown field refuses before any engine call', () => {
  const e = fakeEngine([ENTRY_A]);
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added', extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(e.liveEntries().length, 1);
});

test('document-unavailable: no Document key on the engine object', () => {
  const e = fakeEngine([ENTRY_A], { noDocumentKey: true });
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'document-unavailable');
});

test('document-unavailable: asc_GetTrackRevisionsReportByAuthors missing', () => {
  const e = fakeEngine([ENTRY_A], { noAscMethod: true });
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'document-unavailable');
});

test('internal-missing: the raw report is misaligned with the sanitized one (length mismatch)', () => {
  const e = fakeEngine([ENTRY_A, ENTRY_WITNESS], { misalignedRaw: true });
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'internal-missing');
  assert.equal(e.liveEntries().length, 2, 'no mutation attempted');
});

test('accept-threw: the engine call throws -- named, no silent success', () => {
  const e = fakeEngine([ENTRY_A], { acceptThrows: true });
  const r = e.bridge.write(WRITE, { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: ' tracked-added' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'accept-threw');
  assert.equal(e.liveEntries().length, 1, 'the entry is still there -- the throw happened before removal');
});

test('reject-threw: the engine call throws -- named, no silent success', () => {
  const e = fakeEngine([ENTRY_B], { rejectThrows: true });
  const r = e.bridge.write(WRITE, { action: 'reject', author: 'ReviewerA', type: 'TextRem', value: 'DELETEME' });
  assert.equal(r.ok, false); assert.equal(r.reason, 'reject-threw');
  assert.equal(e.liveEntries().length, 1);
});
