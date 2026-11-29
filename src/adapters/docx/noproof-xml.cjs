'use strict';

/**
 * GH #483 (Follow-up of #427) U2b: per-run `noProof` (ECMA-376 "no proofing" flag,
 * `<w:rPr><w:noProof/></w:rPr>`), parsed from the STORED package only (`word/document.xml`) --
 * GH #427 LIVE CONFIRMED (docs/evidence/gh427-language-pagination-noproof-20261113/
 * live-prod-ds7-language-pagination-noproof.json, ROUNDS.NOPROOF_RAW_INJECT_READ) that no public
 * Api getter exposes it, even on a genuinely-present tag -- the SAME situation class as
 * note-numbering-xml.cjs's own footnote/endnote numbering (GH #412 LIVE CONFIRMED: no public
 * methods at all, read or write, at either level), so this module follows its SAME shape: a pure parser
 * over raw XML, never a live-engine call.
 *
 * ST_OnOff-AWARE (v2, a review finding -- the v1 shape here was presence-only, which is correct
 * for THIS product's own writes [GH #427's own `presentTag` comment, test/live/docx-gh427-run-
 * language-pagination-noproof.live.cjs:286, confirms noProof never carries a `w:val` there] but
 * WRONG for an arbitrary stored document: `w:noProof` is an ECMA-376 ST_OnOff flag, so a REAL
 * Word-authored `<w:noProof w:val="0"/>` (e.g. a style-inherited noProof explicitly turned off on
 * one run) is a genuine, valid OFF, not an ON -- a presence-only reader would silently invert it).
 * Absent tag -> `false`; present with no `w:val`, or `w:val` in `1`/`true`/`on` (case-insensitive)
 * -> `true`; `w:val` in `0`/`false`/`off` -> `false`; any OTHER `w:val` -> the named sentinel
 * `'unrecognized-val'`, never silently coerced to a boolean.
 *
 * NOT WIRED to any read/write intent yet -- this is U2b's own offline deliverable; the product
 * consumer (read_formatting's own stored-package override, the SAME mechanism read-tools.cjs
 * already uses for read_core_properties/read_note_numbering) is a later, separately-dispatched
 * unit, per the card's own "UTANA" section. That wiring must ALSO name a boundary this module
 * does not resolve: this reads the run's own DIRECT `<w:rPr>` only -- a `noProof` inherited from
 * `rStyle`/the paragraph's own `pPr>rPr`/`docDefaults` is invisible to it, never computed here.
 */

const { unescapeXmlString: unescapeXml } = require('../../shared/xml-entities.cjs');

const ON_VALUES = new Set(['1', 'true', 'on']);
const OFF_VALUES = new Set(['0', 'false', 'off']);

/** `<w:rPr>`'s own direct `<w:noProof>` state (never a value from a parent rPr) -- see this
 * module's own header comment for the ST_OnOff rules. */
function noProofOf(rPrXml) {
  const m = (rPrXml || '').match(/<w:noProof\b([^>]*)\/?>/);
  if (!m) return false;
  const val = (m[1].match(/w:val="([^"]*)"/) || [])[1];
  if (val === undefined) return true;
  const v = val.toLowerCase();
  if (ON_VALUES.has(v)) return true;
  if (OFF_VALUES.has(v)) return false;
  return 'unrecognized-val';
}

const paragraphTextOf = r => [...r.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map(m => unescapeXml(m[1])).join('');

/**
 * A run whose own `<w:t>`-joined text is EMPTY has no `.text` content either way, but the WHY
 * still matters for diagnostics -- a tab/break/field-char/drawing/symbol run, or a run that
 * carries no content element at all (only `<w:rPr>`,
 * typically an rsid-only formatting marker Word leaves behind), reads differently if a caller
 * needs to know what it actually found. Checked against the run's own raw XML, most-specific
 * first; a run with non-empty text is always `'text'`, computed by the caller (this function is
 * only reached when text is already known to be empty). */
function classifyEmptyRun(rXml) {
  const x = String(rXml || '');
  if (/<w:tab\b/.test(x)) return 'tab';
  if (/<w:br\b/.test(x)) return 'br';
  if (/<w:fldChar\b/.test(x)) return 'fldChar';
  if (/<w:drawing\b/.test(x)) return 'drawing';
  if (/<w:sym\b/.test(x)) return 'sym';
  if (/<w:(?:instrText|delText|noBreakHyphen|softHyphen|ptab|pict|object|footnoteReference|endnoteReference|commentReference)\b/.test(x)) return 'other-non-text-element';
  return 'rsid-only';
}

/** one `<w:p>...</w:p>` chunk -> `{ text, runs: [{ text, noProof, kind }] }` -- see
 * `storedRunsIn`'s own header comment for the field meanings. `kind` is `'text'` when the run's
 * own text is non-empty, else `classifyEmptyRun`'s own named category -- see its header comment. */
function paragraphRunsOf(pXml) {
  const runXmls = pXml.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g) || [];
  const runs = runXmls.map(rXml => {
    const rPr = (rXml.match(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/) || [''])[0];
    const text = paragraphTextOf(rXml);
    return { text, noProof: noProofOf(rPr), kind: text !== '' ? 'text' : classifyEmptyRun(rXml) };
  });
  return { text: runs.map(r => r.text).join(''), runs };
}

/** every `<w:p>` in `documentXml` -> `{ text, runs: [{ text, noProof, kind }] }` -- `text` per run
 * and per paragraph is the run's/paragraph's own concatenated `<w:t>` text (unescaped). A run's
 * own `noProof` is `noProofOf()` on its own `<w:rPr>` -- see this module's own header comment. */
function storedRunsIn(documentXml) {
  const xml = String(documentXml || '');
  const ps = xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
  return ps.map(paragraphRunsOf);
}

/**
 * The SAME per-paragraph shape as `storedRunsIn`, but excludes every `<w:p>` the LIVE `blocks`
 * array (reconcileRunNoProof's own caller-supplied inventory) cannot see the same way
 * `storedRunsIn` sees it -- CONTENT-BASED, not position-based:
 *
 * - a `<w:p>` nested inside a `<w:tbl>` (a table cell's own paragraph): the live side never
 *   surfaces a table's cell text as a `paragraph`/`heading`/`list` holder with `.runs` -- a table
 *   is always its own opaque `{ kind: 'table', rows }` (see inventory.cjs's own block builder).
 * - a `<w:p>` containing a field-code element (`<w:fldChar>`, `<w:instrText>`, `<w:fldSimple>`):
 *   inventory.cjs's own `attachTo()` only trusts a paragraph's `.runs` when the live engine's run
 *   list, joined, reproduces the WHOLE paragraph text exactly (`runsCoverText`) -- a field code's
 *   own child element is not a plain run, so a field-containing paragraph is never "covered" and
 *   its `.runs` stays `null` on the live side, same as the uncovered-paragraph case below.
 *
 * WITHIN an otherwise-kept paragraph, every run whose own `kind` is not `'text'` (a tab/break/
 * field-char/drawing/symbol run, or a content-less rsid-only marker -- `classifyEmptyRun`'s own
 * named categories, see `paragraphRunsOf`'s header comment) is ALSO excluded here: the live
 * engine's own run-list never surfaces one of these as a holder's `.runs` entry either (there is
 * no text to carry, and no `noProof` worth reconciling against it), so keeping it on the stored
 * side only inflated the run count with no live counterpart.
 *
 * Without BOTH exclusions, any document containing a table, a field, or any of these non-text
 * run kinds had MORE stored runs than live runs, and `reconcileRunNoProof` reported a spurious
 * `reconciled: false` on every such document -- a LIVE-measured finding, fixed here.
 */
function bodyLevelStoredRunsIn(documentXml) {
  const xml = String(documentXml || '');
  const tableRanges = [...xml.matchAll(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g)].map(m => [m.index, m.index + m[0].length]);
  const inTable = idx => tableRanges.some(([s, e]) => idx >= s && idx < e);
  const hasFieldCode = pXml => /<w:fldChar\b|<w:instrText\b|<w:fldSimple\b/.test(pXml);
  return [...xml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)]
    .filter(m => !inTable(m.index) && !hasFieldCode(m[0]))
    .map(m => paragraphRunsOf(m[0]))
    .map(p => ({ ...p, runs: p.runs.filter(r => r.kind === 'text') }));
}

/** the FIRST run, in document order, whose own text equals `runText` exactly -- never the
 * paragraph's own text (a run's own identity; `format_text`'s `matchText`, not `selector.text`,
 * is the analogous product convention for naming a run inside a multi-run paragraph -- see
 * docx-gh427-run-language-pagination-noproof.live.cjs's own v4 fix comment). Returns `null`,
 * never a guessed `false`, when no run has that exact text. */
function findRunNoProof(documentXml, runText) {
  const paras = storedRunsIn(documentXml);
  for (const p of paras) {
    const hit = p.runs.find(r => r.text === runText);
    if (hit) return hit.noProof;
  }
  return null;
}

/**
 * GH #483 U4 (read_formatting wiring): reconciles EVERY run's
 * `format.noProof` across `blocks` (an ALREADY-BUILT read_formatting inventory -- paragraph/
 * heading blocks directly, list blocks via `.items`, the SAME holders read-tools.cjs's own
 * `unitsOf()`/inventory.cjs's own `attachTo()` already recognise; this never re-derives which
 * blocks/items exist or re-walks list/table collapsing, per the GH #484 U2 review correction this
 * module's own header boundary follows) -- against the STORED package's own run sequence
 * (`bodyLevelStoredRunsIn(documentXml)`, flattened to one document-order list -- table cells and
 * field-code paragraphs excluded, see that function's own header comment for why: v1 used
 * `storedRunsIn`'s UNFILTERED list here, which is the exact content class a LIVE run named).
 *
 * Reconciliation is POSITIONAL AND STRICT: if the live run count differs from the stored run
 * count, OR any live run's text differs from its stored counterpart at the SAME position, the
 * live document has diverged from the stored package (an edit made since it was last saved) --
 * NOTHING is patched, every run keeps whatever noProof value the live read already produced
 * (normally the UNOBSERVABLE sentinel, see docx-driver.cjs), and `reconciled: false` is reported
 * so the caller knows the values below are NOT from the stored package. Only a FULL positional
 * match (same count, same text at every index) is trusted enough to assign each live run its
 * stored counterpart's noProof -- this also means a resolved noProof value is a snapshot of the
 * STORED file at the moment it was last saved, never of any live edit made since it was opened,
 * and -- per this module's own header boundary -- only the run's own DIRECT `<w:rPr>`, never a
 * style/pPr/docDefaults-inherited value.
 *
 * On a mismatch, `reason` NAMES the discriminating evidence: both run counts, the first
 * differing index, and both sides' text at that index (clipped to 40 chars) -- so a caller
 * reading just the `reason` string can tell a structural divergence from a text edit without
 * re-deriving either side itself. When the STORED side is the longer one, `evidence.extraStoredRuns` additionally lists up to 20 of its
 * own extra runs -- `{ paragraphIndex, text, kind }`, `paragraphIndex` into
 * `bodyLevelStoredRunsIn`'s own output -- so a caller can see WHAT the extra content actually is
 * (another table/field-class content, or a genuinely new category) from ONE run, never needing a
 * follow-up probe just to classify it. `evidence` is `null` whenever there is nothing to list
 * (reconciled, or a same-length text mismatch, or the live side is the longer one).
 *
 * Returns `{ blocks, reconciled, reason, evidence }`: `blocks` is the (possibly patched, freshly
 * frozen) blocks array -- `blocks === the input` (no new allocation) when `reconciled` is false,
 * so an unreconciled call is cheap and never mutates anything. `reason` is `null` when
 * reconciled, else the SAME named string both branches of this module's caller (read-tools.cjs)
 * use.
 */
function reconcileRunNoProof(documentXml, blocks) {
  const storedParas = bodyLevelStoredRunsIn(documentXml);
  const storedFlat = [];
  const storedFlatParaIndex = [];
  storedParas.forEach((p, pi) => p.runs.forEach(r => { storedFlat.push(r); storedFlatParaIndex.push(pi); }));
  const liveHolders = [];
  for (const b of blocks || []) {
    if (b.kind === 'list') { for (const item of b.items || []) if (Array.isArray(item.runs)) liveHolders.push(item); }
    else if ((b.kind === 'paragraph' || b.kind === 'heading') && Array.isArray(b.runs)) liveHolders.push(b);
  }
  // The LIVE side is filtered the SAME way, defensively -- the live engine's own run list has
  // never been observed to carry a non-text (empty) run, but this keeps both sides symmetric on
  // the SAME content-based rule rather than relying on that assumption alone.
  const liveFlat = liveHolders.flatMap(h => h.runs).filter(r => r.text !== '');
  const clip = s => (s === undefined ? '<absent>' : JSON.stringify(String(s).slice(0, 40)));
  const diffIndex = liveFlat.length === storedFlat.length ? liveFlat.findIndex((r, i) => r.text !== storedFlat[i].text) : Math.min(liveFlat.length, storedFlat.length);
  const samePositions = liveFlat.length === storedFlat.length && diffIndex === -1;
  if (!samePositions) {
    const extraStoredRuns = storedFlat.length > liveFlat.length
      ? storedFlat.slice(liveFlat.length, liveFlat.length + 20).map((r, k) => ({ paragraphIndex: storedFlatParaIndex[liveFlat.length + k], text: clip(r.text), kind: r.kind }))
      : null;
    return {
      blocks, reconciled: false,
      reason: `live-document-differs-from-stored-package: run-count live=${liveFlat.length} stored=${storedFlat.length} first-diff-index=${diffIndex} live-text=${clip(liveFlat[diffIndex] && liveFlat[diffIndex].text)} stored-text=${clip(storedFlat[diffIndex] && storedFlat[diffIndex].text)}`,
      evidence: extraStoredRuns && extraStoredRuns.length ? { extraStoredRuns } : null,
    };
  }
  // GH #422/#479 follow-up (LIVE-measured finding): `h.runs` here is the
  // RAW live run list for one holder, never filtered -- unlike `liveFlat` above, which drops
  // every empty-text run BEFORE the `samePositions` length/text check runs. A live run whose own
  // text is empty (the module's own header comment named this "never observed", but a real
  // document CAN carry one: an rsid-only/formatting-marker run the live engine still surfaces as
  // a `.runs` entry even though storedRunsIn/bodyLevelStoredRunsIn excluded its stored
  // counterpart) has NO positional counterpart in `storedFlat` -- consuming `storedFlat[i++]` for
  // it anyway shifts every LATER run in this and every SUBSEQUENT holder by one position, and at
  // the end runs past `storedFlat.length` (`storedFlat[i]` undefined, `.noProof` throws). Empty
  // runs are therefore skipped here, on the SAME `text !== ''` rule `liveFlat` already used to
  // decide the match -- they keep their own, already-live-read `format` untouched (there is no
  // stored value to assign: no stored run was ever counted for them either).
  let i = 0;
  const patchHolder = h => ({ ...h, runs: Object.freeze(h.runs.map(r => (r.text !== '' ? Object.freeze({ ...r, format: Object.freeze({ ...r.format, noProof: storedFlat[i++].noProof }) }) : r))) });
  const newBlocks = (blocks || []).map(b => {
    if (b.kind === 'list') return { ...b, items: Object.freeze((b.items || []).map(it => (Array.isArray(it.runs) ? patchHolder(it) : it))) };
    if ((b.kind === 'paragraph' || b.kind === 'heading') && Array.isArray(b.runs)) return patchHolder(b);
    return b;
  });
  return { blocks: Object.freeze(newBlocks), reconciled: true, reason: null, evidence: null };
}

module.exports = { noProofOf, storedRunsIn, bodyLevelStoredRunsIn, findRunNoProof, reconcileRunNoProof };
