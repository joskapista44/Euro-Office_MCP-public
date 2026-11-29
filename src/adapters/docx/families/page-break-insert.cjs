'use strict';

const { norm } = require('../inventory.cjs');
const { resolveStableTarget } = require('../resolver.cjs');

/**
 * DOCX `page-break-insert` family (GH #455 U2, NEW_CAPABILITY): insert_page_break -- one manual page break (`<w:br w:type="page"/>`) at the END of an existing paragraph, so the
 * content that follows starts on the next page. Addressing is the SAME `{ afterParagraph }` anchor contract insert_section_break / insert_table use (the unique body-level paragraph or heading).
 *
 * LIVE-measured (GH #455 U1 probe, prod DS, the stored word/document.xml is the measure): `ApiRun.AddPageBreak()` stores exactly one `<w:br w:type="page" w:clear="all"/>` at the END of the
 * run it is called on; `ApiParagraph.AddPageBreak` does NOT exist on that runtime (the method is absent -- typeof measured). The command therefore calls AddPageBreak on the LAST run of
 * the anchor paragraph that carries text. NOT MEASURED, named: a paragraph whose last text-bearing run sits inside a hyperlink / field (the walk takes the paragraph's own direct
 * elements; a run without the method is a NAMED refusal `no-AddPageBreak`, never a guess), and the behaviour with track changes ON.
 *
 * Idempotency has to come from the STORED package: the live inventory shows no break at all (a break is a run-level child the HTML projection drops). classify therefore requires the
 * adapter's stored enrichment (`storedPageBreaks`, page-break-xml.cjs) -- the anchor paragraph already ENDING with a page break is SATISFIED (a retry never adds a second break); an unreadable
 * stored package is a NAMED FAIL_CLOSED (a guessed APPLY could double the break on a retry), and so is an anchor that is not unique in the stored package.
 *
 * Preservation: PRIMITIVE_INTEGRAL -- a break adds no body block, every paragraph's text is unchanged. The proof that the break landed is the post-save STORED verify
 * (storedPageBreakVerify below, run by the write tool on the saved package): the anchor gained exactly ONE page break, it ends the paragraph, every other paragraph's break count is unchanged.
 * Scope (MI NEM TARTOZIK BELE): a break before a paragraph (pageBreakBefore is format_text's), a break inside a table cell / list item, a column or line break.
 */

const TARGET_KINDS = Object.freeze(['paragraph', 'heading']);

function plan(step, index) {
  if (step.intent !== 'insert_page_break') return { ok: false, detail: `step ${index}: ${step.intent} is not a page-break-insert intent` };
  const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector'].includes(k));
  if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (insert_page_break).${extra[0]}` };
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Object.keys(sel).sort().join(',') !== 'afterParagraph') {
    return { ok: false, detail: `step ${index}: insert_page_break requires a selector of exactly { afterParagraph }` };
  }
  if (typeof sel.afterParagraph !== 'string' || !norm(sel.afterParagraph)) {
    return { ok: false, detail: `step ${index}: insert_page_break selector.afterParagraph must be a non-empty string` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: step.intent,
      selector: Object.freeze({ afterParagraph: sel.afterParagraph }),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- identity -------------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];

/** The unique body-level paragraph/heading named by `text`, never a table or list. */
function resolveAnchor(primary, text) {
  const r = resolveStableTarget(primary, { text });
  if (!r.ok) return r;
  if (!TARGET_KINDS.includes(r.target.kind)) return { ok: false, target: null, selector: r.selector, ambiguity: 'UNSUPPORTED_TARGET_KIND', kind: r.target.kind };
  return r;
}

const storedParagraphsOf = ctx => {
  const st = ctx && ctx.enrichment && ctx.enrichment.storedPageBreaks;
  return st && st.reconciled === true && Array.isArray(st.paragraphs) ? { ok: true, paragraphs: st.paragraphs } : { ok: false, reason: (st && st.reason) || 'no-stored-page-break-enrichment' };
};

// ---- classify / resolve ---------------------------------------------------------------------------

function classify(primary, op, ctx = {}) {
  const anchor = resolveAnchor(primary, op.selector.afterParagraph);
  if (!anchor.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-page-break-anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` } };
  const stored = storedParagraphsOf(ctx);
  if (!stored.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-page-break-stored-read-unavailable:${stored.reason}`, anchor: norm(anchor.target.text) } };
  const text = norm(anchor.target.text);
  const hits = stored.paragraphs.filter(p => norm(p.text) === text);
  if (hits.length !== 1) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-page-break-stored-anchor-${hits.length === 0 ? 'not-found' : 'ambiguous'}`, anchor: text, storedMatches: hits.length } };
  if (hits[0].endsWithBreak === true) return { state: 'SATISFIED', evidence: { anchor: text, storedBreaks: hits[0].count } };
  return { state: 'APPLY', evidence: { anchor: text, storedBreaksBefore: hits[0].count } };
}

function resolve(primary, selector) {
  const sel = selector || {};
  const anchor = resolveAnchor(primary, sel.afterParagraph);
  if (!anchor.ok) return { ok: false, target: null, selector, ambiguity: anchor.ambiguity };
  return { ok: true, target: { kind: 'insert_page_break_anchor', anchorText: norm(anchor.target.text) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'insert_page_break_anchor' && target.anchorText === norm(op.selector.afterParagraph)
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'insert-page-break-anchor-target-unresolved' };
}

// ---- lower ----------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'page-break-insert', action: 'insert', anchorText: target.anchorText });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand. Re-locates the anchor by the same text-matching convention every DOCX write family uses (re-checked for uniqueness inside the sandbox), takes the LAST direct element of
 * the paragraph that carries text, and calls AddPageBreak() on it. Every guard miss returns a NAMED reason (the receipt records it); a setter's return value is RECORDED, never trusted --
 * the SAVED package is the proof.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const textOpts = { Numbering: false };
  const lookupTextOf = p => String(p.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '');
  const n = doc.GetElementsCount();
  let found = null;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && lookupTextOf(e) === m.anchorText) {
      if (found) return { ok: false, reason: 'anchor-ambiguous-live' };
      found = e;
    }
  }
  if (!found) return { ok: false, reason: 'anchor-not-found-live' };
  const count = typeof found.GetElementsCount === 'function' ? found.GetElementsCount() : 0;
  let run = null;
  for (let j = count - 1; j >= 0; j -= 1) {
    const el = found.GetElement(j);
    if (el && typeof el.GetText === 'function' && String(el.GetText() || '') !== '') { run = el; break; }
  }
  if (!run) return { ok: false, reason: 'no-text-run' };
  if (typeof run.AddPageBreak !== 'function') return { ok: false, reason: 'no-AddPageBreak' };
  const ret = run.AddPageBreak();
  return { ok: ret !== false, added: ret !== false, ret: ret === undefined ? null : ret };
} catch (e) { return { ok: false, reason: 'threw', detail: String((e && e.message) || e).slice(0, 160) }; }
`;
}

// ---- verify (LIVE view; the stored package is checked by storedPageBreakVerify, post-save) ----------

const bodyTexts = primary => blocksOf(primary).filter(b => b.kind === 'paragraph' || b.kind === 'heading').map(b => norm(b.text));

/** The live inventory cannot see a page break, so L1 only holds that the anchor is still the one unique paragraph and the body text is unchanged. */
function verifyPrimitive(op, before, after) {
  const anchorAfter = resolveAnchor(after && after.primary, op.selector.afterParagraph);
  if (!anchorAfter.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the after-state' } };
  const same = JSON.stringify(bodyTexts(before && before.primary)) === JSON.stringify(bodyTexts(after && after.primary));
  return { ok: same, evidence: { anchor: norm(anchorAfter.target.text), bodyTextUnchanged: same, note: 'the break itself is proven by the post-save stored verify, not by the live view' } };
}

function verifyPreservation(op, before, after) {
  const same = JSON.stringify(blocksOf(before && before.primary).map(b => [b.kind, norm(b.text)])) === JSON.stringify(blocksOf(after && after.primary).map(b => [b.kind, norm(b.text)]));
  return { ok: same, evidence: { sameBody: same } };
}

function wholeTaskChecks(op, finalObservation) {
  return [{ name: `${op.id}: the page-break anchor is still one resolvable paragraph after the task`, ok: resolveAnchor(finalObservation && finalObservation.primary, op.selector.afterParagraph).ok === true }];
}

// refs: none -- a page break is not a body text unit a later step can name
function producedText() { return null; }

/**
 * POST-SAVE stored verify: `before` / `after` = storedPageBreaks(documentXml).paragraphs of the package BEFORE the write and the SAVED package. VERIFIED only when the anchor gained EXACTLY
 * one page break, that break ends the paragraph, the paragraph list has the same length with the same texts, and no OTHER paragraph's break count moved.
 */
function storedPageBreakVerify(op, before, after) {
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', failureReason: 'stored-page-breaks-unreadable' };
  if (before.length !== after.length) return { status: 'MISMATCH', mismatches: [], failureReason: `stored-paragraph-count-changed:${before.length}->${after.length}` };
  const anchor = norm(op.selector.afterParagraph);
  const idx = before.map((p, i) => (norm(p.text) === anchor ? i : -1)).filter(i => i >= 0);
  if (idx.length !== 1) return { status: 'NOT_MEASURED', failureReason: `stored-anchor-${idx.length === 0 ? 'not-found' : 'ambiguous'}-in-the-before-package` };
  const mismatches = [];
  for (let i = 0; i < before.length; i += 1) {
    if (norm(before[i].text) !== norm(after[i].text)) { mismatches.push({ part: 'paragraph-text', want: norm(before[i].text), have: norm(after[i].text) }); continue; }
    if (i === idx[0]) continue;
    if (before[i].count !== after[i].count) mismatches.push({ part: 'other-paragraph-break-count', want: before[i].count, have: after[i].count, paragraph: norm(before[i].text) });
  }
  const a = after[idx[0]];
  const want = before[idx[0]].count + 1;
  if (a.count !== want) mismatches.push({ part: 'anchor-break-count', want, have: a.count });
  else if (a.endsWithBreak !== true) mismatches.push({ part: 'anchor-break-not-at-end', want: true, have: a.endsWithBreak });
  const first = mismatches[0];
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, ...(first ? { failureReason: first.part === 'other-paragraph-break-count' ? 'other-paragraph-break-count-changed' : first.part === 'anchor-break-count' ? `anchor-break-count:want-${first.want}-have-${first.have}` : first.part } : {}), anchorBreaks: a.count };
}

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, storedPageBreakVerify, resolveAnchor, TARGET_KINDS };
