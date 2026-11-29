'use strict';

const { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal } = require('./paragraph-lookup.cjs');
const { isExemptRemoval, isExemptAnchored, withPendingRevisionPreservation, pendingRevisionTargetGate, textHostBlocks } = require('./doc-level-revision-exemption.cjs');
const { norm, resolveTextUnit, textUnits } = require('../inventory.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets } = require('./track-on-bracket.cjs');

/**
 * DOCX `rich-inline` family (M4 Wave 3): add_bookmark (P0), add_link (P1, PRIMITIVE_INTEGRAL).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   operations  docx-rich-structures.cjs normalizeRichOperation (bookmark name ^[A-Za-z_][A-Za-z0-9_]{0,39}$)
 *   target      docx-rich-structures.cjs:52-63 (paragraph / heading / list item, exactly one exact occurrence)
 *   lower       coedit-docx-rich-structures.cjs:44 (range.AddBookmark), docx-session-rich-structures.cjs:115
 *               (effective TextPr before -> paragraph.AddHyperlink -> SetTextPr(before)) -- the link
 *               is re-scoped to the target RANGE here, see below
 *   L1          docx-rich-structures.cjs:80-87; link P1 docx-session-rich-structures.cjs:129 +
 *               docx-session-basic-edit.cjs:20 comparableProperties (7 keys, underline included)
 *   retry / L2  docx-agent-idempotency.cjs:181-187, docx-agent-whole-verify.cjs:77
 *
 * Measured live before migrating (test/live/docx-rich-probe*.live.cjs, three runs 2026-09-24):
 *   - the source READS all of this through frame.evaluate (bookmark manager, getSelectedElements);
 *     the public Builder getters answer the same inside callCommand, so the driver's read-only query
 *     carries them: bookmarks (GetAllBookmarksNames + GetBookmarkRange text), hyperlink children
 *     (url, screen tip, displayed text), and the cursor context (GetCurrentFootEndnote() null);
 *   - a bookmark written while the cursor is inside a note lands in the wrong place (empty range,
 *     the name twice after reload) and Search does not reveal that state -- so a bookmark write
 *     requires the MAIN body, read before planning and re-checked inside the command;
 *   - after AddHyperlink the "Hyperlink" character style changes the effective underline/colour;
 *     SetTextPr(before) restores the seven compared properties (probe 3: all equal);
 *   - the source's ApiParagraph.AddHyperlink wraps the WHOLE paragraph: a note reference already in
 *     it moves inside the link and loses its reference style (blue, underlined, not superscript --
 *     the package keeps it), so a later read no longer finds it (probe 4; the first W3 LIVE run,
 *     w3_mixed). ApiRange.AddHyperlink on the exact target text leaves the reference outside with
 *     its style, keeps the seven properties, and links a plain paragraph the same way (probe 5).
 *
 * Where the target differs from the source, stated:
 *   enrichment  NONE. The source took the bookmark duplicate guard from the PACKAGE; the live
 *               public read is the authority here (the package lags the save by ~10 s, and the
 *               document-server package URL answered 403 inside a session -- rich probe 2).
 *   L1 bookmark the name exactly once AND its range is the target text (the source counted names only).
 *   link scope the exact target-text RANGE, not the paragraph (source: paragraph.AddHyperlink, which
 *               damages an existing note reference -- a source defect; same result on a plain
 *               paragraph). L3 also keeps the target's note references (the damage is caught at the
 *               primitive, not only by a later note's L2).
 *   retry       an existing bookmark / link on the target is SATISFIED only when it is exactly the
 *               requested one; anything else on the target fails closed (never a second write).
 *   selector    text or ref only.
 *
 * GH #266 -- an optional `matchText` (the format_text pattern): the selector names the PARENT unit by its exact text, the bookmark / link covers `matchText`, which must occur EXACTLY ONCE in
 * that unit. Without it everything above is unchanged (the whole unit). The lowering resolves the parent by the same exact document Search, then `paragraph.Search(matchText)` exactly once,
 * and calls the SAME ApiRange.AddBookmark / AddHyperlink the whole-unit path calls (measured, rich probes 1-5) -- only the range is smaller; a sub-range inside a larger text is not yet LIVE-measured.
 *
 * GH #378 -- `remove_bookmark { name }` (NEW_INTENTS, capabilities.cjs; no selector, no matchText --
 * a bookmark's identity IS its name, unlike add_bookmark/add_link's text-targeted model above).
 * Source-reading (sdkjs/word sdk-all.js): `ApiDocument.prototype.DeleteBookmark(sName)` is PUBLIC
 * and removes BOTH the bookmarkStart and bookmarkEnd of the named bookmark (the call chain's own
 * CParagraphBookmark.RemoveBookmark on each end), leaving every other bookmark and the paragraph
 * text untouched -- but it returns `true` whenever `sName` is a string, existing or not, so the
 * return value is NEVER evidence (the SAME principle as every other family in this adapter). It does
 * NOT filter reserved/internal names (`_GoBack`) the way GetBookmarkRange does -- that filter is
 * re-created here, at plan time, pre-dispatch. LIVE probe (test/live/docx-gh378-remove-bookmark-
 * probe.live.cjs): a named delete next to two others -- gone from BOTH the
 * in-session GetAllBookmarksNames() and the saved document.xml, the other two and the paragraph text
 * unchanged; a retry on the same, already-removed name is a no-op; a non-existent name likewise
 * changes nothing (DeleteBookmark's `true` notwithstanding). `_GoBack`, created by OUR OWN
 * AddBookmark as a stand-in for Word's internal one (IsInternalUseBookmark is name-only, so this
 * stand-in is an honest subject for it): the LIVE run found AddBookmark('_GoBack') itself
 * returns true but GetAllBookmarksNames() never lists it, even right after the add -- the
 * list-based reader is blind to this name from the start, so the delete round on it was
 * NOT_MEASURED (not PASS, not FAIL: there was nothing in the list-based observation to confirm
 * removed). The reserved-name gate below refuses any `_`-leading name before any dispatch either
 * way, so this engine quirk never reaches the product.
 */

const BOOKMARK_NAME = /^[A-Za-z_][A-Za-z0-9_]{0,39}$/;
const TEXT_KEYS = ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'language'];

function selectorCheck(step, index) {
  const sel = step.selector;
  if (!sel || typeof sel !== 'object') return { ok: false, detail: `step ${index}: ${step.intent} requires a selector` };
  const keys = Object.keys(sel);
  const textSel = keys.length === 1 && typeof sel.text === 'string' && sel.text.trim() !== '';
  const refSel = keys.length === 1 && typeof sel.ref === 'string' && sel.ref !== '';
  if (!textSel && !refSel) return { ok: false, detail: `step ${index}: a ${step.intent} selector is { text } or { ref } in M4 Wave 3 (got: ${keys.join(', ') || 'nothing'})` };
  return { ok: true };
}

/** `_GoBack` and every other leading-underscore name: IsInternalUseBookmark (sdkjs) is name-only,
 * and DeleteBookmark does NOT re-run that filter -- it is re-created here, pre-dispatch, named. */
const RESERVED_BOOKMARK_NAME = /^_/;
const REMOVE_BOOKMARK_STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'name']);

function plan(step, index) {
  if (step.intent === 'remove_bookmark') {
    for (const key of Object.keys(step)) {
      if (!REMOVE_BOOKMARK_STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (remove_bookmark).${key}` };
    }
    const name = typeof step.name === 'string' ? step.name.trim() : '';
    if (RESERVED_BOOKMARK_NAME.test(name)) return { ok: false, detail: `step ${index}: remove_bookmark name "${name}" is reserved (docx-bookmark-name-reserved: a leading "_" names an internal-use bookmark like _GoBack)` };
    if (!BOOKMARK_NAME.test(name)) return { ok: false, detail: `step ${index}: remove_bookmark requires a name matching ${BOOKMARK_NAME}` };
    return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, name, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
  }
  const s = selectorCheck(step, index);
  if (!s.ok) return s;
  if (step.matchText !== undefined && (typeof step.matchText !== 'string' || !step.matchText.trim())) return { ok: false, detail: `step ${index}: ${step.intent} matchText must be a non-empty string` };
  const op = { id: step.id || `s${index}`, intent: step.intent, selector: step.selector, ...(step.matchText !== undefined ? { matchText: step.matchText } : {}), ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'add_bookmark') {
    const name = typeof step.name === 'string' ? step.name.trim() : '';
    if (!BOOKMARK_NAME.test(name)) return { ok: false, detail: `step ${index}: add_bookmark requires a name matching ${BOOKMARK_NAME}` };
    return { ok: true, operation: { ...op, name, preservationMode: 'PRIMITIVE_INTEGRAL' } };
  }
  if (step.intent === 'add_link') {
    const url = typeof step.url === 'string' ? step.url.trim() : '';
    if (!url) return { ok: false, detail: `step ${index}: add_link requires a url` };
    if (step.tooltip !== undefined && typeof step.tooltip !== 'string') return { ok: false, detail: `step ${index}: add_link tooltip must be a string` };
    return { ok: true, operation: { ...op, url, tooltip: step.tooltip || '', preservationMode: 'PRIMITIVE_INTEGRAL' } };
  }
  return { ok: false, detail: `step ${index}: ${step.intent} is not a rich-inline intent` };
}

/** The target text an operation names (a ref resolves to the planned semantic text). */
function keyText(op) {
  if (op.selector && op.selector.ref !== undefined) return typeof op.refText === 'string' ? op.refText : null;
  return op.selector ? op.selector.text : null;
}

/**
 * The ONE paragraph / heading / list item with this text, and no table cell with it either (the
 * write finds its range by an exact document Search, which would see a cell too -- source
 * searchableExactTextCount). Anything else is not a target.
 */
function inlineTarget(primary, text) {
  if (typeof text !== 'string' || !norm(text)) return { ok: false, reason: 'target-text-unknown' };
  const r = resolveTextUnit(primary, text);
  let cells = 0;
  for (const b of (primary && primary.blocks) || []) if (b.kind === 'table') for (const row of b.rows || []) for (const c of row) if (norm(c.text) === norm(text)) cells += 1;
  if (!r.ok) return { ok: false, reason: r.reason === 'text-unit-ambiguous' ? 'target-ambiguous' : 'target-not-found', count: r.count + cells };
  if (cells) return { ok: false, reason: 'target-ambiguous', count: 1 + cells };
  return { ok: true, text: r.unit.text, kind: r.unit.kind, node: r.unit.node };
}

const occurrencesOf = (hay, needle) => { let n = 0; for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + 1)) n += 1; return n; };

/** The parent unit (inlineTarget) and, with a matchText, the text the bookmark / link covers: it must occur exactly once in the parent. `covered` = the covered text. */
function rangeTarget(primary, op) {
  const t = inlineTarget(primary, keyText(op));
  if (!t.ok) return t;
  if (op.matchText === undefined) return { ...t, covered: t.text };
  const n = occurrencesOf(t.text, op.matchText);
  if (n !== 1) return { ok: false, reason: n === 0 ? 'match-not-found' : 'match-ambiguous', count: n };
  return { ...t, covered: op.matchText };
}

const docOf = primary => (primary && primary.document) || null;

function bookmarksNamed(primary, name) {
  const d = docOf(primary);
  if (!d || !Array.isArray(d.bookmarks)) return null;
  return d.bookmarks.filter(b => b.name === name);
}

/**
 * The screen tip the link carries. ApiRange.AddHyperlink with an EMPTY tip writes nothing (W3 LIVE
 * run 2, m4-wave1-1790254996349-d77605: no hyperlink); the source's paragraph method with an empty
 * tip leaves the editor default, the url (runs 1-2 source final state). Without a tooltip the url is
 * therefore passed explicitly -- the same durable state as the source.
 */
const tipOf = op => op.tooltip || op.url;
const linkMatches = (l, op, text) => l.url === op.url && l.tip === tipOf(op) && norm(l.text) === norm(text);

/**
 * GH #266 gate geometry (g266v2 ROUND9: a bookmark INSIDE a link -> DISPATCHED_OUTCOME_UNKNOWN, reads unproven). The bookmark range is [start, end) in the unit text (the whole unit without
 * matchText; matchText occurs exactly once, rangeTarget). Every occurrence of every link text in the unit is tested against it, and ANY intersection refuses, named by the geometry:
 *   bookmark-target-holds-a-hyperlink     the range ENCLOSES a link (link inside the range, incl. an equal range)
 *   bookmark-target-inside-a-hyperlink    the range lies INSIDE a link (link strictly larger on at least one side)
 *   bookmark-target-overlaps-a-hyperlink  partial overlap
 * A link text not found verbatim in the unit text (whitespace normalisation) falls back to the normalised containment test in both directions (enclose / inside); a PARTIAL overlap of such a
 * link is not detectable from the texts and stays measured by the g266 probe. A link with an empty text is ignored (as before); an unreadable link list is not a reason here.
 */
function hyperlinkOverlap(t, matchText) {
  const links = Array.isArray(t.node.hyperlinks) ? t.node.hyperlinks.filter(l => norm(l.text) !== '') : [];
  const start = matchText === undefined ? 0 : t.text.indexOf(matchText);
  const end = start + (matchText === undefined ? t.text.length : matchText.length);
  const found = { holds: [], inside: [], overlaps: [] };
  for (const l of links) {
    const text = String(l.text);
    let placed = false;
    for (let at = t.text.indexOf(text); at >= 0; at = t.text.indexOf(text, at + 1)) {
      placed = true;
      const le = at + text.length;
      if (!(at < end && start < le)) continue;
      if (start <= at && le <= end) found.holds.push(l);
      else if (at <= start && end <= le) found.inside.push(l);
      else found.overlaps.push(l);
    }
    if (!placed) {
      if (norm(t.covered).includes(norm(l.text))) found.holds.push(l);
      else if (norm(l.text).includes(norm(t.covered))) found.inside.push(l);
    }
  }
  if (found.holds.length) return { reason: 'bookmark-target-holds-a-hyperlink', links: found.holds };
  if (found.inside.length) return { reason: 'bookmark-target-inside-a-hyperlink', links: found.inside };
  if (found.overlaps.length) return { reason: 'bookmark-target-overlaps-a-hyperlink', links: found.overlaps };
  return null;
}

// ---- classify / resolve -------------------------------------------------------------------------

/**
 * Fresh LIVE classification:
 *   target absent / ambiguous / the needed read unread                    -> FAIL_CLOSED
 *   the requested bookmark / link is already there, exactly               -> SATISFIED
 *   a bookmark with this name elsewhere, or another link on the target    -> FAIL_CLOSED
 *   the editor cursor is not in the main body                             -> FAIL_CLOSED
 *   otherwise                                                              -> APPLY
 */
/**
 * GH #418 v2: a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from this family's own
 * classifyInner() (e.g. a feature-specific unreadable-list refusal) always wins -- the
 * document-wide tracked-changes check only overrides a result that was about to let a
 * write through (APPLY/SATISFIED). This still refuses EVERY dispatch on a document whose
 * track-changes state is unobservable or carries a pending revision (paragraph-lookup.cjs's
 * own header comment has the full reasoning), it just never masks a MORE specific existing
 * refusal with the generic one.
 */
/**
 * GH #479 U11.2c-A (track mode ON): add_link is opened under track mode ONLY through the word /10 Bridge capability docx.hyperlink.add.tracked.write/v1 (the measured REVERSIBLE tracked-replace technique, LIVE
 * q-v121), only for a link over the WHOLE text of a plain body paragraph (a matchText range, a heading / list item / table cell target is not this technique), and only on a runtime that carries it (a dispatch-BEFORE
 * refusal elsewhere). Every refusal is decided from the fresh read, before any dispatch; the Bridge re-checks the live target and refuses with mutation NONE before its first write. Track mode OFF and an
 * unobservable revision state keep the family's existing path (the latter is refused by the document-wide gate below, named revision-state-unobservable).
 */
function classifyTrackedAddLink(primary, op) {
  const r = classifyInner(primary, op);
  if (r.state !== 'APPLY') return r;
  if (!primary || !primary.internalGate || primary.internalGate.hyperlinkAddTrackedBridge !== true) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-hyperlink-add-tracked-bridge-runtime-not-proven' } };
  }
  if (op.matchText !== undefined) return { state: 'FAIL_CLOSED', evidence: { reason: 'add_link-track-mode-match-text-unsupported' } };
  const t = rangeTarget(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `${op.intent}-${t.reason}`, count: t.count } };
  if (t.kind !== 'paragraph') return { state: 'FAIL_CLOSED', evidence: { reason: 'add_link-track-mode-unit-kind-unsupported', unitKind: t.kind } };
  return pendingRevisionTargetGate(primary, op, textHostBlocks(primary, t.text)) || { state: 'APPLY', evidence: { text: t.text, tracked: true } };
}

function classify(primary, op) {
  if (op.intent === 'add_link' && isTrackModeOn(primary)) return classifyTrackedAddLink(primary, op);
  const result = classifyInner(primary, op);
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    const pendingOnly = !!trackGate && !!trackGate.evidence && trackGate.evidence.reason === 'document-has-pending-revisions';
    // GH #479 U10.5: this family's own copy of the document-wide gate honors the same exemption as the adapter-level one -- `document-has-pending-revisions` ONLY.
    if (pendingOnly && isExemptRemoval(op)) return result;
    // GH #479 U10.9: add_bookmark / add_link too, but only past the dispatch-BEFORE target gate (the host is the block of the one text unit the range sits in).
    if (pendingOnly && isExemptAnchored(op)) {
      if (result.state !== 'APPLY') return result;
      const t = rangeTarget(primary, op);
      return pendingRevisionTargetGate(primary, op, t.ok ? textHostBlocks(primary, t.text) : []) || result;
    }
    if (trackGate) return trackGate;
  }
  return result;
}
function classifyInner(primary, op) {

  if (op.intent === 'remove_bookmark') {
    const same = bookmarksNamed(primary, op.name);
    if (!same) return { state: 'FAIL_CLOSED', evidence: { reason: 'bookmarks-unreadable' } };
    // target absent is NEVER satisfied here: the DeleteBookmark receipt
    // is not evidence either way, so "already gone" and "never existed / a typo" are indistinguishable
    // from this read alone -- both refuse, named, never guessed into a silent success.
    if (same.length === 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-bookmark-target-not-found', name: op.name } };
    if (same.length > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-bookmark-ambiguous', name: op.name, count: same.length } };
    return { state: 'APPLY', evidence: { name: op.name, text: same[0].text } };
  }
  const t = rangeTarget(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `${op.intent}-${t.reason}`, count: t.count } };
  const d = docOf(primary);
  if (op.intent === 'add_bookmark') {
    const same = bookmarksNamed(primary, op.name);
    if (!same) return { state: 'FAIL_CLOSED', evidence: { reason: 'bookmarks-unreadable', text: t.text } };
    if (same.length === 1 && norm(same[0].text) === norm(t.covered)) return { state: 'SATISFIED', evidence: { text: t.text, name: op.name, proof: 'fresh-live-bookmark-range-is-target' } };
    if (same.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'bookmark-name-exists', name: op.name, ranges: same.map(b => b.text) } };
    // GH #266 (g266v1 ROUND4B, LIVE): a bookmark range that ENCLOSES a hyperlink LANDS in the file and then every rich read of the document (bookmarks, hyperlinks) is unreadable, even in a fresh
    // process -- stopped here, before any dispatch. Only the bookmark side is gated: a bookmark first and a link over the same unit afterwards is LIVE-green (M4-W3 w3_mixed). A hyperlink read that is
    // unreadable is not a reason here (the unreadable case keeps its old behaviour); a bookmark range INSIDE a link, or half over one, is not detectable from the texts alone and is measured by the g266 probe.
    const hit = hyperlinkOverlap(t, op.matchText);
    if (hit) return { state: 'FAIL_CLOSED', evidence: { reason: hit.reason, text: t.text, ...(op.matchText !== undefined ? { matchText: op.matchText } : {}), links: hit.links.map(l => l.url) } };
  } else {
    const links = t.node.hyperlinks;
    if (!Array.isArray(links)) return { state: 'FAIL_CLOSED', evidence: { reason: 'hyperlinks-unreadable', text: t.text } };
    if (op.matchText !== undefined) {
      const sameRange = links.filter(l => norm(l.text) === norm(t.covered));
      if (sameRange.length === 1 && linkMatches(sameRange[0], op, t.covered)) return { state: 'SATISFIED', evidence: { text: t.text, matchText: op.matchText, url: op.url, proof: 'fresh-live-hyperlink-is-requested' } };
      const overlap = links.filter(l => norm(l.text).includes(norm(t.covered)) || norm(t.covered).includes(norm(l.text)));
      if (overlap.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'target-already-linked', text: t.text, matchText: op.matchText, links: overlap.map(l => l.url) } };
    } else if (links.length === 1 && linkMatches(links[0], op, t.text)) return { state: 'SATISFIED', evidence: { text: t.text, url: op.url, proof: 'fresh-live-hyperlink-is-requested' } };
    else if (links.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'target-already-linked', text: t.text, links: links.map(l => l.url) } };
    if (!t.node.props) return { state: 'FAIL_CLOSED', evidence: { reason: 'run-properties-unreadable', text: t.text } };
  }
  if (!d || d.inMainBody !== true) return { state: 'FAIL_CLOSED', evidence: { reason: 'editor-not-in-main-body', text: t.text, inMainBody: d ? d.inMainBody : null } };
  return { state: 'APPLY', evidence: { text: t.text } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (op && op.intent === 'remove_bookmark') {
    const same = bookmarksNamed(primary, op.name);
    if (!same) return { ok: false, target: null, selector, ambiguity: 'BOOKMARKS_UNREADABLE' };
    if (same.length !== 1) return { ok: false, target: null, selector, ambiguity: same.length === 0 ? 'TARGET_NOT_FOUND' : 'AMBIGUOUS' };
    return { ok: true, target: { kind: 'bookmark_remove', name: op.name, text: same[0].text }, selector, ambiguity: null };
  }
  let text = selector && selector.text;
  if (selector && selector.ref !== undefined) {
    const ref = ctx.refs && ctx.refs[selector.ref];
    text = ref && ref.evidence && ref.evidence.text;
    if (typeof text !== 'string') return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
    if (op && typeof op.refText === 'string' && norm(op.refText) !== norm(text)) return { ok: false, target: null, selector, ambiguity: 'REF_RESULT_MISMATCH' };
  }
  const t = inlineTarget(primary, text);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: t.reason.replace(/^target-/, '').toUpperCase() };
  // GH #479 U11.2c-A: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read classify() relies on; only the measured shape (add_link, no matchText).
  return { ok: true, target: { kind: t.kind, text: t.text, ...(op && op.intent === 'add_link' && op.matchText === undefined && isTrackModeOn(primary) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (op.intent === 'remove_bookmark') {
    return target && target.kind === 'bookmark_remove' && target.name === op.name ? { ok: true } : { ok: false, dispatched: false, detail: 'bookmark-remove-target-unresolved' };
  }
  return target && typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'rich-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  if (op.intent === 'add_link' && target.__trackedWrite === true) {
    const tmeta = Object.freeze({ family: 'rich-inline', action: 'linkTracked', targetText: target.text, url: op.url, tooltip: tipOf(op), bridgeHyperlinkAddTracked: true, tracked: true, sessionAuthor: true });
    return { kind: 'callCommand', body: trackedBracketBody(commandBodyTracked(tmeta), { receiptOnUndefined: false, writeFailureReason: 'hyperlink-add-tracked-write-threw' }), meta: tmeta };
  }
  if (op.intent === 'remove_bookmark') {
    const meta = Object.freeze({ family: 'rich-inline', action: 'removeBookmark', name: op.name });
    return { kind: 'callCommand', body: removeBookmarkCommandBody(meta), meta };
  }
  const meta = Object.freeze(op.intent === 'add_bookmark'
    ? { family: 'rich-inline', action: 'bookmark', targetText: target.text, name: op.name, ...(op.matchText !== undefined ? { matchText: op.matchText } : {}) }
    : { family: 'rich-inline', action: 'link', targetText: target.text, url: op.url, tooltip: tipOf(op), ...(op.matchText !== undefined ? { matchText: op.matchText } : {}) });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** GH #479 U11.2c-A: the body that runs INSIDE the track bracket. The driver prepends gh479U112caAddTrackedPrelude() (__eoGh479U112caAddTracked), defined ONLY on this command; the Bridge handler resolves the
 * paragraph itself and refuses with mutation NONE before its first write. It returns { ok: true } or the named refusal object, which the bracket passes through untouched. */
function commandBodyTracked(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  return __eoGh479U112caAddTracked({ text: m.targetText, url: m.url, tooltip: m.tooltip });
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

/** remove_bookmark: re-verifies the name is STILL in the LIVE list before dispatch (never on the
 * stale pre-write read), then Api.GetDocument().DeleteBookmark(name) -- the one public call
 * found. DeleteBookmark's own return value is never checked: it is `true` whenever
 * the argument is a string, existing or not (source-confirmed, not evidence of anything). */
function removeBookmarkCommandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  if (!doc) return;
  if ((doc.GetAllBookmarksNames() || []).indexOf(m.name) === -1) return;
  doc.DeleteBookmark(m.name);
} catch (_) {}
`;
}

/**
 * One callCommand. The target by its exact text; the cursor must be in the main body (a bookmark
 * written from inside a note lands wrong -- rich probe 1). A name that already exists -> no write.
 * The link covers the exact target text (the range, not the paragraph -- probe 5) and keeps its
 * effective text properties: read before, restored after (source parity, probe 3).
 */
function commandBody(meta) {
  // the whole-unit lowering is the one measured in rich probes 1-5, byte for byte; only a matchText step gets the in-paragraph range search (GH #266)
  const EXACT = meta.matchText === undefined
    ? `${EXACT_PARAGRAPH_LOOKUP}
  const exact = () => {
    const r = unitRangeOf(m.targetText);
    return r && String(r.GetText(textOpts) || '') === m.targetText ? [r] : [];
  };`
    : `${EXACT_PARAGRAPH_LOOKUP}
  const exact = () => {
    const paragraph = exactParagraphOf(m.targetText);
    if (!paragraph || typeof paragraph.Search !== 'function') return [];
    return (paragraph.Search(m.matchText, true) || []).filter(r => String(r.GetText(textOpts) || '') === m.matchText);
  };`;
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc || doc.GetCurrentFootEndnote() !== null) return;
  ${EXACT}
  const hits = exact();
  if (hits.length !== 1) return;
  if (m.action === 'bookmark') {
    if ((doc.GetAllBookmarksNames() || []).indexOf(m.name) >= 0) return;
    hits[0].AddBookmark(m.name);
    return;
  }
  const before = hits[0].GetTextPr();
  if (!before || !hits[0].AddHyperlink(m.url, m.tooltip)) return;
  // the properties go back on the range the link was added on: once linked, neither the paragraph-position range (the
  // hyperlink takes a position) nor the in-paragraph search finds the text again (measured LIVE, docs/evidence/add-link-lookup-regression-probe-20261029.json)
  hits[0].SetTextPr(before);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** remove_bookmark L1: the target name gone from the fresh GetAllBookmarksNames()-equivalent read,
 * AND the list exactly one shorter -- not the DeleteBookmark return value (never evidence, U1). */
function verifyRemoveBookmarkPrimitive(op, before, after) {
  const beforeList = (docOf(before && before.primary) || {}).bookmarks;
  if (!Array.isArray(beforeList) || !beforeList.some(b => b.name === op.name)) return { ok: false, evidence: { reason: 'before-bookmark-unresolved' } };
  const afterList = (docOf(after && after.primary) || {}).bookmarks;
  if (!Array.isArray(afterList)) return { ok: false, evidence: { reason: 'after-bookmarks-unreadable' } };
  const stillPresent = afterList.filter(b => b.name === op.name).length;
  const ok = stillPresent === 0 && afterList.length === beforeList.length - 1;
  return { ok, evidence: { name: op.name, countBefore: beforeList.length, countAfter: afterList.length, stillPresent } };
}

/** L1 in the FRESH after-state. */
/**
 * GH #479 U11.2c-A: the tracked add's revision proof, from the before-state's OWN track flag (re-read, never a dispatch-side flag): at least one new revision, every new revision bound to the target paragraph's
 * block (the block index the BEFORE-state read gives it -- after the write the paragraph text carries the deleted AND the inserted text, so a text match on the after-state is not reliable), no before-state
 * revision lost. Whether the new link is also LISTED by the hyperlink read is reported in the evidence, not required: the revisions are the proof.
 */
function trackedAddProof(op, before, after) {
  if (op.intent !== 'add_link' || !isTrackModeOn(before && before.primary)) return null;
  const b = rangeTarget(before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}`, level: 'HYPERLINK_ADD_TRACKED' } };
  return newRevisionsBoundToTargets(before, after, [], { allowBlocks: textHostBlocks(before.primary, b.text), level: 'HYPERLINK_ADD_TRACKED' });
}

function verifyPrimitive(op, before, after) {
  const tp = trackedAddProof(op, before, after);
  if (tp) {
    const b0 = rangeTarget(before.primary, op);
    const a0 = b0.ok ? inlineTarget(after.primary, b0.text) : null;
    const observed = a0 && a0.ok ? a0.node.hyperlinks : null;
    return { ok: tp.ok, evidence: { tracked: true, linkListed: Array.isArray(observed) ? observed.some(l => l.url === op.url) : null, ...tp.evidence } };
  }
  if (op.intent === 'remove_bookmark') return verifyRemoveBookmarkPrimitive(op, before, after);
  const b = rangeTarget(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (op.intent === 'add_bookmark') {
    const same = bookmarksNamed(after.primary, op.name);
    const ok = !!same && same.length === 1 && norm(same[0].text) === norm(b.covered);
    return { ok, evidence: { text: b.text, ...(op.matchText !== undefined ? { matchText: op.matchText } : {}), name: op.name, observed: same ? same.map(x => x.text) : 'unread' } };
  }
  const a = inlineTarget(after.primary, b.text);
  const links = a.ok ? a.node.hyperlinks : null;
  const ranged = Array.isArray(links) && op.matchText !== undefined ? links.filter(l => norm(l.text) === norm(b.covered)) : links;
  const ok = Array.isArray(ranged) && ranged.length === 1 && linkMatches(ranged[0], op, b.covered);
  return { ok, evidence: { text: b.text, ...(op.matchText !== undefined ? { matchText: op.matchText } : {}), expected: { url: op.url, tooltip: tipOf(op) }, observed: links || (a.ok ? 'unread' : a.reason) } };
}

// ---- L3 round trip: everything the link must not touch, as far as the live read observes it ----

const count = list => { const m = new Map(); for (const k of list) m.set(k, (m.get(k) || 0) + 1); return m; };
function sameMultiset(a, b) {
  const x = count(a); const y = count(b);
  const diff = [];
  for (const k of new Set([...x.keys(), ...y.keys()])) if ((x.get(k) || 0) !== (y.get(k) || 0)) diff.push({ key: k, before: x.get(k) || 0, after: y.get(k) || 0 });
  return { ok: diff.length === 0, diff };
}
// a NAMED unreadable field (a string, 'UNOBSERVABLE:<call>') is the same 'unread' state as an absent one: the message text must not decide whether two units are equal
const knownField = v => (v && typeof v === 'object' ? v : 'unread');
const unitKey = u => JSON.stringify([u.kind, norm(u.text), knownField(u.node.hyperlinks), knownField(u.node.noteRefs)]);
const tableKey = b => JSON.stringify((b.rows || []).map(r => r.map(c => norm(c.text))));
const imageKey = i => JSON.stringify([i.src || null, i.alt || null, i.title || null]);

/**
 * Every OTHER text unit (text, kind, its hyperlinks and note references), every table shape and
 * image, and the document-level rich read (bookmarks with their range text, footnote and endnote
 * texts) -- unchanged. Only what the live read observes is claimed; an unread side is a failure.
 */
function roundTrip(before, after, targetText, afterAlsoExcludes = []) {
  const want = norm(targetText);
  const alsoAfter = afterAlsoExcludes.map(norm);
  const others = (p, side) => textUnits(p).filter(u => norm(u.text) !== want && !(side === 'after' && alsoAfter.includes(norm(u.text)))).map(unitKey);
  const d = p => p.document || {};
  const list = (p, k) => (Array.isArray(d(p)[k]) ? d(p)[k] : null);
  const rich = ['bookmarks', 'footnotes', 'endnotes'].map(k => {
    const b = list(before, k); const a = list(after, k);
    if (!b || !a) return [k, { ok: false, reason: 'unread' }];
    const key = k === 'bookmarks' ? x => `${x.name}|${norm(x.text)}` : x => norm(x);
    return [k, sameMultiset(b.map(key), a.map(key))];
  });
  const parts = {
    otherUnits: sameMultiset(others(before, 'before'), others(after, 'after')),
    tables: sameMultiset((before.blocks || []).filter(x => x.kind === 'table').map(tableKey), (after.blocks || []).filter(x => x.kind === 'table').map(tableKey)),
    images: sameMultiset((before.images || []).map(imageKey), (after.images || []).map(imageKey)),
    ...Object.fromEntries(rich),
  };
  return { ok: Object.values(parts).every(x => x.ok), parts };
}

/**
 * L3 for add_link, PRIMITIVE_INTEGRAL (source docx-session-rich-structures.cjs:129 with
 * comparableProperties, docx-session-basic-edit.cjs:20), owner review of Wave 3 point 3: the target
 * text exactly once; its seven effective text properties unchanged (the requested link is L1); the
 * target's note references unchanged -- counted by their 'footnote/endnote reference' style, so a
 * reference pulled into the link (probe 4) fails here; and the round trip above. NOT claimed: the
 * references' direct run properties (superscript, colour) -- the live read carries their STYLE only.
 * add_bookmark is P0 (no L3; the audit row says why).
 */
const bodyTextKey = p => JSON.stringify(((p && p.blocks) || []).map(x => x.text));

/** remove_bookmark L3, PRIMITIVE_INTEGRAL: every OTHER bookmark (name + its own range text) and the
 * body's paragraph text unchanged -- the target itself is expected gone, by definition (notes.cjs's
 * delete_footnote/delete_endnote use the same "removed-by-definition" placement). */
function verifyRemoveBookmarkPreservation(op, before, after) {
  const beforeList = (docOf(before && before.primary) || {}).bookmarks;
  const afterList = (docOf(after && after.primary) || {}).bookmarks;
  if (!Array.isArray(beforeList) || !Array.isArray(afterList)) return { ok: false, evidence: { reason: 'bookmarks-unreadable' } };
  const key = x => `${x.name}|${norm(x.text)}`;
  const othersBefore = beforeList.filter(x => x.name !== op.name).map(key);
  const othersAfter = afterList.map(key);
  const others = sameMultiset(othersBefore, othersAfter);
  const sameBody = bodyTextKey(before.primary) === bodyTextKey(after && after.primary);
  return { ok: others.ok && sameBody, evidence: { othersUnchanged: others.ok, diff: others.diff, bodyUnchanged: sameBody } };
}

function verifyPreservationCore(op, before, after) {
  if (op.intent === 'remove_bookmark') return verifyRemoveBookmarkPreservation(op, before, after);
  if (op.intent !== 'add_link') return null;
  const b = rangeTarget(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = inlineTarget(after.primary, b.text);
  if (!a.ok) return { ok: false, evidence: { targetText: b.text, reason: `after-${a.reason}` } };
  if (!b.node.props || !a.node.props) return { ok: false, evidence: { targetText: b.text, reason: 'run-properties-unreadable' } };
  const pick = p => Object.fromEntries(TEXT_KEYS.map(k => [k, p[k]]));
  const bp = pick(b.node.props);
  const ap = pick(a.node.props);
  const changed = TEXT_KEYS.filter(k => JSON.stringify(bp[k]) !== JSON.stringify(ap[k]));
  const refsKept = knownField(b.node.noteRefs) !== 'unread' && knownField(a.node.noteRefs) !== 'unread' && JSON.stringify(b.node.noteRefs) === JSON.stringify(a.node.noteRefs);   // two NAMED-unreadable counts are not 'kept'
  const rt = roundTrip(before.primary, after.primary, b.text);
  // GH #266: the parent's OTHER links (a range link shares its unit with them) are exactly the ones it had
  let othersKept = true;
  if (op.matchText !== undefined) {
    const linkKey = l => `${l.url}|${l.tip}|${norm(l.text)}`;
    const bl = Array.isArray(b.node.hyperlinks) ? b.node.hyperlinks.map(linkKey) : null;
    const al = Array.isArray(a.node.hyperlinks) ? a.node.hyperlinks.filter(l => norm(l.text) !== norm(b.covered)).map(linkKey) : null;
    othersKept = !!bl && !!al && sameMultiset(bl, al).ok;
  }
  return { ok: changed.length === 0 && refsKept && rt.ok && othersKept, evidence: { targetText: b.text, ...(op.matchText !== undefined ? { matchText: op.matchText, otherLinksKept: othersKept } : {}), before: bp, after: ap, changed, noteRefs: { before: b.node.noteRefs, after: a.node.noteRefs, kept: refsKept }, roundTrip: rt.parts, expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/** L2: the final state still carries the requested bookmark / link on the target. remove_bookmark:
 * the final in-session read (the SAME GetAllBookmarksNames()-equivalent) no longer lists the name. */
function wholeTaskChecks(op, finalObservation) {
  if (op.intent === 'remove_bookmark') {
    const same = bookmarksNamed(finalObservation.primary, op.name);
    return [{ name: `${op.id}: bookmark "${op.name}" is gone`, ok: Array.isArray(same) && same.length === 0 }];
  }
  const t = rangeTarget(finalObservation.primary, op);
  const on = op.matchText !== undefined ? `"${op.matchText}" in "${keyText(op)}"` : `"${keyText(op)}"`;
  if (op.intent === 'add_bookmark') {
    const same = bookmarksNamed(finalObservation.primary, op.name);
    return [{ name: `${op.id}: bookmark "${op.name}" exactly once, on ${on}`, ok: t.ok && !!same && same.length === 1 && norm(same[0].text) === norm(t.covered) }];
  }
  const links = t.ok ? t.node.hyperlinks : null;
  const ranged = Array.isArray(links) && op.matchText !== undefined ? links.filter(l => norm(l.text) === norm(t.covered)) : links;
  return [{ name: `${op.id}: ${on} carries exactly the link ${op.url}`, ok: Array.isArray(ranged) && ranged.length === 1 && linkMatches(ranged[0], op, t.covered) }];
}

// the target text is unchanged by both intents, so a later step may name it by ref
function producedText(op) {
  return keyText(op);
}

/** GH #479 U11.2c-A, the tracked L3: every OTHER text unit, table, image, bookmark and note unchanged (the target paragraph itself may read as its own text OR as the deleted + the inserted text, so both shapes are
 * excluded from the after side); no before-state revision lost. The paragraph's own text properties are NOT claimed under track mode (the replace re-creates the run) -- named. */
function verifyPreservationTracked(op, before, after, proof) {
  const b = rangeTarget(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}`, tracked: true } };
  const rt = roundTrip(before.primary, after.primary, b.text, [`${b.text}${b.text}`]);
  return { ok: rt.ok && proof.ok, evidence: { tracked: true, targetText: b.text, roundTrip: rt, priorRevisionsKept: proof.evidence.lostRevisions === 0, ownTextPropertiesClaimed: false, ...proof.evidence } };
}

function verifyPreservation(op, before, after) {
  const proof = trackedAddProof(op, before, after);
  if (proof) return verifyPreservationTracked(op, before, after, proof);
  // add_bookmark claims no preservation of its own (a pure addition; its L1 proves the bookmark) -- its L3 is the pending-revision re-proof alone
  const core = verifyPreservationCore(op, before, after) || { ok: true, evidence: { reason: 'add-bookmark-claims-no-own-preservation' } };
  return isExemptRemoval(op) || isExemptAnchored(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, commandBodyTracked, removeBookmarkCommandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, inlineTarget, keyText, selectorCheck, BOOKMARK_NAME, RESERVED_BOOKMARK_NAME,
};
