'use strict';

const { norm, resolveTextUnit, textUnits } = require('../inventory.cjs');
const { isExemptRemoval, withPendingRevisionPreservation, textHostBlocks } = require('./doc-level-revision-exemption.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets } = require('./track-on-bracket.cjs');
const { trackChangesRefusal } = require('./paragraph-lookup.cjs');

/**
 * DOCX `hyperlink-remove` family (GH #378 U2b-2): remove_link { selector: { text }, matchText? }.
 * ROUTED + CODED, UNRELEASED (NEW_INTENTS, capabilities.cjs; no DOCX_WRITE_ALLOWLIST entry yet -- the
 * test/live/docx-gh378-remove-link-product.live.cjs product-level LIVE harness, driven through the
 * canonical executor directly, is the release-acceptance gate the standing DOCX WRITE GO still needs
 * before an allowlist entry lands).
 *
 * Bridge WRITE docx.hyperlink.remove.write/v1 (documentserver-patches/9.3.5.0/euro-office-bridge-
 * word-v1/rev6-candidate), word /6 ONLY -- the engine's own CDocument.prototype.RemoveHyperlink has
 * no PUBLIC ApiDocument-level wrapper (CORRECTED, a later LIVE finding, rev6b: the U2b-1
 * probe's original "unreachable" conclusion read the wrong key, `Api.GetDocument().doc` -- the
 * real one is `.Document`, and `.Document.RemoveHyperlink` IS a function; the method is reachable,
 * just not through a public wrapper, which is still why this needs the Bridge: an internal call
 * runs only inside it). The Bridge handler resolves BOTH the paragraph (selector.text, exact
 * whole-text match on the paragraph's own GetText) and the hyperlink (matchText against the
 * link's OWN displayed text, or the sole hyperlink when omitted) itself, entirely inside the
 * editor -- this family's commandBody sends text + matchText straight through and returns the
 * receipt untouched, the SAME shape B18's __eoB18Remove(text, level) already uses.
 *
 * WHY classify() DOES NOT DEFER TO THE BRIDGE FOR TARGET EXISTENCE: the fresh LIVE read already
 * carries each unit's own `hyperlinks` array (the SAME projection add_link/add_bookmark already
 * rely on) -- reliable for every ordinary <w:hyperlink>. classify() uses it, under the SAME policy
 * remove_bookmark already established: an ABSENT match is ALWAYS FAIL_CLOSED, never SATISFIED
 * ("already removed" and "never existed" are indistinguishable from one read, so both refuse,
 * named, never guessed into a silent success).
 *
 * NAMED BOUNDARY: a field-code hyperlink (CFieldInstructionHYPERLINK) is NOT represented in the
 * `hyperlinks` array at all -- classify would see zero hyperlinks on such a paragraph and refuse
 * remove_link-target-not-found, never reaching the Bridge's own, more precise
 * docx-link-field-code-unsupported refusal. That refusal stays real defense-in-depth for a read
 * that briefly disagrees with the live document at dispatch time (the SAME "re-verified immediately
 * before the call" discipline every other command in this adapter uses) -- it is not reachable
 * through this family's own classify today, and this patch does not change that.
 */

const SELECTOR_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'matchText']);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!SELECTOR_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (remove_link).${key}` };
  }
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel) || Object.keys(sel).join(',') !== 'text' || typeof sel.text !== 'string' || !sel.text.trim()) {
    return { ok: false, detail: `step ${index}: remove_link requires a selector: { text } (the parent paragraph/heading/list item's exact text)` };
  }
  if (step.matchText !== undefined && (typeof step.matchText !== 'string' || !step.matchText.trim())) {
    return { ok: false, detail: `step ${index}: remove_link matchText must be a non-empty string` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'remove_link', selector: { text: sel.text },
      ...(step.matchText !== undefined ? { matchText: step.matchText } : {}),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- observation ----------------------------------------------------------------------------

function paragraphOf(primary, text) {
  const r = resolveTextUnit(primary, text);
  if (!r.ok) return { ok: false, reason: r.reason === 'text-unit-ambiguous' ? 'target-ambiguous' : 'target-not-found', count: r.count };
  return { ok: true, text: r.unit.text, kind: r.unit.kind, node: r.unit.node };
}

/** GH #486 U2a: a unified candidate pool for THIS paragraph -- an ordinary <w:hyperlink>
 * (kind:'link', from node.hyperlinks) OR a HYPERLINK-type field (kind:'field-simple'/
 * 'field-complex', from node.hyperlinkFields). A field never carries a tip -- url stays null for
 * a field: U2a does not parse the URL out of the field's own instruction text (a NAMED, bounded
 * gap, not guessed; matches the EXISTING field-code gap this family's own header comment already
 * names for matchText correlation).
 * `hyperlinks` unreadable (a NAMED 'UNOBSERVABLE:...' string, never a genuinely absent array)
 * fails closed, as before U2a.
 * GH #486 U2a REVIEW FIX: `fieldsEnabled` gates whether a field is EVER added to
 * the pool at all -- the driver's hyperlinkFields read runs on EVERY runtime regardless (a plain
 * callCommand read, not itself gated), so without this, a paragraph carrying a pre-existing
 * HYPERLINK field would silently change remove_link's ALREADY-SHIPPED behaviour on /6/7/8 too
 * (a sole-link-plus-field paragraph that resolved cleanly before this patch would become
 * target-ambiguous after it, purely from the read picking up data nobody asked it to act on
 * yet). Callers pass `primary.internalGate.hyperlinkRemoveFieldBridge === true` -- true only on
 * /9, the one runtime whose Bridge handler actually carries the field-removal branch. False (or
 * omitted, so every pre-fix caller/fixture that never threads this through stays on the SAFE
 * side, never the regression side): the field pool is unconditionally empty, `hyperlinkFields`
 * is never even inspected -- byte-identical to the pre-U2a candidatePool.
 * `hyperlinkFields` ABSENT/null (never requested by an older caller/fixture, or by a read path
 * that predates this field) ALSO falls back to an EMPTY field pool when fieldsEnabled is true --
 * never fails closed on its own. Only a NAMED 'UNOBSERVABLE:...' string on hyperlinkFields itself
 * (a read that WAS attempted and failed) fails closed, and ONLY when fieldsEnabled is true (on an
 * older runtime the field read's own failure is irrelevant -- nothing there will ever use it).
 * GH #486 U2b: a field CAN carry a note-reference risk the same way a
 * <w:hyperlink> wrapper can -- OOXML does not restrict a footnote/endnote-reference run to sitting
 * only inside <w:hyperlink>; it is content like any other run, so it can equally sit inside a
 * field's own content (docx-driver.cjs's hyperlinkFields read now carries containsNoteRef for
 * fields too, the SAME DIRECT-style classification the ordinary-hyperlink loop already used). */
function candidatePool(node, matchText, fieldsEnabled) {
  const links = node.hyperlinks;
  if (!Array.isArray(links)) return { ok: false, reason: 'hyperlinks-unreadable' };
  const linkPool = (matchText === undefined ? links : links.filter(l => norm(l.text) === norm(matchText)))
    .map(l => ({ kind: 'link', text: l.text, url: l.url, tip: l.tip, containsNoteRef: l.containsNoteRef === true }));
  if (fieldsEnabled !== true) return { ok: true, pool: linkPool };
  const fieldsRaw = node.hyperlinkFields;
  if (typeof fieldsRaw === 'string') return { ok: false, reason: 'hyperlink-fields-unreadable' };
  const fields = Array.isArray(fieldsRaw) ? fieldsRaw : [];
  const fieldPool = (matchText === undefined ? fields : fields.filter(f => norm(f.text) === norm(matchText)))
    .map(f => ({ kind: f.kind === 'complex' ? 'field-complex' : 'field-simple', text: f.text, url: null, tip: null, containsNoteRef: f.containsNoteRef === true }));
  return { ok: true, pool: linkPool.concat(fieldPool) };
}

/** The target -- an ordinary hyperlink OR a HYPERLINK-type field, from the SAME candidate pool:
 * matchText against the candidate's OWN displayed text (exact), or the sole candidate when
 * matchText is omitted. 0 -> target-not-found, 2+ -> target-ambiguous (across BOTH kinds together
 * -- a link and a field with the same matchText are just as ambiguous as two links) -- the SAME
 * shape the Bridge handler itself enforces (this is the pre-dispatch mirror of it). */
function linkTarget(t, matchText, fieldsEnabled) {
  const cp = candidatePool(t.node, matchText, fieldsEnabled);
  if (!cp.ok) return cp;
  if (cp.pool.length === 0) return { ok: false, reason: 'target-not-found' };
  if (cp.pool.length > 1) return { ok: false, reason: 'target-ambiguous', count: cp.pool.length };
  return { ok: true, link: cp.pool[0] };
}

function resolvedState(primary, op) {
  const t = paragraphOf(primary, op.selector.text);
  if (!t.ok) return t;
  const fieldsEnabled = !!(primary && primary.internalGate && primary.internalGate.hyperlinkRemoveFieldBridge === true);
  const l = linkTarget(t, op.matchText, fieldsEnabled);
  if (!l.ok) return l;
  return { ok: true, text: t.text, node: t.node, link: l.link, fieldsEnabled };
}

// ---- classify / resolve ----------------------------------------------------------------------

/**
 * GH #479 U11.2c-B (track mode ON): remove_link is opened under track mode ONLY through the word /10 Bridge capability docx.hyperlink.remove.tracked.write/v1 (the measured REVERSIBLE sibling technique),
 * only for a plain <w:hyperlink> (a HYPERLINK field-code link and a link carrying a note reference keep a NAMED refusal), and only on a runtime that carries it (a dispatch-BEFORE refusal elsewhere).
 * Every refusal here is decided from the fresh read, before any dispatch; the Bridge re-checks the live target (and the named limit that the link is the LAST element of its paragraph) and refuses with mutation NONE.
 * Track mode OFF is untouched: classifyUntracked below is the family's previous classify, byte for byte.
 */
function classify(primary, op) {
  const obs = trackChangesRefusal(primary);
  // the adapter-level gate deliberately never refuses `revision-state-unobservable` (it stays family-level) and remove_link now steps past the adapter's track-ON refusal -- so the family names it itself.
  if (obs && obs.evidence.reason === 'revision-state-unobservable') return obs;
  if (!isTrackModeOn(primary)) return classifyUntracked(primary, op);
  if (!primary || !primary.internalGate || primary.internalGate.hyperlinkRemoveTrackedBridge !== true) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-hyperlink-remove-tracked-bridge-runtime-not-proven' } };
  }
  const s = resolvedState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `remove_link-${s.reason}`, count: s.count } };
  if (s.link.kind !== 'link') return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-link-field-code-track-mode-unsupported', text: s.text } };
  if (s.link.containsNoteRef === true) return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-link-contains-note-reference-unsupported', text: s.text } };
  // NOT target-gated against a pending change in the paragraph: remove_link is deliberately outside the dispatch-before target gate (it never touches the link's text), the same as the untracked path;
  // a before-state revision the tracked write would lose is caught afterwards by the verify (lostRevisions === 0).
  return { state: 'APPLY', evidence: { text: s.text, url: s.link.url, kind: s.link.kind, tracked: true } };
}

function classifyUntracked(primary, op) {
  if (!primary || !primary.internalGate || primary.internalGate.hyperlinkRemoveBridge !== true) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-hyperlink-remove-bridge-write-runtime-not-proven' } };
  }
  const s = resolvedState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `remove_link-${s.reason}`, count: s.count } };
  // rev6d (GH #378): the RESOLVED target's own `containsNoteRef` (docx-driver.cjs's
  // per-hyperlink read, attached alongside the paragraph-level noteRefs count) names the SAME risk the
  // Bridge handler itself refuses, BEFORE dispatch -- the Bridge stays the authoritative second line:
  // an unreadable/missing flag here does NOT refuse (that would be a new, unmeasured fail-closed surface
  // on every ordinary link), it just defers to the Bridge, which re-checks the live target either way.
  // GH #486 U2b: the FAIL_CLOSED above lifts ONLY on a runtime whose
  // own Bridge handler carries the note-safe unwrap branch (hyperlinkRemoveNoteSafeBridge) -- an
  // older runtime's handler still unconditionally refuses this shape with the SAME named reason
  // (hasNoteReference/hasNoteReferenceInContent, unchanged there), so pre-filtering here for THOSE
  // runtimes stays the existing, measured-safe behavior; it would otherwise dispatch to a handler
  // that (pre-U2b) still only refuses it -- same outcome, just one stage later -- but on a runtime
  // that silently empties the note body (the U1e/U1f LIVE finding this gate exists to keep bounded
  // to the one path the note-safe branch covers), skipping this check would be the unmeasured risk.
  if (s.link.containsNoteRef === true && primary.internalGate.hyperlinkRemoveNoteSafeBridge !== true) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-link-contains-note-reference-unsupported', text: s.text } };
  }
  return { state: 'APPLY', evidence: { text: s.text, url: s.link.url, kind: s.link.kind } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'remove_link') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = resolvedState(primary, op);
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: s.reason.replace(/-/g, '_').toUpperCase() };
  // GH #479 U11.2c-B: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read classify() relies on.
  return { ok: true, target: { kind: 'hyperlink_remove', text: s.text, url: s.link.url, matchText: op.matchText, linkKind: s.link.kind, ...(isTrackModeOn(primary) && s.link.kind === 'link' ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'hyperlink_remove' && target.text === op.selector.text
    ? { ok: true } : { ok: false, dispatched: false, detail: 'hyperlink-remove-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  if (target.__trackedWrite === true) {
    const tmeta = Object.freeze({
      family: 'hyperlink-remove', action: 'removeLinkTracked', targetText: target.text,
      ...(op.matchText !== undefined ? { matchText: op.matchText } : {}),
      bridgeHyperlinkRemoveTracked: true, tracked: true, sessionAuthor: true,
    });
    return { kind: 'callCommand', body: trackedBracketBody(commandBodyTracked(tmeta), { receiptOnUndefined: false, writeFailureReason: 'hyperlink-remove-tracked-write-threw' }), meta: tmeta };
  }
  const meta = Object.freeze({
    family: 'hyperlink-remove', action: 'removeLink', targetText: target.text,
    ...(op.matchText !== undefined ? { matchText: op.matchText } : {}),
    bridgeHyperlinkRemove: true,
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** One callCommand. The driver prepends gh378BridgeWritePrelude() (__eoGh378Remove), defined ONLY on
 * this command -- every other command stays byte-identical. The Bridge handler itself resolves the
 * paragraph AND the hyperlink; this body sends text + matchText through and returns the receipt
 * untouched (the B18 numbering-remove convention, docx-driver.cjs b18DispatchResult). */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  return __eoGh378Remove(m.targetText, m.matchText);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

/** GH #479 U11.2c-B: the body that runs INSIDE the track bracket. The driver prepends gh479U112cbRemoveTrackedPrelude() (__eoGh479U112cbRemoveTracked), defined ONLY on this command; the Bridge handler resolves
 * the paragraph AND the link itself and refuses with mutation NONE before its first write. It returns { ok: true } or the named refusal object, which the bracket passes through untouched. */
function commandBodyTracked(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  return __eoGh479U112cbRemoveTracked(m.matchText === undefined ? { text: m.targetText } : { text: m.targetText, matchText: m.matchText });
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1, the fresh after-state: no candidate (link OR field) remains that still matches (matchText,
 * or -- without one -- the one we removed, by kind+url+text); every OTHER candidate on the
 * paragraph is untouched by this check. */
/**
 * GH #479 U11.2c-B: the tracked removal's revision proof, from the before-state's OWN track flag (re-read, never a dispatch-side flag): at least one new revision, every new revision bound to the target
 * paragraph's block (the block index the BEFORE-state read gives it -- after the write the paragraph text may carry the deleted AND the inserted text, so a text match on the after-state is not reliable), and no
 * before-state revision lost. Unlike the untracked check, "the link is no longer listed" is NOT required: after a tracked deletion the wrapper may still be listed (unmeasured) -- the revisions are the proof.
 */
function trackedProof(op, before, after) {
  if (!isTrackModeOn(before && before.primary)) return null;
  const b = resolvedState(before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}`, level: 'HYPERLINK_TRACKED' } };
  return newRevisionsBoundToTargets(before, after, [], { allowBlocks: textHostBlocks(before.primary, b.text), level: 'HYPERLINK_TRACKED' });
}

function verifyPrimitive(op, before, after) {
  const t = trackedProof(op, before, after);
  if (t) return { ok: t.ok, evidence: { tracked: true, ...t.evidence } };
  const b = resolvedState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = paragraphOf(after && after.primary, op.selector.text);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const afterFieldsEnabled = !!(after && after.primary && after.primary.internalGate && after.primary.internalGate.hyperlinkRemoveFieldBridge === true);
  const cp = candidatePool(a.node, op.matchText, afterFieldsEnabled);
  if (!cp.ok) return { ok: false, evidence: { reason: `after-${cp.reason}` } };
  const stillThere = op.matchText === undefined
    ? cp.pool.some(c => c.kind === b.link.kind && c.url === b.link.url && norm(c.text) === norm(b.link.text))
    : cp.pool.length > 0;
  return { ok: !stillThere, evidence: { text: b.text, removedKind: b.link.kind, removedUrl: b.link.url, stillThere, observed: cp.pool } };
}

const multisetCount = list => { const m = new Map(); for (const k of list) m.set(k, (m.get(k) || 0) + 1); return m; };
function sameMultiset(a, b) {
  const x = multisetCount(a); const y = multisetCount(b);
  const diff = [];
  for (const k of new Set([...x.keys(), ...y.keys()])) if ((x.get(k) || 0) !== (y.get(k) || 0)) diff.push({ key: k, before: x.get(k) || 0, after: y.get(k) || 0 });
  return { ok: diff.length === 0, diff };
}
/** Every OTHER text unit (text + kind), outside the target paragraph -- the round trip rich.cjs's
 * add_link L3 already checks, re-expressed here (local, not imported: rich.cjs's own helper is
 * private to that module). */
const otherUnitKeys = (primary, excludeText) => {
  const want = norm(excludeText);
  return textUnits(primary).filter(u => norm(u.text) !== want).map(u => JSON.stringify([u.kind, norm(u.text)]));
};

const candidateKey = c => `${c.kind}|${c.url}|${c.tip}|${norm(c.text)}`;
/** GH #486 U2a: every OTHER candidate (link OR field) on the SAME paragraph, as a multiset,
 * unaffected by the removal -- generalizes the pre-U2a otherLinksKept(beforeLinks, afterLinks,
 * removed), which only ever read node.hyperlinks. */
function otherCandidatesKept(beforeNode, afterNode, removed, fieldsEnabled) {
  const bp = candidatePool(beforeNode, undefined, fieldsEnabled);
  const ap = candidatePool(afterNode, undefined, fieldsEnabled);
  if (!bp.ok) return { ok: false, reason: `before-${bp.reason}` };
  if (!ap.ok) return { ok: false, reason: `after-${ap.reason}` };
  const removedKey = candidateKey(removed);
  let skipped = false;
  const expected = [];
  for (const c of bp.pool) {
    if (!skipped && candidateKey(c) === removedKey) { skipped = true; continue; }
    expected.push(candidateKey(c));
  }
  const actual = ap.pool.map(candidateKey);
  return sameMultiset(expected, actual);
}

/** Every comment of the document, as a multiset (id + every field the read exposes) -- a full
 * comment-anchor triple can sit nested inside the removed hyperlink, and the comment itself must
 * be untouched by the unwrap. Requires document.comments to be an array on BOTH sides (adapter.cjs's
 * commentsWanted() requests it for every remove_link task) -- null (unrequested/unreadable) fails
 * closed, named, rather than silently skipping the check. */
const commentKey = c => JSON.stringify([c.id, c.text, c.author, c.userId, c.timeUtc, c.quote, c.solved, c.replies]);
function commentsKept(beforePrimary, afterPrimary) {
  const bList = beforePrimary && beforePrimary.document ? beforePrimary.document.comments : null;
  const aList = afterPrimary && afterPrimary.document ? afterPrimary.document.comments : null;
  if (!Array.isArray(bList) || !Array.isArray(aList)) return { ok: false, reason: 'comments-unreadable' };
  return sameMultiset(bList.map(commentKey), aList.map(commentKey));
}

/** rev6b (a later LIVE finding): a footnote/endnote reference run nested inside the removed
 * hyperlink survives (the noteRefs COUNT check above proves that) -- but the note's own BODY TEXT
 * is a SEPARATE document-level list, and the live engine was found to silently EMPTY the wrapped
 * note's body while leaving its reference run intact (noteRefs count unchanged, L3 previously
 * PASS). Every footnote/endnote body, as a multiset of TEXT (id-independent, the SAME identity
 * space read_notes' own GetFootnotesFirstParagraphs()/GetEndNotesFirstParagraphs() use), must be
 * unchanged before/after -- unreadable on either side fails closed, named, never skipped. */
function notesKept(beforePrimary, afterPrimary) {
  const bf = beforePrimary && beforePrimary.document ? beforePrimary.document.footnotes : null;
  const af = afterPrimary && afterPrimary.document ? afterPrimary.document.footnotes : null;
  const be = beforePrimary && beforePrimary.document ? beforePrimary.document.endnotes : null;
  const ae = afterPrimary && afterPrimary.document ? afterPrimary.document.endnotes : null;
  if (!Array.isArray(bf) || !Array.isArray(af) || !Array.isArray(be) || !Array.isArray(ae)) return { ok: false, reason: 'notes-unreadable' };
  const footnotes = sameMultiset(bf.map(norm), af.map(norm));
  const endnotes = sameMultiset(be.map(norm), ae.map(norm));
  return { ok: footnotes.ok && endnotes.ok, footnotes, endnotes };
}

/** L3, PRIMITIVE_INTEGRAL: the unwrapped text itself survives (the paragraph's own text is
 * unchanged -- the removal never touches the run text, only the hyperlink wrapper and its style);
 * the paragraph's note-reference counts (the SAME field rich.cjs's add_link already checks) are
 * unchanged -- a footnote reference nested inside the removed hyperlink must survive, unwrapped;
 * every footnote/endnote's own BODY TEXT, document-wide, as a multiset, is unchanged (rev6b: the
 * count staying put does NOT prove the body survived -- see notesKept() above); every OTHER
 * hyperlink on the paragraph, as a multiset, is untouched; every comment in the document, as a
 * multiset, is untouched -- a full comment-anchor triple nested inside the removed hyperlink must
 * survive, unwrapped, identical; and every OTHER text unit in the document (the round trip, the
 * SAME shape rich.cjs's add_link L3 checks) is unchanged -- this is the check that catches a write
 * touching something outside the target. */
function verifyPreservationCore(op, before, after) {
  const b = resolvedState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = paragraphOf(after && after.primary, op.selector.text);
  if (!a.ok) return { ok: false, evidence: { targetText: b.text, reason: `after-${a.reason}` } };
  const sameText = norm(a.text) === norm(b.text);
  const knownField = v => (v && typeof v === 'object' ? v : 'unread');
  const refsKept = knownField(b.node.noteRefs) !== 'unread' && knownField(a.node.noteRefs) !== 'unread' && JSON.stringify(b.node.noteRefs) === JSON.stringify(a.node.noteRefs);
  const notes = notesKept(before && before.primary, after && after.primary);
  const others = otherCandidatesKept(b.node, a.node, b.link, b.fieldsEnabled);
  const roundTrip = sameMultiset(otherUnitKeys(before.primary, b.text), otherUnitKeys(after.primary, b.text));
  const comments = commentsKept(before && before.primary, after && after.primary);
  return {
    ok: sameText && refsKept && notes.ok && others.ok && roundTrip.ok && comments.ok,
    evidence: { text: b.text, sameText, noteRefs: { before: b.node.noteRefs, after: a.node.noteRefs, kept: refsKept }, notes, otherLinks: others, roundTrip, comments },
  };
}

/** L2: the final state no longer carries a matching hyperlink -- the target is expected gone, by
 * definition, the SAME placement remove_bookmark/delete_footnote/delete_endnote already use. */
function wholeTaskChecks(op, finalObservation) {
  const t = paragraphOf(finalObservation.primary, op.selector.text);
  if (!t.ok) return [{ name: `${op.id}: the link on "${op.selector.text}" is gone`, ok: false }];
  const fieldsEnabled = !!(finalObservation && finalObservation.primary && finalObservation.primary.internalGate && finalObservation.primary.internalGate.hyperlinkRemoveFieldBridge === true);
  const l = linkTarget(t, op.matchText, fieldsEnabled);
  return [{ name: `${op.id}: the link on "${op.selector.text}" is gone`, ok: !l.ok }];
}

// the target text is unchanged by this intent, so a later step may name it by ref
function producedText(op) {
  return op.selector.text;
}

/** GH #479 U11.2c-B, the tracked L3: the paragraph's own text is accepted in the TWO shapes the read can report after a tracked write (the deleted link text left out = unchanged, or kept AND the plain text appended =
 * before + the link text) -- which one is not measured, so the evidence NAMES the shape; the note refs, every note body, every OTHER link, every comment and every other text unit are unchanged; no before-state
 * revision is lost. The removed link may still be listed after a tracked deletion, so it is excluded once from the after-pool before comparing. */
function verifyPreservationTracked(op, before, after, proof) {
  const b = resolvedState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = paragraphOf(after && after.primary, op.selector.text);
  const aText = a.ok ? a.text : null;
  // the after paragraph is addressed by text; with the plain text appended its exact text is the before text + the link text, so try both shapes
  const a2 = a.ok ? a : paragraphOf(after && after.primary, `${b.text}${b.link.text}`);
  if (!a2.ok) return { ok: false, evidence: { targetText: b.text, reason: `after-${a2.reason}`, tracked: true } };
  const shape = norm(a2.text) === norm(b.text) ? 'unchanged' : (norm(a2.text) === norm(`${b.text}${b.link.text}`) ? 'deleted-text-kept-plus-inserted' : null);
  const knownField = v => (v && typeof v === 'object' ? v : 'unread');
  const refsKept = knownField(b.node.noteRefs) !== 'unread' && knownField(a2.node.noteRefs) !== 'unread' && JSON.stringify(b.node.noteRefs) === JSON.stringify(a2.node.noteRefs);
  const notes = notesKept(before && before.primary, after && after.primary);
  const bp = candidatePool(b.node, undefined, b.fieldsEnabled);
  const ap = candidatePool(a2.node, undefined, b.fieldsEnabled);
  let others = { ok: false, reason: 'candidates-unreadable' };
  if (bp.ok && ap.ok) {
    const removedKey = candidateKey(b.link);
    const drop = (list) => { let skipped = false; return list.filter(c => { if (!skipped && candidateKey(c) === removedKey) { skipped = true; return false; } return true; }).map(candidateKey); };
    others = sameMultiset(drop(bp.pool), drop(ap.pool));
  }
  const roundTrip = sameMultiset(otherUnitKeys(before.primary, b.text), otherUnitKeys(after.primary, b.text));
  const comments = commentsKept(before && before.primary, after && after.primary);
  return {
    ok: shape !== null && refsKept && notes.ok && others.ok && roundTrip.ok && comments.ok && proof.ok,
    evidence: { tracked: true, text: b.text, textShape: shape, noteRefs: { before: b.node.noteRefs, after: a2.node.noteRefs, kept: refsKept }, notes, otherLinks: others, roundTrip, comments, priorRevisionsKept: proof.evidence.lostRevisions === 0, ...proof.evidence, ...(aText === null ? { afterAddressedAs: 'before-text-plus-link-text' } : {}) },
  };
}

function verifyPreservation(op, before, after) {
  const proof = trackedProof(op, before, after);
  if (proof) return verifyPreservationTracked(op, before, after, proof);
  const core = verifyPreservationCore(op, before, after);
  return isExemptRemoval(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, commandBodyTracked, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText,
};
