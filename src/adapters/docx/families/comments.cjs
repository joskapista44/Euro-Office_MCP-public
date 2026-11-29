'use strict';

const { norm } = require('../inventory.cjs');
const { UNRESOLVED, pendingRevisionPreservationCheck } = require('./text.cjs');
const { bodyKey } = require('./page-setup.cjs');

/**
 * GH #479 U8.2: a GAP found while testing the direct reuse of text.cjs's own
 * `pendingRevisionPreservationCheck` -- that check is DELIBERATELY vacuous (ok:true, unconditionally)
 * when the BEFORE document carries 0 pending revisions (its own doc comment: "this function only
 * ever NARROWS an existing pass into a fail, never the reverse"). That is the right contract for
 * ITS own caller (rewrite_paragraph on an ordinary, untracked write, where the separate LIVE
 * harness-level canonical-diff already proves "zero new change" for that path) -- but a comment
 * write's own contract here is stricter: ZERO new revisions, ALWAYS, track mode on or off. Reused
 * as-is, a hypothetical future engine change that let a comment write create a NEW revision from a
 * CLEAN (0-pending) track-mode-on document would pass this check vacuously. This wrapper closes
 * exactly that gap -- when the count is READABLE and before is clean, after must stay clean too
 * (checked explicitly, HERE); before has 1+ pending revisions delegates to
 * `pendingRevisionPreservationCheck` UNCHANGED.
 *
 * GH #479 U8.2 v2 (code review): the THIRD case -- `trackChanges.pendingRevisionCount` itself
 * missing/null/non-integer on EITHER side -- is NOT a second vacuous pass folded into the above.
 * It is NEVER-MEASURED, distinctly: `ok` stays true (a comment write that already ran, LIVE-measured
 * harmless by U8.1, on a document whose revision count this read happens not to expose must not be
 * reported as a regression), but the evidence names `unmeasured: true` so the caller
 * (docx-write-tools.cjs's own `applyCommentPendingRevisionNotMeasured`) can surface it on the
 * STEP's own `operations[i].semanticsNotProven`, never silently merged into the plain pass a
 * genuinely-confirmed-clean document gets.
 */
function pendingRevisionsExactlyUnchanged(before, after) {
  const beforeDoc = before && before.primary && before.primary.document;
  const btc = beforeDoc && typeof beforeDoc.trackChanges === 'object' ? beforeDoc.trackChanges : null;
  const beforeReadable = !!btc && Number.isInteger(btc.pendingRevisionCount);

  const afterDoc = after && after.primary && after.primary.document;
  const atc = afterDoc && typeof afterDoc.trackChanges === 'object' ? afterDoc.trackChanges : null;
  const afterReadable = !!atc && Number.isInteger(atc.pendingRevisionCount);

  if (!beforeReadable || !afterReadable) {
    return { ok: true, evidence: { reason: 'pending-revision-count-unobservable', unmeasured: true, beforeReadable, afterReadable } };
  }
  if (btc.pendingRevisionCount === 0) {
    const ok = atc.pendingRevisionCount === 0;
    return { ok, evidence: { reason: ok ? 'pending-revisions-unchanged-by-signature' : 'pending-revisions-changed', beforeCount: 0, afterCount: atc.pendingRevisionCount } };
  }
  return pendingRevisionPreservationCheck(before, after);
}

/**
 * DOCX `comments` family (GH #269c resolve_comment; GH #376 edit_comment / delete_comment).
 *
 * resolve_comment / edit_comment / delete_comment are NEW_INTENTS capabilities (capabilities.cjs), not
 * among the 28 migrated intents -- like set_page_setup they are deliberately NOT in field-contract.cjs's
 * STEP_KEYS, so the unknown-field refusal is re-implemented HERE, locally.
 *
 * Identification (all three intents): `text` + `author` + `quote` TOGETHER, exact string equality (the
 * quote's TRAILING CR/LF aside, see `eol`), against the main document's comments (the opt-in
 * `includeComments` read, GH #269b). The `GetId` stability across a reopen is NOT MEASURED, so the id
 * is never used as the key: the command re-finds the comment by the same three fields inside the editor.
 * Zero or more than one match is refused BEFORE dispatch (FAIL_CLOSED, a named reason), never resolved
 * by position.
 *
 * resolve_comment: SetSolved(bSolved), both directions, author-independent. Evidence:
 * docs/GH269-DOCX-COMMENTS-READ-WRITE-RESEARCH.md 3. + 7. 2.; the g269v2 LIVE ROUND R6 PASS.
 *
 * edit_comment / delete_comment (GH #376): ApiComment.SetText / ApiComment.Delete, both PUBLIC (same
 * research doc, 3.). UNLIKE resolve_comment, these two ARE author-SCOPED -- this is the PRODUCT's own
 * rule (the XLSX #348/#349 parity: GetUserId() === the signed editorConfig.user.id, GH #300 K2's
 * identity, docx-driver.cjs's own sessionAuthor prelude), not an owner decision: only a comment the
 * SESSION user's own may be edited or deleted -- a foreign author, a userId-less comment, or (delete
 * only) a reply from someone else in the thread refuses BEFORE dispatch, named. The GH #376 U2a LIVE
 * probe (test/live/docx-gh376-comment-edit-delete-probe.live.cjs, PASS r2) measured: the product's own
 * ONE-argument AddComment(text)
 * (comment-write.cjs's addBody / resolve_comment's own no-author path) stamps userId = the SESSION uid,
 * not empty (unlike XLSX before #300 K2's explicit SetUserId) -- so this check has a real signal to
 * work from for every comment the product itself ever makes. The ENGINE applies Delete
 * UNCONDITIONALLY even on a thread with a foreign reply (same probe, R_DELETE_FOREIGN_REPLY_THREAD) --
 * the foreign-reply refusal below is entirely the PRODUCT's own rule, not a DS behaviour.
 *
 * Retry (edit_comment / delete_comment only, DELIBERATELY NOT the XLSX cell-based model): the target is
 * identified by CONTENT (text + author + quote), not a cell address, so "not found" is AMBIGUOUS -- it
 * could mean "already done" or "the selector never matched anything". A not-found target therefore
 * FAILS CLOSED, named (docx-comment-target-not-found), never SATISFIED: a real retry stays safe (zero
 * writes, an honest answer) with no false green. edit_comment's OWN retry is its identical-text
 * short-circuit below (the #348 XLSX pattern): the SAME text again is SATISFIED, 0 writes.
 */

const FIELDS = Object.freeze(['text', 'author', 'quote']);
const STEP_KEYS = Object.freeze({
  resolve_comment: Object.freeze(['intent', 'id', 'dependsOn', ...FIELDS, 'resolved']),
  edit_comment: Object.freeze(['intent', 'id', 'dependsOn', ...FIELDS, 'newText']),
  delete_comment: Object.freeze(['intent', 'id', 'dependsOn', ...FIELDS]),
});
const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

function plan(step, index) {
  const keys = STEP_KEYS[step.intent];
  if (!keys) return { ok: false, detail: `step ${index}: ${step.intent} is not a comments intent` };
  for (const key of Object.keys(step)) {
    if (!keys.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  for (const f of ['text', 'author']) {
    if (typeof step[f] !== 'string' || !norm(step[f])) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty ${f} (text + author + quote identify the comment)` };
  }
  if (typeof step.quote !== 'string') return { ok: false, detail: `step ${index}: ${step.intent} requires quote (a string, '' for a comment with no quoted range)` };
  const common = { id: step.id || `s${index}`, intent: step.intent, comment: { text: step.text, author: step.author, quote: step.quote },
    preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'resolve_comment') {
    if (step.resolved !== undefined && typeof step.resolved !== 'boolean') return { ok: false, detail: `step ${index}: resolve_comment resolved must be a boolean` };
    return { ok: true, operation: { ...common, resolved: step.resolved !== false } };
  }
  if (step.intent === 'edit_comment') {
    if (typeof step.newText !== 'string' || !norm(step.newText)) return { ok: false, detail: `step ${index}: edit_comment requires a non-empty newText` };
    return { ok: true, operation: { ...common, newText: step.newText } };
  }
  return { ok: true, operation: common }; // delete_comment
}

/**
 * A quote's TRAILING CR/LF is not part of its identity (g269cv1): a paragraph comment reads 'GH269 gamma\r\n' in the editing session and 'GH269 gamma' after a save round-trip. Both
 * sides of the match drop it; an INNER CR/LF and every other character stay exact.
 */
const eol = v => (typeof v === 'string' ? v.replace(/[\r\n]+$/, '') : v);
const sameField = (a, b) => (a === null || a === undefined ? '' : a) === (b === null || b === undefined ? '' : b);
const matches = (row, c) => !!row && FIELDS.every(f => (typeof row[f] === 'string' || row[f] === null) && !isUnobservable(row[f]) && sameField(f === 'quote' ? eol(row[f]) : row[f], f === 'quote' ? eol(c[f]) : c[f]));

/** The state that decides classification and verification for resolve_comment, from ONE observation. */
function commentState(primary, op) {
  const d = primary && primary.document;
  const list = d ? d.comments : null;
  if (!Array.isArray(list)) return { ok: false, reason: 'comments-unreadable' };
  const hits = list.filter(r => matches(r, op.comment));
  if (hits.length === 0) return { ok: false, reason: 'comment-not-found', total: list.length };
  if (hits.length > 1) return { ok: false, reason: 'comment-ambiguous', count: hits.length };
  const row = hits[0];
  if (typeof row.solved !== 'boolean') return { ok: false, reason: `comment-solved-state-unobservable${isUnobservable(row.solved) ? `:${row.solved}` : ''}` };
  return { ok: true, row, list, solved: row.solved, done: row.solved === op.resolved };
}

/** GH #376: the SAME uid the session's own comments carry (own-write AddComment(text), one arg -- the LIVE probe measured it non-empty). UNOBSERVABLE / missing -> no reliable check. */
const ownUid = su => (su && typeof su === 'object' && typeof su.id === 'string' && su.id ? su.id : null);
const foreignUserId = (v, uid) => typeof v !== 'string' || isUnobservable(v) || v === '' || v !== uid;

/** The state that decides classification and verification for edit_comment / delete_comment, from ONE observation: the target comment, EXACTLY identified, owned by the session user (and, for delete, with no foreign reply in its thread). Not-found is ALWAYS a named refusal here (never SATISFIED -- see the module doc above). */
function ownedTargetState(primary, op) {
  const d = primary && primary.document;
  const list = d ? d.comments : null;
  if (!Array.isArray(list)) return { ok: false, reason: 'comments-unreadable' };
  const hits = list.filter(r => matches(r, op.comment));
  if (hits.length === 0) return { ok: false, reason: 'docx-comment-target-not-found' };
  if (hits.length > 1) return { ok: false, reason: 'comment-ambiguous', count: hits.length };
  const uid = ownUid(d.sessionUser);
  if (!uid) return { ok: false, reason: 'docx-comment-no-session-author' };
  const row = hits[0];
  if (foreignUserId(row.userId, uid)) return { ok: false, reason: 'docx-comment-foreign-author' };
  if (op.intent === 'delete_comment') {
    if (!Array.isArray(row.replies)) return { ok: false, reason: 'docx-comment-replies-unobservable' };
    if (row.replies.some(r => foreignUserId(r && r.userId, uid))) return { ok: false, reason: 'docx-comment-has-foreign-replies' };
  }
  return { ok: true, row, list, uid };
}

const stateOf = (primary, op) => (op.intent === 'resolve_comment' ? commentState(primary, op) : ownedTargetState(primary, op));

// ---- classify / resolve -------------------------------------------------------------------------

function classify(primary, op) {
  const s = stateOf(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, count: s.count } };
  if (op.intent === 'resolve_comment') {
    if (s.done) {
      if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
      return { state: 'SATISFIED', evidence: { resolved: op.resolved, proof: 'fresh-live-comment-solved-state-matches' } };
    }
    return { state: 'APPLY', evidence: { from: s.solved, to: op.resolved } };
  }
  if (op.intent === 'edit_comment' && s.row.text === op.newText) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { proof: 'fresh-live-text-already-present' } };
  }
  return { state: 'APPLY', evidence: {} }; // edit_comment with a real change, or delete_comment (the target exists and is owned)
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !STEP_KEYS[op.intent]) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = stateOf(primary, op);
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: s.reason.replace(/[-:/]/g, '_').toUpperCase() };
  const target = op.intent === 'resolve_comment' ? { kind: 'comment', comment: op.comment, resolved: op.resolved } : { kind: 'comment_edit_delete', intent: op.intent, comment: op.comment, newText: op.newText };
  return { ok: true, target, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (op.intent === 'resolve_comment') {
    const same = target && target.kind === 'comment' && FIELDS.every(f => target.comment[f] === op.comment[f]) && target.resolved === op.resolved;
    return same ? { ok: true } : { ok: false, dispatched: false, detail: 'comment-target-unresolved' };
  }
  const same = target && target.kind === 'comment_edit_delete' && target.intent === op.intent && FIELDS.every(f => target.comment[f] === op.comment[f]) && (op.intent !== 'edit_comment' || target.newText === op.newText);
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'comment-edit-delete-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  if (op.intent === 'resolve_comment') {
    const meta = Object.freeze({ family: 'comments', action: 'resolveComment', comment: target.comment, resolved: target.resolved });
    return { kind: 'callCommand', body: commandBody(meta), meta };
  }
  const meta = Object.freeze({ family: 'comments', action: op.intent === 'edit_comment' ? 'editComment' : 'deleteComment', comment: target.comment, sessionAuthor: true, ...(op.intent === 'edit_comment' ? { newText: target.newText } : {}) });
  return { kind: 'callCommand', body: op.intent === 'edit_comment' ? editCommandBody(meta) : deleteCommandBody(meta), meta };
}

/**
 * One callCommand, public API only: re-finds the comment by text + author + quote (the id is not a
 * stable key), requires EXACTLY one match, then SetSolved(bool). No other setter is called.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const str = v => (v === null || v === undefined ? '' : String(v));
  const eol = v => str(v).replace(/[\\r\\n]+$/, '');
  const hits = (doc.GetAllComments() || []).filter(c => str(c.GetText()) === m.comment.text && str(c.GetAuthorName()) === m.comment.author && eol(c.GetQuoteText()) === eol(m.comment.quote));
  if (hits.length !== 1) return;
  hits[0].SetSolved(m.resolved);
} catch (_) {}
`;
}

/** The SAME re-find as commandBody, plus the dispatch-time ownership re-check (the live comment's uid against __sessionAuthor.id, docx-driver.cjs's prelude) -- the read-side classify() already refused a foreign target, this re-checks the LIVE one, never the stale read. */
function editCommandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const str = v => (v === null || v === undefined ? '' : String(v));
  const eol = v => str(v).replace(/[\\r\\n]+$/, '');
  const hits = (doc.GetAllComments() || []).filter(c => str(c.GetText()) === m.comment.text && str(c.GetAuthorName()) === m.comment.author && eol(c.GetQuoteText()) === eol(m.comment.quote));
  if (hits.length !== 1) return;
  if (str(hits[0].GetUserId()) !== __sessionAuthor.id) return;
  hits[0].SetText(m.newText);
} catch (_) {}
`;
}

/** Delete, GH #376: the live uid re-check, THEN every reply's uid -- the ENGINE applies Delete unconditionally (U2a probe, R_DELETE_FOREIGN_REPLY_THREAD), so the foreign-reply refusal is entirely THIS check, before Delete() is ever called. */
function deleteCommandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const str = v => (v === null || v === undefined ? '' : String(v));
  const eol = v => str(v).replace(/[\\r\\n]+$/, '');
  const hits = (doc.GetAllComments() || []).filter(c => str(c.GetText()) === m.comment.text && str(c.GetAuthorName()) === m.comment.author && eol(c.GetQuoteText()) === eol(m.comment.quote));
  if (hits.length !== 1) return;
  const c = hits[0];
  if (str(c.GetUserId()) !== __sessionAuthor.id) return;
  const nr = c.GetRepliesCount();
  for (let i = 0; i < nr; i += 1) { if (str(c.GetReply(i).GetUserId()) !== __sessionAuthor.id) return; }
  c.Delete();
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1 resolve_comment: the one matching comment now reads the requested solved state; it was not there before. */
function verifyResolvePrimitive(op, before, after) {
  const b = commentState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = commentState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  return { ok: !b.done && a.done, evidence: { solvedBefore: b.solved, solvedAfter: a.solved, resolved: op.resolved } };
}

/** L1 edit_comment: the target now reads the new text; author, uid, solved and replies are the BEFORE comment's (the probe: SetText keeps them). L1 delete_comment: the target is gone. */
function verifyEditDeletePrimitive(op, before, after) {
  const b = ownedTargetState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (op.intent === 'delete_comment') {
    const a = ownedTargetState(after && after.primary, op);
    return { ok: a.reason === 'docx-comment-target-not-found', evidence: { foundBefore: true, afterReason: a.ok ? null : a.reason } };
  }
  // the edited row by author + quote (unchanged by SetText) + its NEW text -- NOT by `id`: GetId's
  // stability is NOT MEASURED (see the module doc above), so it is never the lookup key here either.
  const d = after && after.primary && after.primary.document;
  const row = d && Array.isArray(d.comments) ? d.comments.find(r => r.author === b.row.author && eol(r.quote) === eol(b.row.quote) && r.text === op.newText) : null;
  const ok = !!row && row.userId === b.row.userId && row.resolved === b.row.resolved
    && JSON.stringify(row.replies) === JSON.stringify(b.row.replies);
  return { ok, evidence: { textMatches: !!row && row.text === op.newText, authorKept: !!row && row.author === b.row.author, userIdKept: !!row && row.userId === b.row.userId, solvedKept: !!row && row.resolved === b.row.resolved, repliesKept: !!row && JSON.stringify(row.replies) === JSON.stringify(b.row.replies) } };
}

const verifyPrimitive = (op, before, after) => (op.intent === 'resolve_comment' ? verifyResolvePrimitive(op, before, after) : verifyEditDeletePrimitive(op, before, after));

const rowKey = r => JSON.stringify([r.id, r.text, r.author, r.userId, r.timeUtc, eol(r.quote), r.replies]);
const otherKeysBy = (list, comment) => list.filter(r => !matches(r, comment)).map(r => JSON.stringify([rowKey(r), r.solved]));

/**
 * L3 resolve_comment, PRIMITIVE_INTEGRAL: the body, the comment count, every OTHER comment (incl. its
 * solved state), and every field of the target comment except `solved` are unchanged.
 */
function verifyResolvePreservation(op, before, after) {
  const b = commentState(before && before.primary, op);
  const a = commentState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const sameCount = b.list.length === a.list.length;
  const sameOthers = JSON.stringify(otherKeysBy(b.list, op.comment)) === JSON.stringify(otherKeysBy(a.list, op.comment));
  const sameTarget = rowKey(b.row) === rowKey(a.row);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  return { ok: sameCount && sameOthers && sameTarget && sameBody, evidence: { sameCount, otherCommentsUnchanged: sameOthers, targetFieldsUnchanged: sameTarget, bodyUnchanged: sameBody } };
}

/**
 * L3 edit_comment / delete_comment, PRIMITIVE_INTEGRAL: every OTHER comment of the document (incl.
 * solved state and replies) unchanged, and the body unchanged. edit_comment: the count is the SAME
 * (a text change, not a row change). delete_comment: the count is one LESS (the target row only).
 */
function verifyEditDeletePreservation(op, before, after) {
  const b = ownedTargetState(before && before.primary, op);
  const d = after && after.primary && after.primary.document;
  if (!b.ok || !Array.isArray(d && d.comments)) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : 'comments-unreadable' } };
  const otherBefore = otherKeysBy(b.list, op.comment);
  // the AFTER exclusion cannot use op.comment for edit_comment: its text has intentionally changed, so
  // op.comment (the OLD text) no longer matches it, and it would wrongly count as an "other" row.
  // Exclude it by author + quote (unchanged by SetText) + the NEW text instead.
  const isTargetAfter = op.intent === 'edit_comment' ? r => r.author === op.comment.author && eol(r.quote) === eol(op.comment.quote) && r.text === op.newText : r => matches(r, op.comment);
  const otherAfter = d.comments.filter(r => !isTargetAfter(r)).map(r => JSON.stringify([rowKey(r), r.solved]));
  const sameOthers = JSON.stringify(otherBefore) === JSON.stringify(otherAfter);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const sameCount = op.intent === 'edit_comment' ? d.comments.length === b.list.length : d.comments.length === b.list.length - 1;
  return { ok: sameOthers && sameBody && sameCount, evidence: { otherCommentsUnchanged: sameOthers, bodyUnchanged: sameBody, sameCount, commentsBefore: b.list.length, commentsAfter: d.comments.length } };
}

/**
 * GH #479 U8.2 (parent #467): a comment write is NOT, by definition, expected to
 * touch a pending revision the way accept_change/insert_text_tracked and friends ARE (adapter.cjs's
 * own TRACK_CHANGES_GATE_EXEMPT_INTENTS comment explains the difference) -- it is EXEMPTED from
 * the document-wide gate because it was LIVE-MEASURED harmless (U8.1 probe), not because touching
 * a revision is its job. This re-proves that measurement on EVERY real dispatch: the document's
 * pending-revision set (type/author/date/reviewedElement/value signature set, text.cjs's own
 * pendingRevisionPreservationCheck, reused verbatim -- never re-derived) must be EXACTLY the same
 * before and after. A disagreement here fails L3, named, rather than letting the family's own
 * comment-scoped preservation checks above report ok:true while something else moved.
 *
 * U8.2 v2: when the revision check itself could not read the count (unmeasured, see
 * `pendingRevisionsExactlyUnchanged`'s own comment above), `ok` follows `core` alone -- the
 * unobservable count is never, on its own, grounds to fail a comment write that every other
 * check confirms -- but the nested evidence is attached regardless of `core.ok`, so it survives
 * into `operations[i].semanticsNotProven` even on an otherwise-clean pass.
 */
function verifyPreservationCore(op, before, after) {
  return op.intent === 'resolve_comment' ? verifyResolvePreservation(op, before, after) : verifyEditDeletePreservation(op, before, after);
}
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  const revision = pendingRevisionsExactlyUnchanged(before, after);
  if (!revision.ok) return { ok: false, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
  if (revision.evidence.unmeasured) return { ok: core.ok, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
  return core;
}

function wholeTaskChecks(op, finalObservation) {
  if (op.intent === 'resolve_comment') {
    const s = commentState(finalObservation.primary, op);
    return [{ name: `${op.id}: comment by ${op.comment.author} reads ${op.resolved ? 'resolved' : 'open'}`, ok: s.ok && s.done }];
  }
  if (op.intent === 'delete_comment') {
    const s = ownedTargetState(finalObservation.primary, op);
    return [{ name: `${op.id}: the comment "${op.comment.text}" by ${op.comment.author} no longer exists`, ok: !s.ok && s.reason === 'docx-comment-target-not-found' }];
  }
  const d = finalObservation.primary && finalObservation.primary.document;
  const row = d && Array.isArray(d.comments) ? d.comments.find(r => r.author === op.comment.author && eol(r.quote) === eol(op.comment.quote) && r.text === op.newText) : null;
  return [{ name: `${op.id}: the comment by ${op.comment.author} now reads "${op.newText}"`, ok: !!row }];
}

// refs: none -- a comment state is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = { FIELDS, STEP_KEYS, eol, matches, rowKey, isUnobservable, ownUid, foreignUserId, plan, classify, resolve, preDispatchCheck, lower, commandBody, editCommandBody, deleteCommandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, commentState, ownedTargetState, pendingRevisionsExactlyUnchanged };
