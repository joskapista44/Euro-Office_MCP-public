'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { resolveAnchor, shapeRows } = require('./shape-insert.cjs');
const { planSelector, resolveDrawingChain, chainFinderSource, fieldReadable } = require('./drawing-resolve.cjs');
const { shapeContentKey, multisetPreserved } = require('./shape-edit.cjs');

/**
 * DOCX `drawing-group` family (GH #445 U3, NEW_CAPABILITY): `group_drawings` (group 2..MAX existing floating SHAPES into ONE group) and
 * `ungroup_drawing` (dissolve ONE group, ONE level). Addressing is the SAME `{ afterParagraph, ordinal? }` drawing-resolve chain every other drawing-write intent uses
 * (dev-lead decision: no new read field). v1 scope, NAMED: the members are SHAPES (document.shapes rows); an image / chart member is a later unit.
 *
 * LIVE (GH #445 U1 + U2, prod DS, stored word/document.xml is the measure): the PUBLIC ApiDocument.GroupDrawings(drawings) -> ApiGroup and ApiGroup.Ungroup() work; the group
 * takes each member's GRAPHIC-OBJECT name (cNvPr), so a name that lives only in wp:docPr is LOST-AT-GROUP (N1); the PUBLIC ApiDrawing.SetName(<docPr name>) on every member
 * BEFORE the group is NOT-LOST (N3) -- this family does exactly that, from the name the adapter read out of the STORED package (enrichObservation `shapeDocPrNames`); SetName
 * AFTER the group is LOST (N4). Ungroup dissolves ONE level: a nested subgroup remains a (one-member) group (G1/G3), a flat group dissolves (G4).
 *
 * NOT MEASURED, named: whether the engine requires the members to share a paragraph anchor / page (zero asked for it "if the engine demands"; GroupDrawings accepted loose
 * anchors in U1 on the measured fixtures, nothing more is claimed); a header/footer or text-box-nested drawing (the chain only walks the body).
 */

const INTENTS = Object.freeze(['group_drawings', 'ungroup_drawing']);
const MEMBERS_MIN = 2;
const MEMBERS_MAX = 10;
const PX_TOLERANCE_EMU = 2; // stored pageRect tolerance the post-save verify uses, EMU (named, not a measurement)

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a drawing-group intent` };
  const base = { id: step.id || `s${index}`, intent: step.intent, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'ungroup_drawing') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'group'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (ungroup_drawing).${extra[0]}` };
    const sel = planSelector({ intent: step.intent, selector: step.group }, index);
    if (sel.detail) return { ok: false, detail: sel.detail.replace('requires a selector', 'requires a group selector { afterParagraph, ordinal? }') };
    return { ok: true, operation: { ...base, selector: sel.selector, group: sel.selector } };
  }
  const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'members'].includes(k));
  if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (group_drawings).${extra[0]}` };
  if (!Array.isArray(step.members)) return { ok: false, detail: `step ${index}: group_drawings requires members: [{ afterParagraph, ordinal? } ...]` };
  if (step.members.length < MEMBERS_MIN) return { ok: false, detail: `step ${index}: group_drawings needs at least ${MEMBERS_MIN} members (got ${step.members.length}) -- group-needs-at-least-two-members` };
  if (step.members.length > MEMBERS_MAX) return { ok: false, detail: `step ${index}: group_drawings takes at most ${MEMBERS_MAX} members (got ${step.members.length})` };
  const members = []; const seen = new Set();
  for (let i = 0; i < step.members.length; i += 1) {
    const sel = planSelector({ intent: step.intent, selector: step.members[i] }, index);
    if (sel.detail) return { ok: false, detail: sel.detail.replace('selector', `members[${i}] selector`) };
    const key = `${norm(sel.selector.afterParagraph)}\u0000${sel.selector.ordinal}`;
    if (seen.has(key)) return { ok: false, detail: `step ${index}: group_drawings members[${i}] names the SAME drawing as an earlier member -- group-members-duplicate` };
    seen.add(key); members.push(sel.selector);
  }
  return { ok: true, operation: { ...base, members: Object.freeze(members), selector: members[0] } };
}

// ---- the observation ------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];
const storedGroupsOf = ctx => { const g = ctx && ctx.enrichment && ctx.enrichment.shapeGroups; return g && g.reconciled === true && Array.isArray(g.groups) ? g.groups : null; };

/** the stored group (paragraph container) hosted at the body slot `anchorIndex + ordinal`, or null */
/** a group's identity that does NOT depend on a docPr id (the engine-saved group's id is not reliably readable): its member list (kind + object name), in order */
function groupSignature(g) { return JSON.stringify((Array.isArray(g && g.members) ? g.members : []).map(m => [m && m.kind, m && m.name])); }

function groupAtSlot(primary, ctx, selector) {
  const groups = storedGroupsOf(ctx); if (!groups) return null;
  const blocks = blocksOf(primary);
  const hits = blocks.map((b, i) => (b.kind === 'paragraph' && norm(b.text) === norm(selector.afterParagraph) ? i : -1)).filter(i => i >= 0);
  if (hits.length !== 1) return null;
  const slot = hits[0] + selector.ordinal;
  const at = groups.filter(g => g.container === 'paragraph' && g.bodyIndex === slot);
  return at.length === 1 ? at[0] : null;
}

/** one member's live row, from a FRESH read: { ok, row } | { ok:false, reason } */
function memberRow(primary, selector, ctx) {
  const anchor = resolveAnchor(primary, selector.afterParagraph);
  if (!anchor.ok) return { ok: false, reason: `anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` };
  const rows = shapeRows(primary);
  if (rows === null) return { ok: false, reason: 'shapes-unreadable' };
  const chain = resolveDrawingChain(rows, anchor.target.text, selector.ordinal);
  if (!chain.ok) {
    // a slot that hosts a GROUP (not a loose shape) is NOT a "broken chain": name it (the stored groups, GH #446 reader)
    if (groupAtSlot(primary, ctx, selector)) return { ok: false, reason: 'member-already-grouped' };
    return { ok: false, reason: chain.reason, step: chain.step, count: chain.count };
  }
  return { ok: true, row: chain.row, anchorText: anchor.target.text };
}

function fail(reason, extra = {}) { return { state: 'FAIL_CLOSED', evidence: { reason, ...extra } }; }

function classifyCore(primary, op, ctx = {}) {
  if (ctx && ctx.priorAppliedThisRun === true) return fail('drawing-group-stored-state-stale-after-an-earlier-write-in-this-task (a group intent must be the first applied step of its task)');
  if (op.intent === 'ungroup_drawing') {
    const groups = storedGroupsOf(ctx);
    if (!groups) return fail(`ungroup-stored-groups-unreadable:${(ctx && ctx.enrichment && ctx.enrichment.shapeGroups && ctx.enrichment.shapeGroups.reason) || 'no-stored-group-enrichment'}`);
    const anchor = resolveAnchor(primary, op.group.afterParagraph);
    if (!anchor.ok) return fail(`ungroup-anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}`);
    const g = groupAtSlot(primary, ctx, op.group);
    if (!g) return fail('ungroup-target-is-not-a-group'); // the engine does not throw on a non-group target (GH #445 U1 T5f): refused BEFORE dispatch, named
    if (g.anchorKind !== 'anchor') return fail('ungroup-requires-floating-group', { anchorKind: g.anchorKind });
    return { state: 'APPLY', evidence: { anchor: anchor.target.text, ordinal: op.group.ordinal, groupName: g.name, groupDocPrId: g.docPrId === undefined ? null : g.docPrId, groupMembers: Array.isArray(g.members) ? g.members.length : null, groupSignature: groupSignature(g) } };
  }
  const names = ctx && ctx.enrichment && ctx.enrichment.shapeDocPrNames;
  const resolved = []; const seenRows = new Set();
  for (let i = 0; i < op.members.length; i += 1) {
    const m = memberRow(primary, op.members[i], ctx);
    if (!m.ok) return fail(`group-member-${i}-${m.reason}`, { member: i, ...(m.step !== undefined ? { step: m.step } : {}), ...(m.count !== undefined ? { count: m.count } : {}) });
    if (!fieldReadable(m.row.drawingType)) return fail(`group-member-${i}-placement-unreadable`, { member: i });
    if (m.row.drawingType !== 'anchor') return fail(`group-member-${i}-is-inline`, { member: i, drawingType: m.row.drawingType }); // an INLINE member is accepted by the engine and mis-grouped (U1): refused before dispatch
    if (seenRows.has(m.row)) return fail(`group-members-duplicate`, { member: i });
    seenRows.add(m.row); resolved.push(m);
  }
  const rects = names && names.reconciled === true && names.byIndexRect ? names.byIndexRect : {};
  const memberNames = resolved.map(r => (names && names.reconciled === true && names.byIndex && typeof names.byIndex[r.row.index] === 'string' ? names.byIndex[r.row.index] : null));
  // what the post-save STORED verify holds the saved package to: the docPr names, and each member's PAGE rectangle before the group (null = not page-relative numeric: NAMED, never guessed)
  const memberRects = resolved.map((r, i) => (memberNames[i] && rects[r.row.index] ? { name: memberNames[i], off: rects[r.row.index].off, ext: rects[r.row.index].ext } : null));
  return { state: 'APPLY', evidence: { members: resolved.length, anchors: resolved.map(r => r.anchorText), namesReadable: !!(names && names.reconciled === true), memberNames, memberRects } };
}

function classify(primary, op, ctx = {}) {
  const result = classifyCore(primary, op, ctx);
  if (result.state !== 'APPLY') return result;
  const blocks = blocksOf(primary);
  const sels = op.intent === 'ungroup_drawing' ? [op.group] : op.members;
  const hosts = [];
  for (const sel of sels) {
    const idx = blocks.findIndex(b => b.kind === 'paragraph' && norm(b.text) === norm(sel.afterParagraph));
    if (idx >= 0) hosts.push(idx + sel.ordinal);
  }
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (op.intent === 'ungroup_drawing') {
    const g = groupAtSlot(primary, ctx, op.group);
    return g ? { ok: true, target: { kind: 'drawing_group', anchorText: norm(op.group.afterParagraph), ordinal: op.group.ordinal }, selector, ambiguity: null }
      : { ok: false, target: null, selector, ambiguity: 'UNGROUP_TARGET_IS_NOT_A_GROUP' };
  }
  const reg = ctx && ctx.enrichment && ctx.enrichment.shapeDocPrNames;
  const readable = !!(reg && reg.reconciled === true && reg.byIndex);
  const members = [];
  for (let i = 0; i < op.members.length; i += 1) {
    const m = memberRow(primary, op.members[i], ctx);
    if (!m.ok) return { ok: false, target: null, selector, ambiguity: `MEMBER_${i}_${String(m.reason).toUpperCase().replace(/-/g, '_')}` };
    // the STORED docPr name rides on the target (executePrimitive hands lower() only `target`, never the enrichment): a name is read, never invented
    const nm = readable ? reg.byIndex[m.row.index] : null;
    members.push({ anchorText: norm(op.members[i].afterParagraph), ordinal: op.members[i].ordinal, name: typeof nm === 'string' && nm !== '' ? nm : null });
  }
  return { ok: true, target: { kind: 'drawing_group', members, namesReadable: readable, namesReason: readable ? null : ((reg && reg.reason) || 'no-stored-name-enrichment') }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (!target || target.kind !== 'drawing_group') return { ok: false, dispatched: false, detail: 'drawing-group-target-unresolved' };
  if (op.intent === 'ungroup_drawing') return target.anchorText === norm(op.group.afterParagraph) && target.ordinal === op.group.ordinal ? { ok: true } : { ok: false, dispatched: false, detail: 'drawing-group-target-unresolved' };
  const same = Array.isArray(target.members) && target.members.length === op.members.length && op.members.every((s, i) => target.members[i].anchorText === norm(s.afterParagraph) && target.members[i].ordinal === s.ordinal);
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'drawing-group-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/** the member names come from `target` (resolve() read them from the STORED package enrichment); a missing name is a NAMED gap in the receipt, never a guess. */
function lower(op, target) {
  if (op.intent === 'ungroup_drawing') {
    const meta = Object.freeze({ family: 'drawing-group', action: 'ungroup_drawing', anchorText: target.anchorText, ordinal: target.ordinal });
    return { kind: 'callCommand', body: commandBody(meta), meta };
  }
  const meta = Object.freeze({ family: 'drawing-group', action: 'group_drawings', members: target.members.map(x => ({ anchorText: x.anchorText, ordinal: x.ordinal, name: x.name })), namesReadable: target.namesReadable === true, namesReason: target.namesReason || null });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand. Re-walks every member's chain LIVE (the same discipline every drawing family uses), SetName(<stored docPr name>) on EACH member BEFORE the group (N3),
 * then ApiDocument.GroupDrawings. The receipt records what happened (a setter's return value is RECORDED, never trusted; the SAVED package is the proof).
 */
function commandBody(meta) {
  const finder = chainFinderSource('shape').split('const __targetParaIndex')[0];
  if (meta.action === 'ungroup_drawing') {
    return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  ${chainFinderSource('group')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const group = objs.find(d => { try { return d.GetClassType() === 'group'; } catch (_e) { return false; } });
  if (!group) return { ok: false, reason: 'group-gone-live' };
  if (typeof group.Ungroup !== 'function') return { ok: false, reason: 'no-Ungroup' };
  const r = group.Ungroup();
  return r === true ? { ok: true, ungrouped: true } : { ok: false, reason: 'ungroup-returned-' + String(r) };
} catch (e) { return { ok: false, reason: 'threw', detail: String((e && e.message) || e).slice(0, 160) }; }
`;
  }
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  ${finder}
  if (typeof doc.GroupDrawings !== 'function') return { ok: false, reason: 'no-GroupDrawings' };
  const picked = []; const seen = new Set();
  for (let i = 0; i < m.members.length; i += 1) {
    const idx = findDrawingParaIndex(m.members[i].anchorText, m.members[i].ordinal, 'shape');
    if (idx < 0) return { ok: false, reason: 'member-not-found-live', member: i };
    const para = doc.GetElement(idx);
    const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
    const shape = objs.find(d => { try { return d.GetClassType() === 'shape'; } catch (_e) { return false; } });
    if (!shape) return { ok: false, reason: 'member-gone-live', member: i };
    if (seen.has(shape)) return { ok: false, reason: 'members-duplicate-live', member: i };
    seen.add(shape); picked.push(shape);
  }
  // N3 (GH #445 U2 LIVE): the PUBLIC SetName BEFORE the group carries the name across the grouping; a name that cannot be set is RECORDED, never silently skipped
  const named = [];
  for (let i = 0; i < picked.length; i += 1) {
    const want = m.members[i].name;
    if (typeof want !== 'string' || want === '') { named.push({ member: i, set: false, why: 'stored-name-unreadable' }); continue; }
    let ret = null; let threw = null;
    try { ret = typeof picked[i].SetName === 'function' ? picked[i].SetName(want) : 'no-SetName'; } catch (e) { threw = String((e && e.message) || e).slice(0, 100); }
    named.push({ member: i, set: threw === null && ret !== 'no-SetName', ret: ret === undefined ? null : ret, threw });
  }
  const g = doc.GroupDrawings(picked);
  if (!g) return { ok: false, reason: 'GroupDrawings-returned-null', named };
  let cls = null; try { cls = g.GetClassType(); } catch (_e) { cls = null; }
  return { ok: true, grouped: true, groupClass: cls, members: picked.length, named, namesPreserved: m.namesReadable === true && named.every(x => x.set === true) };
} catch (e) { return { ok: false, reason: 'threw', detail: String((e && e.message) || e).slice(0, 160) }; }
`;
}

// ---- verify (LIVE rows; the stored package is checked by storedGroupVerify below, post-save) -----

/**
 * What the post-save STORED verify must hold the saved package to, taken from the BEFORE observation (`before.enrichment`: the stored docPr names + page rectangles, the stored groups). It rides on verifyPrimitive's
 * evidence BECAUSE that is what the executor records for an APPLIED operation (executor.cjs: `evidence: l1.evidence`) -- the CLASSIFY evidence never reaches the receipt (the GH #445 U3b LIVE finding: the
 * signature / names / rects were computed in classify and arrived nowhere, so the ungroup verify said `target-group-signature-unknown`).
 */
function carriedEvidence(op, before) {
  const primary = before && before.primary; const ctx = { enrichment: before && before.enrichment };
  if (op.intent === 'ungroup_drawing') {
    const g = groupAtSlot(primary, ctx, op.group);
    return g ? { groupDocPrId: g.docPrId === undefined ? null : g.docPrId, groupSignature: groupSignature(g), groupMembers: Array.isArray(g.members) ? g.members.length : null } : {};
  }
  const names = ctx.enrichment && ctx.enrichment.shapeDocPrNames;
  const ok = !!(names && names.reconciled === true);
  const memberNames = []; const memberRects = [];
  for (const sel of op.members) {
    const m = memberRow(primary, sel, ctx);
    const nm = ok && m.ok && names.byIndex && typeof names.byIndex[m.row.index] === 'string' && names.byIndex[m.row.index] !== '' ? names.byIndex[m.row.index] : null;
    const rc = ok && m.ok && names.byIndexRect ? names.byIndexRect[m.row.index] : null;
    memberNames.push(nm); memberRects.push(nm && rc ? { name: nm, off: rc.off, ext: rc.ext } : null);
  }
  return { namesReadable: ok, memberNames, memberRects };
}

function verifyPrimitive(op, before, after) {
  const b = shapeRows(before && before.primary); const a = shapeRows(after && after.primary);
  if (b === null || a === null) return { ok: false, evidence: { reason: 'shapes-unreadable' } };
  const carry = carriedEvidence(op, before);
  if (op.intent === 'ungroup_drawing') return { ok: a.length > b.length, evidence: { ...carry, shapesBefore: b.length, shapesAfter: a.length, note: 'a dissolved group releases its members as loose shapes (a nested subgroup stays a group -- the stored verify names it)' } };
  // the grouped members leave document.shapes (a group is not a shape row): exactly members.length rows fewer
  return { ok: a.length === b.length - op.members.length, evidence: { ...carry, shapesBefore: b.length, shapesAfter: a.length, members: op.members.length } };
}

function verifyPreservation(op, before, after) {
  const bp = before && before.primary; const ap = after && after.primary;
  const bShapes = shapeRows(bp); const aShapes = shapeRows(ap);
  if (bShapes === null || aShapes === null) return { ok: false, evidence: { reason: 'shapes-unreadable' } };
  const texts = p => blocksOf(p).filter(x => x.kind === 'paragraph' && norm(x.text) !== '').map(x => norm(x.text));
  const sameBody = JSON.stringify(texts(bp)) === JSON.stringify(texts(ap));
  const count = (p, k) => (p && p.document && Array.isArray(p.document[k]) ? p.document[k].length : null);
  const chartsOk = count(bp, 'charts') === count(ap, 'charts');
  const imagesOk = count(bp, 'images') === count(ap, 'images');
  let othersOk = true;
  if (op.intent === 'group_drawings') {
    // every shape that is NOT a member must survive unchanged (multiset of content keys); the members are accounted for by verifyPrimitive
    const memberRows = op.members.map(sel => memberRow(bp, sel, {})).filter(m => m.ok).map(m => m.row);
    const rest = bShapes.filter(r => !memberRows.includes(r));
    othersOk = multisetPreserved(rest, aShapes, shapeContentKey, () => false);
  }
  return { ok: sameBody && chartsOk && imagesOk && othersOk, evidence: { sameBody, chartsOk, imagesOk, othersOk } };
}

function wholeTaskChecks(op, finalObservation) {
  const rows = shapeRows(finalObservation && finalObservation.primary);
  return [{ name: `${op.id}: ${op.intent} -- shapes readable after the task`, ok: Array.isArray(rows) }];
}

// refs: none -- a group / ungroup is not a body text unit a later step can name
function producedText() { return null; }

/**
 * POST-SAVE stored verify (the GH #446 reader on the SAVED package): `before` / `after` = storedGroups(documentXml) results ({ groups }).
 * group_drawings: exactly ONE group more; its members are exactly the requested count; every requested docPr name present; each member's page rect unchanged
 * (within PX_TOLERANCE_EMU) -- `rects`: [{ name, off:[x,y], ext:[cx,cy] }] before the group, from the caller. ungroup_drawing: exactly one group fewer
 * (nested subgroups named in `remainingNestedGroups`, never a silent "done").
 */
/**
 * The GH #446 reader's member `pageRect` is in the TOP GROUP's own frame (its header: "never a page coordinate"), while a LOOSE shape's stored rectangle is a PAGE coordinate -- comparing the two directly was the
 * GH #445 U3b defect (every member "moved" by the group's own anchor offset). The absolute rectangle is the group's PAGE anchor offset + the member's pageRect.off. `anchorEntries` = storedAnchorNames(documentXml)
 * (family 'group' entries carry the anchor's page rect, or null when not page-relative numeric); the result is parallel to `groups`: [x, y] or null (a NAMED gap: the rect check is then COUNTED as not checked).
 */
function groupAnchorOffsets(groups, anchorEntries) {
  const anchored = (Array.isArray(groups) ? groups : []).map(g => g && g.anchorKind === 'anchor');
  const entries = (Array.isArray(anchorEntries) ? anchorEntries : []).filter(a => a && a.family === 'group');
  if (entries.length !== anchored.filter(Boolean).length) return (groups || []).map(() => null); // the two scans do not line up: never guessed
  let k = 0;
  return (groups || []).map((g, i) => { if (!anchored[i]) return null; const e = entries[k]; k += 1; return e && e.rect ? e.rect.off : null; });
}

function storedGroupVerify(op, beforeGroups, afterGroups, expected = {}) {
  if (!Array.isArray(beforeGroups) || !Array.isArray(afterGroups)) return { status: 'NOT_MEASURED', failureReason: 'stored-groups-unreadable' };
  if (op.intent === 'ungroup_drawing') {
    // the target is judged by its SIGNATURE (member kinds + names), never by a docPr id alone: LIVE (GH #445 U3) the saved group's id was not usable, and the failure was swallowed as `null`.
    // Verified when exactly ONE group with that signature is gone; a nested subgroup that REMAINS (ONE level, GH #445 U2) is counted and NAMED.
    if (typeof expected.groupSignature !== 'string') return { status: 'NOT_MEASURED', failureReason: 'target-group-signature-unknown' };
    const count = (arr, sig) => arr.filter(g => groupSignature(g) === sig).length;
    const gone = count(beforeGroups, expected.groupSignature) - count(afterGroups, expected.groupSignature) === 1;
    const idStill = Number.isInteger(expected.groupDocPrId) && afterGroups.some(g => g.docPrId === expected.groupDocPrId);
    const remaining = Math.max(0, afterGroups.length - (beforeGroups.length - 1));
    const ok = gone && !idStill;
    return { status: ok ? 'VERIFIED' : 'MISMATCH', ...(ok ? {} : { failureReason: idStill ? 'target-group-docPr-id-still-present' : 'target-group-signature-still-present' }), remainingNestedGroups: ok ? remaining : null, groupsBefore: beforeGroups.length, groupsAfter: afterGroups.length };
  }
  const added = afterGroups.length - beforeGroups.length;
  if (added !== 1) return { status: 'MISMATCH', mismatches: [], failureReason: `expected-exactly-one-new-group:got-${added}` };
  const known = new Set(beforeGroups.map(g => g.docPrId));
  const fresh = afterGroups.filter(g => !known.has(g.docPrId));
  const g = fresh.length === 1 ? fresh[0] : afterGroups[afterGroups.length - 1];
  const mismatches = [];
  const members = Array.isArray(g.members) ? g.members : [];
  if (members.length !== op.members.length) mismatches.push({ part: 'member-count', want: op.members.length, have: members.length });
  const names = members.map(x => x.name).filter(x => typeof x === 'string');
  const wantNames = Array.isArray(expected.names) ? expected.names.filter(x => typeof x === 'string' && x) : [];
  for (const n of wantNames) if (!names.includes(n)) mismatches.push({ part: 'name-lost', want: n, have: names });
  const tol = Number.isInteger(expected.toleranceEmu) ? expected.toleranceEmu : PX_TOLERANCE_EMU;
  let rectsChecked = 0; let rectsGap = null;
  const gi = afterGroups.indexOf(g); const anchorOff = Array.isArray(expected.afterGroupAnchors) && gi >= 0 ? expected.afterGroupAnchors[gi] : null;
  for (const r of Array.isArray(expected.rects) ? expected.rects : []) {
    if (!r) continue;
    const m = members.find(x => x.name === r.name);
    if (!m || !m.pageRect) { mismatches.push({ part: 'rect-unreadable', want: r.name, have: null }); continue; }
    if (!Array.isArray(anchorOff)) { rectsGap = 'group-anchor-not-page-relative-numeric'; continue; } // the group's own page position is unknown: NAMED, counted, never a pass and never a mismatch
    // absolute page rectangle = the group's page anchor offset + the member's rectangle in the group's frame
    const abs = { off: [anchorOff[0] + m.pageRect.off[0], anchorOff[1] + m.pageRect.off[1]], ext: m.pageRect.ext };
    rectsChecked += 1;
    const d = [abs.off[0] - r.off[0], abs.off[1] - r.off[1], abs.ext[0] - r.ext[0], abs.ext[1] - r.ext[1]].map(Math.abs);
    if (Math.max(...d) > tol) mismatches.push({ part: 'rect-moved', want: { name: r.name, off: r.off, ext: r.ext }, have: abs, deltaEmu: Math.max(...d), toleranceEmu: tol });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, groupName: g.name || null, members: members.length, namesChecked: wantNames.length, rectsChecked, rectsNotChecked: (Array.isArray(expected.rects) ? expected.rects : []).filter(x => !x).length + (rectsGap ? (Array.isArray(expected.rects) ? expected.rects.filter(Boolean).length : 0) : 0), ...(rectsGap ? { rectsGap } : {}) };
}

module.exports = { groupAnchorOffsets, carriedEvidence, plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, storedGroupVerify, groupSignature, memberRow, groupAtSlot, INTENTS, MEMBERS_MIN, MEMBERS_MAX, PX_TOLERANCE_EMU };
