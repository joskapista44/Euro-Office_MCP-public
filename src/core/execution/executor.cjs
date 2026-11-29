'use strict';

const {
  buildExecutionResult, OPERATION_STATUS, VERIFICATION, AUTHORITY, CLASSIFICATION, UNCERTAINTY_REASON,
} = require('./result.cjs');
const { classifyDispatchAttempt } = require('./uncertainty.cjs');
const { validatePlan, PRESERVATION_MODE, preservationModeOf } = require('./plan.cjs');
const sequential = require('./strategy-sequential.cjs');
const transaction = require('./strategy-transaction.cjs');
const batch = require('./strategy-batch.cjs');
const { buildReceipt } = require('../receipt/envelope.cjs');
const { observeFresh, requireMutationAuthority } = require('../observation/observe.cjs');
const { requireFresh, sessionIdentity } = require('../observation/freshness.cjs');
const { verifyPrimitive, verifyWholeTask, verifyPreservation } = require('../verification/orchestrate.cjs');
const { VERDICT, isSatisfied } = require('../verification/layers.cjs');
const { dispatch } = require('../session/handle.cjs');
const { currentGeneration } = require('../mutation-epoch.cjs');

/**
 * executeTask — the ONE common executor (M0 section 4, M3 points 2-5).
 *
 *   per group:  targeting observation (FRESH, reused only if the generation has not moved)
 *               -> per operation: CLASSIFY -> RESOLVE (from that fresh state) -> PLAN/LOWER
 *               -> DISPATCH (one round for the group)
 *               -> FRESH READ -> L1 PRIMITIVE VERIFY -> L3 PRESERVATION by declared placement:
 *                  PRIMITIVE_INTEGRAL before the register decision, POST_PRIMITIVE after APPLIED
 *   task end:   FRESH FINAL OBSERVATION -> L2 WHOLE-TASK VERIFY -> ExecutionResult
 *
 * A strategy only decides the grouping (singletons for sequential/transaction, dependency-cut
 * groups for batch). There is no DOCX executor and no XLSX executor: the engine knows no format,
 * and the adapter supplies every semantic decision through the M0 contract.
 *
 * What this module never does, by construction and by static gate: open or close a session,
 * persist, or read a receipt as authority. It returns an ExecutionResult; the M1 lifecycle owner
 * decides persistence from the register this function writes.
 *
 * Stop rule (all strategies): the first failure stops further dispatch. Operations before it in
 * plan order are still executed and verified (so the three strategies agree on which prefix
 * lands); everything after it is recorded SKIPPED_DUE_TO_PRIOR_FAILURE.
 */

const STRATEGIES = Object.freeze({ sequential, transaction, batch });

// GH #480 U4b kor3 (review point 5): the enrichment states worth naming on
// the receipt -- see finish()'s own comment at its use site for why SKIPPED/NOT_IMPLEMENTED are not.
const REPORTABLE_ENRICHMENT_STATES = Object.freeze(new Set(['APPLIED', 'DEGRADED', 'FAILED']));

async function executeTask({ handle, adapter, task, strategy = 'sequential', appliedOperations, options = {} }) {
  const strat = STRATEGIES[strategy];
  if (!strat) throw new Error(`unknown execution strategy: ${strategy}`);
  if (!appliedOperations) throw new Error('executeTask requires the lifecycle-owned register');

  const metrics = handle.metrics;
  // W-10-8: an explicit `options.observation` always wins (a caller-side override);
  // otherwise an OPTIONAL adapter hook derives it from the task itself, so a family whose read
  // needs more than the default observation (e.g. DOCX style-definition's targeted style names,
  //) does not require every caller to know its internal observation shape.
  // An adapter without the hook gets `{}`, exactly as before this change -- no other family's
  // behavior moves.
  const observeRequest = options.observation
    || (typeof adapter.observationRequestFor === 'function' ? adapter.observationRequestFor(task) : null)
    || {};
  const primitiveVerification = [];
  const preservationVerification = [];
  const results = new Map(); // operationId -> semantic result, the only thing a ref may name
  const identity = sessionIdentity(handle);

  let operations = [];
  let classification = null;
  let stopped = null;
  let groupsInfo = null;
  let executedGroups = 0;
  let batchDispatchRounds = 0;
  let finalEvidence = null;
  let wholeTaskVerification = null;

  const stop = (operationId, outcome, detail = null) => {
    if (!stopped) stopped = { operationId, outcome, detail };
  };

  // GH #416 U2: every observeFresh call this task makes, recorded in call order with WHY it
  // happened -- the per-call read-list the U1 cumulative phaseMs total cannot answer (it only
  // sums across calls). `reason` is the ONLY new information added here; observeFresh's own
  // return value already carries everything else (seq, ok/outcome, evidence.timing).
  const observeAndRecord = async reason => {
    const t0 = metrics.clock.now();
    const obs = await observeFresh(handle, adapter, observeRequest);
    const ms = metrics.clock.now() - t0;
    metrics.addReadCall({
      reason,
      seq: obs.freshness ? obs.freshness.sequence : null,
      ms,
      ok: obs.ok === true,
      outcome: obs.ok === true ? null : obs.outcome,
      timing: (obs.evidence && obs.evidence.timing) || null,
    });
    return obs;
  };

  // ---- planning observation ---------------------------------------------------------------------
  let observation = await observeAndRecord('planning');
  if (!observation.ok) {
    // GH #480 U4b kor2 (review point 3): the SAME pattern plan-threw/
    // plan-failed/plan-invalid already use (detail: <failure's own detail>, finish()'s own
    // stopDetail) -- an enrichment-required planning failure (observe.cjs's own
    // 'observation-required-enrichment-failed') carries a real detail string too
    // (observation.evidence.enrichment.detail, enrichment.cjs's failOrDegrade), and it was the
    // ONE planning-observation branch that dropped it on the floor.
    const enrichmentDetail = observation.evidence && observation.evidence.enrichment && typeof observation.evidence.enrichment.detail === 'string' ? observation.evidence.enrichment.detail : null;
    return finish({ executionOk: false, outcome: `planning-${observation.outcome}`, authority: AUTHORITY.PLAN_ONLY, detail: enrichmentDetail });
  }

  // GH #416 U1: plan/preDispatch/dispatch/verify L1/L2/L3 are timed into metrics.phaseMs (observe
  // is already timed inside observeFresh itself, core/observation/observe.cjs) -- additive, never
  // changes which branch runs or what it returns.
  let plan;
  const tPlan0 = metrics.clock.now();
  try {
    plan = adapter.planOperations(task, observation);
  } catch (err) {
    metrics.addPhaseMs('planMs', metrics.clock.now() - tPlan0);
    return finish({ executionOk: false, outcome: 'plan-threw', authority: AUTHORITY.PLAN_ONLY, detail: err.message });
  }
  metrics.addPhaseMs('planMs', metrics.clock.now() - tPlan0);
  if (!plan || plan.ok !== true || !Array.isArray(plan.operations)) {
    // #ref/#ref: `plan-invalid` and `plan-threw` already thread their own `detail` into
    // `finish()` (-> `stopDetail` on the result); this branch did not, even though
    // `planOperations()` always returns a `detail` string on failure -- silently dropping it.
    return finish({ executionOk: false, outcome: 'plan-failed', authority: AUTHORITY.PLAN_ONLY, detail: (plan && plan.detail) || null });
  }
  operations = plan.operations;
  metrics.count('operationsPlanned', operations.length);

  const validity = validatePlan(operations);
  if (!validity.ok) {
    // Nothing was attempted. Every planned operation is terminal as FAILED (certain: no dispatch),
    // so the accounting identity still holds for a refused plan.
    const evidence = Object.freeze({ stage: 'plan-validation', problems: validity.problems });
    for (const op of operations) {
      appliedOperations.record({ operationId: op && op.id, status: OPERATION_STATUS.FAILED, evidence });
    }
    return finish({ executionOk: false, outcome: 'plan-invalid', authority: AUTHORITY.PLAN_ONLY, detail: validity.problems });
  }

  // Task-level idempotency is the fallback when the adapter has no per-operation classifier.
  const perOperation = typeof adapter.classifyOperation === 'function';
  let taskClass = null;
  if (!perOperation) {
    try {
      taskClass = adapter.classifyIdempotency(observation.primary, task);
    } catch (err) {
      taskClass = { state: CLASSIFICATION.FAIL_CLOSED, evidence: { threw: true, detail: err.message } };
    }
    classification = taskClass.state;
  }

  // ---- pre-mutation refusal (X-M01) ------------------------------------------------------------
  // A per-operation FAIL_CLOSED that NO earlier step can change (the adapter's optional preflightDecisive hook says so)
  // is final on the planning observation: the whole task is refused before ANY dispatch -- no applied prefix, nothing to
  // persist. Without the hook (or when it says no) the operation is classified at its turn, as before.
  if (perOperation && typeof adapter.preflightDecisive === 'function') {
    for (const [k, op] of operations.entries()) {
      const st = classifyOne(adapter, observation, op, task, perOperation, taskClass);
      if (st.state !== CLASSIFICATION.FAIL_CLOSED) continue;
      let decisive = false;
      try { decisive = adapter.preflightDecisive(operations.slice(0, k), op, st.evidence || null) === true; } catch { decisive = false; }
      if (!decisive) continue;
      for (const o of operations) {
        appliedOperations.record(o === op
          ? { operationId: o.id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'preflight', state: st.state, evidence: st.evidence || null, blocking: true } }
          : { operationId: o.id, status: OPERATION_STATUS.SKIPPED_DUE_TO_PRIOR_FAILURE, evidence: { stoppedAt: op.id } });
      }
      return finish({ executionOk: false, outcome: 'preflight-fail-closed', authority: AUTHORITY.PLAN_ONLY, detail: { operationId: op.id, evidence: st.evidence || null } });
    }
  }

  groupsInfo = strat.groups(operations, options.batch || {});

  // ---- groups -------------------------------------------------------------------------------------
  for (const [groupIndex, group] of groupsInfo.groups.entries()) {
    if (stopped) break;
    executedGroups += 1;
    metrics.count('batches').count('batchOperations', group.length);
    if (groupsInfo.barrierBefore[groupIndex]) metrics.count('dependencyBarriers');

    // Targeting observation: the current one if the session has not moved since, else a fresh one.
    if (!requireFresh(observation, handle, 'group-targeting').ok || !observation.ok) {
      observation = await observeAndRecord('group-targeting');
    }
    const groupObservation = observation;
    if (!groupObservation.ok) {
      appliedOperations.record({ operationId: group[0].id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'targeting-observation', outcome: groupObservation.outcome } });
      stop(group[0].id, `targeting-${groupObservation.outcome}`);
      break;
    }

    // Classify and resolve, in plan order. A pre-dispatch failure stops the group at that point;
    // the operations queued before it are still dispatched and verified.
    // GH #416 U1: timed as one 'preDispatchMs' span per group, whether it completes or breaks
    // early on a classification/targeting/resolve failure -- accumulated across every group.
    const tPreDispatch0 = metrics.clock.now();
    const queue = [];
    for (const op of group) {
      const index = operations.indexOf(op);
      // L-19 C: the adapter's own invariant that a SATISFIED verdict following an operation this
      // SAME run already had to dispatch (APPLIED) is suspect (a chained structure op whose anchor
      // coincidentally already sits at its terminal position) needs this fact, and only the executor
      // has it -- `appliedOperations` is private to this function.
      const priorAppliedThisRun = appliedOperations.countBy(OPERATION_STATUS.APPLIED) > 0;
      const state = classifyOne(adapter, groupObservation, op, task, perOperation, taskClass, priorAppliedThisRun);

      if (state.state === CLASSIFICATION.SATISFIED) {
        // SATISFIED: dispatch 0, writes 0. The current state already carries the intended result,
        // so a dependent operation may target it.
        appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.SATISFIED, evidence: state.evidence || null });
        metrics.count('operationsSatisfied');
        results.set(op.id, Object.freeze({ operationId: op.id, status: OPERATION_STATUS.SATISFIED, evidence: state.evidence || null, identity }));
        continue;
      }
      if (state.state !== CLASSIFICATION.APPLY) {
        // FAIL_CLOSED (or an unknown state, treated the same): dispatch 0, the task stops.
        appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'classification', state: state.state, evidence: state.evidence || null } });
        stop(op.id, 'operation-fail-closed');
        break;
      }

      const gate = requireMutationAuthority(groupObservation, handle, 'mutation-targeting');
      if (!gate.ok) {
        appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'targeting-authority', gate } });
        stop(op.id, gate.outcome);
        break;
      }

      const refContext = refView(op, results, identity);
      if (!refContext.ok) {
        appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'ref', reason: refContext.reason } });
        stop(op.id, refContext.outcome);
        break;
      }

      let resolved;
      try {
        // GH #480 U4b: the SAME additive `enrichment` context field as classifyOne's own
        // adapter.classifyOperation call above -- see that call's own comment.
        resolved = adapter.resolveTarget(groupObservation.primary, op.selector || {}, { refs: refContext.refs, operation: op, enrichment: groupObservation.enrichment });
      } catch (err) {
        resolved = { ok: false, ambiguity: 'RESOLVE_THREW', detail: err.message };
      }
      if (!resolved || resolved.ok !== true) {
        appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.FAILED, evidence: { stage: 'resolve', ambiguity: resolved && resolved.ambiguity, detail: resolved && resolved.detail } });
        stop(op.id, 'target-resolution-failed');
        break;
      }
      queue.push({ op, index, target: resolved.target });
    }
    metrics.addPhaseMs('preDispatchMs', metrics.clock.now() - tPreDispatch0);

    if (queue.length === 0) continue;

    // ---- dispatch -------------------------------------------------------------------------------
    const tDispatch0 = metrics.clock.now();
    const attempts = await dispatchQueue(handle, adapter, queue);
    metrics.addPhaseMs('dispatchMs', metrics.clock.now() - tDispatch0);
    if (attempts.batchRound) batchDispatchRounds += 1;

    if (attempts.violation) {
      // Fail closed: no L1 is run against a round whose own transport contract was broken. What
      // reached the editor is not attributable per operation, so every operation of the round is
      // uncertain -- or, if nothing reached the editor at all, certainly not applied.
      for (const a of attempts.list) {
        const dispatched = a.generationAfter > a.generationBefore;
        if (dispatched) {
          appliedOperations.record({
            operationId: a.op.id,
            status: OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN,
            evidence: attempts.violation,
            uncertainty: {
              reason: UNCERTAINTY_REASON.BATCH_HOOK_CONTRACT_VIOLATION,
              operationIndex: a.index,
              dispatchAttempted: true,
              dispatchEvidence: attempts.violation,
              mutationGeneration: a.generationAfter,
            },
          });
          metrics.count('operationsUncertain');
        } else {
          appliedOperations.record({ operationId: a.op.id, status: OPERATION_STATUS.FAILED, evidence: attempts.violation });
        }
      }
      stop(attempts.list[0].op.id, 'batch-hook-contract-violation', attempts.violation);
      if (attempts.list.some(a => a.generationAfter > a.generationBefore)) observation = await observeAndRecord('batch-violation-recovery');
      continue;
    }
    const anyDispatched = attempts.list.some(a => a.generationAfter > a.generationBefore);

    // ---- fresh read, then L1 per operation --------------------------------------------------------
    let post = null;
    if (anyDispatched) post = await observeAndRecord('post-dispatch');

    // GH #99: the operations of this round whose dispatch moved the session generation -- each one's L3 excludes
    // the others' windows (their own L1 proves those); a round of one has none.
    const dispatchedOps = attempts.list.filter(x => x.generationAfter > x.generationBefore).map(x => x.op);
    for (const a of attempts.list) {
      const siblings = dispatchedOps.filter(o => o !== a.op);
      let l1 = null;
      const returnedOk = !a.threw && a.dispatchResult && a.dispatchResult.ok === true && a.dispatchResult.partiallyApplied !== true;
      // GH #474 (intermittent VERIFY_CANNOT_PROVE_TERMINAL_STATE, prod LIVE finding): when the dispatch itself returned ok:true but the round's fresh post-dispatch
      // read (`post`, computed once above) is missing or not-ok, L1 never runs -- there is
      // nothing to verify against. classifyDispatchAttempt() below still reports the generic
      // VERIFY_CANNOT_PROVE_TERMINAL_STATE (verification === null), but until now the evidence
      // recorded for it was just the dispatch's own `{ok:true}`, with no hint of WHY no
      // verification happened. Named here in the SAME `{ evidence: { reason } }` shape a family's
      // own verifyPrimitive() already returns on a FAIL, so write-tools.cjs's existing
      // failureOf() (which already reads `ev.evidence.reason`) surfaces it with no change there.
      let observationFailure = null;
      if (returnedOk && post && post.ok) {
        const tL1_0 = metrics.clock.now();
        l1 = await verifyPrimitive({ handle, adapter, operation: a.op, before: groupObservation, after: post });
        metrics.addPhaseMs('verifyL1Ms', metrics.clock.now() - tL1_0);
        primitiveVerification.push(l1);
      } else if (returnedOk) {
        // GH #474 v9 review fix (prod LIVE): `outcome` alone names WHICH observeFresh()
        // stage refused (e.g. 'observation-live-read-failed'), but not what that stage's own
        // underlying read/throw said -- observe.cjs's failed() always carries that one level down,
        // at evidence.live.detail or evidence.normalization.detail. Lifted here (truncated, the
        // SAME 200-char convention this adapter's own commandBody already uses for a caught
        // error), additive and scalar-only -- write-tools.cjs's whitelist picks both up unchanged.
        const postEvidence = post && post.evidence;
        const postDetail = postEvidence && ((postEvidence.live && postEvidence.live.detail) || (postEvidence.normalization && postEvidence.normalization.detail));
        observationFailure = Object.freeze({
          reason: 'observation-unavailable',
          outcome: (post && post.outcome) || 'no-fresh-read-attempted',
          ...(typeof postDetail === 'string' && postDetail ? { detail: postDetail.slice(0, 200) } : {}),
        });
      }
      // PRIMITIVE_INTEGRAL: the preservation proof is part of the primitive's success, so it runs
      // BEFORE the register decision and only when L1 passed (nothing to preserve otherwise).
      const mode = preservationModeOf(a.op);
      let integral = null;
      if (mode === PRESERVATION_MODE.PRIMITIVE_INTEGRAL && l1 && l1.verdict === VERDICT.PASS) {
        const tL3a0 = metrics.clock.now();
        integral = await verifyPreservation({ handle, adapter, operation: a.op, before: groupObservation, after: post, required: true, siblings });
        metrics.addPhaseMs('verifyL3Ms', metrics.clock.now() - tL3a0);
        preservationVerification.push(integral);
      }
      // NAMED-NO-WRITE CERTAINTY (an owner-authorized core decision): optional on the adapter
      // contract -- absent entirely (e.g. the XLSX adapter today), or null for an op whose family
      // defines no list, both leave classifyDispatchAttempt's new branch unreachable, exactly as
      // before this decision.
      const noWriteReasons = typeof adapter.noWriteReasonsFor === 'function' ? adapter.noWriteReasonsFor(a.op) : null;
      const c = classifyDispatchAttempt({
        generationBefore: a.generationBefore,
        generationAfter: a.generationAfter,
        threw: a.threw,
        dispatchResult: a.dispatchResult,
        verification: l1,
        operationIndex: a.index,
        preservationMode: mode,
        integralPreservation: integral,
        noWriteReasons,
      });
      appliedOperations.record({
        operationId: a.op.id,
        status: c.status,
        verification: c.verification,
        uncertainty: c.uncertainty,
        // NAMED-NO-WRITE CERTAINTY: when classifyDispatchAttempt proved this op's dispatch
        // never wrote, its own named reason is folded into the recorded evidence as `.reason`.
        // `mutationCertainty: 'CERTAIN'` is ALSO folded in here (an owner-authorized core
        // decision's own v3, a LIVE production finding): write-tools.cjs's
        // failureOf() falls through its ev.stage switch for this shape (no `stage` field is
        // ever set on this evidence) all the way to its generic `verdicts.l1 !== 'PASS'`
        // fallback -- which fires here, since L1 genuinely ran and failed, one of this branch's
        // own two required conditions -- producing the generic {stage:'VERIFICATION',
        // reason:'l1-fail'} instead of this family's own named reason. This field is the marker
        // failureOf's own new, EARLIER check keys on, ahead of that generic fallback.
        evidence: c.noWriteReason
          ? { ...(l1 ? l1.evidence : {}), reason: c.noWriteReason, mutationCertainty: 'CERTAIN', ...(a.dispatchResult && typeof a.dispatchResult.reasonDetail === 'string' && a.dispatchResult.reasonDetail !== '' ? { reasonDetail: a.dispatchResult.reasonDetail } : {}) }
          : (l1
            ? l1.evidence
            : (a.threw
              ? { threw: true, detail: String(a.threw.message || a.threw) }
              : (observationFailure ? { ...a.dispatchResult, evidence: observationFailure } : a.dispatchResult))),
      });

      if (c.status === OPERATION_STATUS.APPLIED) {
        metrics.count('operationsApplied').count('writes');
        // A ref names the adapter's OWN semantic result, not the verifier layer's envelope around it.
        const semantic = l1.evidence && l1.evidence.evidence !== undefined ? l1.evidence.evidence : l1.evidence;
        results.set(a.op.id, Object.freeze({ operationId: a.op.id, status: OPERATION_STATUS.APPLIED, evidence: semantic, identity }));
        if (mode === PRESERVATION_MODE.POST_PRIMITIVE) {
          const tL3b0 = metrics.clock.now();
          const l3 = await verifyPreservation({ handle, adapter, operation: a.op, before: groupObservation, after: post, required: true, siblings });
          metrics.addPhaseMs('verifyL3Ms', metrics.clock.now() - tL3b0);
          preservationVerification.push(l3);
          if (!isSatisfied(l3.verdict)) stop(a.op.id, 'preservation-failed', l3.verdict);
        }
      } else if (c.status === OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN) {
        metrics.count('operationsUncertain');
        stop(a.op.id, `operation-uncertain-${c.uncertainty.reason.toLowerCase()}`);
      } else {
        stop(a.op.id, 'dispatch-refused-pre-dispatch');
      }
    }
    // Queued operations whose dispatch never started (a per-operation dispatch failed before them)
    // are left without an entry here and recorded SKIPPED below.
    if (post) observation = post;
  }

  // ---- skipped tail --------------------------------------------------------------------------------
  const recorded = new Set(appliedOperations.entries().map(e => e.operationId));
  for (const op of operations) {
    if (!recorded.has(op.id)) {
      appliedOperations.record({ operationId: op.id, status: OPERATION_STATUS.SKIPPED_DUE_TO_PRIOR_FAILURE, evidence: { stoppedAt: stopped && stopped.operationId } });
      metrics.count('operationsSkipped');
    }
  }

  // ---- final evidence and whole-task verification ---------------------------------------------------
  let finalObservation = observation;
  if (!finalObservation.ok || !requireFresh(finalObservation, handle, 'final-observation').ok) {
    finalObservation = await observeAndRecord('final');
  }
  finalEvidence = Object.freeze({
    observed: finalObservation.ok === true,
    outcome: finalObservation.ok ? 'final-observation-fresh' : finalObservation.outcome,
    generation: finalObservation.freshness.generation,
    sequence: finalObservation.freshness.sequence,
    partialFailure: stopped !== null,
  });

  if (stopped) {
    return finish({ executionOk: false, outcome: stopped.outcome, authority: failureAuthority(appliedOperations), detail: stopped });
  }
  if (!finalObservation.ok) {
    return finish({ executionOk: false, outcome: 'final-observation-failed', authority: failureAuthority(appliedOperations) });
  }

  const generationBeforeL2 = currentGeneration(handle);
  const tL2_0 = metrics.clock.now();
  wholeTaskVerification = await verifyWholeTask({ handle, adapter, task, finalObservation });
  metrics.addPhaseMs('verifyL2Ms', metrics.clock.now() - tL2_0);
  if (currentGeneration(handle) !== generationBeforeL2) {
    // The whole-task verifier is read-only by contract. One that dispatched has tried to repair
    // what it was supposed to judge; its verdict is void and the task fails closed.
    return finish({ executionOk: false, outcome: 'whole-task-verifier-mutated', authority: failureAuthority(appliedOperations) });
  }
  if (wholeTaskVerification.verdict !== VERDICT.PASS) {
    return finish({ executionOk: false, outcome: 'whole-task-verification-failed', authority: failureAuthority(appliedOperations) });
  }

  const applied = appliedOperations.countBy(OPERATION_STATUS.APPLIED);
  return finish({
    executionOk: true,
    outcome: applied > 0 ? 'execution-complete' : 'task-satisfied',
    authority: applied > 0 ? AUTHORITY.LIVE_VERIFY : AUTHORITY.LIVE_READ,
    noOp: applied === 0,
  });

  function finish({ executionOk, outcome, authority, noOp = false, detail = null }) {
    const base = buildExecutionResult({
      executionOk,
      outcome,
      authority,
      noOp,
      appliedOperations,
      classification,
      primitiveVerification,
      wholeTaskVerification,
      preservationVerification: preservationVerification.length ? preservationVerification : null,
      strategy: strat.name,
      plannedCount: operations.length,
      finalEvidence,
      batchEvidence: groupsInfo ? Object.freeze({
        groups: groupsInfo.groups.length,
        executedGroups,
        dependencyBarriersPlanned: groupsInfo.dependencyBarriers,
        unprovenCuts: groupsInfo.unprovenCuts,
        sizeBreaks: groupsInfo.sizeBreaks,
        batchDispatchRounds,
      }) : null,
      transaction: strat.transaction ? Object.freeze({
        ...strat.transaction,
        stoppedAt: stopped ? stopped.operationId : null,
        verifiedPrefix: Object.freeze(appliedOperations.entries()
          .filter(e => e.status === OPERATION_STATUS.APPLIED && e.verification === VERIFICATION.LIVE_VERIFY)
          .map(e => e.operationId)),
      }) : null,
    });
    const withDetail = detail === null ? base : Object.freeze({ ...base, stopDetail: detail });
    // GH #480 U4b kor3 (review point 5): the policy/state pair ALREADY
    // existed (observe.cjs's own evidence.enrichment), but nothing carried it out of the planning
    // observation -- a successful stableKey write and an identifier write that never touched
    // enrichment were indistinguishable from the receipt alone. `observation` is read here, not
    // passed in: by the time finish() runs it may have been reassigned (group-targeting /
    // batch-violation-recovery / post-dispatch, each its own observeAndRecord call above), and the
    // MOST RECENT one is the one that actually governed this result.
    // SCOPED, not every state: SKIPPED (policy NONE) and NOT_IMPLEMENTED (the adapter had nothing
    // to add, e.g. every XLSX task, and every other docx write) are "nothing happened" states --
    // surfacing them would put a brand-new field on EVERY SINGLE write across both formats, not
    // just the ones a stableKey selector actually touches. Only APPLIED/DEGRADED/FAILED (something
    // was actually attempted) are new information worth naming on the receipt.
    const enrichmentEvidence = observation && observation.evidence ? observation.evidence.enrichment : null;
    const enrichmentState = enrichmentEvidence && REPORTABLE_ENRICHMENT_STATES.has(enrichmentEvidence.state) ? enrichmentEvidence.state : null;
    const withEnrichment = enrichmentState === null ? withDetail : Object.freeze({ ...withDetail, enrichmentState });
    // The receipt is derived LAST, from state that already decided everything.
    return Object.freeze({ ...withEnrichment, receiptEvidence: buildReceipt({ execution: base, task, sessionId: handle.id }) });
  }
}

function classifyOne(adapter, observation, op, task, perOperation, taskClass, priorAppliedThisRun = false) {
  if (!perOperation) return taskClass;
  try {
    // GH #480 U4b (dev-lead decision): additive, OPTIONAL context field --
    // `observation.enrichment` (core/observation/observe.cjs's own package-enrichment output,
    // previously produced by EVERY adapter but read by NONE) is now also forwarded to the
    // adapter's classifyOperation. Every adapter/family that does not read `ctx.enrichment` sees
    // no change at all (the key is simply ignored, same as `task`/`priorAppliedThisRun` already
    // are by every family that has no use for them).
    const out = adapter.classifyOperation(observation.primary, op, { task, priorAppliedThisRun, enrichment: observation.enrichment });
    return out && typeof out.state === 'string' ? out : { state: CLASSIFICATION.FAIL_CLOSED, evidence: { reason: 'classifier returned no state' } };
  } catch (err) {
    return { state: CLASSIFICATION.FAIL_CLOSED, evidence: { threw: true, detail: err.message } };
  }
}

/**
 * The refs an operation may use: only results of EARLIER operations of THIS task in THIS session.
 * The value handed to the adapter is the semantic result (verification evidence), never a locator;
 * the adapter must find it again in the fresh observation it is resolving against.
 */
function refView(op, results, identity) {
  const ref = op.selector && op.selector.ref;
  if (ref === undefined) return { ok: true, refs: Object.freeze({}) };
  const result = results.get(ref);
  if (!result) {
    return { ok: false, outcome: 'ref-unresolved', reason: `ref ${ref} has no result in this task` };
  }
  if (result.identity !== identity) {
    return { ok: false, outcome: 'ref-cross-session', reason: `ref ${ref} belongs to another session` };
  }
  return { ok: true, refs: Object.freeze({ [ref]: Object.freeze({ operationId: result.operationId, status: result.status, evidence: result.evidence }) }) };
}

/**
 * One dispatch round for a queue. With `executePrimitiveBatch` and more than one operation, the
 * whole queue is ONE physical round; otherwise each operation is dispatched in order and the
 * round stops at the first failure. The adapter reaches the editor only through the `dispatch`
 * function it is handed, which is core/session/handle.cjs `dispatch` -- so every physical command
 * bumps the mutation generation, and the generation is the evidence the uncertainty classifier uses.
 */
async function dispatchQueue(handle, adapter, queue) {
  const dispatchFn = command => dispatch(handle, command);
  const list = [];

  if (queue.length > 1 && typeof adapter.executePrimitiveBatch === 'function') {
    // THE BATCH HOOK CONTRACT: one logical round = exactly ONE physical dispatch. It is enforced at
    // runtime, not trusted: a second call is refused BEFORE it reaches the editor (so a faulty hook
    // cannot mutate further), a call after the round is over is refused too, and zero calls with a
    // success report is a violation as well. `commands` stays the true physical count either way,
    // because the only calls counted are the ones that went through core dispatch.
    let calls = 0;
    let refused = 0;
    let open = true;
    const guardedDispatch = command => {
      if (!open) { refused += 1; throw new Error('batch dispatch capability expired: the round is over'); }
      if (calls >= 1) { refused += 1; throw new Error('batch hook contract: one physical dispatch per round'); }
      calls += 1;
      return dispatch(handle, command);
    };
    const generationBefore = currentGeneration(handle);
    let threw = null;
    let result = null;
    try {
      result = await adapter.executePrimitiveBatch(
        handle,
        queue.map(q => ({ operation: q.op, target: q.target })),
        { dispatch: guardedDispatch }
      );
    } catch (err) {
      threw = err;
    }
    open = false;
    const generationAfter = currentGeneration(handle);
    const reportedOk = !threw && result && result.ok === true;
    const violation = refused > 0 || (calls === 0 && reportedOk)
      ? Object.freeze({ contract: 'one physical dispatch per batch round', dispatchCalls: calls, refusedCalls: refused, reportedOk: !!reportedOk })
      : null;
    if (violation) {
      return {
        list: queue.map(q => ({ op: q.op, index: q.index, generationBefore, generationAfter, threw, dispatchResult: result })),
        batchRound: true,
        violation,
      };
    }
    for (const [i, q] of queue.entries()) {
      const per = result && Array.isArray(result.perOperation) ? result.perOperation[i] : result;
      list.push({ op: q.op, index: q.index, generationBefore, generationAfter, threw, dispatchResult: per || null });
    }
    return { list, batchRound: true };
  }

  for (const q of queue) {
    const generationBefore = currentGeneration(handle);
    let threw = null;
    let result = null;
    try {
      result = await adapter.executePrimitive(handle, q.op, { dispatch: dispatchFn, target: q.target });
    } catch (err) {
      threw = err;
    }
    const generationAfter = currentGeneration(handle);
    list.push({ op: q.op, index: q.index, generationBefore, generationAfter, threw, dispatchResult: result });
    if (threw || !result || result.ok !== true) break;
  }
  return { list, batchRound: false };
}

function failureAuthority(appliedOperations) {
  const entries = appliedOperations.entries();
  if (entries.some(e => e.status === OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN)) return AUTHORITY.DISPATCH_ONLY;
  if (entries.some(e => e.status === OPERATION_STATUS.APPLIED)) return AUTHORITY.LIVE_VERIFY;
  return AUTHORITY.PLAN_ONLY;
}

/** The lifecycle-facing form: `withSession(options, adapter, createExecutor(task, {strategy}))`. */
function createExecutor(task, { strategy = 'sequential', ...options } = {}) {
  return (handle, { appliedOperations, adapter }) =>
    executeTask({ handle, adapter, task, strategy, appliedOperations, options });
}

module.exports = { executeTask, createExecutor, STRATEGIES };
