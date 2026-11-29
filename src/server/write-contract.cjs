'use strict';

// R3b U1: the format-neutral WRITE contract primitives shared by xlsx_execute_task and docx_execute_task
// (schema-subset validator, PRE_DISPATCH refusal, the recursive credential / requester / route walk, task
// limits and the canonical executor task). Moved verbatim from write-tools.cjs; no behaviour change.
const { CREDENTIAL_FIELDS, REQUESTER_FIELDS } = require('./read-contract.cjs');
const { validatePlan } = require('../core/execution/plan.cjs');

const MAX_STEPS = 50; // the M11.4a.1 release bound (the core plan ceiling is 1000)

const ID = Object.freeze({ type: 'string', pattern: '^[A-Za-z0-9_.-]{1,64}$' });

// JS `\s` (with 'u') spelled out: llama.cpp copies a [...] class into its grammar verbatim, and its grammar parser
// knows no \s escape ("failed to parse grammar"). The C0 whitespace (\t \n \v \f \r) is already inside every
// \u0000-\u001f range these classes carry, so only the rest of the set is listed.
const WS_NON_C0 = ' \\u00a0\\u1680\\u2000-\\u200a\\u2028\\u2029\\u202f\\u205f\\u3000\\ufeff';
// an absolute http(s) URL or a mailto: address, no whitespace or C0 control -- shared with docx-write-tools.cjs LINK_URL
const LINK_URL_PATTERN = `^(https?://[^${WS_NON_C0}/?#\\u0000-\\u001f]+[^${WS_NON_C0}\\u0000-\\u001f]*|mailto:[^${WS_NON_C0}\\u0000-\\u001f]+)$`;

// ---- a minimal validator for the schema subset above ----

const typeOf = v => (Array.isArray(v) ? 'array' : v === null ? 'null' : typeof v);
const isType = (v, t) => (t === 'integer' ? Number.isInteger(v) : t === 'number' ? typeof v === 'number' && Number.isFinite(v) : typeOf(v) === t);

/** -> null | { code, path, reason }. */
function check(schema, v, path) {
  if (schema.anyOf) return schema.anyOf.some(s => check(s, v, path) === null) ? null : { code: 'REFUSED_SHAPE', path, reason: `${path}: unsupported value` };
  if ('const' in schema) return v === schema.const ? null : { code: 'REFUSED_SHAPE', path, reason: `${path} must be ${schema.const}` };
  if (schema.enum) return schema.enum.includes(v) ? null : { code: 'REFUSED_SHAPE', path, reason: `${path} must be one of ${schema.enum.join(', ')}` };
  if (!isType(v, schema.type)) {
    // GH #391: an OPT-IN hint for a specific, named wrong-shape guess (e.g. an array where a field
    // takes exactly one value) -- a no-op for every schema node that does not set it, format-neutral.
    const hint = schema.hintOnWrongType && schema.hintOnWrongType(v);
    return { code: 'REFUSED_SHAPE', path, reason: `${path} must be ${schema.type === 'number' ? 'a finite number' : `a ${schema.type}`}${hint ? ` -- ${hint}` : ''}` };
  }
  if (schema.type === 'string') {
    if (v.length < (schema.minLength || 0) || (schema.maxLength && v.length > schema.maxLength)) return { code: 'REFUSED_SHAPE', path, reason: `${path} length out of range` };
    if (schema.pattern && !new RegExp(schema.pattern, 'u').test(v)) return { code: 'REFUSED_SHAPE', path, reason: `${path} is outside the supported shape` };
  }
  if ((schema.type === 'integer' || schema.type === 'number') && ((schema.minimum !== undefined && v < schema.minimum) || (schema.maximum !== undefined && v > schema.maximum))) {
    return { code: 'REFUSED_SHAPE', path, reason: `${path} out of range` };
  }
  if (schema.type === 'array') {
    if (v.length < (schema.minItems || 0) || (schema.maxItems && v.length > schema.maxItems)) return { code: 'REFUSED_SHAPE', path, reason: `${path} has ${v.length} items` };
    for (const [i, item] of v.entries()) { const bad = check(schema.items, item, `${path}[${i}]`); if (bad) return bad; }
  }
  if (schema.type === 'object') {
    const extra = Object.keys(v).find(k => !Object.prototype.hasOwnProperty.call(schema.properties, k));
    if (extra !== undefined) {
      // GH #391: an OPT-IN hint for a specific, named unknown field a caller is likely to guess at
      // (e.g. a field that exists, but on a DIFFERENT, related intent) -- a no-op unless a schema
      // node explicitly sets it, format-neutral.
      const hint = schema.fieldHints && schema.fieldHints[extra];
      return { code: 'UNKNOWN_FIELD', path: `${path}.${extra}`, reason: `unknown field ${path}.${extra}${hint ? ` -- ${hint}` : ''}` };
    }
    const missing = (schema.required || []).find(k => v[k] === undefined);
    if (missing) return { code: 'REFUSED_SHAPE', path: `${path}.${missing}`, reason: `${path}.${missing} is required` };
    for (const [k, s] of Object.entries(schema.properties)) {
      if (v[k] === undefined) continue;
      const bad = check(s, v[k], `${path}.${k}`);
      if (bad) return bad;
    }
  }
  return null;
}

const refuse = (code, reason, extra = {}) => Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code, reason, dispatched: false, wholeTask: true, ...extra });

// identity / route override names refused at ANY depth (normalized: lower case, no '_' / '-' / space)
const ROUTE_FIELDS = new Set(['brokerurl', 'broker', 'brokerendpoint', 'url', 'baseurl', 'endpoint', 'ncurl', 'nextcloudurl',
  'nextcloud', 'ncidentity', 'ncinstance', 'instance', 'host', 'server']);
const normName = k => String(k).toLowerCase().replace(/[_\-\s]/g, '');

/** The recursive security walk: every object key at every depth (arrays included). */
function checkNamesDeep(value, path) {
  if (Array.isArray(value)) {
    for (const [i, item] of value.entries()) { const r = checkNamesDeep(item, `${path}[${i}]`); if (r) return r; }
    return null;
  }
  if (!value || typeof value !== 'object') return null;
  for (const k of Object.keys(value)) {
    const n = normName(k);
    if (CREDENTIAL_FIELDS.has(n)) return refuse('CREDENTIAL_FIELD', `credential-like field refused: ${path}.${k}`, { path: `${path}.${k}` });
    if (REQUESTER_FIELDS.has(n)) return refuse('REQUESTER_OVERRIDE', `requester/identity override refused: ${path}.${k} (the requester is the caller's own token)`, { path: `${path}.${k}` });
    if (ROUTE_FIELDS.has(n)) return refuse('ROUTE_OVERRIDE', `broker / Nextcloud route override refused: ${path}.${k}`, { path: `${path}.${k}` });
    const r = checkNamesDeep(value[k], `${path}.${k}`);
    if (r) return r;
  }
  return null;
}

const TASK_SCHEMA_KEYS = Object.freeze(['id', 'steps', 'verifyStoredContent']);
const FILE_ID = /^[0-9]{1,15}$/;

/** The canonical executor task, verbatim (a deep copy, frozen): no second task language. */
function toExecutorTask(task) {
  const copy = JSON.parse(JSON.stringify({ ...(task.id !== undefined ? { id: task.id } : {}), steps: task.steps, ...(task.verifyStoredContent !== undefined ? { verifyStoredContent: task.verifyStoredContent } : {}) }));
  const freeze = o => { if (o && typeof o === 'object') { Object.values(o).forEach(freeze); Object.freeze(o); } return o; };
  return freeze(copy);
}

// ---- R3b U7: the request-validation stages both WRITE tools run verbatim ----
// Each stage returns null (passed) or the PRE_DISPATCH refusal and reads the request exactly as the inline code it
// replaced did (the same properties, in the same order); the tools still call them in their own order and keep
// every format-specific stage (intent catalogues, step schemas and constraints, composition rules) themselves.

/**
 * checkWriteEnvelope(args, { verifyStoredContentFirst }) -> { refusal } | { task }: the argument object, the
 * credential / requester / route walk, the top-level fields, fileId, the task object and its fields, task.id,
 * task.verifyStoredContent and the steps list. The DOCX tool checks verifyStoredContent before task.id, the XLSX
 * tool after it -- kept as it was, so a request breaking both rules is refused for the same one as before.
 */
function checkWriteEnvelope(args, { verifyStoredContentFirst = false } = {}) {
  if (!args || typeof args !== 'object' || Array.isArray(args)) return { refusal: refuse('INVALID_ARGS', 'arguments must be an object') };
  const names = checkNamesDeep(args, 'args');
  if (names) return { refusal: names };
  const extra = Object.keys(args).find(k => !['fileId', 'task'].includes(k));
  if (extra !== undefined) return { refusal: refuse('UNKNOWN_FIELD', `unknown field: ${extra}`, { path: `args.${extra}` }) };
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return { refusal: refuse('INVALID_ARGS', 'fileId must be a numeric string') };
  const task = args.task;
  if (!task || typeof task !== 'object' || Array.isArray(task)) return { refusal: refuse('MALFORMED_TASK', 'task must be an object { id?, steps }') };
  const taskExtra = Object.keys(task).find(k => !TASK_SCHEMA_KEYS.includes(k));
  if (taskExtra !== undefined) return { refusal: refuse('UNKNOWN_FIELD', `unknown task field: ${taskExtra}`, { path: `args.task.${taskExtra}` }) };
  const idRefusal = () => (task.id !== undefined && check(ID, task.id, 'args.task.id') ? refuse('MALFORMED_TASK', 'task.id must match ^[A-Za-z0-9_.-]{1,64}$') : null);
  const verifyRefusal = () => (task.verifyStoredContent !== undefined && typeof task.verifyStoredContent !== 'boolean' ? refuse('MALFORMED_TASK', 'task.verifyStoredContent must be a boolean') : null);
  const fieldRefusal = verifyStoredContentFirst ? verifyRefusal() || idRefusal() : idRefusal() || verifyRefusal();
  if (fieldRefusal) return { refusal: fieldRefusal };
  if (!Array.isArray(task.steps)) return { refusal: refuse('MALFORMED_TASK', 'task.steps must be an array') };
  if (task.steps.length === 0) return { refusal: refuse('EMPTY_TASK', 'task.steps is empty') };
  if (task.steps.length > MAX_STEPS) return { refusal: refuse('LIMIT', `task has ${task.steps.length} steps, over the ${MAX_STEPS} release bound`) };
  return { task };
}

/** One step must be a plain object. */
const stepObjectRefusal = (s, i) => (!s || typeof s !== 'object' || Array.isArray(s) ? refuse('MALFORMED_TASK', `step ${i} is not an object`, { stepIndex: i }) : null);

/** The step against its own schema (the subset validator above). */
function stepSchemaRefusal(schema, s, i) {
  const bad = check(schema, s, `args.task.steps[${i}]`);
  return bad ? refuse(bad.code, `step ${i}: ${s.intent} -- ${bad.reason}`, { stepIndex: i, intent: s.intent, path: bad.path }) : null;
}

/** A step's own shape constraint answer (`why`: null | the reason). */
const stepShapeRefusal = (s, i, why) => (why ? refuse('REFUSED_SHAPE', `step ${i}: ${s.intent} -- ${why}`, { stepIndex: i, intent: s.intent }) : null);

/** The adapter planner's answer for the step ALONE: its per-value refusals are shape refusals. */
const stepPlanRefusal = (s, i, alone) => (!alone || !alone.ok ? refuse('REFUSED_SHAPE', `step ${i}: ${s.intent} -- ${(alone && alone.detail) || 'the planner refused the step'}`, { stepIndex: i, intent: s.intent }) : null);

/** The adapter planner's answer for the whole task, then the core plan validity of its operations. */
function taskPlanRefusal(planned) {
  if (!planned || !planned.ok) return refuse('REFUSED_COMPOSITION', (planned && planned.detail) || 'the planner refused the task', planned && planned.index !== undefined ? { stepIndex: planned.index } : {});
  const validity = validatePlan(planned.operations);
  if (!validity.ok) return refuse('REFUSED_COMPOSITION', `plan invalid: ${validity.problems.join('; ')}`);
  return null;
}

module.exports = {
  MAX_STEPS, ID, WS_NON_C0, LINK_URL_PATTERN, typeOf, isType, check, refuse, ROUTE_FIELDS, normName, checkNamesDeep,
  TASK_SCHEMA_KEYS, FILE_ID, toExecutorTask,
  checkWriteEnvelope, stepObjectRefusal, stepSchemaRefusal, stepShapeRefusal, stepPlanRefusal, taskPlanRefusal,
};
