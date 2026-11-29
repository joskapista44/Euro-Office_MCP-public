'use strict';

/**
 * R2: the shared READ request contract of `xlsx_read` / `docx_read` -- everything a READ call is checked against BEFORE a
 * driver exists, identical for both formats. Moved VERBATIM from read-tools.cjs (the validation stages, their order and
 * every refusal code/reason are unchanged); the per-format parts live in xlsx-read-contract.cjs / docx-read-contract.cjs:
 * the operation catalogue of that format and its own extra argument checks (only XLSX has any: range/cell bounds).
 *
 * The catalogue object `OPERATIONS` keeps its shape ({ xlsx, docx }, frozen) but each format's half is loaded on first
 * access, so a profile that only reads XLSX never loads the DOCX catalogue (and the other way round).
 */

const STATUS = Object.freeze({ ACCEPTED: 'ACCEPTED', PARTIAL: 'PARTIAL', NOT_MEASURED: 'NOT_MEASURED', INTERNAL: 'INTERNAL' });

const FLAG = Object.freeze({ type: 'boolean' });

const CONTRACTS = Object.freeze({ xlsx: () => require('./xlsx-read-contract.cjs'), docx: () => require('./docx-read-contract.cjs') });
const contractOf = format => (Object.prototype.hasOwnProperty.call(CONTRACTS, format) ? CONTRACTS[format]() : null);

/**
 * The operation catalogue. `args`: the operation's own arguments (required unless listed in `optional`).
 * Evidence is the accepted acceptance record of the field set the projection returns (docs/ references).
 */
const OPERATIONS = Object.freeze({
  get xlsx() { return contractOf('xlsx').OPERATIONS; },
  get docx() { return contractOf('docx').OPERATIONS; },
});

const XLSX_WRITE_CANDIDATES = () => require('./tools.cjs').xlsxRoutedIntents();
const DOCX_WRITE_INTENTS = () => { const docxIntents = require('../adapters/docx/intents.cjs'); return Array.isArray(docxIntents.INTENTS) ? docxIntents.INTENTS.map(r => r.intent) : Object.keys(docxIntents.INTENTS); };
/** The routed WRITE intents of both formats (the 76 of the M11.0 inventory): never a READ operation. */
const writeIntents = () => new Set([...XLSX_WRITE_CANDIDATES(), ...DOCX_WRITE_INTENTS()]);

// Field names refused by NAME (normalized: lower case, no '_' / '-'), before the unknown-field check.
const CREDENTIAL_FIELDS = new Set(['user', 'username', 'password', 'pass', 'passwd', 'pwd', 'secret', 'token', 'bearer', 'auth',
  'authorization', 'credential', 'credentials', 'keyname', 'key', 'vault', 'vaultkey', 'apppassword', 'ncuser', 'ncpassword',
  'basic', 'basicauth', 'apikey', 'cookie', 'session']);
const REQUESTER_FIELDS = new Set(['requester', 'requesterid', 'requesteruid', 'uid', 'userid', 'ncuid', 'as', 'asuser', 'onbehalfof',
  'impersonate', 'actor', 'principal', 'agent', 'agentid', 'owner', 'fileowner', 'identity', 'runas']);
const normName = k => String(k).toLowerCase().replace(/[_\-\s]/g, '');

const FILE_ID = /^[0-9]{1,15}$/;
const COMMON = ['fileId', 'operation'];

const refuse = (code, reason) => Object.freeze({ ok: false, stage: 'PRE_DISPATCH', code, reason, dispatched: false });

// The validation stages: each returns a refusal or null (pass). The order is the contract: identity-bearing names first
// (so a credential is never reported as a mere unknown field), then target, operation class, the operation's own fields.
function checkNames(args) {
  for (const k of Object.keys(args)) {
    if (CREDENTIAL_FIELDS.has(normName(k))) return refuse('CREDENTIAL_FIELD', `credential-like field refused: ${k}`);
    if (REQUESTER_FIELDS.has(normName(k))) return refuse('REQUESTER_OVERRIDE', `requester/identity override refused: ${k} (the requester is the caller's own token)`);
  }
  return null;
}

function checkTarget({ fileId, operation }) {
  if (typeof fileId !== 'string' || !FILE_ID.test(fileId)) return refuse('INVALID_ARGS', 'fileId must be a numeric string');
  if (typeof operation !== 'string' || operation === '') return refuse('INVALID_ARGS', 'operation must be a non-empty string');
  return null;
}

function checkOperation(ops, operation) {
  const op = Object.prototype.hasOwnProperty.call(ops, operation) ? ops[operation] : null;
  if (op && op.status === STATUS.ACCEPTED) return null;
  if (op) return refuse(`REFUSED_${op.status}`, `${operation} is ${op.status} (${op.evidence})`);
  if (writeIntents().has(operation)) return refuse('REFUSED_WRITE', `write intent refused by a READ tool: ${operation}`);
  return refuse('REFUSED_UNKNOWN', `unknown read operation: ${operation}`);
}

const inLength = (v, spec) => v.length >= (spec.minLength || 1) && v.length <= (spec.maxLength || 64);
const validString = (v, spec) => typeof v === 'string' && inLength(v, spec) && !/[\u0000-\u001f]/.test(v);
const arrayOk = (v, spec) => Array.isArray(v) && v.length >= (spec.minItems || 1) && v.length <= (spec.maxItems || 1) && v.every(x => validString(x, spec.items)) && new Set(v).size === v.length;
const typeOk = (v, spec) => (spec.type === 'boolean' ? typeof v === 'boolean' : (spec.type === 'array' ? arrayOk(v, spec) : validString(v, spec)));

function checkFields(op, operation, args) {
  const allowed = new Set([...COMMON, ...Object.keys(op.args)]);
  const extra = Object.keys(args).find(k => !allowed.has(k));
  if (extra) return refuse('UNKNOWN_FIELD', `unknown field for ${operation}: ${extra}`);
  const missing = Object.keys(op.args).find(k => args[k] === undefined && !(op.optional || []).includes(k));
  if (missing) return refuse('INVALID_ARGS', `${operation} requires ${missing}`);
  const bad = Object.entries(op.args).find(([k, spec]) => args[k] !== undefined && !typeOk(args[k], spec));
  return bad ? refuse('INVALID_ARGS', `${bad[0]} must be a valid ${bad[1].type}`) : null;
}


/**
 * validateReadRequest(format, args) -> { ok:true, fileId, operation, args } | refusal (never throws).
 * Refusal codes: INVALID_ARGS | CREDENTIAL_FIELD | REQUESTER_OVERRIDE | UNKNOWN_FIELD | REFUSED_PARTIAL |
 * REFUSED_NOT_MEASURED | REFUSED_INTERNAL | REFUSED_WRITE | REFUSED_UNKNOWN | LIMIT.
 */
function validateReadRequest(format, args) {
  const ops = OPERATIONS[format];
  if (!ops) return refuse('INVALID_ARGS', `unknown format: ${String(format)}`);
  if (!args || typeof args !== 'object' || Array.isArray(args)) return refuse('INVALID_ARGS', 'arguments must be an object');
  const op = ops[args.operation];
  // R2: the format's own argument checks (XLSX: checkRange, checkEffectiveFillBound, checkCell -- in this order) run
  // after the shared ones, exactly where they ran before; DOCX has none (no DOCX operation takes a range or a cell).
  const stages = [() => checkNames(args), () => checkTarget(args), () => checkOperation(ops, args.operation),
    () => checkFields(op, args.operation, args), ...(contractOf(format) ? contractOf(format).argStages(args) : [])];
  for (const stage of stages) { const refusal = stage(); if (refusal) return refusal; }
  const out = Object.fromEntries(Object.keys(op.args).filter(k => args[k] !== undefined).map(k => [k, args[k]]));
  if (out.range !== undefined) out.range = out.range.replace(/\$/g, '').toUpperCase();
  if (out.cell !== undefined) out.cell = out.cell.replace(/\$/g, '').toUpperCase();
  return { ok: true, fileId: args.fileId, operation: args.operation, args: Object.freeze(out) };
}

const opsOf = (format, status) => Object.entries(OPERATIONS[format]).filter(([, o]) => o.status === status).map(([k]) => k);

/** The MCP inputSchema: only ACCEPTED operations are offered; additionalProperties false. */
function inputSchema(format) {
  const accepted = opsOf(format, STATUS.ACCEPTED);
  const props = { fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of the target file' },
    operation: { type: 'string', enum: accepted, description: 'the read operation (accepted read operations only)' } };
  for (const op of accepted) for (const [k, spec] of Object.entries(OPERATIONS[format][op].args)) props[k] = spec;
  return { type: 'object', properties: props, required: ['fileId', 'operation'], additionalProperties: false };
}

const readFailed = reason => ({ ok: false, stage: 'READ', code: 'READ_FAILED', reason, dispatched: false });

module.exports = { STATUS, FLAG, OPERATIONS, refuse, readFailed, FILE_ID, CREDENTIAL_FIELDS, REQUESTER_FIELDS, writeIntents, validateReadRequest, opsOf, inputSchema };
