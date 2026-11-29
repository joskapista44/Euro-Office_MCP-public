'use strict';

// R3b U7: the format-neutral step-intent classification shared by xlsx_execute_task and docx_execute_task.
// Both tools classify in the same order: a malformed intent, the tool's own release allowlist, the tool's own
// ordered refusal stages (format-specific codes, catalogues and texts), the READ-operation refusal, the unknown
// intent. Every stage is consulted only when it is reached, so a catalogue a stage needs is still loaded lazily
// (the XLSX tool reads the DOCX catalogue only on its cross-format refusal). No format adapter is loaded here.
const { refuse } = require('./write-contract.cjs');
const { OPERATIONS: READ_OPERATIONS } = require('./read-contract.cjs'); // the object read-tools.cjs re-exports

const readOperations = () => new Set([...Object.keys(READ_OPERATIONS.xlsx), ...Object.keys(READ_OPERATIONS.docx)]);

/**
 * classifyIntent(intent, index, { allowlist, stages, unknownHint }) -> null (allowlisted) | the PRE_DISPATCH refusal.
 * stages: [{ code, has(intent) -> boolean, reason(intent, index) -> string }], tried in order after the allowlist.
 * unknownHint(intent) -> a truthy suffix for the unknown-intent reason, or a falsy value for none.
 */
function classifyIntent(intent, index, { allowlist, stages, unknownHint = null }) {
  const at = { stepIndex: index, intent };
  if (typeof intent !== 'string' || intent === '') return refuse('MALFORMED_TASK', `step ${index}: intent must be a non-empty string`, { stepIndex: index });
  if (allowlist.includes(intent)) return null;
  for (const stage of stages) if (stage.has(intent)) return refuse(stage.code, stage.reason(intent, index), at);
  if (readOperations().has(intent)) return refuse('REFUSED_READ_OPERATION', `step ${index}: ${intent} is a READ operation (use the READ tool)`, at);
  const hint = unknownHint ? unknownHint(intent) : null;
  return refuse('REFUSED_UNKNOWN_INTENT', `step ${index}: unknown intent ${intent}${hint ? ` -- ${hint}` : ''}`, at);
}

module.exports = { classifyIntent };
