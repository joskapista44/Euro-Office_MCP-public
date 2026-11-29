'use strict';

/**
 * GH #391: the opt-in refusal hints (write-tools.cjs check()'s `fieldHints` / `hintOnWrongType`)
 * live on the internal schema nodes, but the docx_execute_task inputSchema a client receives must
 * carry JSON Schema keywords only -- a strict client-side validator may reject an unknown keyword.
 * `hintOnWrongType` is a function (JSON drops it); `fieldHints` is non-enumerable for the same reason.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');

const STANDARD = new Set([
  '$schema', 'title', 'description', 'type', 'properties', 'required', 'additionalProperties', 'items',
  'enum', 'const', 'minimum', 'maximum', 'exclusiveMinimum', 'exclusiveMaximum', 'minLength', 'maxLength',
  'pattern', 'format', 'minItems', 'maxItems', 'uniqueItems', 'oneOf', 'anyOf', 'allOf', 'not', 'default', 'examples',
]);

function nonStandardKeys(node, underProperties, out) {
  if (Array.isArray(node)) { for (const x of node) nonStandardKeys(x, false, out); return out; }
  if (!node || typeof node !== 'object') return out;
  for (const k of Object.keys(node)) {
    if (!underProperties && !STANDARD.has(k)) out.push(k);
    nonStandardKeys(node[k], k === 'properties', out);
  }
  return out;
}

test('the exported docx_execute_task inputSchema carries JSON Schema keywords only', () => {
  const schema = JSON.parse(JSON.stringify(createDocxWriteTool({}).inputSchema));
  assert.deepEqual(nonStandardKeys(schema, false, []), []);
});

test('CONTROL: the walker does report a non-standard keyword', () => {
  const found = nonStandardKeys({ type: 'object', fieldHints: { style: 'x' }, properties: { style: { type: 'string' } } }, false, []);
  assert.ok(found.includes('fieldHints'), JSON.stringify(found));
});
