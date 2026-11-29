'use strict';

// GH #480 U4b kor6: accept_change / reject_change go through the REGISTERED docx_execute_task's own
// request validation (validateDocxWriteRequest). Its schema checker supports `anyOf`, not `oneOf`
// (docx-write-tools.cjs PAGE_SETUP_SIZE comment) -- a `oneOf` selector made EVERY call fail with
// "selector must be a undefined", the identifier form included (LIVE, production DS, release-
// acceptance harness). This pins both selector forms on the published request path.

const test = require('node:test');
const assert = require('node:assert/strict');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const req = (intent, selector) => ({ fileId: '123', task: { id: 't', steps: [{ intent, selector }] } });

for (const intent of ['accept_change', 'reject_change']) {
  test(`${intent}: { identifier } is accepted by the request validation`, () => {
    const v = validateDocxWriteRequest(req(intent, { identifier: 'a8ad9e95e48b2d28' }));
    assert.equal(v.ok, true, JSON.stringify(v));
  });
  test(`${intent}: { stableKey } is accepted by the request validation`, () => {
    const v = validateDocxWriteRequest(req(intent, { stableKey: '62fe0a8d24f1e74c' }));
    assert.equal(v.ok, true, JSON.stringify(v));
  });
  test(`${intent}: both keys, neither key, or an unknown key are refused`, () => {
    for (const selector of [{ identifier: 'a', stableKey: 'b' }, {}, { other: 'x' }]) {
      const v = validateDocxWriteRequest(req(intent, selector));
      assert.notEqual(v.ok, true, JSON.stringify(selector));
    }
  });
}
