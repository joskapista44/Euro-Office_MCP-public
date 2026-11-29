'use strict';
// GH #513 (KNOWN-2): a WRITE whose editor open fails (OPEN_FAILED) with task.verifyStoredContent:true must return the
// same structured OPEN_FAILED receipt as without the flag, with storedContent NOT_APPLICABLE -- never a TypeError.
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const H = require('../fakes/stored-verify-lifecycle.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
let rows = null;
const get = async (format, id) => {
  rows = rows || await H.product(ROOT);
  return rows.find(r => r.format === format && r.id === id);
};

for (const format of ['xlsx', 'docx']) {
  test(`GH #513: ${format} OPEN_FAILED + verifyStoredContent:true -> structured receipt, no throw`, async () => {
    const withVerify = await get(format, 'write-open-failed-with-verify');
    assert.equal(withVerify.threw, null, `threw: ${withVerify.threw}`);
    const res = withVerify.result;
    assert.ok(res && typeof res === 'object', 'a receipt object is returned');
    assert.equal(res.ok, false);
    assert.equal(res.code, 'OPEN_FAILED');
    assert.ok(res.persistence && res.persistence.storedContent, 'persistence.storedContent is present');
    assert.equal(res.persistence.storedContent.status, 'NOT_APPLICABLE');
    assert.equal(withVerify.saves, 0);
  });
}
