'use strict';
// Final audit (PR #511): releaseIdentity()'s acceptance rule had no behavioural test -- the audit's negative control
// that accepts any non-empty SOURCE_COMMIT as RELEASED was caught only by a source-text guard. The rule, as built
// (src/server/identity.cjs): RELEASED only for this PRODUCT and a 40-hex SOURCE_COMMIT; ARTIFACT_SHA256 only when
// artifact.json carries a 64-hex sha; anything else reports UNRELEASED / NOT_RECORDED, never a guessed identity.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { releaseIdentity, PRODUCT } = require('../../src/server/identity.cjs');

const SHA = 'a'.repeat(40); const SHA256 = 'b'.repeat(64);
const made = [];
test.after(() => { for (const d of made) fs.rmSync(d, { recursive: true, force: true }); });
function root(release, artifact) {
  const d = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-identity-')); made.push(d);
  if (release !== undefined) fs.writeFileSync(path.join(d, 'release.json'), typeof release === 'string' ? release : JSON.stringify(release));
  if (artifact !== undefined) fs.writeFileSync(path.join(d, 'artifact.json'), JSON.stringify(artifact));
  return d;
}

test('releaseIdentity: a release.json of this product with a 40-hex SOURCE_COMMIT is RELEASED, with its version and the artifact sha', () => {
  const id = releaseIdentity(root({ PRODUCT, SOURCE_COMMIT: SHA, ARTIFACT_VERSION: '1.2.0-aaaaaaaaaaaa' }, { ARTIFACT_SHA256: SHA256 }));
  assert.deepEqual(id, { PRODUCT, RELEASED: true, SOURCE_COMMIT: SHA, ARTIFACT_VERSION: '1.2.0-aaaaaaaaaaaa', ARTIFACT_SHA256: SHA256 });
});

test('releaseIdentity: a SOURCE_COMMIT that is not exactly 40 lower-case hex digits is never RELEASED', () => {
  for (const bad of ['UNRELEASED', 'abc', 'g'.repeat(40), 'A'.repeat(40), 'a'.repeat(39), 'a'.repeat(41), `${SHA}\n`, '', null, 42]) {
    const id = releaseIdentity(root({ PRODUCT, SOURCE_COMMIT: bad, ARTIFACT_VERSION: '1.2.0-x' }, { ARTIFACT_SHA256: SHA256 }));
    assert.deepEqual(id, { PRODUCT, RELEASED: false, SOURCE_COMMIT: 'UNRELEASED', ARTIFACT_VERSION: 'UNRELEASED', ARTIFACT_SHA256: 'NOT_RECORDED' }, JSON.stringify(bad));
  }
});

test('releaseIdentity: another product, a missing or malformed release.json, and a bad artifact sha are reported, not guessed', () => {
  const unreleased = { PRODUCT, RELEASED: false, SOURCE_COMMIT: 'UNRELEASED', ARTIFACT_VERSION: 'UNRELEASED', ARTIFACT_SHA256: 'NOT_RECORDED' };
  assert.deepEqual(releaseIdentity(root({ PRODUCT: 'Other_Product', SOURCE_COMMIT: SHA })), unreleased);
  assert.deepEqual(releaseIdentity(root()), unreleased);
  assert.deepEqual(releaseIdentity(root('{not json')), unreleased);
  const noSha = releaseIdentity(root({ PRODUCT, SOURCE_COMMIT: SHA, ARTIFACT_VERSION: 'v' }, { ARTIFACT_SHA256: 'short' }));
  assert.equal(noSha.RELEASED, true); assert.equal(noSha.ARTIFACT_SHA256, 'NOT_RECORDED');
  const noVersion = releaseIdentity(root({ PRODUCT, SOURCE_COMMIT: SHA, ARTIFACT_VERSION: 7 }));
  assert.equal(noVersion.ARTIFACT_VERSION, 'UNRELEASED');
});
