'use strict';

// R3b U6: the format-neutral stored-content receipt envelope.
// This module deliberately owns no driver, key rotation, admission, READ or diff logic.
// Those operations remain in the format-specific verifier until the full golden is accepted.
function storedVerifyEnvelope(r) {
  const preservationScope = (r.preservation && r.preservation.scope) || null;
  const inheritedNotProven = (r.preservation && r.preservation.notProven) || [];
  const unresolved = (status, failureReason, overheadMs, extraNotProven = []) =>
    ({ status, scope: 'requested-post-state', preservationScope, notProven: [...inheritedNotProven, ...extraNotProven], overheadMs, failureReason });
  const resolved = (status, overheadMs, skipped, diffs = []) => ({
    status, scope: 'requested-post-state', preservationScope,
    notProven: [...inheritedNotProven, ...skipped, ...diffs.map(x => `stored-poststate-mismatch:${x}`)],
    overheadMs, failureReason: null,
  });
  return { unresolved, resolved };
}

/**
 * The format-neutral, post-WRITE READ lease lifecycle.
 * The caller owns key rotation, expected-state derivation, read/diff semantics and receipt.
 * Keep the ordering exactly: enter -> create -> track -> open -> read -> close -> release.
 * A failed open does not call close. A failed close is swallowed; errors in all other
 * stages propagate after the lease is released.
 *
 * Returns { opened: false, at } on a refused lease or an unsuccessful open, where `at` is the caller's
 * own clock (`now`) read at the SAME point the inline verifiers read it before this extraction: for a
 * refused lease right after tryEnter, for an unsuccessful open BEFORE the lease is released.
 * Otherwise { opened: true, value } from the format-specific read callback.
 */
async function withStoredVerifyRead({ format, fileId, configSource, createDriver, loadPlaywright, gate, now = Date.now, timeoutMs, commandTimeoutMs, read }) {
  const lease = gate.tryEnter();
  if (!lease) return { opened: false, at: now() };
  try {
    const driver = createDriver(format, { configSource, loadPlaywright, timeoutMs, commandTimeoutMs });
    lease.track(driver);
    const opened = (await driver.open({ fileId, operation: 'READ' })) || {};
    if (!opened.ok) return { opened: false, at: now() };
    try {
      return { opened: true, value: await read(driver) };
    } finally {
      await driver.close().catch(() => {});
    }
  } finally {
    lease.release();
  }
}
module.exports = { storedVerifyEnvelope, withStoredVerifyRead };
