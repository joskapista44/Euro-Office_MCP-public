'use strict';

// R3b U1: format-neutral WRITE session/key-rotation primitives. Moved without changing behavior.
const { sessionKey } = require('./session-registry.cjs');
const { decideReuse } = require('./session-reuse-rule.cjs');

/**
 * GH #76 MODEL 1: the bounded wait for a document-key rotation away from the writer's own key, using
 * the PRODUCT'S OWN config source. The release gate (test/live/stored-content-gate.cjs) uses a separate
 * HTTP transport against the broker for the SAME rule -- two transports, one rule (design section 8,
 * decision 1), not two implementations of the rule itself.
 */
async function awaitKeyRotation(configSource, fileId, preKey, { timeoutMs = 15000, pollMs = 500, now = Date.now, wait = ms => new Promise(res => setTimeout(res, ms)) } = {}) {
  const t0 = now();
  for (;;) {
    let key = null;
    try {
      const cfg = await configSource.getEditorConfig({ fileId, operation: 'WRITE' });
      key = cfg && cfg.document ? cfg.document.key : null;
    } catch { key = null; }
    if (key && preKey && key !== preKey) return { rotated: true, ms: now() - t0 };
    if (now() - t0 >= timeoutMs) return { rotated: false, timedOut: true, ms: now() - t0 };
    await wait(pollMs);
  }
}

/**
 * The WRITE open mode (M11.4a.2): the shared session lifecycle opens a driver with { url, user, pass, fileId } and no
 * operation; the product WRITE path names it explicitly -- the broker is asked for requestedMode WRITE. Every other
 * driver method is the canonical driver's own (bound); the shared driver's default semantics are not changed.
 */
function productWriteDriver(driver) {
  return new Proxy(driver, {
    get(target, prop) {
      if (prop === 'open') return args => target.open({ fileId: args && args.fileId, operation: 'WRITE' });
      const v = target[prop];
      return typeof v === 'function' ? v.bind(target) : v;
    },
  });
}

/**
 * GH #100 U4b: the warm-session options of ONE write call, or null (then the call is exactly the pre-reuse one: no options.reuse, no config fetch).
 * `reuse` = { registry, principal, configSignature } from the product wiring (one process-wide registry). The key is (file, principal, config
 * signature); the fresh document key comes from the SAME config source the open uses, in the same WRITE mode. A registry `take` re-points the gate
 * lease at the session that is now active, so a shutdown during the call closes the right browser.
 */
function warmSessionOptions(reuse, configSource, fileId, lease) {
  if (!reuse || !reuse.registry || reuse.registry.enabled !== true) return null;
  if (!configSource || typeof configSource.getEditorConfig !== 'function') return null;
  const id = String(fileId);
  const key = sessionKey({ fileId: id, principal: reuse.principal, configSignature: reuse.configSignature });
  if (!key) return null;
  const { registry } = reuse;
  return {
    key,
    decide: decideReuse,
    registry: {
      enabled: true,
      hold: (k, driver, opts) => registry.hold(k, driver, opts),
      take: async k => { const taken = await registry.take(k); if (taken) lease.track(taken.driver); return taken; },
    },
    fetchFreshKey: async () => {
      const config = await configSource.getEditorConfig({ fileId: id, operation: 'WRITE' });
      const k = config && config.document ? config.document.key : null;
      return typeof k === 'string' && k !== '' ? k : null;
    },
  };
}

module.exports = { productWriteDriver, warmSessionOptions, awaitKeyRotation };
