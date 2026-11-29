#!/usr/bin/env node
'use strict';

/**
 * R3b U7: replays WRITE validation / intent-classification cases through ONE tree, so the SAME cases can be recorded
 * on the accepted R3b U6 tree and replayed on a later one (test/fixtures/r3b-u7-intent-validation-golden.json).
 *
 *   node test/fakes/write-validation-replay.cjs <tree-root> <fixture.json> [--shrink]
 *
 * prints one JSON line per case of the fixture (in order; with --shrink only the shrink cases, otherwise the rest):
 *   res    -- the verdict, JSON-serialized (key order kept), or the thrown error
 *   trace  -- { n, sha } of the validator's OWN reads of the request: a deep Proxy logs get / has / ownKeys /
 *             getOwnPropertyDescriptor with the path, paused inside the adapter planner, one PLAN#n marker per
 *             planner call -- the observable order of the validation stages
 *   plans  -- every adapter planner call in order (format, sha of its JSON input, ok / detail / index / #operations);
 *             plansDigest -- { n, sha } of that list (the golden keeps the full list only up to four calls: the
 *             routed-intent catalogue of tools.cjs is itself derived by planner probes)
 *   plainEqual -- the verdict without the Proxy equals `res` (the Proxy is transparent)
 * A case may script one planner answer (`fault: { at, ret }`: an adapter-refused plan, a plan validatePlan rejects, a
 * malformed answer, 'undefined' or 'throw'); --shrink injects the SAME reduced release allowlists (every third
 * intent removed) before the tools load, which makes the NOT_ALLOWLISTED stage observable.
 * Runs in its own process: it patches the adapters' planOperations.
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');

const ROOT = path.resolve(process.argv[2]);
const SHRINK = process.argv.includes('--shrink');
const R = p => require(path.join(ROOT, p));
if (SHRINK) {
  for (const [rel, key] of [['src/server/xlsx-write-allowlist.cjs', 'XLSX_WRITE_ALLOWLIST'], ['src/server/docx-write-allowlist.cjs', 'DOCX_WRITE_ALLOWLIST']]) {
    const file = require.resolve(path.join(ROOT, rel)); const real = require(file);
    require.cache[file].exports = { ...real, [key]: Object.freeze(real[key].filter((_, i) => i % 3 !== 1)) };
  }
}
const W = R('src/server/write-tools.cjs');
const XC = R('src/server/xlsx-write-contract.cjs');
const D = R('src/server/docx-write-tools.cjs');
const { xlsxAdapter } = R('src/adapters/xlsx/adapter.cjs');
const { docxAdapter } = R('src/adapters/docx/adapter.cjs');
const FN = { validateWriteRequest: W.validateWriteRequest, validateDocxWriteRequest: D.validateDocxWriteRequest, intentRefusal: XC.intentRefusal, docxIntentRefusal: D.docxIntentRefusal };
const sha = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 16);

let trace = null; let paused = 0; let plans = null; let fault = null; let calls = 0;
for (const [name, adapter] of [['xlsx', xlsxAdapter], ['docx', docxAdapter]]) {
  const orig = adapter.planOperations;
  adapter.planOperations = function planOperations(task) {
    if (trace && !paused) trace.push(`PLAN#${plans.length}:${name}`);
    const k = calls; calls += 1;
    paused += 1;
    let r;
    try {
      if (fault && fault.at === k) { if (fault.ret === 'throw') throw new Error('planner boom'); r = fault.ret === 'undefined' ? undefined : JSON.parse(JSON.stringify(fault.ret)); }
      else r = orig.call(this, task);
    } finally { paused -= 1; }
    if (plans && !paused) {
      let input; try { input = JSON.stringify(task); } catch (e) { input = `unserializable:${e.message}`; }
      plans.push({ f: name, in: sha(input), ok: !!(r && r.ok), detail: r && r.detail !== undefined ? r.detail : null, index: r && r.index !== undefined ? r.index : null, ops: r && Array.isArray(r.operations) ? r.operations.length : null });
    }
    return r;
  };
}
const keyText = k => (typeof k === 'symbol' ? `@@${k.description}` : String(k));
function traced(v, p) {
  if (!v || typeof v !== 'object') return v;
  return new Proxy(v, {
    get(t, k, rcv) { if (trace && !paused) trace.push(`get ${p}.${keyText(k)}`); return traced(Reflect.get(t, k, rcv), `${p}.${keyText(k)}`); },
    has(t, k) { if (trace && !paused) trace.push(`has ${p}.${keyText(k)}`); return Reflect.has(t, k); },
    ownKeys(t) { if (trace && !paused) trace.push(`keys ${p}`); return Reflect.ownKeys(t); },
    getOwnPropertyDescriptor(t, k) { if (trace && !paused) trace.push(`desc ${p}.${keyText(k)}`); return Reflect.getOwnPropertyDescriptor(t, k); },
  });
}
// the recorder's marker for a key whose value is undefined (Object.keys sees the key)
function revive(v) {
  if (Array.isArray(v)) return v.map(revive);
  if (v && typeof v === 'object') {
    if (v.__u7undef === true && Object.keys(v).length === 1) return undefined;
    const o = {}; for (const k of Object.keys(v)) o[k] = revive(v[k]); return o;
  }
  return v;
}
const run = (f, args) => { try { return { ok: JSON.stringify(f(...args)) }; } catch (e) { return { threw: `${e && e.constructor && e.constructor.name}: ${e && e.message}` }; } };

const { cases } = JSON.parse(fs.readFileSync(process.argv[3], 'utf8'));
const lines = [];
for (const c of cases) {
  if (!!c.shrink !== SHRINK) continue;
  fault = c.fault || null; calls = 0;
  const plain = run(FN[c.fn], revive(c.args));
  calls = 0; trace = []; plans = [];
  const res = run(FN[c.fn], revive(c.args).map((a, i) => traced(a, `a${i}`)));
  const t = trace; const pl = plans; trace = null; plans = null; fault = null;
  lines.push(JSON.stringify({ key: c.key, res, trace: { n: t.length, sha: sha(t.join('\n')) }, plans: pl, plansDigest: { n: pl.length, sha: sha(JSON.stringify(pl)) }, plainEqual: JSON.stringify(plain) === JSON.stringify(res) }));
}
process.stdout.write(lines.join('\n') + '\n');
