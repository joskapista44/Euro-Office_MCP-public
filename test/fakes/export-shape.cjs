'use strict';

/**
 * R3b U8: a canonical, deterministic description of a module's export object, so the export surface of
 * docx-write-tools.cjs recorded on the accepted R3b U7 tree can be compared after the DOCX WRITE split
 * (test/fixtures/r3b-u8-docx-write-exports-golden.json).
 *
 * exportShape(moduleExports) -> [{ name, type, digest, info }] in Object.keys order, where
 *   functions: name, length, async / arrow, sha of Function.prototype.toString (a verbatim move keeps the text);
 *   objects:   the deep own-property tree -- every own key (non-enumerable and symbols included), its descriptor
 *              flags, getters / setters by source sha, values recursively; frozen / sealed / extensible state,
 *              the prototype's constructor name; a value met twice is recorded as a back-reference (identity
 *              WITHIN the export object graph is part of the digest);
 *   primitives: typeof + value.
 */
const crypto = require('node:crypto');

const sha = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 16);
const fnInfo = f => ({ name: f.name, length: f.length, kind: f.constructor && f.constructor.name, src: sha(Function.prototype.toString.call(f)) });

function canon(v, seen) {
  if (v === null || (typeof v !== 'object' && typeof v !== 'function')) {
    if (typeof v === 'number' && !Number.isFinite(v)) return { n: String(v) };
    if (typeof v === 'bigint') return { big: String(v) };
    if (typeof v === 'symbol') return { sym: String(v.description) };
    return v === undefined ? { u: 1 } : v;
  }
  if (seen.has(v)) return { ref: seen.get(v) };
  seen.set(v, seen.size);
  if (typeof v === 'function') return { fn: fnInfo(v), props: props(v, seen, ['length', 'name', 'prototype', 'arguments', 'caller']) };
  if (v instanceof RegExp) return { re: v.toString() };
  if (Buffer.isBuffer(v)) return { buf: sha(v) };
  const proto = Object.getPrototypeOf(v);
  return { proto: proto === null ? null : (proto.constructor && proto.constructor.name), frozen: Object.isFrozen(v), sealed: Object.isSealed(v), ext: Object.isExtensible(v),
    ...(v instanceof Map ? { map: [...v.entries()].map(([k, x]) => [canon(k, seen), canon(x, seen)]) } : {}),
    ...(v instanceof Set ? { set: [...v.values()].map(x => canon(x, seen)) } : {}),
    props: props(v, seen, []) };
}
function props(v, seen, skip) {
  const out = [];
  for (const k of Reflect.ownKeys(v)) {
    if (skip.includes(k)) continue;
    const d = Object.getOwnPropertyDescriptor(v, k);
    const key = typeof k === 'symbol' ? `@@${k.description}` : k;
    if ('value' in d) out.push([key, `${d.enumerable ? 'e' : '-'}${d.writable ? 'w' : '-'}${d.configurable ? 'c' : '-'}`, canon(d.value, seen)]);
    else out.push([key, `${d.enumerable ? 'e' : '-'}${d.configurable ? 'c' : '-'}acc`, d.get ? fnInfo(d.get).src : null, d.set ? fnInfo(d.set).src : null]);
  }
  return out;
}

function exportShape(mod) {
  return Object.keys(mod).map(name => {
    const v = mod[name];
    const c = canon(v, new Map());
    const type = typeof v === 'function' ? 'function' : Array.isArray(v) ? 'array' : v === null ? 'null' : typeof v;
    const info = typeof v === 'function' ? fnInfo(v)
      : v && typeof v === 'object' ? { frozen: Object.isFrozen(v), keys: Object.keys(v).length } : { value: v };
    return { name, type, digest: sha(JSON.stringify(c)), info };
  });
}

/** One digest of the WHOLE export object (a single shared back-reference map): identity ACROSS exports -- e.g. a
 * schema object reachable from two exported tables -- is part of it. */
const surfaceDigest = mod => sha(JSON.stringify(canon(mod, new Map())));

module.exports = { exportShape, surfaceDigest };
