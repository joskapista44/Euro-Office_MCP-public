'use strict';

/**
 * R3c: multiset equality of two row lists under a key, rows a skip predicate names left out on both sides -- one
 * definition for the DOCX chart-edit, shape-edit and z-order preservation checks, which carried byte-identical copies.
 * Pure: neither list is mutated (the after-pool is a fresh array), the key and skip functions are the caller's.
 *
 * A src/shared/ module is a format-independent LEAF: it requires nothing under src/ (test/static/edges-rules.cjs).
 */

function multisetPreserved(beforeRows, afterRows, key, skip) {
  const pool = afterRows.filter(r => !skip(r)).map(key);
  for (const r of beforeRows) {
    if (skip(r)) continue;
    const i = pool.indexOf(key(r));
    if (i < 0) return false;
    pool.splice(i, 1);
  }
  return pool.length === 0;
}

module.exports = { multisetPreserved };
