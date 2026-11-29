'use strict';
// R3c: the shared definitions and their consumers.
//   - every former copy is now the very object of its one target definition (reached through a second, in-memory
//     instance of the member module -- test/fakes/r3c-shared-helpers.cjs probeLocals -- so a module-private alias is
//     checked like an exported one), and no member still carries a definition of its own;
//   - the target's source text is one of the texts the copies had on R3b U8 (BASELINE_SRC: the sha of
//     Function.prototype.toString of every copy, recorded on 1d99b7a4) -- a verbatim move, not a rewrite;
//   - every src/shared/ module loads alone in a fresh process with its full surface and loads NOTHING else under src/.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const H = require('../fakes/r3c-shared-helpers.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const sha = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 16);

// the groups whose single definition has landed (one line per R3c unit)
const SHARED = ['R3C-CRC', 'R3C-MSP', /* U2 */ 'R3C-XE1', 'R3C-XE2', 'R3C-XE3', 'R3C-XE4',
  /* U3 */ 'R3C-PATH', 'R3C-LIST', 'R3C-DIR', 'R3C-MALA', 'R3C-MALB',
  /* U4 */ 'R3C-TROW', 'R3C-STG', 'R3C-LANE-rowOf', 'R3C-LANE-colOf', 'R3C-LANE-cellsOfSheet', 'R3C-LANE-laneHits', 'R3C-LANE-anchorHits',
  /* U5 */ 'R3C-BRKCALL', 'R3C-BRKREF'];
// sha16 of Function.prototype.toString of every copy on 1d99b7a4 (copies that differed only in quoting / a parameter
// name -- alpha-equivalent -- have more than one text; the target is one of them)
const BASELINE_SRC = {"R3C-CRC":["1cba961d95e23a54"],"R3C-MSP":["0a7204b000ccb236"],"R3C-XE1":["324da57981a9ab97","7fb203274d172480"],"R3C-XE2":["c23cfeed5af20d6e","10ff4d38da888fa6","1c1f474001f68c37"],"R3C-XE3":["ff7869892ee195ae"],"R3C-XE4":["5e5ed07c232af4c4"],"R3C-AFO":["494ac7f3c6b14449"],"R3C-PATH":["488268664ac31f9a"],"R3C-LIST":["9f2ac59d12021889"],"R3C-DIR":["32799d05964aa19d"],"R3C-MALA":["d92df5b9c2f71e68"],"R3C-MALB":["0727959bb9a74504"],"R3C-TROW":["780ba2459427fb12"],"R3C-STG":["9faffeb6624a6338"],"R3C-LANE-rowOf":["a1cfc721f598dfd4"],"R3C-LANE-colOf":["ca31a11750b060bb"],"R3C-LANE-cellsOfSheet":["e14e65c0e9321b9b"],"R3C-LANE-laneHits":["c1fadaa996850f38"],"R3C-LANE-anchorHits":["9b433c51cbcf00ff"],"R3C-BRKCALL":["90aead2bb992c2c9"],"R3C-BRKREF":["9d556fa7cbeae54e"]};
const SHARED_MODULES = { 'src/shared/crc32.cjs': ['crc32'], 'src/shared/multiset.cjs': ['multisetPreserved'], 'src/shared/xml-entities.cjs': ['unescapeXmlString', 'decodeXmlEntities', 'unescapeXmlOrEmpty', 'decodeXmlEntitiesAndCharRefs'] };

const groups = H.GROUPS.filter(g => SHARED.includes(g.id));

test('R3c: every former copy is the very object of the one target definition', () => {
  assert.equal(groups.length, SHARED.length, 'every landed group is known to the fake');
  for (const g of groups) {
    const [tm, tn] = g.target;
    const target = require(path.join(ROOT, tm))[tn];
    assert.equal(typeof target, 'function', `${g.id}: ${tm}#${tn}`);
    for (const [f, local] of g.members) {
      const bound = H.probeLocals(ROOT, f, [local])[local];
      // the target module's own member IS the definition; its probe is a second instance of that module, so it is a
      // second object with the same source text
      if (f === tm) assert.equal(Function.prototype.toString.call(bound), Function.prototype.toString.call(target), `${g.id}: ${f}#${local}`);
      else assert.equal(bound, target, `${g.id}: ${f}#${local} is not the shared definition`);
    }
  }
});

test('R3c: no member keeps a definition of its own (only the target module defines it)', () => {
  for (const g of groups) {
    const [tm] = g.target;
    for (const [f, local] of g.members) {
      if (f === tm) continue;
      const src = fs.readFileSync(path.join(ROOT, f), 'utf8');
      const own = new RegExp(`^(?:async\\s+)?function\\s+${local}\\b|^const\\s+${local}\\s*=`, 'm');
      assert.equal(own.test(src), false, `${g.id}: ${f} still defines ${local}`);
      let spec = path.relative(path.dirname(f), tm).split(path.sep).join('/'); if (!spec.startsWith('.')) spec = `./${spec}`;
      const imp = [...src.matchAll(/^const \{([^}]*)\} = require\('([^']+)'\);$/gm)].filter(m => m[2] === spec)
        .flatMap(m => m[1].split(',').map(p => p.trim().split(/\s*:\s*/))).find(([exp, as]) => (as || exp) === local);
      assert.ok(imp && imp[0] === g.target[1], `${g.id}: ${f} does not bind ${local} to ${spec}#${g.target[1]}`);
    }
  }
});

test('R3c: each target definition carries one of the source texts its copies had on R3b U8', () => {
  for (const g of groups) {
    const [tm, tn] = g.target;
    const fn = require(path.join(ROOT, tm))[tn];
    assert.ok(BASELINE_SRC[g.id].includes(sha(Function.prototype.toString.call(fn))), `${g.id}: ${tm}#${tn} is not a verbatim copy`);
  }
});

test('R3c: every src/shared/ module loads alone, with its full surface, and loads nothing else under src/', () => {
  const dir = path.join(ROOT, 'src', 'shared');
  const present = fs.readdirSync(dir).filter(n => n.endsWith('.cjs')).map(n => `src/shared/${n}`).sort();
  assert.deepEqual(present, Object.keys(SHARED_MODULES).sort(), 'src/shared/ holds exactly the listed modules');
  for (const [mod, names] of Object.entries(SHARED_MODULES)) {
    const out = cp.execFileSync(process.execPath, ['-e', `
      const m = require(${JSON.stringify(path.join(ROOT, mod))});
      const src = Object.keys(require.cache).filter(k => k.includes('/src/')).map(k => k.slice(k.indexOf('/src/') + 1));
      process.stdout.write(JSON.stringify({ keys: Object.keys(m), types: Object.keys(m).map(k => typeof m[k]), src }));`]).toString();
    const r = JSON.parse(out);
    assert.deepEqual(r.keys, names, `${mod}: exports`);
    assert.ok(r.types.every(t => t === 'function'), `${mod}: every export is a function`);
    assert.deepEqual(r.src, [mod], `${mod} loads other src/ modules: ${r.src.join(', ')}`);
  }
});
