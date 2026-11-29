'use strict';
// R3c: sharing a duplicated definition must not change any module's export surface except as INTENDED below. The golden
// (test/fixtures/r3c-src-export-surface-golden.json) was recorded on the accepted R3b U8 tree (ref) by
// test/fakes/src-export-surface.cjs, before any R3c production change: every src/ module's exports (names in order, type,
// function name / length / kind / source sha, the deep descriptor digest) and the cross-module identity classes (which
// exports are one and the same object). Each R3c unit names its additions and identity merges in INTENDED; anything
// else -- a changed export, a lost or reordered name, an unlisted new module, an unlisted identity merge -- is a failure.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..', '..');
const golden = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3c-src-export-surface-golden.json'), 'utf8'));

const INTENDED = {
  newModules: [
    // U1
    'src/shared/crc32.cjs', 'src/shared/multiset.cjs',
    // U2 (every former copy was module-private: no identity merge)
    'src/shared/xml-entities.cjs',
    // U4
    'src/adapters/xlsx/families/shape-text-gate.cjs', 'src/adapters/xlsx/families/shift-lanes.cjs',
    // product skills served by the MCP itself (initialize instructions + resources)
    'src/server/skills.cjs',
  ],
  addedExports: {
    // U3: the READ tools' common argument checks and malformed-PDF refusals (every former copy was module-private)
    'src/server/pdf-read-common.cjs': ['pathProblem', 'listArg', 'dirProblem', 'popplerFailedOr', 'popplerUnreadableOr'],
    // U5: the broker client docx-render-pdf-tool.cjs now imports (its own copies were module-private)
    'src/server/document-create-tool.cjs': ['brokerCall', 'brokerRefusal'],
  },
  identityMerges: [
    // U1: the exported copies are now the one shared definition (no consumer compares their identity: R3c audit)
    ['src/adapters/docx/linked-image-restore.cjs#crc32', 'src/server/png-write.cjs#crc32', 'src/shared/crc32.cjs#crc32'],
    ['src/adapters/docx/families/chart-edit.cjs#multisetPreserved', 'src/adapters/docx/families/shape-edit.cjs#multisetPreserved', 'src/shared/multiset.cjs#multisetPreserved'],
    // U4: chart-edit's exported targetRow is chart-format's (chart-data already imported chart-format's; chart-position imports chart-edit's)
    ['src/adapters/docx/families/chart-edit.cjs#targetRow', 'src/adapters/docx/families/chart-format.cjs#targetRow'],
  ],
  // final audit: the three module-API regressions against main 6a575e5c, restored to main's behaviour
  // (test/static/final-audit-module-api-regressions.test.cjs) -- the function's source text changes, nothing else may
  sourceChanged: {
    'src/server/read-contract.cjs': ['validateReadRequest'], 'src/server/read-tools.cjs': ['validateReadRequest'],
    'src/server/docx-read.cjs': ['enrichDocxRead'], 'src/server/tools.cjs': ['writeReleaseGate'],
    // the MCP server answers initialize.instructions and resources/list|read (skills.cjs); the export names stay
    'src/server/mcp.cjs': ['createMcpServer'],
    // GH #513: the stored-content verify reads the write receipt's persistence guarded (OPEN_FAILED carries none); export names stay
    'src/server/docx-write-verify.cjs': ['runDocxStoredContentVerify'], 'src/server/docx-write-tools.cjs': ['runDocxStoredContentVerify'],
  },
};
// an export whose source text is allowed to change: every other field (name, type, function name / length / kind) must stay
const withoutSource = e => ({ ...e, digest: undefined, info: e.info && { ...e.info, src: undefined } });

let live = null;
const current = () => (live = live || JSON.parse(cp.execFileSync(process.execPath, [path.join(ROOT, 'test', 'fakes', 'src-export-surface.cjs'), ROOT], { maxBuffer: 1 << 28 }).toString()));

/** the golden identity classes with every intended merge applied (a merge set joins all the classes it touches) */
function mergeClasses(classes, merges) {
  const parent = new Map();
  const find = x => { while (parent.get(x) !== x) x = parent.get(x); return x; };
  const add = x => { if (!parent.has(x)) parent.set(x, x); };
  for (const c of classes) { c.forEach(add); for (const x of c.slice(1)) parent.set(find(x), find(c[0])); }
  for (const m of merges) { m.forEach(add); for (const x of m.slice(1)) parent.set(find(x), find(m[0])); }
  const groups = new Map();
  for (const x of parent.keys()) { const r = find(x); if (!groups.has(r)) groups.set(r, []); groups.get(r).push(x); }
  return [...groups.values()].filter(g => g.length > 1).map(g => g.sort()).sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
}

test('R3c: the golden covers the whole src/ tree (positive control)', () => {
  assert.ok(golden.modules.length >= 300, `golden modules: ${golden.modules.length}`);
  assert.ok(golden.modules.reduce((n, m) => n + m.exports.length, 0) > 1000, 'the golden must carry the real exports');
  assert.ok(golden.sharedIdentity.length > 0, 'the U8 tree already re-exports some objects: an empty class list would mean a blind recorder');
});

test('R3c: every R3b U8 module keeps its export surface; only the intended additions are new', () => {
  const cur = current();
  const byModule = new Map(cur.modules.map(m => [m.module, m]));
  for (const g of golden.modules) {
    const c = byModule.get(g.module);
    assert.ok(c, `${g.module} no longer exists`);
    assert.equal(c.type, g.type, `${g.module}: the module export type changed`);
    const added = INTENDED.addedExports[g.module] || [];
    assert.deepEqual(c.exports.map(e => e.name), [...g.exports.map(e => e.name), ...added], `${g.module}: export names / order`);
    const changed = INTENDED.sourceChanged[g.module] || [];
    for (const [i, e] of g.exports.entries()) {
      if (changed.includes(e.name)) assert.deepEqual(withoutSource(c.exports[i]), withoutSource(e), `${g.module}#${e.name}: more than the source text changed`);
      else assert.deepEqual(c.exports[i], e, `${g.module}#${e.name}: the export changed`);
    }
  }
  const extra = cur.modules.map(m => m.module).filter(m => !golden.modules.some(g => g.module === m)).sort();
  assert.deepEqual(extra, [...INTENDED.newModules].sort(), 'new src/ modules must be exactly the intended ones');
});

test('R3c: cross-module export identity is exactly the U8 classes plus the intended merges', () => {
  assert.deepEqual(current().sharedIdentity, mergeClasses(golden.sharedIdentity, INTENDED.identityMerges));
});
