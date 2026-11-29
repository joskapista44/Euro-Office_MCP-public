'use strict';

/**
 * R3c: the export surface of EVERY src/ module, so the R3c code sharing can be compared with the accepted R3b U8 tree
 * (test/fixtures/r3c-src-export-surface-golden.json, recorded on 1d99b7a4 before any R3c production change).
 *
 * surface(root) -> {
 *   modules: [{ module, type, exports: exportShape(...) }]   every src/**\/*.cjs in path order, required in ONE process;
 *            per export the name (Object.keys order), type, the deep descriptor digest and, for a function, its name /
 *            length / kind / sha of Function.prototype.toString (test/fakes/export-shape.cjs -- a verbatim move keeps it)
 *   sharedIdentity: [[ 'src/a.cjs#x', 'src/b.cjs#y', ... ]]   every object / function value exported by MORE than one
 *            module export (the module object itself counts as '#<module>'): the cross-module identity classes. Two
 *            separate definitions are two objects; sharing one definition makes them ONE -- the classes record exactly
 *            which exports are the same object.
 * }
 * A string export that contains the tree's absolute path is recorded with the path replaced by <root>.
 * Run it in a fresh process (bin: node test/fakes/src-export-surface.cjs <root>), so no other test's module state is in it.
 */
const fs = require('node:fs');
const path = require('node:path');
const { exportShape } = require('./export-shape.cjs');

function srcFiles(root) {
  const out = [];
  (function walk(d) {
    for (const e of fs.readdirSync(d, { withFileTypes: true }).sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) walk(p); else if (e.name.endsWith('.cjs')) out.push(p);
    }
  })(path.join(root, 'src'));
  return out;
}

function surface(root) {
  const mods = srcFiles(root).map(f => [path.relative(root, f).split(path.sep).join('/'), require(f)]);
  const ids = new Map();
  const note = (v, where) => { if (v && (typeof v === 'object' || typeof v === 'function')) { if (!ids.has(v)) ids.set(v, []); ids.get(v).push(where); } };
  for (const [rel, m] of mods) { note(m, `${rel}#<module>`); for (const k of Object.keys(m)) note(m[k], `${rel}#${k}`); }
  const sharedIdentity = [...ids.values()].filter(a => a.length > 1).map(a => a.slice().sort()).sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
  // a string export that carries the tree's own absolute path (src/server/identity.cjs#ROOT) is recorded as <root>:
  // the golden must not depend on where the tree is checked out
  const view = m => {
    if (!m || typeof m !== 'object' || !Object.keys(m).some(k => typeof m[k] === 'string' && m[k].includes(root))) return m;
    const v = {};
    for (const k of Object.keys(m)) v[k] = typeof m[k] === 'string' ? m[k].split(root).join('<root>') : m[k];
    return v;
  };
  return {
    modules: mods.map(([rel, m]) => ({ module: rel, type: typeof m, exports: exportShape(view(m)) })),
    sharedIdentity,
  };
}

module.exports = { surface, srcFiles };

if (require.main === module) process.stdout.write(JSON.stringify(surface(path.resolve(process.argv[2] || path.join(__dirname, '..', '..')))) + '\n');
