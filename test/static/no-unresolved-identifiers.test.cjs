'use strict';

/**
 * Guard for the R2b defect class: an import dropped while its call site stays (a ReferenceError only at run time, which a
 * try/catch can turn into a plausible value). test/helpers/check-unresolved-identifiers.cjs finds it statically; this file proves
 * (1) the shipped tree is clean, (2) the checker flags the defect shapes and does not flag valid scoping, and (3) MUTATION:
 * deleting ANY destructured require line of the READ modules makes the checker name every identifier of that line that the
 * module calls or dereferences -- the exact R2b mistake, on the real files, for every import.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const cp = require('node:child_process');
const { check, tokenize } = require('../helpers/check-unresolved-identifiers.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const names = src => check(src).map(x => x.name).sort();

test('the tracked src/, bin/ and scripts/ trees have no unresolved called / dereferenced identifier', () => {
  const r = cp.spawnSync(process.execPath, [path.join(ROOT, 'test', 'helpers', 'check-unresolved-identifiers.cjs')], { cwd: ROOT, encoding: 'utf8' });
  assert.equal(r.status, 0, `${r.stdout}${r.stderr}`);
  assert.match(r.stderr, /, 0 unresolved, 0 untokenizable/);
});

test('flags: a dropped destructured import, a dropped namespace import, a dropped constructor, a name bound only in a SIBLING scope', () => {
  assert.deepEqual(names("function f(x) { return storedSectionPageNumbers(x); }"), ['storedSectionPageNumbers']);
  assert.deepEqual(names("const a = () => docxInventory.trackChangesContextOf(1);"), ['docxInventory']);
  assert.deepEqual(names("const d = new FakeDriver();"), ['FakeDriver']);
  assert.deepEqual(names("function a() { const helper = 1; } function b() { return helper(); }"), ['helper']);
  assert.deepEqual(names("try { x(); } catch (e) { report(e); }"), ['report', 'x']);
  assert.deepEqual(names("const s = `a ${missing()} b`;"), ['missing']);
  assert.deepEqual(names("const t = cfg?.x; const u = gone?.y;"), ['cfg', 'gone']);
});

test('does not flag: requires, destructuring with rename/default/rest, params and their defaults, closures, hoisting, methods named get/set, globals, member names', () => {
  const ok = [
    "const { a, b: renamed, c = 1, ...rest } = require('./x'); a(); renamed(); rest.q(); c.toFixed();",
    "const [p, , q = 2, ...more] = arr(); p(); q.x; more[0];".replace('arr()', '[]'),
    "function f(state, key = state.text, { deep: [z] } = {}) { return state.x + key.length + z(); }",
    "const g = (u, v = u.w) => u.x(v); const h = w => w.y;",
    "use(); function use() { return inner(); function inner() { return 1; } }",
    "const p = new Proxy({}, { get(target, prop) { return target[prop]; }, set(target, k, v) { target[k] = v; return true; } });",
    "class K { m(a) { return a.b; } static s(c) { return c(); } } new K();",
    "JSON.parse('1'); Math.max(1); Buffer.from(''); process.env.X; console.log(require.resolve('x'));",
    "const o = { fn() { return 1; } }; o.fn(); x.y.z.w = 1;".replace('x.y.z.w = 1;', ''),
    "for (const [k, v] of Object.entries({})) k.trim(v);",
    "const re = /a(b)\\/c[/]/g; re.test('x');",
    "window.Asc.x(); document.body;",
  ];
  for (const src of ok) assert.deepEqual(names(src), [], src);
});

// the READ modules: read-tools.cjs plus every src/server/*-read-*.cjs / docx-read / xlsx-read module the R2 split creates
const readModules = () => fs.readdirSync(path.join(ROOT, 'src', 'server'))
  .filter(f => f === 'read-tools.cjs' || /^(docx|xlsx|read)-.*\.cjs$/.test(f) && /read|projection/.test(f))
  .map(f => path.join('src', 'server', f));

test('MUTATION: deleting any destructured require line of a READ module makes the checker name every called / dereferenced identifier of that line', () => {
  const mods = readModules();
  assert.ok(mods.includes(path.join('src', 'server', 'read-tools.cjs')) && mods.length >= 1);
  let mutations = 0;
  for (const rel of mods) {
    const src = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    const lines = src.split('\n');
    lines.forEach((line, i) => {
      const m = /^const \{([^}]*)\} = require\(/.exec(line);
      if (!m) return;
      const bound = m[1].split(',').map(x => x.trim()).filter(Boolean).map(x => (x.includes(':') ? x.split(':')[1].trim() : x));
      const mutated = [...lines.slice(0, i), '', ...lines.slice(i + 1)].join('\n');
      const toks = tokenize(mutated);
      const usedCode = new Set(toks.filter((t, k) => t.t === 'id' && bound.includes(t.v) && !(toks[k - 1] && toks[k - 1].t === 'p' && (toks[k - 1].v === '.' || toks[k - 1].v === '?.'))
        && toks[k + 1] && toks[k + 1].t === 'p' && ['(', '.', '?.', '['].includes(toks[k + 1].v)).map(t => t.v));
      const flagged = new Set(check(mutated).map(x => x.name));
      for (const name of usedCode) assert.ok(flagged.has(name), `${rel}:${i + 1}: deleting the import of ${name} is not detected`);
      mutations += 1;
    });
  }
  assert.ok(mutations >= 20, `expected the READ modules to carry many destructured imports, mutated ${mutations}`);
});
