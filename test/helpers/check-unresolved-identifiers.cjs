#!/usr/bin/env node
'use strict';

/**
 * Static check: a free identifier that is CALLED (`name(`), used as a member base (`name.x`, `name?.x`, `name[...]`) or constructed
 * (`new Name`) must be bound in an enclosing scope -- a require() destructuring, const/let/var, function/class declaration, a
 * parameter, a catch binding -- or be a Node.js global. It exists because R2b dropped an import whose call site stayed: the
 * ReferenceError only appeared at run time, and a try/catch turned it into a plausible "UNOBSERVABLE" value. This finds that
 * class of defect before any test runs.
 *
 * Zero dependencies (the product ships with playwright-core only): a small tokenizer (strings, template literals with nested
 * `${}`, comments, regex literals) plus a block-scope tree from the braces. Deliberately LENIENT where JS scoping is subtle
 * (var/function hoisting, arrow expression bodies, `for (...)` headers bind in the enclosing block): a lenient rule can only
 * MISS a defect, never invent one. Plain value reads (`x + 1`, `{ x }`) are not checked -- calls and member bases cover a
 * dropped `require` of a function or a namespace object, which is the failure this guard is for.
 *
 * Usage: node test/helpers/check-unresolved-identifiers.cjs [file ...]   (default: every src/**, bin/**, scripts/** .cjs/.js/.mjs on disk;
 * a filesystem walk, not git, so it runs the same in the derived public tree)
 * Exit 0 = clean, 1 = unresolved identifiers (one line each: file:line name), 2 = a file could not be tokenized.
 */

const fs = require('node:fs');
const path = require('node:path');

const KEYWORDS = new Set(('break case catch class const continue debugger default delete do else export extends finally for function if import in instanceof '
  + 'new return super switch this throw try typeof var void while with yield let static await async of get set null true false undefined NaN Infinity arguments').split(' '));
const REGEX_AFTER_KEYWORD = new Set(['return', 'typeof', 'instanceof', 'in', 'of', 'new', 'delete', 'void', 'throw', 'case', 'do', 'else', 'yield', 'await']);
const GLOBALS = new Set([...Object.getOwnPropertyNames(globalThis), 'require', 'module', 'exports', '__dirname', '__filename',
  'window', 'document']); // the last two: functions serialized into the editor page by page.evaluate run in the browser
// words that look like a call before `(` but are syntax; get/set/static/async are NOT here: they are valid method names
const NOT_A_METHOD = new Set(['if', 'for', 'while', 'switch', 'catch', 'function', 'return', 'typeof', 'new', 'delete', 'void', 'throw', 'await', 'yield', 'super', 'import', 'with', 'do', 'else', 'in', 'of', 'instanceof', 'case']);
const PUNCT = ['>>>=', '...', '===', '!==', '**=', '<<=', '>>=', '>>>', '&&=', '||=', '??=', '=>', '==', '!=', '<=', '>=', '&&', '||', '??', '?.', '++', '--',
  '+=', '-=', '*=', '/=', '%=', '&=', '|=', '^=', '<<', '>>', '**'];

/** source -> [{ t: 'id'|'num'|'str'|'tpl'|'re'|'p', v, line }] ; throws on an unterminated literal */
function tokenize(src) {
  const out = []; let i = 0; let line = 1; const n = src.length;
  const braces = []; // 'b' = a real brace, 't' = a template `${`
  const prev = () => out[out.length - 1];
  const regexAllowed = () => {
    const p = prev(); if (!p) return true;
    if (p.t === 'id') return REGEX_AFTER_KEYWORD.has(p.v);
    if (p.t === 'num' || p.t === 'str' || p.t === 'tpl' || p.t === 're') return false;
    return !(p.v === ')' || p.v === ']');
  };
  const scanTemplate = () => { // at the char after ` or after the } closing a ${ ... }
    while (i < n) {
      const c = src[i];
      if (c === '\\') { i += 2; continue; }
      if (c === '\n') line += 1;
      if (c === '`') { i += 1; out.push({ t: 'tpl', v: '`', line }); return; }
      if (c === '$' && src[i + 1] === '{') { i += 2; braces.push('t'); out.push({ t: 'p', v: '${', line }); return; }
      i += 1;
    }
    throw new Error(`unterminated template literal near line ${line}`);
  };
  while (i < n) {
    const c = src[i];
    if (c === '\n') { line += 1; i += 1; continue; }
    if (c === ' ' || c === '\t' || c === '\r' || c === '\f' || c === '\v' || c === ' ' || c === '﻿') { i += 1; continue; }
    if (c === '#' && i === 0 && src[1] === '!') { while (i < n && src[i] !== '\n') i += 1; continue; }
    if (c === '/' && src[i + 1] === '/') { while (i < n && src[i] !== '\n') i += 1; continue; }
    if (c === '/' && src[i + 1] === '*') { const e = src.indexOf('*/', i + 2); if (e < 0) throw new Error(`unterminated comment near line ${line}`); for (let k = i; k < e; k++) if (src[k] === '\n') line += 1; i = e + 2; continue; }
    if (c === '"' || c === "'") {
      const startLine = line; i += 1;
      while (i < n && src[i] !== c) { if (src[i] === '\\') i += 1; else if (src[i] === '\n') throw new Error(`unterminated string near line ${startLine}`); i += 1; }
      if (i >= n) throw new Error(`unterminated string near line ${startLine}`);
      i += 1; out.push({ t: 'str', v: c, line: startLine }); continue;
    }
    if (c === '`') { i += 1; out.push({ t: 'tpl', v: '`', line }); scanTemplate(); continue; }
    if (c === '/' && regexAllowed()) {
      const startLine = line; i += 1; let inClass = false;
      while (i < n) { const d = src[i]; if (d === '\\') { i += 2; continue; } if (d === '\n') throw new Error(`unterminated regex near line ${startLine}`); if (d === '[') inClass = true; else if (d === ']') inClass = false; else if (d === '/' && !inClass) break; i += 1; }
      i += 1; while (i < n && /[a-z]/i.test(src[i])) i += 1;
      out.push({ t: 're', v: '/', line: startLine }); continue;
    }
    if (/[0-9]/.test(c) || (c === '.' && /[0-9]/.test(src[i + 1] || ''))) { const m = /^(0[xX][\da-fA-F_]+n?|0[oO][0-7_]+n?|0[bB][01_]+n?|(\d[\d_]*)?\.?[\d_]*([eE][+-]?\d+)?n?)/.exec(src.slice(i, i + 64)); i += Math.max(1, m[0].length); out.push({ t: 'num', v: m[0], line }); continue; }
    if (/[A-Za-z_$\u0080-￿]/.test(c)) { let j = i + 1; while (j < n && /[\w$\u0080-￿]/.test(src[j])) j += 1; out.push({ t: 'id', v: src.slice(i, j), line }); i = j; continue; }
    if (c === '{') { braces.push('b'); out.push({ t: 'p', v: '{', line }); i += 1; continue; }
    if (c === '}') { const top = braces.pop(); if (top === 't') { out.push({ t: 'p', v: '}$', line }); i += 1; scanTemplate(); continue; } out.push({ t: 'p', v: '}', line }); i += 1; continue; }
    const multi = PUNCT.find(p => src.startsWith(p, i));
    if (multi && !(multi === '?.' && /[0-9]/.test(src[i + 2] || ''))) { out.push({ t: 'p', v: multi, line }); i += multi.length; continue; }
    out.push({ t: 'p', v: c, line }); i += 1;
  }
  return out;
}

/** tokens -> per-token block id + parent links; `${`..`}$` count as blocks too (harmless) */
function blocksOf(tokens) {
  const blockOf = new Array(tokens.length); const parent = [-1]; const stack = [0]; const openerAt = new Map();
  for (let k = 0; k < tokens.length; k++) {
    const v = tokens[k].t === 'p' ? tokens[k].v : null;
    if (v === '{' || v === '${') { blockOf[k] = stack[stack.length - 1]; const id = parent.length; parent.push(stack[stack.length - 1]); stack.push(id); openerAt.set(k, id); continue; }
    if (v === '}' || v === '}$') { if (stack.length > 1) stack.pop(); blockOf[k] = stack[stack.length - 1]; continue; }
    blockOf[k] = stack[stack.length - 1];
  }
  return { blockOf, parent, openerAt };
}

function check(src) {
  const T = tokenize(src); const { blockOf, parent, openerAt } = blocksOf(T);
  const isP = (k, v) => T[k] && T[k].t === 'p' && T[k].v === v;
  const isId = k => T[k] && T[k].t === 'id';
  const decl = new Map(); // name -> Set(blockId)
  const bind = (name, block) => { if (!decl.has(name)) decl.set(name, new Set()); decl.get(name).add(block); };
  const match = (k, open, close) => { let d = 0; for (let j = k; j < T.length; j++) { if (T[j].t !== 'p') continue; if (T[j].v === open) d += 1; else if (T[j].v === close) { d -= 1; if (d === 0) return j; } } return -1; };
  const matchAny = k => { const o = T[k].v; return o === '(' ? match(k, '(', ')') : o === '[' ? match(k, '[', ']') : matchBrace(k); };
  const matchBrace = k => { let d = 0; for (let j = k; j < T.length; j++) { if (T[j].t !== 'p') continue; if (T[j].v === '{' || T[j].v === '${') d += 1; else if (T[j].v === '}' || T[j].v === '}$') { d -= 1; if (d === 0) return j; } } return -1; };
  // skip an expression up to a top-level `stops` token; returns the index of the stop
  const skipExpr = (k, stops) => { for (let j = k; j < T.length; j++) { const t = T[j]; if (t.t === 'p') { if (stops.has(t.v)) return j; if (t.v === '(' || t.v === '[' || t.v === '{' || t.v === '${') { j = matchAny(j); if (j < 0) return T.length; } else if (t.v === ')' || t.v === ']' || t.v === '}' || t.v === '}$') return j; } } return T.length; };
  // binding pattern at k -> index after it; binds into `block`
  const pattern = (k, block) => {
    if (isId(k)) { bind(T[k].v, block); return k + 1; }
    if (isP(k, '{')) {
      let j = k + 1;
      while (j < T.length && !isP(j, '}')) {
        if (isP(j, '...')) { j = pattern(j + 1, block); }
        else {
          let keyIsId = isId(j); const key = j;
          if (isP(j, '[')) { j = match(j, '[', ']') + 1; keyIsId = false; } else j += 1;
          if (isP(j, ':')) j = pattern(j + 1, block); else if (keyIsId) bind(T[key].v, block);
          if (isP(j, '=')) j = skipExpr(j + 1, new Set([',', '}']));
        }
        if (isP(j, ',')) j += 1; else if (!isP(j, '}')) return matchBrace(k) + 1; // unknown shape: bail out leniently
      }
      return j + 1;
    }
    if (isP(k, '[')) {
      let j = k + 1;
      while (j < T.length && !isP(j, ']')) {
        if (isP(j, ',')) { j += 1; continue; }
        j = isP(j, '...') ? pattern(j + 1, block) : pattern(j, block);
        if (isP(j, '=')) j = skipExpr(j + 1, new Set([',', ']']));
        if (isP(j, ',')) j += 1; else if (!isP(j, ']')) return match(k, '[', ']') + 1;
      }
      return j + 1;
    }
    return k + 1;
  };
  const scopeOverride = new Map(); // a parameter list (and its default values) sees the function body's scope
  const params = (open, block) => { const close = match(open, '(', ')'); for (let q = open; q <= close; q++) scopeOverride.set(q, block); let j = open + 1; while (j < close) { if (isP(j, ',')) { j += 1; continue; } j = isP(j, '...') ? pattern(j + 1, block) : pattern(j, block); if (isP(j, '=')) j = skipExpr(j + 1, new Set([',', ')'])); if (isP(j, ',')) j += 1; else if (j < close && !isP(j, ',')) j = close; } return close; };
  const bodyBlockAfter = close => (isP(close + 1, '{') ? openerAt.get(close + 1) : null);
  const funcScope = k => blockOf[k]; // lenient: hoisted names bind where they are written (and so everywhere below)

  for (let k = 0; k < T.length; k++) {
    const t = T[k];
    if (t.t !== 'id') {
      if (t.t === 'p' && t.v === '(') { // arrow params: ( ... ) =>
        const close = match(k, '(', ')');
        if (close > 0 && isP(close + 1, '=>')) { const body = isP(close + 2, '{') ? openerAt.get(close + 2) : blockOf[k]; params(k, body); }
      }
      continue;
    }
    const v = t.v;
    if (v === 'function') { let j = k + 1; if (isP(j, '*')) j += 1; if (isId(j) && isP(j + 1, '(')) { bind(T[j].v, funcScope(k)); j += 1; } if (isP(j, '(')) { const close = match(j, '(', ')'); const body = bodyBlockAfter(close); if (body !== null) params(j, body); } continue; }
    if (v === 'class' && isId(k + 1) && T[k + 1].v !== 'extends') { bind(T[k + 1].v, blockOf[k]); continue; }
    if (v === 'const' || v === 'let' || v === 'var') {
      let j = k + 1; const block = blockOf[k];
      while (j < T.length) { j = pattern(j, block); if (isP(j, '=')) j = skipExpr(j + 1, new Set([',', ';'])); if (isP(j, ',')) { j += 1; continue; } break; }
      continue;
    }
    if (v === 'catch' && isP(k + 1, '(')) { const close = match(k + 1, '(', ')'); const body = bodyBlockAfter(close); if (body !== null) pattern(k + 2, body); continue; }
    if (isP(k + 1, '=>') && !isP(k - 1, '.')) { const body = isP(k + 2, '{') ? openerAt.get(k + 2) : blockOf[k]; bind(v, body); continue; }
    if (!NOT_A_METHOD.has(v) && isP(k + 1, '(') && !isP(k - 1, '.') && !isP(k - 1, '?.')) { // a method definition `name(...) {` binds params, it is not a call
      const close = match(k + 1, '(', ')'); if (close > 0 && isP(close + 1, '{')) { params(k + 1, openerAt.get(close + 1)); T[k].method = true; }
    }
  }
  const visible = (name, k) => { const bs = decl.get(name); if (!bs) return false; const start = scopeOverride.has(k) ? scopeOverride.get(k) : blockOf[k]; for (let b = start; b !== -1; b = parent[b]) if (bs.has(b)) return true; return false; };
  const found = [];
  for (let k = 0; k < T.length; k++) {
    const t = T[k]; if (t.t !== 'id' || t.method) continue;
    const v = t.v; if (KEYWORDS.has(v) || GLOBALS.has(v)) continue;
    if (isP(k - 1, '.') || isP(k - 1, '?.') || (isId(k - 1) && (T[k - 1].v === 'function' || T[k - 1].v === 'class' || T[k - 1].v === 'get' || T[k - 1].v === 'set'))) continue;
    const used = isP(k + 1, '(') || isP(k + 1, '.') || isP(k + 1, '?.') || isP(k + 1, '[') || (isId(k - 1) && T[k - 1].v === 'new');
    if (!used) continue;
    if (!visible(v, k)) found.push({ line: t.line, name: v });
  }
  return found;
}

function defaultFiles(root) {
  const out = [];
  const walk = rel => {
    const abs = path.join(root, rel); if (!fs.existsSync(abs)) return;
    for (const e of fs.readdirSync(abs, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      const r = path.join(rel, e.name);
      if (e.isDirectory()) { if (e.name !== 'node_modules') walk(r); } else if (/\.(cjs|js|mjs)$/.test(e.name)) out.push(r);
    }
  };
  for (const d of ['src', 'bin', 'scripts']) walk(d);
  return out;
}

if (require.main === module) {
  const root = path.resolve(__dirname, '..', '..');
  const files = process.argv.length > 2 ? process.argv.slice(2) : defaultFiles(root);
  let bad = 0; let broken = 0;
  for (const f of files) {
    const abs = path.isAbsolute(f) ? f : path.join(root, f);
    let found;
    try { found = check(fs.readFileSync(abs, 'utf8')); } catch (e) { broken += 1; process.stdout.write(`${f}: TOKENIZE_FAILED ${e.message}\n`); continue; }
    for (const x of found) { bad += 1; process.stdout.write(`${f}:${x.line} ${x.name}\n`); }
  }
  process.stderr.write(`check-unresolved-identifiers: ${files.length} files, ${bad} unresolved, ${broken} untokenizable\n`);
  process.exit(broken ? 2 : bad ? 1 : 0);
}

module.exports = { check, tokenize };
