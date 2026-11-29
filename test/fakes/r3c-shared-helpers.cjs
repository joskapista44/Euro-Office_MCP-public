'use strict';

/**
 * R3c: the behaviour of every duplicated helper R3c shares, AT EVERY PLACE that defined it on the accepted R3b U8 tree.
 *
 * GROUPS lists each shared group: its members (the module + the LOCAL binding name every former copy is reached by)
 * and the target (the module + export that holds the single definition after the R3c unit). probeLocals() reads a
 * member module's source and compiles a SECOND instance of it in memory (Module#_compile, its own directory, so its
 * requires resolve exactly as in the real module), with one line appended that hands the named local bindings to the
 * probe -- so a module-private helper is observable without changing the module on disk. Before R3c the binding is
 * the module's own definition; after R3c it is the alias of the shared one. run() feeds every member the same corpus
 * (boundary + seeded generated inputs; per call: the result or the thrown error class + message, whether an argument
 * was mutated, and for the broker client what it sent) and returns one row list per member.
 *
 * test/fixtures/r3c-shared-helpers-golden.json holds the rows recorded on 1d99b7a4 (before any R3c production change);
 * every member of a group produced byte-identical rows there.
 */
const fs = require('node:fs');
const path = require('node:path');
const Module = require('node:module');

const GROUPS = [
  { id: 'R3C-CRC', target: ['src/shared/crc32.cjs', 'crc32'], members: [['src/adapters/docx/linked-image-restore.cjs', 'crc32'], ['src/server/png-write.cjs', 'crc32']] },
  { id: 'R3C-MSP', target: ['src/shared/multiset.cjs', 'multisetPreserved'], members: [['src/adapters/docx/families/chart-edit.cjs', 'multisetPreserved'], ['src/adapters/docx/families/shape-edit.cjs', 'multisetPreserved'], ['src/adapters/docx/families/z-order.cjs', 'multisetPreserved']] },
  { id: 'R3C-XE1', target: ['src/shared/xml-entities.cjs', 'unescapeXmlString'], members: [['src/adapters/docx/comment-anchor-xml.cjs', 'unescapeXml'], ['src/adapters/docx/core-xml.cjs', 'unescapeXml'], ['src/adapters/docx/noproof-xml.cjs', 'unescapeXml'], ['src/adapters/docx/page-break-xml.cjs', 'unescapeXml'], ['src/server/docx-body-structure.cjs', 'unescapeXml'], ['src/server/docx-table-structure.cjs', 'unescapeXml']] },
  { id: 'R3C-XE2', target: ['src/shared/xml-entities.cjs', 'decodeXmlEntities'], members: [['src/adapters/docx/chart-chain-xml.cjs', 'decode'], ['src/adapters/docx/group-stored-xml.cjs', 'decode'], ['src/server/docx-effective-fonts-tool.cjs', 'unesc'], ['src/server/nc-webdav-v2-source.cjs', 'decodeXml']] },
  { id: 'R3C-XE3', target: ['src/shared/xml-entities.cjs', 'unescapeXmlOrEmpty'], members: [['src/adapters/docx/cross-reference-xml.cjs', 'unescapeXml'], ['src/adapters/docx/style-stored-xml.cjs', 'unescapeXml'], ['src/adapters/docx/table-list-revision-view-xml.cjs', 'unescapeXml'], ['src/adapters/docx/table-props-stored-xml.cjs', 'unescapeXml'], ['src/adapters/docx/table-row-cell-props-xml.cjs', 'unescapeXml'], ['src/adapters/docx/table-style-effect-xml.cjs', 'unescapeXml']] },
  { id: 'R3C-XE4', target: ['src/shared/xml-entities.cjs', 'decodeXmlEntitiesAndCharRefs'], members: [['src/adapters/docx/chart-stored-xml.cjs', 'decode'], ['src/adapters/docx/textbox-stored-xml.cjs', 'decode'], ['src/server/pdf-layout.cjs', 'decode'], ['src/server/pdf-word-bbox.cjs', 'decode']] },
  { id: 'R3C-AFO', target: ['src/adapters/docx/image-shape-zorder-xml.cjs', 'anchorFamilyOf'], members: [['src/adapters/docx/image-shape-placement-align-xml.cjs', 'anchorFamilyOf'], ['src/adapters/docx/image-shape-zorder-xml.cjs', 'anchorFamilyOf']] },
  { id: 'R3C-PATH', target: ['src/server/pdf-read-common.cjs', 'pathProblem'], members: ['docx-editable-objects-tool', 'docx-effective-fonts-tool', 'docx-reference-map-tool', 'docx-rendered-lines-tool', 'docx-rendered-objects-tool', 'docx-table-render-geometry-tool', 'pdf-chart-semantics-tool', 'pdf-graphics-inventory-tool', 'pdf-page-geometry-tool', 'pdf-table-geometry-tool'].map(f => [`src/server/${f}.cjs`, 'pathProblem']) },
  { id: 'R3C-LIST', target: ['src/server/pdf-read-common.cjs', 'listArg'], members: ['docx-reference-map-tool', 'docx-rendered-lines-tool', 'docx-rendered-objects-tool'].map(f => [`src/server/${f}.cjs`, 'listArg']) },
  { id: 'R3C-DIR', target: ['src/server/pdf-read-common.cjs', 'dirProblem'], members: ['pdf-compare-pages-tool', 'pdf-render-pages-tool'].map(f => [`src/server/${f}.cjs`, 'dirProblem']) },
  { id: 'R3C-MALA', target: ['src/server/pdf-read-common.cjs', 'popplerFailedOr'], members: ['docx-effective-fonts-tool', 'pdf-page-geometry-tool'].map(f => [`src/server/${f}.cjs`, 'malformedOr']) },
  { id: 'R3C-MALB', target: ['src/server/pdf-read-common.cjs', 'popplerUnreadableOr'], members: ['docx-rendered-objects-tool', 'pdf-chart-semantics-tool', 'pdf-compare-pages-tool', 'pdf-graphics-inventory-tool', 'pdf-table-geometry-tool'].map(f => [`src/server/${f}.cjs`, 'malformedOr']) },
  { id: 'R3C-TROW', target: ['src/adapters/docx/families/chart-format.cjs', 'targetRow'], members: [['src/adapters/docx/families/chart-edit.cjs', 'targetRow'], ['src/adapters/docx/families/chart-format.cjs', 'targetRow']] },
  { id: 'R3C-STG', target: ['src/adapters/xlsx/families/shape-text-gate.cjs', 'gate'], members: [['src/adapters/xlsx/families/shape-text.cjs', 'gate'], ['src/adapters/xlsx/families/shape-text-replace.cjs', 'gate']] },
  ...['rowOf', 'colOf', 'cellsOfSheet', 'laneHits', 'anchorHits'].map(n => ({ id: `R3C-LANE-${n}`, target: ['src/adapters/xlsx/families/shift-lanes.cjs', n], members: [['src/adapters/xlsx/families/delete-cells.cjs', n], ['src/adapters/xlsx/families/structure.cjs', n]] })),
  { id: 'R3C-BRKCALL', target: ['src/server/document-create-tool.cjs', 'brokerCall'], members: [['src/server/document-create-tool.cjs', 'brokerCall'], ['src/server/docx-render-pdf-tool.cjs', 'brokerCall']] },
  { id: 'R3C-BRKREF', target: ['src/server/document-create-tool.cjs', 'brokerRefusal'], members: [['src/server/document-create-tool.cjs', 'brokerRefusal'], ['src/server/docx-render-pdf-tool.cjs', 'brokerRefusal']] },
];

/** a SECOND instance of <rel> compiled from its source, with `names` (its local bindings) handed out */
function probeLocals(root, rel, names) {
  const filename = path.join(root, rel);
  const key = `__r3cProbe${process.pid}_${Math.random().toString(36).slice(2)}`;
  const src = fs.readFileSync(filename, 'utf8');
  const m = new Module(filename, module);
  m.filename = filename;
  m.paths = Module._nodeModulePaths(path.dirname(filename));
  m._compile(`${src}\n;globalThis[${JSON.stringify(key)}] = { ${names.join(', ')} };\n`, filename);
  const out = globalThis[key]; delete globalThis[key];
  return out;
}

// ---- canonical description of a value (field order kept; Buffers / typed arrays by content)
function canon(v, seen = new Set()) {
  if (v === undefined) return { u: 1 };
  if (typeof v === 'number') return Number.isFinite(v) ? (Object.is(v, -0) ? { n: '-0' } : v) : { n: String(v) };
  if (typeof v === 'bigint') return { big: String(v) };
  if (typeof v === 'symbol') return { sym: String(v.description) };
  if (typeof v === 'function') return { fn: v.name };
  if (v === null || typeof v !== 'object') return v;
  if (seen.has(v)) return { cycle: 1 };
  seen.add(v);
  let out;
  if (Buffer.isBuffer(v)) out = { buf: v.toString('hex') };
  else if (ArrayBuffer.isView(v)) out = { ta: v.constructor.name, v: Array.from(v) };
  else if (v instanceof RegExp) out = { re: String(v) };
  else if (v instanceof Map) out = { map: [...v].map(([k, x]) => [canon(k, seen), canon(x, seen)]) };
  else if (Array.isArray(v)) out = { a: v.map(x => canon(x, seen)) };
  else {
    const proto = Object.getPrototypeOf(v);
    out = { o: Object.keys(v).map(k => [k, canon(v[k], seen)]), frozen: Object.isFrozen(v), proto: proto === Object.prototype ? 'Object' : proto === null ? null : (proto.constructor && proto.constructor.name) };
  }
  seen.delete(v);
  return out;
}
const thrown = e => ({ threw: { name: e && e.constructor ? e.constructor.name : typeof e, message: e && e.message } });

// ---- a seeded generator (mulberry32), so the generated corpus is the same on every tree
function rng(seed) { let a = seed >>> 0; return () => { a = (a + 0x6D2B79F5) >>> 0; let t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
const pick = (r, a) => a[Math.floor(r() * a.length)];
const randStr = (r, alphabet, max) => { let s = ''; const n = Math.floor(r() * (max + 1)); for (let i = 0; i < n; i++) s += pick(r, alphabet); return s; };

const ENTITY_ALPHABET = ['&', ';', '#', 'x', 'X', 'l', 't', 'g', 'a', 'm', 'p', 'q', 'u', 'o', 's', '1', '6', '9', 'F', '<', '>', '"', "'", ' ', 'é', '\u{1F600}', '&lt;', '&gt;', '&amp;', '&quot;', '&apos;', '&#65;', '&#x41;', '&#x1F600;'];
function xmlCorpus() {
  const fixed = ['', 'plain text', '&lt;a href=&quot;x&quot;&gt;', '&amp;lt;', '&amp;amp;amp;', '&quot;&apos;', '&#65;&#x41;&#X41;&#x1F600;', '&#0;', '&#;', '&#x;',
    '&AMP;', '&lt', 'a&b', '&#x110000;', '&#99999999999;', '&#x10FFFF;', 'mixed &lt;&#97;&gt; &amp;#97;', '\u0000&lt;\u0000', 'ë&apos;ő', ' '.repeat(3)];
  const odd = [null, undefined, 0, 1, -0, NaN, false, true, {}, [], ['&lt;', '&gt;'], { toString: () => '&lt;obj&gt;' }, Symbol('s'), 12.5];
  const r = rng(0x5EED01); const gen = [];
  for (let i = 0; i < 200; i++) gen.push(randStr(r, ENTITY_ALPHABET, 24));
  return [...fixed, ...odd, ...gen].map(x => [x]);
}
function crcCorpus() {
  const r = rng(0x5EED02); const gen = [];
  for (let i = 0; i < 60; i++) { const b = Buffer.alloc(Math.floor(r() * 513)); for (let j = 0; j < b.length; j++) b[j] = Math.floor(r() * 256); gen.push(b); }
  return [Buffer.alloc(0), Buffer.from('a'), Buffer.from('123456789'), Buffer.from('The quick brown fox jumps over the lazy dog'), new Uint8Array([0, 255, 128]), [1, 2, 3], [300, -1, 1.5], 'abc', new Uint16Array([0x1ff, 0xffff]), { length: 2, 0: 1, 1: 2 }, null, undefined, 123, ...gen].map(x => [x]);
}
function multisetCorpus() {
  const keys = [function jsonKey(x) { return JSON.stringify(x); }, function idKey(x) { return x && x.id; }, function typeKey(x) { return typeof x; }];
  const skips = [function never() { return false; }, function skipFlag(x) { return !!(x && x.skip === true); }, function skipEven(x) { return !!(x && x.id % 2 === 0); }];
  const r = rng(0x5EED03); const rows = n => Array.from({ length: n }, () => (r() < 0.2 ? { id: Math.floor(r() * 4), skip: true } : { id: Math.floor(r() * 4) }));
  const out = [[[], [], keys[0], skips[0]], [[{ id: 1 }], [], keys[0], skips[0]], [[], [{ id: 1 }], keys[0], skips[0]], [[{ id: 1 }, { id: 1 }], [{ id: 1 }], keys[1], skips[0]],
    [[{ id: 1, skip: true }], [], keys[0], skips[1]], [[1, 'a'], ['a', 1], keys[0], skips[0]], [[1, 2], ['1', '2'], keys[2], skips[0]]];
  for (let i = 0; i < 90; i++) { const a = rows(Math.floor(r() * 6)); const b = r() < 0.5 ? a.slice().reverse() : rows(Math.floor(r() * 6)); out.push([a, b, pick(r, keys), pick(r, skips)]); }
  out.push([[{ id: 1 }], [{ id: 1 }], function thrower() { throw new TypeError('key failed'); }, skips[0]]);
  out.push([null, [], keys[0], skips[0]]);
  return out;
}
function anchorCorpus() {
  const parts = ['<pic:pic', '<wps:wsp', '<wpg:wgp', '<pic:picture', '<wps:wspx', ' ', '/', '>', '<w:p>', 'text', '<pic:pic>', '<wpg:wgp/>', '\n', '<wps:wsp\t'];
  const r = rng(0x5EED04); const gen = [];
  for (let i = 0; i < 100; i++) { let s = ''; const n = Math.floor(r() * 6); for (let j = 0; j < n; j++) s += pick(r, parts); gen.push(s); }
  return ['', '<pic:pic>', '<pic:pic/>', '<pic:pic x="1">', '<pic:pic', '<wps:wsp/><pic:pic/>', '<wpg:wgp><pic:pic/>', null, undefined, 42, ...gen].map(x => [x]);
}
function pathCorpus() {
  return ['/a.json', '/a.JSON', '/a.Json', '/a.txt', 'a.json', '/x/../a.json', '/x/./a.json', '/x//a.json', '//a.json', '/a\\b.json', '/a\0.json', '', '/.json', '/dir/', '/a..json', '/../a.json',
    '/tmp/out/report.json', 'C:/a.json', null, undefined, 1, {}, ['/a.json']].map(x => [x]);
}
function dirCorpus() {
  return ['/a', '/a/', '/', '/a/../b', '/a//b', '/a/./b', '/a/b', 'a', '\\', '/a\\b', '/a\0', '', '/..', '/a/..', null, undefined, 3, '/tmp/x y', '/ü'].map(x => [x]);
}
function listCorpus() {
  const checks = [function none() { return null; }, function numbers(x, i) { return typeof x !== 'number' ? `item ${i} must be a number` : null; }, function third(x, i, all) { return all.length > 2 && i === 2 ? 'the third is refused' : null; }];
  const vs = [undefined, null, [], [1], [1, 2], [1, 2, 3], [1, 2, 3, 4], ['a'], [1, 'b'], 'x', {}, { length: 1, 0: 1 }];
  const out = [];
  for (const v of vs) for (const c of checks) out.push([v, 'pages', 3, c]);
  out.push([[1], 'pages', 0, checks[0]], [[1, 2], 'targets', 1, checks[1]]);
  return out;
}
function malformedCorpus() {
  const long = 'x'.repeat(400);
  const rs = [{ code: 'POPPLER_FAILED', stderr: 'boom' }, { code: 'POPPLER_FAILED', reason: 'the reason' }, { code: 'POPPLER_FAILED', stderr: '', reason: 'fallback' }, { code: 'POPPLER_FAILED' },
    { code: 'POPPLER_FAILED', stderr: long }, { code: 'OTHER', stderr: 'boom' }, { ok: true, value: 1 }, {}, null];
  return rs.flatMap(rr => [[rr, 'pdftotext -bbox'], [rr, 'pdffonts']]);
}
function laneCorpus(name, key) {
  const k = (sheet, a) => key(sheet, a);
  const p = { cells: { [k('S', 'A1')]: { f: '', v: 'x' }, [k('S', 'A2')]: { f: '', v: 7 }, [k('S', 'B2')]: { f: '=1', v: 'x' }, [k('S', 'C3')]: { f: '', v: 'x' }, [k('T', 'A1')]: { f: '', v: 'x' }, [k('S', 'AA10')]: { f: '', v: '7' } } };
  const ops = [{ shift: { axis: 'rows', sheet: 'S' }, anchor: { value: 'x', lane: 1 } }, { shift: { axis: 'cols', sheet: 'S' }, anchor: { value: 'x', lane: 3 } }, { shift: { axis: 'rows', sheet: 'S' }, anchor: { value: '7', lane: 27 } },
    { shift: { axis: 'cols', sheet: 'T' }, anchor: { value: 'x', lane: 1 } }, { shift: { axis: 'rows', sheet: 'Nope' }, anchor: { value: 'x', lane: 1 } }];
  switch (name) {
    case 'rowOf': return ['A1', 'B22', 'AA100', 'Z9', 'A', '', 'A1B2', null].map(x => [x]);
    case 'colOf': return ['A1', 'B22', 'AA100', 'XFD1', '1', '', 'a1', null].map(x => [x]);
    case 'cellsOfSheet': return [[p, 'S'], [p, 'T'], [p, 'none'], [{ cells: {} }, 'S'], [p, ''], [{}, 'S']];
    case 'laneHits': return ops.flatMap(op => [[p, op, op.anchor], [p, op, { value: '7', lane: 1 }], [p, op, { value: 'x', lane: 99 }],
      // lane 2 holds B2, a FORMULA cell whose value is 'x' -- a literal-only read-back must not count it
      [p, op, { value: 'x', lane: 2 }]]);
    case 'anchorHits': return ops.map(op => [p, op]).concat([[p, { shift: { axis: 'rows', sheet: 'S' }, anchor: { value: 'x', lane: 2 } }], [p, { shift: { axis: 'cols', sheet: 'S' }, anchor: { value: 'x', lane: 2 } }], [p, { shift: { axis: 'rows', sheet: 'S' } }]]);
  }
  return [];
}
function shapeTextGateCorpus() {
  const op = { selector: { sheet: 'S' }, name: 'Box 1' };
  const base = { format: 'xlsx', complete: true, sheets: [{ name: 'S' }, { name: 'T' }] };
  return [[null, op], [undefined, op], [{ format: 'docx' }, op], [{ format: 'xlsx', complete: false, truncated: true }, op], [{ format: 'xlsx', complete: false, truncated: false, unsupported: ['x'] }, op],
    [{ ...base, sheets: [{ name: 'T' }] }, op], [{ ...base, sheets: [{ name: 'S' }, { name: 'S' }] }, op], [base, op], [{ ...base, drawingReads: null }, op]];
}
function targetRowCorpus() {
  const op = { selector: { afterParagraph: 'Intro', ordinal: 1 } };
  return [[{}, op], [{ document: {} }, op], [{ document: { blocks: [] } }, op]];
}
function brokerRefusalCorpus() {
  return [{ denied: 'no token' }, { unavailable: 'late' }, { status: 401, body: {} }, { status: 403, body: { code: 'NO' } }, { status: 404, body: { code: 'NOT_FOUND' } }, { status: 409, body: { code: 7 } },
    { status: 500, body: {} }, { status: 503, body: { code: 'DOWN' } }, { status: 200, body: {} }, { denied: '', unavailable: 'u', status: 401, body: {} }, { denied: 'd', unavailable: 'u' }, { status: 400 }, null]
    .flatMap(rr => [['FETCH', rr], ['SAVE', rr]]);
}

/** every brokerCall scenario: an own-token function, a recording fetch double, the ctx, the payload */
function brokerCallScenarios() {
  const res = (status, json) => ({ status, json: async () => json });
  const fetches = {
    ok200: async () => res(200, { ok: true, fileId: '12' }), status401: async () => res(401, { code: 'DENIED' }), status503: async () => res(503, null),
    jsonRejects: async () => ({ status: 502, json: async () => { throw new SyntaxError('bad json'); } }), jsonUndefined: async () => res(200, undefined),
    timeout: async () => { const e = new Error('t'); e.name = 'TimeoutError'; throw e; }, abort: async () => { const e = new Error('a'); e.name = 'AbortError'; throw e; },
    other: async () => { throw new TypeError('fetch failed'); }, nullReject: async () => { throw null; }, syncThrow: () => { throw new RangeError('sync'); },
  };
  const tokens = { ok: () => 'tok-test', empty: () => '', none: () => null, throws: () => { throw new Error('no token file'); } };
  const out = [];
  for (const [tn, token] of Object.entries(tokens)) for (const [fn, f] of Object.entries(fetches)) {
    if (tn !== 'ok' && fn !== 'ok200') continue;
    for (const payload of [{ op: 'ds_job', script: 'x', traceId: 't1' }, { op: 'nc_webdav', method: 'PUT', instance: 'override' }]) out.push({ name: `${tn}/${fn}/${payload.op}`, token, fetch: f, payload });
  }
  return out;
}

async function runBrokerCall(fn) {
  const rows = [];
  for (const sc of brokerCallScenarios()) {
    const sent = [];
    const ctx = { brokerUrl: 'http://127.0.0.1:1/broker', instance: 'production', timeoutMs: 600000, token: sc.token,
      fetchImpl: (url, init) => { sent.push({ url, keys: Object.keys(init), method: init.method, headers: init.headers, body: init.body, signal: init.signal instanceof AbortSignal && !init.signal.aborted }); return sc.fetch(url, init); } };
    const payloadBefore = JSON.stringify(sc.payload);
    let out;
    try { out = canon(await fn(ctx, sc.payload)); } catch (e) { out = thrown(e); }
    rows.push({ in: sc.name, out, sent, payloadMutated: JSON.stringify(sc.payload) !== payloadBefore });
  }
  return rows;
}

function corpusFor(id, root) {
  if (id === 'R3C-CRC') return crcCorpus();
  if (id === 'R3C-MSP') return multisetCorpus();
  if (/^R3C-XE/.test(id)) return xmlCorpus();
  if (id === 'R3C-AFO') return anchorCorpus();
  if (id === 'R3C-PATH') return pathCorpus();
  if (id === 'R3C-DIR') return dirCorpus();
  if (id === 'R3C-LIST') return listCorpus();
  if (id === 'R3C-MALA' || id === 'R3C-MALB') return malformedCorpus();
  if (id === 'R3C-BRKREF') return brokerRefusalCorpus();
  if (id === 'R3C-STG') return shapeTextGateCorpus();
  if (id === 'R3C-TROW') return targetRowCorpus();
  if (id.startsWith('R3C-LANE-')) return laneCorpus(id.slice('R3C-LANE-'.length), require(path.join(root, 'src/adapters/xlsx/inventory.cjs')).key);
  return [];
}

/** the recorded real inputs (captured on 1d99b7a4 by the full suite) for the groups whose inputs are document observations */
function capturedFor(id) {
  const f = path.join(__dirname, '..', 'fixtures', 'r3c-shared-helpers-captured.json');
  if (!fs.existsSync(f)) return [];
  return (JSON.parse(fs.readFileSync(f, 'utf8')).groups[id] || []).map(revive);
}
/** the inverse of the capture tagging (r3c trace helper): plain JSON with { u } / { n } / { buf } / { a } / { o } tags */
function revive(t) {
  if (t === null || typeof t !== 'object') return t;
  if ('u' in t) return undefined;
  if ('n' in t) return t.n === '-0' ? -0 : Number(t.n);
  if ('big' in t) return BigInt(t.big);
  if ('buf' in t) return Buffer.from(t.buf, 'base64');
  if ('a' in t) return t.a.map(revive);
  if ('o' in t) { const o = {}; for (const [k, v] of Object.entries(t.o)) o[k] = revive(v); return t.frozen ? Object.freeze(o) : o; }
  throw new Error(`unrevivable capture tag ${JSON.stringify(t).slice(0, 80)}`);
}

function callRows(fn, inputs) {
  return inputs.map((args, i) => {
    const before = JSON.stringify(canon(args));
    let out;
    try { const r = fn(...args); out = canon(r); if (r !== null && typeof r === 'object' && args.includes(r)) out = { sameAsArgument: args.indexOf(r), value: out }; } catch (e) { out = thrown(e); }
    const after = JSON.stringify(canon(args));
    return { in: i, out, ...(after !== before ? { mutated: JSON.parse(after) } : {}) };
  });
}

/** rows per member: { [groupId]: { [member 'file#local']: rows } } -- `which(groupId)` narrows the groups */
async function run(root, which = () => true) {
  const out = {};
  for (const g of GROUPS) {
    if (!which(g.id)) continue;
    out[g.id] = {};
    const inputs = [...corpusFor(g.id, root), ...capturedFor(g.id)];
    for (const [rel, local] of g.members) {
      const fn = probeLocals(root, rel, [local])[local];
      out[g.id][`${rel}#${local}`] = g.id === 'R3C-BRKCALL' ? await runBrokerCall(fn) : callRows(fn, inputs);
    }
  }
  return out;
}

module.exports = { GROUPS, probeLocals, run, canon };

if (require.main === module) {
  run(path.resolve(process.argv[2] || path.join(__dirname, '..', '..'))).then(o => process.stdout.write(JSON.stringify(o) + '\n'));
}
