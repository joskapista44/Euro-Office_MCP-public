'use strict';

/**
 * GH #444 U3 (offline): the engine's save drops every stored connector binding (a:stCxn / a:endCxn, GH #444 U1 O6). A saved docx write on a document that held a bound connector names it in the receipt:
 * preservation.engineSaveLosses [{ kind 'connector-bindings-dropped-by-engine-save', count, shapes, observed }] -- `observed` READ from the saved package (never derived); an unreadable before-package is the NAMED
 * 'connector-bindings-unknown'; a document with no bound connector gets no entry. Additive: never flips ok / code.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const cb = require('../../src/adapters/docx/connector-bindings.cjs');
const { runConnectorBindingsCheck, applyConnectorBindingsLoss, createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');

function drawing({ id, prst = 'straightConnector1', txt = null, xfrm = {}, frame = 'inline', posH, posV, cnx = null, cNvPrId = null }) {
  const ext = xfrm.ext || { cx: 100, cy: 50 }; const off = xfrm.off || { x: 0, y: 0 };
  const attrs = `${xfrm.rot !== undefined ? ` rot="${xfrm.rot}"` : ''}${xfrm.flipH !== undefined ? ` flipH="${xfrm.flipH}"` : ''}${xfrm.flipV !== undefined ? ` flipV="${xfrm.flipV}"` : ''}`;
  const pos = (axis, p) => `<wp:position${axis} relativeFrom="${p.relativeFrom}">${p.align !== undefined ? `<wp:align>${p.align}</wp:align>` : `<wp:posOffset>${p.posOffset}</wp:posOffset>`}</wp:position${axis}>`;
  const wrapper = frame === 'inline' ? `<wp:inline><wp:extent cx="${ext.cx}" cy="${ext.cy}"/></wp:inline>` : `<wp:anchor>${pos('H', posH)}${pos('V', posV)}<wp:extent cx="${ext.cx}" cy="${ext.cy}"/></wp:anchor>`;
  const shell = cnx ? `<wps:cNvCnPr>${cnx.st ? `<a:stCxn id="${cnx.st.id}" idx="${cnx.st.idx}"/>` : ''}${cnx.end ? `<a:endCxn id="${cnx.end.id}" idx="${cnx.end.idx}"/>` : ''}</wps:cNvCnPr>` : '<wps:cNvSpPr/>';
  return `<w:p><w:r><w:drawing>${wrapper}<wp:docPr id="${id}" name="Shape ${id}"/><a:graphic><a:graphicData><wps:wsp>${cNvPrId !== null ? `<wps:cNvPr id="${cNvPrId}" name="inner"/>` : ''}${shell}<wps:spPr><a:xfrm${attrs}><a:off x="${off.x}" y="${off.y}"/><a:ext cx="${ext.cx}" cy="${ext.cy}"/></a:xfrm><a:prstGeom prst="${prst}"/></wps:spPr>${txt !== null ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${txt}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ''}</wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;
}

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const localEntry = Buffer.concat([local, nameBuf, data]);
    locals.push(localEntry);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(0, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([central, nameBuf]));
    offset += localEntry.length;
  }
  const localsBuf = Buffer.concat(locals);
  const centralsBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralsBuf.length, 12);
  eocd.writeUInt32LE(localsBuf.length, 16);
  return Buffer.concat([localsBuf, centralsBuf, eocd]);
}


const page = (x, y) => ({ frame: 'anchor', posH: { relativeFrom: 'page', posOffset: x }, posV: { relativeFrom: 'page', posOffset: y } });
const docXml = (...ds) => `<w:document><w:body>${ds.join('')}</w:body></w:document>`;
const zipOf = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const target = id => drawing({ id, prst: 'rect', txt: `t${id}`, ...page(id, id) });
const bound = (id, st, end) => drawing({ id, ...page(id, 0), cnx: { st: st === null ? null : { id: st, idx: 0 }, end: end === null ? null : { id: end, idx: 1 } } });
const free = id => drawing({ id, ...page(id, 0) });
// four bound connectors (two half-attached: start-only and end-only) + one free connector + two targets
const BOUND = docXml(target(1), target(2), bound(10, 1, 2), bound(11, 2, 1), bound(12, 1, null), bound(14, null, 2), free(13));
const STRIPPED = docXml(target(1), target(2), free(10), free(11), free(12), free(14), free(13));
const SAVED = { persistence: { state: 'FORCESAVE_CONFIRMED' }, preservation: { scope: 'FULL' }, ok: true };
const srcOf = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'denied' }) });
const run = (pre, post, r = SAVED) => runConnectorBindingsCheck({ corePropertiesSource: post === 'throw' ? { readPackage: async () => { throw new Error('boom'); } } : srcOf(post), v: { fileId: 'f1' }, r, prePackageBytes: pre });

// ---- the pure census --------------------------------------------------------------------------------

test('connectorBindingsOf: counts the connectors carrying a stored binding (either end) and lists their shape indexes; a free connector and a target do not count', () => {
  const c = cb.connectorBindingsOf(BOUND);
  assert.deepEqual(c, { ok: true, count: 4, shapes: [2, 3, 4, 5] });
  assert.deepEqual(cb.connectorBindingsOf(STRIPPED), { ok: true, count: 0, shapes: [] });
});

test('connectorBindingsOf: an unreadable or nested document is a named not-ok, never a count of 0', () => {
  assert.deepEqual(cb.connectorBindingsOf(null), { ok: false, reason: 'document-xml-unreadable' });
  assert.equal(cb.connectorBindingsOf('<w:document><w:body><w:p><w:r><w:drawing><w:drawing></w:drawing></w:drawing></w:r></w:p></w:body></w:document>').ok, false);
});

test('engineSaveLossOf: no bound connector -> null; unreadable before -> unknown; observed is true / false / null from the AFTER read', () => {
  const pre = cb.connectorBindingsOf(BOUND);
  assert.equal(cb.engineSaveLossOf(cb.connectorBindingsOf(STRIPPED), null), null);
  assert.deepEqual(cb.engineSaveLossOf({ ok: false, reason: 'document-xml-unreadable' }, null), { kind: 'connector-bindings-unknown', reason: 'document-xml-unreadable', observed: null });
  assert.deepEqual(cb.engineSaveLossOf(pre, cb.connectorBindingsOf(STRIPPED)), { kind: 'connector-bindings-dropped-by-engine-save', count: 4, shapes: [2, 3, 4, 5], observed: true, remaining: 0 });
  assert.equal(cb.engineSaveLossOf(pre, cb.connectorBindingsOf(BOUND)).observed, false);
  const un = cb.engineSaveLossOf(pre, null, 'after-package-unreadable'); assert.equal(un.observed, null); assert.equal(un.reason, 'after-package-unreadable');
});

// ---- the server step ----------------------------------------------------------------------------------

test('runConnectorBindingsCheck: bound connectors before + a saved write whose package no longer holds them -> the entry, count 4, observed true', async () => {
  const e = await run(zipOf(BOUND), zipOf(STRIPPED));
  assert.deepEqual(e, { kind: 'connector-bindings-dropped-by-engine-save', count: 4, shapes: [2, 3, 4, 5], observed: true, remaining: 0 });
});

test('runConnectorBindingsCheck: no connector binding before -> null (NO entry, and no after-read: the source is never called)', async () => {
  let reads = 0;
  const e = await runConnectorBindingsCheck({ corePropertiesSource: { readPackage: async () => { reads += 1; return { ok: true, bytes: zipOf(STRIPPED) }; } }, v: { fileId: 'f1' }, r: SAVED, prePackageBytes: zipOf(STRIPPED) });
  assert.equal(e, null); assert.equal(reads, 0);
});

test('runConnectorBindingsCheck: a write that did not save leaves nothing to name (null), whatever the before-package held', async () => {
  assert.equal(await run(zipOf(BOUND), zipOf(STRIPPED), { persistence: { state: 'NOT_SAVED' } }), null);
  assert.equal(await run(null, null, { persistence: { state: 'NOT_SAVED' } }), null);
});

test('runConnectorBindingsCheck: the before-package unreadable on a saved write -> the NAMED connector-bindings-unknown (not a silent skip)', async () => {
  assert.deepEqual(await run(null, zipOf(STRIPPED)), { kind: 'connector-bindings-unknown', reason: 'before-package-unreadable', observed: null });
  assert.equal((await run(buildStoredZip([['word/other.xml', Buffer.from('x')]]), zipOf(STRIPPED))).kind, 'connector-bindings-unknown');
});

test('runConnectorBindingsCheck: bindings before, the saved package unreadable -> observed null with a named reason (never asserted from derivation)', async () => {
  const a = await run(zipOf(BOUND), null); assert.equal(a.observed, null); assert.equal(a.count, 4); assert.equal(a.reason, 'denied');
  const b = await run(zipOf(BOUND), 'throw'); assert.equal(b.observed, null); assert.match(b.reason, /boom/);
  const c = await runConnectorBindingsCheck({ corePropertiesSource: null, v: { fileId: 'f1' }, r: SAVED, prePackageBytes: zipOf(BOUND) }); assert.equal(c.observed, null); assert.equal(c.reason, 'no-broker-package-source');
});

test('runConnectorBindingsCheck: the bindings survive the save (a future engine) -> observed false, remaining 4', async () => {
  const e = await run(zipOf(BOUND), zipOf(BOUND)); assert.equal(e.observed, false); assert.equal(e.remaining, 4);
});

// ---- the receipt --------------------------------------------------------------------------------------

test('applyConnectorBindingsLoss: adds preservation.engineSaveLosses, keeps scope / ok / code, never flips them; null entry changes nothing', () => {
  const entry = { kind: 'connector-bindings-dropped-by-engine-save', count: 4, shapes: [2, 3, 4, 5], observed: true, remaining: 0 };
  const r = applyConnectorBindingsLoss(SAVED, entry);
  assert.equal(r.ok, true); assert.equal(r.preservation.scope, 'FULL'); assert.deepEqual(r.preservation.engineSaveLosses, [entry]); assert.ok(Object.isFrozen(r.preservation.engineSaveLosses));
  assert.equal(applyConnectorBindingsLoss(SAVED, null), SAVED);
  assert.equal(SAVED.preservation.engineSaveLosses, undefined, 'the input receipt is not mutated');
  assert.deepEqual(applyConnectorBindingsLoss({ ok: true, persistence: {} }, entry).preservation.engineSaveLosses, [entry], 'a receipt with no preservation object gets one');
});

test('the docx_execute_task tool description names the engine-save loss and the receipt field', () => {
  const d = createDocxWriteTool({ execute: async () => ({}) }).description;
  assert.match(d, /preservation\.engineSaveLosses/); assert.match(d, /connector-bindings-dropped-by-engine-save/); assert.match(d, /connector-bindings-unknown/); assert.match(d, /NOT restored/);
});
