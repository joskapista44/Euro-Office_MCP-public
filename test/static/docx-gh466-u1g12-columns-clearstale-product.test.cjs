'use strict';

/**
 * GH #466 U1-G12 (offline): the stale <w:col> clear -- set_page_setup's EQUAL columns branch ({ count, space }) calls the word /13 Bridge capability docx.section.columns.clearStale.write/v1 right after SetEqualColumns, ONLY when the
 * family's own resolve() proved the /13 runtime. LIVE premise (prod DS, #ref / #ref): SetEqualColumns on an unequal section leaves the old <w:col> children; the section raw object's Set_Columns_Cols([]) clears them (K1 CLEARED_CLEAN),
 * the nested Columns.Cols = [] write does not persist. On /11-/12 NOTHING changes: no flag, no Bridge call, the measured stale warning stays. Unequal requests never touch it.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const RI = require('../../src/core/runtime-identity.cjs');
const DR = require('../../src/drivers/eurooffice/docx-driver.cjs');
const BR = require('../../src/drivers/eurooffice/ds-bridge.cjs');
const inv = require('../../src/adapters/docx/inventory.cjs');

const ID = 'docx.section.columns.clearStale.write/v1';
const UNEQ = { widths: [4320, 2880, 1440], spaces: [360, 360] };
const EQ = { count: 1, space: 720 };
const op = columns => ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, columns }, 0).operation;
const sec = (over = {}) => ({ pageWidth: 11906, pageHeight: 16838, margins: { top: 1440, right: 1270, bottom: 1440, left: 1275 }, columnsCount: 3, columnsSpaces: [360, 360], columnsWidths: [4320, 2880, 1440], startPageNumber: 1, type: 'nextPage', headerDistance: 708, footerDistance: 708, ...over });
const primary = gate => ({ document: { sections: [sec()] }, ...(gate === undefined ? {} : { internalGate: gate }) });
const targetOf = (columns, gate) => { const o = op(columns); const r = ps.resolve(primary(gate), null, { operation: o }); assert.equal(r.ok, true, JSON.stringify(r)); return { o, target: r.target }; };

test('gate lists: the capability is word /13+ (two entries: the /14 Bridge block carries every /13 capability, a /13-only list omitting /14 was a regression), and the driver key is true on /13 and /14, false on /12 and with no runtime', () => {
  // GH #441 U-AF2: /17 widens this list too (build-rev17.py's substitution is scoped to the new
  // docx.shape.textbox.autofit.write/v1 handler alone, so sectionColumnsClearStaleWrite stays byte-identical on it).
  assert.equal(RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_ENTRIES.length, 7); // GH #507 U19: /19 carries every /18 capability too // GH #453 D U2: /18 carries every /13-/17 capability too // GH #453 C U2: /16 carries every /13-/15 capability too
  assert.equal(DR.internalGateOf(RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS[0].replace(/\/13$/, '/17')).sectionColumnsClearStaleWriteBridge, true, 'GH #441 U-AF2: /17 carries every /13-/16 capability');
  assert.equal(DR.internalGateOf(RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS[0].replace(/\/13$/, '/16')).sectionColumnsClearStaleWriteBridge, true, 'GH #453 C U2: /16 carries every /13-/15 capability');
  assert.deepEqual(RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS, RI.DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_IDS);
  const r13 = RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS[0];
  assert.match(r13, /\/13$/);
  assert.equal(DR.internalGateOf(r13).sectionColumnsClearStaleWriteBridge, true);
  assert.equal(DR.internalGateOf(r13.replace(/\/13$/, '/14')).sectionColumnsClearStaleWriteBridge, true);
  assert.equal(DR.internalGateOf(r13.replace(/\/13$/, '/15')).sectionColumnsClearStaleWriteBridge, true, 'GH #422 U7: /15 carries every /13 and /14 capability');
  assert.equal(DR.internalGateOf(r13.replace(/\/13$/, '/12')).sectionColumnsClearStaleWriteBridge, false, 'NEG: /12 is not on the list');
  assert.equal(DR.internalGateOf(null).sectionColumnsClearStaleWriteBridge, false);
  assert.equal(inv.internalGateOf({ internalGate: DR.internalGateOf(r13) }).sectionColumnsClearStaleWriteBridge, true, 'the inventory copy carries the key (the whitelist-drop class)');
});

test('resolve: an EQUAL request + proven /13 sets columnsClearStale; unproven / missing gate / UNEQUAL request never does', () => {
  assert.equal(targetOf(EQ, { sectionColumnsClearStaleWriteBridge: true }).target.columnsClearStale, true);
  assert.equal('columnsClearStale' in targetOf(EQ, { sectionColumnsClearStaleWriteBridge: false }).target, false, 'NEG: /11-/12');
  assert.equal('columnsClearStale' in targetOf(EQ, undefined).target, false, 'NEG: no gate at all');
  assert.equal('columnsClearStale' in targetOf(UNEQ, { sectionColumnsClearStaleWriteBridge: true }).target, false, 'NEG: an unequal request never clears');
  assert.equal('columnsClearStale' in targetOf({ count: 2, space: 720 }, { sectionColumnsClearStaleWriteBridge: false }).target, false);
});

test('lower: the Bridge flag is on meta ONLY for the proven equal case; the command body is byte-identical to the pre-unit body otherwise', () => {
  const on = targetOf(EQ, { sectionColumnsClearStaleWriteBridge: true }); const off = targetOf(EQ, { sectionColumnsClearStaleWriteBridge: false });
  assert.equal(ps.lower(on.o, on.target).meta.bridgeSectionColumnsClearStaleWrite, true);
  assert.equal('bridgeSectionColumnsClearStaleWrite' in ps.lower(off.o, off.target).meta, false);
  const bOff = ps.lower(off.o, off.target).body; const bUneq = (() => { const u = targetOf(UNEQ, { sectionColumnsClearStaleWriteBridge: true }); return ps.lower(u.o, u.target).body; })();
  assert.equal(bOff.includes('__eoGh466SectionColumnsClearStaleWrite'), true, 'the guarded call text is in every body ...');
  assert.equal(/m\.bridgeSectionColumnsClearStaleWrite === true/.test(bOff) && /m\.bridgeSectionColumnsClearStaleWrite === true/.test(bUneq), true, '... behind the meta flag');
});

function run(meta) {
  const calls = []; const sec0 = new Proxy({}, { get: (_, n) => (...a) => { calls.push([n, ...a]); } });
  const Api = { GetDocument: () => ({ GetSections: () => [sec0] }) };
  new Function('Api', '__eoGh466SectionColumnsClearStaleWrite', ps.commandBody(meta))(Api, a => { calls.push(['CLEARSTALE', a]); return { ok: true }; });
  return calls;
}
const base = { family: 'pageSetup', action: 'pageSetup', sectionIndex: 0, sectionCount: 1 };
test('commandBody: SetEqualColumns THEN exactly one clearStale({ section }) when flagged; nothing extra when not flagged; an unequal request never calls it', () => {
  assert.deepEqual(run({ ...base, fields: { columns: EQ }, bridgeSectionColumnsClearStaleWrite: true }), [['SetEqualColumns', 1, 720], ['CLEARSTALE', { section: 0 }]]);
  assert.deepEqual(run({ ...base, fields: { columns: EQ } }), [['SetEqualColumns', 1, 720]], 'NEG: unflagged (/11-/12) = byte-identical behaviour');
  assert.deepEqual(run({ ...base, fields: { columns: UNEQ }, bridgeSectionColumnsClearStaleWrite: true }), [['SetNotEqualColumns', [4320, 2880, 1440], [360, 360]]], 'NEG: unequal');
  assert.deepEqual(run({ ...base, sectionIndex: 0, fields: { size: { width: 11906, height: 16838 } }, bridgeSectionColumnsClearStaleWrite: true }), [['SetPageSize', 11906, 16838]], 'NEG: no columns field');
});

// ---- the Bridge client (ds-bridge.cjs) -- fail-closed receipt checking --------------------------------------------------------------------------------------------------------
const client = bridge => new Function('bridge', `${BR.BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC}; return __eoBridgeSectionColumnsClearStaleWrite(bridge, ${JSON.stringify(ID)}, { section: 0 });`)(bridge);
const wr = r => ({ write: () => r });
test('client: the write receipt is checked field by field; every refusal is named, and mutation NONE only BEFORE the setter ran', () => {
  assert.deepEqual(client(wr({ ok: true, value: { section: 0, childrenBefore: 3, childrenAfter: 0, applied: 'Set_Columns_Cols', alreadyClear: false } })), { ok: true, alreadyClear: false });
  assert.deepEqual(client(wr({ ok: true, value: { section: 0, childrenBefore: 0, childrenAfter: 0, applied: null, alreadyClear: true } })), { ok: true, alreadyClear: true });
  for (const bad of [
    { section: 1, childrenBefore: 3, childrenAfter: 0, applied: 'Set_Columns_Cols', alreadyClear: false },
    { section: 0, childrenBefore: 3, childrenAfter: 1, applied: 'Set_Columns_Cols', alreadyClear: false },
    { section: 0, childrenBefore: 0, childrenAfter: 0, applied: 'Set_Columns_Cols', alreadyClear: false },
    { section: 0, childrenBefore: 3, childrenAfter: 0, applied: null, alreadyClear: false },
    { section: 0, childrenBefore: 2, childrenAfter: 0, applied: null, alreadyClear: true },
    { section: 0, childrenBefore: 3, childrenAfter: 0, applied: 'Set_Columns_Cols', alreadyClear: false, extra: 1 }]) {
    const r = client(wr({ ok: true, value: bad })); assert.equal(r.ok, false, JSON.stringify(bad)); assert.equal(r.reason, 'UNEXPECTED_SHAPE'); assert.equal(r.mutation, 'UNKNOWN');
  }
  for (const reason of ['bad-args', 'document-unavailable', 'section-not-found', 'internal-missing', 'columns-not-equal']) { const r = client(wr({ ok: false, reason })); assert.deepEqual([r.reason, r.mutation, r.uncertain], ['BRIDGE:' + reason, 'NONE', false]); }
  for (const reason of ['write-threw', 'readback-mismatch']) { const r = client(wr({ ok: false, reason })); assert.deepEqual([r.reason, r.mutation, r.uncertain], ['BRIDGE:' + reason, 'UNKNOWN', true]); }
  assert.equal(client({ write: () => { throw new Error('x'); } }).reason, 'BRIDGE_THREW');
});

test('driver: the client-only prelude names the capability + the /13 gate entry, and the pre-dispatch refusal refuses a flagged command off /13 (named, dispatched:false)', () => {
  const src = DR.gh466SectionColumnsClearStaleWriteClientOnly();
  assert.ok(src.includes(ID)); assert.ok(src.includes('__eoGh466SectionColumnsClearStaleWrite')); assert.ok(src.includes(BR.BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC.trim().split('\n')[0]));
  assert.equal(BR.BRIDGE_WRITES.SECTION_COLUMNS_CLEARSTALE_WRITE.id, ID);
  const cmd = { meta: { bridgeSectionColumnsClearStaleWrite: true } };
  const r13 = RI.DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS[0];
  assert.equal(DR.internalWriteRefusal(cmd, r13), null, 'POS: /13 passes');
  const ref = DR.internalWriteRefusal(cmd, r13.replace(/\/13$/, '/12'));
  assert.deepEqual([ref.ok, ref.dispatched, ref.outcome], [false, false, 'gh466-section-columns-clearstale-write-runtime-not-proven']);
  assert.equal(DR.internalWriteRefusal({ meta: {} }, r13.replace(/\/13$/, '/12')), null, 'NEG: an unflagged command is untouched off /13');
});

test('TRACE: the flagged command RETURNS the Bridge call\'s own result as clearStale (called / answered / refused / threw); an unflagged or unequal command returns nothing', () => {
  const ret = (meta, fn) => { const sec0 = new Proxy({}, { get: () => () => {} }); const Api = { GetDocument: () => ({ GetSections: () => [sec0] }) }; return new Function('Api', '__eoGh466SectionColumnsClearStaleWrite', ps.commandBody(meta))(Api, fn); };
  const refusal = { ok: false, stage: 'bridge-write', reason: 'BRIDGE:columns-not-equal', mutation: 'NONE' };
  assert.deepEqual(ret({ ...base, fields: { columns: EQ }, bridgeSectionColumnsClearStaleWrite: true }, () => refusal), { clearStale: refusal });
  assert.deepEqual(ret({ ...base, fields: { columns: EQ }, bridgeSectionColumnsClearStaleWrite: true }, () => ({ ok: true, alreadyClear: false })), { clearStale: { ok: true, alreadyClear: false } });
  assert.deepEqual(ret({ ...base, fields: { columns: EQ }, bridgeSectionColumnsClearStaleWrite: true }, () => { throw new Error('boom'); }), { clearStale: { ok: false, stage: 'threw', reason: 'boom' } });
  assert.equal(ret({ ...base, fields: { columns: EQ } }, () => refusal), undefined, 'NEG: unflagged');
  assert.equal(ret({ ...base, fields: { columns: UNEQ }, bridgeSectionColumnsClearStaleWrite: true }, () => refusal), undefined, 'NEG: unequal');
});
