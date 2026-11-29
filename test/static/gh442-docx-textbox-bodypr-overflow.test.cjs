'use strict';

/**
 * GH #442 U2 (offline): read_shapes' `textbox` gains (1) `overflow` -- a NAMED not-observable, always (the GH #442 U1 LIVE probe measured that the engine has no
 * overflow / clipping signal: 13 read-only getters, none separates an overflowing box from fitting ones; ToJSON bodyPr overflow keys null; the rendered check is #460), and
 * (2) `bodyPr` -- the STORED w:bodyPr overflow-like attributes (vertOverflow, horzOverflow, wrap) and the autofit child (noAutofit | spAutoFit | normAutofit with fontScale /
 * lnSpcReduction), each null when not stored (never a default guess).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const tb = require('../../src/adapters/docx/textbox-stored-xml.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const ANCHOR = 'GH442 anchor';
const wsp = ({ cx = 2160000, cy = 900000, body = '<wps:bodyPr/>', paras = ['one'], txbx = true, extraBeforeBody = '' } = {}) =>
  `<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="${cx}" cy="${cy}"/></wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/>${extraBeforeBody}${txbx ? `<wps:txbx><w:txbxContent>${paras.map(t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('')}</w:txbxContent></wps:txbx>` : ''}${body}</wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;
const boxesOf = (...shapes) => tb.storedTextBoxes(`<w:document><w:body>${shapes.join('')}</w:body></w:document>`).boxes;
const NONE = Object.freeze({ vertOverflow: null, horzOverflow: null, wrap: null, autofit: null });

test('storedTextBoxes bodyPr: all four stored shapes -- vertOverflow / horzOverflow / wrap, and the autofit child (norm with its two numbers, sp, no)', () => {
  const [a, b, c] = boxesOf(
    wsp({ body: '<wps:bodyPr vertOverflow="clip" horzOverflow="overflow" wrap="none"><a:normAutofit fontScale="92500" lnSpcReduction="10000"/></wps:bodyPr>' }),
    wsp({ body: '<wps:bodyPr wrap="square"><a:spAutoFit/></wps:bodyPr>' }),
    wsp({ body: '<wps:bodyPr vertOverflow="ellipsis"><a:noAutofit/></wps:bodyPr>' }),
  );
  assert.deepEqual(a.bodyPr, { vertOverflow: 'clip', horzOverflow: 'overflow', wrap: 'none', autofit: { type: 'normAutofit', fontScale: 92500, lnSpcReduction: 10000 } });
  assert.deepEqual(b.bodyPr, { vertOverflow: null, horzOverflow: null, wrap: 'square', autofit: { type: 'spAutoFit' } });
  assert.deepEqual(c.bodyPr, { vertOverflow: 'ellipsis', horzOverflow: null, wrap: null, autofit: { type: 'noAutofit' } });
});

test('storedTextBoxes bodyPr: absent -> null (never a default guess): an empty bodyPr, NO bodyPr at all, a bare normAutofit (no numbers), an unknown child', () => {
  const [empty, noBodyPr, bare, unknown] = boxesOf(
    wsp({ body: '<wps:bodyPr/>' }),
    wsp({ body: '' }),
    wsp({ body: '<wps:bodyPr><a:normAutofit/></wps:bodyPr>' }),
    wsp({ body: '<wps:bodyPr><a:somethingElse/></wps:bodyPr>' }),
  );
  assert.deepEqual(empty.bodyPr, NONE);
  assert.deepEqual(noBodyPr.bodyPr, NONE);
  assert.deepEqual(bare.bodyPr, { ...NONE, autofit: { type: 'normAutofit', fontScale: null, lnSpcReduction: null } });
  assert.deepEqual(unknown.bodyPr, NONE);
});

test('storedTextBoxes bodyPr: the autofit child is read ONLY from inside the bodyPr (an a:spAutoFit elsewhere in the shape is not it), and attribute values are entity-decoded', () => {
  const [outside, decoded, both] = boxesOf(
    wsp({ extraBeforeBody: '<wps:spPr><a:spAutoFit/></wps:spPr>', body: '<wps:bodyPr/>' }),
    wsp({ body: '<wps:bodyPr wrap="squ&#97;re" vertOverflow="cl&#x69;p"/>' }),
    wsp({ extraBeforeBody: '<wps:spPr><a:noAutofit/></wps:spPr>', body: '<wps:bodyPr><a:spAutoFit/></wps:bodyPr>' }),
  );
  assert.equal(outside.bodyPr.autofit, null);
  assert.equal(decoded.bodyPr.wrap, 'square');
  assert.equal(decoded.bodyPr.vertOverflow, 'clip');
  assert.deepEqual(both.bodyPr.autofit, { type: 'spAutoFit' });
});

test('attachTextBoxes: every text box carries overflow { observable: false, reason } -- ALWAYS, even with an overflow-ish bodyPr stored -- and the stored bodyPr; a non-text-box row stays null', () => {
  const stored = tb.storedTextBoxes(`<w:body>${wsp({ body: '<wps:bodyPr vertOverflow="clip" wrap="none"><a:normAutofit fontScale="50000"/></wps:bodyPr>' })}${wsp({ txbx: false, cx: 1000, cy: 2000 })}</w:body>`);
  const live = [{ text: 'one', widthEmu: 2160000, heightEmu: 900000 }, { text: '', widthEmu: 1000, heightEmu: 2000 }];
  const r = tb.attachTextBoxes(live, stored);
  assert.equal(r.reconciled, true);
  assert.deepEqual(r.textboxes[0].overflow, { observable: false, reason: 'no-engine-signal-render-required' });
  assert.deepEqual(r.textboxes[0].bodyPr, { vertOverflow: 'clip', horzOverflow: null, wrap: 'none', autofit: { type: 'normAutofit', fontScale: 50000, lnSpcReduction: null } });
  assert.equal(r.textboxes[1], null);
  assert.deepEqual(r.textboxes[0].paragraphs, ['one'], 'the earlier fields are untouched');
});

// ---- through the real read pipeline ---------------------------------------------------------------

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8'); const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(data.length, 22); local.writeUInt16LE(nameBuf.length, 26);
    const le = Buffer.concat([local, nameBuf, data]); locals.push(le);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt32LE(data.length, 20); c.writeUInt16LE(nameBuf.length, 28); c.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([c, nameBuf])); offset += le.length;
  }
  const lb = Buffer.concat(locals); const cb = Buffer.concat(centrals); const e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(entries.length, 10); e.writeUInt32LE(cb.length, 12); e.writeUInt32LE(lb.length, 16);
  return Buffer.concat([lb, cb, e]);
}
const pkgOf = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const rawShape = (over = {}) => ({ index: 0, text: 'one', cx: 2160000, cy: 900000, paragraph: '', previous: ANCHOR, preset: 'rect', fill: null, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });
async function readShapes(shapes, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes' }, 'docx', source);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('read_shapes: the real pipeline returns overflow + the stored bodyPr on the row; a gap (no package) stays ONE named string, with NO overflow claim invented', async () => {
  const xml = `<w:document><w:body>${wsp({ body: '<wps:bodyPr vertOverflow="clip" wrap="none"><a:normAutofit fontScale="92500" lnSpcReduction="10000"/></wps:bodyPr>' })}</w:body></w:document>`;
  const res = await readShapes([rawShape()], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.deepEqual(res.shapes[0].textbox.overflow, { observable: false, reason: 'no-engine-signal-render-required' });
  assert.deepEqual(res.shapes[0].textbox.bodyPr, { vertOverflow: 'clip', horzOverflow: null, wrap: 'none', autofit: { type: 'normAutofit', fontScale: 92500, lnSpcReduction: 10000 } });
  const gap = await readShapes([rawShape()], null);
  assert.equal(typeof gap.shapes[0].textbox, 'string');
  assert.match(gap.shapes[0].textbox, /^UNOBSERVABLE:/);
});
