'use strict';

/**
 * GH #442 U3 offline: pdf-word-bbox.cjs's own XML parser (pure, no spawn) and
 * the spawn wrapper against a FAKE spawnSync (no real pdftotext needed to prove the plumbing;
 * the LIVE harness exercises the real binary).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { parseBboxXml, extractWordBoxes } = require('../../src/server/pdf-word-bbox.cjs');

const SAMPLE_XML = `<!DOCTYPE html><html><body><doc>
  <page width="612.000000" height="792.000000">
    <word xMin="100.000000" yMin="83.384000" xMax="127.336000" yMax="94.484000">Hello</word>
    <word xMin="130.672000" yMin="83.384000" xMax="175.348000" yMax="94.484000">overflow</word>
  </page>
  <page width="612.000000" height="792.000000">
    <word xMin="1.0" yMin="2.0" xMax="3.0" yMax="4.0">A&amp;B</word>
  </page>
</doc></body></html>`;

test('parseBboxXml: two pages, word count + coordinates + entity-decoded text', () => {
  const r = parseBboxXml(SAMPLE_XML);
  assert.equal(r.pages.length, 2);
  assert.equal(r.pages[0].width, 612);
  assert.equal(r.pages[0].words.length, 2);
  assert.deepEqual(r.pages[0].words[0], { xMin: 100, yMin: 83.384, xMax: 127.336, yMax: 94.484, text: 'Hello' });
  assert.equal(r.pages[1].words[0].text, 'A&B');
});

test('parseBboxXml: a page with a non-numeric width/height is dropped, not guessed as 0; empty input gives zero pages', () => {
  const bad = '<page width="NaN" height="792"><word xMin="1" yMin="1" xMax="2" yMax="2">x</word></page>';
  assert.equal(parseBboxXml(bad).pages.length, 0);
  assert.equal(parseBboxXml('').pages.length, 0);
  assert.equal(parseBboxXml(null).pages.length, 0);
});

test('parseBboxXml: a word with a missing coordinate is dropped, the page itself still parses', () => {
  const xml = '<page width="612" height="792"><word xMin="1" yMin="1" xMax="2" yMax="2">good</word><word xMin="1" yMin="1" xMax="2">bad</word></page>';
  const r = parseBboxXml(xml);
  assert.equal(r.pages.length, 1);
  assert.equal(r.pages[0].words.length, 1);
  assert.equal(r.pages[0].words[0].text, 'good');
});

test('extractWordBoxes: a non-buffer / empty input is refused by name, no spawn attempted', () => {
  let calls = 0;
  const spawnSync = () => { calls += 1; return { status: 0, stdout: '' }; };
  assert.equal(extractWordBoxes(null, { spawnSync }).reason, 'pdf-bytes-empty-or-not-a-buffer');
  assert.equal(extractWordBoxes(Buffer.alloc(0), { spawnSync }).reason, 'pdf-bytes-empty-or-not-a-buffer');
  assert.equal(calls, 0);
});

test('extractWordBoxes: a successful fake spawn is parsed into pages, and the temp file is ALWAYS deleted (success path)', () => {
  const written = [];
  const origWrite = require('node:fs').writeFileSync;
  const origUnlink = require('node:fs').unlinkSync;
  const fs = require('node:fs');
  let tmpPath = null;
  const spawnSync = (bin, args) => { tmpPath = args[1]; written.push(fs.existsSync(tmpPath)); return { status: 0, stdout: SAMPLE_XML, stderr: '' }; };
  const r = extractWordBoxes(Buffer.from('%PDF-1.4 fake'), { spawnSync, tmpDir: () => require('node:os').tmpdir() });
  assert.equal(r.ok, true);
  assert.equal(r.pages.length, 2);
  assert.equal(written[0], true, 'the file existed at spawn time');
  assert.equal(fs.existsSync(tmpPath), false, 'and was removed afterward');
});

test('extractWordBoxes: a spawn error (ENOENT-shaped) is refused by name; the temp file is still removed', () => {
  const fs = require('node:fs');
  let tmpPath = null;
  const spawnSync = (bin, args) => { tmpPath = args[1]; return { error: new Error('spawn pdftotext ENOENT') }; };
  const r = extractWordBoxes(Buffer.from('x'), { spawnSync });
  assert.match(r.reason, /^pdftotext-spawn-failed:/);
  assert.equal(fs.existsSync(tmpPath), false);
});

test('extractWordBoxes: a non-zero exit is refused by name, with the stderr (truncated)', () => {
  const spawnSync = () => ({ status: 2, stderr: 'Syntax Warning: bad xref', stdout: '' });
  const r = extractWordBoxes(Buffer.from('x'), { spawnSync });
  assert.match(r.reason, /^pdftotext-exit-2:/);
  assert.match(r.reason, /Syntax Warning/);
});

test('extractWordBoxes: a zero-page result (e.g. an empty/unparseable PDF) is refused by name, never a silent empty success', () => {
  const spawnSync = () => ({ status: 0, stdout: '<!DOCTYPE html><html><body><doc></doc></body></html>' });
  const r = extractWordBoxes(Buffer.from('x'), { spawnSync });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'pdftotext-produced-no-pages');
});

test('extractWordBoxes: the real invocation shape -- bin "-bbox" <file> "-" (not stdin, not a different flag)', () => {
  let seenArgs = null;
  const spawnSync = (bin, args) => { seenArgs = { bin, args }; return { status: 0, stdout: SAMPLE_XML }; };
  extractWordBoxes(Buffer.from('x'), { spawnSync });
  assert.equal(seenArgs.bin, 'pdftotext');
  assert.equal(seenArgs.args[0], '-bbox');
  assert.equal(seenArgs.args[2], '-');
});
