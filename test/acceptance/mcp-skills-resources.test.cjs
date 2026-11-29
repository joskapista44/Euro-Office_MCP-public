'use strict';

/**
 * The three product skills reach the agent from the product itself: initialize `instructions` (<= 4096 characters per
 * profile, the client cuts there) + resources/list + resources/read. tools/list is unchanged.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { PassThrough } = require('node:stream');

const { createMcpServer } = require('../../src/server/mcp.cjs');
const { buildServerTools } = require('../../src/server/server-tools.cjs');
const { MAX_INSTRUCTIONS_CHARS, stripFrontmatter } = require('../../src/server/skills.cjs');

const ROOT = path.join(__dirname, '..', '..');
const skillText = name => fs.readFileSync(path.join(ROOT, 'skills', name, 'SKILL.md'), 'utf8');
const URI = n => `euro-office://skills/${n}`;
const BASE_FULL_TOOLS_LIST_SHA = '39cd1120dde3875f27a75fc4fd84690d476d9f31dc04a732a7d08854b28235d3'; // tools/list of the full profile before this change

const EXPECT = {
  full: { resources: ['core', 'docx', 'xlsx'], inline: ['core'] },
  core: { resources: ['core'], inline: ['core'] },
  docx: { resources: ['core', 'docx'], inline: ['core', 'docx'] },
  xlsx: { resources: ['core', 'xlsx'], inline: ['core', 'xlsx'] },
};

function session(profile) {
  const { tools } = buildServerTools({ config: { schemaVersion: 2, broker: { url: 'http://127.0.0.1:1' } }, configIdentity: 'fixture', profile });
  const input = new PassThrough();
  const output = new PassThrough();
  const waiting = new Map();
  let buf = '';
  output.on('data', d => {
    buf += String(d);
    let i;
    while ((i = buf.indexOf('\n')) >= 0) { const m = JSON.parse(buf.slice(0, i)); buf = buf.slice(i + 1); const w = waiting.get(m.id); if (w) { waiting.delete(m.id); w(m); } }
  });
  const log = { info() {}, error() {}, warn() {}, debug() {} };
  const done = createMcpServer({ tools, info: { version: 'test' }, log, input, output, profile }).start();
  let id = 0;
  const send = (method, params) => { id += 1; const my = id; const p = new Promise(res => waiting.set(my, res)); input.write(`${JSON.stringify({ jsonrpc: '2.0', id: my, method, params })}\n`); return p; };
  return { send, end: () => { input.end(); return done; } };
}

for (const [profile, exp] of Object.entries(EXPECT)) {
  test(`${profile}: instructions carry the right skill bodies, <= ${MAX_INSTRUCTIONS_CHARS} characters`, async () => {
    const s = session(profile);
    const init = (await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } })).result;
    assert.deepEqual(init.capabilities.resources, { listChanged: false });
    assert.deepEqual(init.capabilities.tools, { listChanged: false });
    assert.equal(typeof init.instructions, 'string');
    assert.ok(init.instructions.length <= MAX_INSTRUCTIONS_CHARS, `${profile}: ${init.instructions.length}`);
    for (const n of exp.inline) assert.ok(init.instructions.includes(stripFrontmatter(skillText(n)).trimEnd()), `${profile}: ${n} body in instructions`);
    for (const n of ['core', 'docx', 'xlsx'].filter(x => !exp.inline.includes(x))) assert.ok(!init.instructions.includes(stripFrontmatter(skillText(n)).trimEnd()), `${profile}: ${n} body must not be inlined`);
    assert.ok(!init.instructions.startsWith('---'), 'frontmatter is stripped');
    await s.end();
  });

  test(`${profile}: resources/list is filtered to the profile, resources/read is the whole SKILL.md byte for byte`, async () => {
    const s = session(profile);
    await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } });
    const list = (await s.send('resources/list', {})).result.resources;
    assert.deepEqual(list.map(r => r.uri), exp.resources.map(URI));
    for (const r of list) assert.deepEqual([r.mimeType, typeof r.name, typeof r.description], ['text/markdown', 'string', 'string']);
    for (const n of exp.resources) {
      const read = (await s.send('resources/read', { uri: URI(n) })).result;
      assert.equal(read.contents.length, 1);
      assert.deepEqual([read.contents[0].uri, read.contents[0].mimeType], [URI(n), 'text/markdown']);
      assert.equal(read.contents[0].text, skillText(n));
    }
    for (const n of ['core', 'docx', 'xlsx'].filter(x => !exp.resources.includes(x))) {
      const r = await s.send('resources/read', { uri: URI(n) });
      assert.equal(r.error.code, -32002, `${profile}: ${n} is not served`);
    }
    await s.end();
  });
}

test('full: instructions point at both format resources by their exact URIs', async () => {
  const s = session('full');
  const init = (await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } })).result;
  assert.ok(init.instructions.includes(URI('docx')) && init.instructions.includes(URI('xlsx')));
  await s.end();
});

test('resources/read: an unknown URI is a named JSON-RPC error, a missing uri is invalid params', async () => {
  const s = session('full');
  await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } });
  const unknown = await s.send('resources/read', { uri: 'euro-office://skills/nope' });
  assert.equal(unknown.error.code, -32002);
  assert.match(unknown.error.message, /Resource not found: euro-office:\/\/skills\/nope/);
  const missing = await s.send('resources/read', {});
  assert.equal(missing.error.code, -32602);
  await s.end();
});

test('tools/list of the full profile is unchanged: 19 tools, same wire sha as before', async () => {
  const s = session('full');
  await s.send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } });
  const list = (await s.send('tools/list', {})).result;
  assert.deepEqual(Object.keys(list), ['tools']);
  assert.equal(list.tools.length, 19);
  assert.equal(crypto.createHash('sha256').update(JSON.stringify(list)).digest('hex'), BASE_FULL_TOOLS_LIST_SHA);
  await s.end();
});

test('a server without skill files still initializes (no instructions, empty resource list)', async () => {
  const input = new PassThrough();
  const output = new PassThrough();
  const log = { info() {}, error() {}, warn() {}, debug() {} };
  const lines = [];
  output.on('data', d => lines.push(...String(d).split('\n').filter(Boolean).map(l => JSON.parse(l))));
  const done = createMcpServer({ tools: {}, info: { version: 't' }, log, input, output, skills: {} }).start();
  input.write(`${JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18' } })}\n`);
  input.write(`${JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'resources/list' })}\n`);
  await new Promise(r => setTimeout(r, 50));
  input.end();
  await done;
  assert.equal('instructions' in lines[0].result, false);
  assert.deepEqual(lines[1].result.resources, []);
});
