'use strict';
// R3b U4: the CLI load-order preload, measured on the real binary instead of its source text. `--check-config` runs
// the module top level (the preload) and exits before serving, so the loaded set at exit is exactly the preload's.
//   FULL / default: the DOCX intent catalogue, the DOCX capability catalogue, the XLSX adapter (R1c heap order) and,
//                   since U4b, the XLSX WRITE graph (write-tools.cjs) -- the measured fix for the bimodal FULL heapTotal
//   DOCX:           the two DOCX catalogues only -- no XLSX module at all
//   XLSX / CORE:    no adapter preload
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const root = path.resolve(__dirname, '../..');

const capture = profileArgs => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r3b-preload-'));
  const cap = path.join(dir, 'cap.cjs');
  fs.writeFileSync(cap, "process.on('exit',()=>{const c=Object.keys(require.cache);process.stderr.write('CAP '+JSON.stringify({xlsx:c.filter(p=>p.includes('/src/adapters/xlsx/')).length,docxIntents:c.some(p=>p.endsWith('/src/adapters/docx/intents.cjs')),docxCaps:c.some(p=>p.endsWith('/src/adapters/docx/capabilities.cjs')),writeTools:c.some(p=>p.endsWith('/src/server/write-tools.cjs'))})+'\\n');});");
  try {
    const r = cp.spawnSync(process.execPath, ['-r', cap, path.join(root, 'bin/euro-office-mcp.cjs'), '--check-config', '--config', path.join(dir, 'missing.json'), ...profileArgs], { encoding: 'utf8' });
    const line = r.stderr.split('\n').find(l => l.startsWith('CAP '));
    assert.ok(line, r.stderr);
    return JSON.parse(line.slice(4));
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
};

test('R3b U4: FULL and the default entry keep the full R1c preload, the XLSX adapter and the XLSX WRITE graph included', () => {
  for (const args of [[], ['--profile', 'full']]) {
    const c = capture(args);
    assert.equal(c.docxIntents, true, String(args));
    assert.equal(c.docxCaps, true, String(args));
    assert.ok(c.xlsx > 0, `the XLSX adapter must stay preloaded for ${args.join(' ') || 'default'}`);
    assert.equal(c.writeTools, true, `the XLSX WRITE graph is preloaded for ${args.join(' ') || 'default'}`);
  }
});

test('R3b U4: the DOCX profile preloads the DOCX catalogues and no XLSX module', () => {
  assert.deepEqual(capture(['--profile', 'docx']), { xlsx: 0, docxIntents: true, docxCaps: true, writeTools: false });
});

test('R3b U4: the XLSX and CORE profiles preload no adapter', () => {
  for (const p of ['xlsx', 'core']) assert.deepEqual(capture(['--profile', p]), { xlsx: 0, docxIntents: false, docxCaps: false, writeTools: false }, p);
});

test('R3b U4: a repeated --profile follows the last occurrence, like parseArgs', () => {
  assert.equal(capture(['--profile', 'docx', '--profile', 'full']).xlsx > 0, true);
  assert.equal(capture(['--profile', 'full', '--profile', 'docx']).xlsx, 0);
});
