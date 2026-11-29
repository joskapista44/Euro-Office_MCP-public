'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const source=fs.readFileSync(path.resolve(__dirname,'../../bin/euro-office-mcp.cjs'),'utf8');

test('FULL/default/DOCX early adapter preload precedes product-status import',()=>{
  const guard=source.indexOf("if (cliProfileForPreload === 'full' || cliProfileForPreload === 'docx')");
  const docx=source.indexOf("require('../src/adapters/docx/intents.cjs')",guard);
  const docxCaps=source.indexOf("require('../src/adapters/docx/capabilities.cjs')",guard);
  const xlsx=source.indexOf("require('../src/adapters/xlsx/adapter.cjs')",guard);
  const product=source.indexOf("require('../src/server/product-status.cjs')");
  assert.ok(guard>=0 && guard<docx && docx<docxCaps && docxCaps<xlsx && xlsx<product);
  assert.match(source,/cliProfileIndex\s*<\s*0\s*\?\s*'full'/);
});
test('CORE and XLSX profiles do not preload adapters in the CLI guard',()=>{
  assert.match(source,/if \(cliProfileForPreload === 'full' \|\| cliProfileForPreload === 'docx'\) \{/);
  assert.doesNotMatch(source,/if \(cliProfileForPreload !== 'core'\)/);
});

test('repeated --profile uses last occurrence, consistent with parseArgs',()=>{
  assert.match(source,/process\.argv\.lastIndexOf\('--profile'\)/);
  assert.doesNotMatch(source,/process\.argv\.indexOf\('--profile'\)/);
  assert.match(source,/const cliProfileForPreload = cliProfileIndex < 0 \? 'full' : process\.argv\[cliProfileIndex \+ 1\]/);
});
