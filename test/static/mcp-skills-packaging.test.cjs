'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname,'../..');
test('all three agent skills have discoverable YAML frontmatter',()=>{
  for(const name of ['core','docx','xlsx']){
    const s=fs.readFileSync(path.join(root,'skills',name,'SKILL.md'),'utf8');
    assert.match(s,/^---\r?\nname: euro-mcp-(core|docx|xlsx)\r?\ndescription: [^\r\n]+\r?\n---\r?\n/);
    assert.ok(s.includes('EURO-MCP'));
  }
});
test('artifact and public derivation include versioned skills',()=>{
  const builder=fs.readFileSync(path.join(root,'scripts/build-artifact.cjs'),'utf8');
  assert.match(builder,/RUNTIME_PATHS\s*=\s*\[[^\]]*'skills'/);
  // release/public/policy.json is deliberately private and absent from the derived public tree.
  // Check it only when available; public-tree acceptance verifies shipped skills independently.
  const policyPath=path.join(root,'release/public/policy.json');
  const canonicalPolicyDirectory=path.join(root,'release/public');
  if (fs.existsSync(canonicalPolicyDirectory)) {
    assert.ok(fs.existsSync(policyPath),'canonical source tree must contain release/public/policy.json');
    const policy=JSON.parse(fs.readFileSync(policyPath,'utf8'));
    assert.ok(policy.include.includes('skills/'));
    assert.ok(policy.runtimeVerbatim.includes('skills/'));
    assert.ok(policy.licences.some(x=>x.path==='skills/'&&x.spdx==='Apache-2.0'));
  }
  for(const name of ['core','docx','xlsx'])
    assert.ok(fs.existsSync(path.join(root,'skills',name,'SKILL.md')));
});
