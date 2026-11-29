'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
const read=p=>fs.readFileSync(path.join(root,p),'utf8');
const xlsx=read('src/server/write-tools.cjs');
const docx=read('src/server/docx-write-verify.cjs'); // R3b U8: the DOCX stored-content verifier's own module
const shared=read('src/server/write-stored-verify.cjs');

test('R3b U6: both stored-content verifiers delegate receipt projection to one shared module',()=>{
  for(const [label,source,fn] of [['xlsx',xlsx,'runStoredContentVerify'],['docx',docx,'runDocxStoredContentVerify']]){
    assert.match(source,/require\(['"]\.\/write-stored-verify\.cjs['"]\)/,label);
    const start=source.indexOf('async function '+fn+'(');
    assert.ok(start>=0,label+' function missing');
    const end=source.indexOf('\n}',start);
    assert.ok(end>start,label+' function boundary missing');
    const body=source.slice(start,end+2);
    assert.match(body,/storedVerifyEnvelope\(r\)/,label);
    assert.match(body,/resolved\('MISMATCH', overheadMs, skipped, diffs\)/,label);
    assert.match(body,/resolved\('VERIFIED', overheadMs, skipped\)/,label);
    assert.match(body,/unresolved\('UNCERTAIN', 'read-incomplete'/,label);
    assert.doesNotMatch(body,/const inheritedNotProven\s*=/,label+' duplicated receipt state');
    assert.doesNotMatch(body,/stored-poststate-mismatch:/,label+' duplicated mismatch prefix');
  }
});
test('R3b U6: shared receipt module stays format-free and cannot import execution or READ',()=>{
  assert.doesNotMatch(shared,/\brequire\s*\(/);
  assert.doesNotMatch(shared,/\b(?:readOnce|validateReadRequest|awaitKeyRotation)\s*\(/);
  assert.match(shared,/stored-poststate-mismatch:/);
});
test('R3b U6: format-specific READ and key rotation stay local; gate/driver lifecycle is shared',()=>{
  for(const [label,source,fn] of [['xlsx',xlsx,'runStoredContentVerify'],['docx',docx,'runDocxStoredContentVerify']]){
    const start=source.indexOf('async function '+fn+'('),end=source.indexOf('\n}',start);
    const body=source.slice(start,end+2);
    for(const marker of ['awaitKeyRotation(', 'withStoredVerifyRead(', 'readOnce(']){
      assert.ok(body.includes(marker),label+' missing '+marker);
    }
    assert.equal(body.includes('gate.tryEnter()'),false); assert.equal(body.includes('lease.track(driver)'),false); assert.equal(body.includes('lease.release()'),false);
  }
  for(const marker of ['gate.tryEnter()', 'lease.track(driver)', 'driver.open(', 'driver.close()', 'lease.release()']){
    assert.ok(shared.includes(marker),'shared lifecycle missing '+marker);
  }
});
