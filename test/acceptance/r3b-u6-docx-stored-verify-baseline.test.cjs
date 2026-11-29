'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const { runDocxStoredContentVerify }=require('../../src/server/docx-write-tools.cjs');

const v=(verify=true)=>({fileId:'101',task:{verifyStoredContent:verify,steps:[]}});
const receipt=state=>({persistence:{state},preservation:{scope:'FULL',notProven:['pre-existing-gap']}});
const noAccess=()=>{throw Error('verification must not touch driver, broker, or gate on this path');};
const base={configSource:{getEditorConfig:noAccess},createDriver:noAccess,loadPlaywright:noAccess,gate:{tryEnter:noAccess},now:()=>17};

test('R3b U6 baseline: DOCX verify is opt-in and does not access storage otherwise',async()=>{
  assert.equal(await runDocxStoredContentVerify({...base,v:v(false),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'}),null);
});
test('R3b U6 baseline: unconfirmed save yields NOT_APPLICABLE before any broker access',async()=>{
  for(const state of ['NONE','FAILED',null]){
    const actual=await runDocxStoredContentVerify({...base,v:v(),r:receipt(state),preKey:'old'});
    assert.deepEqual(actual,{status:'NOT_APPLICABLE',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap'],overheadMs:0,failureReason:'no-confirmed-save:'+(state||'none')});
  }
});
test('R3b U6 baseline: no supported DOCX target yields UNCERTAIN before key rotation',async()=>{
  const actual=await runDocxStoredContentVerify({...base,v:v(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'});
  assert.deepEqual(actual,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap'],overheadMs:0,failureReason:'read-incomplete'});
});

test('R3b U6 baseline: unsupported DOCX steps retain skipped reasons and never open a session',async()=>{
  const task={fileId:'101',task:{verifyStoredContent:true,steps:[{intent:'insert_table'},{intent:'set_page_setup'}]}};
  const actual=await runDocxStoredContentVerify({...base,v:task,r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'});
  assert.deepEqual(actual,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap','insert_table-verify-not-implemented','set_page_setup-verify-not-implemented'],overheadMs:0,failureReason:'read-incomplete'});
});
test('R3b U6 baseline: unrotated document key is UNCERTAIN, no admission or READ driver',async()=>{
  const task={fileId:'101',task:{verifyStoredContent:true,steps:[{intent:'rewrite_paragraph',text:'hello'}]}};
  let time=0,configCalls=0;
  const actual=await runDocxStoredContentVerify({...base,v:task,r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',now:()=>time,
    configSource:{async getEditorConfig(){configCalls++;return {document:{key:'old'}};}},
    keyRotation:{timeoutMs:20,pollMs:10,now:()=>time,wait:async ms=>{time+=ms;}}});
  assert.equal(configCalls,3);
  assert.deepEqual(actual,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap'],overheadMs:20,failureReason:'key-not-rotated'});
});
test('R3b U6 baseline: admission refusal after key rotation is UNCERTAIN and never creates READ driver',async()=>{
  const task={fileId:'101',task:{verifyStoredContent:true,steps:[{intent:'rewrite_paragraph',text:'hello'}]}};
  const actual=await runDocxStoredContentVerify({...base,v:task,r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    configSource:{async getEditorConfig(){return {document:{key:'new'}};}},
    gate:{tryEnter(){return null;}}});
  assert.deepEqual(actual,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap'],overheadMs:0,failureReason:'open-failed'});
});
test('R3b U6 baseline: failed READ open releases the separately acquired lease',async()=>{
  const task={fileId:'101',task:{verifyStoredContent:true,steps:[{intent:'rewrite_paragraph',text:'hello'}]}};
  const events=[];
  const actual=await runDocxStoredContentVerify({...base,v:task,r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    configSource:{async getEditorConfig(){events.push('rotation');return {document:{key:'new'}};}},
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver(format){events.push('create:'+format);return {async open(args){events.push('open:'+args.operation);return {ok:false};}};}});
  assert.deepEqual(events,['rotation','enter','create:docx','track','open:READ','release']);
  assert.deepEqual(actual,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'FULL',notProven:['pre-existing-gap'],overheadMs:0,failureReason:'open-failed'});
});
