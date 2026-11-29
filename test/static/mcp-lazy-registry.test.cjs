'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const {buildServerTools}=require('../../src/server/server-tools.cjs');
const {exposedTools}=require('../../src/server/tools.cjs');
const config={broker:{url:'http://127.0.0.1:1',instance:'offline'},playwright:{path:'/offline'}};
test('registry handlers are memoized and profiles only instantiate selected handlers',()=>{
  const {registry,tools}=buildServerTools({config,profile:'core',env:{}});
  assert.deepEqual(Object.keys(tools),['product_status']);
  const desc=Object.getOwnPropertyDescriptor(registry,'docx_execute_task');
  assert.equal(typeof desc.get,'function');
  assert.equal(desc.value,undefined);
  assert.strictEqual(registry.docx_read,registry.docx_read);
  assert.strictEqual(registry.docx_effective_fonts,registry.docx_effective_fonts);
});
test('full tool inventory remains in exact exposure order',()=>{
  const {tools}=buildServerTools({config,profile:'full',env:{}});
  assert.deepEqual(Object.keys(tools),exposedTools());
});
