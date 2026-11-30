'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {parseDocument,selectMessages,combineDocuments,importDocuments}=require('../src/document.js');
const doc=()=>({format:'isc4-chat-document',schemaVersion:1,id:'chatgpt:one',provider:'chatgpt',title:'Example',url:'https://chatgpt.com/c/one',coverage:{messages:'visible-only',history:'unknown'},messages:[{id:'u',role:'user',blocks:[{type:'markdown',text:'question'}]},{id:'a',role:'assistant',blocks:[{type:'code',language:'js',text:'const x = 1;'}]}]});
test('document parsing preserves blocks and rejects executable asset URLs',()=>{
  const input=doc();assert.equal(parseDocument(input).messages[1].blocks[0].text,'const x = 1;');
  input.messages[1].blocks=[{type:'image',url:'javascript:alert(1)'}];assert.throws(()=>parseDocument(input),e=>e.code==='INVALID_ASSET_URL');
});
test('selection preserves original order and cannot silently expand unknown IDs',()=>{
  assert.deepEqual(selectMessages(doc(),['a','u']).messages.map(m=>m.id),['u','a']);
  assert.throws(()=>selectMessages(doc(),['missing']),e=>e.code==='INVALID_SELECTION');
});
test('selected document never retains full raw payload outside chosen messages',()=>{
  const input=doc();input.raw={secret:'unselected source'};
  const selected=selectMessages(input,['a']);assert.equal(selected.raw,undefined);assert.equal(selected.messages.length,1);
  assert.equal(input.raw.secret,'unselected source');
});
test('combining deduplicates origin IDs and retains separate provider identity',()=>{
  const a=doc(),b=doc();b.provider='claude';const merged=combineDocuments([a,a,b]);
  assert.equal(merged.messages.length,4);assert.equal(merged.messages[2].origin.provider,'claude');assert.equal(merged.raw.length,3);
});
test('legacy ChatGPT mapping and Markdown import enter the same document schema',async()=>{
  const imported=await importDocuments({id:'one',title:'Old',mapping:{root:{parent:null,children:[],message:{id:'m',author:{role:'assistant'},content:{parts:['retained']}}}}});
  assert.equal(imported[0].provider,'chatgpt');assert.equal(imported[0].messages[0].blocks[0].text,'retained');
  const md=await importDocuments('# Heading\n\ntext',{filename:'note.md'});assert.equal(md[0].provider,'local');
});
test('duplicate IDs and unsupported blocks fail at document boundary',()=>{
  const d=doc();d.messages[1].id='u';assert.throws(()=>parseDocument(d),e=>e.code==='DUPLICATE_MESSAGE');
  d.messages[1].id='a';d.messages[1].blocks=[{type:'script',text:'evil'}];assert.throws(()=>parseDocument(d),e=>e.code==='UNSUPPORTED_BLOCK');
});
test('nested collections deduplicate original messages and preserve their provenance',()=>{
 const a=doc(),b={...doc(),id:'claude:two',provider:'claude'};
 const first=combineDocuments([a,b]);const nested=combineDocuments([first,a,b]);
 assert.equal(nested.messages.length,4);
 assert.deepEqual(nested.messages.map(message=>message.origin),first.messages.map(message=>message.origin));
 assert.equal(nested.messages[0].origin.documentId,a.id);
 assert.equal(nested.messages[2].origin.provider,'claude');
});
