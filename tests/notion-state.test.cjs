const {test} = require('node:test');
const assert = require('node:assert/strict');
const {createNotionState, DEFAULT_NOTION_PARENT} = require('../extension/notion-state.js');
function storage() {
  const data = {};
  return {data, async get(keys) {return Object.fromEntries((Array.isArray(keys)?keys:[keys]).map(key=>[key,data[key]]));},
    async set(value) {Object.assign(data,value);}, async remove(keys) {for(const key of Array.isArray(keys)?keys:[keys])delete data[key];}};
}
function harness() {
  const local=storage(), session=storage(), calls=[]; let failure=0;
  const state=createNotionState({local,session,fetch:async(url,init)=>{
    calls.push({url,init});
    if(failure)return Response.json({}, {status:failure});
    if(url.endsWith('users/me'))return Response.json({object:'user',type:'bot',id:DEFAULT_NOTION_PARENT,name:'TEST connection',bot:{workspace_name:'TEST workspace'}});
    return Response.json({object:'page',id:DEFAULT_NOTION_PARENT});
  }});
  return {state,local,session,calls,fail(status){failure=status;}};
}
test('destination lock persists independently of browser session and blocks mismatched writes',async()=>{
  const h=harness();
  await h.state.lock(DEFAULT_NOTION_PARENT,true);
  await h.state.configure('test-only-token');
  assert.equal((await h.state.status()).connected,true);
  await h.state.disconnect();
  const status=await h.state.status();
  assert.equal(status.destination.locked,true);assert.equal(status.connected,false);
  assert.equal(h.local.data['isc4.notion.token'],undefined);
  await assert.rejects(h.state.preflight('11111111-1111-4111-8111-111111111111'),/locked/);
  assert.equal(h.calls.filter(call=>call.init.method==='POST').length,0);
});
test('configure verifies token, preflight catches unavailable destination before any write',async()=>{
  const h=harness();h.fail(401);
  await assert.rejects(h.state.configure('invalid'),error=>error.status===401);
  assert.equal((await h.state.status()).connected,false);
  h.fail(0);await h.state.configure('test-only-token');
  await h.state.preflight(DEFAULT_NOTION_PARENT);
  h.fail(404);await assert.rejects(h.state.create({parentPageId:DEFAULT_NOTION_PARENT,title:'TEST',markdown:'body'}),error=>error.status===404);
  assert.equal((await h.state.status()).connected,true);
  h.fail(401);await assert.rejects(h.state.preflight(DEFAULT_NOTION_PARENT),error=>error.status===401);
  assert.equal((await h.state.status()).connected,false);
  assert.equal(h.calls.filter(call=>call.init.method==='POST').length,0);
});
test('changing connection after preview prevents create under a different account',async()=>{
 const h=harness();await h.state.configure('test-only-token');
 await assert.rejects(h.state.create({parentPageId:DEFAULT_NOTION_PARENT,connectionId:'22222222-2222-4222-8222-222222222222',title:'TEST',markdown:'body'}),/connection changed/);
 assert.equal(h.calls.filter(call=>call.init.method==='POST').length,0);
});
test('create uses the same client token that passed identity and parent preflight',async()=>{
 const local=storage(),session=storage(),authorizations=[];let creating=false;
 const state=createNotionState({local,session,fetch:async(url,init)=>{
  authorizations.push(init.headers.Authorization);
  if(url.endsWith('users/me'))return Response.json({object:'user',type:'bot',id:DEFAULT_NOTION_PARENT,name:'TEST',bot:{}});
  if(creating&&init.method==='GET')await session.set({'isc4.notion.token':'another-token'});
  return Response.json({object:'page',id:DEFAULT_NOTION_PARENT});
 }});
 await state.configure('verified-token');creating=true;await state.create({parentPageId:DEFAULT_NOTION_PARENT,title:'TEST',markdown:'body',connectionId:DEFAULT_NOTION_PARENT});
 assert.deepEqual(authorizations,Array(5).fill('Bearer verified-token'));
});
test('valid token with inaccessible destination connects but returns actionable access failure without write',async()=>{
 const local=storage(),session=storage(),methods=[];
 const state=createNotionState({local,session,fetch:async(url,init)=>{
  methods.push(init.method);return url.endsWith('users/me')?Response.json({object:'user',type:'bot',id:DEFAULT_NOTION_PARENT,name:'TEST',bot:{}}):Response.json({},{status:404});
 }});
 const result=await state.configure('test-only-token');assert.equal(result.connected,true);assert.equal(result.destinationError.code,'object_not_found');
 assert.deepEqual(methods,['GET','GET']);assert.equal((await state.status()).connected,true);
});
