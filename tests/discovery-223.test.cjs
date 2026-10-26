'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const {CopilotCore,ArchiveCore,DeleteCore,ReportCore,harness,jwt,list,raw,json,id,rows,OID}=require('./helpers.cjs');
const {selectKnownRows}=require('../src/selection.js');
const KEY='m365ce.listRequestProfile.v1';
function ready(handler){const h=harness(handler);h.cache(jwt());return h;}
const latest=h=>h.core.getLogSnapshot().entries.filter(e=>e.kind==='api').at(-1);

test('explicit comparison tries auto and legacy with GET only and does not auto-select',async()=>{
 const h=ready(q=>json(q.headers.get('x-scenario')==='OfficeWebIncludedCopilot'?list([1,2]):{chats:[],result:{value:'Success'}}));
 const r=await h.core.compareListProfiles();assert.equal(r.results.length,2);assert.equal(r.results[0].idCount,0);assert.equal(r.results[1].idCount,2);
 assert.equal(r.results[0].resultStatus,'success');assert.equal(h.core.getListProfile(),'auto');assert.equal(h.calls.length,2);
 assert.ok(h.calls.every(q=>q.method==='GET'&&q.request.MaxReturnedChatsCount===20));assert.equal(h.env.localStorage.getItem(KEY),null);
});
test('profile choice survives a new core on the same site storage',()=>{
 const h=harness();h.core.setListProfile('legacy-2.0.3');assert.equal(h.env.localStorage.getItem(KEY),'legacy-2.0.3');
 const again=CopilotCore.create(h.env);assert.equal(again.getListProfile(),'legacy-2.0.3');
});
test('unrecognized stored preference falls back to auto',()=>{
 const h=harness();h.env.localStorage.setItem(KEY,'DELETE_ALL');assert.equal(CopilotCore.create(h.env).getListProfile(),'auto');
});
test('blocked localStorage never breaks in-tab profile selection',()=>{
 const h=harness();h.env.localStorage={getItem(){throw Error('blocked')},setItem(){throw Error('blocked')}};
 const c=CopilotCore.create(h.env);c.setListProfile('legacy-2.0.3');assert.equal(c.getListProfile(),'legacy-2.0.3');
});
test('comparison restores and does not overwrite a saved legacy preference',async()=>{
 const h=ready(()=>json({chats:[]}));h.core.setListProfile('legacy-2.0.3');await h.core.compareListProfiles();
 assert.equal(h.core.getListProfile(),'legacy-2.0.3');assert.equal(h.env.localStorage.getItem(KEY),'legacy-2.0.3');
 assert.equal(h.core.diagnostics().listCoverage,'unknown');
});
test('comparison can return two empty outcomes without declaring account empty',async()=>{
 const h=ready(()=>json({chats:[],hasMore:false}));const r=await h.core.compareListProfiles();
 assert.ok(r.results.every(x=>x.outcome==='empty-unverified'));assert.equal(r.accountHistory,'unknown');assert.equal(h.calls.length,2);
});
test('comparison stops after HTTP 401, never probes the second profile with rejected auth',async()=>{
 const h=ready(()=>json({},401));const r=await h.core.compareListProfiles();assert.equal(h.calls.length,1);assert.equal(r.results.length,1);
 assert.equal(r.results[0].errorCode,'AUTHENTICATION_REQUIRED');assert.equal(h.core.getListProfile(),'auto');
});
test('comparison stops on HTTP 403 rather than changing profile around a policy error',async()=>{
 const h=ready(()=>json({},403));const r=await h.core.compareListProfiles();assert.equal(r.results.length,1);assert.equal(h.calls.length,1);assert.equal(r.results[0].errorCode,'HTTP_403');
});
test('comparison stops on JSON application authentication error with HTTP 200',async()=>{
 const h=ready(()=>json({chats:[],result:{value:'Unauthorized'}}));const r=await h.core.compareListProfiles();
 assert.equal(r.results[0].httpStatus,200);assert.equal(r.results[0].errorCode,'API_AUTHENTICATION_ERROR');assert.equal(r.results.length,1);
});
test('comparison stops after a cancellation before the next profile',async()=>{
 const h=ready(()=>json({chats:[]}));await assert.rejects(h.core.compareListProfiles({shouldStop:()=>h.calls.length>=1}),e=>e.code==='CANCELLED');
 assert.equal(h.calls.length,1);assert.equal(h.core.getListProfile(),'auto');
});
test('concurrent comparison and preference changes are blocked',async()=>{
 let release,entered;const started=new Promise(r=>entered=r);const waiting=new Promise(r=>release=r);const h=ready(async()=>{entered();await waiting;return json({chats:[]});});
 const p=h.core.compareListProfiles();await started;
 await assert.rejects(h.core.compareListProfiles(),e=>e.code==='COMPARISON_BUSY');assert.throws(()=>h.core.setListProfile('legacy-2.0.3'),e=>e.code==='COMPARISON_BUSY');
 release();await p;
});
test('account switch in a comparison discards its results and restores selected profile',async()=>{
 const h=ready(q=>{h.setIdentity({objectId:OID,tenantId:'99999999-9999-4999-8999-999999999999'});return json({chats:[]});});
 h.core.setListProfile('legacy-2.0.3');await assert.rejects(h.core.compareListProfiles(),e=>e.code==='ACCOUNT_CHANGED');
 assert.equal(h.core.getListProfile(),'legacy-2.0.3');assert.equal(h.calls.length,1);
});
test('result status evidence logs recognized enums but never arbitrary result.message',async()=>{
 const secret='Private message jane@example.invalid Bearer OPAQUE_SECRET';const h=ready(()=>json({chats:[],result:{value:'Success',message:secret}}));
 await h.core.fetchChats();const log=latest(h);assert.equal(log.resultStatus,'success');assert.equal(log.resultMessagePresent,true);
 assert.equal(log.resultMessageLength,secret.length);assert.ok(!JSON.stringify(h.core.getLogSnapshot()).includes(secret));
});
test('unrecognized result.value and result.message are not exported',async()=>{
 const h=ready(()=>json({chats:[],result:{value:'PRIVATE_PROTOCOL_STRING',message:'PRIVATE_NAME'}}));await h.core.fetchChats();
 assert.equal(latest(h).resultStatus,'other');assert.ok(!JSON.stringify(h.core.getLogSnapshot()).includes('PRIVATE'));
});
for(const value of ['NotFound','UserNotFound','ConversationNotFound','InvalidRequest','InvalidArgument','NotSupported','LicenseRequired']){
 test('HTTP 200 known non-success result '+value+' is not an empty success',async()=>{
  const h=ready(()=>json({chats:[],result:{value}}));await assert.rejects(h.core.fetchChats(),e=>e.code==='API_APPLICATION_ERROR');
  assert.equal(latest(h).resultStatus,value.toLowerCase());assert.equal(latest(h).status,200);
 });
}
test('audit cannot be injected with arbitrary resultStatus or raw protocol text',()=>{
 const h=harness();h.core.addLog({resultStatus:'PRIVATE_X',resultMessage:'PRIVATE_Y',resultMessageLength:-1});
 assert.ok(!JSON.stringify(h.core.getLogSnapshot()).includes('PRIVATE'));assert.equal(h.core.getLogSnapshot().entries[0].resultMessageLength,undefined);
});
test('selected 49 known-ID review needs no GetChats, fetches each and requires >10 review',async()=>{
 const h=ready(q=>q.op==='GetConversation'?json(raw(q.request.conversationId,q.request.conversationId===id(1)?13:2)):json({chats:[]}));
 const session=DeleteCore.createSession({getAccountGuard:()=>h.core.getAccountGuard(),assertAccountGuard:g=>h.core.assertAccountGuard(g),
  fetchConversation:cid=>h.core.fetchConversation(cid),createRecord:(r,s)=>ArchiveCore.createRecord(r,s,{source:'api'}),
  deleteConversation:(cid,o)=>h.core.deleteConversation(cid,o)},{spacingMs:0});
 const result=await session.prepare(rows(Array.from({length:49},(_,i)=>i+1)),{mode:'direct',coverage:'unknown'});
 assert.equal(result.phase,'review');assert.equal(result.total,49);assert.equal(result.targets[0].count,13);
 assert.equal(h.calls.filter(q=>q.op==='GetChats').length,0);assert.equal(h.calls.filter(q=>q.method==='POST').length,0);
 assert.throws(()=>session.confirmFirst());session.approve(id(1));session.confirmFirst();assert.equal(h.calls.filter(q=>q.method==='POST').length,0);
 assert.throws(()=>session.confirmFinal({phrase:'PRUNE 49'}));
});
test('failed count in selected-ID review blocks deletion and does not coerce Unknown to zero',async()=>{
 const h=ready(q=>q.request.conversationId===id(2)?json({},404):json(raw(q.request.conversationId)));
 const session=DeleteCore.createSession({getAccountGuard:()=>h.core.getAccountGuard(),assertAccountGuard:g=>h.core.assertAccountGuard(g),
  fetchConversation:cid=>h.core.fetchConversation(cid),createRecord:(r,s)=>ArchiveCore.createRecord(r,s,{source:'api'}),
  deleteConversation:(cid,o)=>h.core.deleteConversation(cid,o)},{spacingMs:0});
 const r=await session.prepare(rows([1,2]),{mode:'direct'});assert.equal(r.phase,'blocked');assert.equal(r.targets[1].count,null);
 assert.throws(()=>session.confirmFirst());assert.equal(h.calls.filter(q=>q.method==='POST').length,0);
});
test('known-ID selection returns only currently live rows without expanding the scope',()=>{
 const live=rows([1,2]),archive={id:id(3),key:'archive:3',record:raw(3)};
 const input=[live[0],archive,live[1]],selected=selectKnownRows(input);
 assert.deepEqual(selected,live);assert.deepEqual(input,[live[0],archive,live[1]]);
 input.push(...rows([4]));assert.deepEqual(selected.map(r=>r.id),[id(1),id(2)]);
});
test('ReportCore sanitizer preserves recognized result evidence but rejects arbitrary values',()=>{
 const logs=ReportCore.sanitizeLogs({entries:[{resultStatus:'success',resultMessagePresent:true,resultMessageLength:42},{resultStatus:'SECRET',resultMessage:'SECRET'}]});
 assert.equal(logs.entries[0].resultStatus,'success');assert.equal(logs.entries[0].resultMessageLength,42);assert.ok(!JSON.stringify(logs).includes('SECRET'));
});
