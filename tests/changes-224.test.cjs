'use strict';
const test=require('node:test'),assert=require('node:assert/strict');
const {DeleteCore,QuickPruneCore,remainingReviewRows,CopilotCore,harness,jwt,json,list,raw,id,rows,deletionHarness,fault,NOW}=require('./helpers.cjs');
function drifting({policy='stop',changed=7,count=13,kind='text',mode='direct',postError}={}) {
 const reads=new Map(),posts=[],events=[];
 const d=deletionHarness({fetchConversation:async cid=>{
  const n=(reads.get(cid)||0)+1;reads.set(cid,n);const r=raw(cid,2);
  if(n>1&&cid===id(changed)){
   if(kind==='text') r.messages[0].text='CHANGED_PRIVATE_TEXT';
   if(kind==='title') r.chatName='CHANGED_PRIVATE_TITLE';
   if(kind==='append') r.messages.push({messageId:'extra',author:'bot',text:'extra'});
   if(kind==='metadata') r.messages[0].metadata={traceId:'CHANGED_PRIVATE_TRACE'};
  } return r;
 },deleteConversation:async cid=>{posts.push(cid);if(postError)throw postError;return {conversationId:cid,outcome:'accepted',verified:false};},onEvent:e=>events.push(e)});
 return {...d,posts,reads,events,async ready(){await d.session.prepare(rows(Array.from({length:count},(_,i)=>i+1)),{mode});if(policy==='skip')d.session.setChangePolicy('skip');d.session.confirmFirst();if(mode==='backup')await d.session.prepareBackup();d.session.confirmFinal({phrase:d.session.snapshot().phrase,backupSaved:true,scopeAcknowledged:true});}};
}
test('default strict guard stops at item 7 of 13 and retains later items',async()=>{
 const d=drifting();await d.ready();const r=await d.session.execute();
 assert.equal(r.phase,'stopped');assert.equal(r.accepted,6);assert.equal(r.failed,1);assert.equal(r.notAttempted,6);assert.equal(r.skippedChanged,0);
 assert.deepEqual(d.posts,Array.from({length:6},(_,i)=>id(i+1)));assert.equal(r.targets[6].changeEvidence.beforeRecordCount,2);
 assert.equal(r.results.at(-1).postSent,false);assert.equal(r.errorCode,'CONTENT_CHANGED');
});
test('explicit skip policy finishes 12 unchanged of 13; changed chat never reaches DELETE',async()=>{
 const d=drifting({policy:'skip'});await d.ready();const r=await d.session.execute();
 assert.equal(r.phase,'completed');assert.equal(r.accepted,12);assert.equal(r.failed,1);assert.equal(r.skippedChanged,1);assert.equal(r.notAttempted,0);
 assert.ok(!d.posts.includes(id(7)));assert.equal(new Set(d.posts).size,12);assert.equal(r.results.find(x=>x.conversationId===id(7)).postSent,false);
});
for(const kind of ['title','metadata','append'])test('no silent ignore of changed '+kind,async()=>{
 const d=drifting({policy:'skip',kind});await d.ready();const r=await d.session.execute();assert.equal(r.skippedChanged,1);assert.ok(!d.posts.includes(id(7)));
 if(kind==='append') assert.equal(r.targets[6].changeEvidence.afterRecordCount,3);
});
test('change policy cannot be altered after first confirmation',async()=>{
 const d=deletionHarness();await d.session.prepare(rows());d.session.confirmFirst();assert.throws(()=>d.session.setChangePolicy('skip'),e=>e.code==='INVALID_PHASE');
});
test('execute options cannot silently enable skip after review',async()=>{
 const d=drifting();await d.ready();const r=await d.session.execute({skipChanged:true,changePolicy:'skip'});assert.equal(r.phase,'stopped');assert.equal(r.accepted,6);
});
test('skip mode still needs two confirmations',async()=>{
 const d=deletionHarness();await d.session.prepare(rows());d.session.setChangePolicy('skip');await assert.rejects(d.session.execute());assert.equal(d.posts.length,0);
});
test('skip mode still requires individual >10 approval',async()=>{
 const d=deletionHarness({fetchConversation:async cid=>raw(cid,13)});await d.session.prepare(rows());d.session.setChangePolicy('skip');assert.throws(()=>d.session.confirmFirst(),e=>e.code==='REVIEW_REQUIRED');assert.equal(d.posts.length,0);
});
for(const code of ['AUTHENTICATION_REQUIRED','ACCOUNT_CHANGED','HTTP_403','NETWORK_ERROR'])test('skip never continues across '+code,async()=>{
 let reads=0;const d=deletionHarness({fetchConversation:async cid=>{if(++reads===5)throw fault(code,code==='HTTP_403'?403:null);return raw(cid);}});
 await d.session.prepare(rows([1,2,3]));d.session.setChangePolicy('skip');d.session.confirmFirst();d.session.confirmFinal({phrase:'DELETE 3'});
 const r=await d.session.execute();assert.equal(r.phase,'stopped');assert.equal(r.accepted,1);assert.equal(r.skippedChanged,0);assert.equal(d.posts.length,1);
});
test('uncertain POST is never retried and stops skip-mode batch',async()=>{
 const d=drifting({policy:'skip',postError:Error('lost response')});await d.ready();const r=await d.session.execute();
 assert.equal(d.posts.length,1);assert.equal(r.unknown,1);assert.equal(r.notAttempted,12);assert.equal(r.results[0].postSent,null);
});
test('backup skip preserves original complete backup and still retains changed item',async()=>{
 const d=drifting({policy:'skip',mode:'backup'});await d.ready();assert.equal(d.backups.length,1);assert.equal(d.backups[0].length,13);
 const r=await d.session.execute();assert.equal(r.accepted,12);assert.equal(r.skippedChanged,1);assert.equal(d.backups.length,1);
});
test('difference evidence contains paths/types/counts but no text values or arbitrary key names',()=>{
 const a={conversation:raw()}, b=JSON.parse(JSON.stringify(a));b.conversation.messages[0].text='MY_SECRET_TEXT';
 b.conversation.messages[1]['private-key-secret']={foo:'private-value'};
 const e=DeleteCore.describeChanges(a,b),str=JSON.stringify(e);assert.ok(str.includes('messages[0].text'));
 assert.ok(!/MY_SECRET|private-key-secret|private-value/.test(str));assert.equal(e.titleChanged,false);assert.equal(e.messagesChanged,true);
});
test('difference evidence is bounded',()=>{
 const a={conversation:raw(1,100)},b=JSON.parse(JSON.stringify(a));b.conversation.messages.forEach(m=>m.text='changed');
 const e=DeleteCore.describeChanges(a,b);assert.equal(e.paths.length,40);assert.equal(e.diffTruncated,true);
});
test('object-key ordering alone is not a content change',async()=>{
 let n=0;const d=deletionHarness({fetchConversation:async cid=>{n++;const r=raw(cid);if(n>1)r.messages=r.messages.map(m=>({text:m.text,author:m.author,messageId:m.messageId}));return r;}});
 await d.session.prepare(rows());d.session.confirmFirst();d.session.confirmFinal({phrase:'DELETE 1'});assert.equal((await d.session.execute()).accepted,1);
});
for(const mode of ['prune','known-prune'])test('selected deletion rejects removed '+mode+' mode before any read',async()=>{
 const d=deletionHarness();
 await assert.rejects(d.session.prepare(rows([1,2]),{mode,coverage:'complete'}),e=>e.code==='INVALID_MODE');
 assert.equal(d.reads.length,0);assert.equal(d.posts.length,0);assert.equal(d.backups.length,0);
});
test('known-ID prune deletes only frozen IDs without content reads or list API',async()=>{
 const h=harness(q=>q.op==='GetConversation'?json(raw(q.request.conversationId)):q.op==='DeleteConversation'?new Response(null,{status:204}):json({chats:[]}));h.cache(jwt());
 const s=QuickPruneCore.createSession({getAccountGuard:()=>h.core.getAccountGuard(),assertAccountGuard:g=>h.core.assertAccountGuard(g),deleteConversation:(cid,o)=>h.core.deleteConversation(cid,o)},{spacingMs:0});
 const p=await s.prepare(rows([1,2]),{scope:'known-ids-only',coverage:'complete'});assert.equal(p.coverage,'unknown');assert.equal(p.scope,'known-ids-only');
 await assert.rejects(s.execute(),e=>e.code==='INVALID_PHASE');assert.equal(h.calls.length,0);s.accept();assert.equal((await s.execute()).accepted,2);
 assert.equal(h.calls.filter(q=>q.op==='GetChats').length,0);assert.equal(h.calls.filter(q=>q.op==='GetConversation').length,0);assert.equal(h.calls.filter(q=>q.method==='POST').length,2);
 assert.deepEqual(h.calls.flatMap(q=>q.request.conversationIdsToDelete),[id(1),id(2)]);
});
test('experimental no-thread profile changes only list filter vs legacy',async()=>{
 const h=harness(q=>json(q.request.threadType?{chats:[]}:list([1,2])));h.cache(jwt());
 h.core.setListProfile('legacy-2.0.3');const r=await h.core.compareListProfiles({profiles:['no-thread-filter']});
 assert.equal(r.results[0].idCount,2);assert.equal(h.core.getListProfile(),'legacy-2.0.3');assert.equal(h.calls.length,1);const q=h.calls[0];
 assert.equal(q.request.threadType,undefined);assert.equal(q.request.source,'officeweb');assert.equal(q.headers.get('x-scenario'),'OfficeWebIncludedCopilot');assert.ok(q.headers.get('x-variants'));assert.equal(q.method,'GET');
 assert.equal(h.core.getLogSnapshot().entries.find(e=>e.kind==='api').requestThreadType,'absent');
});
test('no-thread profile persists but does not change GetConversation',async()=>{
 const h=harness();h.cache(jwt());h.core.setListProfile('no-thread-filter');const c=CopilotCore.create(h.env,{now:()=>NOW});assert.equal(c.getListProfile(),'no-thread-filter');
 await c.fetchConversation(id(1));assert.equal(h.calls[0].op,'GetConversation');assert.equal(h.calls[0].headers.get('x-scenario'),'OfficeWeb');
});
test('comparison still stops on 403 with experimental profiles',async()=>{
 const h=harness(()=>json({},403));h.cache(jwt());const r=await h.core.compareListProfiles({profiles:['legacy-2.0.3','no-thread-filter']});assert.equal(h.calls.length,1);assert.equal(r.results.length,1);
});
test('local list result text is inspectable but absent from logs and diag',async()=>{
 const h=harness(()=>json({chats:[],result:{value:'Success',message:'PRIVATE_DIAGNOSTIC Bearer OPAQUE_SECRET'}}));h.cache(jwt());await h.core.fetchChats();
 const v=h.core.getLocalListResults();assert.equal(v.length,1);assert.ok(v[0].resultMessage.includes('PRIVATE_DIAGNOSTIC'));assert.ok(!v[0].resultMessage.includes('OPAQUE_SECRET'));
 assert.ok(!JSON.stringify(h.core.getLogSnapshot()).includes('PRIVATE_DIAGNOSTIC'));assert.ok(!JSON.stringify(h.core.diagnostics()).includes('PRIVATE_DIAGNOSTIC'));
 v[0].resultMessage='tampered';assert.notEqual(h.core.getLocalListResults()[0].resultMessage,'tampered');
});
test('local result inspection clears on account switch',async()=>{
 const h=harness(()=>json({chats:[],result:{value:'Success',message:'PRIVATE_DIAGNOSTIC'}}));h.cache(jwt());await h.core.fetchChats();
 h.setIdentity({objectId:'99999999-9999-4999-8999-999999999999',tenantId:'22222222-2222-4222-8222-222222222222'});assert.equal(h.core.getLocalListResults().length,0);
});
test('live log now accepts per-record change counts and no raw difference objects',()=>{
 const h=harness();h.core.addLog({operation:'DeleteReview',errorCode:'CONTENT_CHANGED',beforeRecordCount:13,afterRecordCount:14,changedPathCount:2,postSent:false,changeEvidence:{text:'PRIVATE'},paths:['PRIVATE']});
 const e=h.core.getLogSnapshot().entries[0];assert.equal(e.errorCode,'CONTENT_CHANGED');assert.equal(e.afterRecordCount,14);assert.equal(e.postSent,false);assert.ok(!JSON.stringify(e).includes('PRIVATE'));
});
test('remaining UI review excludes accepted and uncertain results by construction',()=>{
 const targets=rows([1,2,3,4]).map(r=>({...r,title:r.id}));
 const r=remainingReviewRows({targets,results:[{conversationId:id(1),outcome:'accepted',postSent:true},{conversationId:id(2),outcome:'unknown',postSent:null},{conversationId:id(3),outcome:'blocked',errorCode:'CONTENT_CHANGED',postSent:false}]});
 assert.deepEqual(r.map(x=>x.id),[id(3),id(4)]);
});
