'use strict';
const test = require('node:test'), assert = require('node:assert/strict');
const {QuickPruneCore,harness,jwt,json,raw,id,rows,deletionHarness} = require('./helpers.cjs');
function quick(overrides={},settings={}) {
 const posts=[],events=[],reads=[],backups=[];
 const deps={getAccountGuard:async()=> 'g',assertAccountGuard:async()=>true,
  deleteConversation:async(cid,options)=>{posts.push(cid);return {conversationId:cid,outcome:'accepted',verified:false,httpStatus:204};},
  fetchConversation:async()=>{reads.push(true);throw Error('NO_CONTENT_READ_ALLOWED');},
  backup:async()=>{backups.push(true);throw Error('NO_BACKUP_ALLOWED');},
  onEvent:e=>events.push(e),...overrides};
 const session=QuickPruneCore.createSession(deps,{spacingMs:0,...settings});
 return {session,posts,events,reads,backups,deps};
}
test('prune 46 IDs: no record fetch, review, fingerprint, backup; Accept once', async()=>{
 const q=quick();const s=await q.session.prepare(rows(Array.from({length:46},(_,i)=>i+1)),{scope:'known-ids-only'});
 assert.equal(s.phase,'awaiting-accept');assert.equal(s.total,46);assert.equal(s.totalRecords,null);
 assert.equal(s.confirmationCount,0);assert.equal(q.posts.length,0);
 q.session.accept();const r=await q.session.execute();assert.equal(r.accepted,46);assert.equal(r.phase,'completed');
 assert.equal(r.confirmationCount,1);assert.equal(r.notAttempted,0);assert.equal(q.reads.length,0);assert.equal(q.backups.length,0);
});
test('execute is impossible before Accept', async()=>{
 const q=quick();await q.session.prepare(rows());await assert.rejects(q.session.execute(),e=>e.code==='INVALID_PHASE');assert.equal(q.posts.length,0);
});
test('double Accept and execute cannot replay the frozen targets',async()=>{
 const q=quick();await q.session.prepare(rows());q.session.accept();assert.throws(()=>q.session.accept(),e=>e.code==='INVALID_PHASE');
 const p=q.session.execute();await assert.rejects(q.session.execute(),e=>e.code==='INVALID_PHASE');await p;
 await assert.rejects(q.session.execute(),e=>e.code==='INVALID_PHASE');assert.equal(q.posts.length,1);
});
test('arbitrary message/count changes do not trigger content checks for prune',async()=>{
 const q=quick({fingerprint:()=>{throw Error('FINGERPRINT_NOT_ALLOWED');},createRecord:()=>{throw Error('RECORDS_NOT_ALLOWED');}});
 const r=rows([1,2]);r[0].summary.messageCount=443;r[1].summary.messageId='volatile';await q.session.prepare(r);q.session.accept();
 assert.equal((await q.session.execute()).accepted,2);assert.equal(q.reads.length,0);
});
test('prune module requires only authentication and delete dependencies',()=>{
 assert.doesNotThrow(()=>QuickPruneCore.createSession({getAccountGuard(){},assertAccountGuard(){},deleteConversation(){}}));
});
test('Cancel before Accept sends no POST',async()=>{
 const q=quick();await q.session.prepare(rows([1,2]));q.session.cancel();assert.throws(()=>q.session.accept(),e=>e.code==='CANCELLED');assert.equal(q.posts.length,0);
});
test('Cancel during preparation never enables Accept',async()=>{
 let release;const q=quick({getAccountGuard:()=>new Promise(r=>release=r)});const pending=q.session.prepare(rows());q.session.cancel();release('g');
 assert.equal((await pending).phase,'cancelled');assert.equal(q.posts.length,0);
});
test('account change after Accept stops with zero deletes',async()=>{
 let ok=true;const q=quick({assertAccountGuard:async()=>ok});await q.session.prepare(rows([1,2]));q.session.accept();ok=false;
 const r=await q.session.execute();assert.equal(r.phase,'stopped');assert.equal(r.results[0].postSent,false);assert.equal(q.posts.length,0);
});
test('account failure during preparation blocks single Accept',async()=>{
 const q=quick({assertAccountGuard:async()=>false});const r=await q.session.prepare(rows());assert.equal(r.phase,'blocked');assert.equal(r.canAccept,false);
});
test('guard failure between items stops at next target',async()=>{
 let ok=true;const q=quick({assertAccountGuard:async()=>ok});await q.session.prepare(rows([1,2,3]));q.session.accept();
 const r=await q.session.execute({onResult(){ok=false;}});assert.equal(r.accepted,1);assert.equal(q.posts.length,1);assert.equal(r.errorCode,'ACCOUNT_CHANGED');
});
for(const [code,outcome] of [['HTTP_401','failed'],['HTTP_403','failed'],['HTTP_429','failed'],['DELETE_NETWORK_ERROR','unknown'],['DELETE_TIMEOUT','unknown'],['DELETE_APPLICATION_ERROR','failed']]) {
 test('prune stops without replay on '+code,async()=>{
  let n=0;const q=quick({deleteConversation:async()=>{n++;throw Object.assign(Error(code),{code,outcome,postSent:true});}});
  await q.session.prepare(rows([1,2,3]));q.session.accept();const r=await q.session.execute();
  assert.equal(n,1);assert.equal(r.phase,'stopped');assert.equal(r.results[0].outcome,outcome);assert.equal(r.notAttempted,2);
 });
}
test('unrecognized successful response is unknown, not success',async()=>{
 const q=quick({deleteConversation:async()=>({conversationId:id(2),outcome:'accepted'})});await q.session.prepare(rows());q.session.accept();const r=await q.session.execute();
 assert.equal(r.accepted,0);assert.equal(r.unknown,1);assert.equal(r.results[0].postSent,true);
});
test('Stop during pending POST preserves result then stops remaining items',async()=>{
 let release,entered;const started=new Promise(r=>entered=r);const posts=[];const q=quick({deleteConversation:cid=>{posts.push(cid);return new Promise(r=>{release=()=>r({conversationId:cid,outcome:'accepted'});entered();});}});
 await q.session.prepare(rows([1,2]));q.session.accept();const pending=q.session.execute();await started;q.session.cancel();release();
 const r=await pending;assert.equal(r.accepted,1);assert.equal(r.notAttempted,1);assert.equal(posts.length,1);assert.equal(r.phase,'cancelled');
});
test('Stop during final account guard does not dispatch a POST',async()=>{
 let release,block=false;const q=quick({assertAccountGuard:()=>block?new Promise(r=>release=r):Promise.resolve(true)});
 await q.session.prepare(rows());q.session.accept();block=true;const p=q.session.execute();q.session.cancel();release(true);
 assert.equal((await p).phase,'cancelled');assert.equal(q.posts.length,0);
});
test('frozen scope ignores later mutations of source rows and snapshot',async()=>{
 const a=rows([1,2]);const q=quick();const s=await q.session.prepare(a);a[0].id=id(9);a.push(...rows([3]));
 assert.throws(()=>{s.targets[0].id=id(8);},TypeError);q.session.accept();await q.session.execute();assert.deepEqual(q.posts,[id(1),id(2)]);
});
test('GUID case duplicates collapse without folding arbitrary case-sensitive IDs',async()=>{
 const a='abcdefab-abcd-4bcd-8bcd-abcdefabcdef';const q=quick();const r=await q.session.prepare([{id:a},{id:a.toUpperCase()},{id:'AbC'},{id:'abc'}]);
 assert.equal(r.total,3);q.session.accept();await q.session.execute();assert.equal(q.posts.length,3);
});
for(const [name,bad] of [['archive',[{id:id(1),key:'archive:1'}]],['imported',[{id:id(1),record:raw()}]],['invalid',[{id:'bad id'}]],['empty',[]]]){
 test('invalid scope rejected: '+name,async()=>{const q=quick();await assert.rejects(q.session.prepare(bad));assert.equal(q.posts.length,0);});
}
test('known scope cannot claim complete account history',async()=>{
 const q=quick();const r=await q.session.prepare(rows(),{scope:'known-ids-only',coverage:'complete'});assert.equal(r.coverage,'unknown');
});
test('observer exceptions never replay accepted POSTs',async()=>{
 const q=quick({onEvent(){throw Error('ui');}});await q.session.prepare(rows([1,2]));q.session.accept();const r=await q.session.execute({onResult(){throw Error('ui');}});
 assert.equal(r.accepted,2);assert.equal(q.posts.length,2);
});
test('pre-send cancellation in core after asynchronous auth sends no POST',async()=>{
 const h=harness();h.cache(jwt());const guard=await h.core.getAccountGuard();let checks=0;
 await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard,shouldStop:()=>++checks>1}),e=>e.code==='CANCELLED'&&e.postSent===false);
 assert.equal(h.calls.length,0);assert.equal(h.core.canAttemptDelete(id(1)),true);
});
test('core attempted-ID guard is case insensitive for GUIDs',async()=>{
 const h=harness();h.cache(jwt());const guard=await h.core.getAccountGuard();const a='abcdefab-abcd-4bcd-8bcd-abcdefabcdef';
 await h.core.deleteConversation(a,{accountGuard:guard});assert.equal(h.core.canAttemptDelete(a.toUpperCase()),false);
 await assert.rejects(h.core.deleteConversation(a.toUpperCase(),{accountGuard:guard}),e=>e.code==='DELETE_ALREADY_ATTEMPTED');assert.equal(h.calls.length,1);
});
test('core marks lost/HTTP error POST truth and excludes replay candidates',async()=>{
 const h=harness(()=>json({},500));h.cache(jwt());const guard=await h.core.getAccountGuard();
 await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),e=>e.postSent===true&&e.outcome==='unknown');assert.equal(h.core.canAttemptDelete(id(1)),false);
});
test('Delete selected still requires record review above 10 and both confirmations',async()=>{
 const d=deletionHarness({fetchConversation:async cid=>raw(cid,13)});await d.session.prepare(rows(),{mode:'direct'});
 assert.throws(()=>d.session.confirmFirst(),e=>e.code==='REVIEW_REQUIRED');await assert.rejects(d.session.execute());d.session.approve(id(1));d.session.confirmFirst();
 await assert.rejects(d.session.execute());d.session.confirmFinal({phrase:'DELETE 1'});assert.equal((await d.session.execute()).accepted,1);
});
test('Delete selected still blocks on changed messageId',async()=>{
 let n=0;const d=deletionHarness({fetchConversation:async cid=>{const r=raw(cid,5);r.messages[2].messageId='volatile-'+(++n);return r;}});
 await d.session.prepare(rows(),{mode:'direct'});d.session.confirmFirst();d.session.confirmFinal({phrase:'DELETE 1'});
 const r=await d.session.execute();assert.equal(r.errorCode,'CONTENT_CHANGED');assert.equal(d.posts.length,0);
});
test('selected deletion freezes IDs and rereads reviewed content before sending each POST',async()=>{
 const input=rows([1,2]),d=deletionHarness();const review=await d.session.prepare(input,{mode:'direct'});
 input[0].id=id(9);input.push(...rows([3]));
 assert.throws(()=>{review.targets[0].id=id(8);},TypeError);
 assert.deepEqual(d.reads,[id(1),id(2)]);assert.equal(d.posts.length,0);
 d.session.confirmFirst();await assert.rejects(d.session.execute(),e=>e.code==='INVALID_PHASE');
 assert.equal(d.posts.length,0);d.session.confirmFinal({phrase:'DELETE 2'});
 assert.equal((await d.session.execute()).accepted,2);assert.deepEqual(d.posts,[id(1),id(2)]);
 assert.deepEqual(d.reads,[id(1),id(2),id(1),id(2)]);
});
