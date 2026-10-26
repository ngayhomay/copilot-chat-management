'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {CopilotCore,ArchiveCore,ReportCore,jwt,id,raw,list,json,harness,deletionHarness,rows,fault}=require('./helpers.cjs');
const ready=(data)=>{const h=harness(()=>json(data));h.cache(jwt());return h;};
const apiLog=h=>h.core.getLogSnapshot().entries.filter(e=>e.kind==='api').at(-1);

test('original regression: an empty placeholder cannot mask populated nested chats',async()=>{
 const h=ready({chats:[],data:{chats:list([1,2]).chats,hasMore:false}});
 const r=await h.core.fetchChats();assert.equal(r.chats.length,2);assert.equal(r.coverage,'complete');
 assert.equal(apiLog(h).listPath,'$.data.chats');assert.equal(apiLog(h).ignoredEmptyArrays,1);
});
test('PascalCase envelope, list, IDs and pagination are recognized',async()=>{
 const h=ready({Data:{Chats:[{ConversationId:id(1),ChatName:'Demo'}],HasMore:false}});
 const r=await h.core.fetchChats();assert.equal(r.chats[0].conversationId,id(1));assert.equal(r.chats[0].chatName,'Demo');assert.equal(r.coverage,'complete');
});
test('nested wrappers return ancestor pagination, not only raw.data',async()=>{
 const h=ready({response:{data:{result:{conversations:list([1]).chats},hasMore:false}}});
 const r=await h.core.fetchChats();assert.equal(r.chats.length,1);assert.equal(r.coverage,'complete');
});
test('generic empty value cannot mask a populated named conversation list',async()=>{
 const h=ready({value:[],response:{conversations:list().chats}});assert.equal((await h.core.fetchChats()).chats.length,1);
});
test('different populated scopes are blocked, not merged into a prune target',async()=>{
 const h=ready({chats:list([1]).chats,data:{chats:list([2]).chats}});
 await assert.rejects(h.core.fetchChats(),e=>e.code==='AMBIGUOUS_LIST_SHAPE');assert.equal(h.core.getSummaries().length,0);
});
test('repeated equivalent arrays are not considered ambiguous',async()=>{
 const h=ready({chats:list([1,2]).chats,data:{chats:list([2,1]).chats}});assert.equal((await h.core.fetchChats()).chats.length,2);
});
test('non-chat generic id arrays are rejected',async()=>{
 const h=ready({items:[{id:'trace-123',duration:10}]});await assert.rejects(h.core.fetchChats(),e=>e.code==='UNRECOGNIZED_LIST');
});
test('invalid items in a named list cannot be silently skipped',async()=>{
 const h=ready({chats:[...list().chats,{title:'no id'}]});await assert.rejects(h.core.fetchChats(),e=>e.code==='INVALID_LIST_ITEMS');
 assert.equal(apiLog(h).invalidItemCount,1);
});
test('nonempty invalid list is not masked by an empty placeholder',async()=>{
 const h=ready({chats:[],data:{chats:[{title:'no ID'}]}});await assert.rejects(h.core.fetchChats(),e=>e.code==='INVALID_LIST_ITEMS');
});
test('HTTP 200 with error plus chats:[] is an application error',async()=>{
 const h=ready({chats:[],error:{code:'Forbidden',message:'PRIVATE'}});
 await assert.rejects(h.core.fetchChats(),e=>e.code==='API_APPLICATION_ERROR'&&e.httpStatus===200);
 assert.equal(apiLog(h).outcome,'application-error');assert.equal(apiLog(h).applicationCategory,'authorization');
});
test('HTTP 200 with result Unauthorized quarantines auth and uses true status',async()=>{
 const h=ready({chats:[],result:{value:'Unauthorized',message:'PRIVATE'}});
 await assert.rejects(h.core.fetchChats(),e=>e.code==='API_AUTHENTICATION_ERROR'&&e.httpStatus===200);
 assert.equal(apiLog(h).status,200);assert.equal(h.core.diagnostics().rejectedAuthCount,1);
 await assert.rejects(h.core.fetchChats());assert.equal(h.calls.length,1);
});
test('HTTP 200 with success false is not a successful empty list',async()=>{
 const h=ready({chats:[],success:false});await assert.rejects(h.core.fetchChats(),e=>e.code==='API_APPLICATION_ERROR');
});
test('HTTP 200 with nested status 429 is classified but not blindly retried',async()=>{
 const h=ready({chats:[],result:{statusCode:429}});await assert.rejects(h.core.fetchChats(),e=>e.code==='API_APPLICATION_ERROR');
 assert.equal(apiLog(h).applicationCategory,'throttled');assert.equal(h.calls.length,1);
});
test('success metadata and empty chats remain an empty unverified scope',async()=>{
 const h=ready({chats:[],result:{value:'Success'}});const r=await h.core.fetchChats();
 assert.equal(r.chats.length,0);assert.equal(r.emptyUnverified,true);assert.equal(r.coverage,'unknown');
 assert.ok(r.warnings.some(w=>w.includes('EMPTY_LIST_UNVERIFIED')));assert.equal(apiLog(h).emptyList,true);
});
test('explicit pagination end for zero chats is not proof the account is empty',async()=>{
 const h=ready({chats:[],hasMore:false});const r=await h.core.fetchChats();
 assert.equal(r.coverage,'complete');assert.equal(r.emptyUnverified,true);assert.ok(r.warnings.some(w=>w.includes('does not prove')));
});
test('no pagination end is manufactured for an empty response',async()=>{
 const h=ready({chats:[]});const r=await h.core.fetchChats(10000);assert.equal(r.pages,1);assert.equal(r.coverage,'unknown');
 assert.equal(h.calls[0].request.MaxReturnedChatsCount,500);assert.equal(apiLog(h).requestedCount,500);
});
test('logging selected path and shape contains no scalar payload values or unknown keys',async()=>{
 const secret='TOP_SECRET_VALUE', privateKey='PRIVATE_PERSON_NAME';
 const h=ready({chats:[{conversationId:id(1),chatName:secret,token:secret}],result:{value:'Success',message:secret},[privateKey]:secret});
 await h.core.fetchChats();const log=JSON.stringify(h.core.getLogSnapshot());
 assert.ok(!log.includes(secret));assert.ok(!log.includes(privateKey));assert.ok(!log.includes(id(1)));assert.ok(!log.includes(jwt()));
 assert.ok(log.includes('responseShape'));assert.ok(log.includes('conversationid'));assert.ok(log.includes('otherFieldCount'));
});
test('unknown field names and injected shape values are removed by audit whitelist',()=>{
 const h=harness();h.core.addLog({responseShape:{type:'object',token:'SECRET',fields:[{name:'SECRET_NAME',shape:{type:'string'}},{name:'chats',shape:{type:'array',length:0,value:'SECRET'}}]}});
 assert.ok(!JSON.stringify(h.core.getLogSnapshot()).includes('SECRET'));
});
test('HTTP 200 application-error observation cannot seed credentials or templates',async()=>{
 const h=ready({chats:[],result:{value:'Unauthorized'}});h.core.installHooks();await h.host(jwt(),'GetChats');
 assert.equal(h.core.diagnostics().capturedAuthCount,0);assert.equal(h.core.diagnostics().effectiveListProfile,'exporter-default');
});
test('exporter responses do not pose as a host-observed template',async()=>{
 const h=ready(list());await h.core.fetchChats();await h.core.fetchChats();
 assert.equal(h.core.diagnostics().effectiveListProfile,'exporter-default');assert.equal(apiLog(h).requestProfile,'exporter-default');
 assert.equal(apiLog(h).authSource,'exporter-successful-request');
});
test('host-observed request without threadType remains without injected threadType/source',async()=>{
 const h=harness();h.core.installHooks();await h.host(jwt(),'GetChats');await h.core.fetchChats();
 const req=h.calls.at(-1).request;assert.equal('threadType'in req,false);assert.equal('source'in req,false);
 assert.equal(apiLog(h).requestProfile,'host-observed');assert.equal(apiLog(h).requestThreadType,'absent');
});
test('exporter empty response cannot replace a valid host request template',async()=>{
 const h=harness();h.core.installHooks();await h.host(jwt(),'GetChats',1,{'x-scenario':'OfficeWebIncludedCopilot'});
 h.setHandler(()=>json({chats:[]}));await h.core.fetchChats();await h.core.fetchChats();
 assert.equal(h.calls.at(-1).headers.get('x-scenario'),'OfficeWebIncludedCopilot');assert.equal('threadType'in h.calls.at(-1).request,false);
});
test('legacy compatibility profile matches supplied 2.0.3 list scenario and variants',async()=>{
 const h=ready(list());h.core.setListProfile('legacy-2.0.3');await h.core.fetchChats(10000);
 const q=h.calls.at(-1);assert.equal(q.method,'GET');assert.equal(q.request.source,'officeweb');assert.equal(q.request.threadType,'webchat');
 assert.equal(q.headers.get('x-scenario'),'OfficeWebIncludedCopilot');assert.equal(q.request.MaxReturnedChatsCount,500);
 assert.equal(q.headers.get('x-variants'),new URL(q.url).searchParams.get('variants'));assert.equal(apiLog(h).requestProfile,'legacy-2.0.3');
});
test('switch back from legacy does not pollute auto template',async()=>{
 const h=ready(list());h.core.setListProfile('legacy-2.0.3');await h.core.fetchChats();h.core.setListProfile('auto');await h.core.fetchChats();
 assert.equal(new URL(h.calls.at(-1).url).searchParams.has('variants'),false);assert.equal(h.core.diagnostics().effectiveListProfile,'exporter-default');
 assert.equal(h.calls.at(-1).headers.get('x-variants'),null);assert.equal(h.calls.at(-1).headers.get('x-scenario'),'OfficeWeb');
});
test('legacy reads never add variants to an explicitly requested delete',async()=>{
 const h=harness();h.cache(jwt());h.core.setListProfile('legacy-2.0.3');await h.core.fetchChats();const guard=await h.core.getAccountGuard();
 await h.core.deleteConversation(id(1),{accountGuard:guard});const q=h.calls.at(-1);
 assert.equal(q.method,'POST');assert.equal(q.headers.get('x-variants'),null);assert.equal(new URL(q.url).searchParams.size,0);
});
test('unsupported list profile is rejected locally',()=>{
 const h=harness();assert.throws(()=>h.core.setListProfile('bypass'));assert.equal(h.calls.length,0);
});
test('API auth failure stops 96-conversation preparation after first read',async()=>{
 let reads=0;const h=deletionHarness({fetchConversation:async()=>{reads++;throw fault('API_AUTHENTICATION_ERROR',200);}});
 const r=await h.session.prepare(rows(Array.from({length:96},(_,i)=>i+1)),{mode:'direct'});
 assert.equal(r.phase,'blocked');assert.equal(reads,1);assert.equal(h.posts.length,0);assert.equal(r.targets.filter(t=>t.status==='not-attempted').length,95);
});
test('API application failure blocks preparation without treating unknown counts as zero',async()=>{
 const h=deletionHarness({fetchConversation:async()=>{throw fault('API_APPLICATION_ERROR',200);}});
 const r=await h.session.prepare(rows([1,2]));assert.equal(r.phase,'blocked');assert.equal(r.targets[0].count,null);
 assert.throws(()=>h.session.confirmFirst());assert.equal(h.posts.length,0);
});
test('nested pagination follows a same-endpoint nextLink',async()=>{
 let n=0;const h=harness(()=>{n++;return json(n===1?{data:{response:{chats:list([1]).chats,nextLink:'https://substrate.office.com/m365Copilot/GetChats?request=%7B%22pageToken%22%3A%22n%22%7D'}}}:{data:{chats:list([2]).chats,hasMore:false}});});
 h.cache(jwt());const r=await h.core.fetchChats();assert.equal(r.chats.length,2);assert.equal(r.pages,2);assert.equal(r.coverage,'complete');
});
test('external nextLink is still blocked before any request is made to it',async()=>{
 const h=ready({data:{chats:list().chats,nextLink:'https://evil.invalid/GetChats'}});await assert.rejects(h.core.fetchChats());assert.equal(h.calls.length,1);
});
test('message text containing error terms is not a transport/application failure',async()=>{
 const h=harness(()=>json({...raw(1),messages:[{messageId:'m',author:'bot',text:'Unauthorized Forbidden error 401'}]}));h.cache(jwt());
 const r=await h.core.fetchConversation(id(1));assert.equal(r.messages.length,1);
});
test('empty list evidence retains explicit unknown scope for prune decisions',async()=>{
 const h=ready({chats:[]});const r=await h.core.fetchChats();
 assert.equal(r.coverage,'unknown');assert.equal(r.emptyUnverified,true);assert.equal(r.chats.length,0);
 assert.ok(r.warnings.some(w=>w.includes('EMPTY_LIST_UNVERIFIED')));
});
test('summary aliases still fall back from null/empty primary fields',()=>{
 const n=CopilotCore.normalizeSummary({conversationId:'',chatId:id(1),chatName:null,title:'Demo',createTimeUtc:null,createdAt:123});
 assert.equal(n.conversationId,id(1));assert.equal(n.chatName,'Demo');assert.equal(n.createTimeUtc,123);
});
test('Review ZIP sanitizer preserves structure but strips injected response values',()=>{
 const clean=ReportCore.sanitizeLogs({entries:[{kind:'api',operation:'GetChats',requestProfile:'legacy-2.0.3',listPath:'$.data.chats',idCount:1,emptyList:false,
  responseShape:{type:'object',value:'PRIVATE',fields:[{name:'chats',shape:{type:'array',length:1,token:'PRIVATE'}},{name:'PRIVATE_KEY',shape:{type:'string'}}]}}]});
 assert.equal(clean.entries[0].requestProfile,'legacy-2.0.3');assert.equal(clean.entries[0].idCount,1);
 assert.equal(clean.entries[0].responseShape.fields.length,1);assert.ok(!JSON.stringify(clean).includes('PRIVATE'));
});
test('HTML review and JSON logs retain structural diagnostic fields',async()=>{
 const record=ArchiveCore.createRecord(raw(1),{}, {source:'api'});
 const backup=await ArchiveCore.makeBackup([record],{exporterVersion:'2.2.2'});
 const h=ready({chats:[],result:{value:'Success'}});await h.core.fetchChats();
 const bundle=ReportCore.createFiles({backup,entries:[{record,basename:'demo',readableMarkdown:'# Demo'}],logs:h.core.getLogSnapshot()});
 const files=Array.isArray(bundle)?bundle:bundle.files;
 assert.ok(files.find(f=>f.name==='logs.html').content.includes('Response shape (no values)'));
 const logs=JSON.parse(files.find(f=>f.name==='logs/fetch-log.json').content);
 assert.ok(logs.entries.some(e=>e.responseShape&&e.listPath==='$.chats'));
});
