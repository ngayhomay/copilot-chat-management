'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {installBrowserSessionCapture}=require('../src/browser-session.js');
const {harness,NOW,OID,TID,jwt,json,list,id}=require('./helpers.cjs');

const OTHER='33333333-3333-4333-8333-333333333333';
const CLOUD='substrate.svc.cloud.microsoft';
const ORIGIN='https://m365.cloud.microsoft';
const b64=value=>Buffer.from(typeof value==='string'?value:JSON.stringify(value)).toString('base64url');
const encrypted=()=>[b64({alg:'dir',enc:'A256GCM'}),'',b64('native-nonce'),b64('native-ciphertext'),b64('tag')].join('.');
const socket=(host='substrate.office.com',oid=OID,tid=TID)=>`wss://${host}/m365Copilot/Chathub/${oid}@${tid}`;
function native(h,token,source='fetch-header',changes={}) {
 const record={token,oid:OID,tid:TID,expiresAt:NOW+3600000,capturedAt:NOW,origin:ORIGIN,source,...changes};
 h.env.__ISC4_M365_SESSION__=()=>({...record});
 return record;
}
function companion(h,token,changes={}) {
 const profile={accessToken:token,tokenSource:'msal-cache',origin:ORIGIN,capturedAt:new Date(NOW).toISOString(),...changes};
 h.env.localStorage.setItem('m365copilot.capture.v1',JSON.stringify(profile));
 return profile;
}

test('native work or school JWT sources import explicitly without a fabricated chat endpoint',async()=>{
 for(const source of ['websocket','fetch-header','xhr-header','msal-cache']){
  for(const aud of ['https://substrate.office.com/sydney',`https://${CLOUD}/sydney`,`https://${CLOUD}`]){
   const h=harness(),token=jwt(source+aud,{aud});native(h,token,source);
   assert.deepEqual(h.core.browserSessionStatus(),{state:'ready',source:'native'});
   assert.equal(h.core.diagnostics().capturedAuthCount,0);
   await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
   assert.equal(h.calls.length,0);
   assert.equal(h.core.importBrowserSession().source,'browser-session-native');
   assert.equal((await h.core.getAuth()).token,token);
   await h.core.fetchChats();
   assert.equal(h.calls.length,1);assert.equal(h.calls[0].method,'GET');assert.equal(h.calls[0].token,token);
   assert.equal(new URL(h.calls[0].url).hostname,'substrate.office.com');
   assert.equal(h.env.localStorage.length,0);assert.equal(h.env.sessionStorage.length,0);
   assert(!JSON.stringify(h.core.getLogSnapshot()).includes(token));
  }
 }
});

test('core requests the native capture for the independently selected page account',()=>{
 const h=harness(),token=jwt('selected-account'),other=jwt('other-account',{oid:OTHER});let selected;
 h.env.__ISC4_M365_SESSION__=selector=>{
  selected=selector;
  const own=selector?.oid===OID&&selector?.tid===TID;
  return {token:own?token:other,oid:own?OID:OTHER,tid:TID,origin:ORIGIN,capturedAt:NOW,source:'msal-cache'};
 };
 assert.equal(h.core.browserSessionStatus().state,'ready');
 assert.deepEqual(selected,{oid:OID,tid:TID});
 h.core.importBrowserSession();assert.equal(h.calls.length,0);
});

test('an unselected native capture provides mismatch guidance but can never be imported',()=>{
 for(const sameAccount of [false,true]){
  const h=harness(),oid=sameAccount?OID:OTHER,token=jwt('diagnostic-only-'+sameAccount,{oid});
  h.env.__ISC4_M365_SESSION__=selector=>selector?null:{token,oid,tid:TID,origin:ORIGIN,capturedAt:NOW,source:'msal-cache'};
  assert.equal(h.core.browserSessionStatus().state,sameAccount?'waiting':'account-mismatch');
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===(sameAccount?'BROWSER_SESSION_MISSING':'BROWSER_SESSION_ACCOUNT_MISMATCH'));
  assert.equal(h.core.diagnostics().capturedAuthCount,0);assert.equal(h.calls.length,0);
 }
});

test('companion work or school JWT imports need no socket confirmation but stay explicitly validated',async()=>{
 for(const tokenSource of ['websocket-url','fetch-header','xhr-header','msal-cache']){
  const h=harness(),token=jwt('companion-no-socket-'+tokenSource,{aud:`https://${CLOUD}/sydney`});
  companion(h,token,{tokenSource,endpointConfirmed:false,invocationTemplate:{prompt:'PRIVATE_IMPORT_TEMPLATE'}});
  assert.equal(h.core.browserSessionStatus().state,'ready');
  await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
  assert.equal(h.core.importBrowserSession().source,'browser-session-companion');
  assert.equal((await h.core.getAuth()).token,token);
  const report=JSON.stringify(h.core.getLogSnapshot());assert(!report.includes(token));assert(!report.includes('PRIVATE_IMPORT_TEMPLATE'));
  assert.equal(h.calls.length,0);
 }
});

test('optional companion endpoint stays constrained to exact resource hosts and the selected account',()=>{
 const valid=harness();companion(valid,jwt('cloud-endpoint'),{endpoint:socket(CLOUD)});
 assert.equal(valid.core.importBrowserSession().accountVerified,true);
 for(const endpoint of [socket('substrate.svc.cloud.microsoft.evil.example'),socket('substrate.office.com',OTHER),socket(CLOUD)+'?access_token=PRIVATE']){
  const h=harness();companion(h,jwt('bad-endpoint'),{endpoint});
  assert.throws(()=>h.core.importBrowserSession(),error=>['BROWSER_SESSION_SCOPE_MISMATCH','BROWSER_SESSION_ACCOUNT_MISMATCH'].includes(error.code));
  assert.equal(h.calls.length,0);assert.equal(h.core.diagnostics().capturedAuthCount,0);
 }
});

test('native session claims, sources, resources and timestamp are revalidated by core',()=>{
 const cases=[
  [jwt('unknown-source'),'unexpected',{},'BROWSER_SESSION_INVALID'],
  [jwt('missing-source'),undefined,{},'BROWSER_SESSION_INVALID'],
  [jwt('graph',{aud:'https://graph.microsoft.com',scp:'Sydney.Read m365chat'}),'fetch-header',{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('lookalike',{aud:'https://substrate.svc.cloud.microsoft.evil.example/sydney'}),'msal-cache',{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('claim-account',{oid:OTHER}),'xhr-header',{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('selected-account'),'msal-cache',{oid:OTHER},'BROWSER_SESSION_ACCOUNT_MISMATCH'],
  [jwt('expired',{exp:NOW/1000-1}),'fetch-header',{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('future-nbf',{nbf:NOW/1000+120}),'fetch-header',{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('invalid-source-id'),'websocket',{oid:'not-a-guid'},'BROWSER_SESSION_ACCOUNT_MISMATCH'],
  [jwt('old-record'),'msal-cache',{capturedAt:NOW-300001},'BROWSER_SESSION_EXPIRED'],
  [jwt('future-record'),'xhr-header',{capturedAt:NOW+30001},'BROWSER_SESSION_EXPIRED'],
  [jwt('wrong-origin'),'fetch-header',{origin:'https://evil.example'},'BROWSER_SESSION_SCOPE_MISMATCH']
 ];
 for(const [token,source,changes,code] of cases){
  const h=harness();native(h,token,source,{...changes,...(source===undefined?{source:undefined}:{})});
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===code,code);
  assert.equal(h.calls.length,0);assert.equal(h.core.diagnostics().capturedAuthCount,0);
 }
});

test('opaque imported tokens remain socket-bound even with a supported header or cache source',()=>{
 const token=encrypted();
 for(const source of ['fetch-header','xhr-header','msal-cache']){
  const h=harness();native(h,token,source,{expiresAt:null});
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_INVALID');
 }
 for(const changes of [{},{tokenSource:'websocket-url'},{tokenSource:'websocket-url',endpoint:socket(CLOUD),endpointConfirmed:false}]){
  const h=harness();companion(h,token,{claims:{oid:OID,tid:TID},...changes});
  assert.throws(()=>h.core.importBrowserSession(),error=>['BROWSER_SESSION_INVALID','BROWSER_SESSION_ACCOUNT_MISMATCH'].includes(error.code));
 }
 const h=harness();companion(h,token,{tokenSource:'websocket-url',endpoint:socket(CLOUD),endpointConfirmed:true,claims:{oid:OID,tid:TID}});
 assert.equal(h.core.importBrowserSession().expiresAt,null);
});

test('HTTP or cache native tokens cannot bypass quarantine, status checks or account guards',async()=>{
 const h=harness(()=>json({},401)),token=jwt('header-quarantine');native(h,token,'fetch-header');
 h.core.importBrowserSession();const guard=await h.core.getAccountGuard();
 await assert.rejects(h.core.fetchChats(),error=>error.code==='AUTHENTICATION_REQUIRED');
 assert.equal(h.core.browserSessionStatus().state,'rejected');
 assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_REJECTED');
 native(h,jwt('cache-recovery'),'msal-cache');assert.equal(h.core.browserSessionStatus().state,'ready');
 await assert.rejects(h.core.getAuth(),error=>error.code==='AUTHENTICATION_REQUIRED');
 assert.equal(h.calls.length,1);
 h.core.importBrowserSession();h.setHandler(()=>json(list()));await h.core.fetchChats();
 await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
 assert.equal(h.calls.length,2);
});

test('cloud resource aliases work for ordinary MSAL cache auth while arbitrary page values stay manual',async()=>{
 const h=harness(),token=jwt('cloud-msal',{aud:`https://${CLOUD}/sydney`});h.cache(token);
 assert.equal((await h.core.getAuth()).token,token);
 for(const value of [token,{accessToken:token},{access_token:token},{secret:token}]){
  const clean=harness();clean.env.localStorage.setItem('page-value',typeof value==='string'?value:JSON.stringify(value));
  await assert.rejects(clean.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
 }
});

test('exporter read and delete requests are marked internally without leaking a network field',async()=>{
 const h=harness(),token=jwt('internal-marker');h.cache(token);let before=0;
 const original=h.env.fetch;h.env.fetch=function(input,init){
  const marker=Object.getOwnPropertyDescriptor(init,Symbol.for('isc4.m365.internal-request'));
  assert.equal(marker.value,true);assert.equal(marker.enumerable,false);
  assert(!Object.keys(init).some(key=>/isc4|internal/i.test(key)));
  assert(![...new Headers(init.headers).keys()].some(key=>/isc4|internal/i.test(key)));
  assert(!String(input).includes('isc4'));before++;
  return original(input,init);
 };
 const {CopilotCore}=require('../src/copilot-core.js');const core=CopilotCore.create(h.env,{now:()=>NOW,maxRetries:0});
 await core.fetchChats();const guard=await core.getAccountGuard();await core.deleteConversation(id(7),{accountGuard:guard});
 assert.equal(before,2);assert.deepEqual(h.calls.map(call=>call.method),['GET','POST']);
});

test('selected account can import its own JWT from a multi-account native cache',async()=>{
 const h=harness(),own=jwt('multi-own'),other=jwt('multi-other',{oid:OTHER});
 h.env.WebSocket=class extends EventTarget{constructor(url){super();this.url=url;}};
 h.env.localStorage.setItem('first-other',JSON.stringify({accessToken:other}));
 h.env.localStorage.setItem('second-selected',JSON.stringify({access_token:own}));
 installBrowserSessionCapture(h.env,{now:()=>NOW});
 assert.equal(h.core.browserSessionStatus().state,'ready');
 await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
 h.core.importBrowserSession();assert.equal((await h.core.getAuth()).token,own);
 assert.equal(h.calls.length,0);
});
