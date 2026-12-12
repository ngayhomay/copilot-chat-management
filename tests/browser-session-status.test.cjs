'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {installBrowserSessionCapture}=require('../src/browser-session.js');
const {harness,NOW,OID,TID,jwt,json,list}=require('./helpers.cjs');

function fixture() {
 let clock=NOW;
 const h=harness(undefined,{now:()=>clock});
 h.env.WebSocket=class extends EventTarget{constructor(url){super();this.url=url;}};
 const capture=installBrowserSessionCapture(h.env,{now:()=>clock});
 return {...h,capture,advance(ms){clock+=ms;},open(token=jwt('status'),oid=OID){
  const socket=new h.env.WebSocket('wss://substrate.office.com/m365Copilot/Chathub/'+oid+'@'+TID+'?access_token='+encodeURIComponent(token));
  socket.dispatchEvent(new Event('open'));
 }};
}

test('local session status distinguishes an unavailable observer from waiting and ready without importing',async()=>{
 const absent=harness();assert.equal(absent.core.browserSessionStatus().state,'unavailable');
 const h=fixture();assert.equal(h.core.browserSessionStatus().state,'waiting');
 const token=jwt('status-ready');h.open(token);
 assert.deepEqual(h.core.browserSessionStatus(),{state:'ready',source:'native'});
 assert.deepEqual(h.core.diagnostics().browserSession,{state:'ready',source:'native'});
 assert.equal(h.core.diagnostics().capturedAuthCount,0);
 await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
 assert.equal(h.calls.length,0);assert.equal(h.core.getLogSnapshot().entries.length,0);
 const report=JSON.stringify(h.core.diagnostics());
 for(const secret of [token,OID,TID,'substrate.office.com'])assert(!report.includes(secret));
 assert.equal(h.env.localStorage.length,0);assert.equal(h.env.sessionStorage.length,0);
});

test('local native session expiry remains visible after its credential has been cleared',()=>{
 const h=fixture();h.open();h.advance(300001);
 assert.equal(h.capture.read(),null);
 for(let i=0;i<3;i++)assert.equal(h.core.browserSessionStatus().state,'expired');
 assert.equal(h.core.diagnostics().capturedAuthCount,0);assert.equal(h.calls.length,0);
});

test('local companion status validates freshness and scope without copying its profile or template',()=>{
 const h=harness(),token=jwt('companion-status');
 const profile={accessToken:token,tokenSource:'websocket-url',endpointConfirmed:true,
  endpoint:'wss://substrate.office.com/m365Copilot/Chathub/'+OID+'@'+TID,
  origin:'https://m365.cloud.microsoft',capturedAt:new Date(NOW).toISOString(),
  invocationTemplate:{prompt:'PRIVATE_STATUS_TEMPLATE'}};
 const save=()=>h.env.localStorage.setItem('m365copilot.capture.v1',JSON.stringify(profile));
 save();assert.deepEqual(h.core.browserSessionStatus(),{state:'ready',source:'companion'});
 assert.equal(h.core.diagnostics().capturedAuthCount,0);
 profile.capturedAt=new Date(NOW-300001).toISOString();save();
 assert.equal(h.core.browserSessionStatus().state,'expired');
 profile.capturedAt=new Date(NOW).toISOString();profile.endpoint='wss://evil.example/'+OID;save();
 assert.equal(h.core.browserSessionStatus().state,'invalid');
 assert.equal(h.calls.length,0);assert.equal(h.core.getLogSnapshot().entries.length,0);
 const report=JSON.stringify(h.core.diagnostics());
 for(const secret of [token,OID,TID,'PRIVATE_STATUS_TEMPLATE','evil.example'])assert(!report.includes(secret));
});

test('local status reports quarantined capture and requires explicit import of a fresh socket',async()=>{
 const h=fixture(),old=jwt('status-rejected'),fresh=jwt('status-fresh');h.open(old);
 h.core.importBrowserSession();const guard=await h.core.getAccountGuard();
 h.setHandler(()=>json({},401));
 await assert.rejects(h.core.fetchChats(),error=>error.code==='AUTHENTICATION_REQUIRED');
 assert.equal(h.calls.length,1);
 for(let i=0;i<3;i++)assert.equal(h.core.browserSessionStatus().state,'rejected');
 assert.equal(h.calls.length,1);
 await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
 h.open(fresh);assert.deepEqual(h.core.browserSessionStatus(),{state:'ready',source:'native'});
 await assert.rejects(h.core.getAuth(),error=>error.code==='AUTHENTICATION_REQUIRED');
 assert.equal(h.calls.length,1);
 h.core.importBrowserSession();h.setHandler(()=>json(list()));await h.core.fetchChats();
 assert.equal(h.calls.length,2);assert.equal(h.calls[1].token,fresh);
 await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
});

test('untrusted ready hints and invalid capture data never become credential readiness',()=>{
 const h=harness();
 h.env.__ISC4_M365_SESSION_STATUS__=()=>({state:'ready',token:'PRIVATE_STATUS_HINT',oid:OID});
 assert.notEqual(h.core.browserSessionStatus().state,'ready');
 h.env.__ISC4_M365_SESSION__=()=>({token:jwt('wrong-resource',{aud:'https://graph.microsoft.com'}),oid:OID,tid:TID,
  origin:'https://m365.cloud.microsoft',capturedAt:NOW,source:'fetch-header'});
 assert.equal(h.core.browserSessionStatus().state,'invalid');
 h.env.__ISC4_M365_SESSION__=()=>{throw new Error('PRIVATE_ACCESSOR_ERROR '+OID);};
 assert.equal(h.core.browserSessionStatus().state,'unavailable');
 const report=JSON.stringify(h.core.diagnostics());
 assert(!report.includes('PRIVATE_'));assert(!report.includes(OID));assert.equal(h.calls.length,0);
});

test('local status explains missing or mismatched active identity and permits no request',()=>{
 const h=fixture();h.open();h.setIdentity(null);
 assert.equal(h.core.browserSessionStatus().state,'account-unverified');
 h.setIdentity({objectId:'33333333-3333-4333-8333-333333333333',tenantId:TID});
 assert.equal(h.core.browserSessionStatus().state,'account-mismatch');
 assert.equal(h.calls.length,0);assert.equal(h.core.diagnostics().capturedAuthCount,0);
});

test('JWT header and cache readiness needs no socket and does not import or expose credentials',async()=>{
 for(const source of ['fetch-header','xhr-header','msal-cache']){
  const h=harness(),token=jwt('status-'+source,{aud:'https://substrate.svc.cloud.microsoft/sydney'});
  h.env.__ISC4_M365_SESSION__=()=>({token,oid:OID,tid:TID,origin:'https://m365.cloud.microsoft',capturedAt:NOW,source});
  assert.deepEqual(h.core.browserSessionStatus(),{state:'ready',source:'native'});
  assert.equal(h.core.diagnostics().capturedAuthCount,0);
  await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
  assert.equal(h.calls.length,0);assert.equal(h.core.getLogSnapshot().entries.length,0);
  const report=JSON.stringify(h.core.diagnostics());for(const secret of [token,OID,TID])assert(!report.includes(secret));
 }
});
