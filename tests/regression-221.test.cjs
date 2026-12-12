'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const {installBrowserSessionCapture}=require('../src/browser-session.js');
const {ArchiveCore,DeleteCore,QuickPruneCore,NOW,OID,TID,CLIENT,id,jwt,raw,list,json,fault,harness,deletionHarness,rows}=require('./helpers.cjs');
const authError=e=>e.code==='AUTHENTICATION_REQUIRED' && e.httpStatus===401;
const companionEndpoint=(oid=OID,tid=TID)=>'wss://substrate.office.com/m365Copilot/Chathub/'+oid+'@'+tid+'?scenario=OfficeWeb';
function companionProfile(token,overrides={}) {
 let decoded={};
 if(token.split('.').length===3){try{decoded=JSON.parse(Buffer.from(token.split('.')[1],'base64url').toString());}catch{}}
 return {accessToken:token,tokenSource:'websocket-url',endpoint:companionEndpoint(),endpointConfirmed:true,
  origin:'https://m365.cloud.microsoft',capturedAt:new Date(NOW).toISOString(),
  claims:{oid:OID,tid:TID,...(decoded.aud?{aud:decoded.aud}:{}),...(decoded.exp?{exp:decoded.exp}:{})},
  invocationTemplate:{prompt:'PRIVATE_COMPANION_CHAT_TEMPLATE'},...overrides};
}
function companion(h,token,overrides={}) {
 h.env.localStorage.setItem('m365copilot.capture.v1',JSON.stringify(companionProfile(token,overrides)));
}
function nativeSession(h,token,oid=OID,tid=TID){
 h.env.WebSocket=class extends EventTarget{constructor(url){super();this.url=url;}};
 installBrowserSessionCapture(h.env,{now:()=>NOW});
 const socket=new h.env.WebSocket(companionEndpoint(oid,tid)+'&access_token='+encodeURIComponent(token));
 socket.dispatchEvent(new Event('open'));
}

test('ISC4 native socket capture imports explicitly and makes only validated same-account history reads',async()=>{
 const token=jwt('native'),h=harness();nativeSession(h,token);
 await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
 const result=h.core.importBrowserSession();assert.equal(result.source,'browser-session-native');
 assert.equal(h.core.diagnostics().authState,'session-imported');
 assert.deepEqual((await h.core.getAuth()).operations,[]);
 await h.core.fetchChats();assert.equal(h.calls.at(-1).token,token);assert.equal(h.calls.at(-1).method,'GET');
 assert.equal(h.env.localStorage.length,0);assert.equal(h.env.sessionStorage.length,0);
 assert(!JSON.stringify(h.core.getLogSnapshot()).includes(token));
});
test('native session uses the current account and cannot replace it with another socket account',()=>{
 const h=harness(),other='33333333-3333-4333-8333-333333333333';
 nativeSession(h,jwt('native-other',{oid:other}),other);
 assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_ACCOUNT_MISMATCH');
 assert.equal(h.core.diagnostics().capturedAuthCount,0);
});
test('native credential accessor is independently validated before any network call',()=>{
 for(const [changes,code] of [
  [{token:jwt('native-graph',{aud:'https://graph.microsoft.com'})},'BROWSER_SESSION_TOKEN_REJECTED'],
  [{origin:'https://evil.example'},'BROWSER_SESSION_SCOPE_MISMATCH'],
  [{capturedAt:NOW-300001},'BROWSER_SESSION_EXPIRED'],
  [{token:'not-a-valid-native-token'.repeat(3)},'BROWSER_SESSION_TOKEN_REJECTED']
 ]){
  const h=harness();h.env.__ISC4_M365_SESSION__=()=>({token:jwt('native-shape'),oid:OID,tid:TID,source:'websocket',origin:'https://m365.cloud.microsoft',capturedAt:NOW,...changes});
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===code);assert.equal(h.calls.length,0);
 }
});
test('native and companion imports are cleared when the active account changes',async()=>{
 for(const kind of ['native','companion']){
  const h=harness();if(kind==='native')nativeSession(h,jwt(kind));else companion(h,jwt(kind));
  h.core.importBrowserSession();const guard=await h.core.getAccountGuard();
  h.setIdentity({objectId:'33333333-3333-4333-8333-333333333333',tenantId:TID});
  await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
  await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
  assert.equal(h.core.diagnostics().capturedAuthCount,0);
 }
});
test('401 quarantine survives an account round-trip until a later successful host request revalidates the token',async()=>{
 for(const kind of ['native','companion']){
  const token=jwt('quarantine-round-trip-'+kind),h=harness(()=>json({},401));h.core.installHooks();
  if(kind==='native')nativeSession(h,token);else companion(h,token);
  h.core.importBrowserSession();await assert.rejects(h.core.fetchChats(),authError);
  h.setIdentity({objectId:'33333333-3333-4333-8333-333333333333',tenantId:TID});h.core.getSummaries();
  h.setIdentity({objectId:OID,tenantId:TID});h.core.getSummaries();
  assert.equal(h.core.diagnostics().rejectedAuthCount,1,kind);
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_REJECTED',kind);
  h.cache(token);await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
  assert.equal(h.calls.length,1,kind);
  h.setHandler(req=>req.op==='GetChats'?json(list()):json(raw()));
  await h.host(token);assert.equal(h.core.diagnostics().rejectedAuthCount,0,kind);
  await h.core.fetchChats();assert.equal(h.calls.at(-1).token,token,kind);
 }
});
test('loss of a previously resolved identity suspends credentials and permanently invalidates its review guards',async()=>{
 for(const kind of ['missing','ambiguous']){
  const token=jwt('identity-suspension-'+kind),h=harness();companion(h,token);h.core.importBrowserSession();
  const guard=await h.core.getAccountGuard();let changes=0;
  h.core.subscribe(event=>{if(event.type==='account-change'){changes++;h.core.getSummaries();}});
  h.setIdentity(null);
  if(kind==='ambiguous')h.env.__staticRouterHydrationData={activeAccount:{oid:OID,tid:TID},currentUser:{oid:'33333333-3333-4333-8333-333333333333',tid:TID}};
  const code=kind==='ambiguous'?'AMBIGUOUS_ACCOUNT':'ACCOUNT_UNVERIFIED';
  await assert.rejects(h.core.fetchChats(),error=>error.code===code);
  const revision=h.core.diagnostics().accountRevision;
  await assert.rejects(h.core.getAuth(),error=>error.code===code);
  await assert.rejects(h.core.getAccountGuard(),error=>error.code===code);
  await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),error=>error.code==='ACCOUNT_GUARD_INVALID');
  assert.equal(h.calls.length,0,kind);assert.equal(changes,1,kind);
  assert.equal(h.core.diagnostics().accountRevision,revision,kind);
  delete h.env.__staticRouterHydrationData;h.setIdentity({objectId:OID,tenantId:TID});
  assert.equal((await h.core.getAuth()).token,token,kind);
  await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
  assert.notEqual(await h.core.getAccountGuard(),guard,kind);
 }
});
test('identity suspension discards host responses started before loss or while identity is unavailable',async()=>{
 for(const startedDuringLoss of [false,true]){
  let release,enter;const started=new Promise(resolve=>enter=resolve),token=jwt('late-host-'+startedDuringLoss);
  const h=harness(()=>new Promise(resolve=>{release=resolve;enter();}));h.core.installHooks();h.core.getSummaries();
  if(startedDuringLoss){h.setIdentity(null);h.core.getSummaries();}
  const pending=h.host(token);await started;
  if(!startedDuringLoss){h.setIdentity(null);h.core.getSummaries();}
  h.setIdentity({objectId:OID,tenantId:TID});h.core.getSummaries();
  release(json(raw()));await pending;
  assert.equal(h.core.diagnostics().capturedAuthCount,0,String(startedDuringLoss));
  assert.equal(h.core.getSummaries().length,0,String(startedDuringLoss));
  h.setHandler(()=>json(raw()));await h.host(token);
  assert.equal((await h.core.getAuth()).token,token,String(startedDuringLoss));
 }
});
test('identity loss invalidates an in-flight exporter read even after the same account resolves again',async()=>{
 let release,enter;const started=new Promise(resolve=>enter=resolve),h=harness(()=>new Promise(resolve=>{release=resolve;enter();}));
 h.cache(jwt('late-exporter'));const pending=h.core.fetchChats();await started;
 h.setIdentity(null);h.core.getSummaries();h.setIdentity({objectId:OID,tenantId:TID});h.core.getSummaries();
 release(json(list([7])));await assert.rejects(pending,error=>error.code==='ACCOUNT_CHANGED');
 assert.equal(h.core.getSummaries().length,0);assert.equal(h.core.diagnostics().capturedAuthCount,0);
});
test('identity loss after final asynchronous guard authentication blocks deletion before its POST',async()=>{
 const h=harness();h.cache(jwt('final-delete-identity'));const guard=await h.core.getAccountGuard();
 const pending=h.core.deleteConversation(id(1),{accountGuard:guard});
 queueMicrotask(()=>h.setIdentity(null));
 await assert.rejects(pending,error=>error.code==='ACCOUNT_CHANGED'&&error.postSent===false);
 assert.equal(h.calls.length,0);
 await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
});

test('explicit companion import reads only a fresh same-account Sydney JWT into tab memory',async()=>{
 const token=jwt('companion'),h=harness();companion(h,token);
 const result=h.core.importBrowserSession();
 assert.equal(result.accountVerified,true);assert.equal(result.source,'browser-session-companion');
 const auth=await h.core.getAuth();assert.equal(auth.token,token);assert.equal(auth.source,'browser-session-companion');
 assert.equal(auth.invocationTemplate,undefined);assert.equal(auth.expiry,undefined);
 await h.core.fetchChats();
 assert.equal(h.calls.at(-1).method,'GET');assert.equal(h.calls.at(-1).token,token);
 const evidence=JSON.stringify(h.core.getLogSnapshot());assert(!evidence.includes(token));assert(!evidence.includes('PRIVATE_COMPANION_CHAT_TEMPLATE'));
});
test('companion page storage cannot bypass explicit import validation through generic cache scanning',async()=>{
 const h=harness();
 companion(h,jwt('unvalidated-cache'),{origin:'https://evil.example',endpoint:'https://evil.example/token',endpointConfirmed:false,
  capturedAt:new Date(NOW-600000).toISOString()});
 await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
 assert.equal(h.core.diagnostics().capturedAuthCount,0);
});
test('generic cache scan ignores token-shaped page values without an MSAL access-token type',async()=>{
 const h=harness();
 h.env.localStorage.setItem('arbitrary-page-state',JSON.stringify({accessToken:jwt('not-an-msal-entry')}));
 await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
});
test('compatible companion JWT sources import after independent token and account validation',()=>{
 for(const tokenSource of ['websocket-url','fetch-header','xhr-header','msal-cache']){
  const h=harness();companion(h,jwt(tokenSource),{tokenSource});
  assert.equal(h.core.importBrowserSession().source,'browser-session-companion',tokenSource);
 }
});
test('companion import rejects wrong resource, identity, origin and unconfirmed opaque chat hub',()=>{
 for(const [name,token,changes,code] of [
  ['wrong audience',jwt('graph',{aud:'https://graph.microsoft.com'}),{},'BROWSER_SESSION_TOKEN_REJECTED'],
  ['wrong token tenant',jwt('tenant',{tid:'99999999-9999-4999-8999-999999999999'}),{},'BROWSER_SESSION_TOKEN_REJECTED'],
  ['wrong socket account',jwt('socket'),{endpoint:companionEndpoint('33333333-3333-4333-8333-333333333333')},'BROWSER_SESSION_ACCOUNT_MISMATCH'],
  ['wrong page origin',jwt('origin'),{origin:'https://copilot.microsoft.com'},'BROWSER_SESSION_SCOPE_MISMATCH'],
  ['unconfirmed websocket',Buffer.from(JSON.stringify({alg:'dir',enc:'A256GCM'})).toString('base64url')+'..YWJjZGVmZ2hpamts.ZW5jcnlwdGVkLXRva2VuLWNvbnRlbnQ.YWJjZGVmZ2hpamtsbW5vcA',{endpointConfirmed:false},'BROWSER_SESSION_INVALID'],
  ['token in saved endpoint',jwt('query'),{endpoint:companionEndpoint()+'&access_token=leaked'},'BROWSER_SESSION_SCOPE_MISMATCH'],
 ]){
  const h=harness();companion(h,token,changes);
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===code,name);
  assert.equal(h.core.diagnostics().capturedAuthCount,0,name);
 }
});
test('companion import rejects stale, expired, account-ambiguous and absent captures',()=>{
 const expired=jwt('expired',{exp:NOW/1000-1});
 const cases=[
  [companionProfile(jwt('expired'),{capturedAt:new Date(NOW-300001).toISOString()}),'BROWSER_SESSION_EXPIRED'],
  [companionProfile(expired),'BROWSER_SESSION_TOKEN_REJECTED'],
  [companionProfile(jwt('ambiguous')),'ACCOUNT_UNVERIFIED',null],
  [null,'BROWSER_SESSION_MISSING'],
 ];
 for(const [profile,code,identity] of cases){
  const h=harness();if(profile)h.env.localStorage.setItem('m365copilot.capture.v1',JSON.stringify(profile));
  if(identity===null)h.setIdentity(null);
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===code);
  assert.equal(h.core.diagnostics().capturedAuthCount,0);
 }
});
test('companion validation rejects future or invalid times and JWT validity or saved-claim conflicts',()=>{
 for(const [token,changes,code] of [
  [jwt('future'),{capturedAt:new Date(NOW+31000).toISOString()},'BROWSER_SESSION_EXPIRED'],
  [jwt('time'),{capturedAt:'invalid'},'BROWSER_SESSION_EXPIRED'],
  [jwt('nbf',{nbf:NOW/1000+120}),{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('nbf-format',{nbf:'invalid'}),{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('no-oid',{oid:null}),{},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('saved-aud'),{claims:{aud:'https://graph.microsoft.com',oid:OID,tid:TID}},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('saved-exp'),{claims:{exp:NOW/1000+5,oid:OID,tid:TID}},'BROWSER_SESSION_TOKEN_REJECTED'],
  [jwt('saved-oid'),{claims:{oid:'33333333-3333-4333-8333-333333333333',tid:TID}},'BROWSER_SESSION_ACCOUNT_MISMATCH']
 ]){
  const h=harness();companion(h,token,changes);
  assert.throws(()=>h.core.importBrowserSession(),error=>error.code===code);assert.equal(h.calls.length,0);
 }
});
test('companion personal-account JWE requires a fresh confirmed ChatHub and exact page account',async()=>{
 const b64=value=>Buffer.from(typeof value==='string'?value:JSON.stringify(value)).toString('base64url');
 const jwe=[b64({alg:'dir',enc:'A256GCM'}),'',b64('nonce'),b64('ciphertext'),b64('tag')].join('.');
 const h=harness();companion(h,jwe,{claims:{oid:OID,tid:TID}});
 const result=h.core.importBrowserSession();assert.equal(result.expiresAt,null);
 assert.equal((await h.core.getAuth()).token,jwe);
 h.tick(300001);assert.equal(h.core.diagnostics().capturedAuthCount,0);
});
test('opaque companion token lifetime remains bounded by original capture time',async()=>{
 const h=harness();const token=[Buffer.from(JSON.stringify({alg:'dir',enc:'A256GCM'})).toString('base64url'),'','bm9uY2U','Y2lwaGVydGV4dA','dGFn'].join('.');
 companion(h,token,{claims:{oid:OID,tid:TID}});h.tick(299000);
 h.core.importBrowserSession();assert.equal((await h.core.getAuth()).token,token);
 h.tick(1001);await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
});
test('successful history reads cannot renew the original opaque browser-session capture lifetime',async()=>{
 const token=[Buffer.from(JSON.stringify({alg:'dir',enc:'A256GCM'})).toString('base64url'),'','bm9uY2U','Y2lwaGVydGV4dA','dGFn'].join('.');
 for(const kind of ['native','companion']){
  const h=harness();if(kind==='native')nativeSession(h,token);else companion(h,token);
  h.tick(299000);h.core.importBrowserSession();await h.core.fetchChats();
  assert.equal((await h.core.getAuth()).seenAt,NOW);
  h.tick(1001);await assert.rejects(h.core.getAuth(),error=>error.code==='NO_USABLE_AUTH');
  assert.equal(h.calls.length,1);
 }
});
test('native and companion imports support RSA compact JWE but reject invalid key/header combinations',()=>{
 const b64=value=>Buffer.from(typeof value==='string'?value:JSON.stringify(value)).toString('base64url');
 const encrypted=(alg='RSA-OAEP',enc='A256GCM',key=b64('wrapped-key'))=>[b64({alg,enc}),key,b64('nonce'),b64('encrypted-token'),b64('tag')].join('.');
 for(const kind of ['native','companion']){
  const h=harness();const token=encrypted();
  if(kind==='native')nativeSession(h,token);else companion(h,token);
  assert.equal(h.core.importBrowserSession().expiresAt,null);
 }
 for(const token of [encrypted('dir'),encrypted('RSA-OAEP','unsupported'),encrypted('RSA-OAEP','A256GCM','')]){
  const h=harness();companion(h,token);assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_TOKEN_REJECTED');
 }
});
test('companion token is quarantined after 401 and cannot be replayed or delete without a new review',async()=>{
 const token=jwt('companion-401'),h=harness(()=>json({},401));companion(h,token);
 h.core.importBrowserSession();const guard=await h.core.getAccountGuard();
 await assert.rejects(h.core.fetchChats(),authError);assert.equal(h.calls.length,1);
 assert.throws(()=>h.core.importBrowserSession(),error=>error.code==='BROWSER_SESSION_REJECTED');
 await assert.rejects(h.core.fetchChats(),authError);assert.equal(h.calls.length,1);
 await assert.rejects(h.core.assertAccountGuard(guard),error=>error.code==='ACCOUNT_GUARD_INVALID');
});

test('regression: a rejected captured token is never reused by the next read',async()=>{
  const h=harness();h.core.installHooks();await h.host(jwt());
  h.setHandler(()=>json({},401));
  await assert.rejects(h.core.fetchChats(),e=>e.httpStatus===401);
  const n=h.calls.length;
  await assert.rejects(h.core.fetchConversation(id(2)),e=>e.httpStatus===401);
  assert.equal(h.calls.length,n);assert.equal(h.core.diagnostics().rejectedAuthCount,1);
});
test('regression: first read and alternate token both 401; neither repeats on later calls',async()=>{
  const a=jwt('a'),b=jwt('b');const h=harness();h.cache(a,'a');h.cache(b,'b');
  h.setHandler(()=>json({},401));
  await assert.rejects(h.core.fetchChats(),e=>e.httpStatus===401);
  assert.equal(h.calls.length,2);assert.equal(new Set(h.calls.map(r=>r.token)).size,2);
  await assert.rejects(h.core.fetchChats(),e=>e.httpStatus===401);assert.equal(h.calls.length,2);
});
test('a new same-account cache token can recover a read after rejection',async()=>{
  const a=jwt('a'),b=jwt('b');const h=harness(req=>req.token===a?json({},401):json(list()));
  h.cache(a,'a');await assert.rejects(h.core.fetchChats(),authError);
  h.cache(b,'b');assert.equal((await h.core.fetchChats()).chats.length,1);
  assert.equal(h.calls.length,2);assert.equal(h.calls[1].token,b);
});
test('read retries at most one alternate even when a third cache token exists',async()=>{
  const h=harness(()=>json({},401));for (const tag of ['a','b','c'])h.cache(jwt(tag),tag);
  await assert.rejects(h.core.fetchChats(),authError);assert.equal(h.calls.length,2);
});
test('same rejected token in cache is not treated as a refresh',async()=>{
  const h=harness();h.core.installHooks();h.cache(jwt());await h.host(jwt());
  h.setHandler(()=>json({},401));await assert.rejects(h.core.fetchChats(),authError);
  assert.equal(h.calls.length,2);
  assert.equal(h.core.getLogSnapshot().entries.some(e=>e.outcome==='auth-refresh'),false);
});
test('an alternate successful captured token is considered before forcing cache',async()=>{
  const a=jwt('a'),b=jwt('b');const h=harness();h.core.installHooks();
  await h.host(b);await h.host(a);
  h.setHandler(req=>req.token===a?json({},401):json(list()));
  assert.equal((await h.core.fetchChats()).chats.length,1);
  assert.deepEqual(h.calls.slice(2).map(r=>r.token),[a,b]);
});
test('per-operation observed credentials are preferred over unrelated later capture',async()=>{
  const a=jwt('a'),b=jwt('b');const h=harness();h.core.installHooks();
  await h.host(a,'GetChats');await h.host(b);
  await h.core.fetchChats();assert.equal(h.calls.at(-1).token,a);
});
test('fresh token remains authoritative over an older operation template header',async()=>{
  const a=jwt('a'),b=jwt('b');const h=harness();h.core.installHooks();await h.host(a,'GetChats');
  h.cache(b,'b');h.setHandler(req=>req.token===a?json({},401):json(list()));
  await h.core.fetchChats();assert.equal(h.calls.at(-1).headers.get('authorization'),'Bearer '+b);
});
test('same token may be revalidated by a later successful HOST request',async()=>{
  const h=harness();h.cache(jwt());h.core.installHooks();h.setHandler(()=>json({},401));
  await assert.rejects(h.core.fetchChats(),authError);
  h.setHandler(req=>req.op==='GetChats'?json(list()):json(raw()));await h.host(jwt());
  assert.equal(h.core.diagnostics().rejectedAuthCount,0);await h.core.fetchChats();
});
test('a late host response started BEFORE rejection cannot resurrect that token',async()=>{
  let release,entered;const started=new Promise(r=>entered=r);const h=harness();h.cache(jwt());h.core.installHooks();
  h.setHandler(req=>req.op==='GetConversation'?new Promise(r=>{release=r;entered();}):json({},401));
  const pending=h.host(jwt());await started;
  await assert.rejects(h.core.fetchChats(),authError);
  release(json(raw()));await pending;
  await assert.rejects(h.core.getAuth(),authError);assert.equal(h.core.diagnostics().rejectedAuthCount,1);
});
test('opaque captured tokens have a bounded lifetime in memory',async()=>{
  const h=harness(undefined,{opaqueMaxAgeMs:30000});h.core.installHooks();await h.host('OPAQUE_TEST_TOKEN');
  assert.equal((await h.core.getAuth()).token,'OPAQUE_TEST_TOKEN');h.tick(30001);
  await assert.rejects(h.core.getAuth(),e=>e.code==='NO_USABLE_AUTH');
});
test('JWT expiry is still enforced',async()=>{
  const h=harness();h.cache(jwt('expired',{exp:(NOW-1)/1000}));
  await assert.rejects(h.core.getAuth(),e=>e.code==='NO_USABLE_AUTH');assert.equal(h.calls.length,0);
});
test('Sydney cache audience is preferred over broad Substrate with later expiry',async()=>{
  const a=jwt('sydney'),b=jwt('broad',{aud:'https://substrate.office.com',exp:(NOW+7200000)/1000});
  const h=harness();h.cache(b,'broad',{expiresOn:String((NOW+7200000)/1000)});h.cache(a,'sydney');
  assert.equal((await h.core.getAuth()).token,a);
});
test('Graph tokens cannot be used as fallback credentials',async()=>{
  const h=harness();h.cache(jwt('graph',{aud:'https://graph.microsoft.com'}));
  await assert.rejects(h.core.getAuth(),e=>e.code==='NO_USABLE_AUTH');assert.equal(h.calls.length,0);
});
test('retry never switches to another tenant in cache',async()=>{
  const a=jwt('a'),b=jwt('b',{tid:'99999999-9999-4999-8999-999999999999'});const h=harness(()=>json({},401));
  h.cache(a,'a');h.cache(b,'b',{realm:'99999999-9999-4999-8999-999999999999'});
  await assert.rejects(h.core.fetchChats(),authError);assert.equal(h.calls.length,1);
});
test('when a previously resolved page identity disappears, reads stop before cache fallback or another request',async()=>{
  const h=harness();h.core.installHooks();await h.host(jwt());h.setIdentity(null);
  h.cache(jwt('b',{oid:'33333333-3333-4333-8333-333333333333'}),'b',{localAccountId:'33333333-3333-4333-8333-333333333333'});
  h.setHandler(()=>json({},401));await assert.rejects(h.core.fetchChats(),error=>error.code==='ACCOUNT_UNVERIFIED');
  assert.equal(h.calls.length,1);
});
test('an initially unavailable page identity retains compatible single-account MSAL cache reads',async()=>{
 const h=harness();h.setIdentity(null);const token=jwt('initial-cache-only');h.cache(token);
 assert.equal((await h.core.getAuth()).token,token);
 await h.core.fetchChats();assert.equal(h.calls.length,1);assert.equal(h.calls[0].token,token);
 const multiple=harness();multiple.setIdentity(null);multiple.cache(jwt('initial-a'),'a');
 multiple.cache(jwt('initial-b',{oid:'33333333-3333-4333-8333-333333333333'}),'b',{localAccountId:'33333333-3333-4333-8333-333333333333'});
 await assert.rejects(multiple.core.getAuth(),error=>error.code==='AMBIGUOUS_ACCOUNT');assert.equal(multiple.calls.length,0);
});
test('HTTP 200 with an invalid read payload does not seed auth/templates',async()=>{
  const h=harness(()=>json({error:{code:'Unauthorized'}}));h.core.installHooks();await h.host(jwt());
  assert.equal(h.core.diagnostics().capturedAuthCount,0);
  assert.equal(h.core.getLogSnapshot().entries.at(-1).outcome,'application-error');
});
test('malformed JSON cannot be reported as a successful API read',async()=>{
  const h=harness(()=>new Response('not-json',{status:200}));h.cache(jwt());
  await assert.rejects(h.core.fetchChats(),e=>e.code==='UNREADABLE_JSON');
  assert.equal(h.core.diagnostics().capturedAuthCount,0);
});
test('401 logs contain safe challenge flags, never tokens or challenge contents',async()=>{
  const token=jwt(),h=harness(()=>json({},401,{'WWW-Authenticate':'Bearer error="insufficient_claims", claims="SECRET_CLAIMS"'}));
  h.cache(token);await assert.rejects(h.core.fetchChats(),authError);
  const logs=h.core.getLogSnapshot(),text=JSON.stringify(logs);
  assert(!text.includes(token));assert(!text.includes('SECRET_CLAIMS'));assert(!text.includes('authorization'));
  const event=logs.entries.find(e=>e.event==='auth-rejected');assert.equal(event.claimsChallenge,true);assert.equal(event.challengePresent,true);
});
test('403 read does not cause token retry roulette',async()=>{
  const h=harness(()=>json({},403));h.cache(jwt('a'),'a');h.cache(jwt('b'),'b');
  await assert.rejects(h.core.fetchChats(),e=>e.httpStatus===403);assert.equal(h.calls.length,1);
});
test('429 retry keeps the valid credential and respects configured retry bound',async()=>{
  const h=harness((req,calls)=>calls.length===1?json({},429,{'Retry-After':'0'}):json(list()),{maxRetries:1});h.cache(jwt());
  await h.core.fetchChats();assert.equal(h.calls.length,2);assert.equal(h.calls[0].token,h.calls[1].token);
});
test('read cancellation prevents an alternate request after a 401',async()=>{
  let stop=false;const h=harness(()=>{stop=true;return json({},401);});h.cache(jwt('a'),'a');h.cache(jwt('b'),'b');
  await assert.rejects(h.core.fetchChats(500,{shouldStop:()=>stop}),e=>e.code==='CANCELLED');assert.equal(h.calls.length,1);
});
test('pagination still works for an actual approved nextLink',async()=>{
  const url='https://substrate.office.com/m365Copilot/GetChats?request='+encodeURIComponent(JSON.stringify({source:'officeweb',continuationToken:'next'}));
  const h=harness((req,calls)=>json(calls.length===1?{...list([1]),hasMore:true,nextLink:url}:list([2])));h.cache(jwt());
  const result=await h.core.fetchChats(500);assert.equal(result.chats.length,2);assert.equal(result.coverage,'complete');
});
test('pagination cannot send the bearer token to an unrelated host',async()=>{
  const h=harness(()=>json({...list(),nextLink:'https://example.invalid/m365Copilot/GetChats'}));h.cache(jwt());
  await assert.rejects(h.core.fetchChats(),/outside/);assert.equal(h.calls.length,1);
});
test('stop during a list response prevents requesting its next page',async()=>{
  let stop=false;const url='https://substrate.office.com/m365Copilot/GetChats?request=%7B%7D';
  const h=harness(()=>{stop=true;return json({...list(),hasMore:true,nextLink:url});});h.cache(jwt());
  await assert.rejects(h.core.fetchChats(500,{shouldStop:()=>stop}),e=>e.code==='CANCELLED');assert.equal(h.calls.length,1);
});
test('DeleteConversation 401 is never automatically replayed',async()=>{
  const h=harness(()=>json({},401));h.cache(jwt('a'),'a');h.cache(jwt('b'),'b');const guard=await h.core.getAccountGuard();
  await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),authError);
  assert.equal(h.calls.length,1);assert.equal(h.calls[0].method,'POST');
  await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),e=>e.code==='ACCOUNT_GUARD_INVALID');assert.equal(h.calls.length,1);
});
test('ambiguous lost DeleteConversation response cannot be replayed in session',async()=>{
  const h=harness(()=>{throw Error('simulated lost response');});h.cache(jwt());const guard=await h.core.getAccountGuard();
  await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),e=>e.outcome==='unknown');
  await assert.rejects(h.core.deleteConversation(id(1),{accountGuard:guard}),e=>e.code==='DELETE_ALREADY_ATTEMPTED');assert.equal(h.calls.length,1);
});
test('accepted deletion keeps auth usable for a following list read',async()=>{
  const h=harness();h.cache(jwt());const guard=await h.core.getAccountGuard();await h.core.deleteConversation(id(1),{accountGuard:guard});
  await h.core.fetchChats();assert.equal(h.calls[0].op,'DeleteConversation');assert.equal(h.calls[1].op,'GetChats');
});
test('account guards are invalidated on unresolved authentication, even after recovery',async()=>{
  const h=harness(()=>json({},401));h.cache(jwt());const guard=await h.core.getAccountGuard();await assert.rejects(h.core.fetchChats(),authError);
  h.cache(jwt('new'),'new');h.setHandler(()=>json(list()));await h.core.fetchChats();
  await assert.rejects(h.core.assertAccountGuard(guard),e=>e.code==='ACCOUNT_GUARD_INVALID');assert.notEqual(await h.core.getAccountGuard(),guard);
});
test('sidebar hint suffix is stripped without modifying the live DOM',async()=>{
  const text='DEMO conversation titlePress Tab to access the More options\nbutton.';
  const h=harness();h.setAnchors([{href:'https://m365.cloud.microsoft/chat/conversation/'+id(1),textContent:text}]);
  assert.equal(h.core.discoverDOM()[0].chatName,'DEMO conversation title');
});
test('DOM scans cannot overwrite an API-provided title',async()=>{
  const h=harness();h.cache(jwt());await h.core.fetchChats();h.setAnchors([{href:'https://m365.cloud.microsoft/chat/conversation/'+id(1),textContent:'WrongPress Tab to access the More options button.'}]);
  assert.equal(h.core.discoverDOM()[0].chatName,'Demo chat 1');
});
test('regression: 96-item preparation halts after the first unrecoverable 401',async()=>{
  let reads=0;const h=deletionHarness({fetchConversation:async()=>{reads++;throw fault('HTTP_401',401);}});
  const review=await h.session.prepare(rows(Array.from({length:96},(_,i)=>i+1)),{mode:'direct'});
  assert.equal(reads,1);assert.equal(review.phase,'blocked');assert.equal(review.totalRecords,0);
  assert.equal(review.targets.filter(t=>t.status==='not-attempted').length,95);assert.equal(review.canConfirmFirst,false);
  assert.equal(h.posts.length,0);assert.throws(()=>h.session.confirmFirst());
});
test('10 records need two confirmations but no per-conversation approval',async()=>{
  const h=deletionHarness({fetchConversation:async cid=>raw(cid,10)});await h.session.prepare(rows());
  assert.equal(h.session.snapshot().canConfirmFirst,true);h.session.confirmFirst();assert.equal(h.posts.length,0);
  h.session.confirmFinal({phrase:'DELETE 1'});await h.session.execute();assert.equal(h.posts.length,1);
});
test('11 records must be explicitly approved before confirmation one',async()=>{
  const h=deletionHarness({fetchConversation:async cid=>raw(cid,11)});await h.session.prepare(rows());
  assert.equal(h.session.snapshot().canConfirmFirst,false);assert.throws(()=>h.session.confirmFirst(),e=>e.code==='REVIEW_REQUIRED');
  h.session.approve(id(1));h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 1'});await h.session.execute();assert.equal(h.posts.length,1);
});
test('a failed record count remains unknown and can never be approved into zero',async()=>{
  const h=deletionHarness({fetchConversation:async()=>{throw fault('HTTP_403',403);}});const review=await h.session.prepare(rows());
  assert.equal(review.targets[0].count,null);assert.equal(review.canConfirmFirst,false);assert.equal(review.phase,'blocked');
  assert.throws(()=>h.session.approve(id(1)));assert.equal(h.posts.length,0);
});
test('backup mode downloads before second confirmation and requires saved acknowledgement',async()=>{
  const h=deletionHarness();await h.session.prepare(rows(),{mode:'backup'});h.session.confirmFirst();assert.equal(h.posts.length,0);
  await h.session.prepareBackup();assert.equal(h.backups.length,1);
  assert.throws(()=>h.session.confirmFinal({phrase:'DELETE 1'}),e=>e.code==='BACKUP_ACK_REQUIRED');
  h.session.confirmFinal({phrase:'DELETE 1',backupSaved:true});await h.session.execute();assert.equal(h.posts.length,1);
});
test('backup creation failure prevents every delete',async()=>{
  const h=deletionHarness({backup:async()=>{throw Error('disk/download setup failed');}});await h.session.prepare(rows(),{mode:'backup'});h.session.confirmFirst();
  const snap=await h.session.prepareBackup();assert.equal(snap.phase,'blocked');assert.equal(h.posts.length,0);
});
test('prune never calls backup and requires accepting the unknown scope',async()=>{
  const h=deletionHarness();const s=QuickPruneCore.createSession(h.deps,{spacingMs:0});
  const p=await s.prepare(rows([1,2]),{scope:'known-ids-only',coverage:'complete'});
  assert.equal(p.scope,'known-ids-only');assert.equal(p.coverage,'unknown');
  await assert.rejects(s.execute(),e=>e.code==='INVALID_PHASE');assert.equal(h.posts.length,0);
  s.accept();assert.equal((await s.execute()).accepted,2);assert.equal(h.posts.length,2);assert.equal(h.backups.length,0);assert.equal(h.reads.length,0);
});
test('after direct deletion, a new prune cannot inherit confirmations',async()=>{
  const h=deletionHarness();await h.session.prepare(rows());h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 1'});await h.session.execute();
  const next=QuickPruneCore.createSession(h.deps,{spacingMs:0});await next.prepare(rows([2,3]),{scope:'known-ids-only'});
  assert.equal(next.snapshot().confirmationCount,0);assert.equal(next.snapshot().canAccept,true);
  await assert.rejects(next.execute());assert.equal(h.posts.length,1);
});
test('content change with same record count blocks deletion',async()=>{
  let read=0;const h=deletionHarness({fetchConversation:async cid=>{const c=raw(cid);if(read++)c.messages[0].text='edited';return c;}});
  await h.session.prepare(rows());h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 1'});
  const result=await h.session.execute();assert.equal(result.errorCode,'CONTENT_CHANGED');assert.equal(h.posts.length,0);
});
test('cancelling during the pre-delete read sends no POST',async()=>{
  let read=0,h;h=deletionHarness({fetchConversation:async cid=>{if(read++)h.session.cancel();return raw(cid);}});
  await h.session.prepare(rows());h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 1'});await h.session.execute();assert.equal(h.posts.length,0);
});
for (const mode of ['direct','backup']) {
  test(`selected ${mode} cancellation during final core authentication sends no POST`,async()=>{
    const h=harness(q=>q.op==='DeleteConversation'?new Response(null,{status:204}):json(raw(q.request.conversationId)));
    h.cache(jwt());let session;
    session=DeleteCore.createSession({
      getAccountGuard:()=>h.core.getAccountGuard(),assertAccountGuard:g=>h.core.assertAccountGuard(g),
      fetchConversation:cid=>h.core.fetchConversation(cid),createRecord:(r,s)=>ArchiveCore.createRecord(r,s,{source:'api'}),
      backup:async()=>({downloadInitiated:true,succeeded:2,failed:0}),
      deleteConversation:(cid,options)=>{const pending=h.core.deleteConversation(cid,options);session.cancel();return pending;}
    },{spacingMs:0});
    await session.prepare(rows([1,2]),{mode});session.confirmFirst();
    if(mode==='backup')await session.prepareBackup();
    session.confirmFinal({phrase:'DELETE 2',backupSaved:true});
    const result=await session.execute();
    assert.equal(result.phase,'cancelled');assert.equal(result.accepted,0);assert.equal(result.notAttempted,2);
    assert.equal(result.results.length,0);assert.equal(h.calls.filter(q=>q.method==='POST').length,0);
    assert.equal(h.core.canAttemptDelete(id(1)),true);
  });
}
test('account change during pre-delete read sends no POST',async()=>{
  let changed=false,read=0;const h=deletionHarness({assertAccountGuard:async()=>{if(changed)throw fault('ACCOUNT_CHANGED');return true;},
    fetchConversation:async cid=>{if(read++)changed=true;return raw(cid);}});
  await h.session.prepare(rows());h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 1'});await h.session.execute();assert.equal(h.posts.length,0);
});
test('auth error during execution stops before other conversations',async()=>{
  let reads=0;const h=deletionHarness({fetchConversation:async cid=>{if(++reads>2)throw fault('AUTHENTICATION_REQUIRED',401);return raw(cid);}});
  await h.session.prepare(rows([1,2]));h.session.confirmFirst();h.session.confirmFinal({phrase:'DELETE 2'});
  const snap=await h.session.execute();assert.equal(h.posts.length,0);assert.equal(reads,3);assert.equal(snap.phase,'stopped');
});
test('backup raw response, checksum and import remain lossless',async()=>{
  const original={data:{conversation:raw()},extra:{unknown:'kept'}};
  const record=ArchiveCore.createRecord(original,{}, {source:'api'});
  const backup=await ArchiveCore.makeBackup([record],{exporterVersion:'2.2.1'});
  const imported=await ArchiveCore.parseImport(JSON.stringify(backup));
  assert.equal(JSON.stringify(imported.records[0].raw),JSON.stringify(original));assert.equal(imported.integrity.status,'verified');
});
test('changed backup checksum is rejected',async()=>{
  const backup=await ArchiveCore.makeBackup([ArchiveCore.createRecord(raw())]);backup.records[0].raw.messages[0].text='tampered';
  await assert.rejects(ArchiveCore.parseImport(JSON.stringify(backup)),/integrity check failed/);
});
test('encrypted sessionStorage cache still decrypts with the correct client context',async()=>{
  const h=harness(),keyBytes=webcrypto.getRandomValues(new Uint8Array(32)),nonce=webcrypto.getRandomValues(new Uint8Array(16));
  const base=await webcrypto.subtle.importKey('raw',keyBytes,'HKDF',false,['deriveKey']);
  const derived=await webcrypto.subtle.deriveKey({name:'HKDF',salt:nonce,hash:'SHA-256',info:new TextEncoder().encode(CLIENT)},base,{name:'AES-GCM',length:256},false,['encrypt']);
  const token=jwt();const plain=JSON.stringify({credentialType:'AccessToken',secret:token,localAccountId:OID,realm:TID,expiresOn:String((NOW+3600000)/1000)});
  const cipher=await webcrypto.subtle.encrypt({name:'AES-GCM',iv:new Uint8Array(12)},derived,new TextEncoder().encode(plain));
  h.env.document.cookie='msal.cache.encryption='+encodeURIComponent(JSON.stringify({key:Buffer.from(keyBytes).toString('base64url'),id:'test'}));
  h.env.sessionStorage.setItem('msal.3.token.keys.'+CLIENT,JSON.stringify({accessToken:['test-accesstoken']}));
  h.env.sessionStorage.setItem('test-accesstoken',JSON.stringify({nonce:Buffer.from(nonce).toString('base64url'),data:Buffer.from(cipher).toString('base64url')}));
  assert.equal((await h.core.getAuth()).token,token);
});
