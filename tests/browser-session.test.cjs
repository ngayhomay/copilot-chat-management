'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {installBrowserSessionCapture}=require('../src/browser-session.js');

const NOW=Date.UTC(2026,11,11,12);
const OID='11111111-1111-4111-8111-111111111111';
const TID='22222222-2222-4222-8222-222222222222';
const OTHER='33333333-3333-4333-8333-333333333333';
const b64=value=>Buffer.from(typeof value==='string'?value:JSON.stringify(value)).toString('base64url');
const jwt=(claims={})=>[b64({typ:'JWT',alg:'RS256'}),b64({aud:'https://substrate.office.com/sydney',oid:OID,tid:TID,exp:(NOW+3600000)/1000,...claims}),'TESTSIGNATURE'].join('.');
const jwe=(header={alg:'dir',enc:'A256GCM'},key='')=>[b64(header),key,b64('0123456789ab'),b64('encrypted-token-content-placeholder'),b64('0123456789abcdef')].join('.');
const socketUrl=(token=jwt(),path='Chathub',oid=OID,tid=TID)=>'wss://substrate.office.com/m365Copilot/'+path+'/'+oid+'@'+tid+'?scenario=OfficeWeb&access_token='+encodeURIComponent(token);

function harness({page='https://m365.cloud.microsoft/chat',maxAgeMs=300000}={}) {
 let clock=NOW;
 const instances=[],effects=[];
 class NativeWebSocket extends EventTarget {
  static CONNECTING=0;static OPEN=1;static CLOSING=2;static CLOSED=3;
  constructor(...args) {
   super();
   if(args[0]==='THROW_NATIVE')throw nativeError;
   this.args=args;this.url=String(args[0]);this.constructedAs=new.target;this.sent=[];
   instances.push(this);
  }
  send(value){this.sent.push(value);}
 }
 const nativeError=new TypeError('native constructor failure');
 const forbidden=name=>(...args)=>{effects.push({name,args});throw Error('Unexpected '+name);};
 const storage={getItem(){return null;},setItem:forbidden('storage write'),removeItem:forbidden('storage remove'),clear:forbidden('storage clear')};
 const env={WebSocket:NativeWebSocket,location:{href:page},URL,TextDecoder,Uint8Array,atob,
  localStorage:storage,sessionStorage:storage,fetch:forbidden('fetch'),postMessage:forbidden('postMessage'),
  chrome:{runtime:{sendMessage:forbidden('extension message')},storage:{local:{set:forbidden('extension storage')},session:{set:forbidden('extension session')}}}};
 const controller=installBrowserSessionCapture(env,{now:()=>clock,maxAgeMs});
 return {env,controller,instances,effects,NativeWebSocket,nativeError,tick(ms){clock+=ms;},
  create(url=socketUrl(),protocols){return protocols===undefined?new env.WebSocket(url):new env.WebSocket(url,protocols);},
  open(url=socketUrl()){const socket=new env.WebSocket(url);socket.dispatchEvent(new Event('open'));return socket;}};
}

test('native session capture waits for socket open and exposes only a cloned memory credential',()=>{
 const h=harness(),token=jwt(),socket=h.create(socketUrl(token));
 assert.equal(h.controller.read(),null);
 socket.dispatchEvent(new Event('error'));assert.equal(h.controller.read(),null);
 socket.dispatchEvent(new Event('open'));
 const captured=h.controller.read();
 assert.equal(captured.token,token);assert.equal(captured.oid,OID);assert.equal(captured.tid,TID);
 assert.equal(captured.expiresAt,NOW+3600000);assert.equal(captured.capturedAt,NOW);
 assert.equal(captured.origin,'https://m365.cloud.microsoft');assert.equal(captured.source,'websocket');
 captured.token='mutated';assert.equal(h.controller.read().token,token);
 assert.deepEqual(h.effects,[]);
});

test('native session accessor is immutable and repeated installation does not stack wrappers',()=>{
 const h=harness(),wrapped=h.env.WebSocket;
 assert.equal(installBrowserSessionCapture(h.env,{now:()=>NOW}),h.controller);
 assert.equal(h.env.WebSocket,wrapped);
 const descriptor=Object.getOwnPropertyDescriptor(h.env,'__ISC4_M365_SESSION__');
 assert.equal(descriptor.writable,false);assert.equal(descriptor.configurable,false);assert.equal(descriptor.enumerable,false);
 assert.equal(typeof h.env.__ISC4_M365_SESSION__,'function');
 assert.equal(h.env.__ISC4_M365_SESSION__(),null);
 assert.throws(()=>{h.env.__ISC4_M365_SESSION__=()=>({token:'forged'});},TypeError);
 h.open();assert.equal(h.env.__ISC4_M365_SESSION__().token,jwt());
});

test('native session status reports only an immutable state and retains expiry after clearing',()=>{
 const h=harness(),token=jwe();
 const descriptor=Object.getOwnPropertyDescriptor(h.env,'__ISC4_M365_SESSION_STATUS__');
 assert.equal(descriptor.writable,false);assert.equal(descriptor.configurable,false);assert.equal(descriptor.enumerable,false);
 assert.equal(typeof descriptor.value,'function');
 assert.throws(()=>{h.env.__ISC4_M365_SESSION_STATUS__=()=>({state:'forged'});},TypeError);
 const check=state=>{
  for(const value of [h.controller.status(),h.env.__ISC4_M365_SESSION_STATUS__()]) {
   assert.deepEqual(value,{state});assert(Object.isFrozen(value));assert.deepEqual(Object.keys(value),['state']);
   const serialized=JSON.stringify(value);for(const secret of [token,OID,TID,'capturedAt','expiresAt','origin'])assert(!serialized.includes(secret));
  }
 };
 check('waiting');h.create();check('waiting');h.open(socketUrl(token));check('ready');
 h.tick(300000);assert.equal(h.controller.read(),null);check('expired');assert.equal(h.env.__ISC4_M365_SESSION__(),null);check('expired');
 h.open();check('ready');assert.deepEqual(h.effects,[]);
});

test('native session status reports unavailable when observation cannot run',()=>{
 const outside=harness({page:'https://example.test/chat'});
 assert.deepEqual(outside.controller.status(),{state:'unavailable'});
 for(const native of [undefined,function Native(){}]) {
  const env={location:{href:'https://m365.cloud.microsoft/chat'},atob,TextDecoder};
  Object.defineProperty(env,'WebSocket',{value:native,writable:false,configurable:false});
  const controller=installBrowserSessionCapture(env,{now:()=>NOW});
  assert.deepEqual(controller.status(),{state:'unavailable'});assert.equal(controller.read(),null);
  assert.deepEqual(env.__ISC4_M365_SESSION_STATUS__(),{state:'unavailable'});
 }
 assert.deepEqual(installBrowserSessionCapture(null).status(),{state:'unavailable'});
 const changed=harness();changed.open();changed.env.location.href='https://copilot.cloud.microsoft/chat';
 assert.deepEqual(changed.controller.status(),{state:'unavailable'});assert.equal(changed.controller.read(),null);
});

test('legacy immutable session accessors get a safe status adapter without another socket wrapper',()=>{
 let clock=NOW,value=null;
 const NativeWebSocket=function NativeWebSocket(){};
 const env={location:{href:'https://m365.cloud.microsoft/chat'},WebSocket:NativeWebSocket,atob,TextDecoder};
 Object.defineProperty(env,'__ISC4_M365_SESSION__',{value:()=>{
  if(value && clock-value.capturedAt>=300000)value=null;
  return value;
 },writable:false,configurable:false,enumerable:false});
 const controller=installBrowserSessionCapture(env,{now:()=>clock});
 assert.equal(env.WebSocket,NativeWebSocket);assert.deepEqual(controller.status(),{state:'waiting'});
 value={token:jwt(),oid:OID,tid:TID,expiresAt:NOW+3600000,capturedAt:NOW,origin:'https://m365.cloud.microsoft',source:'websocket'};
 assert.deepEqual(controller.status(),{state:'ready'});assert.equal(controller.read().token,jwt());
 const captured=value;value=null;assert.deepEqual(controller.status(),{state:'waiting'});value=captured;
 clock+=300000;assert.equal(controller.read(),null);value=null;
 assert.deepEqual(controller.status(),{state:'expired'});assert.deepEqual(env.__ISC4_M365_SESSION_STATUS__(),{state:'expired'});
 value={token:'secret',origin:'https://evil.example',capturedAt:clock,expiresAt:null};
 assert.deepEqual(controller.status(),{state:'unavailable'});
});

test('separate bundles reuse native session status and preserve the original lifetime',async()=>{
 const h=harness(),wrapped=h.env.WebSocket;h.open(socketUrl(jwe()));
 const second=await import('../src/browser-session.js?status-reuse');
 const reused=second.installBrowserSessionCapture(h.env,{now:()=>NOW+300000,maxAgeMs:900000});
 assert.equal(h.env.WebSocket,wrapped);
 // The first installation owns its clock and lifetime, including after a later bundle asks for more time.
 assert.deepEqual(reused.status(),{state:'ready'});h.tick(300000);assert.equal(reused.read(),null);
 assert.deepEqual(reused.status(),{state:'expired'});assert.deepEqual(h.env.__ISC4_M365_SESSION_STATUS__(),{state:'expired'});
});

test('native session capture accepts exact M365 HTTPS origins and both ChatHub paths',()=>{
 for(const host of ['m365.cloud.microsoft','copilot.cloud.microsoft','microsoft365.com','www.microsoft365.com','m365.microsoft.com']) {
  for(const path of ['Chathub','ChathubV2','chathubv2']) {
   const h=harness({page:'https://'+host+'/chat'});h.open(socketUrl(jwt(),path));
   assert.equal(h.controller.read()?.origin,'https://'+host,host+' '+path);
  }
 }
 const encoded=harness();encoded.open(socketUrl().replace(OID+'@'+TID,OID+'%40'+TID));
 assert.equal(encoded.controller.read()?.oid,OID);
});

test('native session capture does not install a socket wrapper outside supported HTTPS pages',()=>{
 for(const page of ['http://m365.cloud.microsoft/chat','https://example.test/chat','https://m365.cloud.microsoft.example.test/chat','https://copilot.microsoft.com/','file:///m365.html']) {
  const h=harness({page});assert.equal(h.env.WebSocket,h.NativeWebSocket,page);
  h.open();assert.equal(h.controller.read(),null,page);assert.deepEqual(h.effects,[]);
 }
});

test('native session capture requires one access_token on the exact protected socket endpoint',()=>{
 const valid=socketUrl(),token=jwt();
 const cases=[
  valid.replace('wss:','https:'),valid.replace('substrate.office.com','example.test'),
  valid.replace('substrate.office.com','substrate.office.com.example.test'),
  valid.replace('substrate.office.com','user:password@substrate.office.com'),
  valid.replace('substrate.office.com','substrate.office.com:444'),valid+'#fragment',
  valid.replace('/m365Copilot/','/other/'),valid.replace('/Chathub/','/GetChats/'),
  valid.replace(OID+'@'+TID,OID+'@'+TID+'/extra'),valid.replace(OID,'not-an-account'),
  valid.replace('access_token=','token='),valid.replace(/&access_token=.*/,''),
  valid+'&access_token='+encodeURIComponent(token),valid+'&access_token='+encodeURIComponent(jwt({jti:'different'})),
  valid+'&token='+encodeURIComponent(token)
 ];
 for(const url of cases){const h=harness();h.open(url);assert.equal(h.controller.read(),null,url.split('?')[0]);}
});

test('native JWT socket capture binds resource and identity to the socket and enforces validity',()=>{
 const invalid=[
  {aud:'https://graph.microsoft.com'},{aud:'https://substrate.office.com/sydney.evil'},
  {oid:OTHER},{tid:OTHER},{oid:null},{tid:null},{exp:null},{exp:'not-a-date'},
  {exp:(NOW-1)/1000},{exp:(NOW+30000)/1000},{nbf:(NOW+120000)/1000},{nbf:'invalid'}
 ];
 for(const claims of invalid){const h=harness();h.open(socketUrl(jwt(claims)));assert.equal(h.controller.read(),null,JSON.stringify(claims));}
 for(const aud of ['https://substrate.office.com','https://substrate.office.com/sydney',['https://graph.microsoft.com','https://substrate.office.com/sydney']]) {
  const h=harness();h.open(socketUrl(jwt({aud})));assert.equal(h.controller.read()?.token,jwt({aud}));
 }
});

test('native socket capture accepts supported compact direct and RSA encrypted tokens',()=>{
 const formats=[
  [{alg:'dir',enc:'A256GCM'},''],[{alg:'dir',enc:'A128GCM'},''],
  [{alg:'dir',enc:'A256CBC-HS512'},''],[{alg:'RSA-OAEP',enc:'A256GCM'},b64('wrapped-key')],
  [{alg:'RSA-OAEP-256',enc:'A256GCM'},b64('wrapped-key')]
 ];
 for(const [header,key] of formats){const h=harness(),token=jwe(header,key);h.open(socketUrl(token));assert.equal(h.controller.read()?.token,token,header.alg+' '+header.enc);assert.equal(h.controller.read().expiresAt,null);}
});

test('native socket capture rejects malformed or unsupported encrypted-token shapes',()=>{
 const invalid=[
  jwe({alg:'dir',enc:'A256GCM'},b64('unexpected-key')),jwe({alg:'RSA-OAEP',enc:'A256GCM'}),
  jwe({alg:'RSA-OAEP-256',enc:'A256GCM'}),jwe({alg:'none',enc:'A256GCM'}),
  jwe({alg:'dir'}),jwe({alg:'dir',enc:'unsupported'}),jwe().replace(/\.[^.]+$/,''),
  'opaque-token-without-a-supported-compact-format',jwt()+'.extra',jwe().replace(/\.[^.]+$/,'..')
 ];
 for(const token of invalid){const h=harness();h.open(socketUrl(token));assert.equal(h.controller.read(),null);}
});

test('native session freshness remains bound to its original capture time across reads',()=>{
 const h=harness(),token=jwe();h.open(socketUrl(token));
 h.tick(200000);assert.equal(h.controller.read().capturedAt,NOW);
 h.tick(100001);assert.equal(h.controller.read(),null);
});

test('native session capture drops credentials on origin changes and rechecks a delayed socket open',()=>{
 const h=harness();h.open();assert(h.controller.read());
 h.env.location.href='https://copilot.cloud.microsoft/chat';assert.equal(h.controller.read(),null);
 h.env.location.href='https://m365.cloud.microsoft/chat';assert.equal(h.controller.read(),null);
 const delayed=harness(),socket=delayed.create(socketUrl(jwt({exp:(NOW+60000)/1000})));
 delayed.tick(30001);socket.dispatchEvent(new Event('open'));assert.equal(delayed.controller.read(),null);
});

test('native JWT socket capture expires when its token reaches the validity margin',()=>{
 const h=harness(),token=jwt({exp:(NOW+60000)/1000});h.open(socketUrl(token));
 assert.equal(h.controller.read()?.token,token);
 h.tick(30001);assert.equal(h.controller.read(),null);assert.deepEqual(h.controller.status(),{state:'expired'});
});

test('a late older socket open cannot replace a newer successful session',()=>{
 const h=harness(),older=jwt({jti:'older'}),newer=jwt({jti:'newer'});
 const socketA=h.create(socketUrl(older));h.tick(1000);const socketB=h.create(socketUrl(newer));
 socketB.dispatchEvent(new Event('open'));const captured=h.controller.read();
 h.tick(1000);socketA.dispatchEvent(new Event('open'));
 assert.equal(h.controller.read().token,newer);assert.equal(h.controller.read().capturedAt,captured.capturedAt);
 assert.deepEqual(h.controller.status(),{state:'ready'});
});

test('a newer failed socket does not suppress an older successful socket',()=>{
 const h=harness(),older=jwt({jti:'older'}),newer=jwt({jti:'newer'});
 const socketA=h.create(socketUrl(older));const socketB=h.create(socketUrl(newer));
 socketB.dispatchEvent(new Event('error'));socketA.dispatchEvent(new Event('open'));
 assert.equal(h.controller.read().token,older);assert.deepEqual(h.controller.status(),{state:'ready'});
 const failed=h.create(socketUrl(jwt({jti:'failed-later'})));failed.dispatchEvent(new Event('error'));
 assert.equal(h.controller.read().token,older);
});

test('native WebSocket wrapping preserves constructor arguments, subclassing and static constants',()=>{
 const h=harness(),protocols=['json','binary'],url=new URL(socketUrl());
 const socket=new h.env.WebSocket(url,protocols);
 assert.equal(socket.args.length,2);assert.equal(socket.args[0],url);assert.equal(socket.args[1],protocols);
 assert(socket instanceof h.NativeWebSocket);assert(socket instanceof h.env.WebSocket);
 for(const key of ['CONNECTING','OPEN','CLOSING','CLOSED'])assert.equal(h.env.WebSocket[key],h.NativeWebSocket[key]);
 class SubSocket extends h.env.WebSocket {}
 const sub=new SubSocket(socketUrl());assert(sub instanceof SubSocket);assert(sub instanceof h.NativeWebSocket);
 assert.equal(sub.constructedAs,SubSocket);
 assert.throws(()=>h.env.WebSocket(socketUrl()),TypeError);
 assert.throws(()=>new h.env.WebSocket('THROW_NATIVE'),error=>error===h.nativeError);
 let coercions=0;
 const coercible={toString(){coercions++;return socketUrl();}},coerced=new h.env.WebSocket(coercible);
 coerced.dispatchEvent(new Event('open'));assert.equal(coercions,1);
 socket.send('private chat message');assert.deepEqual(socket.sent,['private chat message']);
 assert.deepEqual(h.effects,[]);
});

test('native socket capture never writes browser storage or sends tokens elsewhere',()=>{
 const h=harness(),token=jwt();h.open(socketUrl(token));assert.equal(h.controller.read()?.token,token);
 h.tick(1000);h.controller.read();assert.deepEqual(h.effects,[]);
});

function discoveryHarness({entries=[],nativeFetch,XMLHttpRequest,timers=false,WebSocket}={}) {
 let clock=NOW;const effects=[],callbacks=[],fetchCalls=[],storageReads=[];
 class MemoryStorage {
  constructor(values=[]){this.values=new Map(values);}
  get length(){return this.values.size;}
  key(index){return [...this.values.keys()][index]??null;}
  getItem(key){storageReads.push(key);return this.values.get(key)??null;}
  setItem(){effects.push('storage-write');throw Error('No persistence expected');}
  removeItem(){effects.push('storage-remove');throw Error('No persistence expected');}
 }
 const env={location:{href:'https://copilot.cloud.microsoft/'},URL,Headers,Request,TextDecoder,atob,
  localStorage:new MemoryStorage(entries),sessionStorage:new MemoryStorage(),XMLHttpRequest,WebSocket,
  fetch(...args){fetchCalls.push({thisValue:this,args});return nativeFetch?Reflect.apply(nativeFetch,this,args):Promise.resolve({ok:true});},
  postMessage(){effects.push('post-message');throw Error('No message expected');}};
 if(timers)env.setInterval=(callback,delay)=>{callbacks.push({callback,delay});return {unref(){}};};
 const originalFetch=env.fetch;
 const controller=installBrowserSessionCapture(env,{now:()=>clock});
 return {env,controller,effects,fetchCalls,storageReads,callbacks,originalFetch,tick(ms){clock+=ms;},
  seed(key,value,storage='localStorage'){env[storage].values.set(key,value);},
  poll(){for(const {callback} of callbacks)callback();}};
}
const httpUrl='https://substrate.office.com/m365Copilot/Chat';
const flush=()=>Promise.resolve().then(()=>Promise.resolve());

test('document-start fetch discovery observes successful resource headers without reading bodies or changing promise identity',async()=>{
 let resolve;const pending=new Promise(done=>resolve=done),h=discoveryHarness({nativeFetch(){return pending;}}),token=jwt({jti:'fetch'});
 const options={method:'POST',headers:new Headers({authorization:'Bearer '+token}),get body(){throw Error('observer read request body');}};
 const sentinel={caller:true},actual=h.env.fetch.call(sentinel,httpUrl,options);
 assert.equal(actual,pending);assert.equal(h.fetchCalls.length,1);assert.equal(h.fetchCalls[0].thisValue,sentinel);
 assert.equal(h.fetchCalls[0].args[0],httpUrl);assert.equal(h.fetchCalls[0].args[1],options);assert.equal(h.controller.read(),null);
 const response={ok:true,get body(){throw Error('observer read response body');},clone(){throw Error('observer cloned response');}};
 resolve(response);assert.equal(await actual,response);await flush();
 assert.equal(h.controller.read().token,token);assert.equal(h.controller.read().source,'fetch-header');assert.deepEqual(h.effects,[]);
});

test('fetch discovery respects native Request header overrides, URL coercion, and internal request suppression',async()=>{
 const a=jwt({jti:'request-a'}),b=jwt({jti:'request-b'});
 const cases=[
  [new Request(httpUrl,{headers:{authorization:'Bearer '+a}}),undefined,a],
  [new Request(httpUrl,{headers:{authorization:'Bearer '+a}}),{headers:undefined},a],
  [new Request(httpUrl,{headers:{authorization:'Bearer '+a}}),{headers:new Headers()},null],
  [new Request(httpUrl,{headers:{authorization:'Bearer '+a}}),{headers:{authorization:'Bearer '+b}},b],
  [new URL(httpUrl),{headers:[['authorization','Bearer '+b]]},b],
 ];
 for(const [input,init,expected] of cases){const h=discoveryHarness();await h.env.fetch(input,init);await flush();assert.equal(h.controller.read()?.token??null,expected);}
 const own=discoveryHarness(),init={headers:{authorization:'Bearer '+a}};
 Object.defineProperty(init,Symbol.for('isc4.m365.internal-request'),{value:true});
 await own.env.fetch(httpUrl,init);await flush();assert.equal(own.controller.read(),null);
 let coercions=0;
 const urlLike={toString(){coercions++;return httpUrl;}},coerced=discoveryHarness({nativeFetch(url){String(url);return Promise.resolve({ok:true});}});
 await coerced.env.fetch(urlLike,{headers:{authorization:'Bearer '+a}});await flush();assert.equal(coercions,1);assert.equal(coerced.controller.read(),null);
});

test('fetch discovery preserves native throws and rejections and ignores unsuccessful or unrelated resource requests',async()=>{
 const failure=new TypeError('synthetic native failure'),token=jwt();
 const thrown=discoveryHarness({nativeFetch(){throw failure;}});
 assert.throws(()=>thrown.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}}),error=>error===failure);
 const rejected=Promise.reject(failure),h=discoveryHarness({nativeFetch(){return rejected;}});
 assert.equal(h.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}}),rejected);await assert.rejects(rejected,error=>error===failure);await flush();assert.equal(h.controller.read(),null);
 for(const url of ['https://example.test/m365Copilot/Chat','https://substrate.office.com.example.test/m365Copilot/Chat','http://substrate.office.com/m365Copilot/Chat',
  'https://user:password@substrate.office.com/m365Copilot/Chat','https://substrate.office.com:444/m365Copilot/Chat','https://substrate.office.com/other/Chat']){
  const outside=discoveryHarness();await outside.env.fetch(url,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(outside.controller.read(),null,url);
 }
 const denied=discoveryHarness({nativeFetch(){return Promise.resolve({ok:false,status:401});}});await denied.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(denied.controller.read(),null);
 for(const token of [jwt({aud:'https://graph.microsoft.com'}),jwt({oid:'invalid'}),jwt({nbf:'invalid'}),jwe()]){
  const wrong=discoveryHarness();await wrong.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(wrong.controller.read(),null);
 }
});

test('native discovery supports only the two exact substrate resource aliases and allowed audiences',async()=>{
 for(const host of ['substrate.office.com','substrate.svc.cloud.microsoft'])for(const audience of ['https://'+host,'https://'+host+'/sydney']){
  const token=jwt({aud:audience}),h=discoveryHarness();await h.env.fetch('https://'+host+'/m365Copilot/Chat',{headers:{authorization:'Bearer '+token}});await flush();
  assert.equal(h.controller.read()?.token,token,host+' '+audience);
  const ws=harness();ws.open(socketUrl(token).replace('substrate.office.com',host));assert.equal(ws.controller.read()?.token,token);
 }
});

test('fetch rediscovery and exporter requests cannot renew an original capture deadline',async()=>{
 const token=jwt({jti:'same-fetch-token'}),h=discoveryHarness();
 await h.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(h.controller.read().capturedAt,NOW);
 h.tick(200000);await h.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(h.controller.read().capturedAt,NOW);
 h.tick(100001);assert.equal(h.controller.read(),null);
 await h.env.fetch(httpUrl,{headers:{authorization:'Bearer '+token}});await flush();assert.equal(h.controller.read(),null);assert.equal(h.controller.status().state,'expired');
});

test('XHR discovery preserves native method values and observes only successful Authorization JWT use',()=>{
 const seen=[],failure=new TypeError('synthetic XHR native failure'),token=jwt({jti:'xhr'});
 class NativeXHR extends EventTarget{
  open(...args){if(args[1]==='THROW')throw failure;seen.push(['open',this,args]);return 'opened';}
  setRequestHeader(...args){if(args[0]==='THROW')throw failure;seen.push(['header',this,args]);return 'header-set';}
  send(...args){seen.push(['send',this,args]);return 'sent';}
 }
 const h=discoveryHarness({XMLHttpRequest:NativeXHR}),xhr=new h.env.XMLHttpRequest(),body={private:true};
 assert.equal(xhr.open('POST',httpUrl,false),'opened');assert.equal(xhr.setRequestHeader('Authorization','Bearer '+token),'header-set');
 assert.equal(xhr.send(body),'sent');assert.equal(seen.at(-1)[2][0],body);assert.equal(h.controller.read(),null);
 xhr.status=200;xhr.dispatchEvent(new Event('load'));assert.equal(h.controller.read()?.token,token);assert.equal(h.controller.read().source,'xhr-header');
 assert.throws(()=>xhr.open('GET','THROW'),error=>error===failure);assert.throws(()=>xhr.setRequestHeader('THROW','anything'),error=>error===failure);
 const rejected=new h.env.XMLHttpRequest();rejected.open('POST',httpUrl);rejected.setRequestHeader('Authorization','Bearer '+jwt({jti:'denied'}));rejected.send();rejected.status=401;rejected.dispatchEvent(new Event('load'));
 assert.equal(h.controller.read().token,token);assert.deepEqual(h.effects,[]);
});

test('storage discovery finds bounded raw and named JWT entries without persistence, HTTP, or opaque-token guessing',()=>{
 for(const value of [jwt(),JSON.stringify(jwt()),JSON.stringify({secret:jwt()}),JSON.stringify({access_token:jwt()}),
  JSON.stringify({accessToken:jwt()}),JSON.stringify({cache:{credentialType:'AccessToken',secret:jwt()}})]){
  const h=discoveryHarness({entries:[['synthetic-cache',value]]});assert.equal(h.controller.read()?.token,jwt());assert.equal(h.controller.read().source,'msal-cache');
  assert.equal(h.fetchCalls.length,0);assert.deepEqual(h.effects,[]);
 }
 for(const [key,value] of [['refreshToken',jwt()],['id-token',jwt()],['m365copilot.capture.v1',JSON.stringify({accessToken:jwt()})],
  ['msal-bad-type',JSON.stringify({credentialType:'RefreshToken',secret:jwt()})],['opaque',jwe()],['wrong-resource',jwt({aud:'https://graph.microsoft.com'})],
  ['templates',JSON.stringify({invocationTemplate:{accessToken:jwt()}})]]){
  const h=discoveryHarness({entries:[[key,value]]});assert.equal(h.controller.read(),null,key);
 }
});

test('periodic storage discovery is bounded and idempotent and never refreshes an old cache token',()=>{
 const h=discoveryHarness({timers:true});assert.equal(h.callbacks.length,1);assert.equal(h.callbacks[0].delay,2000);
 h.seed('late-token',JSON.stringify({secret:jwt({jti:'late-cache'})}),'sessionStorage');h.tick(2000);h.poll();
 assert.equal(h.controller.read()?.source,'msal-cache');const original=h.controller.read().capturedAt;
 h.tick(200000);h.poll();assert.equal(h.controller.read().capturedAt,original);
 h.tick(100001);h.poll();assert.equal(h.controller.read(),null);h.tick(2000);h.poll();assert.equal(h.controller.read(),null);
 installBrowserSessionCapture(h.env,{now:()=>NOW});assert.equal(h.callbacks.length,1);assert.equal(h.fetchCalls.length,0);
 const many=Array.from({length:400},(_,index)=>['entry-'+index,'x'.repeat(40)]),bounded=discoveryHarness({entries:many});
 assert(bounded.storageReads.length<=128);bounded.tick(2000);bounded.controller.read();assert(bounded.storageReads.length<=256);
});

test('native discovery selects a verified account from several cache candidates without inferring the active account',()=>{
 const first=jwt({oid:OTHER,jti:'other-cache'}),intended=jwt({jti:'intended-cache'});
 const h=discoveryHarness({entries:[['other-account',first],['intended-account',JSON.stringify({accessToken:intended})]]});
 assert.equal(h.controller.read({oid:OID.toUpperCase(),tid:TID.toUpperCase()})?.token,intended);
 assert.equal(h.env.__ISC4_M365_SESSION__({oid:OTHER,tid:TID})?.token,first);
 assert.equal(h.controller.read({oid:'44444444-4444-4444-8444-444444444444',tid:TID}),null);
 for(const selector of [null,{},OID,{oid:OID},{oid:'invalid',tid:TID}])assert.equal(h.controller.read(selector),null);
 h.tick(300000);assert.equal(h.controller.read({oid:OID,tid:TID}),null);assert.equal(h.controller.read({oid:OTHER,tid:TID}),null);
 assert.equal(h.fetchCalls.length,0);assert.deepEqual(h.effects,[]);
});

test('bounded storage discovery progresses past its node budget and gives both stores a turn',()=>{
 const token=jwt({jti:'late-local-entry'}),session=jwt({oid:OTHER,jti:'session-entry'});
 const entries=Array.from({length:128},(_,index)=>['entry-'+index,JSON.stringify({padding:'x'.repeat(60)})]);
 entries[120]=['late-access-token',JSON.stringify({access_token:token})];
 const h=discoveryHarness({entries,timers:true});
 assert.equal(h.controller.read({oid:OID,tid:TID}),null);
 h.seed('session-access-token',JSON.stringify({accessToken:session}),'sessionStorage');
 h.tick(2000);h.poll();
 assert.equal(h.controller.read({oid:OID,tid:TID})?.token,token);
 assert.equal(h.controller.read({oid:OTHER,tid:TID})?.token,session);
 assert.equal(h.fetchCalls.length,0);assert.deepEqual(h.effects,[]);
});

test('duplicate cache scans do not replace a newer header credential for the same account',async()=>{
 const old=jwt({jti:'cache-old'}),fresh=jwt({jti:'http-fresh'}),h=discoveryHarness({entries:[['old-access-token',old]]});
 h.tick(1000);await h.env.fetch(httpUrl,{headers:{authorization:'Bearer '+fresh}});await flush();
 h.tick(2000);assert.equal(h.controller.read({oid:OID,tid:TID})?.token,fresh);assert.equal(h.controller.read()?.token,fresh);
});

test('XHR observation discards aborted and reused requests without replaying their old successful-load listeners',()=>{
 class ReusedXHR extends EventTarget{open(){}setRequestHeader(){}send(){}}
 for(const terminal of ['abort','error','timeout','loadend']){
  const h=discoveryHarness({XMLHttpRequest:ReusedXHR}),xhr=new h.env.XMLHttpRequest();
  xhr.open('POST',httpUrl);xhr.setRequestHeader('Authorization','Bearer '+jwt({jti:'aborted-'+terminal}));xhr.send();
  xhr.dispatchEvent(new Event(terminal));xhr.status=200;xhr.dispatchEvent(new Event('load'));assert.equal(h.controller.read(),null,terminal);
 }
 const reused=discoveryHarness({XMLHttpRequest:ReusedXHR}),xhr=new reused.env.XMLHttpRequest();
 xhr.open('POST',httpUrl);xhr.setRequestHeader('Authorization','Bearer '+jwt({jti:'reused-old'}));xhr.send();
 xhr.open('GET','https://example.test/unrelated');xhr.send();xhr.status=200;xhr.dispatchEvent(new Event('load'));
 assert.equal(reused.controller.read(),null);
});

test('header observation does not invoke record accessors or custom iterators beyond the native call',async()=>{
 let reads=0,iterations=0;
 const token=jwt(),headers={get authorization(){reads++;return 'Bearer '+token;}},h=discoveryHarness({nativeFetch(_input,init){new Headers(init.headers);return Promise.resolve({ok:true});}});
 await h.env.fetch(httpUrl,{headers});await flush();assert.equal(reads,1);assert.equal(h.controller.read(),null);
 const iterable={*[Symbol.iterator](){iterations++;yield ['authorization','Bearer '+token];}};
 await h.env.fetch(httpUrl,{headers:iterable});await flush();assert.equal(iterations,1);assert.equal(h.controller.read(),null);
});
