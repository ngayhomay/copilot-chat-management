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
