'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const {probeM365SessionFrame,chooseM365ManagementTarget}=require('../extension/m365-session-target.js');

const NOW=Date.UTC(2026,11,11,12);
const OID='11111111-1111-4111-8111-111111111111',TID='22222222-2222-4222-8222-222222222222';
const b64=value=>Buffer.from(typeof value==='string'?value:JSON.stringify(value)).toString('base64url');
const token=[b64({alg:'dir',enc:'A256GCM'}),'',b64('PRIVATE_IV_12'),b64('PRIVATE_SESSION_TOKEN_'.repeat(4)),b64('PRIVATE_TAG_16')].join('.');
const jwt=(changes={})=>[b64({typ:'JWT',alg:'RS256'}),b64({oid:OID,tid:TID,aud:'https://substrate.office.com/sydney',exp:NOW/1000+3600,...changes}),'TEST_SIGNATURE'].join('.');
const endpoint='wss://substrate.office.com/m365Copilot/Chathub/11111111-1111-4111-8111-111111111111@22222222-2222-4222-8222-222222222222?scenario=OfficeWeb';
const companion=(changes={})=>JSON.stringify({accessToken:token,endpoint,endpointConfirmed:true,tokenSource:'websocket-url',
  origin:'https://m365.cloud.microsoft',capturedAt:new Date(NOW).toISOString(),...changes});
const result=(frameId,hasCapture=false,documentId='document-'+frameId,supported=true)=>({frameId,documentId,result:{supported,hasCapture}});
function probe({page='https://m365.cloud.microsoft/chat',native=null,stored=null,storageThrows=false,accessorThrows=false}={}) {
  const effects=[];
  const context={URL,TextDecoder,atob,Date:class extends Date {static now(){return NOW;}},location:{href:page},window:{__ISC4_M365_SESSION__(){
    if(accessorThrows)throw Error('PRIVATE_ACCESSOR_ERROR');
    return native;
  }},localStorage:{
    getItem(key){effects.push(['read',key]);if(storageThrows)throw Error('PRIVATE_STORAGE_ERROR');return stored;},
    setItem(){throw Error('Unexpected storage write');},removeItem(){throw Error('Unexpected storage removal');},clear(){throw Error('Unexpected storage clear');}
  }};
  const output=vm.runInNewContext('('+probeM365SessionFrame.toString()+')()',context);
  return {value:JSON.parse(JSON.stringify(output)),effects};
}

test('frame target prefers top-frame capture and otherwise one captured supported document',()=>{
  assert.deepEqual(chooseM365ManagementTarget([result(4,true),result(0,true)]),{target:{documentIds:['document-0']},embedded:false});
  assert.deepEqual(chooseM365ManagementTarget([result(0),result(4,true)]),{target:{documentIds:['document-4']},embedded:true});
  assert.deepEqual(chooseM365ManagementTarget([result(4),result(0)]),{target:{documentIds:['document-0']},embedded:false});
  assert.deepEqual(chooseM365ManagementTarget([result(8,true,'unsupported',false),result(0)]),{target:{documentIds:['document-0']},embedded:false});
});

test('multiple captured embedded documents fail instead of selecting an account by frame order',()=>{
  for(const frames of [[result(0),result(4,true),result(8,true)],[result(8,true),result(4,true),result(0)]]) {
    assert.throws(()=>chooseM365ManagementTarget(frames),error=>error.code==='M365_SESSION_FRAME_AMBIGUOUS');
  }
});

test('target remains pinned to the probed document and never falls back to a navigable frame ID',()=>{
  assert.deepEqual(chooseM365ManagementTarget([result(0),result(4,true,'original-document')]).target,{documentIds:['original-document']});
  for(const frames of [[],null,[result(4)],[result(0,false,undefined,false)],
    [{frameId:0,result:{supported:true,hasCapture:false}}],
    [{...result(0),error:{message:'PRIVATE_ERROR'}}]]) {
    assert.throws(()=>chooseM365ManagementTarget(frames),error=>error.code==='M365_SESSION_FRAME_UNAVAILABLE');
  }
  assert.throws(()=>chooseM365ManagementTarget([result(0),{frameId:4,result:{supported:true,hasCapture:true}}]),error=>error.code==='M365_SESSION_FRAME_UNAVAILABLE');
});

test('serialized frame probe supports exactly five M365 HTTPS origins',()=>{
  for(const host of ['m365.cloud.microsoft','copilot.cloud.microsoft','m365.microsoft.com','microsoft365.com','www.microsoft365.com']) {
    assert.deepEqual(probe({page:'https://'+host+'/chat'}).value,{supported:true,hasCapture:false});
  }
  for(const page of ['http://m365.cloud.microsoft/chat','https://m365.cloud.microsoft.example.test/chat',
    'https://office.com/chat','https://teams.microsoft.com/chat','https://copilot.microsoft.com/',
    'https://m365.cloud.microsoft:8443/chat','https://user:password@m365.cloud.microsoft/chat','about:blank']) {
    const checked=probe({page,native:{token},stored:companion()});
    assert.deepEqual(checked.value,{supported:false,hasCapture:false},page);assert.deepEqual(checked.effects,[]);
  }
});

test('frame probe reports presence only and never serializes native or companion credential data',()=>{
  for(const input of [
    {native:{token,oid:'PRIVATE_OID',tid:'PRIVATE_TENANT',origin:'PRIVATE_ORIGIN'}},
    {stored:companion({claims:{oid:OID,tid:TID},invocationTemplate:{message:'PRIVATE_CHAT'}})},
    {accessorThrows:true,stored:companion()}
  ]) {
    const checked=probe(input);
    assert.deepEqual(checked.value,{supported:true,hasCapture:true});
    assert(!JSON.stringify(checked.value).includes('PRIVATE_'));
  }
  assert.deepEqual(probe({native:{token}}).effects,[]);
});

test('stale, unconfirmed, wrong-origin or out-of-scope top capture cannot hide a fresh embedded session',()=>{
  for(const changes of [
    {capturedAt:new Date(NOW-300001).toISOString()}, {endpointConfirmed:false},
    {origin:'https://copilot.cloud.microsoft'}, {capturedAt:new Date(NOW+30001).toISOString()},
    {capturedAt:'not-a-time'}, {tokenSource:'cookie'},
    {endpoint:endpoint.replace('substrate.office.com','example.test')},
    {endpoint:endpoint.replace('wss:','ws:')}, {endpoint:endpoint.replace('/Chathub/','/Other/')},
    {endpoint:endpoint.replace('11111111-1111-4111-8111-111111111111','------------------------------------')},
    {endpoint:endpoint+'&access_token=PRIVATE_TOKEN'}, {endpoint:endpoint+'&Authorization=PRIVATE_TOKEN'},
    {endpoint:endpoint+'#private'}, {endpoint:endpoint.replace('substrate.office.com','user:pass@substrate.office.com')},
    {endpoint:endpoint.replace('substrate.office.com','substrate.office.com:8443')}
  ]) {
    const top=probe({stored:companion(changes)}).value;
    const frame=probe({page:'https://copilot.cloud.microsoft/chat',native:{token}}).value;
    assert.deepEqual(top,{supported:true,hasCapture:false});
    assert.deepEqual(chooseM365ManagementTarget([{frameId:0,documentId:'top',result:top},{frameId:4,documentId:'fresh-frame',result:frame}]),
      {target:{documentIds:['fresh-frame']},embedded:true});
  }
});

test('companion routing hints accept confirmed current-origin sessions within the freshness window',()=>{
  for(const accessToken of [token,jwt()]) {
    for(const tokenSource of accessToken===token?['websocket-url']:['websocket-url','fetch-header','xhr-header','msal-cache']) {
      for(const capturedAt of [NOW-299999,NOW,NOW+30000]) {
        for(const path of ['Chathub','ChathubV2']) {
          for(const host of ['substrate.office.com','substrate.svc.cloud.microsoft']) {
            assert.deepEqual(probe({stored:companion({accessToken,tokenSource,capturedAt:new Date(capturedAt).toISOString(),
              endpoint:endpoint.replace('Chathub',path).replace('substrate.office.com',host)})}).value,{supported:true,hasCapture:true});
          }
        }
      }
    }
  }
});

test('fresh companion JWT without socket metadata routes to its iframe using token account and resource claims',()=>{
  for(const tokenSource of ['websocket-url','fetch-header','xhr-header','msal-cache']) {
    for(const aud of ['https://substrate.office.com/sydney','https://substrate.office.com',
      'https://substrate.svc.cloud.microsoft/sydney','https://substrate.svc.cloud.microsoft',['https://graph.microsoft.com','https://substrate.office.com/sydney']]) {
      const stored=companion({accessToken:jwt({aud}),tokenSource,endpoint:undefined,endpointConfirmed:undefined});
      const frame=probe({stored}).value;
      assert.deepEqual(frame,{supported:true,hasCapture:true});
      assert.deepEqual(chooseM365ManagementTarget([result(0),{frameId:4,documentId:'jwt-only-companion-frame',result:frame}]),
        {target:{documentIds:['jwt-only-companion-frame']},embedded:true});
    }
  }
  assert.deepEqual(probe({stored:companion({accessToken:jwt(),endpointConfirmed:false})}).value,{supported:true,hasCapture:true});
});

test('JWT-only companion hints reject stale captures, expired tokens and malformed resource or account claims',()=>{
  const base={accessToken:jwt(),tokenSource:'fetch-header',endpoint:undefined,endpointConfirmed:undefined};
  for(const changes of [
    {capturedAt:new Date(NOW-300000).toISOString()},{capturedAt:new Date(NOW+30001).toISOString()},
    {origin:'https://copilot.cloud.microsoft'},
    {accessToken:jwt({aud:'https://graph.microsoft.com'})},{accessToken:jwt({aud:'https://substrate.office.com/sydney.evil'})},
    {accessToken:jwt({aud:'https://substrate.svc.cloud.microsoft.evil/sydney'})},
    {accessToken:jwt({oid:'------------------------------------'})},{accessToken:jwt({tid:'not-a-tenant'})},
    {accessToken:jwt({exp:NOW/1000+30})},{accessToken:jwt({exp:String(NOW/1000+3600)})},
    {accessToken:jwt({nbf:NOW/1000+31})},{accessToken:jwt({nbf:'not-a-number'})},
    {accessToken:jwt({exp:undefined})},{accessToken:jwt({oid:undefined})},{accessToken:jwt({tid:undefined})},
    {claims:{oid:'99999999-9999-4999-8999-999999999999'}},{claims:{tid:'99999999-9999-4999-8999-999999999999'}},
    {claims:{aud:'https://graph.microsoft.com'}},{claims:{exp:NOW/1000+7200}},
    {endpoint:endpoint.replace('11111111-1111-4111-8111-111111111111','99999999-9999-4999-8999-999999999999')},
    {endpoint:endpoint.replace('substrate.office.com','substrate.svc.cloud.microsoft.evil')},
    {endpoint:endpoint+'&access_token=PRIVATE_TOKEN'},
    {accessToken:'eyJhbGciOiJSUzI1NiJ9.not-json.SIGNATURE'},{tokenSource:'cookie'}
  ]) assert.deepEqual(probe({stored:companion({...base,...changes})}).value,{supported:true,hasCapture:false},JSON.stringify(changes));
});

test('opaque companion hints require confirmed supported ChatHub socket and actual supported JWE structure',()=>{
  for(const changes of [
    {tokenSource:'fetch-header'},{tokenSource:'xhr-header'},{tokenSource:'msal-cache'},
    {endpoint:undefined},{endpoint:''},{endpointConfirmed:false},
    {accessToken:'PRIVATE_SESSION_TOKEN_'.repeat(4)},
    {accessToken:[b64({alg:'none',enc:'A256GCM'}),'',b64('iv'),b64('encrypted'),b64('tag')].join('.')},
    {accessToken:[b64({alg:'dir',enc:'unsupported'}),'',b64('iv'),b64('encrypted'),b64('tag')].join('.')},
    {endpoint:endpoint.replace('substrate.office.com','substrate.svc.cloud.microsoft.evil')}
  ]) assert.deepEqual(probe({stored:companion(changes)}).value,{supported:true,hasCapture:false});
  for(const alg of ['RSA-OAEP','RSA-OAEP-256']) {
    const rsa=[b64({alg,enc:'A256GCM'}),b64('wrapped-key'),b64('iv'),b64('encrypted'),b64('tag')].join('.');
    assert.deepEqual(probe({stored:companion({accessToken:rsa})}).value,{supported:true,hasCapture:true});
  }
});

test('M365 background injects only into the chosen document and does not retry navigation failures',async()=>{
  const previousChrome=global.chrome;
  let listener,frames=[result(0),result(4,true)],failure=false,url='https://m365.cloud.microsoft/chat';
  const calls=[],storageWrites=[];
  const storage={setAccessLevel(){},async get(){return {};},async set(value){storageWrites.push(value);},async remove(){}};
  global.chrome={
    storage:{local:storage,session:storage},
    runtime:{id:'m365-fixture',getURL:path=>'chrome-extension://m365-fixture/'+path,onMessage:{addListener(value){listener=value;}}},
    tabs:{async get(){return {id:123,url};}},
    scripting:{async executeScript(input){
      calls.push(input);
      if(input.func)return frames;
      if(failure)throw Error('The selected document navigated.');
      return [];
    }}
  };
  try {
    await import('../extension/background.js?m365-session-target-test');
    const rpc=()=>new Promise(resolve=>{
      const listening=listener({type:'isc4.m365.manage',tabId:123},{id:'m365-fixture',url:'chrome-extension://m365-fixture/workspace.html'},resolve);
      assert.equal(listening,true);
    });
    assert.deepEqual(await rpc(),{ok:true,embedded:true});
    assert.equal(calls.length,2);
    assert.deepEqual(calls[0].target,{tabId:123,allFrames:true});
    assert.equal(calls[0].world,'MAIN');assert.equal(calls[0].func,probeM365SessionFrame);
    assert.deepEqual(calls[1],{target:{tabId:123,documentIds:['document-4']},world:'MAIN',files:['m365-management.js']});
    assert.deepEqual(storageWrites,[]);

    calls.length=0;failure=true;
    const failed=await rpc();assert.equal(failed.ok,false);assert.match(failed.error,/document navigated/);
    assert.equal(calls.length,2);assert.deepEqual(calls[1].target,{tabId:123,documentIds:['document-4']});
    assert(calls.every(call=>!Object.hasOwn(call.target,'frameIds')));

    calls.length=0;failure=false;frames=[result(0),result(4,true),result(8,true)];
    assert.equal((await rpc()).code,'M365_SESSION_FRAME_AMBIGUOUS');assert.equal(calls.length,1);

    frames=[result(0)];
    for(const host of ['m365.cloud.microsoft','copilot.cloud.microsoft','m365.microsoft.com','microsoft365.com','www.microsoft365.com']) {
      for(const path of ['/','/en-us','/shell']) {
        calls.length=0;url='https://'+host+path;
        assert.deepEqual(await rpc(),{ok:true,embedded:false},url);
        assert.equal(calls.length,2);
        assert.deepEqual(calls[1].target,{tabId:123,documentIds:['document-0']});
      }
    }
    for(const unsupported of ['https://copilot.microsoft.com/','http://m365.cloud.microsoft/',
      'https://m365.cloud.microsoft.example.test/','https://user:password@m365.cloud.microsoft/',
      'https://m365.cloud.microsoft:8443/','https://substrate.svc.cloud.microsoft/']) {
      calls.length=0;url=unsupported;
      assert.equal((await rpc()).ok,false);assert.equal(calls.length,0,unsupported);
    }
    assert.deepEqual(storageWrites,[]);
  } finally {
    if(previousChrome===undefined)delete global.chrome;else global.chrome=previousChrome;
  }
});

test('frame probe treats malformed or unavailable captures as absent without throwing',()=>{
  for(const input of [{stored:'not-json'},{stored:'null'},{stored:'[]'},{stored:companion({accessToken:'too-short'})},
    {stored:companion({accessToken:token.repeat(1000)})},{stored:' '.repeat(256001)},
    {accessorThrows:true,storageThrows:true},{native:{token:123}}]) {
    assert.deepEqual(probe(input).value,{supported:true,hasCapture:false});
  }
});
