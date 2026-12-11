'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const {probeM365SessionFrame,chooseM365ManagementTarget}=require('../extension/m365-session-target.js');

const token='PRIVATE_SESSION_TOKEN_'.repeat(4);
const NOW=Date.UTC(2026,11,11,12);
const endpoint='wss://substrate.office.com/m365Copilot/Chathub/11111111-1111-4111-8111-111111111111@22222222-2222-4222-8222-222222222222?scenario=OfficeWeb';
const companion=(changes={})=>JSON.stringify({accessToken:token,endpoint,endpointConfirmed:true,tokenSource:'websocket-url',
  origin:'https://m365.cloud.microsoft',capturedAt:new Date(NOW).toISOString(),...changes});
const result=(frameId,hasCapture=false,documentId='document-'+frameId,supported=true)=>({frameId,documentId,result:{supported,hasCapture}});
function probe({page='https://m365.cloud.microsoft/chat',native=null,stored=null,storageThrows=false,accessorThrows=false}={}) {
  const effects=[];
  const context={URL,Date:class extends Date {static now(){return NOW;}},location:{href:page},window:{__ISC4_M365_SESSION__(){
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
    {stored:companion({claims:{oid:'PRIVATE_OID'},invocationTemplate:{message:'PRIVATE_CHAT'}})},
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
  for(const tokenSource of ['websocket-url','fetch-header','xhr-header','msal-cache']) {
    for(const capturedAt of [NOW-300000,NOW,NOW+30000]) {
      for(const path of ['Chathub','ChathubV2']) {
        assert.deepEqual(probe({stored:companion({tokenSource,capturedAt:new Date(capturedAt).toISOString(),endpoint:endpoint.replace('Chathub',path)})}).value,
          {supported:true,hasCapture:true});
      }
    }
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

    calls.length=0;url='https://copilot.microsoft.com/';
    assert.equal((await rpc()).ok,false);assert.equal(calls.length,0);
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
