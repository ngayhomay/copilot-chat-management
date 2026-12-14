const {test}=require('node:test');
const assert=require('node:assert/strict');
const url='https://chatgpt.com/c/11111111-2222-4333-8444-555555555555';
let captureRun=0;
async function capture({capturedUrl=url,currentUrl=url}={}){
 const data={},injections=[];let listener,reads=0;
 const storage={async get(key){return {[key]:data[key]};},async set(value){Object.assign(data,value);},async setAccessLevel(){}};
 global.chrome={storage:{local:storage,session:storage},runtime:{id:'test',getURL:()=> 'chrome-extension://test/',onMessage:{addListener(fn){listener=fn;}}},
  tabs:{async get(){return {id:1,url:++reads===1?url:currentUrl};}},
  scripting:{async executeScript(options){injections.push(options.world);return [{frameId:0,result:{format:'isc4-chat-document',schemaVersion:1,id:'chatgpt:visible',provider:'chatgpt',title:'Visible',url:capturedUrl,coverage:{messages:'visible-only',history:'unknown'},messages:[{id:'m',role:'user',blocks:[{type:'markdown',text:'visible only'}]}]}}];}}};
 await import('../extension/background.js?test='+ ++captureRun);
 const result=await new Promise(resolve=>listener({type:'isc4.capture',tabId:1,mode:'visible'},{id:'test',url:'chrome-extension://test/workspace.html'},resolve));
 return {result,data,injections};
}
test('explicit visible capture executes only the isolated DOM collector',async()=>{
 const {result,injections}=await capture();assert.equal(result.ok,true);assert.deepEqual(injections,['ISOLATED']);assert.equal(result.document.coverage.messages,'visible-only');
});
test('navigation during DOM capture cannot save a snapshot under the previous tab identity',async()=>{
 for(const changes of [{capturedUrl:url+'?changed'},{currentUrl:url+'?changed'}]){
  const {result,data}=await capture(changes);assert.equal(result.ok,false);assert.match(result.error,/changed during capture/);assert.equal(data['isc4.library.v1'],undefined);
 }
});

test('Microsoft account status works without tabs and is available only to extension pages', async () => {
  let listener;
  const storage = {async get(){return {};}, async setAccessLevel(){}};
  const root = 'chrome-extension://test/';
  const redirectUri = 'https://test.chromiumapp.org/m365';
  global.chrome = {
    storage: {local:storage, session:storage},
    runtime: {id:'test', getURL:()=>root, onMessage:{addListener(fn){listener=fn;}}},
    identity: {getRedirectURL:()=>redirectUri},
  };
  await import('../extension/background.js?m365-standalone');
  const message = {type:'isc4.m365.status'};
  for (const sender of [{id:'foreign',url:root+'workspace.html'}, {id:'test',url:'https://copilot.cloud.microsoft/'}]) {
    assert.equal(listener(message, sender, ()=>assert.fail('Unexpected reply')), false);
  }
  const send = request => new Promise(resolve=>listener(request,{id:'test',url:root+'workspace.html'},resolve));
  assert.deepEqual(await send(message), {ok:true,status:{clientId:null,connected:false,displayName:null,expiresAt:null,redirectUri}});
  assert.equal((await send({type:'isc4.m365.manage'})).ok, false);
});
