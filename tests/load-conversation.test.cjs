const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const {loadChatGPTConversation}=require('../src/providers/load-conversation.js');
const id='11111111-2222-4333-8444-555555555555',url='https://chatgpt.com/c/'+id;
async function run({payload={conversation_id:id,current_node:'a',mapping:{a:{parent:null,message:{id:'a',role:'assistant',content:'TEST'}}}},status=200,navigate=false}={}) {
 const calls=[],location={href:url};
 const context=vm.createContext({location,document:{cookie:'oai-did=test-device; unrelated=never-export'},URL,AbortSignal,TextDecoder,JSON,
  fetch:async(path,init)=>{calls.push({path,init});if(path==='/api/auth/session')return Response.json({accessToken:'TEST_ONLY_TOKEN'});
   if(navigate)location.href='https://chatgpt.com/c/other';return Response.json(payload,{status});}});
 const result=await vm.runInContext(`(${loadChatGPTConversation.toString()})(${JSON.stringify(url)})`,context);
 return {calls,result};
}
test('current conversation loader uses page session with same-origin GET and never returns authorization',async()=>{
 const {calls,result}=await run();
 assert.equal(result.conversationId,id);assert.equal(calls.length,2);
 assert.equal(calls[1].path,'/backend-api/conversation/'+id);assert.equal(calls[1].init.method,'GET');
 assert.equal(calls[1].init.redirect,'error');assert.equal(calls[1].init.headers.Authorization,'Bearer TEST_ONLY_TOKEN');
 assert.equal(calls[1].init.headers['oai-device-id'],'test-device');
 assert.doesNotMatch(JSON.stringify(result),/TEST_ONLY_TOKEN|test-device|never-export/);
});
test('loader rejects changed route, mismatched identity and HTTP errors without retry',async()=>{
 for(const options of [{navigate:true},{payload:{conversation_id:'wrong',mapping:{},current_node:'x'}},{status:401}]){
  const {result,calls}=await run(options);assert.ok(result.loadError);assert.equal(calls.length,2);
 }
});
