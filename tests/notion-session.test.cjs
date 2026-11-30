'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const {scanNotionSession}=require('../src/notion-session.js');
test('browser-session destination scan uses same-origin credentials without extracting cookies',async()=>{
 const calls=[];
 const context=vm.createContext({location:{origin:'https://www.notion.so'},URL,AbortSignal,Date,Event,fetch:async(url,init)=>{
  calls.push({url,init});return {ok:true,json:async()=>({userId:'account',spaces:[{record:{id:'space',name:'Work'}}],previewSpaceBlocks:{space:[{record:{id:'page-id',type:'page',title:[['Notes']]}}]},recentSpaceBlocks:{}})};
 }});
 const result=await vm.runInContext(`(${scanNotionSession.toString()})()`,context);
 assert.equal(result.workspaces[0].title,'Work');assert.equal(result.destinations[0].title,'Notes');
 assert.equal(result.scope,'available-and-recent');assert.equal(calls[0].url,'/api/v3/getWebClipperData');
 assert.equal(calls[0].init.credentials,'include');assert.equal(calls[0].init.headers.Cookie,undefined);
 assert.equal(JSON.stringify(result).includes('token'),false);
});
test('session destination search is bounded and reports actual session errors',async()=>{
 const calls=[];const context=vm.createContext({location:{origin:'https://app.notion.com'},AbortSignal,Date,fetch:async(url,init)=>{
  calls.push({url,body:JSON.parse(init.body)});return {ok:true,json:async()=>({results:[{record:{id:'x',type:'collection_view',title:'Database'}}]})};
 }});
 const result=await vm.runInContext(`(${scanNotionSession.toString()})({spaceId:'s',query:' test '})`,context);
 assert.equal(result.destinations[0].type,'collection_view');assert.deepEqual(calls[0].body,{spaceId:'s',query:'test',limit:20});
 const bad=vm.createContext({location:{origin:'https://evil.test'}});
 assert.ok((await vm.runInContext(`(${scanNotionSession.toString()})()`,bad)).sessionError);
});
