'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {unwrapRpcResult}=require('../extension/rpc.js');
test('unknown Notion write result survives RPC and remains explicitly uncertain',()=>{
 let error;
 try{unwrapRpcResult({ok:false,error:'network failed',code:'network_error',outcome:'unknown'});}catch(e){error=e;}
 assert.equal(error.outcome,'unknown');assert.equal(error.code,'network_error');
 assert.equal(error.message,'network failed');
});
