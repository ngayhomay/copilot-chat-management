'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {readCaptureResult}=require('../extension/capture-result.js');
test('collector failures and absent main-frame result retain capture-specific errors',()=>{
 assert.throws(()=>readCaptureResult([{frameId:0,error:{message:'page denied execution'}}],'chatgpt'),e=>e.code==='CAPTURE_EXECUTION_FAILED');
 assert.throws(()=>readCaptureResult([{frameId:0,result:null}],'chatgpt'),e=>e.code==='CAPTURE_NO_RESULT');
 assert.throws(()=>readCaptureResult([{frameId:2,result:{}}],'chatgpt'),e=>e.code==='CAPTURE_NO_RESULT');
 assert.throws(()=>readCaptureResult([{frameId:0,result:{captureError:{code:'CAPTURE_PAGE_UNREADABLE',message:'No visible conversation messages'}}}],'chatgpt'),e=>e.code==='CAPTURE_PAGE_UNREADABLE');
});
