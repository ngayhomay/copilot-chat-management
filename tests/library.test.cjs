'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {createLibrary}=require('../extension/library.js');
const make=id=>({format:'isc4-chat-document',schemaVersion:1,id,provider:'local',title:id,url:'',coverage:{messages:'imported',history:'unknown'},messages:[{id:'m',role:'user',blocks:[{type:'markdown',text:id}]}]});
test('concurrent library saves are serialized and preserve both records',async()=>{
 const data={};const storage={async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}};
 const library=createLibrary(storage);await Promise.all([library.save([make('a')]),library.save([make('b')])]);
 assert.deepEqual((await library.read()).map(d=>d.id),['b','a']);
 await library.reorder(['a','b']);assert.deepEqual((await library.read()).map(d=>d.id),['a','b']);
 await assert.rejects(library.reorder(['a','a']));
 await library.remove('a');assert.equal((await library.read())[0].id,'b');
});
test('library schema errors never silently reset existing data',async()=>{
 const library=createLibrary({async get(k){return {[k]:{schemaVersion:99,documents:[]}};},async set(){throw Error('must not overwrite');}});
 await assert.rejects(library.save([make('a')]),/schema/);
});
test('recapture preserves changed snapshots instead of overwriting raw evidence',async()=>{
 const data={};const library=createLibrary({async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}});
 const first=make('a');first.raw={original:1};await library.save([first]);
 const changed=make('a');changed.raw={original:2};const saved=await library.save([changed]);
 const records=await library.read();assert.equal(records.length,2);assert.equal(records[1].raw.original,1);assert.equal(records[0].raw.original,2);
 assert.equal(saved.documents.find(doc=>doc.id===saved.savedIds[0]).raw.original,2);
 const repeated=await library.save([changed]);assert.equal(repeated.savedIds[0],saved.savedIds[0]);assert.equal(repeated.documents.length,2);
});
test('explicit full response coverage is retained even when passive snapshot content matches',async()=>{
 const data={};const library=createLibrary({async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}});
 const first=make('a');first.coverage={messages:'api-response',history:'unknown'};await library.save([first]);
 const full={...first,coverage:{...first.coverage,conversation:'active-branch'}};
 const result=await library.save([full]);assert.equal(result.documents.find(doc=>doc.id===result.savedIds[0]).coverage.conversation,'active-branch');
});
test('metadata-only recapture retains title, source and provenance without replacing the original',async()=>{
 const data={};const library=createLibrary({async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}});
 const original=make('a');await library.save([original]);
 for(const change of [{title:'Renamed'},{url:'https://example.org/new-source'},{origins:[{id:'source',provider:'local'}]}]){
  const changed={...original,...change};const saved=await library.save([changed]);
  const found=saved.documents.find(doc=>doc.id===saved.savedIds[0]);
  for(const [key,value] of Object.entries(change))assert.deepEqual(found[key],value);
  assert.equal((await library.save([changed])).savedIds[0],found.id);
 }
 const documents=await library.read();assert.equal(documents.length,4);assert.equal(documents.at(-1).title,'a');
});
test('occupied snapshot hash cannot silently discard a different document',async()=>{
 const {stableDocumentId}=require('../src/document.js');
 const data={};const library=createLibrary({async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}});
 const first=make('a'),changed={...make('a'),title:'Changed'};
 const value=JSON.stringify([changed.provider,changed.title,changed.url,changed.messages,changed.raw,changed.coverage,changed.origins]);
 const occupied={...make('other'),id:'a:snapshot:'+stableDocumentId(value)};
 await library.save([first,occupied]);const saved=await library.save([changed]);
 assert.equal(saved.documents.length,3);assert.notEqual(saved.savedIds[0],occupied.id);
 assert.equal(saved.documents.find(doc=>doc.id===saved.savedIds[0]).title,'Changed');
 assert.equal((await library.save([changed])).savedIds[0],saved.savedIds[0]);
});
test('corrupt falsy library values and duplicate IDs never reset or overwrite storage',async()=>{
 for(const stored of [null,false,0,'',{schemaVersion:1,documents:[make('a'),make('a')]}]){
  const library=createLibrary({async get(k){return {[k]:stored};},async set(){assert.fail('corrupt library must not be overwritten');}});
  await assert.rejects(library.save([make('b')]),/schema|Duplicate/);
 }
});
test('existing v1 snapshots keep their saved IDs after the fingerprint upgrade',async()=>{
 const data={};const library=createLibrary({async get(k){return {[k]:data[k]};},async set(v){Object.assign(data,structuredClone(v));}});
 const first=make('a'),changed={...make('a'),raw:{original:2}};
 const oldSnapshot={...changed,id:'a:snapshot:cafecafe'};
 await library.save([first,oldSnapshot]);const result=await library.save([changed]);
 assert.equal(result.savedIds[0],oldSnapshot.id);assert.equal(result.documents.length,2);
});
