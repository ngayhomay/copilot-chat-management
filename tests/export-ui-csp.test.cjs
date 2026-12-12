'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {installExportStyles}=require('../src/export-ui.js');

function fixture({Sheet,adoption=true,rejectAdoption=false}={}) {
  const nodes=[],created=[];
  const shadow={ownerDocument:{defaultView:{CSSStyleSheet:Sheet},createElement(tag){
    const node={tagName:tag,textContent:''};created.push(node);return node;
  }},append(node){nodes.push(node);}};
  const previous={name:'existing sheet'};
  let sheets=[previous];
  if(adoption)Object.defineProperty(shadow,'adoptedStyleSheets',{
    get(){return sheets;},set(value){if(rejectAdoption)throw new TypeError('adoption unavailable');sheets=value;}
  });
  return {shadow,nodes,created,previous};
}

test('export styles use the owning document stylesheet and preserve existing shadow sheets',()=>{
  let instance;
  class Sheet {constructor(){instance=this;}replaceSync(css){this.css=css;}}
  const f=fixture({Sheet});
  installExportStyles(f.shadow,'.float{position:fixed}');
  assert.equal(instance.css,'.float{position:fixed}');
  assert.deepEqual(f.shadow.adoptedStyleSheets,[f.previous,instance]);
  assert.deepEqual(f.created,[]);assert.deepEqual(f.nodes,[]);
});

test('export styles fall back to an inert text stylesheet when constructable sheets are unsupported',()=>{
  for(const options of [{},{Sheet:class {}},{Sheet:class {replaceSync(){}},adoption:false}]) {
    const f=fixture(options);
    installExportStyles(f.shadow,'.float{position:fixed}');
    assert.deepEqual(f.nodes,[{tagName:'style',textContent:'.float{position:fixed}'}]);
    assert.equal(f.created.length,1);
  }
});

test('failed stylesheet construction, parsing or adoption leaves existing sheets intact and uses fallback',()=>{
  for(const options of [
    {Sheet:class {constructor(){throw new TypeError('unsupported');}}},
    {Sheet:class {replaceSync(){throw new TypeError('unavailable');}}},
    {Sheet:class {replaceSync(){}},rejectAdoption:true}
  ]) {
    const f=fixture(options);
    installExportStyles(f.shadow,'.float{position:fixed}');
    assert.deepEqual(f.shadow.adoptedStyleSheets,[f.previous]);
    assert.deepEqual(f.nodes,[{tagName:'style',textContent:'.float{position:fixed}'}]);
  }
});
