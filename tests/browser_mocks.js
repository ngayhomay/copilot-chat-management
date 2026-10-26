// TEST FIXTURE ONLY. No real network, Microsoft credentials or browser storage.
(() => {
  class MemoryStorage {
    constructor(){this.entries=new Map();}
    get length(){return this.entries.size;}
    key(i){return [...this.entries.keys()][i] ?? null;}
    getItem(k){return this.entries.get(String(k)) ?? null;}
    setItem(k,v){this.entries.set(String(k),String(v));}
    removeItem(k){this.entries.delete(String(k));}
    clear(){this.entries.clear();}
  }
  Object.defineProperty(window,'localStorage',{value:new MemoryStorage(),configurable:true});
  Object.defineProperty(window,'sessionStorage',{value:new MemoryStorage(),configurable:true});
  if (!crypto.randomUUID) crypto.randomUUID=()=>{
    const b=crypto.getRandomValues(new Uint8Array(16));b[6]=(b[6]&15)|64;b[8]=(b[8]&63)|128;
    const s=[...b].map(x=>x.toString(16).padStart(2,'0')).join('');
    return s.slice(0,8)+'-'+s.slice(8,12)+'-'+s.slice(12,16)+'-'+s.slice(16,20)+'-'+s.slice(20);
  };
  const mockFetch=async(input,init={})=>{
    if(init.signal?.aborted)throw new DOMException('Test request aborted','AbortError');
    const headers=Object.fromEntries(new Headers(init.headers??input?.headers??{}));
    const result=await window.__mockApi({url:typeof input==='string'?input:input.url,
      method:init.method||input.method||'GET',headers,body:init.body??null});
    if(init.signal?.aborted)throw new DOMException('Test request aborted','AbortError');
    return new Response([204,205].includes(result.status)?null:result.body,
      {status:result.status,headers:{'Content-Type':'application/json',...(result.headers||{})}});
  };
  window.fetch=mockFetch;
  // An EventTarget-based XHR fake tests the userscript's XHR capture path. It
  // does not test real XHR networking/CORS, which requires tenant validation.
  window.XMLHttpRequest=class extends EventTarget {
    constructor(){super();this.headers={};this.responseType='';this.responseText='';this.status=0;}
    open(method,url){this.method=method;this.url=url;}
    setRequestHeader(k,v){this.headers[k]=v;}
    send(body){
      mockFetch(this.url,{method:this.method,headers:this.headers,body}).then(async r=>{
        this.status=r.status;this.responseText=await r.text();
        this.response=this.responseType==='json'?JSON.parse(this.responseText):this.responseText;
        this.dispatchEvent(new Event('load'));this.onload?.();
      }).catch(err=>{this.dispatchEvent(new Event('error'));this.onerror?.(err);});
    }
  };
})();
