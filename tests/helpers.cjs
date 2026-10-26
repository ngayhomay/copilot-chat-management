'use strict';
const { webcrypto } = require('node:crypto');
const {CopilotCore} = require('../src/copilot-core.js');
const {ArchiveCore} = require('../src/archive-core.js');
const {DeleteCore,remainingReviewRows} = require('../src/delete-core.js');
const {QuickPruneCore} = require('../src/quick-prune-core.js');
const {ReportCore} = require('../src/report-core.js');
const NOW = Date.UTC(2026, 9, 26, 12);
const OID = '11111111-1111-4111-8111-111111111111';
const TID = '22222222-2222-4222-8222-222222222222';
const CLIENT = 'c0ab8ce9-e9a0-42e7-b064-33d422df41f1';
const id = n => '00000000-0000-4000-8000-' + String(n).padStart(12, '0');
const jwt = (tag = 'a', extra = {}) => Buffer.from(JSON.stringify({typ:'JWT',alg:'none'})).toString('base64url') + '.' +
  Buffer.from(JSON.stringify({aud:'https://substrate.office.com/sydney',oid:OID,tid:TID,exp:(NOW+3600000)/1000,jti:tag,...extra})).toString('base64url') + '.TESTSIGNATURE';
const raw = (n = 1, count = 2) => ({conversationId: typeof n === 'string' ? n : id(n), chatName: 'Demo chat ' + n,
  messages: Array.from({length: count}, (_, i) => ({messageId: 'message-' + i, author: i % 2 ? 'bot' : 'user', text: 'Demo ' + i}))});
const list = (ns = [1]) => ({chats: ns.map(n => ({conversationId:id(n),chatName:'Demo chat '+n})),hasMore:false});
const json = (body, status=200, headers={}) => new Response(JSON.stringify(body), {status, headers:{'Content-Type':'application/json',...headers}});
const fault = (code, httpStatus, message=code) => Object.assign(new Error(message), {code,httpStatus,outcome:'failed'});
class Storage {
  constructor() {this.map = new Map();}
  get length() {return this.map.size;}
  key(i) {return [...this.map.keys()][i] || null;}
  getItem(k) {return this.map.get(k) ?? null;}
  setItem(k,v) {this.map.set(k,String(v));}
  removeItem(k) {this.map.delete(k);}
}
function harness(handler = req => req.op === 'GetChats' ? json(list()) : req.op === 'DeleteConversation' ? new Response(null, {status:204}) : json(raw(req.request.conversationId)), opts={}) {
  let clock=NOW, active={objectId:OID,tenantId:TID}, calls=[], anchors=[];
  const env = {Headers, Request, Response, URL, TextEncoder, TextDecoder, AbortController, atob, btoa, crypto:webcrypto,
    setTimeout,clearTimeout, localStorage:new Storage(),sessionStorage:new Storage(),
    location:{href:'https://m365.cloud.microsoft/chat'},
    document:{cookie:'',getElementById(name){return name==='identity' && active ? {textContent:JSON.stringify(active)} : null;},querySelectorAll(){return anchors;}},
    async fetch(url, init={}) {
      const u=new URL(url), h=new Headers(init.headers || {});
      const req={url:u.href,op:u.pathname.split('/').pop(), token:(h.get('authorization')||'').replace(/^Bearer /,''),
        request: JSON.parse(init.body || u.searchParams.get('request') || '{}'),headers:h,method:init.method||'GET',signal:init.signal};
      calls.push(req);
      const response = await handler(req,calls);
      let observed;
      response.testObserved = new Promise(resolve => { observed = resolve; });
      const clone = response.clone.bind(response);
      response.clone = () => {
        const copy = clone(), parse = copy.json.bind(copy);
        copy.json = () => {
          const parsed = parse();
          const finish = () => queueMicrotask(observed);
          parsed.then(finish, finish);
          return parsed;
        };
        return copy;
      };
      return response;
    }
  };
  const core=CopilotCore.create(env, {now:()=>clock,maxRetries:0,retryDelayOverrideMs:0,...opts});
  const h={core,env,calls,setHandler(fn){handler=fn;},tick(ms=1){clock+=ms;},setIdentity(v){active=v;},setAnchors(v){anchors=v;},
    cache(token, tag='one', extra={}, storage='localStorage') {
      env[storage].setItem(tag+'-accesstoken',JSON.stringify({credentialType:'AccessToken',secret:token,localAccountId:OID,realm:TID,
        expiresOn:String((NOW+3600000)/1000),target:'https://substrate.office.com/sydney/.default',...extra}));
    },
    async host(token, op='GetConversation', n=1, headers={}) {
      clock++;
      const response = await env.fetch('https://substrate.office.com/m365Copilot/'+op+'?request='+encodeURIComponent(JSON.stringify(op==='GetChats'?{MaxReturnedChatsCount:10}:{conversationId:id(n)})),
        {headers:{authorization:'Bearer '+token,'x-anchormailbox':'Oid:'+OID+'@'+TID,'x-scenario':'OfficeWeb',...headers}});
      if (response.ok && core.diagnostics().hooksFetch) {
        const signal=AbortSignal.timeout(5000);
        let abort;
        const timedOut=new Promise((_,reject)=>{
          abort=()=>reject(signal.reason);
          signal.addEventListener('abort',abort,{once:true});
        });
        try { await Promise.race([response.testObserved,timedOut]); }
        finally { signal.removeEventListener('abort',abort); }
      }
      return response;
    }
  };
  return h;
}
function deletionHarness(overrides={}, settings={}) {
  const reads=[],posts=[],backups=[];
  const deps={getAccountGuard:async()=> 'guard', assertAccountGuard:async()=>true,
    fetchConversation:async cid=>{reads.push(cid);return raw(cid);},createRecord:(r,s)=>ArchiveCore.createRecord(r,s,{source:'api'}),
    deleteConversation:async cid=>{posts.push(cid);return {conversationId:cid,outcome:'accepted',verified:false};},
    backup:async(records,targets)=>{backups.push(records);return {downloadInitiated:true,succeeded:targets.length,failed:0};},
    ...overrides};
  const session=DeleteCore.createSession(deps,{spacingMs:0,...settings});
  return {session,reads,posts,backups,deps};
}
const rows=(ns=[1])=>ns.map(n=>({id:id(n),key:'live:'+id(n),summary:{chatName:'Demo '+n}}));
module.exports={CopilotCore,ArchiveCore,DeleteCore,QuickPruneCore,ReportCore,remainingReviewRows,NOW,OID,TID,CLIENT,id,jwt,raw,list,json,fault,Storage,harness,deletionHarness,rows};
