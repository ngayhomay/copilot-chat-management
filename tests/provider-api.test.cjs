'use strict';
const {test} = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const {normalizeProviderResponse: normalize} = require('../src/providers/api.js');
const {installResponseObserver} = require('../src/providers/observer.js');
const content = text => ({type: 'text', text});
const assistant = {id: 'a', role: 'assistant', content: [content('Answer with `code` and citation [1]')]};

test('ChatGPT selects only explicit current-node ancestors and retains other branches as raw', () => {
  const raw = {conversation_id: 'chat', current_node: 'a', mapping: {
    root: {parent: null, message: null},
    u: {parent: 'root', message: {id: 'user-exact', author: {role: 'user'}, content: {content_type: 'text', parts: ['Keep  whitespace\n']}}},
    a: {parent: 'u', message: {...assistant, metadata: {model_slug: 'model', citations: [{url: 'https://example.org/source', title: 'Citation'}]}}},
    other: {parent: 'u', message: {id: 'other', role: 'assistant', content: 'Unselected'}}}};
  const doc = normalize('chatgpt', raw);
  assert.deepEqual(doc.messages.map(m => m.id), ['user-exact', 'a']);
  assert.equal(doc.messages[0].blocks[0].text, 'Keep  whitespace\n');
  assert.equal(doc.messages[1].model, 'model');
  assert.equal(doc.messages[1].blocks[1].type, 'sources');
  assert.deepEqual(doc.raw, raw);
  assert.deepEqual(doc.coverage, {messages: 'api-response', history: 'unknown'});
  assert.equal(normalize('chatgpt', {...raw, current_node: undefined}), null);
  raw.mapping.u.parent = 'a';
  assert.equal(normalize('chatgpt', raw), null);
});

test('Claude keeps thinking, code artifacts, images, file references and raw tool metadata', () => {
  const raw = {uuid: 'claude-id', name: 'Title', chat_messages: [{uuid: 'exact', sender: 'assistant', content: [
    {type: 'thinking', thinking: 'Explicit thought'}, content('Text'),
    {type: 'artifact', language: 'javascript', content: 'alert("not executed")'},
    {type: 'image', source: {url: 'https://example.org/image.png'}, alt: 'Exact alt'},
    {type: 'document', url: 'https://example.org/file.pdf', name: 'File.pdf', mime_type: 'application/pdf'},
    {type: 'tool_use', name: 'arbitrary-tool', input: {command: 'Never execute'}, content: [content('Tool result')]}
  ]}]};
  const doc = normalize('claude', raw);
  assert.deepEqual(doc.messages[0].blocks.map(b => b.type), ['thinking', 'markdown', 'code', 'image', 'attachment', 'markdown']);
  assert.equal(doc.messages[0].id, 'exact');
  assert.equal(doc.messages[0].blocks[2].text, 'alert("not executed")');
  assert.equal(doc.messages[0].blocks[4].mimeType, 'application/pdf');
  assert.deepEqual(doc.raw, raw);
});
test('ChatGPT response identity must agree with the selected route and its own aliases',()=>{
 const raw={conversation_id:'expected',current_node:'a',mapping:{a:{parent:null,message:assistant}}};
 assert.ok(normalize('chatgpt',raw,{conversationId:'expected'}));
 assert.equal(normalize('chatgpt',raw,{conversationId:'different'}),null);
 assert.equal(normalize('chatgpt',{...raw,id:'different'}),null);
 assert.equal(normalize('chatgpt',{...raw,conversation_id:42}),null);
});
test('ChatGPT hidden root messages do not invalidate otherwise complete current branch',()=>{
 const raw={current_node:'a',mapping:{root:{parent:null,message:{id:'hidden',author:{role:'system'},content:{content_type:'text',parts:['']},metadata:{is_visually_hidden_from_conversation:true}}},
  u:{parent:'root',message:{id:'u',author:{role:'user'},content:{parts:['Question']}}},a:{parent:'u',message:assistant}}};
 const doc=normalize('chatgpt',raw);assert.deepEqual(doc.messages.map(message=>message.id),['u','a']);assert.ok(doc.raw.mapping.root);
});
test('ChatGPT tool, thinking, image-pointer and unknown content do not discard the entire active chat',()=>{
 const contents=[
  {content_type:'multimodal_text',parts:[{content_type:'image_asset_pointer',asset_pointer:'file-service://test-image'}]},
  {content_type:'thoughts',thoughts:[{content:'Available thought'}]},
  {content_type:'execution_output',text:'Tool result'},
  {content_type:'future_type',payload:'retained-only-in-raw'}
 ];
 const mapping={root:{parent:null,message:{id:'root',author:{role:'system'},content:{content_type:'user_editable_context',user_profile:'private context'}}}};
 contents.forEach((content,index)=>mapping['m'+index]={parent:index?'m'+(index-1):'root',message:{id:'m'+index,author:{role:index===2?'tool':'assistant'},content}});
 const doc=normalize('chatgpt',{mapping,current_node:'m3'});
 assert.ok(doc);assert.equal(doc.messages.length,4);
 assert.match(doc.messages[0].blocks[0].text,/image.*not downloaded/i);
 assert.equal(doc.messages[1].blocks[0].type,'thinking');assert.equal(doc.messages[2].blocks[0].text,'Tool result');
 assert.match(doc.messages[3].blocks[0].text,/unsupported.*future_type/i);
 assert.doesNotMatch(JSON.stringify(doc.messages),/private context|retained-only-in-raw/);
 assert.equal(doc.raw.mapping.m3.message.content.payload,'retained-only-in-raw');
});

test('provider-specific structured response envelopes preserve semantic roles and message order', () => {
  const fixtures = [
    ['deepseek', {data: {biz_data: {chat_messages: [{message_id: 1, fragments: [{type: 'REQUEST', content: 'Question'}]}, {message_id: 2, fragments: [{type: 'THINK', content: 'Thought'}, {type: 'RESPONSE', content: 'Answer'}]}]}}}, ['user', 'assistant']],
    ['qwen', {data: {chat: {messages: {u: {id: 'u', parent: null, role: 'user', content: 'Question'}, a: {...assistant, parent: 'u'}, other: {...assistant, id: 'other'}}, history: {current_id: 'a'}}}}, ['user', 'assistant']],
    ['grok', {responses: [{responseId: 'g1', isHuman: true, message: 'Question'}, {responseId: 'g2', isHuman: false, message: 'Answer'}]}, ['user', 'assistant']],
    ['consumer-copilot', {messages: [{id: 'c', author: 'bot', text: 'Answer', sourceAttributions: [{seeMoreUrl: 'https://example.org', displayName: 'Source'}]}]}, ['assistant']],
    ['perplexity', {thread: {entries: [assistant]}}, ['assistant']],
    ['yuanbao', {data: {messages: [assistant]}}, ['assistant']],
    ['kimi', {items: [assistant]}, ['assistant']],
    ['kimi', {data: {messages: [assistant]}}, ['assistant']],
    ['notebooklm', {question: 'Question', question_id: 'q', answer_id: 'a', answer: [content('Answer')], citations: [{url: 'https://example.org'}]}, ['user', 'assistant']],
    ['gemini', {messages: [{id: 'g', role: 'model', content: {parts: [{text: 'Structured answer'}]}}]}, ['assistant']],
    ['doubao', {data: {messages: [{id: 'd', role: 'assistant', content: JSON.stringify([{type: 'text', text: 'Literal structured JSON'}])}] }}, ['assistant']],
  ];
  for (const [provider, raw, roles] of fixtures) {
    const doc = normalize(provider, raw);
    assert.ok(doc, provider);
    assert.deepEqual(doc.messages.map(m => m.role), roles, provider);
    assert.deepEqual(doc.raw, raw, provider);
    assert.equal(doc.coverage.history, 'unknown');
  }
});

test('M365 uses ArchiveCore for adaptive-card content without losing raw response', () => {
  const raw = {rawConversationResponse: {conversationId: 'm', messages: [{messageId: 'm1', author: 'bot', adaptiveCards: [{body: [{type: 'TextBlock', text: 'Card text'}]}]}]}};
  const doc = normalize('m365', raw);
  assert.equal(doc.messages[0].blocks[0].text, 'Card text');
  assert.equal(doc.messages[0].id, 'm1');
  assert.deepEqual(doc.raw, raw);
});

test('unrelated, ambiguous, malformed and unsupported payloads return null', () => {
  for (const provider of ['claude', 'deepseek', 'qwen', 'grok', 'consumer-copilot', 'perplexity', 'yuanbao', 'kimi', 'notebooklm', 'gemini', 'doubao', 'm365']) {
    assert.equal(normalize(provider, {messages: [{id: 'x', text: 'Telemetry without author'}]}), null, provider);
  }
  assert.equal(normalize('gemini', [[['RPC', 'unknown']]]), null);
  assert.equal(normalize('kimi', {messages: [{...assistant, author: 'user'}]}), null);
  assert.equal(normalize('kimi', {messages: [{...assistant, role: 'admin'}]}), null);
  assert.equal(normalize('kimi', {messages: [assistant, assistant]}), null);
  assert.equal(normalize('kimi', {messages: [{...assistant, content: [{type: 'image', url: 'javascript:alert(1)'}]}]}), null);
  const cycle = {}; cycle.self = cycle;
  assert.equal(normalize('kimi', cycle), null);
  assert.equal(normalize('unknown', {messages: [assistant]}), null);
});

test('credential keys are removed recursively without rewriting content or original input', () => {
  const raw = {access_token: 'secret', messages: [{...assistant, token: 'secret', content: [content('access_token=literal user prose')], metadata: {Authorization: 'Bearer secret', apiKey: 'secret', nested: [{refresh_token: 'secret', keep: true}]}}]};
  const doc = normalize('kimi', raw);
  assert.equal(doc.raw.access_token, undefined);
  assert.equal(doc.raw.messages[0].metadata.Authorization, undefined);
  assert.deepEqual(doc.raw.messages[0].metadata.nested, [{keep: true}]);
  assert.equal(doc.messages[0].blocks[0].text, 'access_token=literal user prose');
  assert.equal(raw.access_token, 'secret');
});

function observerContext(host = 'chatgpt.com') {
  const jobs = [];
  const nativeFetch = function() {
    const response = this.response;
    const done = Promise.resolve(response);
    const nativeThen = done.then.bind(done);
    done.then = (resolve, reject) => { const job = nativeThen(resolve, reject); jobs.push(job); return job; };
    return done;
  };
  class XHR {
    open() {} send() {} addEventListener(type, listener) { this.listener = listener; }
    load() { this.listener?.(); }
  }
  const events = [];
  const window = {fetch: nativeFetch, XMLHttpRequest: XHR, dispatchEvent(event) {events.push(event.type);}};
  let parsed = () => {};
  const observedJSON = {stringify: JSON.stringify, parse(value) { try { return JSON.parse(value); } finally { queueMicrotask(parsed); } }};
  const context = vm.createContext({window, location: {href: `https://${host}/`, origin: `https://${host}`}, URL, TextDecoder, WeakMap, Date, Event, JSON: observedJSON});
  vm.runInContext(`(${installResponseObserver.toString()})()`, context);
  const response = (raw, overrides = {}) => {
    let complete;
    const recorded = new Promise(resolve => complete = resolve);
    parsed = complete;
    const bytes = new TextEncoder().encode(typeof raw === 'string' ? raw : JSON.stringify(raw));
    let read = false;
    return {recorded, ok: true, status: 200, url: `https://${host}/backend-api/conversation/one`,
      clone() { return {body: {getReader() {return {async read() { if (read) return {done: true}; read = true; return {value: bytes, done: false}; }, async cancel() {complete();}};}}}; }, ...overrides};
  };
  return {window, context, response, jobs, events};
}

test('observer is serializable, idempotent, preserves fetch result and returns cloned bounded snapshots', async () => {
  const {window, context, response} = observerContext();
  const fetch = window.fetch;
  assert.equal(vm.runInContext(`(${installResponseObserver.toString()})()`, context), false);
  assert.equal(window.fetch, fetch);
  for (let index = 0; index < 10; index++) {
    window.response = response({messages: [{...assistant, id: String(index)}], access_token: 'secret'});
    assert.equal(await window.fetch('/backend-api/conversation/one?token=secret'), window.response);
    await window.response.recorded;
  }
  const snapshots = window.__ISC4_API_SNAPSHOTS__();
  assert.equal(snapshots.length, 8);
  assert.equal(snapshots[0].raw.messages[0].id, '2');
  assert.equal(snapshots[0].raw.access_token, undefined);
  assert.equal(snapshots[0].url, 'https://chatgpt.com/backend-api/conversation/one');
  snapshots[0].raw.messages[0].id = 'tampered copy';
  assert.equal(window.__ISC4_API_SNAPSHOTS__()[0].raw.messages[0].id, '2');
});

test('observer ignores sends, auth, cross-origin, HTTP errors, partial streams and malformed JSON', async () => {
  const {window, response, jobs} = observerContext();
  for (const [url, init, overrides] of [
    ['/backend-api/conversation', {method: 'POST'}, {}],
    ['/backend-api/conversation/one', {method: 'POST'}, {}],
    ['/api/auth/session', {}, {}],
    ['https://elsewhere.test/backend-api/conversation/one', {}, {}],
    ['/backend-api/conversation/one', {}, {ok: false, status: 403}],
    ['/backend-api/conversation/one', {}, {status: 206}],
    ['/backend-api/conversation/one', {}, {redirected: true}],
  ]) {
    window.response = response({messages: [assistant]}, overrides);
    await window.fetch(url, init);
  }
  window.response = response('data: {"delta":"partial"}\n\n');
  await window.fetch('/backend-api/conversation/one');
  await window.response.recorded;
  await Promise.all(jobs);
  assert.equal(window.__ISC4_API_SNAPSHOTS__().length, 0);
});

test('XHR observes read JSON and text responses without inspecting request data or headers', () => {
  const {window} = observerContext('kimi.com');
  const xhr = new window.XMLHttpRequest();
  xhr.open('POST', '/apiv2/kimi.gateway.chat.v1.ChatService/ListMessages');
  xhr.send({get credentials() {throw new Error('Request body must not be read');}});
  Object.assign(xhr, {status: 200, responseURL: 'https://kimi.com/apiv2/kimi.gateway.chat.v1.ChatService/ListMessages', responseType: 'json', response: {items: [assistant], authorization: 'secret'}});
  xhr.load();
  const snapshots = window.__ISC4_API_SNAPSHOTS__();
  assert.equal(snapshots.length, 1);
  assert.equal(snapshots[0].raw.authorization, undefined);
  xhr.open('POST', '/apiv2/kimi.gateway.chat.v1.ChatService/SendMessage');
  xhr.listener = null; xhr.send(); xhr.load();
  assert.equal(window.__ISC4_API_SNAPSHOTS__().length, 1);
});
