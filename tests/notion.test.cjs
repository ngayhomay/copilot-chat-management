'use strict';
const test = require('node:test'), assert = require('node:assert/strict');
const modulePromise = import('../src/notion.js');
const ID = 'b55c9c91-384d-452b-81db-d1ef79372b75';
const OTHER = 'aa5c9c91-384d-452b-81db-d1ef79372b75';
const TOKEN = 'test-only-secret';
const read = (extra = {}) => ({ object: 'page_markdown', id: ID, markdown: '# Readable\n\nBody', truncated: false, unknown_block_ids: [], ...extra });
async function harness(handler = () => Response.json(read())) {
  const api = await modulePromise, calls = [];
  const client = api.createNotionClient({ token: TOKEN, fetch: async (url, init) => {
    calls.push({ url, init }); return handler(url, init);
  } });
  return { ...api, client, calls };
}
const write = { parentPageId: ID, title: 'Export title', markdown: '# Export\n\n```js\nx()\n```' };
test('connection identity and destination are sanitized GET-only preflight responses', async()=>{
 const h=await harness(url=>Response.json(url.endsWith('users/me')?{object:'user',type:'bot',id:ID,name:'TEST bot',bot:{workspace_id:OTHER,workspace_name:'TEST workspace'},access_token:TOKEN}:{object:'page',id:ID}));
 const connection=await h.client.getConnection();
 assert.equal(connection.workspaceId,OTHER);assert.equal(connection.name,'TEST bot');assert.doesNotMatch(JSON.stringify(connection),new RegExp(TOKEN));
 await h.client.checkDestination(ID);
 assert.deepEqual(h.calls.map(call=>call.init.method),['GET','GET']);assert.equal(h.calls[1].url,'https://api.notion.com/v1/pages/'+ID);
});
test('destination preflight rejects archived or mismatched pages',async()=>{
 for(const data of [{object:'page',id:ID,archived:true},{object:'page',id:OTHER}]){
  const h=await harness(()=>Response.json(data));await assert.rejects(h.client.checkDestination(ID),error=>error.code==='invalid_destination');
 }
});

test('read uses official authenticated Markdown wire boundary and caller signal', async () => {
  const h = await harness(), controller = new AbortController();
  const result = await h.client.readPage(`https://www.notion.so/Readable-${ID.replaceAll('-', '')}?pvs=4`, { signal: controller.signal });
  assert.deepEqual(result, { id: ID, url: `https://www.notion.so/${ID.replaceAll('-', '')}`, markdown: read().markdown, truncated: false, unknown_block_ids: [], incomplete: false });
  const { url, init } = h.calls[0];
  assert.equal(url, `https://api.notion.com/v1/pages/${ID}/markdown`);
  assert.equal(init.method, 'GET'); assert.equal(init.signal, controller.signal);
  assert.deepEqual(init.headers, { Authorization: `Bearer ${TOKEN}`, 'Notion-Version': '2026-03-11', 'Content-Type': 'application/json' });
  assert.equal(init.credentials, 'omit'); assert.equal(init.redirect, 'error'); assert.equal(init.body, undefined);
});
test('create sends parent, title rich text and readable Markdown in a single POST', async () => {
  const h = await harness(() => Response.json({ object: 'page', id: OTHER, url: 'https://evil.example', secret: TOKEN }));
  const result = await h.client.createPage(write);
  assert.deepEqual(result, { id: OTHER, url: `https://www.notion.so/${OTHER.replaceAll('-', '')}`, outcome: 'created' });
  assert.equal(h.calls.length, 1); assert.equal(h.calls[0].url, 'https://api.notion.com/v1/pages');
  assert.equal(h.calls[0].init.method, 'POST');
  assert.deepEqual(JSON.parse(h.calls[0].init.body), { parent: { type: 'page_id', page_id: ID }, properties: { title: { type: 'title', title: [{ type: 'text', text: { content: write.title } }] } }, markdown: write.markdown });
  assert.ok(!JSON.stringify(result).includes(TOKEN));
});
for (const value of ['https://api.notion.com/v1/pages/'+ID, 'https://notion.so.evil.example/'+ID, 'http://notion.so/'+ID, 'https://user:pass@notion.so/'+ID, 'https://notion.so:444/'+ID, 'https://evil.example/'+ID, 'https://notion.so/no-page?q='+ID, ID+'/../../users', 'https://notion.so/'+ID+'/extra', 'not-a-page']) {
  test('invalid page and parent prevented: '+value, async () => {
    const h = await harness();
    await assert.rejects(h.client.readPage(value), e => e.code === 'invalid_page_id' && e.outcome === 'not_attempted');
    await assert.rejects(h.client.createPage({ ...write, parentPageId: value }), e => e.code === 'invalid_page_id');
    assert.equal(h.calls.length, 0);
  });
}
test('valid compact UUID and public Notion URLs normalize only the page ID', async () => {
  const { parseNotionPageId } = await modulePromise;
  for (const value of [ID, ID.replaceAll('-', '').toUpperCase(), `https://team.notion.site/Title-${ID.replaceAll('-', '')}`, `https://app.notion.com/${ID}`]) assert.equal(parseNotionPageId(value), ID);
});
for (const extra of [{ truncated: true }, { unknown_block_ids: [OTHER] }, { markdown: 'Unsupported <unknown url="x"/>' }]) {
  test('incomplete content is explicit: '+JSON.stringify(extra), async () => {
    const h = await harness(() => Response.json(read(extra)));
    const result = await h.client.readPage(ID);
    assert.equal(result.incomplete, true); assert.equal(result.truncated, extra.truncated || false);
    assert.deepEqual(result.unknown_block_ids, extra.unknown_block_ids || []); assert.equal(h.calls.length, 1);
  });
}
for (const extra of [{ object: 'page' }, { id: OTHER }, { markdown: null }, { truncated: undefined }, { unknown_block_ids: ['bad'] }]) {
  test('malformed read response is rejected: '+JSON.stringify(extra), async () => {
    const h = await harness(() => Response.json(read(extra)));
    await assert.rejects(h.client.readPage(ID), e => e.code === 'invalid_response' && e.status === 200 && e.outcome === 'read_failed');
  });
}
for (const status of [400, 401, 403, 404, 409, 429, 500, 503, 504, 529, 418]) {
  test('HTTP '+status+' returns sanitized typed error without replay', async () => {
    const h = await harness(() => Response.json({ message: TOKEN, code: TOKEN }, { status, headers: { 'Retry-After': '3' } }));
    await assert.rejects(h.client.createPage(write), e => {
      assert.ok(e instanceof h.NotionError); assert.equal(e.status, status);
      assert.equal(e.outcome, status >= 500 ? 'unknown' : 'rejected');
      assert.equal(e.retryAfter, status === 429 ? 3 : null);
      assert.ok(!String(e).includes(TOKEN)); assert.ok(!JSON.stringify(e).includes(TOKEN)); return true;
    });
    assert.equal(h.calls.length, 1);
  });
}
test('network failure has unknown write outcome, safe read failure, and no retry', async () => {
  const h = await harness(() => { throw Error(TOKEN); });
  await assert.rejects(h.client.createPage(write), e => e.code === 'network_error' && e.outcome === 'unknown' && !String(e).includes(TOKEN));
  assert.equal(h.calls.length, 1);
  await assert.rejects(h.client.readPage(ID), e => e.code === 'network_error' && e.outcome === 'read_failed');
  assert.equal(h.calls.length, 2);
});
for (const payload of [{ object: 'async_task', id: ID }, { object: 'page', id: 'invalid' }, null]) {
  test('unconfirmed write response never claims success: '+JSON.stringify(payload), async () => {
    const h = await harness(() => Response.json(payload));
    await assert.rejects(h.client.createPage(write), e => e.code === 'invalid_response' && e.outcome === 'unknown');
    assert.equal(h.calls.length, 1);
  });
}
test('invalid JSON after write is uncertain and not replayed', async () => {
  const h = await harness(() => new Response(TOKEN, { status: 200 }));
  await assert.rejects(h.client.createPage(write), e => e.code === 'invalid_response' && e.outcome === 'unknown');
  assert.equal(h.calls.length, 1);
});
test('pre-aborted caller signal prevents writes', async () => {
  const h = await harness(), controller = new AbortController(); controller.abort(TOKEN);
  await assert.rejects(h.client.createPage(write, { signal: controller.signal }), e => e.code === 'aborted' && e.outcome === 'not_attempted');
  assert.equal(h.calls.length, 0);
});
test('caller abort during write propagates as uncertain, without exposing abort reason', async () => {
  const controller = new AbortController();
  const h = await harness((url, init) => new Promise((resolve, reject) => {
    init.signal.addEventListener('abort', () => reject(init.signal.reason), { once: true });
    controller.abort(TOKEN);
  }));
  await assert.rejects(h.client.createPage(write, { signal: controller.signal }), e => e.code === 'aborted' && e.outcome === 'unknown' && !String(e).includes(TOKEN));
  assert.equal(h.calls.length, 1);
});
test('invalid content, configuration, and signal never reach fetch', async () => {
  const h = await harness();
  for (const value of [{ title: '' }, { title: 'x'.repeat(2001) }, { markdown: 42 }]) await assert.rejects(h.client.createPage({ ...write, ...value }), e => e.code === 'invalid_page_content');
  await assert.rejects(h.client.readPage(ID, { signal: {} }), e => e.code === 'invalid_signal');
  assert.throws(() => h.createNotionClient({ token: '' }), e => e.code === 'invalid_token');
  assert.throws(() => h.createNotionClient({ token: TOKEN, version: '2022-06-28' }), e => e.code === 'unsupported_version');
  assert.equal(h.calls.length, 0);
});
