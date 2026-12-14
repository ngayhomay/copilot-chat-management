const {test} = require('node:test');
const assert = require('node:assert/strict');
const {createHash} = require('node:crypto');
const {createM365Auth} = require('../extension/m365-auth.js');

const APP = '11111111-1111-4111-8111-111111111111';
const OTHER_APP = '22222222-2222-4222-8222-222222222222';
const CALLBACK = 'https://aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa.chromiumapp.org/m365';
const LOGIN = 'https://login.microsoftonline.com/organizations/oauth2/v2.0/';
const CODE = 'synthetic-grant';
const ACCESS = 'synthetic-access';
const PRIVATE = /synthetic-|private-user-id/;

function storage() {
  const data = {};
  return {
    data,
    async get(keys) {
      if (keys == null) return structuredClone(data);
      return structuredClone(Object.fromEntries([keys].flat().filter(key => key in data).map(key => [key, data[key]])));
    },
    async set(values) { Object.assign(data, structuredClone(values)); },
    async remove(keys) { for (const key of [keys].flat()) delete data[key]; }
  };
}

function fixture() {
  const local = storage(), session = storage();
  const h = {
    local, session, prompts: [], exchanges: [], profiles: [], now: 1800000000000,
    callback(url) { return url.href; },
    profile() { return Response.json({id: 'private-user-id', displayName: 'Example User'}); }
  };
  const identity = {
    getRedirectURL(path) { return new URL(path, CALLBACK).href; },
    async launchWebAuthFlow({url, interactive}) {
      const prompt = new URL(url);
      h.prompts.push({prompt, interactive});
      const result = new URL(CALLBACK);
      result.searchParams.set('code', CODE);
      result.searchParams.set('state', prompt.searchParams.get('state'));
      return h.callback(result);
    }
  };
  async function fetch(url, options) {
    const endpoint = new URL(url);
    if (endpoint.href === LOGIN + 'token') {
      h.exchanges.push(options);
      return Response.json({token_type: 'Bearer', access_token: ACCESS, expires_in: 3600});
    }
    if (endpoint.origin + endpoint.pathname === 'https://graph.microsoft.com/v1.0/me') {
      h.profiles.push(options);
      return h.profile();
    }
    throw new Error('Unexpected network destination');
  }
  const handle = createM365Auth({local, session, identity, fetch, now: () => h.now});
  h.run = async (action, clientId) => {
    const status = await handle({type: 'm365.' + action, clientId});
    assert.doesNotMatch(JSON.stringify([status, local.data]), PRIVATE);
    assert.deepEqual(Object.keys(status).sort(), ['clientId', 'connected', 'displayName', 'expiresAt', 'redirectUri']);
    return status;
  };
  return h;
}

test('setup requires a public app ID before opening a Microsoft prompt', async () => {
  const h = fixture();
  assert.equal((await h.run('status')).redirectUri, CALLBACK);
  await assert.rejects(h.run('configure', 'not a client ID'));
  await assert.rejects(h.run('signin'));
  assert.equal(h.prompts.length, 0);
  assert.equal(h.exchanges.length, 0);
});

test('interactive sign-in uses fresh S256 PKCE and verifies the profile before reporting connected', async () => {
  const h = fixture();
  await h.run('configure', APP);
  const signedIn = await h.run('signin');
  assert.equal(signedIn.connected, true);
  assert.equal(signedIn.displayName, 'Example User');
  assert.equal(signedIn.clientId, APP);
  assert.ok(signedIn.expiresAt > h.now && signedIn.expiresAt <= h.now + 3600000);
  const {prompt, interactive} = h.prompts[0];
  const params = prompt.searchParams;
  assert.equal(interactive, true);
  assert.equal(prompt.origin + prompt.pathname, LOGIN + 'authorize');
  assert.equal(params.get('response_type'), 'code');
  assert.match(params.get('scope'), /^(https:\/\/graph\.microsoft\.com\/)?User\.Read$/i);
  assert.equal(params.get('code_challenge_method'), 'S256');
  assert.ok(params.get('state')?.length >= 22);
  const exchange = h.exchanges[0];
  assert.equal(exchange.method, 'POST');
  const body = new URLSearchParams(exchange.body);
  assert.equal(body.get('grant_type'), 'authorization_code');
  assert.equal(body.get('code'), CODE);
  for (const values of [params, body]) {
    assert.equal(values.get('client_id'), APP);
    assert.equal(values.get('redirect_uri'), CALLBACK);
    assert.equal(values.has('client_secret'), false);
  }
  const verifier = body.get('code_verifier');
  assert.match(verifier, /^[a-zA-Z0-9._~-]{43,128}$/);
  assert.equal(params.get('code_challenge'), createHash('sha256').update(verifier).digest('base64url'));
  assert.equal(prompt.href.includes(verifier), false);
  assert.equal(h.profiles.length, 1);
  assert.equal(new Headers(h.profiles[0].headers).get('Authorization'), 'Bearer ' + ACCESS);
  for (const request of [exchange, h.profiles[0]]) {
    assert.equal(request.credentials, 'omit');
    assert.equal(request.redirect, 'error');
  }
  assert.equal((await h.run('check')).connected, true);
  assert.equal(h.profiles.length, 2);
  await h.run('disconnect');
  await h.run('signin');
  for (const field of ['state', 'code_challenge']) {
    assert.notEqual(h.prompts[1].prompt.searchParams.get(field), params.get(field));
  }
});

for (const [reason, callback] of Object.entries({
  'wrong state': url => { url.searchParams.set('state', 'wrong'); return url.href; },
  'wrong redirect origin': url => { url.hostname = 'other.invalid'; return url.href; },
  'wrong redirect path': url => { url.pathname = '/other'; return url.href; },
  'user cancellation': () => { throw new Error('synthetic-cancellation'); },
  'consent denied': url => {
    url.searchParams.delete('code');
    url.searchParams.set('error', 'access_denied');
    url.searchParams.set('error_description', 'synthetic-details');
    return url.href;
  }
})) {
  test(reason + ' ends sign-in without exchanging a code or disclosing provider errors', async () => {
    const h = fixture();
    await h.run('configure', APP);
    h.callback = callback;
    await assert.rejects(h.run('signin'), error => error instanceof Error && !PRIVATE.test(error.message));
    assert.equal(h.prompts.length, 1);
    assert.equal(h.exchanges.length, 0);
    assert.equal((await h.run('status')).connected, false);
  });
}

test('sign-in only succeeds after Graph returns a usable account', async () => {
  const h = fixture();
  await h.run('configure', APP);
  h.profile = () => Response.json({displayName: 'Example User'});
  await assert.rejects(h.run('signin'));
  assert.equal(h.profiles.length, 1);
  assert.equal((await h.run('status')).connected, false);
  assert.doesNotMatch(JSON.stringify(h.session.data), PRIVATE);
});

for (const event of ['expiry', 'disconnect', 'change app', 'Graph rejection']) {
  test(event + ' clears the connection and prevents further requests until sign-in', async () => {
    const h = fixture();
    await h.run('configure', APP);
    const {expiresAt} = await h.run('signin');
    if (event === 'expiry') h.now = expiresAt + 1;
    if (event === 'disconnect') await h.run('disconnect');
    if (event === 'change app') await h.run('configure', OTHER_APP);
    if (event === 'Graph rejection') {
      h.profile = () => Response.json({error: 'synthetic-details'}, {status: 401});
      await assert.rejects(h.run('check'), error => !PRIVATE.test(error.message));
    }
    const status = await h.run('status');
    assert.equal(status.clientId, event === 'change app' ? OTHER_APP : APP);
    assert.equal(status.connected, false);
    assert.equal(status.displayName, null);
    assert.equal(status.expiresAt, null);
    assert.doesNotMatch(JSON.stringify(h.session.data), PRIVATE);
    await assert.rejects(h.run('check'));
    assert.equal(h.profiles.length, event === 'Graph rejection' ? 2 : 1);
    assert.equal(h.prompts.length, 1);
  });
}

test('disconnect while Microsoft is responding prevents a late result from restoring the account', {timeout: 3000}, async () => {
  const h = fixture();
  await h.run('configure', APP);
  const started = Promise.withResolvers(), resume = Promise.withResolvers();
  const profile = h.profile;
  h.profile = async () => { started.resolve(); await resume.promise; return profile(); };
  const pending = h.run('signin');
  await started.promise;
  await h.run('disconnect');
  resume.resolve();
  await assert.rejects(pending);
  assert.equal((await h.run('status')).connected, false);
  assert.doesNotMatch(JSON.stringify(h.session.data), PRIVATE);
});
