// Only the extension worker talks to Microsoft. No identity data comes from a web tab.
const CLIENT = 'isc4.m365.clientId';
const CONNECTION = 'isc4.m365.connection';
const AUTHORITY = 'https://login.microsoftonline.com/organizations/oauth2/v2.0';
const ME = 'https://graph.microsoft.com/v1.0/me?$select=id,displayName';
const SCOPE = 'https://graph.microsoft.com/User.Read';
const GUID = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i;

function base64url(bytes) {
  return btoa(String.fromCharCode(...bytes)).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '');
}
function randomString() {
  return base64url(crypto.getRandomValues(new Uint8Array(32)));
}

async function authorize(identity, clientId, redirectUri) {
  const verifier = randomString(), state = randomString();
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier));
  const url = new URL(AUTHORITY + '/authorize');
  url.search = new URLSearchParams({
    client_id: clientId, redirect_uri: redirectUri, scope: SCOPE, response_type: 'code',
    response_mode: 'query', prompt: 'select_account', state,
    code_challenge: base64url(new Uint8Array(digest)), code_challenge_method: 'S256'
  });
  let result;
  try {
    const callback = await identity.launchWebAuthFlow({url: url.href, interactive: true});
    result = new URL(callback);
  } catch {
    throw new Error('Microsoft sign-in was closed or could not start. Check the app registration and try again.');
  }
  const params = result.searchParams;
  if (result.href.split('?')[0] !== redirectUri || result.hash ||
      params.getAll('state').length !== 1 || params.get('state') !== state) {
    throw new Error('Could not verify the Microsoft sign-in response. Sign in again.');
  }
  if (params.has('error') || params.getAll('code').length !== 1 || !params.get('code')) {
    throw new Error('Microsoft did not approve sign-in. Check app permissions and try again.');
  }
  return new URLSearchParams({
    client_id: clientId, redirect_uri: redirectUri, scope: SCOPE, grant_type: 'authorization_code',
    code: params.get('code'), code_verifier: verifier
  });
}

export function createM365Auth({
  local = chrome.storage.local, session = chrome.storage.session, identity = chrome.identity,
  fetch = globalThis.fetch.bind(globalThis), now = Date.now
} = {}) {
  // Serialize storage updates only. A disconnect or app change can supersede a
  // pending Microsoft prompt, even from another workspace or the side panel.
  let revision = 0, pending = Promise.resolve();
  function storage(action) {
    const result = pending.then(action);
    pending = result.catch(() => {});
    return result;
  }

  async function read() {
    const clientId = (await local.get(CLIENT))[CLIENT] || null;
    const connection = (await session.get(CONNECTION))[CONNECTION];
    if (connection && (!clientId || connection.clientId !== clientId || !connection.accessToken ||
        !Number.isFinite(connection.expiresAt) || connection.expiresAt <= now())) {
      await session.remove(CONNECTION);
      return {clientId, connection: null};
    }
    return {clientId, connection};
  }

  function status({clientId, connection}) {
    return {
      clientId, redirectUri: identity.getRedirectURL('m365'), connected: Boolean(connection),
      displayName: connection?.displayName ?? null, expiresAt: connection?.expiresAt ?? null
    };
  }

  async function request(url, options) {
    try {
      return await fetch(url, {
        ...options, credentials: 'omit', redirect: 'error', cache: 'no-store', signal: AbortSignal.timeout(20000)
      });
    } catch {
      throw new Error('Could not reach Microsoft. Check your network and try again.');
    }
  }

  async function connect(signIn) {
    const {clientId, connection, attempt} = await storage(async () => {
      const snapshot = await read();
      if (!snapshot.clientId) throw new Error('Set the Application (client) ID in M365 settings first.');
      if (!signIn && !snapshot.connection) throw new Error('Sign in with Microsoft first.');
      return {...snapshot, attempt: ++revision};
    });
    function assertCurrent() {
      if (attempt !== revision) throw new Error('The Microsoft connection changed. Check its status again.');
    }
    let current = connection;
    if (signIn) {
      const body = await authorize(identity, clientId, identity.getRedirectURL('m365'));
      assertCurrent();
      const issuedAt = now();
      const response = await request(AUTHORITY + '/token', {method: 'POST', body});
      const data = response.ok ? await response.json().catch(() => null) : null;
      if (!data || typeof data.access_token !== 'string' || !data.access_token ||
          !/^Bearer$/i.test(data.token_type) || !Number.isSafeInteger(data.expires_in) || data.expires_in <= 0) {
        throw new Error('Microsoft sign-in failed. Check the Application (client) ID and SPA redirect URI.');
      }
      current = {clientId, accessToken: data.access_token, expiresAt: issuedAt + data.expires_in * 1000};
    }
    assertCurrent();
    const response = await request(ME, {method: 'GET', headers: {Authorization: 'Bearer ' + current.accessToken}});
    const profile = response.ok ? await response.json().catch(() => null) : null;
    return storage(async () => {
      assertCurrent();
      if (response.status === 401 || response.status === 403 || current.expiresAt <= now()) {
        if (!signIn) await session.remove(CONNECTION);
        throw new Error('Microsoft could not verify access. Sign in again and allow User.Read.');
      }
      if (typeof profile?.id !== 'string' || !profile.id || typeof profile.displayName !== 'string' || !profile.displayName.trim()) {
        throw new Error('Microsoft Graph could not confirm the account. Try checking the connection again.');
      }
      const verified = {...current, displayName: profile.displayName.trim()};
      await session.set({[CONNECTION]: verified});
      return status({clientId, connection: verified});
    });
  }

  return async function handle(message) {
    switch (message.type) {
      case 'm365.status': return storage(async () => status(await read()));
      case 'm365.configure': return storage(async () => {
        const clientId = typeof message.clientId === 'string' ? message.clientId.trim().toLowerCase() : '';
        if (!GUID.test(clientId)) throw new Error('Enter a valid Microsoft Application (client) ID.');
        const previous = await read();
        if (clientId === previous.clientId) return status(previous);
        revision++;
        await session.remove(CONNECTION);
        await local.set({[CLIENT]: clientId});
        return status({clientId});
      });
      case 'm365.signin': return connect(true);
      case 'm365.check': return connect(false);
      case 'm365.disconnect': return storage(async () => {
        revision++;
        await session.remove(CONNECTION);
        return status(await read());
      });
      default: throw new Error('Unsupported Microsoft sign-in operation.');
    }
  };
}
