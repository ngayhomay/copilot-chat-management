// Serialized into the provider tab. Session authorization is used only inside
// this function; it is never returned, persisted or sent to another origin.
export async function loadChatGPTConversation(expectedUrl) {
  const fail = (code, message) => ({loadError: {code, message}});
  const page = new URL(location.href);
  const match = page.pathname.match(/(?:^|\/)c\/([0-9a-f-]{32,36})\/?$/i);
  if (!['chatgpt.com', 'chat.openai.com'].includes(page.hostname) || page.protocol !== 'https:' || !match || page.href !== expectedUrl) {
    return fail('CONVERSATION_ROUTE_CHANGED', 'Open the intended ChatGPT /c/ conversation and retry. Shared and temporary chats are not supported by this loader.');
  }
  const id = match[1], signal = AbortSignal.timeout(30000), limit = 10 * 1024 * 1024;
  let stage = 'session';
  try {
    const session = await fetch('/api/auth/session', {credentials: 'include', redirect: 'error', signal});
    if (!session.ok) return fail('CHATGPT_SIGN_IN_REQUIRED', `ChatGPT session check returned HTTP ${session.status}. Sign in in that tab and retry.`);
    const auth = await session.json();
    if (typeof auth.accessToken !== 'string' || !auth.accessToken) return fail('CHATGPT_SIGN_IN_REQUIRED', 'ChatGPT did not provide an authenticated session. Sign in in that tab and retry.');
    const headers = {Accept: 'application/json', Authorization: `Bearer ${auth.accessToken}`};
    const device = document.cookie.split(';').map(item => item.trim()).find(item => item.startsWith('oai-did='));
    if (device) headers['oai-device-id'] = decodeURIComponent(device.slice('oai-did='.length));
    stage = 'conversation';
    const response = await fetch(`/backend-api/conversation/${encodeURIComponent(id)}`, {method: 'GET', credentials: 'include', redirect: 'error', signal, headers});
    if (!response.ok || response.status !== 200) return fail('CHATGPT_CONVERSATION_HTTP', `ChatGPT conversation read returned HTTP ${response.status}. Check this account can open the chat; no send or delete was attempted.`);
    if (response.redirected || response.url && new URL(response.url).origin !== page.origin) return fail('CHATGPT_RESPONSE_ORIGIN', 'Conversation read redirected away from the current ChatGPT origin.');
    const reader = response.body.getReader(), decoder = new TextDecoder();
    let bytes = 0, text = '';
    try {
      for (;;) {
        const chunk = await reader.read(); if (chunk.done) break;
        bytes += chunk.value.byteLength;
        if (bytes > limit) {await reader.cancel(); return fail('CONVERSATION_TOO_LARGE', 'Conversation response exceeds 10 MiB. Use the provider data export instead.');}
        text += decoder.decode(chunk.value, {stream: true});
      }
    } finally { reader.releaseLock(); }
    text += decoder.decode();
    stage = 'response-parse';
    const raw = JSON.parse(text);
    if (location.href !== expectedUrl) return fail('CONVERSATION_ROUTE_CHANGED', 'The selected tab navigated while loading. Capture again on the intended conversation.');
    if (!raw || (raw.conversation_id || raw.id) !== id || !raw.mapping || typeof raw.current_node !== 'string') {
      return fail('CHATGPT_RESPONSE_UNSUPPORTED', 'ChatGPT returned an unrecognized or different conversation. No partial DOM result was labelled full.');
    }
    const clean = JSON.parse(JSON.stringify(raw, (key, value) => /^(?:authorization|cookie|set-cookie|password|secret|access[_-]?token|refresh[_-]?token|session[_-]?token|token|credentials)$/i.test(key) ? undefined : value));
    return {pageUrl: expectedUrl, conversationId: id, raw: clean};
  } catch (error) {
    const reason = error?.name === 'TimeoutError' || error?.name === 'AbortError' ? 'timed out' : error?.name === 'SyntaxError' ? 'returned invalid JSON' : 'failed due to network or redirect restrictions';
    return fail('CHATGPT_LOAD_FAILED', `ChatGPT ${stage} ${reason}. Open the chat, confirm sign-in and retry. No partial snapshot was saved and no credentials were exported.`);
  }
}
