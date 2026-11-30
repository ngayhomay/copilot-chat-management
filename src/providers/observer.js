// Copyright (c) minh8356. Self-contained for chrome.scripting MAIN-world injection.
export function installResponseObserver() {
  if (Object.hasOwn(window, '__ISC4_API_SNAPSHOTS__')) return false;
  const limit = 10 * 1024 * 1024, snapshots = [];
  let total = 0;
  // Only explicit conversation reads. POST is allowed solely for named read RPCs.
  const routes = {
    'chatgpt.com': [['GET', /^\/backend-api\/conversation\/[^/]+\/?$/]],
    'chat.openai.com': [['GET', /^\/backend-api\/conversation\/[^/]+\/?$/]],
    'claude.ai': [['GET', /^\/api\/organizations\/[^/]+\/chat_conversations\/[^/]+\/?$/]],
    'chat.deepseek.com': [['GET', /^\/api\/v0\/chat\/history_messages\/?$/]],
    'chat.qwen.ai': [['GET', /^\/api\/v[12]\/chats\/[^/]+\/?$/]],
    'grok.com': [['GET', /^\/rest\/app-chat\/conversations\/[^/]+(?:\/responses)?\/?$/]],
    'copilot.microsoft.com': [['GET', /^\/c\/api\/conversations\/[^/]+\/?$/]],
    'www.perplexity.ai': [['GET', /^\/rest\/thread\/[^/]+\/?$/]],
    'perplexity.ai': [['GET', /^\/rest\/thread\/[^/]+\/?$/]],
    'yuanbao.tencent.com': [['POST', /^\/api\/user\/agent\/conversation\/detail\/?$/]],
    'kimi.com': [['POST', /^\/apiv2\/kimi\.gateway\.chat\.v1\.ChatService\/ListMessages$/], ['GET', /^\/api\/chat\/[^/]+\/history\/?$/]],
    'www.kimi.com': [['POST', /^\/apiv2\/kimi\.gateway\.chat\.v1\.ChatService\/ListMessages$/], ['GET', /^\/api\/chat\/[^/]+\/history\/?$/]],
    'kimi.ai': [['GET', /^\/api\/chat\/[^/]+\/history\/?$/]],
    'www.kimi.ai': [['GET', /^\/api\/chat\/[^/]+\/history\/?$/]],
    'www.doubao.com': [['POST', /^\/im\/chain\/single\/get_message_list\/?$/]],
    'doubao.com': [['POST', /^\/im\/chain\/single\/get_message_list\/?$/]],
  };
  const allowed = (value, method) => {
    try {
      const url = new URL(value, location.href);
      if (url.origin !== location.origin || url.username || url.password || url.protocol !== 'https:') return '';
      if (!routes[url.hostname]?.some(([verb, path]) => method === verb && path.test(url.pathname))) return '';
      // Do not retain query strings, which may carry secrets.
      return url.origin + url.pathname;
    } catch { return ''; }
  };
  const clean = (key, value) => /^(?:authorization|proxy[-_]?authorization|cookie|set[-_]?cookie|password|passwd|secret|client[-_]?secret|api[-_]?key|access[-_]?token|refresh[-_]?token|id[-_]?token|auth[-_]?token|session[-_]?token|session[-_]?key|token|credentials)$/i.test(key) ? undefined : value;
  const record = (url, value) => {
    try {
      const text = JSON.stringify(value, clean);
      if (!text || text.length > limit || value === null || typeof value !== 'object') return;
      snapshots.push({url, capturedAt: new Date().toISOString(), raw: JSON.parse(text), size: text.length});
      total += text.length;
      while (snapshots.length > 8 || total > limit) total -= snapshots.shift().size;
      window.dispatchEvent(new Event("isc4:api-snapshot"));
    } catch { /* A response is optional evidence, never a host-page failure. */ }
  };
  Object.defineProperty(window, '__ISC4_API_SNAPSHOTS__', {value: () => JSON.parse(JSON.stringify(snapshots.map(({size, ...snapshot}) => snapshot))), writable: false, configurable: false});
  const originalFetch = window.fetch;
  if (typeof originalFetch === 'function') window.fetch = function(input, init) {
    const method = String(init?.method || (typeof input === 'object' ? input?.method : '') || 'GET').toUpperCase();
    const url = allowed(typeof input === 'string' || input instanceof URL ? String(input) : input?.url, method);
    const result = Reflect.apply(originalFetch, this, arguments);
    if (url) result.then(response => {
      try {
        if (!response.ok || response.status === 206 || response.redirected || !allowed(response.url || url, method)) return;
        const copy = response.clone();
        if (!copy.body?.getReader) return;
        const reader = copy.body.getReader();
        (async () => {
          let bytes = 0, text = '', decoder = new TextDecoder();
          try {
            while (true) {
              const chunk = await reader.read();
              if (chunk.done) break;
              bytes += chunk.value.byteLength;
              if (bytes > limit) { void reader.cancel().catch(() => {}); return; }
              text += decoder.decode(chunk.value, {stream: true});
            }
            text += decoder.decode();
            record(url, JSON.parse(text));
          } catch { /* Streams and non-JSON responses are deliberately ignored. */ }
        })();
      } catch { /* Do not affect fetch resolution. */ }
    }, () => {});
    return result;
  };
  const prototype = window.XMLHttpRequest?.prototype;
  if (prototype) {
    const open = prototype.open, send = prototype.send, requests = new WeakMap();
    prototype.open = function(method, url) {
      requests.set(this, allowed(url, String(method).toUpperCase()));
      return Reflect.apply(open, this, arguments);
    };
    prototype.send = function() {
      const url = requests.get(this);
      if (url) this.addEventListener('load', () => {
        try {
          if (this.status < 200 || this.status >= 300 || this.status === 206 || !allowed(this.responseURL || url, 'GET') && !allowed(this.responseURL || url, 'POST')) return;
          if (this.responseType === 'json') record(url, this.response);
          else if (!this.responseType || this.responseType === 'text') {
            if (this.responseText.length <= limit) record(url, JSON.parse(this.responseText));
          }
        } catch { /* No host-page effects for unsupported response types. */ }
      }, {once: true});
      return Reflect.apply(send, this, arguments);
    };
  }
  return true;
}
