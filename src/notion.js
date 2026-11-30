// Official Notion API only. Credentials stay in this client closure.
export const NOTION_VERSION = '2026-03-11';

export class NotionError extends Error {
  constructor(code, status = null, outcome = 'not_attempted', retryAfter = null) {
    super(code === 'rate_limited'
      ? 'Notion rate limit reached. Wait for retryAfter seconds before a new explicit request.'
      : `Notion request failed (${code}).`);
    this.name = 'NotionError';
    this.code = code;
    this.status = status;
    this.outcome = outcome;
    this.retryAfter = retryAfter;
  }
}

function uuid(value) {
  if (typeof value !== 'string' || !/^(?:[0-9a-f]{32}|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$/i.test(value)) return null;
  const hex = value.replaceAll('-', '').toLowerCase();
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
}

export function parseNotionPageId(value) {
  const direct = uuid(value);
  if (direct) return direct;
  let url;
  try { url = new URL(value); } catch { throw new NotionError('invalid_page_id'); }
  const host = url.hostname;
  const allowed = ['notion.so', 'www.notion.so', 'notion.com', 'www.notion.com', 'app.notion.com', 'notion.site'].includes(host)
    || /^[a-z0-9-]+\.notion\.site$/.test(host);
  if (!allowed || url.protocol !== 'https:' || url.username || url.password || url.port) throw new NotionError('invalid_page_id');
  const leaf = url.pathname.replace(/\/$/, '').split('/').at(-1);
  const id = uuid(leaf) || uuid(leaf.match(/-([0-9a-f]{32})$/i)?.[1]);
  if (!id) throw new NotionError('invalid_page_id');
  return id;
}

const pageUrl = id => `https://www.notion.so/${id.replaceAll('-', '')}`;
const statusCodes = {
  400: 'validation_error', 401: 'unauthorized', 403: 'restricted_resource',
  404: 'object_not_found', 409: 'conflict_error', 429: 'rate_limited',
  500: 'internal_server_error', 503: 'service_unavailable', 504: 'gateway_timeout', 529: 'service_overload'
};

export function createNotionClient({ token, fetch: fetchImpl = globalThis.fetch, version = NOTION_VERSION } = {}) {
  if (typeof token !== 'string' || !token.trim() || /[\s\x00-\x1f\x7f]/.test(token)) throw new NotionError('invalid_token');
  if (typeof fetchImpl !== 'function') throw new NotionError('invalid_fetch');
  if (version !== NOTION_VERSION) throw new NotionError('unsupported_version');

  async function request(path, { body, signal } = {}) {
    const writing = body !== undefined;
    if (signal !== undefined && !(signal instanceof AbortSignal)) throw new NotionError('invalid_signal');
    if (signal?.aborted) throw new NotionError('aborted');
    let response;
    try {
      // Never follow redirects carrying Authorization, and never retry a write.
      response = await fetchImpl(`https://api.notion.com/v1/${path}`, {
        method: writing ? 'POST' : 'GET',
        headers: { Authorization: `Bearer ${token}`, 'Notion-Version': version, 'Content-Type': 'application/json' },
        credentials: 'omit', redirect: 'error', signal,
        ...(writing ? { body: JSON.stringify(body) } : {})
      });
    } catch {
      throw new NotionError(signal?.aborted ? 'aborted' : 'network_error', null, writing ? 'unknown' : 'read_failed');
    }
    if (!response.ok) {
      const status = response.status;
      const retry = response.headers.get('Retry-After');
      const retryAfter = status === 429 && retry !== null && /^\d+(?:\.\d+)?$/.test(retry) && Number.isFinite(Number(retry)) ? Number(retry) : null;
      throw new NotionError(statusCodes[status] || 'http_error', status,
        writing ? (status >= 500 || status < 400 ? 'unknown' : 'rejected') : 'read_failed', retryAfter);
    }
    try { return { data: await response.json(), status: response.status }; }
    catch { throw new NotionError('invalid_response', response.status, writing ? 'unknown' : 'read_failed'); }
  }

  return {
    async getConnection({signal} = {}) {
      const {data, status} = await request('users/me', {signal});
      const id = uuid(data?.id);
      if (data?.object !== 'user' || data.type !== 'bot' || !id || !data.bot) throw new NotionError('invalid_response', status, 'read_failed');
      return {id, name: typeof data.name === 'string' ? data.name : 'Notion connection',
        workspaceId: uuid(data.bot.workspace_id) || '', workspaceName: typeof data.bot.workspace_name === 'string' ? data.bot.workspace_name : ''};
    },
    async checkDestination(pageIdOrUrl, {signal} = {}) {
      const id = parseNotionPageId(pageIdOrUrl);
      const {data, status} = await request(`pages/${id}`, {signal});
      if (data?.object !== 'page' || uuid(data.id) !== id || data.archived || data.in_trash) throw new NotionError('invalid_destination', status, 'read_failed');
      return {id, url: pageUrl(id)};
    },
    async readPage(pageIdOrUrl, { signal } = {}) {
      const id = parseNotionPageId(pageIdOrUrl);
      const { data, status } = await request(`pages/${id}/markdown`, { signal });
      if (!data || data.object !== 'page_markdown' || uuid(data.id) !== id
        || typeof data.markdown !== 'string' || typeof data.truncated !== 'boolean'
        || !Array.isArray(data.unknown_block_ids) || !data.unknown_block_ids.every(value => uuid(value))) {
        throw new NotionError('invalid_response', status, 'read_failed');
      }
      const unknown = data.unknown_block_ids.map(uuid);
      return { id, url: pageUrl(id), markdown: data.markdown, truncated: data.truncated,
        unknown_block_ids: unknown, incomplete: data.truncated || unknown.length > 0 || /<unknown\b/i.test(data.markdown) };
    },
    async createPage({ parentPageId, title, markdown } = {}, { signal } = {}) {
      const parent = parseNotionPageId(parentPageId);
      if (typeof title !== 'string' || !title.trim() || title.length > 2000 || typeof markdown !== 'string') throw new NotionError('invalid_page_content');
      const { data, status } = await request('pages', { signal, body: {
        parent: { type: 'page_id', page_id: parent },
        properties: { title: { type: 'title', title: [{ type: 'text', text: { content: title } }] } },
        markdown
      } });
      const id = uuid(data?.id);
      if (data?.object !== 'page' || !id) throw new NotionError('invalid_response', status, 'unknown');
      return { id, url: pageUrl(id), outcome: 'created' };
    }
  };
}
