import { createNotionClient, parseNotionPageId, NotionError } from '../src/notion.js';

export const DEFAULT_NOTION_PARENT = 'b566a857-6359-40cd-946c-cd058f6da033';
const TOKEN = 'isc4.notion.token', CONNECTION = 'isc4.notion.connection', DESTINATION = 'isc4.notion.destination';

export function createNotionState({local, session, fetch}) {
  async function destination() {
    return (await local.get(DESTINATION))[DESTINATION] || {parentPageId: DEFAULT_NOTION_PARENT, locked: false};
  }
  async function client() {
    const token = (await session.get(TOKEN))[TOKEN];
    if (!token) throw Object.assign(new Error('Connect an API token first. Browser-session scan and MCP OAuth do not connect the extension API.'), {code: 'NOTION_NOT_CONNECTED'});
    return createNotionClient({token, fetch});
  }
  async function invalidate(error) {
    if (error instanceof NotionError && error.status === 401) await session.remove([TOKEN, CONNECTION]);
    throw error;
  }
  return {
    async status() {
      const stored = await session.get([TOKEN, CONNECTION]);
      return {destination: await destination(), connected: !!stored[TOKEN] && !!stored[CONNECTION], connection: stored[CONNECTION] || null};
    },
    async configure(token, parentPageId) {
      const api = createNotionClient({token: typeof token === 'string' ? token.trim() : token, fetch});
      const connection = await api.getConnection({signal: AbortSignal.timeout(25000)});
      await session.set({[TOKEN]: token.trim(), [CONNECTION]: connection});
      let destinationError = null;
      const id = parentPageId || (await destination()).parentPageId;
      try { await api.checkDestination(id, {signal: AbortSignal.timeout(25000)}); }
      catch (error) {
        if (error.status === 401) return invalidate(error);
        destinationError = {code:error.code || 'destination_check_failed'};
      }
      return {...await this.status(), destinationError};
    },
    async disconnect() { await session.remove([TOKEN, CONNECTION]); return this.status(); },
    async lock(parentPageId, locked) {
      const previous = await destination();
      if (previous.locked && locked && parseNotionPageId(parentPageId) !== previous.parentPageId) throw new Error('Unlock the destination before changing it.');
      const value = {parentPageId: parseNotionPageId(parentPageId), locked: locked === true};
      await local.set({[DESTINATION]: value});
      return {destination: value};
    },
    async preflight(parentPageId, verifiedClient) {
      const stored = await destination(), id = parseNotionPageId(parentPageId);
      if (stored.locked && stored.parentPageId !== id) throw new Error('Destination differs from the locked page. Unlock it before choosing another page.');
      try {
        const api = verifiedClient || await client();
        const signal = AbortSignal.timeout(25000);
        const connection = await api.getConnection({signal});
        await session.set({[CONNECTION]: connection});
        const page = await api.checkDestination(id, {signal});
        return {connection, destination: page};
      } catch (error) { return invalidate(error); }
    },
    async read(pageId) { try { return await (await client()).readPage(pageId, {signal:AbortSignal.timeout(25000)}); } catch (error) { return invalidate(error); } },
    async create(request) {
      const api = await client();
      const verified = await this.preflight(request.parentPageId, api);
      if (request.connectionId && request.connectionId !== verified.connection.id) throw new Error('Notion connection changed after preview. Review the content and destination again.');
      try { return await api.createPage(request, {signal:AbortSignal.timeout(25000)}); } catch (error) { return invalidate(error); }
    }
  };
}
