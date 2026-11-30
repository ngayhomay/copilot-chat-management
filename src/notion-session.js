// Independent read-only destination discovery in an already signed-in Notion tab.
// No cookies or tokens are extracted, forwarded or returned to the extension UI.
export async function scanNotionSession({spaceId = "", query = ""} = {}) {
  try {
    if (!/^https:\/\/(?:app\.notion\.com|www\.notion\.so|www\.notion\.com)$/.test(location.origin)) throw new Error("Open a signed-in Notion tab first.");
    const search = String(query).trim();
    const operation = search ? "searchWebClipperPages" : "getWebClipperData";
    if (search && !spaceId) throw new Error("Choose a Notion workspace before searching.");
    const body = search ? {spaceId, query: search, limit: 20} : {addToSpaceBlockIds: {}, recentSpaceBlockIds: {}, addToBlockProperties: {}, ...(spaceId ? {addToSpaceId: spaceId} : {})};
    const response = await fetch(`/api/v3/${operation}`, {method: "POST", credentials: "include", redirect: "error",
      headers: {"Content-Type": "application/json"}, body: JSON.stringify(body), signal: AbortSignal.timeout(25000)});
    if (!response.ok) throw new Error(`Notion session discovery returned HTTP ${response.status}. Open Notion and confirm sign-in.`);
    const data = await response.json();
    const plain = value => {
      if (typeof value === "string") return value;
      if (Array.isArray(value)) return value.map(plain).join("");
      return "";
    };
    const block = item => {
      const record = item?.record || item?.value || item;
      if (!record || typeof record.id !== "string" || !["page", "collection_view"].includes(record.type)) return null;
      return {id: record.id, title: plain(record.title || record.name || record.properties?.title) || "Untitled",
        type: record.type, url: `https://www.notion.so/${record.id.replaceAll("-", "")}`, spaceId: record.space_id || spaceId};
    };
    if (search) {
      if (!Array.isArray(data.results)) throw new Error("Notion returned an unrecognized destination-search response.");
      return {origin: location.origin, spaceId, query: search, destinations: data.results.map(block).filter(Boolean), scope: "search-first-20", capturedAt: new Date().toISOString()};
    }
    if (!data.previewSpaceBlocks || !Array.isArray(data.spaces)) throw new Error("Notion did not expose WebClipper destinations for this session. Sign in or use the official connection; no profile list was inferred.");
    const workspaces = data.spaces.map(item => {
      const record = item?.record || item;
      return {id: String(record.id || ""), title: plain(record.name || record.title) || "Workspace"};
    }).filter(item => item.id);
    const selected = workspaces.some(item => item.id === spaceId) ? spaceId : workspaces.some(item => item.id === data.addToSpaceId) ? data.addToSpaceId : workspaces[0]?.id || "";
    const seen = new Set(), destinations = [];
    for (const item of [...(data.recentSpaceBlocks?.[selected] || []), ...(data.previewSpaceBlocks?.[selected] || [])]) {
      const entry = block(item);
      if (entry && !seen.has(entry.id)) { seen.add(entry.id); destinations.push({...entry, spaceId: selected}); }
    }
    return {origin: location.origin, accountId: String(data.userId || ""), workspaces, spaceId: selected, destinations,
      scope: "available-and-recent", capturedAt: new Date().toISOString()};
  } catch (error) {
    return {sessionError: {message: String(error?.message || "Notion session discovery failed.")}};
  }
}
