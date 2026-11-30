import { ArchiveCore } from "./archive-core.js";
import { clone } from "./data.js";

const roles = new Set(["user", "assistant", "system", "tool", "unknown"]);
const object = value => value !== null && typeof value === "object" && !Array.isArray(value);
export class DocumentError extends Error {
  constructor(code, message) { super(message); this.name = "DocumentError"; this.code = code; }
}
const text = (value, field) => {
  if (typeof value !== "string") throw new DocumentError("INVALID_DOCUMENT", `${field} must be text.`);
  return value;
};
export function remoteUrl(value) {
  if (typeof value !== "string" || !value) return "";
  try {
    const url = new URL(value);
    return ["https:", "http:"].includes(url.protocol) && !url.username && !url.password ? url.href : "";
  } catch { return ""; }
}
export function stableDocumentId(value) {
  let hash = 2166136261;
  for (const char of value) hash = Math.imul(hash ^ char.charCodeAt(0), 16777619);
  return (hash >>> 0).toString(16).padStart(8, "0");
}
function parseBlock(block) {
  if (!object(block)) throw new DocumentError("INVALID_BLOCK", "A content block must be an object.");
  switch (block.type) {
    case "markdown": case "thinking":
      return {type: block.type, text: text(block.text, "Block text")};
    case "code":
      return {type: "code", text: text(block.text, "Code"), language: typeof block.language === "string" ? block.language.replace(/[^a-z0-9_+-]/gi, "").slice(0, 60) : ""};
    case "math":
      return {type: "math", text: text(block.text, "Math"), display: block.display === true};
    case "image": case "attachment": {
      const url = remoteUrl(block.url);
      if (!url) throw new DocumentError("INVALID_ASSET_URL", "An asset needs an HTTP(S) URL.");
      return block.type === "image" ? {type: "image", url, alt: String(block.alt || "Image")} :
        {type: "attachment", url, name: String(block.name || "Attachment"), mimeType: String(block.mimeType || "")};
    }
    case "sources":
      if (!Array.isArray(block.items)) throw new DocumentError("INVALID_SOURCES", "Source items must be an array.");
      return {type: "sources", items: block.items.map(item => {
        const url = remoteUrl(item?.url);
        if (!url) throw new DocumentError("INVALID_SOURCE_URL", "A citation needs an HTTP(S) URL.");
        return {title: String(item.title || url), url};
      })};
    default: throw new DocumentError("UNSUPPORTED_BLOCK", `Unsupported content block: ${String(block.type)}`);
  }
}
export function parseDocument(input) {
  if (!object(input) || input.format !== "isc4-chat-document" || input.schemaVersion !== 1) {
    throw new DocumentError("UNSUPPORTED_DOCUMENT", "Expected ISC4 document schema version 1.");
  }
  if (!Array.isArray(input.messages) || !input.messages.length || input.messages.length > 10000) {
    throw new DocumentError("INVALID_MESSAGES", "A document needs between 1 and 10,000 messages.");
  }
  const seen = new Set();
  const messages = input.messages.map((message, index) => {
    if (!object(message) || !roles.has(message.role) || !Array.isArray(message.blocks)) throw new DocumentError("INVALID_MESSAGE", `Invalid message ${index + 1}.`);
    const id = text(message.id, "Message ID");
    if (!id || seen.has(id)) throw new DocumentError("DUPLICATE_MESSAGE", "Message IDs must be nonempty and unique.");
    seen.add(id);
    return {id, role: message.role, model: String(message.model || ""), createdAt: String(message.createdAt || ""), blocks: message.blocks.map(parseBlock),
      ...(object(message.origin) ? {origin: clone(message.origin)} : {})};
  });
  const provider = text(input.provider, "Provider");
  if (!/^[a-z0-9][a-z0-9-]{0,60}$/.test(provider)) throw new DocumentError("INVALID_PROVIDER", "Invalid provider identifier.");
  const coverage = input.coverage;
  if (!object(coverage) || !["visible-only", "api-response", "imported"].includes(coverage.messages) || coverage.history !== "unknown") {
    throw new DocumentError("INVALID_COVERAGE", "Document coverage must state its capture scope without claiming account completeness.");
  }
  const id = text(input.id, "Document ID");
  if (!id || id.length > 4096) throw new DocumentError("INVALID_DOCUMENT_ID", "Invalid document ID.");
  return {format: "isc4-chat-document", schemaVersion: 1, id, provider,
    title: text(input.title, "Title") || "Untitled conversation", url: remoteUrl(input.url),
    capturedAt: String(input.capturedAt || new Date().toISOString()), coverage: {...coverage}, messages,
    ...(input.raw === undefined ? {} : {raw: clone(input.raw)}),
    ...(Array.isArray(input.origins) ? {origins: clone(input.origins)} : {})};
}
export function selectMessages(input, ids) {
  const doc = parseDocument(input), selected = new Set(ids);
  if (!selected.size || [...selected].some(id => !doc.messages.some(m => m.id === id))) {
    throw new DocumentError("INVALID_SELECTION", "Select existing message IDs; empty or unknown selections cannot be exported.");
  }
  const {raw, ...view} = doc;
  return {...view, messages: doc.messages.filter(message => selected.has(message.id))};
}
export function combineDocuments(inputs, title = "Collection") {
  if (!Array.isArray(inputs) || !inputs.length) throw new DocumentError("EMPTY_COLLECTION", "Choose documents to combine.");
  const docs = inputs.map(parseDocument), seen = new Set(), messages = [];
  for (const doc of docs) for (const message of doc.messages) {
    const origin = message.origin && typeof message.origin.provider === "string" && typeof message.origin.documentId === "string" && typeof message.origin.messageId === "string" ?
      message.origin : {documentId: doc.id, messageId: message.id, provider: doc.provider, title: doc.title, url: doc.url};
    const key = JSON.stringify([origin.provider, origin.documentId, origin.messageId]);
    if (seen.has(key)) continue;
    seen.add(key);
    messages.push({...message, id: `collection-${messages.length + 1}`, origin: clone(origin)});
  }
  return parseDocument({format: "isc4-chat-document", schemaVersion: 1,
    id: "collection:" + stableDocumentId(JSON.stringify([...seen])), provider: "collection", title,
    url: "", capturedAt: new Date().toISOString(), coverage: {messages: "imported", history: "unknown"},
    messages, origins: docs.map(doc => ({id: doc.id, provider: doc.provider, title: doc.title, url: doc.url})), raw: docs});
}
export function documentFromLegacy(record, provider = "m365") {
  const conversation = record.conversation;
  const id = String(conversation.conversationId);
  const used = new Set();
  const messages = conversation.messages.map((message, index) => {
    const role = roles.has(message.author) ? message.author : message.author === "bot" ? "assistant" : "unknown";
    const blocks = [];
    if (message.text) blocks.push({type: "markdown", text: String(message.text)});
    if (message.hiddenText && message.hiddenText !== message.text) blocks.push({type: "thinking", text: String(message.hiddenText)});
    const sources = new Map();
    for (const source of [...(message.sourceAttributions || []), ...(message.citations || []), ...(message.references || [])]) {
      const url = remoteUrl(source.url || source.seeMoreUrl || source.targetLink);
      if (url) sources.set(url, {title: String(source.title || source.name || source.displayName || url), url});
    }
    if (sources.size) blocks.push({type: "sources", items: [...sources.values()]});
    for (const image of message.images || []) {
      const url = remoteUrl(typeof image === "string" ? image : image.url || image.imageUrl);
      if (url) blocks.push({type: "image", url, alt: typeof image === "string" ? "Image" : image.alt || image.title || "Image"});
    }
    for (const file of message.attachments || []) {
      const url = remoteUrl(file.url || file.downloadUrl);
      if (url) blocks.push({type: "attachment", url, name: file.name || "Attachment", mimeType: file.mimeType || ""});
    }
    const original = String(message.messageId || `message-${index + 1}`);
    let messageId = original;
    while (used.has(messageId)) messageId += "-duplicate";
    used.add(messageId);
    return {id: messageId, role, model: String(message.model || ""), createdAt: String(message.createdAt || ""), blocks};
  });
  return parseDocument({format: "isc4-chat-document", schemaVersion: 1, id: `${provider}:${id}`, provider,
    title: conversation.chatName || "Imported conversation", url: provider === "m365" ? `https://m365.cloud.microsoft/chat/conversation/${encodeURIComponent(id)}` : "",
    capturedAt: record.provenance?.capturedAt || new Date().toISOString(), coverage: {messages: "imported", history: "unknown"}, messages, raw: record.raw});
}
export async function importDocuments(input, {filename = "Imported document.md"} = {}) {
  if (typeof input === "string" && input.length > 100 * 1024 * 1024) throw new DocumentError("IMPORT_TOO_LARGE", "Import exceeds 100 MiB.");
  let parsed = input;
  if (typeof input === "string") {
    try { parsed = JSON.parse(input); }
    catch {
      if (!/\.(md|markdown|txt)$/i.test(filename)) throw new DocumentError("INVALID_IMPORT", "Import a supported JSON archive or Markdown/text file.");
      return [parseDocument({format: "isc4-chat-document", schemaVersion: 1, id: "local:" + stableDocumentId(input), provider: "local",
        title: filename.replace(/\.[^.]+$/, ""), url: "", capturedAt: new Date().toISOString(), coverage: {messages: "imported", history: "unknown"},
        messages: [{id: "imported-1", role: "unknown", blocks: [{type: "markdown", text: input}]}]})];
    }
  }
  if (parsed?.format === "isc4-chat-document") return [parseDocument(parsed)];
  if (parsed?.format === "isc4-library" && parsed.schemaVersion === 1 && Array.isArray(parsed.documents)) return parsed.documents.map(parseDocument);
  if (Array.isArray(parsed) && parsed.length && parsed.every(doc => doc?.format === "isc4-chat-document")) return parsed.map(parseDocument);
  const legacy = await ArchiveCore.parseImport(parsed);
  return legacy.records.map(record => documentFromLegacy(record, legacy.format === "chatgpt" ? "chatgpt" : "m365"));
}
