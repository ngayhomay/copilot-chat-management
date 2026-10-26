import { clone } from "./data.js";

export const ArchiveCore = (() => {
  "use strict";
  const FORMAT = "m365-copilot-backup";
  const VERSION = 1;
  const MAX_IMPORT_CHARS = 100 * 1024 * 1024;
  const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const object = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
  const nonempty = (...values) => values.find((v) => typeof v === "string" && v.trim())?.trim() || "";

  function stableStringify(value) {
    const seen = new Set();
    function serialize(v) {
      if (v === null || typeof v !== "object") return JSON.stringify(v);
      if (seen.has(v)) throw new Error("Circular data cannot be archived.");
      seen.add(v);
      const result = Array.isArray(v)
        ? `[${v.map((item) => serialize(item) ?? "null").join(",")}]`
        : `{${Object.keys(v).sort().filter((k) => v[k] !== undefined).map((k) => `${JSON.stringify(k)}:${serialize(v[k])}`).join(",")}}`;
      seen.delete(v);
      return result;
    }
    return serialize(value);
  }

  // Stable identifiers are labels, not security hashes. Archive integrity uses SHA-256.
  function stableId(value) {
    const text = typeof value === "string" ? value : stableStringify(value);
    let a = 2166136261, b = 2246822519;
    for (let i = 0; i < text.length; i++) {
      a = Math.imul(a ^ text.charCodeAt(i), 16777619);
      b = Math.imul(b ^ text.charCodeAt(i), 3266489917);
    }
    return (a >>> 0).toString(16).padStart(8, "0") + (b >>> 0).toString(16).padStart(8, "0");
  }

  function timestamp(value) {
    if (value == null || value === "") return null;
    const numeric = typeof value === "number" ? value : /^-?\d+(\.\d+)?$/.test(String(value)) ? Number(value) : null;
    const result = numeric !== null ? (Math.abs(numeric) < 1e11 ? numeric * 1000 : numeric) : Date.parse(value);
    return Number.isFinite(result) && Math.abs(result) <= 8640000000000000 ? result : null;
  }

  function roleOf(message) {
    const source = typeof message.author === "string" ? message.author : message.author?.role ?? message.role;
    const author = String(source || "unknown").toLowerCase();
    if (["user", "human"].includes(author)) return "user";
    if (["assistant", "bot", "copilot"].includes(author)) return "assistant";
    if (["tool", "plugin", "function"].includes(author)) return "tool";
    if (["system", "developer"].includes(author)) return "system";
    return "unknown";
  }

  function cardText(value, depth = 0) {
    if (depth > 30 || value == null) return "";
    if (Array.isArray(value)) return value.map((v) => cardText(v, depth + 1)).filter(Boolean).join("\n\n");
    if (!object(value)) return "";
    if (value.type === "TextRun") return typeof value.text === "string" ? value.text : "";
    if (value.type === "RichTextBlock" && Array.isArray(value.inlines)) {
      return value.inlines.map((v) => typeof v === "string" ? v : cardText(v, depth + 1)).join("");
    }
    if (value.type === "FactSet" && Array.isArray(value.facts)) {
      return value.facts.map((f) => `${f.title || ""}: ${f.value || ""}`).join("\n");
    }
    const parts = [];
    if (typeof value.text === "string") parts.push(value.text);
    for (const key of ["body", "items", "columns", "rows", "cells"]) {
      if (Array.isArray(value[key])) parts.push(cardText(value[key], depth + 1));
    }
    return parts.filter(Boolean).join("\n\n");
  }

  function contentText(message) {
    const cards = cardText(message.adaptiveCards ?? message.cards);
    if (cards) return cards;
    if (typeof message.text === "string" && message.text.length) return message.text;
    if (typeof message.content === "string") return message.content;
    if (Array.isArray(message.content?.parts)) {
      return message.content.parts.map((p) => typeof p === "string" ? p : typeof p?.text === "string" ? p.text : JSON.stringify(p, null, 2)).join("\n\n");
    }
    if (typeof message.content?.text === "string") return message.content.text;
    if (typeof message.body?.content === "string") return message.body.content;
    if (typeof message.hiddenText === "string") return message.hiddenText;
    return "";
  }

  function chatgptConversation(value) {
    if (!object(value?.mapping)) return null;
    const ids = Object.keys(value.mapping);
    if (!ids.length || !ids.every((id) => object(value.mapping[id]))) throw new Error("Invalid ChatGPT mapping.");
    const order = [], visited = new Set();
    const roots = ids.filter((id) => !value.mapping[id].parent || !own(value.mapping, value.mapping[id].parent));
    // Include every branch, and tolerate malformed cycles without losing nodes.
    function visit(start) {
      const stack = [start];
      while (stack.length) {
        const id = stack.pop();
        if (visited.has(id) || !own(value.mapping, id)) continue;
        visited.add(id);
        order.push(id);
        const children = Array.isArray(value.mapping[id].children) ? value.mapping[id].children : [];
        for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]);
      }
    }
    roots.forEach(visit);
    ids.forEach(visit);
    return {
      conversationId: value.conversation_id || value.id,
      chatName: value.title,
      createTimeUtc: timestamp(value.create_time),
      updateTimeUtc: timestamp(value.update_time),
      messages: order.filter((id) => value.mapping[id].message != null).map((id) => {
        const node = value.mapping[id], m = node.message;
        if (!object(m)) throw new Error("Invalid message in ChatGPT mapping.");
        return { ...m, messageId: m.id || id, author: m.author?.role || m.author || "unknown", createdAt: timestamp(m.create_time), text: contentText(m), importedMappingNode: { id, parent: node.parent ?? null, children: Array.isArray(node.children) ? node.children : [] } };
      }),
      importedFormat: "chatgpt",
    };
  }

  function unwrapConversation(raw) {
    const queue = [{ value: raw, depth: 0 }], seen = new Set();
    while (queue.length) {
      const { value, depth } = queue.shift();
      if (!object(value) || seen.has(value) || depth > 6) continue;
      seen.add(value);
      if (Array.isArray(value.messages) || Array.isArray(value.Messages)) return value;
      if (object(value.mapping)) return chatgptConversation(value);
      for (const key of ["conversation", "Conversation", "data", "Data", "result", "Result", "response", "Response", "item", "Item", "value"]) {
        if (object(value[key])) queue.push({ value: value[key], depth: depth + 1 });
        if (Array.isArray(value[key]) && value[key].length === 1) queue.push({ value: value[key][0], depth: depth + 1 });
      }
    }
    throw new Error("No supported conversation message array was found; a chat-list entry is not a conversation backup.");
  }

  function normalizeConversation(raw, hint = {}) {
    if (!object(raw)) throw new Error("A conversation must be a JSON object.");
    const source = unwrapConversation(raw);
    const conversationId = nonempty(source.conversationId, source.ConversationId, source.conversation_id, source.id, hint.conversationId, hint.id) || `local-${stableId(raw)}`;
    const inputMessages = source.messages ?? source.Messages;
    const used = new Set();
    const messages = inputMessages.map((sourceMessage, index) => {
      if (!object(sourceMessage)) throw new Error(`Conversation ${conversationId}: message ${index + 1} is not an object.`);
      const original = nonempty(sourceMessage.messageId, sourceMessage.MessageId, sourceMessage.id);
      let messageId = original || `msg-${stableId(`${conversationId}|${index}|${stableStringify(sourceMessage)}`)}`;
      const base = messageId;
      for (let n = 2; used.has(messageId); n++) messageId = `${base}-duplicate-${n}`;
      used.add(messageId);
      const role = roleOf(sourceMessage);
      const author = typeof sourceMessage.author === "string" ? sourceMessage.author : sourceMessage.author?.role || sourceMessage.role || "unknown";
      return {
        ...clone(sourceMessage),
        messageId,
        ...(original && original !== messageId ? { sourceMessageId: original } : {}),
        author,
        role,
        text: typeof sourceMessage.text === "string" ? sourceMessage.text : contentText(sourceMessage),
      };
    });
    let earliest = null, latest = null;
    for (const m of messages) {
      const t = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
      if (t !== null) { earliest = earliest === null ? t : Math.min(earliest, t); latest = latest === null ? t : Math.max(latest, t); }
    }
    return {
      ...clone(source),
      conversationId,
      chatName: nonempty(source.chatName, source.title, source.name, hint.chatName, hint.title) || "Untitled conversation",
      createTimeUtc: timestamp(source.createTimeUtc ?? source.createdAt ?? source.create_time ?? hint.createTimeUtc) ?? earliest,
      updateTimeUtc: timestamp(source.updateTimeUtc ?? source.updatedAt ?? source.update_time ?? hint.updateTimeUtc) ?? latest,
      messages,
    };
  }

  function createRecord(raw, hint = {}, options = {}) {
    const conversation = normalizeConversation(raw, hint);
    const coverage = ["complete", "partial", "unknown"].includes(options.messageCoverage) ? options.messageCoverage : "unknown";
    const source = ["api", "observed", "import", "cache"].includes(options.source) ? options.source : "import";
    return {
      conversation,
      raw: clone(raw),
      provenance: { source, capturedAt: new Date().toISOString() },
      completeness: {
        messages: coverage,
        attachments: "references-only",
        warnings: Array.isArray(options.warnings) ? options.warnings.filter((v) => typeof v === "string") : [],
      },
    };
  }

  function asConversation(value) {
    return object(value?.conversation) && Array.isArray(value.conversation.messages) ? value.conversation : normalizeConversation(value);
  }

  function safeFailure(error) {
    const text = typeof error === "string" ? error : error?.message || "Unknown export error";
    return text.replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]").replace(/eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g, "[redacted token]").slice(0, 2000);
  }

  async function sha256(value) {
    const subtle = globalThis.crypto?.subtle;
    if (!subtle || typeof TextEncoder === "undefined") return null;
    const digest = await subtle.digest("SHA-256", new TextEncoder().encode(stableStringify(value)));
    return Array.from(new Uint8Array(digest), (v) => v.toString(16).padStart(2, "0")).join("");
  }

  function copyRecord(value, source) {
    if (object(value?.raw) && object(value?.conversation)) {
      const record = createRecord(value.raw, value.conversation, {
        source: value.provenance?.source ?? source,
        messageCoverage: value.completeness?.messages,
        warnings: value.completeness?.warnings,
      });
      if (typeof value.provenance?.capturedAt === "string" && timestamp(value.provenance.capturedAt) !== null) record.provenance.capturedAt = value.provenance.capturedAt;
      return record;
    }
    return createRecord(value, {}, { source });
  }

  function sourceManifest(value) {
    if (!object(value) || typeof value.format !== "string") throw new Error("Invalid source archive manifest.");
    const strings = (values) => Array.isArray(values) ? values.filter((v) => typeof v === "string") : [];
    const coverage = (v) => ["complete", "partial", "unknown"].includes(v) ? v : "unknown";
    const count = (v) => Number.isSafeInteger(v) && v >= 0 ? v : 0;
    const manifest = {
      format: value.format,
      schemaVersion: Number.isSafeInteger(value.schemaVersion) ? value.schemaVersion : null,
      exportedAt: typeof value.exportedAt === "string" && timestamp(value.exportedAt) !== null ? value.exportedAt : null,
      exporter: {
        name: typeof value.exporter?.name === "string" ? value.exporter.name : "unknown",
        version: typeof value.exporter?.version === "string" ? value.exporter.version : "unknown",
      },
      scope: {
        requestedIds: Array.from(new Set(strings(value.scope?.requestedIds))),
        listComplete: value.scope?.listComplete === true ? true : value.scope?.listComplete === false ? false : null,
      },
      summary: Object.fromEntries(["requested", "succeeded", "failed", "records", "messages"].map((key) => [key, count(value.summary?.[key])])),
      completeness: {
        requestedConversations: coverage(value.completeness?.requestedConversations),
        accountHistory: coverage(value.completeness?.accountHistory),
        messages: coverage(value.completeness?.messages),
        attachments: value.completeness?.attachments === "references-only" ? "references-only" : "unknown",
        sourceArchives: coverage(value.completeness?.sourceArchives),
      },
      failures: (Array.isArray(value.failures) ? value.failures : []).map((f) => ({ conversationId: nonempty(f?.conversationId, f?.id) || "unknown", error: safeFailure(f?.error ?? f?.message) })),
      integrity: {
        algorithm: typeof value.integrity?.algorithm === "string" ? value.integrity.algorithm : null,
        ...(typeof value.integrity?.canonicalization === "string" ? { canonicalization: value.integrity.canonicalization } : {}),
        ...(typeof value.integrity?.digest === "string" ? { digest: value.integrity.digest } : {}),
        ...(typeof value.integrity?.status === "string" ? { status: value.integrity.status } : {}),
      },
    };
    if (typeof value.sourceName === "string") manifest.sourceName = value.sourceName;
    return manifest;
  }

  // Flatten lineage on every write so repeated re-exports do not grow tree depth.
  // Full raw response data belongs to records, while these whitelisted manifests
  // preserve prior failures, coverage claims and checksums without auth state.
  function flattenSourceArchives(values) {
    if (values == null) return [];
    if (!Array.isArray(values)) throw new Error("Source archive manifests must be an array.");
    const queue = values.map((value) => ({ value, depth: 0 }));
    const out = [], seen = new Set();
    for (let i = 0; i < queue.length; i++) {
      if (queue.length > 10000) throw new Error("Source archive lineage exceeds 10,000 manifests; keep the original files instead of discarding lineage.");
      const { value, depth } = queue[i];
      if (depth > 64) throw new Error("Source archive lineage is too deeply nested.");
      const manifest = sourceManifest(value);
      const signature = stableStringify(manifest);
      if (!seen.has(signature)) { seen.add(signature); out.push(manifest); }
      if (value.sourceArchives != null) {
        if (!Array.isArray(value.sourceArchives)) throw new Error("Invalid nested source archive manifests.");
        for (const child of value.sourceArchives) queue.push({ value: child, depth: depth + 1 });
      }
    }
    return out;
  }

  function sourceCoverage(manifests) {
    return manifests.some((manifest) => manifest.failures.length || Object.values(manifest.completeness).includes("partial")) ? "partial" : "unknown";
  }

  async function makeBackup(items, options = {}) {
    if (!Array.isArray(items)) throw new Error("Backup input must be an array.");
    const records = items.map((item) => copyRecord(item, options.source ?? "api"));
    const failures = (Array.isArray(options.failures) ? options.failures : []).map((f) => ({ conversationId: nonempty(f?.conversationId, f?.id) || "unknown", error: safeFailure(f?.error ?? f?.message) }));
    const sourceArchives = flattenSourceArchives(options.sourceArchives);
    const requestedIds = Array.from(new Set((Array.isArray(options.requestedIds) ? options.requestedIds : [...records.map((r) => r.conversation.conversationId), ...failures.map((f) => f.conversationId)]).filter((v) => typeof v === "string" && v)));
    if (!records.length && !requestedIds.length && !failures.length && !sourceArchives.length) throw new Error("No conversations or failed export attempts to back up.");
    const captured = new Set(records.map((r) => r.conversation.conversationId));
    for (const id of requestedIds) if (!captured.has(id) && !failures.some((f) => f.conversationId === id)) failures.push({ conversationId: id, error: "Conversation was not captured." });
    const backup = {
      format: FORMAT,
      schemaVersion: VERSION,
      exportedAt: new Date().toISOString(),
      exporter: { name: "M365 Copilot Exporter", version: String(options.exporterVersion || "2.1.0") },
      scope: { requestedIds, listComplete: options.listComplete === true ? true : options.listComplete === false ? false : null },
      summary: { requested: requestedIds.length, succeeded: captured.size, failed: failures.length, records: records.length, messages: records.reduce((n, r) => n + r.conversation.messages.length, 0) },
      completeness: {
        requestedConversations: failures.length || requestedIds.some((id) => !captured.has(id)) ? "partial" : !records.length && !requestedIds.length ? "unknown" : "complete",
        // A complete listing does not prove the user selected every listed chat,
        // and an internal API response does not prove tenant-wide retention coverage.
        accountHistory: options.listComplete === false || failures.length || sourceCoverage(sourceArchives) === "partial" ? "partial" : "unknown",
        messages: records.length && records.every((r) => r.completeness.messages === "complete") ? "complete" : records.some((r) => r.completeness.messages === "partial") ? "partial" : "unknown",
        attachments: "references-only",
        sourceArchives: sourceCoverage(sourceArchives),
      },
      records,
      failures,
      sourceArchives,
    };
    const digest = await sha256(backup);
    backup.integrity = digest ? { algorithm: "SHA-256", canonicalization: "sorted-keys-json-v1", digest } : { algorithm: null, status: "unavailable" };
    return backup;
  }

  function parseText(text) {
    if (text.length > MAX_IMPORT_CHARS) throw new Error("Import exceeds the 100 MiB text limit; split the archive into smaller files.");
    const clean = text.replace(/^\uFEFF/, "").trim();
    try { return { value: JSON.parse(clean), wrappedMarkdown: false }; } catch {}
    // 1.0.42 writes one raw JSON block in a .json.md file with these metadata labels.
    if (!/^- ExporterVersion:\s*.+$/m.test(clean) || !/^- ConversationId:\s*.+$/m.test(clean)) throw new Error("Not valid JSON or a legacy .json.md backup. Readable Markdown cannot restore the original data.");
    const blocks = [...clean.matchAll(/^(`{3,}|~{3,})[ \t]*json[ \t]*\r?\n([\s\S]*?)^\1[ \t]*$/gmi)];
    if (blocks.length !== 1) throw new Error("Expected exactly one raw JSON block in the legacy Markdown backup.");
    try { return { value: JSON.parse(blocks[0][2]), wrappedMarkdown: true }; } catch { throw new Error("The legacy Markdown backup contains invalid JSON."); }
  }

  function importItems(value) {
    if (Array.isArray(value)) return value;
    if (!object(value)) throw new Error("Unsupported import: expected a conversation or backup object.");
    if (Array.isArray(value.conversations)) return value.conversations;
    for (const key of ["data", "result", "value", "items"]) {
      if (Array.isArray(value[key])) return value[key];
    }
    return [value];
  }

  async function parseImport(input) {
    const parsed = typeof input === "string" ? parseText(input) : { value: clone(input), wrappedMarkdown: false };
    const value = parsed.value;
    const warnings = [];
    let records, format, sourceArchive, integrity = { status: "missing", algorithm: null };
    if (object(value) && value.format === FORMAT) {
      if (value.schemaVersion !== VERSION) throw new Error(`Unsupported backup schema version: ${value.schemaVersion}.`);
      if (!Array.isArray(value.records) || !Array.isArray(value.failures) || !object(value.scope)) throw new Error("Invalid backup structure.");
      if (value.integrity?.algorithm === "SHA-256") {
        if (value.integrity.canonicalization !== "sorted-keys-json-v1" || !/^[a-f0-9]{64}$/i.test(value.integrity.digest || "")) throw new Error("Unsupported or malformed archive integrity metadata.");
        const { integrity: ignored, ...payload } = value;
        const actual = await sha256(payload);
        if (actual && actual !== value.integrity.digest.toLowerCase()) throw new Error("Backup integrity check failed: the JSON was changed or corrupted. Keep the original file and obtain a clean copy.");
        integrity = { status: actual ? "verified" : "unavailable", algorithm: "SHA-256" };
      } else if (value.integrity?.algorithm != null) throw new Error("Unsupported archive integrity algorithm.");
      records = value.records.map((r, i) => {
        if (!object(r?.raw) || !object(r?.conversation)) throw new Error(`Invalid backup record ${i + 1}.`);
        return copyRecord(r, "import");
      });
      const priorSources = flattenSourceArchives(value.sourceArchives);
      if (!records.length && !value.failures.length && !priorSources.length) throw new Error("This backup contains neither conversations nor failed export attempts.");
      if (value.failures.length) warnings.push(`${value.failures.length} conversation export failure(s) are recorded in this backup.`);
      if (sourceCoverage(priorSources) === "partial") warnings.push("Source archive manifests contain prior failures or partial-coverage reports; they must be kept when re-exporting.");
      if (value.completeness?.accountHistory !== "complete") warnings.push("This backup does not establish that the entire account history was captured.");
      format = FORMAT;
      sourceArchive = { ...sourceManifest(value), sourceArchives: priorSources };
    } else {
      const items = importItems(value);
      if (!items.length) throw new Error("The file contains an empty array, not a usable conversation backup.");
      records = items.map((item, i) => {
        try { return createRecord(item, {}, { source: "import" }); }
        catch (error) { throw new Error(`Import item ${i + 1}: ${error.message}`); }
      });
      format = parsed.wrappedMarkdown ? "legacy-raw-markdown" : items.some((item) => object(item?.mapping)) ? "chatgpt" : "raw-json";
      if (format === "chatgpt") warnings.push("ChatGPT-format files are derivative exports; original Copilot metadata may already be absent. All mapping branches are retained in the raw import.");
      sourceArchive = {
        ...sourceManifest({
          format,
          scope: { requestedIds: records.map((r) => r.conversation.conversationId) },
          summary: { requested: records.length, succeeded: records.length, records: records.length, messages: records.reduce((n, r) => n + r.conversation.messages.length, 0) },
          integrity: { algorithm: null, status: "missing" },
        }),
        sourceArchives: [],
      };
    }
    if (integrity.status !== "verified") warnings.push(integrity.status === "unavailable" ? "SHA-256 verification is unavailable in this environment." : "This imported file has no verifiable archive checksum.");
    const duplicateIds = records.map((r) => r.conversation.conversationId).filter((id, i, ids) => ids.indexOf(id) !== i);
    if (duplicateIds.length) warnings.push("Duplicate conversation IDs were retained as separate records; do not silently overwrite different snapshots.");
    if (records.some((r) => r.completeness.messages !== "complete")) warnings.push("Message coverage is unverified; the archive retains the response that was captured.");
    return { records, conversations: records.map((r) => r.conversation), warnings, format, integrity, sourceArchive, failures: object(value) && Array.isArray(value.failures) ? clone(value.failures) : [], completeness: object(value) && object(value.completeness) ? clone(value.completeness) : { accountHistory: "unknown", messages: "unknown", attachments: "references-only" } };
  }

  function safeUrl(value) {
    if (typeof value !== "string") return "";
    try { const url = new URL(value); return ["http:", "https:"].includes(url.protocol) ? url.href.replace(/[<>]/g, (c) => c === "<" ? "%3C" : "%3E") : ""; } catch { return ""; }
  }

  const label = (value) => String(value ?? "").replace(/[\\[\]<>]/g, (c) => ({ "<": "&lt;", ">": "&gt;" }[c] || `\\${c}`)).replace(/[\r\n]+/g, " ");

  function citationsOf(message) {
    const out = [];
    if (object(message.references)) {
      for (const [key, ref] of Object.entries(message.references)) {
        if (!object(ref)) continue;
        let display = ref.displayData?.content;
        if (typeof display === "string") { try { display = JSON.parse(display); } catch { display = {}; } }
        out.push({ key, title: nonempty(display?.Title, display?.title, ref.title, ref.name) || key, url: nonempty(ref.targetLink, ref.url, ref.sourceUrl) });
      }
    }
    if (Array.isArray(message.sourceAttributions)) {
      message.sourceAttributions.forEach((s, i) => {
        if (!object(s)) return;
        out.push({ key: nonempty(s.searchResultId, s.id) || String(i + 1), title: nonempty(s.title, s.providerDisplayName, s.displayName, s.name) || `Source ${i + 1}`, url: nonempty(s.seeMoreUrl, s.url, s.sourceUrl, s.targetLink) });
      });
    }
    const seen = new Set();
    return out.filter((c) => { const key = `${c.key}\n${c.url}`; if (seen.has(key)) return false; seen.add(key); return true; });
  }

  function fenced(text, lang = "text") {
    const marker = "`".repeat((String(text).match(/`+/g) || []).reduce((n, run) => Math.max(n, run.length + 1), 3));
    return `${marker}${lang}\n${text}\n${marker}`;
  }

  function toMarkdown(input) {
    const c = asConversation(input);
    const lines = [`# ${label(c.chatName)}`, "", `- Conversation ID: ${label(c.conversationId)}`];
    if (c.createTimeUtc != null) lines.push(`- Created (UTC): ${new Date(c.createTimeUtc).toISOString()}`);
    if (c.updateTimeUtc != null) lines.push(`- Updated (UTC): ${new Date(c.updateTimeUtc).toISOString()}`);
    lines.push(`- Records: ${c.messages.length}`, "- This is a readable derivative. Keep the raw backup JSON for lossless recovery.", "");
    c.messages.forEach((m, index) => {
      const role = m.role || roleOf(m), name = { user: "You", assistant: "Copilot", tool: "Tool", system: "System", unknown: `Other (${m.author || "unknown"})` }[role] || role;
      lines.push("---", "", `## ${index + 1}. ${label(name)}${m.messageType ? ` · ${label(m.messageType)}` : ""}`, "", `Message ID: ${label(m.messageId)}`);
      const time = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
      if (time != null) lines.push(`Timestamp (UTC): ${new Date(time).toISOString()}`);
      let text = contentText(m);
      const citations = citationsOf(m);
      const citationLabels = new Map();
      citations.forEach((r, i) => { r.label = `m${index + 1}s${i + 1}`; if (!citationLabels.has(r.key)) citationLabels.set(r.key, r.label); });
      text = text.replace(/【([^】]+)】/g, (original, key) => citationLabels.has(key) ? `[^${citationLabels.get(key)}]` : original);
      lines.push("", text || "[No text in this message; structured data is preserved below.]", "");
      if (typeof m.hiddenText === "string" && m.hiddenText.trim() && m.hiddenText.trim() !== text.trim() && m.hiddenText.trim() !== String(m.text ?? "").trim()) lines.push("### Additional captured text", "", fenced(m.hiddenText), "");
      if (citations.length) {
        lines.push("### Sources", "");
        for (const citation of citations) {
          const url = safeUrl(citation.url), title = label(citation.title), key = citation.label;
          lines.push(`[^${key}]: ${url ? `[${title}](<${url}>)` : title}${!url && citation.url ? ` — ${label(citation.url)}` : ""}`);
        }
        lines.push("");
      }
      if (!contentText(m)) lines.push(fenced(JSON.stringify(m, null, 2), "json"), "");
      if (Array.isArray(m.attachments) && m.attachments.length) lines.push("### Attachment metadata (file bytes are not included)", "", fenced(JSON.stringify(m.attachments, null, 2), "json"), "");
    });
    return lines.join("\n") + "\n";
  }

  function toChatGPT(input) {
    const c = asConversation(input);
    const mapping = Object.create(null), used = new Set(c.messages.map((m) => m.messageId));
    let rootId = `root-${stableId(c.conversationId)}`;
    while (used.has(rootId)) rootId += "-root";
    mapping[rootId] = { id: rootId, message: null, parent: null, children: [] };
    let parent = rootId;
    for (const m of c.messages) {
      const role = m.role || roleOf(m), normalizedRole = role === "unknown" ? "assistant" : role;
      const time = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
      mapping[m.messageId] = {
        id: m.messageId,
        message: { id: m.messageId, author: { role: normalizedRole, name: null, metadata: {} }, create_time: time === null ? null : time / 1000, update_time: null, content: { content_type: "text", parts: [contentText(m)] }, status: "finished_successfully", end_turn: normalizedRole === "assistant" ? true : null, weight: 1, metadata: { copilot_source_author: m.author, copilot_message_type: m.messageType ?? null, copilot_source_message: clone(m) }, recipient: "all", channel: null },
        parent,
        children: [],
      };
      mapping[parent].children.push(m.messageId);
      parent = m.messageId;
    }
    return { title: c.chatName, create_time: c.createTimeUtc == null ? null : c.createTimeUtc / 1000, update_time: c.updateTimeUtc == null ? null : c.updateTimeUtc / 1000, mapping, current_node: parent, moderation_results: [], conversation_id: c.conversationId, id: c.conversationId, is_archived: false, plugin_ids: null, safe_urls: [], default_model_slug: null, metadata: { source: "m365-copilot", derivative: true, original_message_count: c.messages.length, note: "Portable mapping format; it is not an official Copilot or ChatGPT restore API." } };
  }

  function sanitizeFilename(value) {
    let text = String(value || "conversation").normalize("NFC").replace(/[<>:"/\\|?*\x00-\x1f\x7f]/g, "_").replace(/[. ]+$/g, "").trim();
    if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(text)) text = `_${text}`;
    return Array.from(text || "conversation").slice(0, 120).join("");
  }

  return Object.freeze({ normalizeConversation, createRecord, makeBackup, parseImport, toMarkdown, toChatGPT, sanitizeFilename, stableStringify });
})();
