import { importDocuments, parseDocument, selectMessages, combineDocuments, stableDocumentId } from "../src/document.js";
import { mountM365Account } from "./m365-ui.js";
import { matchProvider } from "../src/providers/registry.js";
import { toMarkdown, blockMarkdown } from "../src/export/markdown.js";
import { renderDocument, markdownToHtml } from "../src/export/html.js";
import { exportDocx, exportPng, exportAssetZip, exportLimitations } from "../src/export/files.js";
import { importHtml } from "./html-import.js";
import { unwrapRpcResult, notionCreateError, notionConnectionError } from "./rpc.js";
import { parseNotionPageId } from "../src/notion.js";

const $ = id => document.getElementById(id);
let documents = [], activeId = "", selected = new Set(), collection = new Set(), pendingNotion = null;
const params = new URLSearchParams(location.search);
const groups = [...document.querySelectorAll(".group")];
const busy = new Set();
let notionDestinationLocked = false;
let notionStatusGeneration = 0;
const status = (message, error = false) => { $("status").textContent = message; $("status").classList.toggle("error", error); };
async function rpc(type, data = {}) {
  const result = await chrome.runtime.sendMessage({type, ...data});
  return unwrapRpcResult(result);
}
function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}
function options() {
  return {includeThinking: $("thinking").checked, includeMetadata: $("metadata").checked,
    theme: document.documentElement.dataset.theme === "dark" || (!document.documentElement.dataset.theme && matchMedia("(prefers-color-scheme:dark)").matches) ? "dark" : "light",
    pageSize: $("paper").value, orientation: $("orientation").value, margin: Number($("margin").value)};
}
const active = () => documents.find(doc => doc.id === activeId);
function selectedDocument() {
  const doc = active();
  if (!doc) throw new Error("Select a document first.");
  const chosen = selectMessages(doc, [...selected]);
  if (!$("thinking").checked) chosen.messages = chosen.messages.map(message => ({...message, blocks: message.blocks.filter(block => block.type !== "thinking")}));
  return chosen;
}
function filename(doc, suffix) {
  return (doc.title.replace(/[<>:"/\\|?*\x00-\x1f]/g, "").trim().slice(0, 100) || "ISC4-document") + suffix;
}
function download(blob, name) {
  const url = URL.createObjectURL(blob), link = element("a");
  link.href = url; link.download = name; link.click();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
function documentRow(doc, withCheckbox = false) {
  const row = element("li", undefined, doc.id === activeId ? "active" : "");
  if (withCheckbox) {
    const check = document.createElement("input"); check.type = "checkbox"; check.checked = collection.has(doc.id);
    check.setAttribute("aria-label", "Include " + doc.title + " in collection");
    check.addEventListener("change", () => check.checked ? collection.add(doc.id) : collection.delete(doc.id));
    row.append(check);
  }
  const open = element("button");
  if (doc.id === activeId) open.setAttribute("aria-current", "true");
  open.append(element("strong", doc.title), element("small", doc.provider + " · " + doc.messages.length + " messages"));
  open.addEventListener("click", () => {
    openDocument(doc.id);
    $("document-title").focus();
  });
  row.append(open);
  return row;
}
function renderLibrary() {
  const query = $("search").value.trim().toLowerCase();
  const matches = documents.filter(doc => (doc.title + " " + doc.provider).toLowerCase().includes(query));
  $("documents").replaceChildren(...matches.map(doc => documentRow(doc, true)));
  $("library-count").textContent = String(documents.length);
  $("empty-library").hidden = matches.length > 0;
  $("empty-library").textContent = documents.length ? "No chats match this search." : "Import an archive or save a conversation to get started.";
  $("backup-library").disabled = !documents.length;
  $("collection-tools").hidden = $("remove-tools").hidden = !documents.length;
  $("remove-label").textContent = active()?.title || "";
}
function renderHistory() {
  const query = $("m365-search").value.trim().toLowerCase();
  const saved = documents.filter(doc => doc.provider === "m365");
  const matches = saved.filter(doc => doc.title.toLowerCase().includes(query) || doc.messages.some(message =>
    message.blocks.some(block => block.type !== "thinking" && block.text?.toLowerCase().includes(query))));
  $("m365-count").textContent = String(saved.length);
  $("m365-empty").hidden = matches.length > 0;
  $("m365-empty").textContent = saved.length ? "No saved chats match this search." : "No saved chats yet. Capture a visible chat or import a backup.";
  $("m365-documents").replaceChildren(...matches.map(doc => documentRow(doc)));
}
function renderMessages() {
  const doc = active();
  $("empty-document").hidden = !!doc; $("document-view").hidden = !doc;
  if (!doc) { $("messages").replaceChildren(); updateCount(); return; }
  $("document-title").textContent = doc.title;
  $("provider-label").textContent = doc.provider;
  const coverage = {"visible-only": "Visible messages", imported: "Imported file", "api-response": "API response"};
  $("source-meta").textContent = [coverage[doc.coverage.messages], doc.url && new URL(doc.url).hostname].filter(Boolean).join(" · ");
  $("thinking").parentElement.hidden = !doc.messages.some(message => message.blocks.some(block => block.type === "thinking"));
  $("messages").replaceChildren();
  for (const message of doc.messages) {
    const row = element("article", undefined, "message");
    const check = document.createElement("input"); check.type = "checkbox"; check.checked = selected.has(message.id);
    check.setAttribute("aria-label", `Select ${message.role} message ${message.id}`);
    check.addEventListener("change", () => { check.checked ? selected.add(message.id) : selected.delete(message.id); updateCount(); });
    const content = element("div", undefined, "message-content"), heading = element("div", undefined, "message-heading");
    heading.append(element("strong", message.role), element("span", [message.model, message.createdAt].filter(Boolean).join(" · "), "muted"));
    const readable = element("div", undefined, "readable-content");
    // Only the escaped/allowlisted Markdown renderer may produce HTML here.
    readable.innerHTML = markdownToHtml(message.blocks.filter(block => block.type !== "thinking" || $("thinking").checked).map(block =>
      block.type === "image" ? `[Image: ${String(block.alt || "image").replace(/[\[\]]/g, "")}](${block.url})` : blockMarkdown(block)).join("\n\n"));
    content.append(heading, readable);
    row.append(check, content); $("messages").append(row);
  }
  updateCount();
}
function updateCount() {
  const total = active()?.messages.length || 0;
  $("message-count").textContent = `${selected.size}/${total} selected`;
  $("all-messages").checked = total > 0 && selected.size === total;
  $("all-messages").indeterminate = selected.size > 0 && selected.size < total;
  $("export-tools").hidden = !total;
  $("notion-write").hidden = !total;
  for (const description of document.querySelectorAll(".selection")) {
    description.textContent = total ? active().title + " · " + $("message-count").textContent : "Choose a chat in Library & Backup first.";
  }
  for (const id of ["export", "preview", "copy", "notion-write"]) $(id).disabled = selected.size === 0 || busy.has(id);
  for (const id of ["capture", "capture-diagnostics"]) $(id).disabled = !$("source-tab").value || busy.has(id);
  $("capture-hint").textContent = $("source-tab").value ? "Only messages displayed in this tab will be saved." :
    "Open a conversation in a supported chat tab, then refresh this list.";
}
function openDocument(id) {
  activeId = id;
  selected = new Set(active()?.messages.map(message => message.id) || []);
  const url = new URL(location.href);
  url.hash = encodeURIComponent(id);
  history.replaceState(null, "", url);
  renderLibrary(); renderHistory(); renderMessages();
}
async function reload(id) {
  const next = (await rpc("isc4.library.read")).documents.map(parseDocument);
  id ??= activeId;
  const preserveSelection = !!id && id === activeId && next.some(doc => doc.id === id);
  documents = next;
  if (preserveSelection) {
    renderLibrary(); renderHistory(); updateCount();
  } else {
    const fallback = $("section-m365").open ? documents.find(doc => doc.provider === "m365") : documents[0];
    openDocument(documents.some(doc => doc.id === id) ? id : fallback?.id || "");
  }
}
async function refreshTabs(m365Only = false) {
  const select = $("source-tab");
  const previous = select.value || params.get("tabId");
  const options = [];
  for (const tab of await chrome.tabs.query({})) {
    const provider = matchProvider(tab.url || "");
    if (!tab.id || !provider) continue;
    const option = new Option(provider.name + " · " + (tab.title || new URL(tab.url).hostname), String(tab.id));
    option.dataset.provider = provider.id;
    option.dataset.origin = new URL(tab.url).origin;
    if (tab.active) options.unshift(option); else options.push(option);
  }
  select.replaceChildren(new Option("Choose a conversation tab", ""), ...options);
  const candidates = m365Only ? options.filter(option => option.dataset.provider === "m365") : options;
  select.value = (candidates.find(option => option.value === previous) || candidates[0])?.value || "";
  updateCount();
  if (m365Only && !select.value) status("Open a conversation in Copilot, then refresh this list.");
  else status("");
}
async function tabPermission() {
  const option = $("source-tab").selectedOptions[0];
  const tabId = Number(option?.value);
  if (!tabId) throw new Error("Choose a supported conversation tab.");
  const origins = [option.dataset.origin + "/*"];
  if (!await chrome.permissions.request({origins})) throw new Error("Capture permission was not granted for this site.");
  const tab = await chrome.tabs.get(tabId);
  if (matchProvider(tab.url || "")?.id !== option.dataset.provider || new URL(tab.url).origin !== option.dataset.origin) {
    throw new Error("That tab changed. Refresh the list and choose a conversation again.");
  }
  return tabId;
}
function action(id, run) {
  $(id).addEventListener("click", async event => {
    const button = event.currentTarget;
    busy.add(id); button.disabled = true;
    try { await run(); } catch (error) { status(error.message, true); }
    finally { busy.delete(id); button.disabled = false; updateCount(); }
  });
}
action("capture", async () => {
  const tabId = await tabPermission();
  status("Saving visible messages…");
  const result = await rpc("isc4.capture", {tabId, mode: "visible"});
  await reload(result.document.id);
  status("Saved " + result.document.messages.length + " visible messages to the library.");
  $("document-title").focus();
});
action("capture-diagnostics", async () => {
  const tabId = await tabPermission();
  const {diagnostics} = await rpc("isc4.capture.diagnose", {tabId});
  download(new Blob([JSON.stringify(diagnostics, null, 2)], {type: "application/json"}), "ISC4-capture-diagnostics.json");
  status("Capture diagnostics downloaded.");
});
function showGroup(section) {
  const group = groups.find(item => item.id === "section-" + section);
  if (!group) return;
  group.open = true;
  group.querySelector("summary").focus();
}
for (const group of groups) group.addEventListener("toggle", () => {
  if (!group.open) return;
  for (const other of groups) if (other !== group) other.open = false;
  if (!activeId && group.id === "section-library" && documents.length) openDocument(documents[0].id);
  const url = new URL(location.href);
  url.searchParams.set("section", group.id.slice("section-".length));
  history.replaceState(null, "", url);
});
action("m365-capture", async () => {
  showGroup("capture");
  await refreshTabs(true);
  $("source-tab").focus();
});
action("m365-load", async () => {
  await reload();
  status("Saved M365 history reloaded from this library.");
});
$("m365-search").addEventListener("input", renderHistory);
$("show-export").addEventListener("click", () => { showGroup("export"); $("format").focus(); });
action("refresh-tabs", () => refreshTabs());
$("source-tab").addEventListener("change", updateCount);
action("open-full", () => chrome.tabs.create({url: location.href}));
$("search").addEventListener("input", renderLibrary);
$("all-messages").addEventListener("change", () => { selected = new Set($("all-messages").checked ? active().messages.map(m => m.id) : []); renderMessages(); });
$("thinking").addEventListener("change", renderMessages);
$("import").addEventListener("click", () => $("import-files").click());
$("import-files").addEventListener("change", async () => {
  try {
    const imported = [];
    for (const file of $("import-files").files) {
      if (file.size > 100 * 1024 * 1024) throw new Error("File exceeds 100 MiB.");
      const text = await file.text();
      imported.push(...(/\.html?$/i.test(file.name) ? [importHtml(text, file.name)] : await importDocuments(text, {filename: file.name})));
    }
    const saved = await rpc("isc4.library.save", {documents: imported}); await reload(saved.savedIds[0]); status(`Imported ${imported.length} documents.`);
  } catch (error) { status(error.message, true); }
  finally { $("import-files").value = ""; }
});
action("backup-library", () => {
  download(new Blob([JSON.stringify({format: "isc4-library", schemaVersion: 1, documents}, null, 2)], {type: "application/json"}), "ISC4-library.json");
  status("Library backup prepared. Keep it private; it contains conversation data.");
});
action("combine", async () => {
  const inputs = documents.filter(doc => collection.has(doc.id));
  if (!inputs.length) throw new Error("Check documents in the library to combine them.");
  const combined = combineDocuments(inputs, "Collection · " + inputs.map(doc => doc.title).join(" + ").slice(0, 100));
  const saved = await rpc("isc4.library.save", {documents: [combined]}); await reload(saved.savedIds[0]); status("Created an ordered collection; origin IDs are retained.");
});
for (const [id, delta] of [["move-up", -1], ["move-down", 1]]) action(id, async () => {
  const index = documents.findIndex(doc => doc.id === activeId), target = index + delta;
  if (index < 0 || target < 0 || target >= documents.length) return;
  const ordered = [...documents]; [ordered[index], ordered[target]] = [ordered[target], ordered[index]];
  await rpc("isc4.library.reorder", {ids: ordered.map(doc => doc.id)}); await reload();
});
action("remove-document", async () => {
  if (!active() || !confirm(`Remove “${active().title}” from this library? The original chat will stay on the provider's website.`)) return;
  await rpc("isc4.library.remove", {id: activeId}); collection.delete(activeId); await reload(); status("Local snapshot removed.");
});
function preview(doc, notion = null) {
  pendingNotion = notion;
  $("preview-title").textContent = notion ? "Review send to Notion" : "Readable document preview";
  $("preview-frame").srcdoc = renderDocument(doc, options());
  $("notion-confirm").hidden = !notion; $("print").hidden = !!notion;
  $("preview-warning").textContent = notion ? `Creates a new page under ${notion.parentPageId}. ${doc.messages.length} selected messages will leave this browser for Notion.` : "Preview is local. Print uses your browser’s Save as PDF destination.";
  $("preview-dialog").showModal();
}
action("preview", () => preview(selectedDocument()));
$("preview-close").addEventListener("click", () => { $("preview-dialog").close(); pendingNotion = null; });
action("print", () => $("preview-frame").contentWindow.print());
action("copy", async () => { await navigator.clipboard.writeText(toMarkdown(selectedDocument(), options())); status("Readable Markdown copied."); });
action("export", async () => {
  const doc = selectedDocument(), settings = options(), format = $("format").value;
  switch (format) {
    case "markdown": download(new Blob([toMarkdown(doc, settings)], {type: "text/markdown;charset=utf-8"}), filename(doc, ".md")); break;
    case "html": download(new Blob([renderDocument(doc, settings)], {type: "text/html;charset=utf-8"}), filename(doc, ".html")); break;
    case "pdf": preview(doc); return;
    case "json": download(new Blob([JSON.stringify(doc, null, 2)], {type: "application/json"}), filename(doc, ".isc4.json")); break;
    case "text": download(new Blob([doc.messages.map(m => `${m.role.toUpperCase()}\n${m.blocks.filter(b => b.type !== "thinking" || settings.includeThinking).map(b => b.text || b.url || b.items?.map(i => i.url).join("\n") || "").join("\n\n")}`).join("\n\n---\n\n")], {type: "text/plain;charset=utf-8"}), filename(doc, ".txt")); break;
    case "docx": download(await exportDocx(doc, settings), filename(doc, ".docx")); break;
    case "png": download(await exportPng(doc, settings), filename(doc, ".png")); break;
    case "assets": {
      const imageUrls = doc.messages.flatMap(m => m.blocks.flatMap(block => block.type === "image" ? [block.url] :
        block.type === "markdown" || block.type === "thinking" && settings.includeThinking ? [...block.text.matchAll(/!\[[^\]]*\]\((https?:\/\/[^\s)]+)(?:\s+"[^"]*")?\)/g)].map(match => match[1]) : []));
      const origins = [...new Set(imageUrls.map(url => new URL(url).origin + "/*"))];
      if (origins.length && !await chrome.permissions.request({origins})) throw new Error("Asset download permission was not granted.");
      download(await exportAssetZip(doc, {...settings, fetchAsset: async url => {
        const result = await rpc("isc4.asset.fetch", {url}); return new Blob([new Uint8Array(result.bytes)], {type: result.contentType});
      }}), filename(doc, ".assets.zip")); break;
    }
    default: throw new Error("Unsupported export format.");
  }
  status(exportLimitations[format] ? `Export prepared. ${exportLimitations[format]}` : "Export prepared. No conversion service was used.");
});
action("notion-connect", async () => {
  const generation = ++notionStatusGeneration;
  const permission = {origins: ["https://api.notion.com/*"]};
  if (!await chrome.permissions.contains(permission) && !await chrome.permissions.request(permission)) throw new Error("Notion API permission was not granted.");
  try {
    const connected = await rpc("isc4.notion.configure", {token: $("notion-token").value, parentPageId: $("notion-parent").value.trim()});
    $("notion-token").value = "";
    if (generation !== notionStatusGeneration) return;
    renderNotionConnection(connected);
    const message = connected.destinationError ? notionConnectionError(connected.destinationError.code) || "Token verified, but destination could not be checked. Review send will check again." : "Connected. Destination is accessible; review the selected messages before sending.";
    $("notion-connection-status").textContent = message; status(message, !!connected.destinationError);
  } catch (error) {
    const message = notionConnectionError(error.code) || error.message;
    if (generation === notionStatusGeneration) $("notion-connection-status").textContent = message;
    throw new Error(message);
  }
});
function renderNotionConnection(state, restoreDestination = false) {
  $("notion-setup").hidden = !!state.connected;
  $("notion-disconnect").hidden = !state.connected;
  $("notion-write").classList.toggle("primary", !!state.connected);
  if (state.destination && restoreDestination) {
    $("notion-parent").value = state.destination.parentPageId;
    notionDestinationLocked = state.destination.locked;
    $("notion-parent").readOnly = notionDestinationLocked;
    $("notion-lock").textContent = notionDestinationLocked ? "Unlock destination" : "Lock destination";
    $("notion-lock").setAttribute("aria-pressed", String(notionDestinationLocked));
  }
  $("notion-connection-status").textContent = state.connected ?
    `API connected: ${state.connection?.name || "Notion connection"}${state.connection?.workspaceName ? " · " + state.connection.workspaceName : ""}. Review send checks the current destination.` :
    "API disconnected. Paste a Notion API token to connect.";
}
async function checkNotionDestination() {
  const generation = ++notionStatusGeneration;
  try {
    const checked = await rpc("isc4.notion.preflight", {parentPageId: $("notion-parent").value.trim()});
    if (generation === notionStatusGeneration) $("notion-connection-status").textContent = `API verified: ${checked.connection.name}. Destination is accessible; write permission is confirmed only by the send result.`;
    return checked;
  } catch (error) {
    const guidance = notionConnectionError(error.code) || error.message;
    if (generation === notionStatusGeneration) $("notion-connection-status").textContent = guidance;
    document.querySelector("details.notion").open = true;
    throw new Error(guidance);
  }
}
action("notion-lock", async () => {
  await rpc("isc4.notion.destination", {parentPageId: $("notion-parent").value.trim(), locked: !notionDestinationLocked});
  renderNotionConnection(await rpc("isc4.notion.status"), true);
  status(notionDestinationLocked ? "Destination locked locally. This does not connect or grant Notion access." : "Destination unlocked.");
});
action("notion-recheck", async () => {
  await checkNotionDestination(); status("Notion connection and destination access verified with read-only requests.");
});
action("notion-get-token", () => chrome.tabs.create({url: "https://www.notion.so/developers/tokens"}));
action("notion-open-parent", () => chrome.tabs.create({url: "https://www.notion.so/" + parseNotionPageId($("notion-parent").value).replaceAll("-", "")}));
$("notion-parent").addEventListener("input", () => {$("notion-connection-status").textContent = "Destination changed. Review & send will verify access before opening the preview.";});
action("notion-disconnect", async () => { renderNotionConnection(await rpc("isc4.notion.disconnect")); status("Notion disconnected. Destination lock retained."); });
action("notion-read", async () => {
  const {page} = await rpc("isc4.notion.read", {pageId: $("notion-source").value});
  const doc = parseDocument({format: "isc4-chat-document", schemaVersion: 1, id: "notion:" + (page.id || stableDocumentId(page.markdown)), provider: "notion",
    title: page.title || "Notion page", url: page.url || "https://www.notion.so/" + page.id, capturedAt: new Date().toISOString(), coverage: {messages: "api-response", history: "unknown"},
    messages: [{id: "page-content", role: "unknown", blocks: [{type: "markdown", text: page.markdown}]}], raw: page});
  const saved = await rpc("isc4.library.save", {documents: [doc]}); await reload(saved.savedIds[0]);
  status(page.incomplete ? "Imported partial Notion content; inspect raw metadata for unresolved blocks." : "Notion page imported. Workspace completeness is not implied.");
});
action("notion-write", async () => {
  const doc = selectedDocument(), parentPageId = $("notion-parent").value.trim();
  if (!parentPageId) throw new Error("Enter a destination parent page.");
  const checked = await checkNotionDestination();
  preview(doc, {parentPageId, title: doc.title, markdown: toMarkdown(doc, options()), connectionId: checked.connection.id});
});
action("notion-confirm", async () => {
  if (!pendingNotion) throw new Error("Review the destination and selected content first.");
  const request = pendingNotion; pendingNotion = null; $("notion-confirm").hidden = true;
  try {
    const {page} = await rpc("isc4.notion.create", request); $("preview-dialog").close(); status(`Notion created: ${page.url || page.id}. No automatic retry was sent.`);
  } catch (error) {
    const warning = error.outcome === "unknown" ? notionCreateError(error) : notionConnectionError(error.code) || notionCreateError(error);
    $("preview-warning").textContent = warning; status(warning, true);
  }
});
$("theme").addEventListener("change", async () => {
  const theme = $("theme").value;
  if (theme === "system") delete document.documentElement.dataset.theme; else document.documentElement.dataset.theme = theme;
  await chrome.storage.local.set({"isc4.theme": theme});
});
chrome.storage.onChanged.addListener((changes, area) => {
  if (area === "local" && changes["isc4.library.v1"]) reload().catch(error => status(error.message, true));
  if (area === "local" && changes["isc4.notion.destination"] || area === "session" && changes["isc4.notion.connection"]?.newValue === undefined && changes["isc4.notion.connection"]) {
    notionStatusGeneration++;
    rpc("isc4.notion.status").then(state => renderNotionConnection(state, area === "local")).catch(error => status(error.message, true));
  }
});
const initialSection = params.get("section") || (location.hash ? "library" : "m365");
const initialGroup = groups.find(group => group.id === "section-" + initialSection) || $("section-m365");
for (const group of groups) group.open = group === initialGroup;
let documentId = "";
try { documentId = decodeURIComponent(location.hash.slice(1)); } catch { /* Ignore an invalid bookmark. */ }
const storedTheme = (await chrome.storage.local.get("isc4.theme"))["isc4.theme"] || "system";
$("theme").value = storedTheme;
if (storedTheme !== "system") document.documentElement.dataset.theme = storedTheme;
await Promise.all([
  reload(documentId), refreshTabs(), mountM365Account($("m365-account"), rpc),
  rpc("isc4.notion.status").then(state => renderNotionConnection(state, true)),
]).catch(error => status(error.message, true));
