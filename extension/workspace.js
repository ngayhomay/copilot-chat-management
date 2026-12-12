import { importDocuments, parseDocument, selectMessages, combineDocuments, stableDocumentId } from "../src/document.js";
import { isM365ManagementUrl, matchProvider } from "../src/providers/registry.js";
import { toMarkdown, blockMarkdown } from "../src/export/markdown.js";
import { renderDocument, markdownToHtml } from "../src/export/html.js";
import { exportDocx, exportPng, exportAssetZip, exportLimitations } from "../src/export/files.js";
import { importHtml } from "./html-import.js";
import { unwrapRpcResult, notionCreateError, notionConnectionError } from "./rpc.js";
import { parseNotionPageId } from "../src/notion.js";

const $ = id => document.getElementById(id);
let documents = [], activeId = "", selected = new Set(), collection = new Set(), pendingNotion = null;
let notionScanGeneration = 0;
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
function renderLibrary() {
  const query = $("search").value.trim().toLowerCase();
  $("documents").replaceChildren();
  $("library-count").textContent = String(documents.length);
  $("empty-library").hidden = documents.length > 0;
  for (const doc of documents.filter(doc => `${doc.title} ${doc.provider}`.toLowerCase().includes(query))) {
    const row = element("li", undefined, doc.id === activeId ? "active" : "");
    const check = document.createElement("input"); check.type = "checkbox"; check.checked = collection.has(doc.id);
    check.setAttribute("aria-label", "Include " + doc.title + " in collection");
    check.addEventListener("change", () => check.checked ? collection.add(doc.id) : collection.delete(doc.id));
    const open = element("button");
    open.append(element("strong", doc.title), element("small", `${doc.provider} · ${doc.messages.length} messages`));
    open.addEventListener("click", () => openDocument(doc.id));
    row.append(check, open); $("documents").append(row);
  }
}
function renderMessages() {
  const doc = active();
  $("empty-document").hidden = !!doc; $("document-view").hidden = !doc;
  if (!doc) return;
  $("document-title").textContent = doc.title;
  $("provider-label").textContent = doc.provider;
  $("source-meta").textContent = `${doc.url || "Local document"} · ${doc.coverage.messages} · account history unverified`;
  if (doc.coverage.conversation === "active-branch") $("source-meta").textContent += " · full response, active branch; other branches retained in library backup raw";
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
  for (const id of ["export", "preview", "copy", "notion-write"]) $(id).disabled = selected.size === 0;
  const tab = $("source-tab").selectedOptions[0];
  $("manage-m365").hidden = tab?.dataset.m365Management !== "true";
}
function openDocument(id) {
  activeId = id; selected = new Set(active()?.messages.map(message => message.id) || []);
  location.hash = encodeURIComponent(id); renderLibrary(); renderMessages();
}
async function reload(id = activeId) {
  documents = (await rpc("isc4.library.read")).documents.map(parseDocument);
  if (!documents.some(doc => doc.id === id)) id = documents[0]?.id || "";
  openDocument(id);
}
async function refreshTabs() {
  const previous = $("source-tab").value;
  const tabs = await chrome.tabs.query({});
  $("source-tab").replaceChildren(new Option("Choose a supported tab", ""));
  for (const tab of tabs) {
    const provider = matchProvider(tab.url || ""), m365Management = isM365ManagementUrl(tab.url || "");
    if (!tab.id || !provider && !m365Management) continue;
    const option = new Option(`${provider?.name || "Microsoft 365 Copilot"} · ${tab.title || tab.url}`, String(tab.id));
    option.dataset.provider = provider?.id || "";
    option.dataset.m365Management = String(m365Management);
    $("source-tab").append(option);
  }
  if ([...$("source-tab").options].some(option => option.value === previous)) $("source-tab").value = previous;
  else {
    const [activeTab] = await chrome.tabs.query({active: true, currentWindow: true});
    if (activeTab?.id) $("source-tab").value = String(activeTab.id);
  }
  updateCount();
}
async function tabPermission(tabId) {
  const tab = await chrome.tabs.get(tabId), url = new URL(tab.url);
  const origins = [url.origin + "/*"];
  if (!await chrome.permissions.contains({origins}) && !await chrome.permissions.request({origins})) throw new Error("Capture permission was not granted for this site.");
}
function action(id, run) {
  $(id).addEventListener("click", async event => {
    const button = event.currentTarget; button.disabled = true;
    try { await run(); } catch (error) { status(error.message, true); }
    finally { button.disabled = false; updateCount(); }
  });
}
action("capture", async () => {
  const tabId = Number($("source-tab").value);
  if (!tabId) throw new Error("Choose a supported conversation tab.");
  const tab = await chrome.tabs.get(tabId);
  if (isM365ManagementUrl(tab.url || "") && !matchProvider(tab.url || "")) {
    status("This M365 page is a session/history shell. Choose M365 history tools, or open a visible Copilot conversation before capturing.");
    return;
  }
  const mode = $("capture-mode").value;
  await tabPermission(tabId); status(mode === "visible" ? "Capturing visible content only…" : "Loading the current conversation…");
  const result = await rpc("isc4.capture", {tabId, mode}); await reload(result.document.id);
  status(result.document.coverage.conversation === "active-branch" ?
    `Loaded ${result.document.messages.length} messages from the current conversation's active branch. Other branches stay in library backup; selected exports omit raw.` :
    `Saved ${result.document.messages.length} messages. Scope: ${result.document.coverage.messages}; full conversation not verified.`);
});
action("capture-diagnostics", async () => {
  const tabId = Number($("source-tab").value);
  if (!tabId) throw new Error("Choose the conversation tab to diagnose.");
  const tab = await chrome.tabs.get(tabId);
  if (isM365ManagementUrl(tab.url || "") && !matchProvider(tab.url || "")) {
    status("Open a visible Copilot conversation to diagnose capture, or choose M365 history tools to check the browser session.");
    return;
  }
  await tabPermission(tabId);
  const {diagnostics} = await rpc("isc4.capture.diagnose", {tabId});
  download(new Blob([JSON.stringify(diagnostics, null, 2)], {type: "application/json"}), "ISC4-capture-diagnostics.json");
  status("Structural diagnostics downloaded. It contains selector counts only, not conversation text, URLs, tokens or cookies. Send this file with the capture error.");
});
action("manage-m365", async () => {
  const tabId = Number($("source-tab").value); if (!tabId) throw new Error("Choose the intended M365 tab first.");
  await tabPermission(tabId); const {embedded} = await rpc("isc4.m365.manage", {tabId}); await chrome.tabs.update(tabId, {active: true});
  status(embedded ? "M365 history tools opened inside the Copilot frame. Expand that frame if needed to use the tools." :
    "M365 history tools opened in the selected tab. Deletion requires its existing review/Accept workflow.");
});
action("refresh-tabs", refreshTabs);
$("source-tab").addEventListener("change", updateCount);
action("open-full", () => chrome.tabs.create({url: chrome.runtime.getURL("workspace.html")}));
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
  if (!confirm("Remove this local snapshot? Provider conversation history is not changed.")) return;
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
  if (state.destination && restoreDestination) {
    $("notion-parent").value = state.destination.parentPageId;
    notionDestinationLocked = state.destination.locked;
    $("notion-parent").readOnly = notionDestinationLocked;
    $("notion-destination").disabled = notionDestinationLocked;
    $("notion-lock").textContent = notionDestinationLocked ? "Unlock destination" : "Lock destination";
    $("notion-lock").setAttribute("aria-pressed", String(notionDestinationLocked));
  }
  $("notion-connection-status").textContent = state.connected ?
    `API connected: ${state.connection?.name || "Notion connection"}${state.connection?.workspaceName ? " · " + state.connection.workspaceName : ""}. Review send checks the current destination.` :
    "API disconnected. Paste a token and Connect & check. Browser discovery does not grant API access.";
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
action("notion-login", () => chrome.tabs.create({url: "https://www.notion.so/login"}));
function renderNotionScan(scan, cached = false) {
  if (!scan) return;
  if (scan.workspaces) {
    $("notion-space").replaceChildren(...scan.workspaces.map(space => new Option(space.title, space.id)));
    $("notion-space").value = scan.spaceId;
  }
  $("notion-destination").replaceChildren(new Option("Choose a destination", ""), ...scan.destinations.map(item =>
    new Option(`${item.type === "collection_view" ? "Database" : "Page"} · ${item.title}`, item.id)));
  $("notion-scan-status").textContent = `${cached ? "Cached metadata; refresh to verify the active account. " : ""}${scan.destinations.length} destinations · ${scan.scope}. This is not a full workspace crawl.`;
}
async function scanNotion(query = "") {
  const generation = ++notionScanGeneration;
  const origins = ["https://app.notion.com/*", "https://www.notion.so/*", "https://www.notion.com/*"];
  if (!await chrome.permissions.request({origins})) throw new Error("Notion site permission was not granted.");
  $("notion-scan-status").textContent = query ? "Searching signed-in Notion destinations…" : "Reading available/recent destinations from your open Notion session…";
  try {
    const {scan} = await rpc("isc4.notion.session.scan", {spaceId: $("notion-space").value, query});
    if (generation === notionScanGeneration) renderNotionScan(scan);
  } catch (error) {
    if (generation === notionScanGeneration) $("notion-scan-status").textContent = error.message;
    throw error;
  }
}
action("notion-scan", () => scanNotion());
action("notion-search", () => scanNotion($("notion-query").value.trim()));
$("notion-query").addEventListener("keydown", event => {
  if (event.key === "Enter") { event.preventDefault(); scanNotion($("notion-query").value.trim()).catch(error => status(error.message, true)); }
});
$("notion-space").addEventListener("change", () => scanNotion().catch(error => status(error.message, true)));
$("notion-destination").addEventListener("change", () => {
  if (notionDestinationLocked) return;
  $("notion-parent").value = $("notion-destination").value;
  $("notion-scan-status").textContent = "Destination selected. Browser-session visibility does not grant the integration API token access; ensure that connection is shared with this destination before sending.";
});
action("notion-disconnect", async () => { renderNotionConnection(await rpc("isc4.notion.disconnect")); status("Notion session token removed. Destination lock retained."); });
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
const storedTheme = (await chrome.storage.local.get("isc4.theme"))["isc4.theme"] || "system";
$("theme").value = storedTheme;
if (storedTheme !== "system") document.documentElement.dataset.theme = storedTheme;
await Promise.all([reload(decodeURIComponent(location.hash.slice(1))), refreshTabs()]).catch(error => status(error.message, true));
const cachedNotion = await rpc("isc4.notion.session.cached").catch(() => ({scan: null}));
renderNotionScan(cachedNotion.scan, true);
const initialNotion = await rpc("isc4.notion.status");
renderNotionConnection(initialNotion, true);
if (initialNotion.connected) await checkNotionDestination().catch(error => status(error.message, true));
