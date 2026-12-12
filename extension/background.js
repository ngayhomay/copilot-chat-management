import { isM365ManagementUrl, matchProvider } from "../src/providers/registry.js";
import { capturePage } from "../src/providers/capture.js";
import { normalizeProviderResponse } from "../src/providers/api.js";
import { parseDocument } from "../src/document.js";
import { createNotionState } from "./notion-state.js";
import { createLibrary } from "./library.js";
import { readCaptureResult } from "./capture-result.js";
import { scanNotionSession } from "../src/notion-session.js";
import { diagnoseCapturePage } from "../src/providers/diagnostics.js";
import { loadChatGPTConversation } from "../src/providers/load-conversation.js";
import { probeM365SessionFrame, chooseM365ManagementTarget } from "./m365-session-target.js";

const library = createLibrary(chrome.storage.local);
const notion = createNotionState({local: chrome.storage.local, session: chrome.storage.session, fetch: globalThis.fetch.bind(globalThis)});
chrome.storage.local.setAccessLevel({accessLevel: "TRUSTED_CONTEXTS"});
chrome.storage.session.setAccessLevel({accessLevel: "TRUSTED_CONTEXTS"});
const trusted = sender => sender.id === chrome.runtime.id && typeof sender.url === "string" && sender.url.startsWith(chrome.runtime.getURL(""));

async function handle(message) {
  switch (message.type) {
    case "isc4.library.read": return {documents: await library.read()};
    case "isc4.library.save": return await library.save(message.documents);
    case "isc4.library.remove": return {documents: await library.remove(message.id)};
    case "isc4.library.reorder": return {documents: await library.reorder(message.ids)};
    case "isc4.capture.diagnose": {
      const tab = await chrome.tabs.get(message.tabId);
      const provider = matchProvider(tab.url || "");
      if (!provider) throw new Error("Choose a supported conversation tab first.");
      const results = await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "ISOLATED", func: diagnoseCapturePage});
      const diagnostics = results.find(item => item.frameId === 0)?.result;
      if (!diagnostics) throw new Error("The browser did not return structural diagnostics. Reload the tab and retry.");
      return {diagnostics: {...diagnostics, provider: provider.id, extensionVersion: chrome.runtime.getManifest().version}};
    }
    case "isc4.capture": case "isc4.capture.full": {
      const tab = await chrome.tabs.get(message.tabId);
      const provider = matchProvider(tab.url || "");
      if (!provider) {
        if (isM365ManagementUrl(tab.url || "")) throw new Error("This M365 page is a session/history shell. Choose M365 session / history tools, or open a visible Copilot conversation before capturing.");
        throw new Error("This page has no supported conversation adapter. Open a supported AI conversation.");
      }
      if (message.type === "isc4.capture.full" || provider.id === "chatgpt" && message.mode !== "visible") {
        if (provider.id !== "chatgpt") throw new Error("Full current-conversation loading is available for ChatGPT /c/ chats. M365 uses its separate history workflow; other adapters remain visible-only.");
        const results = await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "MAIN", func: loadChatGPTConversation, args: [tab.url]});
        const loaded = results.find(item => item.frameId === 0)?.result;
        if (!loaded || loaded.loadError) throw Object.assign(new Error(loaded?.loadError?.message || "No conversation response returned."), {code: loaded?.loadError?.code || "CONVERSATION_LOAD_NO_RESULT"});
        if ((await chrome.tabs.get(tab.id)).url !== loaded.pageUrl) throw new Error("The conversation tab changed before the response could be saved. Load again on the intended chat.");
        const document = normalizeProviderResponse(provider.id, loaded.raw, {url: loaded.pageUrl, conversationId: loaded.conversationId});
        if (!document) throw new Error("Conversation contains unsupported content or a broken branch chain. Use the provider export; a partial result was not saved as full.");
        document.coverage.conversation = "active-branch";
        const saved = await library.save([document]);
        return {document: saved.documents.find(item => item.id === saved.savedIds[0])};
      }
      const observed = message.mode === "visible" ? [] : await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "MAIN", func: () => ({
        pageUrl: location.href, snapshots: typeof window.__ISC4_API_SNAPSHOTS__ === "function" ? window.__ISC4_API_SNAPSHOTS__() : []
      })});
      const page = observed[0]?.result;
      let document = null;
      const visibleUrl = new URL(page?.pageUrl || tab.url);
      const routeId = visibleUrl.pathname.split("/").filter(Boolean).at(-1);
      for (const snapshot of [...(Array.isArray(page?.snapshots) ? page.snapshots : [])].reverse()) {
        // Route identity must be exact; a latest response from another open chat
        // or a query-only history endpoint is not a safe document match.
        const responseUrl = new URL(snapshot.url);
        if (!routeId || routeId.length < 8 || responseUrl.origin !== visibleUrl.origin || !responseUrl.pathname.split("/").includes(routeId)) continue;
        document = normalizeProviderResponse(provider.id, snapshot.raw, {url: visibleUrl.href, title: tab.title || "Conversation", conversationId: routeId});
        if (document) break;
      }
      if (!document) {
        const results = await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "ISOLATED", func: capturePage, args: [provider.id]});
        try { document = readCaptureResult(results, provider.id); }
        catch (error) {
          if (provider.id === "m365" && error.code === "CAPTURE_PAGE_UNREADABLE" && error.message.startsWith("No visible conversation messages")) {
            error.message = "No visible M365 conversation messages were found. Open a conversation before capturing, or choose M365 session / history tools to check the browser session and history.";
          }
          throw error;
        }
      }
      if (document.provider !== provider.id) throw new Error("Captured provider identity does not match the selected tab.");
      if (document.url !== tab.url || (await chrome.tabs.get(tab.id)).url !== tab.url) throw new Error("The conversation tab changed during capture. Capture again on the intended chat; no snapshot was saved.");
      const saved = await library.save([document]);
      return {document: saved.documents.find(item => item.id === saved.savedIds[0])};
    }
    case "isc4.m365.manage": {
      const tab = await chrome.tabs.get(message.tabId);
      if (!isM365ManagementUrl(tab.url || "")) throw new Error("Open the intended M365 Copilot tab first.");
      const frames = await chrome.scripting.executeScript({target: {tabId: tab.id, allFrames: true}, world: "MAIN", func: probeM365SessionFrame});
      const selected = chooseM365ManagementTarget(frames);
      await chrome.scripting.executeScript({target: {tabId: tab.id, ...selected.target}, world: "MAIN", files: ["m365-management.js"]});
      return {embedded: selected.embedded};
    }
    case "isc4.notion.configure": {
      return await notion.configure(message.token, message.parentPageId);
    }
    case "isc4.notion.status": return await notion.status();
    case "isc4.notion.destination": return await notion.lock(message.parentPageId, message.locked);
    case "isc4.notion.preflight": return await notion.preflight(message.parentPageId);
    case "isc4.notion.session.scan": {
      const tabs = await chrome.tabs.query({url: ["https://app.notion.com/*", "https://www.notion.so/*", "https://www.notion.com/*"]});
      const tab = tabs.find(item => item.active) || tabs[0];
      if (!tab?.id) throw new Error("Open Notion in this browser profile and sign in, then scan again.");
      const origin = new URL(tab.url).origin;
      if (!await chrome.permissions.contains({origins: [origin + "/*"]})) throw new Error("Grant access to the open Notion site before session discovery.");
      const results = await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "MAIN", func: scanNotionSession,
        args: [{spaceId: message.spaceId || "", query: message.query || ""}]});
      const scan = results.find(item => item.frameId === 0)?.result;
      if (!scan || scan.sessionError) throw new Error(scan?.sessionError?.message || "Notion did not return a destination scan result. Reload its tab and retry.");
      if (!message.query) await chrome.storage.local.set({"isc4.notion.destinations": scan});
      return {scan};
    }
    case "isc4.notion.session.cached": return {scan: (await chrome.storage.local.get("isc4.notion.destinations"))["isc4.notion.destinations"] || null};
    case "isc4.notion.disconnect": return await notion.disconnect();
    case "isc4.notion.read": case "isc4.notion.create": {
      return message.type === "isc4.notion.read" ? {page: await notion.read(message.pageId)} :
        {page: await notion.create({parentPageId: message.parentPageId, title: message.title, markdown: message.markdown, connectionId: message.connectionId})};
    }
    case "isc4.asset.fetch": {
      const url = new URL(message.url);
      if (!["https:", "http:"].includes(url.protocol) || url.username || url.password) throw new Error("Asset URL is not allowed.");
      if (!await chrome.permissions.contains({origins: [url.origin + "/*"]})) throw new Error(`Asset permission not granted for ${url.origin}.`);
      const response = await fetch(url.href, {credentials: "omit", redirect: "error", signal: AbortSignal.timeout(25000)});
      if (!response.ok) throw new Error(`Asset HTTP ${response.status}`);
      const size = Number(response.headers.get("content-length") || 0);
      if (size > 20 * 1024 * 1024) throw new Error("Asset exceeds 20 MiB.");
      const chunks = []; let length = 0;
      const reader = response.body.getReader();
      try {
        for (;;) {
          const {done, value} = await reader.read(); if (done) break;
          length += value.length;
          if (length > 20 * 1024 * 1024) { await reader.cancel(); throw new Error("Asset exceeds 20 MiB."); }
          chunks.push(value);
        }
      } finally { reader.releaseLock(); }
      const bytes = new Uint8Array(length); let offset = 0;
      for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.length; }
      return {bytes: [...bytes], contentType: response.headers.get("content-type") || "application/octet-stream"};
    }
    default: throw new Error("Unsupported ISC4 operation.");
  }
}
chrome.runtime.onMessage.addListener((message, sender, respond) => {
  if (!trusted(sender) || !message || typeof message.type !== "string" || !message.type.startsWith("isc4.")) return false;
  handle(message).then(data => respond({ok: true, ...data}), error => respond({ok: false, error: String(error.message || "Operation failed"), code: error.code || "OPERATION_FAILED", outcome: error.outcome || "failed"}));
  return true;
});
