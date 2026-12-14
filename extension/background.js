import { isM365ManagementUrl, matchProvider } from "../src/providers/registry.js";
import { capturePage } from "../src/providers/capture.js";
import { createNotionState } from "./notion-state.js";
import { createLibrary } from "./library.js";
import { readCaptureResult } from "./capture-result.js";
import { diagnoseCapturePage } from "../src/providers/diagnostics.js";
import { createM365Auth } from "./m365-auth.js";

const m365 = createM365Auth();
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
    case "isc4.capture": {
      const tab = await chrome.tabs.get(message.tabId);
      const provider = matchProvider(tab.url || "");
      if (!provider) {
        if (isM365ManagementUrl(tab.url || "")) throw new Error("Open the Copilot conversation you want to save. Account settings are available under M365 Copilot.");
        throw new Error("Choose a supported conversation tab first.");
      }
      const results = await chrome.scripting.executeScript({target: {tabId: tab.id}, world: "ISOLATED", func: capturePage, args: [provider.id]});
      const document = readCaptureResult(results, provider.id);
      if (document.url !== tab.url || (await chrome.tabs.get(tab.id)).url !== tab.url) throw new Error("The conversation tab changed during capture. Capture again on the intended chat; no snapshot was saved.");
      if (provider.id === "m365") {
        const source = new URL(document.url);
        document.url = source.origin + source.pathname;
      }
      const saved = await library.save([document]);
      return {document: saved.documents.find(item => item.id === saved.savedIds[0])};
    }
    case "isc4.m365.configure": case "isc4.m365.status": case "isc4.m365.signin":
    case "isc4.m365.check": case "isc4.m365.disconnect":
      return {status: await m365({type: message.type.slice("isc4.".length), clientId: message.clientId})};
    case "isc4.notion.configure": {
      return await notion.configure(message.token, message.parentPageId);
    }
    case "isc4.notion.status": return await notion.status();
    case "isc4.notion.destination": return await notion.lock(message.parentPageId, message.locked);
    case "isc4.notion.preflight": return await notion.preflight(message.parentPageId);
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
