import { matchProvider } from "../src/providers/registry.js";
import { unwrapRpcResult } from "./rpc.js";

const status = document.getElementById("status");
const capture = document.getElementById("capture");
const sidePanel = document.getElementById("sidepanel");

function onClick(button, action) {
  button.addEventListener("click", async () => {
    button.disabled = true;
    status.textContent = "";
    try {
      await action();
      window.close();
    } catch (error) {
      status.textContent = error.message || "Could not open the workspace. Try again.";
      button.disabled = false;
    }
  });
}

function openWorkspace(suffix) {
  return chrome.tabs.create({url: chrome.runtime.getURL("workspace.html") + suffix});
}

// The workspace is available from any tab, including browser and extension pages.
for (const button of document.querySelectorAll("[data-section]")) {
  onClick(button, () => openWorkspace("?section=" + button.dataset.section));
}

chrome.tabs.query({active: true, currentWindow: true}).then(([tab]) => {
  if (!tab?.id) return;
  if (chrome.sidePanel?.open) {
    sidePanel.hidden = false;
    onClick(sidePanel, () => chrome.sidePanel.open({tabId: tab.id}));
  }
  if (!matchProvider(tab.url || "")) return;
  capture.hidden = false;
  onClick(capture, async () => {
    status.textContent = "Saving visible messages…";
    const result = unwrapRpcResult(await chrome.runtime.sendMessage({
      type: "isc4.capture", mode: "visible", tabId: tab.id,
    }));
    await openWorkspace("#" + encodeURIComponent(result.document.id));
  });
}).catch(() => {
  status.textContent = "To save a chat, choose its tab under More tools.";
});
