import { isM365ManagementUrl, matchProvider } from "../src/providers/registry.js";

const status = document.getElementById("status");
async function activeTab() {
  const [tab] = await chrome.tabs.query({active: true, currentWindow: true});
  if (!tab?.id) throw new Error("Open a supported conversation tab first.");
  return tab;
}
document.getElementById("capture").addEventListener("click", async event => {
  event.target.disabled = true; status.textContent = "Capturing the current page…";
  try {
    const tab = await activeTab();
    if (isM365ManagementUrl(tab.url || "") && !matchProvider(tab.url || "")) {
      status.textContent = "This M365 page is a session/history shell. Choose M365 session / history tools, or open a visible Copilot conversation before capturing.";
      event.target.disabled = false;
      return;
    }
    const result = await chrome.runtime.sendMessage({type: "isc4.capture", tabId: tab.id});
    if (!result.ok) throw new Error(result.error);
    await chrome.tabs.create({url: chrome.runtime.getURL("workspace.html") + "#" + encodeURIComponent(result.document.id)});
    window.close();
  } catch (error) { status.textContent = error.message; event.target.disabled = false; }
});
document.getElementById("manage-m365").addEventListener("click", async event => {
  const button = event.currentTarget;
  button.disabled = true;
  status.textContent = "Opening M365 session / history tools…";
  try {
    const tab = await activeTab();
    if (!isM365ManagementUrl(tab.url || "")) throw new Error("Open the intended M365 Copilot tab first.");
    const result = await chrome.runtime.sendMessage({type: "isc4.m365.manage", tabId: tab.id});
    if (!result.ok) throw new Error(result.error);
    await chrome.tabs.update(tab.id, {active: true});
    window.close();
  } catch (error) { status.textContent = error.message; button.disabled = false; }
});
document.getElementById("workspace").addEventListener("click", () => chrome.tabs.create({url: chrome.runtime.getURL("workspace.html")}));
document.getElementById("sidepanel").addEventListener("click", async () => {
  try { const tab = await activeTab(); await chrome.sidePanel.open({tabId: tab.id}); window.close(); }
  catch (error) { status.textContent = error.message; }
});
activeTab().then(tab => {
  const supported = isM365ManagementUrl(tab.url || "");
  document.getElementById("manage-m365").hidden = !supported;
  if (supported) status.textContent = "Use M365 session / history tools to check the browser session. Capture current tab saves visible conversation messages.";
}).catch(error => { status.textContent = error.message; });
