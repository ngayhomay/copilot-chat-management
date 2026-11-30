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
    const result = await chrome.runtime.sendMessage({type: "isc4.capture", tabId: tab.id});
    if (!result.ok) throw new Error(result.error);
    await chrome.tabs.create({url: chrome.runtime.getURL("workspace.html") + "#" + encodeURIComponent(result.document.id)});
    window.close();
  } catch (error) { status.textContent = error.message; event.target.disabled = false; }
});
document.getElementById("workspace").addEventListener("click", () => chrome.tabs.create({url: chrome.runtime.getURL("workspace.html")}));
document.getElementById("sidepanel").addEventListener("click", async () => {
  try { const tab = await activeTab(); await chrome.sidePanel.open({tabId: tab.id}); window.close(); }
  catch (error) { status.textContent = error.message; }
});
