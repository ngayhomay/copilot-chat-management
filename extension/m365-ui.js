export function mountM365Account(root, rpc) {
  root.innerHTML = `
    <details id="m365-session" open>
      <summary>Account &amp; Session</summary>
      <div class="account-content">
        <p id="m365-status" role="status">Reading connection status…</p>
        <p id="m365-hint" class="muted"></p>
        <button id="m365-action" type="button" class="primary" disabled>Checking…</button>
        <details id="m365-settings" hidden>
          <summary>Advanced settings</summary>
          <form id="m365-config">
            <p class="muted">In <a href="https://entra.microsoft.com/" target="_blank" rel="noreferrer">Microsoft Entra</a>,
              register a multitenant work or school app. Add this exact redirect under
              <strong>Single-page application</strong> and enable delegated Microsoft Graph <strong>User.Read</strong>.</p>
            <label for="m365-redirect">Redirect URI</label>
            <input id="m365-redirect" readonly spellcheck="false">
            <button type="button" id="m365-copy-redirect">Copy redirect URI</button>
            <span id="m365-copy-result" role="status" class="muted"></span>
            <label for="m365-client-id">Application (client) ID</label>
            <input id="m365-client-id" autocomplete="off" spellcheck="false" required aria-describedby="m365-client-help">
            <p id="m365-client-help" class="muted">Paste the public ID from the app overview. No secret is needed.</p>
            <button type="submit" id="m365-save">Save settings</button>
            <button type="button" id="m365-disconnect" hidden>Disconnect</button>
          </form>
        </details>
        <p id="m365-error" role="alert"></p>
      </div>
    </details>`;

  const get = id => root.querySelector("#m365-" + id);
  const action = get("action"), settings = get("settings"), client = get("client-id");
  const redirect = get("redirect"), disconnect = get("disconnect"), save = get("save");
  const status = get("status"), hint = get("hint"), error = get("error");
  let account, busy = false, expiryTimer;

  function render(verified = false) {
    clearTimeout(expiryTimer);
    settings.hidden = !account || (!account.clientId && !settings.open);
    disconnect.hidden = !account?.connected;
    if (!account) {
      status.textContent = "Connection status unavailable";
      hint.textContent = "";
      action.textContent = "Retry";
    } else if (!account.clientId) {
      status.textContent = "Microsoft sign-in needs setup";
      hint.textContent = "You can capture and search saved chats without signing in.";
      action.textContent = "Set up Microsoft";
    } else if (!account.connected) {
      status.textContent = "Not connected";
      hint.textContent = "Use a work or school account to verify your Microsoft profile.";
      action.textContent = "Sign in with Microsoft";
    } else {
      status.textContent = "Connected" + (account.displayName ? " · " + account.displayName : "");
      action.textContent = "Check connection";
      const expiry = new Date(account.expiresAt);
      hint.textContent = (verified ? "Profile verified. " : "") + "Session expires at " +
        expiry.toLocaleTimeString([], {hour: "2-digit", minute: "2-digit"}) + ".";
      expiryTimer = setTimeout(() => request("status"), Math.max(1000, expiry.getTime() - Date.now()));
    }
    status.classList.toggle("connected", !!account?.connected);
    action.hidden = settings.open && !!account && !account.clientId;
    save.classList.toggle("primary", !account?.clientId);
  }

  async function request(command, fields) {
    if (busy) return;
    busy = true;
    error.textContent = "";
    for (const control of [action, client, save, disconnect]) control.disabled = true;
    if (command === "signin") action.textContent = "Waiting for Microsoft…";
    if (command === "check") action.textContent = "Checking…";
    const changed = settings.open && client.value !== (account?.clientId || "");
    try {
      account = (await rpc("isc4.m365." + command, fields)).status;
      redirect.value = account.redirectUri;
      if (!changed || command === "configure") client.value = account.clientId || "";
      if (command === "configure" || command === "disconnect") settings.open = false;
    } catch (failure) {
      // A rejected profile check clears the session. Offer sign-in directly.
      if (command === "status") account = null;
      if (command === "check" || command === "signin") {
        try { account = (await rpc("isc4.m365.status")).status; }
        catch { account = null; }
      }
      error.textContent = failure.message || "Could not check your Microsoft profile.";
    } finally {
      busy = false;
      for (const control of [action, client, save, disconnect]) control.disabled = false;
      render(!error.textContent && (command === "check" || command === "signin"));
      if (command !== "status" && !error.textContent) action.focus();
    }
  }

  action.addEventListener("click", () => {
    if (!account) return request("status");
    if (!account.clientId) {
      settings.hidden = false;
      settings.open = true;
      redirect.focus();
      return;
    }
    return request(account.connected ? "check" : "signin");
  });
  settings.addEventListener("toggle", () => {
    action.hidden = settings.open && !!account && !account.clientId;
    settings.hidden = !account || (!account.clientId && !settings.open);
    get("copy-result").textContent = "";
    if (!settings.open) client.value = account?.clientId || "";
  });
  get("config").addEventListener("submit", event => {
    event.preventDefault();
    request("configure", {clientId: client.value.trim()});
  });
  disconnect.addEventListener("click", () => request("disconnect"));
  get("copy-redirect").addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(redirect.value);
      get("copy-result").textContent = "Copied.";
    } catch {
      redirect.focus();
      redirect.select();
      get("copy-result").textContent = "Use your browser’s Copy command.";
    }
  });
  document.addEventListener("visibilitychange", () => {
    if (!document.hidden && !settings.open) request("status");
  });
  chrome.storage.onChanged.addListener((changes, area) => {
    if ((area === "local" && changes["isc4.m365.clientId"]) ||
        (area === "session" && changes["isc4.m365.connection"])) request("status");
  });
  return request("status");
}
