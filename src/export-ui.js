import { EXPORTER_VERSION } from "./metadata.js";
import { ArchiveCore } from "./archive-core.js";
import { documentFromLegacy } from "./document.js";
import { toMarkdown } from "./export/markdown.js";
import { ReportCore } from "./report-core.js";
import { DeleteCore, remainingReviewRows } from "./delete-core.js";
import { QuickPruneCore } from "./quick-prune-core.js";
import { selectKnownRows } from "./selection.js";

export function installExportStyles(shadow, css) {
  const doc = shadow.ownerDocument;
  try {
    const Sheet = doc.defaultView?.CSSStyleSheet;
    if (typeof Sheet === "function" && "adoptedStyleSheets" in shadow) {
      const sheet = new Sheet();
      if (typeof sheet.replaceSync === "function") {
        sheet.replaceSync(css);
        shadow.adoptedStyleSheets = [...shadow.adoptedStyleSheets, sheet];
        return;
      }
    }
  } catch { /* Older browsers may expose the API without allowing adoption. */ }
  const style = doc.createElement("style");
  style.textContent = css;
  shadow.append(style);
}

export function installExportUI(core) {
  const state = {
    mode: "live", imported: [], extra: new Map(),
    selected: new Set(), rowStatus: new Map(), busy: false, stop: false,
    listEmpty: false, listComparison: null, listCoverage: "unknown", listWarnings: [], lastFailures: [], importSerial: 0,
    opened: false, accountBlocked: true, preview: null, report: null, sourceArchives: [], reportOnlySources: new Set(),
    activeRun: null, deleteSession: null, lastDeleteReport: null, deleteWorking: false,
    deleteError: "", deleteErrorCode: null, deleteGeneration: 0, reviewedViews: new Set(), deletePreviewId: null, accountEpoch: 0
  };
  let shadow, panel, statusNode, tableBody, filterInput, selectAll, countNode;
  let progress, progressText, formatSelect, outputSelect, importInput, previewArea;
  let deleteArea, deleteModeSelect, discoveryArea;
  let renderQueued = false;

  function el(tag, attrs, text) {
    const node = document.createElement(tag);
    for (const [name, value] of Object.entries(attrs || {})) {
      if (name === "class") node.className = value;
      else if (name === "checked" || name === "disabled" || name === "hidden") node[name] = value;
      else node.setAttribute(name, String(value));
    }
    if (text !== undefined) node.textContent = String(text);
    return node;
  }
  function button(id, text, handler, cls) {
    const node = el("button", {id, type: "button", class: cls || ""}, text);
    node.addEventListener("click", () => {
      Promise.resolve().then(() => { if (!node.disabled) return handler(); }).catch(error => status(friendlyError(error), true));
    });
    return node;
  }
  function status(text, error) {
    if (!statusNode) return;
    statusNode.hidden = !text;
    statusNode.textContent = text;
    statusNode.className = "status" + (error ? " error" : "");
    if (error) refreshBrowserSessionStatus();
  }
  const browserSessionMessages = {
    waiting: "Waiting for a chat connection or sign-in token. Reload this M365 tab, open a Copilot chat, then check session status.",
    ready: "Ready to check — choose Use browser session token.",
    expired: "Capture expired. Reload this M365 tab, open a Copilot chat, then choose Use browser session token.",
    unavailable: "The local account check is unavailable. You can still open a backup on this device.",
    rejected: "Credential rejected. Reload this M365 tab and open a Copilot chat to capture a fresh session, then choose Use browser session token.",
    "account-unverified": "ISC4 can’t verify the account in this tab. You may still be signed in to Copilot. Check your account in Copilot or open a local backup.",
    "account-mismatch": "The accounts don’t match. Live history is paused. Check your account in Copilot or open a local backup.",
    invalid: "Capture could not be validated. Reload this M365 tab and open a Copilot chat to capture a fresh session."
  };
  function refreshBrowserSessionStatus() {
    let value;
    try { value = core.browserSessionStatus?.()?.state; }
    catch { /* Keep local archives available even if the status check fails. */ }
    if (typeof value !== "string" || !Object.hasOwn(browserSessionMessages, value)) value = "unavailable";
    return showBrowserSessionStatus(value);
  }
  function showBrowserSessionStatus(value) {
    const wasBlocked = state.accountBlocked;
    state.accountBlocked = ["account-unverified", "account-mismatch", "unavailable"].includes(value);
    const node = shadow?.getElementById("browser-session-status");
    if (node && node.dataset.state !== value) {
      node.textContent = browserSessionMessages[value];
      node.setAttribute("data-state", value);
    }
    if (state.accountBlocked !== wasBlocked) {
      if (state.accountBlocked) {
        if (state.mode === "live") status("");
        clearLivePreview();
      }
      renderRows();
    }
    return {state: value};
  }
  function authRecoveryMessage(error) {
    return ["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(error?.code)
      ? " Reload this M365 tab, open a Copilot chat to capture a fresh session, then choose Use browser session token. After the read-only check succeeds, start a NEW deletion review; nothing is resumed."
      : "";
  }
  function friendlyError(error) {
    return String(error && error.message || error || "Unknown error")
      .replace(/Bearer\s+\S+/gi, "Bearer [redacted]")
      .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]")
      .slice(0, 1000);
  }
  function safeIso(value) {
    if (value === null || value === undefined || value === "") return "";
    const numeric = Number(value);
    const date = new Date(Number.isFinite(numeric) ? (numeric > 0 && numeric < 1e11 ? numeric * 1000 : numeric) : value);
    return Number.isFinite(date.getTime()) ? date.toISOString() : "";
  }
  function prettyDate(value) {
    const iso = safeIso(value);
    return iso ? new Date(iso).toLocaleString() : "—";
  }
  function allRows() {
    if (state.mode === "archive") return state.imported;
    if (state.accountBlocked) return [];
    const summaries = new Map(state.extra);
    for (const chat of core.getSummaries()) {
      if (chat && chat.conversationId) summaries.set(String(chat.conversationId), chat);
    }
    return Array.from(summaries.values()).map(chat => ({
      key: "live:" + chat.conversationId,
      id: String(chat.conversationId), summary: chat, source: chat.source || "Copilot"
    })).sort((a, b) => (Date.parse(safeIso(b.summary.updateTimeUtc)) || 0) - (Date.parse(safeIso(a.summary.updateTimeUtc)) || 0));
  }
  function visibleRows() {
    const query = String(filterInput && filterInput.value || "").trim().toLocaleLowerCase();
    return allRows().filter(row => !query ||
      String(row.summary.chatName || "").toLocaleLowerCase().includes(query) ||
      row.id.toLocaleLowerCase().includes(query) ||
      (row.record && row.record.conversation.messages.some(message =>
        String(message.text || "").toLocaleLowerCase().includes(query))));
  }
  function refreshSoon() {
    if (renderQueued) return;
    renderQueued = true;
    setTimeout(() => { renderQueued = false; if (shadow) renderRows(); }, 100);
  }
  function renderRows() {
    if (!tableBody) return;
    const visible = visibleRows();
    tableBody.replaceChildren();
    for (const row of visible) {
      const tr = el("tr", {"data-key": row.key});
      const selectedCell = el("td");
      const checkbox = el("input", {type: "checkbox", "data-key": row.key, "aria-label": "Select " + (row.summary.chatName || row.id)});
      checkbox.checked = state.selected.has(row.key);
      checkbox.disabled = state.busy;
      checkbox.addEventListener("change", () => {
        if (checkbox.checked) state.selected.add(row.key); else state.selected.delete(row.key);
        updateCount();
      });
      selectedCell.append(checkbox);
      const nameCell = el("td", {class: "name-cell"});
      const name = button("", row.summary.chatName || "(Title unavailable)", () => showPreview(row), "name-button");
      name.removeAttribute("id");
      name.setAttribute("data-preview", row.key);
      nameCell.append(name, el("small", {class: "record-id"}, row.id));
      const count = row.record ? row.record.conversation.messages.length : cachedCount(row.id);
      const sourceCell = el("td", {class: "source-cell"}, row.source);
      const updated = el("td", {class: "date-cell"}, prettyDate(row.summary.updateTimeUtc));
      const messages = el("td", {class: "number-cell"}, count === null ? "—" : count);
      const result = state.rowStatus.get(row.key);
      const resultCell = el("td", {class: result && result.error ? "row-error" : ""}, result ? result.text : "Ready");
      if (result && result.detail) resultCell.title = result.detail;
      const deleteCell = el("td", {class: "delete-cell"});
      if (state.mode === "live") {
        const remove = button("", "Delete…", () => beginDelete([row], deleteModeSelect.value), "danger-link");
        remove.removeAttribute("id"); remove.setAttribute("data-delete", row.key);
        remove.disabled = state.busy;
        deleteCell.append(remove);
      }
      tr.append(selectedCell, nameCell, sourceCell, updated, messages, resultCell, deleteCell);
      tableBody.append(tr);
    }
    if (!visible.length) {
      const cell = el("td", {colspan: 7, class: "empty"}, state.mode === "archive"
        ? "Open a backup JSON file to restore its contents in this viewer."
        : state.accountBlocked ? "Live history is paused. Choose Open backup / Restore locally to view a saved file."
        : "No IDs discovered yet. Load history, or open a saved conversation in Copilot and scan the page.");
      const tr = el("tr"); tr.append(cell); tableBody.append(tr);
    }
    shadow.getElementById("live-tab").setAttribute("aria-selected", String(state.mode === "live"));
    shadow.getElementById("archive-tab").setAttribute("aria-selected", String(state.mode === "archive"));
    updateCount();
  }
  function cachedCount(id) {
    const raw = core.getCachedConversation(id);
    if (!raw) return null;
    try { return ArchiveCore.normalizeConversation(raw, {conversationId: id}).messages.length; }
    catch { return null; }
  }
  function updateCount() {
    const all = allRows();
    const visible = visibleRows();
    const selectedVisible = visible.filter(row => state.selected.has(row.key)).length;
    const selectedTotal = all.filter(row => state.selected.has(row.key)).length;
    countNode.textContent = selectedTotal + " selected · " + visible.length + " visible · " + all.length + " known";
    selectAll.checked = visible.length > 0 && selectedVisible === visible.length;
    selectAll.indeterminate = selectedVisible > 0 && selectedVisible < visible.length;
    selectAll.disabled = state.busy || !visible.length;
    const liveDisabled = state.busy || state.accountBlocked;
    for (const id of ["load-history", "check-auth", "import-browser-session", "list-profile", "compare-profiles",
      "test-no-thread", "inspect-list-result", "scan-page", "add-current", "max-chats"]) {
      shadow.getElementById(id).disabled = liveDisabled;
    }
    for (const id of ["export-selected", "export-visible", "retry-failed"]) {
      shadow.getElementById(id).disabled = state.busy || (state.mode === "live" && state.accountBlocked);
    }
    const reviewDisabled = liveDisabled || state.mode !== "live";
    shadow.getElementById("delete-selected").disabled = reviewDisabled || !selectedTotal;
    shadow.getElementById("prune-all").disabled = reviewDisabled;
    shadow.getElementById("export-all-review").disabled = reviewDisabled;
    deleteModeSelect.disabled = reviewDisabled;
    renderDiscovery();
  }
  function setBusy(value) {
    state.busy = value;
    for (const id of ["refresh-browser-session", "import-button", "live-tab", "archive-tab"]) {
      const node = shadow.getElementById(id);
      if (node) node.disabled = value;
    }
    shadow.getElementById("stop-export").disabled = !value;
    formatSelect.disabled = value;
    outputSelect.disabled = value;
    importInput.disabled = value;
    shadow.getElementById("retry-failed").hidden = !state.lastFailures.length;
    filterInput.disabled = value;
    for (const node of shadow.querySelectorAll("#chat-rows input[type=checkbox], #chat-rows button")) node.disabled = value;
    updateCount();
    if (!value) refreshBrowserSessionStatus();
  }
  function setMode(mode) {
    state.mode = mode;
    filterInput.value = "";
    renderRows();
  }
  function audit(event) {
    if (typeof core.addLog === "function") core.addLog({kind: "event", runId: state.activeRun?.id, ...event});
  }
  function newRun(scope) {
    return {id: "run-" + crypto.randomUUID(), startedAt: new Date().toISOString(), scope,
      listCoverage: state.listCoverage, listWarnings: [...state.listWarnings]};
  }
  function addCurrent() {
    core.discoverDOM();
    const id = core.getCurrentId();
    if (!id) {
      status("No conversation ID in this URL. Open an existing chat in Copilot, then try again.", true);
      renderRows();
      return;
    }
    if (!core.getSummaries().some(chat => String(chat.conversationId) === String(id))) {
      state.extra.set(String(id), {conversationId: String(id), chatName: "Current conversation", source: "current URL"});
    }
    state.selected.add("live:" + id);
    setMode("live");
    status("Added the current conversation ID. Its complete response will be requested when exporting.");
  }
  async function loadHistory() {
    if (state.busy || state.accountBlocked) return;
    state.stop = false; setBusy(true);
    setMode("live");
    const requested = Number(shadow.getElementById("max-chats").value);
    const max = Math.min(10000, Math.max(1, Number.isFinite(requested) ? Math.floor(requested) : 500));
    shadow.getElementById("max-chats").value = String(max);
    status("Loading conversation IDs…");
    try {
      core.discoverDOM();
      const result = await core.fetchChats(max, {shouldStop: () => state.stop});
      state.listEmpty = result.chats.length === 0;
      state.listCoverage = result.coverage || "unknown";
      state.listWarnings = Array.isArray(result.warnings) ? result.warnings : [];
      renderRows();
      const total = allRows().length;
      status("API returned " + result.chats.length + " unique IDs; " + total + " known IDs including page/cache. " + (result.pages || 1) + " list response(s). " +
        (state.listCoverage === "complete" ? "The API's reported pagination ended." : "Account-wide history completeness is unverified.") +
        (state.listWarnings.length ? " " + state.listWarnings.join(" ") : ""));
    } catch (error) {
      state.listCoverage = "unknown";
      renderRows();
      status("Could not load history: " + friendlyError(error) +
        (authRecoveryMessage(error) || " Open an old conversation in Copilot, then click Scan page / Load history again."), true);
    } finally { setBusy(false); }
  }
  function selectKnownIds() {
    if (state.busy || state.mode !== "live") return;
    // Explicit selection only: no request, no fresh scan, no automatic review or delete.
    const rows = selectKnownRows(allRows());
    state.selected.clear();
    for (const row of rows) state.selected.add(row.key);
    filterInput.value = "";
    renderRows();
    audit({operation: "KnownScope", event: "selected-known-ids", outcome: "selection-only", requestedCount: rows.length, coverage: "unknown"});
    status("Selected exactly " + rows.length + " currently known IDs, not the entire account. No network request or deletion was made. Review the selection, then use Export selected or Review selected for deletion. Newly discovered IDs will not be auto-selected.");
  }
  async function exportKnownIds() {
    if (state.busy || state.mode !== "live") return;
    const rows = allRows(); // Freeze at the button click; do not expand during export.
    if (!rows.length) { status("No known IDs to export. Open Copilot history and Scan page first.", true); return; }
    state.listCoverage = "unknown";
    const note = "Known-ID export only: no fresh GetChats enumeration. Account-wide history completeness is unverified.";
    if (!state.listWarnings.includes(note)) state.listWarnings.push(note);
    await exportRows(rows, {scope: "known-ids-only", format: "backup", output: "zip"});
  }
  async function compareProfiles(profiles) {
    if (state.busy || state.mode !== "live") return;
    state.stop = false; state.listComparison = null; setBusy(true);
    const epoch = state.accountEpoch;
    status(Array.isArray(profiles) ? "Testing omission of threadType (read only, experimental). This does not establish all-account coverage or change the selected profile." : "Comparing two existing list profiles (read only, up to 20 IDs per profile). No profile is auto-selected; no deletion is possible in this operation.");
    try {
      const report = await core.compareListProfiles({shouldStop: () => state.stop, ...(Array.isArray(profiles) ? {profiles} : {})});
      if (epoch !== state.accountEpoch) throw new Error("Account changed; comparison results discarded.");
      state.listComparison = report;
      state.listCoverage = "unknown";
      state.listWarnings = ["Profile comparison is diagnostic, not an exhaustive account listing. Load history with a chosen profile before a new prune review."];
      status("Read-only comparison finished. " + report.results.map(row => row.profile + ": " + (row.idCount === null ? row.errorCode : row.idCount + " IDs")).join("; ") +
        ". Your selected profile was preserved. Use a profile explicitly, then Load history; or back up known IDs separately.");
    } catch (error) { status("Read-only comparison stopped: " + friendlyError(error), true); }
    finally { setBusy(false); renderRows(); }
  }
  function showLocalListResult() {
    if (state.busy) return;
    const results = core.getLocalListResults();
    previewArea.hidden = false; state.preview = null;
    shadow.getElementById("preview-title").textContent = "List result - local only";
    shadow.getElementById("preview-note").textContent = "These server result strings are not exported in logs or backups. They can contain private information: redact before sharing. This view sends no request and cannot delete anything.";
    shadow.getElementById("preview-content").textContent = results.length ? jsonText(results) : "No list response captured in this tab/account. Run a read-only list check first.";
    previewArea.scrollIntoView({block: "nearest"});
  }
  function renderDiscovery() {
    if (!discoveryArea) return;
    discoveryArea.hidden = state.accountBlocked || state.mode !== "live" || (!state.listEmpty && !state.listComparison);
    if (discoveryArea.hidden) return;
    const total = allRows().length;
    discoveryArea.replaceChildren(el("strong", {}, "History discovery / known-ID recovery"),
      el("p", {}, "Known IDs: " + total + ". These are not a verified complete account history. An empty GetChats result does not invalidate a chat that GetConversation can read. Prune all collects API IDs and known IDs, then asks for one Accept; its scope is shown before deletion."));
    const actions = el("div", {class: "row"});
    actions.append(button("export-known", "Back up " + total + " known IDs (no list API)", exportKnownIds, "primary"),
      button("select-known", "Select " + total + " known IDs only", selectKnownIds),
      button("review-known", "Prune " + total + " known IDs", () => {
        if (!state.busy && state.mode === "live") beginQuickPrune({knownOnly: true});
      }, "danger-link"));
    for (const btn of actions.querySelectorAll("button")) btn.disabled = state.busy || !total;
    discoveryArea.append(actions, el("p", {class: "muted"}, "Selection does not delete anything. Review selected for deletion reads each chat afresh, requires individual approval above 10 records and two confirmations. Local restore cannot undo server deletion."));
    if (state.listComparison) {
      const table = el("table", {id: "profile-comparison"}), head = el("tr");
      for (const name of ["Profile", "HTTP", "IDs", "Result status", "Outcome", "Action"]) head.append(el("th", {}, name));
      table.append(head);
      for (const row of state.listComparison.results) {
        const tr = el("tr");
        for (const value of [row.profile, row.httpStatus ?? "-", row.idCount ?? "Unknown", row.resultStatus || "absent", row.errorCode || row.outcome]) tr.append(el("td", {}, value));
        const action = el("td");
        const use = button("use-profile-" + row.profile, "Use this profile", () => {
          if (state.busy) return;
          core.setListProfile(row.profile); shadow.getElementById("list-profile").value = row.profile;
          state.listCoverage = "unknown"; state.listWarnings = [];
          status("Saved profile " + row.profile + ". Click Load history. This only changes a read preference; no deletion or review was resumed.");
        });
        use.disabled = state.busy; action.append(use); tr.append(action); table.append(tr);
      }
      discoveryArea.append(table);
    }
  }
  async function checkAuthentication() {
    if (state.busy || state.accountBlocked) return;
    setBusy(true); state.stop = false;
    const epoch = state.accountEpoch;
    status("Checking sign-in with read-only requests. This does not renew tokens or delete conversations.");
    try {
      const result = await core.fetchChats(1, {shouldStop: () => state.stop});
      if (epoch !== state.accountEpoch) throw new Error("The active account changed. Check sign-in again.");
      state.listCoverage = result.coverage || "unknown"; state.listWarnings = [...(result.warnings || [])];
      state.listEmpty = result.chats.length === 0;
      const listId = result.chats[0]?.conversationId;
      const id = listId || core.getCurrentId() || core.getSummaries()[0]?.conversationId;
      if (id) await core.fetchConversation(id, {shouldStop: () => state.stop});
      if (epoch !== state.accountEpoch) throw new Error("The active account changed. Check sign-in again.");
      status(listId ? "Sign-in check passed: GetChats and GetConversation succeeded. Start a NEW deletion review; nothing was deleted or resumed." :
        id ? "GetConversation succeeded for a previously known ID, but GetChats returned zero IDs. Authentication for that chat works; history discovery is unresolved. Prune all can confirm a known-ID-only scope, not a complete account list. Nothing was deleted." :
        "GetChats returned HTTP 200 and an empty list for this request scope. No known ID was available to test GetConversation. Account history is NOT confirmed empty. Download logs; nothing was deleted.", !listId);
    } catch (error) {
      status("Sign-in check failed: " + friendlyError(error) + (authRecoveryMessage(error) || " Complete any sign-in prompt in the intended Copilot account, then check again."), true);
    } finally { setBusy(false); renderRows(); }
  }
  async function importBrowserSession() {
    if (state.busy || state.accountBlocked) return;
    try {
      const candidate = core.importBrowserSession();
      status(candidate.expiresAt
        ? "Browser session token is ready. Checking sign-in…"
        : "Encrypted session credential imported into tab memory. Verifying with read-only Copilot requests…");
      refreshBrowserSessionStatus();
      await checkAuthentication();
    } catch (error) {
      if (error?.code === "BROWSER_SESSION_ACCOUNT_MISMATCH") {
        showBrowserSessionStatus("account-mismatch");
        return;
      }
      if (["ACCOUNT_UNVERIFIED", "AMBIGUOUS_ACCOUNT"].includes(error?.code)) {
        showBrowserSessionStatus("account-unverified");
        return;
      }
      status("Browser session could not be used: " + friendlyError(error), true);
    }
  }
  function authRecoveryHelp(box) {
    box.append(el("p", {class: "notice"},
      "Authentication is required. Close this review, reload the M365 tab, and open a Copilot chat to capture a fresh session. Complete any sign-in prompt, reopen M365 history tools, then choose Use browser session token. After the read-only check succeeds, start a NEW deletion review and use its required confirmation. Nothing is imported or deleted automatically."));
    box.append(button("delete-auth-check", "Close review and check sign-in (read only)", async () => {
      if (state.deleteWorking) return;
      closeDeleteReview(); await checkAuthentication();
    }));
  }
  function scanPage() {
    core.discoverDOM();
    const id = core.getCurrentId();
    if (id && !core.getSummaries().some(chat => String(chat.conversationId) === String(id))) {
      state.extra.set(String(id), {conversationId: String(id), chatName: "Current conversation", source: "current URL"});
    }
    setMode("live");
    status("Found " + allRows().length + " known IDs. Captured and visible IDs may represent only part of your history.");
  }
  function richMarkdown(record) {
    return toMarkdown(documentFromLegacy(record), {includeThinking: true, includeMetadata: true});
  }
  async function resolveRecord(row, refresh) {
    if (row.record) return {record: row.record, fallback: false};
    const cached = core.getCachedConversation(row.id);
    if (!refresh && cached) {
      return {record: ArchiveCore.createRecord(cached, row.summary, {source: "observed", messageCoverage: "unknown"}), fallback: false};
    }
    try {
      const raw = await core.fetchConversation(row.id);
      return {record: ArchiveCore.createRecord(raw, row.summary, {
        source: "api", messageCoverage: "unknown",
        warnings: ["The API response is preserved; server-side history retention and attachment bytes are not verified."]
      }), fallback: false};
    } catch (error) {
      if (!cached) throw error;
      return {record: ArchiveCore.createRecord(cached, row.summary, {
        source: "observed", messageCoverage: "unknown",
        warnings: ["A fresh fetch failed; this is the last observed snapshot and may be outdated. " + friendlyError(error)]
      }), fallback: true};
    }
  }
  function clearLivePreview() {
    if (state.preview && state.imported.some(row => row.record === state.preview)) return;
    state.preview = null;
    previewArea.hidden = true;
    shadow.getElementById("preview-content").textContent = "";
  }
  async function showPreview(row) {
    const epoch = state.accountEpoch;
    const result = await resolveRecord(row, false);
    if (!row.record && (epoch !== state.accountEpoch || state.accountBlocked)) return;
    state.preview = result.record;
    previewArea.hidden = false;
    shadow.getElementById("preview-title").textContent = row.summary.chatName || row.id;
    shadow.getElementById("preview-content").textContent = ArchiveCore.toMarkdown(result.record);
    shadow.getElementById("preview-note").textContent = "Text-only preview. Imported HTML and Markdown are never executed.";
  }
  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const link = el("a", {href: url, download: name});
    link.style.display = "none";
    (document.body || document.documentElement).append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  const jsonText = data => JSON.stringify(data, null, 2);
  function downloadJSON(data, name) {
    download(new Blob([jsonText(data)], {type: "application/json;charset=utf-8"}), name);
  }
  function recordFilename(record, index) {
    const conversation = record.conversation;
    const title = ArchiveCore.sanitizeFilename(conversation.chatName || "conversation").slice(0, 90);
    const id = ArchiveCore.sanitizeFilename(conversation.conversationId).slice(0, 48) || "no-id";
    // Index makes collisions impossible even when imports have the same title and ID.
    return String(index + 1).padStart(5, "0") + "-" + title + "-" + id;
  }
  const stamp = () => new Date().toISOString().replace(/[:.]/g, "-");

  // Standards-compliant UTF-8 STORE ZIP; avoids runtime dependencies and preserves bytes.
  function zipBlob(files) {
    if (files.length > 65535) throw new Error("ZIP entry limit exceeded. Export fewer conversations.");
    const encoder = new TextEncoder();
    const crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : c >>> 1;
      crcTable[i] = c >>> 0;
    }
    const crc32 = data => {
      let c = 0xffffffff;
      for (const byte of data) c = crcTable[(c ^ byte) & 255] ^ (c >>> 8);
      return (c ^ 0xffffffff) >>> 0;
    };
    const local = [], central = [];
    let offset = 0, centralLength = 0;
    const now = new Date();
    const year = Math.min(2107, Math.max(1980, now.getFullYear()));
    const dosDate = ((year - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | Math.floor(now.getSeconds() / 2);
    for (const file of files) {
      const name = encoder.encode(file.name);
      const data = typeof file.content === "string" ? encoder.encode(file.content) : file.content;
      if (name.length > 65535 || data.length > 0xffffffff || offset + 30 + name.length + data.length > 0xffffffff) {
        throw new Error("ZIP64 is not supported. Use smaller export batches.");
      }
      const crc = crc32(data);
      const header = new Uint8Array(30); const h = new DataView(header.buffer);
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true);
      h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
      h.setUint16(10, dosTime, true); h.setUint16(12, dosDate, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
      h.setUint16(26, name.length, true);
      const entry = new Uint8Array(46); const c = new DataView(entry.buffer);
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true);
      c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
      c.setUint16(12, dosTime, true); c.setUint16(14, dosDate, true);
      c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
      c.setUint16(28, name.length, true); c.setUint32(42, offset, true);
      local.push(header, name, data); central.push(entry, name);
      offset += header.length + name.length + data.length;
      centralLength += entry.length + name.length;
    }
    if (offset + centralLength > 0xffffffff) throw new Error("ZIP is too large. Use smaller export batches.");
    const end = new Uint8Array(22); const e = new DataView(end.buffer);
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, centralLength, true); e.setUint32(16, offset, true);
    return new Blob([...local, ...central, end], {type: "application/zip"});
  }
  async function writeExport(records, rows, failures, format, output, options = {}) {
    const sourceIndices = new Set(rows.map(row => row.sourceArchiveIndex).filter(Number.isInteger));
    if (state.mode === "archive" && rows.length === state.imported.length) {
      for (const index of state.reportOnlySources) sourceIndices.add(index);
    }
    const sourceArchives = state.mode === "archive"
      ? [...sourceIndices].map(index => state.sourceArchives[index]).filter(Boolean) : [];
    const backup = await ArchiveCore.makeBackup(records, {
      requestedIds: rows.map(row => row.id), failures,
      exporterVersion: EXPORTER_VERSION,
      listComplete: state.mode === "live" ? (state.listCoverage === "complete" ? true : null) : null,
      sourceArchives,
      source: state.mode === "archive" ? "import" : "api"
    });
    state.report = backup;
    const base = "m365-copilot-" + stamp();
    if (format === "backup" && output === "combined") {
      const filename = base + ".backup.json";
      downloadJSON(backup, filename);
      return {downloadInitiated: true, filename, backup};
    }
    if (output === "zip") {
      const files = [{name: "backup.json", content: jsonText(backup)}];
      const entries = [];
      for (let i = 0; i < records.length; i++) {
        const record = records[i], name = recordFilename(record, i);
        const allMarkdown = ArchiveCore.toMarkdown(record), readableMarkdown = richMarkdown(record);
        // Every review package has every local link target, regardless of the derivative selected.
        files.push({name: "raw/" + name + ".json", content: jsonText(record.raw)});
        files.push({name: "markdown-all/" + name + ".md", content: allMarkdown});
        files.push({name: "markdown-readable/" + name + ".md", content: readableMarkdown});
        entries.push({record, basename: name, readableMarkdown, allMarkdown});
        if (format === "chatgpt") files.push({name: "chatgpt/" + name + ".json", content: jsonText(ArchiveCore.toChatGPT(record))});
      }
      if (format === "backup") files.push({name: "conversations.json", content: jsonText(records.map(record => ArchiveCore.toChatGPT(record)))});
      const run = {...(options.run || state.activeRun || newRun("selected")),
        finishedAt: new Date().toISOString(), requestedIds: rows.map(row => row.id),
        listCoverage: state.mode === "archive" ? "unknown" : state.listCoverage,
        listWarnings: state.mode === "archive" ? ["This report describes an imported archive; original network logs remain in its source ZIP."] : [...state.listWarnings]};
      audit({operation: "Export", phase: "package", outcome: "prepared", requestedCount: rows.length,
        successCount: records.length, failureCount: failures.length,
        recordCount: records.reduce((n, record) => n + record.conversation.messages.length, 0)});
      const reportFiles = ReportCore.createFiles({backup, entries, logs: core.getLogSnapshot(), run});
      files.push(...reportFiles.files);
      files.push({name: "README.txt", content:
        "ISC4 Chat Exporter " + EXPORTER_VERSION + "\n\n" +
        "Extract the complete ZIP, then open report.html. The review links to readable HTML, both Markdown views, raw JSON and logs.\n" +
        "backup.json is the authoritative archive. It includes raw API payloads, export failures and completeness metadata.\n" +
        "Open backup.json using Import / restore locally in the exporter to read, search and re-export the archive. A standalone viewer is not included in this package.\n" +
        "Markdown and ChatGPT JSON are derivative formats; they are not native history restore files.\n" +
        "Attachment metadata and links do not contain attachment bytes. Download original files separately.\n" +
        "The list may be incomplete because of limits, permissions, retention or API changes.\n" +
        "This export operation does not delete conversations. Delete selected requires review and two confirmations. Prune all deletes after one Accept, without content review or backup.\n" +
        "logs/ contains sanitized request metadata from this tab session, not request headers, tokens, cookies or message bodies.\n" +
        "A successful download initiation cannot prove the file was saved to disk. Verify the downloaded ZIP before approving deletion.\n" +
        "SHA-256 detects accidental modification; it does not encrypt the archive or prove authenticity.\n"});
      const blob = zipBlob(files), filename = base + ".review.zip";
      download(blob, filename);
      return {downloadInitiated: true, filename, backup, summary: reportFiles.summary};
    }
    if (format === "json") downloadJSON(records.map(record => record.raw), base + ".raw.json");
    else if (format === "chatgpt") downloadJSON(records.map(record => ArchiveCore.toChatGPT(record)), "conversations.json");
    else {
      const text = records.map(record => format === "markdown-rich" ? richMarkdown(record) : ArchiveCore.toMarkdown(record)).join("\n\n---\n\n");
      download(new Blob([text], {type: "text/markdown;charset=utf-8"}), base + ".md");
    }
    // A derivative export must not hide failed IDs or become the user's only backup.
    downloadJSON(backup, base + ".backup.json");
    return {downloadInitiated: true, filename: base + ".backup.json", backup};
  }
  async function exportRows(rows, options = {}) {
    if (state.busy && !options.alreadyBusy) return;
    if (!rows.length && !(state.mode === "archive" && !state.imported.length && state.reportOnlySources.size)) {
      status("Select at least one conversation first.", true); return;
    }
    state.stop = false; state.lastFailures = []; setBusy(true);
    state.activeRun = options.run || newRun(options.scope || "selected");
    audit({operation: "Export", phase: "start", outcome: "started", requestedCount: rows.length});
    progress.max = rows.length; progress.value = 0;
    const records = [], failures = [];
    let fallbackCount = 0;
    const format = options.format || (rows.length ? formatSelect.value : "backup"), output = options.output || outputSelect.value;
    try {
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (state.stop) {
          failures.push({conversationId: row.id, error: "Not attempted: stopped by user."});
          state.lastFailures.push(row.key);
          state.rowStatus.set(row.key, {text: "Not attempted", error: true});
          continue;
        }
        status("Exporting " + (i + 1) + "/" + rows.length + ": " + (row.summary.chatName || row.id));
        progressText.textContent = i + "/" + rows.length;
        state.rowStatus.set(row.key, {text: "Fetching…"}); refreshSoon();
        try {
          const result = await resolveRecord(row, true);
          records.push(result.record);
          if (result.fallback) {
            fallbackCount++;
            audit({operation: "Export", phase: "collect", conversationId: row.id, outcome: "cached-fallback", recordCount: result.record.conversation.messages.length});
            state.rowStatus.set(row.key, {text: "Cached snapshot", detail: "Fresh fetch failed. Check completeness warnings in backup.json."});
          } else state.rowStatus.set(row.key, {text: "Collected"});
        } catch (error) {
          const message = friendlyError(error);
          failures.push({conversationId: row.id, error: message});
          state.lastFailures.push(row.key);
          state.rowStatus.set(row.key, {text: "Failed", detail: message, error: true});
        }
        progress.value = i + 1; progressText.textContent = (i + 1) + "/" + rows.length;
        refreshSoon();
        if (state.mode === "live" && i < rows.length - 1 && !state.stop) await new Promise(resolve => setTimeout(resolve, 600));
      }
      status("Preparing download and integrity manifest…");
      audit({operation: "Export", phase: "finish", outcome: failures.length || fallbackCount ? "partial" : "collected",
        requestedCount: rows.length, successCount: records.length, failureCount: failures.length, fallbackCount});
      await writeExport(records, rows, failures, format, output, {run: state.activeRun});
      progress.value = rows.length; progressText.textContent = rows.length + "/" + rows.length;
      for (const row of rows) {
        if (state.rowStatus.get(row.key)?.text === "Collected") state.rowStatus.set(row.key, {text: "In download"});
      }
      status("Download prepared: " + records.length + "/" + rows.length + " conversations; " +
        failures.length + " failed or not attempted; " + fallbackCount + " cached fallback(s). " +
        (output === "zip" ? "Extract the ZIP and open report.html to review results, logs and linked conversations. " : "Check the saved backup and completeness warnings. Choose Review ZIP for HTML + logs. ") +
        (state.mode === "archive" && state.sourceArchives.length ? "Original source manifests and their failures are retained. " : "") +
        "Account history and attachment bytes are not guaranteed complete.",
        failures.length > 0 || fallbackCount > 0);
    } catch (error) {
      audit({operation: "Export", phase: "finish", outcome: "failed", errorCode: "EXPORT_FAILED"});
      status("Could not finish the download: " + friendlyError(error) + " Captured data remains available in this tab.", true);
    } finally { state.activeRun = null; setBusy(false); renderRows(); }
  }
  async function exportAllReview() {
    if (state.busy || state.mode !== "live") return;
    state.stop = false; setBusy(true);
    const run = newRun("all-discovered");
    state.activeRun = run;
    status("Collecting all IDs the current API can return, then preparing the review package…");
    try {
      const list = await core.fetchChats(10000);
      state.listCoverage = list.coverage || "unknown";
      state.listWarnings = [...(list.warnings || [])];
      core.discoverDOM();
      const rows = allRows();
      if (state.stop) { status("Stopped before exporting. No conversation was deleted."); return; }
      if (!rows.length) { status("The current scan returned no conversations. Session logs are available from Download logs."); return; }
      await exportRows(rows, {alreadyBusy: true, run, scope: "all-discovered", format: "backup", output: "zip"});
    } catch (error) {
      state.listCoverage = "unknown";
      state.listWarnings = ["History scan failed: " + friendlyError(error)];
      status(state.listWarnings[0] + " Use Export selected for known IDs or Download logs for the failed scan.", true);
    } finally { state.activeRun = null; setBusy(false); renderRows(); }
  }
  function downloadLogs() {
    downloadJSON({exporterVersion: EXPORTER_VERSION, capturedAt: new Date().toISOString(),
      listCoverage: state.listCoverage, listWarnings: state.listWarnings,
      diagnostics: core.diagnostics(),
      ...core.getLogSnapshot()}, "m365-copilot-" + stamp() + ".fetch-log.json");
  }
  async function importFiles() {
    const files = Array.from(importInput.files || []);
    if (!files.length || state.busy) return;
    state.stop = false; setBusy(true);
    const added = [], warnings = [];
    let validFiles = 0, duplicates = 0;
    try {
      for (const file of files) {
        if (state.stop) { warnings.push("Import stopped by user."); break; }
        status("Validating " + file.name + "…");
        try {
          if (file.size > 100 * 1024 * 1024) throw new Error("File exceeds 100 MiB. Split the archive into smaller batches.");
          const parsed = await ArchiveCore.parseImport(await file.text());
          validFiles++;
          if (Array.isArray(parsed.warnings)) warnings.push(...parsed.warnings);
          let sourceArchiveIndex = -1;
          if (parsed.sourceArchive) {
            const manifestKey = ArchiveCore.stableStringify(parsed.sourceArchive);
            sourceArchiveIndex = state.sourceArchives.findIndex(manifest => ArchiveCore.stableStringify(manifest) === manifestKey);
            if (sourceArchiveIndex < 0) {
              sourceArchiveIndex = state.sourceArchives.length;
              state.sourceArchives.push(parsed.sourceArchive);
            }
            if (!parsed.records.length) state.reportOnlySources.add(sourceArchiveIndex);
          }
          for (const record of parsed.records) {
            // A matching raw response may have different evidence about completeness.
            // Retain those snapshots unless the full record and metadata also match.
            const signature = ArchiveCore.stableStringify(record);
            if ([...state.imported, ...added].some(row =>
              row.id === record.conversation.conversationId && row.signature === signature &&
              row.sourceArchiveIndex === sourceArchiveIndex)) {
              duplicates++; continue;
            }
            const conversation = record.conversation;
            added.push({
              key: "archive:" + (++state.importSerial), id: conversation.conversationId,
              summary: conversation, record, signature, sourceArchiveIndex, source: "file: " + file.name
            });
          }
          if (!parsed.records.length) warnings.push(file.name + " contains only an export report. Export visible saves its source manifest again.");
        } catch (error) { warnings.push(file.name + ": " + friendlyError(error)); }
      }
      state.imported.push(...added);
      setMode("archive");
      for (const row of added) state.selected.add(row.key);
      renderRows();
      status("Opened " + validFiles + "/" + files.length + " files; " + added.length + " conversations added; " +
        duplicates + " identical duplicates skipped. This restores the local archive view; it does not upload history to Copilot." +
        (warnings.length ? " Warnings: " + warnings.slice(0, 6).join(" | ") : ""),
        validFiles < files.length || warnings.length > 0);
    } finally { importInput.value = ""; setBusy(false); }
  }
  async function beginQuickPrune({knownOnly = false} = {}) {
    if (state.mode !== "live" || state.busy) return;
    if (state.deleteSession) { state.lastDeleteReport = state.deleteSession.snapshot(); state.deleteSession.cancel(); }
    state.deleteSession = null;
    const generation = ++state.deleteGeneration, epoch = state.accountEpoch;
    state.stop = false; state.deleteError = ""; state.deleteErrorCode = null;
    state.deletePreviewId = null; state.reviewedViews.clear(); state.deleteWorking = true;
    setBusy(true); state.activeRun = newRun("quick-prune"); deleteArea.hidden = false;
    const initial = el("section", {class: "delete-panel"});
    initial.append(el("h2", {}, "Prune all"), el("p", {id: "delete-phase"}, "Phase: preparing"),
      el("p", {}, "Collecting IDs only. No conversation content is fetched and nothing is deleted before Accept."),
      button("delete-close", "Cancel", closeDeleteReview));
    deleteArea.replaceChildren(initial);
    const stopped = () => state.stop || generation !== state.deleteGeneration || epoch !== state.accountEpoch;
    try {
      const guard = await core.getAccountGuard();
      if (stopped()) throw Object.assign(new Error("Prune cancelled before Accept."), {code: "CANCELLED"});
      core.discoverDOM();
      let list = null;
      if (!knownOnly) list = await core.fetchChats(10000, {shouldStop: stopped});
      await core.assertAccountGuard(guard);
      if (stopped()) throw Object.assign(new Error("Prune cancelled or account changed. No delete request was sent."), {code: "CANCELLED"});
      const combined = new Map(), apiIds = new Set();
      for (const summary of list?.chats || []) {
        const id = String(summary.conversationId), key = QuickPruneCore.canonicalId(id);
        apiIds.add(key); combined.set(key, {id, key: "live:" + id, summary, source: "fresh API list"});
      }
      for (const row of allRows()) {
        const key = QuickPruneCore.canonicalId(row.id);
        if (!combined.has(key)) combined.set(key, row);
      }
      // Never re-send accepted/uncertain/failed POSTs from this account tab, even
      // when stale sidebar links or a delayed API list reintroduce their IDs.
      const rows = [...combined.values()].filter(row => core.canAttemptDelete(row.id));
      if (!rows.length) throw Object.assign(new Error("No unattempted conversation IDs are available. Nothing was deleted. Open more Copilot history and scan again; do not assume the account is empty."), {code: "NO_PRUNE_TARGETS"});
      const hasKnownExtra = rows.some(row => !apiIds.has(QuickPruneCore.canonicalId(row.id)));
      const scope = !apiIds.size ? "known-ids-only" : hasKnownExtra ? "api-and-known" : "api-list";
      const coverage = scope === "api-list" && list?.coverage === "complete" ? "complete" : "unknown";
      state.listCoverage = list?.coverage || "unknown"; state.listEmpty = !list?.chats.length;
      state.listWarnings = list?.warnings || [];
      const warnings = scope === "known-ids-only" ? ["Only already known IDs are included; GetChats did not supply an exhaustive account list."] :
        ["Only the frozen ID set shown at Accept is included. Unreturned or later-discovered conversations may remain."];
      state.activeRun.scope = scope;
      const session = QuickPruneCore.createSession({
        getAccountGuard: async () => { await core.assertAccountGuard(guard); return guard; },
        assertAccountGuard: value => core.assertAccountGuard(value),
        deleteConversation: (id, options) => core.deleteConversation(id, options),
        onEvent: event => {
          if (generation !== state.deleteGeneration || state.deleteSession !== session) return;
          audit({operation: "QuickPrune", phase: event.phase || event.type, outcome: event.outcome || event.phase || event.type,
            scope, conversationId: event.conversationId, errorCode: event.errorCode, httpStatus: event.httpStatus, postSent: event.postSent});
          if (event.type === "progress") {
            progress.max = event.total || 1; progress.value = event.completed || 0;
            progressText.textContent = (event.completed || 0) + "/" + (event.total || 0);
          }
          renderDeleteReview();
        }
      });
      state.deleteSession = session;
      await session.prepare(rows, {scope, coverage, warnings});
    } catch (error) {
      if (generation !== state.deleteGeneration) return;
      state.deleteError = friendlyError(error); state.deleteErrorCode = error.code || "PRUNE_PREPARATION_FAILED";
      audit({operation: "QuickPrune", phase: "blocked", outcome: "blocked", errorCode: state.deleteErrorCode});
      const box = el("section", {class: "delete-panel"});
      box.append(el("h2", {}, "Prune all - could not start"), el("p", {id: "delete-phase"}, "Phase: blocked"),
        el("p", {class: "status error"}, state.deleteErrorCode + ": " + state.deleteError),
        el("p", {}, "No delete request was sent in this prune."), button("delete-close", "Close", closeDeleteReview),
        button("delete-error-logs", "Download logs", downloadLogs));
      if (["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(state.deleteErrorCode)) authRecoveryHelp(box);
      deleteArea.replaceChildren(box); status(state.deleteError, true);
    } finally {
      if (generation === state.deleteGeneration) { state.deleteWorking = false; if (state.deleteSession) renderDeleteReview(); }
    }
  }
  async function acceptQuickPrune() {
    if (state.deleteWorking || state.deleteSession?.snapshot().mode !== "quick-prune") return;
    const session = state.deleteSession, generation = state.deleteGeneration;
    state.deleteWorking = true;
    try {
      session.accept();
      audit({operation: "QuickPrune", phase: "confirmed", outcome: "single-accept", requestedCount: session.snapshot().total,
        scope: session.snapshot().scope});
      const result = await session.execute({shouldStop: () => state.stop || generation !== state.deleteGeneration,
        onResult: item => {
          const accepted = ["accepted", "deleted"].includes(item.outcome);
          state.rowStatus.set(item.key, {text: accepted ? "Delete accepted (unverified)" : "Prune stopped", error: !accepted, detail: item.error || item.outcome});
          if (accepted) { state.extra.delete(item.conversationId); state.selected.delete(item.key); }
          refreshSoon();
        }});
      state.lastDeleteReport = result;
      status("Prune ended: " + result.accepted + " API accepted; " + result.failed + " failed/blocked; " +
        result.unknown + " uncertain; " + result.notAttempted + " not attempted. Only the accepted ID scope was processed.",
        result.failed > 0 || result.unknown > 0 || result.notAttempted > 0);
    } catch (error) { state.deleteError = friendlyError(error); status(state.deleteError, true); }
    finally { state.deleteWorking = false; renderDeleteReview(); renderRows(); }
  }
  function renderQuickPrune(snapshot) {
    const box = el("section", {class: "delete-panel", role: "dialog", "aria-modal": "true", "aria-label": "Confirm prune all"});
    box.style.maxWidth = "700px";
    box.append(el("h2", {}, "Prune all"), el("p", {id: "delete-phase", class: "muted"}, "Phase: " + snapshot.phase),
      el("p", {id: "prune-count"}, snapshot.total + " conversations in this frozen ID set. Selection and search filters are ignored."));
    box.append(el("p", {id: "prune-scope", class: "notice"}, snapshot.scope === "known-ids-only" ?
      "Scope: known IDs only. The list API did not provide a full account list. Other conversations may remain." :
      snapshot.scope === "api-and-known" ? "Scope: API IDs plus known page/cache IDs. Account-wide completeness is unverified." :
      "Scope: the returned API list. Unreturned or hidden account history is not verified."));
    if (snapshot.phase === "awaiting-accept") {
      box.append(el("p", {class: "delete-warning"}, "Accept permanently deletes these conversations without backup, record review or content-change checks. Local restore cannot undo server deletion."));
      const actions = el("div", {class: "row"});
      const accept = button("prune-accept", "Accept", acceptQuickPrune, "danger");
      accept.disabled = state.deleteWorking || !snapshot.canAccept;
      actions.append(button("delete-close", "Cancel", closeDeleteReview), accept); box.append(actions);
    } else if (["preparing", "confirmed", "executing"].includes(snapshot.phase)) {
      box.append(el("p", {id: "prune-progress"}, snapshot.results.length + "/" + snapshot.total + " processed - " + snapshot.accepted + " API accepted."),
        button("delete-close", "Stop after current", closeDeleteReview));
    } else {
      box.append(el("p", {id: "delete-result", class: "status"}, snapshot.accepted + " API accepted; " + snapshot.failed +
        " failed/blocked; " + snapshot.unknown + " uncertain; " + snapshot.notAttempted + " not attempted. No backup was created."));
      if (snapshot.error || state.deleteError) box.append(el("p", {class: "status error"}, snapshot.error || state.deleteError));
      box.append(el("p", {class: "muted"}, "API acceptance is not independent verification that every history view has updated. No automatic retry was sent."),
        button("delete-close", "Close", closeDeleteReview),
        button("delete-results-download", "Download deletion results (JSON)", () => downloadJSON({
          exporterVersion: EXPORTER_VERSION, generatedAt: new Date().toISOString(), review: snapshot,
          logs: core.getLogSnapshot()}, "m365-copilot-" + stamp() + ".delete-results.json")));
    }
    deleteArea.replaceChildren(box);
  }

  async function beginDelete(rows, mode) {
    if (state.mode !== "live" || state.busy) return;
    if (!rows.length) { status("Select at least one live conversation to review for deletion.", true); return; }
    // Never let a failed prune scan display/reuse an older selected-delete session.
    if (state.deleteSession) {
      state.lastDeleteReport = state.deleteSession.snapshot();
      state.deleteSession.cancel();
    }
    state.deleteSession = null;
    const generation = ++state.deleteGeneration;
    state.stop = false; state.deleteError = ""; state.deleteErrorCode = null; state.deletePreviewId = null;
    state.reviewedViews.clear();
    state.deleteWorking = true; setBusy(true);
    state.activeRun = newRun(mode === "backup" ? "backup-before-delete" : "delete-selected");
    deleteArea.hidden = false;
    const initial = el("section", {class: "delete-panel"});
    initial.append(el("h2", {}, mode === "backup" ? "Back up selected, then delete" : "Delete without backup"),
      el("p", {}, "Preparing a fresh deletion review. No delete request has been sent…"),
      button("delete-close", "Cancel review", closeDeleteReview));
    deleteArea.replaceChildren(initial);
    const epoch = state.accountEpoch;
    try {
      const guard = await core.getAccountGuard();
      if (epoch !== state.accountEpoch) throw new Error("The signed-in account changed. Review the new account's list before deleting.");
      if (state.stop) throw new Error("Deletion review was cancelled. No delete request was sent.");
      const session = DeleteCore.createSession({
        getAccountGuard: async () => { await core.assertAccountGuard(guard); return guard; },
        assertAccountGuard: value => core.assertAccountGuard(value),
        fetchConversation: id => core.fetchConversation(id, {shouldStop: () => state.stop || generation !== state.deleteGeneration}),
        createRecord: (raw, summary) => ArchiveCore.createRecord(raw, summary, {
          source: "api", messageCoverage: "unknown",
          warnings: ["Fresh API snapshot captured for deletion review. Attachment bytes and server-side retention are not verified."]}),
        fingerprint: record => ArchiveCore.stableStringify({
          conversationId: record.conversation.conversationId,
          chatName: record.conversation.chatName,
          messages: record.conversation.messages
        }),
        deleteConversation: (id, options) => core.deleteConversation(id, options),
        backup: (records, targets) => writeExport(records, targets.map(target => ({
          id: target.id, key: target.key || "live:" + target.id,
          summary: {conversationId: target.id, chatName: target.summary?.chatName || target.title}
        })), [], "backup", "zip", {run: state.activeRun}),
        onEvent: event => {
          if (generation !== state.deleteGeneration || state.deleteSession !== session) return;
          audit({operation: "DeleteReview", phase: event.stage || event.type, outcome: event.outcome || event.phase || event.type,
            errorCode: event.errorCode, httpStatus: event.httpStatus, postSent: event.postSent, changedSkipped: event.changedSkipped,
            beforeRecordCount: event.beforeRecordCount, afterRecordCount: event.afterRecordCount,
            changedPathCount: event.changedPathCount, diffTruncated: event.diffTruncated,
            titleChanged: event.titleChanged, messagesChanged: event.messagesChanged,
            conversationId: event.conversationId || event.id, recordCount: event.records ?? event.count});
          if (event.type === "progress") {
            progress.max = event.total || 1; progress.value = event.completed || 0;
            progressText.textContent = (event.completed || 0) + "/" + (event.total || 0);
          }
          if (state.deleteSession) renderDeleteReview();
        }
      });
      state.deleteSession = session;
      const scopeWarnings = [
        "Selected-ID scope only. This review is not a fresh complete GetChats listing; it cannot certify account-wide pruning.", ...state.listWarnings];
      const prepared = await session.prepare(rows, {mode, coverage: "unknown", warnings: scopeWarnings});
      if (generation !== state.deleteGeneration) return;
      renderDeleteReview();
      status(prepared.phase === "review" ? "Deletion review is ready. No deletion occurs until both confirmations are complete." :
        prepared.error || "Deletion review ended: " + prepared.phase + ". No deletion was attempted.", prepared.phase === "blocked");
    } catch (error) {
      if (generation !== state.deleteGeneration) return;
      state.deleteError = friendlyError(error); state.deleteErrorCode = error.code || "PREPARATION_FAILED";
      audit({operation: "DeleteReview", phase: "blocked", outcome: "blocked", errorCode: state.deleteErrorCode});
      if (state.deleteSession) renderDeleteReview();
      else {
        const box = el("section", {class: "delete-panel"});
        box.append(el("h2", {}, "Deletion review could not start"),
          el("p", {id: "delete-phase", class: "muted"}, "Phase: blocked"),
          el("p", {class: "status error"}, state.deleteErrorCode + ": " + state.deleteError),
          el("p", {}, "No delete request was sent in this review. Previous approvals cannot be reused."),
          button("delete-close", "Close", closeDeleteReview),
          button("delete-error-logs", "Download logs", downloadLogs));
        if (["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(state.deleteErrorCode)) authRecoveryHelp(box);
        deleteArea.replaceChildren(box);
      }
      status(state.deleteError, true);
    } finally {
      if (generation === state.deleteGeneration) {
        state.deleteWorking = false;
        if (state.deleteSession) renderDeleteReview();
      }
    }
  }
  function closeDeleteReview() {
    if (state.deleteWorking) {
      state.stop = true; state.deleteSession?.cancel();
      status("Stop requested. Waiting for the current read/delete request; no further deletes will be sent.");
      return;
    }
    if (state.deleteSession) {
      const snapshot = state.deleteSession.snapshot();
      state.lastDeleteReport = snapshot;
      if (!["completed", "stopped", "cancelled", "blocked"].includes(snapshot.phase)) state.deleteSession.cancel();
    }
    state.deleteSession = null; state.activeRun = null; state.deleteGeneration++;
    state.deletePreviewId = null; state.reviewedViews.clear(); deleteArea.hidden = true;
    setBusy(false); renderRows();
  }
  async function firstDeleteConfirmation() {
    if (!state.deleteSession || state.deleteWorking) return;
    state.deleteWorking = true; state.deleteError = "";
    try {
      state.deleteSession.confirmFirst();
      renderDeleteReview();
      if (state.deleteSession.snapshot().mode === "backup") {
        status("Preparing the selected conversations' backup ZIP. Deletion remains locked until you save it and confirm step 2.");
        await state.deleteSession.prepareBackup();
      }
    } catch (error) { state.deleteError = friendlyError(error); }
    finally { state.deleteWorking = false; renderDeleteReview(); }
  }
  async function finalDeleteConfirmation() {
    if (!state.deleteSession || state.deleteWorking) return;
    const phrase = shadow.getElementById("delete-phrase")?.value || "";
    const backupSaved = !!shadow.getElementById("delete-backup-saved")?.checked;
    state.deleteWorking = true; state.deleteError = "";
    try {
      const session = state.deleteSession;
      session.confirmFinal({phrase, backupSaved});
      audit({operation: "DeleteReview", phase: "confirmed", outcome: "two-confirmations", requestedCount: session.snapshot().total});
      renderDeleteReview();
      const result = await session.execute({shouldStop: () => state.stop,
        onResult: item => {
          const key = item.key || "live:" + item.conversationId;
          const accepted = item.outcome === "accepted" || item.outcome === "deleted";
          state.rowStatus.set(key, {text: accepted ? "Delete accepted (unverified)" : "Delete stopped",
            error: !accepted, detail: item.error || item.outcome});
          if (accepted) { state.extra.delete(item.conversationId); state.selected.delete(key); }
          refreshSoon(); renderDeleteReview();
        }});
      state.lastDeleteReport = result;
      status("Deletion run ended: " + result.accepted + " accepted by the API; " + result.failed +
        " failed; " + result.unknown + " uncertain; " + result.notAttempted + " not attempted. " +
        "A 2xx response is acceptance, not proof that every history surface has updated. Reload history to inspect remaining chats.",
        result.failed > 0 || result.unknown > 0 || result.notAttempted > 0);
    } catch (error) { state.deleteError = friendlyError(error); status(state.deleteError, true); }
    finally { state.deleteWorking = false; renderDeleteReview(); renderRows(); }
  }
  async function reviewRemaining(snapshot) {
    if (state.deleteWorking) return;
    const rows = remainingReviewRows(snapshot);
    if (!rows.length) return;
    const mode = snapshot.mode === "backup" ? "backup" : "direct";
    closeDeleteReview();
    await beginDelete(rows, mode); // New counts, new approvals, new backup when required; never resumes a POST.
  }
  function renderDeleteReview() {
    const session = state.deleteSession;
    if (!deleteArea || !session) return;
    const snapshot = session.snapshot();
    if (snapshot.mode === "quick-prune") { renderQuickPrune(snapshot); return; }
    const box = el("section", {class: "delete-panel", role: "dialog", "aria-modal": "true", "aria-label": "Review conversation deletion"});
    const header = el("div", {class: "header"});
    header.append(el("h2", {}, snapshot.mode === "backup" ? "Back up selected, then delete" : "Delete without backup"),
      button("delete-close", state.deleteWorking ? "Stop after current" : "Cancel / close", closeDeleteReview));
    box.append(header,
      el("p", {class: "delete-warning"}, "This changes live Copilot history. Local restore cannot put deleted conversations back in the Copilot sidebar."),
      el("p", {id: "delete-phase", class: "muted"}, "Phase: " + snapshot.phase),
      el("p", {id: "delete-summary"}, snapshot.total + " conversations · " + snapshot.totalRecords + " fetched records. " +
        "A record is one messages[] item, including tool/internal records. Every conversation above 10 records needs individual review."));
    box.append(el("p", {class: "muted"}, "On content change: " + (snapshot.changePolicy === "skip" ? "skip that conversation; continue unchanged reviewed items only" : "stop this batch (default)")));
    if (snapshot.warnings?.length) box.append(el("p", {class: "muted"}, snapshot.warnings.join(" ")));
    if (snapshot.error) box.append(el("p", {class: "status error"}, snapshot.error));
    if (state.deleteError) box.append(el("p", {id: "delete-error", class: "status error"}, state.deleteError));
    if (!state.deleteWorking && ["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(snapshot.errorCode || state.deleteErrorCode)) authRecoveryHelp(box);
    const wrap = el("div", {class: "delete-table-wrap"});
    const table = el("table"), head = el("tr"), body = el("tbody");
    for (const text of ["Conversation / ID", "Records", "Review", "Result"]) head.append(el("th", {scope: "col"}, text));
    const thead = el("thead"); thead.append(head); table.append(thead, body);
    for (const target of snapshot.targets) {
      const row = el("tr", {"data-delete-id": target.id});
      const title = el("td"); title.append(el("strong", {}, target.title || target.id), el("small", {class: "record-id"}, target.id));
      const review = el("td");
      if (target.count !== null && target.count !== undefined) {
        const view = button("", "Review records", () => {
          state.reviewedViews.add(target.id); state.deletePreviewId = target.id; renderDeleteReview();
        });
        view.removeAttribute("id"); view.setAttribute("data-review-records", target.id); review.append(view);
      }
      if (target.needsReview) {
        const approved = el("input", {type: "checkbox", "data-approve-delete": target.id,
          "aria-label": "Approve deletion of " + target.id});
        approved.checked = target.approved;
        approved.disabled = snapshot.phase !== "review" || !state.reviewedViews.has(target.id) || state.deleteWorking;
        approved.addEventListener("change", () => { session.approve(target.id, approved.checked); renderDeleteReview(); });
        const label = el("label", {class: "review-approval"}); label.append(approved, document.createTextNode("Reviewed: allow deletion (>10 records)"));
        review.append(label);
      } else if (target.count !== null && target.count !== undefined) review.append(el("small", {class: "muted"}, " No extra approval required (≤10)."));
      const result = el("td", {class: target.error ? "row-error" : ""}, target.error || target.status || "Pending");
      row.append(title, el("td", {class: "number-cell"}, target.count == null ? "Unknown" : target.count), review, result); body.append(row);
    }
    wrap.append(table); box.append(wrap);
    if (state.deletePreviewId) {
      const record = session.getRecord(state.deletePreviewId);
      if (record) {
        const preview = el("details", {class: "delete-preview", open: ""});
        preview.append(el("summary", {}, "All fetched records — " + state.deletePreviewId),
          el("pre", {}, ArchiveCore.toMarkdown(record)));
        box.append(preview);
      }
    }
    const changes = snapshot.targets.filter(target => target.changeEvidence);
    if (changes.length) {
      const details = el("details", {id: "delete-change-details"});
      details.append(el("summary", {}, "Changed fields (no message values) - " + changes.length + " conversation(s)"),
        el("pre", {style: "white-space:pre-wrap;overflow-wrap:anywhere"}, jsonText(changes.map(target => ({conversationId: target.id, ...target.changeEvidence})))));
      box.append(details);
    }
    if (snapshot.phase === "review") {
      const policy = el("input", {id: "delete-skip-changed", type: "checkbox"});
      policy.checked = snapshot.changePolicy === "skip"; policy.disabled = state.deleteWorking;
      policy.addEventListener("change", () => { session.setChangePolicy(policy.checked ? "skip" : "stop"); renderDeleteReview(); });
      const label = el("label"); label.append(policy, document.createTextNode("Skip changed conversations and continue only unchanged reviewed items. Changed items are never deleted without a new review. Authentication/network/account errors still stop the batch."));
      box.append(label);
      const confirm = button("delete-confirm-first", "Confirm 1/2 — I reviewed this exact list", firstDeleteConfirmation, "danger");
      confirm.disabled = state.deleteWorking || !snapshot.canConfirmFirst;
      box.append(el("p", {class: "muted"}, "Review and approve each conversation with more than 10 records before continuing."), confirm);
    } else if (["awaiting-backup", "backing-up"].includes(snapshot.phase)) {
      box.append(el("p", {class: "status"}, "Building the full backup + HTML review ZIP. No delete request has been sent."));
    } else if (snapshot.phase === "final-review") {
      const final = el("div", {class: "delete-final"});
      final.append(el("h3", {}, "Confirmation 2 of 2"));
      if (snapshot.mode === "backup") {
        final.append(el("p", {}, "Download: " + (snapshot.backup?.filename || snapshot.backupReceipt?.filename || "review ZIP")));
        const check = el("input", {id: "delete-backup-saved", type: "checkbox"});
        const label = el("label"); label.append(check, document.createTextNode("I saved and opened the ZIP, and checked backup.json / report.html. Browser download initiation alone does not verify the saved file."));
        final.append(label);
      }
      const phrase = el("input", {id: "delete-phrase", class: "field", type: "text", autocomplete: "off", spellcheck: "false",
        placeholder: snapshot.phrase, "aria-label": "Type " + snapshot.phrase + " to confirm deletion"});
      const submit = button("delete-confirm-final", "Confirm 2/2 — delete " + snapshot.total + " conversations", finalDeleteConfirmation, "danger");
      const validate = () => { submit.disabled = state.deleteWorking || phrase.value !== snapshot.phrase ||
        (snapshot.mode === "backup" && !final.querySelector("#delete-backup-saved")?.checked); };
      phrase.addEventListener("input", validate); final.addEventListener("change", validate);
      final.append(el("p", {}, "Type exactly: " + snapshot.phrase), phrase, submit);
      box.append(final); validate();
    } else if (["completed", "stopped", "cancelled", "blocked"].includes(snapshot.phase)) {
      box.append(el("p", {id: "delete-result", class: "status"}, snapshot.accepted + " API accepted · " + snapshot.failed +
        " failed · " + snapshot.unknown + " uncertain · " + snapshot.notAttempted + " not attempted. " +
        "Accepted requests are not independently verified as removed from every history view."));
      if (snapshot.phase === "blocked") box.append(el("p", {class: "row-error"}, "No delete request was sent. Fix the failed reads or select a different set and start a new review."));
      if (snapshot.skippedChanged) box.append(el("p", {}, snapshot.skippedChanged + " changed conversations were skipped and retained. They are included in the blocked/failed count above."));
      const remaining = remainingReviewRows(snapshot);
      if (remaining.length && ["stopped", "cancelled", "completed"].includes(snapshot.phase)) {
        box.append(button("delete-review-remaining", "New review of " + remaining.length + " remaining/changed items", () => reviewRemaining(snapshot)),
          el("p", {class: "muted"}, "Accepted, failed POST and uncertain outcomes are excluded. All retained items need fresh checks and both confirmations; backup mode creates a new backup."));
      }
      box.append(button("delete-results-download", "Download deletion results (JSON)", () => downloadJSON({
        exporterVersion: EXPORTER_VERSION, generatedAt: new Date().toISOString(), review: snapshot,
        logs: core.getLogSnapshot()}, "m365-copilot-" + stamp() + ".delete-results.json")));
    }
    deleteArea.replaceChildren(box);
  }
  function diagnostics() {
    const report = core.diagnostics();
    previewArea.hidden = false;
    state.preview = null;
    shadow.getElementById("preview-title").textContent = "Diagnostics — no access tokens";
    shadow.getElementById("preview-note").textContent = "If loading still fails, share this diagnostic text and the visible error. Do not share browser storage or Authorization headers.";
    shadow.getElementById("preview-content").textContent = jsonText({
      exporterVersion: EXPORTER_VERSION, mode: state.mode,
      listCoverage: state.listCoverage, ...report
    });
  }
  function installUI() {
    if (document.getElementById("m365ce-backup-root")) return;
    const root = el("div", {id: "m365ce-backup-root"});
    shadow = root.attachShadow({mode: "open"});
    const css = [
      ":host{all:initial;position:relative;z-index:2147483646;font-family:system-ui,-apple-system,Segoe UI,sans-serif;color:#17223c;font-size:14px;line-height:1.45;color-scheme:light}",
      "*{box-sizing:border-box}[hidden]{display:none!important}button,input,select{font:inherit}button{cursor:pointer;border:1px solid #c5d0e3;border-radius:7px;background:white;color:#233452;padding:7px 11px}button:hover{background:#edf3fd}button:disabled{opacity:.5;cursor:default}button:focus-visible,input:focus-visible,select:focus-visible{outline:3px solid #68a5ff;outline-offset:2px}",
      ".primary{background:#215bc2;color:white;border-color:#215bc2}.primary:hover{background:#194b9e}.danger{background:#ae302a;color:white;border-color:#ae302a}.danger:hover{background:#8a211d}.danger-link{color:#a02d28;border-color:#e5c3c0}.float{position:fixed;right:18px;bottom:18px;box-shadow:0 4px 22px #10234f40;z-index:2147483647;padding:12px 18px;font-weight:650}",
      ".backdrop{position:fixed;inset:0;background:#11234866;display:flex;align-items:center;justify-content:center;padding:20px;z-index:2147483647}.backdrop[hidden]{display:none}",
      ".panel{width:min(1260px,100%);max-height:94vh;overflow:auto;border-radius:14px;background:#fff;box-shadow:0 15px 70px #0c1c4b44;padding:22px}",
      ".header,.row,.actions,.tabs{display:flex;align-items:center;gap:10px;flex-wrap:wrap}.header{justify-content:space-between;margin-bottom:10px}.header h1{font-size:22px;margin:0}.version{font-size:12px;color:#596c89}.muted{color:#566782;font-size:12px}.notice{padding:10px 12px;border-radius:7px;background:#edf3fb;color:#30466b;margin:10px 0}.status{white-space:pre-wrap;overflow-wrap:anywhere;background:#f3f6fa;border-left:4px solid #4c7fca;padding:10px 12px;margin:12px 0}.status.error{border-color:#b06a16;background:#fff6e9}",
      ".tabs{margin-top:12px;border-bottom:1px solid #dae1ed;padding-bottom:8px}.tabs [aria-selected=true]{background:#e7efff;border-color:#447dcc;font-weight:650}.spacer{flex:1}.toolbar{margin:10px 0}.toolbar input[type=search]{min-width:220px;flex:1}.field{border:1px solid #c5d0e3;border-radius:6px;padding:7px 9px;background:white;color:#17223c}input[type=number]{width:90px}",
      ".table-wrap{max-height:36vh;overflow:auto;border:1px solid #dce3ee;border-radius:8px}table{width:100%;border-collapse:collapse;table-layout:auto}thead{position:sticky;top:0;background:#f1f5fb;z-index:1}th{text-align:left;font-size:12px;color:#4f617f}th,td{padding:9px 10px;border-bottom:1px solid #e4eaf3;vertical-align:top}.name-cell{min-width:180px;max-width:400px}.name-button{padding:0;background:none;border:0;text-align:left;color:#1656ab;overflow-wrap:anywhere}.record-id{display:block;color:#72809a;font-family:ui-monospace,Consolas,monospace;font-size:10px;overflow-wrap:anywhere;margin-top:3px}.source-cell{font-size:11px;max-width:150px;overflow-wrap:anywhere}.date-cell{font-size:12px;min-width:120px}.number-cell{text-align:right}.row-error{color:#a03d20}.empty{text-align:center;color:#596c89;padding:24px}",
      ".actions{margin:14px 0 8px;padding-top:12px;border-top:1px solid #e1e7f0}.import-row{margin-top:12px}.progress-row{margin-top:10px;display:flex;gap:10px;align-items:center}progress{flex:1;height:12px}.preview{margin-top:14px;border:1px solid #c5d0e3;border-radius:8px;padding:12px;background:#fafcff}.preview[hidden]{display:none}.preview pre{white-space:pre-wrap;overflow-wrap:anywhere;overflow:auto;max-height:42vh;font:12px/1.6 ui-monospace,Consolas,monospace;margin:10px 0}.footer{margin-top:12px;font-size:11px;color:#657690}label{display:inline-flex;gap:6px;align-items:center}.hidden{display:none}",
      ".delete-actions{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:12px 0;padding:12px;border:1px solid #ead6d2;border-radius:8px;background:#fff9f7}.delete-actions .muted{flex-basis:100%}.delete-backdrop{position:fixed;inset:0;background:#17253d99;z-index:2147483647;display:flex;justify-content:center;align-items:center;padding:16px}.delete-panel{width:min(1120px,100%);max-height:95vh;overflow:auto;background:white;border-radius:12px;padding:22px;box-shadow:0 18px 70px #09152c66}.delete-panel h2{margin:0;font-size:21px}.delete-panel h3{margin:0 0 8px}.delete-warning{background:#fff1ee;border-left:4px solid #b6392e;padding:10px 12px;color:#79251e}.delete-table-wrap{max-height:35vh;overflow:auto;border:1px solid #e3d5d2;border-radius:8px;margin:12px 0}.delete-panel td:first-child{min-width:180px;max-width:380px;overflow-wrap:anywhere}.review-approval{display:flex;margin-top:8px;font-size:12px;max-width:280px}.delete-final{padding:16px;background:#fff7f3;border:1px solid #e8c5bc;border-radius:8px;margin-top:14px}.delete-final label{display:flex;align-items:flex-start;margin:12px 0}.delete-final .field{margin-right:10px;min-width:220px}.delete-preview{margin:12px 0}.delete-preview pre{max-height:28vh;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;background:#f3f6fa;padding:12px;font:12px/1.6 ui-monospace,Consolas,monospace}.delete-cell{white-space:nowrap}",
      "@media(max-width:700px){.backdrop{padding:5px}.panel{padding:12px;max-height:98vh}.table-wrap .source-cell,.table-wrap .date-cell,.table-wrap th:nth-child(3),.table-wrap th:nth-child(4){display:none}.header h1{font-size:18px}.table-wrap{max-height:42vh}.delete-table-wrap table,.delete-table-wrap tbody{display:block}.delete-table-wrap thead{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}.delete-table-wrap tr{display:grid;grid-template-columns:minmax(0,1fr) auto}.delete-table-wrap td{min-width:0;overflow-wrap:anywhere}.delete-table-wrap td:nth-child(3),.delete-table-wrap td:nth-child(4){grid-column:1/-1}.delete-table-wrap td:nth-child(2)::before{content:'Records: ';font-weight:600}.delete-table-wrap td:nth-child(4)::before{content:'Result: ';font-weight:600}.delete-table-wrap label{white-space:normal}.delete-panel button{min-height:44px}}"
    ].join("\n");
    installExportStyles(shadow, css);
    const opener = button("open-exporter", "ISC4 · M365 tools", () => open(), "float primary");
    panel = el("div", {class: "backdrop", hidden: true});
    const box = el("section", {class: "panel", role: "dialog", "aria-modal": "true", "aria-label": "ISC4 M365 history tools"});
    const header = el("div", {class: "header"});
    const title = el("div"); title.append(el("h1", {}, "ISC4 Chat Exporter"),
      el("span", {class: "version"}, "v" + EXPORTER_VERSION + " · M365 history tools · minh8356"));
    header.append(title, button("close-exporter", "Close", () => {
      if (deleteArea && !deleteArea.hidden) { closeDeleteReview(); return; }
      panel.hidden = true;
    }, ""));
    const notice = el("p", {class: "notice"}, "Back up raw conversations, then reopen the files to read, search and export them. Restore here means a local archive view; original Copilot server history is not recreated.");
    const network = el("div", {class: "row"});
    network.append(button("load-history", "Load history", loadHistory, "primary"),
      button("check-auth", "Check sign-in (read only)", checkAuthentication),
      button("compare-profiles", "Compare list profiles (read only)", () => compareProfiles()),
      button("test-no-thread", "Test without thread filter (read only)", () => compareProfiles(["no-thread-filter"])),
      button("inspect-list-result", "Inspect list result (local only)", showLocalListResult),
      el("label", {for: "list-profile"}, "List request"),
      (() => {
        const select = el("select", {id: "list-profile", class: "field", "aria-label": "Read-only list request profile"});
        select.append(el("option", {value: "auto"}, "Observed / default"), el("option", {value: "legacy-2.0.3"}, "Original 2.0.3 (compatibility)"), el("option", {value: "no-thread-filter"}, "No threadType (experimental read)"));
        select.value = core.getListProfile();
        select.addEventListener("change", () => {
          if (state.busy) { select.value = core.getListProfile(); return; }
          core.setListProfile(select.value); state.listCoverage = "unknown"; state.listWarnings = [];
          status("Read-only list profile saved for this site. Click Load history to test it. This does not delete or resume any review.");
        });
        return select;
      })(),
      el("label", {for: "max-chats"}, "Max IDs to collect"),
      el("input", {id: "max-chats", class: "field", type: "number", min: 1, max: 10000, value: 500}),
      button("scan-page", "Scan page", scanPage),
      button("add-current", "Add current chat", addCurrent),
      button("diagnostics", "Diagnostics", diagnostics),
      button("download-logs", "Download logs", downloadLogs));
    const browserSessionRow = el("div", {class: "row notice", "aria-label": "Browser session"});
    const sessionButton = button("import-browser-session", "Use browser session token", importBrowserSession);
    sessionButton.setAttribute("aria-describedby", "browser-session-status");
    browserSessionRow.append(sessionButton,
      button("refresh-browser-session", "Check session status (local only)", refreshBrowserSessionStatus),
      el("span", {id: "browser-session-status", role: "status", "aria-live": "polite", "data-state": "waiting"}, browserSessionMessages.waiting),
      el("span", {id: "browser-session-help", class: "muted"}, "The local check does not contact Microsoft or confirm access to your history."));
    statusNode = el("div", {id: "status", class: "status", role: "status", "aria-live": "polite", hidden: true});
    const tabs = el("div", {class: "tabs", role: "tablist"});
    const liveTab = button("live-tab", "Copilot conversations", () => setMode("live"));
    liveTab.setAttribute("role", "tab");
    const archiveTab = button("archive-tab", "Imported archive", () => setMode("archive")); archiveTab.setAttribute("role", "tab");
    tabs.append(liveTab, archiveTab);
    const toolbar = el("div", {class: "row toolbar"});
    selectAll = el("input", {id: "select-all", type: "checkbox"});
    selectAll.addEventListener("change", () => {
      for (const row of visibleRows()) if (selectAll.checked) state.selected.add(row.key); else state.selected.delete(row.key);
      renderRows();
    });
    const selectLabel = el("label"); selectLabel.append(selectAll, document.createTextNode("Select visible"));
    countNode = el("span", {id: "selection-count", class: "muted"});
    filterInput = el("input", {id: "chat-filter", class: "field", type: "search", placeholder: "Search title / ID / imported message text", "aria-label": "Search conversations"});
    filterInput.addEventListener("input", renderRows);
    toolbar.append(selectLabel, countNode, filterInput);
    const tableWrap = el("div", {class: "table-wrap"});
    const table = el("table"), thead = el("thead"), heading = el("tr");
    for (const text of ["", "Conversation", "Source", "Updated", "Records", "Result", ""]) heading.append(el("th", {scope: "col"}, text));
    thead.append(heading); tableBody = el("tbody", {id: "chat-rows"}); table.append(thead, tableBody); tableWrap.append(table);
    const actions = el("div", {class: "actions"});
    formatSelect = el("select", {id: "export-format", class: "field", "aria-label": "Export format"});
    for (const [value, label] of [["backup", "Full backup"], ["json", "Raw Copilot JSON"], ["markdown", "Markdown — all records"], ["markdown-rich", "Markdown — readable (1.0.42)"], ["chatgpt", "ChatGPT JSON — converted"]]) {
      formatSelect.append(el("option", {value}, label));
    }
    outputSelect = el("select", {id: "output-mode", class: "field", "aria-label": "Output mode"});
    outputSelect.append(el("option", {value: "zip"}, "Review ZIP — HTML + logs"),
      el("option", {value: "combined"}, "Combined file — no HTML report"));
    actions.append(formatSelect, outputSelect,
      button("export-selected", "Export selected", () => exportRows(allRows().filter(row => state.selected.has(row.key))), "primary"),
      button("export-visible", "Export visible", () => exportRows(visibleRows(), {scope: "visible"})),
      button("export-all-review", "Export all + review", exportAllReview),
      button("retry-failed", "Retry failed", () => exportRows(allRows().filter(row => state.lastFailures.includes(row.key)))),
      button("stop-export", "Stop after current", () => {
        state.stop = true;
        if (state.deleteSession) state.deleteSession.cancel();
        status("Stopping after the current request. Unprocessed IDs remain reported as not attempted.");
      }));
    const deleteActions = el("div", {class: "delete-actions", hidden: false});
    deleteModeSelect = el("select", {id: "delete-mode", class: "field", "aria-label": "Deletion mode"});
    deleteModeSelect.append(el("option", {value: "backup"}, "Back up selected, then delete"),
      el("option", {value: "direct"}, "Delete without backup"));
    deleteActions.append(deleteModeSelect,
      button("delete-selected", "Review selected for deletion", () => beginDelete(allRows().filter(row => state.selected.has(row.key)), deleteModeSelect.value), "danger-link"),
      button("prune-all", "Prune all", () => beginQuickPrune(), "danger-link"),
      el("span", {class: "muted"}, "Delete selected: review records and confirm twice. Prune all: one Accept, no per-chat review, no content checks and no backup. Prune ignores selection/filter; the confirmation shows its actual scope."));
    deleteArea = el("div", {id: "delete-review", class: "delete-backdrop", hidden: true});
    shadow.append(opener, panel, deleteArea);
    const importRow = el("div", {class: "row import-row"});
    importInput = el("input", {id: "import-files", type: "file", accept: ".json,.md,application/json,text/markdown", multiple: "", hidden: true});
    importInput.addEventListener("change", () => importFiles().catch(error => status(friendlyError(error), true)));
    importRow.append(button("import-button", "Open backup / Restore locally", () => importInput.click()), importInput,
      el("span", {class: "muted"}, "Unzip first and open backup.json. Files remain the source of truth; reopening the tab clears this temporary view."));
    const progressRow = el("div", {class: "progress-row"});
    progress = el("progress", {id: "export-progress", max: 1, value: 0, "aria-label": "Export progress"});
    progressText = el("span", {id: "progress-text", class: "muted"}, "");
    progressRow.append(progress, progressText);
    previewArea = el("section", {class: "preview", hidden: true});
    const previewToolbar = el("div", {class: "row"});
    previewToolbar.append(el("strong", {id: "preview-title"}, "Preview"), el("span", {class: "spacer"}),
      button("preview-markdown", "All records", () => { if (state.preview) shadow.getElementById("preview-content").textContent = ArchiveCore.toMarkdown(state.preview); }),
      button("preview-rich", "Readable", () => { if (state.preview) shadow.getElementById("preview-content").textContent = richMarkdown(state.preview); }),
      button("preview-json", "Raw JSON", () => { if (state.preview) shadow.getElementById("preview-content").textContent = jsonText(state.preview.raw); }),
      button("preview-close", "Close preview", () => { previewArea.hidden = true; }));
    previewArea.append(previewToolbar, el("p", {id: "preview-note", class: "muted"}), el("pre", {id: "preview-content", tabindex: 0}));
    discoveryArea = el("section", {id: "history-recovery", class: "notice", hidden: true});
    box.append(header, notice, network, browserSessionRow, statusNode, discoveryArea, tabs, toolbar, tableWrap, actions,
      el("p", {class: "muted"}, "Review ZIP includes report.html, readable HTML pages, API logs, record statistics, backup.json, raw JSON and both Markdown views. Extract the whole ZIP before opening report.html. Attachments are references only."),
      deleteActions,
      importRow, progressRow, previewArea,
      el("div", {class: "footer"}, "ISC4 Chat Exporter · minh8356. Export is read-only. Selected deletion uses review and two confirmations; prune uses one Accept without content review or backup. Third-party notices are included in the distribution."));
    panel.append(box);
    (document.body || document.documentElement).append(root);
    shadow.getElementById("retry-failed").hidden = true;
    shadow.getElementById("stop-export").disabled = true;
    document.addEventListener("keydown", event => {
      if (event.key === "Escape" && !state.busy && !panel.hidden) { panel.hidden = true; opener.focus(); }
    });
    core.subscribe(event => {
      if (event.type === "reset" || event.type === "account" || event.type === "account-change") {
        state.accountEpoch++;
        showBrowserSessionStatus("account-unverified");
        if (state.activeRun) {
          state.stop = true;
          state.listWarnings = ["The active account changed during this operation. Further requests were stopped."];
        }
        if (state.deleteSession) {
          state.stop = true; state.deleteSession.cancel();
          state.deleteError = "The active account changed. This deletion review has been cancelled.";
          renderDeleteReview();
        }
        clearLivePreview();
        state.extra.clear();
        for (const key of state.selected) if (key.startsWith("live:")) state.selected.delete(key);
        state.rowStatus.clear(); state.listCoverage = "unknown"; state.listComparison = null; state.listEmpty = false;
      }
      refreshSoon();
    });
    renderRows();
  }
  function open() {
    panel.hidden = false;
    const session = refreshBrowserSessionStatus();
    const firstOpen = !state.opened;
    state.opened = true;
    if (firstOpen && !state.accountBlocked) {
      let diagnostics;
      try { diagnostics = core.diagnostics(); } catch { /* Keep the explicit session guidance if credentials are unknown. */ }
      const hasUsableCredentials = diagnostics?.capturedAuthCount > 0 || diagnostics?.usableCacheTokens > 0;
      const needsExplicitSession = ["ready", "rejected", "expired", "account-mismatch", "invalid"].includes(session.state);
      if (!needsExplicitSession || hasUsableCredentials) {
        loadHistory().catch(error => status(friendlyError(error), true));
      }
    }
    if (state.accountBlocked && !state.busy) shadow.getElementById("refresh-browser-session").focus();
    else if (!filterInput.disabled) filterInput.focus();
    else shadow.getElementById("close-exporter").focus();
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", installUI, {once: true});
  else installUI();
  return Object.freeze({zipBlob});
}
