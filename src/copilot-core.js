import { cleanId, canonicalId } from "./data.js";

export const CopilotCore = (() => {
  "use strict";
  const BASE = "https://substrate.office.com/m365Copilot";
  const PROFILE_STORAGE_KEY = "m365ce.listRequestProfile.v1";
  // Read the companion's documented page-origin capture only after an
  // explicit user action. Never copy its chat invocation template/profile.
  const BROWSER_SESSION_STORAGE_KEY = "m365copilot.capture.v1";
  const BROWSER_SESSION_SOURCES = new Set(["websocket-url", "fetch-header", "xhr-header", "msal-cache"]);
  const NATIVE_SESSION_SOURCES = new Set(["websocket", "fetch-header", "xhr-header", "msal-cache"]);
  const RESULT_CODES = new Set(["success", "ok", "succeeded", "unauthorized", "unauthenticated", "accessdenied", "forbidden", "notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired", "error", "failure", "failed", "throttled", "toomanyrequests", "invalidtoken", "tokenexpired", "interactionrequired", "loginrequired", "internalservererror", "unknownerror", "pending", "inprogress", "nocontent", "other", "absent", "multiple"]);
  const DEFAULT_CLIENT = "c0ab8ce9-e9a0-42e7-b064-33d422df41f1";
  const SUBSTRATE_HOSTS = new Set(["substrate.office.com", "substrate.svc.cloud.microsoft"]);
  const AUDIENCES = new Set([...SUBSTRATE_HOSTS].flatMap(host => [`https://${host}`, `https://${host}/sydney`]));
  const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/ig;
  const SAFE_HEADERS = new Set(["authorization", "content-type", "x-anchormailbox", "x-tenant-id", "x-client-application", "x-clientrequestid", "x-routingparameter-sessionkey", "x-scenario", "x-variants"]);
  const CURSORS = ["continuationToken", "nextToken", "skipToken", "pageToken"];
  const ENVELOPES = ["data", "result", "response", "value"];
  const LIST_ENVELOPES = [...ENVELOPES, "d", "body", "getChatsResponse"];
  const LIST_KEYS = ["chats", "conversations", "chatList", "conversationList", "items", "value", "data"];
  const LEGACY_VARIANTS = "feature.EnableLastMessageForGetChats,feature.EnableMRUAgents,feature.EnableHasLoopPages";
  const SHAPE_KEYS = new Set([...LIST_ENVELOPES, ...LIST_KEYS, "conversation", "messages", "result", "status", "statusCode", "value", "error", "errors", "errorCode", "code", "message", "success", "isSuccess", "succeeded", "conversationId", "conversation_id", "chatId", "id", "chatName", "title", "name", "displayName", "hasMore", "hasNextPage", "moreAvailable", "nextLink", "@odata.nextLink", "continuationToken", "nextToken", "skipToken", "pageToken", "totalCount", "count"].map(k => k.toLowerCase()));
  const SHAPE_TYPES = new Set(["object", "array", "string", "number", "boolean", "null", "undefined", "other"]);
  const isObj = v => v !== null && typeof v === "object" && !Array.isArray(v);
  const same = (a, b) => String(a || "").toLowerCase() === String(b || "").toLowerCase();
  const jsonParse = s => { try { return JSON.parse(s); } catch { return null; } };
  const identityKey = v => v?.localAccountId && v?.tenantId ? `${v.localAccountId.toLowerCase()}@${v.tenantId.toLowerCase()}` : null;

  function endpoint(raw, base) {
    try {
      const u = new URL(String(raw), base || BASE);
      if (u.protocol !== "https:" || !SUBSTRATE_HOSTS.has(u.hostname) || u.port || u.username || u.password || u.hash) return null;
      const m = u.pathname.match(/^\/m365Copilot\/(GetChats|GetConversation)$/i);
      if (!m) return null;
      return { url: u, op: m[1].toLowerCase() === "getchats" ? "GetChats" : "GetConversation" };
    } catch { return null; }
  }

  function field(node, ...names) {
    if (!isObj(node)) return undefined;
    for (const name of names) {
      if (Object.prototype.hasOwnProperty.call(node, name)) return node[name];
      const key = Object.keys(node).find(k => k.toLowerCase() === name.toLowerCase());
      if (key !== undefined) return node[key];
    }
    return undefined;
  }

  function envelopeNodes(raw) {
    const queue = [{node: raw, path: "$", parents: [], depth: 0}], out = [], seen = new Set();
    while (queue.length && seen.size < 50) {
      const entry = queue.shift(), node = entry.node;
      if (!isObj(node) || seen.has(node) || entry.depth > 6) continue;
      seen.add(node); out.push(entry);
      for (const key of Object.keys(node)) if (LIST_ENVELOPES.some(k => k.toLowerCase() === key.toLowerCase()) && isObj(node[key])) {
        queue.push({node: node[key], path: entry.path + "." + key.toLowerCase(), parents: [...entry.parents, node], depth: entry.depth + 1});
      }
    }
    return out;
  }

  function normalizeSummary(item, source = "api") {
    if (!isObj(item)) return null;
    const id = ["conversationId", "conversation_id", "chatId", "id"].map(k => cleanId(field(item, k))).find(Boolean);
    if (!id) return null;
    const name = ["chatName", "title", "displayName", "name"].map(k => field(item, k)).find(v => typeof v === "string");
    return {
      conversationId: id,
      chatName: typeof name === "string" ? name : "",
      createTimeUtc: ["createTimeUtc", "createdAt", "createTime"].map(k => field(item, k)).find(v => v != null) ?? null,
      updateTimeUtc: ["updateTimeUtc", "updatedAt", "updateTime"].map(k => field(item, k)).find(v => v != null) ?? null,
      source
    };
  }

  function unwrapList(raw) {
    const candidates = [];
    const add = (items, envelope, path, parents, named) => {
      const normalized = items.map(item => normalizeSummary(item));
      // Generic data/value/items arrays must resemble chat summaries, not
      // arbitrary telemetry, citations or error arrays with an unrelated id.
      const idCount = items.filter((item, i) => normalized[i] && (named ||
        cleanId(field(item, "conversationId", "conversation_id", "chatId")) ||
        typeof field(item, "chatName", "title", "displayName") === "string")).length;
      if (!named && items.length && !idCount) return;
      candidates.push({items, envelope, path, parents, named, idCount,
        invalidItemCount: items.length - idCount});
    };
    if (Array.isArray(raw)) add(raw, raw, "$", [], false);
    for (const entry of envelopeNodes(raw)) for (const key of Object.keys(entry.node)) {
      const lower = key.toLowerCase();
      if (LIST_KEYS.some(k => k.toLowerCase() === lower) && Array.isArray(entry.node[key])) {
        add(entry.node[key], entry.node, entry.path + "." + lower, entry.parents,
          ["chats", "conversations", "chatlist", "conversationlist"].includes(lower));
      }
    }
    if (!candidates.length) return null;
    // Empty placeholder arrays must not mask a populated nested chat list.
    // Do not merge different nonempty scopes into a destructive prune target.
    candidates.sort((a, b) => Number(b.idCount > 0) - Number(a.idCount > 0) ||
      Number(b.items.length > 0) - Number(a.items.length > 0) || Number(b.named) - Number(a.named) || a.path.length - b.path.length);
    const populated = candidates.filter(c => c.idCount > 0);
    const signatures = new Set(populated.map(c => JSON.stringify([...new Set(c.items.map(i => normalizeSummary(i)?.conversationId).filter(Boolean))].sort())));
    return {...candidates[0], candidateCount: candidates.length,
      nonEmptyCandidateCount: candidates.filter(c => c.items.length > 0).length,
      ignoredEmptyArrays: candidates.filter(c => !c.items.length && c !== candidates[0]).length,
      ambiguous: signatures.size > 1};
  }

  // Retain only recognized protocol status enums, never arbitrary result text.
  function resultEvidence(raw) {
    const codes = [], messages = [];
    for (const {node, path} of envelopeNodes(raw)) {
      if (!path.endsWith(".result")) continue;
      const value = field(node, "value", "code", "status");
      if (typeof value === "string") {
        const code = value.trim().toLowerCase();
        codes.push(RESULT_CODES.has(code) && !["other", "absent", "multiple"].includes(code) ? code : "other");
      } else if (value != null) codes.push("other");
      const message = field(node, "message");
      if (typeof message === "string") messages.push(message.length);
    }
    const unique = [...new Set(codes)];
    return {resultStatus: unique.length > 1 ? "multiple" : unique[0] || "absent",
      resultMessagePresent: messages.length > 0,
      resultMessageLength: Math.min(1_000_000, messages.reduce((a, b) => a + b, 0))};
  }

  function applicationResult(raw) {
    let category = null;
    const classify = value => {
      const v = String(value).toLowerCase().replace(/[^a-z0-9]/g, "");
      if (/unauthoriz|unauthentic|authentication|invalidtoken|tokenexpired|invalidsession|loginrequired|interactionrequired|claimsrequired/.test(v) || v === "401") return "authentication";
      if (/forbidden|accessdenied|permissiondenied|notallowed|insufficientprivileges/.test(v) || v === "403") return "authorization";
      if (/throttl|toomanyrequests/.test(v) || v === "429") return "throttled";
      return "application";
    };
    const set = value => { const next = classify(value); if (!category || next === "authentication" || category === "application") category = next; };
    for (const {node, path} of envelopeNodes(raw)) {
      for (const key of ["success", "isSuccess", "succeeded"]) if (field(node, key) === false) set("failed");
      for (const key of ["error", "errors"]) {
        const err = field(node, key);
        if (err != null && err !== false && err !== "" && (!Array.isArray(err) || err.length) && (!isObj(err) || Object.keys(err).length)) {
          set(isObj(err) ? field(err, "code", "errorCode", "statusCode") || "error" : typeof err === "string" ? err : "error");
        }
      }
      for (const key of ["status", "statusCode", "errorCode", ...(path.endsWith(".result") ? ["value", "code"] : [])]) {
        const value = field(node, key);
        if (path.endsWith(".result") && ["value", "code"].includes(key) && typeof value === "string" &&
            ["notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired"].includes(value.trim().toLowerCase())) set(value);
        if (typeof value !== "string" && typeof value !== "number") continue;
        if (String(value) === "" || /^(?:0|ok|success|succeeded|200|201|204)$/i.test(String(value))) continue;
        if (key === "errorCode" || key === "code" && path.endsWith(".result") ||
            typeof value === "number" && value >= 400 || /^\d{3}$/.test(String(value)) && Number(value) >= 400 ||
            /fail|error|denied|forbidden|unauthoriz|unauthentic|invalidtoken|expiredtoken|tokenexpired|throttl|toomanyrequests|notallowed|interactionrequired|loginrequired|claimsrequired/i.test(String(value))) set(value);
      }
      const result = field(node, "result");
      if (typeof result === "string" && /fail|error|denied|forbidden|unauthoriz|invalidtoken|throttl/i.test(result)) set(result);
    }
    return category;
  }

  // Structural diagnostics deliberately omit ALL scalar values, unknown field
  // names, titles, message text, IDs, URLs, tokens, headers and cookie contents.
  function responseShape(raw, depth = 0) {
    const type = raw === null ? "null" : Array.isArray(raw) ? "array" : typeof raw;
    if (type === "array") return {type, length: raw.length,
      ...(depth < 3 && raw.length ? {sample: responseShape(raw[0], depth + 1)} : {})};
    if (type !== "object") return {type: SHAPE_TYPES.has(type) ? type : "other"};
    const keys = Object.keys(raw), known = keys.filter(k => SHAPE_KEYS.has(k.toLowerCase()));
    return {type, otherFieldCount: keys.length - known.length,
      ...(depth < 4 ? {fields: known.slice(0, 30).map(k => ({name: k.toLowerCase(), shape: responseShape(raw[k], depth + 1)}))} : {})};
  }

  function cleanShape(shape, depth = 0) {
    if (!isObj(shape) || !SHAPE_TYPES.has(shape.type) || depth > 5) return {type: "other"};
    const out = {type: shape.type};
    for (const key of ["length", "otherFieldCount"]) if (Number.isSafeInteger(shape[key]) && shape[key] >= 0) out[key] = shape[key];
    if (isObj(shape.sample)) out.sample = cleanShape(shape.sample, depth + 1);
    if (Array.isArray(shape.fields)) out.fields = shape.fields.slice(0, 30).filter(f => isObj(f) && SHAPE_KEYS.has(f.name)).map(f => ({name: f.name, shape: cleanShape(f.shape, depth + 1)}));
    return out;
  }

  function unwrapConversation(raw, expectedId) {
    const queue = [raw], seen = new Set();
    while (queue.length && seen.size < 30) {
      const node = queue.shift();
      if (!isObj(node) || seen.has(node)) continue;
      seen.add(node);
      if (Array.isArray(node.messages)) {
        const id = cleanId(node.conversationId || node.chatId || node.id || expectedId);
        if (!id) return null;
        if (expectedId && id !== expectedId) throw new Error("GetConversation returned a different conversation ID; result was not saved.");
        return node.conversationId ? node : { ...node, conversationId: id };
      }
      for (const key of ["conversation", ...ENVELOPES]) if (isObj(node[key])) queue.push(node[key]);
    }
    return null;
  }

  function idFromUrl(raw, base) {
    try {
      const u = new URL(String(raw), base);
      const path = u.pathname.match(/(?:^|\/)conversation\/([^/]+)(?:\/|$)/i);
      if (path) return cleanId(decodeURIComponent(path[1]));
      for (const key of ["conversationId", "chatId", "cid"]) {
        const id = cleanId(u.searchParams.get(key));
        if (id) return id;
      }
    } catch { /* An unrelated UUID in a URL is never a conversation ID. */ }
    return null;
  }

  function create(env = globalThis, options = {}) {
    const win = env;
    const H = env.Headers || globalThis.Headers;
    const encoder = new (env.TextEncoder || globalThis.TextEncoder)();
    const decoder = new (env.TextDecoder || globalThis.TextDecoder)();
    const cryptoApi = env.crypto || globalThis.crypto;
    const nativeFetch = typeof env.fetch === "function" ? env.fetch.bind(env) : null;
    function exporterFetch(input, init) {
      // The document-start observer may wrap this fetch. Keep exporter reads
      // and deletes out of its credential discovery without adding a header,
      // query parameter, or serializable request field to Microsoft's request.
      Object.defineProperty(init, Symbol.for("isc4.m365.internal-request"), {value: true});
      return nativeFetch(input, init);
    }
    const setTimer = (env.setTimeout || setTimeout).bind(env);
    const clearTimer = (env.clearTimeout || clearTimeout).bind(env);
    const now = () => typeof options.now === "function" ? options.now() : Date.now();
    const listeners = new Set(), summaries = new Map(), conversations = new Map(), templates = new Map();
    const captured = [], restoreHooks = [], audit = [];
    // Rejected credentials stay quarantined for this tab. A later, successful
    // host-page request may revalidate one; a cache rescan cannot do so.
    const rejectedAuth = new Map();
    const opaqueMaxAgeMs = Math.max(30_000, Math.min(900_000, options.opaqueMaxAgeMs ?? 300_000));
    let authEpoch = 0;
    const accountGuards = new Map(), deleteAttempts = new Set(), deletedFromPage = new Set();
    const maxLogEntries = Math.max(100, Math.min(50000, Number(options.maxLogEntries) || 20000));
    let installed = false, identity = null, accountScope = null, fetchHook = null;
    let resolvedIdentitySeen = false, identityUnavailable = false;
    let accountRevision = 0, logSequence = 0, droppedLogs = 0;
    let listProfile = "auto", comparingProfiles = false;
    const localListResults = new Map();
    try {
      const saved = env.localStorage?.getItem(PROFILE_STORAGE_KEY);
      if (["auto", "legacy-2.0.3", "no-thread-filter"].includes(saved)) listProfile = saved;
    } catch { /* Storage can be disabled; keep a session-only choice. */ }
    const diag = { hooksFetch: false, hooksXhr: false, identitySource: null, identityAmbiguous: false, scannedEntries: 0, usableCacheTokens: 0, lastHttpStatus: null, lastErrorCode: null, listCoverage: "unknown", authState: "unknown", authRecoveryNeeded: false, lastAuthOperation: null };
    const emit = event => { for (const fn of listeners) { try { fn(event); } catch { /* Observer must not break the host page. */ } } };
    const warn = (code, message) => { diag.lastErrorCode = code; emit({ type: "warning", code, message }); };
    const uuid = () => cryptoApi.randomUUID();

    // Only these primitive fields ever leave the request layer in a log. Tokens,
    // headers, cookies, query strings and response contents are never accepted.
    function addLog(input = {}) {
      const item = { sequence: ++logSequence, time: new Date(now()).toISOString(), accountRevision };
      const redact = value => String(value)
        .replace(/Bearer\s+\S+/gi, "[redacted]")
        .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted]")
        .replace(/https?:\/\/\S+/gi, "[url omitted]")
        .slice(0, 2048);
      item.kind = ["api", "observation", "pagination", "event"].includes(input.kind) ? input.kind : "event";
      for (const key of ["operation", "method", "outcome", "source", "event", "phase", "scope", "runId", "errorCode", "coverage", "requestProfile", "applicationCategory", "authSource", "requestScenario", "requestThreadType", "requestSource"]) {
        if (typeof input[key] === "string" && /^[a-z0-9 _:-]{1,100}$/i.test(input[key])) item[key] = redact(input[key]);
      }
      if (typeof input.conversationId === "string") item.conversationId = redact(input.conversationId);
      for (const key of ["status", "httpStatus", "durationMs", "attempt", "recordCount", "listCount", "idCount", "uniqueCount", "page", "pages", "requestedCount", "successCount", "failureCount", "fallbackCount", "skippedCount", "retryDelayMs", "candidateCount", "nonEmptyCandidateCount", "ignoredEmptyArrays", "invalidItemCount", "knownIdCount", "beforeRecordCount", "afterRecordCount", "changedPathCount"]) {
        if (Number.isFinite(input[key]) && input[key] >= 0) item[key] = input[key];
      }
      for (const key of ["hasContinuation", "explicitEnd", "verified", "stopped", "challengePresent", "claimsChallenge", "emptyList", "variantsPresent", "observedTemplate", "postSent", "changedSkipped", "diffTruncated", "titleChanged", "messagesChanged"]) {
        if (typeof input[key] === "boolean") item[key] = input[key];
      }
      if (typeof input.listPath === "string" && /^\$(?:\.[a-z]+)*$/.test(input.listPath) && input.listPath.length < 200 &&
          input.listPath.split(".").slice(1).every(k => SHAPE_KEYS.has(k))) item.listPath = input.listPath;
      if (input.responseShape) item.responseShape = cleanShape(input.responseShape);
      if (RESULT_CODES.has(input.resultStatus)) item.resultStatus = input.resultStatus;
      if (typeof input.resultMessagePresent === "boolean") item.resultMessagePresent = input.resultMessagePresent;
      if (Number.isSafeInteger(input.resultMessageLength) && input.resultMessageLength >= 0) item.resultMessageLength = Math.min(1_000_000, input.resultMessageLength);
      if (["auto", "legacy-2.0.3", "no-thread-filter", "host-observed", "exporter-default"].includes(input.requestProfile)) item.requestProfile = input.requestProfile;
      audit.push(Object.freeze(item));
      if (audit.length > maxLogEntries) { audit.shift(); droppedLogs++; }
      return item.sequence;
    }

    function getLogSnapshot({ since = 0 } = {}) {
      const lower = Number.isFinite(Number(since)) ? Number(since) : 0;
      return {
        entries: audit.filter(item => item.sequence > lower).map(item => ({ ...item })),
        dropped: droppedLogs,
        firstSequence: audit[0]?.sequence || 0,
        lastSequence: logSequence,
        accountRevision
      };
    }

    function setAccountScope(key) {
      if (!key || key === accountScope) return;
      const changed = !!accountScope;
      accountScope = key; accountRevision++;
      accountGuards.clear(); deletedFromPage.clear();
      if (changed) {
        summaries.clear(); conversations.clear(); templates.clear(); captured.length = 0; localListResults.clear();
        // A different active account is not proof that a rejected credential
        // became valid. Quarantine survives account switches in this tab.
        authEpoch++;
        diag.authState = "unknown"; diag.authRecoveryNeeded = false; diag.lastAuthOperation = null;
        audit.length = 0; droppedLogs = 0;
        addLog({ kind: "event", event: "account-change", outcome: "guards-invalidated" });
        emit({ type: "account-change" });
        emit({ type: "summaries", chats: [] });
      }
    }

    function makeError(message, code, outcome = "failed", httpStatus = null) {
      const error = new Error(message);
      error.code = code; error.outcome = outcome; error.ambiguous = outcome === "unknown";
      if (httpStatus !== null) error.httpStatus = httpStatus;
      return error;
    }

    function responseStats(op, data, expectedId) {
      const shape = responseShape(data), evidence = resultEvidence(data), applicationCategory = applicationResult(data);
      if (applicationCategory) return {outcome: "application-error", errorCode: applicationCategory === "authentication" ? "API_AUTHENTICATION_ERROR" : "API_APPLICATION_ERROR", applicationCategory, responseShape: shape, ...evidence};
      if (op === "GetChats") {
        const list = unwrapList(data);
        if (!list) return {outcome: "invalid-response", errorCode: "UNRECOGNIZED_LIST", responseShape: shape, ...evidence};
        const nodes = [...list.parents, list.envelope].filter(isObj);
        const hasContinuation = nodes.some(node => field(node, "nextLink", "@odata.nextLink") || CURSORS.some(key => field(node, key)));
        const extra = {...evidence, listCount: list.items.length, idCount: list.idCount, listPath: list.path,
          candidateCount: list.candidateCount, nonEmptyCandidateCount: list.nonEmptyCandidateCount,
          ignoredEmptyArrays: list.ignoredEmptyArrays, invalidItemCount: list.invalidItemCount,
          hasContinuation: !!hasContinuation, emptyList: list.items.length === 0, responseShape: shape,
          explicitEnd: !hasContinuation && nodes.some(node => ["hasMore", "hasNextPage", "moreAvailable"].some(k => field(node, k) === false))};
        if (list.ambiguous) return {...extra, outcome: "invalid-response", errorCode: "AMBIGUOUS_LIST_SHAPE"};
        if (list.invalidItemCount) return {...extra, outcome: "invalid-response", errorCode: "INVALID_LIST_ITEMS"};
        return {...extra, outcome: "success"};
      }
      try {
        const conversation = unwrapConversation(data, expectedId);
        return conversation ? {outcome: "success", recordCount: conversation.messages.length} : {outcome: "invalid-response", errorCode: "UNRECOGNIZED_CONVERSATION", responseShape: shape};
      } catch { return {outcome: "invalid-response", errorCode: "CONVERSATION_ID_MISMATCH", responseShape: shape}; }
    }

    function bytes64(value) {
      let s = String(value).replace(/-/g, "+").replace(/_/g, "/");
      while (s.length % 4) s += "=";
      const str = (env.atob || globalThis.atob)(s);
      return Uint8Array.from(str, c => c.charCodeAt(0));
    }

    function jwtPayload(token) {
      try { return jsonParse(decoder.decode(bytes64(String(token).split(".")[1]))); } catch { return null; }
    }

    function hasAudience(aud) {
      return (Array.isArray(aud) ? aud : [aud]).some(a => typeof a === "string" && AUDIENCES.has(a.replace(/\/+$/, "").toLowerCase()));
    }

    function expiry(value) {
      if (value === null || value === undefined || value === "") return null;
      const n = Number(value);
      if (Number.isFinite(n)) return n < 1e12 ? n * 1000 : n;
      const d = Date.parse(value);
      return Number.isFinite(d) ? d : null;
    }

    function expiryOf(jwt, entry) {
      const values = [expiry(jwt?.exp), expiry(entry?.expiresOn), expiry(entry?.expires_on), expiry(entry?.expiresAt)].filter(Number.isFinite);
      return values.length ? Math.min(...values) : null;
    }

    function readIdentity() {
      const candidates = new Map();
      const add = (node, source, score) => {
        if (!isObj(node)) return;
        const oid = cleanId(node.objectId || node.oid || node.localAccountId);
        const tid = cleanId(node.tenantId || node.tid || node.realm);
        if (!oid || !tid) return;
        const c = { localAccountId: oid, tenantId: tid, userPrincipalName: node.userPrincipalName || node.upn || node.preferred_username || node.username || node.email || null, clientId: cleanId(node.clientId), source, score };
        const key = identityKey(c);
        if (!candidates.has(key) || candidates.get(key).score < score) candidates.set(key, c);
      };
      try { add(jsonParse(env.document?.getElementById("identity")?.textContent || ""), "identity-element", 100); } catch { /* Not exposed in this page build. */ }
      try {
        const seen = new WeakSet();
        let visited = 0;
        const walk = (node, path = "", depth = 0) => {
          if (!node || typeof node !== "object" || depth > 12 || visited++ > 6000 || seen.has(node)) return;
          seen.add(node);
          const rank = /activeaccount|currentuser|signedinuser|identity/i.test(path) ? 70 : /user|account/i.test(path) ? 50 : 20;
          add(node, "router-hydration", rank);
          for (const key of Object.keys(node)) { try { walk(node[key], `${path}.${key}`, depth + 1); } catch { /* Getter or proxy. */ } }
        };
        walk(env.__staticRouterHydrationData);
      } catch { /* Page state can be unavailable. */ }
      const ranked = [...candidates.values()].sort((a, b) => b.score - a.score);
      diag.identityAmbiguous = ranked.length > 1 && ranked[0].score === ranked[1].score;
      const result = !diag.identityAmbiguous ? ranked[0] || null : null;
      diag.identitySource = result?.source || null;
      return result;
    }

    function refreshIdentity() {
      identity = readIdentity();
      const key = identityKey(identity);
      if (!key) {
        if (resolvedIdentitySeen && !identityUnavailable) {
          // Suspend once, before notifying observers: UI refreshes may call
          // back into this function while the page identity is still missing.
          identityUnavailable = true;
          accountRevision++; authEpoch++;
          accountGuards.clear(); deletedFromPage.clear();
          summaries.clear(); conversations.clear(); templates.clear(); localListResults.clear();
          diag.authState = "identity-unverified";
          diag.lastErrorCode = diag.identityAmbiguous ? "AMBIGUOUS_ACCOUNT" : "ACCOUNT_UNVERIFIED";
          addLog({kind: "event", event: "identity-unavailable", outcome: "guards-invalidated"});
          emit({type: "account-change"});
          emit({type: "summaries", chats: []});
        }
        return identity;
      }
      resolvedIdentitySeen = true;
      if (identityUnavailable) {
        identityUnavailable = false;
        // Responses started while the identity was suspended also belong to
        // the old context, even if the same account becomes visible again.
        accountRevision++; authEpoch++;
        accountGuards.clear();
        diag.authState = diag.authRecoveryNeeded ? "authentication-required" : "unknown";
        if (["ACCOUNT_UNVERIFIED", "AMBIGUOUS_ACCOUNT"].includes(diag.lastErrorCode)) diag.lastErrorCode = null;
      }
      setAccountScope(key);
      return identity;
    }

    function matchIdentity(candidate, active) {
      if (!active) return true;
      if (candidate.localAccountId && !same(candidate.localAccountId, active.localAccountId)) return false;
      if (candidate.tenantId && !same(candidate.tenantId, active.tenantId)) return false;
      if (!candidate.localAccountId && candidate.userPrincipalName && active.userPrincipalName && !same(candidate.userPrincipalName, active.userPrincipalName)) return false;
      return !!(candidate.localAccountId || (candidate.userPrincipalName && active.userPrincipalName));
    }

    function safeHeaders(input) {
      const out = {};
      try { for (const [key, value] of new H(input || {})) if (SAFE_HEADERS.has(key.toLowerCase())) out[key.toLowerCase()] = value; } catch { /* Invalid host request headers. */ }
      return out;
    }

    function routingHeaders(input) {
      const headers = safeHeaders(input);
      delete headers.authorization;
      return headers;
    }

    function credentialUsable(candidate) {
      return candidate && !rejectedAuth.has(candidate.token) &&
        (candidate.expiresAt !== null ? candidate.expiresAt > now() + 30_000 :
          now() - candidate.seenAt < opaqueMaxAgeMs);
    }

    function rejectAuth(auth, op, response, code = "HTTP_401") {
      if (!auth?.token) return;
      // Epochs reject late successes from requests started before the 401.
      rejectedAuth.set(auth.token, { epoch: ++authEpoch });
      for (let i = captured.length - 1; i >= 0; i--) if (captured[i].token === auth.token) captured.splice(i, 1);
      diag.authState = "authentication-required";
      diag.authRecoveryNeeded = true; diag.lastAuthOperation = op;
      diag.lastErrorCode = "AUTHENTICATION_REQUIRED";
      const challenge = response?.headers?.get?.("WWW-Authenticate") || "";
      addLog({kind: "event", operation: op, event: "auth-rejected", outcome: "quarantined",
        errorCode: code, challengePresent: !!challenge, claimsChallenge: /insufficient_claims|\bclaims\s*=/i.test(challenge)});
    }

    function authenticationRequired(op) {
      diag.authState = "authentication-required"; diag.authRecoveryNeeded = true;
      diag.lastErrorCode = "AUTHENTICATION_REQUIRED";
      if (op) diag.lastAuthOperation = op;
      // No reviewed deletion may resume after an unresolved authentication error.
      accountGuards.clear();
      addLog({kind: "event", operation: op || "Authentication", event: "authentication-required", outcome: "blocked", errorCode: "AUTHENTICATION_REQUIRED"});
      emit({type: "auth-required", operation: op});
      return makeError((op ? op + ": " : "") + "Microsoft rejected authentication (HTTP 401). " +
        "The rejected token will not be reused. Close this review, open a conversation in Copilot " +
        "(sign in again if prompted), then use Check sign-in. Start a NEW deletion review; no delete is retried automatically.",
        "AUTHENTICATION_REQUIRED", "failed", 401);
    }

    function candidateFromCapture(headers) {
      const token = /^Bearer\s+(.+)$/i.exec(headers.authorization || "")?.[1];
      if (!token) return null;
      const jwt = jwtPayload(token);
      if (jwt?.aud && !hasAudience(jwt.aud)) return null;
      const expiresAt = expiryOf(jwt);
      if (expiresAt !== null && expiresAt <= now() + 30_000) return null;
      const anchor = /^Oid:([^@]+)@([^@]+)$/i.exec(headers["x-anchormailbox"] || "");
      const active = refreshIdentity();
      if (identityUnavailable || diag.identityAmbiguous) return null;
      const oid = cleanId(jwt?.oid || anchor?.[1] || headers["x-routingparameter-sessionkey"]);
      const tid = cleanId(jwt?.tid || anchor?.[2] || headers["x-tenant-id"]);
      if (jwt?.oid && anchor?.[1] && !same(jwt.oid, anchor[1])) return null;
      if (jwt?.tid && anchor?.[2] && !same(jwt.tid, anchor[2])) return null;
      if (jwt?.tid && headers["x-tenant-id"] && !same(jwt.tid, headers["x-tenant-id"])) return null;
      const upn = jwt?.preferred_username || jwt?.upn || (!anchor && headers["x-anchormailbox"]) || null;
      const result = { token, localAccountId: oid, tenantId: tid, userPrincipalName: upn, headers, source: "observed-successful-request", expiresAt, seenAt: now() };
      if (active && (oid || upn) && !matchIdentity(result, active)) return null;
      if (!oid && active) result.localAccountId = active.localAccountId;
      if (!tid && active) result.tenantId = active.tenantId;
      return result;
    }

    function browserSessionCandidate() {
      const active = refreshIdentity();
      if (diag.identityAmbiguous || !active || !identityKey(active)) {
        throw makeError("Open the intended signed-in M365 Copilot account first. Browser-session import requires a verified active account.", "ACCOUNT_UNVERIFIED");
      }
      let profile, nativeSession = null, diagnosticOnly = false, source = "browser-session-native";
      const nativeProfile = session => ({accessToken: session.token,
        tokenSource: session.source === "websocket" ? "websocket-url" : session.source,
        origin: session.origin, capturedAt: Number.isFinite(session.capturedAt) ? new Date(session.capturedAt).toISOString() : "",
        claims: {oid: session.oid, tid: session.tid}});
      try {
        const session = typeof env.__ISC4_M365_SESSION__ === "function"
          ? env.__ISC4_M365_SESSION__({oid: active.localAccountId, tid: active.tenantId}) : null;
        if (session != null) {
          // MAIN-world data remains untrusted. Apply the same independent
          // identity, resource and lifetime checks to native and companion data.
          nativeSession = session;
          profile = nativeProfile(session);
        }
      } catch { throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab and open a Copilot chat.", "BROWSER_SESSION_UNAVAILABLE"); }
      if (!profile) {
        source = "browser-session-companion";
        let raw;
        try { raw = env.localStorage?.getItem(BROWSER_SESSION_STORAGE_KEY); }
        catch { throw makeError("The M365 page session is not accessible. Reload the signed-in M365 tab and try again.", "BROWSER_SESSION_UNAVAILABLE"); }
        if (typeof raw !== "string" || !raw || raw.length > 256_000) {
          // A different cached account is useful only for sign-in guidance.
          // Independently validate this unselected record below, then forbid
          // import even if an untrusted accessor changes its account response.
          try { nativeSession = typeof env.__ISC4_M365_SESSION__ === "function" ? env.__ISC4_M365_SESSION__() : null; }
          catch { throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab.", "BROWSER_SESSION_UNAVAILABLE"); }
          if (nativeSession == null) {
            throw makeError("No recent browser session was captured. Reload this M365 tab after installing ISC4, open a Copilot chat, send a message, then try again.", "BROWSER_SESSION_MISSING");
          }
          diagnosticOnly = true; source = "browser-session-native";
          try { profile = nativeProfile(nativeSession); }
          catch { throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab.", "BROWSER_SESSION_UNAVAILABLE"); }
        } else profile = jsonParse(raw);
      }
      if (!isObj(profile) || typeof profile.accessToken !== "string" || profile.accessToken.length < 40 || profile.accessToken.length > 16_384 ||
          !BROWSER_SESSION_SOURCES.has(profile.tokenSource) || nativeSession && (!isObj(nativeSession) || !NATIVE_SESSION_SOURCES.has(nativeSession.source))) {
        throw makeError("The captured M365 browser session is incomplete or has an unsupported capture source.", "BROWSER_SESSION_INVALID");
      }
      let pageUrl;
      try { pageUrl = new URL(env.location?.href); }
      catch { throw makeError("The current M365 page is invalid.", "BROWSER_SESSION_INVALID"); }
      const supportedPage = ["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"].includes(pageUrl.hostname);
      if (!supportedPage || pageUrl.protocol !== "https:" || pageUrl.port || pageUrl.username || pageUrl.password || profile.origin !== pageUrl.origin) {
        throw makeError("The captured session does not match this M365 Copilot tab.", "BROWSER_SESSION_SCOPE_MISMATCH");
      }

      // A JWT carries its resource/account claims and can come from a successful
      // HTTP request or the page's token cache. It does not need a chat socket.
      // If a companion supplies a socket, still validate every part of it.
      let socketAccount = null;
      if (!nativeSession && profile.endpoint != null && profile.endpoint !== "") {
        let endpointUrl, path;
        try {
          endpointUrl = new URL(profile.endpoint);
          path = decodeURIComponent(endpointUrl.pathname).match(/^\/m365Copilot\/Chathub(?:V2)?\/([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})@([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})\/?$/i);
        } catch { throw makeError("The captured M365 chat endpoint is invalid.", "BROWSER_SESSION_INVALID"); }
        if (endpointUrl.protocol !== "wss:" || !SUBSTRATE_HOSTS.has(endpointUrl.hostname) || endpointUrl.port ||
            endpointUrl.username || endpointUrl.password || endpointUrl.hash ||
            [...endpointUrl.searchParams.keys()].some(key => /token|authorization|cookie/i.test(key)) || !path) {
          throw makeError("The captured session's chat endpoint is outside the protected M365 scope.", "BROWSER_SESSION_SCOPE_MISMATCH");
        }
        socketAccount = {oid: cleanId(path[1]), tid: cleanId(path[2])};
      }
      const token = profile.accessToken;
      const jwt = /^[\w-]+\.[\w-]+\.[\w-]+$/.test(token) ? jwtPayload(token) : null;
      const accountId = value => typeof value === "string" && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(value) ? value : null;
      const oid = accountId(nativeSession ? nativeSession.oid : socketAccount?.oid || jwt?.oid);
      const tid = accountId(nativeSession ? nativeSession.tid : socketAccount?.tid || jwt?.tid);
      const storedClaims = isObj(profile.claims) ? profile.claims : {};
      if (!oid || !tid || identityKey(active) !== identityKey({localAccountId: oid, tenantId: tid}) ||
          storedClaims.oid != null && !same(cleanId(storedClaims.oid), oid) || storedClaims.tid != null && !same(cleanId(storedClaims.tid), tid)) {
        throw makeError("The captured session belongs to a different M365 Copilot account. Nothing was imported.", "BROWSER_SESSION_ACCOUNT_MISMATCH");
      }
      const capturedAt = typeof profile.capturedAt === "string" ? Date.parse(profile.capturedAt) : NaN;
      if (!Number.isFinite(capturedAt) || capturedAt > now() + 30_000 || now() - capturedAt >= opaqueMaxAgeMs) {
        throw makeError("The captured M365 session is stale. Reload this signed-in M365 tab, open a Copilot chat to establish a fresh connection, then retry the import.", "BROWSER_SESSION_EXPIRED");
      }

      let expiresAt = null;
      if (jwt) {
        expiresAt = expiryOf(jwt);
        if (!isObj(jwt) || !hasAudience(jwt.aud) || !cleanId(jwt.oid) || !cleanId(jwt.tid) ||
            !same(cleanId(jwt.oid), oid) || !same(cleanId(jwt.tid), tid) ||
            typeof jwt.exp !== "number" || !Number.isFinite(jwt.exp) || expiresAt === null || expiresAt <= now() + 30_000 ||
            jwt.nbf !== undefined && (typeof jwt.nbf !== "number" || !Number.isFinite(jwt.nbf) || expiry(jwt.nbf) > now() + 30_000) ||
            storedClaims.aud != null && !hasAudience(storedClaims.aud) ||
            storedClaims.exp != null && expiry(storedClaims.exp) !== expiresAt) {
          throw makeError("The captured token has the wrong resource, account, or expiry for ISC4's M365 history requests.", "BROWSER_SESSION_TOKEN_REJECTED");
        }
      } else {
        // An encrypted JWE has no readable resource/account/expiry claims.
        // Native opaque credentials must come from an actually opened ChatHub;
        // a companion must supply its confirmed, allowed socket endpoint.
        if (profile.tokenSource !== "websocket-url" || !nativeSession && (profile.endpointConfirmed !== true || !socketAccount)) {
          throw makeError("An encrypted M365 session requires a confirmed Copilot chat socket.", "BROWSER_SESSION_INVALID");
        }
        let header;
        try { header = jsonParse(decoder.decode(bytes64(token.split(".")[0]))); } catch { header = null; }
        const key = token.split(".")[1];
        const supportedKey = header?.alg === "dir" && key === "" || ["RSA-OAEP", "RSA-OAEP-256"].includes(header?.alg) && /^[\w-]+$/.test(key || "");
        if (!/^ey[\w-]+\.[\w-]*\.[\w-]+\.[\w-]+\.[\w-]+$/.test(token) ||
            !supportedKey ||
            !["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"].includes(header?.enc) ||
            storedClaims.oid && !same(cleanId(storedClaims.oid), oid) ||
            storedClaims.tid && !same(cleanId(storedClaims.tid), tid)) {
          throw makeError("The captured M365 token format is not supported by ISC4.", "BROWSER_SESSION_TOKEN_REJECTED");
        }
      }

      const principal = jwt?.preferred_username || jwt?.upn || storedClaims.upn;
      const candidate = {token, localAccountId: oid, tenantId: tid,
        userPrincipalName: typeof principal === "string" ? principal : null,
        headers: {}, source, expiresAt, seenAt: capturedAt};
      if (rejectedAuth.has(token)) {
        throw makeError("This M365 session was already rejected and cannot be reused. Capture a fresh Copilot session.", "BROWSER_SESSION_REJECTED");
      }
      if (diagnosticOnly) {
        throw makeError("No recent browser session was captured for the selected M365 account. Open its Copilot chat and retry.", "BROWSER_SESSION_MISSING");
      }
      return candidate;
    }

    function browserSessionStatus() {
      // Readiness performs the same independent validation as explicit import,
      // but never accepts credentials, logs a profile, or makes a request.
      try {
        const candidate = browserSessionCandidate();
        return {state: "ready", source: candidate.source === "browser-session-native" ? "native" : "companion"};
      } catch (error) {
        const states = {
          ACCOUNT_UNVERIFIED: "account-unverified",
          BROWSER_SESSION_ACCOUNT_MISMATCH: "account-mismatch",
          BROWSER_SESSION_EXPIRED: "expired",
          BROWSER_SESSION_REJECTED: "rejected",
          BROWSER_SESSION_INVALID: "invalid",
          BROWSER_SESSION_SCOPE_MISMATCH: "invalid",
          BROWSER_SESSION_TOKEN_REJECTED: "invalid",
          BROWSER_SESSION_UNAVAILABLE: "unavailable"
        };
        if (Object.hasOwn(states, error?.code)) return {state: states[error.code], code: error.code};
        if (error?.code === "BROWSER_SESSION_MISSING") {
          try {
            const native = typeof env.__ISC4_M365_SESSION_STATUS__ === "function" ? env.__ISC4_M365_SESSION_STATUS__() : null;
            // A ready hint without a validated candidate is never readiness.
            if (["waiting", "expired", "unavailable"].includes(native?.state)) return {state: native.state};
            return {state: typeof env.__ISC4_M365_SESSION__ === "function" ? "waiting" : "unavailable"};
          } catch { /* Only a fixed state can leave the untrusted page boundary. */ }
        }
        return {state: "unavailable"};
      }
    }

    function importBrowserSession() {
      const candidate = browserSessionCandidate();
      if (!acceptAuth(candidate)) {
        throw makeError("The browser session or active account changed. Capture a fresh Copilot session and retry.", "BROWSER_SESSION_REJECTED");
      }
      addLog({kind: "event", operation: "GetChats", event: "browser-session-imported", outcome: "in-memory-only", source: candidate.source});
      return {source: candidate.source, expiresAt: candidate.expiresAt, accountVerified: true};
    }

    function acceptAuth(candidate, {operation, hostRequest = false, startedEpoch = -1} = {}) {
      if (!candidate || identityUnavailable || diag.identityAmbiguous) return false;
      const rejected = rejectedAuth.get(candidate.token);
      if (rejected && (!hostRequest || startedEpoch < rejected.epoch)) return false;
      if (rejected) rejectedAuth.delete(candidate.token);
      const key = identityKey(candidate);
      setAccountScope(key);
      const existing = captured.findIndex(c => c.token === candidate.token);
      const previous = existing >= 0 ? captured[existing] : null;
      const operations = new Set(previous?.operations || []);
      if (operation) operations.add(operation);
      if (existing >= 0) captured.splice(existing, 1);
      captured.push({...candidate, operations: [...operations]});
      diag.authState = candidate.source === "exporter-successful-request" ? "request-success" : candidate.source.startsWith("browser-session-") ? "session-imported" : "observed-success"; diag.authRecoveryNeeded = false;
      if (captured.length > 8) captured.shift();
      emit({ type: "auth", source: candidate.source });
      return true;
    }

    function addSummary(item, source) {
      const next = normalizeSummary(item, source);
      if (!next) return;
      // Old sidebar links may linger after a successful deletion response. A
      // later API response can still reintroduce the ID if the server retains it.
      if (deletedFromPage.has(next.conversationId) && ["page-link", "current-url"].includes(source)) return;
      const prev = summaries.get(next.conversationId);
      if (prev) {
        // DOM labels are lower-confidence than API titles and must not overwrite them.
        if (["page-link", "current-url"].includes(source) && !["page-link", "current-url"].includes(prev.source)) {
          next.chatName = prev.chatName || next.chatName;
          next.source = prev.source;
        }
        if (!next.chatName) next.chatName = prev.chatName;
        if (next.createTimeUtc === null) next.createTimeUtc = prev.createTimeUtc;
        if (next.updateTimeUtc === null) next.updateTimeUtc = prev.updateTimeUtc;
      }
      summaries.set(next.conversationId, next);
    }

    function observe(meta, data, observation = null) {
      const ep = endpoint(meta.url, env.location?.href);
      if (!ep || String(meta.method || "GET").toUpperCase() !== "GET") return;
      const auth = candidateFromCapture(meta.headers);
      if (identityUnavailable || diag.identityAmbiguous || observation && meta.accountRevision !== accountRevision) return;
      // A successful response with account-mismatched auth must not contaminate the archive.
      if (meta.headers.authorization && !auth) return;
      const request = jsonParse(ep.url.searchParams.get("request") || "{}") || {};
      // HTTP 200 with a business error or an unrelated body is not proof of a
      // successful authenticated Copilot read and cannot seed request templates.
      const stats = responseStats(ep.op, data, request.conversationId);
      if (stats.outcome !== "success") {
        if (observation) addLog({kind: "observation", operation: ep.op, method: "GET",
          status: observation.status, durationMs: observation.durationMs, source: observation.source, ...stats});
        return;
      }
      if (auth && !observation) {
        // Exporter reads can confirm acceptance, but cannot renew the lifetime
        // of an opaque credential captured earlier in this tab.
        const previous = captured.find(candidate => candidate.token === auth.token);
        if (auth.expiresAt === null && previous) auth.seenAt = previous.seenAt;
        auth.source = "exporter-successful-request";
        // A synthetic request profile must not become default headers for other reads.
        auth.headers = {...auth.headers}; delete auth.headers["x-scenario"]; delete auth.headers["x-variants"];
      }
      if (auth && !acceptAuth(auth, {operation: ep.op, hostRequest: !!observation, startedEpoch: meta.authEpoch ?? -1})) return;
      if (observation) addLog({
        kind: "observation", operation: ep.op, method: "GET",
        status: observation.status, durationMs: observation.durationMs, source: observation.source,
        ...(ep.op === "GetConversation" ? { conversationId: cleanId(request.conversationId) } : {}),
        ...responseStats(ep.op, data, request.conversationId)
      });
      if (observation) {
      const previous = templates.get(ep.op);
      const observedCursors = new Set(previous?.cursorFields || []);
      for (const key of CURSORS) if (Object.prototype.hasOwnProperty.call(request, key)) observedCursors.add(key);
      const initialRequest = { ...request };
      for (const key of CURSORS) delete initialRequest[key];
      const templateUrl = new URL(ep.url);
      templateUrl.searchParams.delete("request");
      let continuationPage = CURSORS.some(key => request[key] !== undefined && request[key] !== null && request[key] !== "");
      const pagingKey = key => /^(?:cursor|continuationToken|nextToken|skipToken|pageToken|\$skiptoken|page|pageNumber|pageIndex|offset|skip|\$skip)$/i.test(key);
      for (const [key, value] of [...templateUrl.searchParams]) {
        if (!pagingKey(key)) continue;
        if (!/^(?:0|1)?$/.test(value) || !/^page/i.test(key) && value !== "0") continuationPage = true;
        templateUrl.searchParams.delete(key);
      }
      for (const key of Object.keys(initialRequest)) {
        if (!pagingKey(key)) continue;
        const value = String(initialRequest[key] ?? "");
        if (!/^(?:0|1)?$/.test(value) || !/^page/i.test(key) && value !== "0") continuationPage = true;
        delete initialRequest[key];
      }
      // A captured second page must not become the starting point for the next backup.
      const retainBase = ep.op === "GetChats" && continuationPage && previous;
      templates.set(ep.op, {
        url: retainBase ? previous.url : templateUrl.href,
        request: retainBase ? previous.request : initialRequest,
        headers: routingHeaders(meta.headers),
        cursorFields: [...observedCursors],
        initialPageObserved: !continuationPage || !!previous?.initialPageObserved,
        accountScope, provenance: "host-observed"
      });
      }
      if (ep.op === "GetChats") {
        const list = unwrapList(data);
        if (!list) return;
        for (const item of list.items) addSummary(item, "observed-list");
        emit({ type: "summaries", chats: [...summaries.values()] });
      } else {
        try {
          const conv = unwrapConversation(data, request.conversationId);
          if (!conv) return;
          conversations.set(conv.conversationId, data);
          addSummary(conv, "observed-conversation");
          emit({ type: "conversation", conversationId: conv.conversationId, conversation: data });
          emit({ type: "summaries", chats: [...summaries.values()] });
        } catch { warn("CONVERSATION_ID_MISMATCH", "A response did not match its requested conversation ID."); }
      }
    }

    function fetchMeta(input, init) {
      const url = typeof input === "string" || input instanceof URL ? String(input) : input?.url;
      if (!endpoint(url, env.location?.href)) return null;
      const method = init?.method ?? input?.method ?? "GET";
      if (String(method).toUpperCase() !== "GET") return null;
      refreshIdentity();
      // Fetch init.headers replaces Request headers, rather than merging them.
      const headers = safeHeaders(init?.headers !== undefined ? init.headers : input?.headers);
      return { url, method, headers, authEpoch, accountRevision };
    }

    function logObservationFailure(meta, status, started, outcome, source, errorCode) {
      const target = endpoint(meta.url, env.location?.href);
      if (!target || String(meta.method || "GET").toUpperCase() !== "GET") return;
      const request = jsonParse(target.url.searchParams.get("request") || "{}");
      if (status === 401) {
        const candidate = candidateFromCapture(meta.headers);
        if (candidate) rejectAuth(candidate, target.op);
      }
      addLog({
        kind: "observation", operation: target.op, method: "GET", status,
        durationMs: Math.max(0, now() - started), outcome, source, errorCode,
        ...(target.op === "GetConversation" ? { conversationId: cleanId(request?.conversationId) } : {})
      });
    }

    function installHooks() {
      if (installed) return;
      installed = true;
      if (nativeFetch) {
        const previous = env.fetch;
        fetchHook = function (input, init) {
          const meta = fetchMeta(input, init);
          const started = now();
          let pending;
          try { pending = Reflect.apply(previous, this, arguments); }
          catch (error) {
            if (meta) logObservationFailure(meta, null, started, "network-error", "fetch", "NETWORK_ERROR");
            throw error;
          }
          if (meta) Promise.resolve(pending).then(response => {
            if (!response?.ok) { logObservationFailure(meta, response?.status, started, "http-error", "fetch", "HTTP_ERROR"); return; }
            // Do not consume or delay the host page's response body.
            try {
              response.clone().json().then(data => observe(meta, data, {
                status: response.status, durationMs: Math.max(0, now() - started), source: "fetch"
              })).catch(() => logObservationFailure(meta, response.status, started, "invalid-response", "fetch", "UNREADABLE_JSON"));
            } catch { logObservationFailure(meta, response.status, started, "invalid-response", "fetch", "BODY_UNAVAILABLE"); }
          }).catch(() => logObservationFailure(meta, null, started, "network-error", "fetch", "NETWORK_ERROR"));
          return pending;
        };
        env.fetch = fetchHook;
        diag.hooksFetch = true;
        restoreHooks.push(() => { if (env.fetch === fetchHook) env.fetch = previous; });
      }
      const proto = env.XMLHttpRequest?.prototype;
      if (proto && proto.open && proto.send && proto.setRequestHeader) {
        const oldOpen = proto.open, oldSend = proto.send, oldHeader = proto.setRequestHeader, states = new WeakMap();
        const open = function (method, url) {
          states.set(this, { method, url: String(url), headers: {} });
          return Reflect.apply(oldOpen, this, arguments);
        };
        const header = function (name, value) {
          const result = Reflect.apply(oldHeader, this, arguments);
          const state = states.get(this), key = String(name).toLowerCase();
          if (state && SAFE_HEADERS.has(key)) state.headers[key] = state.headers[key] ? `${state.headers[key]}, ${value}` : String(value);
          return result;
        };
        const send = function () {
          const state = states.get(this);
          if (state && endpoint(state.url, env.location?.href) && String(state.method).toUpperCase() === "GET") refreshIdentity();
          const meta = state ? {...state, headers: {...state.headers}, authEpoch, accountRevision} : null;
          const started = now();
          let finished = false;
          if (meta && endpoint(meta.url, env.location?.href)) this.addEventListener("load", () => {
            if (finished) return;
            finished = true;
            if (this.status < 200 || this.status >= 300) { logObservationFailure(meta, this.status, started, "http-error", "xhr", "HTTP_ERROR"); return; }
            try {
              const data = this.responseType === "json" ? this.response : this.responseType === "" || this.responseType === "text" ? jsonParse(this.responseText) : null;
              if (data) observe(meta, data, { status: this.status, durationMs: Math.max(0, now() - started), source: "xhr" });
              else logObservationFailure(meta, this.status, started, "invalid-response", "xhr", "UNREADABLE_JSON");
            } catch { logObservationFailure(meta, this.status, started, "invalid-response", "xhr", "BODY_UNAVAILABLE"); }
          }, { once: true });
          if (meta && endpoint(meta.url, env.location?.href)) for (const event of ["error", "abort", "timeout"]) this.addEventListener(event, () => {
            if (finished) return;
            finished = true;
            logObservationFailure(meta, this.status, started, "network-error", "xhr", event === "timeout" ? "TIMEOUT" : event === "abort" ? "ABORTED" : "NETWORK_ERROR");
          }, { once: true });
          return Reflect.apply(oldSend, this, arguments);
        };
        proto.open = open; proto.setRequestHeader = header; proto.send = send;
        diag.hooksXhr = true;
        restoreHooks.push(() => { if (proto.open === open) proto.open = oldOpen; if (proto.send === send) proto.send = oldSend; if (proto.setRequestHeader === header) proto.setRequestHeader = oldHeader; });
      }
    }

    function storageEntries() {
      const entries = [];
      for (const name of ["localStorage", "sessionStorage"]) {
        try {
          const store = env[name];
          for (let i = 0; store && i < Math.min(store.length, 6000); i++) {
            const key = store.key(i);
            // Companion captures must pass explicit origin/account/freshness
            // checks; never let them masquerade as generic MSAL cache entries.
            if (key === BROWSER_SESSION_STORAGE_KEY) continue;
            const raw = store.getItem(key);
            if (typeof raw !== "string" || raw.length < 10 || raw.length > 2_000_000) continue;
            const value = jsonParse(raw);
            if (value !== null) entries.push({ key, value, storage: name });
          }
        } catch { /* Storage can be unavailable by policy. */ }
      }
      diag.scannedEntries = entries.length;
      return entries;
    }

    async function encryptionKey() {
      try {
        const text = String(env.document?.cookie || "").split(";").map(v => v.trim()).find(v => v.startsWith("msal.cache.encryption="));
        if (!text) return null;
        const cookie = jsonParse(decodeURIComponent(text.slice(text.indexOf("=") + 1)));
        if (!cookie?.key) return null;
        return await cryptoApi.subtle.importKey("raw", bytes64(cookie.key), "HKDF", false, ["deriveKey"]);
      } catch { return null; }
    }

    async function decryptedEntry(payload, key, clientId) {
      const derived = await cryptoApi.subtle.deriveKey({ name: "HKDF", salt: bytes64(payload.nonce), hash: "SHA-256", info: encoder.encode(clientId) }, key, { name: "AES-GCM", length: 256 }, false, ["decrypt"]);
      const plain = await cryptoApi.subtle.decrypt({ name: "AES-GCM", iv: new Uint8Array(12) }, derived, bytes64(payload.data));
      return jsonParse(decoder.decode(plain));
    }

    function cacheCandidate(entry, cacheKey) {
      if (!isObj(entry)) return null;
      const type = String(entry.credentialType || entry.credential_type || "").toLowerCase();
      if (!type.startsWith("accesstoken")) return null;
      if (/refreshtoken|idtoken/i.test(cacheKey) && !/accesstoken/i.test(cacheKey)) return null;
      const token = entry.secret || entry.accessToken;
      if (typeof token !== "string" || !token) return null;
      const jwt = jwtPayload(token);
      const target = String(entry.target || entry.scopes || "");
      if (jwt?.aud ? !hasAudience(jwt.aud) : !(/https:\/\/(?:substrate\.office\.com|substrate\.svc\.cloud\.microsoft)\/sydney(?:\/|\s|$)/i.test(target) && type.startsWith("accesstoken"))) return null;
      const expiresAt = expiryOf(jwt, entry);
      if (expiresAt !== null && expiresAt <= now() + 30_000) return null;
      // Unverifiable cache tokens without expiry are not silently treated as fresh.
      if (expiresAt === null) return null;
      const oid = cleanId(jwt?.oid || entry.localAccountId || entry.local_account_id);
      const tid = cleanId(jwt?.tid || entry.realm || entry.tenantId);
      if (jwt?.tid && entry.realm && !same(jwt.tid, entry.realm)) return null;
      if (jwt?.oid && entry.localAccountId && !same(jwt.oid, entry.localAccountId)) return null;
      // homeAccountId belongs to the home tenant and is not a resource-tenant OID.
      if (!oid || !tid) return null;
      const audienceValues = Array.isArray(jwt?.aud) ? jwt.aud : [jwt?.aud];
      const sydneyAudience = audienceValues.some(aud => typeof aud === "string" && AUDIENCES.has(aud.replace(/\/+$/, "").toLowerCase()) && /\/sydney\/*$/i.test(aud));
      return { token, localAccountId: oid, tenantId: tid, userPrincipalName: jwt?.preferred_username || jwt?.upn || entry.username || null,
        headers: {}, source: "browser-cache", expiresAt, seenAt: 0, audienceRank: sydneyAudience ? 2 : jwt?.aud ? 0 : 1 };
    }

    async function scanCache(active) {
      const entries = storageEntries();
      const clients = new Set([DEFAULT_CLIENT]);
      if (active?.clientId) clients.add(active.clientId);
      const indexedContexts = new Map();
      for (const entry of entries) {
        const match = /^msal(?:\.\d+)?\.token\.keys\.(.+)$/.exec(entry.key);
        if (match && cleanId(match[1])) {
          clients.add(match[1]);
          for (const key of Array.isArray(entry.value?.accessToken) ? entry.value.accessToken : []) if (typeof key === "string") indexedContexts.set(key, match[1]);
        }
        if (typeof entry.value?.clientId === "string") clients.add(entry.value.clientId);
        if (/accesstoken/i.test(entry.key)) for (const match of entry.key.match(GUID) || []) clients.add(match);
      }
      const key = await encryptionKey();
      const candidates = [];
      for (const entry of entries) {
        let parsed = entry.value;
        if (isObj(parsed) && parsed.nonce && parsed.data) {
          if (!key) continue;
          const contexts = [...new Set([indexedContexts.get(entry.key), parsed.clientId, ...clients].filter(Boolean))].slice(0, 32);
          parsed = null;
          for (const clientId of contexts) {
            try { parsed = await decryptedEntry(entry.value, key, clientId); if (parsed) break; } catch { /* A different MSAL client context. */ }
          }
        }
        const c = cacheCandidate(parsed, entry.key);
        if (c && matchIdentity(c, active)) candidates.push(c);
      }
      diag.usableCacheTokens = candidates.length;
      return candidates;
    }

    async function getAuth(authOptions = {}) {
      const active = refreshIdentity();
      const revision = accountRevision;
      const expectedScope = authOptions.expectedScope || identityKey(active) || accountScope;
      if (diag.identityAmbiguous) {
        diag.lastErrorCode = "AMBIGUOUS_ACCOUNT";
        throw makeError("The active account is ambiguous. Open a conversation in the intended Copilot account before retrying.", "AMBIGUOUS_ACCOUNT");
      }
      if (identityUnavailable) {
        diag.lastErrorCode = "ACCOUNT_UNVERIFIED";
        throw makeError("The active Copilot account can no longer be verified. Open the intended signed-in account and start a new review before retrying.", "ACCOUNT_UNVERIFIED");
      }
      const eligible = c => c.token !== authOptions.excludeToken && credentialUsable(c) && matchIdentity(c, active) &&
        (!expectedScope || identityKey(c) === expectedScope);
      const usable = captured.filter(eligible);
      // Prefer a token actually accepted by this operation. A token captured for
      // another read is a fallback, not proof that it works for this operation.
      usable.sort((a, b) => Number(b.operations?.includes(authOptions.operation)) - Number(a.operations?.includes(authOptions.operation)) || b.seenAt - a.seenAt);
      if (usable.length && !authOptions.forceCache) return {...usable[0], headers: {...usable[0].headers}};
      const scanned = await scanCache(active);
      refreshIdentity();
      if (revision !== accountRevision) throw makeError("The active account changed during authentication. Start again.", "ACCOUNT_CHANGED");
      const candidates = scanned.filter(eligible);
      const accounts = new Set(candidates.map(identityKey));
      if (!active && !expectedScope && accounts.size > 1) {
        diag.lastErrorCode = "AMBIGUOUS_ACCOUNT";
        throw makeError("Multiple signed-in accounts were found. Open a conversation in the intended Copilot account, then retry.", "AMBIGUOUS_ACCOUNT");
      }
      candidates.sort((a, b) => b.audienceRank - a.audienceRank || b.expiresAt - a.expiresAt);
      if (!candidates.length) {
        if (diag.authRecoveryNeeded) throw authenticationRequired(authOptions.operation);
        diag.lastErrorCode = "NO_USABLE_AUTH";
        throw makeError("No current Substrate access token matches this Copilot account. Open or refresh a conversation in Copilot, wait for it to load, then use Check sign-in. Captured conversations can still be exported.", "NO_USABLE_AUTH");
      }
      const result = candidates[0];
      setAccountScope(identityKey(result));
      diag.authState = "cache-candidate";
      emit({type: "auth", source: result.source});
      return result;
    }

    async function guardedAuth(handle) {
      const saved = accountGuards.get(handle);
      if (!saved) throw makeError("The account review expired or changed. Start a new deletion review.", "ACCOUNT_GUARD_INVALID");
      let auth;
      try { auth = await getAuth({expectedScope: saved.scope}); }
      catch (error) { throw makeError("The reviewed account can no longer be authenticated. Refresh Copilot and start a new deletion review.", error.code || diag.lastErrorCode || "AUTH_UNAVAILABLE", "failed", error.httpStatus ?? null); }
      const active = refreshIdentity();
      if (diag.identityAmbiguous || !accountGuards.has(handle) || saved.revision !== accountRevision ||
          saved.scope !== accountScope || identityKey(auth) !== saved.scope ||
          (active && identityKey(active) !== saved.scope)) {
        throw makeError("The signed-in account changed. Deletion was blocked; start a new review.", "ACCOUNT_CHANGED");
      }
      return auth;
    }

    async function getAccountGuard() {
      const auth = await getAuth();
      const active = refreshIdentity(), scope = identityKey(auth);
      if (diag.identityAmbiguous || !scope || scope !== accountScope || (active && identityKey(active) !== scope)) {
        throw makeError("The active account could not be identified safely for deletion. Open the intended Copilot account and retry.", "ACCOUNT_UNVERIFIED");
      }
      for (const [handle, saved] of accountGuards) if (saved.scope === scope && saved.revision === accountRevision) return handle;
      const handle = uuid();
      accountGuards.set(handle, { scope, revision: accountRevision });
      return handle;
    }

    async function assertAccountGuard(handle) { await guardedAuth(handle); return true; }

    function deleteBodyFailure(body, conversationId) {
      if (body === false) return "DELETE_APPLICATION_ERROR";
      if (body === null || body === true) return null;
      if (!isObj(body) && !Array.isArray(body)) return typeof body === "string" && /^(?:success|ok)$/i.test(body) ? null : "DELETE_UNRECOGNIZED_RESPONSE";
      const queue = [body], seen = new Set();
      while (queue.length && seen.size < 60) {
        const node = queue.shift();
        if (!node || typeof node !== "object" || seen.has(node)) continue;
        seen.add(node);
        if (Array.isArray(node)) { queue.push(...node.slice(0, 100)); continue; }
        for (const key of ["success", "isSuccess", "succeeded", "deleted"]) if (node[key] === false) return "DELETE_APPLICATION_ERROR";
        for (const key of ["error", "errors", "failure", "failures", "failedConversationIds"]) {
          const value = node[key];
          if (value && (!Array.isArray(value) || value.length)) return "DELETE_APPLICATION_ERROR";
        }
        if (Number.isFinite(node.deletedCount) && node.deletedCount < 1) return "DELETE_APPLICATION_ERROR";
        for (const key of ["status", "statusCode", "value", "result"]) {
          if (typeof node[key] === "string" && /^(?:failed|failure|error|denied|forbidden|unauthorized)$/i.test(node[key])) return "DELETE_APPLICATION_ERROR";
          if (["status", "statusCode"].includes(key) && Number.isFinite(node[key]) && node[key] >= 400) return "DELETE_APPLICATION_ERROR";
        }
        if (node.errorCode && !/^(?:0|ok|success)$/i.test(String(node.errorCode))) return "DELETE_APPLICATION_ERROR";
        for (const key of ["deletedConversationIds", "conversationIdsDeleted", "deletedIds"]) {
          if (Array.isArray(node[key]) && (node[key].length !== 1 || node[key][0] !== conversationId)) return "DELETE_ID_MISMATCH";
        }
        for (const key of ["data", "result", "response", "results", "value"]) if (node[key] && typeof node[key] === "object") queue.push(node[key]);
      }
      return null;
    }

    function canAttemptDelete(id) {
      refreshIdentity();
      return !!accountScope && !!cleanId(id) && !deleteAttempts.has(accountScope + "\u0000" + canonicalId(id));
    }
    async function deleteConversation(id, { accountGuard, shouldStop } = {}) {
      const checkStop = () => {
        if (shouldStop?.() === true) throw Object.assign(makeError("Deletion cancelled before a delete request was sent.", "CANCELLED"), {postSent: false});
      };
      checkStop();
      const conversationId = cleanId(id);
      if (!conversationId) throw makeError("Invalid conversation ID.", "INVALID_ID");
      if (!nativeFetch) throw makeError("This browser does not provide fetch.", "FETCH_UNAVAILABLE");
      let auth;
      try { auth = await guardedAuth(accountGuard); }
      catch (error) { error.postSent = false; addLog({ kind: "event", operation: "DeleteConversation", conversationId, outcome: "blocked", errorCode: error.code || "AUTH_UNAVAILABLE" }); throw error; }
      checkStop();
      const attemptKey = accountScope + "\u0000" + canonicalId(conversationId);
      if (deleteAttempts.has(attemptKey)) {
        throw Object.assign(makeError("A delete request for this conversation was already sent in this account session. Check its server state before a new review after refreshing the page.", "DELETE_ALREADY_ATTEMPTED"), {postSent: false});
      }
      const revision = accountRevision;
      const headers = requestHeaders(auth, "DeleteConversation");
      // The supplied 2.0.3 delete protocol uses this scenario. Read-only
      // GetChats variants are not a supported delete fallback strategy.
      headers["x-scenario"] = "OfficeWebIncludedCopilot";
      delete headers["x-variants"];
      const request = { conversationIdsToDelete: [conversationId], source: "officeweb", traceId: uuid() };
      const Controller = env.AbortController || globalThis.AbortController;
      const controller = new Controller();
      const started = now();
      let response, logged = false;
      const logAttempt = (outcome, errorCode) => {
        if (logged) return;
        logged = true;
        // A late old-account response must not contaminate the new account log.
        if (revision !== accountRevision) { addLog({ kind: "event", event: "previous-account-request-ended", operation: "DeleteConversation", outcome }); return; }
        addLog({ kind: "api", operation: "DeleteConversation", method: "POST", source: "exporter", conversationId,
          status: response?.status, durationMs: Math.max(0, now() - started), attempt: 1, outcome, errorCode, verified: false });
      };
      // Record before calling fetch: synchronous errors and lost responses may
      // still mean the request reached Microsoft. Never replay automatically.
      checkStop();
      const active = refreshIdentity(), savedGuard = accountGuards.get(accountGuard);
      if (identityUnavailable || diag.identityAmbiguous || !savedGuard || savedGuard.revision !== accountRevision ||
          savedGuard.scope !== accountScope || identityKey(auth) !== savedGuard.scope ||
          active && identityKey(active) !== savedGuard.scope) {
        throw Object.assign(makeError("The signed-in account changed before deletion. Start a new review.", "ACCOUNT_CHANGED"), {postSent: false});
      }
      const timeout = setTimer(() => controller.abort(), options.timeoutMs ?? 25_000);
      deleteAttempts.add(attemptKey);
      try {
        response = await exporterFetch(`${BASE}/DeleteConversation`, {
          method: "POST", headers, body: JSON.stringify(request), signal: controller.signal, redirect: "error"
        });
        diag.lastHttpStatus = response.status;
        if (!response.ok) {
          if (response.status === 401) {
            rejectAuth(auth, "DeleteConversation", response);
            logAttempt("http-error", "AUTHENTICATION_REQUIRED");
            throw authenticationRequired("DeleteConversation");
          }
          const unknown = response.status >= 500 || response.status === 408;
          logAttempt(unknown ? "unknown" : "http-error", `HTTP_${response.status}`);
          throw makeError(`DeleteConversation returned HTTP ${response.status}. ${unknown ? "The deletion outcome is unknown; check the conversation in Copilot before trying again." : "No automatic retry was sent."}`, `HTTP_${response.status}`, unknown ? "unknown" : "failed", response.status);
        }
        let body = null;
        if (![204, 205].includes(response.status)) {
          let text;
          try { text = await response.text(); }
          catch {
            logAttempt("unknown", "DELETE_BODY_UNREADABLE");
            throw makeError("Microsoft accepted the HTTP request but its response could not be read. The deletion outcome is unknown; no retry was sent.", "DELETE_BODY_UNREADABLE", "unknown", response.status);
          }
          if (text.trim()) {
            try { body = JSON.parse(text); }
            catch {
              logAttempt("unknown", "DELETE_UNREADABLE_JSON");
              throw makeError("Microsoft returned an unrecognized delete response. The deletion outcome is unknown; no retry was sent.", "DELETE_UNREADABLE_JSON", "unknown", response.status);
            }
          }
        }
        const failure = deleteBodyFailure(body, conversationId);
        if (failure) {
          const unknown = failure !== "DELETE_APPLICATION_ERROR";
          logAttempt(unknown ? "unknown" : "application-error", failure);
          throw makeError(unknown ? "The delete response did not identify a trustworthy result. Check the conversation in Copilot; no retry was sent." : "Microsoft returned an application error for deletion. No automatic retry was sent.", failure, unknown ? "unknown" : "failed", response.status);
        }
        refreshIdentity();
        logAttempt("accepted");
        const result = { conversationId, httpStatus: response.status, outcome: "accepted", verified: false };
        if (revision === accountRevision) {
          summaries.delete(conversationId); conversations.delete(conversationId); deletedFromPage.add(conversationId);
          emit({ type: "deleted", ...result });
          emit({ type: "summaries", chats: [...summaries.values()] });
        }
        return result;
      } catch (error) {
        if (error.code) { error.postSent = true; throw error; }
        logAttempt("unknown", controller.signal.aborted ? "DELETE_TIMEOUT" : "DELETE_NETWORK_ERROR");
        throw Object.assign(makeError(controller.signal.aborted ? "The delete request timed out. Its outcome is unknown; check Copilot before trying again. No automatic retry was sent." : "The delete request lost its response. Its outcome is unknown; check Copilot before trying again. No automatic retry was sent.", controller.signal.aborted ? "DELETE_TIMEOUT" : "DELETE_NETWORK_ERROR", "unknown", response?.status ?? null), {postSent: true});
      } finally { clearTimer(timeout); }
    }

    function activeListProfile() {
      return ["legacy-2.0.3", "no-thread-filter"].includes(listProfile) ? listProfile : templates.get("GetChats")?.accountScope === accountScope ? "host-observed" : "exporter-default";
    }

    function buildUrl(op, fields = {}) {
      const legacy = op === "GetChats" && ["legacy-2.0.3", "no-thread-filter"].includes(listProfile);
      const stored = templates.get(op);
      const template = !legacy && stored?.accountScope === accountScope ? stored : null;
      const u = new URL(template?.url || `${BASE}/${op}`);
      // Preserve a host request exactly except for count, trace and cursor fields.
      // Injecting threadType/source into an observed request can change its scope.
      const defaults = op === "GetChats" ? {source: "officeweb", threadType: "webchat"} : {source: "officeweb"};
      const request = {...(template ? template.request : defaults)};
      // Diagnostic only: do not guess another threadType or treat this as all-account scope.
      if (op === "GetChats" && listProfile === "no-thread-filter") delete request.threadType;
      for (const [name, value] of Object.entries({...fields, traceId: uuid().replace(/-/g, "")})) {
        const key = Object.keys(request).find(k => k.toLowerCase() === name.toLowerCase()) || name;
        request[key] = value;
      }
      for (const key of CURSORS) if (!Object.prototype.hasOwnProperty.call(fields, key)) delete request[key];
      u.searchParams.set("request", JSON.stringify(request));
      if (legacy) u.searchParams.set("variants", LEGACY_VARIANTS);
      return u;
    }

    function requestHeaders(auth, op) {
      const out = { "content-type": "application/json", "x-scenario": "OfficeWeb", "x-client-application": "M365CopilotChat" };
      if (auth.localAccountId && auth.tenantId) {
        out["x-anchormailbox"] = `Oid:${auth.localAccountId}@${auth.tenantId}`;
        out["x-routingparameter-sessionkey"] = auth.localAccountId;
        out["x-tenant-id"] = auth.tenantId;
      }
      const operationTemplate = templates.get(op);
      const scopedOperationHeaders = operationTemplate && operationTemplate.accountScope === identityKey(auth) ? operationTemplate.headers : null;
      // Successful GetChats and GetConversation requests can use different
      // scenarios/variants. A same-account operation template is more specific
      // than the most recently observed request's common headers.
      Object.assign(out, routingHeaders(auth.headers), routingHeaders(scopedOperationHeaders));
      // Cache auth has not validated any previously observed routing headers.
      // Rebuild them from the selected token's resource-tenant identity.
      if (auth.source === "browser-cache" && auth.localAccountId && auth.tenantId) {
        out["x-anchormailbox"] = `Oid:${auth.localAccountId}@${auth.tenantId}`;
        out["x-routingparameter-sessionkey"] = auth.localAccountId;
        out["x-tenant-id"] = auth.tenantId;
      }
      out.authorization = `Bearer ${auth.token}`;
      out["x-clientrequestid"] = uuid().replace(/-/g, "");
      return out;
    }

    function retryDelay(response, attempt) {
      const raw = response.headers?.get?.("Retry-After");
      if (raw) {
        const n = Number(raw);
        const ms = Number.isFinite(n) ? Math.max(0, n * 1000) : Math.max(0, Date.parse(raw) - now());
        if (Number.isFinite(ms)) return ms;
      }
      return 1000 * (2 ** attempt);
    }

    async function requestJson(url, op, context = {}) {
      if (!nativeFetch) throw new Error("This browser does not provide fetch.");
      const target = endpoint(url, env.location?.href);
      if (!target || target.op !== op) throw new Error("Rejected a continuation URL outside the expected Microsoft endpoint.");
      const request = jsonParse(target.url.searchParams.get("request") || "{}");
      const details = {
        kind: "api", operation: op, method: "GET", source: "exporter", page: context.page,
        ...(op === "GetConversation" ? { conversationId: cleanId(request?.conversationId) } : {})
      };
      const checkStop = () => {
        if (context.shouldStop?.()) throw makeError("Operation stopped before another read request.", "CANCELLED");
      };
      checkStop();
      let auth, reselected = false;
      try { auth = await getAuth({operation: op}); }
      catch (error) { addLog({ kind: "event", operation: op, outcome: "blocked", errorCode: diag.lastErrorCode || "AUTH_UNAVAILABLE" }); throw error; }
      const requestScope = identityKey(auth), requestRevision = accountRevision;
      const maxRetries = options.maxRetries ?? 2;
      let attemptNumber = 0;
      for (let attempt = 0; attempt <= maxRetries; attempt++) {
        checkStop();
        refreshIdentity();
        if (requestRevision !== accountRevision || requestScope !== identityKey(auth)) {
          addLog({ kind: "event", operation: op, outcome: "blocked", errorCode: "ACCOUNT_CHANGED" });
          throw makeError("The signed-in account changed during the request. Start the operation again.", "ACCOUNT_CHANGED");
        }
        const headers = requestHeaders(auth, op);
        if (op === "GetChats" && ["legacy-2.0.3", "no-thread-filter"].includes(listProfile)) {
          headers["x-scenario"] = "OfficeWebIncludedCopilot";
          headers["x-variants"] = LEGACY_VARIANTS;
        }
        details.authSource = auth.source;
        details.requestProfile = op === "GetChats" ? activeListProfile() : templates.has(op) ? "host-observed" : "exporter-default";
        details.observedTemplate = details.requestProfile === "host-observed";
        details.requestScenario = ["OfficeWeb", "OfficeWebIncludedCopilot"].includes(headers["x-scenario"]) ? headers["x-scenario"] : "other";
        details.requestThreadType = field(request, "threadType") === "webchat" ? "webchat" : field(request, "threadType") == null ? "absent" : "other";
        details.requestSource = field(request, "source") === "officeweb" ? "officeweb" : field(request, "source") == null ? "absent" : "other";
        details.variantsPresent = !!(target.url.searchParams.get("variants") || headers["x-variants"]);
        details.requestedCount = field(request, "MaxReturnedChatsCount");
        details.knownIdCount = summaries.size;
        const Controller = env.AbortController || globalThis.AbortController;
        const controller = new Controller();
        const timeout = setTimer(() => controller.abort(), options.timeoutMs ?? 25_000);
        const started = now();
        let response, logged = false;
        attemptNumber++;
        const logAttempt = (outcome, extra = {}) => {
          if (logged) return;
          logged = true;
          if (requestRevision !== accountRevision) return;
          addLog({ ...details, status: response?.status, attempt: attemptNumber, durationMs: Math.max(0, now() - started), outcome, ...extra });
        };
        try {
          response = await exporterFetch(target.url.href, { method: "GET", headers, signal: controller.signal, redirect: "error" });
          diag.lastHttpStatus = response.status;
          if (response.status === 401) {
            rejectAuth(auth, op, response);
            logAttempt("auth-rejected", {errorCode: "HTTP_401"});
            clearTimer(timeout);
            checkStop();
            if (reselected) throw authenticationRequired(op);
            reselected = true;
            const failedToken = auth.token;
            try {
              // One alternate credential only, same account. This is cache/
              // observation selection, NOT an OAuth/MSAL token renewal.
              auth = await getAuth({excludeToken: failedToken, operation: op, expectedScope: requestScope});
            } catch (error) {
              if (error.code === "ACCOUNT_CHANGED" || error.code === "AMBIGUOUS_ACCOUNT") throw error;
              if (error.code === "AUTHENTICATION_REQUIRED") throw error;
              throw authenticationRequired(op);
            }
            addLog({kind: "event", operation: op, event: "auth-reselect", outcome: "retry-once", source: auth.source});
            attempt--;
            continue;
          }
          if ([429, 500, 502, 503, 504].includes(response.status) && attempt < maxRetries) {
            const delay = retryDelay(response, attempt);
            if (delay > (options.maxRetryDelayMs ?? 30_000)) {
              logAttempt("http-error", { errorCode: "RETRY_DELAY_EXCEEDED", retryDelayMs: delay });
              throw makeError(`Microsoft requested a longer retry delay (HTTP ${response.status}). Try again later.`, "RETRY_DELAY_EXCEEDED", "failed", response.status);
            }
            logAttempt("retry", { errorCode: `HTTP_${response.status}`, retryDelayMs: delay });
            clearTimer(timeout);
            await new Promise(resolve => setTimer(resolve, options.retryDelayOverrideMs ?? delay));
            checkStop();
            continue;
          }
          if (!response.ok) {
            logAttempt("http-error", { errorCode: `HTTP_${response.status}` });
            throw makeError(`${op} failed with HTTP ${response.status}${response.status === 403 ? ": this account or policy does not permit this request" : ""}.`, `HTTP_${response.status}`, "failed", response.status);
          }
          let data;
          try { data = await response.json(); }
          catch {
            logAttempt("invalid-response", { errorCode: "UNREADABLE_JSON" });
            throw makeError(`${op} returned an unreadable JSON response.`, "UNREADABLE_JSON", "failed", response.status);
          }
          refreshIdentity();
          if (requestRevision !== accountRevision) throw makeError("The signed-in account changed while the response was loading. The old account response was discarded.", "ACCOUNT_CHANGED");
          if (op === "GetChats") {
            const cleanLocal = value => typeof value === "string" ? value
              .replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]")
              .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]")
              .slice(0, 4000) : null;
            const result = field(data, "result");
            localListResults.set(activeListProfile(), {
              requestProfile: activeListProfile(), httpStatus: response.status,
              requestThreadType: field(request, "threadType") == null ? "absent" : "present",
              resultValue: cleanLocal(field(result, "value")),
              resultMessage: cleanLocal(field(result, "message")),
              capturedAt: new Date(now()).toISOString()
            });
          }
          const stats = responseStats(op, data, request?.conversationId);
          logAttempt(stats.outcome, stats);
          if (stats.outcome !== "success") {
            diag.lastErrorCode = stats.errorCode || "INVALID_RESPONSE";
            if (stats.errorCode === "API_AUTHENTICATION_ERROR") {
              rejectAuth(auth, op, response, "API_AUTHENTICATION_ERROR"); accountGuards.clear();
              throw makeError(op + " returned HTTP " + response.status + " but its JSON reports an authentication error. No deletion was sent by this read. Open Copilot itself, complete sign-in and start a new review.", "API_AUTHENTICATION_ERROR", "failed", response.status);
            }
            throw makeError(op + " returned HTTP " + response.status + " but " +
              (stats.outcome === "application-error" ? "its JSON reports an API error (" + stats.applicationCategory + ")." : "its list/message structure is not safe to use.") +
              " Download logs for the structural diagnosis. The response was not treated as an empty successful history.", stats.errorCode || "INVALID_RESPONSE", "failed", response.status);
          }
          observe({url: target.url.href, method: "GET", headers}, data);
          diag.lastErrorCode = null;
          checkStop();
          return data;
        } catch (err) {
          if (controller.signal.aborted) {
            logAttempt("timeout", { errorCode: "TIMEOUT" });
            throw makeError(`${op} timed out. Open Copilot and retry.`, "TIMEOUT", "failed", response?.status ?? null);
          }
          if (err.code) throw err;
          logAttempt("network-error", { errorCode: "NETWORK_ERROR" });
          throw makeError(`${op} could not reach Microsoft. Check the connection and retry.`, "NETWORK_ERROR", "failed", response?.status ?? null);
        } finally { clearTimer(timeout); }
      }
      throw new Error(`${op} could not be completed.`);
    }

    function paginationInfo(raw, listEnvelope, op) {
      const chosen = unwrapList(raw);
      const nodes = [...(chosen?.parents || []), listEnvelope].filter(isObj);
      for (const node of nodes) {
        const next = field(node, "@odata.nextLink", "nextLink");
        if (next) {
          const found = endpoint(next, `${BASE}/${op}`);
          if (!found || found.op !== op) throw new Error("Rejected a continuation URL outside the expected Microsoft endpoint.");
          return { nextUrl: found.url.href, explicitEnd: false };
        }
      }
      const fields = op === "GetChats" && listProfile === "legacy-2.0.3" ? [] : templates.get(op)?.cursorFields || [];
      for (const node of nodes) for (const field of fields) if (CURSORS.includes(field) && (typeof node[field] === "string" || typeof node[field] === "number") && node[field] !== "") return { cursorField: field, cursor: node[field], explicitEnd: false };
      const hasOpaqueCursor = nodes.some(node => CURSORS.some(key => !!field(node, key)));
      const explicitEnd = !hasOpaqueCursor && nodes.some(node => ["hasMore", "hasNextPage", "moreAvailable"].some(key => field(node, key) === false));
      return { explicitEnd, hasOpaqueCursor };
    }

    async function fetchChats(max = 500, fetchOptions = {}) {
      const limit = Math.max(1, Math.min(10000, Math.floor(Number(max) || 500)));
      const found = new Map(), seenPages = new Set(), warnings = [];
      addLog({ kind: "event", operation: "GetChats", event: "list-start", requestedCount: limit });
      // The original exporter's author documents a 500-chat GetChats limit.
      // A larger collection target never makes an oversized initial request.
      // Further pages are attempted only when an actual continuation is known.
      let pages = 0, coverage = "unknown", url = buildUrl("GetChats", { MaxReturnedChatsCount: Math.min(500, limit) });
      while (url && pages < 50) {
        if (fetchOptions.shouldStop?.()) throw makeError("List collection stopped; no further page requested.", "CANCELLED");
        const pageSignature = new URL(url);
        const signatureRequest = jsonParse(pageSignature.searchParams.get("request") || "{}");
        if (isObj(signatureRequest)) { delete signatureRequest.traceId; pageSignature.searchParams.set("request", JSON.stringify(signatureRequest)); }
        if (seenPages.has(String(pageSignature))) { warnings.push("Microsoft repeated a pagination URL; the list may be incomplete."); break; }
        seenPages.add(String(pageSignature));
        const raw = await requestJson(url, "GetChats", {page: pages + 1, shouldStop: fetchOptions.shouldStop});
        pages++;
        const list = unwrapList(raw);
        if (!list) throw new Error("GetChats response format was not recognized. Captured conversations remain available.");
        for (const item of list.items) { const normalized = normalizeSummary(item); if (normalized) { found.set(normalized.conversationId, normalized); addSummary(item, "api"); } }
        let page;
        try { page = paginationInfo(raw, list.envelope, "GetChats"); }
        catch (error) { addLog({ kind: "pagination", operation: "GetChats", page: pages, listCount: list.items.length, uniqueCount: found.size, outcome: "blocked", errorCode: "INVALID_CONTINUATION" }); throw error; }
        addLog({ kind: "pagination", operation: "GetChats", page: pages, listCount: list.items.length,
          uniqueCount: found.size, hasContinuation: !!(page.nextUrl || page.cursorField || page.hasOpaqueCursor),
          explicitEnd: !!page.explicitEnd, coverage: page.explicitEnd ? "complete" : "unknown", outcome: "page-collected" });
        if (found.size >= limit) {
          if (page.explicitEnd && !page.nextUrl && !page.cursorField) coverage = "complete";
          else warnings.push("The requested conversation limit was reached; older conversations may remain.");
          break;
        }
        if (page.nextUrl) url = page.nextUrl;
        else if (page.cursorField) url = buildUrl("GetChats", { MaxReturnedChatsCount: Math.min(500, limit - found.size), [page.cursorField]: page.cursor });
        else {
          if (page.explicitEnd) coverage = "complete";
          else warnings.push(page.hasOpaqueCursor ? "Microsoft returned a continuation token whose request mapping has not been observed. Open more chat history in Copilot and retry." : "Microsoft did not provide an explicit end-of-history signal; completeness is unknown.");
          url = null;
        }
      }
      if (pages >= 50 && url) warnings.push("The page safety limit was reached; the list may be incomplete.");
      if (!found.size) {
        warnings.push("EMPTY_LIST_UNVERIFIED: the selected GetChats request returned zero IDs. This does not prove the account has no history. Open the Copilot history panel to capture its request, or explicitly test the Original 2.0.3 list profile.");
        addLog({kind: "event", operation: "GetChats", event: "empty-list", outcome: "empty-unverified", errorCode: "EMPTY_LIST_UNVERIFIED", knownIdCount: summaries.size, requestProfile: activeListProfile(), coverage});
      }
      diag.listCoverage = coverage;
      addLog({ kind: "event", operation: "GetChats", event: "list-finish", requestedCount: limit, uniqueCount: found.size, pages, coverage, outcome: "finished" });
      emit({ type: "summaries", chats: [...summaries.values()] });
      return {chats: [...found.values()], coverage, warnings, pages, emptyUnverified: found.size === 0, requestProfile: activeListProfile()};
    }

    async function compareListProfiles({shouldStop, profiles = ["auto", "legacy-2.0.3"]} = {}) {
      if (!Array.isArray(profiles) || !profiles.length || profiles.length > 3 ||
          profiles.some(p => !["auto", "legacy-2.0.3", "no-thread-filter"].includes(p))) {
        throw makeError("Unsupported diagnostic profiles.", "INVALID_PROFILE");
      }
      if (comparingProfiles) throw makeError("A profile comparison is already running.", "COMPARISON_BUSY");
      comparingProfiles = true;
      const selectedProfile = listProfile, results = [];
      let revision, scope;
      try {
        refreshIdentity();
        const auth = await getAuth();
        revision = accountRevision; scope = identityKey(auth);
        for (const profile of [...new Set(profiles)]) {
          if (shouldStop?.()) throw makeError("Profile comparison stopped. Nothing was deleted.", "CANCELLED");
          refreshIdentity();
          if (revision !== accountRevision || scope !== accountScope) throw makeError("Account changed during comparison.", "ACCOUNT_CHANGED");
          listProfile = profile; // A probe is not a saved preference.
          const since = logSequence;
          addLog({kind: "event", operation: "GetChats", event: "profile-probe-start", requestProfile: profile, outcome: "read-only"});
          try {
            const result = await fetchChats(20, {shouldStop});
            results.push({profile, effectiveProfile: result.requestProfile, idCount: result.chats.length,
              coverage: result.coverage, outcome: result.chats.length ? "ids-returned" : "empty-unverified"});
          } catch (error) {
            if (["CANCELLED", "ACCOUNT_CHANGED"].includes(error.code)) throw error;
            results.push({profile, idCount: null, coverage: "unknown", outcome: "blocked", errorCode: error.code || "READ_FAILED"});
          }
          const row = results[results.length - 1];
          const event = [...audit].reverse().find(e => e.sequence > since && e.kind === "api" && e.operation === "GetChats");
          if (event) {
            row.httpStatus = event.status;
            row.resultStatus = event.resultStatus || "absent";
            row.effectiveProfile = event.requestProfile;
          }
          addLog({kind: "event", operation: "GetChats", event: "profile-probe-finish", requestProfile: profile,
            outcome: row.outcome, idCount: row.idCount, errorCode: row.errorCode, resultStatus: row.resultStatus});
          // Do not profile-cycle around authentication, policy, throttling or cancellation failures.
          if (row.errorCode) break;
        }
        refreshIdentity();
        if (revision !== accountRevision || scope !== accountScope) throw makeError("Account changed during comparison; results discarded.", "ACCOUNT_CHANGED");
        return {selectedProfile, results, accountHistory: "unknown"};
      } finally {
        listProfile = selectedProfile; comparingProfiles = false;
        diag.listCoverage = "unknown";
      }
    }

    async function fetchConversation(id, fetchOptions = {}) {
      const conversationId = cleanId(id);
      if (!conversationId) throw new Error("Invalid conversation ID.");
      const data = await requestJson(buildUrl("GetConversation", { conversationId }), "GetConversation", {shouldStop: fetchOptions.shouldStop});
      const conv = unwrapConversation(data, conversationId);
      if (!conv) throw new Error("GetConversation returned no recognized message array; this conversation was not marked as backed up.");
      conversations.set(conversationId, data);
      addSummary(conv, "api");
      return data;
    }

    function getCurrentId() { return idFromUrl(env.location?.href || "", env.location?.href); }

    function sidebarTitle(anchor) {
      let text = "";
      try {
        const copy = anchor.cloneNode(true);
        for (const node of copy.querySelectorAll('button,[role="button"],[hidden],[aria-hidden="true"],.sr-only,.visually-hidden')) node.remove();
        text = copy.textContent || "";
      } catch { text = anchor.textContent || ""; }
      // Remove only the observed accessibility suffix, not arbitrary title text.
      return String(text).replace(/Press\s+Tab\s+to\s+access\s+the\s+More\s+options\s+button\.?\s*$/i, "")
        .replace(/\s+/g, " ").trim().slice(0, 1000);
    }

    function discoverDOM() {
      refreshIdentity();
      const currentId = getCurrentId();
      if (currentId) addSummary({ conversationId: currentId }, "current-url");
      try {
        for (const anchor of env.document?.querySelectorAll("a[href]") || []) {
          const href = anchor.href || anchor.getAttribute("href");
          const u = new URL(href, env.location?.href);
          if (!/^(?:m365\.cloud\.microsoft|copilot\.cloud\.microsoft|(?:www\.)?microsoft365\.com)$/.test(u.hostname)) continue;
          const id = idFromUrl(u.href);
          if (id) addSummary({ conversationId: id, chatName: sidebarTitle(anchor) }, "page-link");
        }
      } catch { /* DOM can be changing during route transitions. */ }
      const chats = [...summaries.values()];
      emit({ type: "summaries", chats });
      return chats;
    }

    return {
      installHooks,
      setListProfile(value) {
        if (!["auto", "legacy-2.0.3", "no-thread-filter"].includes(value)) throw new Error("Unsupported list request profile.");
        if (comparingProfiles) throw makeError("Wait until the read-only comparison ends before selecting a profile.", "COMPARISON_BUSY");
        listProfile = value; diag.listCoverage = "unknown";
        try { env.localStorage?.setItem(PROFILE_STORAGE_KEY, value); } catch { /* The selection still works for this tab. */ }
        addLog({kind: "event", operation: "GetChats", event: "list-profile-selected", requestProfile: value, outcome: "read-only-profile"});
      },
      getListProfile() { return listProfile; },
      compareListProfiles,
      getLocalListResults() { refreshIdentity(); return [...localListResults.values()].map(item => ({...item})); },
      subscribe(fn) { listeners.add(fn); return () => listeners.delete(fn); },
      getCurrentId,
      getSummaries() { refreshIdentity(); return [...summaries.values()].map(c => ({ ...c })); },
      getCachedConversation(id) { refreshIdentity(); return conversations.get(id) || null; },
      discoverDOM,
      getAuth,
      importBrowserSession,
      browserSessionStatus,
      getAccountGuard,
      assertAccountGuard,
      canAttemptDelete,
      deleteConversation,
      fetchChats,
      fetchConversation,
      addLog,
      getLogSnapshot,
      diagnostics() { const browserSession = browserSessionStatus(); return { ...diag, browserSession, listProfile, effectiveListProfile: activeListProfile(), installed, capturedAuthCount: identityUnavailable || diag.identityAmbiguous ? 0 : captured.filter(credentialUsable).length, rejectedAuthCount: rejectedAuth.size, opaqueTokenMaxAgeMs: opaqueMaxAgeMs, knownConversations: summaries.size, cachedConversations: conversations.size, activeIdentityResolved: !!identity, logEntries: audit.length, droppedLogEntries: droppedLogs, accountRevision }; },
      dispose() { for (const restore of restoreHooks.splice(0).reverse()) restore(); installed = false; diag.hooksFetch = false; diag.hooksXhr = false; captured.length = 0; rejectedAuth.clear(); accountGuards.clear(); localListResults.clear(); listeners.clear(); }
    };
  }
  return {create, normalizeSummary, unwrapList, unwrapConversation, idFromUrl, endpoint, applicationResult, responseShape};
})();
