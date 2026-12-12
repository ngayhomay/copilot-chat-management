// ==UserScript==
// @name         ISC4 Chat Exporter - M365 compatibility
// @namespace    https://github.com/ngayhomay/isc4-chat-exporter
// @version      3.1.5
// @description  Copilot backup with HTML, Markdown, API logs and offline import. Selected delete uses two confirmations; prune uses one Accept without content review or backup. Native server history restore is not implemented.
// @author       minh8356
// @license      MIT
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @match        https://m365.microsoft.com/*
// @match        https://microsoft365.com/*
// @match        https://www.microsoft365.com/*
// @run-at       document-start
// @grant        none
// @sandbox      raw
// @noframes
// ==/UserScript==

/*
MIT License

Copyright (c) 2026 minh8356
Copyright (c) 2025 ganyuke
Copyright (c) 2026 Tim Moss

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

ISC4 Chat Exporter - third-party notices

New ISC4 product code and presentation: Copyright (c) 2026 minh8356.
GitHub maintainer: ngayhomay.
The supplied SaveAI/AI Exporter 4.5.1 distribution is a local reference only;
its proprietary bundles, service endpoints, branding and assets are not shipped.

KaTeX 0.19.1 (https://github.com/KaTeX/KaTeX), MIT License.
Copyright (c) 2013-2020 Khan Academy and other contributors.
The full permission/warranty notice is included in licenses/KaTeX-LICENSE.txt.

The M365 compatibility and archival modules adapt the supplied M365 Copilot Exporter 2.0.3 and
M365 Copilot Chat Conversation Exporter 1.0.42, as recorded in the embedded
userscript license. New adaptation code is distributed under the same MIT terms.

M365 Copilot Exporter
Copyright (c) 2025 ganyuke
Project: https://github.com/ganyuke/copilot-exporter
License: https://github.com/ganyuke/copilot-exporter/blob/master/LICENSE

M365 Copilot Chat Conversation Exporter
Copyright (c) 2026 Tim Moss
Project: https://github.com/site-speed/M365-Copilot-Chat-Export-userscript
License: https://github.com/site-speed/M365-Copilot-Chat-Export-userscript/blob/main/LICENSE

The supplied 1.0.42 project also acknowledges related MIT projects by
Ingo Muschenetz, ganyuke and NoahTheGinger:
https://github.com/site-speed/M365-Copilot-Chat-Export-userscript#acknowledgements

The complete MIT permission and warranty notice is in LICENSE and embedded
in the distributed userscript. Keep those notices with redistributed copies.
Microsoft and product names remain the property of their respective owners.
This repository is not an official Microsoft or upstream release.

The MIT License (MIT)

Copyright (c) 2013-2020 Khan Academy and other contributors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
*/
(() => {

  // src/data.js
  var cleanId = (value) => typeof value === "string" && value.length > 0 && value.length <= 2048 && !/[\s\x00-\x1f]/.test(value) ? value : null;
  var canonicalId = (id) => /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(id) ? id.toLowerCase() : id;
  var clone = (value) => JSON.parse(JSON.stringify(value));
  function freeze(value) {
    if (value && typeof value === "object" && !Object.isFrozen(value)) {
      Object.values(value).forEach(freeze);
      Object.freeze(value);
    }
    return value;
  }

  // src/copilot-core.js
  var CopilotCore = (() => {
    const BASE = "https://substrate.office.com/m365Copilot";
    const PROFILE_STORAGE_KEY = "m365ce.listRequestProfile.v1";
    const BROWSER_SESSION_STORAGE_KEY = "m365copilot.capture.v1";
    const BROWSER_SESSION_SOURCES = new Set(["websocket-url", "fetch-header", "xhr-header", "msal-cache"]);
    const NATIVE_SESSION_SOURCES = new Set(["websocket", "fetch-header", "xhr-header", "msal-cache"]);
    const RESULT_CODES = new Set(["success", "ok", "succeeded", "unauthorized", "unauthenticated", "accessdenied", "forbidden", "notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired", "error", "failure", "failed", "throttled", "toomanyrequests", "invalidtoken", "tokenexpired", "interactionrequired", "loginrequired", "internalservererror", "unknownerror", "pending", "inprogress", "nocontent", "other", "absent", "multiple"]);
    const DEFAULT_CLIENT = "c0ab8ce9-e9a0-42e7-b064-33d422df41f1";
    const SUBSTRATE_HOSTS = new Set(["substrate.office.com", "substrate.svc.cloud.microsoft"]);
    const AUDIENCES = new Set([...SUBSTRATE_HOSTS].flatMap((host) => [`https://${host}`, `https://${host}/sydney`]));
    const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/ig;
    const SAFE_HEADERS = new Set(["authorization", "content-type", "x-anchormailbox", "x-tenant-id", "x-client-application", "x-clientrequestid", "x-routingparameter-sessionkey", "x-scenario", "x-variants"]);
    const CURSORS = ["continuationToken", "nextToken", "skipToken", "pageToken"];
    const ENVELOPES = ["data", "result", "response", "value"];
    const LIST_ENVELOPES = [...ENVELOPES, "d", "body", "getChatsResponse"];
    const LIST_KEYS = ["chats", "conversations", "chatList", "conversationList", "items", "value", "data"];
    const LEGACY_VARIANTS = "feature.EnableLastMessageForGetChats,feature.EnableMRUAgents,feature.EnableHasLoopPages";
    const SHAPE_KEYS = new Set([...LIST_ENVELOPES, ...LIST_KEYS, "conversation", "messages", "result", "status", "statusCode", "value", "error", "errors", "errorCode", "code", "message", "success", "isSuccess", "succeeded", "conversationId", "conversation_id", "chatId", "id", "chatName", "title", "name", "displayName", "hasMore", "hasNextPage", "moreAvailable", "nextLink", "@odata.nextLink", "continuationToken", "nextToken", "skipToken", "pageToken", "totalCount", "count"].map((k) => k.toLowerCase()));
    const SHAPE_TYPES = new Set(["object", "array", "string", "number", "boolean", "null", "undefined", "other"]);
    const isObj = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
    const same = (a, b) => String(a || "").toLowerCase() === String(b || "").toLowerCase();
    const jsonParse = (s) => {
      try {
        return JSON.parse(s);
      } catch {
        return null;
      }
    };
    const identityKey = (v) => v?.localAccountId && v?.tenantId ? `${v.localAccountId.toLowerCase()}@${v.tenantId.toLowerCase()}` : null;
    function endpoint(raw, base) {
      try {
        const u = new URL(String(raw), base || BASE);
        if (u.protocol !== "https:" || !SUBSTRATE_HOSTS.has(u.hostname) || u.port || u.username || u.password || u.hash)
          return null;
        const m = u.pathname.match(/^\/m365Copilot\/(GetChats|GetConversation)$/i);
        if (!m)
          return null;
        return { url: u, op: m[1].toLowerCase() === "getchats" ? "GetChats" : "GetConversation" };
      } catch {
        return null;
      }
    }
    function field(node, ...names) {
      if (!isObj(node))
        return;
      for (const name of names) {
        if (Object.prototype.hasOwnProperty.call(node, name))
          return node[name];
        const key = Object.keys(node).find((k) => k.toLowerCase() === name.toLowerCase());
        if (key !== undefined)
          return node[key];
      }
      return;
    }
    function envelopeNodes(raw) {
      const queue = [{ node: raw, path: "$", parents: [], depth: 0 }], out = [], seen = new Set;
      while (queue.length && seen.size < 50) {
        const entry = queue.shift(), node = entry.node;
        if (!isObj(node) || seen.has(node) || entry.depth > 6)
          continue;
        seen.add(node);
        out.push(entry);
        for (const key of Object.keys(node))
          if (LIST_ENVELOPES.some((k) => k.toLowerCase() === key.toLowerCase()) && isObj(node[key])) {
            queue.push({ node: node[key], path: entry.path + "." + key.toLowerCase(), parents: [...entry.parents, node], depth: entry.depth + 1 });
          }
      }
      return out;
    }
    function normalizeSummary(item, source = "api") {
      if (!isObj(item))
        return null;
      const id = ["conversationId", "conversation_id", "chatId", "id"].map((k) => cleanId(field(item, k))).find(Boolean);
      if (!id)
        return null;
      const name = ["chatName", "title", "displayName", "name"].map((k) => field(item, k)).find((v) => typeof v === "string");
      return {
        conversationId: id,
        chatName: typeof name === "string" ? name : "",
        createTimeUtc: ["createTimeUtc", "createdAt", "createTime"].map((k) => field(item, k)).find((v) => v != null) ?? null,
        updateTimeUtc: ["updateTimeUtc", "updatedAt", "updateTime"].map((k) => field(item, k)).find((v) => v != null) ?? null,
        source
      };
    }
    function unwrapList(raw) {
      const candidates = [];
      const add = (items, envelope, path, parents, named) => {
        const normalized = items.map((item) => normalizeSummary(item));
        const idCount = items.filter((item, i) => normalized[i] && (named || cleanId(field(item, "conversationId", "conversation_id", "chatId")) || typeof field(item, "chatName", "title", "displayName") === "string")).length;
        if (!named && items.length && !idCount)
          return;
        candidates.push({
          items,
          envelope,
          path,
          parents,
          named,
          idCount,
          invalidItemCount: items.length - idCount
        });
      };
      if (Array.isArray(raw))
        add(raw, raw, "$", [], false);
      for (const entry of envelopeNodes(raw))
        for (const key of Object.keys(entry.node)) {
          const lower = key.toLowerCase();
          if (LIST_KEYS.some((k) => k.toLowerCase() === lower) && Array.isArray(entry.node[key])) {
            add(entry.node[key], entry.node, entry.path + "." + lower, entry.parents, ["chats", "conversations", "chatlist", "conversationlist"].includes(lower));
          }
        }
      if (!candidates.length)
        return null;
      candidates.sort((a, b) => Number(b.idCount > 0) - Number(a.idCount > 0) || Number(b.items.length > 0) - Number(a.items.length > 0) || Number(b.named) - Number(a.named) || a.path.length - b.path.length);
      const populated = candidates.filter((c) => c.idCount > 0);
      const signatures = new Set(populated.map((c) => JSON.stringify([...new Set(c.items.map((i) => normalizeSummary(i)?.conversationId).filter(Boolean))].sort())));
      return {
        ...candidates[0],
        candidateCount: candidates.length,
        nonEmptyCandidateCount: candidates.filter((c) => c.items.length > 0).length,
        ignoredEmptyArrays: candidates.filter((c) => !c.items.length && c !== candidates[0]).length,
        ambiguous: signatures.size > 1
      };
    }
    function resultEvidence(raw) {
      const codes = [], messages = [];
      for (const { node, path } of envelopeNodes(raw)) {
        if (!path.endsWith(".result"))
          continue;
        const value = field(node, "value", "code", "status");
        if (typeof value === "string") {
          const code = value.trim().toLowerCase();
          codes.push(RESULT_CODES.has(code) && !["other", "absent", "multiple"].includes(code) ? code : "other");
        } else if (value != null)
          codes.push("other");
        const message = field(node, "message");
        if (typeof message === "string")
          messages.push(message.length);
      }
      const unique = [...new Set(codes)];
      return {
        resultStatus: unique.length > 1 ? "multiple" : unique[0] || "absent",
        resultMessagePresent: messages.length > 0,
        resultMessageLength: Math.min(1e6, messages.reduce((a, b) => a + b, 0))
      };
    }
    function applicationResult(raw) {
      let category = null;
      const classify = (value) => {
        const v = String(value).toLowerCase().replace(/[^a-z0-9]/g, "");
        if (/unauthoriz|unauthentic|authentication|invalidtoken|tokenexpired|invalidsession|loginrequired|interactionrequired|claimsrequired/.test(v) || v === "401")
          return "authentication";
        if (/forbidden|accessdenied|permissiondenied|notallowed|insufficientprivileges/.test(v) || v === "403")
          return "authorization";
        if (/throttl|toomanyrequests/.test(v) || v === "429")
          return "throttled";
        return "application";
      };
      const set = (value) => {
        const next = classify(value);
        if (!category || next === "authentication" || category === "application")
          category = next;
      };
      for (const { node, path } of envelopeNodes(raw)) {
        for (const key of ["success", "isSuccess", "succeeded"])
          if (field(node, key) === false)
            set("failed");
        for (const key of ["error", "errors"]) {
          const err = field(node, key);
          if (err != null && err !== false && err !== "" && (!Array.isArray(err) || err.length) && (!isObj(err) || Object.keys(err).length)) {
            set(isObj(err) ? field(err, "code", "errorCode", "statusCode") || "error" : typeof err === "string" ? err : "error");
          }
        }
        for (const key of ["status", "statusCode", "errorCode", ...path.endsWith(".result") ? ["value", "code"] : []]) {
          const value = field(node, key);
          if (path.endsWith(".result") && ["value", "code"].includes(key) && typeof value === "string" && ["notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired"].includes(value.trim().toLowerCase()))
            set(value);
          if (typeof value !== "string" && typeof value !== "number")
            continue;
          if (String(value) === "" || /^(?:0|ok|success|succeeded|200|201|204)$/i.test(String(value)))
            continue;
          if (key === "errorCode" || key === "code" && path.endsWith(".result") || typeof value === "number" && value >= 400 || /^\d{3}$/.test(String(value)) && Number(value) >= 400 || /fail|error|denied|forbidden|unauthoriz|unauthentic|invalidtoken|expiredtoken|tokenexpired|throttl|toomanyrequests|notallowed|interactionrequired|loginrequired|claimsrequired/i.test(String(value)))
            set(value);
        }
        const result = field(node, "result");
        if (typeof result === "string" && /fail|error|denied|forbidden|unauthoriz|invalidtoken|throttl/i.test(result))
          set(result);
      }
      return category;
    }
    function responseShape(raw, depth = 0) {
      const type = raw === null ? "null" : Array.isArray(raw) ? "array" : typeof raw;
      if (type === "array")
        return {
          type,
          length: raw.length,
          ...depth < 3 && raw.length ? { sample: responseShape(raw[0], depth + 1) } : {}
        };
      if (type !== "object")
        return { type: SHAPE_TYPES.has(type) ? type : "other" };
      const keys = Object.keys(raw), known = keys.filter((k) => SHAPE_KEYS.has(k.toLowerCase()));
      return {
        type,
        otherFieldCount: keys.length - known.length,
        ...depth < 4 ? { fields: known.slice(0, 30).map((k) => ({ name: k.toLowerCase(), shape: responseShape(raw[k], depth + 1) })) } : {}
      };
    }
    function cleanShape(shape, depth = 0) {
      if (!isObj(shape) || !SHAPE_TYPES.has(shape.type) || depth > 5)
        return { type: "other" };
      const out = { type: shape.type };
      for (const key of ["length", "otherFieldCount"])
        if (Number.isSafeInteger(shape[key]) && shape[key] >= 0)
          out[key] = shape[key];
      if (isObj(shape.sample))
        out.sample = cleanShape(shape.sample, depth + 1);
      if (Array.isArray(shape.fields))
        out.fields = shape.fields.slice(0, 30).filter((f) => isObj(f) && SHAPE_KEYS.has(f.name)).map((f) => ({ name: f.name, shape: cleanShape(f.shape, depth + 1) }));
      return out;
    }
    function unwrapConversation(raw, expectedId) {
      const queue = [raw], seen = new Set;
      while (queue.length && seen.size < 30) {
        const node = queue.shift();
        if (!isObj(node) || seen.has(node))
          continue;
        seen.add(node);
        if (Array.isArray(node.messages)) {
          const id = cleanId(node.conversationId || node.chatId || node.id || expectedId);
          if (!id)
            return null;
          if (expectedId && id !== expectedId)
            throw new Error("GetConversation returned a different conversation ID; result was not saved.");
          return node.conversationId ? node : { ...node, conversationId: id };
        }
        for (const key of ["conversation", ...ENVELOPES])
          if (isObj(node[key]))
            queue.push(node[key]);
      }
      return null;
    }
    function idFromUrl(raw, base) {
      try {
        const u = new URL(String(raw), base);
        const path = u.pathname.match(/(?:^|\/)conversation\/([^/]+)(?:\/|$)/i);
        if (path)
          return cleanId(decodeURIComponent(path[1]));
        for (const key of ["conversationId", "chatId", "cid"]) {
          const id = cleanId(u.searchParams.get(key));
          if (id)
            return id;
        }
      } catch {}
      return null;
    }
    function create(env = globalThis, options = {}) {
      const win = env;
      const H = env.Headers || globalThis.Headers;
      const encoder = new (env.TextEncoder || globalThis.TextEncoder);
      const decoder = new (env.TextDecoder || globalThis.TextDecoder);
      const cryptoApi = env.crypto || globalThis.crypto;
      const nativeFetch = typeof env.fetch === "function" ? env.fetch.bind(env) : null;
      function exporterFetch(input, init) {
        Object.defineProperty(init, Symbol.for("isc4.m365.internal-request"), { value: true });
        return nativeFetch(input, init);
      }
      const setTimer = (env.setTimeout || setTimeout).bind(env);
      const clearTimer = (env.clearTimeout || clearTimeout).bind(env);
      const now = () => typeof options.now === "function" ? options.now() : Date.now();
      const listeners = new Set, summaries = new Map, conversations = new Map, templates = new Map;
      const captured = [], restoreHooks = [], audit = [];
      const rejectedAuth = new Map;
      const opaqueMaxAgeMs = Math.max(30000, Math.min(900000, options.opaqueMaxAgeMs ?? 300000));
      let authEpoch = 0;
      const accountGuards = new Map, deleteAttempts = new Set, deletedFromPage = new Set;
      const maxLogEntries = Math.max(100, Math.min(50000, Number(options.maxLogEntries) || 20000));
      let installed = false, identity = null, accountScope = null, fetchHook = null;
      let resolvedIdentitySeen = false, identityUnavailable = false;
      let accountRevision = 0, logSequence = 0, droppedLogs = 0;
      let listProfile = "auto", comparingProfiles = false;
      const localListResults = new Map;
      try {
        const saved = env.localStorage?.getItem(PROFILE_STORAGE_KEY);
        if (["auto", "legacy-2.0.3", "no-thread-filter"].includes(saved))
          listProfile = saved;
      } catch {}
      const diag = { hooksFetch: false, hooksXhr: false, identitySource: null, identityAmbiguous: false, scannedEntries: 0, usableCacheTokens: 0, lastHttpStatus: null, lastErrorCode: null, listCoverage: "unknown", authState: "unknown", authRecoveryNeeded: false, lastAuthOperation: null };
      const emit = (event) => {
        for (const fn of listeners) {
          try {
            fn(event);
          } catch {}
        }
      };
      const warn = (code, message) => {
        diag.lastErrorCode = code;
        emit({ type: "warning", code, message });
      };
      const uuid = () => cryptoApi.randomUUID();
      function addLog(input = {}) {
        const item = { sequence: ++logSequence, time: new Date(now()).toISOString(), accountRevision };
        const redact = (value) => String(value).replace(/Bearer\s+\S+/gi, "[redacted]").replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted]").replace(/https?:\/\/\S+/gi, "[url omitted]").slice(0, 2048);
        item.kind = ["api", "observation", "pagination", "event"].includes(input.kind) ? input.kind : "event";
        for (const key of ["operation", "method", "outcome", "source", "event", "phase", "scope", "runId", "errorCode", "coverage", "requestProfile", "applicationCategory", "authSource", "requestScenario", "requestThreadType", "requestSource"]) {
          if (typeof input[key] === "string" && /^[a-z0-9 _:-]{1,100}$/i.test(input[key]))
            item[key] = redact(input[key]);
        }
        if (typeof input.conversationId === "string")
          item.conversationId = redact(input.conversationId);
        for (const key of ["status", "httpStatus", "durationMs", "attempt", "recordCount", "listCount", "idCount", "uniqueCount", "page", "pages", "requestedCount", "successCount", "failureCount", "fallbackCount", "skippedCount", "retryDelayMs", "candidateCount", "nonEmptyCandidateCount", "ignoredEmptyArrays", "invalidItemCount", "knownIdCount", "beforeRecordCount", "afterRecordCount", "changedPathCount"]) {
          if (Number.isFinite(input[key]) && input[key] >= 0)
            item[key] = input[key];
        }
        for (const key of ["hasContinuation", "explicitEnd", "verified", "stopped", "challengePresent", "claimsChallenge", "emptyList", "variantsPresent", "observedTemplate", "postSent", "changedSkipped", "diffTruncated", "titleChanged", "messagesChanged"]) {
          if (typeof input[key] === "boolean")
            item[key] = input[key];
        }
        if (typeof input.listPath === "string" && /^\$(?:\.[a-z]+)*$/.test(input.listPath) && input.listPath.length < 200 && input.listPath.split(".").slice(1).every((k) => SHAPE_KEYS.has(k)))
          item.listPath = input.listPath;
        if (input.responseShape)
          item.responseShape = cleanShape(input.responseShape);
        if (RESULT_CODES.has(input.resultStatus))
          item.resultStatus = input.resultStatus;
        if (typeof input.resultMessagePresent === "boolean")
          item.resultMessagePresent = input.resultMessagePresent;
        if (Number.isSafeInteger(input.resultMessageLength) && input.resultMessageLength >= 0)
          item.resultMessageLength = Math.min(1e6, input.resultMessageLength);
        if (["auto", "legacy-2.0.3", "no-thread-filter", "host-observed", "exporter-default"].includes(input.requestProfile))
          item.requestProfile = input.requestProfile;
        audit.push(Object.freeze(item));
        if (audit.length > maxLogEntries) {
          audit.shift();
          droppedLogs++;
        }
        return item.sequence;
      }
      function getLogSnapshot({ since = 0 } = {}) {
        const lower = Number.isFinite(Number(since)) ? Number(since) : 0;
        return {
          entries: audit.filter((item) => item.sequence > lower).map((item) => ({ ...item })),
          dropped: droppedLogs,
          firstSequence: audit[0]?.sequence || 0,
          lastSequence: logSequence,
          accountRevision
        };
      }
      function setAccountScope(key) {
        if (!key || key === accountScope)
          return;
        const changed = !!accountScope;
        accountScope = key;
        accountRevision++;
        accountGuards.clear();
        deletedFromPage.clear();
        if (changed) {
          summaries.clear();
          conversations.clear();
          templates.clear();
          captured.length = 0;
          localListResults.clear();
          authEpoch++;
          diag.authState = "unknown";
          diag.authRecoveryNeeded = false;
          diag.lastAuthOperation = null;
          audit.length = 0;
          droppedLogs = 0;
          addLog({ kind: "event", event: "account-change", outcome: "guards-invalidated" });
          emit({ type: "account-change" });
          emit({ type: "summaries", chats: [] });
        }
      }
      function makeError(message, code, outcome = "failed", httpStatus = null) {
        const error = new Error(message);
        error.code = code;
        error.outcome = outcome;
        error.ambiguous = outcome === "unknown";
        if (httpStatus !== null)
          error.httpStatus = httpStatus;
        return error;
      }
      function responseStats(op, data, expectedId) {
        const shape = responseShape(data), evidence = resultEvidence(data), applicationCategory = applicationResult(data);
        if (applicationCategory)
          return { outcome: "application-error", errorCode: applicationCategory === "authentication" ? "API_AUTHENTICATION_ERROR" : "API_APPLICATION_ERROR", applicationCategory, responseShape: shape, ...evidence };
        if (op === "GetChats") {
          const list = unwrapList(data);
          if (!list)
            return { outcome: "invalid-response", errorCode: "UNRECOGNIZED_LIST", responseShape: shape, ...evidence };
          const nodes = [...list.parents, list.envelope].filter(isObj);
          const hasContinuation = nodes.some((node) => field(node, "nextLink", "@odata.nextLink") || CURSORS.some((key) => field(node, key)));
          const extra = {
            ...evidence,
            listCount: list.items.length,
            idCount: list.idCount,
            listPath: list.path,
            candidateCount: list.candidateCount,
            nonEmptyCandidateCount: list.nonEmptyCandidateCount,
            ignoredEmptyArrays: list.ignoredEmptyArrays,
            invalidItemCount: list.invalidItemCount,
            hasContinuation: !!hasContinuation,
            emptyList: list.items.length === 0,
            responseShape: shape,
            explicitEnd: !hasContinuation && nodes.some((node) => ["hasMore", "hasNextPage", "moreAvailable"].some((k) => field(node, k) === false))
          };
          if (list.ambiguous)
            return { ...extra, outcome: "invalid-response", errorCode: "AMBIGUOUS_LIST_SHAPE" };
          if (list.invalidItemCount)
            return { ...extra, outcome: "invalid-response", errorCode: "INVALID_LIST_ITEMS" };
          return { ...extra, outcome: "success" };
        }
        try {
          const conversation = unwrapConversation(data, expectedId);
          return conversation ? { outcome: "success", recordCount: conversation.messages.length } : { outcome: "invalid-response", errorCode: "UNRECOGNIZED_CONVERSATION", responseShape: shape };
        } catch {
          return { outcome: "invalid-response", errorCode: "CONVERSATION_ID_MISMATCH", responseShape: shape };
        }
      }
      function bytes64(value) {
        let s = String(value).replace(/-/g, "+").replace(/_/g, "/");
        while (s.length % 4)
          s += "=";
        const str = (env.atob || globalThis.atob)(s);
        return Uint8Array.from(str, (c) => c.charCodeAt(0));
      }
      function jwtPayload(token) {
        try {
          return jsonParse(decoder.decode(bytes64(String(token).split(".")[1])));
        } catch {
          return null;
        }
      }
      function hasAudience(aud) {
        return (Array.isArray(aud) ? aud : [aud]).some((a) => typeof a === "string" && AUDIENCES.has(a.replace(/\/+$/, "").toLowerCase()));
      }
      function expiry(value) {
        if (value === null || value === undefined || value === "")
          return null;
        const n = Number(value);
        if (Number.isFinite(n))
          return n < 1000000000000 ? n * 1000 : n;
        const d = Date.parse(value);
        return Number.isFinite(d) ? d : null;
      }
      function expiryOf(jwt, entry) {
        const values = [expiry(jwt?.exp), expiry(entry?.expiresOn), expiry(entry?.expires_on), expiry(entry?.expiresAt)].filter(Number.isFinite);
        return values.length ? Math.min(...values) : null;
      }
      function readIdentity() {
        const candidates = new Map;
        const add = (node, source, score) => {
          if (!isObj(node))
            return;
          const oid = cleanId(node.objectId || node.oid || node.localAccountId);
          const tid = cleanId(node.tenantId || node.tid || node.realm);
          if (!oid || !tid)
            return;
          const c = { localAccountId: oid, tenantId: tid, userPrincipalName: node.userPrincipalName || node.upn || node.preferred_username || node.username || node.email || null, clientId: cleanId(node.clientId), source, score };
          const key = identityKey(c);
          if (!candidates.has(key) || candidates.get(key).score < score)
            candidates.set(key, c);
        };
        try {
          add(jsonParse(env.document?.getElementById("identity")?.textContent || ""), "identity-element", 100);
        } catch {}
        try {
          const seen = new WeakSet;
          let visited = 0;
          const walk = (node, path = "", depth = 0) => {
            if (!node || typeof node !== "object" || depth > 12 || visited++ > 6000 || seen.has(node))
              return;
            seen.add(node);
            const rank = /activeaccount|currentuser|signedinuser|identity/i.test(path) ? 70 : /user|account/i.test(path) ? 50 : 20;
            add(node, "router-hydration", rank);
            for (const key of Object.keys(node)) {
              try {
                walk(node[key], `${path}.${key}`, depth + 1);
              } catch {}
            }
          };
          walk(env.__staticRouterHydrationData);
        } catch {}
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
            identityUnavailable = true;
            accountRevision++;
            authEpoch++;
            accountGuards.clear();
            deletedFromPage.clear();
            summaries.clear();
            conversations.clear();
            templates.clear();
            localListResults.clear();
            diag.authState = "identity-unverified";
            diag.lastErrorCode = diag.identityAmbiguous ? "AMBIGUOUS_ACCOUNT" : "ACCOUNT_UNVERIFIED";
            addLog({ kind: "event", event: "identity-unavailable", outcome: "guards-invalidated" });
            emit({ type: "account-change" });
            emit({ type: "summaries", chats: [] });
          }
          return identity;
        }
        resolvedIdentitySeen = true;
        if (identityUnavailable) {
          identityUnavailable = false;
          accountRevision++;
          authEpoch++;
          accountGuards.clear();
          diag.authState = diag.authRecoveryNeeded ? "authentication-required" : "unknown";
          if (["ACCOUNT_UNVERIFIED", "AMBIGUOUS_ACCOUNT"].includes(diag.lastErrorCode))
            diag.lastErrorCode = null;
        }
        setAccountScope(key);
        return identity;
      }
      function matchIdentity(candidate, active) {
        if (!active)
          return true;
        if (candidate.localAccountId && !same(candidate.localAccountId, active.localAccountId))
          return false;
        if (candidate.tenantId && !same(candidate.tenantId, active.tenantId))
          return false;
        if (!candidate.localAccountId && candidate.userPrincipalName && active.userPrincipalName && !same(candidate.userPrincipalName, active.userPrincipalName))
          return false;
        return !!(candidate.localAccountId || candidate.userPrincipalName && active.userPrincipalName);
      }
      function safeHeaders(input) {
        const out = {};
        try {
          for (const [key, value] of new H(input || {}))
            if (SAFE_HEADERS.has(key.toLowerCase()))
              out[key.toLowerCase()] = value;
        } catch {}
        return out;
      }
      function routingHeaders(input) {
        const headers = safeHeaders(input);
        delete headers.authorization;
        return headers;
      }
      function credentialUsable(candidate) {
        return candidate && !rejectedAuth.has(candidate.token) && (candidate.expiresAt !== null ? candidate.expiresAt > now() + 30000 : now() - candidate.seenAt < opaqueMaxAgeMs);
      }
      function rejectAuth(auth, op, response, code = "HTTP_401") {
        if (!auth?.token)
          return;
        rejectedAuth.set(auth.token, { epoch: ++authEpoch });
        for (let i = captured.length - 1;i >= 0; i--)
          if (captured[i].token === auth.token)
            captured.splice(i, 1);
        diag.authState = "authentication-required";
        diag.authRecoveryNeeded = true;
        diag.lastAuthOperation = op;
        diag.lastErrorCode = "AUTHENTICATION_REQUIRED";
        const challenge = response?.headers?.get?.("WWW-Authenticate") || "";
        addLog({
          kind: "event",
          operation: op,
          event: "auth-rejected",
          outcome: "quarantined",
          errorCode: code,
          challengePresent: !!challenge,
          claimsChallenge: /insufficient_claims|\bclaims\s*=/i.test(challenge)
        });
      }
      function authenticationRequired(op) {
        diag.authState = "authentication-required";
        diag.authRecoveryNeeded = true;
        diag.lastErrorCode = "AUTHENTICATION_REQUIRED";
        if (op)
          diag.lastAuthOperation = op;
        accountGuards.clear();
        addLog({ kind: "event", operation: op || "Authentication", event: "authentication-required", outcome: "blocked", errorCode: "AUTHENTICATION_REQUIRED" });
        emit({ type: "auth-required", operation: op });
        return makeError((op ? op + ": " : "") + "Microsoft rejected authentication (HTTP 401). " + "The rejected token will not be reused. Close this review, open a conversation in Copilot " + "(sign in again if prompted), then use Check sign-in. Start a NEW deletion review; no delete is retried automatically.", "AUTHENTICATION_REQUIRED", "failed", 401);
      }
      function candidateFromCapture(headers) {
        const token = /^Bearer\s+(.+)$/i.exec(headers.authorization || "")?.[1];
        if (!token)
          return null;
        const jwt = jwtPayload(token);
        if (jwt?.aud && !hasAudience(jwt.aud))
          return null;
        const expiresAt = expiryOf(jwt);
        if (expiresAt !== null && expiresAt <= now() + 30000)
          return null;
        const anchor = /^Oid:([^@]+)@([^@]+)$/i.exec(headers["x-anchormailbox"] || "");
        const active = refreshIdentity();
        if (identityUnavailable || diag.identityAmbiguous)
          return null;
        const oid = cleanId(jwt?.oid || anchor?.[1] || headers["x-routingparameter-sessionkey"]);
        const tid = cleanId(jwt?.tid || anchor?.[2] || headers["x-tenant-id"]);
        if (jwt?.oid && anchor?.[1] && !same(jwt.oid, anchor[1]))
          return null;
        if (jwt?.tid && anchor?.[2] && !same(jwt.tid, anchor[2]))
          return null;
        if (jwt?.tid && headers["x-tenant-id"] && !same(jwt.tid, headers["x-tenant-id"]))
          return null;
        const upn = jwt?.preferred_username || jwt?.upn || !anchor && headers["x-anchormailbox"] || null;
        const result = { token, localAccountId: oid, tenantId: tid, userPrincipalName: upn, headers, source: "observed-successful-request", expiresAt, seenAt: now() };
        if (active && (oid || upn) && !matchIdentity(result, active))
          return null;
        if (!oid && active)
          result.localAccountId = active.localAccountId;
        if (!tid && active)
          result.tenantId = active.tenantId;
        return result;
      }
      function browserSessionCandidate() {
        const active = refreshIdentity();
        if (diag.identityAmbiguous || !active || !identityKey(active)) {
          throw makeError("Open the intended signed-in M365 Copilot account first. Browser-session import requires a verified active account.", "ACCOUNT_UNVERIFIED");
        }
        let profile, nativeSession = null, diagnosticOnly = false, source = "browser-session-native";
        const nativeProfile = (session) => ({
          accessToken: session.token,
          tokenSource: session.source === "websocket" ? "websocket-url" : session.source,
          origin: session.origin,
          capturedAt: Number.isFinite(session.capturedAt) ? new Date(session.capturedAt).toISOString() : "",
          claims: { oid: session.oid, tid: session.tid }
        });
        try {
          const session = typeof env.__ISC4_M365_SESSION__ === "function" ? env.__ISC4_M365_SESSION__({ oid: active.localAccountId, tid: active.tenantId }) : null;
          if (session != null) {
            nativeSession = session;
            profile = nativeProfile(session);
          }
        } catch {
          throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab and open a Copilot chat.", "BROWSER_SESSION_UNAVAILABLE");
        }
        if (!profile) {
          source = "browser-session-companion";
          let raw;
          try {
            raw = env.localStorage?.getItem(BROWSER_SESSION_STORAGE_KEY);
          } catch {
            throw makeError("The M365 page session is not accessible. Reload the signed-in M365 tab and try again.", "BROWSER_SESSION_UNAVAILABLE");
          }
          if (typeof raw !== "string" || !raw || raw.length > 256000) {
            try {
              nativeSession = typeof env.__ISC4_M365_SESSION__ === "function" ? env.__ISC4_M365_SESSION__() : null;
            } catch {
              throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab.", "BROWSER_SESSION_UNAVAILABLE");
            }
            if (nativeSession == null) {
              throw makeError("No recent browser session was captured. Reload this M365 tab after installing ISC4, open a Copilot chat, send a message, then try again.", "BROWSER_SESSION_MISSING");
            }
            diagnosticOnly = true;
            source = "browser-session-native";
            try {
              profile = nativeProfile(nativeSession);
            } catch {
              throw makeError("The captured browser session is unavailable. Reload the signed-in M365 tab.", "BROWSER_SESSION_UNAVAILABLE");
            }
          } else
            profile = jsonParse(raw);
        }
        if (!isObj(profile) || typeof profile.accessToken !== "string" || profile.accessToken.length < 40 || profile.accessToken.length > 16384 || !BROWSER_SESSION_SOURCES.has(profile.tokenSource) || nativeSession && (!isObj(nativeSession) || !NATIVE_SESSION_SOURCES.has(nativeSession.source))) {
          throw makeError("The captured M365 browser session is incomplete or has an unsupported capture source.", "BROWSER_SESSION_INVALID");
        }
        let pageUrl;
        try {
          pageUrl = new URL(env.location?.href);
        } catch {
          throw makeError("The current M365 page is invalid.", "BROWSER_SESSION_INVALID");
        }
        const supportedPage = ["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"].includes(pageUrl.hostname);
        if (!supportedPage || pageUrl.protocol !== "https:" || pageUrl.port || pageUrl.username || pageUrl.password || profile.origin !== pageUrl.origin) {
          throw makeError("The captured session does not match this M365 Copilot tab.", "BROWSER_SESSION_SCOPE_MISMATCH");
        }
        let socketAccount = null;
        if (!nativeSession && profile.endpoint != null && profile.endpoint !== "") {
          let endpointUrl, path;
          try {
            endpointUrl = new URL(profile.endpoint);
            path = decodeURIComponent(endpointUrl.pathname).match(/^\/m365Copilot\/Chathub(?:V2)?\/([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})@([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})\/?$/i);
          } catch {
            throw makeError("The captured M365 chat endpoint is invalid.", "BROWSER_SESSION_INVALID");
          }
          if (endpointUrl.protocol !== "wss:" || !SUBSTRATE_HOSTS.has(endpointUrl.hostname) || endpointUrl.port || endpointUrl.username || endpointUrl.password || endpointUrl.hash || [...endpointUrl.searchParams.keys()].some((key) => /token|authorization|cookie/i.test(key)) || !path) {
            throw makeError("The captured session's chat endpoint is outside the protected M365 scope.", "BROWSER_SESSION_SCOPE_MISMATCH");
          }
          socketAccount = { oid: cleanId(path[1]), tid: cleanId(path[2]) };
        }
        const token = profile.accessToken;
        const jwt = /^[\w-]+\.[\w-]+\.[\w-]+$/.test(token) ? jwtPayload(token) : null;
        const accountId = (value) => typeof value === "string" && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(value) ? value : null;
        const oid = accountId(nativeSession ? nativeSession.oid : socketAccount?.oid || jwt?.oid);
        const tid = accountId(nativeSession ? nativeSession.tid : socketAccount?.tid || jwt?.tid);
        const storedClaims = isObj(profile.claims) ? profile.claims : {};
        if (!oid || !tid || identityKey(active) !== identityKey({ localAccountId: oid, tenantId: tid }) || storedClaims.oid != null && !same(cleanId(storedClaims.oid), oid) || storedClaims.tid != null && !same(cleanId(storedClaims.tid), tid)) {
          throw makeError("The captured session belongs to a different M365 Copilot account. Nothing was imported.", "BROWSER_SESSION_ACCOUNT_MISMATCH");
        }
        const capturedAt = typeof profile.capturedAt === "string" ? Date.parse(profile.capturedAt) : NaN;
        if (!Number.isFinite(capturedAt) || capturedAt > now() + 30000 || now() - capturedAt >= opaqueMaxAgeMs) {
          throw makeError("The captured M365 session is stale. Reload this signed-in M365 tab, open a Copilot chat to establish a fresh connection, then retry the import.", "BROWSER_SESSION_EXPIRED");
        }
        let expiresAt = null;
        if (jwt) {
          expiresAt = expiryOf(jwt);
          if (!isObj(jwt) || !hasAudience(jwt.aud) || !cleanId(jwt.oid) || !cleanId(jwt.tid) || !same(cleanId(jwt.oid), oid) || !same(cleanId(jwt.tid), tid) || typeof jwt.exp !== "number" || !Number.isFinite(jwt.exp) || expiresAt === null || expiresAt <= now() + 30000 || jwt.nbf !== undefined && (typeof jwt.nbf !== "number" || !Number.isFinite(jwt.nbf) || expiry(jwt.nbf) > now() + 30000) || storedClaims.aud != null && !hasAudience(storedClaims.aud) || storedClaims.exp != null && expiry(storedClaims.exp) !== expiresAt) {
            throw makeError("The captured token has the wrong resource, account, or expiry for ISC4's M365 history requests.", "BROWSER_SESSION_TOKEN_REJECTED");
          }
        } else {
          if (profile.tokenSource !== "websocket-url" || !nativeSession && (profile.endpointConfirmed !== true || !socketAccount)) {
            throw makeError("An encrypted M365 session requires a confirmed Copilot chat socket.", "BROWSER_SESSION_INVALID");
          }
          let header;
          try {
            header = jsonParse(decoder.decode(bytes64(token.split(".")[0])));
          } catch {
            header = null;
          }
          const key = token.split(".")[1];
          const supportedKey = header?.alg === "dir" && key === "" || ["RSA-OAEP", "RSA-OAEP-256"].includes(header?.alg) && /^[\w-]+$/.test(key || "");
          if (!/^ey[\w-]+\.[\w-]*\.[\w-]+\.[\w-]+\.[\w-]+$/.test(token) || !supportedKey || !["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"].includes(header?.enc) || storedClaims.oid && !same(cleanId(storedClaims.oid), oid) || storedClaims.tid && !same(cleanId(storedClaims.tid), tid)) {
            throw makeError("The captured M365 token format is not supported by ISC4.", "BROWSER_SESSION_TOKEN_REJECTED");
          }
        }
        const principal = jwt?.preferred_username || jwt?.upn || storedClaims.upn;
        const candidate = {
          token,
          localAccountId: oid,
          tenantId: tid,
          userPrincipalName: typeof principal === "string" ? principal : null,
          headers: {},
          source,
          expiresAt,
          seenAt: capturedAt
        };
        if (rejectedAuth.has(token)) {
          throw makeError("This M365 session was already rejected and cannot be reused. Capture a fresh Copilot session.", "BROWSER_SESSION_REJECTED");
        }
        if (diagnosticOnly) {
          throw makeError("No recent browser session was captured for the selected M365 account. Open its Copilot chat and retry.", "BROWSER_SESSION_MISSING");
        }
        return candidate;
      }
      function browserSessionStatus() {
        try {
          const candidate = browserSessionCandidate();
          return { state: "ready", source: candidate.source === "browser-session-native" ? "native" : "companion" };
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
          if (Object.hasOwn(states, error?.code))
            return { state: states[error.code], code: error.code };
          if (error?.code === "BROWSER_SESSION_MISSING") {
            try {
              const native = typeof env.__ISC4_M365_SESSION_STATUS__ === "function" ? env.__ISC4_M365_SESSION_STATUS__() : null;
              if (["waiting", "expired", "unavailable"].includes(native?.state))
                return { state: native.state };
              return { state: typeof env.__ISC4_M365_SESSION__ === "function" ? "waiting" : "unavailable" };
            } catch {}
          }
          return { state: "unavailable" };
        }
      }
      function importBrowserSession() {
        const candidate = browserSessionCandidate();
        if (!acceptAuth(candidate)) {
          throw makeError("The browser session or active account changed. Capture a fresh Copilot session and retry.", "BROWSER_SESSION_REJECTED");
        }
        addLog({ kind: "event", operation: "GetChats", event: "browser-session-imported", outcome: "in-memory-only", source: candidate.source });
        return { source: candidate.source, expiresAt: candidate.expiresAt, accountVerified: true };
      }
      function acceptAuth(candidate, { operation, hostRequest = false, startedEpoch = -1 } = {}) {
        if (!candidate || identityUnavailable || diag.identityAmbiguous)
          return false;
        const rejected = rejectedAuth.get(candidate.token);
        if (rejected && (!hostRequest || startedEpoch < rejected.epoch))
          return false;
        if (rejected)
          rejectedAuth.delete(candidate.token);
        const key = identityKey(candidate);
        setAccountScope(key);
        const existing = captured.findIndex((c) => c.token === candidate.token);
        const previous = existing >= 0 ? captured[existing] : null;
        const operations = new Set(previous?.operations || []);
        if (operation)
          operations.add(operation);
        if (existing >= 0)
          captured.splice(existing, 1);
        captured.push({ ...candidate, operations: [...operations] });
        diag.authState = candidate.source === "exporter-successful-request" ? "request-success" : candidate.source.startsWith("browser-session-") ? "session-imported" : "observed-success";
        diag.authRecoveryNeeded = false;
        if (captured.length > 8)
          captured.shift();
        emit({ type: "auth", source: candidate.source });
        return true;
      }
      function addSummary(item, source) {
        const next = normalizeSummary(item, source);
        if (!next)
          return;
        if (deletedFromPage.has(next.conversationId) && ["page-link", "current-url"].includes(source))
          return;
        const prev = summaries.get(next.conversationId);
        if (prev) {
          if (["page-link", "current-url"].includes(source) && !["page-link", "current-url"].includes(prev.source)) {
            next.chatName = prev.chatName || next.chatName;
            next.source = prev.source;
          }
          if (!next.chatName)
            next.chatName = prev.chatName;
          if (next.createTimeUtc === null)
            next.createTimeUtc = prev.createTimeUtc;
          if (next.updateTimeUtc === null)
            next.updateTimeUtc = prev.updateTimeUtc;
        }
        summaries.set(next.conversationId, next);
      }
      function observe(meta, data, observation = null) {
        const ep = endpoint(meta.url, env.location?.href);
        if (!ep || String(meta.method || "GET").toUpperCase() !== "GET")
          return;
        const auth = candidateFromCapture(meta.headers);
        if (identityUnavailable || diag.identityAmbiguous || observation && meta.accountRevision !== accountRevision)
          return;
        if (meta.headers.authorization && !auth)
          return;
        const request = jsonParse(ep.url.searchParams.get("request") || "{}") || {};
        const stats = responseStats(ep.op, data, request.conversationId);
        if (stats.outcome !== "success") {
          if (observation)
            addLog({
              kind: "observation",
              operation: ep.op,
              method: "GET",
              status: observation.status,
              durationMs: observation.durationMs,
              source: observation.source,
              ...stats
            });
          return;
        }
        if (auth && !observation) {
          const previous = captured.find((candidate) => candidate.token === auth.token);
          if (auth.expiresAt === null && previous)
            auth.seenAt = previous.seenAt;
          auth.source = "exporter-successful-request";
          auth.headers = { ...auth.headers };
          delete auth.headers["x-scenario"];
          delete auth.headers["x-variants"];
        }
        if (auth && !acceptAuth(auth, { operation: ep.op, hostRequest: !!observation, startedEpoch: meta.authEpoch ?? -1 }))
          return;
        if (observation)
          addLog({
            kind: "observation",
            operation: ep.op,
            method: "GET",
            status: observation.status,
            durationMs: observation.durationMs,
            source: observation.source,
            ...ep.op === "GetConversation" ? { conversationId: cleanId(request.conversationId) } : {},
            ...responseStats(ep.op, data, request.conversationId)
          });
        if (observation) {
          const previous = templates.get(ep.op);
          const observedCursors = new Set(previous?.cursorFields || []);
          for (const key of CURSORS)
            if (Object.prototype.hasOwnProperty.call(request, key))
              observedCursors.add(key);
          const initialRequest = { ...request };
          for (const key of CURSORS)
            delete initialRequest[key];
          const templateUrl = new URL(ep.url);
          templateUrl.searchParams.delete("request");
          let continuationPage = CURSORS.some((key) => request[key] !== undefined && request[key] !== null && request[key] !== "");
          const pagingKey = (key) => /^(?:cursor|continuationToken|nextToken|skipToken|pageToken|\$skiptoken|page|pageNumber|pageIndex|offset|skip|\$skip)$/i.test(key);
          for (const [key, value] of [...templateUrl.searchParams]) {
            if (!pagingKey(key))
              continue;
            if (!/^(?:0|1)?$/.test(value) || !/^page/i.test(key) && value !== "0")
              continuationPage = true;
            templateUrl.searchParams.delete(key);
          }
          for (const key of Object.keys(initialRequest)) {
            if (!pagingKey(key))
              continue;
            const value = String(initialRequest[key] ?? "");
            if (!/^(?:0|1)?$/.test(value) || !/^page/i.test(key) && value !== "0")
              continuationPage = true;
            delete initialRequest[key];
          }
          const retainBase = ep.op === "GetChats" && continuationPage && previous;
          templates.set(ep.op, {
            url: retainBase ? previous.url : templateUrl.href,
            request: retainBase ? previous.request : initialRequest,
            headers: routingHeaders(meta.headers),
            cursorFields: [...observedCursors],
            initialPageObserved: !continuationPage || !!previous?.initialPageObserved,
            accountScope,
            provenance: "host-observed"
          });
        }
        if (ep.op === "GetChats") {
          const list = unwrapList(data);
          if (!list)
            return;
          for (const item of list.items)
            addSummary(item, "observed-list");
          emit({ type: "summaries", chats: [...summaries.values()] });
        } else {
          try {
            const conv = unwrapConversation(data, request.conversationId);
            if (!conv)
              return;
            conversations.set(conv.conversationId, data);
            addSummary(conv, "observed-conversation");
            emit({ type: "conversation", conversationId: conv.conversationId, conversation: data });
            emit({ type: "summaries", chats: [...summaries.values()] });
          } catch {
            warn("CONVERSATION_ID_MISMATCH", "A response did not match its requested conversation ID.");
          }
        }
      }
      function fetchMeta(input, init) {
        const url = typeof input === "string" || input instanceof URL ? String(input) : input?.url;
        if (!endpoint(url, env.location?.href))
          return null;
        const method = init?.method ?? input?.method ?? "GET";
        if (String(method).toUpperCase() !== "GET")
          return null;
        refreshIdentity();
        const headers = safeHeaders(init?.headers !== undefined ? init.headers : input?.headers);
        return { url, method, headers, authEpoch, accountRevision };
      }
      function logObservationFailure(meta, status, started, outcome, source, errorCode) {
        const target = endpoint(meta.url, env.location?.href);
        if (!target || String(meta.method || "GET").toUpperCase() !== "GET")
          return;
        const request = jsonParse(target.url.searchParams.get("request") || "{}");
        if (status === 401) {
          const candidate = candidateFromCapture(meta.headers);
          if (candidate)
            rejectAuth(candidate, target.op);
        }
        addLog({
          kind: "observation",
          operation: target.op,
          method: "GET",
          status,
          durationMs: Math.max(0, now() - started),
          outcome,
          source,
          errorCode,
          ...target.op === "GetConversation" ? { conversationId: cleanId(request?.conversationId) } : {}
        });
      }
      function installHooks() {
        if (installed)
          return;
        installed = true;
        if (nativeFetch) {
          const previous = env.fetch;
          fetchHook = function(input, init) {
            const meta = fetchMeta(input, init);
            const started = now();
            let pending;
            try {
              pending = Reflect.apply(previous, this, arguments);
            } catch (error) {
              if (meta)
                logObservationFailure(meta, null, started, "network-error", "fetch", "NETWORK_ERROR");
              throw error;
            }
            if (meta)
              Promise.resolve(pending).then((response) => {
                if (!response?.ok) {
                  logObservationFailure(meta, response?.status, started, "http-error", "fetch", "HTTP_ERROR");
                  return;
                }
                try {
                  response.clone().json().then((data) => observe(meta, data, {
                    status: response.status,
                    durationMs: Math.max(0, now() - started),
                    source: "fetch"
                  })).catch(() => logObservationFailure(meta, response.status, started, "invalid-response", "fetch", "UNREADABLE_JSON"));
                } catch {
                  logObservationFailure(meta, response.status, started, "invalid-response", "fetch", "BODY_UNAVAILABLE");
                }
              }).catch(() => logObservationFailure(meta, null, started, "network-error", "fetch", "NETWORK_ERROR"));
            return pending;
          };
          env.fetch = fetchHook;
          diag.hooksFetch = true;
          restoreHooks.push(() => {
            if (env.fetch === fetchHook)
              env.fetch = previous;
          });
        }
        const proto = env.XMLHttpRequest?.prototype;
        if (proto && proto.open && proto.send && proto.setRequestHeader) {
          const { open: oldOpen, send: oldSend, setRequestHeader: oldHeader } = proto, states = new WeakMap;
          const open = function(method, url) {
            states.set(this, { method, url: String(url), headers: {} });
            return Reflect.apply(oldOpen, this, arguments);
          };
          const header = function(name, value) {
            const result = Reflect.apply(oldHeader, this, arguments);
            const state = states.get(this), key = String(name).toLowerCase();
            if (state && SAFE_HEADERS.has(key))
              state.headers[key] = state.headers[key] ? `${state.headers[key]}, ${value}` : String(value);
            return result;
          };
          const send = function() {
            const state = states.get(this);
            if (state && endpoint(state.url, env.location?.href) && String(state.method).toUpperCase() === "GET")
              refreshIdentity();
            const meta = state ? { ...state, headers: { ...state.headers }, authEpoch, accountRevision } : null;
            const started = now();
            let finished = false;
            if (meta && endpoint(meta.url, env.location?.href))
              this.addEventListener("load", () => {
                if (finished)
                  return;
                finished = true;
                if (this.status < 200 || this.status >= 300) {
                  logObservationFailure(meta, this.status, started, "http-error", "xhr", "HTTP_ERROR");
                  return;
                }
                try {
                  const data = this.responseType === "json" ? this.response : this.responseType === "" || this.responseType === "text" ? jsonParse(this.responseText) : null;
                  if (data)
                    observe(meta, data, { status: this.status, durationMs: Math.max(0, now() - started), source: "xhr" });
                  else
                    logObservationFailure(meta, this.status, started, "invalid-response", "xhr", "UNREADABLE_JSON");
                } catch {
                  logObservationFailure(meta, this.status, started, "invalid-response", "xhr", "BODY_UNAVAILABLE");
                }
              }, { once: true });
            if (meta && endpoint(meta.url, env.location?.href))
              for (const event of ["error", "abort", "timeout"])
                this.addEventListener(event, () => {
                  if (finished)
                    return;
                  finished = true;
                  logObservationFailure(meta, this.status, started, "network-error", "xhr", event === "timeout" ? "TIMEOUT" : event === "abort" ? "ABORTED" : "NETWORK_ERROR");
                }, { once: true });
            return Reflect.apply(oldSend, this, arguments);
          };
          proto.open = open;
          proto.setRequestHeader = header;
          proto.send = send;
          diag.hooksXhr = true;
          restoreHooks.push(() => {
            if (proto.open === open)
              proto.open = oldOpen;
            if (proto.send === send)
              proto.send = oldSend;
            if (proto.setRequestHeader === header)
              proto.setRequestHeader = oldHeader;
          });
        }
      }
      function storageEntries() {
        const entries = [];
        for (const name of ["localStorage", "sessionStorage"]) {
          try {
            const store = env[name];
            for (let i = 0;store && i < Math.min(store.length, 6000); i++) {
              const key = store.key(i);
              if (key === BROWSER_SESSION_STORAGE_KEY)
                continue;
              const raw = store.getItem(key);
              if (typeof raw !== "string" || raw.length < 10 || raw.length > 2000000)
                continue;
              const value = jsonParse(raw);
              if (value !== null)
                entries.push({ key, value, storage: name });
            }
          } catch {}
        }
        diag.scannedEntries = entries.length;
        return entries;
      }
      async function encryptionKey() {
        try {
          const text = String(env.document?.cookie || "").split(";").map((v) => v.trim()).find((v) => v.startsWith("msal.cache.encryption="));
          if (!text)
            return null;
          const cookie = jsonParse(decodeURIComponent(text.slice(text.indexOf("=") + 1)));
          if (!cookie?.key)
            return null;
          return await cryptoApi.subtle.importKey("raw", bytes64(cookie.key), "HKDF", false, ["deriveKey"]);
        } catch {
          return null;
        }
      }
      async function decryptedEntry(payload, key, clientId) {
        const derived = await cryptoApi.subtle.deriveKey({ name: "HKDF", salt: bytes64(payload.nonce), hash: "SHA-256", info: encoder.encode(clientId) }, key, { name: "AES-GCM", length: 256 }, false, ["decrypt"]);
        const plain = await cryptoApi.subtle.decrypt({ name: "AES-GCM", iv: new Uint8Array(12) }, derived, bytes64(payload.data));
        return jsonParse(decoder.decode(plain));
      }
      function cacheCandidate(entry, cacheKey) {
        if (!isObj(entry))
          return null;
        const type = String(entry.credentialType || entry.credential_type || "").toLowerCase();
        if (!type.startsWith("accesstoken"))
          return null;
        if (/refreshtoken|idtoken/i.test(cacheKey) && !/accesstoken/i.test(cacheKey))
          return null;
        const token = entry.secret || entry.accessToken;
        if (typeof token !== "string" || !token)
          return null;
        const jwt = jwtPayload(token);
        const target = String(entry.target || entry.scopes || "");
        if (jwt?.aud ? !hasAudience(jwt.aud) : !(/https:\/\/(?:substrate\.office\.com|substrate\.svc\.cloud\.microsoft)\/sydney(?:\/|\s|$)/i.test(target) && type.startsWith("accesstoken")))
          return null;
        const expiresAt = expiryOf(jwt, entry);
        if (expiresAt !== null && expiresAt <= now() + 30000)
          return null;
        if (expiresAt === null)
          return null;
        const oid = cleanId(jwt?.oid || entry.localAccountId || entry.local_account_id);
        const tid = cleanId(jwt?.tid || entry.realm || entry.tenantId);
        if (jwt?.tid && entry.realm && !same(jwt.tid, entry.realm))
          return null;
        if (jwt?.oid && entry.localAccountId && !same(jwt.oid, entry.localAccountId))
          return null;
        if (!oid || !tid)
          return null;
        const audienceValues = Array.isArray(jwt?.aud) ? jwt.aud : [jwt?.aud];
        const sydneyAudience = audienceValues.some((aud) => typeof aud === "string" && AUDIENCES.has(aud.replace(/\/+$/, "").toLowerCase()) && /\/sydney\/*$/i.test(aud));
        return {
          token,
          localAccountId: oid,
          tenantId: tid,
          userPrincipalName: jwt?.preferred_username || jwt?.upn || entry.username || null,
          headers: {},
          source: "browser-cache",
          expiresAt,
          seenAt: 0,
          audienceRank: sydneyAudience ? 2 : jwt?.aud ? 0 : 1
        };
      }
      async function scanCache(active) {
        const entries = storageEntries();
        const clients = new Set([DEFAULT_CLIENT]);
        if (active?.clientId)
          clients.add(active.clientId);
        const indexedContexts = new Map;
        for (const entry of entries) {
          const match = /^msal(?:\.\d+)?\.token\.keys\.(.+)$/.exec(entry.key);
          if (match && cleanId(match[1])) {
            clients.add(match[1]);
            for (const key of Array.isArray(entry.value?.accessToken) ? entry.value.accessToken : [])
              if (typeof key === "string")
                indexedContexts.set(key, match[1]);
          }
          if (typeof entry.value?.clientId === "string")
            clients.add(entry.value.clientId);
          if (/accesstoken/i.test(entry.key))
            for (const match of entry.key.match(GUID) || [])
              clients.add(match);
        }
        const key = await encryptionKey();
        const candidates = [];
        for (const entry of entries) {
          let parsed = entry.value;
          if (isObj(parsed) && parsed.nonce && parsed.data) {
            if (!key)
              continue;
            const contexts = [...new Set([indexedContexts.get(entry.key), parsed.clientId, ...clients].filter(Boolean))].slice(0, 32);
            parsed = null;
            for (const clientId of contexts) {
              try {
                parsed = await decryptedEntry(entry.value, key, clientId);
                if (parsed)
                  break;
              } catch {}
            }
          }
          const c = cacheCandidate(parsed, entry.key);
          if (c && matchIdentity(c, active))
            candidates.push(c);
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
        const eligible = (c) => c.token !== authOptions.excludeToken && credentialUsable(c) && matchIdentity(c, active) && (!expectedScope || identityKey(c) === expectedScope);
        const usable = captured.filter(eligible);
        usable.sort((a, b) => Number(b.operations?.includes(authOptions.operation)) - Number(a.operations?.includes(authOptions.operation)) || b.seenAt - a.seenAt);
        if (usable.length && !authOptions.forceCache)
          return { ...usable[0], headers: { ...usable[0].headers } };
        const scanned = await scanCache(active);
        refreshIdentity();
        if (revision !== accountRevision)
          throw makeError("The active account changed during authentication. Start again.", "ACCOUNT_CHANGED");
        const candidates = scanned.filter(eligible);
        const accounts = new Set(candidates.map(identityKey));
        if (!active && !expectedScope && accounts.size > 1) {
          diag.lastErrorCode = "AMBIGUOUS_ACCOUNT";
          throw makeError("Multiple signed-in accounts were found. Open a conversation in the intended Copilot account, then retry.", "AMBIGUOUS_ACCOUNT");
        }
        candidates.sort((a, b) => b.audienceRank - a.audienceRank || b.expiresAt - a.expiresAt);
        if (!candidates.length) {
          if (diag.authRecoveryNeeded)
            throw authenticationRequired(authOptions.operation);
          diag.lastErrorCode = "NO_USABLE_AUTH";
          throw makeError("No current Substrate access token matches this Copilot account. Open or refresh a conversation in Copilot, wait for it to load, then use Check sign-in. Captured conversations can still be exported.", "NO_USABLE_AUTH");
        }
        const result = candidates[0];
        setAccountScope(identityKey(result));
        diag.authState = "cache-candidate";
        emit({ type: "auth", source: result.source });
        return result;
      }
      async function guardedAuth(handle) {
        const saved = accountGuards.get(handle);
        if (!saved)
          throw makeError("The account review expired or changed. Start a new deletion review.", "ACCOUNT_GUARD_INVALID");
        let auth;
        try {
          auth = await getAuth({ expectedScope: saved.scope });
        } catch (error) {
          throw makeError("The reviewed account can no longer be authenticated. Refresh Copilot and start a new deletion review.", error.code || diag.lastErrorCode || "AUTH_UNAVAILABLE", "failed", error.httpStatus ?? null);
        }
        const active = refreshIdentity();
        if (diag.identityAmbiguous || !accountGuards.has(handle) || saved.revision !== accountRevision || saved.scope !== accountScope || identityKey(auth) !== saved.scope || active && identityKey(active) !== saved.scope) {
          throw makeError("The signed-in account changed. Deletion was blocked; start a new review.", "ACCOUNT_CHANGED");
        }
        return auth;
      }
      async function getAccountGuard() {
        const auth = await getAuth();
        const active = refreshIdentity(), scope = identityKey(auth);
        if (diag.identityAmbiguous || !scope || scope !== accountScope || active && identityKey(active) !== scope) {
          throw makeError("The active account could not be identified safely for deletion. Open the intended Copilot account and retry.", "ACCOUNT_UNVERIFIED");
        }
        for (const [handle, saved] of accountGuards)
          if (saved.scope === scope && saved.revision === accountRevision)
            return handle;
        const handle = uuid();
        accountGuards.set(handle, { scope, revision: accountRevision });
        return handle;
      }
      async function assertAccountGuard(handle) {
        await guardedAuth(handle);
        return true;
      }
      function deleteBodyFailure(body, conversationId) {
        if (body === false)
          return "DELETE_APPLICATION_ERROR";
        if (body === null || body === true)
          return null;
        if (!isObj(body) && !Array.isArray(body))
          return typeof body === "string" && /^(?:success|ok)$/i.test(body) ? null : "DELETE_UNRECOGNIZED_RESPONSE";
        const queue = [body], seen = new Set;
        while (queue.length && seen.size < 60) {
          const node = queue.shift();
          if (!node || typeof node !== "object" || seen.has(node))
            continue;
          seen.add(node);
          if (Array.isArray(node)) {
            queue.push(...node.slice(0, 100));
            continue;
          }
          for (const key of ["success", "isSuccess", "succeeded", "deleted"])
            if (node[key] === false)
              return "DELETE_APPLICATION_ERROR";
          for (const key of ["error", "errors", "failure", "failures", "failedConversationIds"]) {
            const value = node[key];
            if (value && (!Array.isArray(value) || value.length))
              return "DELETE_APPLICATION_ERROR";
          }
          if (Number.isFinite(node.deletedCount) && node.deletedCount < 1)
            return "DELETE_APPLICATION_ERROR";
          for (const key of ["status", "statusCode", "value", "result"]) {
            if (typeof node[key] === "string" && /^(?:failed|failure|error|denied|forbidden|unauthorized)$/i.test(node[key]))
              return "DELETE_APPLICATION_ERROR";
            if (["status", "statusCode"].includes(key) && Number.isFinite(node[key]) && node[key] >= 400)
              return "DELETE_APPLICATION_ERROR";
          }
          if (node.errorCode && !/^(?:0|ok|success)$/i.test(String(node.errorCode)))
            return "DELETE_APPLICATION_ERROR";
          for (const key of ["deletedConversationIds", "conversationIdsDeleted", "deletedIds"]) {
            if (Array.isArray(node[key]) && (node[key].length !== 1 || node[key][0] !== conversationId))
              return "DELETE_ID_MISMATCH";
          }
          for (const key of ["data", "result", "response", "results", "value"])
            if (node[key] && typeof node[key] === "object")
              queue.push(node[key]);
        }
        return null;
      }
      function canAttemptDelete(id) {
        refreshIdentity();
        return !!accountScope && !!cleanId(id) && !deleteAttempts.has(accountScope + "\x00" + canonicalId(id));
      }
      async function deleteConversation(id, { accountGuard, shouldStop } = {}) {
        const checkStop = () => {
          if (shouldStop?.() === true)
            throw Object.assign(makeError("Deletion cancelled before a delete request was sent.", "CANCELLED"), { postSent: false });
        };
        checkStop();
        const conversationId = cleanId(id);
        if (!conversationId)
          throw makeError("Invalid conversation ID.", "INVALID_ID");
        if (!nativeFetch)
          throw makeError("This browser does not provide fetch.", "FETCH_UNAVAILABLE");
        let auth;
        try {
          auth = await guardedAuth(accountGuard);
        } catch (error) {
          error.postSent = false;
          addLog({ kind: "event", operation: "DeleteConversation", conversationId, outcome: "blocked", errorCode: error.code || "AUTH_UNAVAILABLE" });
          throw error;
        }
        checkStop();
        const attemptKey = accountScope + "\x00" + canonicalId(conversationId);
        if (deleteAttempts.has(attemptKey)) {
          throw Object.assign(makeError("A delete request for this conversation was already sent in this account session. Check its server state before a new review after refreshing the page.", "DELETE_ALREADY_ATTEMPTED"), { postSent: false });
        }
        const revision = accountRevision;
        const headers = requestHeaders(auth, "DeleteConversation");
        headers["x-scenario"] = "OfficeWebIncludedCopilot";
        delete headers["x-variants"];
        const request = { conversationIdsToDelete: [conversationId], source: "officeweb", traceId: uuid() };
        const Controller = env.AbortController || globalThis.AbortController;
        const controller = new Controller;
        const started = now();
        let response, logged = false;
        const logAttempt = (outcome, errorCode) => {
          if (logged)
            return;
          logged = true;
          if (revision !== accountRevision) {
            addLog({ kind: "event", event: "previous-account-request-ended", operation: "DeleteConversation", outcome });
            return;
          }
          addLog({
            kind: "api",
            operation: "DeleteConversation",
            method: "POST",
            source: "exporter",
            conversationId,
            status: response?.status,
            durationMs: Math.max(0, now() - started),
            attempt: 1,
            outcome,
            errorCode,
            verified: false
          });
        };
        checkStop();
        const active = refreshIdentity(), savedGuard = accountGuards.get(accountGuard);
        if (identityUnavailable || diag.identityAmbiguous || !savedGuard || savedGuard.revision !== accountRevision || savedGuard.scope !== accountScope || identityKey(auth) !== savedGuard.scope || active && identityKey(active) !== savedGuard.scope) {
          throw Object.assign(makeError("The signed-in account changed before deletion. Start a new review.", "ACCOUNT_CHANGED"), { postSent: false });
        }
        const timeout = setTimer(() => controller.abort(), options.timeoutMs ?? 25000);
        deleteAttempts.add(attemptKey);
        try {
          response = await exporterFetch(`${BASE}/DeleteConversation`, {
            method: "POST",
            headers,
            body: JSON.stringify(request),
            signal: controller.signal,
            redirect: "error"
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
            try {
              text = await response.text();
            } catch {
              logAttempt("unknown", "DELETE_BODY_UNREADABLE");
              throw makeError("Microsoft accepted the HTTP request but its response could not be read. The deletion outcome is unknown; no retry was sent.", "DELETE_BODY_UNREADABLE", "unknown", response.status);
            }
            if (text.trim()) {
              try {
                body = JSON.parse(text);
              } catch {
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
            summaries.delete(conversationId);
            conversations.delete(conversationId);
            deletedFromPage.add(conversationId);
            emit({ type: "deleted", ...result });
            emit({ type: "summaries", chats: [...summaries.values()] });
          }
          return result;
        } catch (error) {
          if (error.code) {
            error.postSent = true;
            throw error;
          }
          logAttempt("unknown", controller.signal.aborted ? "DELETE_TIMEOUT" : "DELETE_NETWORK_ERROR");
          throw Object.assign(makeError(controller.signal.aborted ? "The delete request timed out. Its outcome is unknown; check Copilot before trying again. No automatic retry was sent." : "The delete request lost its response. Its outcome is unknown; check Copilot before trying again. No automatic retry was sent.", controller.signal.aborted ? "DELETE_TIMEOUT" : "DELETE_NETWORK_ERROR", "unknown", response?.status ?? null), { postSent: true });
        } finally {
          clearTimer(timeout);
        }
      }
      function activeListProfile() {
        return ["legacy-2.0.3", "no-thread-filter"].includes(listProfile) ? listProfile : templates.get("GetChats")?.accountScope === accountScope ? "host-observed" : "exporter-default";
      }
      function buildUrl(op, fields = {}) {
        const legacy = op === "GetChats" && ["legacy-2.0.3", "no-thread-filter"].includes(listProfile);
        const stored = templates.get(op);
        const template = !legacy && stored?.accountScope === accountScope ? stored : null;
        const u = new URL(template?.url || `${BASE}/${op}`);
        const defaults = op === "GetChats" ? { source: "officeweb", threadType: "webchat" } : { source: "officeweb" };
        const request = { ...template ? template.request : defaults };
        if (op === "GetChats" && listProfile === "no-thread-filter")
          delete request.threadType;
        for (const [name, value] of Object.entries({ ...fields, traceId: uuid().replace(/-/g, "") })) {
          const key = Object.keys(request).find((k) => k.toLowerCase() === name.toLowerCase()) || name;
          request[key] = value;
        }
        for (const key of CURSORS)
          if (!Object.prototype.hasOwnProperty.call(fields, key))
            delete request[key];
        u.searchParams.set("request", JSON.stringify(request));
        if (legacy)
          u.searchParams.set("variants", LEGACY_VARIANTS);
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
        Object.assign(out, routingHeaders(auth.headers), routingHeaders(scopedOperationHeaders));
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
          if (Number.isFinite(ms))
            return ms;
        }
        return 1000 * 2 ** attempt;
      }
      async function requestJson(url, op, context = {}) {
        if (!nativeFetch)
          throw new Error("This browser does not provide fetch.");
        const target = endpoint(url, env.location?.href);
        if (!target || target.op !== op)
          throw new Error("Rejected a continuation URL outside the expected Microsoft endpoint.");
        const request = jsonParse(target.url.searchParams.get("request") || "{}");
        const details = {
          kind: "api",
          operation: op,
          method: "GET",
          source: "exporter",
          page: context.page,
          ...op === "GetConversation" ? { conversationId: cleanId(request?.conversationId) } : {}
        };
        const checkStop = () => {
          if (context.shouldStop?.())
            throw makeError("Operation stopped before another read request.", "CANCELLED");
        };
        checkStop();
        let auth, reselected = false;
        try {
          auth = await getAuth({ operation: op });
        } catch (error) {
          addLog({ kind: "event", operation: op, outcome: "blocked", errorCode: diag.lastErrorCode || "AUTH_UNAVAILABLE" });
          throw error;
        }
        const requestScope = identityKey(auth), requestRevision = accountRevision;
        const maxRetries = options.maxRetries ?? 2;
        let attemptNumber = 0;
        for (let attempt = 0;attempt <= maxRetries; attempt++) {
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
          const controller = new Controller;
          const timeout = setTimer(() => controller.abort(), options.timeoutMs ?? 25000);
          const started = now();
          let response, logged = false;
          attemptNumber++;
          const logAttempt = (outcome, extra = {}) => {
            if (logged)
              return;
            logged = true;
            if (requestRevision !== accountRevision)
              return;
            addLog({ ...details, status: response?.status, attempt: attemptNumber, durationMs: Math.max(0, now() - started), outcome, ...extra });
          };
          try {
            response = await exporterFetch(target.url.href, { method: "GET", headers, signal: controller.signal, redirect: "error" });
            diag.lastHttpStatus = response.status;
            if (response.status === 401) {
              rejectAuth(auth, op, response);
              logAttempt("auth-rejected", { errorCode: "HTTP_401" });
              clearTimer(timeout);
              checkStop();
              if (reselected)
                throw authenticationRequired(op);
              reselected = true;
              const failedToken = auth.token;
              try {
                auth = await getAuth({ excludeToken: failedToken, operation: op, expectedScope: requestScope });
              } catch (error) {
                if (error.code === "ACCOUNT_CHANGED" || error.code === "AMBIGUOUS_ACCOUNT")
                  throw error;
                if (error.code === "AUTHENTICATION_REQUIRED")
                  throw error;
                throw authenticationRequired(op);
              }
              addLog({ kind: "event", operation: op, event: "auth-reselect", outcome: "retry-once", source: auth.source });
              attempt--;
              continue;
            }
            if ([429, 500, 502, 503, 504].includes(response.status) && attempt < maxRetries) {
              const delay = retryDelay(response, attempt);
              if (delay > (options.maxRetryDelayMs ?? 30000)) {
                logAttempt("http-error", { errorCode: "RETRY_DELAY_EXCEEDED", retryDelayMs: delay });
                throw makeError(`Microsoft requested a longer retry delay (HTTP ${response.status}). Try again later.`, "RETRY_DELAY_EXCEEDED", "failed", response.status);
              }
              logAttempt("retry", { errorCode: `HTTP_${response.status}`, retryDelayMs: delay });
              clearTimer(timeout);
              await new Promise((resolve) => setTimer(resolve, options.retryDelayOverrideMs ?? delay));
              checkStop();
              continue;
            }
            if (!response.ok) {
              logAttempt("http-error", { errorCode: `HTTP_${response.status}` });
              throw makeError(`${op} failed with HTTP ${response.status}${response.status === 403 ? ": this account or policy does not permit this request" : ""}.`, `HTTP_${response.status}`, "failed", response.status);
            }
            let data;
            try {
              data = await response.json();
            } catch {
              logAttempt("invalid-response", { errorCode: "UNREADABLE_JSON" });
              throw makeError(`${op} returned an unreadable JSON response.`, "UNREADABLE_JSON", "failed", response.status);
            }
            refreshIdentity();
            if (requestRevision !== accountRevision)
              throw makeError("The signed-in account changed while the response was loading. The old account response was discarded.", "ACCOUNT_CHANGED");
            if (op === "GetChats") {
              const cleanLocal = (value) => typeof value === "string" ? value.replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]").replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]").slice(0, 4000) : null;
              const result = field(data, "result");
              localListResults.set(activeListProfile(), {
                requestProfile: activeListProfile(),
                httpStatus: response.status,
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
                rejectAuth(auth, op, response, "API_AUTHENTICATION_ERROR");
                accountGuards.clear();
                throw makeError(op + " returned HTTP " + response.status + " but its JSON reports an authentication error. No deletion was sent by this read. Open Copilot itself, complete sign-in and start a new review.", "API_AUTHENTICATION_ERROR", "failed", response.status);
              }
              throw makeError(op + " returned HTTP " + response.status + " but " + (stats.outcome === "application-error" ? "its JSON reports an API error (" + stats.applicationCategory + ")." : "its list/message structure is not safe to use.") + " Download logs for the structural diagnosis. The response was not treated as an empty successful history.", stats.errorCode || "INVALID_RESPONSE", "failed", response.status);
            }
            observe({ url: target.url.href, method: "GET", headers }, data);
            diag.lastErrorCode = null;
            checkStop();
            return data;
          } catch (err) {
            if (controller.signal.aborted) {
              logAttempt("timeout", { errorCode: "TIMEOUT" });
              throw makeError(`${op} timed out. Open Copilot and retry.`, "TIMEOUT", "failed", response?.status ?? null);
            }
            if (err.code)
              throw err;
            logAttempt("network-error", { errorCode: "NETWORK_ERROR" });
            throw makeError(`${op} could not reach Microsoft. Check the connection and retry.`, "NETWORK_ERROR", "failed", response?.status ?? null);
          } finally {
            clearTimer(timeout);
          }
        }
        throw new Error(`${op} could not be completed.`);
      }
      function paginationInfo(raw, listEnvelope, op) {
        const chosen = unwrapList(raw);
        const nodes = [...chosen?.parents || [], listEnvelope].filter(isObj);
        for (const node of nodes) {
          const next = field(node, "@odata.nextLink", "nextLink");
          if (next) {
            const found = endpoint(next, `${BASE}/${op}`);
            if (!found || found.op !== op)
              throw new Error("Rejected a continuation URL outside the expected Microsoft endpoint.");
            return { nextUrl: found.url.href, explicitEnd: false };
          }
        }
        const fields = op === "GetChats" && listProfile === "legacy-2.0.3" ? [] : templates.get(op)?.cursorFields || [];
        for (const node of nodes)
          for (const field of fields)
            if (CURSORS.includes(field) && (typeof node[field] === "string" || typeof node[field] === "number") && node[field] !== "")
              return { cursorField: field, cursor: node[field], explicitEnd: false };
        const hasOpaqueCursor = nodes.some((node) => CURSORS.some((key) => !!field(node, key)));
        const explicitEnd = !hasOpaqueCursor && nodes.some((node) => ["hasMore", "hasNextPage", "moreAvailable"].some((key) => field(node, key) === false));
        return { explicitEnd, hasOpaqueCursor };
      }
      async function fetchChats(max = 500, fetchOptions = {}) {
        const limit = Math.max(1, Math.min(1e4, Math.floor(Number(max) || 500)));
        const found = new Map, seenPages = new Set, warnings = [];
        addLog({ kind: "event", operation: "GetChats", event: "list-start", requestedCount: limit });
        let pages = 0, coverage = "unknown", url = buildUrl("GetChats", { MaxReturnedChatsCount: Math.min(500, limit) });
        while (url && pages < 50) {
          if (fetchOptions.shouldStop?.())
            throw makeError("List collection stopped; no further page requested.", "CANCELLED");
          const pageSignature = new URL(url);
          const signatureRequest = jsonParse(pageSignature.searchParams.get("request") || "{}");
          if (isObj(signatureRequest)) {
            delete signatureRequest.traceId;
            pageSignature.searchParams.set("request", JSON.stringify(signatureRequest));
          }
          if (seenPages.has(String(pageSignature))) {
            warnings.push("Microsoft repeated a pagination URL; the list may be incomplete.");
            break;
          }
          seenPages.add(String(pageSignature));
          const raw = await requestJson(url, "GetChats", { page: pages + 1, shouldStop: fetchOptions.shouldStop });
          pages++;
          const list = unwrapList(raw);
          if (!list)
            throw new Error("GetChats response format was not recognized. Captured conversations remain available.");
          for (const item of list.items) {
            const normalized = normalizeSummary(item);
            if (normalized) {
              found.set(normalized.conversationId, normalized);
              addSummary(item, "api");
            }
          }
          let page;
          try {
            page = paginationInfo(raw, list.envelope, "GetChats");
          } catch (error) {
            addLog({ kind: "pagination", operation: "GetChats", page: pages, listCount: list.items.length, uniqueCount: found.size, outcome: "blocked", errorCode: "INVALID_CONTINUATION" });
            throw error;
          }
          addLog({
            kind: "pagination",
            operation: "GetChats",
            page: pages,
            listCount: list.items.length,
            uniqueCount: found.size,
            hasContinuation: !!(page.nextUrl || page.cursorField || page.hasOpaqueCursor),
            explicitEnd: !!page.explicitEnd,
            coverage: page.explicitEnd ? "complete" : "unknown",
            outcome: "page-collected"
          });
          if (found.size >= limit) {
            if (page.explicitEnd && !page.nextUrl && !page.cursorField)
              coverage = "complete";
            else
              warnings.push("The requested conversation limit was reached; older conversations may remain.");
            break;
          }
          if (page.nextUrl)
            url = page.nextUrl;
          else if (page.cursorField)
            url = buildUrl("GetChats", { MaxReturnedChatsCount: Math.min(500, limit - found.size), [page.cursorField]: page.cursor });
          else {
            if (page.explicitEnd)
              coverage = "complete";
            else
              warnings.push(page.hasOpaqueCursor ? "Microsoft returned a continuation token whose request mapping has not been observed. Open more chat history in Copilot and retry." : "Microsoft did not provide an explicit end-of-history signal; completeness is unknown.");
            url = null;
          }
        }
        if (pages >= 50 && url)
          warnings.push("The page safety limit was reached; the list may be incomplete.");
        if (!found.size) {
          warnings.push("EMPTY_LIST_UNVERIFIED: the selected GetChats request returned zero IDs. This does not prove the account has no history. Open the Copilot history panel to capture its request, or explicitly test the Original 2.0.3 list profile.");
          addLog({ kind: "event", operation: "GetChats", event: "empty-list", outcome: "empty-unverified", errorCode: "EMPTY_LIST_UNVERIFIED", knownIdCount: summaries.size, requestProfile: activeListProfile(), coverage });
        }
        diag.listCoverage = coverage;
        addLog({ kind: "event", operation: "GetChats", event: "list-finish", requestedCount: limit, uniqueCount: found.size, pages, coverage, outcome: "finished" });
        emit({ type: "summaries", chats: [...summaries.values()] });
        return { chats: [...found.values()], coverage, warnings, pages, emptyUnverified: found.size === 0, requestProfile: activeListProfile() };
      }
      async function compareListProfiles({ shouldStop, profiles = ["auto", "legacy-2.0.3"] } = {}) {
        if (!Array.isArray(profiles) || !profiles.length || profiles.length > 3 || profiles.some((p) => !["auto", "legacy-2.0.3", "no-thread-filter"].includes(p))) {
          throw makeError("Unsupported diagnostic profiles.", "INVALID_PROFILE");
        }
        if (comparingProfiles)
          throw makeError("A profile comparison is already running.", "COMPARISON_BUSY");
        comparingProfiles = true;
        const selectedProfile = listProfile, results = [];
        let revision, scope;
        try {
          refreshIdentity();
          const auth = await getAuth();
          revision = accountRevision;
          scope = identityKey(auth);
          for (const profile of [...new Set(profiles)]) {
            if (shouldStop?.())
              throw makeError("Profile comparison stopped. Nothing was deleted.", "CANCELLED");
            refreshIdentity();
            if (revision !== accountRevision || scope !== accountScope)
              throw makeError("Account changed during comparison.", "ACCOUNT_CHANGED");
            listProfile = profile;
            const since = logSequence;
            addLog({ kind: "event", operation: "GetChats", event: "profile-probe-start", requestProfile: profile, outcome: "read-only" });
            try {
              const result = await fetchChats(20, { shouldStop });
              results.push({
                profile,
                effectiveProfile: result.requestProfile,
                idCount: result.chats.length,
                coverage: result.coverage,
                outcome: result.chats.length ? "ids-returned" : "empty-unverified"
              });
            } catch (error) {
              if (["CANCELLED", "ACCOUNT_CHANGED"].includes(error.code))
                throw error;
              results.push({ profile, idCount: null, coverage: "unknown", outcome: "blocked", errorCode: error.code || "READ_FAILED" });
            }
            const row = results[results.length - 1];
            const event = [...audit].reverse().find((e) => e.sequence > since && e.kind === "api" && e.operation === "GetChats");
            if (event) {
              row.httpStatus = event.status;
              row.resultStatus = event.resultStatus || "absent";
              row.effectiveProfile = event.requestProfile;
            }
            addLog({
              kind: "event",
              operation: "GetChats",
              event: "profile-probe-finish",
              requestProfile: profile,
              outcome: row.outcome,
              idCount: row.idCount,
              errorCode: row.errorCode,
              resultStatus: row.resultStatus
            });
            if (row.errorCode)
              break;
          }
          refreshIdentity();
          if (revision !== accountRevision || scope !== accountScope)
            throw makeError("Account changed during comparison; results discarded.", "ACCOUNT_CHANGED");
          return { selectedProfile, results, accountHistory: "unknown" };
        } finally {
          listProfile = selectedProfile;
          comparingProfiles = false;
          diag.listCoverage = "unknown";
        }
      }
      async function fetchConversation(id, fetchOptions = {}) {
        const conversationId = cleanId(id);
        if (!conversationId)
          throw new Error("Invalid conversation ID.");
        const data = await requestJson(buildUrl("GetConversation", { conversationId }), "GetConversation", { shouldStop: fetchOptions.shouldStop });
        const conv = unwrapConversation(data, conversationId);
        if (!conv)
          throw new Error("GetConversation returned no recognized message array; this conversation was not marked as backed up.");
        conversations.set(conversationId, data);
        addSummary(conv, "api");
        return data;
      }
      function getCurrentId() {
        return idFromUrl(env.location?.href || "", env.location?.href);
      }
      function sidebarTitle(anchor) {
        let text = "";
        try {
          const copy = anchor.cloneNode(true);
          for (const node of copy.querySelectorAll('button,[role="button"],[hidden],[aria-hidden="true"],.sr-only,.visually-hidden'))
            node.remove();
          text = copy.textContent || "";
        } catch {
          text = anchor.textContent || "";
        }
        return String(text).replace(/Press\s+Tab\s+to\s+access\s+the\s+More\s+options\s+button\.?\s*$/i, "").replace(/\s+/g, " ").trim().slice(0, 1000);
      }
      function discoverDOM() {
        refreshIdentity();
        const currentId = getCurrentId();
        if (currentId)
          addSummary({ conversationId: currentId }, "current-url");
        try {
          for (const anchor of env.document?.querySelectorAll("a[href]") || []) {
            const href = anchor.href || anchor.getAttribute("href");
            const u = new URL(href, env.location?.href);
            if (!/^(?:m365\.cloud\.microsoft|copilot\.cloud\.microsoft|(?:www\.)?microsoft365\.com)$/.test(u.hostname))
              continue;
            const id = idFromUrl(u.href);
            if (id)
              addSummary({ conversationId: id, chatName: sidebarTitle(anchor) }, "page-link");
          }
        } catch {}
        const chats = [...summaries.values()];
        emit({ type: "summaries", chats });
        return chats;
      }
      return {
        installHooks,
        setListProfile(value) {
          if (!["auto", "legacy-2.0.3", "no-thread-filter"].includes(value))
            throw new Error("Unsupported list request profile.");
          if (comparingProfiles)
            throw makeError("Wait until the read-only comparison ends before selecting a profile.", "COMPARISON_BUSY");
          listProfile = value;
          diag.listCoverage = "unknown";
          try {
            env.localStorage?.setItem(PROFILE_STORAGE_KEY, value);
          } catch {}
          addLog({ kind: "event", operation: "GetChats", event: "list-profile-selected", requestProfile: value, outcome: "read-only-profile" });
        },
        getListProfile() {
          return listProfile;
        },
        compareListProfiles,
        getLocalListResults() {
          refreshIdentity();
          return [...localListResults.values()].map((item) => ({ ...item }));
        },
        subscribe(fn) {
          listeners.add(fn);
          return () => listeners.delete(fn);
        },
        getCurrentId,
        getSummaries() {
          refreshIdentity();
          return [...summaries.values()].map((c) => ({ ...c }));
        },
        getCachedConversation(id) {
          refreshIdentity();
          return conversations.get(id) || null;
        },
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
        diagnostics() {
          const browserSession = browserSessionStatus();
          return { ...diag, browserSession, listProfile, effectiveListProfile: activeListProfile(), installed, capturedAuthCount: identityUnavailable || diag.identityAmbiguous ? 0 : captured.filter(credentialUsable).length, rejectedAuthCount: rejectedAuth.size, opaqueTokenMaxAgeMs: opaqueMaxAgeMs, knownConversations: summaries.size, cachedConversations: conversations.size, activeIdentityResolved: !!identity, logEntries: audit.length, droppedLogEntries: droppedLogs, accountRevision };
        },
        dispose() {
          for (const restore of restoreHooks.splice(0).reverse())
            restore();
          installed = false;
          diag.hooksFetch = false;
          diag.hooksXhr = false;
          captured.length = 0;
          rejectedAuth.clear();
          accountGuards.clear();
          localListResults.clear();
          listeners.clear();
        }
      };
    }
    return { create, normalizeSummary, unwrapList, unwrapConversation, idFromUrl, endpoint, applicationResult, responseShape };
  })();

  // src/metadata.js
  var EXPORTER_VERSION = "3.1.5";
  var USERSCRIPT_HEADER = `// ==UserScript==
// @name         ISC4 Chat Exporter - M365 compatibility
// @namespace    https://github.com/ngayhomay/isc4-chat-exporter
// @version      ${EXPORTER_VERSION}
// @description  Copilot backup with HTML, Markdown, API logs and offline import. Selected delete uses two confirmations; prune uses one Accept without content review or backup. Native server history restore is not implemented.
// @author       minh8356
// @license      MIT
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @match        https://m365.microsoft.com/*
// @match        https://microsoft365.com/*
// @match        https://www.microsoft365.com/*
// @run-at       document-start
// @grant        none
// @sandbox      raw
// @noframes
// ==/UserScript==`;

  // src/archive-core.js
  var ArchiveCore = (() => {
    const FORMAT = "m365-copilot-backup";
    const VERSION = 1;
    const MAX_IMPORT_CHARS = 100 * 1024 * 1024;
    const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
    const object = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
    const nonempty = (...values) => values.find((v) => typeof v === "string" && v.trim())?.trim() || "";
    function stableStringify(value) {
      const seen = new Set;
      function serialize(v) {
        if (v === null || typeof v !== "object")
          return JSON.stringify(v);
        if (seen.has(v))
          throw new Error("Circular data cannot be archived.");
        seen.add(v);
        const result = Array.isArray(v) ? `[${v.map((item) => serialize(item) ?? "null").join(",")}]` : `{${Object.keys(v).sort().filter((k) => v[k] !== undefined).map((k) => `${JSON.stringify(k)}:${serialize(v[k])}`).join(",")}}`;
        seen.delete(v);
        return result;
      }
      return serialize(value);
    }
    function stableId(value) {
      const text = typeof value === "string" ? value : stableStringify(value);
      let a = 2166136261, b = 2246822519;
      for (let i = 0;i < text.length; i++) {
        a = Math.imul(a ^ text.charCodeAt(i), 16777619);
        b = Math.imul(b ^ text.charCodeAt(i), 3266489917);
      }
      return (a >>> 0).toString(16).padStart(8, "0") + (b >>> 0).toString(16).padStart(8, "0");
    }
    function timestamp(value) {
      if (value == null || value === "")
        return null;
      const numeric = typeof value === "number" ? value : /^-?\d+(\.\d+)?$/.test(String(value)) ? Number(value) : null;
      const result = numeric !== null ? Math.abs(numeric) < 100000000000 ? numeric * 1000 : numeric : Date.parse(value);
      return Number.isFinite(result) && Math.abs(result) <= 8640000000000000 ? result : null;
    }
    function roleOf(message) {
      const source = typeof message.author === "string" ? message.author : message.author?.role ?? message.role;
      const author = String(source || "unknown").toLowerCase();
      if (["user", "human"].includes(author))
        return "user";
      if (["assistant", "bot", "copilot"].includes(author))
        return "assistant";
      if (["tool", "plugin", "function"].includes(author))
        return "tool";
      if (["system", "developer"].includes(author))
        return "system";
      return "unknown";
    }
    function cardText(value, depth = 0) {
      if (depth > 30 || value == null)
        return "";
      if (Array.isArray(value))
        return value.map((v) => cardText(v, depth + 1)).filter(Boolean).join(`

`);
      if (!object(value))
        return "";
      if (value.type === "TextRun")
        return typeof value.text === "string" ? value.text : "";
      if (value.type === "RichTextBlock" && Array.isArray(value.inlines)) {
        return value.inlines.map((v) => typeof v === "string" ? v : cardText(v, depth + 1)).join("");
      }
      if (value.type === "FactSet" && Array.isArray(value.facts)) {
        return value.facts.map((f) => `${f.title || ""}: ${f.value || ""}`).join(`
`);
      }
      const parts = [];
      if (typeof value.text === "string")
        parts.push(value.text);
      for (const key of ["body", "items", "columns", "rows", "cells"]) {
        if (Array.isArray(value[key]))
          parts.push(cardText(value[key], depth + 1));
      }
      return parts.filter(Boolean).join(`

`);
    }
    function contentText(message) {
      const cards = cardText(message.adaptiveCards ?? message.cards);
      if (cards)
        return cards;
      if (typeof message.text === "string" && message.text.length)
        return message.text;
      if (typeof message.content === "string")
        return message.content;
      if (Array.isArray(message.content?.parts)) {
        return message.content.parts.map((p) => typeof p === "string" ? p : typeof p?.text === "string" ? p.text : JSON.stringify(p, null, 2)).join(`

`);
      }
      if (typeof message.content?.text === "string")
        return message.content.text;
      if (typeof message.body?.content === "string")
        return message.body.content;
      if (typeof message.hiddenText === "string")
        return message.hiddenText;
      return "";
    }
    function chatgptConversation(value) {
      if (!object(value?.mapping))
        return null;
      const ids = Object.keys(value.mapping);
      if (!ids.length || !ids.every((id) => object(value.mapping[id])))
        throw new Error("Invalid ChatGPT mapping.");
      const order = [], visited = new Set;
      const roots = ids.filter((id) => !value.mapping[id].parent || !own(value.mapping, value.mapping[id].parent));
      function visit(start) {
        const stack = [start];
        while (stack.length) {
          const id = stack.pop();
          if (visited.has(id) || !own(value.mapping, id))
            continue;
          visited.add(id);
          order.push(id);
          const children = Array.isArray(value.mapping[id].children) ? value.mapping[id].children : [];
          for (let i = children.length - 1;i >= 0; i--)
            stack.push(children[i]);
        }
      }
      roots.forEach(visit);
      ids.forEach(visit);
      return {
        conversationId: value.conversation_id || value.id,
        chatName: value.title,
        createTimeUtc: timestamp(value.create_time),
        updateTimeUtc: timestamp(value.update_time),
        messages: order.filter((id) => value.mapping[id].message != null).map((id) => {
          const node = value.mapping[id], m = node.message;
          if (!object(m))
            throw new Error("Invalid message in ChatGPT mapping.");
          return { ...m, messageId: m.id || id, author: m.author?.role || m.author || "unknown", createdAt: timestamp(m.create_time), text: contentText(m), importedMappingNode: { id, parent: node.parent ?? null, children: Array.isArray(node.children) ? node.children : [] } };
        }),
        importedFormat: "chatgpt"
      };
    }
    function unwrapConversation(raw) {
      const queue = [{ value: raw, depth: 0 }], seen = new Set;
      while (queue.length) {
        const { value, depth } = queue.shift();
        if (!object(value) || seen.has(value) || depth > 6)
          continue;
        seen.add(value);
        if (Array.isArray(value.messages) || Array.isArray(value.Messages))
          return value;
        if (object(value.mapping))
          return chatgptConversation(value);
        for (const key of ["conversation", "Conversation", "data", "Data", "result", "Result", "response", "Response", "item", "Item", "value"]) {
          if (object(value[key]))
            queue.push({ value: value[key], depth: depth + 1 });
          if (Array.isArray(value[key]) && value[key].length === 1)
            queue.push({ value: value[key][0], depth: depth + 1 });
        }
      }
      throw new Error("No supported conversation message array was found; a chat-list entry is not a conversation backup.");
    }
    function normalizeConversation(raw, hint = {}) {
      if (!object(raw))
        throw new Error("A conversation must be a JSON object.");
      const source = unwrapConversation(raw);
      const conversationId = nonempty(source.conversationId, source.ConversationId, source.conversation_id, source.id, hint.conversationId, hint.id) || `local-${stableId(raw)}`;
      const inputMessages = source.messages ?? source.Messages;
      const used = new Set;
      const messages = inputMessages.map((sourceMessage, index) => {
        if (!object(sourceMessage))
          throw new Error(`Conversation ${conversationId}: message ${index + 1} is not an object.`);
        const original = nonempty(sourceMessage.messageId, sourceMessage.MessageId, sourceMessage.id);
        let messageId = original || `msg-${stableId(`${conversationId}|${index}|${stableStringify(sourceMessage)}`)}`;
        const base = messageId;
        for (let n = 2;used.has(messageId); n++)
          messageId = `${base}-duplicate-${n}`;
        used.add(messageId);
        const role = roleOf(sourceMessage);
        const author = typeof sourceMessage.author === "string" ? sourceMessage.author : sourceMessage.author?.role || sourceMessage.role || "unknown";
        return {
          ...clone(sourceMessage),
          messageId,
          ...original && original !== messageId ? { sourceMessageId: original } : {},
          author,
          role,
          text: typeof sourceMessage.text === "string" ? sourceMessage.text : contentText(sourceMessage)
        };
      });
      let earliest = null, latest = null;
      for (const m of messages) {
        const t = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
        if (t !== null) {
          earliest = earliest === null ? t : Math.min(earliest, t);
          latest = latest === null ? t : Math.max(latest, t);
        }
      }
      return {
        ...clone(source),
        conversationId,
        chatName: nonempty(source.chatName, source.title, source.name, hint.chatName, hint.title) || "Untitled conversation",
        createTimeUtc: timestamp(source.createTimeUtc ?? source.createdAt ?? source.create_time ?? hint.createTimeUtc) ?? earliest,
        updateTimeUtc: timestamp(source.updateTimeUtc ?? source.updatedAt ?? source.update_time ?? hint.updateTimeUtc) ?? latest,
        messages
      };
    }
    function createRecord(raw, hint = {}, options = {}) {
      const conversation = normalizeConversation(raw, hint);
      const coverage = ["complete", "partial", "unknown"].includes(options.messageCoverage) ? options.messageCoverage : "unknown";
      const source = ["api", "observed", "import", "cache"].includes(options.source) ? options.source : "import";
      return {
        conversation,
        raw: clone(raw),
        provenance: { source, capturedAt: new Date().toISOString() },
        completeness: {
          messages: coverage,
          attachments: "references-only",
          warnings: Array.isArray(options.warnings) ? options.warnings.filter((v) => typeof v === "string") : []
        }
      };
    }
    function asConversation(value) {
      return object(value?.conversation) && Array.isArray(value.conversation.messages) ? value.conversation : normalizeConversation(value);
    }
    function safeFailure(error) {
      const text = typeof error === "string" ? error : error?.message || "Unknown export error";
      return text.replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]").replace(/eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g, "[redacted token]").slice(0, 2000);
    }
    async function sha256(value) {
      const subtle = globalThis.crypto?.subtle;
      if (!subtle || typeof TextEncoder === "undefined")
        return null;
      const digest = await subtle.digest("SHA-256", new TextEncoder().encode(stableStringify(value)));
      return Array.from(new Uint8Array(digest), (v) => v.toString(16).padStart(2, "0")).join("");
    }
    function copyRecord(value, source) {
      if (object(value?.raw) && object(value?.conversation)) {
        const record = createRecord(value.raw, value.conversation, {
          source: value.provenance?.source ?? source,
          messageCoverage: value.completeness?.messages,
          warnings: value.completeness?.warnings
        });
        if (typeof value.provenance?.capturedAt === "string" && timestamp(value.provenance.capturedAt) !== null)
          record.provenance.capturedAt = value.provenance.capturedAt;
        return record;
      }
      return createRecord(value, {}, { source });
    }
    function sourceManifest(value) {
      if (!object(value) || typeof value.format !== "string")
        throw new Error("Invalid source archive manifest.");
      const strings = (values) => Array.isArray(values) ? values.filter((v) => typeof v === "string") : [];
      const coverage = (v) => ["complete", "partial", "unknown"].includes(v) ? v : "unknown";
      const count = (v) => Number.isSafeInteger(v) && v >= 0 ? v : 0;
      const manifest = {
        format: value.format,
        schemaVersion: Number.isSafeInteger(value.schemaVersion) ? value.schemaVersion : null,
        exportedAt: typeof value.exportedAt === "string" && timestamp(value.exportedAt) !== null ? value.exportedAt : null,
        exporter: {
          name: typeof value.exporter?.name === "string" ? value.exporter.name : "unknown",
          version: typeof value.exporter?.version === "string" ? value.exporter.version : "unknown"
        },
        scope: {
          requestedIds: Array.from(new Set(strings(value.scope?.requestedIds))),
          listComplete: value.scope?.listComplete === true ? true : value.scope?.listComplete === false ? false : null
        },
        summary: Object.fromEntries(["requested", "succeeded", "failed", "records", "messages"].map((key) => [key, count(value.summary?.[key])])),
        completeness: {
          requestedConversations: coverage(value.completeness?.requestedConversations),
          accountHistory: coverage(value.completeness?.accountHistory),
          messages: coverage(value.completeness?.messages),
          attachments: value.completeness?.attachments === "references-only" ? "references-only" : "unknown",
          sourceArchives: coverage(value.completeness?.sourceArchives)
        },
        failures: (Array.isArray(value.failures) ? value.failures : []).map((f) => ({ conversationId: nonempty(f?.conversationId, f?.id) || "unknown", error: safeFailure(f?.error ?? f?.message) })),
        integrity: {
          algorithm: typeof value.integrity?.algorithm === "string" ? value.integrity.algorithm : null,
          ...typeof value.integrity?.canonicalization === "string" ? { canonicalization: value.integrity.canonicalization } : {},
          ...typeof value.integrity?.digest === "string" ? { digest: value.integrity.digest } : {},
          ...typeof value.integrity?.status === "string" ? { status: value.integrity.status } : {}
        }
      };
      if (typeof value.sourceName === "string")
        manifest.sourceName = value.sourceName;
      return manifest;
    }
    function flattenSourceArchives(values) {
      if (values == null)
        return [];
      if (!Array.isArray(values))
        throw new Error("Source archive manifests must be an array.");
      const queue = values.map((value) => ({ value, depth: 0 }));
      const out = [], seen = new Set;
      for (let i = 0;i < queue.length; i++) {
        if (queue.length > 1e4)
          throw new Error("Source archive lineage exceeds 10,000 manifests; keep the original files instead of discarding lineage.");
        const { value, depth } = queue[i];
        if (depth > 64)
          throw new Error("Source archive lineage is too deeply nested.");
        const manifest = sourceManifest(value);
        const signature = stableStringify(manifest);
        if (!seen.has(signature)) {
          seen.add(signature);
          out.push(manifest);
        }
        if (value.sourceArchives != null) {
          if (!Array.isArray(value.sourceArchives))
            throw new Error("Invalid nested source archive manifests.");
          for (const child of value.sourceArchives)
            queue.push({ value: child, depth: depth + 1 });
        }
      }
      return out;
    }
    function sourceCoverage(manifests) {
      return manifests.some((manifest) => manifest.failures.length || Object.values(manifest.completeness).includes("partial")) ? "partial" : "unknown";
    }
    async function makeBackup(items, options = {}) {
      if (!Array.isArray(items))
        throw new Error("Backup input must be an array.");
      const records = items.map((item) => copyRecord(item, options.source ?? "api"));
      const failures = (Array.isArray(options.failures) ? options.failures : []).map((f) => ({ conversationId: nonempty(f?.conversationId, f?.id) || "unknown", error: safeFailure(f?.error ?? f?.message) }));
      const sourceArchives = flattenSourceArchives(options.sourceArchives);
      const requestedIds = Array.from(new Set((Array.isArray(options.requestedIds) ? options.requestedIds : [...records.map((r) => r.conversation.conversationId), ...failures.map((f) => f.conversationId)]).filter((v) => typeof v === "string" && v)));
      if (!records.length && !requestedIds.length && !failures.length && !sourceArchives.length)
        throw new Error("No conversations or failed export attempts to back up.");
      const captured = new Set(records.map((r) => r.conversation.conversationId));
      for (const id of requestedIds)
        if (!captured.has(id) && !failures.some((f) => f.conversationId === id))
          failures.push({ conversationId: id, error: "Conversation was not captured." });
      const backup = {
        format: FORMAT,
        schemaVersion: VERSION,
        exportedAt: new Date().toISOString(),
        exporter: { name: "M365 Copilot Exporter", version: String(options.exporterVersion || "2.1.0") },
        scope: { requestedIds, listComplete: options.listComplete === true ? true : options.listComplete === false ? false : null },
        summary: { requested: requestedIds.length, succeeded: captured.size, failed: failures.length, records: records.length, messages: records.reduce((n, r) => n + r.conversation.messages.length, 0) },
        completeness: {
          requestedConversations: failures.length || requestedIds.some((id) => !captured.has(id)) ? "partial" : !records.length && !requestedIds.length ? "unknown" : "complete",
          accountHistory: options.listComplete === false || failures.length || sourceCoverage(sourceArchives) === "partial" ? "partial" : "unknown",
          messages: records.length && records.every((r) => r.completeness.messages === "complete") ? "complete" : records.some((r) => r.completeness.messages === "partial") ? "partial" : "unknown",
          attachments: "references-only",
          sourceArchives: sourceCoverage(sourceArchives)
        },
        records,
        failures,
        sourceArchives
      };
      const digest = await sha256(backup);
      backup.integrity = digest ? { algorithm: "SHA-256", canonicalization: "sorted-keys-json-v1", digest } : { algorithm: null, status: "unavailable" };
      return backup;
    }
    function parseText(text) {
      if (text.length > MAX_IMPORT_CHARS)
        throw new Error("Import exceeds the 100 MiB text limit; split the archive into smaller files.");
      const clean = text.replace(/^\uFEFF/, "").trim();
      try {
        return { value: JSON.parse(clean), wrappedMarkdown: false };
      } catch {}
      if (!/^- ExporterVersion:\s*.+$/m.test(clean) || !/^- ConversationId:\s*.+$/m.test(clean))
        throw new Error("Not valid JSON or a legacy .json.md backup. Readable Markdown cannot restore the original data.");
      const blocks = [...clean.matchAll(/^(`{3,}|~{3,})[ \t]*json[ \t]*\r?\n([\s\S]*?)^\1[ \t]*$/gmi)];
      if (blocks.length !== 1)
        throw new Error("Expected exactly one raw JSON block in the legacy Markdown backup.");
      try {
        return { value: JSON.parse(blocks[0][2]), wrappedMarkdown: true };
      } catch {
        throw new Error("The legacy Markdown backup contains invalid JSON.");
      }
    }
    function importItems(value) {
      if (Array.isArray(value))
        return value;
      if (!object(value))
        throw new Error("Unsupported import: expected a conversation or backup object.");
      if (Array.isArray(value.conversations))
        return value.conversations;
      for (const key of ["data", "result", "value", "items"]) {
        if (Array.isArray(value[key]))
          return value[key];
      }
      return [value];
    }
    async function parseImport(input) {
      const parsed = typeof input === "string" ? parseText(input) : { value: clone(input), wrappedMarkdown: false };
      const value = parsed.value;
      const warnings = [];
      let records, format, sourceArchive, integrity = { status: "missing", algorithm: null };
      if (object(value) && value.format === FORMAT) {
        if (value.schemaVersion !== VERSION)
          throw new Error(`Unsupported backup schema version: ${value.schemaVersion}.`);
        if (!Array.isArray(value.records) || !Array.isArray(value.failures) || !object(value.scope))
          throw new Error("Invalid backup structure.");
        if (value.integrity?.algorithm === "SHA-256") {
          if (value.integrity.canonicalization !== "sorted-keys-json-v1" || !/^[a-f0-9]{64}$/i.test(value.integrity.digest || ""))
            throw new Error("Unsupported or malformed archive integrity metadata.");
          const { integrity: ignored, ...payload } = value;
          const actual = await sha256(payload);
          if (actual && actual !== value.integrity.digest.toLowerCase())
            throw new Error("Backup integrity check failed: the JSON was changed or corrupted. Keep the original file and obtain a clean copy.");
          integrity = { status: actual ? "verified" : "unavailable", algorithm: "SHA-256" };
        } else if (value.integrity?.algorithm != null)
          throw new Error("Unsupported archive integrity algorithm.");
        records = value.records.map((r, i) => {
          if (!object(r?.raw) || !object(r?.conversation))
            throw new Error(`Invalid backup record ${i + 1}.`);
          return copyRecord(r, "import");
        });
        const priorSources = flattenSourceArchives(value.sourceArchives);
        if (!records.length && !value.failures.length && !priorSources.length)
          throw new Error("This backup contains neither conversations nor failed export attempts.");
        if (value.failures.length)
          warnings.push(`${value.failures.length} conversation export failure(s) are recorded in this backup.`);
        if (sourceCoverage(priorSources) === "partial")
          warnings.push("Source archive manifests contain prior failures or partial-coverage reports; they must be kept when re-exporting.");
        if (value.completeness?.accountHistory !== "complete")
          warnings.push("This backup does not establish that the entire account history was captured.");
        format = FORMAT;
        sourceArchive = { ...sourceManifest(value), sourceArchives: priorSources };
      } else {
        const items = importItems(value);
        if (!items.length)
          throw new Error("The file contains an empty array, not a usable conversation backup.");
        records = items.map((item, i) => {
          try {
            return createRecord(item, {}, { source: "import" });
          } catch (error) {
            throw new Error(`Import item ${i + 1}: ${error.message}`);
          }
        });
        format = parsed.wrappedMarkdown ? "legacy-raw-markdown" : items.some((item) => object(item?.mapping)) ? "chatgpt" : "raw-json";
        if (format === "chatgpt")
          warnings.push("ChatGPT-format files are derivative exports; original Copilot metadata may already be absent. All mapping branches are retained in the raw import.");
        sourceArchive = {
          ...sourceManifest({
            format,
            scope: { requestedIds: records.map((r) => r.conversation.conversationId) },
            summary: { requested: records.length, succeeded: records.length, records: records.length, messages: records.reduce((n, r) => n + r.conversation.messages.length, 0) },
            integrity: { algorithm: null, status: "missing" }
          }),
          sourceArchives: []
        };
      }
      if (integrity.status !== "verified")
        warnings.push(integrity.status === "unavailable" ? "SHA-256 verification is unavailable in this environment." : "This imported file has no verifiable archive checksum.");
      const duplicateIds = records.map((r) => r.conversation.conversationId).filter((id, i, ids) => ids.indexOf(id) !== i);
      if (duplicateIds.length)
        warnings.push("Duplicate conversation IDs were retained as separate records; do not silently overwrite different snapshots.");
      if (records.some((r) => r.completeness.messages !== "complete"))
        warnings.push("Message coverage is unverified; the archive retains the response that was captured.");
      return { records, conversations: records.map((r) => r.conversation), warnings, format, integrity, sourceArchive, failures: object(value) && Array.isArray(value.failures) ? clone(value.failures) : [], completeness: object(value) && object(value.completeness) ? clone(value.completeness) : { accountHistory: "unknown", messages: "unknown", attachments: "references-only" } };
    }
    function safeUrl(value) {
      if (typeof value !== "string")
        return "";
      try {
        const url = new URL(value);
        return ["http:", "https:"].includes(url.protocol) ? url.href.replace(/[<>]/g, (c) => c === "<" ? "%3C" : "%3E") : "";
      } catch {
        return "";
      }
    }
    const label = (value) => String(value ?? "").replace(/[\\[\]<>]/g, (c) => ({ "<": "&lt;", ">": "&gt;" })[c] || `\\${c}`).replace(/[\r\n]+/g, " ");
    function citationsOf(message) {
      const out = [];
      if (object(message.references)) {
        for (const [key, ref] of Object.entries(message.references)) {
          if (!object(ref))
            continue;
          let display = ref.displayData?.content;
          if (typeof display === "string") {
            try {
              display = JSON.parse(display);
            } catch {
              display = {};
            }
          }
          out.push({ key, title: nonempty(display?.Title, display?.title, ref.title, ref.name) || key, url: nonempty(ref.targetLink, ref.url, ref.sourceUrl) });
        }
      }
      if (Array.isArray(message.sourceAttributions)) {
        message.sourceAttributions.forEach((s, i) => {
          if (!object(s))
            return;
          out.push({ key: nonempty(s.searchResultId, s.id) || String(i + 1), title: nonempty(s.title, s.providerDisplayName, s.displayName, s.name) || `Source ${i + 1}`, url: nonempty(s.seeMoreUrl, s.url, s.sourceUrl, s.targetLink) });
        });
      }
      const seen = new Set;
      return out.filter((c) => {
        const key = `${c.key}
${c.url}`;
        if (seen.has(key))
          return false;
        seen.add(key);
        return true;
      });
    }
    function fenced(text, lang = "text") {
      const marker = "`".repeat((String(text).match(/`+/g) || []).reduce((n, run) => Math.max(n, run.length + 1), 3));
      return `${marker}${lang}
${text}
${marker}`;
    }
    function toMarkdown(input) {
      const c = asConversation(input);
      const lines = [`# ${label(c.chatName)}`, "", `- Conversation ID: ${label(c.conversationId)}`];
      if (c.createTimeUtc != null)
        lines.push(`- Created (UTC): ${new Date(c.createTimeUtc).toISOString()}`);
      if (c.updateTimeUtc != null)
        lines.push(`- Updated (UTC): ${new Date(c.updateTimeUtc).toISOString()}`);
      lines.push(`- Records: ${c.messages.length}`, "- This is a readable derivative. Keep the raw backup JSON for lossless recovery.", "");
      c.messages.forEach((m, index) => {
        const role = m.role || roleOf(m), name = { user: "You", assistant: "Copilot", tool: "Tool", system: "System", unknown: `Other (${m.author || "unknown"})` }[role] || role;
        lines.push("---", "", `## ${index + 1}. ${label(name)}${m.messageType ? ` · ${label(m.messageType)}` : ""}`, "", `Message ID: ${label(m.messageId)}`);
        const time = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
        if (time != null)
          lines.push(`Timestamp (UTC): ${new Date(time).toISOString()}`);
        let text = contentText(m);
        const citations = citationsOf(m);
        const citationLabels = new Map;
        citations.forEach((r, i) => {
          r.label = `m${index + 1}s${i + 1}`;
          if (!citationLabels.has(r.key))
            citationLabels.set(r.key, r.label);
        });
        text = text.replace(/【([^】]+)】/g, (original, key) => citationLabels.has(key) ? `[^${citationLabels.get(key)}]` : original);
        lines.push("", text || "[No text in this message; structured data is preserved below.]", "");
        if (typeof m.hiddenText === "string" && m.hiddenText.trim() && m.hiddenText.trim() !== text.trim() && m.hiddenText.trim() !== String(m.text ?? "").trim())
          lines.push("### Additional captured text", "", fenced(m.hiddenText), "");
        if (citations.length) {
          lines.push("### Sources", "");
          for (const citation of citations) {
            const url = safeUrl(citation.url), title = label(citation.title), key = citation.label;
            lines.push(`[^${key}]: ${url ? `[${title}](<${url}>)` : title}${!url && citation.url ? ` — ${label(citation.url)}` : ""}`);
          }
          lines.push("");
        }
        if (!contentText(m))
          lines.push(fenced(JSON.stringify(m, null, 2), "json"), "");
        if (Array.isArray(m.attachments) && m.attachments.length)
          lines.push("### Attachment metadata (file bytes are not included)", "", fenced(JSON.stringify(m.attachments, null, 2), "json"), "");
      });
      return lines.join(`
`) + `
`;
    }
    function toChatGPT(input) {
      const c = asConversation(input);
      const mapping = Object.create(null), used = new Set(c.messages.map((m) => m.messageId));
      let rootId = `root-${stableId(c.conversationId)}`;
      while (used.has(rootId))
        rootId += "-root";
      mapping[rootId] = { id: rootId, message: null, parent: null, children: [] };
      let parent = rootId;
      for (const m of c.messages) {
        const role = m.role || roleOf(m), normalizedRole = role === "unknown" ? "assistant" : role;
        const time = timestamp(m.createdAt ?? m.timestamp ?? m.create_time);
        mapping[m.messageId] = {
          id: m.messageId,
          message: { id: m.messageId, author: { role: normalizedRole, name: null, metadata: {} }, create_time: time === null ? null : time / 1000, update_time: null, content: { content_type: "text", parts: [contentText(m)] }, status: "finished_successfully", end_turn: normalizedRole === "assistant" ? true : null, weight: 1, metadata: { copilot_source_author: m.author, copilot_message_type: m.messageType ?? null, copilot_source_message: clone(m) }, recipient: "all", channel: null },
          parent,
          children: []
        };
        mapping[parent].children.push(m.messageId);
        parent = m.messageId;
      }
      return { title: c.chatName, create_time: c.createTimeUtc == null ? null : c.createTimeUtc / 1000, update_time: c.updateTimeUtc == null ? null : c.updateTimeUtc / 1000, mapping, current_node: parent, moderation_results: [], conversation_id: c.conversationId, id: c.conversationId, is_archived: false, plugin_ids: null, safe_urls: [], default_model_slug: null, metadata: { source: "m365-copilot", derivative: true, original_message_count: c.messages.length, note: "Portable mapping format; it is not an official Copilot or ChatGPT restore API." } };
    }
    function sanitizeFilename(value) {
      let text = String(value || "conversation").normalize("NFC").replace(/[<>:"/\\|?*\x00-\x1f\x7f]/g, "_").replace(/[. ]+$/g, "").trim();
      if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(text))
        text = `_${text}`;
      return Array.from(text || "conversation").slice(0, 120).join("");
    }
    return Object.freeze({ normalizeConversation, createRecord, makeBackup, parseImport, toMarkdown, toChatGPT, sanitizeFilename, stableStringify });
  })();

  // src/document.js
  var roles = new Set(["user", "assistant", "system", "tool", "unknown"]);
  var object = (value) => value !== null && typeof value === "object" && !Array.isArray(value);

  class DocumentError extends Error {
    constructor(code, message) {
      super(message);
      this.name = "DocumentError";
      this.code = code;
    }
  }
  var text = (value, field) => {
    if (typeof value !== "string")
      throw new DocumentError("INVALID_DOCUMENT", `${field} must be text.`);
    return value;
  };
  function remoteUrl(value) {
    if (typeof value !== "string" || !value)
      return "";
    try {
      const url = new URL(value);
      return ["https:", "http:"].includes(url.protocol) && !url.username && !url.password ? url.href : "";
    } catch {
      return "";
    }
  }
  function parseBlock(block) {
    if (!object(block))
      throw new DocumentError("INVALID_BLOCK", "A content block must be an object.");
    switch (block.type) {
      case "markdown":
      case "thinking":
        return { type: block.type, text: text(block.text, "Block text") };
      case "code":
        return { type: "code", text: text(block.text, "Code"), language: typeof block.language === "string" ? block.language.replace(/[^a-z0-9_+-]/gi, "").slice(0, 60) : "" };
      case "math":
        return { type: "math", text: text(block.text, "Math"), display: block.display === true };
      case "image":
      case "attachment": {
        const url = remoteUrl(block.url);
        if (!url)
          throw new DocumentError("INVALID_ASSET_URL", "An asset needs an HTTP(S) URL.");
        return block.type === "image" ? { type: "image", url, alt: String(block.alt || "Image") } : { type: "attachment", url, name: String(block.name || "Attachment"), mimeType: String(block.mimeType || "") };
      }
      case "sources":
        if (!Array.isArray(block.items))
          throw new DocumentError("INVALID_SOURCES", "Source items must be an array.");
        return { type: "sources", items: block.items.map((item) => {
          const url = remoteUrl(item?.url);
          if (!url)
            throw new DocumentError("INVALID_SOURCE_URL", "A citation needs an HTTP(S) URL.");
          return { title: String(item.title || url), url };
        }) };
      default:
        throw new DocumentError("UNSUPPORTED_BLOCK", `Unsupported content block: ${String(block.type)}`);
    }
  }
  function parseDocument(input) {
    if (!object(input) || input.format !== "isc4-chat-document" || input.schemaVersion !== 1) {
      throw new DocumentError("UNSUPPORTED_DOCUMENT", "Expected ISC4 document schema version 1.");
    }
    if (!Array.isArray(input.messages) || !input.messages.length || input.messages.length > 1e4) {
      throw new DocumentError("INVALID_MESSAGES", "A document needs between 1 and 10,000 messages.");
    }
    const seen = new Set;
    const messages = input.messages.map((message, index) => {
      if (!object(message) || !roles.has(message.role) || !Array.isArray(message.blocks))
        throw new DocumentError("INVALID_MESSAGE", `Invalid message ${index + 1}.`);
      const id = text(message.id, "Message ID");
      if (!id || seen.has(id))
        throw new DocumentError("DUPLICATE_MESSAGE", "Message IDs must be nonempty and unique.");
      seen.add(id);
      return {
        id,
        role: message.role,
        model: String(message.model || ""),
        createdAt: String(message.createdAt || ""),
        blocks: message.blocks.map(parseBlock),
        ...object(message.origin) ? { origin: clone(message.origin) } : {}
      };
    });
    const provider = text(input.provider, "Provider");
    if (!/^[a-z0-9][a-z0-9-]{0,60}$/.test(provider))
      throw new DocumentError("INVALID_PROVIDER", "Invalid provider identifier.");
    const coverage = input.coverage;
    if (!object(coverage) || !["visible-only", "api-response", "imported"].includes(coverage.messages) || coverage.history !== "unknown") {
      throw new DocumentError("INVALID_COVERAGE", "Document coverage must state its capture scope without claiming account completeness.");
    }
    const id = text(input.id, "Document ID");
    if (!id || id.length > 4096)
      throw new DocumentError("INVALID_DOCUMENT_ID", "Invalid document ID.");
    return {
      format: "isc4-chat-document",
      schemaVersion: 1,
      id,
      provider,
      title: text(input.title, "Title") || "Untitled conversation",
      url: remoteUrl(input.url),
      capturedAt: String(input.capturedAt || new Date().toISOString()),
      coverage: { ...coverage },
      messages,
      ...input.raw === undefined ? {} : { raw: clone(input.raw) },
      ...Array.isArray(input.origins) ? { origins: clone(input.origins) } : {}
    };
  }
  function documentFromLegacy(record, provider = "m365") {
    const conversation = record.conversation;
    const id = String(conversation.conversationId);
    const used = new Set;
    const messages = conversation.messages.map((message, index) => {
      const role = roles.has(message.author) ? message.author : message.author === "bot" ? "assistant" : "unknown";
      const blocks = [];
      if (message.text)
        blocks.push({ type: "markdown", text: String(message.text) });
      if (message.hiddenText && message.hiddenText !== message.text)
        blocks.push({ type: "thinking", text: String(message.hiddenText) });
      const sources = new Map;
      for (const source of [...message.sourceAttributions || [], ...message.citations || [], ...message.references || []]) {
        const url = remoteUrl(source.url || source.seeMoreUrl || source.targetLink);
        if (url)
          sources.set(url, { title: String(source.title || source.name || source.displayName || url), url });
      }
      if (sources.size)
        blocks.push({ type: "sources", items: [...sources.values()] });
      for (const image of message.images || []) {
        const url = remoteUrl(typeof image === "string" ? image : image.url || image.imageUrl);
        if (url)
          blocks.push({ type: "image", url, alt: typeof image === "string" ? "Image" : image.alt || image.title || "Image" });
      }
      for (const file of message.attachments || []) {
        const url = remoteUrl(file.url || file.downloadUrl);
        if (url)
          blocks.push({ type: "attachment", url, name: file.name || "Attachment", mimeType: file.mimeType || "" });
      }
      const original = String(message.messageId || `message-${index + 1}`);
      let messageId = original;
      while (used.has(messageId))
        messageId += "-duplicate";
      used.add(messageId);
      return { id: messageId, role, model: String(message.model || ""), createdAt: String(message.createdAt || ""), blocks };
    });
    return parseDocument({
      format: "isc4-chat-document",
      schemaVersion: 1,
      id: `${provider}:${id}`,
      provider,
      title: conversation.chatName || "Imported conversation",
      url: provider === "m365" ? `https://m365.cloud.microsoft/chat/conversation/${encodeURIComponent(id)}` : "",
      capturedAt: record.provenance?.capturedAt || new Date().toISOString(),
      coverage: { messages: "imported", history: "unknown" },
      messages,
      raw: record.raw
    });
  }

  // src/export/markdown.js
  var inlineText = (value) => String(value ?? "").replace(/[\r\n]+/g, " ").replace(/([\\`*_[\]<>#])/g, "\\$1");
  function safeUrl(value, { relative = false } = {}) {
    const text = String(value ?? "");
    if (relative && /^assets\/[A-Za-z0-9_.-]+$/.test(text))
      return text;
    try {
      const url = new URL(text);
      return ["http:", "https:"].includes(url.protocol) && !url.username && !url.password ? url.href : "";
    } catch {
      return "";
    }
  }
  function codeFence(text, language = "") {
    const body = String(text ?? "");
    let length = 3;
    for (const match of body.matchAll(/`+/g))
      length = Math.max(length, match[0].length + 1);
    const fence = "`".repeat(length);
    return `${fence}${String(language).replace(/[^\w+-]/g, "")}
${body}
${fence}`;
  }
  function contentMarkdown(value, { escapeTags = true } = {}) {
    let fence = null;
    const lines = String(value ?? "").replace(/\r\n?/g, `
`).split(`
`);
    const setext = (line) => /^ {0,3}(?:=+|-+)\s*$/.test(line) && !line.includes("|");
    return lines.map((line, index) => {
      const marker = line.match(/^ {0,3}(`{3,}|~{3,})/);
      if (marker) {
        if (!fence)
          fence = marker[1];
        else if (marker[1][0] === fence[0] && marker[1].length >= fence.length)
          fence = null;
        return line;
      }
      if (fence)
        return line;
      if (index > 0 && lines[index - 1].trim() && setext(line))
        return "";
      if (line.trim() && index + 1 < lines.length && setext(lines[index + 1]))
        return "### " + inlineText(line.trim());
      const heading = line.replace(/^ {0,3}(#{1,6})\s+/, (_, hashes) => "#".repeat(Math.min(6, hashes.length + 2)) + " ");
      return escapeTags ? heading.replace(/<(?=\/?[A-Za-z][A-Za-z0-9-]*(?:\s[^>]*|\s*\/?)>)/g, "&lt;") : heading;
    }).join(`
`);
  }
  function blockMarkdown(block) {
    const link = (label, value, image = false) => {
      const url = safeUrl(value, { relative: true });
      return url ? `${image ? "!" : ""}[${inlineText(label)}](<${url.replace(/>/g, "%3E")}>)` : inlineText(label) + " [link omitted]";
    };
    switch (block.type) {
      case "markdown":
        return contentMarkdown(block.text);
      case "thinking":
        return `### Thinking

${contentMarkdown(block.text)}`;
      case "code":
        return codeFence(block.text, block.language);
      case "math":
        return block.display === false ? `$${block.text}$` : `$$
${block.text}
$$`;
      case "image":
        return link(block.alt || "Image", block.url, true);
      case "attachment":
        return link(block.name || "Attachment", block.url);
      case "sources":
        return `### Sources

` + (block.items || []).map((item) => "- " + link(item.title || item.url, item.url)).join(`
`);
      default:
        return "";
    }
  }
  function toMarkdown(doc, { includeThinking = false, includeMetadata = true } = {}) {
    const parts = [`# ${inlineText(doc.title || "Conversation")}`];
    if (includeMetadata) {
      const source = safeUrl(doc.url);
      parts.push([doc.provider && `Provider: ${inlineText(doc.provider)}`, source && `Source: <${source}>`, doc.capturedAt && `Captured: ${inlineText(doc.capturedAt)}`].filter(Boolean).join(`

`));
    }
    for (const message of doc.messages) {
      parts.push(`## ${inlineText(message.role || "unknown")}`);
      if (includeMetadata)
        parts.push([message.model && `Model: ${inlineText(message.model)}`, message.createdAt && `Time: ${inlineText(message.createdAt)}`].filter(Boolean).join(`

`));
      parts.push(...message.blocks.filter((block) => includeThinking || block.type !== "thinking").map(blockMarkdown));
    }
    return parts.filter(Boolean).join(`

`) + `
`;
  }

  // src/report-core.js
  var ReportCore = (() => {
    const object = (value) => value !== null && typeof value === "object" && !Array.isArray(value);
    const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
    const number = (value) => Number.isFinite(value) && value >= 0 ? value : null;
    const integer = (value) => Number.isSafeInteger(value) && value >= 0 ? value : null;
    const coverage = (value) => ["complete", "partial", "unknown"].includes(value) ? value : "unknown";
    const unique = (values) => [...new Set(values)];
    const json = (value) => JSON.stringify(value, null, 2) + `
`;
    const safeText = (value, limit = 1500) => String(value ?? "").replace(/Bearer\s+[^\s,;"'<>]+/gi, "Bearer [redacted]").replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]").replace(/\b(?:authorization|access[_-]?token|refresh[_-]?token|id[_-]?token|cookie|secret)\s*[:=]\s*[^\s,;]+/gi, "[credential omitted]").replace(/https?:\/\/[^\s<>"']+/gi, "[URL omitted]").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").slice(0, limit);
    function validBasename(value) {
      if (typeof value !== "string" || !value || value.length > 240 || /[\\/\u0000-\u001f\u007f<>:"|?*]/.test(value) || value === "." || value === ".." || /[. ]$/.test(value)) {
        throw new Error("Report entry requires a safe, nonempty file basename.");
      }
      return value;
    }
    function href(path) {
      return path.split("/").map((part) => part === ".." ? ".." : encodeURIComponent(part)).join("/");
    }
    function link(path, label, attributes = "") {
      return `<a href="${esc(href(path))}"${attributes}>${esc(label)}</a>`;
    }
    function safeLink(value) {
      const raw = String(value || "").trim();
      if (!raw || /[\u0000-\u0020\u007f]/.test(raw))
        return null;
      if (/^#[A-Za-z0-9_:.~-]+$/.test(raw))
        return raw;
      if (!/^(?:https?:\/\/|mailto:)/i.test(raw))
        return null;
      try {
        const url = new URL(raw);
        if (url.username || url.password || !["http:", "https:", "mailto:"].includes(url.protocol))
          return null;
        return url.href;
      } catch {
        return null;
      }
    }
    function inline(text, depth = 0) {
      const source = String(text ?? "");
      if (depth > 8)
        return esc(source);
      let out = "", i = 0;
      while (i < source.length) {
        const rest = source.slice(i);
        const code = rest.match(/^(`+)([\s\S]*?)\1(?!`)/);
        if (code) {
          out += `<code>${esc(code[2])}</code>`;
          i += code[0].length;
          continue;
        }
        const image = rest.startsWith("![");
        if (image || rest.startsWith("[")) {
          const start = image ? 2 : 1;
          const end = rest.indexOf("](", start);
          if (end >= 0) {
            let cursor = end + 2, nesting = 1, quoted = false;
            for (;cursor < rest.length && nesting > 0; cursor++) {
              const ch = rest[cursor];
              if (ch === "\\") {
                cursor++;
                continue;
              }
              if (ch === '"')
                quoted = !quoted;
              if (!quoted && ch === "(")
                nesting++;
              if (!quoted && ch === ")")
                nesting--;
            }
            if (!nesting) {
              const destination = rest.slice(end + 2, cursor - 1).trim().replace(/^<([^<>]+)>$/, "$1").replace(/\s+"[^"\n]*"$/, "");
              const target = safeLink(destination);
              const label = rest.slice(start, end) || (image ? "Image reference" : destination);
              const labelHtml = image ? `Image: ${esc(label)}` : inline(label, depth + 1);
              out += target ? `<a href="${esc(target)}" rel="noreferrer noopener">${labelHtml}</a>` : `${labelHtml}<span class="muted"> [link omitted]</span>`;
              i += cursor;
              continue;
            }
          }
        }
        const footnote = rest.match(/^\[\^([A-Za-z0-9_-]+)\]/);
        if (footnote) {
          out += `<sup><a href="#footnote-${esc(footnote[1])}">${esc(footnote[1])}</a></sup>`;
          i += footnote[0].length;
          continue;
        }
        const auto = rest.match(/^<(https?:\/\/[^\s<>]+)>/);
        if (auto) {
          const target = safeLink(auto[1]);
          out += target ? `<a href="${esc(target)}" rel="noreferrer noopener">${esc(auto[1])}</a>` : esc(auto[0]);
          i += auto[0].length;
          continue;
        }
        let formatted = false;
        for (const [mark, tag] of [["**", "strong"], ["__", "strong"], ["~~", "del"], ["*", "em"]]) {
          if (!rest.startsWith(mark))
            continue;
          const end = rest.indexOf(mark, mark.length);
          if (end > mark.length) {
            out += `<${tag}>${inline(rest.slice(mark.length, end), depth + 1)}</${tag}>`;
            i += end + mark.length;
            formatted = true;
            break;
          }
        }
        if (formatted)
          continue;
        if (rest[0] === "\\" && /[\\`*_{}\[\]()#+.!|>-]/.test(rest[1] || "")) {
          out += esc(rest[1]);
          i += 2;
          continue;
        }
        if (rest.startsWith("<br>") || rest.startsWith("<br/>")) {
          const n = rest.startsWith("<br>") ? 4 : 5;
          out += "<br>";
          i += n;
          continue;
        }
        out += esc(source[i++]);
      }
      return out;
    }
    function splitTable(line) {
      let source = line.trim();
      if (source.startsWith("|"))
        source = source.slice(1);
      if (source.endsWith("|") && !source.endsWith("\\|"))
        source = source.slice(0, -1);
      const cells = [];
      let current = "", code = false;
      for (let i = 0;i < source.length; i++) {
        const ch = source[i];
        if (ch === "\\" && i + 1 < source.length) {
          current += ch + source[++i];
          continue;
        }
        if (ch === "`")
          code = !code;
        if (ch === "|" && !code) {
          cells.push(current.trim());
          current = "";
        } else
          current += ch;
      }
      cells.push(current.trim());
      return cells;
    }
    function markdownToHtml(markdown) {
      const lines = String(markdown ?? "").replace(/\r\n?/g, `
`).split(`
`);
      const html = [], headings = [], slugIds = new Set;
      let i = 0, details = 0;
      function slug(text) {
        const base = text.toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/[^\p{L}\p{N}_-]+/gu, "-").replace(/^-+|-+$/g, "") || "section";
        let id = "md-" + base;
        for (let count = 2;slugIds.has(id); count++)
          id = "md-" + base + "-" + count;
        slugIds.add(id);
        return id;
      }
      const isBlock = (line) => /^\s*$|^ {0,3}(?:#{1,6}\s|`{3,}|~{3,}|[-*+]\s|\d+[.)]\s|>|(?:-{3,}|\*{3,}|_{3,})\s*$)|^\s*<\/?details>\s*$|^\s*<summary>.*<\/summary>\s*$|^\[\^[A-Za-z0-9_-]+\]:/.test(line);
      while (i < lines.length) {
        const line = lines[i], trimmed = line.trim();
        if (!trimmed) {
          i++;
          continue;
        }
        const fence = line.match(/^ {0,3}(`{3,}|~{3,})(.*)$/);
        if (fence) {
          const char = fence[1][0], length = fence[1].length, body = [], lang = fence[2].trim().split(/\s/)[0];
          i++;
          while (i < lines.length && !new RegExp("^ {0,3}" + (char === "`" ? "`" : "~") + "{" + length + ",}\\s*$").test(lines[i]))
            body.push(lines[i++]);
          if (i < lines.length)
            i++;
          html.push(`<div class="code-block">${lang ? `<div class="code-label">${esc(lang)}</div>` : ""}<pre><code>${esc(body.join(`
`))}</code></pre></div>`);
          continue;
        }
        if (trimmed === "<details>") {
          html.push("<details>");
          details++;
          i++;
          continue;
        }
        if (trimmed === "</details>" && details) {
          html.push("</details>");
          details--;
          i++;
          continue;
        }
        const summary = trimmed.match(/^<summary>(.*)<\/summary>$/);
        if (summary && details) {
          html.push(`<summary>${inline(summary[1])}</summary>`);
          i++;
          continue;
        }
        const heading = line.match(/^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$/);
        if (heading) {
          const level = heading[1].length, id = slug(heading[2]);
          headings.push({ level, id, text: heading[2] });
          html.push(`<h${level} id="${esc(id)}">${inline(heading[2])}</h${level}>`);
          i++;
          continue;
        }
        if (/^ {0,3}(?:-{3,}|\*{3,}|_{3,})\s*$/.test(line)) {
          html.push("<hr>");
          i++;
          continue;
        }
        const footnote = line.match(/^\[\^([A-Za-z0-9_-]+)\]:\s*(.*)$/);
        if (footnote) {
          html.push(`<p class="footnote" id="footnote-${esc(footnote[1])}"><strong>${esc(footnote[1])}.</strong> ${inline(footnote[2])}</p>`);
          i++;
          continue;
        }
        if (i + 1 < lines.length && line.includes("|") && splitTable(lines[i + 1]).every((cell) => /^:?-{3,}:?$/.test(cell))) {
          const columns = splitTable(line), align = splitTable(lines[i + 1]);
          if (columns.length === align.length) {
            html.push('<div class="table-scroll"><table><thead><tr>' + columns.map((text) => `<th>${inline(text)}</th>`).join("") + "</tr></thead><tbody>");
            i += 2;
            while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
              const cells = splitTable(lines[i++]);
              html.push("<tr>" + columns.map((_, n) => `<td>${inline(cells[n] || "")}</td>`).join("") + "</tr>");
            }
            html.push("</tbody></table></div>");
            continue;
          }
        }
        const bullet = line.match(/^ {0,3}([-*+]|\d+[.)])\s+(.+)$/);
        if (bullet) {
          const ordered = /^\d/.test(bullet[1]), tag = ordered ? "ol" : "ul";
          html.push(`<${tag}>`);
          while (i < lines.length) {
            const item = lines[i].match(/^ {0,3}([-*+]|\d+[.)])\s+(.+)$/);
            if (!item || /^\d/.test(item[1]) !== ordered)
              break;
            const body = [item[2]];
            i++;
            while (i < lines.length && /^ {2,}\S/.test(lines[i]) && !/^ {0,3}([-*+]|\d+[.)])\s/.test(lines[i]))
              body.push(lines[i++].trim());
            html.push(`<li>${body.map((text) => inline(text)).join("<br>")}</li>`);
          }
          html.push(`</${tag}>`);
          continue;
        }
        if (/^ {0,3}>/.test(line)) {
          const quote = [];
          while (i < lines.length && /^ {0,3}>/.test(lines[i]))
            quote.push(lines[i++].replace(/^ {0,3}> ?/, ""));
          html.push(`<blockquote>${quote.map((text) => inline(text)).join("<br>")}</blockquote>`);
          continue;
        }
        const paragraph = [line];
        i++;
        while (i < lines.length && !isBlock(lines[i]) && !(lines[i].includes("|") && i + 1 < lines.length && splitTable(lines[i + 1]).every((cell) => /^:?-{3,}:?$/.test(cell))))
          paragraph.push(lines[i++]);
        html.push(`<p>${paragraph.map((text) => inline(text)).join(`<br>
`)}</p>`);
      }
      while (details-- > 0)
        html.push("</details>");
      return { html: html.join(`
`), headings };
    }
    const SHAPE_KEYS = new Set(["data", "result", "response", "value", "d", "body", "getchatsresponse", "chats", "conversations", "chatlist", "conversationlist", "items", "conversation", "messages", "status", "statuscode", "error", "errors", "errorcode", "code", "message", "success", "issuccess", "succeeded", "conversationid", "conversation_id", "chatid", "id", "chatname", "title", "name", "displayname", "hasmore", "hasnextpage", "moreavailable", "nextlink", "@odata.nextlink", "continuationtoken", "nexttoken", "skiptoken", "pagetoken", "totalcount", "count"]);
    const SHAPE_TYPES = new Set(["object", "array", "string", "number", "boolean", "null", "undefined", "other"]);
    function cleanShape(shape, depth = 0) {
      if (!object(shape) || !SHAPE_TYPES.has(shape.type) || depth > 5)
        return { type: "other" };
      const out = { type: shape.type };
      for (const key of ["length", "otherFieldCount"])
        if (Number.isSafeInteger(shape[key]) && shape[key] >= 0)
          out[key] = shape[key];
      if (object(shape.sample))
        out.sample = cleanShape(shape.sample, depth + 1);
      if (Array.isArray(shape.fields))
        out.fields = shape.fields.slice(0, 30).filter((f) => object(f) && SHAPE_KEYS.has(f.name)).map((f) => ({ name: f.name, shape: cleanShape(f.shape, depth + 1) }));
      return out;
    }
    const logStringKeys = ["time", "at", "kind", "operation", "method", "outcome", "source", "conversationId", "coverage", "errorCode", "phase", "event", "scope", "runId", "requestProfile", "applicationCategory", "authSource", "requestScenario", "requestThreadType", "requestSource", "listPath"];
    const logNumberKeys = ["sequence", "status", "httpStatus", "durationMs", "attempt", "recordCount", "listCount", "page", "uniqueCount", "requestedCount", "succeededCount", "failedCount", "successCount", "failureCount", "fallbackCount", "count", "retryAfterMs", "accountRevision", "idCount", "candidateCount", "nonEmptyCandidateCount", "ignoredEmptyArrays", "invalidItemCount", "knownIdCount", "beforeRecordCount", "afterRecordCount", "changedPathCount"];
    const logBoolKeys = ["hasContinuation", "explicitEnd", "verified", "truncated", "emptyList", "variantsPresent", "observedTemplate", "postSent", "changedSkipped", "diffTruncated", "titleChanged", "messagesChanged"];
    function sanitizeLogs(logs) {
      const snapshot = Array.isArray(logs) ? { entries: logs } : object(logs) ? logs : {};
      const entries = (Array.isArray(snapshot.entries) ? snapshot.entries : []).filter(object).map((event) => {
        const clean = {};
        for (const key of logStringKeys)
          if (typeof event[key] === "string")
            clean[key] = safeText(event[key], key === "conversationId" ? 2048 : 250);
        for (const key of logNumberKeys)
          if (number(event[key]) !== null)
            clean[key] = event[key];
        for (const key of logBoolKeys)
          if (typeof event[key] === "boolean")
            clean[key] = event[key];
        if (event.responseShape)
          clean.responseShape = cleanShape(event.responseShape);
        if (["success", "ok", "succeeded", "unauthorized", "unauthenticated", "accessdenied", "forbidden", "notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired", "error", "failure", "failed", "throttled", "toomanyrequests", "invalidtoken", "tokenexpired", "interactionrequired", "loginrequired", "internalservererror", "unknownerror", "pending", "inprogress", "nocontent", "other", "absent", "multiple"].includes(event.resultStatus))
          clean.resultStatus = event.resultStatus;
        if (typeof event.resultMessagePresent === "boolean")
          clean.resultMessagePresent = event.resultMessagePresent;
        if (Number.isSafeInteger(event.resultMessageLength) && event.resultMessageLength >= 0)
          clean.resultMessageLength = Math.min(1e6, event.resultMessageLength);
        return clean;
      });
      return {
        format: "m365-copilot-fetch-log",
        schemaVersion: 1,
        scope: "Browser-tab session events included in this export. Passive observations are separate from exporter API attempts.",
        dropped: integer(snapshot.dropped) ?? 0,
        accountRevision: integer(snapshot.accountRevision),
        firstSequence: integer(snapshot.firstSequence) ?? (entries.length ? integer(entries[0].sequence) : null),
        lastSequence: integer(snapshot.lastSequence) ?? (entries.length ? integer(entries[entries.length - 1].sequence) : null),
        entries
      };
    }
    function rolesOf(record) {
      const roles = { user: 0, assistant: 0, tool: 0, system: 0, unknown: 0 };
      for (const message of record.conversation.messages) {
        const source = String(message.role || message.author?.role || message.author || "unknown").toLowerCase();
        const role = ["bot", "copilot"].includes(source) ? "assistant" : source === "human" ? "user" : ["plugin", "function"].includes(source) ? "tool" : source === "developer" ? "system" : source;
        roles[Object.prototype.hasOwnProperty.call(roles, role) ? role : "unknown"]++;
      }
      return roles;
    }
    const style = `:root{color-scheme:light}*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:#f1f5fa;color:#1b2940;font:15px/1.65 system-ui,-apple-system,Segoe UI,sans-serif}a{color:#1457a5;text-underline-offset:3px}a:hover{color:#083978}a:focus-visible,summary:focus-visible{outline:3px solid #5d9deb;outline-offset:3px}header.hero{background:#102d52;color:#fff;padding:36px 28px 30px}.hero-inner,main,.footer-inner{max-width:1200px;margin:auto}.eyebrow{font-size:12px;letter-spacing:.12em;text-transform:uppercase;color:#b6cdef}.hero h1{font-size:30px;line-height:1.2;margin:9px 0 12px}.hero p{color:#d4e2f5;margin:0;overflow-wrap:anywhere}.hero a{color:#dbeaff}main{padding:24px}.nav{display:flex;flex-wrap:wrap;gap:10px 20px;margin:0 0 20px}.nav a{font-weight:600}.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:20px}.card,section.box{border:1px solid #d9e3f0;background:#fff;border-radius:10px}.card{padding:16px}.card strong{font-size:30px;line-height:1.2;display:block}.card span{font-size:12px;color:#52657f}.box{padding:22px;margin-bottom:20px}h2{font-size:21px;line-height:1.35;margin:0 0 14px}h3{font-size:17px}h1,h2,h3,h4,h5,h6{scroll-margin-top:15px}p{margin:.6em 0 1em}.notice{border-left:4px solid #d79c35;background:#fff7e5;padding:14px 17px;margin:18px 0}.notice.good{background:#edf7f2;border-color:#34916c}.muted{color:#596c84;font-size:12px}.mono,code,pre{font-family:ui-monospace,SFMono-Regular,Consolas,monospace}.mono{font-size:11px;overflow-wrap:anywhere}code{font-size:.88em;background:#edf2f8;padding:2px 4px;border-radius:3px}pre{white-space:pre;overflow:auto;font-size:12px;line-height:1.6;margin:0;padding:15px}pre code{background:none;padding:0}.code-block{background:#f4f6fa;border:1px solid #dae3ee;border-radius:7px;overflow:hidden;margin:14px 0}.code-label{font-size:11px;padding:4px 12px;border-bottom:1px solid #dae3ee;background:#e9eef6}.table-scroll{overflow:auto}table{border-collapse:collapse;width:100%;font-size:13px}th,td{text-align:left;vertical-align:top;padding:10px 12px;border-bottom:1px solid #e2e9f2}th{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:#546780;background:#f5f7fb}td.actions{min-width:190px}td.actions a{display:inline-block;margin-right:12px;font-size:12px}.title{font-weight:650;overflow-wrap:anywhere;min-width:160px}.badge{font-size:11px;padding:2px 7px;background:#e7eef9;color:#27517f;border-radius:20px;white-space:nowrap}.badge.warn{background:#fff0cf;color:#845a0b}.badge.fail{background:#fbe8e6;color:#96382e}.badge.good{background:#e3f2e9;color:#216043}.number{text-align:right;font-variant-numeric:tabular-nums}.definition{display:grid;grid-template-columns:minmax(130px,210px) 1fr;gap:7px 16px;font-size:13px}.definition dt{font-weight:650;color:#50617b}.definition dd{margin:0;overflow-wrap:anywhere}.reader{max-width:970px;margin:auto}.reader article{overflow-wrap:anywhere}.reader article h1{font-size:26px;line-height:1.4;border-bottom:1px solid #e0e7f0;padding-bottom:10px}.reader article h2{margin-top:30px}.reader article h3{margin-top:24px}.reader article details{border:1px solid #dce4ee;border-radius:7px;padding:9px 13px;margin:12px 0;background:#f8fafc}.reader article summary{cursor:pointer;font-weight:600}.reader article blockquote{border-left:3px solid #9bb8dc;padding-left:16px;margin-left:0;color:#405570}.reader article img{display:none}.toc{max-height:230px;overflow:auto}.toc ul{padding-left:18px}.toc a{font-size:13px}.footnote{font-size:12px}.warning-list{padding-left:20px}.file-links{display:flex;gap:8px 20px;flex-wrap:wrap}.pill{display:inline-block;background:#eaf1fb;border:1px solid #cbdcf0;border-radius:6px;padding:6px 11px;text-decoration:none;font-size:12px}.log-table{font-size:11px}.log-table td,.log-table th{padding:7px 9px;white-space:nowrap}.log-table td.wrap{white-space:normal;min-width:130px;overflow-wrap:anywhere}footer{padding:18px 28px 32px;color:#596c84;font-size:12px}hr{border:0;border-top:1px solid #dce4ef;margin:24px 0}.empty{padding:24px;text-align:center;color:#65778e}@media(max-width:650px){header.hero{padding:24px 16px}.hero h1{font-size:24px}main{padding:14px}.box{padding:15px}.definition{grid-template-columns:1fr}.definition dd{margin-bottom:8px}.cards{grid-template-columns:repeat(2,minmax(0,1fr))}.card strong{font-size:25px}}@media print{body{background:white}header.hero{background:white;color:#111;padding:16px}.hero p,.eyebrow{color:#333}.box,.card{break-inside:avoid}.table-scroll{overflow:visible}.nav{display:none}a{color:inherit}details{display:block}}`;
    function page(title, subtitle, body, { eyebrow = "M365 Copilot · Offline review", reader = false } = {}) {
      return `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src 'none'; connect-src 'none'; object-src 'none'; script-src 'none'; base-uri 'none'; form-action 'none'"><meta name="referrer" content="no-referrer"><title>${esc(title)}</title><style>${style}</style></head><body><header class="hero"><div class="hero-inner"><div class="eyebrow">${esc(eyebrow)}</div><h1>${esc(title)}</h1><p>${esc(subtitle)}</p></div></header><main${reader ? ' class="reader"' : ""}>${body}</main><footer><div class="footer-inner">Generated locally. Conversation text is escaped; embedded images, scripts and remote resources do not execute. External sources open only when you click a link. Keep backup.json and the original files; readable views are derivatives.</div></footer></body></html>
`;
    }
    function createFiles({ backup = {}, entries = [], logs = [], run = {} } = {}) {
      if (!Array.isArray(entries))
        throw new Error("Report entries must be an array.");
      const names = new Set;
      const rows = entries.map((entry, index) => {
        if (!object(entry?.record?.conversation) || !Array.isArray(entry.record.conversation.messages))
          throw new Error("Report requires normalized conversation records.");
        const basename = validBasename(entry.basename), folded = basename.toLocaleLowerCase();
        if (names.has(folded))
          throw new Error("Report filenames must be unique, including case-insensitive filesystems.");
        names.add(folded);
        const record = entry.record, c = record.conversation;
        return {
          entry,
          index,
          basename,
          anchor: "conversation-" + (index + 1),
          id: String(c.conversationId || ""),
          title: String(c.chatName || "Untitled conversation"),
          messages: c.messages.length,
          roles: rolesOf(record),
          source: String(record.provenance?.source || "unknown"),
          messageCoverage: coverage(record.completeness?.messages),
          capturedAt: String(record.provenance?.capturedAt || ""),
          warnings: (Array.isArray(record.completeness?.warnings) ? record.completeness.warnings : []).map((value) => safeText(value))
        };
      });
      const snapshot = sanitizeLogs(logs);
      const api = snapshot.entries.filter((event) => event.kind === "api");
      const observations = snapshot.entries.filter((event) => event.kind === "observation");
      const failures = (Array.isArray(backup.failures) ? backup.failures : []).map((item) => ({ conversationId: String(item?.conversationId || "unknown"), error: safeText(item?.error || "Conversation was not captured.") }));
      const requestedIds = unique((Array.isArray(run.requestedIds) ? run.requestedIds : Array.isArray(backup.scope?.requestedIds) ? backup.scope.requestedIds : rows.map((row) => row.id)).filter((value) => typeof value === "string"));
      const capturedIds = unique(rows.map((row) => row.id));
      for (const id of requestedIds)
        if (!capturedIds.includes(id) && !failures.some((f) => f.conversationId === id))
          failures.push({ conversationId: id, error: "No captured record in this export." });
      const roles = { user: 0, assistant: 0, tool: 0, system: 0, unknown: 0 };
      for (const row of rows)
        for (const role of Object.keys(roles))
          roles[role] += row.roles[role];
      const sourceManifests = (Array.isArray(backup.sourceArchives) ? backup.sourceArchives : []).filter(object).map((source) => ({
        format: safeText(source.format || "unknown", 100),
        exportedAt: safeText(source.exportedAt || "", 100),
        sourceName: safeText(source.sourceName || "", 250),
        exporterVersion: safeText(source.exporter?.version || "unknown", 100),
        requestedConversations: integer(source.summary?.requested) ?? 0,
        requestedCoverage: coverage(source.completeness?.requestedConversations),
        accountHistory: coverage(source.completeness?.accountHistory),
        failures: (Array.isArray(source.failures) ? source.failures : []).map((failure) => ({
          conversationId: safeText(failure?.conversationId || "unknown", 2048),
          error: safeText(failure?.error || "Prior export failed.")
        }))
      }));
      const countOutcomes = (list) => list.reduce((out, event) => {
        const key = event.outcome || "unknown";
        out[key] = (out[key] || 0) + 1;
        return out;
      }, Object.create(null));
      const summary = {
        format: "m365-copilot-review-report",
        schemaVersion: 1,
        generatedAt: new Date().toISOString(),
        exporterVersion: safeText(backup.exporter?.version || "unknown", 100),
        run: {
          id: safeText(run.id || "", 200),
          startedAt: safeText(run.startedAt || "", 100),
          finishedAt: safeText(run.finishedAt || backup.exportedAt || "", 100),
          scope: safeText(run.scope || "selected conversations", 250),
          listCoverage: coverage(run.listCoverage || (backup.scope?.listComplete === true ? "complete" : backup.scope?.listComplete === false ? "partial" : "unknown")),
          listWarnings: (Array.isArray(run.listWarnings) ? run.listWarnings : []).map((value) => safeText(value))
        },
        counts: {
          requestedConversations: requestedIds.length,
          capturedConversations: capturedIds.length,
          snapshots: rows.length,
          messageRecords: rows.reduce((sum, row) => sum + row.messages, 0),
          failedConversations: unique(failures.map((f) => f.conversationId)).length,
          apiSnapshots: rows.filter((row) => row.source === "api").length,
          cachedOrObservedSnapshots: rows.filter((row) => ["cache", "observed"].includes(row.source)).length,
          importedSnapshots: rows.filter((row) => row.source === "import").length
        },
        roles,
        sourceArchives: {
          count: sourceManifests.length,
          failedConversationIds: unique(sourceManifests.flatMap((source) => source.failures.map((failure) => failure.conversationId))).length,
          manifests: sourceManifests
        },
        completeness: {
          requestedConversations: failures.length ? "partial" : requestedIds.every((id) => capturedIds.includes(id)) && requestedIds.length ? "complete" : "unknown",
          accountHistory: coverage(backup.completeness?.accountHistory),
          messages: coverage(backup.completeness?.messages),
          attachments: "references-only"
        },
        fetch: {
          scope: snapshot.scope,
          apiAttempts: api.length,
          readAttempts: api.filter((event) => ["GetChats", "GetConversation"].includes(event.operation)).length,
          deleteAttempts: api.filter((event) => event.operation === "DeleteConversation").length,
          successfulReadAttempts: api.filter((event) => ["GetChats", "GetConversation"].includes(event.operation) && event.outcome === "success").length,
          retriesOrAuthRefresh: api.filter((event) => ["retry", "auth-refresh"].includes(event.outcome)).length,
          outcomes: countOutcomes(api),
          observedResponses: observations.length,
          observedOutcomes: countOutcomes(observations),
          listResponses: api.filter((event) => event.operation === "GetChats" && event.outcome === "success").length,
          conversationResponses: api.filter((event) => event.operation === "GetConversation" && event.outcome === "success").length,
          returnedListItems: api.reduce((sum, event) => sum + (event.operation === "GetChats" && event.outcome === "success" ? event.listCount || 0 : 0), 0),
          returnedMessageRecords: api.reduce((sum, event) => sum + (event.operation === "GetConversation" && event.outcome === "success" ? event.recordCount || 0 : 0), 0),
          loggedEvents: snapshot.entries.length,
          droppedEvents: snapshot.dropped
        },
        conversations: rows.map(({ id, title, basename, anchor, messages, roles, source, messageCoverage, capturedAt, warnings }) => ({ conversationId: id, title, basename, anchor, messageRecords: messages, roles, source, messageCoverage, capturedAt, warnings })),
        failures
      };
      const files = [];
      const stats = summary.counts;
      const summaryCards = [[stats.requestedConversations, "Conversation IDs requested"], [stats.capturedConversations, "Conversations captured"], [stats.messageRecords, "Message records retained"], [stats.failedConversations, "Failed / missing conversation IDs"]].map(([value, label]) => `<div class="card"><strong>${value}</strong><span>${esc(label)}</span></div>`).join("");
      const coverageNote = `<div class="notice${stats.failedConversations || summary.sourceArchives.failedConversationIds ? "" : " good"}"><strong>${stats.failedConversations ? "Partial result: review the failures below." : !rows.length && sourceManifests.length ? "This report preserves source manifests; no conversation payloads are included." : summary.sourceArchives.failedConversationIds ? "Captured snapshots are available; prior exports also reported missing IDs." : "All captured data is available for review."}</strong><br>Export scope: ${esc(summary.run.scope)}.<br>Selected IDs: ${esc(summary.completeness.requestedConversations)} · API list pagination: ${esc(summary.run.listCoverage)} · Entire account history: ${esc(summary.completeness.accountHistory)} · Message history coverage: ${esc(summary.completeness.messages)}.<br>One record means one item in a conversation's messages array, including tools, progress and unknown roles. It does not mean one visible chat turn. Attachment bytes are not included.</div>`;
      const failureHtml = failures.length ? `<div class="table-scroll"><table><thead><tr><th>Conversation ID</th><th>Result</th></tr></thead><tbody>${failures.map((f) => `<tr><td class="mono">${esc(f.conversationId)}</td><td>${esc(f.error)}</td></tr>`).join("")}</tbody></table></div>` : '<p class="muted">No failed or missing IDs in this export scope. This does not establish account-wide completeness.</p>';
      const roleHtml = Object.entries(roles).map(([role, count]) => `<tr><td>${esc(role)}</td><td class="number">${count}</td></tr>`).join("");
      const warningHtml = summary.run.listWarnings.length ? `<ul class="warning-list">${summary.run.listWarnings.map((text) => `<li>${esc(text)}</li>`).join("")}</ul>` : "";
      const sourceHtml = sourceManifests.length ? `<section class="box" id="source-history"><h2>Prior source archive reports</h2><p>${sourceManifests.length} source manifest(s) retained in backup.json; ${summary.sourceArchives.failedConversationIds} distinct previously failed conversation ID(s). These are historical results and are not added to this export's failed-ID count.</p>${sourceManifests.map((source, index) => `<details><summary>Source ${index + 1}: ${esc(source.sourceName || source.format)} · ${esc(source.exportedAt || "date unavailable")} · ${source.failures.length} prior failure(s)</summary><p class="muted">Exporter ${esc(source.exporterVersion)} · ${source.requestedConversations} requested IDs · requested coverage: ${esc(source.requestedCoverage)} · account history: ${esc(source.accountHistory)}.</p>${source.failures.length ? `<div class="table-scroll"><table><thead><tr><th>Conversation ID</th><th>Original failure</th></tr></thead><tbody>${source.failures.map((failure) => `<tr><td class="mono">${esc(failure.conversationId)}</td><td>${esc(failure.error)}</td></tr>`).join("")}</tbody></table></div>` : '<p class="muted">This source manifest lists no failures.</p>'}</details>`).join("")}<p class="muted">Earlier session logs are not reconstructed from conversation content. Keep the original review ZIP alongside a re-exported archive.</p></section>` : "";
      const rowsHtml = rows.map((row) => `<tr id="${row.anchor}"><td class="number">${row.index + 1}</td><td><div class="title">${link(`readable/${row.basename}.html`, row.title)}</div><div class="mono">${esc(row.id)}</div></td><td class="number">${row.messages}</td><td><span class="badge${["cache", "observed"].includes(row.source) ? " warn" : ""}">${esc(row.source)}</span><br><span class="muted">messages: ${esc(row.messageCoverage)}</span></td><td class="actions">${link(`readable/${row.basename}.html`, "Read HTML")}${link(`markdown-readable/${row.basename}.md`, "Readable .md")}${link(`markdown-all/${row.basename}.md`, "All records .md")}${link(`raw/${row.basename}.json`, "Raw JSON")}${row.warnings.length ? `<details><summary class="muted">${row.warnings.length} warning(s)</summary><ul>${row.warnings.map((text) => `<li>${esc(text)}</li>`).join("")}</ul></details>` : ""}</td></tr>`).join("");
      const fetchHtml = `<dl class="definition"><dt>Exporter HTTP attempts</dt><dd>${summary.fetch.apiAttempts} (${summary.fetch.readAttempts} read; ${summary.fetch.deleteAttempts} delete)</dd><dt>Successful read attempts</dt><dd>${summary.fetch.successfulReadAttempts}</dd><dt>Retry / auth refresh responses</dt><dd>${summary.fetch.retriesOrAuthRefresh}</dd><dt>GetChats responses</dt><dd>${summary.fetch.listResponses}; ${summary.fetch.returnedListItems} items returned across these responses</dd><dt>GetConversation responses</dt><dd>${summary.fetch.conversationResponses}; ${summary.fetch.returnedMessageRecords} records returned across these responses</dd><dt>Passive observations</dt><dd>${summary.fetch.observedResponses} (counted separately)</dd><dt>Events retained / dropped</dt><dd>${summary.fetch.loggedEvents} / ${summary.fetch.droppedEvents}</dd></dl><p class="muted">These are included browser-session logs, so they may contain history loading before this export and repeated fetches. Returned item/record totals can contain duplicates. The backup statistics above count the saved snapshots. HTTP acceptance of deletion does not by itself verify that a conversation disappeared.</p>${snapshot.dropped ? '<p class="notice">The in-memory log limit was reached. Earlier events are missing; this log is not a complete trace of the session.</p>' : ""}<p class="file-links">${link("logs.html", "Read API / event log", ' class="pill"')}${link("logs/fetch-log.json", "Log JSON")}${link("logs/fetch-log.ndjson", "Log NDJSON")}${link("summary.json", "Report summary JSON")}</p>`;
      files.push({ name: "report.html", content: page("Copilot backup review", `Exporter ${summary.exporterVersion} · ${summary.run.finishedAt || summary.generatedAt}`, `<nav class="nav"><a href="#conversations">Conversations</a><a href="#fetch">API results & logs</a><a href="#failures">Failures</a><a href="#records">Record analysis</a>${sourceManifests.length ? '<a href="#source-history">Source history</a>' : ""}${link("backup.json", "Open backup.json")}</nav><div class="cards">${summaryCards}</div>${coverageNote}${warningHtml}<section class="box" id="conversations"><h2>Conversations · click a title to read</h2><p class="muted">${stats.snapshots} saved snapshot(s). Extract the complete ZIP before opening this report; relative links need the adjacent folders.</p><div class="table-scroll"><table><thead><tr><th>#</th><th>Conversation</th><th>Records</th><th>Source / coverage</th><th>Files</th></tr></thead><tbody>${rowsHtml || '<tr><td colspan="5" class="empty">No conversation payloads were saved. Review the failures and fetch log.</td></tr>'}</tbody></table></div></section><section class="box" id="fetch"><h2>API results & logs</h2>${fetchHtml}</section><section class="box" id="failures"><h2>Failed / missing conversations</h2>${failureHtml}</section>${sourceHtml}<section class="box" id="records"><h2>Record analysis</h2><p>${stats.messageRecords} message records across ${stats.snapshots} snapshots. ${stats.apiSnapshots} API snapshot(s), ${stats.cachedOrObservedSnapshots} cached/observed snapshot(s), ${stats.importedSnapshots} imported snapshot(s).</p><div class="table-scroll"><table><thead><tr><th>Normalized role</th><th class="number">Records</th></tr></thead><tbody>${roleHtml}</tbody></table></div><p class="muted">Readable Markdown can group or collapse tool/progress details. Raw JSON and all-record Markdown preserve the evidence used for these counts.</p></section>`) });
      const idRows = new Map;
      for (const row of rows)
        if (!idRows.has(row.id))
          idRows.set(row.id, row);
      const logRows = snapshot.entries.map((event) => {
        const target = idRows.get(event.conversationId);
        const idLink = target ? `<a href="report.html#${target.anchor}">${esc(event.conversationId)}</a>` : esc(event.conversationId || "—");
        const extra = [event.errorCode, event.event, event.phase].filter(Boolean).map((value) => esc(value));
        for (const key of ["coverage", "page", "hasContinuation", "requestedCount", "successCount", "failureCount", "fallbackCount", "requestProfile", "listPath", "idCount", "emptyList", "applicationCategory", "resultStatus", "resultMessagePresent", "resultMessageLength"])
          if (event[key] != null)
            extra.push(`${esc(key)}: ${esc(event[key])}`);
        if (event.responseShape)
          extra.push(`<details><summary>Response shape (no values)</summary><pre>${esc(JSON.stringify(event.responseShape, null, 2))}</pre></details>`);
        return `<tr><td>${event.sequence ?? "—"}</td><td>${esc(event.time || event.at || "—")}</td><td>${esc(event.kind || "event")}</td><td>${esc(event.operation || event.phase || "—")}</td><td>${esc(event.outcome || "—")}</td><td>${event.status ?? event.httpStatus ?? "—"}</td><td>${event.attempt ?? "—"}</td><td>${event.durationMs ?? "—"}</td><td>${event.listCount ?? "—"}</td><td>${event.recordCount ?? "—"}</td><td class="wrap mono">${idLink}</td><td class="wrap">${extra.join("<br>")}</td></tr>`;
      }).join("");
      files.push({ name: "logs.html", content: page("API and event log", "Read-only session trace · credentials, request headers and query payloads are omitted", `<nav class="nav">${link("report.html", "Back to report")}${link("logs/fetch-log.json", "JSON")}${link("logs/fetch-log.ndjson", "NDJSON")}</nav><section class="box"><h2>Fetch analysis</h2>${fetchHtml}</section><section class="box"><h2>Included events</h2><p class="muted">Exactly one API event per HTTP attempt. Passive observations and pagination summaries do not add to API attempt counts. Empty cells mean the value was not known. Error codes describe outcomes without saving credentials or response bodies.</p><div class="table-scroll"><table class="log-table"><thead><tr><th>#</th><th>Time (UTC)</th><th>Kind</th><th>Operation</th><th>Outcome</th><th>HTTP</th><th>Attempt</th><th>ms</th><th>List items</th><th>Records</th><th>Conversation ID</th><th>Details</th></tr></thead><tbody>${logRows || '<tr><td colspan="12" class="empty">No network events included. Imported archives and older backups may have no fetch log.</td></tr>'}</tbody></table></div></section>`) });
      for (const row of rows) {
        const rendered = markdownToHtml(row.entry.readableMarkdown || row.entry.allMarkdown || "");
        const prev = rows[row.index - 1], next = rows[row.index + 1];
        const nav = `<nav class="nav"><a href="../report.html#${row.anchor}">Back to report</a>${prev ? link(`${prev.basename}.html`, "← Previous") : ""}${next ? link(`${next.basename}.html`, "Next →") : ""}</nav>`;
        const toc = rendered.headings.length ? `<details class="box toc"><summary>Sections in this conversation (${rendered.headings.length})</summary><ul>${rendered.headings.map((h) => `<li><a href="#${esc(h.id)}">${esc(h.text)}</a></li>`).join("")}</ul></details>` : "";
        const meta = `<section class="box"><dl class="definition"><dt>Conversation ID</dt><dd class="mono">${esc(row.id)}</dd><dt>Retained message records</dt><dd>${row.messages}</dd><dt>Source / coverage</dt><dd>${esc(row.source)} / ${esc(row.messageCoverage)}</dd></dl><p class="file-links">${link(`../markdown-readable/${row.basename}.md`, "Readable Markdown", ' class="pill"')}${link(`../markdown-all/${row.basename}.md`, "All records Markdown", ' class="pill"')}${link(`../raw/${row.basename}.json`, "Raw JSON", ' class="pill"')}${link("../logs.html", "API log", ' class="pill"')}</p>${row.warnings.length ? `<div class="notice">${row.warnings.map((text) => esc(text)).join("<br>")}</div>` : ""}</section>`;
        files.push({ name: `readable/${row.basename}.html`, content: page(row.title, `${row.messages} message records · snapshot ${row.index + 1} of ${rows.length}`, `${nav}${meta}${toc}<section class="box"><article>${rendered.html || '<p class="muted">No readable text in this snapshot. Open raw JSON to inspect all fields.</p>'}</article></section>${nav}`, { reader: true }) });
      }
      files.push({ name: "logs/fetch-log.json", content: json(snapshot) });
      files.push({ name: "logs/fetch-log.ndjson", content: snapshot.entries.map((event) => JSON.stringify(event)).join(`
`) + (snapshot.entries.length ? `
` : "") });
      files.push({ name: "summary.json", content: json(summary) });
      return { files, summary };
    }
    return Object.freeze({ createFiles, markdownToHtml, sanitizeLogs, safeLink, validBasename });
  })();

  // src/delete-core.js
  function remainingReviewRows(snapshot) {
    return snapshot.targets.filter((target) => {
      const result = snapshot.results.find((item) => item.conversationId === target.id);
      return !result || result.outcome === "blocked" && result.errorCode === "CONTENT_CHANGED" && result.postSent === false;
    }).map((target) => ({ id: target.id, key: target.key, summary: { conversationId: target.id, chatName: target.title }, source: "previous review remaining" }));
  }
  var DeleteCore = (() => {
    const MODES = new Set(["direct", "backup"]);
    function stable(value) {
      if (value === null || typeof value !== "object")
        return JSON.stringify(value);
      if (Array.isArray(value))
        return "[" + value.map((item) => stable(item) ?? "null").join(",") + "]";
      return "{" + Object.keys(value).sort().filter((key) => value[key] !== undefined).map((key) => JSON.stringify(key) + ":" + stable(value[key])).join(",") + "}";
    }
    function safeError(error) {
      return String(error?.message || error || "Operation failed.").replace(/Bearer\s+[^\s,;"']+/gi, "Bearer [redacted]").replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]").slice(0, 1000);
    }
    function fault(code, message) {
      const error = new Error(message);
      error.code = code;
      return error;
    }
    function describeChanges(before, after) {
      const a = before.conversation, b = after.conversation;
      const safeKeys = new Set([
        "conversationId",
        "chatName",
        "messages",
        "messageId",
        "id",
        "author",
        "role",
        "text",
        "hiddenText",
        "messageType",
        "contentOrigin",
        "adaptiveCards",
        "body",
        "type",
        "content",
        "items",
        "columns",
        "facts",
        "title",
        "value",
        "url",
        "targetLink",
        "references",
        "citations",
        "sourceAttributions",
        "metadata",
        "timestamp",
        "createdAt",
        "updatedAt",
        "requestId",
        "traceId",
        "responseId",
        "conversationSignature",
        "signature",
        "attachments",
        "files",
        "links",
        "name",
        "status",
        "statusCode",
        "isFinal",
        "isStreaming",
        "suggestedResponses",
        "messageAnnotations",
        "filesAndLinksContextMetadata"
      ]);
      const paths = [];
      let visited = 0, truncated = false;
      const typ = (value) => value === null ? "null" : Array.isArray(value) ? "array" : typeof value;
      const add = (path, av, bv, kind) => {
        if (paths.length < 40)
          paths.push({ path, kind, beforeType: typ(av), afterType: typ(bv) });
        else
          truncated = true;
      };
      function walk(av, bv, path, depth) {
        if (av === bv)
          return;
        if (++visited > 50000 || depth > 30 || paths.length >= 40) {
          truncated = true;
          return;
        }
        if (typ(av) !== typ(bv) || av === null || bv === null || typeof av !== "object") {
          add(path, av, bv, av === undefined ? "added" : bv === undefined ? "removed" : "value-changed");
          return;
        }
        if (Array.isArray(av)) {
          if (av.length !== bv.length)
            add(path + ".length", av.length, bv.length, "length-changed");
          const n = Math.max(av.length, bv.length);
          for (let i = 0;i < n; i++) {
            if (visited > 50000 || paths.length >= 40) {
              truncated = true;
              break;
            }
            walk(av[i], bv[i], path + "[" + i + "]", depth + 1);
          }
        } else {
          const keys = [...new Set([...Object.keys(av), ...Object.keys(bv)])].sort();
          for (const key of keys) {
            if (visited > 50000 || paths.length >= 40) {
              truncated = true;
              break;
            }
            walk(av[key], bv[key], path + (safeKeys.has(key) ? "." + key : ".[other-field]"), depth + 1);
          }
        }
      }
      walk({ conversationId: a.conversationId, chatName: a.chatName || "", messages: a.messages }, { conversationId: b.conversationId, chatName: b.chatName || "", messages: b.messages }, "$", 0);
      return {
        beforeRecordCount: a.messages.length,
        afterRecordCount: b.messages.length,
        titleChanged: (a.chatName || "") !== (b.chatName || ""),
        messagesChanged: stable(a.messages) !== stable(b.messages),
        changedPathCount: paths.length,
        diffTruncated: truncated,
        paths
      };
    }
    function createSession(deps, settings = {}) {
      for (const name of ["getAccountGuard", "assertAccountGuard", "fetchConversation", "createRecord", "deleteConversation"]) {
        if (typeof deps?.[name] !== "function")
          throw new Error("Delete workflow requires " + name + ".");
      }
      const spacingMs = Number.isFinite(settings.spacingMs) ? Math.max(0, Math.min(30000, settings.spacingMs)) : 600;
      const pause = typeof deps.sleep === "function" ? deps.sleep : (ms) => new Promise((resolve) => setTimeout(resolve, ms));
      let phase = "idle", mode = "direct", coverage = "unknown", warnings = [], accountGuard = null;
      let targets = [], error = null, errorCode = null, cancelled = false, firstConfirmed = false, finalConfirmed = false;
      let backup = null, results = [], startedAt = null, finishedAt = null, changePolicy = "stop";
      const privateRecords = new Map, signatures = new Map;
      const event = (data) => {
        if (typeof deps.onEvent === "function") {
          try {
            deps.onEvent(freeze(clone(data)));
          } catch {}
        }
      };
      const setPhase = (value) => {
        phase = value;
        event({ type: "phase", phase, mode });
      };
      const phrase = () => "DELETE " + targets.length;
      function snapshot() {
        return freeze(clone({
          phase,
          mode,
          coverage,
          warnings,
          changePolicy,
          phrase: phrase(),
          total: targets.length,
          totalRecords: targets.reduce((n, t) => n + (t.count || 0), 0),
          targets: targets.map((target) => ({ ...target })),
          firstConfirmed,
          finalConfirmed,
          cancelled,
          backup,
          backupReceipt: backup,
          results,
          error,
          errorCode,
          startedAt,
          finishedAt,
          canConfirmFirst: phase === "review" && !cancelled && targets.every((target) => target.status === "ready" && target.count !== null && (!target.needsReview || target.approved)),
          canPrepareBackup: phase === "awaiting-backup" && !cancelled,
          canConfirmFinal: phase === "final-review" && !cancelled,
          accepted: results.filter((result) => result.outcome === "accepted" || result.outcome === "deleted").length,
          verifiedDeleted: results.filter((result) => result.verified === true && ["accepted", "deleted"].includes(result.outcome)).length,
          skippedChanged: results.filter((result) => result.changedSkipped === true).length,
          unknown: results.filter((result) => result.outcome === "unknown").length,
          failed: results.filter((result) => result.outcome === "failed" || result.outcome === "blocked").length,
          notAttempted: targets.filter((target) => !results.some((result) => result.conversationId === target.id)).length
        }));
      }
      function requirePhase(expected) {
        if (cancelled)
          throw fault("CANCELLED", "This delete review was cancelled. Start a new review.");
        if (!expected.includes(phase))
          throw fault("INVALID_PHASE", "This action is not allowed during the " + phase + " phase.");
      }
      function recordFor(raw, target) {
        const record = clone(deps.createRecord(raw, {
          conversationId: target.id,
          chatName: target.title
        }));
        const conversation = record?.conversation;
        if (!conversation || !Array.isArray(conversation.messages))
          throw fault("UNREADABLE_RECORDS", "The fresh response has no recognized message records.");
        if (String(conversation.conversationId || "") !== target.id)
          throw fault("ID_MISMATCH", "The fresh response belongs to a different conversation.");
        if (!conversation.messages.every((message) => message && typeof message === "object" && !Array.isArray(message))) {
          throw fault("UNREADABLE_RECORDS", "A record in the fresh response is invalid.");
        }
        if (record.provenance?.source && record.provenance.source !== "api") {
          throw fault("STALE_SNAPSHOT", "Deletion requires a fresh API response; a cached or imported snapshot is not enough.");
        }
        return record;
      }
      async function fingerprint(record) {
        const signature = typeof deps.fingerprint === "function" ? await deps.fingerprint(clone(record)) : stable({
          conversationId: record.conversation.conversationId,
          chatName: record.conversation.chatName || "",
          messages: record.conversation.messages
        });
        if (typeof signature !== "string" || !signature.length)
          throw fault("INVALID_FINGERPRINT", "Could not compare the reviewed conversation content.");
        return signature;
      }
      async function assertGuard() {
        if (!accountGuard)
          throw fault("ACCOUNT_GUARD_MISSING", "The account was not bound to this delete review.");
        const valid = await deps.assertAccountGuard(accountGuard);
        if (valid !== true)
          throw fault("ACCOUNT_CHANGED", "The active account changed. Start a new delete review.");
      }
      function cancelledDuringWait() {
        if (!cancelled)
          return false;
        setPhase("cancelled");
        finishedAt = new Date().toISOString();
        return true;
      }
      async function prepare(rows, options = {}) {
        requirePhase(["idle"]);
        if (!Array.isArray(rows) || !rows.length || rows.length > 1e4)
          throw fault("INVALID_TARGETS", "Select between 1 and 10,000 live conversations.");
        mode = options.mode || "direct";
        if (!MODES.has(mode))
          throw fault("INVALID_MODE", "Unknown deletion mode.");
        coverage = ["complete", "partial", "unknown"].includes(options.coverage) ? options.coverage : "unknown";
        warnings = Array.isArray(options.warnings) ? options.warnings.filter((value) => typeof value === "string").map((value) => safeError(value)) : [];
        const seen = new Set;
        targets = rows.flatMap((row) => {
          const id = cleanId(row?.id || row?.conversationId || row?.summary?.conversationId);
          if (!id || String(row?.key || "").startsWith("archive:") || row?.record) {
            throw fault("INVALID_TARGET", "Only live Copilot conversation IDs may be deleted.");
          }
          if (seen.has(id))
            return [];
          seen.add(id);
          return [{
            id,
            key: typeof row.key === "string" ? row.key : "live:" + id,
            title: String(row.summary?.chatName || row.title || id).slice(0, 2000),
            count: null,
            needsReview: false,
            approved: false,
            status: "pending",
            error: null,
            errorCode: null
          }];
        });
        if (!targets.length)
          throw fault("INVALID_TARGETS", "No unique conversation IDs were selected.");
        startedAt = new Date().toISOString();
        setPhase("preparing");
        try {
          accountGuard = await deps.getAccountGuard();
          if (cancelledDuringWait())
            return snapshot();
          await assertGuard();
          for (let index = 0;index < targets.length; index++) {
            if (cancelledDuringWait())
              return snapshot();
            const target = targets[index];
            await assertGuard();
            if (cancelledDuringWait())
              return snapshot();
            target.status = "fetching";
            event({ type: "progress", stage: "prepare", completed: index, total: targets.length, id: target.id });
            try {
              const raw = await deps.fetchConversation(target.id);
              if (cancelledDuringWait())
                return snapshot();
              await assertGuard();
              if (cancelledDuringWait())
                return snapshot();
              const record = recordFor(raw, target), signature = await fingerprint(record);
              if (cancelledDuringWait())
                return snapshot();
              privateRecords.set(target.id, record);
              signatures.set(target.id, signature);
              target.count = record.conversation.messages.length;
              target.title = String(record.conversation.chatName || target.title).slice(0, 2000);
              target.needsReview = target.count > 10;
              target.status = "ready";
            } catch (err) {
              target.status = "blocked";
              target.error = safeError(err);
              target.errorCode = err?.code || "FETCH_FAILED";
              if (err?.httpStatus === 401 || [
                "HTTP_401",
                "AUTHENTICATION_REQUIRED",
                "API_AUTHENTICATION_ERROR",
                "API_APPLICATION_ERROR",
                "NO_USABLE_AUTH",
                "AUTH_UNAVAILABLE",
                "ACCOUNT_CHANGED",
                "ACCOUNT_GUARD_INVALID",
                "ACCOUNT_UNVERIFIED",
                "AMBIGUOUS_ACCOUNT"
              ].includes(err?.code)) {
                for (const remaining of targets.slice(index + 1)) {
                  remaining.status = "not-attempted";
                  remaining.errorCode = "AUTH_OR_ACCOUNT_STOP";
                }
                throw err;
              }
            }
            event({
              type: "progress",
              stage: "prepare",
              completed: index + 1,
              total: targets.length,
              id: target.id,
              count: target.count,
              outcome: target.status,
              errorCode: target.errorCode
            });
            if (index < targets.length - 1 && !cancelled && spacingMs)
              await pause(spacingMs);
          }
          if (cancelledDuringWait())
            return snapshot();
          await assertGuard();
          if (cancelledDuringWait())
            return snapshot();
          if (targets.some((target) => target.status !== "ready")) {
            error = "Some conversations could not be fetched and counted. No conversation in this review can be deleted.";
            errorCode = "INCOMPLETE_REVIEW";
            setPhase("blocked");
          } else
            setPhase("review");
        } catch (err) {
          error = safeError(err);
          errorCode = err?.code || "PREPARATION_FAILED";
          firstConfirmed = false;
          finalConfirmed = false;
          for (const target of targets)
            target.approved = false;
          finishedAt = new Date().toISOString();
          setPhase(cancelled ? "cancelled" : "blocked");
        }
        return snapshot();
      }
      function approve(id, value = true) {
        requirePhase(["review"]);
        const target = targets.find((item) => item.id === id);
        if (!target)
          throw fault("UNKNOWN_TARGET", "This conversation is not in the frozen delete review.");
        target.approved = value === true;
        event({ type: "review", conversationId: target.id, records: target.count, approved: target.approved });
        return snapshot();
      }
      function setChangePolicy(value) {
        requirePhase(["review"]);
        if (!["stop", "skip"].includes(value))
          throw fault("INVALID_CHANGE_POLICY", "Choose stop or skip changed conversations.");
        changePolicy = value;
        event({ type: "policy", phase, outcome: value === "skip" ? "skip-changed" : "stop-on-change" });
        return snapshot();
      }
      function confirmFirst() {
        requirePhase(["review"]);
        if (targets.some((target) => target.count === null || target.status !== "ready"))
          throw fault("INCOMPLETE_REVIEW", "Every conversation must be fetched and counted before deletion.");
        if (targets.some((target) => target.needsReview && !target.approved))
          throw fault("REVIEW_REQUIRED", "Approve each conversation containing more than 10 records before continuing.");
        firstConfirmed = true;
        setPhase(mode === "backup" ? "awaiting-backup" : "final-review");
        return snapshot();
      }
      async function prepareBackup() {
        requirePhase(["awaiting-backup"]);
        if (mode !== "backup" || typeof deps.backup !== "function")
          throw fault("BACKUP_UNAVAILABLE", "The backup callback is unavailable.");
        setPhase("backing-up");
        try {
          await assertGuard();
          if (cancelledDuringWait())
            return snapshot();
          const records = targets.map((target) => clone(privateRecords.get(target.id)));
          if (records.length !== targets.length || records.some((record) => !record))
            throw fault("BACKUP_INCOMPLETE", "A selected conversation is missing from the backup.");
          const rows = targets.map((target) => ({ id: target.id, key: target.key, summary: { conversationId: target.id, chatName: target.title } }));
          const result = await deps.backup(records, rows);
          if (cancelledDuringWait())
            return snapshot();
          if (!result || result.downloadInitiated !== true)
            throw fault("BACKUP_NOT_DOWNLOADED", "The complete backup download was not initiated. Deletion is blocked.");
          if (result.failed > 0 || result.failures?.length || result.succeeded != null && result.succeeded !== targets.length || result.backup?.failures?.length || result.backup?.summary?.failed > 0 || result.backup?.summary?.succeeded != null && result.backup.summary.succeeded !== targets.length) {
            throw fault("BACKUP_INCOMPLETE", "The backup reported missing conversations. Deletion is blocked.");
          }
          await assertGuard();
          if (cancelledDuringWait())
            return snapshot();
          backup = {
            downloadInitiated: true,
            filename: typeof result.filename === "string" ? result.filename.slice(0, 300) : null,
            conversations: targets.length,
            savedAcknowledged: false
          };
          setPhase("final-review");
        } catch (err) {
          error = safeError(err);
          errorCode = err?.code || "BACKUP_FAILED";
          setPhase(cancelled ? "cancelled" : "blocked");
        }
        return snapshot();
      }
      function confirmFinal(confirmation = {}) {
        requirePhase(["final-review"]);
        if (!firstConfirmed)
          throw fault("FIRST_CONFIRMATION_REQUIRED", "The first confirmation is missing.");
        if (confirmation.phrase !== phrase())
          throw fault("PHRASE_MISMATCH", "Type exactly " + phrase() + " to confirm the frozen selection.");
        if (mode === "backup" && (!backup?.downloadInitiated || confirmation.backupSaved !== true)) {
          throw fault("BACKUP_ACK_REQUIRED", "Check the downloaded backup and confirm that it was saved before deleting.");
        }
        if (backup)
          backup.savedAcknowledged = true;
        finalConfirmed = true;
        setPhase("confirmed");
        return snapshot();
      }
      function stopped(shouldStop) {
        if (cancelled)
          return true;
        if (typeof shouldStop === "function" && shouldStop()) {
          cancelled = true;
          return true;
        }
        return false;
      }
      function addResult(target, result, onResult) {
        const safe = {
          conversationId: target.id,
          key: target.key,
          records: target.count,
          outcome: result.outcome,
          verified: result.verified === true,
          httpStatus: Number.isInteger(result.httpStatus) ? result.httpStatus : null,
          errorCode: result.errorCode || null,
          error: result.error ? safeError(result.error) : null,
          postSent: result.postSent === true ? true : result.postSent === false ? false : null,
          changedSkipped: result.changedSkipped === true,
          changeEvidence: target.changeEvidence || null
        };
        results.push(safe);
        target.status = safe.outcome;
        target.error = safe.error;
        target.errorCode = safe.errorCode;
        event({ type: "result", stage: "execute", ...safe });
        if (typeof onResult === "function") {
          try {
            onResult(freeze(clone(safe)));
          } catch {}
        }
      }
      async function execute(options = {}) {
        requirePhase(["confirmed"]);
        if (!firstConfirmed || !finalConfirmed)
          throw fault("TWO_CONFIRMATIONS_REQUIRED", "Two separate confirmations are required.");
        setPhase("executing");
        try {
          for (let index = 0;index < targets.length; index++) {
            if (stopped(options.shouldStop)) {
              setPhase("cancelled");
              break;
            }
            const target = targets[index];
            event({ type: "progress", stage: "execute", completed: index, total: targets.length, id: target.id });
            let posted = false;
            try {
              await assertGuard();
              if (stopped(options.shouldStop)) {
                setPhase("cancelled");
                break;
              }
              const raw = await deps.fetchConversation(target.id);
              if (stopped(options.shouldStop)) {
                setPhase("cancelled");
                break;
              }
              await assertGuard();
              if (stopped(options.shouldStop)) {
                setPhase("cancelled");
                break;
              }
              const record = recordFor(raw, target);
              if (await fingerprint(record) !== signatures.get(target.id)) {
                target.changeEvidence = describeChanges(privateRecords.get(target.id), record);
                event({
                  type: "content-diff",
                  stage: "execute",
                  conversationId: target.id,
                  errorCode: "CONTENT_CHANGED",
                  outcome: changePolicy === "skip" ? "skip-changed" : "stop-on-change",
                  ...target.changeEvidence
                });
                throw fault("CONTENT_CHANGED", "Conversation content changed after review. This conversation was not deleted. " + (changePolicy === "skip" ? "It was skipped; only unchanged reviewed conversations may continue." : "The batch stopped.") + " See changed fields and start a new review (with a new backup in backup mode).");
              }
              await assertGuard();
              if (stopped(options.shouldStop)) {
                setPhase("cancelled");
                break;
              }
              target.status = "deleting";
              posted = true;
              const response = await deps.deleteConversation(target.id, { accountGuard, shouldStop: () => stopped(options.shouldStop) });
              if (!response || !["accepted", "deleted"].includes(response.outcome) || response.conversationId !== target.id) {
                const uncertain = fault("DELETE_OUTCOME_UNKNOWN", "The delete result could not be verified. Check Copilot before trying again.");
                uncertain.outcome = "unknown";
                throw uncertain;
              }
              addResult(target, { ...response, postSent: true }, options.onResult);
            } catch (err) {
              if (err.code === "CANCELLED" && err.postSent === false) {
                cancelled = true;
                target.status = "ready";
                setPhase("cancelled");
                break;
              }
              error = safeError(err);
              errorCode = err?.code || (posted ? "DELETE_FAILED" : "PREDELETE_CHECK_FAILED");
              const outcome = posted ? err?.outcome === "failed" ? "failed" : "unknown" : "blocked";
              const changedSkipped = !posted && errorCode === "CONTENT_CHANGED" && changePolicy === "skip";
              addResult(target, {
                outcome,
                verified: false,
                httpStatus: err?.httpStatus,
                errorCode,
                error,
                postSent: posted ? null : false,
                changedSkipped
              }, options.onResult);
              if (!changedSkipped) {
                setPhase("stopped");
                break;
              }
              error = null;
              errorCode = null;
            }
            event({ type: "progress", stage: "execute", completed: index + 1, total: targets.length, id: target.id });
            if (stopped(options.shouldStop)) {
              setPhase("cancelled");
              break;
            }
            if (index < targets.length - 1 && spacingMs)
              await pause(spacingMs);
          }
          if (phase === "executing")
            setPhase("completed");
        } catch (err) {
          error = safeError(err);
          errorCode = err?.code || "DELETE_WORKFLOW_FAILED";
          setPhase(cancelled ? "cancelled" : "stopped");
        } finally {
          finishedAt = new Date().toISOString();
        }
        return snapshot();
      }
      function cancel() {
        if (["completed", "stopped", "cancelled"].includes(phase))
          return snapshot();
        cancelled = true;
        if (phase !== "executing") {
          setPhase("cancelled");
          finishedAt = new Date().toISOString();
        } else
          event({ type: "cancel-requested", phase, mode });
        return snapshot();
      }
      return Object.freeze({
        prepare,
        approve,
        setChangePolicy,
        confirmFirst,
        prepareBackup,
        confirmFinal,
        execute,
        cancel,
        snapshot,
        getRecord(id) {
          const record = privateRecords.get(id);
          return record ? freeze(clone(record)) : null;
        }
      });
    }
    return Object.freeze({ createSession, describeChanges });
  })();

  // src/quick-prune-core.js
  var QuickPruneCore = (() => {
    const fault = (code, message) => Object.assign(new Error(message), { code, outcome: "failed", postSent: false });
    const safeError = (e) => String(e?.message || e || "Unknown error").replace(/Bearer\s+\S+/gi, "[redacted]").replace(/\beyJ[\w-]+\.[\w-]+\.[\w-]+\b/g, "[redacted]").slice(0, 1000);
    function createSession(deps, settings = {}) {
      for (const name of ["getAccountGuard", "assertAccountGuard", "deleteConversation"]) {
        if (typeof deps?.[name] !== "function")
          throw new Error("Prune requires " + name + ".");
      }
      const spacingMs = Number.isFinite(settings.spacingMs) ? Math.max(0, Math.min(30000, settings.spacingMs)) : 600;
      const pause = deps.sleep || ((ms) => new Promise((resolve) => setTimeout(resolve, ms)));
      let phase = "idle", guard = null, targets = [], results = [], cancelled = false, accepted = false;
      let scope = "known-ids-only", coverage = "unknown", warnings = [], error = null, errorCode = null;
      let startedAt = null, acceptedAt = null, finishedAt = null;
      const emit = (data) => {
        try {
          deps.onEvent?.(freeze(clone(data)));
        } catch {}
      };
      const setPhase = (value) => {
        phase = value;
        emit({ type: "phase", phase, mode: "quick-prune" });
      };
      const requirePhase = (value) => {
        if (cancelled)
          throw fault("CANCELLED", "This prune was cancelled. Start again.");
        if (phase !== value)
          throw fault("INVALID_PHASE", "This action is not available during " + phase + ".");
      };
      const assertGuard = async () => {
        if (!guard || await deps.assertAccountGuard(guard) !== true)
          throw fault("ACCOUNT_CHANGED", "The active account changed. Start a new prune confirmation.");
      };
      function snapshot() {
        return freeze(clone({
          phase,
          mode: "quick-prune",
          scope,
          coverage,
          warnings,
          total: targets.length,
          totalRecords: null,
          recordsFetched: false,
          contentChecked: false,
          backup: null,
          confirmationCount: accepted ? 1 : 0,
          targets,
          results,
          cancelled,
          startedAt,
          acceptedAt,
          finishedAt,
          error,
          errorCode,
          canAccept: phase === "awaiting-accept" && !cancelled && targets.length > 0,
          accepted: results.filter((r) => ["accepted", "deleted"].includes(r.outcome)).length,
          verifiedDeleted: results.filter((r) => r.verified === true && ["accepted", "deleted"].includes(r.outcome)).length,
          failed: results.filter((r) => ["failed", "blocked"].includes(r.outcome)).length,
          unknown: results.filter((r) => r.outcome === "unknown").length,
          notAttempted: targets.length - results.length,
          requestsNotSent: targets.length - results.filter((r) => r.postSent !== false).length
        }));
      }
      async function prepare(rows, options = {}) {
        requirePhase("idle");
        if (!Array.isArray(rows) || !rows.length || rows.length > 1e4)
          throw fault("INVALID_TARGETS", "Prune needs between 1 and 10,000 live IDs.");
        const seen = new Set;
        targets = rows.flatMap((row) => {
          const id = cleanId(row?.id || row?.conversationId || row?.summary?.conversationId);
          if (!id || row?.record || String(row?.key || "").startsWith("archive:"))
            throw fault("INVALID_TARGET", "Only live conversation IDs may be pruned.");
          const key = canonicalId(id);
          if (seen.has(key))
            return [];
          seen.add(key);
          return [{ id, key: "live:" + id, title: String(row.summary?.chatName || row.title || id).slice(0, 2000), status: "pending" }];
        });
        scope = ["api-list", "api-and-known", "known-ids-only"].includes(options.scope) ? options.scope : "known-ids-only";
        coverage = options.coverage === "complete" && scope === "api-list" ? "complete" : "unknown";
        warnings = (Array.isArray(options.warnings) ? options.warnings : []).filter((v) => typeof v === "string").slice(0, 20);
        startedAt = new Date().toISOString();
        setPhase("preparing");
        try {
          guard = await deps.getAccountGuard();
          if (!cancelled)
            await assertGuard();
          setPhase(cancelled ? "cancelled" : "awaiting-accept");
        } catch (err) {
          error = safeError(err);
          errorCode = err.code || "PREPARATION_FAILED";
          setPhase(cancelled ? "cancelled" : "blocked");
        }
        if (["blocked", "cancelled"].includes(phase))
          finishedAt = new Date().toISOString();
        return snapshot();
      }
      function accept() {
        requirePhase("awaiting-accept");
        accepted = true;
        acceptedAt = new Date().toISOString();
        setPhase("confirmed");
        return snapshot();
      }
      async function execute(options = {}) {
        requirePhase("confirmed");
        if (!accepted)
          throw fault("ACCEPT_REQUIRED", "Accept this exact prune scope first.");
        setPhase("executing");
        const stopped = () => cancelled || options.shouldStop?.() === true;
        try {
          for (let index = 0;index < targets.length; index++) {
            if (stopped()) {
              cancelled = true;
              setPhase("cancelled");
              break;
            }
            const target = targets[index];
            emit({ type: "progress", completed: index, total: targets.length, conversationId: target.id });
            let dispatched = false, result;
            try {
              await assertGuard();
              if (stopped()) {
                cancelled = true;
                setPhase("cancelled");
                break;
              }
              target.status = "deleting";
              dispatched = true;
              const response = await deps.deleteConversation(target.id, { accountGuard: guard, shouldStop: stopped });
              if (!response || response.conversationId !== target.id || !["accepted", "deleted"].includes(response.outcome)) {
                throw Object.assign(new Error("Delete response is uncertain. No automatic retry will be sent."), { code: "DELETE_OUTCOME_UNKNOWN", outcome: "unknown", postSent: true });
              }
              result = {
                conversationId: target.id,
                key: target.key,
                outcome: response.outcome,
                verified: response.verified === true,
                httpStatus: response.httpStatus ?? null,
                postSent: true,
                errorCode: null,
                error: null
              };
            } catch (err) {
              if (err.code === "CANCELLED" && err.postSent === false) {
                cancelled = true;
                setPhase("cancelled");
                break;
              }
              error = safeError(err);
              errorCode = err.code || "PRUNE_FAILED";
              const postSent = typeof err.postSent === "boolean" ? err.postSent : dispatched ? null : false;
              result = {
                conversationId: target.id,
                key: target.key,
                outcome: postSent === false ? "blocked" : err.outcome === "failed" ? "failed" : "unknown",
                verified: false,
                httpStatus: err.httpStatus ?? null,
                postSent,
                errorCode,
                error
              };
            }
            results.push(result);
            target.status = result.outcome;
            emit({ type: "result", ...result });
            try {
              options.onResult?.(freeze(clone(result)));
            } catch {}
            emit({ type: "progress", completed: index + 1, total: targets.length, conversationId: target.id });
            if (!["accepted", "deleted"].includes(result.outcome)) {
              setPhase("stopped");
              break;
            }
            if (stopped()) {
              cancelled = true;
              setPhase("cancelled");
              break;
            }
            if (index < targets.length - 1 && spacingMs)
              await pause(spacingMs);
          }
          if (phase === "executing")
            setPhase("completed");
        } catch (err) {
          error = safeError(err);
          errorCode = err.code || "PRUNE_FAILED";
          setPhase(cancelled ? "cancelled" : "stopped");
        } finally {
          finishedAt = new Date().toISOString();
        }
        return snapshot();
      }
      function cancel() {
        cancelled = true;
        if (!["executing", "preparing", "completed", "stopped", "blocked"].includes(phase)) {
          setPhase("cancelled");
          finishedAt = new Date().toISOString();
        }
        return snapshot();
      }
      return Object.freeze({ prepare, accept, execute, cancel, snapshot });
    }
    return Object.freeze({ createSession, canonicalId });
  })();

  // src/selection.js
  function selectKnownRows(rows) {
    return rows.filter((row) => !row.record && !String(row.key || "").startsWith("archive:"));
  }

  // src/export-ui.js
  function installExportStyles(shadow, css) {
    const doc = shadow.ownerDocument;
    try {
      const Sheet = doc.defaultView?.CSSStyleSheet;
      if (typeof Sheet === "function" && "adoptedStyleSheets" in shadow) {
        const sheet = new Sheet;
        if (typeof sheet.replaceSync === "function") {
          sheet.replaceSync(css);
          shadow.adoptedStyleSheets = [...shadow.adoptedStyleSheets, sheet];
          return;
        }
      }
    } catch {}
    const style = doc.createElement("style");
    style.textContent = css;
    shadow.append(style);
  }
  function installExportUI(core) {
    const state = {
      mode: "live",
      imported: [],
      extra: new Map,
      selected: new Set,
      rowStatus: new Map,
      busy: false,
      stop: false,
      listEmpty: false,
      listComparison: null,
      listCoverage: "unknown",
      listWarnings: [],
      lastFailures: [],
      importSerial: 0,
      opened: false,
      preview: null,
      report: null,
      sourceArchives: [],
      reportOnlySources: new Set,
      activeRun: null,
      deleteSession: null,
      lastDeleteReport: null,
      deleteWorking: false,
      deleteError: "",
      deleteErrorCode: null,
      deleteGeneration: 0,
      reviewedViews: new Set,
      deletePreviewId: null,
      accountEpoch: 0
    };
    let shadow, panel, statusNode, tableBody, filterInput, selectAll, countNode;
    let progress, progressText, formatSelect, outputSelect, importInput, previewArea;
    let deleteArea, deleteModeSelect, discoveryArea;
    let renderQueued = false;
    function el(tag, attrs, text) {
      const node = document.createElement(tag);
      for (const [name, value] of Object.entries(attrs || {})) {
        if (name === "class")
          node.className = value;
        else if (name === "checked" || name === "disabled" || name === "hidden")
          node[name] = value;
        else
          node.setAttribute(name, String(value));
      }
      if (text !== undefined)
        node.textContent = String(text);
      return node;
    }
    function button(id, text, handler, cls) {
      const node = el("button", { id, type: "button", class: cls || "" }, text);
      node.addEventListener("click", () => {
        Promise.resolve().then(handler).catch((error) => status(friendlyError(error), true));
      });
      return node;
    }
    function status(text, error) {
      if (!statusNode)
        return;
      statusNode.textContent = text;
      statusNode.className = "status" + (error ? " error" : "");
      if (error)
        refreshBrowserSessionStatus();
    }
    const browserSessionMessages = {
      waiting: "Waiting for a chat connection or sign-in token. Reload this M365 tab, open a Copilot chat, then check session status.",
      ready: "Ready to check — choose Use browser session token.",
      expired: "Capture expired. Reload this M365 tab, open a Copilot chat, then choose Use browser session token.",
      unavailable: "Capture unavailable. Reload this M365 tab, open a Copilot chat, then check session status.",
      rejected: "Credential rejected. Reload this M365 tab and open a Copilot chat to capture a fresh session, then choose Use browser session token.",
      "account-unverified": "Account not verified in this frame. Complete sign-in in the intended Copilot tab, then check session status.",
      "account-mismatch": "Capture belongs to a different account. Reload the intended Copilot account and open a chat, then choose Use browser session token.",
      invalid: "Capture could not be validated. Reload this M365 tab and open a Copilot chat to capture a fresh session."
    };
    function refreshBrowserSessionStatus() {
      let session;
      try {
        session = typeof core.browserSessionStatus === "function" ? core.browserSessionStatus() : null;
      } catch {}
      const value = session && Object.hasOwn(browserSessionMessages, session.state) ? session.state : "unavailable";
      const node = shadow?.getElementById("browser-session-status");
      if (node) {
        node.textContent = browserSessionMessages[value];
        node.setAttribute("data-state", value);
      }
      return { state: value };
    }
    function authRecoveryMessage(error) {
      return ["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(error?.code) ? " Reload this M365 tab, open a Copilot chat to capture a fresh session, then choose Use browser session token. After the read-only check succeeds, start a NEW deletion review; nothing is resumed." : "";
    }
    function friendlyError(error) {
      return String(error && error.message || error || "Unknown error").replace(/Bearer\s+\S+/gi, "Bearer [redacted]").replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]").slice(0, 1000);
    }
    function safeIso(value) {
      if (value === null || value === undefined || value === "")
        return "";
      const numeric = Number(value);
      const date = new Date(Number.isFinite(numeric) ? numeric > 0 && numeric < 100000000000 ? numeric * 1000 : numeric : value);
      return Number.isFinite(date.getTime()) ? date.toISOString() : "";
    }
    function prettyDate(value) {
      const iso = safeIso(value);
      return iso ? new Date(iso).toLocaleString() : "—";
    }
    function allRows() {
      if (state.mode === "archive")
        return state.imported;
      const summaries = new Map(state.extra);
      for (const chat of core.getSummaries()) {
        if (chat && chat.conversationId)
          summaries.set(String(chat.conversationId), chat);
      }
      return Array.from(summaries.values()).map((chat) => ({
        key: "live:" + chat.conversationId,
        id: String(chat.conversationId),
        summary: chat,
        source: chat.source || "Copilot"
      })).sort((a, b) => (Date.parse(safeIso(b.summary.updateTimeUtc)) || 0) - (Date.parse(safeIso(a.summary.updateTimeUtc)) || 0));
    }
    function visibleRows() {
      const query = String(filterInput && filterInput.value || "").trim().toLocaleLowerCase();
      return allRows().filter((row) => !query || String(row.summary.chatName || "").toLocaleLowerCase().includes(query) || row.id.toLocaleLowerCase().includes(query) || row.record && row.record.conversation.messages.some((message) => String(message.text || "").toLocaleLowerCase().includes(query)));
    }
    function refreshSoon() {
      if (renderQueued)
        return;
      renderQueued = true;
      setTimeout(() => {
        renderQueued = false;
        if (shadow)
          renderRows();
      }, 100);
    }
    function renderRows() {
      if (!tableBody)
        return;
      const visible = visibleRows();
      tableBody.replaceChildren();
      for (const row of visible) {
        const tr = el("tr", { "data-key": row.key });
        const selectedCell = el("td");
        const checkbox = el("input", { type: "checkbox", "data-key": row.key, "aria-label": "Select " + (row.summary.chatName || row.id) });
        checkbox.checked = state.selected.has(row.key);
        checkbox.disabled = state.busy;
        checkbox.addEventListener("change", () => {
          if (checkbox.checked)
            state.selected.add(row.key);
          else
            state.selected.delete(row.key);
          updateCount();
        });
        selectedCell.append(checkbox);
        const nameCell = el("td", { class: "name-cell" });
        const name = button("", row.summary.chatName || "(Title unavailable)", () => showPreview(row), "name-button");
        name.removeAttribute("id");
        name.setAttribute("data-preview", row.key);
        nameCell.append(name, el("small", { class: "record-id" }, row.id));
        const count = row.record ? row.record.conversation.messages.length : cachedCount(row.id);
        const sourceCell = el("td", { class: "source-cell" }, row.source);
        const updated = el("td", { class: "date-cell" }, prettyDate(row.summary.updateTimeUtc));
        const messages = el("td", { class: "number-cell" }, count === null ? "—" : count);
        const result = state.rowStatus.get(row.key);
        const resultCell = el("td", { class: result && result.error ? "row-error" : "" }, result ? result.text : "Ready");
        if (result && result.detail)
          resultCell.title = result.detail;
        const deleteCell = el("td", { class: "delete-cell" });
        if (state.mode === "live") {
          const remove = button("", "Delete…", () => beginDelete([row], deleteModeSelect.value), "danger-link");
          remove.removeAttribute("id");
          remove.setAttribute("data-delete", row.key);
          remove.disabled = state.busy;
          deleteCell.append(remove);
        }
        tr.append(selectedCell, nameCell, sourceCell, updated, messages, resultCell, deleteCell);
        tableBody.append(tr);
      }
      if (!visible.length) {
        const cell = el("td", { colspan: 7, class: "empty" }, state.mode === "archive" ? "Open a backup JSON file to restore its contents in this viewer." : "No IDs discovered yet. Load history, or open a saved conversation in Copilot and scan the page.");
        const tr = el("tr");
        tr.append(cell);
        tableBody.append(tr);
      }
      shadow.getElementById("live-tab").setAttribute("aria-selected", String(state.mode === "live"));
      shadow.getElementById("archive-tab").setAttribute("aria-selected", String(state.mode === "archive"));
      updateCount();
    }
    function cachedCount(id) {
      const raw = core.getCachedConversation(id);
      if (!raw)
        return null;
      try {
        return ArchiveCore.normalizeConversation(raw, { conversationId: id }).messages.length;
      } catch {
        return null;
      }
    }
    function updateCount() {
      const all = allRows();
      const visible = visibleRows();
      const selectedVisible = visible.filter((row) => state.selected.has(row.key)).length;
      const selectedTotal = all.filter((row) => state.selected.has(row.key)).length;
      countNode.textContent = selectedTotal + " selected · " + visible.length + " visible · " + all.length + " known";
      selectAll.checked = visible.length > 0 && selectedVisible === visible.length;
      selectAll.indeterminate = selectedVisible > 0 && selectedVisible < visible.length;
      selectAll.disabled = state.busy || !visible.length;
      const deleteSelected = shadow.getElementById("delete-selected");
      const pruneAll = shadow.getElementById("prune-all");
      const exportAll = shadow.getElementById("export-all-review");
      if (deleteSelected)
        deleteSelected.disabled = state.busy || state.mode !== "live" || !selectedTotal;
      if (pruneAll)
        pruneAll.disabled = state.busy || state.mode !== "live";
      if (exportAll)
        exportAll.disabled = state.busy || state.mode !== "live";
      if (deleteModeSelect)
        deleteModeSelect.disabled = state.busy || state.mode !== "live";
      renderDiscovery();
    }
    function setBusy(value) {
      state.busy = value;
      for (const id of ["load-history", "check-auth", "import-browser-session", "refresh-browser-session", "list-profile", "compare-profiles", "test-no-thread", "inspect-list-result", "scan-page", "add-current", "export-selected", "export-visible", "export-all-review", "retry-failed", "import-button", "live-tab", "archive-tab", "delete-selected", "prune-all"]) {
        const node = shadow.getElementById(id);
        if (node)
          node.disabled = value;
      }
      shadow.getElementById("stop-export").disabled = !value;
      formatSelect.disabled = value;
      outputSelect.disabled = value;
      importInput.disabled = value;
      shadow.getElementById("retry-failed").hidden = !state.lastFailures.length;
      filterInput.disabled = value;
      shadow.getElementById("max-chats").disabled = value;
      for (const node of shadow.querySelectorAll("#chat-rows input[type=checkbox], #chat-rows button"))
        node.disabled = value;
      updateCount();
      if (!value)
        refreshBrowserSessionStatus();
    }
    function setMode(mode) {
      state.mode = mode;
      filterInput.value = "";
      renderRows();
    }
    function audit(event) {
      if (typeof core.addLog === "function")
        core.addLog({ kind: "event", runId: state.activeRun?.id, ...event });
    }
    function newRun(scope) {
      return {
        id: "run-" + crypto.randomUUID(),
        startedAt: new Date().toISOString(),
        scope,
        listCoverage: state.listCoverage,
        listWarnings: [...state.listWarnings]
      };
    }
    function addCurrent() {
      core.discoverDOM();
      const id = core.getCurrentId();
      if (!id) {
        status("No conversation ID in this URL. Open an existing chat in Copilot, then try again.", true);
        renderRows();
        return;
      }
      if (!core.getSummaries().some((chat) => String(chat.conversationId) === String(id))) {
        state.extra.set(String(id), { conversationId: String(id), chatName: "Current conversation", source: "current URL" });
      }
      state.selected.add("live:" + id);
      setMode("live");
      status("Added the current conversation ID. Its complete response will be requested when exporting.");
    }
    async function loadHistory() {
      if (state.busy)
        return;
      state.stop = false;
      setBusy(true);
      setMode("live");
      const requested = Number(shadow.getElementById("max-chats").value);
      const max = Math.min(1e4, Math.max(1, Number.isFinite(requested) ? Math.floor(requested) : 500));
      shadow.getElementById("max-chats").value = String(max);
      status("Loading conversation IDs…");
      try {
        core.discoverDOM();
        const result = await core.fetchChats(max, { shouldStop: () => state.stop });
        state.listEmpty = result.chats.length === 0;
        state.listCoverage = result.coverage || "unknown";
        state.listWarnings = Array.isArray(result.warnings) ? result.warnings : [];
        renderRows();
        const total = allRows().length;
        status("API returned " + result.chats.length + " unique IDs; " + total + " known IDs including page/cache. " + (result.pages || 1) + " list response(s). " + (state.listCoverage === "complete" ? "The API's reported pagination ended." : "Account-wide history completeness is unverified.") + (state.listWarnings.length ? " " + state.listWarnings.join(" ") : ""));
      } catch (error) {
        state.listCoverage = "unknown";
        renderRows();
        status("Could not load history: " + friendlyError(error) + (authRecoveryMessage(error) || " Open an old conversation in Copilot, then click Scan page / Load history again."), true);
      } finally {
        setBusy(false);
      }
    }
    function selectKnownIds() {
      if (state.busy || state.mode !== "live")
        return;
      const rows = selectKnownRows(allRows());
      state.selected.clear();
      for (const row of rows)
        state.selected.add(row.key);
      filterInput.value = "";
      renderRows();
      audit({ operation: "KnownScope", event: "selected-known-ids", outcome: "selection-only", requestedCount: rows.length, coverage: "unknown" });
      status("Selected exactly " + rows.length + " currently known IDs, not the entire account. No network request or deletion was made. Review the selection, then use Export selected or Review selected for deletion. Newly discovered IDs will not be auto-selected.");
    }
    async function exportKnownIds() {
      if (state.busy || state.mode !== "live")
        return;
      const rows = allRows();
      if (!rows.length) {
        status("No known IDs to export. Open Copilot history and Scan page first.", true);
        return;
      }
      state.listCoverage = "unknown";
      const note = "Known-ID export only: no fresh GetChats enumeration. Account-wide history completeness is unverified.";
      if (!state.listWarnings.includes(note))
        state.listWarnings.push(note);
      await exportRows(rows, { scope: "known-ids-only", format: "backup", output: "zip" });
    }
    async function compareProfiles(profiles) {
      if (state.busy || state.mode !== "live")
        return;
      state.stop = false;
      state.listComparison = null;
      setBusy(true);
      const epoch = state.accountEpoch;
      status(Array.isArray(profiles) ? "Testing omission of threadType (read only, experimental). This does not establish all-account coverage or change the selected profile." : "Comparing two existing list profiles (read only, up to 20 IDs per profile). No profile is auto-selected; no deletion is possible in this operation.");
      try {
        const report = await core.compareListProfiles({ shouldStop: () => state.stop, ...Array.isArray(profiles) ? { profiles } : {} });
        if (epoch !== state.accountEpoch)
          throw new Error("Account changed; comparison results discarded.");
        state.listComparison = report;
        state.listCoverage = "unknown";
        state.listWarnings = ["Profile comparison is diagnostic, not an exhaustive account listing. Load history with a chosen profile before a new prune review."];
        status("Read-only comparison finished. " + report.results.map((row) => row.profile + ": " + (row.idCount === null ? row.errorCode : row.idCount + " IDs")).join("; ") + ". Your selected profile was preserved. Use a profile explicitly, then Load history; or back up known IDs separately.");
      } catch (error) {
        status("Read-only comparison stopped: " + friendlyError(error), true);
      } finally {
        setBusy(false);
        renderRows();
      }
    }
    function showLocalListResult() {
      if (state.busy)
        return;
      const results = core.getLocalListResults();
      previewArea.hidden = false;
      state.preview = null;
      shadow.getElementById("preview-title").textContent = "List result - local only";
      shadow.getElementById("preview-note").textContent = "These server result strings are not exported in logs or backups. They can contain private information: redact before sharing. This view sends no request and cannot delete anything.";
      shadow.getElementById("preview-content").textContent = results.length ? jsonText(results) : "No list response captured in this tab/account. Run a read-only list check first.";
      previewArea.scrollIntoView({ block: "nearest" });
    }
    function renderDiscovery() {
      if (!discoveryArea)
        return;
      discoveryArea.hidden = state.mode !== "live" || !state.listEmpty && !state.listComparison;
      if (discoveryArea.hidden)
        return;
      const total = allRows().length;
      discoveryArea.replaceChildren(el("strong", {}, "History discovery / known-ID recovery"), el("p", {}, "Known IDs: " + total + ". These are not a verified complete account history. An empty GetChats result does not invalidate a chat that GetConversation can read. Prune all collects API IDs and known IDs, then asks for one Accept; its scope is shown before deletion."));
      const actions = el("div", { class: "row" });
      actions.append(button("export-known", "Back up " + total + " known IDs (no list API)", exportKnownIds, "primary"), button("select-known", "Select " + total + " known IDs only", selectKnownIds), button("review-known", "Prune " + total + " known IDs", () => {
        if (!state.busy && state.mode === "live")
          beginQuickPrune({ knownOnly: true });
      }, "danger-link"));
      for (const btn of actions.querySelectorAll("button"))
        btn.disabled = state.busy || !total;
      discoveryArea.append(actions, el("p", { class: "muted" }, "Selection does not delete anything. Review selected for deletion reads each chat afresh, requires individual approval above 10 records and two confirmations. Local restore cannot undo server deletion."));
      if (state.listComparison) {
        const table = el("table", { id: "profile-comparison" }), head = el("tr");
        for (const name of ["Profile", "HTTP", "IDs", "Result status", "Outcome", "Action"])
          head.append(el("th", {}, name));
        table.append(head);
        for (const row of state.listComparison.results) {
          const tr = el("tr");
          for (const value of [row.profile, row.httpStatus ?? "-", row.idCount ?? "Unknown", row.resultStatus || "absent", row.errorCode || row.outcome])
            tr.append(el("td", {}, value));
          const action = el("td");
          const use = button("use-profile-" + row.profile, "Use this profile", () => {
            if (state.busy)
              return;
            core.setListProfile(row.profile);
            shadow.getElementById("list-profile").value = row.profile;
            state.listCoverage = "unknown";
            state.listWarnings = [];
            status("Saved profile " + row.profile + ". Click Load history. This only changes a read preference; no deletion or review was resumed.");
          });
          use.disabled = state.busy;
          action.append(use);
          tr.append(action);
          table.append(tr);
        }
        discoveryArea.append(table);
      }
    }
    async function checkAuthentication() {
      if (state.busy)
        return;
      setBusy(true);
      state.stop = false;
      const epoch = state.accountEpoch;
      status("Checking sign-in with read-only requests. This does not renew tokens or delete conversations.");
      try {
        const result = await core.fetchChats(1, { shouldStop: () => state.stop });
        if (epoch !== state.accountEpoch)
          throw new Error("The active account changed. Check sign-in again.");
        state.listCoverage = result.coverage || "unknown";
        state.listWarnings = [...result.warnings || []];
        state.listEmpty = result.chats.length === 0;
        const listId = result.chats[0]?.conversationId;
        const id = listId || core.getCurrentId() || core.getSummaries()[0]?.conversationId;
        if (id)
          await core.fetchConversation(id, { shouldStop: () => state.stop });
        if (epoch !== state.accountEpoch)
          throw new Error("The active account changed. Check sign-in again.");
        status(listId ? "Sign-in check passed: GetChats and GetConversation succeeded. Start a NEW deletion review; nothing was deleted or resumed." : id ? "GetConversation succeeded for a previously known ID, but GetChats returned zero IDs. Authentication for that chat works; history discovery is unresolved. Prune all can confirm a known-ID-only scope, not a complete account list. Nothing was deleted." : "GetChats returned HTTP 200 and an empty list for this request scope. No known ID was available to test GetConversation. Account history is NOT confirmed empty. Download logs; nothing was deleted.", !listId);
      } catch (error) {
        status("Sign-in check failed: " + friendlyError(error) + (authRecoveryMessage(error) || " Complete any sign-in prompt in the intended Copilot account, then check again."), true);
      } finally {
        setBusy(false);
        renderRows();
      }
    }
    async function importBrowserSession() {
      if (state.busy)
        return;
      try {
        const candidate = core.importBrowserSession();
        status(candidate.expiresAt ? "Browser session token is ready. Checking sign-in…" : "Encrypted session credential imported into tab memory. Verifying with read-only Copilot requests…");
        refreshBrowserSessionStatus();
        await checkAuthentication();
      } catch (error) {
        status("Browser session could not be used: " + friendlyError(error), true);
      } finally {
        refreshBrowserSessionStatus();
      }
    }
    function authRecoveryHelp(box) {
      box.append(el("p", { class: "notice" }, "Authentication is required. Close this review, reload the M365 tab, and open a Copilot chat to capture a fresh session. Complete any sign-in prompt, reopen M365 history tools, then choose Use browser session token. After the read-only check succeeds, start a NEW deletion review and use its required confirmation. Nothing is imported or deleted automatically."));
      box.append(button("delete-auth-check", "Close review and check sign-in (read only)", async () => {
        if (state.deleteWorking)
          return;
        closeDeleteReview();
        await checkAuthentication();
      }));
    }
    function scanPage() {
      core.discoverDOM();
      const id = core.getCurrentId();
      if (id && !core.getSummaries().some((chat) => String(chat.conversationId) === String(id))) {
        state.extra.set(String(id), { conversationId: String(id), chatName: "Current conversation", source: "current URL" });
      }
      setMode("live");
      status("Found " + allRows().length + " known IDs. Captured and visible IDs may represent only part of your history.");
    }
    function richMarkdown(record) {
      return toMarkdown(documentFromLegacy(record), { includeThinking: true, includeMetadata: true });
    }
    async function resolveRecord(row, refresh) {
      if (row.record)
        return { record: row.record, fallback: false };
      const cached = core.getCachedConversation(row.id);
      if (!refresh && cached) {
        return { record: ArchiveCore.createRecord(cached, row.summary, { source: "observed", messageCoverage: "unknown" }), fallback: false };
      }
      try {
        const raw = await core.fetchConversation(row.id);
        return { record: ArchiveCore.createRecord(raw, row.summary, {
          source: "api",
          messageCoverage: "unknown",
          warnings: ["The API response is preserved; server-side history retention and attachment bytes are not verified."]
        }), fallback: false };
      } catch (error) {
        if (!cached)
          throw error;
        return { record: ArchiveCore.createRecord(cached, row.summary, {
          source: "observed",
          messageCoverage: "unknown",
          warnings: ["A fresh fetch failed; this is the last observed snapshot and may be outdated. " + friendlyError(error)]
        }), fallback: true };
      }
    }
    async function showPreview(row) {
      const result = await resolveRecord(row, false);
      state.preview = result.record;
      previewArea.hidden = false;
      shadow.getElementById("preview-title").textContent = row.summary.chatName || row.id;
      shadow.getElementById("preview-content").textContent = ArchiveCore.toMarkdown(result.record);
      shadow.getElementById("preview-note").textContent = "Text-only preview. Imported HTML and Markdown are never executed.";
    }
    function download(blob, name) {
      const url = URL.createObjectURL(blob);
      const link = el("a", { href: url, download: name });
      link.style.display = "none";
      (document.body || document.documentElement).append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    }
    const jsonText = (data) => JSON.stringify(data, null, 2);
    function downloadJSON(data, name) {
      download(new Blob([jsonText(data)], { type: "application/json;charset=utf-8" }), name);
    }
    function recordFilename(record, index) {
      const conversation = record.conversation;
      const title = ArchiveCore.sanitizeFilename(conversation.chatName || "conversation").slice(0, 90);
      const id = ArchiveCore.sanitizeFilename(conversation.conversationId).slice(0, 48) || "no-id";
      return String(index + 1).padStart(5, "0") + "-" + title + "-" + id;
    }
    const stamp = () => new Date().toISOString().replace(/[:.]/g, "-");
    function zipBlob(files) {
      if (files.length > 65535)
        throw new Error("ZIP entry limit exceeded. Export fewer conversations.");
      const encoder = new TextEncoder;
      const crcTable = new Uint32Array(256);
      for (let i = 0;i < 256; i++) {
        let c = i;
        for (let j = 0;j < 8; j++)
          c = c & 1 ? 3988292384 ^ c >>> 1 : c >>> 1;
        crcTable[i] = c >>> 0;
      }
      const crc32 = (data) => {
        let c = 4294967295;
        for (const byte of data)
          c = crcTable[(c ^ byte) & 255] ^ c >>> 8;
        return (c ^ 4294967295) >>> 0;
      };
      const local = [], central = [];
      let offset = 0, centralLength = 0;
      const now = new Date;
      const year = Math.min(2107, Math.max(1980, now.getFullYear()));
      const dosDate = year - 1980 << 9 | now.getMonth() + 1 << 5 | now.getDate();
      const dosTime = now.getHours() << 11 | now.getMinutes() << 5 | Math.floor(now.getSeconds() / 2);
      for (const file of files) {
        const name = encoder.encode(file.name);
        const data = typeof file.content === "string" ? encoder.encode(file.content) : file.content;
        if (name.length > 65535 || data.length > 4294967295 || offset + 30 + name.length + data.length > 4294967295) {
          throw new Error("ZIP64 is not supported. Use smaller export batches.");
        }
        const crc = crc32(data);
        const header = new Uint8Array(30);
        const h = new DataView(header.buffer);
        h.setUint32(0, 67324752, true);
        h.setUint16(4, 20, true);
        h.setUint16(6, 2048, true);
        h.setUint16(8, 0, true);
        h.setUint16(10, dosTime, true);
        h.setUint16(12, dosDate, true);
        h.setUint32(14, crc, true);
        h.setUint32(18, data.length, true);
        h.setUint32(22, data.length, true);
        h.setUint16(26, name.length, true);
        const entry = new Uint8Array(46);
        const c = new DataView(entry.buffer);
        c.setUint32(0, 33639248, true);
        c.setUint16(4, 20, true);
        c.setUint16(6, 20, true);
        c.setUint16(8, 2048, true);
        c.setUint16(10, 0, true);
        c.setUint16(12, dosTime, true);
        c.setUint16(14, dosDate, true);
        c.setUint32(16, crc, true);
        c.setUint32(20, data.length, true);
        c.setUint32(24, data.length, true);
        c.setUint16(28, name.length, true);
        c.setUint32(42, offset, true);
        local.push(header, name, data);
        central.push(entry, name);
        offset += header.length + name.length + data.length;
        centralLength += entry.length + name.length;
      }
      if (offset + centralLength > 4294967295)
        throw new Error("ZIP is too large. Use smaller export batches.");
      const end = new Uint8Array(22);
      const e = new DataView(end.buffer);
      e.setUint32(0, 101010256, true);
      e.setUint16(8, files.length, true);
      e.setUint16(10, files.length, true);
      e.setUint32(12, centralLength, true);
      e.setUint32(16, offset, true);
      return new Blob([...local, ...central, end], { type: "application/zip" });
    }
    async function writeExport(records, rows, failures, format, output, options = {}) {
      const sourceIndices = new Set(rows.map((row) => row.sourceArchiveIndex).filter(Number.isInteger));
      if (state.mode === "archive" && rows.length === state.imported.length) {
        for (const index of state.reportOnlySources)
          sourceIndices.add(index);
      }
      const sourceArchives = state.mode === "archive" ? [...sourceIndices].map((index) => state.sourceArchives[index]).filter(Boolean) : [];
      const backup = await ArchiveCore.makeBackup(records, {
        requestedIds: rows.map((row) => row.id),
        failures,
        exporterVersion: EXPORTER_VERSION,
        listComplete: state.mode === "live" ? state.listCoverage === "complete" ? true : null : null,
        sourceArchives,
        source: state.mode === "archive" ? "import" : "api"
      });
      state.report = backup;
      const base = "m365-copilot-" + stamp();
      if (format === "backup" && output === "combined") {
        const filename = base + ".backup.json";
        downloadJSON(backup, filename);
        return { downloadInitiated: true, filename, backup };
      }
      if (output === "zip") {
        const files = [{ name: "backup.json", content: jsonText(backup) }];
        const entries = [];
        for (let i = 0;i < records.length; i++) {
          const record = records[i], name = recordFilename(record, i);
          const allMarkdown = ArchiveCore.toMarkdown(record), readableMarkdown = richMarkdown(record);
          files.push({ name: "raw/" + name + ".json", content: jsonText(record.raw) });
          files.push({ name: "markdown-all/" + name + ".md", content: allMarkdown });
          files.push({ name: "markdown-readable/" + name + ".md", content: readableMarkdown });
          entries.push({ record, basename: name, readableMarkdown, allMarkdown });
          if (format === "chatgpt")
            files.push({ name: "chatgpt/" + name + ".json", content: jsonText(ArchiveCore.toChatGPT(record)) });
        }
        if (format === "backup")
          files.push({ name: "conversations.json", content: jsonText(records.map((record) => ArchiveCore.toChatGPT(record))) });
        const run = {
          ...options.run || state.activeRun || newRun("selected"),
          finishedAt: new Date().toISOString(),
          requestedIds: rows.map((row) => row.id),
          listCoverage: state.mode === "archive" ? "unknown" : state.listCoverage,
          listWarnings: state.mode === "archive" ? ["This report describes an imported archive; original network logs remain in its source ZIP."] : [...state.listWarnings]
        };
        audit({
          operation: "Export",
          phase: "package",
          outcome: "prepared",
          requestedCount: rows.length,
          successCount: records.length,
          failureCount: failures.length,
          recordCount: records.reduce((n, record) => n + record.conversation.messages.length, 0)
        });
        const reportFiles = ReportCore.createFiles({ backup, entries, logs: core.getLogSnapshot(), run });
        files.push(...reportFiles.files);
        files.push({ name: "README.txt", content: "ISC4 Chat Exporter " + EXPORTER_VERSION + `

` + `Extract the complete ZIP, then open report.html. The review links to readable HTML, both Markdown views, raw JSON and logs.
` + `backup.json is the authoritative archive. It includes raw API payloads, export failures and completeness metadata.
` + `Open backup.json using Import / restore locally in the exporter to read, search and re-export the archive. A standalone viewer is not included in this package.
` + `Markdown and ChatGPT JSON are derivative formats; they are not native history restore files.
` + `Attachment metadata and links do not contain attachment bytes. Download original files separately.
` + `The list may be incomplete because of limits, permissions, retention or API changes.
` + `This export operation does not delete conversations. Delete selected requires review and two confirmations. Prune all deletes after one Accept, without content review or backup.
` + `logs/ contains sanitized request metadata from this tab session, not request headers, tokens, cookies or message bodies.
` + `A successful download initiation cannot prove the file was saved to disk. Verify the downloaded ZIP before approving deletion.
` + `SHA-256 detects accidental modification; it does not encrypt the archive or prove authenticity.
` });
        const blob = zipBlob(files), filename = base + ".review.zip";
        download(blob, filename);
        return { downloadInitiated: true, filename, backup, summary: reportFiles.summary };
      }
      if (format === "json")
        downloadJSON(records.map((record) => record.raw), base + ".raw.json");
      else if (format === "chatgpt")
        downloadJSON(records.map((record) => ArchiveCore.toChatGPT(record)), "conversations.json");
      else {
        const text = records.map((record) => format === "markdown-rich" ? richMarkdown(record) : ArchiveCore.toMarkdown(record)).join(`

---

`);
        download(new Blob([text], { type: "text/markdown;charset=utf-8" }), base + ".md");
      }
      downloadJSON(backup, base + ".backup.json");
      return { downloadInitiated: true, filename: base + ".backup.json", backup };
    }
    async function exportRows(rows, options = {}) {
      if (state.busy && !options.alreadyBusy)
        return;
      if (!rows.length && !(state.mode === "archive" && !state.imported.length && state.reportOnlySources.size)) {
        status("Select at least one conversation first.", true);
        return;
      }
      state.stop = false;
      state.lastFailures = [];
      setBusy(true);
      state.activeRun = options.run || newRun(options.scope || "selected");
      audit({ operation: "Export", phase: "start", outcome: "started", requestedCount: rows.length });
      progress.max = rows.length;
      progress.value = 0;
      const records = [], failures = [];
      let fallbackCount = 0;
      const format = options.format || (rows.length ? formatSelect.value : "backup"), output = options.output || outputSelect.value;
      try {
        for (let i = 0;i < rows.length; i++) {
          const row = rows[i];
          if (state.stop) {
            failures.push({ conversationId: row.id, error: "Not attempted: stopped by user." });
            state.lastFailures.push(row.key);
            state.rowStatus.set(row.key, { text: "Not attempted", error: true });
            continue;
          }
          status("Exporting " + (i + 1) + "/" + rows.length + ": " + (row.summary.chatName || row.id));
          progressText.textContent = i + "/" + rows.length;
          state.rowStatus.set(row.key, { text: "Fetching…" });
          refreshSoon();
          try {
            const result = await resolveRecord(row, true);
            records.push(result.record);
            if (result.fallback) {
              fallbackCount++;
              audit({ operation: "Export", phase: "collect", conversationId: row.id, outcome: "cached-fallback", recordCount: result.record.conversation.messages.length });
              state.rowStatus.set(row.key, { text: "Cached snapshot", detail: "Fresh fetch failed. Check completeness warnings in backup.json." });
            } else
              state.rowStatus.set(row.key, { text: "Collected" });
          } catch (error) {
            const message = friendlyError(error);
            failures.push({ conversationId: row.id, error: message });
            state.lastFailures.push(row.key);
            state.rowStatus.set(row.key, { text: "Failed", detail: message, error: true });
          }
          progress.value = i + 1;
          progressText.textContent = i + 1 + "/" + rows.length;
          refreshSoon();
          if (state.mode === "live" && i < rows.length - 1 && !state.stop)
            await new Promise((resolve) => setTimeout(resolve, 600));
        }
        status("Preparing download and integrity manifest…");
        audit({
          operation: "Export",
          phase: "finish",
          outcome: failures.length || fallbackCount ? "partial" : "collected",
          requestedCount: rows.length,
          successCount: records.length,
          failureCount: failures.length,
          fallbackCount
        });
        await writeExport(records, rows, failures, format, output, { run: state.activeRun });
        progress.value = rows.length;
        progressText.textContent = rows.length + "/" + rows.length;
        for (const row of rows) {
          if (state.rowStatus.get(row.key)?.text === "Collected")
            state.rowStatus.set(row.key, { text: "In download" });
        }
        status("Download prepared: " + records.length + "/" + rows.length + " conversations; " + failures.length + " failed or not attempted; " + fallbackCount + " cached fallback(s). " + (output === "zip" ? "Extract the ZIP and open report.html to review results, logs and linked conversations. " : "Check the saved backup and completeness warnings. Choose Review ZIP for HTML + logs. ") + (state.mode === "archive" && state.sourceArchives.length ? "Original source manifests and their failures are retained. " : "") + "Account history and attachment bytes are not guaranteed complete.", failures.length > 0 || fallbackCount > 0);
      } catch (error) {
        audit({ operation: "Export", phase: "finish", outcome: "failed", errorCode: "EXPORT_FAILED" });
        status("Could not finish the download: " + friendlyError(error) + " Captured data remains available in this tab.", true);
      } finally {
        state.activeRun = null;
        setBusy(false);
        renderRows();
      }
    }
    async function exportAllReview() {
      if (state.busy || state.mode !== "live")
        return;
      state.stop = false;
      setBusy(true);
      const run = newRun("all-discovered");
      state.activeRun = run;
      status("Collecting all IDs the current API can return, then preparing the review package…");
      try {
        const list = await core.fetchChats(1e4);
        state.listCoverage = list.coverage || "unknown";
        state.listWarnings = [...list.warnings || []];
        core.discoverDOM();
        const rows = allRows();
        if (state.stop) {
          status("Stopped before exporting. No conversation was deleted.");
          return;
        }
        if (!rows.length) {
          status("The current scan returned no conversations. Session logs are available from Download logs.");
          return;
        }
        await exportRows(rows, { alreadyBusy: true, run, scope: "all-discovered", format: "backup", output: "zip" });
      } catch (error) {
        state.listCoverage = "unknown";
        state.listWarnings = ["History scan failed: " + friendlyError(error)];
        status(state.listWarnings[0] + " Use Export selected for known IDs or Download logs for the failed scan.", true);
      } finally {
        state.activeRun = null;
        setBusy(false);
        renderRows();
      }
    }
    function downloadLogs() {
      downloadJSON({
        exporterVersion: EXPORTER_VERSION,
        capturedAt: new Date().toISOString(),
        listCoverage: state.listCoverage,
        listWarnings: state.listWarnings,
        diagnostics: core.diagnostics(),
        ...core.getLogSnapshot()
      }, "m365-copilot-" + stamp() + ".fetch-log.json");
    }
    async function importFiles() {
      const files = Array.from(importInput.files || []);
      if (!files.length || state.busy)
        return;
      state.stop = false;
      setBusy(true);
      const added = [], warnings = [];
      let validFiles = 0, duplicates = 0;
      try {
        for (const file of files) {
          if (state.stop) {
            warnings.push("Import stopped by user.");
            break;
          }
          status("Validating " + file.name + "…");
          try {
            if (file.size > 100 * 1024 * 1024)
              throw new Error("File exceeds 100 MiB. Split the archive into smaller batches.");
            const parsed = await ArchiveCore.parseImport(await file.text());
            validFiles++;
            if (Array.isArray(parsed.warnings))
              warnings.push(...parsed.warnings);
            let sourceArchiveIndex = -1;
            if (parsed.sourceArchive) {
              const manifestKey = ArchiveCore.stableStringify(parsed.sourceArchive);
              sourceArchiveIndex = state.sourceArchives.findIndex((manifest) => ArchiveCore.stableStringify(manifest) === manifestKey);
              if (sourceArchiveIndex < 0) {
                sourceArchiveIndex = state.sourceArchives.length;
                state.sourceArchives.push(parsed.sourceArchive);
              }
              if (!parsed.records.length)
                state.reportOnlySources.add(sourceArchiveIndex);
            }
            for (const record of parsed.records) {
              const signature = ArchiveCore.stableStringify(record);
              if ([...state.imported, ...added].some((row) => row.id === record.conversation.conversationId && row.signature === signature && row.sourceArchiveIndex === sourceArchiveIndex)) {
                duplicates++;
                continue;
              }
              const conversation = record.conversation;
              added.push({
                key: "archive:" + ++state.importSerial,
                id: conversation.conversationId,
                summary: conversation,
                record,
                signature,
                sourceArchiveIndex,
                source: "file: " + file.name
              });
            }
            if (!parsed.records.length)
              warnings.push(file.name + " contains only an export report. Export visible saves its source manifest again.");
          } catch (error) {
            warnings.push(file.name + ": " + friendlyError(error));
          }
        }
        state.imported.push(...added);
        setMode("archive");
        for (const row of added)
          state.selected.add(row.key);
        renderRows();
        status("Opened " + validFiles + "/" + files.length + " files; " + added.length + " conversations added; " + duplicates + " identical duplicates skipped. This restores the local archive view; it does not upload history to Copilot." + (warnings.length ? " Warnings: " + warnings.slice(0, 6).join(" | ") : ""), validFiles < files.length || warnings.length > 0);
      } finally {
        importInput.value = "";
        setBusy(false);
      }
    }
    async function beginQuickPrune({ knownOnly = false } = {}) {
      if (state.mode !== "live" || state.busy)
        return;
      if (state.deleteSession) {
        state.lastDeleteReport = state.deleteSession.snapshot();
        state.deleteSession.cancel();
      }
      state.deleteSession = null;
      const generation = ++state.deleteGeneration, epoch = state.accountEpoch;
      state.stop = false;
      state.deleteError = "";
      state.deleteErrorCode = null;
      state.deletePreviewId = null;
      state.reviewedViews.clear();
      state.deleteWorking = true;
      setBusy(true);
      state.activeRun = newRun("quick-prune");
      deleteArea.hidden = false;
      const initial = el("section", { class: "delete-panel" });
      initial.append(el("h2", {}, "Prune all"), el("p", { id: "delete-phase" }, "Phase: preparing"), el("p", {}, "Collecting IDs only. No conversation content is fetched and nothing is deleted before Accept."), button("delete-close", "Cancel", closeDeleteReview));
      deleteArea.replaceChildren(initial);
      const stopped = () => state.stop || generation !== state.deleteGeneration || epoch !== state.accountEpoch;
      try {
        const guard = await core.getAccountGuard();
        if (stopped())
          throw Object.assign(new Error("Prune cancelled before Accept."), { code: "CANCELLED" });
        core.discoverDOM();
        let list = null;
        if (!knownOnly)
          list = await core.fetchChats(1e4, { shouldStop: stopped });
        await core.assertAccountGuard(guard);
        if (stopped())
          throw Object.assign(new Error("Prune cancelled or account changed. No delete request was sent."), { code: "CANCELLED" });
        const combined = new Map, apiIds = new Set;
        for (const summary of list?.chats || []) {
          const id = String(summary.conversationId), key = QuickPruneCore.canonicalId(id);
          apiIds.add(key);
          combined.set(key, { id, key: "live:" + id, summary, source: "fresh API list" });
        }
        for (const row of allRows()) {
          const key = QuickPruneCore.canonicalId(row.id);
          if (!combined.has(key))
            combined.set(key, row);
        }
        const rows = [...combined.values()].filter((row) => core.canAttemptDelete(row.id));
        if (!rows.length)
          throw Object.assign(new Error("No unattempted conversation IDs are available. Nothing was deleted. Open more Copilot history and scan again; do not assume the account is empty."), { code: "NO_PRUNE_TARGETS" });
        const hasKnownExtra = rows.some((row) => !apiIds.has(QuickPruneCore.canonicalId(row.id)));
        const scope = !apiIds.size ? "known-ids-only" : hasKnownExtra ? "api-and-known" : "api-list";
        const coverage = scope === "api-list" && list?.coverage === "complete" ? "complete" : "unknown";
        state.listCoverage = list?.coverage || "unknown";
        state.listEmpty = !list?.chats.length;
        state.listWarnings = list?.warnings || [];
        const warnings = scope === "known-ids-only" ? ["Only already known IDs are included; GetChats did not supply an exhaustive account list."] : ["Only the frozen ID set shown at Accept is included. Unreturned or later-discovered conversations may remain."];
        state.activeRun.scope = scope;
        const session = QuickPruneCore.createSession({
          getAccountGuard: async () => {
            await core.assertAccountGuard(guard);
            return guard;
          },
          assertAccountGuard: (value) => core.assertAccountGuard(value),
          deleteConversation: (id, options) => core.deleteConversation(id, options),
          onEvent: (event) => {
            if (generation !== state.deleteGeneration || state.deleteSession !== session)
              return;
            audit({
              operation: "QuickPrune",
              phase: event.phase || event.type,
              outcome: event.outcome || event.phase || event.type,
              scope,
              conversationId: event.conversationId,
              errorCode: event.errorCode,
              httpStatus: event.httpStatus,
              postSent: event.postSent
            });
            if (event.type === "progress") {
              progress.max = event.total || 1;
              progress.value = event.completed || 0;
              progressText.textContent = (event.completed || 0) + "/" + (event.total || 0);
            }
            renderDeleteReview();
          }
        });
        state.deleteSession = session;
        await session.prepare(rows, { scope, coverage, warnings });
      } catch (error) {
        if (generation !== state.deleteGeneration)
          return;
        state.deleteError = friendlyError(error);
        state.deleteErrorCode = error.code || "PRUNE_PREPARATION_FAILED";
        audit({ operation: "QuickPrune", phase: "blocked", outcome: "blocked", errorCode: state.deleteErrorCode });
        const box = el("section", { class: "delete-panel" });
        box.append(el("h2", {}, "Prune all - could not start"), el("p", { id: "delete-phase" }, "Phase: blocked"), el("p", { class: "status error" }, state.deleteErrorCode + ": " + state.deleteError), el("p", {}, "No delete request was sent in this prune."), button("delete-close", "Close", closeDeleteReview), button("delete-error-logs", "Download logs", downloadLogs));
        if (["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(state.deleteErrorCode))
          authRecoveryHelp(box);
        deleteArea.replaceChildren(box);
        status(state.deleteError, true);
      } finally {
        if (generation === state.deleteGeneration) {
          state.deleteWorking = false;
          if (state.deleteSession)
            renderDeleteReview();
        }
      }
    }
    async function acceptQuickPrune() {
      if (state.deleteWorking || state.deleteSession?.snapshot().mode !== "quick-prune")
        return;
      const { deleteSession: session, deleteGeneration: generation } = state;
      state.deleteWorking = true;
      try {
        session.accept();
        audit({
          operation: "QuickPrune",
          phase: "confirmed",
          outcome: "single-accept",
          requestedCount: session.snapshot().total,
          scope: session.snapshot().scope
        });
        const result = await session.execute({
          shouldStop: () => state.stop || generation !== state.deleteGeneration,
          onResult: (item) => {
            const accepted = ["accepted", "deleted"].includes(item.outcome);
            state.rowStatus.set(item.key, { text: accepted ? "Delete accepted (unverified)" : "Prune stopped", error: !accepted, detail: item.error || item.outcome });
            if (accepted) {
              state.extra.delete(item.conversationId);
              state.selected.delete(item.key);
            }
            refreshSoon();
          }
        });
        state.lastDeleteReport = result;
        status("Prune ended: " + result.accepted + " API accepted; " + result.failed + " failed/blocked; " + result.unknown + " uncertain; " + result.notAttempted + " not attempted. Only the accepted ID scope was processed.", result.failed > 0 || result.unknown > 0 || result.notAttempted > 0);
      } catch (error) {
        state.deleteError = friendlyError(error);
        status(state.deleteError, true);
      } finally {
        state.deleteWorking = false;
        renderDeleteReview();
        renderRows();
      }
    }
    function renderQuickPrune(snapshot) {
      const box = el("section", { class: "delete-panel", role: "dialog", "aria-modal": "true", "aria-label": "Confirm prune all" });
      box.style.maxWidth = "700px";
      box.append(el("h2", {}, "Prune all"), el("p", { id: "delete-phase", class: "muted" }, "Phase: " + snapshot.phase), el("p", { id: "prune-count" }, snapshot.total + " conversations in this frozen ID set. Selection and search filters are ignored."));
      box.append(el("p", { id: "prune-scope", class: "notice" }, snapshot.scope === "known-ids-only" ? "Scope: known IDs only. The list API did not provide a full account list. Other conversations may remain." : snapshot.scope === "api-and-known" ? "Scope: API IDs plus known page/cache IDs. Account-wide completeness is unverified." : "Scope: the returned API list. Unreturned or hidden account history is not verified."));
      if (snapshot.phase === "awaiting-accept") {
        box.append(el("p", { class: "delete-warning" }, "Accept permanently deletes these conversations without backup, record review or content-change checks. Local restore cannot undo server deletion."));
        const actions = el("div", { class: "row" });
        const accept = button("prune-accept", "Accept", acceptQuickPrune, "danger");
        accept.disabled = state.deleteWorking || !snapshot.canAccept;
        actions.append(button("delete-close", "Cancel", closeDeleteReview), accept);
        box.append(actions);
      } else if (["preparing", "confirmed", "executing"].includes(snapshot.phase)) {
        box.append(el("p", { id: "prune-progress" }, snapshot.results.length + "/" + snapshot.total + " processed - " + snapshot.accepted + " API accepted."), button("delete-close", "Stop after current", closeDeleteReview));
      } else {
        box.append(el("p", { id: "delete-result", class: "status" }, snapshot.accepted + " API accepted; " + snapshot.failed + " failed/blocked; " + snapshot.unknown + " uncertain; " + snapshot.notAttempted + " not attempted. No backup was created."));
        if (snapshot.error || state.deleteError)
          box.append(el("p", { class: "status error" }, snapshot.error || state.deleteError));
        box.append(el("p", { class: "muted" }, "API acceptance is not independent verification that every history view has updated. No automatic retry was sent."), button("delete-close", "Close", closeDeleteReview), button("delete-results-download", "Download deletion results (JSON)", () => downloadJSON({
          exporterVersion: EXPORTER_VERSION,
          generatedAt: new Date().toISOString(),
          review: snapshot,
          logs: core.getLogSnapshot()
        }, "m365-copilot-" + stamp() + ".delete-results.json")));
      }
      deleteArea.replaceChildren(box);
    }
    async function beginDelete(rows, mode) {
      if (state.mode !== "live" || state.busy)
        return;
      if (!rows.length) {
        status("Select at least one live conversation to review for deletion.", true);
        return;
      }
      if (state.deleteSession) {
        state.lastDeleteReport = state.deleteSession.snapshot();
        state.deleteSession.cancel();
      }
      state.deleteSession = null;
      const generation = ++state.deleteGeneration;
      state.stop = false;
      state.deleteError = "";
      state.deleteErrorCode = null;
      state.deletePreviewId = null;
      state.reviewedViews.clear();
      state.deleteWorking = true;
      setBusy(true);
      state.activeRun = newRun(mode === "backup" ? "backup-before-delete" : "delete-selected");
      deleteArea.hidden = false;
      const initial = el("section", { class: "delete-panel" });
      initial.append(el("h2", {}, mode === "backup" ? "Back up selected, then delete" : "Delete without backup"), el("p", {}, "Preparing a fresh deletion review. No delete request has been sent…"), button("delete-close", "Cancel review", closeDeleteReview));
      deleteArea.replaceChildren(initial);
      const epoch = state.accountEpoch;
      try {
        const guard = await core.getAccountGuard();
        if (epoch !== state.accountEpoch)
          throw new Error("The signed-in account changed. Review the new account's list before deleting.");
        if (state.stop)
          throw new Error("Deletion review was cancelled. No delete request was sent.");
        const session = DeleteCore.createSession({
          getAccountGuard: async () => {
            await core.assertAccountGuard(guard);
            return guard;
          },
          assertAccountGuard: (value) => core.assertAccountGuard(value),
          fetchConversation: (id) => core.fetchConversation(id, { shouldStop: () => state.stop || generation !== state.deleteGeneration }),
          createRecord: (raw, summary) => ArchiveCore.createRecord(raw, summary, {
            source: "api",
            messageCoverage: "unknown",
            warnings: ["Fresh API snapshot captured for deletion review. Attachment bytes and server-side retention are not verified."]
          }),
          fingerprint: (record) => ArchiveCore.stableStringify({
            conversationId: record.conversation.conversationId,
            chatName: record.conversation.chatName,
            messages: record.conversation.messages
          }),
          deleteConversation: (id, options) => core.deleteConversation(id, options),
          backup: (records, targets) => writeExport(records, targets.map((target) => ({
            id: target.id,
            key: target.key || "live:" + target.id,
            summary: { conversationId: target.id, chatName: target.summary?.chatName || target.title }
          })), [], "backup", "zip", { run: state.activeRun }),
          onEvent: (event) => {
            if (generation !== state.deleteGeneration || state.deleteSession !== session)
              return;
            audit({
              operation: "DeleteReview",
              phase: event.stage || event.type,
              outcome: event.outcome || event.phase || event.type,
              errorCode: event.errorCode,
              httpStatus: event.httpStatus,
              postSent: event.postSent,
              changedSkipped: event.changedSkipped,
              beforeRecordCount: event.beforeRecordCount,
              afterRecordCount: event.afterRecordCount,
              changedPathCount: event.changedPathCount,
              diffTruncated: event.diffTruncated,
              titleChanged: event.titleChanged,
              messagesChanged: event.messagesChanged,
              conversationId: event.conversationId || event.id,
              recordCount: event.records ?? event.count
            });
            if (event.type === "progress") {
              progress.max = event.total || 1;
              progress.value = event.completed || 0;
              progressText.textContent = (event.completed || 0) + "/" + (event.total || 0);
            }
            if (state.deleteSession)
              renderDeleteReview();
          }
        });
        state.deleteSession = session;
        const scopeWarnings = [
          "Selected-ID scope only. This review is not a fresh complete GetChats listing; it cannot certify account-wide pruning.",
          ...state.listWarnings
        ];
        const prepared = await session.prepare(rows, { mode, coverage: "unknown", warnings: scopeWarnings });
        if (generation !== state.deleteGeneration)
          return;
        renderDeleteReview();
        status(prepared.phase === "review" ? "Deletion review is ready. No deletion occurs until both confirmations are complete." : prepared.error || "Deletion review ended: " + prepared.phase + ". No deletion was attempted.", prepared.phase === "blocked");
      } catch (error) {
        if (generation !== state.deleteGeneration)
          return;
        state.deleteError = friendlyError(error);
        state.deleteErrorCode = error.code || "PREPARATION_FAILED";
        audit({ operation: "DeleteReview", phase: "blocked", outcome: "blocked", errorCode: state.deleteErrorCode });
        if (state.deleteSession)
          renderDeleteReview();
        else {
          const box = el("section", { class: "delete-panel" });
          box.append(el("h2", {}, "Deletion review could not start"), el("p", { id: "delete-phase", class: "muted" }, "Phase: blocked"), el("p", { class: "status error" }, state.deleteErrorCode + ": " + state.deleteError), el("p", {}, "No delete request was sent in this review. Previous approvals cannot be reused."), button("delete-close", "Close", closeDeleteReview), button("delete-error-logs", "Download logs", downloadLogs));
          if (["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(state.deleteErrorCode))
            authRecoveryHelp(box);
          deleteArea.replaceChildren(box);
        }
        status(state.deleteError, true);
      } finally {
        if (generation === state.deleteGeneration) {
          state.deleteWorking = false;
          if (state.deleteSession)
            renderDeleteReview();
        }
      }
    }
    function closeDeleteReview() {
      if (state.deleteWorking) {
        state.stop = true;
        state.deleteSession?.cancel();
        status("Stop requested. Waiting for the current read/delete request; no further deletes will be sent.");
        return;
      }
      if (state.deleteSession) {
        const snapshot = state.deleteSession.snapshot();
        state.lastDeleteReport = snapshot;
        if (!["completed", "stopped", "cancelled", "blocked"].includes(snapshot.phase))
          state.deleteSession.cancel();
      }
      state.deleteSession = null;
      state.activeRun = null;
      state.deleteGeneration++;
      state.deletePreviewId = null;
      state.reviewedViews.clear();
      deleteArea.hidden = true;
      setBusy(false);
      renderRows();
    }
    async function firstDeleteConfirmation() {
      if (!state.deleteSession || state.deleteWorking)
        return;
      state.deleteWorking = true;
      state.deleteError = "";
      try {
        state.deleteSession.confirmFirst();
        renderDeleteReview();
        if (state.deleteSession.snapshot().mode === "backup") {
          status("Preparing the selected conversations' backup ZIP. Deletion remains locked until you save it and confirm step 2.");
          await state.deleteSession.prepareBackup();
        }
      } catch (error) {
        state.deleteError = friendlyError(error);
      } finally {
        state.deleteWorking = false;
        renderDeleteReview();
      }
    }
    async function finalDeleteConfirmation() {
      if (!state.deleteSession || state.deleteWorking)
        return;
      const phrase = shadow.getElementById("delete-phrase")?.value || "";
      const backupSaved = !!shadow.getElementById("delete-backup-saved")?.checked;
      state.deleteWorking = true;
      state.deleteError = "";
      try {
        const session = state.deleteSession;
        session.confirmFinal({ phrase, backupSaved });
        audit({ operation: "DeleteReview", phase: "confirmed", outcome: "two-confirmations", requestedCount: session.snapshot().total });
        renderDeleteReview();
        const result = await session.execute({
          shouldStop: () => state.stop,
          onResult: (item) => {
            const key = item.key || "live:" + item.conversationId;
            const accepted = item.outcome === "accepted" || item.outcome === "deleted";
            state.rowStatus.set(key, {
              text: accepted ? "Delete accepted (unverified)" : "Delete stopped",
              error: !accepted,
              detail: item.error || item.outcome
            });
            if (accepted) {
              state.extra.delete(item.conversationId);
              state.selected.delete(key);
            }
            refreshSoon();
            renderDeleteReview();
          }
        });
        state.lastDeleteReport = result;
        status("Deletion run ended: " + result.accepted + " accepted by the API; " + result.failed + " failed; " + result.unknown + " uncertain; " + result.notAttempted + " not attempted. " + "A 2xx response is acceptance, not proof that every history surface has updated. Reload history to inspect remaining chats.", result.failed > 0 || result.unknown > 0 || result.notAttempted > 0);
      } catch (error) {
        state.deleteError = friendlyError(error);
        status(state.deleteError, true);
      } finally {
        state.deleteWorking = false;
        renderDeleteReview();
        renderRows();
      }
    }
    async function reviewRemaining(snapshot) {
      if (state.deleteWorking)
        return;
      const rows = remainingReviewRows(snapshot);
      if (!rows.length)
        return;
      const mode = snapshot.mode === "backup" ? "backup" : "direct";
      closeDeleteReview();
      await beginDelete(rows, mode);
    }
    function renderDeleteReview() {
      const session = state.deleteSession;
      if (!deleteArea || !session)
        return;
      const snapshot = session.snapshot();
      if (snapshot.mode === "quick-prune") {
        renderQuickPrune(snapshot);
        return;
      }
      const box = el("section", { class: "delete-panel", role: "dialog", "aria-modal": "true", "aria-label": "Review conversation deletion" });
      const header = el("div", { class: "header" });
      header.append(el("h2", {}, snapshot.mode === "backup" ? "Back up selected, then delete" : "Delete without backup"), button("delete-close", state.deleteWorking ? "Stop after current" : "Cancel / close", closeDeleteReview));
      box.append(header, el("p", { class: "delete-warning" }, "This changes live Copilot history. Local restore cannot put deleted conversations back in the Copilot sidebar."), el("p", { id: "delete-phase", class: "muted" }, "Phase: " + snapshot.phase), el("p", { id: "delete-summary" }, snapshot.total + " conversations · " + snapshot.totalRecords + " fetched records. " + "A record is one messages[] item, including tool/internal records. Every conversation above 10 records needs individual review."));
      box.append(el("p", { class: "muted" }, "On content change: " + (snapshot.changePolicy === "skip" ? "skip that conversation; continue unchanged reviewed items only" : "stop this batch (default)")));
      if (snapshot.warnings?.length)
        box.append(el("p", { class: "muted" }, snapshot.warnings.join(" ")));
      if (snapshot.error)
        box.append(el("p", { class: "status error" }, snapshot.error));
      if (state.deleteError)
        box.append(el("p", { id: "delete-error", class: "status error" }, state.deleteError));
      if (!state.deleteWorking && ["AUTHENTICATION_REQUIRED", "API_AUTHENTICATION_ERROR", "HTTP_401", "NO_USABLE_AUTH", "AUTH_UNAVAILABLE"].includes(snapshot.errorCode || state.deleteErrorCode))
        authRecoveryHelp(box);
      const wrap = el("div", { class: "delete-table-wrap" });
      const table = el("table"), head = el("tr"), body = el("tbody");
      for (const text of ["Conversation / ID", "Records", "Review", "Result"])
        head.append(el("th", { scope: "col" }, text));
      const thead = el("thead");
      thead.append(head);
      table.append(thead, body);
      for (const target of snapshot.targets) {
        const row = el("tr", { "data-delete-id": target.id });
        const title = el("td");
        title.append(el("strong", {}, target.title || target.id), el("small", { class: "record-id" }, target.id));
        const review = el("td");
        if (target.count !== null && target.count !== undefined) {
          const view = button("", "Review records", () => {
            state.reviewedViews.add(target.id);
            state.deletePreviewId = target.id;
            renderDeleteReview();
          });
          view.removeAttribute("id");
          view.setAttribute("data-review-records", target.id);
          review.append(view);
        }
        if (target.needsReview) {
          const approved = el("input", {
            type: "checkbox",
            "data-approve-delete": target.id,
            "aria-label": "Approve deletion of " + target.id
          });
          approved.checked = target.approved;
          approved.disabled = snapshot.phase !== "review" || !state.reviewedViews.has(target.id) || state.deleteWorking;
          approved.addEventListener("change", () => {
            session.approve(target.id, approved.checked);
            renderDeleteReview();
          });
          const label = el("label", { class: "review-approval" });
          label.append(approved, document.createTextNode("Reviewed: allow deletion (>10 records)"));
          review.append(label);
        } else if (target.count !== null && target.count !== undefined)
          review.append(el("small", { class: "muted" }, " No extra approval required (≤10)."));
        const result = el("td", { class: target.error ? "row-error" : "" }, target.error || target.status || "Pending");
        row.append(title, el("td", { class: "number-cell" }, target.count == null ? "Unknown" : target.count), review, result);
        body.append(row);
      }
      wrap.append(table);
      box.append(wrap);
      if (state.deletePreviewId) {
        const record = session.getRecord(state.deletePreviewId);
        if (record) {
          const preview = el("details", { class: "delete-preview", open: "" });
          preview.append(el("summary", {}, "All fetched records — " + state.deletePreviewId), el("pre", {}, ArchiveCore.toMarkdown(record)));
          box.append(preview);
        }
      }
      const changes = snapshot.targets.filter((target) => target.changeEvidence);
      if (changes.length) {
        const details = el("details", { id: "delete-change-details" });
        details.append(el("summary", {}, "Changed fields (no message values) - " + changes.length + " conversation(s)"), el("pre", { style: "white-space:pre-wrap;overflow-wrap:anywhere" }, jsonText(changes.map((target) => ({ conversationId: target.id, ...target.changeEvidence })))));
        box.append(details);
      }
      if (snapshot.phase === "review") {
        const policy = el("input", { id: "delete-skip-changed", type: "checkbox" });
        policy.checked = snapshot.changePolicy === "skip";
        policy.disabled = state.deleteWorking;
        policy.addEventListener("change", () => {
          session.setChangePolicy(policy.checked ? "skip" : "stop");
          renderDeleteReview();
        });
        const label = el("label");
        label.append(policy, document.createTextNode("Skip changed conversations and continue only unchanged reviewed items. Changed items are never deleted without a new review. Authentication/network/account errors still stop the batch."));
        box.append(label);
        const confirm = button("delete-confirm-first", "Confirm 1/2 — I reviewed this exact list", firstDeleteConfirmation, "danger");
        confirm.disabled = state.deleteWorking || !snapshot.canConfirmFirst;
        box.append(el("p", { class: "muted" }, "Review and approve each conversation with more than 10 records before continuing."), confirm);
      } else if (["awaiting-backup", "backing-up"].includes(snapshot.phase)) {
        box.append(el("p", { class: "status" }, "Building the full backup + HTML review ZIP. No delete request has been sent."));
      } else if (snapshot.phase === "final-review") {
        const final = el("div", { class: "delete-final" });
        final.append(el("h3", {}, "Confirmation 2 of 2"));
        if (snapshot.mode === "backup") {
          final.append(el("p", {}, "Download: " + (snapshot.backup?.filename || snapshot.backupReceipt?.filename || "review ZIP")));
          const check = el("input", { id: "delete-backup-saved", type: "checkbox" });
          const label = el("label");
          label.append(check, document.createTextNode("I saved and opened the ZIP, and checked backup.json / report.html. Browser download initiation alone does not verify the saved file."));
          final.append(label);
        }
        const phrase = el("input", {
          id: "delete-phrase",
          class: "field",
          type: "text",
          autocomplete: "off",
          spellcheck: "false",
          placeholder: snapshot.phrase,
          "aria-label": "Type " + snapshot.phrase + " to confirm deletion"
        });
        const submit = button("delete-confirm-final", "Confirm 2/2 — delete " + snapshot.total + " conversations", finalDeleteConfirmation, "danger");
        const validate = () => {
          submit.disabled = state.deleteWorking || phrase.value !== snapshot.phrase || snapshot.mode === "backup" && !final.querySelector("#delete-backup-saved")?.checked;
        };
        phrase.addEventListener("input", validate);
        final.addEventListener("change", validate);
        final.append(el("p", {}, "Type exactly: " + snapshot.phrase), phrase, submit);
        box.append(final);
        validate();
      } else if (["completed", "stopped", "cancelled", "blocked"].includes(snapshot.phase)) {
        box.append(el("p", { id: "delete-result", class: "status" }, snapshot.accepted + " API accepted · " + snapshot.failed + " failed · " + snapshot.unknown + " uncertain · " + snapshot.notAttempted + " not attempted. " + "Accepted requests are not independently verified as removed from every history view."));
        if (snapshot.phase === "blocked")
          box.append(el("p", { class: "row-error" }, "No delete request was sent. Fix the failed reads or select a different set and start a new review."));
        if (snapshot.skippedChanged)
          box.append(el("p", {}, snapshot.skippedChanged + " changed conversations were skipped and retained. They are included in the blocked/failed count above."));
        const remaining = remainingReviewRows(snapshot);
        if (remaining.length && ["stopped", "cancelled", "completed"].includes(snapshot.phase)) {
          box.append(button("delete-review-remaining", "New review of " + remaining.length + " remaining/changed items", () => reviewRemaining(snapshot)), el("p", { class: "muted" }, "Accepted, failed POST and uncertain outcomes are excluded. All retained items need fresh checks and both confirmations; backup mode creates a new backup."));
        }
        box.append(button("delete-results-download", "Download deletion results (JSON)", () => downloadJSON({
          exporterVersion: EXPORTER_VERSION,
          generatedAt: new Date().toISOString(),
          review: snapshot,
          logs: core.getLogSnapshot()
        }, "m365-copilot-" + stamp() + ".delete-results.json")));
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
        exporterVersion: EXPORTER_VERSION,
        mode: state.mode,
        listCoverage: state.listCoverage,
        ...report
      });
    }
    function installUI() {
      if (document.getElementById("m365ce-backup-root"))
        return;
      const root = el("div", { id: "m365ce-backup-root" });
      shadow = root.attachShadow({ mode: "open" });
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
      ].join(`
`);
      installExportStyles(shadow, css);
      const opener = button("open-exporter", "ISC4 · M365 tools", () => open(), "float primary");
      panel = el("div", { class: "backdrop", hidden: true });
      const box = el("section", { class: "panel", role: "dialog", "aria-modal": "true", "aria-label": "ISC4 M365 history tools" });
      const header = el("div", { class: "header" });
      const title = el("div");
      title.append(el("h1", {}, "ISC4 Chat Exporter"), el("span", { class: "version" }, "v" + EXPORTER_VERSION + " · M365 history tools · minh8356"));
      header.append(title, button("close-exporter", "Close", () => {
        if (deleteArea && !deleteArea.hidden) {
          closeDeleteReview();
          return;
        }
        panel.hidden = true;
      }, ""));
      const notice = el("p", { class: "notice" }, "Back up raw conversations, then reopen the files to read, search and export them. Restore here means a local archive view; original Copilot server history is not recreated.");
      const network = el("div", { class: "row" });
      network.append(button("load-history", "Load history", loadHistory, "primary"), button("check-auth", "Check sign-in (read only)", checkAuthentication), button("compare-profiles", "Compare list profiles (read only)", () => compareProfiles()), button("test-no-thread", "Test without thread filter (read only)", () => compareProfiles(["no-thread-filter"])), button("inspect-list-result", "Inspect list result (local only)", showLocalListResult), el("label", { for: "list-profile" }, "List request"), (() => {
        const select = el("select", { id: "list-profile", class: "field", "aria-label": "Read-only list request profile" });
        select.append(el("option", { value: "auto" }, "Observed / default"), el("option", { value: "legacy-2.0.3" }, "Original 2.0.3 (compatibility)"), el("option", { value: "no-thread-filter" }, "No threadType (experimental read)"));
        select.value = core.getListProfile();
        select.addEventListener("change", () => {
          if (state.busy) {
            select.value = core.getListProfile();
            return;
          }
          core.setListProfile(select.value);
          state.listCoverage = "unknown";
          state.listWarnings = [];
          status("Read-only list profile saved for this site. Click Load history to test it. This does not delete or resume any review.");
        });
        return select;
      })(), el("label", { for: "max-chats" }, "Max IDs to collect"), el("input", { id: "max-chats", class: "field", type: "number", min: 1, max: 1e4, value: 500 }), button("scan-page", "Scan page", scanPage), button("add-current", "Add current chat", addCurrent), button("diagnostics", "Diagnostics", diagnostics), button("download-logs", "Download logs", downloadLogs));
      const browserSessionRow = el("div", { class: "row notice", "aria-label": "Browser session" });
      browserSessionRow.append(button("import-browser-session", "Use browser session token", importBrowserSession), button("refresh-browser-session", "Check session status (local only)", refreshBrowserSessionStatus), el("span", { id: "browser-session-status", role: "status", "aria-live": "polite", "data-state": "waiting" }, browserSessionMessages.waiting), el("span", { id: "browser-session-help", class: "muted" }, "Browser capture checks this tab's chat connections and Microsoft sign-in session. Ready means a local token is available; choose Use browser session token to check access. Waiting does not by itself mean you are signed out."));
      statusNode = el("div", { id: "status", class: "status", role: "status", "aria-live": "polite" }, "Open an existing chat in Copilot if the history request needs an active session.");
      const tabs = el("div", { class: "tabs", role: "tablist" });
      const liveTab = button("live-tab", "Copilot conversations", () => setMode("live"));
      liveTab.setAttribute("role", "tab");
      const archiveTab = button("archive-tab", "Imported archive", () => setMode("archive"));
      archiveTab.setAttribute("role", "tab");
      tabs.append(liveTab, archiveTab);
      const toolbar = el("div", { class: "row toolbar" });
      selectAll = el("input", { id: "select-all", type: "checkbox" });
      selectAll.addEventListener("change", () => {
        for (const row of visibleRows())
          if (selectAll.checked)
            state.selected.add(row.key);
          else
            state.selected.delete(row.key);
        renderRows();
      });
      const selectLabel = el("label");
      selectLabel.append(selectAll, document.createTextNode("Select visible"));
      countNode = el("span", { id: "selection-count", class: "muted" });
      filterInput = el("input", { id: "chat-filter", class: "field", type: "search", placeholder: "Search title / ID / imported message text", "aria-label": "Search conversations" });
      filterInput.addEventListener("input", renderRows);
      toolbar.append(selectLabel, countNode, filterInput);
      const tableWrap = el("div", { class: "table-wrap" });
      const table = el("table"), thead = el("thead"), heading = el("tr");
      for (const text of ["", "Conversation", "Source", "Updated", "Records", "Result", ""])
        heading.append(el("th", { scope: "col" }, text));
      thead.append(heading);
      tableBody = el("tbody", { id: "chat-rows" });
      table.append(thead, tableBody);
      tableWrap.append(table);
      const actions = el("div", { class: "actions" });
      formatSelect = el("select", { id: "export-format", class: "field", "aria-label": "Export format" });
      for (const [value, label] of [["backup", "Full backup"], ["json", "Raw Copilot JSON"], ["markdown", "Markdown — all records"], ["markdown-rich", "Markdown — readable (1.0.42)"], ["chatgpt", "ChatGPT JSON — converted"]]) {
        formatSelect.append(el("option", { value }, label));
      }
      outputSelect = el("select", { id: "output-mode", class: "field", "aria-label": "Output mode" });
      outputSelect.append(el("option", { value: "zip" }, "Review ZIP — HTML + logs"), el("option", { value: "combined" }, "Combined file — no HTML report"));
      actions.append(formatSelect, outputSelect, button("export-selected", "Export selected", () => exportRows(allRows().filter((row) => state.selected.has(row.key))), "primary"), button("export-visible", "Export visible", () => exportRows(visibleRows(), { scope: "visible" })), button("export-all-review", "Export all + review", exportAllReview), button("retry-failed", "Retry failed", () => exportRows(allRows().filter((row) => state.lastFailures.includes(row.key)))), button("stop-export", "Stop after current", () => {
        state.stop = true;
        if (state.deleteSession)
          state.deleteSession.cancel();
        status("Stopping after the current request. Unprocessed IDs remain reported as not attempted.");
      }));
      const deleteActions = el("div", { class: "delete-actions", hidden: false });
      deleteModeSelect = el("select", { id: "delete-mode", class: "field", "aria-label": "Deletion mode" });
      deleteModeSelect.append(el("option", { value: "backup" }, "Back up selected, then delete"), el("option", { value: "direct" }, "Delete without backup"));
      deleteActions.append(deleteModeSelect, button("delete-selected", "Review selected for deletion", () => beginDelete(allRows().filter((row) => state.selected.has(row.key)), deleteModeSelect.value), "danger-link"), button("prune-all", "Prune all", () => beginQuickPrune(), "danger-link"), el("span", { class: "muted" }, "Delete selected: review records and confirm twice. Prune all: one Accept, no per-chat review, no content checks and no backup. Prune ignores selection/filter; the confirmation shows its actual scope."));
      deleteArea = el("div", { id: "delete-review", class: "delete-backdrop", hidden: true });
      shadow.append(opener, panel, deleteArea);
      const importRow = el("div", { class: "row import-row" });
      importInput = el("input", { id: "import-files", type: "file", accept: ".json,.md,application/json,text/markdown", multiple: "", hidden: true });
      importInput.addEventListener("change", () => importFiles().catch((error) => status(friendlyError(error), true)));
      importRow.append(button("import-button", "Open backup / Restore locally", () => importInput.click()), importInput, el("span", { class: "muted" }, "Unzip first and open backup.json. Files remain the source of truth; reopening the tab clears this temporary view."));
      const progressRow = el("div", { class: "progress-row" });
      progress = el("progress", { id: "export-progress", max: 1, value: 0, "aria-label": "Export progress" });
      progressText = el("span", { id: "progress-text", class: "muted" }, "");
      progressRow.append(progress, progressText);
      previewArea = el("section", { class: "preview", hidden: true });
      const previewToolbar = el("div", { class: "row" });
      previewToolbar.append(el("strong", { id: "preview-title" }, "Preview"), el("span", { class: "spacer" }), button("preview-markdown", "All records", () => {
        if (state.preview)
          shadow.getElementById("preview-content").textContent = ArchiveCore.toMarkdown(state.preview);
      }), button("preview-rich", "Readable", () => {
        if (state.preview)
          shadow.getElementById("preview-content").textContent = richMarkdown(state.preview);
      }), button("preview-json", "Raw JSON", () => {
        if (state.preview)
          shadow.getElementById("preview-content").textContent = jsonText(state.preview.raw);
      }), button("preview-close", "Close preview", () => {
        previewArea.hidden = true;
      }));
      previewArea.append(previewToolbar, el("p", { id: "preview-note", class: "muted" }), el("pre", { id: "preview-content", tabindex: 0 }));
      discoveryArea = el("section", { id: "history-recovery", class: "notice", hidden: true });
      box.append(header, notice, network, browserSessionRow, statusNode, discoveryArea, tabs, toolbar, tableWrap, actions, el("p", { class: "muted" }, "Review ZIP includes report.html, readable HTML pages, API logs, record statistics, backup.json, raw JSON and both Markdown views. Extract the whole ZIP before opening report.html. Attachments are references only."), deleteActions, importRow, progressRow, previewArea, el("div", { class: "footer" }, "ISC4 Chat Exporter · minh8356. Export is read-only. Selected deletion uses review and two confirmations; prune uses one Accept without content review or backup. Third-party notices are included in the distribution."));
      panel.append(box);
      (document.body || document.documentElement).append(root);
      shadow.getElementById("retry-failed").hidden = true;
      shadow.getElementById("stop-export").disabled = true;
      document.addEventListener("keydown", (event) => {
        if (event.key === "Escape" && !state.busy && !panel.hidden) {
          panel.hidden = true;
          opener.focus();
        }
      });
      core.subscribe((event) => {
        if (event.type === "reset" || event.type === "account" || event.type === "account-change") {
          state.accountEpoch++;
          if (state.activeRun) {
            state.stop = true;
            state.listWarnings = ["The active account changed during this operation. Further requests were stopped."];
          }
          if (state.deleteSession) {
            state.stop = true;
            state.deleteSession.cancel();
            state.deleteError = "The active account changed. This deletion review has been cancelled.";
            renderDeleteReview();
          }
          state.preview = null;
          previewArea.hidden = true;
          shadow.getElementById("preview-content").textContent = "";
          state.extra.clear();
          for (const key of state.selected)
            if (key.startsWith("live:"))
              state.selected.delete(key);
          state.rowStatus.clear();
          state.listCoverage = "unknown";
          state.listComparison = null;
          state.listEmpty = false;
        }
        refreshSoon();
      });
      renderRows();
    }
    function open() {
      panel.hidden = false;
      const session = refreshBrowserSessionStatus();
      if (!state.opened) {
        state.opened = true;
        let diagnostics;
        try {
          diagnostics = core.diagnostics();
        } catch {}
        const hasUsableCredentials = diagnostics?.capturedAuthCount > 0 || diagnostics?.usableCacheTokens > 0;
        const needsExplicitSession = ["ready", "rejected", "expired", "account-mismatch", "invalid"].includes(session.state);
        if (!needsExplicitSession || hasUsableCredentials) {
          loadHistory().catch((error) => status(friendlyError(error), true));
        } else
          status(browserSessionMessages[session.state]);
      }
      filterInput.focus();
    }
    if (document.readyState === "loading")
      document.addEventListener("DOMContentLoaded", installUI, { once: true });
    else
      installUI();
    return Object.freeze({ zipBlob });
  }

  // src/browser-session.js
  var SESSION_ACCESSOR = "__ISC4_M365_SESSION__";
  var STATUS_ACCESSOR = "__ISC4_M365_SESSION_STATUS__";
  var PAGE_HOSTS = new Set(["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"]);
  var RESOURCE_HOSTS = new Set(["substrate.office.com", "substrate.svc.cloud.microsoft"]);
  var AUDIENCES = new Set([...RESOURCE_HOSTS].flatMap((host) => ["https://" + host, "https://" + host + "/sydney"]));
  var INTERNAL_REQUEST = Symbol.for("isc4.m365.internal-request");
  var JWE_ENCRYPTION = new Set(["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"]);
  var GUID = "[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}";
  var ACCOUNT_ID = new RegExp("^" + GUID + "$", "i");
  var CHAT_PATH = new RegExp("^/m365Copilot/Chathub(?:V2)?/(" + GUID + ")@(" + GUID + ")/?$", "i");
  var COMPACT_PART = /^[A-Za-z0-9_-]+$/;
  var installations = new WeakMap;
  var isRecord = (value) => value !== null && typeof value === "object" && !Array.isArray(value);
  var sessionStatus = (state) => Object.freeze({ state });
  var unavailable = Object.freeze({ read: () => null, status: () => sessionStatus("unavailable") });
  function accountSelection(selector) {
    if (selector === undefined)
      return;
    try {
      if (!isRecord(selector) || typeof selector.oid !== "string" || typeof selector.tid !== "string" || !ACCOUNT_ID.test(selector.oid) || !ACCOUNT_ID.test(selector.tid))
        return null;
      return selector.oid.toLowerCase() + "@" + selector.tid.toLowerCase();
    } catch {
      return null;
    }
  }
  function publishStatus(env, controller) {
    try {
      const existing = Object.getOwnPropertyDescriptor(env, STATUS_ACCESSOR);
      if (existing && !existing.configurable)
        return typeof existing.value === "function" && !existing.enumerable && !existing.writable;
      Object.defineProperty(env, STATUS_ACCESSOR, { value: () => controller.status(), writable: false, configurable: false, enumerable: false });
      return true;
    } catch {
      return false;
    }
  }
  function pageOrigin(env) {
    try {
      const page = new URL(env.location?.href || env.location?.origin);
      return page.protocol === "https:" && PAGE_HOSTS.has(page.hostname) && !page.port && !page.username && !page.password ? page.origin : null;
    } catch {
      return null;
    }
  }
  function decodeObject(value, env) {
    try {
      if (!COMPACT_PART.test(value))
        return null;
      const base64 = value.replace(/-/g, "+").replace(/_/g, "/");
      const binary = (env.atob || globalThis.atob)(base64 + "=".repeat((4 - base64.length % 4) % 4));
      const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
      const decoded = new (env.TextDecoder || globalThis.TextDecoder)().decode(bytes);
      const parsed = JSON.parse(decoded);
      return isRecord(parsed) ? parsed : null;
    } catch {
      return null;
    }
  }
  function tokenExpiry(token, oid, tid, at, env) {
    const parts = token.split(".");
    if (parts.length === 3 && parts.every((part) => COMPACT_PART.test(part))) {
      const claims = decodeObject(parts[1], env);
      if (!claims)
        return;
      const audiences = Array.isArray(claims.aud) ? claims.aud : [claims.aud];
      if (!audiences.some((aud) => typeof aud === "string" && AUDIENCES.has(aud.toLowerCase().replace(/\/+$/, ""))) || typeof claims.oid !== "string" || claims.oid.toLowerCase() !== oid || typeof claims.tid !== "string" || claims.tid.toLowerCase() !== tid || typeof claims.exp !== "number" || !Number.isFinite(claims.exp) || claims.exp * 1000 <= at + 30000 || claims.nbf !== undefined && (typeof claims.nbf !== "number" || !Number.isFinite(claims.nbf) || claims.nbf * 1000 > at + 30000))
        return;
      const expiresAt = claims.exp * 1000;
      return Number.isFinite(expiresAt) ? expiresAt : undefined;
    }
    if (parts.length === 5 && parts[0] && parts.slice(2).every((part) => COMPACT_PART.test(part))) {
      const header = decodeObject(parts[0], env);
      if (!header || !JWE_ENCRYPTION.has(header.enc))
        return;
      const direct = header.alg === "dir" && parts[1] === "";
      const wrapped = ["RSA-OAEP", "RSA-OAEP-256"].includes(header.alg) && COMPACT_PART.test(parts[1]);
      if (direct || wrapped)
        return null;
    }
    return;
  }
  function jwtCredential(token, origin, at, source, env) {
    if (typeof token !== "string" || token.length < 40 || token.length > 16384)
      return null;
    const parts = token.split(".");
    if (parts.length !== 3 || !parts.every((part) => COMPACT_PART.test(part)))
      return null;
    const claims = decodeObject(parts[1], env);
    if (!claims || !ACCOUNT_ID.test(claims.oid || "") || !ACCOUNT_ID.test(claims.tid || ""))
      return null;
    const oid = claims.oid.toLowerCase(), tid = claims.tid.toLowerCase();
    const expiresAt = tokenExpiry(token, oid, tid, at, env);
    return expiresAt === undefined || expiresAt === null ? null : { token, oid, tid, expiresAt, capturedAt: at, origin, source };
  }
  function resourceRequest(raw, env) {
    if (typeof raw !== "string" || !raw || raw.length > 65536)
      return false;
    try {
      const url = new URL(raw, env.location?.href);
      return url.protocol === "https:" && RESOURCE_HOSTS.has(url.hostname) && !url.port && !url.username && !url.password && !url.hash && /^\/m365Copilot\/(?:[^/]+)(?:\/|$)/i.test(decodeURIComponent(url.pathname));
    } catch {
      return false;
    }
  }
  function authorizationToken(headers, env) {
    try {
      const HeaderType = env.Headers || globalThis.Headers;
      if (typeof HeaderType !== "function")
        return null;
      if (headers && !(headers instanceof HeaderType)) {
        if (Array.isArray(headers)) {
          if (headers.length > 100 || !headers.every((pair) => Array.isArray(pair) && pair.length === 2 && pair.every((value) => typeof value === "string")))
            return null;
        } else {
          const prototype = Object.getPrototypeOf(headers);
          if (prototype !== Object.prototype && prototype !== null)
            return null;
          const descriptors = Object.getOwnPropertyDescriptors(headers);
          if (Object.getOwnPropertySymbols(headers).length || Object.keys(descriptors).length > 100 || Object.values(descriptors).some((descriptor) => !Object.hasOwn(descriptor, "value") || typeof descriptor.value !== "string"))
            return null;
        }
      }
      const value = new HeaderType(headers || {}).get("authorization");
      const match = typeof value === "string" && value.length <= 16420 ? /^Bearer\s+([^\s,]+)$/i.exec(value) : null;
      return match ? match[1] : null;
    } catch {
      return null;
    }
  }
  function socketCredential(raw, origin, at, env) {
    if (typeof raw !== "string" || !raw || raw.length > 65536)
      return null;
    try {
      const socket = new URL(raw);
      const path = decodeURIComponent(socket.pathname).match(CHAT_PATH);
      if (socket.protocol !== "wss:" || !RESOURCE_HOSTS.has(socket.hostname) || socket.port || socket.username || socket.password || socket.hash || !path || socket.searchParams.has("token"))
        return null;
      const tokens = socket.searchParams.getAll("access_token");
      if (tokens.length !== 1 || tokens[0].length < 40 || tokens[0].length > 16384)
        return null;
      const token = tokens[0], oid = path[1].toLowerCase(), tid = path[2].toLowerCase();
      const expiresAt = tokenExpiry(token, oid, tid, at, env);
      if (expiresAt === undefined)
        return null;
      return { token, oid, tid, expiresAt, capturedAt: at, origin, source: "websocket" };
    } catch {
      return null;
    }
  }
  function installBrowserSessionCapture(env = globalThis, { now = Date.now, maxAgeMs = 300000 } = {}) {
    if ((typeof env !== "object" || env === null) && typeof env !== "function")
      return unavailable;
    const installed = installations.get(env);
    if (installed)
      return installed;
    const initialOrigin = pageOrigin(env);
    if (!initialOrigin)
      return unavailable;
    const lifetime = typeof maxAgeMs === "number" && Number.isFinite(maxAgeMs) && maxAgeMs > 0 ? Math.min(maxAgeMs, 900000) : 300000;
    const time = () => {
      try {
        const value = now();
        return Number.isFinite(value) ? value : null;
      } catch {
        return null;
      }
    };
    const existing = Object.getOwnPropertyDescriptor(env, SESSION_ACCESSOR);
    if (existing && !existing.configurable) {
      const priorStatus = Object.getOwnPropertyDescriptor(env, STATUS_ACCESSOR);
      let state = "waiting", lastCapture = null;
      const controller = typeof existing.value === "function" ? Object.freeze({ read(selector) {
        try {
          const selected = accountSelection(selector);
          if (selected === null)
            return null;
          const at = time();
          if (at === null || pageOrigin(env) !== initialOrigin) {
            state = "unavailable";
            return null;
          }
          const value = existing.value(selector);
          if (value == null) {
            if (lastCapture && (at - lastCapture.capturedAt >= lifetime || lastCapture.expiresAt !== null && lastCapture.expiresAt <= at + 30000))
              state = "expired";
            else if (state === "ready")
              state = "waiting";
            if (typeof priorStatus?.value === "function") {
              const prior = priorStatus.value();
              if (["waiting", "expired", "unavailable"].includes(prior?.state))
                state = prior.state;
            }
            return null;
          }
          if (!isRecord(value) || value.origin !== initialOrigin || !Number.isFinite(value.capturedAt) || at < value.capturedAt || value.expiresAt !== null && !Number.isFinite(value.expiresAt)) {
            state = "unavailable";
            return null;
          }
          if (selected !== undefined && selected !== value.oid?.toLowerCase() + "@" + value.tid?.toLowerCase())
            return null;
          lastCapture = { capturedAt: value.capturedAt, expiresAt: value.expiresAt };
          if (at - value.capturedAt >= lifetime || value.expiresAt !== null && value.expiresAt <= at + 30000) {
            state = "expired";
            return null;
          }
          state = "ready";
          return { ...value };
        } catch {
          state = "unavailable";
          return null;
        }
      }, status() {
        controller.read();
        return sessionStatus(state);
      } }) : unavailable;
      if (!publishStatus(env, controller))
        return unavailable;
      installations.set(env, controller);
      return controller;
    }
    let captured = null;
    let state = "waiting", observerAvailable = false;
    let generation = 0, successfulGeneration = 0;
    const observedTokens = new Map, accountCaptures = new Map, storageOffsets = { localStorage: 0, sessionStorage: 0 };
    let lastStorageScan = -Infinity, scanningStorage = false, nextStorageFirst = 0;
    function remember(candidate, observedGeneration = ++generation) {
      if (!candidate || pageOrigin(env) !== initialOrigin)
        return;
      const at = time();
      if (at === null)
        return;
      let previous = observedTokens.get(candidate.token);
      if (!previous) {
        for (const [token, observation] of observedTokens)
          if (observation.expiresAt !== null && observation.expiresAt <= at + 30000)
            observedTokens.delete(token);
        if (observedTokens.size >= 256)
          return;
        previous = { capturedAt: candidate.capturedAt, expiresAt: candidate.expiresAt };
        observedTokens.set(candidate.token, previous);
      }
      candidate = { ...candidate, capturedAt: previous.capturedAt };
      if (at < candidate.capturedAt || at - candidate.capturedAt >= lifetime || candidate.expiresAt !== null && candidate.expiresAt <= at + 30000)
        return;
      const account = candidate.oid + "@" + candidate.tid, existingAccount = accountCaptures.get(account);
      if (!existingAccount || observedGeneration >= existingAccount.generation) {
        accountCaptures.delete(account);
        accountCaptures.set(account, { candidate, generation: observedGeneration });
        if (accountCaptures.size > 16)
          accountCaptures.delete(accountCaptures.keys().next().value);
      }
      if (observedGeneration >= successfulGeneration) {
        successfulGeneration = observedGeneration;
        captured = candidate;
        state = "ready";
      }
    }
    function scanStorage(force = false) {
      const at = time();
      if (scanningStorage || at === null || pageOrigin(env) !== initialOrigin || !force && at - lastStorageScan < 2000)
        return;
      scanningStorage = true;
      lastStorageScan = at;
      let remainingBytes = 1048576, visited = 0;
      const offer = (token) => {
        const candidate = jwtCredential(token, initialOrigin, at, "msal-cache", env);
        if (!candidate)
          return;
        const previous = observedTokens.get(candidate.token);
        const capturedAt = previous?.capturedAt ?? at;
        const existingAccount = accountCaptures.get(candidate.oid + "@" + candidate.tid)?.candidate;
        if (existingAccount && capturedAt <= existingAccount.capturedAt)
          return;
        observerAvailable = true;
        remember(candidate);
      };
      const inspect = (value, depth = 0) => {
        if (++visited > 100 || depth > 3 || value === null)
          return;
        if (typeof value === "string") {
          offer(value);
          return;
        }
        if (!isRecord(value) && !Array.isArray(value))
          return;
        if (isRecord(value)) {
          const type = String(value.credentialType || value.credential_type || "").toLowerCase();
          if (type && !type.startsWith("accesstoken"))
            return;
          for (const name of ["secret", "access_token", "accessToken"])
            if (typeof value[name] === "string")
              offer(value[name]);
        }
        for (const key of Object.keys(value).slice(0, 40)) {
          if (/refresh.?token|id.?token|template|invocation|prompt|message|conversation|claims|access_token|accessToken|secret/i.test(key))
            continue;
          const child = value[key];
          if (child && typeof child === "object")
            inspect(child, depth + 1);
        }
      };
      try {
        const storeNames = nextStorageFirst++ % 2 ? ["sessionStorage", "localStorage"] : ["localStorage", "sessionStorage"];
        for (const name of storeNames) {
          try {
            const store = env[name], count = Math.min(Number(store?.length) || 0, 6000);
            if (!count || typeof store.key !== "function" || typeof store.getItem !== "function")
              continue;
            const start = storageOffsets[name] % count, total = Math.min(count, 128);
            let processed = 0;
            for (let index = 0;index < total && remainingBytes > 0 && visited < 100; index++) {
              processed++;
              const key = store.key((start + index) % count);
              if (typeof key !== "string" || /refresh.?token|id.?token|m365copilot\.capture\.v1|template|invocation/i.test(key))
                continue;
              const raw = store.getItem(key);
              if (typeof raw !== "string" || raw.length < 40 || raw.length > 131072 || raw.length > remainingBytes)
                continue;
              remainingBytes -= raw.length;
              const parsed = (() => {
                try {
                  return JSON.parse(raw);
                } catch {
                  return raw;
                }
              })();
              inspect(parsed);
            }
            storageOffsets[name] = (start + processed) % count;
          } catch {}
        }
      } finally {
        scanningStorage = false;
      }
    }
    const controller = Object.freeze({ read(selector) {
      const selected = accountSelection(selector);
      if (selected === null)
        return null;
      scanStorage();
      const at = time();
      if (!observerAvailable || at === null || pageOrigin(env) !== initialOrigin || captured && at < captured.capturedAt) {
        captured = null;
        accountCaptures.clear();
        state = "unavailable";
        return null;
      }
      const value = selected === undefined ? captured : accountCaptures.get(selected)?.candidate;
      if (!value)
        return null;
      if (at < value.capturedAt || at - value.capturedAt >= lifetime || value.expiresAt !== null && value.expiresAt <= at + 30000) {
        if (selected !== undefined)
          accountCaptures.delete(selected);
        if (captured?.token === value.token) {
          captured = null;
          state = "expired";
        }
        return null;
      }
      state = "ready";
      return { ...value };
    }, status() {
      controller.read();
      return sessionStatus(state);
    } });
    try {
      Object.defineProperty(env, SESSION_ACCESSOR, { value: (selector) => controller.read(selector), writable: false, configurable: false, enumerable: false });
      if (!publishStatus(env, controller))
        return unavailable;
    } catch {
      return unavailable;
    }
    installations.set(env, controller);
    try {
      const NativeWebSocket = env.WebSocket;
      if (typeof NativeWebSocket !== "function")
        throw new TypeError("WebSocket unavailable");
      const WrappedWebSocket = new Proxy(NativeWebSocket, { construct(target, args, newTarget) {
        const socket = Reflect.construct(target, args, newTarget);
        try {
          const origin = pageOrigin(env), at = time();
          const normalized = typeof socket.url === "string" ? socket.url : typeof args[0] === "string" ? args[0] : null;
          const candidate = origin && origin === initialOrigin && at !== null ? socketCredential(normalized, origin, at, env) : null;
          if (candidate && typeof socket.addEventListener === "function") {
            const socketGeneration = ++generation;
            socket.addEventListener("open", () => {
              try {
                const openedAt = time();
                if (openedAt === null || pageOrigin(env) !== candidate.origin)
                  return;
                const current = socketCredential(normalized, candidate.origin, openedAt, env);
                if (current)
                  remember(current, socketGeneration);
              } catch {}
            }, { once: true });
          }
        } catch {}
        return socket;
      } });
      env.WebSocket = WrappedWebSocket;
      observerAvailable = env.WebSocket === WrappedWebSocket;
    } catch {}
    try {
      const nativeFetch = env.fetch;
      if (typeof nativeFetch === "function") {
        const wrappedFetch = new Proxy(nativeFetch, { apply(target, thisArg, args) {
          const pending = Reflect.apply(target, thisArg, args);
          try {
            const input = args[0], init = args[1];
            if (init && Object.getOwnPropertyDescriptor(init, INTERNAL_REQUEST)?.value === true)
              return pending;
            const RequestType = env.Request || globalThis.Request;
            const isRequest = typeof RequestType === "function" && input instanceof RequestType;
            const raw = typeof input === "string" ? input : input instanceof URL ? input.href : isRequest ? input.url : null;
            if (!resourceRequest(raw, env))
              return pending;
            const descriptor = init && Object.getOwnPropertyDescriptor(init, "headers");
            if (descriptor && !Object.hasOwn(descriptor, "value"))
              return pending;
            const headers = descriptor?.value !== undefined ? descriptor.value : isRequest ? input.headers : undefined;
            const token = authorizationToken(headers, env), at = time();
            const candidate = at !== null ? jwtCredential(token, initialOrigin, at, "fetch-header", env) : null;
            const requestGeneration = candidate ? ++generation : 0;
            if (candidate)
              Promise.resolve(pending).then((response) => {
                try {
                  const receivedAt = time();
                  if (response?.ok && receivedAt !== null)
                    remember(jwtCredential(token, initialOrigin, receivedAt, "fetch-header", env), requestGeneration);
                } catch {}
              }, () => {});
          } catch {}
          return pending;
        } });
        env.fetch = wrappedFetch;
        observerAvailable ||= env.fetch === wrappedFetch;
      }
    } catch {}
    try {
      const proto = env.XMLHttpRequest?.prototype;
      if (proto && typeof proto.open === "function" && typeof proto.send === "function" && typeof proto.setRequestHeader === "function") {
        const requests = new WeakMap, { open: nativeOpen, setRequestHeader: nativeHeader, send: nativeSend } = proto;
        const open = new Proxy(nativeOpen, { apply(target, thisArg, args) {
          const result = Reflect.apply(target, thisArg, args);
          requests.get(thisArg)?.cleanup?.();
          requests.set(thisArg, { url: typeof args[1] === "string" ? args[1] : args[1] instanceof URL ? args[1].href : null, authorization: "" });
          return result;
        } });
        const header = new Proxy(nativeHeader, { apply(target, thisArg, args) {
          const result = Reflect.apply(target, thisArg, args), request = requests.get(thisArg);
          if (request && typeof args[0] === "string" && args[0].toLowerCase() === "authorization" && typeof args[1] === "string") {
            request.authorization = request.authorization ? request.authorization + ", " + args[1] : args[1];
          }
          return result;
        } });
        const send = new Proxy(nativeSend, { apply(target, thisArg, args) {
          let cleanup;
          try {
            const request = requests.get(thisArg), at = time();
            request?.cleanup?.();
            const token = request && resourceRequest(request.url, env) ? authorizationToken({ authorization: request.authorization }, env) : null;
            const candidate = at !== null ? jwtCredential(token, initialOrigin, at, "xhr-header", env) : null;
            const requestGeneration = candidate ? ++generation : 0;
            if (candidate && typeof thisArg.addEventListener === "function") {
              let active = true;
              const loaded = () => {
                try {
                  const receivedAt = time();
                  if (active && requests.get(thisArg) === request && thisArg.status >= 200 && thisArg.status < 300 && receivedAt !== null)
                    remember(jwtCredential(token, initialOrigin, receivedAt, "xhr-header", env), requestGeneration);
                } catch {}
              };
              cleanup = () => {
                if (!active)
                  return;
                active = false;
                try {
                  thisArg.removeEventListener("load", loaded);
                  for (const event of ["loadend", "abort", "error", "timeout"])
                    thisArg.removeEventListener(event, cleanup);
                } catch {}
                if (request.cleanup === cleanup)
                  delete request.cleanup;
              };
              request.cleanup = cleanup;
              thisArg.addEventListener("load", loaded, { once: true });
              for (const event of ["loadend", "abort", "error", "timeout"])
                thisArg.addEventListener(event, cleanup, { once: true });
            }
          } catch {}
          try {
            return Reflect.apply(target, thisArg, args);
          } catch (error) {
            try {
              cleanup?.();
            } catch {}
            throw error;
          }
        } });
        proto.open = open;
        proto.setRequestHeader = header;
        proto.send = send;
        observerAvailable ||= proto.open === open && proto.setRequestHeader === header && proto.send === send;
      }
    } catch {}
    scanStorage(true);
    try {
      if (typeof env.setInterval === "function") {
        const timer = env.setInterval(() => scanStorage(), 2000);
        timer?.unref?.();
      }
    } catch {}
    return controller;
  }

  // src/main.js
  installBrowserSessionCapture(window);
  var existing = document.getElementById("m365ce-backup-root");
  if (existing)
    existing.shadowRoot?.getElementById("open-exporter")?.click();
  else {
    const core = CopilotCore.create(window);
    core.installHooks();
    installExportUI(core);
  }
})();
