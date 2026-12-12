// Observe existing Microsoft sessions without making a request. Credentials
// stay in this page's memory and are read explicitly by the M365 history tools.
const SESSION_ACCESSOR = "__ISC4_M365_SESSION__";
const STATUS_ACCESSOR = "__ISC4_M365_SESSION_STATUS__";
const PAGE_HOSTS = new Set(["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"]);
const RESOURCE_HOSTS = new Set(["substrate.office.com", "substrate.svc.cloud.microsoft"]);
const AUDIENCES = new Set([...RESOURCE_HOSTS].flatMap(host => ["https://" + host, "https://" + host + "/sydney"]));
const INTERNAL_REQUEST = Symbol.for("isc4.m365.internal-request");
const JWE_ENCRYPTION = new Set(["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"]);
const GUID = "[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}";
const ACCOUNT_ID = new RegExp("^" + GUID + "$", "i");
const CHAT_PATH = new RegExp("^/m365Copilot/Chathub(?:V2)?/(" + GUID + ")@(" + GUID + ")/?$", "i");
const COMPACT_PART = /^[A-Za-z0-9_-]+$/;
const installations = new WeakMap();
const isRecord = value => value !== null && typeof value === "object" && !Array.isArray(value);
const sessionStatus = state => Object.freeze({state});
const unavailable = Object.freeze({read: () => null, status: () => sessionStatus("unavailable")});

function accountSelection(selector) {
  if (selector === undefined) return undefined;
  try {
    if (!isRecord(selector) || typeof selector.oid !== "string" || typeof selector.tid !== "string" ||
        !ACCOUNT_ID.test(selector.oid) || !ACCOUNT_ID.test(selector.tid)) return null;
    return selector.oid.toLowerCase() + "@" + selector.tid.toLowerCase();
  } catch { return null; }
}

function publishStatus(env, controller) {
  try {
    const existing = Object.getOwnPropertyDescriptor(env, STATUS_ACCESSOR);
    if (existing && !existing.configurable) return typeof existing.value === "function" && !existing.enumerable && !existing.writable;
    Object.defineProperty(env, STATUS_ACCESSOR, {value: () => controller.status(), writable: false, configurable: false, enumerable: false});
    return true;
  } catch { return false; }
}

function pageOrigin(env) {
  try {
    const page = new URL(env.location?.href || env.location?.origin);
    return page.protocol === "https:" && PAGE_HOSTS.has(page.hostname) && !page.port && !page.username && !page.password ? page.origin : null;
  } catch { return null; }
}

function decodeObject(value, env) {
  try {
    if (!COMPACT_PART.test(value)) return null;
    const base64 = value.replace(/-/g, "+").replace(/_/g, "/");
    const binary = (env.atob || globalThis.atob)(base64 + "=".repeat((4 - base64.length % 4) % 4));
    const bytes = Uint8Array.from(binary, character => character.charCodeAt(0));
    const decoded = new (env.TextDecoder || globalThis.TextDecoder)().decode(bytes);
    const parsed = JSON.parse(decoded);
    return isRecord(parsed) ? parsed : null;
  } catch { return null; }
}

function tokenExpiry(token, oid, tid, at, env) {
  const parts = token.split(".");
  if (parts.length === 3 && parts.every(part => COMPACT_PART.test(part))) {
    const claims = decodeObject(parts[1], env);
    if (!claims) return undefined;
    const audiences = Array.isArray(claims.aud) ? claims.aud : [claims.aud];
    if (!audiences.some(aud => typeof aud === "string" && AUDIENCES.has(aud.toLowerCase().replace(/\/+$/, ""))) ||
        typeof claims.oid !== "string" || claims.oid.toLowerCase() !== oid ||
        typeof claims.tid !== "string" || claims.tid.toLowerCase() !== tid ||
        typeof claims.exp !== "number" || !Number.isFinite(claims.exp) || claims.exp * 1000 <= at + 30_000 ||
        claims.nbf !== undefined && (typeof claims.nbf !== "number" || !Number.isFinite(claims.nbf) || claims.nbf * 1000 > at + 30_000)) return undefined;
    const expiresAt = claims.exp * 1000;
    return Number.isFinite(expiresAt) ? expiresAt : undefined;
  }
  if (parts.length === 5 && parts[0] && parts.slice(2).every(part => COMPACT_PART.test(part))) {
    const header = decodeObject(parts[0], env);
    if (!header || !JWE_ENCRYPTION.has(header.enc)) return undefined;
    const direct = header.alg === "dir" && parts[1] === "";
    const wrapped = ["RSA-OAEP", "RSA-OAEP-256"].includes(header.alg) && COMPACT_PART.test(parts[1]);
    if (direct || wrapped) return null;
  }
  return undefined;
}

function jwtCredential(token, origin, at, source, env) {
  if (typeof token !== "string" || token.length < 40 || token.length > 16_384) return null;
  const parts = token.split(".");
  if (parts.length !== 3 || !parts.every(part => COMPACT_PART.test(part))) return null;
  const claims = decodeObject(parts[1], env);
  if (!claims || !ACCOUNT_ID.test(claims.oid || "") || !ACCOUNT_ID.test(claims.tid || "")) return null;
  const oid = claims.oid.toLowerCase(), tid = claims.tid.toLowerCase();
  const expiresAt = tokenExpiry(token, oid, tid, at, env);
  return expiresAt === undefined || expiresAt === null ? null : {token, oid, tid, expiresAt, capturedAt: at, origin, source};
}

function resourceRequest(raw, env) {
  if (typeof raw !== "string" || !raw || raw.length > 65_536) return false;
  try {
    const url = new URL(raw, env.location?.href);
    return url.protocol === "https:" && RESOURCE_HOSTS.has(url.hostname) && !url.port && !url.username && !url.password && !url.hash &&
      /^\/m365Copilot\/(?:[^/]+)(?:\/|$)/i.test(decodeURIComponent(url.pathname));
  } catch { return false; }
}

function authorizationToken(headers, env) {
  try {
    const HeaderType = env.Headers || globalThis.Headers;
    if (typeof HeaderType !== "function") return null;
    if (headers && !(headers instanceof HeaderType)) {
      if (Array.isArray(headers)) {
        if (headers.length > 100 || !headers.every(pair => Array.isArray(pair) && pair.length === 2 && pair.every(value => typeof value === "string"))) return null;
      } else {
        const prototype = Object.getPrototypeOf(headers);
        if (prototype !== Object.prototype && prototype !== null) return null;
        const descriptors = Object.getOwnPropertyDescriptors(headers);
        if (Object.getOwnPropertySymbols(headers).length || Object.keys(descriptors).length > 100 ||
            Object.values(descriptors).some(descriptor => !Object.hasOwn(descriptor, "value") || typeof descriptor.value !== "string")) return null;
      }
    }
    const value = new HeaderType(headers || {}).get("authorization");
    const match = typeof value === "string" && value.length <= 16_420 ? /^Bearer\s+([^\s,]+)$/i.exec(value) : null;
    return match ? match[1] : null;
  } catch { return null; }
}

function socketCredential(raw, origin, at, env) {
  if (typeof raw !== "string" || !raw || raw.length > 65_536) return null;
  try {
    const socket = new URL(raw);
    const path = decodeURIComponent(socket.pathname).match(CHAT_PATH);
    if (socket.protocol !== "wss:" || !RESOURCE_HOSTS.has(socket.hostname) || socket.port ||
        socket.username || socket.password || socket.hash || !path || socket.searchParams.has("token")) return null;
    const tokens = socket.searchParams.getAll("access_token");
    if (tokens.length !== 1 || tokens[0].length < 40 || tokens[0].length > 16_384) return null;
    const token = tokens[0], oid = path[1].toLowerCase(), tid = path[2].toLowerCase();
    const expiresAt = tokenExpiry(token, oid, tid, at, env);
    if (expiresAt === undefined) return null;
    return {token, oid, tid, expiresAt, capturedAt: at, origin, source: "websocket"};
  } catch { return null; }
}

export function installBrowserSessionCapture(env = globalThis, {now = Date.now, maxAgeMs = 300_000} = {}) {
  if ((typeof env !== "object" || env === null) && typeof env !== "function") return unavailable;
  const installed = installations.get(env);
  if (installed) return installed;
  const initialOrigin = pageOrigin(env);
  if (!initialOrigin) return unavailable;
  const lifetime = typeof maxAgeMs === "number" && Number.isFinite(maxAgeMs) && maxAgeMs > 0 ? Math.min(maxAgeMs, 900_000) : 300_000;
  const time = () => { try { const value = now(); return Number.isFinite(value) ? value : null; } catch { return null; } };

  // The observer and the on-demand tools are separate bundles in the same page.
  // Reuse the first installation without adding a second native socket wrapper.
  const existing = Object.getOwnPropertyDescriptor(env, SESSION_ACCESSOR);
  if (existing && !existing.configurable) {
    const priorStatus = Object.getOwnPropertyDescriptor(env, STATUS_ACCESSOR);
    let state = "waiting", lastCapture = null;
    const controller = typeof existing.value === "function" ? Object.freeze({read(selector) {
      try {
        const selected = accountSelection(selector);
        if (selected === null) return null;
        const at = time();
        if (at === null || pageOrigin(env) !== initialOrigin) { state = "unavailable"; return null; }
        const value = existing.value(selector);
        if (value == null) {
          if (lastCapture && (at - lastCapture.capturedAt >= lifetime || lastCapture.expiresAt !== null && lastCapture.expiresAt <= at + 30_000)) state = "expired";
          else if (state === "ready") state = "waiting";
          if (typeof priorStatus?.value === "function") {
            const prior = priorStatus.value();
            if (["waiting", "expired", "unavailable"].includes(prior?.state)) state = prior.state;
          }
          return null;
        }
        if (!isRecord(value) || value.origin !== initialOrigin || !Number.isFinite(value.capturedAt) || at < value.capturedAt ||
            value.expiresAt !== null && !Number.isFinite(value.expiresAt)) { state = "unavailable"; return null; }
        if (selected !== undefined && selected !== value.oid?.toLowerCase() + "@" + value.tid?.toLowerCase()) return null;
        lastCapture = {capturedAt: value.capturedAt, expiresAt: value.expiresAt};
        if (at - value.capturedAt >= lifetime || value.expiresAt !== null && value.expiresAt <= at + 30_000) { state = "expired"; return null; }
        state = "ready";
        return {...value};
      } catch { state = "unavailable"; return null; }
    }, status() {
      controller.read();
      return sessionStatus(state);
    }}) : unavailable;
    if (!publishStatus(env, controller)) return unavailable;
    installations.set(env, controller);
    return controller;
  }

  let captured = null;
  let state = "waiting", observerAvailable = false;
  let generation = 0, successfulGeneration = 0;
  const observedTokens = new Map(), accountCaptures = new Map(), storageOffsets = {localStorage: 0, sessionStorage: 0};
  let lastStorageScan = -Infinity, scanningStorage = false, nextStorageFirst = 0;
  function remember(candidate, observedGeneration = ++generation) {
    if (!candidate || pageOrigin(env) !== initialOrigin) return;
    const at = time();
    if (at === null) return;
    let previous = observedTokens.get(candidate.token);
    if (!previous) {
      // Stop accepting new tokens at the bounded memory cap rather than
      // evicting evidence and accidentally renewing an older token's lease.
      for (const [token, observation] of observedTokens) if (observation.expiresAt !== null && observation.expiresAt <= at + 30_000) observedTokens.delete(token);
      if (observedTokens.size >= 256) return;
      previous = {capturedAt: candidate.capturedAt, expiresAt: candidate.expiresAt};
      observedTokens.set(candidate.token, previous);
    }
    candidate = {...candidate, capturedAt: previous.capturedAt};
    if (at < candidate.capturedAt || at - candidate.capturedAt >= lifetime || candidate.expiresAt !== null && candidate.expiresAt <= at + 30_000) return;
    const account = candidate.oid + "@" + candidate.tid, existingAccount = accountCaptures.get(account);
    if (!existingAccount || observedGeneration >= existingAccount.generation) {
      accountCaptures.delete(account); accountCaptures.set(account, {candidate, generation: observedGeneration});
      if (accountCaptures.size > 16) accountCaptures.delete(accountCaptures.keys().next().value);
    }
    if (observedGeneration >= successfulGeneration) {
      successfulGeneration = observedGeneration;
      captured = candidate; state = "ready";
    }
  }
  function scanStorage(force = false) {
    const at = time();
    if (scanningStorage || at === null || pageOrigin(env) !== initialOrigin || !force && at - lastStorageScan < 2_000) return;
    scanningStorage = true; lastStorageScan = at;
    let remainingBytes = 1_048_576, visited = 0;
    const offer = token => {
      const candidate = jwtCredential(token, initialOrigin, at, "msal-cache", env);
      if (!candidate) return;
      const previous = observedTokens.get(candidate.token);
      const capturedAt = previous?.capturedAt ?? at;
      // A periodic old cache entry must not replace a more recently observed
      // HTTP/socket token, or conceal it with a token for another account.
      const existingAccount = accountCaptures.get(candidate.oid + "@" + candidate.tid)?.candidate;
      if (existingAccount && capturedAt <= existingAccount.capturedAt) return;
      observerAvailable = true;
      remember(candidate);
    };
    const inspect = (value, depth = 0) => {
      if (++visited > 100 || depth > 3 || value === null) return;
      if (typeof value === "string") { offer(value); return; }
      if (!isRecord(value) && !Array.isArray(value)) return;
      if (isRecord(value)) {
        const type = String(value.credentialType || value.credential_type || "").toLowerCase();
        if (type && !type.startsWith("accesstoken")) return;
        for (const name of ["secret", "access_token", "accessToken"]) if (typeof value[name] === "string") offer(value[name]);
      }
      for (const key of Object.keys(value).slice(0, 40)) {
        if (/refresh.?token|id.?token|template|invocation|prompt|message|conversation|claims|access_token|accessToken|secret/i.test(key)) continue;
        const child = value[key];
        if (child && typeof child === "object") inspect(child, depth + 1);
      }
    };
    try {
      const storeNames = nextStorageFirst++ % 2 ? ["sessionStorage", "localStorage"] : ["localStorage", "sessionStorage"];
      for (const name of storeNames) {
        try {
          const store = env[name], count = Math.min(Number(store?.length) || 0, 6_000);
          if (!count || typeof store.key !== "function" || typeof store.getItem !== "function") continue;
          const start = storageOffsets[name] % count, total = Math.min(count, 128);
          let processed = 0;
          for (let index = 0; index < total && remainingBytes > 0 && visited < 100; index++) {
            processed++;
            const key = store.key((start + index) % count);
            if (typeof key !== "string" || /refresh.?token|id.?token|m365copilot\.capture\.v1|template|invocation/i.test(key)) continue;
            const raw = store.getItem(key);
            if (typeof raw !== "string" || raw.length < 40 || raw.length > 131_072 || raw.length > remainingBytes) continue;
            remainingBytes -= raw.length;
            const parsed = (() => { try { return JSON.parse(raw); } catch { return raw; } })();
            inspect(parsed);
          }
          storageOffsets[name] = (start + processed) % count;
        } catch { /* Page storage can be disabled or inaccessible in a frame. */ }
      }
    } finally { scanningStorage = false; }
  }
  const controller = Object.freeze({read(selector) {
    const selected = accountSelection(selector);
    if (selected === null) return null;
    scanStorage();
    const at = time();
    if (!observerAvailable || at === null || pageOrigin(env) !== initialOrigin || captured && at < captured.capturedAt) {
      captured = null;
      accountCaptures.clear();
      state = "unavailable";
      return null;
    }
    const value = selected === undefined ? captured : accountCaptures.get(selected)?.candidate;
    if (!value) return null;
    if (at < value.capturedAt || at - value.capturedAt >= lifetime || value.expiresAt !== null && value.expiresAt <= at + 30_000) {
      if (selected !== undefined) accountCaptures.delete(selected);
      if (captured?.token === value.token) { captured = null; state = "expired"; }
      return null;
    }
    state = "ready";
    return {...value};
  }, status() {
    controller.read();
    return sessionStatus(state);
  }});
  try {
    Object.defineProperty(env, SESSION_ACCESSOR, {value: selector => controller.read(selector), writable: false, configurable: false, enumerable: false});
    if (!publishStatus(env, controller)) return unavailable;
  } catch { return unavailable; }
  installations.set(env, controller);

  try {
    const NativeWebSocket = env.WebSocket;
    if (typeof NativeWebSocket !== "function") throw new TypeError("WebSocket unavailable");
    const WrappedWebSocket = new Proxy(NativeWebSocket, {construct(target, args, newTarget) {
      // Construct first so validation cannot change native argument coercion,
      // exception behavior, socket arguments, or subclass/new.target semantics.
      const socket = Reflect.construct(target, args, newTarget);
      try {
        const origin = pageOrigin(env), at = time();
        const normalized = typeof socket.url === "string" ? socket.url : typeof args[0] === "string" ? args[0] : null;
        const candidate = origin && origin === initialOrigin && at !== null ? socketCredential(normalized, origin, at, env) : null;
        if (candidate && typeof socket.addEventListener === "function") {
          const socketGeneration = ++generation;
          socket.addEventListener("open", () => {
            // A created or failed socket is not proof of a usable Copilot session.
            // Recheck expiry and navigation when the connection actually opens.
            try {
              const openedAt = time();
              if (openedAt === null || pageOrigin(env) !== candidate.origin) return;
              const current = socketCredential(normalized, candidate.origin, openedAt, env);
              if (current) remember(current, socketGeneration);
            } catch { /* Credential observation must never affect the host socket. */ }
          }, {once: true});
        }
      } catch { /* Preserve the native socket when observation is unavailable. */ }
      return socket;
    }});
    env.WebSocket = WrappedWebSocket;
    observerAvailable = env.WebSocket === WrappedWebSocket;
  } catch { /* A browser policy can make the native constructor immutable. */ }

  try {
    const nativeFetch = env.fetch;
    if (typeof nativeFetch === "function") {
      const wrappedFetch = new Proxy(nativeFetch, {apply(target, thisArg, args) {
        // The returned native promise/exception is preserved exactly. Observe
        // headers only after calling native fetch so bodies are never consumed.
        const pending = Reflect.apply(target, thisArg, args);
        try {
          const input = args[0], init = args[1];
          if (init && Object.getOwnPropertyDescriptor(init, INTERNAL_REQUEST)?.value === true) return pending;
          const RequestType = env.Request || globalThis.Request;
          const isRequest = typeof RequestType === "function" && input instanceof RequestType;
          const raw = typeof input === "string" ? input : input instanceof URL ? input.href : isRequest ? input.url : null;
          if (!resourceRequest(raw, env)) return pending;
          const descriptor = init && Object.getOwnPropertyDescriptor(init, "headers");
          // Accessor/iterable user objects can have side effects; observing
          // ordinary native Headers, array pairs and data objects is sufficient.
          if (descriptor && !Object.hasOwn(descriptor, "value")) return pending;
          const headers = descriptor?.value !== undefined ? descriptor.value : isRequest ? input.headers : undefined;
          const token = authorizationToken(headers, env), at = time();
          const candidate = at !== null ? jwtCredential(token, initialOrigin, at, "fetch-header", env) : null;
          const requestGeneration = candidate ? ++generation : 0;
          if (candidate) Promise.resolve(pending).then(response => {
            try {
              const receivedAt = time();
              if (response?.ok && receivedAt !== null) remember(jwtCredential(token, initialOrigin, receivedAt, "fetch-header", env), requestGeneration);
            } catch { /* Preserve the host response even when observation fails. */ }
          }, () => {});
        } catch { /* Observation cannot alter the caller's promise or result. */ }
        return pending;
      }});
      env.fetch = wrappedFetch;
      observerAvailable ||= env.fetch === wrappedFetch;
    }
  } catch { /* Fetch can be immutable in the current browser context. */ }

  try {
    const proto = env.XMLHttpRequest?.prototype;
    if (proto && typeof proto.open === "function" && typeof proto.send === "function" && typeof proto.setRequestHeader === "function") {
      const requests = new WeakMap(), nativeOpen = proto.open, nativeHeader = proto.setRequestHeader, nativeSend = proto.send;
      const open = new Proxy(nativeOpen, {apply(target, thisArg, args) {
        const result = Reflect.apply(target, thisArg, args);
        requests.get(thisArg)?.cleanup?.();
        requests.set(thisArg, {url: typeof args[1] === "string" ? args[1] : args[1] instanceof URL ? args[1].href : null, authorization: ""});
        return result;
      }});
      const header = new Proxy(nativeHeader, {apply(target, thisArg, args) {
        const result = Reflect.apply(target, thisArg, args), request = requests.get(thisArg);
        if (request && typeof args[0] === "string" && args[0].toLowerCase() === "authorization" && typeof args[1] === "string") {
          request.authorization = request.authorization ? request.authorization + ", " + args[1] : args[1];
        }
        return result;
      }});
      const send = new Proxy(nativeSend, {apply(target, thisArg, args) {
        let cleanup;
        try {
          const request = requests.get(thisArg), at = time();
          request?.cleanup?.();
          const token = request && resourceRequest(request.url, env) ? authorizationToken({authorization: request.authorization}, env) : null;
          const candidate = at !== null ? jwtCredential(token, initialOrigin, at, "xhr-header", env) : null;
          const requestGeneration = candidate ? ++generation : 0;
          if (candidate && typeof thisArg.addEventListener === "function") {
            let active = true;
            const loaded = () => { try {
              const receivedAt = time();
              if (active && requests.get(thisArg) === request && thisArg.status >= 200 && thisArg.status < 300 && receivedAt !== null) remember(jwtCredential(token, initialOrigin, receivedAt, "xhr-header", env), requestGeneration);
            } catch { /* Never read the XHR response or request body. */ } };
            cleanup = () => {
              if (!active) return;
              active = false;
              try {
                thisArg.removeEventListener("load", loaded);
                for (const event of ["loadend", "abort", "error", "timeout"]) thisArg.removeEventListener(event, cleanup);
              } catch { /* Listener cleanup cannot affect native request results. */ }
              if (request.cleanup === cleanup) delete request.cleanup;
            };
            request.cleanup = cleanup;
            thisArg.addEventListener("load", loaded, {once: true});
            for (const event of ["loadend", "abort", "error", "timeout"]) thisArg.addEventListener(event, cleanup, {once: true});
          }
        } catch { /* Still call native send with unchanged arguments. */ }
        try { return Reflect.apply(target, thisArg, args); }
        catch (error) {
          try { cleanup?.(); } catch { /* Original exception wins. */ }
          throw error;
        }
      }});
      proto.open = open; proto.setRequestHeader = header; proto.send = send;
      observerAvailable ||= proto.open === open && proto.setRequestHeader === header && proto.send === send;
    }
  } catch { /* XHR may be absent or its prototype may be locked. */ }

  scanStorage(true);
  // One bounded scan per interval. Timer callbacks never make requests; Node
  // fixtures without browser timers do not gain a background process.
  try {
    if (typeof env.setInterval === "function") {
      const timer = env.setInterval(() => scanStorage(), 2_000);
      timer?.unref?.();
    }
  } catch { /* Read/status still performs bounded discovery without a timer. */ }
  return controller;
}
