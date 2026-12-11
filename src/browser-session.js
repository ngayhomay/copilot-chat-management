// Observe only a successfully opened native Copilot chat socket. Credentials
// stay in this page's memory and are read explicitly by the M365 history tools.
const SESSION_ACCESSOR = "__ISC4_M365_SESSION__";
const PAGE_HOSTS = new Set(["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"]);
const AUDIENCES = new Set(["https://substrate.office.com/sydney", "https://substrate.office.com"]);
const JWE_ENCRYPTION = new Set(["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"]);
const GUID = "[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}";
const CHAT_PATH = new RegExp("^/m365Copilot/Chathub(?:V2)?/(" + GUID + ")@(" + GUID + ")/?$", "i");
const COMPACT_PART = /^[A-Za-z0-9_-]+$/;
const installations = new WeakMap();
const isRecord = value => value !== null && typeof value === "object" && !Array.isArray(value);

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

function socketCredential(raw, origin, at, env) {
  if (typeof raw !== "string" || !raw || raw.length > 65_536) return null;
  try {
    const socket = new URL(raw);
    const path = decodeURIComponent(socket.pathname).match(CHAT_PATH);
    if (socket.protocol !== "wss:" || socket.hostname !== "substrate.office.com" || socket.port ||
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
  if ((typeof env !== "object" || env === null) && typeof env !== "function") return Object.freeze({read: () => null});
  const installed = installations.get(env);
  if (installed) return installed;
  const initialOrigin = pageOrigin(env);
  const empty = Object.freeze({read: () => null});
  if (!initialOrigin) return empty;
  const lifetime = typeof maxAgeMs === "number" && Number.isFinite(maxAgeMs) && maxAgeMs > 0 ? Math.min(maxAgeMs, 900_000) : 300_000;
  const time = () => { try { const value = now(); return Number.isFinite(value) ? value : null; } catch { return null; } };

  // The observer and the on-demand tools are separate bundles in the same page.
  // Reuse the first installation without adding a second native socket wrapper.
  const existing = Object.getOwnPropertyDescriptor(env, SESSION_ACCESSOR);
  if (existing && !existing.configurable) {
    const controller = typeof existing.value === "function" ? Object.freeze({read() {
      try {
        const value = existing.value();
        const at = time();
        if (!isRecord(value) || at === null || value.origin !== initialOrigin || pageOrigin(env) !== value.origin ||
            !Number.isFinite(value.capturedAt) || at < value.capturedAt || at - value.capturedAt >= lifetime ||
            value.expiresAt !== null && (!Number.isFinite(value.expiresAt) || value.expiresAt <= at + 30_000)) return null;
        return {...value};
      } catch { return null; }
    }}) : empty;
    installations.set(env, controller);
    return controller;
  }

  let captured = null;
  const controller = Object.freeze({read() {
    const at = time();
    if (!captured || at === null || pageOrigin(env) !== captured.origin || at < captured.capturedAt || at - captured.capturedAt >= lifetime ||
        captured.expiresAt !== null && captured.expiresAt <= at + 30_000) {
      captured = null;
      return null;
    }
    return {...captured};
  }});
  try {
    Object.defineProperty(env, SESSION_ACCESSOR, {value: () => controller.read(), writable: false, configurable: false, enumerable: false});
  } catch { return empty; }
  installations.set(env, controller);

  try {
    const NativeWebSocket = env.WebSocket;
    if (typeof NativeWebSocket !== "function") return controller;
    const WrappedWebSocket = new Proxy(NativeWebSocket, {construct(target, args, newTarget) {
      // Construct first so validation cannot change native argument coercion,
      // exception behavior, socket arguments, or subclass/new.target semantics.
      const socket = Reflect.construct(target, args, newTarget);
      try {
        const origin = pageOrigin(env), at = time();
        const normalized = typeof socket.url === "string" ? socket.url : typeof args[0] === "string" ? args[0] : null;
        const candidate = origin && origin === initialOrigin && at !== null ? socketCredential(normalized, origin, at, env) : null;
        if (candidate && typeof socket.addEventListener === "function") socket.addEventListener("open", () => {
          // A created or failed socket is not proof of a usable Copilot session.
          // Recheck expiry and navigation when the connection actually opens.
          try {
            const openedAt = time();
            if (openedAt === null || pageOrigin(env) !== candidate.origin) return;
            const current = socketCredential(normalized, candidate.origin, openedAt, env);
            if (current) captured = current;
          } catch { /* Credential observation must never affect the host socket. */ }
        }, {once: true});
      } catch { /* Preserve the native socket when observation is unavailable. */ }
      return socket;
    }});
    env.WebSocket = WrappedWebSocket;
  } catch { /* A browser policy can make the native constructor immutable. */ }
  return controller;
}
