// Runs in each permitted MAIN-world frame. Return presence flags only: no
// credential, profile, URL, identity or chat content may reach the background.
// Keep this function self-contained because chrome.scripting serializes it.
export function probeM365SessionFrame() {
  let supported = false, origin;
  try {
    const page = new URL(location.href);
    supported = page.protocol === "https:" && !page.port && !page.username && !page.password &&
      ["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"].includes(page.hostname);
    origin = page.origin;
  } catch { /* An unavailable or unsupported frame cannot own M365 tools. */ }
  if (!supported) return {supported: false, hasCapture: false};
  try {
    const capture = typeof window.__ISC4_M365_SESSION__ === "function" ? window.__ISC4_M365_SESSION__() : null;
    if (capture && typeof capture.token === "string" && capture.token.length >= 40 && capture.token.length <= 16_384) {
      return {supported: true, hasCapture: true};
    }
  } catch { /* A missing/unavailable memory capture may have a companion fallback. */ }
  try {
    const raw = localStorage.getItem("m365copilot.capture.v1");
    if (typeof raw === "string" && raw.length <= 256_000) {
      const profile = JSON.parse(raw);
      const capturedAt = typeof profile?.capturedAt === "string" ? Date.parse(profile.capturedAt) : NaN;
      const at = Date.now();
      const guid = "[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}";
      const accountId = new RegExp("^" + guid + "$", "i");
      const chatPath = new RegExp("^/m365Copilot/Chathub(?:V2)?/(" + guid + ")@(" + guid + ")/?$", "i");
      const isRecord = value => value !== null && typeof value === "object" && !Array.isArray(value);
      const sourceAllowed = ["websocket-url", "fetch-header", "xhr-header", "msal-cache"].includes(profile?.tokenSource);
      if (isRecord(profile) && typeof profile.accessToken === "string" &&
          profile.accessToken.length >= 40 && profile.accessToken.length <= 16_384 &&
          profile.origin === origin && sourceAllowed && Number.isFinite(capturedAt) &&
          capturedAt <= at + 30_000 && at - capturedAt < 300_000) {
        // Socket metadata is optional for JWT captures. If present, validate it
        // before using the account hint; no URL leaves this frame.
        let socketAccount = null;
        if (profile.endpoint != null && profile.endpoint !== "") {
          const endpoint = new URL(profile.endpoint);
          const path = decodeURIComponent(endpoint.pathname).match(chatPath);
          if (endpoint.protocol !== "wss:" || !["substrate.office.com", "substrate.svc.cloud.microsoft"].includes(endpoint.hostname) ||
              endpoint.port || endpoint.username || endpoint.password || endpoint.hash || !path ||
              [...endpoint.searchParams.keys()].some(key => /token|authorization|cookie/i.test(key))) {
            return {supported: true, hasCapture: false};
          }
          socketAccount = {oid: path[1].toLowerCase(), tid: path[2].toLowerCase()};
        }
        const compactPart = /^[A-Za-z0-9_-]+$/;
        const decodeObject = part => {
          if (!compactPart.test(part)) return null;
          const base64 = part.replace(/-/g, "+").replace(/_/g, "/");
          const binary = atob(base64 + "=".repeat((4 - base64.length % 4) % 4));
          const parsed = JSON.parse(new TextDecoder().decode(Uint8Array.from(binary, character => character.charCodeAt(0))));
          return isRecord(parsed) ? parsed : null;
        };
        const storedClaims = isRecord(profile.claims) ? profile.claims : {};
        const same = (a, b) => typeof a === "string" && a.toLowerCase() === b;
        const claimsMatch = account =>
          (storedClaims.oid == null || same(storedClaims.oid, account.oid)) &&
          (storedClaims.tid == null || same(storedClaims.tid, account.tid));
        const audienceAllowed = value => (Array.isArray(value) ? value : [value]).some(audience =>
          typeof audience === "string" && ["https://substrate.office.com", "https://substrate.office.com/sydney",
            "https://substrate.svc.cloud.microsoft", "https://substrate.svc.cloud.microsoft/sydney"].includes(audience.toLowerCase().replace(/\/+$/, "")));
        const parts = profile.accessToken.split(".");
        if (parts.length === 3 && parts.every(part => compactPart.test(part))) {
          const jwt = decodeObject(parts[1]);
          const jwtAccount = jwt && typeof jwt.oid === "string" && typeof jwt.tid === "string"
            ? {oid: jwt.oid.toLowerCase(), tid: jwt.tid.toLowerCase()} : null;
          if (jwt && typeof jwt.oid === "string" && accountId.test(jwt.oid) && typeof jwt.tid === "string" && accountId.test(jwt.tid) &&
              audienceAllowed(jwt.aud) && typeof jwt.exp === "number" && Number.isFinite(jwt.exp * 1000) && jwt.exp * 1000 > at + 30_000 &&
              (jwt.nbf === undefined || typeof jwt.nbf === "number" && Number.isFinite(jwt.nbf) && jwt.nbf * 1000 <= at + 30_000) &&
              (!socketAccount || same(jwt.oid, socketAccount.oid) && same(jwt.tid, socketAccount.tid)) && claimsMatch(jwtAccount) &&
              (storedClaims.aud == null || audienceAllowed(storedClaims.aud)) &&
              (storedClaims.exp == null || Number(storedClaims.exp) * 1000 === jwt.exp * 1000)) {
            return {supported: true, hasCapture: true};
          }
        } else if (parts.length === 5 && parts[0] && parts.slice(2).every(part => compactPart.test(part)) &&
            profile.tokenSource === "websocket-url" && profile.endpointConfirmed === true && socketAccount && claimsMatch(socketAccount)) {
          const header = decodeObject(parts[0]);
          if (header && ["A128GCM", "A192GCM", "A256GCM", "A128CBC-HS256", "A192CBC-HS384", "A256CBC-HS512"].includes(header.enc) &&
              (header.alg === "dir" && parts[1] === "" || ["RSA-OAEP", "RSA-OAEP-256"].includes(header.alg) && compactPart.test(parts[1]))) {
            return {supported: true, hasCapture: true};
          }
        }
      }
    }
  } catch { /* Storage can be unavailable or the companion capture malformed. */ }
  return {supported: true, hasCapture: false};
}

export function chooseM365ManagementTarget(results) {
  const frames = (Array.isArray(results) ? results : []).filter(frame =>
    frame && !frame.error && Number.isSafeInteger(frame.frameId) && frame.frameId >= 0 && frame.result?.supported === true);
  const top = frames.find(frame => frame.frameId === 0);
  const captures = frames.filter(frame => frame.result.hasCapture === true);
  let chosen;
  if (top?.result.hasCapture === true) chosen = top;
  else if (captures.length === 1) chosen = captures[0];
  else if (captures.length > 1) {
    throw Object.assign(new Error("More than one M365 frame has a session capture. Open the intended Copilot chat in its own tab, then try again."), {code: "M365_SESSION_FRAME_AMBIGUOUS"});
  } else chosen = top;
  if (!chosen || typeof chosen.documentId !== "string" || !chosen.documentId) {
    throw Object.assign(new Error("The intended M365 document is unavailable. Reload the Copilot tab and try again."), {code: "M365_SESSION_FRAME_UNAVAILABLE"});
  }
  // A document ID pins this request to the probed document. A navigated frame
  // must fail injection instead of receiving tools for an older session hint.
  return {target: {documentIds: [chosen.documentId]}, embedded: chosen.frameId !== 0};
}
