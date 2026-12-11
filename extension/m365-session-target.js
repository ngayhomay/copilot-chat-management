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
      const endpoint = new URL(profile?.endpoint);
      const guid = "[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}";
      const chatPath = new RegExp("^/m365Copilot/Chathub(?:V2)?/" + guid + "@" + guid + "/?$", "i");
      if (profile && !Array.isArray(profile) && typeof profile.accessToken === "string" &&
          profile.accessToken.length >= 40 && profile.accessToken.length <= 16_384 &&
          profile.endpointConfirmed === true && profile.origin === origin &&
          ["websocket-url", "fetch-header", "xhr-header", "msal-cache"].includes(profile.tokenSource) &&
          Number.isFinite(capturedAt) && capturedAt <= at + 30_000 && at - capturedAt <= 300_000 &&
          endpoint.protocol === "wss:" && endpoint.hostname === "substrate.office.com" && !endpoint.port &&
          !endpoint.username && !endpoint.password && !endpoint.hash && chatPath.test(decodeURIComponent(endpoint.pathname)) &&
          ![...endpoint.searchParams.keys()].some(key => /token|authorization|cookie/i.test(key))) {
        return {supported: true, hasCapture: true};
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
