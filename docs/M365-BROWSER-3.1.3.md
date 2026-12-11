# M365 browser session integration — 3.1.3

ISC4 now captures credentials from an already signed-in M365 Copilot browser tab. Reload the M365 tab after installing or updating the extension, open a chat, send a normal message, then choose **M365 history tools → Use browser session token**. The button validates the captured credential against the active account and checks it with history GET requests.

The extension includes its own capture module; a separate companion installation is optional. Existing M365 HTTP observation and typed MSAL-cache discovery remain available alongside the new socket capture.

## Upstream contract reviewed

The reference was [M365CopilotVSCode browser extension](https://github.com/cristiancastineiras/M365CopilotVSCode/tree/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser), package 4.1.0 at commit `a81c91c6509d4c020fc24ec64aaab67cba798771`. Its [package](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser/package.json) declares AGPL-3.0-only. ISC4's implementation is independently authored; upstream source is not bundled.

The upstream [interceptor](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser/entrypoints/interceptor.content.ts) observes WebSocket, fetch and XHR and scans browser token caches. Its page-local record uses `m365copilot.capture.v1`. The [CaptureStore contract](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/packages/core/src/capture.ts) includes `accessToken`, `tokenSource`, `claims`, `endpoint`, `endpointConfirmed`, `origin`, `capturedAt` and optional invocation data. The normalized downstream CopilotProfile omits `tokenSource` and `endpointConfirmed`; pasted/copied profiles therefore do not satisfy ISC4's compatibility import.

ISC4 uses the credential and validation fields only. Upstream background token storage, localhost forwarding, profile/token clipboard actions, chat-template retention and account reset are outside this integration.

## Implemented values and boundaries

| Value | ISC4 3.1.3 behavior |
|---|---|
| Version | `package.json`, `src/metadata.js`, and `extension/manifest.json`: `3.1.3` |
| Native entry | `m365-session.js`, MAIN world, `document_start`, `all_frames: true` |
| Supported page hosts | `m365.cloud.microsoft`, `copilot.cloud.microsoft`, `m365.microsoft.com`, `microsoft365.com`, `www.microsoft365.com`; HTTPS only |
| Socket endpoint | `wss://substrate.office.com/m365Copilot/Chathub/{oid}@{tid}` or `ChathubV2`; GUID account IDs; encoded `@` accepted |
| Socket credential | Exactly one `access_token` query parameter; token length 40–16,384 characters; capture after socket `open` |
| JWT resources | `https://substrate.office.com/sydney` or `https://substrate.office.com`; valid `exp`, `nbf`, and matching `oid`/`tid` |
| Validity margin | JWT expiry must be more than 30 seconds away; future `nbf` beyond 30 seconds is rejected |
| JWE | Compact direct (`dir`) or RSA-OAEP/RSA-OAEP-256 with supported AES-GCM/CBC-HMAC encryption headers; identity bound to the ChatHub path and current page account |
| Freshness | Import requires a capture no older than five minutes. An opaque imported credential keeps its original capture deadline; a read/import does not renew it |
| Native storage | Frame-local memory behind `__ISC4_M365_SESSION__()`; no credential write to browser or extension storage |
| Companion fallback | Explicit read of page-origin `m365copilot.capture.v1`; confirmed endpoint, matching origin/account, fresh timestamp and supported token format required |
| Companion sources | JWT: `websocket-url`, `fetch-header`, `xhr-header`, `msal-cache`; JWE: `websocket-url` only |
| Cache discovery | Requires an MSAL access-token credential type; companion key is excluded so explicit import cannot be bypassed |
| Frame routing | Probe returns only `supported` and `hasCapture`; prefer eligible top document or the sole eligible captured frame; reject ambiguity; inject by document ID |
| Authentication failure | HTTP/application 401 quarantines the token. An import/cache rescan cannot resurrect it; deletion is not replayed |
| Permissions | Existing host/API permissions; no broad Microsoft-domain, cookie, browsing-data, localhost or clipboard permissions added |

Both page capture and companion metadata are client-side observations. JWT signatures and JWE contents are not verified cryptographically by ISC4; Microsoft's history API decides whether the credential is accepted. A companion timestamp records the last changed capture record and can include a template change, so it is a freshness bound rather than proof of token issuance or expiry.

## Frame behavior and limits

Capture runs in each permitted M365 frame. The background receives presence flags and the Chrome document identifier, then starts the tools inside that same document. Tokens never move to the top frame or extension background. Companion routing hints are filtered for freshness, origin and protected endpoint before selection; core validation still runs independently.

The chosen frame must expose a resolvable active M365 account. Tools in a small or hidden iframe may be hard to access; opening the intended Copilot page in its own tab and reloading can help. Other Microsoft hosts from the upstream's broader match list are not enabled by this integration.

M365 API permissions, actual tenant behavior and account-wide history coverage remain unverified on a live tenant. Passing the sign-in check does not authorize or resume deletion. Existing selected-delete review/two-confirmation and prune/Accept workflows remain required.

## Verification

The native module tests cover JWT/JWE format, account/resource binding, expiry, original capture age, WebSocket constructor behavior and storage/network side effects. Core regressions cover explicit import, forged metadata, automatic-cache exclusion, account changes and 401 replay prevention. Frame tests cover metadata-only serialization, stale hints, ambiguity and document navigation.

The unpacked MV3 fixture uses real Chromium WebSocket handling with synthetic endpoints. It exercises JWT, JWE, same-origin iframe, cross-origin iframe and companion fallback through the shipped UI, checks GET-only history verification, and checks tokens/templates are absent from logs and extension storage. See [TEST-REPORT.md](../TEST-REPORT.md) and versioned evidence for final counts and commands.
