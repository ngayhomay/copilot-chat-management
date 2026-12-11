# M365 browser session integration — 3.1.4

ISC4 captures credentials from an already signed-in M365 Copilot browser tab. Reload the M365 tab after installing or updating the extension, open a chat and send a normal message. In **M365 history tools**, read **Browser session status** or choose **Check session status (local only)**. This local check does not import a credential or send API requests. Choose **Use browser session token** explicitly to validate the captured credential against the active account and check it with history GET requests.

The extension includes its own capture module; a separate companion installation is optional. Existing M365 HTTP observation and typed MSAL-cache discovery remain available alongside the new socket capture.

This document keeps its original path for existing links. The implementation contract below describes 3.1.4; the linked 3.1.3 verification remains historical.

## Upstream contract reviewed

The reference was [M365CopilotVSCode browser extension](https://github.com/cristiancastineiras/M365CopilotVSCode/tree/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser), package 4.1.0 at commit `a81c91c6509d4c020fc24ec64aaab67cba798771`. Its [package](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser/package.json) declares AGPL-3.0-only. ISC4's implementation is independently authored; upstream source is not bundled.

The upstream [interceptor](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/extensiones/browser/entrypoints/interceptor.content.ts) observes WebSocket, fetch and XHR and scans browser token caches. Its page-local record uses `m365copilot.capture.v1`. The [CaptureStore contract](https://github.com/cristiancastineiras/M365CopilotVSCode/blob/a81c91c6509d4c020fc24ec64aaab67cba798771/packages/core/src/capture.ts) includes `accessToken`, `tokenSource`, `claims`, `endpoint`, `endpointConfirmed`, `origin`, `capturedAt` and optional invocation data. The normalized downstream CopilotProfile omits `tokenSource` and `endpointConfirmed`; pasted/copied profiles therefore do not satisfy ISC4's compatibility import.

ISC4 uses the credential and validation fields only. Upstream background token storage, localhost forwarding, profile/token clipboard actions, chat-template retention and account reset are outside this integration.

## Implemented values and boundaries

| Value | ISC4 3.1.4 behavior |
|---|---|
| Version | `package.json`, `src/metadata.js`, and `extension/manifest.json`: `3.1.4` |
| Native entry | `m365-session.js`, MAIN world, `document_start`, `all_frames: true` |
| Supported page hosts | `m365.cloud.microsoft`, `copilot.cloud.microsoft`, `m365.microsoft.com`, `microsoft365.com`, `www.microsoft365.com`; HTTPS only |
| Socket endpoint | `wss://substrate.office.com/m365Copilot/Chathub/{oid}@{tid}` or `ChathubV2`; GUID account IDs; encoded `@` accepted |
| Socket credential | Exactly one `access_token` query parameter; token length 40–16,384 characters; capture after socket `open` |
| JWT resources | `https://substrate.office.com/sydney` or `https://substrate.office.com`; valid `exp`, `nbf`, and matching `oid`/`tid` |
| Validity margin | JWT expiry must be more than 30 seconds away; future `nbf` beyond 30 seconds is rejected |
| JWE | Compact direct (`dir`) or RSA-OAEP/RSA-OAEP-256 with supported AES-GCM/CBC-HMAC encryption headers; identity bound to the ChatHub path and current page account |
| Freshness | Import requires a capture no older than five minutes. An opaque imported credential keeps its original capture deadline; a read/import does not renew it |
| Native storage | Frame-local memory behind `__ISC4_M365_SESSION__()`; no credential write to browser or extension storage |
| Local status | Allowlisted state, source and error code; no token, socket URL, claims, account/tenant IDs or chat content |
| Explicit use | A local ready status does not import a credential or establish API acceptance; **Use browser session token** remains a separate action |
| Companion fallback | Explicit read of page-origin `m365copilot.capture.v1`; confirmed endpoint, matching origin/account, fresh timestamp and supported token format required |
| Companion sources | JWT: `websocket-url`, `fetch-header`, `xhr-header`, `msal-cache`; JWE: `websocket-url` only |
| Cache discovery | Requires an MSAL access-token credential type; companion key is excluded so explicit import cannot be bypassed |
| Frame routing | Probe returns only `supported` and `hasCapture`; prefer eligible top document or the sole eligible captured frame; reject ambiguity; inject by document ID |
| Authentication failure | HTTP/application 401 quarantines the token. Status refresh, import/cache rescan or switching away from and back to the account cannot resurrect it in the current tools session; deletion is not replayed |
| Permissions | Existing host/API permissions; no broad Microsoft-domain, cookie, browsing-data, localhost or clipboard permissions added |

Both page capture and companion metadata are client-side observations. JWT signatures and JWE contents are not verified cryptographically by ISC4; Microsoft's history API decides whether the credential is accepted. A companion timestamp records the last changed capture record and can include a template change, so it is a freshness bound rather than proof of token issuance or expiry.

## Local status and recovery

**Check session status (local only)** repeats local capture, origin, endpoint, account and validity checks. It does not import a credential, renew capture age, clear quarantine, issue a token or contact Microsoft. The **Browser session status** row uses these states:

| State | Meaning and next action |
|---|---|
| `waiting` | No usable capture is available yet. Reload M365, then open/send chat normally to establish a new ChatHub socket. |
| `ready` | A capture passed the local checks for the active account. Use **Use browser session token** to request API verification. |
| `expired` | The original capture age or token validity window is no longer acceptable. Establish a new socket, then check and explicitly use the session again. |
| `unavailable` | The capture cannot be read in this document. Reload the intended M365 page and reopen history tools. |
| `rejected` | The API already rejected this token. Refreshing status or reimporting does not make it usable; complete sign-in/access recovery and obtain a fresh session. |
| `account-unverified` / `account-mismatch` | The active account is unresolved or differs from the captured session. Resolve the intended account before using a session. |
| `invalid` | The observed session does not satisfy the required capture metadata or token format. Reload the supported M365 page and establish a fresh chat connection. |

A successful read-only API verification reports that request was accepted. It does not turn `ready` into proof of continuing access, complete history, write permission or permission to delete. Account changes, missing/ambiguous identity, expiry and API rejection still block later requests.

After the five-minute capture window or a 401, reload the M365 page and open/send chat normally so a new ChatHub connection can be observed. Sending another message through the old socket does not guarantee another capture. Reloading also does not guarantee Microsoft issues a different credential; a rejected token remains blocked in the current tools session. Check status again, then choose **Use browser session token** explicitly. Nothing imports automatically or resumes a stopped deletion. A delayed connection from an older socket cannot replace a newer successful capture.

## Frame behavior and limits

Capture runs in each permitted M365 frame. The background receives presence flags and the Chrome document identifier, then starts the tools inside that same document. Tokens never move to the top frame or extension background. Companion routing hints are filtered for freshness, origin and protected endpoint before selection; core validation still runs independently.

The chosen frame must expose a resolvable active M365 account. Tools in a small or hidden iframe may be hard to access; opening the intended Copilot page in its own tab and reloading can help. Other Microsoft hosts from the upstream's broader match list are not enabled by this integration.

M365 API permissions, actual tenant behavior and account-wide history coverage remain unverified on a live tenant. Passing the sign-in check does not authorize or resume deletion. Existing selected-delete review/two-confirmation and prune/Accept workflows remain required.

## Verification

The native module tests cover JWT/JWE format, account/resource binding, expiry, original capture age, WebSocket constructor behavior and storage/network side effects. Core regressions cover explicit import, forged metadata, automatic-cache exclusion, account changes and 401 replay prevention. Frame tests cover metadata-only serialization, stale hints, ambiguity and document navigation.

The unpacked MV3 fixture uses real Chromium WebSocket handling with synthetic endpoints. It exercises JWT, JWE, same-origin iframe, cross-origin iframe and companion fallback through the shipped UI, checks GET-only history verification, and checks tokens/templates are absent from logs and extension storage. See [TEST-REPORT.md](../TEST-REPORT.md) and versioned evidence for final counts and commands.

Historical 3.1.3 was merged at `b8e551ff29f9bfb188a6867180ab8eb9d11dc163`. Its [main CI run](https://github.com/ngayhomay/copilot-chat-management/actions/runs/48729506596) passed and produced the [verified CI artifact](https://github.com/ngayhomay/copilot-chat-management/actions/runs/48729506596/artifacts/16493866985). That artifact contains 3.1.3, requires GitHub access and is subject to retention; it is not the current 3.1.4 package or a published release. These historical results do not validate 3.1.4 or a live tenant.

## Live-tenant read-only acceptance — NOT RUN

Status: **NOT RUN**. An authenticated tenant has not been used for this acceptance check. Run it only in the intended signed-in M365 browser; synthetic test results cannot fill these rows.

| Check | Expected result | Observed |
|---|---|---|
| Install/update | Installed version is 3.1.4; extension and M365 page have both been reloaded. | NOT RUN |
| New chat connection | Open/send a normal chat, open history tools and run **Check session status (local only)**; local status becomes `ready` for the active account without an API check. | NOT RUN |
| Explicit API verification | Choose **Use browser session token** once; read-only verification reports accepted or a sanitized failure code. A local `ready` state alone does not pass this check. | NOT RUN |
| Capture expiry and recovery | After the five-minute capture window with no new connection, local status no longer treats that capture as ready. Reload M365 and establish a new socket, then check status and explicitly verify again. | NOT RUN |
| Account/rejection handling | If the active account becomes unresolved/changes or a 401 occurs naturally, requests stop. Local refresh does not remove rejection or resume work; resolve sign-in/access before obtaining and explicitly verifying a fresh session. | NOT RUN |
| Read-only scope | No Delete selected, Prune all, account reset or automatic retry/write is invoked by the checklist. | NOT RUN |

Record only the date, extension/browser versions, local state and overall API verification result or allowlisted error code. Do not attach credentials, cookies, socket URLs, claims, account/tenant IDs, network logs, screenshots containing identities or chat content. Stop at an access/policy denial; record the result without probing around it. Keep this checklist marked NOT RUN until actual observations exist.
