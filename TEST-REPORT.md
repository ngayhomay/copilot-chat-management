# ISC4 Chat Exporter 3.2.0 — 2026-12-14

- Built the primary extension on Windows with Bun 1.4.3 and a frozen lockfile. Packaging verified all 12 ZIP entries. Seven release integrity tests passed.
- The Node suite passed, including 13 Microsoft OAuth cases with simulated consent and Graph responses.
- `uv run --offline tests/extension_checks.py --channel msedge` and `--channel chromium` passed on Edge 159 and Chromium 145. The tests use the unpacked MV3 build, a temporary browser profile and synthetic pages. They check setup, sign-in with a simulated consent response, profile verification, disconnect, visible Copilot capture, search, export, backup and Notion workflows. The tests capture desktop and narrow layouts in `tests/browser-evidence/current/`.
- A real work or school sign-in, current Copilot tenant markup and live Notion writes remain unverified. See [manual test steps](HUONG-DAN-VI.txt). The older reports below refer to different product versions.

# ISC4 Chat Exporter 3.1.5 — Edge root pages and session discovery

## Historical verification — 2026-12-11

- Frozen Bun 1.4.3 build passed. Package, runtime, manifest and generated
  userscript/extension agree on 3.1.5; JS/TXT copies are byte-identical.
- `node --test --test-reporter=tap tests/*.test.cjs`: **350/350 passed**,
  zero failures, cancellations or skips, Node 25.9.0 on Windows.
- `uv run python -m unittest discover -s tests -p test_release.py`: **6/6 passed**.
- `uv run tests/browser_225.py`: **35/35 M365 compatibility scenarios passed**.
- `uv run tests/extension_checks.py`: **45/45 unpacked-MV3/export checks passed
  on each of Chromium 145.0.7632.6 and Edge 158.0.4370.61**. For Edge use
  `ISC4_BROWSER_CHANNEL=msedge`. Each run requires a real extension background
  service worker and a disposable browser profile.
- `uv run tests/userscript_session_checks.py`: **8/8 generated-userscript runtime
  checks passed on each of the same Chromium and Edge versions**. The fixture
  supplies raw MAIN-world execution at document_start on the five exact M365
  root hosts; it respects the top-document-only metadata. It does not automate
  Tampermonkey installation, which remains **NOT RUN**.
- Root/locale-root conversations capture rendered messages; empty root/portal
  shells offer separate tools without modifying the library. Popup coverage
  uses the real popup module/background RPC with a fixture for active-tab query
  and window close; native browser toolbar interaction is not automated.
- Native discovery covers successful fetch/XHR resource headers and bounded
  raw/named JWT cache entries, Office/cloud Substrate aliases, multiple accounts,
  wrong resource/account/failed response rejection, and original capture age.
  Dedicated tests verify native argument/promise/error behavior, XHR abort/reuse
  cleanup, storage cursor progress and alternating store priority. Opaque JWE
  remains bound to a successful protected ChatHub socket.
- Strict CSP/Trusted Types keep the shipped opener and dialog fixed, styled and
  usable via constructable shadow stylesheets. Screenshots were visually checked.
  The direct-userscript fixture verifies that connect-src rejection is preserved,
  without rerouting a request. CSS fallback is also covered by module tests.
- Readiness refresh does not import credentials or call history APIs. Explicit
  same-account imports run GET-only verification. Quarantine/account guards and
  expiry recovery remain enforced; a controlled Date.now offset tests the original
  five-minute deadline without a real wait. Repeated tokens and ISC4's own
  requests cannot extend capture age. Diagnostics/status/logs and extension
  storage contain no synthetic credential or private template.
- Syntax, whitespace, build fingerprints, independent source review and packaging
  integrity are checked before delivery. Detailed packaging results are recorded
  with local task evidence and `dist/SHA256SUMS.txt`; no release is published.
- [Live-tenant acceptance](docs/M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run)
  remains **NOT RUN**. No personal browser profile or live tenant was accessed.
  Microsoft acceptance and actual tenant history completeness remain unverified.

Versioned safe summaries: `tests/release-evidence/3.1.5/`. Detailed local logs,
screenshots and checkpoint remain in ignored `.task-state/` and
`tests/browser-evidence/current/`. Historical counts below retain their original
versions and do not substitute for current validation.

# Historical 3.1.4 — M365 session status and recovery

## Verification — 2026-12-11

- Frozen Bun 1.4.3 build passed; package, runtime, manifest and generated
  userscript/extension versions agree on 3.1.4. JS/TXT are byte-identical.
- `node --test --test-reporter=tap tests/*.test.cjs`: **318/318 passed**,
  zero failures, cancellations or skips; Node 25.9.0 on Windows.
- `uv run python -m unittest discover -s tests -p test_release.py`: **6/6 passed**.
- `uv run tests/browser_225.py`: **35/35 M365 compatibility scenarios passed**.
- `uv run tests/extension_checks.py`: **35/35 real unpacked-MV3/export checks
  passed**, including eight M365 cases: JWT, JWE, same-origin iframe,
  cross-origin iframe, companion, waiting, expiry and explicit 401 recovery.
- Local session readiness and refresh make no API request and do not import a
  credential. The real Chromium fixture advances time to verify native expiry
  and proves 401 -> quarantine -> new socket -> local ready -> explicit import
  -> successful GET-only verification. Status/diagnostics omit credentials and
  account IDs; logs/extension storage omit credentials and private templates.
- Native module tests: **19 passed**, including safe immutable status, repeated
  bundles, expiry retention, delayed-open ordering and native socket semantics.
  Status/core tests: **6 passed**, including independent validation of forged
  hints, stale companion data, zero import/network and guard invalidation.
- Lifecycle regressions preserve quarantine across A -> B -> A switches and
  require a later successful host request to revalidate a rejected credential.
  Loss/ambiguity of an established active identity suspends requests, discards
  in-flight responses and invalidates deletion guards. A final synchronous
  account check blocks deletion before POST if identity changes after auth.
- The original five-minute opaque deadline is preserved. API reads, status
  refresh, repeated import and another message on the same socket do not renew
  capture. Existing typed MSAL discovery and sign-in checks remain available.
- Syntax and whitespace checks passed. Packaging verified **136 ZIP entries
  and four release assets**, including build fingerprints, generated versions,
  inventories and download checksums. It does not publish a GitHub release.
  Final details are saved in local evidence and `dist/SHA256SUMS.txt`.
- [Live-tenant acceptance](docs/M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run)
  remains **NOT RUN**. All API/socket fixtures are synthetic. No real token was
  read or sent, no live provider/Notion write or history deletion was performed,
  and actual tenant acceptance/history completeness remain unverified.

Versioned summaries: `tests/release-evidence/3.1.4/`. Detailed local evidence:
ignored `.task-state/m365-browser-session-import/` and
`tests/browser-evidence/current/`. Native source and lifecycle/status changes
received independent agent review; no blocking finding remains.

## Historical 3.1.3 — M365 browser session integration

### Verification — 2026-12-11

- Pinned Bun 1.4.3 Windows build binary verified against its GitHub release
  SHA-256, then frozen-lockfile install and build passed. Package, runtime,
  manifest, generated userscript and extension agree on 3.1.3.
- `node --test --test-reporter=tap tests/*.test.cjs`: **300/300 passed**,
  no failures, cancellations or skips; Node 25.9.0 on Windows.
- `uv run python -m unittest discover -s tests -p test_release.py`:
  **6/6 passed**, including rejection of missing native capture build evidence.
- `uv run tests/extension_checks.py`: **32/32 real unpacked-MV3/export checks
  passed** after the final source build. Five M365 cases exercise native JWT,
  native JWE, same-origin iframe, cross-origin iframe and companion fallback.
  Each UI import performs GetChats/GetConversation GETs only; tokens and chat
  templates are absent from logs and extension storage. Page storage stays
  unchanged by capture/import.
- `uv run tests/browser_225.py`: **35/35 M365 compatibility scenarios passed**.
  Existing deletion/prune/archive behavior remains covered by synthetic APIs.
- Native observer regressions cover scope/account/expiry/JWE validation,
  encoded account paths, constructor/subclass preservation, original freshness,
  no token persistence or forwarding. Frame regressions cover stale companion
  hints, ambiguity, metadata-only results and navigation-pinned injection.
- Core regressions cover explicit native/companion import, independent forged
  metadata validation, typed MSAL cache discovery, companion-cache exclusion,
  account changes, original opaque capture time and rejected-token replay.
- Generated userscript syntax and extension syntax checks passed; JS/TXT copies
  are byte-identical. `uv run scripts/package-release.py` verified **132 ZIP
  entries and four release assets**, including the native capture bundle.
  Packaging does not publish a release.
- Donor source reviewed at `a81c91c6509d4c020fc24ec64aaab67cba798771`.
  Native capture is independently authored ISC4 code; upstream AGPL source
  is not bundled. See [the integration record](docs/M365-BROWSER-3.1.3.md).
- All M365 sockets, credentials, provider APIs and Notion writes in tests are
  synthetic. No live tenant token was read, exported or sent; live API behavior
  and account-wide history completeness are not verified.

Versioned summaries: `tests/release-evidence/3.1.3/`. Detailed local logs,
downloads and screenshots: ignored `tests/browser-evidence/current/` and
the local task checkpoint directory.

## Historical 3.1.2 — migration audit, 2026-11-30

- `bun install --frozen-lockfile` with Bun 1.4.3: passed. Build checks package,
  runtime and manifest version 3.1.2 before generating the extension/JS/TXT pair.
- `node --test --test-reporter=spec tests/*.test.cjs`: **262/262 passed**,
  no failures, cancellations or skips; Node 25.9.0 on Windows. This includes
  real Chromium fixtures for 16 providers and the ChatGPT structural variants.
- `python -m unittest discover -s tests -p test_release.py`: **5/5 passed**.
  Temporary builds verify rejection of stale source/output, added files,
  invalid version, missing evidence, unsafe paths and invalid checksums.
- `uv run tests/extension_checks.py`: **27 real unpacked-MV3/export checks passed**.
  The new fixture proves explicit visible-only capture does not use a cached
  API response; automatic passive response handling is separately exercised
  with a Claude fixture. Existing selection, persisted library, Notion review,
  DOCX/PNG/ZIP/PDF and 390/1440 light/dark layout checks remain covered.
- `uv run tests/browser_225.py`: **35/35 M365 compatibility scenarios passed**.
  Runner and result filename now derive version from package.json.
- New module regressions cover navigation before save, ChatGPT identity mismatch,
  metadata-only recapture, snapshot hash collisions, reuse of pre-upgrade v1 IDs,
  corrupt library preservation and nested-collection provenance/deduplication.
- M365 protocol/archive/delete/prune/report cores have no source changes relative
  to the tracked 2.3 baseline. API/storage/deletion traffic in tests is synthetic;
  this audit made no live Notion writes or provider-history deletions.
- Prior results below are historical. This run does not revalidate prior private
  Notion credentials or claim live provider/tenant/API stability.

Versioned summaries: `tests/release-evidence/3.1.2/`. Local detailed logs, exports
and screenshots are under ignored `tests/browser-evidence/current/`.

## Historical 3.1.1 — automatic capture / simplified Notion

## 3.1.1 verification

-254/254 module tests passed;26 real unpacked-MV3/export scenarios and35/35 M365
  compatibility browser scenarios passed. Syntax/diff checks exited0.
- RED before fix: main Capture failed on a zero-message DOM shell despite a valid
  conversation API;parser rejected the whole chat for image-pointer/thinking/tool
  and unknown content. GREEN afterward:main Capture auto-loads ChatGPT;explicit
  visible-only mode remains separate;401 does not save a partial fallback.
- Unsupported or unresolved content is marked in readable output with raw retained
  in library backup,not silently discarded. This does not prove binary asset download.
- Notion network fixture verifies valid token +404 destination cannot preview/write,
  restoring access permits exactly one confirmed POST,disconnect blocks preview,
  lock persists,unknown outcomes are never replayed. Async tests await completion
  before changing mock permission state;no timing sleeps introduced.
- Live read-only Notion checks:GET users/me200 and destination metadata404.
  No real write,permission change or secret persistence in project artifacts.
- Simplified panel captured1440/390 light/dark and inspected;no horizontal overflow.
- Private ChatGPT account remains unobserved;no claim the exact private URL is
  live-verified. LSP tools unavailable;syntax/runtime and browser checks used.

## Historical 3.1.0 verification

## 3.1.0 verification

-251/251 module tests,24 real unpacked-MV3/export checks,35/35 M365 scenarios pass.
- Final same-client token invariant adds one regression:46/46 Notion tests passed
  after that change and24 MV3/export checks reran clean. Full suite has252 tests;
  unchanged tests were not rerun after that final isolated client-lifetime fix.
- New loader scenario has main,iframe and zero DOM message selectors. Explicit
  session-backed GET returns current conversation; branch labels and raw retained.
- Loader rejects route navigation/identity mismatch/HTTP failures without retry;
  authorization/device values are not returned. Hidden root does not invalidate
  active branch; other unsupported formats fail closed.
- Notion validates connection,preflights parent before preview,no POST on failures;
  locked parent persists,disconnect retains it,changed account blocks create.
- Captured desktop/mobile light/dark connection panels,inspected rendered controls.
- Synthetic provider/auth responses only;no live ChatGPT compatibility proof and
  no real Notion writes. LSP daemon unreachable;syntax/runtime checks used instead.

## Historical 3.0.2 ChatGPT turn capture

## 3.0.2 verification

-242/242 module tests passed; provider browser test now covers18 structural
  fixtures (original16 plus ChatGPT turn-role and content-unit variants).
- New variants failed before selector correction and passed afterward; stable
  turn/selection IDs and exclusion of sidebar/control/hidden content checked.
-20 real unpacked-MV3/export fixture scenarios passed, including data-turn
  capture and downloading structural diagnostics without conversation text/URL.
- Diagnose control captured at1440/390 widths in light/dark; live signed-in
  ChatGPT conversation remains unverified, not inferred from fixture success.
- M365 regression was rerun on3.0.2:35/35 passed; this patch changes provider
  capture, diagnostics and version metadata, not M365 management or Notion connection.
- JavaScript/Python language servers are unavailable in this environment;
  runtime syntax and browser/regression checks are used, not claimed typechecks.

## Historical 3.0.1 capture/Notion correction

## Current patch verification

- Full module suite:242/242 passed. Real unpacked-MV3 fixture checks:18 passed.
  M365 compatibility:35/35 passed. No live provider or Notion content write.
- Reproduced browser mechanism: a collector exception can leave an injection
  result without `result`; the previous parser then emitted the schema error.
  Structured collector error envelopes now preserve the actual cause; absent
  main-frame results have a capture-specific actionable error.
- DOM collector now uses ISOLATED world. ChatGPT fixture with restrictive CSP/
  TrustedTypes, empty/loading content and overwritten page helpers passed.
  CSP alone did not reproduce the user's failure, so it is not claimed as cause.
- Session Notion scan request/response logic passed mocked same-origin tests;
  picker rendering passed a synthetic sanitized-RPC fixture. Private endpoint
  compatibility on the user's signed-in session is unverified because browser
  attach was not enabled. Do not interpret it as live profile-scan proof.
- Official Notion MCP OAuth succeeded in OmO; connected status reported67 tools.
  Read-only discovery fetched `notion://docs/memory` and verified account/workspace.
  No memory recall/save/import, page/database creation or persistent guidance write.
- BrowserSkill CLI/daemon installed after resolving missing PowerShell hash
  module; Edge extension registration awaits user enable. User chose not to enable
  now; no live browser tab was controlled.
- Current userscript version3.0.1. Reload unpacked extension and refresh target
  tabs; file-on-disk edits alone do not update an already loaded extension worker.

## Historical local3.0.0 verification

## Current implementation

- `bun install --frozen-lockfile --no-save`: dependency integrity/lock consistency passed. KaTeX0.19.1 is bundled offline; its MIT license is in `licenses/`.
- `bun run build` through the session's Bun1.4.3 runtime: MV3 extension and M365 compatibility userscript built successfully. The userscript is306,788 bytes; extension bundles add trusted workspace/background and offline math renderer.
- `node --test tests/*.test.cjs`: **239/239 passed**, zero failed/cancelled, including existing M365 contracts, document/library, export, official Notion wire fixtures, provider API normalization and real Chromium fixtures for16 DOM adapters.
- `uv run tests/extension_checks.py`: **15 real unpacked-MV3/export checks passed** on Chromium145.0.7632.6 with a temporary profile and synthetic provider pages. Covers trusted background capture, message selection, Markdown/DOCX/PNG/JSON/assets downloads, actual Chromium PDF bytes, persistence, ordered merge, Notion destination preview, inert HTML import and passive same-conversation API capture.
- `uv run tests/browser_225.py`: **35/35 M365 compatibility browser scenarios passed** with synthetic API/storage; no tenant access or real deletion.
- Workspace screenshots at390/1440 widths under light/dark are in `tests/browser-evidence/current/isc4/`; generated PDF/PNG/DOCX/ZIP samples are beside them. They were inspected, not inferred from count alone.
- `uv run scripts/package-release.py`: verified94 full-package entries and4 download assets, including installable extension ZIP and JS/TXT equality. Current scripts/extension/src/licenses are packaged; supplied4.5.1, historical source and old2.x screenshots/logs are excluded. Version3.0 evidence summaries are under `tests/release-evidence/3.0.0/`.
- LSP executables remain unavailable. No static type-check or live provider-stability claim is made.
- Gate review found two cross-module handoff defects not covered by the earlier suite: recapture opened the original ID, and Notion unknown-write status was lost in RPC/UI. Saved IDs now propagate to capture/import/combine/read callers, and the Notion create dialog/status explicitly warns that a page may exist before a new send. New module and real-workspace regressions pass; no real Notion write was made.
- Final independent gate: APPROVE after focused regression checks of both fixes in source and rebuilt bundles. This is a local handoff; no3.0 GitHub release or browser-store publication was performed.

## Fidelity and scope

DOM capture is visible-only; passive read-response snapshots can provide API-response scope only for recognized envelopes matched to the current route. No new adapter claims full account history, active pagination or hidden reasoning recovery. Browser fixtures prove parser/injection contracts, not every production site build.

HTML/PDF math uses offline native MathML; DOCX and PNG retain TeX. Remote images remain links in styled HTML/DOCX, while explicit asset ZIP can download image bytes after permission. DOCX nested Markdown is flattened; PNG is a bounded text snapshot and rejects oversized canvases. Print / Save as PDF opens the local browser dialog, not an automatic PDF download button.

Notion unit tests mock official HTTP requests. Extension UI tests verify review before send; no real token, Notion write, tenant capture or delete was performed. No third-party PDF service, telemetry, commercial entitlement code or SaveAI asset is shipped.

## Reproduce current version

```sh
bun install --frozen-lockfile
bun run build
node --test tests/*.test.cjs
uv run --with playwright==1.58.0 playwright install chromium
uv run tests/extension_checks.py
uv run tests/browser_225.py
uv run scripts/package-release.py
```

## Historical validation - 2.3.0

## Current release verification

- Direct `Bun.build` via `scripts/build.js`: passed; one browser IIFE, 399,409 bytes, no external runtime dependencies.
- `node --check M365-Copilot-Exporter-2.3.0.user.js`: passed.
- `node --test tests/*.test.cjs`: **170/170 passed**, zero failures, cancellations or skips, Node v25.9.0.
- `uv run tests/browser_225.py` with `CHROMIUM_EXECUTABLE` pointing at installed Chrome: **35/35 passed in one complete run**, Chrome 151.0.7922.71, Playwright 1.58.0.
- `uv run tests/visual_check.py`: 16 captures covering history, prune confirmation, selected review and archive at 390/1440 widths under light/dark media; no document overflow, page errors or delete requests. Existing UI explicitly uses a light color scheme; dark media does not add a dark theme.
- `uv run scripts/package-release.py`: ZIP inventory, entry readback, JS/TXT byte equality and version agreement passed. Repeated packaging produced identical bytes for identical inputs.
- `tests/browser-evidence/current/results-2.3.0.json` and `visual-results.json` are generated local evidence; selected sanitized summaries are kept under `tests/release-evidence/2.3.0/` for public verification.
- All browser accounts, storage, credentials, API responses and delete outcomes were simulated. External requests were blocked. No live tenant was accessed or deleted.
- TypeScript/Python/YAML LSP executables are not installed. Syntax and executable checks passed; no static type-check claim is made.
- Visual inspection found a pre-existing global mobile table selector affecting selected-delete review. The selector is now scoped to the history table and selected-review rows stack on narrow screens; recaptured controls are visible without horizontal scrolling. No deletion behavior changed.
- Git whitespace checking reports four single-space context lines in the supplied historical `CHANGES-2.2.4-to-2.2.5.diff`. That evidence file is retained byte-for-byte; current source/doc/test changes have no whitespace findings.
- Gate review reproduced a historical selected-delete race: Stop during final asynchronous authentication could still dispatch one POST. Two real-module regressions failed before the fix. Cancellation is now passed to the protocol dispatch boundary; direct/backup integration and built-browser cases both pass with zero POSTs and targets reported not attempted.

## Architecture regression coverage

Logic tests import real modules directly, without VM evaluation or generated-source slicing. Removed reviewed-prune modes are rejected by DeleteCore; QuickPruneCore owns their replacement behavior. The former implementation-byte-equality assertion is replaced by observable frozen-target and fresh-read behavior. Existing backup, review threshold, two confirmations, content-change, identity, auth, paging, redaction and archive-integrity checks remain.

Browser tests exercise the complete built userscript, including 46 known IDs with one Accept, zero content reads and zero backup downloads; cancellation and uncertain POSTs; selected deletion with review and backup; export ZIP relative links; import read-only behavior; and profile diagnostics. Current fixture imports are explicit, and obsolete unselected reviewed-prune browser cases were removed.

## Reproduce

```sh
bun run build
node --check M365-Copilot-Exporter-2.3.0.user.js
node --test tests/*.test.cjs
uv run --with playwright==1.58.0 playwright install chromium
uv run tests/browser_225.py
uv run tests/visual_check.py
uv run scripts/package-release.py
```

Use `CHROMIUM_EXECUTABLE` for an installed browser. Focused `CASE_NAME`, `CASE_START` or `CASE_LIMIT` runs do not replace the full release suite. An empty selection fails. CI repeats the build, logic, browser and package checks on Ubuntu; its actual status must be read from GitHub, not inferred from local results.

The first GitHub run passed build and all 170 logic tests, then failed browser
installation because `ubuntu-latest` selected Ubuntu 26.04, unsupported by the
pinned Playwright 1.58.0. CI is pinned to supported Ubuntu 24.04; this changes
only the verification environment, not userscript behavior.

## Historical local 2.2.6 preparation

## Current verification on Windows

- `uv run source/build.py` and `node --check M365-Copilot-Exporter-2.2.6.user.js`: passed.
- `node --test tests/*.test.cjs`: 167/167 passed, zero failures, skips or cancellations, Node v25.9.0.
- `CHROMIUM_EXECUTABLE="C:/Program Files/Google/Chrome/Application/chrome.exe" uv run tests/browser_225.py`: 33/33 passed in one complete run, Chrome 151.0.7922.71, Python Playwright 1.58.0.
- Current browser results: `tests/browser-evidence/current/results-2.2.6.json` (local generated evidence, excluded from Git).
- All API traffic, credentials, account storage and deletion results were synthetic; external page network was blocked.
- The first two browser attempts each passed 32/33 because the replacement for a fixed sleep asserted the wrong terminal state after account change. The actual stopped state is now awaited and the full suite passes. No production behavior was changed for that test.
- The first attempt to replace the Node fixture's fixed delay did not await the observation at the host response boundary. The fixture was corrected, then the full 167-case suite passed.
- TypeScript and Python LSP diagnostics could not run: the configured language-server executables are not installed. Syntax and executable tests ran; this is not a claim of static type checking.
- This provisional package was superseded by the confirmed 2.3.0 redesign and was not published.

## Supplied 2.2.5 evidence

The remainder records the original package's historical results. Historical
`results-225.json`, TAP output and screenshots are not evidence of the later
2.2.6 run. The old commands and paths below describe that original package;
use README.md and CONTRIBUTING.md for the current local setup.

# Historical validation - 2.2.5

## Final results

- `node --check M365-Copilot-Exporter-2.2.5.user.js`: passed.
- `node --test tests/*.test.cjs`: **167/167 passed**, including 134 retained module tests and 33 new prune tests.
- `python tests/browser_225.py`: **33/33 Chromium cases passed** in bounded batches. Chromium 144.0.7559.96. The final per-case union is in `tests/browser-evidence/results-225.json`.
- Browser test inter-item delays are shortened only in the test copy, not the delivered userscript.
- Every browser request, account, token, storage and deletion is simulated; outgoing real network is blocked. No live tenant testing was performed.

## New behaviors covered

1. Prune becomes available after ID discovery and sends no DELETE before one Accept.
2. Accept alone starts deletion: no text input, review controls, threshold checkbox or second confirmation.
3. A 46-ID known-only scope completes with zero GetConversation requests and no automatic download.
4. Large record counts (including 443) do not create additional prune requirements.
5. IDs remain frozen despite later DOM discovery or changes to input rows/snapshots.
6. Selection/filter is ignored by prune; API-plus-known and known-only coverage are explicit.
7. A normal empty API list can use known IDs. No-ID/auth/ambiguous-list cases remain blocked.
8. Cancellation before Accept, during enumeration, during authentication and during a pending POST never dispatches the next delete.
9. Account changes stop deletion; HTTP 401/403/429, business errors, timeout, lost responses and response-ID mismatch stop without replay.
10. Double Accept cannot send duplicate POSTs. Case-variant GUIDs are deduplicated; already-attempted IDs are excluded from later prune scopes within the account tab.
11. Result and log download accurately state single confirmation, no message reads and no backup.
12. Selected-delete still needs approval above 10 records, both confirmations and (in backup mode) a successful backup plus acknowledgement.
13. Selected-delete still stops on volatile messageId changes. Prune has no such read/comparison.
14. The retained selected-delete state machine is byte-identical to 2.2.4.
15. Existing export/report/import, auth capture, redaction, known-ID export, profile comparison and archive read-only tests remain covered.

## Test harness note

The former browser expectation that Prune all opens the old two-stage review was updated for the explicitly requested UI change. Its cancellation coverage remains. A missing authentication-help action on the new error panel was identified in a regression run and restored; the final run of that case passes. Final consolidated results supersede those development runs.

## Reproduce

Run from this package directory:

```sh
node --check M365-Copilot-Exporter-2.2.5.user.js
node --test tests/*.test.cjs
python tests/browser_225.py
```

Browser tests require Python Playwright and a Chromium executable at `/usr/bin/chromium`. The fixture file `tests/browser_checks.py` contains legacy helper cases; use `browser_225.py` as the release test runner because earlier prune UI assumptions are intentionally obsolete.

Use CASE_START and CASE_LIMIT to split browser execution, or CASE_NAME to run a focused case. SCRIPT_UNDER_TEST can override the userscript path. The build script `python source/build-225.py` deterministically patches the bundled prior source.

## Limits

No claims are made about Microsoft server history completeness, attachment bytes, server-side restore, or actual tenant deletion success. Browser tests simulate fetch/XHR and userscript injection; real Tampermonkey injection, CORS, tenant permissions and Microsoft endpoint changes require validation in the user's environment. This release does not disable account authorization checks and does not issue speculative delete endpoints.
