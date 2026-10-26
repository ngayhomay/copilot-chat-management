# Validation - 2.3.0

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
