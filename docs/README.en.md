# M365 Copilot Exporter

[Tiếng Việt](../README.md) | [Architecture](ARCHITECTURE.md) | [Usage](USAGE.md)

A community-maintained Tampermonkey userscript for backing up, reviewing,
importing locally and managing Microsoft 365 Copilot conversations. It runs in
the browser using the current account's session; it has no application backend
and requires no separate API key. It is not an official Microsoft product.

## Why use it?

- Preserve raw API responses and normalized records in a versioned JSON archive.
- Read linked HTML review pages and full/readable Markdown exports.
- Export raw JSON or derivative ChatGPT-compatible mappings for other tools.
- Import archives to read, search and export again locally.
- Review selected conversations before optional backup and deletion.
- Prune a frozen set of conversation IDs with one explicit Accept.
- Diagnose empty lists, account authentication and supported request profiles.

## Install

Download the `.user.js` asset from [Releases](https://github.com/ngayhomay/copilot-chat-management/releases).
In Tampermonkey Dashboard, open the exporter Editor, replace all its contents,
save, enable only one exporter and reload Copilot. The TXT asset is byte-identical
and can be pasted into the same editor. Editing a local file alone does not
update the installed script. Upstream auto-update URLs are deliberately omitted.

Supported metadata targets include `m365.cloud.microsoft`,
`copilot.cloud.microsoft` and supported chat paths on `microsoft365.com`.
Actual availability depends on your account, tenant policy and Microsoft's APIs.

## Deletion behavior

**Prune all → Accept starts deletion without a backup.** The confirmation shows
the exact frozen ID count and scope. Prune does not fetch conversation contents,
count records, request per-conversation approvals, compare content fingerprints,
ask for a typed phrase or display a second confirmation.

Prune ignores selection and search filters. When a valid empty GetChats result
leaves only page/cache IDs, the same dialog says **known IDs only**. That is not
proof of complete account history. IDs discovered later are not silently added.

**Delete selected** keeps fresh reads, approval above ten message records,
content-change checks and two confirmations. Backup mode requires a completed
backup preparation and acknowledgement that the downloaded file was saved.

Both flows enforce account/auth checks and sequential writes. Stop after current
allows the pending request to finish, then sends no next request. Failed or
uncertain writes stop the batch and are never automatically replayed. API
acceptance is not independently verified deletion from every Microsoft view.

## Architecture and boundaries

`CopilotCore` owns protocol/auth/discovery. `ArchiveCore` owns lossless records,
schema, checksums and imports. `LegacyMarkdown` and `ReportCore` produce derivative
views. `DeleteCore` and `QuickPruneCore` are separate state machines using injected
capabilities. `ExportUI` coordinates browser interactions and ZIP/downloads.

The accepted 2.3.0 redesign is implemented. ES modules in `src/`
replace string patches against historical releases. Shared ID/snapshot helpers
live in `data.js`; pure selection lives in `selection.js`. `DeleteCore` handles
selected direct/backup only; every prune path belongs to `QuickPruneCore`.
Small modules make changes and direct-source tests easier without adding a framework.
Normalize supported input variants at boundaries, but reject ambiguous destructive
targets and never replay uncertain writes. See [the architecture decision](REDESIGN.md).

Build with Bun >=1.3 and `bun run build`; run logic tests with Node >=22.12 using
`node --test tests/*.test.cjs`. Use `uv run tests/browser_225.py` for synthetic
browser checks and `uv run scripts/package-release.py` for packaging.
Outputs are `M365-Copilot-Exporter-2.3.0.user.js`, its byte-identical
`Copilot-2.3.0.txt`, and a ZIP under `dist/`. Historical `source/` files aren't
current build inputs. Packaging neither runs tests nor publishes a release.
The 2.3.0 suite passed 170 logic tests and 35 synthetic Chromium scenarios;
see TEST-REPORT.md for exact verification scope and limitations.

The authoritative archive is `backup.json`; attachments are references only.
Archives are unencrypted and may contain private content. Sanitized logs can
still contain conversation IDs. Local restore does not recreate server history
or undo deletion. A standalone offline viewer is not included in this package.

All stored browser evidence uses synthetic accounts and mocked requests.
No real tenant deletion has been validated. See [TEST-REPORT.md](../TEST-REPORT.md)
for actual commands and results, [CONTRIBUTING.md](../CONTRIBUTING.md) for local
development, and [MIT license](../LICENSE) / [notices](../THIRD-PARTY-NOTICES.txt)
for preserved upstream attribution.
