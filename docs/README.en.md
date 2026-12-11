# ISC4 Chat Exporter 3.1.4

[Tiếng Việt](../README.md) | [Usage](USAGE.md) | [Architecture](ARCHITECTURE.md)

Owned by **minh8356**, GitHub **[ngayhomay](https://github.com/ngayhomay/copilot-chat-management)**. ISC4 is a local-first conversation library and exporter. The primary artifact is an MV3 extension, not a userscript. It isn't an official product of any AI provider.

## Install and upgrade

1. Use Chrome 116+ or a compatible Chromium browser. Run `bun run build` from the current source.
2. Open `chrome://extensions` or `edge://extensions`, enable **Developer mode**, choose **Load unpacked**, and select `dist/isc4-extension`.
3. Open ISC4 from the extension action, then use the sidepanel or **Full workspace**.
4. Open a supported conversation, choose its tab, and click **Capture current tab**.

If using a locally packaged `ISC4-Chat-Exporter-3.1.4-extension.zip`, extract it first and select the directory containing `manifest.json`. A local build/package does not establish publication to GitHub or an extension store.

Back up the library before upgrading. Rebuild, click **Reload** on the installed unpacked extension, then refresh conversation tabs. Don't remove the extension/storage before preserving needed data. **Disable older exporter userscripts before opening M365 history tools in the extension**, to avoid duplicate interfaces and hooks.

The root `ISC4-Chat-Exporter-3.1.4.user.js` and byte-identical `.txt` are M365 compatibility artifacts only. To use that standalone workflow, replace all code in the Tampermonkey editor, save, and enable only one script. Editing a disk file doesn't update the installed copy. Version 2.3 is historical under `source/`.

## Capture scope

There are 16 independently authored DOM adapters: ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio, and Google Search AI. Supported host/path combinations come from `src/providers/registry.js`. Poe and Tongyi aren't supported registry entries.

DOM adapters capture rendered content: `messages: visible-only`, `history: unknown`. A bounded passive observer can retain recognized read-response JSON and use it only when its route matches the current conversation, labelled `api-response`. It never reads request tokens or automatically paginates/replays history. Live provider stability hasn't been verified; ISC4 doesn't claim full-history parity with the surveyed source.

## Library and formats

- Select messages by ID, reorder local snapshots and combine conversations. **Remove local copy** affects the library only, never the provider's history.
- Import ISC4 document/library JSON, M365 schema-v1 archives, supported ChatGPT mappings, and Markdown/TXT. Plain-text imports aren't lossless conversation recovery. HTML exports are parsed inertly into readable content; scripts and controls are discarded. Imports never restore server history.
- Semantic Markdown has no chat-layout HTML/CSS. Safe HTML doesn't execute arbitrary scripts or HTML; remote images become reference links and math is typeset offline as MathML using KaTeX.
- **Print / Save as PDF** uses the local browser print dialog. It isn't an automatic PDF download.
- Editable DOCX keeps images as links and math as TeX; complex nested Markdown is flattened. PNG is a canvas text snapshot, not an embedded-media capture or typeset-math image.
- Asset ZIP performs explicit, permission-gated retrieval. Its manifest records saved, unfetched and failed assets. Attachments and reference-style images can remain links.
- Notion uses the official API. A session token stays in trusted extension storage, not AI pages or exports. Reading, previewing and confirming page creation are user actions. There's no cookie clipper, autonomous sync or automatic write retry. Incomplete page reads are flagged.

## Separate M365 history workflow

**M365 history tools** opens the existing management workflow. ISC4's independently authored observer keeps a token in page memory only after the native Microsoft ChatHub socket opens successfully. No companion installation is required. **Reload the M365 tab after installing/updating ISC4, before opening/sending chat**, then open **M365 history tools**. Version 3.1.4 adds **Browser session status** and **Check session status (local only)**: these inspect capture metadata without importing a credential or making API requests. Ready means a capture can be tried; it does not mean the Microsoft API has accepted it. Click **Use browser session token** explicitly for the read-only history authentication check.

ISC4 checks the origin, protected endpoint and active account; JWT claims must match the account/resource and be in their validity window. Opaque direct/RSA JWE tokens have no client-readable expiry, so the original capture age is limited to five minutes. That timestamp is not a cryptographic expiry check. After capture expiry or a 401, reload the M365 page and open/send chat normally to establish a new ChatHub socket, then refresh status and explicitly use the session again. Sending through an existing socket does not guarantee a new capture or credential; reloading does not guarantee Microsoft issues a different token. Refresh/import cannot clear a rejected token in the current tools session. There is no automatic import or credential renewal.

The observer runs at document start in supported M365 frames. The extension receives only capture-presence flags, prefers a captured top frame or one unique captured M365 document, and pins tools injection to that document ID. Multiple candidate frames are refused. The chosen frame must expose the active account identity; small or hidden iframe interfaces may be difficult to access. Open the intended Copilot chat in its own tab, reload and retry when needed; tokens are not transferred across origins to the top frame. An existing compatible companion CaptureStore profile is an optional fallback. ISC4 never persists the token, copies it to the clipboard, logs it, retains chat templates, posts it to localhost or resets sign-in. Session use does not imply complete history access or resume deletion. See [usage](USAGE.md#m365-history-tools) and the [live-tenant read-only checklist](M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run), currently **NOT RUN**.

**Prune all** uses one **Accept**, reads no conversation content and makes no backup. **Delete selected** keeps review, content-change checks, two confirmations and optional backup. Known-ID scope doesn't establish complete history. No other provider has deletion support. Local import doesn't undo server deletion.

## Build, package and evidence

```sh
bun run build
uv run scripts/package-release.py
```

Build outputs `dist/isc4-extension` plus the root JS/TXT compatibility pair. Packaging creates `dist/ISC4-Chat-Exporter-3.1.4-extension.zip`, `dist/ISC4-Chat-Exporter-3.1.4-full.zip`, JS/TXT copies and `dist/SHA256SUMS.txt`. It neither runs tests nor publishes anything. See [contributor instructions](../CONTRIBUTING.md); the [3.1.2 notes](ISC4-RELEASE-3.1.2.md) describe the preceding migration.

Version 3.1.4 passed 318 module tests, 6 release-integrity tests, 35 unpacked-MV3/export checks and 35 M365 compatibility scenarios. Read the versioned [TEST-REPORT.md](../TEST-REPORT.md) and [integration record](M365-BROWSER-3.1.3.md). Synthetic sockets and API responses do not verify live tenant behavior or deletion. Live-tenant acceptance remains **NOT RUN**.

Archives and local storage aren't encrypted and may include private raw content. Keep backups private. Notion and explicit asset downloads make network requests. ISC4 ships no SaveAI code, services or assets; ignored `4.5.1_0/` isn't a build input. The [MIT license](../LICENSE) and [third-party notices](../THIRD-PARTY-NOTICES.txt) preserve legal attribution for reused code.
