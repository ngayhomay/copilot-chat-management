# ISC4 Chat Exporter 3.1.5

[Tiếng Việt](../README.md) | [Usage](USAGE.md) | [Architecture](ARCHITECTURE.md)

Owned by **minh8356**, GitHub **[ngayhomay](https://github.com/ngayhomay/copilot-chat-management)**. ISC4 is a local-first conversation library and exporter. The primary artifact is an MV3 extension, not a userscript. It isn't an official product of any AI provider.

## Install and upgrade

1. Use Chrome 116+ or a compatible Chromium browser. Run `bun run build` from the current source.
2. Open `chrome://extensions` or `edge://extensions`, enable **Developer mode**, choose **Load unpacked**, and select `dist/isc4-extension`.
3. Open ISC4 from the extension action, then use the sidepanel or **Full workspace**.
4. Open a supported conversation, choose its tab, and click **Capture current tab**.

If using a locally packaged `ISC4-Chat-Exporter-3.1.5-extension.zip`, extract it first and select the directory containing `manifest.json` and its bundles. In Edge, use `edge://extensions` and verify version **3.1.5** and the loaded directory. Do not load source `extension/`; the build generates its host/content-script wiring and bundles under `dist/isc4-extension`. A local build/package does not establish publication to GitHub or an extension store.

Back up the library before upgrading. Rebuild, click **Reload** on the installed unpacked extension, then reload the M365 page. Preserve library data and disable duplicate old ISC4 extensions/userscripts before opening M365 tools. There is no need to disable Edge security or share a token.

The root `ISC4-Chat-Exporter-3.1.5.user.js` and byte-identical `.txt` are M365 compatibility artifacts only. The JavaScript has a userscript metadata header; it is not a bookmarklet. For standalone installation, choose Tampermonkey **Create a new script** or edit the old ISC4 script, replace all code with the JS/TXT content, **Save**, enable only one copy, then reload M365. It runs only in the top document; if the session lives in an iframe, use MV3 or open the intended Copilot app in its own tab. Choose the extension or this userscript rather than running both workflows together. Editing a disk file doesn't update the installed copy. Version 2.3 is historical under `source/`.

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

On an M365 page, including `https://m365.cloud.microsoft/`, the popup's **M365 session / history tools** opens the management workflow; the workspace also offers **M365 history tools** for the selected tab. **Capture current tab** saves conversation content and is a separate action. The standalone userscript opens its panel directly on M365.

ISC4 independently discovers a session through M365 HTTP, suitable cache entries or ChatHub WebSockets and keeps credentials in page memory. No companion installation is required. **Reload M365 after installing/updating ISC4, before opening/sending chat**, then open the tools. **Browser session status** and **Check session status (local only)** inspect local state without importing a credential or making API requests. Ready means a capture can be tried; it does not mean the Microsoft API has accepted it. Click **Use browser session token** explicitly for the read-only history authentication check.

ISC4 checks the origin and active account; JWT claims must match the account/resource and be in their validity window. Valid HTTP/cache JWTs do not require a socket. Opaque direct/RSA JWE tokens require the protected ChatHub account binding and have no client-readable expiry, so the original capture age is limited to five minutes. That timestamp is not a cryptographic expiry check. After capture expiry or a 401, reload M365 and open/send chat normally so fresh HTTP/cache activity or a new ChatHub socket can be observed, then refresh status and explicitly use the session again. Sending through an existing socket does not guarantee a new capture or credential; reloading does not guarantee Microsoft issues a different token. Refresh/import cannot clear a rejected token in the current tools session. There is no automatic import or credential renewal.

The extension observer runs at document start in supported M365 frames. The extension receives only capture-presence flags, prefers a captured top frame or one unique captured M365 document, and pins tools injection to that document ID. Multiple candidate frames are refused. The chosen frame must expose the active account identity; small or hidden iframe interfaces may be difficult to access. Open the intended Copilot chat in its own tab, reload and retry when needed; tokens are not transferred across origins to the top frame. An existing browser companion's page-local CaptureStore is an optional fallback. The donor Tampermonkey script's private `GM_*` storage is separate from page `localStorage`, so its captured-token status does not make that profile readable by ISC4. Use ISC4's own HTTP/cache/WebSocket discovery without copying credentials. ISC4 never persists the token, copies it to the clipboard, logs it, retains chat templates, posts it to localhost or resets sign-in. Session use does not imply complete history access or resume deletion. See [usage](USAGE.md#m365-history-tools) and the [live-tenant read-only checklist](M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run), currently **NOT RUN**.

**Prune all** uses one **Accept**, reads no conversation content and makes no backup. **Delete selected** keeps review, content-change checks, two confirmations and optional backup. Known-ID scope doesn't establish complete history. No other provider has deletion support. Local import doesn't undo server deletion.

## Build, package and evidence

```sh
bun run build
uv run scripts/package-release.py
```

Build outputs `dist/isc4-extension` plus the root JS/TXT compatibility pair. Packaging creates `dist/ISC4-Chat-Exporter-3.1.5-extension.zip`, `dist/ISC4-Chat-Exporter-3.1.5-full.zip`, JS/TXT copies and `dist/SHA256SUMS.txt`. It neither runs tests nor publishes anything. See [contributor instructions](../CONTRIBUTING.md); the [3.1.2 notes](ISC4-RELEASE-3.1.2.md) describe the preceding migration.

Version 3.1.5 passed 350 module tests, 6 release-integrity tests and 35 M365 compatibility cases; unpacked MV3 passed45/45 and generated userscript runtime passed8/8 on each Chromium145 and Edge158. See [TEST-REPORT.md](../TEST-REPORT.md) and the [integration record](M365-BROWSER-3.1.3.md). Tampermonkey installation and live-tenant acceptance remain **NOT RUN**.

Archives and local storage aren't encrypted and may include private raw content. Keep backups private. Notion and explicit asset downloads make network requests. ISC4 ships no SaveAI code, services or assets; ignored `4.5.1_0/` isn't a build input. The [MIT license](../LICENSE) and [third-party notices](../THIRD-PARTY-NOTICES.txt) preserve legal attribution for reused code.
