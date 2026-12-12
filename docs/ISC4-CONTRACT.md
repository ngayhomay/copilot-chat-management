# ISC4 Chat Exporter 3.1.5 implementation contract

Confirmed product: ISC4 Chat Exporter, owner minh8356, GitHub ngayhomay.
Primary artifact: MV3 extension with an owned workspace/sidepanel. Existing M365
userscript remains a compatibility artifact; third-party notices remain intact.

The M365 browser-session integration keeps credentials in the owning page frame,
validates the active account/resource/freshness on explicit use, and returns only
capture-presence flags to the background. Native JWT discovery includes successful resource HTTP headers and bounded page cache scanning; opaque JWE stays tied to an opened ChatHub. Per-account selection uses the independently resolved active identity. M365 management on the five exact page hosts is independent of DOM conversation matching. The direct userscript runs in the top document only; MV3 supports permitted embedded frames. Local session status uses fixed enums and never imports credentials or calls the history API. Rejected credentials stay quarantined across account switches; losing a previously resolved identity suspends requests and invalidates deletion guards. See [the M365 session integration contract](M365-BROWSER-3.1.3.md).

## Document exchanged by collectors, library and exporters

```js
{
  format: "isc4-chat-document", schemaVersion: 1,
  id: "provider:conversation-id", provider: "chatgpt", title: "Conversation",
  url: "https://chatgpt.com/c/...", capturedAt: "ISO timestamp",
  coverage: { messages: "visible-only", history: "unknown" },
  messages: [{
    id: "stable-or-capture-id", role: "user", model: "", createdAt: "",
    blocks: [
      { type: "markdown", text: "Markdown body" },
      { type: "thinking", text: "Explicitly available reasoning" },
      { type: "code", text: "const x = 1", language: "javascript" },
      { type: "math", text: "x^2", display: true },
      { type: "image", url: "https://...", alt: "description" },
      { type: "attachment", url: "https://...", name: "file.pdf", mimeType: "application/pdf" },
      { type: "sources", items: [{ title: "Source", url: "https://..." }] }
    ]
  }],
  raw: {} // optional exact captured/imported response, never credentials
}
```

Allowed roles: user, assistant, system, tool, unknown. Coverage messages:
visible-only, api-response, imported. History remains unknown unless the actual
adapter has explicit exhaustive evidence (no new adapter claims it by default).
From3.1, explicit ChatGPT current-conversation reads add
`coverage.conversation: "active-branch"`; raw includes the returned mapping tree.
This does not imply exhaustive account history or readable rendering of other branches.
All schemas are parsed at entry, URLs restricted to http/https for remote assets.
Stable selected IDs must match exactly; ambiguous text similarity never selects.
Explicit visible capture never substitutes API evidence. A tab URL change during
capture prevents saving. Nested collections retain original message provenance.

## Module boundaries

- `src/document.js`: parseDocument, importDocuments, selectMessages,
  combineDocuments, documentFromLegacy. Pure data; preserves raw evidence.
- `src/providers/registry.js`: platform registry, matching, explicit capabilities.
- `src/providers/capture.js`: explicit visible DOM acquisition, returns document shape.
  Runs in page context on explicit capture, no arbitrary background URL fetch.
- `src/providers/observer.js` / `api.js`: passive bounded read-response evidence
  and strict normalization; only exact same-conversation route matches can win
  over DOM capture. No request tokens, pagination/replay or full-history claim.
- `src/export/markdown.js`: toMarkdown(document, {includeThinking, includeMetadata}).
- `src/export/html.js`: renderDocument(document, options) returns safe complete HTML.
- `src/export/math.js`: offline KaTeX MathML with trust disabled; no CDN/fonts.
- `src/export/files.js`: exportDocx, exportPng, exportAssetZip; browser blobs.
- `src/notion.js`: official Notion requests only, injectable fetch, no credentials
  in documents/logs. read page Markdown; create page Markdown; expose uncertainty.
- `extension/background.js`: trusted RPC, permissions, storage serial queue,
  capture injection, Notion session credential, allowed asset retrieval.
- `extension/workspace.js`: library, message selection, ordered collection,
  import/export, theme/settings, Notion preview/read/write.

Exporters receive selected documents, never silently broaden the selection.
Library records are stored under `isc4.library.v1` with explicit array order and
immutable raw snapshots. No SaveAI code/services, telemetry, auth/quota or assets.
The v1 storage schema and existing snapshot IDs remain compatible. Metadata-only
changes are new snapshots; hash collisions cannot suppress different content.

## Delivery and verification

Build extension to dist/isc4-extension and ZIP, plus branded M365 userscript.
Core tests import real modules. Browser tests use fixtures and a real unpacked
extension; no live account or real Notion write. Verify PDF via actual Chromium
print output and DOCX/asset ZIP contents, PNG image bytes and sanitizer behavior.
Site fixtures prove parser contracts, not live provider/API stability.
