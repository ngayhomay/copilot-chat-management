# ISC4 Chat Exporter 3.2.0 implementation contract

Confirmed product: ISC4 Chat Exporter, owner minh8356, GitHub ngayhomay.
The MV3 extension opens a dedicated M365 section on any tab. Microsoft sign-in
uses an operator-configured, public Entra application ID and an interactive
PKCE flow. Only the worker calls Graph /me with delegated User.Read.
An active connection means a verified profile with an unexpired session.
It grants no application permission for tenant history. Saved M365 history
searches captured or imported documents in this browser profile.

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
Existing library entries may retain API response coverage from older versions.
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
- `extension/m365-auth.js` and `extension/m365-ui.js` handle the Microsoft profile
  and its controls. Account status is independent of conversation capture.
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

Build extension to dist/isc4-extension and package the verified extension ZIP.
Core tests import real modules. Browser tests use fixtures and a real unpacked
extension; no live account or real Notion write. Verify PDF via actual Chromium
print output and DOCX/asset ZIP contents, PNG image bytes and sanitizer behavior.
Site fixtures prove parser contracts, not live provider/API stability.
