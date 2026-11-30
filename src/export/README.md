# Local export APIs

`markdown.js` exports `toMarkdown(doc, {includeThinking = false,
includeMetadata = true})`, `blockMarkdown`, `contentMarkdown`, `codeFence`,
`inlineText`, and `safeUrl`. Messages are the selected messages provided by the
caller. The title is H1, roles H2, and content headings start at H3.

`html.js` exports `renderDocument(doc, options)`, `markdownToHtml`, and
`escapeHtml`. Options include the two Markdown flags, `theme` (`light` or `dark`),
`paper` (`A4`, `A3`, `Letter`, `Legal`; `pageSize` is an alias), `orientation` (`portrait`, `landscape`),
and `margins` (a millimetre number, CSS dimension, or top/right/bottom/left object;
`margin` is an alias and defaults to 16 mm).
It produces a complete offline HTML document, with no script execution or remote
fonts/images. Print uses local browser styles; this API does not generate PDF.
Remote images become safe reference links. Math is typeset offline to native
MathML using bundled MIT KaTeX with trust disabled; no remote fonts or scripts.
Common code languages get a small escaped token highlighter. The renderer supports the existing safe GFM
subset (tables, fences, links, lists, emphasis); arbitrary HTML is never executed.

Install the exact locked KaTeX dependency before building. Native MathML output
uses no KaTeX font assets and does not require a network-loaded stylesheet.

`files.js` exports async `exportDocx(doc, options)`, `exportPng(doc, options)`,
`exportAssetZip(doc, {fetchAsset, includeThinking})`, `markdownLayout`, and
`exportLimitations`. The async export functions resolve to real Blobs. DOCX is an
editable OOXML package with paragraphs, heading/code styles, tables, and external
hyperlinks. Images remain links and math remains TeX. Complex nested Markdown is
flattened; the DOCX package contains an export manifest identifying this limit.

PNG requires a browser canvas. It draws local text, code and textual table rows,
including source/image reference URLs; it does not load images or use SVG
foreignObject. Math is not typeset. `width` defaults to 1200 pixels (320–4096);
`theme` chooses foreground/background. Maximum height is 16384 pixels and maximum
area is 24 million pixels. Oversized conversations reject rather than crop.

Asset ZIP never fetches by itself. Injected `fetchAsset(url)` returns a Blob,
Uint8Array, ArrayBuffer, or successful Response. Explicit image blocks and inline
Markdown image destinations are deduplicated and rewritten to safe relative asset
names in `conversation.md` and `document.json`. Attachments and reference-style
images remain links. `manifest.json` records saved, unfetched and failed assets,
including errors and coverage limits. Thinking content is excluded by default.

`zip.js` exports async `zipFiles([{name, data}], mimeType)` and `crc32(bytes)`.
The ZIP writer uses UTF-8 names, STORE entries, CRC32, deterministic epoch dates,
and rejects unsafe/duplicate paths and entries exceeding ZIP32 limits.
