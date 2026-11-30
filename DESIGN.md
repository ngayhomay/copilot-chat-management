# ISC4 Chat Exporter

## Product

Owner: minh8356. GitHub: ngayhomay. Primary artifact: MV3 extension.
The product turns selected conversations into reusable local documents, not a
chat client. Capture is explicit; external publishing requires a destination
preview and user action. No vendor account, advertising or telemetry.

## Visual contract

Use a neutral document-workbench style: system sans-serif, ink text, white/soft
gray surfaces, blue action accent and red destructive actions. The dark theme
uses dark neutral surfaces with the same semantic roles. Follow system theme by
default. No external fonts or image assets. Branding is the ISC4 wordmark plus
the product name; no upstream promotional footer.

Tokens: spacing 4/8/12/16/24/32px; body14px/1.55, caption12px, heading20/28px;
border radius8/12px; one subtle border per region, no decorative side stripe.
Interactive targets44px minimum in compact layouts; visible focus rings.

## Workspace

Primary action: Capture current tab. Reading priorities: document title/source,
selected message content, output destination/format. Required controls: capture,
library search, saved document selection, ordered merge, import, backup, selected
message checkboxes, readable preview, export format, thinking/metadata toggles,
theme, local print, Notion read and destination-confirmed write, local delete.

Capture defaults to full current ChatGPT conversation; visible snapshot is an
explicit secondary mode, never a silent fallback. The main Notion path is token
and Connect & check, destination/lock, Review & send. Optional connection checks,
import and browser discovery live in nested tools; no duplicate access buttons.

Layout: library/list-detail with a document preview and export toolbar; the
library list and preview each own a bounded scroll area on desktop. At compact
width they stack in normal reading order, document owns scrolling. Do not hide
message selection or export controls. Empty library offers capture/import.
Errors appear in the status region with actionable cause. Unknown coverage is
visible beside source; visible-only capture never says full history.

Local library delete only removes a saved snapshot, never provider history.
M365 history management is a separately labelled action opening its reviewed
existing workflow; other providers have no delete capability.

## Export document

Semantic Markdown has one H1, message H2, optional metadata, adaptive fenced code,
math source, tables and citations. It has no inline layout CSS. Styled HTML and
print/PDF use a separate renderer. Print owns pagination; long code wraps, tables
repeat headings, message containers can split rather than strand full pages.

## Validation

Run real MV3 extension with synthetic page/network fixtures, not an imitation of
extension RPC. Capture workspace and empty/loading/error/selection states at
390px and1440px in light/dark. Inspect exported PDF pages, PNG and DOCX/ZIP bytes.
No live provider or real Notion write is implied by fixture results.
