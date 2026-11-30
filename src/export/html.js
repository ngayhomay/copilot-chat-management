import { ReportCore } from "../report-core.js";
import { blockMarkdown, contentMarkdown, safeUrl } from "./markdown.js";
import { renderMath, mathMarkdownToHtml } from "./math.js";
import { highlightCode } from "./highlight.js";

export const escapeHtml = value => String(value ?? "").replace(/[&<>"']/g, char => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[char]));
export const markdownToHtml = markdown => {
  const html = mathMarkdownToHtml(markdown, source => ReportCore.markdownToHtml(source).html);
  return html.replace(/(<div class="code-block">)(?:<div class="code-label">([^<]*)<\/div>)?<pre><code>([\s\S]*?)<\/code><\/pre><\/div>/g, (_, start, language, encoded) => {
    const plain = encoded.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&");
    return `${start}${language ? `<div class="code-label">${language}</div>` : ""}<pre><code>${highlightCode(plain, language)}</code></pre></div>`;
  });
};

export function renderDocument(doc, options = {}) {
  const { includeThinking = false, includeMetadata = true } = options;
  const dark = options.theme === "dark";
  const requestedPaper = options.paper ?? options.pageSize;
  const pageSize = ["A4", "A3", "Letter", "Legal"].includes(requestedPaper) ? requestedPaper : "A4";
  const orientation = options.orientation === "landscape" ? "landscape" : "portrait";
  const dimension = value => typeof value === "number" && Number.isFinite(value) && value >= 0 && value <= 100 ? `${value}mm` : typeof value === "string" && /^\d{1,3}(?:\.\d+)?(?:mm|cm|in|pt)$/.test(value) ? value : "16mm";
  const margin = options.margins && typeof options.margins === "object" ? ["top", "right", "bottom", "left"].map(side => dimension(options.margins[side])).join(" ") : dimension(options.margins ?? options.margin);
  const metadata = values => includeMetadata ? `<p class="metadata">${values.filter(Boolean).map(escapeHtml).join(" · ")}</p>` : "";
  const source = safeUrl(doc.url);
  const messages = doc.messages.map(message => `<article class="message role-${["user", "assistant", "system", "tool"].includes(message.role) ? message.role : "unknown"}"><h2>${escapeHtml(message.role)}</h2>${metadata([message.model, message.createdAt])}${message.blocks.filter(block => includeThinking || block.type !== "thinking").map(block => {
    if (block.type === "math") return renderMath(block.text, block.display !== false);
    // Let the safe parser escape raw tags once, rather than render the Markdown
    // file's HTML-entity spelling. Preserve code blocks byte for byte.
    if (block.type === "markdown" || block.type === "thinking") {
      const text = contentMarkdown(block.text, { escapeTags: false });
      return markdownToHtml((block.type === "thinking" ? "### Thinking\n\n" : "") + text);
    }
    return markdownToHtml(blockMarkdown(block));
  }).join("\n")}</article>`).join("\n");
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data: blob:; base-uri 'none'; form-action 'none'"><title>${escapeHtml(doc.title)}</title><style>
:root{color-scheme:${dark ? "dark" : "light"};--bg:${dark ? "#17191d" : "#f4f5f7"};--card:${dark ? "#24272d" : "#fff"};--fg:${dark ? "#eceef2" : "#20242b"};--muted:${dark ? "#bcc2ce" : "#596273"};--border:${dark ? "#454b56" : "#d6dbe3"}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.6 system-ui,sans-serif}main{max-width:960px;margin:32px auto;padding:0 24px}h1{font-size:2rem}h2{font-size:1.15rem;text-transform:capitalize}h3,h4,h5,h6{margin-bottom:.5em}.message{background:var(--card);border:1px solid var(--border);border-radius:12px;margin:20px 0;padding:24px;overflow-wrap:anywhere}.role-user{border-left:4px solid #527dc9}.metadata,.code-label{color:var(--muted);font-size:.85rem}a{color:${dark ? "#9fc6ff" : "#1758a1"};overflow-wrap:anywhere}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:var(--bg);padding:16px;border-radius:6px}code{font-family:ui-monospace,monospace}table{border-collapse:collapse;width:100%}td,th{border:1px solid var(--border);padding:8px;text-align:left}.table-scroll{overflow:auto}blockquote{border-left:3px solid var(--border);margin-left:0;padding-left:16px}.math{font-family:serif} @page{size:${pageSize} ${orientation};margin:${margin}}@media(max-width:600px){main{margin:16px auto;padding:0 12px}.message{padding:16px}}@media print{:root{color-scheme:light;--bg:#fff;--card:#fff;--fg:#111;--muted:#444;--border:#bbb}body{background:#fff;font-size:10pt}main{max-width:none;margin:0;padding:0}.message{border-radius:0;padding:12pt;break-inside:auto}h1,h2,h3{break-after:avoid}pre,tr{break-inside:avoid}thead{display:table-header-group}.table-scroll{overflow:visible}a{color:#111}}
.syntax-keyword{color:#8060c4;font-weight:600}.syntax-string{color:#2a8764}.syntax-number{color:#b35f1d}.syntax-comment{color:var(--muted);font-style:italic}math[display=block]{margin:16px 0;overflow:auto}</style></head><body><main><header><h1>${escapeHtml(doc.title || "Conversation")}</h1>${metadata([doc.provider, doc.capturedAt])}${includeMetadata && source ? `<p><a href="${escapeHtml(source)}" rel="noreferrer noopener">${escapeHtml(source)}</a></p>` : ""}</header>${messages}</main></body></html>`;
}
