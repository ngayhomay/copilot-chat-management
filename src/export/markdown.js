export const inlineText = value => String(value ?? "").replace(/[\r\n]+/g, " ").replace(/([\\`*_[\]<>#])/g, "\\$1");

export function safeUrl(value, { relative = false } = {}) {
  const text = String(value ?? "");
  if (relative && /^assets\/[A-Za-z0-9_.-]+$/.test(text)) return text;
  try {
    const url = new URL(text);
    return ["http:", "https:"].includes(url.protocol) && !url.username && !url.password ? url.href : "";
  } catch { return ""; }
}

export function codeFence(text, language = "") {
  const body = String(text ?? "");
  let length = 3;
  for (const match of body.matchAll(/`+/g)) length = Math.max(length, match[0].length + 1);
  const fence = "`".repeat(length);
  return `${fence}${String(language).replace(/[^\w+-]/g, "")}\n${body}\n${fence}`;
}

// Conversation title and message headings own levels one and two. Content
// headings move below them without touching code or mathematical expressions.
export function contentMarkdown(value, { escapeTags = true } = {}) {
  let fence = null;
  const lines = String(value ?? "").replace(/\r\n?/g, "\n").split("\n");
  const setext = line => /^ {0,3}(?:=+|-+)\s*$/.test(line) && !line.includes("|");
  return lines.map((line, index) => {
    const marker = line.match(/^ {0,3}(`{3,}|~{3,})/);
    if (marker) {
      if (!fence) fence = marker[1];
      else if (marker[1][0] === fence[0] && marker[1].length >= fence.length) fence = null;
      return line;
    }
    if (fence) return line;
    if (index > 0 && lines[index - 1].trim() && setext(line)) return "";
    if (line.trim() && index + 1 < lines.length && setext(lines[index + 1])) return "### " + inlineText(line.trim());
    const heading = line.replace(/^ {0,3}(#{1,6})\s+/, (_, hashes) => "#".repeat(Math.min(6, hashes.length + 2)) + " ");
    return escapeTags ? heading.replace(/<(?=\/?[A-Za-z][A-Za-z0-9-]*(?:\s[^>]*|\s*\/?)>)/g, "&lt;") : heading;
  }).join("\n");
}

export function blockMarkdown(block) {
  const link = (label, value, image = false) => {
    const url = safeUrl(value, { relative: true });
    return url ? `${image ? "!" : ""}[${inlineText(label)}](<${url.replace(/>/g, "%3E")}>)` : inlineText(label) + " [link omitted]";
  };
  switch (block.type) {
    case "markdown": return contentMarkdown(block.text);
    case "thinking": return `### Thinking\n\n${contentMarkdown(block.text)}`;
    case "code": return codeFence(block.text, block.language);
    case "math": return block.display === false ? `$${block.text}$` : `$$\n${block.text}\n$$`;
    case "image": return link(block.alt || "Image", block.url, true);
    case "attachment": return link(block.name || "Attachment", block.url);
    case "sources": return "### Sources\n\n" + (block.items || []).map(item => "- " + link(item.title || item.url, item.url)).join("\n");
    default: return "";
  }
}

export function toMarkdown(doc, { includeThinking = false, includeMetadata = true } = {}) {
  const parts = [`# ${inlineText(doc.title || "Conversation")}`];
  if (includeMetadata) {
    const source = safeUrl(doc.url);
    parts.push([doc.provider && `Provider: ${inlineText(doc.provider)}`, source && `Source: <${source}>`, doc.capturedAt && `Captured: ${inlineText(doc.capturedAt)}`].filter(Boolean).join("\n\n"));
  }
  for (const message of doc.messages) {
    parts.push(`## ${inlineText(message.role || "unknown")}`);
    if (includeMetadata) parts.push([message.model && `Model: ${inlineText(message.model)}`, message.createdAt && `Time: ${inlineText(message.createdAt)}`].filter(Boolean).join("\n\n"));
    parts.push(...message.blocks.filter(block => includeThinking || block.type !== "thinking").map(blockMarkdown));
  }
  return parts.filter(Boolean).join("\n\n") + "\n";
}
