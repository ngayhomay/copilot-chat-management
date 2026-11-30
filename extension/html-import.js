import { parseDocument, stableDocumentId } from "../src/document.js";

// HTML is parsed into an inert document, never attached or executed.
export function importHtml(text, filename = "Imported page.html") {
  const source = new DOMParser().parseFromString(text, "text/html");
  source.querySelectorAll("script,style,iframe,object,embed,form,button,input,select,textarea,nav,[hidden],[aria-hidden=true]").forEach(node => node.remove());
  const fence = value => "`".repeat(Math.max(3, ...[...value.matchAll(/`+/g)].map(m => m[0].length + 1)));
  const walk = node => {
    if (node.nodeType === 3) return node.textContent;
    if (node.nodeType !== 1) return "";
    const tag = node.tagName.toLowerCase();
    if (tag === "pre") {
      const value = node.textContent, marker = fence(value);
      return `\n\n${marker}\n${value}\n${marker}\n\n`;
    }
    if (tag === "table") {
      const rows = [...node.querySelectorAll("tr")].map(row => [...row.querySelectorAll("th,td")].map(cell => cell.textContent.trim().replace(/\|/g, "\\|").replace(/\n/g, " ")));
      if (!rows.length) return "";
      return "\n\n| " + rows[0].join(" | ") + " |\n| " + rows[0].map(() => "---").join(" | ") + " |\n" + rows.slice(1).map(row => "| " + row.join(" | ") + " |").join("\n") + "\n\n";
    }
    const body = [...node.childNodes].map(walk).join("");
    if (/^h[1-6]$/.test(tag)) return `\n\n${"#".repeat(Number(tag[1]))} ${body.trim()}\n\n`;
    if (tag === "br") return "\n";
    if (tag === "li") return "\n- " + body.trim();
    if (tag === "strong" || tag === "b") return "**" + body + "**";
    if (tag === "em" || tag === "i") return "*" + body + "*";
    if (tag === "a") {
      try { const url = new URL(node.getAttribute("href")); if (["https:", "http:"].includes(url.protocol)) return `[${body.trim()}](<${url.href}>)`; } catch {}
      return body;
    }
    return ["p", "div", "section", "article", "main", "blockquote"].includes(tag) ? `\n\n${body.trim()}\n\n` : body;
  };
  const markdown = walk(source.body).replace(/\n{3,}/g, "\n\n").trim();
  if (!markdown) throw new Error("HTML file contains no readable content.");
  return parseDocument({format: "isc4-chat-document", schemaVersion: 1, id: "html:" + stableDocumentId(text), provider: "local",
    title: source.title || filename.replace(/\.[^.]+$/, ""), url: "", capturedAt: new Date().toISOString(), coverage: {messages: "imported", history: "unknown"},
    messages: [{id: "html-content", role: "unknown", blocks: [{type: "markdown", text: markdown}]}]});
}
