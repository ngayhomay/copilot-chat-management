import { renderToString } from "katex";

// MathML is native to Chromium: no fonts, stylesheets, remote scripts or HTML trust.
export function renderMath(text, display = false) {
  return renderToString(String(text), {output: "mathml", displayMode: display,
    throwOnError: false, trust: false, strict: "ignore", maxExpand: 1000, maxSize: 20});
}
export function mathMarkdownToHtml(markdown, renderMarkdown) {
  const expressions = [];
  let fenced = null;
  let displayLines = null;
  const source = String(markdown).split("\n").map(line => {
    const fence = line.match(/^\s*(`{3,}|~{3,})/);
    if (fence) {
      if (!fenced) fenced = fence[1]; else if (fence[1][0] === fenced[0] && fence[1].length >= fenced.length) fenced = null;
      return line;
    }
    if (fenced) return line;
    if (line.trim() === "$$") {
      if (displayLines === null) { displayLines = []; return ""; }
      const marker = `ISC4MATHTOKEN${expressions.length}END`;
      expressions.push(renderMath(displayLines.join("\n"), true)); displayLines = null;
      return marker;
    }
    if (displayLines !== null) { displayLines.push(line); return ""; }
    return line.split(/(`+[^`]*`+)/g).map(part => {
      if (part.startsWith("`")) return part;
      return part.replace(/(?<!\\)\$\$([^$]+)\$\$|(?<!\\)\$([^$\n]+)\$/g, (_, block, inline) => {
        const marker = `ISC4MATHTOKEN${expressions.length}END`;
        expressions.push(renderMath(block || inline, !!block));
        return marker;
      });
    }).join("");
  }).join("\n");
  const completed = displayLines === null ? source : source + "\n$$\n" + displayLines.join("\n");
  let html = renderMarkdown(completed);
  expressions.forEach((expression, index) => { html = html.replaceAll(`ISC4MATHTOKEN${index}END`, expression); });
  return html;
}
