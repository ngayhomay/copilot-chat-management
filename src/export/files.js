import { toMarkdown, safeUrl } from "./markdown.js";
import { zipFiles } from "./zip.js";

const xml = value => String(value ?? "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/[&<>"']/g, char => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" }[char]));
export const exportLimitations = Object.freeze({
  html: "Remote images are links; mathematics is rendered locally as native MathML without a remote math engine.",
  docx: "Images are linked, not embedded. Mathematics is TeX text. Complex Markdown nesting is flattened; tables, code and hyperlinks remain editable.",
  png: "Text snapshot: code and table rows are wrapped text; image references and mathematics are text, not rasterized source images or typeset equations. Oversized snapshots are rejected, never cropped."
});

// Shared block layout for editable OOXML and a network-free canvas snapshot.
export function markdownLayout(markdown) {
  const lines = String(markdown).split("\n"), rows = [];
  let fence = null;
  const cells = line => line.trim().replace(/^\|/, "").replace(/(?<!\\)\|$/, "").split(/(?<!\\)\|/).map(value => value.trim().replace(/\\\|/g, "|"));
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i], marker = line.match(/^(`{3,}|~{3,})(.*)$/);
    if (marker && (!fence || marker[1][0] === fence[0] && marker[1].length >= fence.length)) { fence = fence ? null : marker[1]; continue; }
    if (fence) { rows.push({ type: "code", text: line }); continue; }
    if (line.includes("|") && i + 1 < lines.length && cells(lines[i + 1]).every(value => /^:?-{3,}:?$/.test(value))) {
      const table = [cells(line)]; i += 2;
      while (i < lines.length && lines[i].trim() && lines[i].includes("|")) table.push(cells(lines[i++]));
      i--; rows.push({ type: "table", rows: table }); continue;
    }
    const heading = line.match(/^(#{1,6})\s+(.*)/);
    if (heading) rows.push({ type: "heading", level: heading[1].length, text: heading[2] });
    else if (line.trim()) rows.push({ type: "paragraph", text: line });
  }
  return rows;
}

export async function exportDocx(doc, options = {}) {
  const relationships = [];
  const run = (text, properties = "") => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ""}<w:t xml:space="preserve">${xml(text)}</w:t></w:r>`;
  const runs = text => {
    const pattern = /(!?)\[([^\]]*)\]\(<?([^\s<>]+)>?\)|(`+)([\s\S]*?)\4|\*\*([^*]+)\*\*/g;
    let output = "", cursor = 0;
    for (const match of text.matchAll(pattern)) {
      output += run(text.slice(cursor, match.index));
      if (match[3]) {
        const target = safeUrl(match[3]);
        if (target) {
          const id = `rId${relationships.length + 1}`;
          relationships.push({ id, target });
          output += `<w:hyperlink r:id="${id}">${run((match[1] ? "Image: " : "") + match[2], '<w:color w:val="1758A1"/><w:u w:val="single"/>')}</w:hyperlink>`;
        } else output += run(match[2]);
      } else if (match[4]) output += run(match[5], '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>');
      else output += run(match[6], "<w:b/>");
      cursor = match.index + match[0].length;
    }
    return output + run(text.slice(cursor));
  };
  const paragraph = row => `<w:p>${row.type === "heading" || row.type === "code" ? `<w:pPr><w:pStyle w:val="${row.type === "code" ? "Code" : row.level === 1 ? "Title" : "Heading1"}"/></w:pPr>` : ""}${row.type === "code" ? run(row.text) : runs(row.text)}</w:p>`;
  const body = markdownLayout(toMarkdown(doc, options)).map(row => row.type === "table" ? `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(side => `<w:${side} w:val="single" w:sz="4" w:color="CCCCCC"/>`).join("")}</w:tblBorders></w:tblPr><w:tblGrid>${row.rows[0].map(() => '<w:gridCol w:w="2400"/>').join("")}</w:tblGrid>${row.rows.map((cells, index) => `<w:tr>${index === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${row.rows[0].map((_, column) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${paragraph({ text: cells[column] || "" })}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>` : paragraph(row)).join("");
  const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  return zipFiles([
    { name: "[Content_Types].xml", data: `${declaration}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>` },
    { name: "_rels/.rels", data: `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="document" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>` },
    { name: "word/document.xml", data: `${declaration}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="907" w:right="907" w:bottom="907" w:left="907"/></w:sectPr></w:body></w:document>` },
    { name: "word/styles.xml", data: `${declaration}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>${[["Title", "36"], ["Heading1", "28"], ["Code", "20"]].map(([name, size]) => `<w:style w:type="paragraph" w:styleId="${name}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="${size}"/>${name === "Code" ? '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>' : "<w:b/>"}</w:rPr></w:style>`).join("")}</w:styles>` },
    { name: "word/_rels/document.xml.rels", data: `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${relationships.map(({ id, target }) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xml(target)}" TargetMode="External"/>`).join("")}</Relationships>` },
    { name: "isc4-export-manifest.json", data: JSON.stringify({ format: "docx", limitations: [exportLimitations.docx] }, null, 2) }
  ], "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
}

export async function exportPng(doc, options = {}) {
  if (!globalThis.document?.createElement) throw new Error("PNG export requires a browser canvas.");
  const width = options.width ?? 1200;
  if (!Number.isInteger(width) || width < 320 || width > 4096) throw new RangeError("PNG width must be between 320 and 4096 pixels.");
  const canvas = document.createElement("canvas"), context = canvas.getContext("2d");
  if (!context) throw new Error("Canvas 2D is unavailable.");
  const padding = 36, lineHeight = 28, lines = [];
  const font = row => row.type === "code" ? "16px monospace" : row.type === "heading" ? `bold ${row.level === 1 ? 28 : 21}px sans-serif` : "18px sans-serif";
  for (const row of markdownLayout(toMarkdown(doc, options))) {
    const texts = row.type === "table" ? row.rows.map(cells => cells.join("  |  ")) : [row.text];
    context.font = font(row);
    for (const text of texts) {
      let line = "";
      for (const char of text.replace(/\t/g, "    ")) {
        if (line && context.measureText(line + char).width > width - padding * 2) { lines.push({ text: line, font: font(row) }); line = ""; }
        line += char;
      }
      lines.push({ text: line, font: font(row) });
    }
    lines.push({ text: "", font: font(row) });
  }
  const height = padding * 2 + Math.max(1, lines.length) * lineHeight;
  if (height > 16384 || height * width > 24000000) throw new RangeError("Conversation exceeds the PNG canvas limit; export fewer messages.");
  canvas.width = width; canvas.height = height;
  context.fillStyle = options.theme === "dark" ? "#17191d" : "#ffffff"; context.fillRect(0, 0, width, height);
  context.fillStyle = options.theme === "dark" ? "#eceef2" : "#20242b"; context.textBaseline = "top";
  lines.forEach((line, index) => { context.font = line.font; context.fillText(line.text, padding, padding + index * lineHeight); });
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error("Canvas PNG encoding failed.")), "image/png"));
}

export async function exportAssetZip(doc, { fetchAsset, includeThinking = false } = {}) {
  const copy = structuredClone(doc), entries = [], assets = [], seen = new Map();
  // Raw capture evidence can contain messages excluded by the selected view.
  delete copy.raw;
  const save = async (url, label) => {
    if (seen.has(url)) return seen.get(url);
    const entry = { url, name: null, status: "not-fetched" }; assets.push(entry);
    let path = url;
    if (!safeUrl(url)) { entry.status = "error"; entry.error = "Unsupported asset URL."; }
    else if (fetchAsset) {
      try {
        const response = await fetchAsset(url);
        if (response && "ok" in response && !response.ok) throw new Error(`Asset response ${response.status}.`);
        const data = typeof response?.blob === "function" ? await response.blob() : response;
        if (!(data instanceof Blob || data instanceof Uint8Array || data instanceof ArrayBuffer)) throw new Error("fetchAsset must return Blob, bytes, or a successful Response.");
        const basename = String(label || new URL(url).pathname.split("/").pop() || "image").replace(/[^A-Za-z0-9_.-]/g, "_").replace(/^\.+/, "").slice(0, 100) || "image";
        path = `assets/${String(assets.length).padStart(3, "0")}-${basename}`;
        entries.push({ name: path, data }); entry.name = path; entry.status = "saved";
      } catch (error) { entry.status = "error"; entry.error = String(error.message || error); }
    }
    seen.set(url, path); return path;
  };
  for (const message of copy.messages) {
    message.blocks = message.blocks.filter(block => includeThinking || block.type !== "thinking");
    for (const block of message.blocks) {
      if (block.type === "image") block.url = await save(block.url, block.alt);
      if (block.type === "markdown" || block.type === "thinking") {
        const matches = [...block.text.matchAll(/!\[([^\]]*)\]\(<?(https?:\/\/[^\s<>]+?)>?(?:\s+"[^"\n]*")?\)/g)];
        for (const match of matches) { const target = await save(match[2], ""); block.text = block.text.replace(match[0], `![${match[1]}](<${target}>)`); }
      }
    }
  }
  entries.push({ name: "conversation.md", data: toMarkdown(copy, { includeThinking }) }, { name: "document.json", data: JSON.stringify(copy, null, 2) }, { name: "manifest.json", data: JSON.stringify({ schemaVersion: 1, assets, limitations: ["Only explicit image blocks and inline Markdown image destinations are collected. Attachments and reference-style images remain links.", "Assets are retrieved only by the supplied fetchAsset callback; without it all remote references remain unfetched."] }, null, 2) });
  return zipFiles(entries);
}
