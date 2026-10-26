export const ReportCore = (() => {
  "use strict";
  const object = value => value !== null && typeof value === "object" && !Array.isArray(value);
  const esc = value => String(value ?? "").replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
  const number = value => Number.isFinite(value) && value >= 0 ? value : null;
  const integer = value => Number.isSafeInteger(value) && value >= 0 ? value : null;
  const coverage = value => ["complete", "partial", "unknown"].includes(value) ? value : "unknown";
  const unique = values => [...new Set(values)];
  const json = value => JSON.stringify(value, null, 2) + "\n";
  const safeText = (value, limit = 1500) => String(value ?? "")
    .replace(/Bearer\s+[^\s,;"'<>]+/gi, "Bearer [redacted]")
    .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted token]")
    .replace(/\b(?:authorization|access[_-]?token|refresh[_-]?token|id[_-]?token|cookie|secret)\s*[:=]\s*[^\s,;]+/gi, "[credential omitted]")
    .replace(/https?:\/\/[^\s<>"']+/gi, "[URL omitted]")
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
    .slice(0, limit);

  function validBasename(value) {
    if (typeof value !== "string" || !value || value.length > 240 || /[\\/\u0000-\u001f\u007f<>:"|?*]/.test(value) || value === "." || value === ".." || /[. ]$/.test(value)) {
      throw new Error("Report entry requires a safe, nonempty file basename.");
    }
    return value;
  }

  function href(path) { return path.split("/").map(part => part === ".." ? ".." : encodeURIComponent(part)).join("/"); }
  function link(path, label, attributes = "") { return `<a href="${esc(href(path))}"${attributes}>${esc(label)}</a>`; }

  function safeLink(value) {
    const raw = String(value || "").trim();
    if (!raw || /[\u0000-\u0020\u007f]/.test(raw)) return null;
    if (/^#[A-Za-z0-9_:.~-]+$/.test(raw)) return raw;
    if (!/^(?:https?:\/\/|mailto:)/i.test(raw)) return null;
    try {
      const url = new URL(raw);
      if (url.username || url.password || !["http:", "https:", "mailto:"].includes(url.protocol)) return null;
      return url.href;
    } catch { return null; }
  }

  // Each token is escaped before it becomes markup. There is no raw-HTML pass-through.
  function inline(text, depth = 0) {
    const source = String(text ?? "");
    if (depth > 8) return esc(source);
    let out = "", i = 0;
    while (i < source.length) {
      const rest = source.slice(i);
      const code = rest.match(/^(`+)([\s\S]*?)\1(?!`)/);
      if (code) { out += `<code>${esc(code[2])}</code>`; i += code[0].length; continue; }
      const image = rest.startsWith("![");
      if (image || rest.startsWith("[")) {
        const start = image ? 2 : 1;
        const end = rest.indexOf("](", start);
        if (end >= 0) {
          let cursor = end + 2, nesting = 1, quoted = false;
          for (; cursor < rest.length && nesting > 0; cursor++) {
            const ch = rest[cursor];
            if (ch === "\\") { cursor++; continue; }
            if (ch === '"') quoted = !quoted;
            if (!quoted && ch === "(") nesting++;
            if (!quoted && ch === ")") nesting--;
          }
          if (!nesting) {
            const destination = rest.slice(end + 2, cursor - 1).trim().replace(/^<([^<>]+)>$/, "$1").replace(/\s+"[^"\n]*"$/, "");
            const target = safeLink(destination);
            const label = rest.slice(start, end) || (image ? "Image reference" : destination);
            const labelHtml = image ? `Image: ${esc(label)}` : inline(label, depth + 1);
            out += target ? `<a href="${esc(target)}" rel="noreferrer noopener">${labelHtml}</a>` : `${labelHtml}<span class="muted"> [link omitted]</span>`;
            i += cursor; continue;
          }
        }
      }
      const footnote = rest.match(/^\[\^([A-Za-z0-9_-]+)\]/);
      if (footnote) { out += `<sup><a href="#footnote-${esc(footnote[1])}">${esc(footnote[1])}</a></sup>`; i += footnote[0].length; continue; }
      const auto = rest.match(/^<(https?:\/\/[^\s<>]+)>/);
      if (auto) {
        const target = safeLink(auto[1]);
        out += target ? `<a href="${esc(target)}" rel="noreferrer noopener">${esc(auto[1])}</a>` : esc(auto[0]);
        i += auto[0].length; continue;
      }
      let formatted = false;
      for (const [mark, tag] of [["**", "strong"], ["__", "strong"], ["~~", "del"], ["*", "em"]]) {
        if (!rest.startsWith(mark)) continue;
        const end = rest.indexOf(mark, mark.length);
        if (end > mark.length) { out += `<${tag}>${inline(rest.slice(mark.length, end), depth + 1)}</${tag}>`; i += end + mark.length; formatted = true; break; }
      }
      if (formatted) continue;
      if (rest[0] === "\\" && /[\\`*_{}\[\]()#+.!|>-]/.test(rest[1] || "")) { out += esc(rest[1]); i += 2; continue; }
      if (rest.startsWith("<br>") || rest.startsWith("<br/>")) { const n = rest.startsWith("<br>") ? 4 : 5; out += "<br>"; i += n; continue; }
      out += esc(source[i++]);
    }
    return out;
  }

  function splitTable(line) {
    let source = line.trim();
    if (source.startsWith("|")) source = source.slice(1);
    if (source.endsWith("|") && !source.endsWith("\\|")) source = source.slice(0, -1);
    const cells = []; let current = "", code = false;
    for (let i = 0; i < source.length; i++) {
      const ch = source[i];
      if (ch === "\\" && i + 1 < source.length) { current += ch + source[++i]; continue; }
      if (ch === "`") code = !code;
      if (ch === "|" && !code) { cells.push(current.trim()); current = ""; } else current += ch;
    }
    cells.push(current.trim());
    return cells;
  }

  function markdownToHtml(markdown) {
    const lines = String(markdown ?? "").replace(/\r\n?/g, "\n").split("\n");
    const html = [], headings = [], slugIds = new Set();
    let i = 0, details = 0;
    function slug(text) {
      const base = text.toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/[^\p{L}\p{N}_-]+/gu, "-").replace(/^-+|-+$/g, "") || "section";
      let id = "md-" + base;
      for (let count = 2; slugIds.has(id); count++) id = "md-" + base + "-" + count;
      slugIds.add(id);
      return id;
    }
    const isBlock = line => /^\s*$|^ {0,3}(?:#{1,6}\s|`{3,}|~{3,}|[-*+]\s|\d+[.)]\s|>|(?:-{3,}|\*{3,}|_{3,})\s*$)|^\s*<\/?details>\s*$|^\s*<summary>.*<\/summary>\s*$|^\[\^[A-Za-z0-9_-]+\]:/.test(line);
    while (i < lines.length) {
      const line = lines[i], trimmed = line.trim();
      if (!trimmed) { i++; continue; }
      const fence = line.match(/^ {0,3}(`{3,}|~{3,})(.*)$/);
      if (fence) {
        const char = fence[1][0], length = fence[1].length, body = [], lang = fence[2].trim().split(/\s/)[0];
        i++;
        while (i < lines.length && !(new RegExp("^ {0,3}" + (char === "`" ? "`" : "~") + "{" + length + ",}\\s*$")).test(lines[i])) body.push(lines[i++]);
        if (i < lines.length) i++;
        html.push(`<div class="code-block">${lang ? `<div class="code-label">${esc(lang)}</div>` : ""}<pre><code>${esc(body.join("\n"))}</code></pre></div>`);
        continue;
      }
      // The legacy renderer emits these exact structural tags. Attributes and arbitrary HTML are never allowed.
      if (trimmed === "<details>") { html.push("<details>"); details++; i++; continue; }
      if (trimmed === "</details>" && details) { html.push("</details>"); details--; i++; continue; }
      const summary = trimmed.match(/^<summary>(.*)<\/summary>$/);
      if (summary && details) { html.push(`<summary>${inline(summary[1])}</summary>`); i++; continue; }
      const heading = line.match(/^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$/);
      if (heading) {
        const level = heading[1].length, id = slug(heading[2]);
        headings.push({level, id, text: heading[2]});
        html.push(`<h${level} id="${esc(id)}">${inline(heading[2])}</h${level}>`); i++; continue;
      }
      if (/^ {0,3}(?:-{3,}|\*{3,}|_{3,})\s*$/.test(line)) { html.push("<hr>"); i++; continue; }
      const footnote = line.match(/^\[\^([A-Za-z0-9_-]+)\]:\s*(.*)$/);
      if (footnote) { html.push(`<p class="footnote" id="footnote-${esc(footnote[1])}"><strong>${esc(footnote[1])}.</strong> ${inline(footnote[2])}</p>`); i++; continue; }
      if (i + 1 < lines.length && line.includes("|") && splitTable(lines[i + 1]).every(cell => /^:?-{3,}:?$/.test(cell))) {
        const columns = splitTable(line), align = splitTable(lines[i + 1]);
        if (columns.length === align.length) {
          html.push('<div class="table-scroll"><table><thead><tr>' + columns.map(text => `<th>${inline(text)}</th>`).join("") + "</tr></thead><tbody>");
          i += 2;
          while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
            const cells = splitTable(lines[i++]);
            html.push("<tr>" + columns.map((_, n) => `<td>${inline(cells[n] || "")}</td>`).join("") + "</tr>");
          }
          html.push("</tbody></table></div>"); continue;
        }
      }
      const bullet = line.match(/^ {0,3}([-*+]|\d+[.)])\s+(.+)$/);
      if (bullet) {
        const ordered = /^\d/.test(bullet[1]), tag = ordered ? "ol" : "ul";
        html.push(`<${tag}>`);
        while (i < lines.length) {
          const item = lines[i].match(/^ {0,3}([-*+]|\d+[.)])\s+(.+)$/);
          if (!item || /^\d/.test(item[1]) !== ordered) break;
          const body = [item[2]]; i++;
          while (i < lines.length && /^ {2,}\S/.test(lines[i]) && !/^ {0,3}([-*+]|\d+[.)])\s/.test(lines[i])) body.push(lines[i++].trim());
          html.push(`<li>${body.map(text => inline(text)).join("<br>")}</li>`);
        }
        html.push(`</${tag}>`); continue;
      }
      if (/^ {0,3}>/.test(line)) {
        const quote = [];
        while (i < lines.length && /^ {0,3}>/.test(lines[i])) quote.push(lines[i++].replace(/^ {0,3}> ?/, ""));
        html.push(`<blockquote>${quote.map(text => inline(text)).join("<br>")}</blockquote>`); continue;
      }
      const paragraph = [line]; i++;
      while (i < lines.length && !isBlock(lines[i]) && !(lines[i].includes("|") && i + 1 < lines.length && splitTable(lines[i + 1]).every(cell => /^:?-{3,}:?$/.test(cell)))) paragraph.push(lines[i++]);
      html.push(`<p>${paragraph.map(text => inline(text)).join("<br>\n")}</p>`);
    }
    while (details-- > 0) html.push("</details>");
    return {html: html.join("\n"), headings};
  }

  const SHAPE_KEYS = new Set(['data', 'result', 'response', 'value', 'd', 'body', 'getchatsresponse', 'chats', 'conversations', 'chatlist', 'conversationlist', 'items', 'conversation', 'messages', 'status', 'statuscode', 'error', 'errors', 'errorcode', 'code', 'message', 'success', 'issuccess', 'succeeded', 'conversationid', 'conversation_id', 'chatid', 'id', 'chatname', 'title', 'name', 'displayname', 'hasmore', 'hasnextpage', 'moreavailable', 'nextlink', '@odata.nextlink', 'continuationtoken', 'nexttoken', 'skiptoken', 'pagetoken', 'totalcount', 'count']);
  const SHAPE_TYPES = new Set(["object", "array", "string", "number", "boolean", "null", "undefined", "other"]);
  function cleanShape(shape, depth = 0) {
    if (!object(shape) || !SHAPE_TYPES.has(shape.type) || depth > 5) return {type: "other"};
    const out = {type: shape.type};
    for (const key of ["length", "otherFieldCount"]) if (Number.isSafeInteger(shape[key]) && shape[key] >= 0) out[key] = shape[key];
    if (object(shape.sample)) out.sample = cleanShape(shape.sample, depth + 1);
    if (Array.isArray(shape.fields)) out.fields = shape.fields.slice(0, 30).filter(f => object(f) && SHAPE_KEYS.has(f.name)).map(f => ({name: f.name, shape: cleanShape(f.shape, depth + 1)}));
    return out;
  }

  const logStringKeys = ["time", "at", "kind", "operation", "method", "outcome", "source", "conversationId", "coverage", "errorCode", "phase", "event", "scope", "runId", "requestProfile", "applicationCategory", "authSource", "requestScenario", "requestThreadType", "requestSource", "listPath"];
  const logNumberKeys = ["sequence", "status", "httpStatus", "durationMs", "attempt", "recordCount", "listCount", "page", "uniqueCount", "requestedCount", "succeededCount", "failedCount", "successCount", "failureCount", "fallbackCount", "count", "retryAfterMs", "accountRevision", "idCount", "candidateCount", "nonEmptyCandidateCount", "ignoredEmptyArrays", "invalidItemCount", "knownIdCount", "beforeRecordCount", "afterRecordCount", "changedPathCount"];
  const logBoolKeys = ["hasContinuation", "explicitEnd", "verified", "truncated", "emptyList", "variantsPresent", "observedTemplate", "postSent", "changedSkipped", "diffTruncated", "titleChanged", "messagesChanged"];
  function sanitizeLogs(logs) {
    const snapshot = Array.isArray(logs) ? {entries: logs} : object(logs) ? logs : {};
    const entries = (Array.isArray(snapshot.entries) ? snapshot.entries : []).filter(object).map(event => {
      const clean = {};
      for (const key of logStringKeys) if (typeof event[key] === "string") clean[key] = safeText(event[key], key === "conversationId" ? 2048 : 250);
      for (const key of logNumberKeys) if (number(event[key]) !== null) clean[key] = event[key];
      for (const key of logBoolKeys) if (typeof event[key] === "boolean") clean[key] = event[key];
      if (event.responseShape) clean.responseShape = cleanShape(event.responseShape);
      if (["success", "ok", "succeeded", "unauthorized", "unauthenticated", "accessdenied", "forbidden", "notfound", "usernotfound", "conversationnotfound", "resourcenotfound", "invalidrequest", "invalidargument", "badrequest", "notsupported", "unlicensed", "licenserequired", "error", "failure", "failed", "throttled", "toomanyrequests", "invalidtoken", "tokenexpired", "interactionrequired", "loginrequired", "internalservererror", "unknownerror", "pending", "inprogress", "nocontent", "other", "absent", "multiple"].includes(event.resultStatus)) clean.resultStatus = event.resultStatus;
      if (typeof event.resultMessagePresent === "boolean") clean.resultMessagePresent = event.resultMessagePresent;
      if (Number.isSafeInteger(event.resultMessageLength) && event.resultMessageLength >= 0) clean.resultMessageLength = Math.min(1_000_000, event.resultMessageLength);
      return clean;
    });
    return {
      format: "m365-copilot-fetch-log", schemaVersion: 1,
      scope: "Browser-tab session events included in this export. Passive observations are separate from exporter API attempts.",
      dropped: integer(snapshot.dropped) ?? 0,
      accountRevision: integer(snapshot.accountRevision),
      firstSequence: integer(snapshot.firstSequence) ?? (entries.length ? integer(entries[0].sequence) : null),
      lastSequence: integer(snapshot.lastSequence) ?? (entries.length ? integer(entries[entries.length - 1].sequence) : null),
      entries
    };
  }

  function rolesOf(record) {
    const roles = {user: 0, assistant: 0, tool: 0, system: 0, unknown: 0};
    for (const message of record.conversation.messages) {
      const source = String(message.role || message.author?.role || message.author || "unknown").toLowerCase();
      const role = ["bot", "copilot"].includes(source) ? "assistant" : source === "human" ? "user" : ["plugin", "function"].includes(source) ? "tool" : source === "developer" ? "system" : source;
      roles[Object.prototype.hasOwnProperty.call(roles, role) ? role : "unknown"]++;
    }
    return roles;
  }

  const style = `:root{color-scheme:light}*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:#f1f5fa;color:#1b2940;font:15px/1.65 system-ui,-apple-system,Segoe UI,sans-serif}a{color:#1457a5;text-underline-offset:3px}a:hover{color:#083978}a:focus-visible,summary:focus-visible{outline:3px solid #5d9deb;outline-offset:3px}header.hero{background:#102d52;color:#fff;padding:36px 28px 30px}.hero-inner,main,.footer-inner{max-width:1200px;margin:auto}.eyebrow{font-size:12px;letter-spacing:.12em;text-transform:uppercase;color:#b6cdef}.hero h1{font-size:30px;line-height:1.2;margin:9px 0 12px}.hero p{color:#d4e2f5;margin:0;overflow-wrap:anywhere}.hero a{color:#dbeaff}main{padding:24px}.nav{display:flex;flex-wrap:wrap;gap:10px 20px;margin:0 0 20px}.nav a{font-weight:600}.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:20px}.card,section.box{border:1px solid #d9e3f0;background:#fff;border-radius:10px}.card{padding:16px}.card strong{font-size:30px;line-height:1.2;display:block}.card span{font-size:12px;color:#52657f}.box{padding:22px;margin-bottom:20px}h2{font-size:21px;line-height:1.35;margin:0 0 14px}h3{font-size:17px}h1,h2,h3,h4,h5,h6{scroll-margin-top:15px}p{margin:.6em 0 1em}.notice{border-left:4px solid #d79c35;background:#fff7e5;padding:14px 17px;margin:18px 0}.notice.good{background:#edf7f2;border-color:#34916c}.muted{color:#596c84;font-size:12px}.mono,code,pre{font-family:ui-monospace,SFMono-Regular,Consolas,monospace}.mono{font-size:11px;overflow-wrap:anywhere}code{font-size:.88em;background:#edf2f8;padding:2px 4px;border-radius:3px}pre{white-space:pre;overflow:auto;font-size:12px;line-height:1.6;margin:0;padding:15px}pre code{background:none;padding:0}.code-block{background:#f4f6fa;border:1px solid #dae3ee;border-radius:7px;overflow:hidden;margin:14px 0}.code-label{font-size:11px;padding:4px 12px;border-bottom:1px solid #dae3ee;background:#e9eef6}.table-scroll{overflow:auto}table{border-collapse:collapse;width:100%;font-size:13px}th,td{text-align:left;vertical-align:top;padding:10px 12px;border-bottom:1px solid #e2e9f2}th{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:#546780;background:#f5f7fb}td.actions{min-width:190px}td.actions a{display:inline-block;margin-right:12px;font-size:12px}.title{font-weight:650;overflow-wrap:anywhere;min-width:160px}.badge{font-size:11px;padding:2px 7px;background:#e7eef9;color:#27517f;border-radius:20px;white-space:nowrap}.badge.warn{background:#fff0cf;color:#845a0b}.badge.fail{background:#fbe8e6;color:#96382e}.badge.good{background:#e3f2e9;color:#216043}.number{text-align:right;font-variant-numeric:tabular-nums}.definition{display:grid;grid-template-columns:minmax(130px,210px) 1fr;gap:7px 16px;font-size:13px}.definition dt{font-weight:650;color:#50617b}.definition dd{margin:0;overflow-wrap:anywhere}.reader{max-width:970px;margin:auto}.reader article{overflow-wrap:anywhere}.reader article h1{font-size:26px;line-height:1.4;border-bottom:1px solid #e0e7f0;padding-bottom:10px}.reader article h2{margin-top:30px}.reader article h3{margin-top:24px}.reader article details{border:1px solid #dce4ee;border-radius:7px;padding:9px 13px;margin:12px 0;background:#f8fafc}.reader article summary{cursor:pointer;font-weight:600}.reader article blockquote{border-left:3px solid #9bb8dc;padding-left:16px;margin-left:0;color:#405570}.reader article img{display:none}.toc{max-height:230px;overflow:auto}.toc ul{padding-left:18px}.toc a{font-size:13px}.footnote{font-size:12px}.warning-list{padding-left:20px}.file-links{display:flex;gap:8px 20px;flex-wrap:wrap}.pill{display:inline-block;background:#eaf1fb;border:1px solid #cbdcf0;border-radius:6px;padding:6px 11px;text-decoration:none;font-size:12px}.log-table{font-size:11px}.log-table td,.log-table th{padding:7px 9px;white-space:nowrap}.log-table td.wrap{white-space:normal;min-width:130px;overflow-wrap:anywhere}footer{padding:18px 28px 32px;color:#596c84;font-size:12px}hr{border:0;border-top:1px solid #dce4ef;margin:24px 0}.empty{padding:24px;text-align:center;color:#65778e}@media(max-width:650px){header.hero{padding:24px 16px}.hero h1{font-size:24px}main{padding:14px}.box{padding:15px}.definition{grid-template-columns:1fr}.definition dd{margin-bottom:8px}.cards{grid-template-columns:repeat(2,minmax(0,1fr))}.card strong{font-size:25px}}@media print{body{background:white}header.hero{background:white;color:#111;padding:16px}.hero p,.eyebrow{color:#333}.box,.card{break-inside:avoid}.table-scroll{overflow:visible}.nav{display:none}a{color:inherit}details{display:block}}`;

  function page(title, subtitle, body, {eyebrow = "M365 Copilot · Offline review", reader = false} = {}) {
    return `<!doctype html>\n<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src 'none'; connect-src 'none'; object-src 'none'; script-src 'none'; base-uri 'none'; form-action 'none'"><meta name="referrer" content="no-referrer"><title>${esc(title)}</title><style>${style}</style></head><body><header class="hero"><div class="hero-inner"><div class="eyebrow">${esc(eyebrow)}</div><h1>${esc(title)}</h1><p>${esc(subtitle)}</p></div></header><main${reader ? ' class="reader"' : ""}>${body}</main><footer><div class="footer-inner">Generated locally. Conversation text is escaped; embedded images, scripts and remote resources do not execute. External sources open only when you click a link. Keep backup.json and the original files; readable views are derivatives.</div></footer></body></html>\n`;
  }

  function createFiles({backup = {}, entries = [], logs = [], run = {}} = {}) {
    if (!Array.isArray(entries)) throw new Error("Report entries must be an array.");
    const names = new Set();
    const rows = entries.map((entry, index) => {
      if (!object(entry?.record?.conversation) || !Array.isArray(entry.record.conversation.messages)) throw new Error("Report requires normalized conversation records.");
      const basename = validBasename(entry.basename), folded = basename.toLocaleLowerCase();
      if (names.has(folded)) throw new Error("Report filenames must be unique, including case-insensitive filesystems.");
      names.add(folded);
      const record = entry.record, c = record.conversation;
      return {
        entry, index, basename, anchor: "conversation-" + (index + 1), id: String(c.conversationId || ""),
        title: String(c.chatName || "Untitled conversation"), messages: c.messages.length, roles: rolesOf(record),
        source: String(record.provenance?.source || "unknown"), messageCoverage: coverage(record.completeness?.messages),
        capturedAt: String(record.provenance?.capturedAt || ""), warnings: (Array.isArray(record.completeness?.warnings) ? record.completeness.warnings : []).map(value => safeText(value)),
      };
    });
    const snapshot = sanitizeLogs(logs);
    const api = snapshot.entries.filter(event => event.kind === "api");
    const observations = snapshot.entries.filter(event => event.kind === "observation");
    const failures = (Array.isArray(backup.failures) ? backup.failures : []).map(item => ({conversationId: String(item?.conversationId || "unknown"), error: safeText(item?.error || "Conversation was not captured.")}));
    const requestedIds = unique((Array.isArray(run.requestedIds) ? run.requestedIds : Array.isArray(backup.scope?.requestedIds) ? backup.scope.requestedIds : rows.map(row => row.id)).filter(value => typeof value === "string"));
    const capturedIds = unique(rows.map(row => row.id));
    for (const id of requestedIds) if (!capturedIds.includes(id) && !failures.some(f => f.conversationId === id)) failures.push({conversationId: id, error: "No captured record in this export."});
    const roles = {user: 0, assistant: 0, tool: 0, system: 0, unknown: 0};
    for (const row of rows) for (const role of Object.keys(roles)) roles[role] += row.roles[role];
    const sourceManifests = (Array.isArray(backup.sourceArchives) ? backup.sourceArchives : []).filter(object).map(source => ({
      format: safeText(source.format || "unknown", 100), exportedAt: safeText(source.exportedAt || "", 100),
      sourceName: safeText(source.sourceName || "", 250), exporterVersion: safeText(source.exporter?.version || "unknown", 100),
      requestedConversations: integer(source.summary?.requested) ?? 0,
      requestedCoverage: coverage(source.completeness?.requestedConversations), accountHistory: coverage(source.completeness?.accountHistory),
      failures: (Array.isArray(source.failures) ? source.failures : []).map(failure => ({
        conversationId: safeText(failure?.conversationId || "unknown", 2048), error: safeText(failure?.error || "Prior export failed.")
      })),
    }));
    const countOutcomes = list => list.reduce((out, event) => { const key = event.outcome || "unknown"; out[key] = (out[key] || 0) + 1; return out; }, Object.create(null));
    const summary = {
      format: "m365-copilot-review-report", schemaVersion: 1,
      generatedAt: new Date().toISOString(), exporterVersion: safeText(backup.exporter?.version || "unknown", 100),
      run: {
        id: safeText(run.id || "", 200), startedAt: safeText(run.startedAt || "", 100), finishedAt: safeText(run.finishedAt || backup.exportedAt || "", 100),
        scope: safeText(run.scope || "selected conversations", 250), listCoverage: coverage(run.listCoverage || (backup.scope?.listComplete === true ? "complete" : backup.scope?.listComplete === false ? "partial" : "unknown")),
        listWarnings: (Array.isArray(run.listWarnings) ? run.listWarnings : []).map(value => safeText(value)),
      },
      counts: {
        requestedConversations: requestedIds.length, capturedConversations: capturedIds.length,
        snapshots: rows.length, messageRecords: rows.reduce((sum, row) => sum + row.messages, 0),
        failedConversations: unique(failures.map(f => f.conversationId)).length,
        apiSnapshots: rows.filter(row => row.source === "api").length,
        cachedOrObservedSnapshots: rows.filter(row => ["cache", "observed"].includes(row.source)).length,
        importedSnapshots: rows.filter(row => row.source === "import").length,
      },
      roles,
      sourceArchives: {count: sourceManifests.length,
        failedConversationIds: unique(sourceManifests.flatMap(source => source.failures.map(failure => failure.conversationId))).length,
        manifests: sourceManifests},
      completeness: {
        requestedConversations: failures.length ? "partial" : requestedIds.every(id => capturedIds.includes(id)) && requestedIds.length ? "complete" : "unknown",
        accountHistory: coverage(backup.completeness?.accountHistory), messages: coverage(backup.completeness?.messages), attachments: "references-only",
      },
      fetch: {
        scope: snapshot.scope, apiAttempts: api.length,
        readAttempts: api.filter(event => ["GetChats", "GetConversation"].includes(event.operation)).length,
        deleteAttempts: api.filter(event => event.operation === "DeleteConversation").length,
        successfulReadAttempts: api.filter(event => ["GetChats", "GetConversation"].includes(event.operation) && event.outcome === "success").length,
        retriesOrAuthRefresh: api.filter(event => ["retry", "auth-refresh"].includes(event.outcome)).length,
        outcomes: countOutcomes(api), observedResponses: observations.length, observedOutcomes: countOutcomes(observations),
        listResponses: api.filter(event => event.operation === "GetChats" && event.outcome === "success").length,
        conversationResponses: api.filter(event => event.operation === "GetConversation" && event.outcome === "success").length,
        returnedListItems: api.reduce((sum, event) => sum + (event.operation === "GetChats" && event.outcome === "success" ? event.listCount || 0 : 0), 0),
        returnedMessageRecords: api.reduce((sum, event) => sum + (event.operation === "GetConversation" && event.outcome === "success" ? event.recordCount || 0 : 0), 0),
        loggedEvents: snapshot.entries.length, droppedEvents: snapshot.dropped,
      },
      conversations: rows.map(({id, title, basename, anchor, messages, roles, source, messageCoverage, capturedAt, warnings}) => ({conversationId: id, title, basename, anchor, messageRecords: messages, roles, source, messageCoverage, capturedAt, warnings})),
      failures,
    };
    const files = [];
    const stats = summary.counts;
    const summaryCards = [[stats.requestedConversations, "Conversation IDs requested"], [stats.capturedConversations, "Conversations captured"], [stats.messageRecords, "Message records retained"], [stats.failedConversations, "Failed / missing conversation IDs"]].map(([value, label]) => `<div class="card"><strong>${value}</strong><span>${esc(label)}</span></div>`).join("");
    const coverageNote = `<div class="notice${stats.failedConversations || summary.sourceArchives.failedConversationIds ? "" : " good"}"><strong>${stats.failedConversations ? "Partial result: review the failures below." : !rows.length && sourceManifests.length ? "This report preserves source manifests; no conversation payloads are included." : summary.sourceArchives.failedConversationIds ? "Captured snapshots are available; prior exports also reported missing IDs." : "All captured data is available for review."}</strong><br>Export scope: ${esc(summary.run.scope)}.<br>Selected IDs: ${esc(summary.completeness.requestedConversations)} · API list pagination: ${esc(summary.run.listCoverage)} · Entire account history: ${esc(summary.completeness.accountHistory)} · Message history coverage: ${esc(summary.completeness.messages)}.<br>One record means one item in a conversation's messages array, including tools, progress and unknown roles. It does not mean one visible chat turn. Attachment bytes are not included.</div>`;
    const failureHtml = failures.length ? `<div class="table-scroll"><table><thead><tr><th>Conversation ID</th><th>Result</th></tr></thead><tbody>${failures.map(f => `<tr><td class="mono">${esc(f.conversationId)}</td><td>${esc(f.error)}</td></tr>`).join("")}</tbody></table></div>` : '<p class="muted">No failed or missing IDs in this export scope. This does not establish account-wide completeness.</p>';
    const roleHtml = Object.entries(roles).map(([role, count]) => `<tr><td>${esc(role)}</td><td class="number">${count}</td></tr>`).join("");
    const warningHtml = summary.run.listWarnings.length ? `<ul class="warning-list">${summary.run.listWarnings.map(text => `<li>${esc(text)}</li>`).join("")}</ul>` : "";
    const sourceHtml = sourceManifests.length ? `<section class="box" id="source-history"><h2>Prior source archive reports</h2><p>${sourceManifests.length} source manifest(s) retained in backup.json; ${summary.sourceArchives.failedConversationIds} distinct previously failed conversation ID(s). These are historical results and are not added to this export's failed-ID count.</p>${sourceManifests.map((source, index) => `<details><summary>Source ${index + 1}: ${esc(source.sourceName || source.format)} · ${esc(source.exportedAt || "date unavailable")} · ${source.failures.length} prior failure(s)</summary><p class="muted">Exporter ${esc(source.exporterVersion)} · ${source.requestedConversations} requested IDs · requested coverage: ${esc(source.requestedCoverage)} · account history: ${esc(source.accountHistory)}.</p>${source.failures.length ? `<div class="table-scroll"><table><thead><tr><th>Conversation ID</th><th>Original failure</th></tr></thead><tbody>${source.failures.map(failure => `<tr><td class="mono">${esc(failure.conversationId)}</td><td>${esc(failure.error)}</td></tr>`).join("")}</tbody></table></div>` : '<p class="muted">This source manifest lists no failures.</p>'}</details>`).join("")}<p class="muted">Earlier session logs are not reconstructed from conversation content. Keep the original review ZIP alongside a re-exported archive.</p></section>` : "";
    const rowsHtml = rows.map(row => `<tr id="${row.anchor}"><td class="number">${row.index + 1}</td><td><div class="title">${link(`readable/${row.basename}.html`, row.title)}</div><div class="mono">${esc(row.id)}</div></td><td class="number">${row.messages}</td><td><span class="badge${["cache", "observed"].includes(row.source) ? " warn" : ""}">${esc(row.source)}</span><br><span class="muted">messages: ${esc(row.messageCoverage)}</span></td><td class="actions">${link(`readable/${row.basename}.html`, "Read HTML")}${link(`markdown-readable/${row.basename}.md`, "Readable .md")}${link(`markdown-all/${row.basename}.md`, "All records .md")}${link(`raw/${row.basename}.json`, "Raw JSON")}${row.warnings.length ? `<details><summary class="muted">${row.warnings.length} warning(s)</summary><ul>${row.warnings.map(text => `<li>${esc(text)}</li>`).join("")}</ul></details>` : ""}</td></tr>`).join("");
    const fetchHtml = `<dl class="definition"><dt>Exporter HTTP attempts</dt><dd>${summary.fetch.apiAttempts} (${summary.fetch.readAttempts} read; ${summary.fetch.deleteAttempts} delete)</dd><dt>Successful read attempts</dt><dd>${summary.fetch.successfulReadAttempts}</dd><dt>Retry / auth refresh responses</dt><dd>${summary.fetch.retriesOrAuthRefresh}</dd><dt>GetChats responses</dt><dd>${summary.fetch.listResponses}; ${summary.fetch.returnedListItems} items returned across these responses</dd><dt>GetConversation responses</dt><dd>${summary.fetch.conversationResponses}; ${summary.fetch.returnedMessageRecords} records returned across these responses</dd><dt>Passive observations</dt><dd>${summary.fetch.observedResponses} (counted separately)</dd><dt>Events retained / dropped</dt><dd>${summary.fetch.loggedEvents} / ${summary.fetch.droppedEvents}</dd></dl><p class="muted">These are included browser-session logs, so they may contain history loading before this export and repeated fetches. Returned item/record totals can contain duplicates. The backup statistics above count the saved snapshots. HTTP acceptance of deletion does not by itself verify that a conversation disappeared.</p>${snapshot.dropped ? '<p class="notice">The in-memory log limit was reached. Earlier events are missing; this log is not a complete trace of the session.</p>' : ""}<p class="file-links">${link("logs.html", "Read API / event log", ' class="pill"')}${link("logs/fetch-log.json", "Log JSON")}${link("logs/fetch-log.ndjson", "Log NDJSON")}${link("summary.json", "Report summary JSON")}</p>`;
    files.push({name: "report.html", content: page("Copilot backup review", `Exporter ${summary.exporterVersion} · ${summary.run.finishedAt || summary.generatedAt}`, `<nav class="nav"><a href="#conversations">Conversations</a><a href="#fetch">API results & logs</a><a href="#failures">Failures</a><a href="#records">Record analysis</a>${sourceManifests.length ? '<a href="#source-history">Source history</a>' : ""}${link("backup.json", "Open backup.json")}</nav><div class="cards">${summaryCards}</div>${coverageNote}${warningHtml}<section class="box" id="conversations"><h2>Conversations · click a title to read</h2><p class="muted">${stats.snapshots} saved snapshot(s). Extract the complete ZIP before opening this report; relative links need the adjacent folders.</p><div class="table-scroll"><table><thead><tr><th>#</th><th>Conversation</th><th>Records</th><th>Source / coverage</th><th>Files</th></tr></thead><tbody>${rowsHtml || '<tr><td colspan="5" class="empty">No conversation payloads were saved. Review the failures and fetch log.</td></tr>'}</tbody></table></div></section><section class="box" id="fetch"><h2>API results & logs</h2>${fetchHtml}</section><section class="box" id="failures"><h2>Failed / missing conversations</h2>${failureHtml}</section>${sourceHtml}<section class="box" id="records"><h2>Record analysis</h2><p>${stats.messageRecords} message records across ${stats.snapshots} snapshots. ${stats.apiSnapshots} API snapshot(s), ${stats.cachedOrObservedSnapshots} cached/observed snapshot(s), ${stats.importedSnapshots} imported snapshot(s).</p><div class="table-scroll"><table><thead><tr><th>Normalized role</th><th class="number">Records</th></tr></thead><tbody>${roleHtml}</tbody></table></div><p class="muted">Readable Markdown can group or collapse tool/progress details. Raw JSON and all-record Markdown preserve the evidence used for these counts.</p></section>`) });

    const idRows = new Map(); for (const row of rows) if (!idRows.has(row.id)) idRows.set(row.id, row);
    const logRows = snapshot.entries.map(event => {
      const target = idRows.get(event.conversationId);
      const idLink = target ? `<a href="report.html#${target.anchor}">${esc(event.conversationId)}</a>` : esc(event.conversationId || "—");
      const extra = [event.errorCode, event.event, event.phase].filter(Boolean).map(value => esc(value));
      for (const key of ["coverage", "page", "hasContinuation", "requestedCount", "successCount", "failureCount", "fallbackCount", "requestProfile", "listPath", "idCount", "emptyList", "applicationCategory", "resultStatus", "resultMessagePresent", "resultMessageLength"]) if (event[key] != null) extra.push(`${esc(key)}: ${esc(event[key])}`);
      if (event.responseShape) extra.push(`<details><summary>Response shape (no values)</summary><pre>${esc(JSON.stringify(event.responseShape, null, 2))}</pre></details>`);
      return `<tr><td>${event.sequence ?? "—"}</td><td>${esc(event.time || event.at || "—")}</td><td>${esc(event.kind || "event")}</td><td>${esc(event.operation || event.phase || "—")}</td><td>${esc(event.outcome || "—")}</td><td>${event.status ?? event.httpStatus ?? "—"}</td><td>${event.attempt ?? "—"}</td><td>${event.durationMs ?? "—"}</td><td>${event.listCount ?? "—"}</td><td>${event.recordCount ?? "—"}</td><td class="wrap mono">${idLink}</td><td class="wrap">${extra.join("<br>")}</td></tr>`;
    }).join("");
    files.push({name: "logs.html", content: page("API and event log", "Read-only session trace · credentials, request headers and query payloads are omitted", `<nav class="nav">${link("report.html", "Back to report")}${link("logs/fetch-log.json", "JSON")}${link("logs/fetch-log.ndjson", "NDJSON")}</nav><section class="box"><h2>Fetch analysis</h2>${fetchHtml}</section><section class="box"><h2>Included events</h2><p class="muted">Exactly one API event per HTTP attempt. Passive observations and pagination summaries do not add to API attempt counts. Empty cells mean the value was not known. Error codes describe outcomes without saving credentials or response bodies.</p><div class="table-scroll"><table class="log-table"><thead><tr><th>#</th><th>Time (UTC)</th><th>Kind</th><th>Operation</th><th>Outcome</th><th>HTTP</th><th>Attempt</th><th>ms</th><th>List items</th><th>Records</th><th>Conversation ID</th><th>Details</th></tr></thead><tbody>${logRows || '<tr><td colspan="12" class="empty">No network events included. Imported archives and older backups may have no fetch log.</td></tr>'}</tbody></table></div></section>`) });

    for (const row of rows) {
      const rendered = markdownToHtml(row.entry.readableMarkdown || row.entry.allMarkdown || "");
      const prev = rows[row.index - 1], next = rows[row.index + 1];
      const nav = `<nav class="nav"><a href="../report.html#${row.anchor}">Back to report</a>${prev ? link(`${prev.basename}.html`, "← Previous") : ""}${next ? link(`${next.basename}.html`, "Next →") : ""}</nav>`;
      const toc = rendered.headings.length ? `<details class="box toc"><summary>Sections in this conversation (${rendered.headings.length})</summary><ul>${rendered.headings.map(h => `<li><a href="#${esc(h.id)}">${esc(h.text)}</a></li>`).join("")}</ul></details>` : "";
      const meta = `<section class="box"><dl class="definition"><dt>Conversation ID</dt><dd class="mono">${esc(row.id)}</dd><dt>Retained message records</dt><dd>${row.messages}</dd><dt>Source / coverage</dt><dd>${esc(row.source)} / ${esc(row.messageCoverage)}</dd></dl><p class="file-links">${link(`../markdown-readable/${row.basename}.md`, "Readable Markdown", ' class="pill"')}${link(`../markdown-all/${row.basename}.md`, "All records Markdown", ' class="pill"')}${link(`../raw/${row.basename}.json`, "Raw JSON", ' class="pill"')}${link("../logs.html", "API log", ' class="pill"')}</p>${row.warnings.length ? `<div class="notice">${row.warnings.map(text => esc(text)).join("<br>")}</div>` : ""}</section>`;
      files.push({name: `readable/${row.basename}.html`, content: page(row.title, `${row.messages} message records · snapshot ${row.index + 1} of ${rows.length}`, `${nav}${meta}${toc}<section class="box"><article>${rendered.html || '<p class="muted">No readable text in this snapshot. Open raw JSON to inspect all fields.</p>'}</article></section>${nav}`, {reader: true})});
    }
    files.push({name: "logs/fetch-log.json", content: json(snapshot)});
    files.push({name: "logs/fetch-log.ndjson", content: snapshot.entries.map(event => JSON.stringify(event)).join("\n") + (snapshot.entries.length ? "\n" : "")});
    files.push({name: "summary.json", content: json(summary)});
    return {files, summary};
  }
  return Object.freeze({createFiles, markdownToHtml, sanitizeLogs, safeLink, validBasename});
})();


/* Destructive-action workflow. UI supplies every approval; no background deletes.
 * Only the reviewed, immutable ID snapshot can reach the network dependency. */
