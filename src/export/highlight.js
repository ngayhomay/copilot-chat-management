// A deliberately small, deterministic lexer: escaped plain text for unknown
// languages, token colors for common code without running or modifying code.
const escape = value => String(value).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
export function highlightCode(source, language = "") {
  const supported = /^(?:js|javascript|ts|typescript|json|python|py|bash|sh|shell|sql|css|java|c|cpp|csharp|go|rust|rs)$/i.test(language);
  if (!supported) return escape(source);
  const keywords = /^(?:const|let|var|function|return|if|else|for|while|class|new|async|await|try|catch|throw|import|export|from|def|with|as|in|is|None|True|False|true|false|null|SELECT|FROM|WHERE|JOIN|AND|OR|fn|pub|use|struct|impl|match|package|func)$/;
  const pattern = /("(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|`(?:\\.|[^`\\])*`|\/\/[^\n]*|\/\*[\s\S]*?\*\/|#[^\n]*|\b\d+(?:\.\d+)?\b|\b[A-Za-z_$][\w$]*\b)/g;
  let out = "", offset = 0;
  for (const match of String(source).matchAll(pattern)) {
    out += escape(source.slice(offset, match.index));
    const value = match[0];
    const kind = /^["'`]/.test(value) ? "string" : /^(?:\/\/|\/\*|#)/.test(value) ? "comment" : /^\d/.test(value) ? "number" : keywords.test(value) ? "keyword" : "";
    out += kind ? `<span class="syntax-${kind}">${escape(value)}</span>` : escape(value);
    offset = match.index + value.length;
  }
  return out + escape(source.slice(offset));
}
