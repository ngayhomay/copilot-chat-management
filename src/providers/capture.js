// Copyright (c) minh8356. This entire function is serialized into the isolated world.
// Keep every helper and site selector inside it: no module closure dependencies.
export async function capturePage(providerId) {
  try {
  const url = new URL(location.href);
  const adapters = {
    chatgpt: { hosts: ['chatgpt.com', 'chat.openai.com'], path: /^\/(?:$|c\/|share\/|g\/)/,
      user: '[data-message-author-role="user"], main [data-turn="user"], main [data-content-search-unit-key*="user"]',
      assistant: '[data-message-author-role="assistant"], main [data-turn="assistant"], main [data-content-search-unit-key*="assistant"]' },
    claude: { hosts: ['claude.ai'], path: /^\/(?:$|new(?:\/|$)|chat\/|share\/|project\/|cowork(?:\/|$))/,
      user: '[data-testid="user-message"]', assistant: '[data-is-streaming], .font-claude-response, [data-testid="assistant-message"]' },
    gemini: { hosts: ['gemini.google.com'], path: /^\/(?:app|share|gem)(?:\/|$)/,
      user: 'user-query', assistant: 'model-response' },
    deepseek: { hosts: ['chat.deepseek.com'], path: /^\/(?:$|a\/chat\/|chat\/|share\/)/,
      user: '.fbb737a4, [data-role="user"]', assistant: '.ds-markdown, [data-role="assistant"]' },
    grok: { hosts: ['grok.com'], path: /^\/(?:$|chat\/|c\/|share\/)/,
      user: '.message-bubble [data-role="user"], .message-bubble.bg-surface-l1, [data-message-role="user"]', assistant: '.message-bubble .response-content-markdown, [data-message-role="assistant"]' },
    'consumer-copilot': { hosts: ['copilot.microsoft.com'], path: /^\//,
      user: '[data-content="user-message"], [data-testid="user-message"]', assistant: '[data-content="ai-message"], [data-testid="ai-message"]' },
    m365: { hosts: ['m365.cloud.microsoft', 'copilot.cloud.microsoft', 'm365.microsoft.com', 'microsoft365.com', 'www.microsoft365.com'], path: /^\/(?:[a-z]{2}(?:-[a-z]{2})?\/)?(?:chat|copilot)(?:\/|$)/,
      user: '[data-testid="user-message"], [data-message-author-role="user"], [data-content="user-message"], .fui-ChatMyMessage', assistant: '[data-testid="ai-message"], [data-message-author-role="assistant"], [data-content="ai-message"], .fui-ChatMessage' },
    'github-copilot': { hosts: ['github.com'], path: /^\/copilot(?:\/|$)/,
      user: '[data-role="user"], [data-testid="user-message"], .copilot-chat-user-message', assistant: '[data-role="assistant"], [data-testid="assistant-message"], .copilot-chat-assistant-message' },
    perplexity: { hosts: ['www.perplexity.ai', 'perplexity.ai'], path: /^\/(?:$|search\/|page\/)/,
      user: '[data-testid="user-query"], [data-testid="query"]', assistant: '[data-testid="answer"], .prose' },
    yuanbao: { hosts: ['yuanbao.tencent.com'], path: /^\/(?:$|chat\/|bot\/|chat-share\/)/,
      user: '.agent-chat__list__item--human .agent-chat__bubble, .hyc-content-text', assistant: '.agent-chat__list__item--ai .agent-chat__bubble, .hyc-common-markdown' },
    notebooklm: { hosts: ['notebooklm.google.com', 'notebook.google.com'], path: /^\/notebook\//,
      user: '.from-user-container .message-text-content, [data-message-role="user"]', assistant: '.from-model-container .message-text-content, [data-message-role="assistant"]' },
    kimi: { hosts: ['kimi.ai', 'www.kimi.ai', 'kimi.com', 'www.kimi.com'], path: /^\/(?:$|chat\/|share\/)/,
      user: '.chat-content-item-user .user-content, .chat-content-item.user .segment-content', assistant: '.chat-content-item-assistant .markdown, .chat-content-item.assistant .segment-content' },
    qwen: { hosts: ['chat.qwen.ai'], path: /^\/(?:$|c\/|s\/)/,
      user: '.user-message-content, [data-role="user"]', assistant: '.assistant-message-content, [data-role="assistant"]' },
    doubao: { hosts: ['www.doubao.com', 'doubao.com'], path: /^\/chat(?:\/|$)/,
      user: '[data-testid="send_message"], [data-testid="user_message"]', assistant: '[data-testid="receive_message"], [data-testid="assistant_message"]' },
    'google-ai-studio': { hosts: ['aistudio.google.com'], path: /^\/(?:app\/)?(?:prompts|live)(?:\/|$)/,
      user: 'ms-chat-turn[data-turn-role="User"], ms-chat-turn.user, [data-message-role="user"]', assistant: 'ms-chat-turn[data-turn-role="Model"], ms-chat-turn.model, [data-message-role="assistant"]' },
    'google-search-ai': { hosts: ['www.google.com', 'google.com', 'www.google.co.uk', 'google.co.uk', 'www.google.com.hk', 'google.com.hk'], path: /^\/search$/,
      user: '[data-scope-id="ai-mode"] .user-query, [data-testid="aim-user-query"]', assistant: '[data-scope-id="ai-mode"] .model-response, [data-testid="aim-response"], [data-subtree="aimc"]' },
  };
  const copilotRoot = url.hostname === 'copilot.cloud.microsoft' && /^\/(?:[a-z]{2}(?:-[a-z]{2})?\/?)?$/.test(url.pathname);
  const matches = Object.keys(adapters).filter(id => adapters[id].hosts.includes(url.hostname) &&
    (id !== 'm365' || !url.port && !url.username && !url.password) &&
    (adapters[id].path.test(url.pathname) || id === 'm365' && copilotRoot) &&
    (id !== 'google-search-ai' || url.searchParams.get('udm') === '50' || url.searchParams.get('aep') === '1' || url.searchParams.has('mtid')));
  if (url.protocol !== 'https:' || matches.length !== 1 || (providerId && matches[0] !== providerId)) {
    throw new Error('Unsupported or ambiguous conversation page');
  }
  providerId = matches[0];
  const adapter = adapters[providerId];
  const ignored = 'script, style, noscript, template, button, input, textarea, select, nav, [role="toolbar"], [hidden], [aria-hidden="true"], [data-isc4], [id^="isc4-"], .isc4-exporter';
  const visible = node => {
    for (let current = node; current && current.nodeType === 1; current = current.parentElement) {
      if (current.matches(ignored)) return false;
      const style = getComputedStyle(current);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
    }
    return true;
  };
  const safeUrl = value => {
    if (!value) return '';
    try { const resolved = new URL(value, url.href); return /^https?:$/.test(resolved.protocol) ? resolved.href : ''; } catch { return ''; }
  };
  const hash = value => {
    let result = 2166136261;
    for (let i = 0; i < value.length; i++) result = Math.imul(result ^ value.charCodeAt(i), 16777619);
    return (result >>> 0).toString(16);
  };
  const mathText = node => node.getAttribute('data-latex') || node.querySelector('annotation[encoding="application/x-tex"]')?.textContent || node.getAttribute('alttext') || node.textContent;
  const markdown = node => {
    if (node.nodeType === 3) return node.textContent;
    if (node.nodeType !== 1 || !visible(node)) return '';
    const tag = node.tagName.toLowerCase();
    if (node.matches('.katex, math, [data-latex]')) return `$${mathText(node)}$`;
    if (tag === 'img') return '';
    const text = Array.from(node.childNodes).map(markdown).join('');
    if (tag === 'br') return '\n';
    if (tag === 'pre') {
      const code = node.querySelector('code') || node;
      const source = code.textContent;
      const ticks = Math.max(3, ...Array.from(source.matchAll(/`+/g), match => match[0].length + 1));
      const fence = '`'.repeat(ticks);
      const language = (code.className || '').match(/language-([\w+-]+)/)?.[1] || '';
      return `\n\n${fence}${language}\n${source}\n${fence}\n\n`;
    }
    if (tag === 'code') {
      const fence = '`'.repeat(Math.max(1, ...Array.from(text.matchAll(/`+/g), match => match[0].length + 1)));
      return `${fence} ${text} ${fence}`;
    }
    if (tag === 'table') {
      const rows = Array.from(node.querySelectorAll('tr')).filter(visible).map(row =>
        Array.from(row.children).filter(cell => /^(TH|TD)$/.test(cell.tagName)).map(cell => markdown(cell).trim().replace(/\|/g, '\\|').replace(/\n/g, '<br>')));
      if (!rows.length) return '';
      const width = Math.max(...rows.map(row => row.length));
      const line = row => `| ${Array.from({ length: width }, (_, i) => row[i] || '').join(' | ')} |`;
      return `\n\n${[line(rows[0]), line(Array(width).fill('---')), ...rows.slice(1).map(line)].join('\n')}\n\n`;
    }
    if (tag === 'a') { const href = safeUrl(node.getAttribute('href')); return href ? `[${text.replace(/\]/g, '\\]')}](${href.replace(/\)/g, '%29')})` : text; }
    if (tag === 'strong' || tag === 'b') return `**${text}**`;
    if (tag === 'em' || tag === 'i') return `*${text}*`;
    if (/^h[1-6]$/.test(tag)) return `\n\n${'#'.repeat(Number(tag[1]))} ${text}\n\n`;
    if (tag === 'li') return `\n- ${text.trim()}`;
    if (tag === 'blockquote') return `\n\n${text.trim().split('\n').map(line => `> ${line}`).join('\n')}\n\n`;
    return /^(p|div|section|article|ul|ol)$/.test(tag) ? `\n${text}\n` : text;
  };
  const selector = `${adapter.user}, ${adapter.assistant}`;
  const candidates = Array.from(document.querySelectorAll(selector)).filter(visible);
  // Prefer the outer semantic message when a site nests matching content nodes.
  const nodes = candidates.filter(node => !candidates.some(other => other !== node && other.contains(node)));
  const usedIds = new Map();
  const messages = [];
  for (const node of nodes) {
    const isUser = node.matches(adapter.user);
    const isAssistant = node.matches(adapter.assistant);
    if (isUser === isAssistant) throw new Error('Ambiguous message role');
    const role = isUser ? 'user' : 'assistant';
    const blocks = [];
    const clone = node.cloneNode(true);
    const originals = Array.from(node.querySelectorAll('*'));
    Array.from(clone.querySelectorAll('*')).forEach((element, index) => {
      if (!visible(originals[index])) element.remove();
    });
    // Strip before text traversal too, including code blocks with injected controls.
    clone.querySelectorAll(ignored).forEach(element => element.remove());
    const thinkingSelector = '[data-testid="thinking"], [data-thinking], .thinking-content, .ds-think-content';
    const thoughts = Array.from(node.querySelectorAll(thinkingSelector)).filter(visible);
    const thoughtsClone = Array.from(clone.querySelectorAll(thinkingSelector));
    thoughtsClone.forEach(element => element.remove());
    const text = markdown(clone).trim();
    if (text) blocks.push({ type: 'markdown', text });
    for (const thought of thoughts) {
      const text = markdown(thought).trim();
      if (text) blocks.push({ type: 'thinking', text });
    }
    for (const image of node.querySelectorAll('img')) {
      if (!visible(image)) continue;
      const imageUrl = safeUrl(image.currentSrc || image.getAttribute('src'));
      if (imageUrl) blocks.push({ type: 'image', url: imageUrl, alt: image.getAttribute('alt') || '' });
    }
    for (const math of node.querySelectorAll('.katex-display, math[display="block"], [data-latex][data-display="true"]')) {
      if (visible(math)) blocks.push({ type: 'math', text: mathText(math), display: true });
    }
    const sources = [];
    for (const link of node.querySelectorAll('a[href]')) {
      if (!visible(link)) continue;
      const linkUrl = safeUrl(link.getAttribute('href'));
      if (!linkUrl) continue;
      if (link.hasAttribute('download') || link.matches('[data-attachment], [data-testid="attachment"], .attachment')) {
        blocks.push({ type: 'attachment', url: linkUrl, name: link.getAttribute('download') || link.textContent.trim() || 'attachment', mimeType: link.getAttribute('type') || '' });
      }
      if (link.matches('[data-citation], [data-source], .citation, .source') || link.closest('[data-testid="sources"], .sources, .citations')) {
        if (!sources.some(source => source.url === linkUrl)) sources.push({ title: link.textContent.trim() || linkUrl, url: linkUrl });
      }
    }
    if (sources.length) blocks.push({ type: 'sources', items: sources });
    if (!blocks.length) continue;
    const stable = node.getAttribute('data-message-id') || node.getAttribute('data-chatgpt-selection-message-id') || node.getAttribute('data-turn-id') || node.getAttribute('data-request-id') || node.id;
    const base = stable || `${role}-${hash(JSON.stringify(blocks))}`;
    const occurrence = usedIds.get(base) || 0;
    usedIds.set(base, occurrence + 1);
    messages.push({ id: occurrence ? `${base}-${occurrence + 1}` : base, role,
      model: node.getAttribute('data-model') || '', createdAt: node.querySelector('time[datetime]')?.getAttribute('datetime') || '', blocks });
  }
  if (!messages.length) throw new Error('No visible conversation messages found for this provider. Wait until the conversation is visible, then retry. If it is already visible, use Diagnose capture and send the structural JSON file.');
  return { format: 'isc4-chat-document', schemaVersion: 1, id: `${providerId}:${hash(url.origin + url.pathname + url.search)}`,
    provider: providerId, title: document.title || 'Conversation', url: url.href, capturedAt: new Date().toISOString(),
    coverage: { messages: 'visible-only', history: 'unknown' }, messages };
  } catch (error) {
    return {captureError: {code: 'CAPTURE_PAGE_UNREADABLE', message: String(error?.message || 'The page collector could not read this conversation.')}};
  }
}
