// Copyright (c) minh8356. Independently authored ISC4 adapters.
const definitions = [
  ['chatgpt', 'ChatGPT', ['chatgpt.com', 'chat.openai.com'], '^/(?:$|c/|share/|g/)'],
  ['claude', 'Claude', ['claude.ai'], '^/(?:$|new(?:/|$)|chat/|share/|project/|cowork(?:/|$))'],
  ['gemini', 'Gemini', ['gemini.google.com'], '^/(?:app|share|gem)(?:/|$)'],
  ['deepseek', 'DeepSeek', ['chat.deepseek.com'], '^/(?:$|a/chat/|chat/|share/)'],
  ['grok', 'Grok', ['grok.com'], '^/(?:$|chat/|c/|share/)'],
  ['consumer-copilot', 'Microsoft Copilot', ['copilot.microsoft.com'], '^/'],
  ['m365', 'Microsoft 365 Copilot', ['m365.cloud.microsoft', 'copilot.cloud.microsoft', 'm365.microsoft.com', 'microsoft365.com', 'www.microsoft365.com'], '^/(?:[a-z]{2}(?:-[a-z]{2})?/)?(?:chat|copilot)(?:/|$)'],
  ['github-copilot', 'GitHub Copilot', ['github.com'], '^/copilot(?:/|$)'],
  ['perplexity', 'Perplexity', ['www.perplexity.ai', 'perplexity.ai'], '^/(?:$|search/|page/)'],
  ['yuanbao', 'Yuanbao', ['yuanbao.tencent.com'], '^/(?:$|chat/|bot/|chat-share/)'],
  ['notebooklm', 'NotebookLM', ['notebooklm.google.com', 'notebook.google.com'], '^/notebook/'],
  ['kimi', 'Kimi', ['kimi.ai', 'www.kimi.ai', 'kimi.com', 'www.kimi.com'], '^/(?:$|chat/|share/)'],
  ['qwen', 'Qwen', ['chat.qwen.ai'], '^/(?:$|c/|s/)'],
  ['doubao', 'Doubao', ['www.doubao.com', 'doubao.com'], '^/chat(?:/|$)'],
  ['google-ai-studio', 'Google AI Studio', ['aistudio.google.com'], '^/(?:app/)?(?:prompts|live)(?:/|$)'],
  ['google-search-ai', 'Google Search AI', ['www.google.com', 'google.com', 'www.google.co.uk', 'google.co.uk', 'www.google.com.hk', 'google.com.hk'], '^/search$'],
];

export const PROVIDERS = Object.freeze(definitions.map(([id, name, hosts, path]) => Object.freeze({
  id, name, hosts: Object.freeze(hosts), path,
  capabilities: Object.freeze({ captureVisible: true, readConversation: id === 'chatgpt', listHistory: false,
    assets: true, delete: false, captureMethod: 'dom', messages: 'visible-only', history: 'unknown',
    thinking: 'only-if-rendered', liveVerified: false }),
})));

export const CAPTURE_MATCHES = Object.freeze([...new Set(PROVIDERS.flatMap(provider =>
  provider.hosts.map(host => `https://${host}/*`)))]);

export function providerForId(id) {
  return PROVIDERS.find(provider => provider.id === id) || null;
}

export function matchProvider(value) {
  let url;
  try { url = new URL(value); } catch { return null; }
  if (url.protocol !== 'https:') return null;
  return PROVIDERS.find(provider => provider.hosts.includes(url.hostname) &&
    new RegExp(provider.path).test(url.pathname) &&
    (provider.id !== 'google-search-ai' || url.searchParams.get('udm') === '50' || url.searchParams.get('aep') === '1' || url.searchParams.has('mtid'))) || null;
}
