// Copyright (c) minh8356. Independently authored ISC4 adapters.
const M365_PAGE_HOSTS = Object.freeze(['m365.cloud.microsoft', 'copilot.cloud.microsoft', 'm365.microsoft.com', 'microsoft365.com', 'www.microsoft365.com']);
const isM365Page = url => url.protocol === 'https:' && M365_PAGE_HOSTS.includes(url.hostname) && !url.port && !url.username && !url.password;
const isCopilotRoot = url => url.hostname === 'copilot.cloud.microsoft' && /^\/(?:[a-z]{2}(?:-[a-z]{2})?\/?)?$/.test(url.pathname);
const definitions = [
  ['chatgpt', 'ChatGPT', ['chatgpt.com', 'chat.openai.com'], '^/(?:$|c/|share/|g/)'],
  ['claude', 'Claude', ['claude.ai'], '^/(?:$|new(?:/|$)|chat/|share/|project/|cowork(?:/|$))'],
  ['gemini', 'Gemini', ['gemini.google.com'], '^/(?:app|share|gem)(?:/|$)'],
  ['deepseek', 'DeepSeek', ['chat.deepseek.com'], '^/(?:$|a/chat/|chat/|share/)'],
  ['grok', 'Grok', ['grok.com'], '^/(?:$|chat/|c/|share/)'],
  ['consumer-copilot', 'Microsoft Copilot', ['copilot.microsoft.com'], '^/'],
  ['m365', 'Microsoft 365 Copilot', M365_PAGE_HOSTS, '^/(?:[a-z]{2}(?:-[a-z]{2})?/)?(?:chat|copilot)(?:/|$)'],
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

// Session/history tools can run on an M365 shell without a visible conversation.
// Keep this capability independent of the narrower DOM conversation routes.
export function isM365ManagementUrl(value) {
  try { return isM365Page(new URL(value)); } catch { return false; }
}

export function matchProvider(value) {
  let url;
  try { url = new URL(value); } catch { return null; }
  if (url.protocol !== 'https:') return null;
  return PROVIDERS.find(provider => provider.hosts.includes(url.hostname) &&
    (provider.id !== 'm365' || isM365Page(url)) &&
    (new RegExp(provider.path).test(url.pathname) || provider.id === 'm365' && isCopilotRoot(url)) &&
    (provider.id !== 'google-search-ai' || url.searchParams.get('udm') === '50' || url.searchParams.get('aep') === '1' || url.searchParams.has('mtid'))) || null;
}
