// Copyright (c) minh8356. Independently authored passive response adapters.
import { ArchiveCore } from '../archive-core.js';
import { documentFromLegacy, parseDocument, remoteUrl, stableDocumentId } from '../document.js';

const object = value => value !== null && typeof value === 'object' && !Array.isArray(value);
const credential = /^(?:authorization|proxy[-_]?authorization|cookie|set[-_]?cookie|password|passwd|secret|client[-_]?secret|api[-_]?key|access[-_]?token|refresh[-_]?token|id[-_]?token|auth[-_]?token|session[-_]?token|session[-_]?key|token|credentials)$/i;
const roleNames = {user: 'user', human: 'user', assistant: 'assistant', bot: 'assistant', copilot: 'assistant', model: 'assistant', system: 'system', developer: 'system', tool: 'tool', function: 'tool'};
function roleOf(message) {
  const values = [message.role, message.sender, typeof message.author === 'string' ? message.author : message.author?.role]
    .filter(value => value !== undefined && value !== null);
  const roles = values.map(value => typeof value === 'string' ? roleNames[value.toLowerCase()] : undefined);
  return roles.length && roles.every(role => role && role === roles[0]) ? roles[0] : null;
}
function sources(value) {
  if (!Array.isArray(value)) return [];
  return value.flatMap(item => {
    const url = remoteUrl(typeof item === 'string' ? item : item?.url || item?.seeMoreUrl || item?.targetLink);
    return url ? [{title: typeof item === 'string' ? item : String(item.title || item.name || item.displayName || url), url}] : [];
  });
}
function blocksOf(value, output = [], depth = 0) {
  if (depth > 30 || value == null) return output;
  if (typeof value === 'string') { output.push({type: 'markdown', text: value}); return output; }
  if (Array.isArray(value)) { for (const block of value) blocksOf(block, output, depth + 1); return output; }
  if (!object(value)) return output;
  const type = String(value.type || value.content_type || '').toLowerCase();
  const text = typeof value.text === 'string' ? value.text : typeof value.content === 'string' ? value.content : undefined;
  if (['thinking', 'think', 'reasoning'].includes(type)) {
    const thinking = typeof value.thinking === 'string' ? value.thinking : text;
    if (thinking !== undefined) output.push({type: 'thinking', text: thinking});
  } else if (['code', 'artifact'].includes(type)) {
    if (text !== undefined) output.push({type: 'code', text, language: value.language || ''});
  } else if (['image', 'image_url', 'image_asset_pointer'].includes(type)) {
    const url = remoteUrl(value.url || value.image_url?.url || value.image_url || value.source?.url || value.asset_pointer);
    if (url) output.push({type: 'image', url, alt: value.alt || value.title || 'Image'});
  } else if (['file', 'attachment', 'document'].includes(type)) {
    const url = remoteUrl(value.url || value.download_url || value.downloadUrl || value.source?.url);
    if (url) output.push({type: 'attachment', url, name: value.name || value.file_name || 'Attachment', mimeType: value.mimeType || value.mime_type || ''});
  } else if (['sources', 'citations'].includes(type)) {
    const items = sources(value.items || value.sources || value.citations);
    if (items.length) output.push({type: 'sources', items});
  } else if (['tool_result', 'tool_use'].includes(type)) {
    // Structured results are data; never interpret tool names, input, or executable markup.
    if (value.content !== undefined) blocksOf(value.content, output, depth + 1);
  } else if (!type || ['text', 'markdown', 'response', 'request', 'multimodal_text'].includes(type)) {
    if (text !== undefined) output.push({type: 'markdown', text});
    else if (Array.isArray(value.parts)) blocksOf(value.parts, output, depth + 1);
  }
  return output;
}
function messageOf(message, index) {
  if (!object(message)) return null;
  const role = roleOf(message);
  if (!role) return null;
  const id = message.id ?? message.uuid ?? message.messageId ?? message.message_id ?? message.responseId;
  const blocks = blocksOf(message.content ?? message.blocks ?? message.fragments ?? message.text ?? message.message);
  if (typeof message.reasoning_content === 'string') blocks.unshift({type: 'thinking', text: message.reasoning_content});
  for (const image of message.images || []) blocksOf(typeof image === 'string' ? {type: 'image', url: image} : { ...image, type: 'image' }, blocks);
  for (const file of message.attachments || message.files || []) blocksOf({...file, type: 'attachment'}, blocks);
  const items = sources(message.citations || message.sources || message.sourceAttributions || message.metadata?.citations);
  if (items.length) blocks.push({type: 'sources', items});
  if (!blocks.length) return null;
  return {id: id === undefined ? `api-message-${index + 1}` : String(id), role, blocks,
    model: message.model || message.metadata?.model_slug || '', createdAt: String(message.created_at ?? message.create_time ?? message.createdAt ?? '')};
}
function ancestorMessages(mapping, current, field = 'message') {
  if (!object(mapping) || typeof current !== 'string' || !Object.hasOwn(mapping, current)) return null;
  const chain = [], seen = new Set();
  while (current !== null && current !== undefined && current !== '') {
    if (seen.has(current) || !Object.hasOwn(mapping, current) || !object(mapping[current])) return null;
    seen.add(current);
    const node = mapping[current];
    if (field ? node[field] != null : true) chain.push(field ? node[field] : node);
    current = node.parent ?? node.parentId ?? null;
  }
  return chain.reverse();
}

// A boundary for untrusted page snapshots. Unknown schemas, conflicting roles,
// cycles, oversized input and invalid ISC4 documents all yield null.
export function normalizeProviderResponse(providerId, raw, {url = '', title = '', conversationId = ''} = {}) {
  try {
    const encoded = JSON.stringify(raw, (key, value) => credential.test(key) ? undefined : value);
    if (!encoded || encoded.length > 10 * 1024 * 1024) return null;
    const safe = JSON.parse(encoded);
    if (!object(safe)) return null;
    let envelope = safe, input;
    switch (providerId) {
      case 'chatgpt': {
        const identities = [safe.conversation_id, safe.id].filter(value => value !== undefined && value !== null);
        if (identities.some(id => typeof id !== 'string' || !id || id !== identities[0] || conversationId && id !== conversationId)) return null;
        input = ancestorMessages(safe.mapping, safe.current_node);
        if (input) input = input.filter(message => !(message?.metadata?.is_visually_hidden_from_conversation === true ||
          ['user_editable_context','model_editable_context'].includes(message?.content?.content_type) ||
          message?.author?.role === 'system' && Array.isArray(message.content?.parts) && message.content.parts.every(part => part === '')));
        break;
      }
      case 'claude': input = safe.chat_messages; break;
      case 'deepseek': envelope = safe.data?.biz_data; input = envelope?.chat_messages; break;
      case 'qwen': {
        envelope = safe.data?.chat;
        const history = envelope?.history;
        input = history?.current_id ? ancestorMessages(history.messages || envelope.messages, history.current_id, '') : envelope?.messages;
        break;
      }
      case 'grok': input = safe.responses; break;
      case 'consumer-copilot': input = safe.messages; break;
      case 'perplexity': envelope = safe.thread || safe; input = envelope.entries; break;
      case 'yuanbao': envelope = safe.data || safe; input = envelope.messages; break;
      case 'kimi': envelope = safe.data || safe; input = envelope.items || envelope.messages; break;
      case 'notebooklm': {
        if (typeof safe.question !== 'string' || !(typeof safe.answer === 'string' || object(safe.answer) || Array.isArray(safe.answer))) return null;
        input = [{id: safe.question_id || 'question', role: 'user', content: safe.question}, {id: safe.answer_id || 'answer', role: 'assistant', content: safe.answer, citations: safe.citations}];
        break;
      }
      case 'gemini': input = safe.messages; break; // Structured JSON only, not undocumented batchexecute RPC tuples.
      case 'doubao': envelope = safe.data || safe; input = envelope.messages; break;
      case 'm365': {
        const response = safe.rawConversationResponse || safe;
        const conversation = ArchiveCore.normalizeConversation(response, {conversationId});
        if (!conversation.messages.length || conversation.messages.some(message => !roleOf(message))) return null;
        const doc = documentFromLegacy({conversation, raw: safe}, 'm365');
        return parseDocument({...doc, url: url || doc.url, title: title || doc.title, coverage: {messages: 'api-response', history: 'unknown'}});
      }
      default: return null;
    }
    if (!Array.isArray(input) || !input.length || input.length > 10000) return null;
    const messages = input.map((original, index) => {
      let message = original;
      if (providerId === 'chatgpt' && object(original)) {
        const type = original.content?.content_type;
        let blocks;
        if (type === 'execution_output' || type === 'system_error') blocks = typeof original.content.text === 'string' ? [{type:'markdown',text:original.content.text}] : [];
        else if (type === 'thoughts') blocks = (Array.isArray(original.content.thoughts) ? original.content.thoughts : []).flatMap(thought => typeof thought.content === 'string' ? [{type:'thinking',text:thought.content}] : []);
        else if (type === 'reasoning_recap') blocks = typeof original.content.content === 'string' ? [{type:'thinking',text:original.content.content}] : [];
        else if (Array.isArray(original.content?.parts)) blocks = original.content.parts.flatMap(part => {
          if (part?.content_type === 'image_asset_pointer' && !remoteUrl(part.asset_pointer)) return [{type:'markdown',text:'[Image not downloaded; original reference retained in library backup.]'}];
          const parsed = blocksOf(part);
          return parsed.length ? parsed : [{type:'markdown',text:'[Unsupported content part; original retained in library backup.]'}];
        });
        else blocks = blocksOf(original.content);
        blocks = blocks.filter(block => typeof block.text !== 'string' || block.text.trim());
        if (!blocks.length) blocks = [{type:'markdown',text:`[Unsupported or empty content: ${String(type || 'unknown').replace(/[^a-z0-9_-]/gi,'').slice(0,60)}; original retained in library backup.]`}];
        message = {...original, content:blocks};
      }
      if (providerId === 'deepseek' && object(original) && original.role === undefined && original.author === undefined && original.sender === undefined && Array.isArray(original.fragments)) {
        const types = original.fragments.map(fragment => fragment.type);
        if (types.every(type => ['THINK', 'RESPONSE'].includes(type))) message = {...original, role: 'assistant'};
        else if (types.length && types.every(type => type === 'REQUEST')) message = {...original, role: 'user'};
      }
      if (providerId === 'grok' && object(original) && typeof original.isHuman === 'boolean') {
        const role = original.isHuman ? 'user' : 'assistant';
        if (original.role !== undefined || original.author !== undefined || original.sender !== undefined) {
          if (roleOf(original) !== role) return null;
        } else message = {...original, role};
      }
      if (providerId === 'doubao' && typeof message?.content === 'string' && /^[\[{]/.test(message.content)) {
        try { message = {...message, content: JSON.parse(message.content)}; } catch { return null; }
      }
      return messageOf(message, index);
    });
    if (messages.some(message => !message)) return null;
    const id = conversationId || envelope?.conversation_id || envelope?.conversationId || envelope?.id || safe.conversation_id || safe.uuid || stableDocumentId(encoded);
    return parseDocument({format: 'isc4-chat-document', schemaVersion: 1, id: `${providerId}:${id}`, provider: providerId,
      title: title || envelope?.title || safe.title || safe.name || 'Conversation', url,
      coverage: {messages: 'api-response', history: 'unknown'}, messages, raw: safe});
  } catch { return null; }
}
