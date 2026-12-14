// Serialized into the isolated world. Structural counts only: no text, IDs,
// URLs, page title, storage, headers, tokens or conversation data are returned.
export function diagnoseCapturePage() {
  const selectors = [
    '[data-message-author-role="user"]', '[data-message-author-role="assistant"]',
    '[data-turn="user"]', '[data-turn="assistant"]',
    '[data-content-search-unit-key*="user"]', '[data-content-search-unit-key*="assistant"]',
    'article[data-testid^="conversation-turn"]', '[data-turn-id]', '[data-turn-key]',
    'main article', 'main .markdown', '[data-testid="user-message"]', '[data-testid="ai-message"]',
    '[data-content="user-message"]', '[data-content="ai-message"]', '.fui-ChatMyMessage', '.fui-ChatMessage'
  ];
  const excluded = 'nav,[role="toolbar"],[hidden],[aria-hidden="true"],[data-isc4],[id^="isc4-"]';
  const count = (root, selector) => {
    const nodes = [...root.querySelectorAll(selector)];
    let visible = 0, hidden = 0, ignored = 0;
    for (const node of nodes) {
      let blocked = false;
      for (let current = node; current; current = current.parentElement) {
        if (current.matches(excluded)) { ignored++; blocked = true; break; }
        const style = current.ownerDocument.defaultView.getComputedStyle(current);
        if (style.display === 'none' || style.visibility === 'hidden') { hidden++; blocked = true; break; }
      }
      if (!blocked) visible++;
    }
    return {total: nodes.length, visible, hidden, ignored};
  };
  const contexts = [], roots = [document];
  let openShadowRoots = 0, inaccessibleFrames = 0;
  for (let index = 0; index < roots.length && index < 64; index++) {
    const root = roots[index];
    contexts.push({kind: root.nodeType === 9 ? 'document' : 'open-shadow-root',
      counts: Object.fromEntries(selectors.map(selector => [selector, count(root, selector)]))});
    for (const element of root.querySelectorAll('*')) {
      if (element.shadowRoot && !roots.includes(element.shadowRoot)) {roots.push(element.shadowRoot); openShadowRoots++;}
      if (element.tagName === 'IFRAME') {
        try {
          const child = element.contentDocument;
          if (child && !roots.includes(child)) roots.push(child); else inaccessibleFrames++;
        } catch { inaccessibleFrames++; }
      }
    }
  }
  return {format: 'isc4-capture-diagnostics', version: 2, readyState: document.readyState,
    hasMain: !!document.querySelector('main'), frames: document.querySelectorAll('iframe').length,
    openShadowRoots, inaccessibleFrames, contextsTruncated: roots.length > 64, contexts,
    counts: Object.fromEntries(selectors.map(selector => [selector, count(document, selector)]))};
}
