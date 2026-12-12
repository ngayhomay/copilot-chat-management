const test = require('node:test');
const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const path = require('node:path');
const fixtures = require('./fixtures/providers/sites.cjs');
const chatgptTurns = require('./fixtures/providers/chatgpt-turns.cjs');
const m365Base = fixtures.find(fixture => fixture.id === 'm365');
const m365Roots = ['https://copilot.cloud.microsoft/', 'https://copilot.cloud.microsoft/?auth=2',
  'https://copilot.cloud.microsoft/en-us/', 'https://copilot.cloud.microsoft/vi'].map(url => ({...m365Base, url}));

test('registry has exact host/path coverage and honest capabilities', async () => {
  const { PROVIDERS, matchProvider, providerForId, CAPTURE_MATCHES } = await import('../src/providers/registry.js');
  assert.equal(PROVIDERS.length, 16);
  for (const fixture of fixtures) {
    assert.equal(matchProvider(fixture.url)?.id, fixture.id);
    const provider = providerForId(fixture.id);
    assert.equal(provider.capabilities.messages, 'visible-only');
    assert.equal(provider.capabilities.history, 'unknown');
    assert.equal(provider.capabilities.readConversation, fixture.id === 'chatgpt');
    assert.equal(provider.capabilities.listHistory, false);
    assert.equal(provider.capabilities.delete, false);
    assert.equal(provider.capabilities.liveVerified, false);
    assert(CAPTURE_MATCHES.includes(`https://${new URL(fixture.url).hostname}/*`));
  }
  for (const invalid of ['https://chatgpt.com.evil.org/c/123', 'http://chatgpt.com/c/123', 'https://github.com/settings', 'https://www.google.com/search?q=normal', 'https://tongyi.aliyun.com/', 'not a url']) assert.equal(matchProvider(invalid), null);
  assert.equal(providerForId('unknown'), null);
  for (const [url, id] of [
    ['https://copilot.cloud.microsoft/en-us/chat/conversation/a', 'm365'],
    ['https://microsoft365.com/vi-vn/chat/a', 'm365'],
    ['https://www.microsoft365.com/chat/a', 'm365'],
    ['https://notebook.google.com/notebook/a', 'notebooklm'],
    ['https://www.google.co.uk/search?mtid=a', 'google-search-ai'],
    ['https://www.google.com.hk/search?udm=50', 'google-search-ai'],
    ['https://claude.ai/cowork/a', 'claude'],
    ['https://gemini.google.com/gem/a', 'gemini'],
  ]) assert.equal(matchProvider(url)?.id, id);
});

test('Copilot cloud root routes capture conversations while M365 shell management stays independent', async () => {
  const { matchProvider, isM365ManagementUrl } = await import('../src/providers/registry.js');
  const { capturePage } = await import('../src/providers/capture.js');
  for (const fixture of m365Roots) assert.equal(matchProvider(fixture.url)?.id, 'm365', fixture.url);
  for (const host of ['m365.cloud.microsoft', 'copilot.cloud.microsoft', 'm365.microsoft.com', 'microsoft365.com', 'www.microsoft365.com']) {
    for (const suffix of ['/', '/en-us/', '/apps/?from=portal', '/settings']) {
      const url = 'https://' + host + suffix;
      assert.equal(isM365ManagementUrl(url), true, url);
      if (host !== 'copilot.cloud.microsoft' || !['/', '/en-us/'].includes(suffix)) assert.equal(matchProvider(url), null, url);
    }
    for (const suffix of ['/chat/conversation/fixture', '/vi-vn/copilot/fixture']) {
      assert.equal(matchProvider('https://' + host + suffix)?.id, 'm365');
    }
  }
  const invalid = ['https://copilot.cloud.microsoft.example.test/', 'https://cloud.microsoft/',
    'https://office.com/', 'https://copilot.microsoft.com/', 'https://teams.microsoft.com/',
    'https://copilot.cloud.microsoft:8443/chat', 'https://user@copilot.cloud.microsoft/chat',
    'https://user:secret@m365.cloud.microsoft/chat', 'http://copilot.cloud.microsoft/', 'not a url'];
  for (const url of invalid) {
    assert.equal(isM365ManagementUrl(url), false, url);
    if (url !== 'https://copilot.microsoft.com/') assert.equal(matchProvider(url), null, url);
  }
  assert.equal(matchProvider('https://copilot.microsoft.com/')?.id, 'consumer-copilot');
  const originalLocation = Object.getOwnPropertyDescriptor(globalThis, 'location');
  try {
    for (const url of [...invalid.filter(value => value !== 'not a url'), 'https://copilot.cloud.microsoft/settings', 'https://m365.cloud.microsoft/']) {
      Object.defineProperty(globalThis, 'location', {value: {href: url}, configurable: true});
      const result = await capturePage('m365');
      assert.equal(result.captureError?.message, 'Unsupported or ambiguous conversation page', url);
    }
  } finally {
    if (originalLocation) Object.defineProperty(globalThis, 'location', originalLocation);
    else delete globalThis.location;
  }
});

test('serialized capture runs in Chromium for all 16 semantic fixtures', { timeout: 120000 }, async () => {
  const { capturePage } = await import('../src/providers/capture.js');
  const runner = path.join(__dirname, 'fixtures/providers/run-browser.py');
  const results = await new Promise((resolve, reject) => {
    const child = spawn('uv', ['run', '--with', 'playwright==1.58.0', 'python', runner], { windowsHide: true });
    let stdout = '', stderr = '';
    child.stdout.on('data', data => { stdout += data; });
    child.stderr.on('data', data => { stderr += data; });
    child.on('error', reject);
    child.on('close', code => code === 0 ? resolve(JSON.parse(stdout)) : reject(new Error(`Browser fixture exit ${code}: ${stderr}`)));
    child.stdin.end(JSON.stringify({ source: capturePage.toString(), fixtures: [...fixtures,...chatgptTurns,...m365Roots] }));
  });
  assert.equal(results.length, fixtures.length+chatgptTurns.length+m365Roots.length);
  for (const result of results) {
    const doc = result.document;
    assert.equal(doc.provider, result.id);
    assert.equal(doc.format, 'isc4-chat-document');
    assert.equal(doc.schemaVersion, 1);
    assert.deepEqual(doc.coverage, { messages: 'visible-only', history: 'unknown' });
    assert.deepEqual(doc.messages.map(message => message.role), ['user', 'assistant']);
    const blocks = doc.messages[1].blocks;
    const markdown = blocks.find(block => block.type === 'markdown').text;
    assert.match(markdown, /````js\nconst fence = "```";\n\n\nnext\(\);\n````/);
    assert.match(markdown, /\| A \| B \|\n\| --- \| --- \|\n\| x\\\|y \| z \|/);
    assert.match(markdown, /\$x\^2\$/);
    assert.doesNotMatch(markdown, /CONTROL_SECRET|HIDDEN_SECRET|SCRIPT_SECRET|EXPORTER_SECRET|Available thought/);
    assert.equal(blocks.find(block => block.type === 'thinking').text, 'Available thought');
    assert.equal(blocks.find(block => block.type === 'image').url, 'https://example.org/image.png');
    assert.equal(blocks.find(block => block.type === 'attachment').name, 'file.pdf');
    assert.equal(blocks.find(block => block.type === 'sources').items[0].url, 'https://example.org/source');
    assert(result.stable && result.empty && result.mismatch, result.id);
  }
  assert.equal(results[fixtures.length].document.messages[0].id,'turn-user');
  assert.equal(results[fixtures.length].document.messages[1].id,'turn-assistant');
  assert.equal(results[fixtures.length+1].document.messages[0].id,'unit-user');
  assert.equal(results[fixtures.length+1].document.messages[1].id,'unit-assistant');
});
