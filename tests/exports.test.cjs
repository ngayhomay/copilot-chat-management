const test = require('node:test');
const assert = require('node:assert/strict');
const modules = Promise.all([import('../src/export/markdown.js'), import('../src/export/html.js'), import('../src/export/files.js'), import('../src/export/zip.js')]);
const fixture = () => ({ title: 'Example <script>bad()</script>', provider: 'fixture', url: 'https://example.test/chat', capturedAt: '2026-10-26', messages: [{ role: 'assistant', model: 'test-model', createdAt: '2026-10-25', blocks: [{ type: 'markdown', text: '# Content\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n[Link](https://example.test/path)\n\n<script>globalThis.executed=true</script>' }, { type: 'thinking', text: 'private-thinking' }, { type: 'code', language: 'js', text: 'const x = `nested`;\n```\n<&' }, { type: 'math', text: 'x^2', display: true }, { type: 'image', url: 'https://example.test/image.png', alt: 'Picture' }, { type: 'attachment', url: 'https://example.test/file.pdf', name: 'file.pdf' }, { type: 'sources', items: [{ title: 'Source', url: 'https://example.test/source' }] }] }] });

async function unzip(blob, crc32) {
  const bytes = new Uint8Array(await blob.arrayBuffer()), view = new DataView(bytes.buffer), entries = {};
  let offset = 0;
  while (view.getUint32(offset, true) === 0x04034b50) {
    assert.equal(view.getUint16(offset + 6, true), 0x800);
    assert.equal(view.getUint16(offset + 8, true), 0);
    const size = view.getUint32(offset + 18, true), nameSize = view.getUint16(offset + 26, true), extraSize = view.getUint16(offset + 28, true);
    const name = new TextDecoder().decode(bytes.slice(offset + 30, offset + 30 + nameSize));
    const start = offset + 30 + nameSize + extraSize, data = bytes.slice(start, start + size);
    assert.equal(crc32(data), view.getUint32(offset + 14, true));
    entries[name] = data; offset = start + size;
  }
  assert.equal(view.getUint32(offset, true), 0x02014b50);
  assert.equal(view.getUint32(bytes.length - 22, true), 0x06054b50);
  assert.equal(view.getUint32(bytes.length - 6, true), offset);
  return entries;
}
const text = bytes => new TextDecoder().decode(bytes);

test('Markdown preserves semantic blocks, selection, metadata and adaptive fences', async () => {
  const [{ toMarkdown }] = await modules;
  const value = toMarkdown(fixture());
  assert.equal((value.match(/^# /gm) || []).length, 1);
  assert.equal((value.match(/^## /gm) || []).length, 1);
  assert.match(value, /^### Content$/m);
  assert.match(value, /^````js\nconst x = `nested`;\n```\n<&\n````$/m);
  assert.match(value, /\$\$\nx\^2\n\$\$/);
  assert.match(value, /\| A \| B \|/);
  assert.match(value, /test-model/);
  assert.match(value, /2026-10-25/);
  assert.match(value, /https:\/\/example.test\/file.pdf/);
  assert.doesNotMatch(value, /private-thinking|<script>/);
  const explicit = toMarkdown(fixture(), { includeThinking: true, includeMetadata: false });
  assert.match(explicit, /private-thinking/);
  assert.doesNotMatch(explicit, /test-model|2026-10-25/);
  const setext = fixture(); setext.messages[0].blocks = [{ type: 'markdown', text: 'Content\n=======\n\n<https://example.test>' }];
  const normalized = toMarkdown(setext);
  assert.match(normalized, /^### Content$/m);
  assert.match(normalized, /<https:\/\/example.test>/);
});

test('HTML renders safe complete offline document and validated print options', async () => {
  const [, { renderDocument }] = await modules;
  const doc = fixture();
  doc.messages[0].blocks.push({ type: 'markdown', text: '[bad](javascript:alert(1))\n\n<img src=x onerror=alert(1)>' });
  const html = renderDocument(doc, { theme: 'dark', pageSize: 'Letter', orientation: 'landscape', margins: 12 });
  assert.match(html, /^<!doctype html>/);
  assert.match(html, /<table>/);
  assert.match(html, /<pre><code>/);
  assert.match(html, /@page\{size:Letter landscape;margin:12mm\}/);
  assert.match(html, /color-scheme:dark/);
  assert.doesNotMatch(html, /<script|<img|href="javascript:|private-thinking/);
  assert.match(html, /x\^2/);
  const invalid = renderDocument(doc, { pageSize: 'A4;}body{display:none}', margins: '0; color:red' });
  assert.match(invalid, /@page\{size:A4 portrait;margin:16mm\}/);
  assert.match(renderDocument(doc, { paper: 'Letter', margin: 16 }), /@page\{size:Letter portrait;margin:16mm\}/);
});

test('ZIP entries are UTF8 STORE with valid CRC and safe paths', async () => {
  const [, , , { zipFiles, crc32 }] = await modules;
  assert.equal(crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
  const entries = await unzip(await zipFiles([{ name: 'Unicode-\u00e9.txt', data: 'hello' }]), crc32);
  assert.equal(text(entries['Unicode-\u00e9.txt']), 'hello');
  for (const name of ['../bad', '/bad', 'a\\b', 'a/./b', 'a//b']) await assert.rejects(zipFiles([{ name, data: '' }]));
  await assert.rejects(zipFiles([{ name: 'a', data: '' }, { name: 'a', data: '' }]));
});

test('DOCX contains OOXML styles, code, tables and external hyperlink relationships', async () => {
  const [, , { exportDocx }, { crc32 }] = await modules;
  const blob = await exportDocx(fixture());
  assert.equal(blob.type, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  const entries = await unzip(blob, crc32), document = text(entries['word/document.xml']);
  for (const name of ['[Content_Types].xml', '_rels/.rels', 'word/styles.xml', 'word/_rels/document.xml.rels']) assert.ok(entries[name]);
  assert.match(document, /<w:tbl>/);
  assert.match(document, /<w:pStyle w:val="Code"/);
  assert.match(document, /<w:hyperlink r:id="rId\d+"/);
  assert.match(document, /&lt;&amp;/);
  assert.doesNotMatch(document, /private-thinking/);
  assert.match(text(entries['word/_rels/document.xml.rels']), /TargetMode="External"/);
  assert.ok(JSON.parse(text(entries['isc4-export-manifest.json'])).limitations.length);
});

test('Asset ZIP never fetches by default and reports per-asset errors and rewritten links', async () => {
  const [, , { exportAssetZip }, { crc32 }] = await modules;
  const doc = fixture();
  doc.raw = { hidden: 'private-thinking' };
  doc.messages[0].blocks.push({ type: 'markdown', text: '![second](https://example.test/second.png) ![dup](https://example.test/image.png)' });
  let entries = await unzip(await exportAssetZip(doc), crc32);
  assert.equal(JSON.parse(text(entries['manifest.json'])).assets[0].status, 'not-fetched');
  const calls = [];
  entries = await unzip(await exportAssetZip(doc, { fetchAsset: async url => { calls.push(url); if (url.endsWith('second.png')) throw new Error('fixture failure'); return new Blob([new Uint8Array([1, 2, 3])]); } }), crc32);
  assert.equal(calls.length, 2);
  const manifest = JSON.parse(text(entries['manifest.json']));
  assert.equal(manifest.assets[0].status, 'saved');
  assert.equal(manifest.assets[1].status, 'error');
  assert.equal(manifest.assets[1].error, 'fixture failure');
  assert.deepEqual([...entries[manifest.assets[0].name]], [1, 2, 3]);
  assert.match(text(entries['conversation.md']), /assets\/001-Picture/);
  assert.doesNotMatch(text(entries['document.json']), /private-thinking/);
  assert.equal(doc.messages[0].blocks.find(block => block.type === 'image').url, 'https://example.test/image.png');
});

test('PNG rejects non-browser environments instead of returning a placeholder', async () => {
  const [, , { exportPng }] = await modules;
  await assert.rejects(exportPng(fixture()), /browser canvas/);
});
test('offline MathML renders equations without changing fenced or inline code',async()=>{
  const {markdownToHtml}=await import('../src/export/html.js');
  const html=markdownToHtml('$x^2$\n\n$$\n\\frac{1}{2}\n$$\n\n`$code$`\n\n```text\n$literal$\n```');
  assert.match(html,/<math/);assert.match(html,/<mfrac>/);assert.match(html,/\$literal\$/);assert.match(html,/\$code\$/);
  assert.doesNotMatch(html,/https:\/\/[^" ]+\.(js|css)/);
});
test('code highlighting preserves source text and escapes tag-shaped strings',async()=>{
 const {highlightCode}=await import('../src/export/highlight.js');
 const rendered=highlightCode('const x = "<script>"; // note','js');
 assert.match(rendered,/syntax-keyword/);assert.match(rendered,/syntax-string/);assert.doesNotMatch(rendered,/<script>/);
 assert.equal(rendered.replace(/<[^>]+>/g,'').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"'),'const x = "<script>"; // note');
});
