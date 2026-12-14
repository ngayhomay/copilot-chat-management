# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
"""Run uv run tests/extension_checks.py [--channel msedge] after the primary build."""

import argparse
import json
import os
from pathlib import Path
import re
import tempfile
from urllib.parse import parse_qs, urlparse
import zipfile

from playwright.sync_api import expect, sync_playwright

ROOT = Path(__file__).resolve().parents[1]
EXT = ROOT / 'dist' / 'isc4-extension'
OUT_ROOT = ROOT / 'tests' / 'browser-evidence' / 'current'
APP_ID = '12345678-1234-4123-8123-123456789012'
COPILOT = 'https://copilot.cloud.microsoft/?view=temporary'
CHATGPT = 'https://chatgpt.com/c/isc4-demo'
FIXTURES = {
    COPILOT: '''<!doctype html><meta charset="utf-8"><title>Budget planning</title>
        <main><div data-testid="user-message">How much should we budget?</div>
        <div data-testid="ai-message"><p>Set aside <strong>USD 75</strong>.</p>
        <button>Ignored controls</button></div>
        <div data-testid="ai-message" hidden>Ignored private draft</div></main>''',
    CHATGPT: '''<!doctype html><title>Code sample</title><main>
        <div data-turn="user" data-message-id="u1">Explain safe exports</div>
        <div data-turn="assistant" data-message-id="a1"><h2>Result</h2>
        <pre><code class="language-js">const answer = 42;</code></pre>
        <table><thead><tr><th>Format</th><th>Local</th></tr></thead>
        <tbody><tr><td>Markdown</td><td>Yes</td></tr></tbody></table></div></main>''',
}


def reveal(page, selector):
    """Open collapsed parents through their summaries, in document order."""
    target = page.locator(selector)
    closed = target.locator('xpath=ancestor::details[not(@open)]')
    for _ in range(closed.count()):
        closed.first.locator(':scope > summary').click()
    expect(target).to_be_visible()
    return target


def download(page, selector, suffix):
    button = reveal(page, selector)
    with page.expect_download(timeout=20000) as received:
        button.click()
    item = received.value
    assert item.suggested_filename.endswith(suffix), item.suggested_filename
    return item.path()


def screenshots(page, out, name):
    for width in (390, 1440):
        page.set_viewport_size({'width': width, 'height': 985})
        page.screenshot(path=out / f'{name}-{width}.png', full_page=True, animations='disabled')
        assert page.evaluate('document.documentElement.scrollWidth <= innerWidth'), (name, width)


def check_account(context, base, out):
    # Open the actual popup page as an unsupported tab. It must work without a provider tab.
    popup = context.new_page()
    popup.set_viewport_size({'width': 390, 'height': 640})
    popup.goto(base + 'popup.html')
    expect(popup.locator('#manage-m365')).to_be_visible()
    expect(popup.locator('#capture')).to_be_hidden()
    expect(popup.locator('#more')).to_have_js_property('open', False)
    popup.locator('body').screenshot(path=out / 'popup.png')
    popup.locator('#more > summary').click()
    expect(popup.locator('[data-section="settings"]')).to_be_visible()
    popup.locator('#more > summary').click()
    with context.expect_page() as opened:
        popup.locator('#manage-m365').click()
    workspace = opened.value
    workspace.wait_for_url(base + 'workspace.html?*')
    assert parse_qs(urlparse(workspace.url).query)['section'] == ['m365']
    expect(workspace.locator('#section-m365')).to_have_js_property('open', True)
    for section in ('capture', 'library', 'export', 'notion', 'settings'):
        expect(workspace.locator('#section-' + section)).to_have_js_property('open', False)
    action = workspace.locator('#m365-action')
    expect(action).to_be_visible()
    expect(action).to_be_enabled()
    expect(action).to_have_text('Set up Microsoft')
    expect(workspace.locator('#m365-settings')).to_be_hidden()
    screenshots(workspace, out, 'm365-home')
    action.click()
    client = workspace.locator('#m365-client-id')
    expect(client).to_be_visible()
    expect(client).to_have_value('')
    redirect = workspace.evaluate("chrome.identity.getRedirectURL('m365')")
    expect(workspace.locator('#m365-redirect')).to_have_value(redirect)
    screenshots(workspace, out, 'm365-setup')
    # Only configure a public test identifier. Never launch an interactive sign-in.
    client.fill('invalid')
    workspace.locator('#m365-save').click()
    expect(workspace.locator('#m365-error')).to_contain_text('Application (client) ID')
    expect(workspace.locator('#m365-settings')).to_have_js_property('open', True)
    client.fill(APP_ID)
    workspace.locator('#m365-save').click()
    expect(action).to_have_text('Sign in with Microsoft')
    expect(workspace.locator('#m365-status')).to_have_text('Not connected')
    workspace.reload()
    expect(action).to_have_text('Sign in with Microsoft')
    expect(reveal(workspace, '#m365-client-id')).to_have_value(APP_ID)
    workspace.locator('#m365-settings > summary').click()
    return workspace


def check_connection_ui(context, worker, page):
    # Exercise the real extension worker, session storage and UI. Only the
    # browser consent prompt and two Microsoft HTTPS responses are simulated.
    calls = []

    def consent(route):
        assert route.request.method == 'POST'
        assert route.request.headers.get('origin') == 'chrome-extension://' + urlparse(worker.url).netloc
        calls.append('grant')
        route.fulfill(json={'access_token': 'offline-fixture', 'token_type': 'Bearer', 'expires_in': 3600})

    def profile(route):
        calls.append('profile')
        route.fulfill(json={'id': 'example', 'displayName': 'Test profile'})

    context.route('https://login.microsoftonline.com/organizations/oauth2/v2.0/token', consent)
    context.route('https://graph.microsoft.com/v1.0/me?*', profile)
    worker.evaluate('''() => {
        chrome.identity.launchWebAuthFlow = async ({url}) => {
            const redirect = new URL(chrome.identity.getRedirectURL('m365'));
            redirect.searchParams.set('state', new URL(url).searchParams.get('state'));
            redirect.searchParams.set('code', 'fixture');
            return redirect.href;
        };
    }''')
    action = page.locator('#m365-action')
    action.click()
    expect(action).to_have_text('Check connection')
    expect(page.locator('#m365-status')).to_contain_text('Test profile')
    page.reload()
    expect(action).to_have_text('Check connection')
    action.click()
    expect(page.locator('#m365-hint')).to_contain_text('Profile verified')
    reveal(page, '#m365-disconnect').click()
    expect(action).to_have_text('Sign in with Microsoft')
    expect(page.locator('#m365-status')).to_have_text('Not connected')
    assert calls == ['grant', 'profile', 'profile']


def capture(page, title):
    reveal(page, '#refresh-tabs').click()
    option = page.locator('#source-tab option').filter(has_text=title)
    expect(option).to_have_count(1)
    page.locator('#source-tab').select_option(value=option.get_attribute('value'))
    page.locator('#capture').click()
    expect(page.locator('#document-title')).to_have_text(title, timeout=15000)
    expect(page.locator('#message-count')).to_have_text('2/2 selected')


def check_m365(page, source, out):
    source.goto(COPILOT)
    page.bring_to_front()
    expect(page.locator('#library-count')).to_have_text('0')
    page.locator('#m365-capture').click()
    expect(page.locator('#section-capture')).to_have_js_property('open', True)
    expect(page.locator('#source-tab option:checked')).to_contain_text('Budget planning')
    page.locator('#capture').click()
    expect(page.locator('#document-title')).to_have_text('Budget planning', timeout=15000)
    expect(page.locator('#message-count')).to_have_text('2/2 selected')
    expect(page.locator('#messages')).to_contain_text('USD 75')
    expect(page.locator('#messages')).not_to_contain_text('Ignored')
    source.close()
    page.reload()
    search = reveal(page, '#m365-search')
    page.locator('#m365-load').click()
    items = page.locator('#m365-documents li button')
    expect(items).to_have_count(1)
    expect(items.first).to_contain_text('Budget planning')
    search.fill('absent')
    expect(items).to_have_count(0)
    search.fill('usd 75')
    expect(items).to_have_count(1)
    search.fill('BuDgEt')
    expect(items).to_have_count(1)
    screenshots(page, out, 'm365-history')
    items.first.click()
    expect(page.locator('#document-title')).to_have_text('Budget planning')
    page.locator('#show-export').click()
    expect(page.locator('#section-export')).to_have_js_property('open', True)
    page.locator('#format').select_option('markdown')
    md = download(page, '#export', '.md').read_text(encoding='utf-8-sig')
    assert 'How much should we budget?' in md and '**USD 75**' in md and 'Ignored' not in md
    backup = json.loads(download(page, '#backup-library', '.json').read_bytes())
    assert backup['format'] == 'isc4-library' and backup['schemaVersion'] == 1
    doc, = backup['documents']
    assert doc['provider'] == 'm365' and doc['coverage']['messages'] == 'visible-only'
    assert doc['url'] == 'https://copilot.cloud.microsoft/'
    assert [msg['role'] for msg in doc['messages']] == ['user', 'assistant']
    assert 'Ignored' not in str(backup) and APP_ID not in str(backup)


def check_exports(page, out):
    expect(page.locator('.readable-content table')).to_be_visible()
    expect(page.locator('.readable-content code')).to_contain_text('answer')
    page.locator('#messages input[type=checkbox]').first.uncheck()
    expect(page.locator('#message-count')).to_have_text('1/2 selected')
    fmt = reveal(page, '#format')
    fmt.select_option('markdown')
    md = download(page, '#export', '.md').read_text(encoding='utf-8-sig')
    assert 'const answer = 42;' in md and 'Explain safe exports' not in md
    assert '<pre style=' not in md and md.count('\n# ') == 0
    for name, suffix in [('docx', '.docx'), ('png', '.png'), ('json', '.json'), ('assets', '.zip')]:
        fmt.select_option(name)
        path = download(page, '#export', suffix)
        if name == 'png':
            assert path.read_bytes().startswith(b'\x89PNG\r\n\x1a\n')
        elif name == 'json':
            doc = json.loads(path.read_bytes())
            assert doc['format'] == 'isc4-chat-document'
            assert [msg['role'] for msg in doc['messages']] == ['assistant']
        elif name == 'docx':
            with zipfile.ZipFile(path) as archive:
                assert b'answer' in archive.read('word/document.xml')
        else:
            with zipfile.ZipFile(path) as archive:
                assert {'conversation.md', 'manifest.json'} <= set(archive.namelist())
    reveal(page, '#preview').click()
    expect(page.locator('#preview-dialog')).to_be_visible()
    preview = page.frame_locator('#preview-frame')
    expect(preview.locator('h1')).to_have_text('Code sample')
    pdf_page = page.context.new_page()
    pdf_page.set_content(page.locator('#preview-frame').get_attribute('srcdoc'))
    assert pdf_page.pdf(print_background=True, prefer_css_page_size=True).startswith(b'%PDF-')
    pdf_page.close()
    page.locator('#preview-close').click()
    page.reload()
    expect(page.locator('#document-title')).to_have_text('Code sample')
    for theme in ('light', 'dark'):
        reveal(page, '#theme').select_option(theme)
        reveal(page, '#format')
        screenshots(page, out, 'export-' + theme)


def check_library(page):
    expect(page.locator('#library-count')).to_have_text('2')
    search = reveal(page, '#m365-search')
    search.fill('')
    expect(page.locator('#m365-documents li button')).to_have_count(1)
    expect(page.locator('#m365-documents')).not_to_contain_text('Code sample')
    reveal(page, '#documents')
    for item in page.locator('#documents input[type=checkbox]').all():
        item.check()
    reveal(page, '#combine').click()
    expect(page.locator('#provider-label')).to_have_text('collection')
    expect(page.locator('#library-count')).to_have_text('3')
    expect(page.locator('#messages')).to_contain_text('USD 75')
    expect(page.locator('#messages')).to_contain_text('answer = 42')
    page.locator('#import-files').set_input_files({
        'name': 'Notion-export.html', 'mimeType': 'text/html',
        'buffer': b'<html><head><title>Imported Notion</title></head><body><h1>Notes</h1>'
                  b'<p>safe content</p><script>window.injectionExecuted=true</script>'
                  b'<pre>code\n  indent</pre></body></html>',
    })
    expect(page.locator('#document-title')).to_have_text('Imported Notion')
    expect(page.locator('.readable-content')).to_contain_text('safe content')
    assert not page.evaluate('window.injectionExecuted === true')


def check_other_provider(page, out):
    source = page.context.new_page()
    source.goto(CHATGPT)
    page.bring_to_front()
    capture(page, 'Code sample')
    check_exports(page, out)
    check_library(page)
    diagnostic = download(page, '#capture-diagnostics', '.json').read_text(encoding='utf-8-sig')
    data = json.loads(diagnostic)
    assert data['format'] == 'isc4-capture-diagnostics'
    assert data['counts']['[data-turn="user"]']['total'] == 1
    assert 'Explain safe exports' not in diagnostic and 'chatgpt.com/c/' not in diagnostic
    assert data['extensionVersion'] == json.loads((ROOT / 'extension/manifest.json').read_text())['version']
    reveal(page, '#documents')
    page.locator('#documents').get_by_text('Code sample', exact=True).click()
    expect(page.locator('#document-title')).to_have_text('Code sample')
    first_id = urlparse(page.url).fragment
    source.locator('[data-turn="assistant"]').evaluate("node => node.querySelector('h2').textContent='Updated sample'")
    reveal(page, '#capture').click()
    expect(page.locator('#messages')).to_contain_text('Updated sample')
    assert urlparse(page.url).fragment != first_id
    expect(page.locator('#library-count')).to_have_text('5')
    source.evaluate('document.body.replaceChildren()')
    reveal(page, '#capture').click()
    expect(page.locator('#status')).to_contain_text('No visible conversation messages')
    expect(page.locator('#library-count')).to_have_text('5')
    source.close()


def check_notion(page):
    # All API calls are fulfilled in-memory, including a denied destination and a confirmed send.
    requests = []
    allowed = True

    def notion_api(route):
        request = route.request
        requests.append(request.method)
        if request.url.endswith('/users/me'):
            return route.fulfill(json={'object': 'user', 'type': 'bot', 'id': APP_ID,
                                       'name': 'Sample connection', 'bot': {'workspace_name': 'Test'}})
        if not allowed:
            return route.fulfill(status=404, json={'code': 'object_not_found'})
        return route.fulfill(json={'object': 'page', 'id': APP_ID if request.method == 'POST'
                                  else request.url.split('/')[-1]})

    page.context.route('https://api.notion.com/v1/**', notion_api)
    status = page.locator('#notion-connection-status')
    reveal(page, '#notion-write').click()
    expect(status).to_contain_text('Connect an API token')
    expect(page.locator('#preview-dialog')).not_to_be_visible()
    page.evaluate('chrome.permissions.request = async () => true')
    reveal(page, '#notion-token').fill('TEST_ONLY_NOTION_TOKEN')
    page.locator('#notion-connect').click()
    expect(status).to_contain_text('Destination is accessible')
    reveal(page, '#notion-lock').click()
    parent = page.locator('#notion-parent')
    expect(parent).to_have_js_property('readOnly', True)
    locked_id = parent.input_value()
    page.reload()
    reveal(page, '#notion-parent')
    expect(parent).to_have_js_property('readOnly', True)
    expect(parent).to_have_value(locked_id)
    reveal(page, '#notion-lock').click()
    expect(parent).to_have_js_property('readOnly', False)
    parent.fill('11111111-1111-4111-8111-111111111111')
    reveal(page, '#notion-write').click()
    expect(page.locator('#notion-confirm')).to_be_visible()
    expect(page.locator('#preview-warning')).to_contain_text('will leave this browser')
    page.locator('#preview-close').click()
    allowed = False
    reveal(page, '#notion-write').click()
    expect(status).to_contain_text('cannot access this destination')
    expect(page.locator('#preview-dialog')).not_to_be_visible()
    assert 'POST' not in requests
    allowed = True
    reveal(page, '#notion-write').click()
    page.locator('#notion-confirm').click()
    expect(page.locator('#preview-dialog')).not_to_be_visible()
    expect(page.locator('#status')).to_contain_text('Notion created:')
    assert requests.count('POST') == 1
    reveal(page, '#notion-disconnect').click()
    expect(status).to_contain_text('disconnected')


def check(context, out):
    unexpected = []
    errors = []

    def intercept(route):
        request = route.request
        if request.url in FIXTURES and request.is_navigation_request():
            return route.fulfill(content_type='text/html', body=FIXTURES[request.url], headers={
                'Content-Security-Policy': "default-src 'none'; require-trusted-types-for 'script'"})
        unexpected.append((request.method, urlparse(request.url).hostname))
        route.abort()

    def close_socket(socket):
        unexpected.append(('socket', urlparse(socket.url).hostname))
        socket.close()

    context.route(re.compile(r'^https?://'), intercept)
    context.route_web_socket(re.compile(r'^wss?://'), close_socket)
    context.on('weberror', lambda event: errors.append(str(event.error)))
    context.set_default_timeout(10000)
    worker = next((w for w in context.service_workers if w.url.endswith('/background.js')), None)
    worker = worker or context.wait_for_event('serviceworker', timeout=15000)
    assert worker.url.startswith('chrome-extension://') and worker.url.endswith('/background.js')
    base = worker.url.removesuffix('background.js')
    page = check_account(context, base, out)
    assert page.evaluate('!navigator.onLine')
    check_connection_ui(context, worker, page)
    check_m365(page, context.new_page(), out)
    check_other_provider(page, out)
    check_notion(page)
    assert not errors, errors
    assert not unexpected, unexpected
    return context.new_cdp_session(page).send('Browser.getVersion')['product']


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--channel', choices=('chromium', 'msedge'),
                        default=os.environ.get('ISC4_BROWSER_CHANNEL', 'chromium'))
    channel = parser.parse_args().channel
    out = OUT_ROOT / ('isc4-msedge' if channel == 'msedge' else 'isc4')
    out.mkdir(parents=True, exist_ok=True)
    manifest = json.loads((EXT / 'manifest.json').read_text(encoding='utf-8'))
    assert 'identity' in manifest['permissions'], 'Rebuild the primary extension first.'
    with tempfile.TemporaryDirectory(prefix='isc4-extension-') as profile, sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            profile, channel=channel, headless=True, offline=True, accept_downloads=True,
            args=[f'--disable-extensions-except={EXT}', f'--load-extension={EXT}',
                  '--disable-background-networking', '--host-resolver-rules=MAP * ~NOTFOUND'],
            viewport={'width': 1440, 'height': 985},
        )
        try:
            version = check(context, out)
        finally:
            context.close()
    results = {
        'extension': manifest['version'], 'browser': {'channel': channel, 'version': version},
        'network': 'Offline synthetic fixtures. No live tenant sign-in or Notion writes.',
        'results': [
            'Popup to M365 with no provider tab, account setup and persisted public client ID',
            'Simulated Microsoft consent, profile verification, reload, connection check and disconnect',
            'Visible Copilot root capture, saved history search, Markdown and JSON backup',
            'ChatGPT visible capture, selection, Markdown, DOCX, PNG, JSON, ZIP, preview and PDF',
            'Desktop and side panel widths, theme changes, library combination and inert HTML import',
            'Capture diagnostics, changed snapshot identity and empty provider handling',
            'Notion connection, destination lock, preview, permission failure, confirmation and disconnect',
        ],
    }
    (out / 'results.json').write_text(json.dumps(results, indent=2), encoding='utf-8')
    print(f'PASS {channel} {version} offline MV3 integration. Evidence in {out}')


if __name__ == '__main__':
    main()
