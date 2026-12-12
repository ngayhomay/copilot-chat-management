# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
# How to run: uv run tests/extension_checks.py
"""Real unpacked MV3 smoke/exports with synthetic provider data and no account."""
from pathlib import Path
import base64
import json
import os
import tempfile
import time
import zipfile
from urllib.parse import parse_qs, urlparse
from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).resolve().parent.parent
BROWSER_CHANNEL = os.environ.get('ISC4_BROWSER_CHANNEL', 'chromium')
if BROWSER_CHANNEL not in ('chromium', 'msedge'):
    raise ValueError('ISC4_BROWSER_CHANNEL must be chromium or msedge')
OUT = ROOT / 'tests' / 'browser-evidence' / 'current' / ('isc4' if BROWSER_CHANNEL == 'chromium' else 'isc4-msedge')
OUT.mkdir(parents=True, exist_ok=True)
fixture = '''<!doctype html><title>DEMO ISC4 conversation</title><main>
<div data-message-author-role="user" data-message-id="u1"><p>Explain safe exports</p></div>
<div data-message-author-role="assistant" data-message-id="a1"><h2>Result</h2><p>Readable text with <strong>emphasis</strong>.</p><pre><code class="language-js">const answer = 42;</code></pre><table><thead><tr><th>Format</th><th>Local</th></tr></thead><tbody><tr><td>Markdown</td><td>Yes</td></tr></tbody></table><a data-citation href="https://example.org/reference">Reference</a></div></main>'''


def m365_root_routing_checks(context, workspace, extension_id, results) -> None:
    """Root conversations and management-only shells use distinct real MV3 actions."""
    print('START M365 root / popup routing', flush=True)
    source = context.new_page()
    calls = []
    source.route('https://substrate.office.com/**', lambda route: (calls.append(route.request.method), route.abort())[1])
    source.route('https://copilot.cloud.microsoft/**', lambda route: route.fulfill(content_type='text/html', body=fixture.replace('DEMO ISC4 conversation', 'DEMO Copilot root conversation')))
    for suffix in ('/', '/en-us/'):
        source.goto('https://copilot.cloud.microsoft' + suffix)
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · DEMO Copilot root conversation')
        workspace.locator('#capture-mode').select_option('visible')
        workspace.locator('#capture').click()
        expect(workspace.locator('#document-title')).to_have_text('DEMO Copilot root conversation')
        expect(workspace.locator('#message-count')).to_have_text('2/2 selected')
        expect(workspace.locator('#manage-m365')).to_be_visible()
    results.append('Copilot cloud root and locale-root capture rendered user/assistant messages through the real MV3 adapter')
    source.unroute('https://copilot.cloud.microsoft/**')
    source.route('https://copilot.cloud.microsoft/**', lambda route: route.fulfill(content_type='text/html', body='<title>DEMO Copilot empty root</title><main>Loading chat</main>'))
    source.goto('https://copilot.cloud.microsoft/')
    workspace.locator('#refresh-tabs').click()
    workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · DEMO Copilot empty root')
    saved = workspace.locator('#library-count').inner_text()
    workspace.locator('#capture').click()
    expect(workspace.locator('#status')).to_contain_text('No visible M365 conversation messages')
    expect(workspace.locator('#library-count')).to_have_text(saved)
    source.route('https://m365.cloud.microsoft/**', lambda route: route.fulfill(content_type='text/html', body='<title>DEMO M365 management shell</title><main>Microsoft 365 portal</main>'))
    source.goto('https://m365.cloud.microsoft/')
    workspace.locator('#refresh-tabs').click()
    workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · DEMO M365 management shell')
    expect(workspace.locator('#manage-m365')).to_be_visible()
    workspace.locator('#capture').click()
    expect(workspace.locator('#status')).to_contain_text('session/history shell')
    expect(workspace.locator('#library-count')).to_have_text(saved)
    workspace.locator('#manage-m365').click()
    expect(source.locator('#open-exporter')).to_be_visible(timeout=15000)
    if not source.locator('#browser-session-status').is_visible():
        source.locator('#open-exporter').click()
    assert not calls, 'Shell tools must not import credentials or send authentication requests'
    results.append('empty Copilot root preserves the library; M365 portal root offers session/history tools without pretending to capture a conversation')

    # A directly opened popup document is a real extension page but makes itself
    # the active tab. Override only that query to model the actual action popup's
    # source tab; its message handler, background RPC and injection remain real.
    tab = workspace.evaluate('''async()=>{const tabs=await chrome.tabs.query({url:'https://m365.cloud.microsoft/*'});return tabs.find(tab=>tab.title==='DEMO M365 management shell')}''')
    assert tab and tab['id']
    popup = context.new_page()
    popup.add_init_script('''(tab=>{const original=chrome.tabs.query.bind(chrome.tabs);
        chrome.tabs.query=async query=>query?.active&&query?.currentWindow?[tab]:original(query);
        window.close=()=>{window.__isc4PopupClosed=true};})(''' + json.dumps(tab) + ')')
    popup.goto(f'chrome-extension://{extension_id}/popup.html')
    expect(popup.locator('#manage-m365')).to_be_visible()
    popup.locator('#capture').click()
    expect(popup.locator('#status')).to_contain_text('session/history shell')
    popup.locator('#manage-m365').click()
    popup.wait_for_function('window.__isc4PopupClosed===true')
    expect(source.locator('#open-exporter')).to_be_visible()
    assert not calls
    popup.close(); source.close()
    results.append('popup M365 session/history action targets the intended active M365 shell through real background RPC (active-tab query fixture)')


def m365_strict_csp_checks(context, workspace, results) -> None:
    print('START M365 strict CSP', flush=True)
    page = context.new_page()
    errors, requests = [], []
    page.on('pageerror', lambda error: errors.append(str(error)))
    page.add_init_script('''window.__isc4CspViolations=[];addEventListener('securitypolicyviolation',event=>{
        window.__isc4CspViolations.push({directive:event.effectiveDirective,blocked:event.blockedURI})});''')
    identity = json.dumps({'objectId': '11111111-1111-4111-8111-111111111111', 'tenantId': '22222222-2222-4222-8222-222222222222'})
    csp = "default-src 'none'; script-src 'self'; style-src 'none'; connect-src 'none'; require-trusted-types-for 'script'; trusted-types app-policy"
    page.route('https://copilot.cloud.microsoft/**', lambda route: route.fulfill(content_type='text/html',
        body='<title>DEMO M365 strict CSP</title><main>Copilot shell</main><script type="application/json" id="identity">' + identity + '</script>',
        headers={'Content-Security-Policy': csp}))
    page.route('https://substrate.office.com/**', lambda route: (requests.append(route.request.method), route.abort())[1])
    response = page.goto('https://copilot.cloud.microsoft/')
    assert response.headers['content-security-policy'] == csp
    workspace.locator('#refresh-tabs').click()
    workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · DEMO M365 strict CSP')
    workspace.locator('#manage-m365').click()
    opener = page.locator('#open-exporter')
    expect(opener).to_be_visible(timeout=15000)
    assert opener.evaluate('element=>getComputedStyle(element).position') == 'fixed'
    if not page.locator('#browser-session-status').is_visible(): opener.click()
    expect(page.locator('[role="dialog"][aria-label="ISC4 M365 history tools"]')).to_be_visible()
    assert page.locator('.backdrop').first.evaluate('element=>getComputedStyle(element).position') == 'fixed'
    for selector in ('#check-auth', '#refresh-browser-session', '#import-browser-session'):
        expect(page.locator(selector)).to_be_visible()
    page.locator('#refresh-browser-session').click()
    expect(page.locator('#browser-session-status')).to_have_attribute('data-state', 'waiting')
    assert not requests, 'CSP status checks must not trigger a connection or import'
    assert not [violation for violation in page.evaluate('window.__isc4CspViolations') if violation['directive'].startswith('style')]
    assert not errors, errors
    page.screenshot(path=str(OUT / 'm365-strict-csp.png'))
    page.close()
    results.append('strict style-src none and Trusted Types keep fixed M365 opener/panel and usable controls; connect-src none stays intact and readiness makes no requests')


def m365_http_cache_checks(context, workspace, results) -> None:
    """Observe successful host traffic/cache; readiness never enters request auth."""
    oid, tid = '11111111-1111-4111-8111-111111111111', '22222222-2222-4222-8222-222222222222'
    other = '33333333-3333-4333-8333-333333333333'
    encode = lambda value: base64.urlsafe_b64encode(json.dumps(value).encode()).decode().rstrip('=')
    base = {'oid': oid, 'tid': tid, 'aud': 'https://substrate.office.com/sydney', 'exp': int(time.time()) + 3600}
    cases = [('fetch-jwt', 'fetch', {}, 'ready'), ('xhr-jwt', 'xhr', {}, 'ready'),
             ('msal-jwt', 'cache', {}, 'ready'), ('wrong-resource', 'fetch', {'aud': 'https://graph.microsoft.com'}, 'waiting'),
             ('wrong-account', 'fetch', {'oid': other}, 'account-mismatch'), ('failed-http', 'fetch', {}, 'waiting')]
    for case, channel, changes, expected_state in cases:
        print('START M365 existing session ' + case, flush=True)
        token = encode({'alg': 'RS256', 'typ': 'JWT'}) + '.' + encode({**base, **changes, 'jti': case}) + '.TESTSIGNATURE'
        page = context.new_page()
        errors, observed, history = [], [], []
        page.on('dialog', lambda dialog: dialog.dismiss())
        page.on('pageerror', lambda error: errors.append(str(error)))
        title = 'DEMO M365 existing session ' + case
        identity = '<script id="identity" type="application/json">' + json.dumps({'objectId': oid, 'tenantId': tid}) + '</script>'
        page.route('https://copilot.cloud.microsoft/**', lambda route: route.fulfill(content_type='text/html',
            body='<title>' + title + '</title><main>Copilot session shell</main>' + identity))
        def resource(route):
            request = route.request
            headers = {'Access-Control-Allow-Origin': 'https://copilot.cloud.microsoft',
                       'Access-Control-Allow-Methods': 'GET, OPTIONS',
                       'Access-Control-Allow-Headers': request.headers.get('access-control-request-headers', '*')}
            if request.method == 'OPTIONS': return route.fulfill(status=204, headers=headers)
            operation = urlparse(request.url).path.rsplit('/', 1)[-1]
            assert request.method == 'GET'
            assert request.headers.get('authorization') == 'Bearer ' + token
            if operation == 'FixtureSession':
                observed.append(operation)
                return route.fulfill(status=401 if case == 'failed-http' else 200, content_type='application/json', body='{}', headers=headers)
            assert operation == 'GetChats', operation
            history.append(operation)
            return route.fulfill(content_type='application/json', body='{"chats":[],"hasMore":false}', headers=headers)
        page.route('https://substrate.office.com/m365Copilot/**', resource)
        page.goto('https://copilot.cloud.microsoft/')
        page.wait_for_function("typeof __ISC4_M365_SESSION__==='function'")
        page.evaluate('()=>{localStorage.clear();sessionStorage.clear()}')
        # Each new document scans existing cache at document_start. Reload after
        # clearing a previous fixture so its memory capture cannot contaminate
        # the next wrong-resource/account/failed-response assertion.
        page.reload()
        page.wait_for_function("typeof __ISC4_M365_SESSION__==='function'")
        if channel == 'cache':
            # Native bounded cache discovery accepts an access-token-shaped
            # record; omit credentialType to avoid the older independent core
            # MSAL path and prove explicit native import is still necessary.
            page.evaluate('token=>localStorage.setItem("msal.fixture-native",JSON.stringify({access_token:token}))', token)
        elif channel == 'xhr':
            page.evaluate('''token=>new Promise((resolve,reject)=>{const xhr=new XMLHttpRequest();
                xhr.open('GET','https://substrate.office.com/m365Copilot/FixtureSession');
                xhr.setRequestHeader('Authorization','Bearer '+token);xhr.timeout=10000;
                xhr.onload=()=>resolve(xhr.status);xhr.onerror=()=>reject(Error('Synthetic XHR failed'));
                xhr.ontimeout=()=>reject(Error('Synthetic XHR timed out'));xhr.send();})''', token)
        else:
            page.evaluate('''async token=>{const response=await fetch('https://substrate.office.com/m365Copilot/FixtureSession',
                {headers:{Authorization:'Bearer '+token},signal:AbortSignal.timeout(10000)});return response.status;}''', token)
        expected_native = 'ready' if case == 'wrong-account' or expected_state == 'ready' else 'waiting'
        page.wait_for_function("state=>window.__ISC4_M365_SESSION_STATUS__().state===state", arg=expected_native)
        assert len(observed) == (0 if channel == 'cache' else 1)
        snapshot = page.evaluate('JSON.stringify({local:{...localStorage},session:{...sessionStorage}})')
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · ' + title)
        workspace.locator('#manage-m365').click()
        expect(page.locator('#open-exporter')).to_be_visible(timeout=15000)
        if not page.locator('#browser-session-status').is_visible(): page.locator('#open-exporter').click()
        state = page.locator('#browser-session-status')
        expect(state).to_have_attribute('data-state', expected_state)
        page.locator('#refresh-browser-session').click()
        expect(state).to_have_attribute('data-state', expected_state)
        assert not history, 'HTTP/cache readiness must not import or send auth checks'
        if expected_state == 'ready':
            page.locator('#check-auth').click()
            expect(page.locator('#status')).to_contain_text('Sign-in check failed')
            assert not history, 'Native readiness must not silently populate request authentication'
            page.locator('#import-browser-session').click()
            expect(page.locator('#status')).to_contain_text('GetChats returned HTTP 200 and an empty list', timeout=15000)
            assert history == ['GetChats']
        else:
            if page.locator('#import-browser-session').is_enabled():
                page.locator('#import-browser-session').click()
            assert not history, 'Wrong-resource/account/failed host response cannot authorize history'
        page.locator('#diagnostics').click()
        diagnostic = page.locator('#preview-content').inner_text()
        stored = workspace.evaluate('''async()=>JSON.stringify({local:await chrome.storage.local.get(null),session:await chrome.storage.session.get(null)})''')
        assert token not in diagnostic and token not in state.inner_text() and token not in stored
        assert oid not in state.inner_text() and tid not in state.inner_text()
        assert page.evaluate('JSON.stringify({local:{...localStorage},session:{...sessionStorage}})') == snapshot
        assert not errors, errors
        page.close()
        results.append('M365 ' + case + ': bounded existing HTTP/cache discovery -> ' + expected_state + '; local status never imports or requests; explicit import only when valid')


def m365_browser_session_checks(context, workspace, results, sockets) -> None:
    """Exercise the shipped document_start observer and selected-frame history UI."""
    oid = '11111111-1111-4111-8111-111111111111'
    tid = '22222222-2222-4222-8222-222222222222'
    conversation_id = '00000000-0000-4000-8000-000000000001'
    encode = lambda value: base64.urlsafe_b64encode((value if isinstance(value, str) else json.dumps(value)).encode()).decode().rstrip('=')
    claims = {'oid': oid, 'tid': tid, 'aud': 'https://substrate.office.com/sydney', 'exp': int(time.time()) + 3600}
    jwt = encode({'typ': 'JWT', 'alg': 'RS256'}) + '.' + encode(claims) + '.TESTSIGNATURE'
    jwe = '.'.join([encode({'alg': 'dir', 'enc': 'A256GCM'}), '', encode('0123456789ab'),
                    encode('encrypted-synthetic-personal-session-token'), encode('0123456789abcdef')])
    for case, token, in_frame, companion in [('jwt', jwt, False, False), ('jwe', jwe, False, False),
                                            ('iframe-jwe', jwe, True, False), ('cross-origin-jwe', jwe, True, False),
                                            ('companion', jwt, False, True), ('waiting', jwt, False, False),
                                            ('expired', jwe, False, False), ('recovery', jwt, False, False)]:
        print('START M365 browser session ' + case, flush=True)
        page = context.new_page()
        errors, requests = [], []
        page.on('pageerror', lambda error: errors.append(str(error)))
        title = 'DEMO M365 browser session ' + case
        origin = 'https://copilot.cloud.microsoft' if case == 'cross-origin-jwe' else 'https://m365.cloud.microsoft'
        frame_url = origin + '/chat/isc4-session-frame'
        identity = '<script id="identity" type="application/json">' + json.dumps({'objectId': oid, 'tenantId': tid}) + '</script>'
        top = '<!doctype html><title>' + title + '</title><main>M365 synthetic fixture</main>' + identity
        if in_frame:
            top += '<iframe title="Copilot chat frame" src="' + frame_url + '" style="width:100%;height:900px;border:0"></iframe>'
        def m365_document(route):
            return route.fulfill(content_type='text/html', body=('<!doctype html><title>DEMO Copilot frame</title>' + identity)
                if urlparse(route.request.url).path == '/chat/isc4-session-frame' else top)
        page.route('https://m365.cloud.microsoft/**', m365_document)
        page.route('https://copilot.cloud.microsoft/**', m365_document)
        fresh_token = encode({'typ': 'JWT', 'alg': 'RS256'}) + '.' + encode({**claims, 'jti': 'FRESH_RECOVERY_SESSION'}) + '.TESTSIGNATURE'
        accepted_token = token

        def history_api(route):
            request = route.request
            headers = {'Access-Control-Allow-Origin': origin,
                       'Access-Control-Allow-Methods': 'GET, OPTIONS',
                       'Access-Control-Allow-Headers': request.headers.get('access-control-request-headers', '*')}
            if request.method == 'OPTIONS':
                return route.fulfill(status=204, headers=headers)
            operation = urlparse(request.url).path.rsplit('/', 1)[-1]
            assert request.method == 'GET', 'Browser session import must never delete or post chat content'
            assert operation in ('GetChats', 'GetConversation'), operation
            supplied = request.headers.get('authorization')
            assert supplied in ('Bearer ' + token, 'Bearer ' + fresh_token)
            requests.append({'operation': operation, 'method': request.method, 'credential': case})
            if case == 'recovery' and supplied == 'Bearer ' + token:
                return route.fulfill(status=401, content_type='application/json', body='{}', headers=headers)
            assert supplied == 'Bearer ' + accepted_token
            if operation == 'GetChats':
                body = {'chats': [{'conversationId': conversation_id, 'chatName': 'DEMO private chat'}], 'hasMore': False}
            else:
                params = json.loads(parse_qs(urlparse(request.url).query)['request'][0])
                assert params['conversationId'] == conversation_id
                body = {'conversationId': conversation_id, 'chatName': 'DEMO private chat',
                        'messages': [{'messageId': 'm1', 'author': 'user', 'text': 'M365_PRIVATE_MESSAGE_SENTINEL'}]}
            return route.fulfill(content_type='application/json', body=json.dumps(body), headers=headers)
        page.route('https://substrate.office.com/m365Copilot/**', history_api)
        page.goto('https://m365.cloud.microsoft/chat/isc4-session-' + case)
        ui = page.frame(url=frame_url) if in_frame else page
        assert ui is not None
        ui.wait_for_function("typeof window.__ISC4_M365_SESSION__ === 'function'")
        page.evaluate('()=>{localStorage.clear();sessionStorage.clear()}')
        if in_frame:
            ui.evaluate('()=>{localStorage.clear();sessionStorage.clear()}')
        assert ui.evaluate('()=>window.__ISC4_M365_SESSION__()===null')
        if companion:
            # Compatibility reads the existing page-origin profile without rewriting it.
            profile = {'accessToken': token, 'tokenSource': 'websocket-url', 'endpointConfirmed': True,
                       'endpoint': 'wss://substrate.office.com/m365Copilot/Chathub/' + oid + '@' + tid,
                       'origin': 'https://m365.cloud.microsoft', 'claims': claims,
                       'capturedAt': time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime()),
                       'invocationTemplate': {'prompt': 'M365_PRIVATE_TEMPLATE_SENTINEL'}}
            ui.evaluate('(profile)=>localStorage.setItem("m365copilot.capture.v1",JSON.stringify(profile))', profile)
        def open_session(credential):
            socket_url = 'wss://substrate.office.com/m365Copilot/ChathubV2/' + oid + '%40' + tid + '?access_token=' + credential
            assert ui.evaluate('''url=>new Promise((resolve,reject)=>{
                const socket=window.__isc4FixtureSocket=new WebSocket(url);
                const timeout=setTimeout(()=>reject(Error('Synthetic socket timed out')),10000);
                socket.addEventListener('open',()=>{clearTimeout(timeout);resolve(window.__ISC4_M365_SESSION__()!==null)},{once:true});
                socket.addEventListener('error',()=>{clearTimeout(timeout);reject(Error('Synthetic socket did not open'))},{once:true});
            })''', socket_url)
        if not companion and case != 'waiting':
            open_session(token)
            assert page.evaluate('localStorage.getItem("m365copilot.capture.v1")') is None
            assert ui.evaluate('localStorage.getItem("m365copilot.capture.v1")') is None
        snapshot = 'JSON.stringify({local:{...localStorage},session:{...sessionStorage}})'
        before = {'top': page.evaluate(snapshot), 'frame': ui.evaluate(snapshot)}
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#source-tab').select_option(label='Microsoft 365 Copilot · ' + title)
        workspace.locator('#manage-m365').click()
        expect(ui.locator('#open-exporter')).to_be_visible(timeout=15000)
        if not ui.locator('#import-browser-session').is_visible():
            ui.locator('#open-exporter').click()
        session_status = ui.locator('#browser-session-status')
        expect(session_status).to_have_attribute('data-state', 'waiting' if case == 'waiting' else 'ready')
        assert not requests, 'Opening session-ready tools must not import or validate authentication automatically'
        assert 'Sign-in check passed' not in session_status.inner_text()
        ui.locator('#refresh-browser-session').click()
        expect(session_status).to_have_attribute('data-state', 'waiting' if case == 'waiting' else 'ready')
        assert not requests, 'Refreshing readiness must be local, without authentication requests'
        if case in ('jwt', 'companion'):
            ui.locator('#check-auth').click()
            expect(ui.locator('#status')).to_contain_text('Sign-in check failed')
            assert not requests, 'A status refresh must not import credentials into the request layer'
            expect(session_status).to_have_attribute('data-state', 'ready')

        if case == 'waiting':
            assert 'chat' in session_status.inner_text().lower(), 'Waiting state should explain how to capture a Copilot session'
            expected_operations = []
        elif case == 'expired':
            page.evaluate('window.__isc4AdvanceFixtureTime(300001)')
            ui.locator('#refresh-browser-session').click()
            expect(session_status).to_have_attribute('data-state', 'expired')
            assert not requests, 'Expired capture status must not send a request or import credentials'
            assert 'chat' in session_status.inner_text().lower(), 'Expired capture should tell the user to open a fresh chat'
            expected_operations = []
        elif case == 'recovery':
            ui.locator('#import-browser-session').click()
            expect(ui.locator('#status')).to_contain_text('Sign-in check failed', timeout=15000)
            expect(session_status).to_have_attribute('data-state', 'rejected')
            assert [request['operation'] for request in requests] == ['GetChats']
            assert 'Use browser session token' in ui.locator('#status').inner_text()
            ui.locator('#refresh-browser-session').click()
            expect(session_status).to_have_attribute('data-state', 'rejected')
            if ui.locator('#import-browser-session').is_enabled():
                ui.locator('#import-browser-session').click()
            assert len(requests) == 1, 'The quarantined token must not be retried'
            accepted_token = fresh_token
            open_session(fresh_token)
            ui.locator('#refresh-browser-session').click()
            expect(session_status).to_have_attribute('data-state', 'ready')
            assert len(requests) == 1, 'Fresh capture and readiness refresh must still require explicit import'
            ui.locator('#check-auth').click()
            expect(ui.locator('#status')).to_contain_text('Sign-in check failed')
            assert len(requests) == 1, 'Readiness refresh must not silently replace the rejected credential'
            ui.locator('#import-browser-session').click()
            expect(ui.locator('#status')).to_contain_text('Sign-in check passed', timeout=15000)
            expected_operations = ['GetChats', 'GetChats', 'GetConversation']
        else:
            ui.locator('#import-browser-session').click()
            expect(ui.locator('#status')).to_contain_text('Sign-in check passed', timeout=15000)
            expected_operations = ['GetChats', 'GetConversation']
        assert [request['operation'] for request in requests] == expected_operations, requests
        assert all(request['method'] == 'GET' for request in requests)
        ui.locator('#diagnostics').click()
        diagnostic_text = ui.locator('#preview-content').inner_text()
        safe_status_text = session_status.inner_text()
        with page.expect_download() as received:
            ui.locator('#download-logs').click()
        log_path = OUT / ('m365-session-' + case + '.fetch-log.json')
        received.value.save_as(log_path)
        log_text = log_path.read_text(encoding='utf-8')
        imported = [entry for entry in json.loads(log_text)['entries'] if entry.get('event') == 'browser-session-imported']
        assert len(imported) == (0 if case in ('waiting', 'expired') else 2 if case == 'recovery' else 1)
        assert all(entry['source'] == ('browser-session-companion' if companion else 'browser-session-native') for entry in imported)
        for secret in (token, fresh_token, 'M365_PRIVATE_MESSAGE_SENTINEL', 'M365_PRIVATE_TEMPLATE_SENTINEL'):
            assert secret not in log_text and secret not in diagnostic_text and secret not in safe_status_text
        for identifier in (oid, tid):
            assert identifier not in diagnostic_text and identifier not in safe_status_text
        assert {'top': page.evaluate(snapshot), 'frame': ui.evaluate(snapshot)} == before
        stored = workspace.evaluate('''async()=>JSON.stringify({local:await chrome.storage.local.get(null),session:await chrome.storage.session.get(null)})''')
        assert token not in stored and fresh_token not in stored and 'M365_PRIVATE_TEMPLATE_SENTINEL' not in stored
        if not companion:
            assert token not in json.dumps(before)
        assert not errors, errors
        results.append('M365 ' + case + ': local readiness/refresh -> explicit import or recovery; GET-only and no token in diagnostics/storage/logs')
        page.close()
    assert len(sockets) == 7


def main() -> None:
    results = []
    with tempfile.TemporaryDirectory(prefix='isc4-extension-') as profile, sync_playwright() as p:
        context = p.chromium.launch_persistent_context(profile, channel=BROWSER_CHANNEL, headless=True,
            args=[f'--disable-extensions-except={ROOT / "dist/isc4-extension"}', f'--load-extension={ROOT / "dist/isc4-extension"}'],
            viewport={'width': 1440, 'height': 1100}, accept_downloads=True)
        # Keep local extension bundles loadable; all network destinations must
        # have a more specific synthetic page/context handler below.
        context.route('**/*', lambda route: route.continue_()
                      if urlparse(route.request.url).scheme == 'chrome-extension' else route.abort())
        sockets = []
        def mock_socket(socket):
            sockets.append(urlparse(socket.url).path)
            socket.on_message(lambda _message: None)
        # Install the synthetic transport before any fixture documents. Adding
        # the init binding after many MAIN-world/CSP documents can stall newer
        # Edge; this ordering also keeps the observer wrapped around transport.
        context.route_web_socket('wss://substrate.office.com/m365Copilot/**', mock_socket)
        # Install a controllable Date.now before every fixture document. The
        # observer retains this function at document_start; changing its closed
        # offset exercises the shipped five-minute deadline without real waits.
        # Page.clock.install can stall Edge158 after extension MAIN-world pages.
        context.add_init_script("""(()=>{const realNow=Date.now;let offset=0;
            Date.now=()=>realNow()+offset;
            window.__isc4AdvanceFixtureTime=value=>{offset+=value;};})();""")
        worker = context.service_workers[0] if context.service_workers else context.wait_for_event('serviceworker', timeout=15000)
        assert worker.url.startswith('chrome-extension://') and worker.url.endswith('/background.js'), worker.url
        extension_id = worker.url.split('/')[2]
        browser_metadata = context.new_cdp_session(context.pages[0] if context.pages else context.new_page()).send('Browser.getVersion')
        browser_version = browser_metadata['product']
        page_errors = []
        source = context.new_page()
        source.route('https://chatgpt.com/**', lambda route: route.fulfill(content_type='text/html', body=fixture, headers={
            'Content-Security-Policy': "default-src 'self'; script-src 'self'; require-trusted-types-for 'script'; trusted-types app-policy"}))
        source.goto('https://chatgpt.com/c/isc4-demo')
        workspace = context.new_page()
        workspace.on('pageerror', lambda error: page_errors.append(str(error)))
        workspace.goto(f'chrome-extension://{extension_id}/workspace.html')
        expect(workspace.locator('h1')).to_have_text('Chat Exporter')
        workspace.locator('#source-tab').select_option(label='ChatGPT · DEMO ISC4 conversation')
        workspace.locator('#capture-mode').select_option('visible')
        workspace.locator('#capture').click()
        expect(workspace.locator('#document-title')).to_have_text('DEMO ISC4 conversation', timeout=15000)
        expect(workspace.locator('#message-count')).to_have_text('2/2 selected')
        expect(workspace.locator('.readable-content table')).to_be_visible()
        expect(workspace.locator('.readable-content code')).to_contain_text('answer')
        results.append('real MV3 capture -> trusted background -> library -> workspace')
        workspace.locator('#messages input[type=checkbox]').first.uncheck()
        expect(workspace.locator('#message-count')).to_have_text('1/2 selected')
        with workspace.expect_download() as received:
            workspace.locator('#export').click()
        markdown = OUT / 'selected.md'
        received.value.save_as(markdown)
        content = markdown.read_text(encoding='utf-8')
        assert 'const answer = 42;' in content and 'Explain safe exports' not in content
        assert '<pre style=' not in content and content.count('\n# ') == 0
        results.append('message selection -> semantic Markdown download')
        for format_name, suffix in [('docx', 'docx'), ('png', 'png'), ('json', 'json'), ('assets', 'zip')]:
            workspace.locator('#format').select_option(format_name)
            with workspace.expect_download(timeout=20000) as received:
                workspace.locator('#export').click()
            path = OUT / f'export.{suffix}'
            received.value.save_as(path)
            if suffix == 'png': assert path.read_bytes().startswith(b'\x89PNG\r\n\x1a\n')
            if suffix == 'json': assert json.loads(path.read_text())['format'] == 'isc4-chat-document'
            if suffix == 'docx':
                with zipfile.ZipFile(path) as archive:
                    assert 'word/document.xml' in archive.namelist()
                    assert b'answer' in archive.read('word/document.xml')
            if suffix == 'zip':
                with zipfile.ZipFile(path) as archive:
                    assert 'conversation.md' in archive.namelist() and 'manifest.json' in archive.namelist()
            results.append(f'{format_name} valid download artifact')
        workspace.locator('#preview').click()
        expect(workspace.locator('#preview-dialog')).to_be_visible()
        preview = workspace.frame_locator('#preview-frame')
        expect(preview.locator('h1')).to_have_text('DEMO ISC4 conversation')
        html = workspace.locator('#preview-frame').get_attribute('srcdoc')
        pdf_page = context.new_page()
        pdf_page.set_content(html)
        pdf_page.pdf(path=str(OUT / 'document.pdf'), print_background=True, prefer_css_page_size=True)
        assert (OUT / 'document.pdf').read_bytes().startswith(b'%PDF-')
        pdf_page.close();workspace.locator('#preview-close').click()
        results.append('safe preview -> actual Chromium PDF bytes')
        for width in (390, 1440):
            for theme in ('light', 'dark'):
                workspace.set_viewport_size({'width': width, 'height': 1100})
                workspace.locator('#theme').select_option(theme)
                workspace.screenshot(path=str(OUT / f'workspace-{width}-{theme}.png'), full_page=True)
                assert not workspace.evaluate('document.documentElement.scrollWidth > innerWidth')
        results.append('desktop/mobile light/dark captures without page overflow')
        workspace.reload()
        expect(workspace.locator('#document-title')).to_have_text('DEMO ISC4 conversation')
        results.append('library persists across workspace reload')
        workspace.locator('.documents input[type=checkbox]').check()
        workspace.locator('#combine').click()
        expect(workspace.locator('#provider-label')).to_have_text('collection')
        expect(workspace.locator('#library-count')).to_have_text('2')
        results.append('ordered local collection merge retains source document')
        workspace.locator('details.notion > summary').click()
        workspace.locator('#notion-write').click()
        expect(workspace.locator('#notion-connection-status')).to_contain_text('Connect an API token')
        expect(workspace.locator('#preview-dialog')).not_to_be_visible()
        notion_requests=[]
        notion_access={'status':200}
        def notion_api(route):
            request=route.request
            notion_requests.append({'method':request.method,'path':request.url.split('/v1/')[-1]})
            if request.url.endswith('/users/me'):
                return route.fulfill(content_type='application/json',body=json.dumps({'object':'user','type':'bot','id':'11111111-1111-4111-8111-111111111111','name':'TEST connection','bot':{'workspace_name':'TEST workspace'}}))
            if notion_access['status']!=200:
                return route.fulfill(status=notion_access['status'],content_type='application/json',body='{"code":"object_not_found"}')
            return route.fulfill(content_type='application/json',body=json.dumps({'object':'page','id':'22222222-2222-4222-8222-222222222222' if request.method=='POST' else request.url.split('/')[-1]}))
        context.route('https://api.notion.com/**',notion_api)
        workspace.evaluate('chrome.permissions.request=async()=>true')
        workspace.locator('#notion-token').fill('TEST_ONLY_NOTION_TOKEN')
        workspace.locator('#notion-connect').click()
        expect(workspace.locator('#notion-connection-status')).to_contain_text('Destination is accessible')
        workspace.locator('#notion-lock').click()
        expect(workspace.locator('#notion-parent')).to_have_attribute('readonly','')
        expect(workspace.locator('#notion-parent')).to_have_value('b566a857-6359-40cd-946c-cd058f6da033')
        workspace.reload()
        workspace.locator('details.notion').evaluate('(element)=>element.open=true')
        expect(workspace.locator('#notion-parent')).to_have_attribute('readonly','')
        expect(workspace.locator('#notion-connection-status')).to_contain_text('Destination is accessible')
        workspace.locator('#notion-lock').click()
        workspace.locator('#notion-parent').fill('11111111-1111-4111-8111-111111111111')
        workspace.locator('#notion-write').click()
        expect(workspace.locator('#notion-confirm')).to_be_visible()
        expect(workspace.locator('#preview-warning')).to_contain_text('will leave this browser')
        workspace.locator('#preview-close').click()
        results.append('Notion send requires destination/content preview; no real write made')
        results.append('Notion validates token before preview and retains destination lock across workspace reload')
        notion_access['status']=404
        workspace.evaluate('chrome.permissions.request=async()=>true')
        workspace.locator('#notion-token').fill('TEST_ONLY_NOTION_TOKEN')
        workspace.locator('#notion-connect').click()
        expect(workspace.locator('#notion-connection-status')).to_contain_text('cannot access this destination')
        workspace.locator('#notion-write').click()
        expect(workspace.locator('#notion-write')).to_be_enabled()
        expect(workspace.locator('#preview-dialog')).not_to_be_visible()
        assert not any(request['method']=='POST' for request in notion_requests)
        notion_access['status']=200
        workspace.locator('#notion-write').click()
        workspace.locator('#notion-confirm').click()
        expect(workspace.locator('#preview-dialog')).not_to_be_visible()
        expect(workspace.locator('#status')).to_contain_text('Notion created:')
        assert len([request for request in notion_requests if request['method']=='POST'])==1
        results.append('valid token with inaccessible page reports access error before preview; explicit confirmed send creates once when access is restored (network fixture)')
        workspace.locator('#import-files').set_input_files({'name':'Notion-export.html','mimeType':'text/html','buffer':b'<html><head><title>Imported Notion</title></head><body><h1>Notes</h1><p>safe content</p><script>window.injectionExecuted=true</script><pre>code\n  indent</pre></body></html>'})
        expect(workspace.locator('#document-title')).to_have_text('Imported Notion')
        expect(workspace.locator('.readable-content')).to_contain_text('safe content')
        assert not workspace.evaluate('window.injectionExecuted===true')
        results.append('Notion/local HTML file imports inert readable content without script execution')
        api_id='11111111-2222-4333-8444-555555555555'
        payload={'conversation_id':api_id,'title':'DEMO passive API','current_node':'a','mapping':{
            'u':{'parent':None,'children':['a'],'message':{'id':'u','author':{'role':'user'},'content':{'parts':['API question']}}},
            'a':{'parent':'u','children':[],'message':{'id':'a','author':{'role':'assistant'},'content':{'parts':['API answer']}}}}}
        source.unroute('https://chatgpt.com/**')
        source.route('https://chatgpt.com/**',lambda route: route.fulfill(content_type='application/json',body=json.dumps(payload)) if '/backend-api/' in route.request.url else route.fulfill(content_type='text/html',body=fixture))
        source.goto('https://chatgpt.com/c/'+api_id)
        source.evaluate('''async id=>{const observed=new Promise((resolve,reject)=>{
            window.addEventListener('isc4:api-snapshot',resolve,{once:true});
            AbortSignal.timeout(5000).addEventListener('abort',()=>reject(Error('API observation did not complete')),{once:true});
        });await fetch('/backend-api/conversation/'+id);await observed;}''',api_id)
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#source-tab').select_option(label='ChatGPT · DEMO ISC4 conversation')
        workspace.locator('#capture-mode').select_option('visible')
        workspace.locator('#capture').click()
        expect(workspace.locator('#source-meta')).to_contain_text('visible-only')
        expect(workspace.locator('.readable-content').last).to_contain_text('answer = 42')
        results.append('explicit visible capture ignores cached API messages outside the rendered snapshot')
        source.unroute('https://chatgpt.com/**')
        source.route('https://claude.ai/**', lambda route: route.fulfill(content_type='application/json',body=json.dumps({
            'uuid':api_id,'name':'DEMO passive API','chat_messages':[{'uuid':'api-a','sender':'assistant','content':[{'type':'text','text':'API answer'}]}]}))
            if '/api/organizations/' in route.request.url else route.fulfill(content_type='text/html',body='<title>DEMO passive API</title><main>Conversation shell</main>'))
        source.goto('https://claude.ai/chat/'+api_id)
        source.evaluate('''async id=>{const observed=new Promise((resolve,reject)=>{
            window.addEventListener('isc4:api-snapshot',resolve,{once:true});
            AbortSignal.timeout(5000).addEventListener('abort',()=>reject(Error('API observation did not complete')),{once:true});
        });await fetch('/api/organizations/test/chat_conversations/'+id);await observed;}''',api_id)
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#source-tab').select_option(label='Claude · DEMO passive API')
        workspace.locator('#capture-mode').select_option('auto')
        workspace.locator('#capture').click()
        expect(workspace.locator('#source-meta')).to_contain_text('api-response')
        expect(workspace.locator('.readable-content').last).to_contain_text('API answer')
        results.append('passively observed same-conversation API snapshot is normalized without token capture')
        source.unroute('https://chatgpt.com/**')
        source.route('https://chatgpt.com/**',lambda route:route.fulfill(content_type='application/json',body=json.dumps({'accessToken':'TEST_CHATGPT_TOKEN'}))
            if '/api/auth/session' in route.request.url else route.fulfill(content_type='application/json',body=json.dumps(payload))
            if '/backend-api/' in route.request.url else route.fulfill(content_type='text/html',body='<main>Conversation shell</main><iframe src="about:blank"></iframe>'))
        source.goto('https://chatgpt.com/c/'+api_id)
        workspace.locator('#refresh-tabs').click()
        workspace.locator('#capture-mode').select_option('auto')
        workspace.locator('#capture').click()
        expect(workspace.locator('#source-meta')).to_contain_text('active branch')
        expect(workspace.locator('.readable-content').last).to_contain_text('API answer')
        expect(workspace.locator('#message-count')).to_have_text('2/2 selected')
        results.append('full ChatGPT load works from shell with zero DOM message selectors using session-backed current-conversation API')
        saved_count=workspace.locator('#library-count').inner_text()
        source.unroute('https://chatgpt.com/**')
        source.route('https://chatgpt.com/**',lambda route:route.fulfill(status=401,content_type='application/json',body='{}')
            if '/api/auth/session' in route.request.url else route.fulfill(content_type='text/html',body=fixture))
        source.goto('https://chatgpt.com/c/'+api_id)
        workspace.locator('#capture').click()
        expect(workspace.locator('#status')).to_contain_text('session check returned HTTP 401')
        expect(workspace.locator('#library-count')).to_have_text(saved_count)
        results.append('automatic full capture never falls back silently to a partial DOM snapshot on sign-in failure')
        source.unroute('https://chatgpt.com/**')
        source.route('https://chatgpt.com/**',lambda route:route.fulfill(content_type='text/html',body=fixture))
        source.goto('https://chatgpt.com/c/'+api_id)
        workspace.locator('#capture-mode').select_option('visible')
        source.evaluate('''()=>{document.querySelector('[data-message-id="a1"]').textContent='UPDATED CAPTURE';history.pushState({},'', '/c/recapture-fixture')}''')
        workspace.locator('#capture').click()
        expect(workspace.locator('.readable-content').last).to_contain_text('UPDATED CAPTURE')
        first_id=workspace.evaluate('decodeURIComponent(location.hash.slice(1))')
        source.evaluate('''()=>document.querySelector('[data-message-id="a1"]').textContent='LATEST CAPTURE' ''')
        workspace.locator('#capture').click()
        expect(workspace.locator('.readable-content').last).to_contain_text('LATEST CAPTURE')
        assert workspace.evaluate('decodeURIComponent(location.hash.slice(1))') != first_id
        results.append('changed recapture opens actual new snapshot identity while retaining the original')
        workspace.evaluate('''()=>{const original=chrome.runtime.sendMessage.bind(chrome.runtime);window.__notionAttempts=0;
            chrome.runtime.sendMessage=message=>{if(message.type==='isc4.notion.create'){window.__notionAttempts++;return Promise.resolve({ok:false,error:'Synthetic lost response',code:'network_error',outcome:'unknown'})}return original(message)}}''')
        workspace.locator('details.notion').evaluate('(element)=>element.open=true')
        workspace.locator('#notion-parent').fill('11111111-1111-4111-8111-111111111111')
        workspace.locator('#notion-write').click();workspace.locator('#notion-confirm').click()
        expect(workspace.locator('#preview-warning')).to_contain_text('may already have been created')
        expect(workspace.locator('#status')).to_contain_text('Inspect Notion')
        assert workspace.evaluate('window.__notionAttempts') == 1
        expect(workspace.locator('#notion-confirm')).not_to_be_visible()
        workspace.locator('#preview-close').click()
        results.append('uncertain synthetic Notion create warns visibly and is never replayed automatically')
        source.evaluate('''()=>{history.pushState({},'', '/c/empty-fixture');document.body.replaceChildren()}''')
        workspace.locator('#capture').click()
        expect(workspace.locator('#status')).to_contain_text('No visible conversation messages', timeout=10000)
        results.append('empty or loading provider page reports collector cause instead of a document schema error')
        source.unroute('https://chatgpt.com/**')
        source.route('https://chatgpt.com/**',lambda route:route.fulfill(content_type='text/html',body=fixture))
        source.goto('https://chatgpt.com/c/rerun-fixture')
        source.evaluate('''()=>{window.Object={};window.Array={};window.getComputedStyle=()=>{throw Error('page helper replaced')}}''')
        workspace.locator('#capture').click()
        expect(workspace.locator('.readable-content table')).to_be_visible()
        results.append('isolated collector remains usable when page JavaScript replaces common helpers')
        source.goto('https://chatgpt.com/c/turn-structure-fixture')
        source.evaluate('''()=>{for(const message of document.querySelectorAll('[data-message-author-role]')){
            message.setAttribute('data-turn',message.getAttribute('data-message-author-role'));
            message.setAttribute('data-turn-id',message.getAttribute('data-message-id'));
            message.removeAttribute('data-message-author-role');}}''')
        workspace.locator('#capture').click()
        expect(workspace.locator('#message-count')).to_have_text('2/2 selected')
        expect(workspace.locator('.readable-content table')).to_be_visible()
        results.append('ChatGPT data-turn structure captures through built isolated collector')
        with workspace.expect_download() as diagnostic_download:
            workspace.locator('#capture-diagnostics').click()
        diagnostic_path=OUT/'capture-diagnostics.json'
        diagnostic_download.value.save_as(diagnostic_path)
        diagnostic=json.loads(diagnostic_path.read_text())
        assert diagnostic['counts']['[data-turn="user"]']['total']==1
        assert 'Explain safe exports' not in diagnostic_path.read_text()
        assert 'chatgpt.com/c/' not in diagnostic_path.read_text()
        assert diagnostic['format']=='isc4-capture-diagnostics'
        assert diagnostic['extensionVersion']==json.loads((ROOT/'extension/manifest.json').read_text())['version']
        source.evaluate('''()=>{const host=document.createElement('div');document.body.append(host);
            host.attachShadow({mode:'open'}).innerHTML='<main><div data-turn="user">SHADOW_PRIVATE</div></main>';
            const frame=document.createElement('iframe');document.body.append(frame);
            frame.contentDocument.body.innerHTML='<main><article data-turn="assistant">FRAME_PRIVATE</article></main>';}''')
        nested=workspace.evaluate('''async()=>{const tab=await chrome.tabs.query({url:'https://chatgpt.com/*'});
            return (await chrome.runtime.sendMessage({type:'isc4.capture.diagnose',tabId:tab[0].id})).diagnostics}''')
        assert nested['openShadowRoots']==1 and len(nested['contexts'])>=3
        assert any(item['counts']['[data-turn="assistant"]']['total']>0 for item in nested['contexts'])
        assert 'SHADOW_PRIVATE' not in json.dumps(nested) and 'FRAME_PRIVATE' not in json.dumps(nested)
        results.append('diagnostics distinguishes top document, same-origin iframe and open shadow roots without reading chat text')
        for width in (1440,390):
            workspace.set_viewport_size({'width':width,'height':900})
            for theme in ('light','dark'):
                workspace.locator('#theme').select_option(theme)
                expect(workspace.locator('#capture-diagnostics')).to_be_in_viewport()
                workspace.screenshot(path=str(OUT/f'capture-diagnostics-{width}-{theme}.png'))
        workspace.set_viewport_size({'width':1440,'height':1100})
        results.append('diagnostics download contains structural counts without private text or conversation URL')
        workspace.evaluate('''()=>{const original=chrome.runtime.sendMessage.bind(chrome.runtime);
            chrome.permissions.request=async()=>true;
            chrome.runtime.sendMessage=message=>message.type==='isc4.notion.session.scan'?Promise.resolve({ok:true,scan:{
                workspaces:[{id:'fixture-space',title:'DEMO workspace'}],spaceId:'fixture-space',scope:'available-and-recent',
                destinations:[{id:'11111111-1111-4111-8111-111111111111',title:'DEMO destination',type:'page'}]
            }}):original(message)}''')
        workspace.locator('details.notion').evaluate('(element)=>{element.open=true;for(const nested of element.querySelectorAll("details"))nested.open=true}')
        workspace.locator('#notion-scan').click()
        expect(workspace.locator('#notion-space')).to_have_value('fixture-space')
        workspace.locator('#notion-destination').select_option('11111111-1111-4111-8111-111111111111')
        expect(workspace.locator('#notion-parent')).to_have_value('11111111-1111-4111-8111-111111111111')
        workspace.locator('#notion-space').scroll_into_view_if_needed()
        workspace.screenshot(path=str(OUT / 'notion-destination-picker.png'), full_page=True)
        results.append('session destination picker displays sanitized RPC metadata without API-token entry (synthetic scan response)')
        workspace.locator('details.notion').evaluate('(element)=>{for(const nested of element.querySelectorAll("details"))nested.open=false}')
        for width in (1440,390):
            workspace.set_viewport_size({'width':width,'height':900})
            for theme in ('light','dark'):
                workspace.locator('#theme').select_option(theme)
                workspace.locator('#notion-lock').scroll_into_view_if_needed()
                workspace.screenshot(path=str(OUT/f'notion-connection-lock-{width}-{theme}.png'),full_page=True)
                assert not workspace.evaluate('document.documentElement.scrollWidth>innerWidth')
        workspace.locator('#notion-disconnect').click()
        expect(workspace.locator('#notion-connection-status')).to_contain_text('API disconnected')
        workspace.locator('#notion-write').click()
        expect(workspace.locator('#preview-dialog')).not_to_be_visible()
        expect(workspace.locator('#notion-connection-status')).to_contain_text('Connect an API token')
        results.append('disconnect blocks preview without losing destination and Notion lock UI fits desktop/mobile themes')
        m365_root_routing_checks(context, workspace, extension_id, results)
        m365_strict_csp_checks(context, workspace, results)
        m365_http_cache_checks(context, workspace, results)
        m365_browser_session_checks(context, workspace, results, sockets)
        assert not page_errors, page_errors
        context.close()
    (OUT / 'results.json').write_text(json.dumps({'network': 'synthetic provider; no tenant or Notion writes',
        'browser': {'channel': BROWSER_CHANNEL, 'version': browser_version, 'userAgent': browser_metadata['userAgent']}, 'results': results}, indent=2), encoding='utf-8')
    print(f'PASS: {len(results)} real MV3/export checks in {BROWSER_CHANNEL} {browser_version}; synthetic provider only.')


if __name__ == '__main__':
    main()
