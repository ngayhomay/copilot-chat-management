# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
# How to run: uv run tests/extension_checks.py
"""Real unpacked MV3 smoke/exports with synthetic provider data and no account."""
from pathlib import Path
import json
import tempfile
import zipfile
from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / 'tests' / 'browser-evidence' / 'current' / 'isc4'
OUT.mkdir(parents=True, exist_ok=True)
fixture = '''<!doctype html><title>DEMO ISC4 conversation</title><main>
<div data-message-author-role="user" data-message-id="u1"><p>Explain safe exports</p></div>
<div data-message-author-role="assistant" data-message-id="a1"><h2>Result</h2><p>Readable text with <strong>emphasis</strong>.</p><pre><code class="language-js">const answer = 42;</code></pre><table><thead><tr><th>Format</th><th>Local</th></tr></thead><tbody><tr><td>Markdown</td><td>Yes</td></tr></tbody></table><a data-citation href="https://example.org/reference">Reference</a></div></main>'''


def main() -> None:
    results = []
    with tempfile.TemporaryDirectory(prefix='isc4-extension-') as profile, sync_playwright() as p:
        context = p.chromium.launch_persistent_context(profile, channel='chromium', headless=True,
            args=[f'--disable-extensions-except={ROOT / "dist/isc4-extension"}', f'--load-extension={ROOT / "dist/isc4-extension"}'],
            viewport={'width': 1440, 'height': 1100}, accept_downloads=True)
        worker = context.service_workers[0] if context.service_workers else context.wait_for_event('serviceworker', timeout=15000)
        extension_id = worker.url.split('/')[2]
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
        assert not page_errors, page_errors
        context.close()
    (OUT / 'results.json').write_text(json.dumps({'network': 'synthetic provider; no tenant or Notion writes', 'results': results}, indent=2), encoding='utf-8')
    print(f'PASS: {len(results)} real MV3/export checks; synthetic provider only.')


if __name__ == '__main__':
    main()
