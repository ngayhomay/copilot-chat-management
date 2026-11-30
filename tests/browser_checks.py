"""Chromium integration tests. In-page fake fetch/XHR/storage; no network or real M365 account."""
from pathlib import Path
import base64
import json
import os
import time
import traceback
import zipfile
from urllib.parse import urlparse, parse_qs
from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).resolve().parent.parent
VERSION = json.loads((ROOT / 'package.json').read_text(encoding='utf-8'))['version']
SOURCE = Path(os.environ.get('SCRIPT_UNDER_TEST', ROOT / f'ISC4-Chat-Exporter-{VERSION}.user.js')).read_text(encoding='utf-8')
# The fixture uses zero inter-item pacing; the shipped bundle retains 600 ms.
SOURCE = SOURCE.replace("settings.spacingMs)) : 600;", "settings.spacingMs)) : 0;")
OUT = Path(os.environ.get('BROWSER_EVIDENCE_DIR', ROOT / 'tests' / 'browser-evidence' / 'current'))
OUT.mkdir(parents=True, exist_ok=True)
OID = '11111111-1111-4111-8111-111111111111'
TID = '22222222-2222-4222-8222-222222222222'
NOW = int(time.time())
def cid(n): return '00000000-0000-4000-8000-' + str(n).zfill(12)
def jwt(tag):
    enc = lambda obj: base64.urlsafe_b64encode(json.dumps(obj).encode()).decode().rstrip('=')
    return enc({'alg':'none','typ':'JWT'}) + '.' + enc({'oid':OID,'tid':TID,'aud':'https://substrate.office.com/sydney','exp':NOW+7200,'jti':tag}) + '.TESTSIGNATURE'
A, B = jwt('test-a'), jwt('test-b')
def cache_entry(token):
    return {'credentialType':'AccessToken','secret':token,'localAccountId':OID,'realm':TID,'expiresOn':str(NOW+7200),'target':'https://substrate.office.com/sydney/.default'}
def conversation(n, count):
    return {'conversationId':cid(n),'chatName':'DEMO conversation '+str(n),'messages':[
        {'messageId':'m'+str(i),'author':'user' if i%2==0 else 'bot','text':'DEMO record '+str(i)} for i in range(count)]}
class Site:
    def __init__(self,browser,counts=None,seed=True):
        self.context=browser.new_context(accept_downloads=True, viewport={'width':1420,'height':1000})
        self.page=self.context.new_page()
        self.counts=counts or {1:2,2:12,3:2}
        self.deleted=set();self.calls=[];self.downloads=[];self.page_errors=[];self.denied=set();self.deny_ops=set()
        self.unexpected=[];self.bad_shape=False
        self.context.route('**/*',lambda route: (self.unexpected.append(route.request.url),route.abort()))
        self.page.on('download',lambda d:self.downloads.append(d))
        self.page.on('pageerror',lambda e:self.page_errors.append(str(e)))
        anchors=''.join('<a href="https://m365.cloud.microsoft/chat/conversation/'+cid(n)+'">DEMO sidebar '+str(n)+'<span class="sr-only">Press Tab to access the More options button.</span></a>' for n in self.counts)
        html='<html><head><title>DEMO Copilot mock</title></head><body><h1>DEMO ONLY - no Microsoft account</h1><script type="application/json" id="identity">'+json.dumps({'objectId':OID,'tenantId':TID})+'</script>'+anchors+'</body></html>'
        self.page.set_content(html)
        self.page.expose_function('__mockApi',self.mock_api)
        self.page.add_script_tag(content=(ROOT/'tests'/'browser_mocks.js').read_text(encoding='utf-8'))
        if seed:self.page.evaluate('(v)=>localStorage.setItem("test-accesstoken",JSON.stringify(v))',cache_entry(A))
        self.page.add_script_tag(content=SOURCE)
        expect(self.page.locator('#open-exporter')).to_be_visible()
    def mock_api(self,req):
        u=urlparse(req['url'])
        assert u.netloc=='substrate.office.com',u
        op=u.path.split('/')[-1];token=req['headers'].get('authorization','').removeprefix('Bearer ')
        params=json.loads(req.get('body') or parse_qs(u.query).get('request',['{}'])[0])
        self.calls.append({'op':op,'method':req['method'],'credential':'A' if token==A else 'B' if token==B else 'other','request':params})
        if token in self.denied or op in self.deny_ops:
            return {'status':401,'body':'{"error":"simulated unauthorized"}'}
        assert token in [A,B], 'Unexpected mock credential'
        if self.bad_shape and op in ['GetChats','GetConversation']:
            return {'status':200,'body':'{"error":{"code":"SimulatedError"}}'}
        if op=='GetChats':
            nums=[n for n in self.counts if n not in self.deleted]
            nums=nums[:params.get('MaxReturnedChatsCount',500)]
            body={'chats':[{'conversationId':cid(n),'chatName':'DEMO conversation '+str(n)} for n in nums],'hasMore':False}
        elif op=='GetConversation':
            n=next(n for n in self.counts if cid(n)==params['conversationId'])
            if n in self.deleted:return {'status':404,'body':'{}'}
            body=conversation(n,self.counts[n])
        elif op=='DeleteConversation':
            assert len(params['conversationIdsToDelete'])==1
            n=next(n for n in self.counts if cid(n)==params['conversationIdsToDelete'][0])
            self.deleted.add(n);return {'status':204,'body':None}
        else: raise AssertionError(op)
        return {'status':200,'body':json.dumps(body)}
    def open(self):
        self.page.locator('#open-exporter').click()
        expect(self.page.locator('#load-history')).to_be_enabled(timeout=10000)
    def phase(self,value): expect(self.page.locator('#delete-phase')).to_have_text('Phase: '+value,timeout=10000)
    def start_delete(self,n,mode='direct'):
        self.page.locator('#delete-mode').select_option(mode)
        self.page.locator('[data-delete="live:'+cid(n)+'"]').click();self.phase('review')
    def first(self):self.page.locator('#delete-confirm-first').click()
    def final(self,phrase):
        self.page.locator('#delete-phrase').fill(phrase)
        self.page.locator('#delete-confirm-final').click();self.phase('completed')
    def close_review(self):self.page.locator('#delete-close').click();expect(self.page.locator('#prune-all')).to_be_enabled()
    def posts(self):return [r for r in self.calls if r['method']=='POST']
    def good(self):
        assert not self.page_errors,self.page_errors
        assert not self.unexpected,self.unexpected
    def close(self):self.context.close()

def case_96_stops_on_first_401(browser):
    s=Site(browser,{n:2 for n in range(1,97)});s.open();s.deny_ops.add('GetConversation')
    s.page.locator('#select-all').check();s.page.locator('#delete-selected').click();s.phase('blocked')
    assert len([r for r in s.calls if r['op']=='GetConversation'])==1
    expect(s.page.locator('[data-delete-id]')).to_have_count(96)
    expect(s.page.locator('#delete-summary')).to_contain_text('0 fetched records')
    assert len(s.posts())==0 and len(s.downloads)==0
    expect(s.page.locator('#delete-confirm-first')).to_have_count(0)
    expect(s.page.locator('[data-delete-id]').nth(1)).to_contain_text('not-attempted')
    s.good();s.close()

def case_recheck_without_new_auth_makes_no_network_retry(browser):
    s=Site(browser);s.open();s.denied.add(A);s.page.locator('#prune-all').click();s.phase('blocked')
    before=len(s.calls);s.page.locator('#delete-auth-check').click()
    expect(s.page.locator('#status')).to_contain_text('Sign-in check failed')
    assert len(s.calls)==before and len(s.posts())==0;s.good();s.close()

def case_read_retry_uses_new_cache_token(browser):
    s=Site(browser);s.open();s.page.evaluate('(x)=>localStorage.setItem("new-accesstoken",JSON.stringify(x))',cache_entry(B));s.denied.add(A)
    before=len(s.calls);s.page.locator('#load-history').click()
    expect(s.page.locator('#status')).to_contain_text('API returned 3 unique IDs')
    assert [r['credential'] for r in s.calls[before:]]==['A','B'];assert len(s.posts())==0;s.good();s.close()

def case_backup_before_delete_and_threshold(browser):
    s=Site(browser,{1:12});s.open();s.start_delete(1,mode='backup')
    expect(s.page.locator('#delete-confirm-first')).to_be_disabled()
    expect(s.page.locator('[data-approve-delete="'+cid(1)+'"]')).to_be_disabled()
    s.page.locator('[data-review-records="'+cid(1)+'"]').click();s.page.locator('[data-approve-delete="'+cid(1)+'"]').check()
    with s.page.expect_download(timeout=15000) as got:s.first()
    s.phase('final-review');assert len(s.posts())==0
    dest=OUT/'DEMO-backup-before-delete.review.zip';got.value.save_as(dest)
    with zipfile.ZipFile(dest) as z:
        names=z.namelist();assert 'backup.json' in names and 'report.html' in names
        backup=json.loads(z.read('backup.json'));assert backup['summary']['messages']==12
        assert any(n.startswith('logs/') for n in names)
        assert any(n.startswith('markdown-readable/') for n in names)
    s.page.locator('#delete-phrase').fill('DELETE 1');expect(s.page.locator('#delete-confirm-final')).to_be_disabled()
    s.page.locator('#delete-backup-saved').check();s.final('DELETE 1');assert len(s.posts())==1;s.good();s.close()

def case_xhr_capture_restores_read_access(browser):
    s=Site(browser,seed=False);s.open();expect(s.page.locator('#status')).to_contain_text('No current Substrate')
    s.page.evaluate('''x=>new Promise((resolve,reject)=>{const r=new XMLHttpRequest();r.open('GET','https://substrate.office.com/m365Copilot/GetConversation?request='+encodeURIComponent(JSON.stringify({conversationId:x.id})));r.setRequestHeader('authorization','Bearer '+x.token);r.setRequestHeader('x-anchormailbox','Oid:'+x.oid+'@'+x.tid);r.onload=()=>resolve(r.status);r.onerror=reject;r.send()})''',{'token':B,'id':cid(1),'oid':OID,'tid':TID})
    s.page.locator('#check-auth').click();expect(s.page.locator('#status')).to_contain_text('Sign-in check passed',timeout=10000)
    assert len(s.posts())==0;s.good();s.close()

def case_local_import_remains_readonly(browser):
    s=Site(browser);s.open()
    s.page.locator('#import-files').set_input_files({'name':'DEMO-backup.json','mimeType':'application/json','buffer':json.dumps(conversation(1,12)).encode()})
    expect(s.page.locator('#status')).to_contain_text('This restores the local archive view')
    expect(s.page.locator('#prune-all')).to_be_disabled();expect(s.page.locator('#delete-selected')).to_be_disabled()
    assert len(s.posts())==0;s.good();s.close()

def case_dom_label_clean_and_api_title_preserved(browser):
    s=Site(browser);s.open();s.page.locator('#scan-page').click()
    expect(s.page.locator('#chat-rows')).not_to_contain_text('Press Tab')
    expect(s.page.locator('#chat-rows')).to_contain_text('DEMO conversation 1')
    assert len(s.posts())==0;s.good();s.close()

def case_business_error_is_not_success(browser):
    s=Site(browser);s.bad_shape=True;s.open()
    expect(s.page.locator('#status')).to_contain_text('JSON reports an API error')
    s.page.locator('#prune-all').click();s.phase('blocked')
    assert len(s.posts())==0;s.good();s.close()

class ListSite(Site):
    def __init__(self,browser,flavor='empty'):
        self.flavor=flavor
        super().__init__(browser)
    def mock_api(self,req):
        result=super().mock_api(req)
        if result['status']!=200 or not urlparse(req['url']).path.endswith('/GetChats'):
            return result
        original=json.loads(result['body'])
        if self.flavor=='empty': body={'chats':[], 'result':{'value':'Success'}}
        elif self.flavor=='nested': body={'chats':[], 'data':{'chats':original['chats'],'hasMore':False}}
        elif self.flavor=='auth-body': body={'chats':[],'result':{'value':'Unauthorized','message':'PRIVATE_DO_NOT_LOG'}}
        elif self.flavor=='profile': body=original if req['headers'].get('x-scenario')=='OfficeWebIncludedCopilot' else {'chats':[]}
        elif self.flavor=='ambiguous': body={'chats':original['chats'][:1],'data':{'chats':original['chats'][1:]}}
        else: body=original
        return {'status':200,'body':json.dumps(body)}

def case_222_empty_list_can_check_known_id_without_claiming_history_success(browser):
    s=ListSite(browser);s.open();s.page.locator('#check-auth').click()
    expect(s.page.locator('#status')).to_contain_text('GetConversation succeeded for a previously known ID')
    expect(s.page.locator('#status')).to_contain_text('history discovery is unresolved')
    assert len(s.posts())==0 and any(c['op']=='GetConversation' for c in s.calls)
    s.good();s.close()

def case_222_http200_auth_failure_is_not_empty_success(browser):
    s=ListSite(browser,'auth-body');s.open()
    expect(s.page.locator('#status')).to_contain_text('JSON reports an authentication error')
    with s.page.expect_download() as dl:s.page.locator('#download-logs').click()
    path=OUT/'DEMO-application-auth-log.json';dl.value.save_as(path)
    text=path.read_text();data=json.loads(text)
    assert 'PRIVATE_DO_NOT_LOG' not in text
    api=[e for e in data['entries'] if e['kind']=='api']
    assert api[-1]['status']==200 and api[-1]['outcome']=='application-error'
    assert api[-1]['errorCode']=='API_AUTHENTICATION_ERROR'
    assert len(s.posts())==0;s.good();s.close()

def case_222_ambiguous_scope_blocks_prune(browser):
    s=ListSite(browser,'ambiguous');s.open()
    expect(s.page.locator('#status')).to_contain_text('structure is not safe to use')
    s.page.locator('#prune-all').click();s.phase('blocked')
    expect(s.page.locator('.delete-panel')).to_contain_text('AMBIGUOUS_LIST_SHAPE')
    assert len(s.posts())==0;s.good();s.close()

def case_223_compare_profiles_preserves_choice_and_posts_nothing(browser):
    s=ListSite(browser,'profile');s.open();before=len(s.calls)
    s.page.locator('#compare-profiles').click()
    expect(s.page.locator('#status')).to_contain_text('Read-only comparison finished')
    expect(s.page.locator('#profile-comparison')).to_contain_text('empty-unverified')
    expect(s.page.locator('#profile-comparison')).to_contain_text('ids-returned')
    expect(s.page.locator('#list-profile')).to_have_value('auto')
    assert len(s.calls)==before+2 and len(s.posts())==0
    s.page.locator('[id="use-profile-legacy-2.0.3"]').click()
    assert len(s.calls)==before+2
    expect(s.page.locator('#list-profile')).to_have_value('legacy-2.0.3')
    assert s.page.evaluate('localStorage.getItem("m365ce.listRequestProfile.v1")')=='legacy-2.0.3'
    s.page.screenshot(path=str(OUT/'05-DEMO-profile-comparison.png'),full_page=True)
    s.good();s.close()

def case_223_known_selection_does_not_query_or_expand_later(browser):
    s=ListSite(browser);s.open();s.page.locator('#chat-filter').fill('sidebar 1')
    before=len(s.calls);s.page.locator('#select-known').click()
    expect(s.page.locator('#chat-filter')).to_have_value('')
    expect(s.page.locator('#selection-count')).to_contain_text('3 selected')
    assert len(s.calls)==before and len(s.posts())==0
    s.page.evaluate('''id=>{let a=document.createElement('a');a.href='https://m365.cloud.microsoft/chat/conversation/'+id;a.textContent='DEMO new chat';document.body.append(a);}''',cid(4))
    s.page.locator('#scan-page').click()
    expect(s.page.locator('#selection-count')).to_contain_text('3 selected')
    expect(s.page.locator('#selection-count')).to_contain_text('4 known')
    assert len(s.calls)==before and len(s.posts())==0;s.good();s.close()

def case_223_known_export_never_calls_list_or_delete_and_links_work(browser):
    s=ListSite(browser);s.open();before=len(s.calls)
    with s.page.expect_download(timeout=20000) as dl:s.page.locator('#export-known').click()
    expect(s.page.locator('#status')).to_contain_text('Download prepared')
    new=s.calls[before:];assert len(new)==3 and all(c['op']=='GetConversation' for c in new)
    assert len(s.posts())==0
    dest=OUT/'DEMO-known-ids-only.review.zip';dl.value.save_as(dest)
    with zipfile.ZipFile(dest) as z:
        b=json.loads(z.read('backup.json'));assert b['summary']['requested']==3 and b['summary']['succeeded']==3
        assert b['scope']['listComplete'] is not True and b['completeness']['accountHistory']!='complete'
        report=z.read('report.html').decode();assert 'known-ids-only' in report
        logs=json.loads(z.read('logs/fetch-log.json'));assert any(e.get('resultStatus')=='success' for e in logs['entries'])
        names=set(z.namelist());import re,posixpath
        from urllib.parse import unquote
        links=0
        for filename in names:
            if not filename.endswith('.html'):continue
            for href in re.findall(r'href="([^"]+)"',z.read(filename).decode()):
                if href.startswith(('#','https:','http:','mailto:')):continue
                path=unquote(href.split('#')[0]);target=posixpath.normpath(posixpath.join(posixpath.dirname(filename),path))
                assert target in names,(filename,href);links+=1
        (OUT/'known-archive-link-check.json').write_text(json.dumps({'verified_relative_links':links,'files':len(names)}))
    s.good();s.close()

def case_223_selected_delete_with_empty_list_preserves_threshold_and_two_confirmations(browser):
    s=ListSite(browser);s.open();before=len(s.calls)
    s.page.locator('#select-known').click();s.page.locator('#delete-mode').select_option('direct')
    s.page.locator('#delete-selected').click();s.phase('review')
    assert all(c['op']=='GetConversation' for c in s.calls[before:])
    expect(s.page.locator('#delete-summary')).to_contain_text('3 conversations')
    expect(s.page.locator('#delete-confirm-first')).to_be_disabled()
    expect(s.page.locator('#compare-profiles')).to_be_disabled()
    s.page.locator('[data-review-records="'+cid(2)+'"]').click();s.page.locator('[data-approve-delete="'+cid(2)+'"]').check()
    s.first();s.phase('final-review');assert len(s.posts())==0
    s.page.locator('#delete-phrase').fill('PRUNE 3');expect(s.page.locator('#delete-confirm-final')).to_be_disabled()
    s.final('DELETE 3');assert len(s.posts())==3 and len(s.downloads)==0;s.good();s.close()

def case_223_comparison_auth_error_does_not_probe_around_denial(browser):
    s=ListSite(browser);s.open();s.deny_ops.add('GetChats');before=len(s.calls)
    s.page.locator('#compare-profiles').click();expect(s.page.locator('#status')).to_contain_text('Read-only comparison finished')
    expect(s.page.locator('#profile-comparison')).to_contain_text('AUTHENTICATION_REQUIRED')
    assert len(s.calls)==before+1 and len(s.posts())==0;s.good();s.close()

def case_223_known_recovery_hidden_for_imported_archive(browser):
    s=ListSite(browser);s.open();expect(s.page.locator('#history-recovery')).to_be_visible()
    s.page.locator('#archive-tab').click();expect(s.page.locator('#history-recovery')).not_to_be_visible()
    before=len(s.calls);expect(s.page.locator('#delete-selected')).to_be_disabled()
    assert len(s.calls)==before and len(s.posts())==0;s.good();s.close()
