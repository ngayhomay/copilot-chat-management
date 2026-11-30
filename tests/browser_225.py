# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
# How to run: uv run tests/browser_225.py
"""Release regression runner. All API requests and accounts are synthetic."""
import os, json, traceback
from browser_checks import (
    Site, ListSite, OUT, VERSION, cid, TID, expect, sync_playwright,
    case_96_stops_on_first_401,
    case_recheck_without_new_auth_makes_no_network_retry,
    case_read_retry_uses_new_cache_token,
    case_backup_before_delete_and_threshold,
    case_xhr_capture_restores_read_access,
    case_local_import_remains_readonly,
    case_dom_label_clean_and_api_title_preserved,
    case_business_error_is_not_success,
    case_222_empty_list_can_check_known_id_without_claiming_history_success,
    case_222_http200_auth_failure_is_not_empty_success,
    case_222_ambiguous_scope_blocks_prune,
    case_223_compare_profiles_preserves_choice_and_posts_nothing,
    case_223_known_selection_does_not_query_or_expand_later,
    case_223_known_export_never_calls_list_or_delete_and_links_work,
    case_223_selected_delete_with_empty_list_preserves_threshold_and_two_confirmations,
    case_223_comparison_auth_error_does_not_probe_around_denial,
    case_223_known_recovery_hidden_for_imported_archive,
)
def start_prune(s):
    s.page.locator('#prune-all').click();s.phase('awaiting-accept')
    expect(s.page.locator('#prune-accept')).to_be_enabled()
    for selector in ['#delete-review input','#delete-confirm-first','#delete-confirm-final','[data-review-records]']:
        expect(s.page.locator(selector)).to_have_count(0)
def case_225_two_click_prune_no_content_reads_or_downloads(browser):
    s=Site(browser,{1:443,2:13,3:2});s.open();before=len(s.calls);start_prune(s)
    assert len(s.posts())==0;expect(s.page.locator('#prune-count')).to_contain_text('3 conversations')
    assert all(r['op']=='GetChats' for r in s.calls[before:])
    s.page.screenshot(path=str(OUT/'225-DEMO-prune-accept.png'),full_page=True)
    s.page.locator('#prune-accept').click();s.phase('completed')
    assert len(s.posts())==3 and not s.downloads
    assert not any(r['op']=='GetConversation' for r in s.calls[before:]);s.good();s.close()
def case_225_empty_list_46_known_only_accept_once(browser):
    s=ListSite(browser);s.counts={n:443 if n==1 else 13 for n in range(1,47)}
    s.page.evaluate('''ids=>{for(const id of ids){let a=document.createElement('a');a.href='https://m365.cloud.microsoft/chat/conversation/'+id;a.textContent='DEMO known '+id;document.body.append(a)}}''',[cid(n) for n in range(4,47)])
    s.open();before=len(s.calls);start_prune(s)
    expect(s.page.locator('#prune-count')).to_contain_text('46 conversations');expect(s.page.locator('#prune-scope')).to_contain_text('known IDs only')
    assert len(s.posts())==0;s.page.locator('#prune-accept').click();s.phase('completed')
    assert len(s.posts())==46 and not s.downloads
    assert not any(c['op']=='GetConversation' for c in s.calls[before:])
    with s.page.expect_download() as dl:s.page.locator('#delete-results-download').click()
    dest=OUT/'225-DEMO-prune-46-results.json';dl.value.save_as(dest);report=json.loads(dest.read_text())
    r=report['review'];assert r['accepted']==46 and r['confirmationCount']==1 and r['totalRecords'] is None
    assert r['scope']=='known-ids-only' and r['coverage']=='unknown' and r['backup'] is None and r['contentChecked'] is False
    assert any(e.get('outcome')=='single-accept' for e in report['logs']['entries'])
    s.page.screenshot(path=str(OUT/'225-DEMO-prune-46-completed.png'),full_page=True);s.good();s.close()
def case_225_cancel_sends_no_post_and_releases_ui(browser):
    s=Site(browser);s.open();start_prune(s);s.close_review();assert len(s.posts())==0
    start_prune(s);assert len(s.posts())==0;s.good();s.close()
def case_225_known_prune_button_skips_list_and_review(browser):
    s=ListSite(browser);s.open();before=len(s.calls);s.page.locator('#review-known').click();s.phase('awaiting-accept')
    assert len(s.calls)==before and len(s.posts())==0
    s.page.locator('#prune-accept').click();s.phase('completed');assert len(s.posts())==3
    assert all(r['op']=='DeleteConversation' for r in s.calls[before:]);s.good();s.close()
def case_225_prune_ignores_selection_and_filter_but_freezes_scope(browser):
    s=Site(browser);s.open();s.page.locator('#chat-filter').fill('conversation 1');s.page.locator('#select-all').check()
    start_prune(s);expect(s.page.locator('#prune-count')).to_contain_text('3 conversations');s.counts[4]=5
    s.page.evaluate('''id=>{let a=document.createElement('a');a.href='https://m365.cloud.microsoft/chat/conversation/'+id;a.textContent='DEMO later';document.body.append(a)}''',cid(4))
    s.page.locator('#prune-accept').click();s.phase('completed');assert len(s.posts())==3 and 4 not in s.deleted;s.good();s.close()
def case_225_empty_list_no_known_ids_does_not_offer_accept(browser):
    s=ListSite(browser);s.page.evaluate('()=>document.querySelectorAll("a[href]").forEach(a=>a.remove())');s.open()
    s.page.locator('#prune-all').click();s.phase('blocked');expect(s.page.locator('#prune-accept')).to_have_count(0)
    expect(s.page.locator('.delete-panel')).to_contain_text('NO_PRUNE_TARGETS');assert len(s.posts())==0;s.good();s.close()
def case_225_401_on_list_does_not_fallback_to_known_ids(browser):
    s=Site(browser);s.open();s.deny_ops.add('GetChats');s.page.locator('#prune-all').click();s.phase('blocked')
    expect(s.page.locator('#prune-accept')).to_have_count(0);assert len(s.posts())==0;s.good();s.close()
def case_225_account_changed_at_accept_blocks_delete(browser):
    s=Site(browser);s.open();start_prune(s)
    s.page.evaluate('(x)=>document.getElementById("identity").textContent=JSON.stringify(x)',{'objectId':'99999999-9999-4999-8999-999999999999','tenantId':TID})
    s.page.locator('#prune-accept').click()
    s.phase('stopped')
    assert len(s.posts())==0;expect(s.page.locator('#prune-accept')).to_have_count(0);s.good();s.close()
def case_225_stop_waits_current_post_then_stops(browser):
    s=Site(browser);s.open();start_prune(s)
    s.page.evaluate('''()=>{const original=window.__mockApi;window.__pruneStarted=new Promise(r=>window.__markPruneStarted=r);window.__mockApi=async req=>{const result=await original(req);if(req.method==='POST'){await new Promise(r=>{window.__releasePrune=r;window.__markPruneStarted()})}return result}}''')
    s.page.locator('#prune-accept').click()
    s.page.evaluate('''()=>Promise.race([window.__pruneStarted,new Promise((_,reject)=>AbortSignal.timeout(10000).addEventListener('abort',()=>reject(Error('Mock POST did not start')),{once:true}))])''')
    s.page.locator('#delete-close').click();s.page.evaluate('window.__releasePrune()');s.phase('cancelled')
    assert len(s.posts())==1;expect(s.page.locator('#delete-result')).to_contain_text('2 not attempted');s.good();s.close()
def case_225_cancel_while_enumerating_sends_no_post(browser):
    s=Site(browser);s.open()
    s.page.evaluate('''()=>{const original=window.__mockApi;window.__listStarted=new Promise(r=>window.__markListStarted=r);window.__mockApi=async req=>{const result=await original(req);if(req.url.includes('GetChats')){await new Promise(r=>{window.__releaseList=r;window.__markListStarted()})}return result}}''')
    s.page.locator('#prune-all').click()
    s.page.evaluate('''()=>Promise.race([window.__listStarted,new Promise((_,reject)=>AbortSignal.timeout(10000).addEventListener('abort',()=>reject(Error('Mock list did not start')),{once:true}))])''')
    s.page.locator('#delete-close').click();s.page.evaluate('window.__releaseList()')
    s.phase('blocked');expect(s.page.locator('#prune-accept')).to_have_count(0);assert len(s.posts())==0;s.good();s.close()
def case_225_post_error_stops_no_replay_in_next_prune(browser):
    class BadPost(Site):
        def mock_api(self,req):
            response=super().mock_api(req)
            if req['method']=='POST':return {'status':503,'body':'{}'}
            return response
    s=BadPost(browser);s.open();start_prune(s);s.page.locator('#prune-accept').click();s.phase('stopped')
    assert len(s.posts())==1;expect(s.page.locator('#delete-result')).to_contain_text('1 uncertain')
    s.close_review();start_prune(s);expect(s.page.locator('#prune-count')).to_contain_text('2 conversations');assert len(s.posts())==1;s.good();s.close()
def case_225_selected_delete_then_prune_accept_only(browser):
    s=Site(browser);s.open();s.start_delete(1);s.first();s.final('DELETE 1');assert len(s.posts())==1;s.close_review()
    before=len(s.calls);start_prune(s);expect(s.page.locator('#prune-count')).to_contain_text('2 conversations')
    s.page.locator('#prune-accept').click();s.phase('completed');assert len(s.posts())==3
    assert not any(r['op']=='GetConversation' for r in s.calls[before:]);s.good();s.close()
def case_225_selected_blocks_volatile_message_id_prune_does_not_read_it(browser):
    class Volatile(Site):
        def __init__(self,b):self.reads=0;super().__init__(b,{1:5})
        def mock_api(self,req):
            response=super().mock_api(req)
            if 'GetConversation?' in req['url']:
                self.reads+=1;body=json.loads(response['body']);body['messages'][2]['messageId']='volatile-'+str(self.reads);response['body']=json.dumps(body)
            return response
    s=Volatile(browser);s.open();s.start_delete(1);s.first();s.page.locator('#delete-phrase').fill('DELETE 1');s.page.locator('#delete-confirm-final').click();s.phase('stopped')
    assert len(s.posts())==0;expect(s.page.locator('#delete-change-details')).to_contain_text('messageId')
    s.close_review();start_prune(s);before=s.reads;s.page.locator('#prune-accept').click();s.phase('completed')
    assert s.reads==before and len(s.posts())==1;s.good();s.close()
def case_225_double_accept_cannot_repeat_post(browser):
    s=Site(browser,{1:100});s.open();start_prune(s)
    s.page.evaluate('''()=>{const b=document.getElementById('m365ce-backup-root').shadowRoot.getElementById('prune-accept');b.click();b.click();}''')
    s.phase('completed');assert len(s.posts())==1;s.good();s.close()
def case_225_api_plus_extra_known_scope_shown(browser):
    class Partial(Site):
        def mock_api(self,req):
            response=super().mock_api(req)
            if 'GetChats?' in req['url']:
                body=json.loads(response['body']);body['chats']=body['chats'][:1];response['body']=json.dumps(body)
            return response
    s=Partial(browser);s.open();start_prune(s);expect(s.page.locator('#prune-scope')).to_contain_text('API IDs plus known')
    expect(s.page.locator('#prune-count')).to_contain_text('3 conversations');assert len(s.posts())==0;s.good();s.close()
# Adapt the previous review-cancellation regression to the explicitly changed prune UI.
def case_stop_review_no_posts(browser):
    s=Site(browser);s.open();s.start_delete(1);s.first();s.phase('final-review');s.close_review()
    start_prune(s)
    assert len(s.posts())==0
    expect(s.page.locator('#delete-confirm-final')).to_have_count(0)
    expect(s.page.locator('#delete-confirm-first')).to_have_count(0)
    s.good();s.close()

regressions=[case_96_stops_on_first_401,case_recheck_without_new_auth_makes_no_network_retry,case_read_retry_uses_new_cache_token,
 case_backup_before_delete_and_threshold,case_xhr_capture_restores_read_access,case_local_import_remains_readonly,
 case_dom_label_clean_and_api_title_preserved,case_stop_review_no_posts,case_business_error_is_not_success,
 case_222_empty_list_can_check_known_id_without_claiming_history_success,case_222_http200_auth_failure_is_not_empty_success,
 case_222_ambiguous_scope_blocks_prune,case_223_compare_profiles_preserves_choice_and_posts_nothing,
 case_223_known_selection_does_not_query_or_expand_later,case_223_known_export_never_calls_list_or_delete_and_links_work,
 case_223_selected_delete_with_empty_list_preserves_threshold_and_two_confirmations,
 case_223_comparison_auth_error_does_not_probe_around_denial,case_223_known_recovery_hidden_for_imported_archive]

def selected_stop_during_final_auth(browser, mode):
    s=Site(browser,{1:2,2:2});s.open();s.start_delete(1,mode=mode)
    if mode == 'backup':
        with s.page.expect_download():s.first()
        s.phase('final-review');s.page.locator('#delete-backup-saved').check()
    else:
        s.first();s.phase('final-review')
    s.page.evaluate('''()=>{
        const original=document.getElementById.bind(document);
        document.getElementById=function(id){
            if(id==='identity' && !window.__stoppedAtFinalAuth && new Error().stack.includes('deleteConversation')){
                const shadow=original('m365ce-backup-root').shadowRoot;
                if(shadow.getElementById('delete-phase')?.textContent==='Phase: executing'){
                    window.__stoppedAtFinalAuth=true;
                    shadow.getElementById('delete-close').click();
                }
            }
            return original(id);
        };
    }''')
    s.page.locator('#delete-phrase').fill('DELETE 1')
    s.page.locator('#delete-confirm-final').click();s.phase('cancelled')
    assert s.page.evaluate('window.__stoppedAtFinalAuth===true')
    assert len(s.posts())==0
    expect(s.page.locator('#delete-result')).to_contain_text('1 not attempted')
    s.good();s.close()

def case_230_selected_direct_stop_during_final_auth_sends_no_post(browser):
    selected_stop_during_final_auth(browser,'direct')

def case_230_selected_backup_stop_during_final_auth_sends_no_post(browser):
    selected_stop_during_final_auth(browser,'backup')

cases=[(name,fn) for name,fn in list(globals().items()) if name.startswith(('case_225_','case_230_')) and callable(fn)] + [(fn.__name__,fn) for fn in regressions]
release_case_count = len(cases)
if os.environ.get('CASE_NAME'):cases=[(name,fn) for name,fn in cases if os.environ['CASE_NAME'] in name]
if os.environ.get('CASE_START'):cases=cases[int(os.environ['CASE_START']):]
if os.environ.get('CASE_LIMIT'):cases=cases[:int(os.environ['CASE_LIMIT'])]
if not cases:
    raise SystemExit('No browser cases selected; refusing a successful empty run.')
result_name = f'results-{VERSION}-m365.json' if len(cases) == release_case_count else 'results-focused.json'
results=[]
with sync_playwright() as p:
    launch_options = {'headless': True}
    if os.environ.get('CHROMIUM_EXECUTABLE'):
        launch_options['executable_path'] = os.environ['CHROMIUM_EXECUTABLE']
    browser=p.chromium.launch(**launch_options);version=browser.version
    for name,fn in cases:
        try:
            print('START',name,flush=True);fn(browser);results.append({'case':name,'status':'PASS'});print('PASS',name,flush=True)
            (OUT/result_name).write_text(json.dumps({'browser':version,'network':'All API and storage mocked; no live tenant','results':results},indent=2), encoding='utf-8')
        except Exception as e:
            results.append({'case':name,'status':'FAIL','error':str(e),'trace':traceback.format_exc()});print('FAIL',name,traceback.format_exc(),flush=True)
            for context in browser.contexts:context.close()
    browser.close()
(OUT/result_name).write_text(json.dumps({'browser':version,'network':'All API and storage mocked; no live tenant','total':len(results),'passed':sum(r['status']=='PASS' for r in results),'results':results},indent=2), encoding='utf-8')
print(f'{sum(r["status"]=="PASS" for r in results)}/{len(results)} passed',flush=True)
raise SystemExit(any(r['status']!='PASS' for r in results))
