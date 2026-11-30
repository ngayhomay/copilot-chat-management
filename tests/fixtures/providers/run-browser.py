"""Deterministic Chromium fixtures. No live sites, accounts, or network requests."""
import json
import os
import sys
from playwright.sync_api import sync_playwright

payload = json.load(sys.stdin)
results = []
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True, channel=os.environ.get('ISC4_TEST_BROWSER_CHANNEL', 'msedge' if sys.platform == 'win32' else 'chromium'))
    page = browser.new_page()
    for fixture in payload['fixtures']:
        page.route('**/*', lambda route, request: route.fulfill(content_type='text/html', body=fixture['html']))
        page.goto(fixture['url'])
        function = '(' + payload['source'] + ')'
        captured = page.evaluate(function)
        if 'messages' not in captured:
            raise AssertionError(f"{fixture.get('variant',fixture['id'])}: {captured.get('captureError')}")
        repeated = page.evaluate(function)
        mismatch = page.evaluate('async fn => !!(await eval("("+fn+")")("not-a-provider")).captureError', payload['source'])
        page.evaluate('document.body.innerHTML="<main>Not a conversation</main>"')
        empty = page.evaluate('async fn => !!(await eval("("+fn+")")()).captureError', payload['source'])
        results.append({'id': fixture['id'], 'document': captured, 'stable': [m['id'] for m in captured['messages']] == [m['id'] for m in repeated['messages']], 'mismatch': mismatch, 'empty': empty})
        page.unroute('**/*')
    browser.close()
json.dump(results, sys.stdout)
