# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
# ISC4_BROWSER_CHANNEL=msedge uv run tests/userscript_session_checks.py
"""Shipped userscript runtime with synthetic M365 pages; no manager install or tenant."""
from pathlib import Path
import base64
import hashlib
import json
import os
import time
from urllib.parse import urlparse

from playwright.sync_api import expect, sync_playwright


ROOT = Path(__file__).resolve().parent.parent
VERSION = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))["version"]
SCRIPT = ROOT / f"ISC4-Chat-Exporter-{VERSION}.user.js"
CHANNEL = os.environ.get("ISC4_BROWSER_CHANNEL", "chromium")
if CHANNEL not in ("chromium", "msedge"):
    raise ValueError("ISC4_BROWSER_CHANNEL must be chromium or msedge")
OUT = Path(os.environ.get("BROWSER_EVIDENCE_DIR", ROOT / "tests/browser-evidence/current")) / ("userscript-" + CHANNEL)
OID, TID = "11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222"
CID = "00000000-0000-4000-8000-000000000001"
HOSTS = ["m365.cloud.microsoft", "copilot.cloud.microsoft", "m365.microsoft.com", "microsoft365.com", "www.microsoft365.com"]
OFFICE, CLOUD = "substrate.office.com", "substrate.svc.cloud.microsoft"


def encode(value):
    raw = value if isinstance(value, str) else json.dumps(value)
    return base64.urlsafe_b64encode(raw.encode()).decode().rstrip("=")


def fixture_token(case):
    if case == "socket-jwe":
        return ".".join([encode({"alg": "dir", "enc": "A256GCM"}), "", encode("0123456789ab"),
                         encode("encrypted-synthetic-userscript-session"), encode("0123456789abcdef")])
    audience = "https://graph.microsoft.com" if case == "wrong-resource" else "https://" + (CLOUD if case == "xhr-cloud-jwt" else OFFICE) + "/sydney"
    claims = {"oid": OID, "tid": TID, "aud": audience, "exp": int(time.time()) + 3600, "jti": "userscript-" + case}
    return encode({"typ": "JWT", "alg": "RS256"}) + "." + encode(claims) + ".TESTSIGNATURE"


def site_source(case, token):
    if case in ("waiting", "top-only"):
        return "window.__isc4FixtureDone=true;"
    resource = "https://" + (CLOUD if case == "xhr-cloud-jwt" else OFFICE) + "/m365Copilot/FixtureSession"
    if case == "cache-jwt":
        # Prove native discovery independently from the core's separate typed
        # MSAL credential path, which does not accept access_token records.
        return "localStorage.setItem('msal.synthetic-native',JSON.stringify({access_token:" + json.dumps(token) + "}));window.__isc4FixtureDone=true;"
    if case == "socket-jwe":
        socket = "wss://" + CLOUD + "/m365Copilot/ChathubV2/" + OID + "%40" + TID + "?access_token=" + token
        return "const socket=window.__isc4FixtureSocket=new WebSocket(" + json.dumps(socket) + ");socket.addEventListener('open',()=>window.__isc4FixtureDone=true,{once:true});socket.addEventListener('error',()=>window.__isc4FixtureFailed=true,{once:true});"
    if case == "xhr-cloud-jwt":
        return "const xhr=new XMLHttpRequest();xhr.open('GET'," + json.dumps(resource) + ");xhr.setRequestHeader('Authorization','Bearer '+" + json.dumps(token) + ");xhr.onload=()=>window.__isc4FixtureDone=true;xhr.onerror=()=>window.__isc4FixtureFailed=true;xhr.send();"
    return "fetch(" + json.dumps(resource) + ",{headers:{Authorization:'Bearer '+" + json.dumps(token) + "}}).then(()=>window.__isc4FixtureDone=true).catch(()=>{window.__isc4FixtureDone=true;window.__isc4FixtureBlocked=true;});"


def run_case(browser, source, case, host):
    context = browser.new_context(viewport={"width": 1440, "height": 1100}, accept_downloads=True)
    errors, unexpected, host_requests, history, sockets = [], [], [], [], []
    token = fixture_token(case)
    origin = "https://" + host
    allowed_connect = "'self'" if case == "csp-blocked" else "'self' https://" + OFFICE + " https://" + CLOUD + " wss://" + OFFICE + " wss://" + CLOUD
    policy = "default-src 'none'; script-src 'self'; style-src 'self'; frame-src 'self'; connect-src " + allowed_connect + "; require-trusted-types-for 'script'; trusted-types app-policy"
    # Playwright supplies the raw, MAIN-world document_start execution that a
    # userscript manager supplies. Enforce @match and @noframes in the harness;
    # this does not automate or certify Tampermonkey installation behavior.
    init = """(()=>{
      if(window.top!==window.self||location.protocol!=='https:'||!""" + json.dumps(HOSTS) + """.includes(location.hostname))return;
      window.__isc4UserScriptViolations=[];
      addEventListener('securitypolicyviolation',event=>window.__isc4UserScriptViolations.push(event.effectiveDirective));
    """ + source + "\n})();"
    context.route("**/*", lambda route: (unexpected.append(urlparse(route.request.url).hostname), route.abort())[1])

    def socket_route(socket):
        sockets.append("ChatHubV2")
        socket.on_message(lambda _message: None)
    for resource_host in (OFFICE, CLOUD):
        context.route_web_socket("wss://" + resource_host + "/m365Copilot/**", socket_route)
    context.add_init_script(init)

    page = context.new_page()
    page.on("pageerror", lambda error: errors.append(str(error)))
    identity = '<script id="identity" type="application/json">' + json.dumps({"objectId": OID, "tenantId": TID}) + "</script>"
    html = '<!doctype html><title>DEMO shipped userscript ' + case + '</title><main>Synthetic M365 root</main>' + identity
    if case == "top-only":
        html += '<iframe title="synthetic child" src="/fixture-child" width="900" height="400"></iframe>'
    html += '<script src="/fixture-native.js"></script>'

    def document(route):
        path = urlparse(route.request.url).path
        if path == "/fixture-native.js":
            return route.fulfill(content_type="application/javascript", body=site_source(case, token))
        if path == "/fixture-child":
            return route.fulfill(content_type="text/html", body="<title>Synthetic child</title><main>Top-level userscript only</main>", headers={"Content-Security-Policy": policy})
        return route.fulfill(content_type="text/html", body=html, headers={"Content-Security-Policy": policy})
    page.route(origin + "/**", document)

    def api(route):
        request = route.request
        headers = {"Access-Control-Allow-Origin": origin, "Access-Control-Allow-Methods": "GET, OPTIONS",
                   "Access-Control-Allow-Headers": request.headers.get("access-control-request-headers", "*"),
                   "Access-Control-Allow-Credentials": "true"}
        if request.method == "OPTIONS":
            return route.fulfill(status=204, headers=headers)
        assert request.method == "GET", "Userscript session flow must remain read-only"
        assert request.headers.get("authorization") == "Bearer " + token, "Unexpected synthetic credential"
        operation = urlparse(request.url).path.rsplit("/", 1)[-1]
        if operation == "FixtureSession":
            host_requests.append(operation)
            return route.fulfill(content_type="application/json", body="{}", headers=headers)
        assert urlparse(request.url).hostname == OFFICE, "History verification uses the existing protected host"
        assert operation in ("GetChats", "GetConversation"), "Unexpected M365 operation"
        history.append(operation)
        payload = {"chats": [{"conversationId": CID, "chatName": "DEMO userscript chat"}], "hasMore": False} if operation == "GetChats" else {
            "conversationId": CID, "chatName": "DEMO userscript chat", "messages": [{"messageId": "m1", "author": "bot", "text": "PRIVATE_USERSCRIPT_MESSAGE"}]}
        return route.fulfill(content_type="application/json", body=json.dumps(payload), headers=headers)
    for resource_host in (OFFICE, CLOUD):
        page.route("https://" + resource_host + "/m365Copilot/**", api)

    try:
        response = page.goto(origin + "/")
        assert response.headers["content-security-policy"] == policy
        page.wait_for_function("window.__isc4FixtureDone===true", timeout=15000)
        expect(page.locator("#open-exporter")).to_be_visible()
        assert page.locator("#open-exporter").evaluate("element=>getComputedStyle(element).position") == "fixed"
        assert page.locator("#open-exporter").evaluate("element=>getComputedStyle(element).fontSize") == "14px"
        assert page.evaluate("document.getElementById('m365ce-backup-root').shadowRoot.adoptedStyleSheets.length") == 1
        assert page.evaluate("document.getElementById('m365ce-backup-root').shadowRoot.querySelectorAll('style').length") == 0
        ready = case in ("fetch-jwt", "xhr-cloud-jwt", "cache-jwt", "socket-jwe")
        expected_state = "ready" if ready else "waiting"
        page.wait_for_function("state=>window.__ISC4_M365_SESSION_STATUS__().state===state", arg=expected_state)
        if case == "top-only":
            child = page.frame(url=origin + "/fixture-child")
            assert child is not None
            assert child.evaluate("typeof window.__ISC4_M365_SESSION__") == "undefined"
            assert child.locator("#m365ce-backup-root").count() == 0
        before = page.evaluate("JSON.stringify({local:{...localStorage},session:{...sessionStorage}})")
        page.locator("#open-exporter").click()
        expect(page.locator("#browser-session-status")).to_have_attribute("data-state", expected_state)
        expect(page.locator("#refresh-browser-session")).to_be_enabled()
        page.locator("#refresh-browser-session").click()
        expect(page.locator("#browser-session-status")).to_have_attribute("data-state", expected_state)
        assert not history, "Opening/refreshing readiness must not import or send history GETs"
        if ready:
            page.locator("#check-auth").click()
            expect(page.locator("#status")).to_contain_text("Sign-in check failed")
            assert not history, "Native discovery must not automatically enter the request layer"
            page.locator("#import-browser-session").click()
            expect(page.locator("#status")).to_contain_text("Sign-in check passed", timeout=15000)
            assert history == ["GetChats", "GetConversation"]
        elif case == "wrong-resource":
            page.locator("#import-browser-session").click()
            expect(page.locator("#status")).to_contain_text("Browser session could not be used")
            assert not history, "A Graph token must not authorize Substrate history"
        if case == "csp-blocked":
            assert page.evaluate("window.__isc4FixtureBlocked===true")
            assert not host_requests and not history, "CSP rejection must not reroute credential requests"
        expected_host_count = 1 if case in ("fetch-jwt", "xhr-cloud-jwt", "wrong-resource") else 0
        assert len(host_requests) == expected_host_count
        assert len(sockets) == (1 if case == "socket-jwe" else 0)
        page.locator("#diagnostics").click()
        diagnostic = page.locator("#preview-content").inner_text()
        state_text = page.locator("#browser-session-status").inner_text()
        with page.expect_download() as received:
            page.locator("#download-logs").click()
        log_path = OUT / (case + ".fetch-log.json")
        received.value.save_as(log_path)
        log_text = log_path.read_text(encoding="utf-8")
        for secret in (token, OID, TID, "PRIVATE_USERSCRIPT_MESSAGE"):
            assert secret not in diagnostic and secret not in state_text and secret not in log_text, "Sensitive fixture values escaped diagnostics/status/logs"
        assert page.evaluate("JSON.stringify({local:{...localStorage},session:{...sessionStorage}})") == before
        assert not page.evaluate("window.__isc4UserScriptViolations.filter(directive=>directive.startsWith('style')||directive.startsWith('script')||directive.startsWith('require-trusted-types'))")
        assert not errors, "Unexpected page execution error"
        assert not unexpected, "Unexpected external request"
        page.screenshot(path=str(OUT / (case + ".png")))
        return {"case": case, "host": host, "state": expected_state, "historyGETs": len(history), "hostRequests": len(host_requests),
                "sockets": len(sockets), "strictCSP": True, "trustedTypes": True, "storageUnchanged": True,
                "secretsInStatusDiagnosticsLogs": False, "outcome": "PASS"}
    finally:
        context.close()


def main():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "// @version      " + VERSION in source, "Build the current generated userscript before testing"
    assert "// @noframes" in source and "// @run-at       document-start" in source
    OUT.mkdir(parents=True, exist_ok=True)
    checks = [("waiting", HOSTS[1]), ("fetch-jwt", HOSTS[0]), ("xhr-cloud-jwt", HOSTS[1]),
              ("cache-jwt", HOSTS[2]), ("socket-jwe", HOSTS[3]), ("wrong-resource", HOSTS[4]),
              ("csp-blocked", HOSTS[1]), ("top-only", HOSTS[0])]
    with sync_playwright() as p:
        browser = p.chromium.launch(channel=CHANNEL, headless=True)
        try:
            results = [run_case(browser, source, case, host) for case, host in checks]
            report = {"version": VERSION, "browser": {"channel": CHANNEL, "version": browser.version},
                      "userscriptSHA256": hashlib.sha256(source.encode()).hexdigest(),
                      "scope": "Generated userscript runtime at document_start in disposable synthetic top-level M365 pages; no Tampermonkey installation or live tenant", "results": results}
        finally:
            browser.close()
    (OUT / "results.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(f"PASS: {len(results)} shipped userscript runtime checks in {CHANNEL} {report['browser']['version']}; synthetic fixtures only; manager installation not tested.")


if __name__ == "__main__":
    main()
