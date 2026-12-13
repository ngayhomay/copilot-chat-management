# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
"""Offline account warning regression. Run with uv run tests/account_warning_ui.py [--channel msedge]."""
import argparse
from pathlib import Path

from playwright.sync_api import expect, sync_playwright

ORIGIN = "https://account-warning.invalid/"
SRC = Path(__file__).resolve().parents[1] / "src"
MODULES = {
    ORIGIN + name: SRC / name for name in (
        "export-ui.js", "metadata.js", "archive-core.js", "document.js", "data.js",
        "export/markdown.js", "report-core.js", "delete-core.js", "quick-prune-core.js", "selection.js",
    )
}
HTML = """<!doctype html><meta charset="utf-8"><link rel="icon" href="data:,">
<script type="module">
import { installExportUI } from './export-ui.js';
window.unexpectedCalls = [];
window.statusChecks = 0;
window.localState = 'account-unverified';
installExportUI(new Proxy({
  browserSessionStatus() {
    window.statusChecks++;
    if (window.localState === 'throw') throw new Error('synthetic internal detail');
    return {state: window.localState};
  },
  getListProfile: () => 'auto',
  getSummaries: () => [],
  subscribe(listener) { window.notifyAccountChange = () => listener({type: 'account-change'}); }
}, {
  get(target, key) {
    if (Object.hasOwn(target, key)) return target[key];
    return () => {
      window.unexpectedCalls.push(String(key));
      throw new Error('Unexpected core call ' + String(key));
    };
  }
}));
</script>"""


def check_warning(page, errors, state="account-unverified"):
    warning = page.locator("#browser-session-status")
    expect(warning).to_be_visible()
    expect(warning).to_have_attribute("data-state", state)
    expect(warning).not_to_have_text("")
    expect(page.locator("#status")).not_to_contain_text("Browser session could not be used")
    for name in ("import-browser-session", "load-history", "check-auth", "prune-all", "delete-selected"):
        expect(page.locator(f"#{name}")).to_be_disabled()
    for name in ("refresh-browser-session", "import-button"):
        expect(page.locator(f"#{name}")).to_be_enabled()
    calls = page.evaluate("window.unexpectedCalls")
    assert not calls, calls
    assert not errors, errors


def run(channel):
    errors = []

    def serve(route):
        request = route.request
        if request.url == ORIGIN and request.resource_type == "document":
            route.fulfill(content_type="text/html", body=HTML)
        elif request.url in MODULES and request.resource_type == "script":
            route.fulfill(content_type="text/javascript", body=MODULES[request.url].read_bytes())
        else:
            errors.append(f"Unexpected {request.resource_type} request")
            route.abort()

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True, channel=channel)
        context = browser.new_context(offline=True, service_workers="block")
        context.route("**/*", serve)
        page = context.new_page()
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.set_default_timeout(5000)
        page.goto(ORIGIN)
        page.locator("#open-exporter").click()
        check_warning(page, errors)
        expect(page.locator("#status")).to_be_hidden()
        expect(page.locator("#refresh-browser-session")).to_be_focused()
        expect(page.locator("#export-visible")).to_be_disabled()
        # A delayed event must not trigger the disabled action.
        page.locator("#import-browser-session").dispatch_event("click")
        before = page.evaluate("window.statusChecks")
        page.locator("#refresh-browser-session").click()
        assert page.evaluate("window.statusChecks") > before
        check_warning(page, errors)
        page.locator("#archive-tab").click()
        expect(page.locator("#archive-tab")).to_have_attribute("aria-selected", "true")
        page.locator("#import-files").set_input_files({
            "name": "example.json", "mimeType": "application/json",
            "buffer": b'{"conversationId":"sample","chatName":"Local example","messages":[{"text":"Offline sample"}]}',
        })
        expect(page.locator("#chat-rows")).to_contain_text("Local example")
        expect(page.locator("#export-visible")).to_be_enabled()
        page.get_by_role("button", name="Local example").click()
        expect(page.locator("#preview-content")).to_contain_text("Offline sample")
        check_warning(page, errors)
        page.locator("#close-exporter").click()
        expect(page.locator("#browser-session-status")).to_be_hidden()
        page.locator("#open-exporter").click()
        expect(page.locator("#archive-tab")).to_have_attribute("aria-selected", "true")
        for value, expected in [("throw", "unavailable"), ("unknown", "unavailable"),
                                ("account-mismatch", "account-mismatch")]:
            page.evaluate("value => window.localState = value", value)
            page.locator("#refresh-browser-session").click()
            check_warning(page, errors, expected)
            expect(page.locator("#browser-session-status")).not_to_contain_text("synthetic internal detail")
        page.evaluate("window.notifyAccountChange()")
        expect(page.locator("#chat-rows")).to_contain_text("Local example")
        expect(page.locator("#preview-content")).to_be_visible()
        expect(page.locator("#preview-content")).to_contain_text("Offline sample")
        expect(page.locator("#status")).to_contain_text("Opened 1/1")
        check_warning(page, errors)
        browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--channel", choices=("chromium", "msedge"))
    run(parser.parse_args().channel)
    print("PASS account-unverified warning and local controls")
