# /// script
# requires-python = ">=3.12"
# dependencies = ["playwright==1.58.0"]
# ///
# How to run: uv run tests/visual_check.py
"""Capture real bundled UI using synthetic API fixtures, never a tenant session."""
import json
import os
from browser_checks import Site, OUT, expect, sync_playwright


def main() -> None:
    captures = []
    with sync_playwright() as playwright:
        options = {'headless': True}
        if os.environ.get('CHROMIUM_EXECUTABLE'):
            options['executable_path'] = os.environ['CHROMIUM_EXECUTABLE']
        browser = playwright.chromium.launch(**options)
        for width in (390, 1440):
            for theme in ('light', 'dark'):
                site = Site(browser)
                site.page.set_viewport_size({'width': width, 'height': 1000})
                site.page.emulate_media(color_scheme=theme)
                site.open()
                for state in ('history', 'prune', 'selected-review', 'archive'):
                    if state == 'prune':
                        site.page.locator('#prune-all').click()
                        site.phase('awaiting-accept')
                        expect(site.page.locator('#prune-accept')).to_be_enabled()
                    if state == 'selected-review':
                        site.close_review()
                        site.start_delete(2)
                        expect(site.page.locator('#delete-confirm-first')).to_be_disabled()
                    if state == 'archive':
                        site.close_review()
                        site.page.locator('#archive-tab').click()
                        expect(site.page.locator('#delete-selected')).to_be_disabled()
                    site.page.locator('#close-exporter').scroll_into_view_if_needed()
                    path = OUT / f'visual-{width}-{theme}-{state}.png'
                    site.page.screenshot(path=str(path), full_page=True)
                    metrics = site.page.evaluate('''() => {
                        const shadow = document.getElementById('m365ce-backup-root').shadowRoot;
                        const panel = shadow.querySelector('.panel');
                        return {viewport: innerWidth, panelWidth: panel.getBoundingClientRect().width,
                            horizontalOverflow: document.documentElement.scrollWidth > innerWidth,
                            scrolling: [...shadow.querySelectorAll('*')].filter(el =>
                                /auto|scroll/.test(getComputedStyle(el).overflowY) && el.scrollHeight > el.clientHeight)
                                .map(el => el.id || el.className)};
                    }''')
                    if state == 'selected-review':
                        expect(site.page.locator('[data-review-records]')).to_be_in_viewport()
                        expect(site.page.locator('[data-approve-delete]')).to_be_in_viewport()
                    if metrics['horizontalOverflow'] or metrics['panelWidth'] > width:
                        raise AssertionError(f'Viewport overflow: {width} {theme} {state}: {metrics}')
                    captures.append({'path': path.name, 'state': state, 'theme': theme, **metrics})
                assert not site.posts(), 'Visual capture must never dispatch a delete.'
                site.good()
                site.close()
        browser.close()
    (OUT / 'visual-results.json').write_text(json.dumps(captures, indent=2), encoding='utf-8')
    print(f'PASS: {len(captures)} captures; no page overflow, page errors or delete requests.')


if __name__ == '__main__':
    main()
