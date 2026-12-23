"""Use one schedule editor for both draft edits and selective date publication."""
from tempfile import TemporaryDirectory
from playwright.sync_api import expect, sync_playwright

from browser_rules_check import isolated_server, ready
from campaign_store import CampaignStore
from stage_workbook import SUMMARY


def check(browser, width):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, catalog, *_):
        store = CampaignStore(catalog.root)
        cells = {1: '示例 2026款', 2: '首发', 3: '中型', 9: '2026-08-10', 10: '2026-08-20',
                 11: '2026-08-20', 12: '2026-08-31'}
        store.save(0, [dict(sheet=SUMMARY, row=2, col=k, value=v) for k, v in cells.items()], '甲', publish=True)
        page = browser.new_page(viewport={'width': width, 'height': 860})
        page.set_default_timeout(6000)
        errors = []
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.goto(url)
        ready(page)
        expect(page.locator('#owner')).to_have_value('')
        assert not page.locator('link[href$="timing.css"]').count()
        row = page.locator('.schedule-list .operation')
        expect(row.locator('button')).to_have_text(['编辑'])
        edit = row.get_by_role('button', name='编辑')
        dialog = page.locator('#dialog')
        panel = dialog.locator('.timing-publication')
        action = panel.locator('button')

        def field(index):
            return dialog.locator(f'[name=f{index}]')

        edit.click()
        expect(panel).to_be_hidden()
        for i in range(30, 34):
            expect(field(i)).to_be_visible()
        field(10).fill('2026-08-21')
        field(9).fill('2026-08-23')
        expect(field(10)).to_have_value('2026-08-24')
        field(9).fill('9999-12-31')
        assert not field(9).evaluate('f=>f.validity.valid')
        field(9).fill('2026-08-23')
        field(10).fill('2026-08-23')
        field(9).fill('2026-08-20')
        expect(field(10)).to_have_value('2026-08-20')
        field(2).fill('大型')
        field(30).fill('2026-08-01')
        expect(field(31)).to_have_value('2026-08-10')
        field(32).fill('2026-08-23')
        expect(panel).to_be_visible()
        expect(panel.locator('select')).to_be_visible()
        expect(panel.locator('select')).to_have_value('small')
        action.click()
        expect(action).to_have_text('确认发布')
        expect(panel).to_contain_text('2026-09-03')
        field(32).fill('2026-08-24')
        expect(action).to_have_text('核对变更')
        action.click()
        expect(panel).to_contain_text('2026-09-04')
        owner = panel.locator('#write-owner')
        expect(owner).to_be_visible()
        action.click()
        expect(owner).to_be_focused()
        owner.fill('验收')
        expect(action).to_have_text('确认发布')
        assert dialog.evaluate('d=>d.scrollWidth<=d.clientWidth')
        assert panel.evaluate('p=>p.scrollWidth<=p.clientWidth')
        action.click()
        ready(page)
        expect(dialog).to_be_visible()
        published = store.published()['sheets'][0]['rows'][1]
        assert published[2] == '中型' and published[8:12] == [
            '2026-08-10', '2026-08-24', '2026-08-24', '2026-09-04']
        expect(field(2)).to_have_value('大型')
        expect(field(30)).to_have_value('2026-08-01')
        expect(panel.locator('select')).to_be_hidden()
        expect(panel.locator('strong')).to_contain_text('盲订时间')
        dialog.locator('#confirm').click()
        ready(page)
        expect(dialog).to_be_hidden()
        expect(page.locator('#save')).to_be_enabled()
        edit.click()
        expect(panel.locator('#write-owner')).to_have_count(0)
        expect(panel.locator('select')).to_have_value('blind')
        action.click()
        expect(panel).to_contain_text('2026-08-01')
        action.click()
        ready(page)
        expect(dialog).to_be_hidden()
        assert store.published()['sheets'][0]['rows'][1][8] == '2026-08-01'
        expect(page.locator('#save')).to_be_enabled()
        page.locator('#save').click()
        ready(page)
        assert store.get()['sheets'][0]['rows'][1][2] == '大型'
        assert store.published()['sheets'][0]['rows'][1][2] == '中型'
        edit.click()
        expect(panel).to_be_hidden()
        field(33).fill('2026-09-07')
        action.click()
        expect(panel).to_contain_text('2026-09-07')
        action.click()
        ready(page)
        expect(dialog).to_be_hidden()
        assert store.published()['sheets'][0]['rows'][1][11] == '2026-09-07'
        assert store.get()['sheets'][0]['rows'][1][2] == '大型'
        edit.click()
        field(32).fill('')
        field(33).fill('')
        panel.locator('select').select_option('all')
        action.click()
        expect(panel).to_contain_text('2026-08-31')
        action.click()
        ready(page)
        expect(dialog).to_be_hidden()
        assert store.published()['sheets'][0]['rows'][1][9:12] == [
            '2026-08-20', '2026-08-20', '2026-08-31']
        page.route('**/api/campaign/timing', lambda r: r.fulfill(status=502, content_type='text/html', body='<h1>gateway</h1>'))
        edit.click()
        field(32).fill('2026-08-25')
        action.click()
        expect(dialog.locator('#dialog-error')).to_contain_text('HTTP 502')
        expect(field(32)).to_have_value('2026-08-25')
        assert not errors, errors
        page.close()


if __name__ == '__main__':
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel='msedge', headless=True)
        for width in (1460, 390):
            check(browser, width)
        browser.close()
    print('Schedule editor publication checks passed.')
