"""Exercise the one-page file picker and model review against a temporary shared root."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook
from playwright.sync_api import expect, sync_playwright

from browser_rules_check import fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from product_profiles import read


SOURCE = '尊界 V800/V680 2026款'
TARGET = '尊界 V680&V800 2026款'


def onepage(path, details):
    book = Workbook()
    sheet = book.active
    sheet.title = '权益一页纸'
    sheet['B2'], sheet['D2'] = '品牌', '尊界'
    sheet['B3'], sheet['D3'] = '车型', 'V680&V800'
    sheet['B4'], sheet['D4'] = '代际名', 'V800/V680 2026款'
    for row in (2, 3, 4):
        sheet.merge_cells(f'B{row}:C{row}')
    sheet['B9'], sheet['C9'], sheet['D9'] = '明补', '选配金', details
    sheet.merge_cells('B9:B13')
    other = book.copy_worksheet(sheet)
    other['D9'] = '历史页不应导入'
    book.active = other
    book.save(path)
    book.close()


def upload_button(page):
    panel = page.locator('#data-tools-panel')
    if not panel.is_visible():
        page.locator('#data-tools').click()
    expect(panel).to_be_visible()
    return panel.get_by_role('button', name='导入权益一页纸', exact=True)


def choose_file(page, path):
    button = upload_button(page)
    expect(button).to_be_in_viewport()
    with page.expect_file_chooser() as chooser:
        button.click()
    chooser.value.set_files(path)
    expect(page.locator('#dialog')).to_be_visible()
    expect(page.locator('#dialog-body')).to_contain_text(path.name)
    expect(page.locator('#confirm')).to_have_text('导入草稿')
    expect(page.locator('#confirm')).to_be_in_viewport()
    assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')


def check_upload(browser, directory, width):
    root = Path(directory)
    archive = root / 'shared' / '权益'
    archive.mkdir(parents=True)
    existing = archive / '权益一页纸 2026.11.1-11.30.xlsx'
    onepage(existing, '目录存档不应自动导入')
    original = existing.read_bytes()
    selected = root / '【权益一页纸】测试12月周期（2026.12.1-2027.1.4）2C权益部署-11.30.xlsx'
    onepage(selected, '跨年选配权益')
    raw = selected.read_bytes()
    invalid = root / '权益一页纸 2026.12.1-2027.1.4 无内容.xlsx'
    onepage(invalid, '/')
    viewport = {'width': width, 'height': 844}

    with isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        campaign.save(0, [dict(sheet='阶段汇总', row=2, col=1, value=TARGET)], '验收', publish=True)
        before = read(campaign.connect)
        assert not before['draft']['benefits']
        page = browser.new_page(viewport=viewport)
        page.goto(url)
        ready(page)
        fill_owner(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        expect(page.locator('#dialog')).to_be_hidden()
        assert read(campaign.connect) == before
        page.locator('[data-view=schedule]').click()
        ready(page)

        choose_file(page, selected)
        page.locator('#cancel').click()
        expect(page.locator('#dialog')).to_be_hidden()
        assert read(campaign.connect) == before
        assert not (archive / selected.name).exists()

        choose_file(page, invalid)
        page.locator('#confirm').click()
        ready(page)
        expect(page.locator('#dialog-error, #error-notice').filter(has_text='权益').first).to_be_visible()
        assert read(campaign.connect) == before
        assert not (archive / invalid.name).exists()
        if page.locator('#dialog').is_visible():
            page.locator('#cancel').click()

        choose_file(page, selected)
        page.locator('#confirm').click()
        ready(page)
        expect(page.locator('[data-view=benefits]')).to_have_attribute('aria-pressed', 'true')
        review = page.get_by_role('dialog', name='确认购车权益车型匹配')
        expect(review).to_contain_text(SOURCE)
        expect(review.get_by_role('combobox')).to_have_value(TARGET)
        assert (archive / selected.name).read_bytes() == raw
        assert existing.read_bytes() == original
        imported = read(campaign.connect)
        row, = imported['draft']['benefits']
        assert (row['model'], row['details'], row['start'], row['end']) == (
            SOURCE, '跨年选配权益', '2026-12-01', '2027-01-04')
        assert imported['published'] == before['published']

        page.locator('#confirm').click()
        ready(page)
        expect(review).to_be_hidden()
        all_dates = page.get_by_label('全部日期')
        if not all_dates.is_checked():
            all_dates.click()
        group = page.locator('tbody').filter(has=page.get_by_role('rowheader', name=TARGET, exact=True))
        expect(group).to_contain_text('跨年选配权益')
        expect(page.get_by_role('rowheader', name=SOURCE, exact=True)).to_have_count(0)
        page.locator('#save').click()
        ready(page)
        saved = read(campaign.connect)
        assert saved['draft']['benefits'] == [dict(row, model=TARGET)]
        assert saved['draft']['benefitModelMatches'][SOURCE] == TARGET
        assert saved['published'] == before['published']
        page.close()

    with isolated_server(directory, readonly=True) as (url, store, *_):
        viewer = browser.new_page(viewport=viewport)
        viewer.goto(url)
        ready(viewer)
        button = upload_button(viewer)
        if button.is_visible():
            expect(button).to_be_disabled()
        assert read(CampaignStore(store.root).connect) == saved
        viewer.close()


if __name__ == '__main__':
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel='msedge')
        for width in (1440, 390):
            with TemporaryDirectory() as directory, patch.dict(
                    os.environ, SHARED_DATA_ROOT=str(Path(directory) / 'shared')):
                check_upload(browser, directory, width)
        browser.close()
    print('One-page benefits upload, archive, draft, matching and readonly checks passed.')
