"""Verify a saved campaign whose schedule and progress use different generation names."""
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from playwright.sync_api import expect, sync_playwright

from browser_campaign import confirm, report_cell, report_row, tab, view
from browser_rules_check import fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from shared_rules import empty_rules
from product_profiles import save as save_profiles
from stage_workbook import (apply_edits, empty_workbook)
from tests.workbook_fixture import export_workbook, seed_saved_workbook


ORIGINAL = '智界RX 2027款'
STANDARD = '智界 RX 2027款'
ALIAS = 'RX 发布旧称'
STAGE = '首发'
METRIC = '小订期退订进度'


def seed_previous_edition(directory):
    campaign = CampaignStore(directory / 'data')
    edits = [dict(sheet='阶段汇总', row=2, col=col, value=value)
             for col, value in [(1, ORIGINAL), (2, STAGE), (9, '2026-11-01'), (10, '2026-11-03')]]
    edits.append(dict(sheet=METRIC, model=STANDARD, secondary=STAGE, day=1, value=7))
    original = export_workbook(apply_edits(empty_workbook(), edits))
    draft = seed_saved_workbook(campaign, original)
    campaign.save(draft['revision'], [], '首次发布', publish=True)
    benefits = [dict(id='prior-benefit', model=ORIGINAL, version='版本一', start='2026-01-01',
                     end='', details='发布时已登记的权益')]
    save_profiles(campaign.connect, {'benefits':benefits, 'rivals':[]}, 0, '首次发布', True)


def check_benefit_exports(page):
    view(page, 'benefits')
    row = page.locator('#content .profile-table tbody tr')
    expect(row).to_have_count(1)
    expect(row.get_by_role('rowheader')).to_have_text(STANDARD)
    page.get_by_role('searchbox').fill(ALIAS)
    expect(row).to_contain_text('发布时已登记的权益')
    page.locator('#model').select_option(STANDARD)
    expect(row).to_have_count(1)
    for edition, label in [('editor', STANDARD), ('draft', STANDARD), ('published', ORIGINAL)]:
        page.locator('#export').click()
        dialog = page.get_by_role('dialog')
        dialog.locator('[name=source]').select_option(edition)
        dialog.locator('summary').click()
        expect(dialog.get_by_role('checkbox')).to_have_count(1)
        dialog.get_by_label(label, exact=True).check()
        with page.expect_download() as received:
            confirm(page)
        with received.value.path().open('rb') as stream:
            book = load_workbook(stream, read_only=True)
            try:
                assert list(book['购车权益'].values)[1:] == [(label,'版本一','2026-01-01',None,'发布时已登记的权益',None,'prior-benefit')]
            finally:
                book.close()
    page.locator('#model').select_option('')
    view(page, 'schedule')


def check(browser, directory):
    seed_previous_edition(directory)
    data = empty_rules()
    data['gen_names'] = [dict(id=key,source=key,target=STANDARD) for key in (ORIGINAL, ALIAS)]
    with isolated_server(directory, data=data) as (url, *_):
        page = browser.new_page(viewport={'width':1440,'height':900})
        page.goto(url)
        ready(page)
        fill_owner(page)
        names = page.locator('#content .identity-name')
        expect(names).to_have_text([STANDARD])
        check_benefit_exports(page)
        search = page.get_by_role('searchbox')
        search.fill(ALIAS)
        expect(names).to_have_text([STANDARD])
        search.fill('')
        tab(page, 'reporting')
        view(page, 'businessTotals')
        all_rows = page.locator('.report-matrix tbody tr[data-model]')
        row = report_row(page, STANDARD, STAGE)
        expect(all_rows).to_have_count(1)
        expect(row).to_contain_text(STANDARD)
        view(page, 'smallOrderCancellations')
        expect(all_rows).to_have_count(1)
        expect(report_cell(row, 'D1')).to_have_text('7')
        page.set_viewport_size({'width':390,'height':844})
        expect(row.locator('.report-name')).to_have_text(STANDARD)
        expect(report_cell(row, 'D1')).to_be_in_viewport()
        page.locator('.mobile-filter-toggle').click()
        for name in (ORIGINAL, ALIAS):
            search.fill(name)
            expect(report_cell(row, 'D1')).to_have_text('7')
        page.locator('.mobile-filter-toggle').click()
        for day, value in [(2,0), (3,11)]:
            report_cell(row, f'D{day}').click()
            page.locator('[name=amount]').fill(str(value))
            confirm(page)
        page.locator('#save').click()
        ready(page)
        expect(page.locator('#save')).to_be_disabled()
        page.reload()
        ready(page)
        expect(names).to_have_text([STANDARD])
        tab(page, 'reporting')
        view(page, 'smallOrderCancellations')
        expect(all_rows).to_have_count(1)
        for day, value in [(1,7), (2,0), (3,11)]:
            expect(report_cell(row, f'D{day}')).to_have_text(str(value))
        page.close()


if __name__ == '__main__':
    with sync_playwright() as pw, TemporaryDirectory() as tmp:
        browser = pw.chromium.launch(channel='msedge')
        check(browser, Path(tmp))
        browser.close()
    print('Generation display names: schedule, summary, progress, alias search, cell edits and reload passed.')
