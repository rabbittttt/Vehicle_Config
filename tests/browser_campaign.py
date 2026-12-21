"""Browser acceptance for separated configuration, rule and daily reporting views."""
from datetime import datetime, timedelta, timezone
from io import BytesIO
import json
from urllib.parse import quote
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from playwright.sync_api import expect, sync_playwright

from browser_rules_check import fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from stage_workbook import (BACKFILLED, SUMMARY_FIELDS, apply_edits, empty_workbook)
from tests.workbook_fixture import seed_saved_workbook, export_workbook


def confirm(page):
    page.locator('#confirm').click()
    ready(page)
    expect(page.locator('#dialog')).to_be_hidden()


def tab(page, name):
    page.locator(f'header nav [data-tab="{name}"]').click()
    ready(page)


def view(page, name):
    page.locator(f'[data-view="{name}"]').click()
    ready(page)


def check_draft_status_everywhere(page, expected):
    status = page.locator('footer #status')
    for name in ('history', 'generation', 'options', 'reporting', 'schedule'):
        tab(page, name)
        expect(status).to_be_visible()
        expect(status).to_have_text(expected)


def action(page, kind):
    return page.locator(f'[data-campaign-action="{kind}"]')


def report_row(page, model, secondary=None):
    stage = f'[data-secondary="{secondary}"]' if secondary is not None else ''
    return page.locator(f'.report-matrix tbody tr[data-model="{model}"]{stage}')


def report_cell(row, key):
    return row.locator(f'[data-campaign-action=report-cell][data-key="{key}"]')


def legacy_file(model):
    fields = {1: model, 2: '纯电版', 3: '中型', 4: '纯电', 5: '标准发布',
              9: '2026-11-01', 10: '2026-11-02', 16: 160, 17: 60, 19: 77,
              20: 20, 22: 5, 26: 40, 28: 30}
    edits = [{'sheet': '阶段汇总', 'row': 2, 'col': col, 'value': value}
             for col, value in fields.items() if col not in BACKFILLED]
    edits.append({'sheet': '小转大进度', 'model': model, 'secondary': '纯电版',
                  'section': 1, 'day': 1, 'value': 6})
    book = load_workbook(BytesIO(export_workbook(apply_edits(empty_workbook(), edits))))
    # Keep independent summary overrides; daily progress percentages come from quantities.
    summary = book['阶段汇总']
    for col in BACKFILLED:
        summary.cell(2, col, fields[col])
    summary['F1'], summary['F2'] = '小订发布时间', '上午'
    summary['X2'], summary['Y2'], summary['AA2'] = 91, .59, .46
    curve = book['小转大进度']
    d1 = next(cell.column for cell in curve[1] if cell.value == 'D1')
    # A legacy sheet had a separate rate block below the quantity block.
    curve.append([cell.value for cell in curve[1]])
    curve.append([model])
    curve.cell(curve.max_row, d1).value = '=1/0'
    summary.title = '车型汇总'
    book['小订进度'].title = '小订by天'
    history = book.create_sheet('小订进度')
    for value in (63, .37):
        history.append(['代际名', 'D1', '二级代际名'])
        history.append([model, value, '纯电版'])
    history['B2'] = '#REF!'
    output = BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()


def download(page):
    with page.expect_download() as received:
        confirm(page)
    book = load_workbook(BytesIO(Path(received.value.path()).read_bytes()), read_only=True, data_only=True)
    try:
        return {sheet.title: list(sheet.values) for sheet in book}
    finally:
        book.close()


def check_configuration(page):
    expect(page.locator('[data-tab=schedule]')).to_have_attribute('aria-current', 'page')
    expect(page.locator('#view-tabs button')).to_have_text(['车型与日程','购车权益','营销事件','竞品车型','渠道门店数'])
    expect(page.locator('#content thead th')).to_have_text(['车型与阶段', '车型资料', '发布信息', '小订期', '首销期', '操作'])
    row = page.locator('#content tbody tr')
    for value in ['历史车型', '纯电版', '中型', '纯电', '标准发布', '2026-11-01']:
        expect(row).to_contain_text(value, use_inner_text=True)
    expect(page.locator('header nav [data-tab=models], header nav [data-tab=matrix], [data-view=versions]')).to_have_count(0)
    expect(page.locator('#content')).not_to_contain_text('总大定')
    action(page, 'stage').click()
    expect(page.get_by_label('代际名', exact=True)).to_have_value('历史车型')
    expect(page.locator('#dialog [name=f18]')).to_have_count(0)
    page.get_by_label('产品档位').fill('中大型')
    page.get_by_label('价格档位').fill('25–30万')
    period = page.get_by_label('小订发布时段', exact=True)
    expect(period).to_have_value('上午')
    assert period.evaluate('el => Array.from(el.list.options, option => option.value)') == ['上午', '下午', '晚上']
    period.fill('晚上')
    expect(page.get_by_label('小订开始日期', exact=True)).to_have_value('2026-11-01')
    page.get_by_label('小订结束日期').fill('2026-11-03')
    confirm(page)
    expect(row).to_contain_text('中大型', use_inner_text=True)
    expect(row).to_contain_text('25–30万', use_inner_text=True)
    expect(row).to_contain_text('晚上', use_inner_text=True)
    search = page.get_by_role('searchbox')
    search.fill('不存在的车型')
    expect(row).to_have_count(0)
    for query in ['中大型', '25–30万', '2026-11-03']:
        search.fill(query)
        expect(row).to_contain_text('历史车型')
    search.fill('')
    action(page, 'stage').click()
    expect(page.locator('label').filter(has_text='小订天数').locator('output')).to_have_text('3')
    page.locator('#cancel').click()
    page.locator('#save').click()
    page.get_by_label('本次维护人', exact=True).fill('本机验收')
    confirm(page)
    ready(page)
    page.locator('#export').click()
    ready(page)
    expect(page.locator('[name=sheets], [name=dateFrom]')).to_have_count(0)
    sheets = download(page)
    assert list(sheets) == ['车型与日程','购车权益','营销事件','竞品车型','渠道门店数']
    headers, row = sheets['车型与日程']
    assert list(headers) == SUMMARY_FIELDS[:15] + SUMMARY_FIELDS[30:34], headers
    assert row[14] == '25–30万'
    assert headers[5] == '小订发布时段' and row[5] == '晚上'
    assert row[2] == '中大型' and row[12] == 3


def check_summary_layout(page):
    priority = page.locator('#report-priority').bounding_box()
    fill = action(page, 'order-analysis').bounding_box()
    expect(action(page, 'batch')).to_have_count(0)
    assert priority and fill and fill['x'] >= priority['x'] + priority['width']
    assert priority['y'] < fill['y'] + fill['height'] and fill['y'] < priority['y'] + priority['height']
    grid = page.locator('.campaign-totals')
    assert grid.evaluate('''el => {
        const row = el.querySelector('tbody tr'), [first, last] = [row.cells[0], row.lastElementChild];
        const before = first.getBoundingClientRect().left, right = last.getBoundingClientRect().right;
        el.scrollLeft = el.scrollWidth;
        const finalRate = row.cells[row.cells.length-2].getBoundingClientRect();
        const ok = Math.abs(first.getBoundingClientRect().left-before)<1 &&
            Math.abs(last.getBoundingClientRect().right-right)<1 &&
            finalRate.right <= last.getBoundingClientRect().left+1 &&
            finalRate.left >= first.getBoundingClientRect().right-1;
        el.scrollLeft = 0;
        return ok && document.documentElement.scrollWidth <= innerWidth;
    }''')
    expect(grid).not_to_contain_text('手动填报')
    expect(grid.locator('thead')).not_to_contain_text('只读')
    assert grid.locator('tbody tr').first.evaluate("""row=>{
        const gray=getComputedStyle(row.querySelector('.summary-rate')).backgroundColor;
        const totals=row.querySelectorAll('.summary-readonly');
        return totals.length===5 && [...totals].every(cell=>getComputedStyle(cell).backgroundColor===gray)
            && [...row.querySelectorAll('.summary-input')].every(cell=>getComputedStyle(cell).backgroundColor!==gray);
    }""")


def check_stage_summary(page):
    expect(page.locator('#content')).not_to_contain_text('小订待转单')
    check_summary_layout(page)
    metrics = ['总小订','总小转大','总直接大定','总大定','小订及首销期退订总数','首销期留存大定','首销期锁单']
    expect(page.locator('.campaign-totals thead th:is(.summary-readonly,.summary-input)')).to_have_text(metrics)
    rate_labels = ['小订转化率', '直接大定占比', '小订退订占比', '留存大定率', '留存大定到锁单率', '大定到锁单率']
    expect(page.locator('.campaign-totals th.summary-rate')).to_have_text(rate_labels)
    cells = page.locator('.campaign-totals td.summary-rate')
    expect(cells).to_have_text(['37.50%', '25.97%', '3.13%', '51.95%', '75.00%', '38.96%'])
    expect(cells.locator('input')).to_have_count(0)
    page.locator('#search').fill('37.50%')
    expect(cells).to_have_count(6)
    page.locator('#search').fill('')
    action(page, 'totals').click()
    dialog = page.locator('#dialog')
    expect(dialog.get_by_role('heading')).to_contain_text('阶段汇总')
    expect(dialog.locator('input[type=number]')).to_have_count(2)
    expect(dialog).not_to_contain_text('手动填报')
    expect(dialog).not_to_contain_text('只读')
    for metric in metrics:
        expect(dialog.get_by_label(metric, exact=True)).to_be_visible()
    expect(dialog).not_to_contain_text('小订待转单')
    rates = dialog.locator('details').filter(has=page.locator('summary', has_text='查看比例'))
    toggle = rates.locator('summary')
    expect(toggle).to_be_visible()
    assert not rates.evaluate('el => el.open')
    toggle.click()
    for rate in rate_labels:
        expect(rates.get_by_text(rate, exact=True)).to_be_visible()
    expect(rates.locator('input')).to_have_count(0)
    net_rate = rates.locator('div').filter(has=page.get_by_text('留存大定率', exact=True))
    expect(net_rate.locator('output')).to_have_text('51.948052%')
    expect(net_rate).to_contain_text('首销期留存大定 40 ÷ 总大定 77')
    for rate, formula in [('留存大定到锁单率', '首销期锁单 30 ÷ 首销期留存大定 40'),
                          ('大定到锁单率', '首销期锁单 30 ÷ 总大定 77')]:
        entry = rates.locator('div').filter(has=page.get_by_text(rate, exact=True))
        expect(entry).to_contain_text(formula)
    toggle.click()
    gross = page.get_by_label('总大定', exact=True)
    direct = page.get_by_label('总直接大定', exact=True)
    expect(gross).to_have_text('77')
    expect(direct).to_have_text('20')
    expect(dialog.locator('output[aria-label="总小订"]')).to_have_text('160')
    expect(dialog.locator('output[aria-label="总小转大"]')).to_have_text('60')
    page.get_by_label('首销期锁单', exact=True).fill('32')
    confirm(page)
    expect(page.locator('.campaign-totals tbody').get_by_role('cell', name='32', exact=True)).to_be_visible()
    expect(cells.nth(4)).to_have_text('80.00%')
    expect(cells.nth(5)).to_have_text('41.56%')


def edit_day(page, day, value):
    page.locator(f'[data-campaign-action=report-cell][data-key=D{day}]').click()
    page.locator('[name=amount]').fill(str(value))
    confirm(page)


def check_quantity_progress(page):
    expect(page.get_by_label('分组', exact=True)).to_have_count(0)
    view(page, 'conversions')
    edit_day(page, 1, 8)
    edit_day(page, 2, 0)
    action(page, 'report-detail').click()
    dialog = page.get_by_role('dialog')
    expect(dialog.get_by_label('D1',exact=True)).to_have_value('8')
    expect(dialog.get_by_label('小转大结束日期',exact=True)).to_have_count(0)
    expect(dialog.locator('input[type=date]')).to_have_count(0)
    page.locator('#cancel').click()
    view(page, 'directOrders')
    page.locator('[data-campaign-action=report-cell][data-key=D1]').click()
    page.get_by_label('数量', exact=True).fill('0')
    confirm(page)
    expect(page.locator('#view-tabs').get_by_role('button', name='大定进度', exact=True)).to_have_count(0)


def check_reporting(page):
    tab(page, 'reporting')
    expect(page.locator('#view-tabs button')).to_have_text([
        '阶段汇总', '小订进度', '小订期退订进度', '小转大进度', '直接大定进度', '首销期退订进度（仅小订退订）',
    ])
    expect(page.locator('[data-view=businessTotals]')).to_have_attribute('aria-pressed', 'true')
    expect(page.locator('[data-view=stageProgress]')).to_have_count(0)
    check_stage_summary(page)
    view(page, 'dailyOrders')
    expect(page.get_by_role('combobox', name='指标')).to_have_count(0)
    edit_day(page, 1, 0)
    edit_day(page, 2, 15)
    expect(page.locator('.report-matrix tbody tr')).to_have_count(1)
    row = report_row(page, '历史车型')
    expect(report_cell(row, 'D1')).to_have_text('0')
    report_cell(row, 'D2').click()
    page.get_by_label('小订量').fill('16')
    confirm(page)
    page.locator('#undo').click()
    expect(report_cell(row, 'D2')).to_have_text('15')
    page.locator('#redo').click()
    expect(report_cell(row, 'D2')).to_have_text('16')
    check_quantity_progress(page)
    page.locator('#save').click()
    ready(page)
    status = page.locator('footer:has(#notice:visible:has-text("已保存")) #status')
    expect(status).to_be_visible()
    expect(status).to_have_text('配置草稿 · 待发布')
    page.reload()
    ready(page)
    expect(page.locator('#owner')).to_have_value('本机验收')
    check_draft_status_everywhere(page, '配置草稿 · 待发布')
    tab(page, 'reporting')
    view(page, 'businessTotals')
    action(page, 'totals').click()
    expect(page.get_by_label('总大定', exact=True)).to_have_text('77')
    page.locator('#cancel').click()
    page.get_by_role('button', name='发布', exact=True).click()
    expect(page.locator('#dialog-body')).to_contain_text('车型与日程、小订首销填报')
    expect(page.locator('#dialog-body')).not_to_contain_text('代际规则、电池与选配')
    expect(page.locator('#confirm')).to_have_text('确认发布')
    confirm(page)
    expect(page.locator('#status')).to_have_text('配置草稿 · 无待发布变更')
    page.locator('#export').click()
    ready(page)
    expect(page.locator('[name=sheets]')).to_have_count(6)
    complete = download(page)
    assert len(complete) == 6 and '大定进度' not in complete
    assert '小订进度' in complete and '小订by天' not in complete
    headers, row = complete['阶段汇总']
    result = dict(zip(headers, row))
    assert '小订待转单' not in result and '净大定率' not in result
    curve = complete['小转大进度']
    assert curve[-1][curve[0].index('D1')] == 8
    page.locator('#export').click()
    ready(page)
    for box in page.locator('[name=sheets]').all():
        box.set_checked(box.input_value() == '小订进度')
    expect(page.get_by_role('group', name='小订日期范围')).to_be_visible()
    page.get_by_label('开始日期', exact=True).fill('2026-11-02')
    page.get_by_label('截止日期', exact=True).fill('2026-11-02')
    page.locator('#dialog summary').click()
    page.get_by_role('checkbox', name='纯电版').check()
    sheets = download(page)
    assert list(sheets) == ['小订进度']
    entries = sheets['小订进度']
    assert any(16 in row for row in entries)
    assert 'D2' in entries[0]
    assert all('2026-11-01' not in str(cell) for row in entries for cell in row)


def check_rule_context(page):
    tab(page, 'schedule')
    action(page, 'add-stage').click()
    page.get_by_label('代际名', exact=True).fill('验收新车型')
    page.get_by_label('留资日期', exact=True).fill('2027-02-01')
    confirm(page)
    page.locator('#save').click()
    ready(page)
    tab(page, 'generation')
    view(page, 'gen_names')
    page.locator('[data-rule-action=edit]').click()
    page.locator('[name=target]').fill('保留未保存的脚本编辑')
    confirm(page)
    tab(page, 'schedule')
    expect(page.locator('#content')).to_contain_text('验收新车型')
    action(page, 'stage').first.click()
    page.get_by_label('产品档位').fill('未保存的调整')
    confirm(page)
    tab(page, 'generation')
    page.locator('#data-tools').click()
    expect(page.locator('#campaign-import')).to_have_count(0)
    page.locator('#data-tools').click()
    tab(page, 'schedule')
    expect(page.locator('#save')).to_be_enabled()
    expect(page.locator('#content')).to_contain_text('未保存的调整')
    page.set_viewport_size({'width': 390, 'height': 844})
    tab(page, 'reporting')
    expect(page.locator('[data-view=businessTotals]')).to_be_in_viewport(ratio=0.95)
    expect(page.locator('[data-view=businessTotals]')).to_have_attribute('aria-pressed', 'true')
    view(page, 'launchCancellations')
    expect(page.locator('[data-view=launchCancellations]')).to_be_in_viewport(ratio=0.95)
    expect(action(page, 'batch')).to_have_count(0)
    view(page, 'businessTotals')
    check_summary_layout(page)
    expect(page.locator('.campaign-totals thead .summary-input')).to_have_count(2)
    assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
    action(page, 'totals').first.click()
    expect(page.get_by_label('总大定', exact=True)).to_have_text('77')
    page.locator('#cancel').click()
    tab(page, 'schedule')
    scroll = page.locator('#content .scroll')
    assert scroll.evaluate('el => el.scrollWidth <= el.clientWidth')
    assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
    first = page.locator('#content tbody tr').first
    expect(first.locator('.identity-name')).to_have_text('历史车型')
    for value in ['纯电版', '产品档位', '未保存的调整', '能源类型', '纯电', '标准发布', '2026-11-01']:
        expect(first).to_contain_text(value, use_inner_text=True)
    edit = first.get_by_role('button', name='编辑')
    bounds = edit.bounding_box()
    assert bounds and bounds['x'] >= 0 and bounds['x'] + bounds['width'] <= 390
    edit.focus()
    edit.press('Enter')
    expect(page.get_by_label('代际名', exact=True)).to_have_value('历史车型')
    expect(page.get_by_label('产品档位')).to_have_value('未保存的调整')
    page.locator('#cancel').click()


def check(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        seed_saved_workbook(CampaignStore(store.root), legacy_file('历史车型'))
        page = browser.new_page(viewport={'width': 1360, 'height': 880})
        errors = []
        page.on('pageerror', lambda error: errors.append(str(error)))
        page.goto(url)
        ready(page)
        check_configuration(page)
        check_reporting(page)
        check_rule_context(page)
        assert not errors, errors
        page.close()


def seed_stage_matrix(campaign):
    # The same displayed D1 belongs to a different calendar date in each secondary generation.
    edits = []
    for row, (model, secondary, start) in enumerate([
        ('矩阵车型', '标准', '2026-11-01'), ('矩阵车型', '焕新', '2026-11-05'),
        ('待定车型', '', ''),
    ], start=2):
        for col, value in [(1, model), (2, secondary), (9, start)]:
            if value not in ('', None):
                edits.append(dict(sheet='阶段汇总', row=row, col=col, value=value))
    for model, secondary, date, value in [
        ('矩阵车型', '标准', '2026-11-01', 0), ('矩阵车型', '焕新', '2026-11-05', 25),
        ('待定车型', '', '2026-11-02', 17),
    ]:
        edits.append(dict(sheet='小订进度', model=model, secondary=secondary, date=date, value=value))
    edits.append(dict(sheet='阶段汇总', row=2, col=10, value='2026-11-28'))
    edits.extend([dict(sheet='阶段汇总', row=3, col=10, value='2026-11-06'),
                  dict(sheet='小订进度', model='矩阵车型', secondary='焕新', date='2026-11-06', value=133),
                  dict(sheet='阶段汇总', row=3, col=11, value='2026-11-07'),
                  dict(sheet='阶段汇总', row=3, col=12, value='2026-11-07'),
                  dict(sheet='小转大进度', model='矩阵车型', secondary='焕新', section=1, day=1, value=72),
                  dict(sheet='直接大定进度', model='矩阵车型', secondary='焕新', section=1, day=1, value=10),
                  dict(sheet='阶段汇总', row=3, col=26, value=40)])
    edits.append(dict(sheet='小订期退订进度', model='矩阵车型', secondary='标准', section=1, day=1, value=63))
    edits.append(dict(sheet='小订期退订进度', model='仅有历史进度', secondary='', section=1, day=3, value=57))
    snapshot = campaign.save(0, edits, '测试')
    daily = next(sheet for sheet in snapshot['sheets'] if sheet['name'] == '小订进度')
    # Old spreadsheets can have two physical rows for the same model, stage and date.
    header = daily['rows'][daily['headerRows'][-1] - 1]
    row_number = len(daily['rows']) + 1
    duplicate = [dict(sheet='小订进度', row=row_number, col=header.index(name) + 1, value=value)
                 for name, value in [('代际名', '待定车型'), ('2026-11-02', 31)]]
    campaign.save(snapshot['revision'], duplicate, '测试')


def check_stage_matrix(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        seed_stage_matrix(campaign)
        page = browser.new_page()
        page.goto(url)
        ready(page)
        fill_owner(page)
        model_rows = page.locator('#content tbody tr').filter(has_text='矩阵车型')
        expect(model_rows).to_have_count(2)
        for stage_name, start in [('标准', '2026-11-01'), ('焕新', '2026-11-05')]:
            record = model_rows.filter(has_text=stage_name)
            expect(record).to_contain_text(start)
            record.get_by_role('button', name='编辑', exact=True).click()
            expect(page.get_by_label('二级代际名', exact=True)).to_have_value(stage_name)
            expect(page.get_by_label('小订开始日期', exact=True)).to_have_value(start)
            page.locator('#cancel').click()
        tab(page, 'reporting')
        view(page, 'dailyOrders')
        rows = page.locator('.report-matrix tbody tr[data-model]')
        expect(rows).to_have_count(3)
        row = report_row(page, '矩阵车型', '标准')
        expect(page.locator('[data-view=dailyOrders]')).to_have_attribute('aria-pressed', 'true')
        expect(page.get_by_role('combobox', name='横轴')).to_have_count(0)
        expect(report_cell(row, 'D1')).to_have_text('0')
        expect(report_cell(row, 'D2')).to_have_text('—')
        matrix = page.locator('.report-matrix')
        matrix.evaluate('el => el.scrollLeft = el.scrollWidth')
        late_day = report_cell(row, 'D28')
        expect(late_day).to_have_text('—')
        late_day.click()
        expect(page.get_by_label('日序', exact=True)).to_have_value('28')
        expect(page.locator('#dialog [data-day-date]')).to_have_text('对应日期 2026-11-28')
        page.get_by_label('小订量').fill('9')
        before_apply = matrix.evaluate('el => el.scrollLeft')
        confirm(page)
        expect(late_day).to_have_text('9')
        assert abs(matrix.evaluate('el => el.scrollLeft') - before_apply) <= 1
        search = page.locator('#search')
        search.fill('2026-11-05')
        expect(rows).to_have_count(0)
        search.fill('')
        expect(late_day).to_have_text('9')
        assert abs(matrix.evaluate('el => el.scrollLeft') - before_apply) <= 1
        matrix.evaluate('el => el.scrollLeft = 0')
        d1_cell = report_cell(row, 'D1')
        expect(d1_cell).to_have_text('0')
        d1_cell.focus()
        d1_cell.press('ArrowUp')
        expect(report_cell(report_row(page, '矩阵车型', '焕新'), 'D1')).to_be_focused()
        page.keyboard.press('ArrowDown')
        expect(d1_cell).to_be_focused()
        historical = report_row(page, '仅有历史进度')
        expect(historical).to_have_count(0)
        view(page, 'smallOrderCancellations')
        expect(report_cell(row, 'D1')).to_have_text('63')
        expect(historical).to_have_count(0)
        view(page, 'dailyOrders')
        row = report_row(page, '矩阵车型', '焕新')
        expect(rows).to_have_count(3)
        expect(report_cell(row, 'D1')).to_have_text('25')
        report_cell(row, 'D1').click()
        expect(page.get_by_label('日序', exact=True)).to_have_value('1')
        page.get_by_label('小订量').fill('27')
        confirm(page)
        view(page, 'businessTotals')
        expect(report_row(page, '矩阵车型')).to_have_count(2)
        totals = report_row(page, '矩阵车型', '焕新')
        totals.locator('[data-campaign-action=totals]').click()
        expect(page.get_by_label('总大定', exact=True)).to_have_text('82')
        page.locator('.campaign-rates summary').click()
        expect(page.get_by_label('留存大定率', exact=True)).to_have_text('48.780488%')
        page.locator('#cancel').click()
        view(page, 'dailyOrders')
        row = report_row(page, '矩阵车型', '标准')
        expect(report_cell(row, 'D1')).to_have_text('0')
        missing_date = report_row(page, '待定车型')
        expect(missing_date.get_by_role('button',name='按日期查看')).to_have_count(0)
        expect(missing_date.locator('[data-campaign-action=report-cell]')).to_have_count(0)
        expect(missing_date.get_by_role('button',name='填报',exact=True)).to_have_count(0)
        expect(missing_date.get_by_role('button',name='修改',exact=True)).to_have_count(0)
        tab(page, 'schedule')
        page.locator('#content tr').filter(has_text='待定车型').get_by_role('button',name='编辑',exact=True).click()
        page.get_by_label('小订开始日期',exact=True).fill('2026-11-02')
        confirm(page)
        tab(page, 'reporting')
        view(page, 'dailyOrders')
        entries = report_cell(missing_date, 'D1')
        expect(entries).to_have_text(['17', '31'])
        entries.last.click()
        expect(page.get_by_label('小订量')).to_have_value('31')
        page.get_by_label('小订量').fill('19')
        confirm(page)
        page.locator('#save').click()
        ready(page)
        expect(page.locator('#save')).to_be_disabled()
        sheets = {sheet['name']: sheet['rows'] for sheet in campaign.get()['sheets']}
        assert sheets['阶段汇总'][2][26] == 40/82
        observed = {}
        for record in sheets['小订进度']:
            if record[0] == '代际名':
                header = record
            else:
                fields = dict(zip(header, record))
                observed.setdefault((record[0], fields.get('二级代际名') or ''), []).append(fields)
        assert [r['2026-11-05'] for r in observed['矩阵车型', '焕新']] == [27]
        assert [r['2026-11-01'] for r in observed['矩阵车型', '标准']] == [0]
        assert [r['2026-11-28'] for r in observed['矩阵车型', '标准']] == [9]
        assert [r['2026-11-02'] for r in observed['待定车型', '']] == [17, 19]
        assert len(observed) == 3
        view(page, 'smallOrderCancellations')
        row = report_row(page, '矩阵车型', '标准')
        expect(report_cell(row, 'D1')).to_have_text('63')
        page.close()


def check_legacy_daily_stage_identity(browser):
    model = '测试车型 2026款'
    initial, refresh = model + ' 首发', model + ' 焕新'
    book = load_workbook(BytesIO(export_workbook(empty_workbook())))
    summary = book['阶段汇总']
    for n, (stage, start) in enumerate([(initial, '2026-11-01'), (refresh, '2026-11-05')],2):
        for col, value in ((1,model),(2,stage),(9,start),(10,start)):
            summary.cell(n,col,value)
    daily = book['小订进度']
    daily.title = '小订by天'
    summary.title = '车型汇总'
    daily.delete_rows(1,daily.max_row)
    daily.append(['代际名','2026-11-01','2026-11-03','2026-11-05','二级代际名'])
    daily.append([model,0,None,None,initial])
    daily.append([refresh,None,None,25])
    daily.append(['历史车型',None,0,14,'标准'])
    daily.append(['历史车型',None,None,23,'焕新'])
    output = BytesIO()
    book.save(output)
    book.close()

    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        seed_saved_workbook(CampaignStore(store.root), output.getvalue())
        page = browser.new_page()
        page.goto(url)
        ready(page)
        fill_owner(page)
        tab(page,'reporting')
        view(page,'dailyOrders')
        expect(page.locator('.report-matrix tbody tr[data-model]')).to_have_count(2)
        expect(report_row(page,'历史车型')).to_have_count(0)
        expect(page.locator('#model').get_by_role('option',name=refresh,exact=True)).to_have_count(0)
        page.locator('#model').select_option(model)
        expect(report_row(page, model)).to_have_count(2)
        expect(report_cell(report_row(page, model, initial), 'D1')).to_have_text('0')
        count = report_cell(report_row(page, model, refresh), 'D1')
        expect(count).to_have_text('25')
        count.click()
        expect(page.get_by_label('日序',exact=True)).to_have_value('1')
        page.get_by_label('小订量').fill('26')
        confirm(page)
        page.locator('#save').click()
        ready(page)
        page.reload()
        ready(page)
        tab(page,'reporting')
        view(page,'dailyOrders')
        page.locator('#model').select_option(model)
        expect(report_row(page, model)).to_have_count(2)
        expect(count).to_have_text('26')
        page.locator('#model').select_option('')
        tab(page,'schedule')
        action(page,'add-stage').click()
        page.get_by_label('代际名',exact=True).fill('历史车型')
        page.get_by_label('二级代际名',exact=True).fill('标准')
        page.get_by_label('小订开始日期',exact=True).fill('2026-11-03')
        confirm(page)
        tab(page,'reporting')
        view(page,'dailyOrders')
        linked=report_row(page,'历史车型','标准')
        expect(report_cell(linked,'D1')).to_have_text('0')
        expect(report_cell(linked,'D2')).to_have_text('—')
        expect(report_cell(linked,'D3')).to_have_text('14')
        expect(report_row(page,'历史车型','焕新')).to_have_count(0)
        page.close()


def check_readonly(browser):
    with TemporaryDirectory() as directory, isolated_server(directory, readonly=True) as (url, store, *_):
        seed_saved_workbook(CampaignStore(store.root), legacy_file('只读车型'))
        page = browser.new_page()
        page.goto(url)
        ready(page)
        expect(action(page, 'add-stage')).to_have_count(0)
        page.locator('#data-tools').click()
        expect(page.locator('#campaign-import')).to_be_hidden()
        expect(page.locator('#campaign-undo-import')).to_be_hidden()
        page.locator('#data-tools').click()
        tab(page, 'reporting')
        view(page, 'conversions')
        row = report_row(page, '只读车型')
        expect(row.get_by_text('6', exact=True)).to_be_visible()
        expect(action(page, 'report-cell')).to_have_count(0)
        expect(page.locator('.report-actions button')).to_have_text('查看')
        expect(action(page, 'batch')).to_have_count(0)
        expect(action(page, 'order-analysis')).to_have_count(0)
        action(page, 'report-detail').click()
        expect(page.locator('#dialog')).to_be_visible()
        expect(page.locator('#dialog input[type=number]')).to_have_count(0)
        page.close()


def check_no_bulk_paste(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        campaign.save(0, [dict(sheet='阶段汇总',row=2,col=col,value=value)
                          for col,value in [(1,'验收车型'),(9,'2026-11-01'),(10,'2026-11-02')]], '测试')
        for width in (1440, 390):
            page = browser.new_page(viewport={'width':width,'height':850})
            page.goto(url)
            ready(page)
            for section in ('schedule','reporting','options','generation'):
                tab(page, section)
                for name in page.locator('#view-tabs [data-view]').evaluate_all('nodes=>nodes.map(n=>n.dataset.view)'):
                    view(page, name)
                    expect(page.get_by_role('button', name='批量粘贴')).to_have_count(0)
            tab(page, 'reporting')
            view(page, 'dailyOrders')
            cell = report_cell(report_row(page, '验收车型'), 'D1')
            accepted = cell.evaluate('''el=>{
                const data=new DataTransfer();
                data.setData('text/plain','1\\t2');
                return el.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
            }''')
            assert accepted
            expect(page.get_by_role('dialog')).to_have_count(0)
            expect(page.locator('#save')).to_be_disabled()
            page.close()


def check_order_analysis_fill(browser):
    today = datetime.now(timezone(timedelta(hours=8))).date()
    start = today - timedelta(days=2)
    model = '填报车型甲'
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        book = Workbook()
        ws = book.active
        ws.title = model + 'by天'
        for row in [('周期', 'D1', 'D2', 'D3'), ('时间', start, start + timedelta(days=1), today),
                    ('当日直接大定数量', 8, 0, 18), ('当日小订转大定数量', None, 4, None)]:
            ws.append(row)
        other = book.create_sheet('其他车型0by天')
        other.append(['时间', start])
        other.append(['当日直接大定数量', 29])
        book.save(Path(directory) / '鸿蒙智行首销期订单节奏.xlsx')
        book.close()
        campaign = CampaignStore(store.root)
        edits = [dict(sheet='阶段汇总', row=2, col=col, value=value) for col, value in
                 [(1, model), (2, '首发'), (11, start.isoformat()), (12, today.isoformat())]]
        edits.extend(dict(sheet='阶段汇总', row=n+3, col=1, value=f'其他车型{n}') for n in range(40))
        edits.extend(dict(sheet='阶段汇总', row=3, col=col, value=value) for col, value in
                     [(11, start.isoformat()), (12, today.isoformat())])
        campaign.save(0, edits, '测试')
        with patch('server.order_reports_directory', return_value=Path(directory)):
            page = browser.new_page()
            requests = []
            page.on('request', lambda r: requests.append(r.post_data_json)
                    if r.url.endswith('/campaign/order-analysis-preview') else None)
            page.goto(url)
            ready(page)
            revision = campaign.get()['revision']
            tab(page, 'reporting')
            button = page.get_by_role('button', name='按自动分析填报')
            preview = page.get_by_role('dialog', name='按自动分析填报')
            view(page,'directOrders')
            button.click()
            expect(preview).to_be_visible()
            assert len(requests[-1]['scopeStages']) == 41
            expect(preview.get_by_role('checkbox').first).to_be_visible()
            skipped = preview.locator('details').filter(has=page.locator('summary', has_text='未取数'))
            expect(skipped.locator('summary')).to_be_visible()
            skipped.locator('summary').click()
            expect(skipped.get_by_text('阶段起止日期缺失或无效', exact=True).first).to_be_visible()
            skipped.locator('summary').click()
            picker = preview.get_by_role('combobox', name='车型', exact=True)
            picker.select_option(model)
            first = preview.get_by_role('checkbox').first
            first.uncheck()
            picker.select_option('其他车型1')
            expect(preview.get_by_text('当前范围没有可填报的变更')).to_be_visible()
            expect(page.locator('#confirm')).to_be_disabled()
            picker.select_option(model)
            expect(first).not_to_be_checked()
            picker.select_option('其他车型0')
            expect(page.locator('#confirm')).to_have_text('应用（1）')
            assert len(requests) == 1
            confirm(page)
            view(page, 'directOrders')
            expect(report_cell(report_row(page, '其他车型0'), 'D1')).to_have_text('29')
            expect(report_cell(report_row(page, model, '首发'), 'D1')).to_have_text('—')
            page.locator('#undo').click()
            if not page.locator('#search').is_visible():
                page.locator('.mobile-filter-toggle').click()
            page.locator('#search').fill(model)
            view(page, 'directOrders')
            target = report_row(page, model, '首发')
            report_cell(target, 'D1').click()
            page.locator('[name=amount]').fill('0')
            confirm(page)
            view(page, 'businessTotals')
            expect(page.locator('#actions button')).to_have_text(['按自动分析填报'])
            button.click()
            expect(preview).to_be_visible()
            assert requests[-1]['scopeStages'] == [[model, '首发']]
            assert requests[-1]['scopeSheet']=='阶段汇总'
            expect(preview.get_by_role('combobox',name='日序')).to_have_count(0)
            expect(preview.locator('[data-metric-filter] option')).to_have_text([
                '全部指标','总小订','总小转大','总直接大定','总大定','小订及首销期退订总数','首销期留存大定','首销期锁单'])
            preview.locator('[data-metric-filter]').select_option('总大定')
            expect(preview.get_by_role('checkbox')).to_have_count(0)
            page.locator('#cancel').click()
            view(page,'directOrders')
            button.click()
            expect(preview).to_be_visible()
            assert requests[-1]['scopeSheet']=='直接大定进度'
            existing = preview.get_by_role('checkbox', name=f'{model} · 首发 · 直接大定量 · D1', exact=False)
            blank = preview.get_by_role('checkbox', name=f'{model} · 首发 · 直接大定量 · D2', exact=False)
            expect(existing).not_to_be_checked()
            expect(blank).to_be_checked()
            partial = preview.get_by_role('row').filter(has_text='D3')
            expect(partial).to_contain_text('仅预览')
            expect(partial.get_by_role('checkbox')).to_have_count(0)
            expect(preview).to_contain_text('鸿蒙智行首销期订单节奏.xlsx')
            filled = preview.get_by_role('combobox', name='是否已有填报值', exact=True)
            comparison = preview.get_by_role('combobox', name='与填报值是否一致', exact=True)
            metric = preview.get_by_role('combobox', name='填报指标', exact=True)
            request_count = len(requests)
            expect(metric).to_have_count(0)
            filled.select_option('yes')
            comparison.select_option('different')
            expect(existing).to_be_visible()
            expect(blank).to_have_count(0)
            expect(page.locator('#confirm')).to_be_disabled()
            filled.select_option('no')
            expect(existing).to_have_count(0)
            comparison.select_option('unknown')
            expect(blank).to_be_checked()
            filled.select_option('')
            comparison.select_option('')
            assert len(requests) == request_count
            preview.locator('[data-bulk="none"]').click()
            expect(page.locator('#confirm')).to_be_disabled()
            preview.locator('[data-bulk="all"]').click()
            expect(existing).to_be_checked()
            expect(blank).to_be_checked()
            expect(page.locator('#confirm')).to_have_text('应用（2）')
            preview.locator('[data-bulk="blank"]').click()
            expect(existing).not_to_be_checked()
            expect(blank).to_be_checked()
            expect(page.locator('#confirm')).to_have_text('应用（1）')
            existing.check()
            day = preview.get_by_role('combobox',name='日序',exact=True)
            expect(day.locator('option')).to_have_text(['全部日序','D1','D2','D3'])
            day.select_option(label='D3')
            expect(partial).to_be_visible()
            expect(page.locator('#confirm')).to_be_disabled()
            day.select_option(label='D2')
            expect(existing).to_have_count(0)
            expect(blank).to_be_checked()
            expect(page.locator('#confirm')).to_have_text('应用（1）')
            assert len(requests) == request_count
            confirm(page)
            view(page, 'directOrders')
            expect(report_cell(target, 'D1')).to_have_text('0')
            expect(report_cell(target, 'D2')).to_have_text('0')
            expect(report_cell(target, 'D3')).to_have_text('—')
            view(page, 'conversions')
            expect(report_cell(target, 'D2')).to_have_text('—')
            assert campaign.get()['revision'] == revision
            view(page, 'directOrders')
            action(page, 'order-analysis').click()
            expect(preview).to_be_visible()
            filled.select_option('yes')
            comparison.select_option('same')
            expect(preview.get_by_role('row').filter(has_text='直接大定量').filter(has_text='D2').get_by_role('cell', name='0', exact=True)).to_have_count(2)
            expect(preview.get_by_role('checkbox')).to_have_count(0)
            expect(page.locator('#confirm')).to_be_disabled()
            page.locator('#cancel').click()
            page.locator('#undo').click()
            expect(report_cell(target, 'D2')).to_have_text('—')
            view(page, 'directOrders')
            expect(report_cell(target, 'D1')).to_have_text('0')
            expect(report_cell(target, 'D2')).to_have_text('—')
            expect(page.locator('#save')).to_be_enabled()
            view(page, 'dailyOrders')
            button.click()
            expect(preview).to_be_visible()
            assert requests[-1]['scopeSheet']=='小订进度'
            expect(preview.locator('[data-quantities]')).not_to_contain_text('直接大定量')
            page.close()


def check_daily_analysis_differences(browser):
    model, secondary = '逐日核对车型', '首发'
    edits = [dict(sheet='阶段汇总', row=2, col=col, value=value) for col,value in
             [(1,model),(2,secondary),(9,'2020-01-01'),(10,'2020-01-02'),(11,'2020-01-03'),(12,'2020-03-12')]]
    def add(sheet, value, **axis):
        edits.append(dict(sheet=sheet, model=model, secondary=secondary, value=value, **axis))
    add('小订进度', 0, date='2020-01-01')
    for name in ['小订期退订进度','小转大进度','首销期退订进度']:
        add(name, 10, day=1)
    for day, value in [(1,10),(2,6),(3,12),(5,20),(70,9)]:
        add('直接大定进度', value, day=day)
    def fact(value, **flags):
        return dict(value=value, source='测试', **flags)
    daily = {
        '2020-01-01':dict(small=fact(4), small_cancel=fact(0)),
        '2020-01-03':dict(converted=fact(2), direct=fact(7), small_cancel=fact(1), cumulative_cancel=fact(13)),
        '2020-01-04':dict(direct=fact(6)),
        '2020-01-05':dict(direct=fact(3, partial=True)),
        '2020-01-06':dict(direct=fact(8)),
        '2020-03-12':dict(direct=fact(12345)),
    }
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_), \
            patch('campaign_order_fill.load_order_facts',return_value=({secondary:daily},[])) as load:
        campaign = CampaignStore(store.root)
        campaign.save(0,edits,'测试')
        page = browser.new_page(viewport={'width':1440,'height':850})
        page.goto(url)
        ready(page)
        revision = campaign.get()['revision']
        tab(page,'reporting')
        row = report_row(page,model,secondary)
        hints = row.locator('.campaign-discrepancy')
        status = page.locator('#actions .daily-check-status')
        expect(status).to_have_count(0)
        pending = []
        page.route('**/campaign/order-analysis-check',lambda route: pending.append(route),times=1)
        with page.expect_request('**/campaign/order-analysis-check'):
            view(page,'dailyOrders')
        expect(status).to_have_text('正在核对订单分析…')
        expect(report_cell(row,'D1')).to_be_enabled()
        pending.pop().fulfill(status=503,json={'error':'报表暂不可用'})
        expect(status).to_contain_text('订单分析核对失败')
        status.get_by_role('button',name='重试').click()
        for name, quantity in [('dailyOrders',4),('smallOrderCancellations',0),('conversions',2),
                               ('launchCancellations',13),('directOrders',7)]:
            view(page,name)
            expect(hints).to_have_text([f'自动 {quantity}'])
            expect(row.locator('[data-day=D1] small')).to_be_visible()
            if name!='directOrders':
                expect(status).to_contain_text('核对完成 · 1 处差异')
                expect(status.locator('small')).to_have_text('已填 1 项 · 可比 1 项')
        # D70 counts before scrolling. Missing and partial days do not count as matches.
        expect(status).to_contain_text('核对完成 · 2 处差异')
        expect(status.locator('small')).to_have_text('已填 5 项 · 可比 3 项')
        assert '订单分析读取于' in status.get_attribute('title')
        expect(hints).to_have_attribute('title','填报值 10，自动分析 7，差额 +3')
        expect(page.locator('#save')).to_be_disabled()
        page.set_viewport_size({'width':390,'height':844})
        grid = page.locator('.report-timeline')
        grid.evaluate('el=>el.scrollLeft=el.scrollWidth')
        expect(hints).to_have_text(['自动 12,345'])
        expect(status).to_contain_text('核对完成 · 2 处差异')
        assert status.is_visible() and page.evaluate('document.documentElement.scrollWidth<=innerWidth')
        assert hints.evaluate('el=>el.scrollWidth<=el.clientWidth')
        grid.evaluate('el=>el.scrollLeft=0')
        expect(hints).to_have_text(['自动 7'])
        report_cell(row,'D1').click()
        page.locator('[name=amount]').fill('7')
        confirm(page)
        expect(hints).to_have_count(0)
        expect(status).to_contain_text('核对完成 · 1 处差异')
        page.locator('#undo').click()
        expect(hints).to_have_text(['自动 7'])
        expect(status).to_contain_text('核对完成 · 2 处差异')
        assert load.call_count == 5
        daily['2020-01-03']['direct'] = fact(11)
        action(page,'order-analysis').click()
        expect(page.get_by_role('dialog',name='按自动分析填报')).to_be_visible()
        page.locator('#cancel').click()
        expect(hints).to_have_attribute('title','填报值 10，自动分析 11，差额 −1')
        expect(report_cell(row,'D1')).to_have_text('10')
        daily['2020-01-01']['small'] = fact(0)
        view(page,'dailyOrders')
        expect(status).to_contain_text('核对完成 · 无差异')
        daily.clear()
        view(page,'conversions')
        expect(status).to_have_text('订单分析暂无可比数据')
        view(page,'businessTotals')
        expect(status).to_have_count(0)
        assert campaign.get()['revision'] == revision
        page.close()


def check_daily_total_differences(browser, *, admin=False):
    secret = 'test-proxy' if admin else None
    with TemporaryDirectory() as directory, isolated_server(directory, proxy_secret=secret) as (url, store, *_):
        model = '差额核对车型'
        edits = [dict(sheet='阶段汇总',row=2,col=col,value=value) for col,value in
                 [(1,model),(9,'2026-01-01'),(10,'2026-01-01'),(11,'2026-01-02'),(12,'2026-01-02'),(22,4)]]
        edits.append(dict(sheet='小订进度',model=model,date='2026-01-01',value=10))
        # Extra observations after each one-day period must not hide real differences.
        edits.append(dict(sheet='小订进度',model=model,date='2026-01-02',value=0))
        for name,count in [('小转大进度',3),('直接大定进度',2),('小订期退订进度',1),('首销期退订进度',3)]:
            edits.append(dict(sheet=name,model=model,day=1,value=count))
            edits.append(dict(sheet=name,model=model,day=2,value=9))
        book = load_workbook(BytesIO(export_workbook(apply_edits(empty_workbook(),edits))))
        for col,count in [(16,9),(17,4),(20,0),(19,7)]:
            book['阶段汇总'].cell(2,col,count)
        book['阶段汇总']['R2'] = .4  # A stale rate must not override 4/9.
        launch = book['首销期退订进度']
        next(cell for cell in launch[1] if cell.value=='D1').value = 'D1(累加小订期退订)'
        source = BytesIO()
        book.save(source)
        book.close()
        campaign = CampaignStore(store.root)
        seed_saved_workbook(campaign, source.getvalue())
        page = browser.new_page()
        if admin:
            identity = dict(account='manager',roleCode='0',roleName='测试')
            page.set_extra_http_headers({'X-Config-Proxy-Key':secret,'X-Config-User':'TEST\\manager','X-Config-Admin':'1',
                                         'Sop-Frame-Identity':quote(json.dumps(identity))})
        page.goto(url)
        ready(page)
        if not admin:
            fill_owner(page)
        tab(page,'reporting')
        view(page,'businessTotals')
        target = report_row(page,model)
        rate_warning = target.locator('td.summary-rate .campaign-discrepancy')
        expect(rate_warning).to_have_count(0)
        expect(target.locator('td.summary-rate').first).to_have_text('44.44%')
        differences = ['逐日差额 −1','逐日差额 +1','逐日差额 −2','逐日差额 +2','汇总差额 +3','逐日差额 +1']
        expect(target.locator('td:not(.summary-rate) .campaign-discrepancy')).to_have_text(differences)
        dialog = page.get_by_role('dialog')
        if admin:
            expect(target.locator('td.summary-readonly')).to_have_count(5)
            expect(target.locator('td.summary-input')).to_have_count(2)
            target.locator('td.summary-readonly').first.hover()
            assert target.evaluate('''row=>{
                const color=selector=>getComputedStyle(row.querySelector(selector)).backgroundColor;
                return color('.summary-readonly')===color('.summary-rate') &&
                    color('.summary-readonly')!==color('.summary-input');
            }''')
            for width,amount in [(1440,'1'),(390,'')]:
                page.set_viewport_size({'width':width,'height':850})
                action(page,'totals').click()
                expect(dialog.get_by_role('checkbox')).to_have_count(0)
                expect(dialog).not_to_contain_text('原填')
                total = dialog.get_by_label('总直接大定',exact=True)
                expect(total).to_have_value('0' if amount else '1')
                total.fill(amount)
                note = dialog.locator('#review-total-check-19')
                if amount:
                    expect(note).to_have_text('手动填报值 1，逐日合计 2，逐日差额 −1')
                    expect(dialog.locator('#review-total-check-18')).to_contain_text('汇总差额 +2')
                else:
                    expect(note).to_be_hidden()
                    expect(total).to_have_attribute('placeholder','2')
                    expect(dialog.locator('#review-total-check-18')).to_contain_text('汇总差额 +1')
                assert dialog.evaluate('el=>el.scrollWidth <= el.clientWidth+1')
                confirm(page)
                page.locator('#save').click()
                ready(page)
                page.locator('#publish').click()
                confirm(page)
                summary = campaign.published()['sheets'][0]
                assert 'importedTotals' not in summary
                assert summary['rows'][1][19]==(1 if amount else 2)
                assert ('2:20' in summary.get('manualTotals',[]))==bool(amount)
                expect(target.locator('td:not(.summary-rate) .campaign-discrepancy')).to_have_count(6 if amount else 5)
                page.reload()
                ready(page)
                tab(page,'reporting')
                view(page,'businessTotals')
            expect(rate_warning).to_have_count(0)
            action(page,'totals').click()
            total = dialog.get_by_label('总直接大定',exact=True)
            expect(total).to_have_value('')
            expect(total).to_have_attribute('placeholder','2')
            total.fill('2')
            confirm(page)
            page.locator('#save').click()
            ready(page)
            assert '2:20' in campaign.get()['sheets'][0]['manualTotals']
            page.close()
            return
        for width in (1440,390):
            page.set_viewport_size({'width':width,'height':850})
            view(page,'launchCancellations')
            header = page.get_by_role('columnheader',name='D1(累加小订期)',exact=True)
            expect(header).to_be_visible()
            expect(header).to_have_attribute('title','D1(累加小订期退订)')
            expect(header).to_have_css('white-space','nowrap')
            assert header.evaluate('el=>el.scrollWidth <= el.clientWidth+1')
            expect(report_cell(report_row(page,model),'D1')).to_have_text('3')
            view(page,'businessTotals')
            expect(target.locator('td:not(.summary-rate) .campaign-discrepancy')).to_have_text(differences)
            action(page,'totals').click()
            expect(dialog.get_by_role('checkbox')).to_have_count(0)
            expect(dialog).not_to_contain_text('原填')
            expect(dialog).not_to_contain_text('历史值')
            expect(dialog.get_by_text('填报总计 4，逐日合计 3，逐日差额 +1',exact=True)).to_be_visible()
            dialog.locator('.campaign-rates summary').click()
            expect(dialog.get_by_label('小订转化率',exact=True)).to_have_text('44.444444%')
            expect(dialog.locator('.campaign-rates .campaign-discrepancy')).to_have_count(0)
            assert dialog.evaluate('el=>el.scrollWidth <= el.clientWidth+1')
            dialog.get_by_label('首销期留存大定',exact=True).fill('5' if width==1440 else '6')
            confirm(page)
            page.locator('#publish').click()
            confirm(page)
            expect(target.locator('td:not(.summary-rate) .campaign-discrepancy')).to_have_text(differences)
            expect(rate_warning).to_have_count(0)
            view(page,'directOrders')
            edit_day(page,1,'')
            view(page,'businessTotals')
            quantities = target.locator('td.summary-readonly')
            expect(target.locator('.campaign-daily-issue')).to_have_count(2)
            for index,value in ((2,'0'),(3,'7')):
                cell = quantities.nth(index)
                issue = cell.locator('.campaign-daily-issue')
                expect(issue).to_have_text('直接大定进度缺 D1')
                expect(issue).to_have_css('display','block')
                assert cell.inner_text().splitlines()[:2] == [value,'直接大定进度缺 D1']
            expect(quantities.nth(3).locator('.campaign-discrepancy')).to_have_text('汇总差额 +3')
            action(page,'totals').click()
            for index in (19,18):
                expect(dialog.locator(f'#review-total-check-{index} .muted')).to_have_text('直接大定进度缺 D1')
            expect(dialog.locator('#review-total-check-18 .campaign-discrepancy')).to_contain_text('汇总差额 +3')
            assert dialog.evaluate('el=>el.scrollWidth <= el.clientWidth+1')
            page.locator('#cancel').click()
            view(page,'directOrders')
            edit_day(page,1,2)
            view(page,'businessTotals')
            expect(target.locator('.campaign-daily-issue')).to_have_count(0)
            expect(target.locator('td:not(.summary-rate) .campaign-discrepancy')).to_have_text(differences)
        page.close()


def check_cancel_export(browser):
    """The chosen stage must survive a source switch and match every exported sheet."""
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        target, other, stage = '智界 S7 2024款', '对照车型', '首发阶段'
        name = '小订期退订进度'
        roster = [(other,stage), (target,'二期'), *[(f'车型{i}','') for i in range(30)], (target,stage)]
        setup = []
        for row,(model,secondary) in enumerate(roster,2):
            setup.append(dict(sheet='阶段汇总', row=row, col=1, value=model))
            if secondary:
                setup.append(dict(sheet='阶段汇总', row=row, col=2, value=secondary))
            setup.append(dict(sheet=name, model=model, secondary=secondary, day=1, value=1))
        # Only the final row has daily quantities. A different stage has direct orders only.
        setup += [dict(sheet=name, model=m, secondary=s, day=1, value=None) for m,s in roster[:-1]]
        counts = list(range(20))
        setup += [dict(sheet=name, model=target, secondary=stage, day=i, value=v) for i,v in enumerate(counts,1)]
        setup.append(dict(sheet='直接大定进度', model=other, secondary=stage, day=1, value=12))
        campaign = CampaignStore(store.root)
        campaign.save(0,setup,'验收',publish=True)
        campaign.save(1,[dict(sheet=name,model=target,secondary=stage,day=20,value=99)],'验收')
        page = browser.new_page(viewport={'width':1800,'height':850})
        with page.expect_response(lambda r:r.url.endswith('/api/campaign/state')) as state:
            page.goto(url)
        ready(page)
        rows = next(s['rows'] for s in state.value.json()['sheets'] if s['name']==name)
        assert len(rows)==34 and 'D70' in rows[0]
        tab(page,'reporting')
        view(page,'smallOrderCancellations')
        page.locator('#search').fill(target)
        visible = report_row(page,target,stage)
        for n,value in enumerate(counts[:-1]+[99],1):
            expect(report_cell(visible,f'D{n}')).to_have_text(str(value))

        for width,source,model in [(1440,'draft',target),(390,'published',target),(390,'draft',other)]:
            page.set_viewport_size({'width':width,'height':850})
            page.locator('#export').click()
            area = page.locator('.campaign-export-models')
            area.locator('summary').click()
            expect(area.locator('input')).to_have_count(33)
            label = model+' · '+stage
            choice = area.get_by_role('checkbox',name=label,exact=True)
            choice.check()
            page.locator('[name=source]').select_option(source)
            expect(choice).to_be_checked()
            expect(area.locator('summary')).to_contain_text(label)
            assert page.locator('#dialog-body').evaluate('el=>el.scrollWidth<=el.clientWidth+1')
            with page.expect_request(lambda r:r.url.endswith('/api/campaign/export')) as sent:
                book = download(page)
            assert sent.value.post_data_json['models']==[[model,stage]]
            assert [r[:2] for r in book['阶段汇总'][1:]]==[(model,stage)]
            if model==other:
                assert len(book[name])==1 and book['直接大定进度'][1][:3]==(other,stage,12)
            else:
                expected = counts if source=='published' else counts[:-1]+[99]
                assert len(book[name])==2 and book[name][1][:22]==(target,stage,*expected)
        page.close()


def check_publication_details(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        name = '小订期退订进度'
        def status(day, value):
            return dict(sheet=name, model='测试车型 A', day=day, value=value)
        edits = [dict(sheet='阶段汇总',row=2,col=col,value=value) for col,value in
                 [(1,'测试车型 A'),(9,'2026-01-01'),(10,'2026-01-30')]]
        campaign.save(0, edits + [status(d,d) for d in range(1,31)], '甲', publish=True)
        campaign.save(1, [status(d,d+100) for d in range(1,31)] +
                      [dict(sheet='阶段汇总',row=2,col=3,value='新档位')], '乙')
        page = browser.new_page()
        page.goto(url)
        ready(page)
        fill_owner(page)
        before = campaign.get()
        for width in [1440,390]:
            page.set_viewport_size({'width':width,'height':850})
            page.locator('#publish').click()
            ready(page)
            dialog = page.get_by_role('dialog',name='核对发布变更')
            expect(dialog.get_by_role('cell',name='新档位')).to_be_visible()
            sheet = dialog.locator('.publish-sheet').filter(has_text=name)
            expect(sheet.locator('tbody tr')).to_have_count(25)
            expect(sheet.locator('tbody tr').first.locator('td')).to_have_text(['测试车型 A','D1','1','101','修改'])
            sheet.get_by_role('button',name='下一页').click()
            expect(sheet.locator('tbody tr')).to_have_count(5)
            search = sheet.get_by_role('searchbox')
            search.fill('D1')
            expect(sheet.locator('tbody tr')).to_have_count(1)
            search.fill('D20')
            expect(sheet.locator('tbody td')).to_have_text(['测试车型 A','D20','20','120','修改'])
            search.fill('不存在的车型')
            expect(sheet.locator('tbody')).to_have_text('没有匹配的变更')
            search.fill('测试车型')
            expect(sheet.locator('tbody tr')).to_have_count(25)
            assert dialog.evaluate('el=>[el,...el.querySelectorAll("#dialog-body,.scroll,td")].every(x=>x.scrollWidth<=x.clientWidth+1)')
            page.locator('#cancel').click()
            expect(dialog).to_be_hidden()
        assert campaign.get()==before and campaign.published()['revision']==1
        page.close()


def check_review_backfill(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        model = '逐日回填车型'
        fields = {1: model, 9: '2026-11-01', 10: '2026-11-02', 11: '2026-11-03', 12: '2026-11-04'}
        campaign.save(0, [{'sheet': '阶段汇总', 'row': 2, 'col': col, 'value': value}
                          for col, value in fields.items()], '测试')
        page = browser.new_page()
        page.goto(url)
        ready(page)
        fill_owner(page)
        tab(page, 'reporting')
        for metric_view, values in [('dailyOrders', [12,0]), ('conversions', [2,1]), ('directOrders', [0])]:
            view(page, metric_view)
            for day, value in enumerate(values, 1):
                edit_day(page, day, value)
        view(page, 'businessTotals')
        rates = report_row(page, model).locator('td.summary-rate')
        expect(rates).to_have_text(['25.00%', '—', '—', '—', '—', '—'])
        action(page, 'totals').click()
        for label, expected in [('总小订', '12'), ('总小转大', '3'), ('总直接大定', '—'), ('总大定', '—')]:
            expect(page.get_by_label(label, exact=True)).to_have_text(expected)
        for label in ('首销期留存大定', '首销期锁单'):
            expect(page.get_by_label(label, exact=True)).to_have_value('')
        page.locator('#cancel').click()
        view(page, 'directOrders')
        page.locator('[data-campaign-action=report-cell][data-key=D2]').click()
        page.get_by_label('数量', exact=True).fill('4')
        confirm(page)
        page.locator('#publish').click()
        details = page.locator('#dialog-body')
        expect(details.get_by_text('直接大定进度', exact=True)).to_be_visible()
        expect(details.get_by_text('大定进度', exact=True)).to_have_count(0)
        confirm(page)
        view(page, 'businessTotals')
        expect(rates).to_have_text(['25.00%', '57.14%', '—', '—', '—', '—'])
        action(page, 'totals').click()
        expect(page.get_by_label('总直接大定', exact=True)).to_have_text('4')
        expect(page.get_by_label('总大定', exact=True)).to_have_text('7')
        page.locator('.campaign-rates summary').click()
        expect(page.get_by_label('小订转化率', exact=True)).to_have_text('25%')
        page.locator('#cancel').click()
        published = campaign.published()['sheets']
        assert [s['name'] for s in published] == ['阶段汇总','小订进度','小订期退订进度','小转大进度','直接大定进度','首销期退订进度']
        assert published[0]['rows'][1][18:20] == [7,4]
        seed_saved_workbook(campaign, legacy_file(model))
        page.reload()
        ready(page)
        tab(page, 'reporting')
        page.locator('#export').click()
        expect(page.locator('[name=sheets]')).to_have_count(6)
        source = page.locator('[name=source]')
        daily = page.get_by_role('checkbox', name='小订进度', exact=True)
        daily.uncheck()
        for version in ('draft', 'published'):
            source.select_option(version)
            expect(daily).not_to_be_checked()
            expect(page.get_by_role('checkbox', name='大定进度', exact=True)).to_have_count(0)
            expect(page.get_by_role('checkbox', name='直接大定进度', exact=True)).to_be_checked()
            expect(daily).not_to_be_checked()
        assert set(download(page)) == {'阶段汇总', '小订期退订进度', '小转大进度', '直接大定进度', '首销期退订进度'}
        page.close()


def check_module_imports(browser):
    from datetime import date

    def filled_template(page, filename, sheet, values, reporting=False):
        with page.expect_download() as received:
            page.locator('#template').click()
        assert received.value.suggested_filename == filename
        book = load_workbook(BytesIO(Path(received.value.path()).read_bytes()))
        try:
            if reporting:
                assert book.active.title == '阶段汇总'
                assert set(book.sheetnames) == {'阶段汇总','小订进度','小订期退订进度','小转大进度','直接大定进度','首销期退订进度'}
                for title in set(book.sheetnames) - {'阶段汇总'}:
                    headers = [cell.value for cell in book[title][1]]
                    assert headers[:5] == ['代际名','二级代际名','D1','D2','D3']
                assert book[sheet]['A2'].value is None
                assert book[sheet]['A3'].value is None
                assert book[sheet]['C2'].value is None
            for address, value in values.items():
                book[sheet][address] = value
            buffer = BytesIO()
            book.save(buffer)
            return buffer.getvalue()
        finally:
            book.close()

    def upload(page, raw, filename='局部导出.xlsx', expected_error=None):
        with page.expect_file_chooser() as chooser:
            page.get_by_role('button', name='导入', exact=True).click()
        chooser.value.set_files({'name':filename,'mimeType':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','buffer':raw})
        if expected_error:
            expect(page.locator('#error-notice')).to_contain_text(expected_error)
        else:
            expect(page.get_by_role('heading',name='导入预览')).to_be_visible()

    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        data = apply_edits(empty_workbook(), [
            dict(sheet='阶段汇总',row=2,col=1,value='导入车型'),
            dict(sheet='小订进度',model='导入车型',date='2026-11-26',value=0)])
        page = browser.new_page()
        page.goto(url)
        ready(page)
        raw = export_workbook(data, {'scope':'schedule'})
        upload(page, raw)
        page.locator('#cancel').click()
        expect(page.locator('#content')).not_to_contain_text('导入车型')
        schedule_template = '车型资料.xlsx'
        raw = filled_template(page, schedule_template, '车型与日程', {
            'A2':'导入车型', 'C2':'模板档位', 'D2':'20–25万', 'I2':date(2026,11,26),
            'A3':'另一车型', 'B3':'首发', 'I3':date(2026,11,30)})
        upload(page, raw, schedule_template)
        confirm(page)
        expect(page.locator('#content')).to_contain_text('导入车型')
        expect(page.locator('#content')).to_contain_text('模板档位')
        expect(page.locator('#content')).to_contain_text('20–25万')
        tab(page, 'reporting')
        view(page, 'dailyOrders')
        raw = export_workbook(data, {'sheets':['小订进度'],'dateFrom':'2026-11-26'})
        upload(page, raw, expected_error='D1')
        expect(page.get_by_role('heading',name='导入预览')).to_have_count(0)
        reporting_template = '小订首销填报.xlsx'
        raw = filled_template(page, reporting_template, '小订进度',
                              {'A2':'导入车型','C2':0, 'A3':'另一车型','B3':'首发','D3':3}, reporting=True)
        upload(page, raw, reporting_template)
        confirm(page)
        # The reporting import previews against the unsaved stage and can be undone separately.
        assert campaign.get()['revision']==0
        page.locator('#undo').click()
        ready(page)
        tab(page, 'schedule')
        expect(page.locator('#content')).to_contain_text('导入车型')
        page.locator('#redo').click()
        ready(page)
        fill_owner(page)
        page.locator('#save').click()
        ready(page)
        saved = {s['name']: s for s in campaign.get()['sheets']}
        assert saved['阶段汇总']['rows'][1][:3] == ['导入车型', None, '模板档位']
        daily = saved['小订进度']
        records = {}
        for n,row in enumerate(daily['rows'],1):
            if n in daily['headerRows']:
                headers = row
            elif row:
                records[row[0]] = dict(zip(headers,row))
        assert records['导入车型']['2026-11-26']==0
        assert records['另一车型']['2026-12-01']==3
        page.close()


def check_concurrent_editors(browser):
    model = '并发验收车型'
    dates = ['2026-11-01', '2026-11-02', '2026-11-03']

    def edit_stage(page, fields):
        action(page, 'stage').click()
        for field, value in fields.items():
            page.get_by_label(field, exact=True).fill(value)
        confirm(page)

    def edit_daily(page, quantities):
        for day, quantity in quantities:
            edit_day(page, dates.index(day) + 1, quantity)

    def stored_values():
        sheets = {sheet['name']:sheet['rows'] for sheet in campaign.get()['sheets']}
        stage = sheets['阶段汇总'][1]
        head, row = sheets['小订进度']
        return stage[2:6], [row[head.index(day)] for day in dates]

    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        fields = {1:model, 3:'原档位', 4:'原能源', 5:'原发布', 6:'上午', 9:dates[0], 10:dates[-1]}
        campaign.save(0, [dict(sheet='阶段汇总', row=2, col=col, value=value) for col,value in fields.items()]
                      + [dict(sheet='小订进度', model=model, date=day, value=i) for i,day in enumerate(dates, 1)], '测试')
        first, second = browser.new_page(), browser.new_page()
        for page, owner in [(first, '维护人甲'), (second, '维护人乙')]:
            page.goto(url)
            ready(page)
            page.locator('#data-tools').click()
            page.get_by_label('维护人', exact=True).fill(owner)
            page.locator('#data-tools').click()
            expect(page.locator('#reload')).to_be_enabled()
            expect(page.locator('#reload')).to_be_visible()
            expect(page.locator('#save')).to_be_visible()
            expect(page.locator('#publish')).to_be_visible()

        edit_stage(first, {'产品档位':'甲档位', '能源类型':'甲能源'})
        tab(first, 'reporting')
        view(first, 'dailyOrders')
        edit_daily(first, [(dates[0],10), (dates[2],30)])
        first.locator('#save').click()
        ready(first)
        expect(first.locator('#save')).to_be_disabled()
        edit_stage(second, {'发布类型':'乙发布'})
        second.locator('#save').click()
        ready(second)
        expect(second.locator('#save')).to_be_disabled()
        expect(second.locator('#content')).to_contain_text('原能源')
        assert stored_values() == (['甲档位','甲能源','乙发布','上午'], [10,2,30])

        edit_stage(second, {'产品档位':'乙档位', '小订发布时段':'下午'})
        expect(second.locator('#content')).to_contain_text('原能源')
        tab(second, 'reporting')
        view(second, 'dailyOrders')
        expect(second.locator('#reload')).to_be_visible()
        row = report_row(second, model)
        expect(report_cell(row, 'D3')).to_have_text('3')
        edit_daily(second, [(dates[0],0), (dates[1],8)])
        second.locator('#save').click()
        dialog = second.get_by_role('dialog', name='解决保存冲突')
        conflicts = dialog.locator('fieldset[data-save-conflict]')
        expect(conflicts).to_have_count(2)
        expect(conflicts.locator('input:checked')).to_have_count(0)
        dialog.get_by_role('button', name='取消', exact=True).click()
        expect(dialog).to_be_hidden()
        expect(second.locator('#save')).to_be_enabled()
        expect(report_cell(row, 'D1')).to_have_text('0')
        expect(report_cell(row, 'D2')).to_have_text('8')
        assert stored_values() == (['甲档位','甲能源','乙发布','上午'], [10,2,30])

        second.locator('#save').click()
        conflicts.filter(has_text='产品档位').locator('input[value=mine]').check()
        conflicts.filter(has_text=dates[0]).locator('input[value=theirs]').check()
        dialog.get_by_role('button', name='保存所选结果').click()
        expect(dialog).to_be_hidden()
        ready(second)
        expect(second.locator('#save')).to_be_disabled()
        expect(report_cell(row, 'D1')).to_have_text('10')
        expect(report_cell(row, 'D2')).to_have_text('8')
        expect(report_cell(row, 'D3')).to_have_text('3')
        tab(second, 'schedule')
        for value in ['乙档位','原能源','乙发布','下午']:
            expect(second.locator('#content')).to_contain_text(value)
        assert stored_values() == (['乙档位','甲能源','乙发布','下午'], [10,8,30])

        second.locator('#publish').click()
        review = second.get_by_role('dialog', name='核对发布变更')
        expect(review).to_be_visible()
        tab(first, 'schedule')
        edit_stage(first, {'能源类型':'甲的新能源'})
        first.locator('#save').click()
        ready(first)
        review.get_by_role('button', name='确认发布').click()
        retry = second.get_by_role('dialog', name='发布结果')
        expect(retry).to_contain_text('请重新核对')
        assert campaign.published()['revision'] == 0
        retry.get_by_role('button', name='重新核对').click()
        review.get_by_role('button', name='确认发布').click()
        expect(review).to_be_hidden()
        ready(second)
        self_view = second.locator('#content')
        expect(self_view).to_contain_text('甲的新能源')
        assert campaign.published()['sheets'][0]['rows'][1][2:6] == ['乙档位','甲的新能源','乙发布','下午']
        second.locator('#reload').click()
        expect(second.locator('#notice')).to_have_text('已重新载入草稿')
        tab(second, 'generation')
        expect(second.locator('#reload')).to_have_text('重新载入草稿')
        expect(second.locator('#reload')).to_be_visible()
        tab(second, 'history')
        expect(second.locator('#view-tabs')).to_be_hidden()
        expect(second.locator('#reload')).to_have_text('刷新记录')
        expect(second.locator('#reload')).to_be_visible()
        first.close()
        second.close()


def check_running_previous_backend(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        seed_saved_workbook(CampaignStore(store.root), legacy_file('已导入车型'))
        page = browser.new_page()
        page.route('**/api/session', lambda route: route.fulfill(
            status=404, content_type='application/json', body='{"error":"unknown endpoint"}'))
        page.route('**/api/state', lambda route: route.fulfill(json={'csrf':'legacy-readonly-session'}))
        exports = []
        page.on('request', lambda request: exports.append(request.url) if request.url.endswith('/campaign/export') else None)
        page.goto(url)
        ready(page)
        expect(page.locator('#content')).to_contain_text('已导入车型')
        page.locator('#export').click()
        expect(page.locator('#error-notice')).to_contain_text('重启')
        assert not exports, '旧后端会忽略配置导出范围'
        tab(page, 'reporting')
        view(page, 'businessTotals')
        expect(action(page, 'totals')).to_be_visible()
        page.close()


def check_table_scroll(page, table_headers=True):
    grid = page.locator('#content .scroll')
    header = page.locator('body > header')
    tabs = page.locator('.view-toolbar')
    pinned = [header, tabs]
    if table_headers:
        pinned.append(grid.locator('thead th').first)
    grid.hover()
    before = [item.bounding_box()['y'] for item in pinned]
    page.mouse.wheel(0, 420)
    expect(grid).not_to_have_js_property('scrollTop', 0, timeout=3000)
    for item, start in zip(pinned, before):
        end = item.bounding_box()['y']
        assert abs(end - start) <= 1, f'{item} moved from {start} to {end} at {page.viewport_size}'
    assert page.evaluate('window.scrollY') == 0
    grid.evaluate('el => el.scrollTop = 0')


def check_release_order(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        stages = [('待定车型', '', None), ('双阶段车型', '旧阶段', '2025-12-01')]
        stages.extend((f'中间车型{i}', '', '2026-06-01') for i in range(40))
        stages.append(('双阶段车型', '新阶段', '2026-12-01'))
        edits = [dict(sheet='阶段汇总', row=n, col=col, value=value)
                 for n, (model, stage, release) in enumerate(stages, 2)
                 for col, value in ((1, model), (2, stage), (11, release)) if value]
        CampaignStore(store.root).save(0, edits, '排序测试')
        page = browser.new_page()
        page.goto(url)
        ready(page)
        for width, height in [(1360, 800), (390, 750), (920, 500)]:
            page.set_viewport_size({'width':width, 'height':height})
            tab(page, 'schedule')
            check_table_scroll(page, table_headers=width>700)
            tab(page, 'reporting')
            for subview in ('businessTotals','dailyOrders'):
                view(page, subview)
                check_table_scroll(page)
        tab(page, 'schedule')
        first = page.locator('#content tbody tr').first
        expect(first).to_contain_text('新阶段')
        first.get_by_role('button', name='编辑').click()
        expect(page.get_by_label('二级代际名', exact=True)).to_have_value('新阶段')
        page.locator('#cancel').click()
        tab(page, 'reporting')
        for subview in page.locator('#view-tabs [data-view]').evaluate_all('els=>els.map(el=>el.dataset.view)'):
            view(page, subview)
            expect(first).to_have_attribute('data-model', '双阶段车型')
            expect(first).to_have_attribute('data-secondary', '新阶段')
            expect(page.locator('.report-count')).to_have_text('（43）')
            page.locator('#search').fill('双阶段车型')
            expect(page.locator('#content tbody tr .report-name + small')).to_have_text(['新阶段', '旧阶段'])
            page.locator('#search').fill('')
        page.get_by_role('button',name='下一页').click()
        expect(page.locator('#pagination')).to_contain_text('第 2 / 2 页')
        expect(page.locator('#content tbody tr').nth(1)).to_have_attribute('data-secondary', '旧阶段')
        expect(page.locator('#content tbody tr').last).to_have_attribute('data-model','待定车型')
        page.close()


def check_channel_stores(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url,store,*_):
        seed = Path(directory) / 'orderiq' / 'channel-stores-legacy.json'
        seed.parent.mkdir()
        seed.write_text(json.dumps({'问界':{'渠道甲':10,'渠道乙':30}, '智界':{'渠道甲':20}}), encoding='utf-8')
        page = browser.new_page(viewport={'width':1360,'height':850})
        page.goto(url)
        ready(page)
        fill_owner(page)
        view(page,'channelStores')
        def cell(brand,channel):
            return page.locator(f'[data-subject="{brand}"][data-channel="{channel}"]')

        for width,brand,channel,day,count in [
                (1360,'问界','渠道甲','2026-02-02','11'),
                (390,'智界','渠道甲','2026-02-04','21'),
                (390,'问界','渠道乙','2026-02-03','31')]:
            page.set_viewport_size({'width':width,'height':844})
            cell(brand,channel).click()
            expect(page.locator('#dialog-title')).to_have_text(brand+' · '+channel)
            page.locator('#store-add').click()
            page.locator('.store-entry [name=date]').first.fill(day)
            page.locator('.store-entry [name=amount]').first.fill(count)
            confirm(page)
            assert page.locator('#content').evaluate('el=>el.scrollWidth<=el.clientWidth')

        page.locator('#store-day').fill('2026-02-03')
        expect(cell('问界','渠道甲').locator('.store-count')).to_have_text('11')
        expect(cell('智界','渠道甲').locator('.store-count')).to_have_text('20')
        expect(cell('问界','渠道乙').locator('.store-count')).to_have_text('31')
        page.locator('#save').click()
        ready(page)
        changes = CampaignStore(store.root).get()['channelStoreChanges']
        assert changes == {'2026-02-02':{'问界':{'渠道甲':11}},
                           '2026-02-04':{'智界':{'渠道甲':21}},
                           '2026-02-03':{'问界':{'渠道乙':31}}}
        page.close()


if __name__ == '__main__':
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel='msedge')
        check(browser)
        check_channel_stores(browser)
        check_stage_matrix(browser)
        check_release_order(browser)
        check_legacy_daily_stage_identity(browser)
        check_no_bulk_paste(browser)
        check_order_analysis_fill(browser)
        check_daily_analysis_differences(browser)
        check_daily_total_differences(browser)
        check_daily_total_differences(browser,admin=True)
        check_cancel_export(browser)
        check_publication_details(browser)
        check_review_backfill(browser)
        check_readonly(browser)
        check_module_imports(browser)
        check_concurrent_editors(browser)
        check_running_previous_backend(browser)
        browser.close()
    print('Campaign configuration, reporting, rule-draft isolation and scoped Excel exports passed.')
