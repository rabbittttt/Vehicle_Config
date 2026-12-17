"""Exercise the one-page file picker and model review against a temporary shared root."""
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.parse import quote

from openpyxl import Workbook
from playwright.sync_api import expect, sync_playwright

from browser_rules_check import fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from product_profiles import LOCK_WORKBOOK, read, save


SOURCE = '尊界 V800/V680 2026款'
TARGET = '尊界 V680&V800 2026款'
ADDITIONAL = '尊界 V680 2026款'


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
        campaign.save(0, [dict(sheet='阶段汇总', row=i, col=1, value=name)
                          for i, name in enumerate((TARGET, ADDITIONAL), 2)], '验收', publish=True)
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
        review = page.get_by_role('dialog', name='确认购车权益匹配')
        match = review.locator('.benefit-match-row')
        expect(match).to_have_count(1)
        expect(match).to_contain_text(SOURCE)
        primary = match.get_by_role('checkbox', name=TARGET, exact=True)
        additional = match.get_by_role('checkbox', name=ADDITIONAL, exact=True)
        keep = match.get_by_role('checkbox', name='保留原名', exact=True)
        expect(primary).to_be_checked()
        expect(additional).not_to_be_checked()
        expect(keep).not_to_be_checked()
        expect(page.locator('#confirm')).to_be_in_viewport()
        assert review.evaluate('d => d.scrollWidth <= d.clientWidth && d.getBoundingClientRect().right <= innerWidth')
        assert (archive / selected.name).read_bytes() == raw
        assert existing.read_bytes() == original
        imported = read(campaign.connect)
        row, = imported['draft']['benefits']
        assert (row['model'], row['details'], row['start'], row['end']) == (
            SOURCE, '跨年选配权益', '2026-12-01', '2027-01-04')
        assert imported['published'] == before['published']

        additional.check()
        expect(primary).to_be_checked()
        keep.check()
        expect(primary).not_to_be_checked()
        expect(additional).not_to_be_checked()
        primary.check()
        expect(keep).not_to_be_checked()
        additional.check()
        expect(match.locator('input[name="match-0"]:checked')).to_have_count(2)
        page.locator('#confirm').click()
        ready(page)
        expect(review).to_be_hidden()
        all_dates = page.get_by_label('全部日期')
        if not all_dates.is_checked():
            all_dates.click()
        for name in (TARGET, ADDITIONAL):
            group = page.locator('tbody').filter(has=page.get_by_role('rowheader', name=name, exact=True))
            expect(group.locator('.benefit-detail')).to_have_text(['跨年选配权益'])
        expect(page.get_by_role('rowheader', name=SOURCE, exact=True)).to_have_count(0)
        assert read(campaign.connect) == imported
        page.locator('#save').click()
        ready(page)
        saved = read(campaign.connect)
        first, second = saved['draft']['benefits']
        assert first['id'] == row['id'] and second['id'] != first['id']
        for record, name in ((first, TARGET), (second, ADDITIONAL)):
            assert record['sourceId'] == row['id'] and record['sourceModel'] == SOURCE
            assert record['model'] == name
            assert all(record[key] == value for key, value in row.items() if key not in ('id', 'model'))
        assert saved['draft']['benefitModelMatches'][SOURCE] == [TARGET, ADDITIONAL]
        assert saved['published'] == before['published']

        page.reload()
        ready(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        expect(page.locator('#dialog')).to_be_hidden()
        page.locator('[data-profile-action=match]').click()
        expect(match).to_have_count(1)
        expect(match).to_contain_text(SOURCE)
        expect(primary).to_be_checked()
        expect(additional).to_be_checked()
        expect(keep).not_to_be_checked()
        page.locator('#cancel').click()
        expect(review).to_be_hidden()
        assert read(campaign.connect) == saved
        page.locator('#publish').click()
        expect(page.locator('#dialog-body')).to_contain_text(SOURCE+' → '+TARGET+'、'+ADDITIONAL)
        page.get_by_role('button', name='确认发布', exact=True).click()
        ready(page)
        expect(page.locator('#dialog')).to_be_hidden()
        published = read(campaign.connect)['published']
        assert published == saved['draft']

        page.locator('[data-profile-action=match]').click()
        primary.uncheck()
        page.locator('#confirm').click()
        ready(page)
        page.locator('#save').click()
        ready(page)
        saved = read(campaign.connect)
        assert saved['draft']['benefits'] == [second]
        assert saved['draft']['benefitModelMatches'][SOURCE] == ADDITIONAL
        assert saved['published'] == published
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


def check_version_matching(browser, directory, width):
    root = Path(directory)
    report = Workbook()
    models = ['智界 S7 2026款', '问界 M9 2026款', '问界 M9 Ultimate 2026款']
    trims = ['后驱 Max', '四驱 Max+', '四驱 Ultra']
    report.remove(report.active)
    for name in models:
        sheet = report.create_sheet(name+'by月')
        sheet.append(['指标','统计类型','分类'])
        for version in (trims if name!=models[1] else ['其他车型版本']):
            sheet.append(['版本','数量',version])
    report.save(root/LOCK_WORKBOOK)
    report.close()
    selected = root/'权益一页纸 2026.12.1-2027.1.4.xlsx'
    book = Workbook()
    sheet = book.active
    for i, heading in enumerate(('品牌','车型','代际名','主激光雷达','版本'),2):
        sheet[f'B{i}'] = heading
        sheet.merge_cells(f'B{i}:C{i}')
    for i, text in enumerate(('智界','S7','新S7 2026款'),2):
        sheet[f'U{i}'] = text
        sheet.merge_cells(f'U{i}:V{i}')
    sheet['U5'], sheet['U6'], sheet['V5'], sheet['V6'] = 'D3P', 'Max/Max+/Ultra', 'D5M', 'All'
    for i, text in enumerate(('问界','M9','M9 2026款','Max+','M9 Ultimate 2026款'),2):
        sheet[f'W{i}'] = text
    sheet['B9'], sheet['C9'] = '明补','选配金'
    sheet.merge_cells('B9:B13')
    sheet['U9'], sheet['V9'], sheet['W9'] = '测试组合版','测试雷达版','测试专属版'
    book.save(selected)
    book.close()
    with patch.dict(os.environ, SOP_SOURCE_DIR=directory), isolated_server(directory) as (url,store,*_):
        campaign = CampaignStore(store.root)
        campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name) for i,name in enumerate(models,2)],
                      '验收',publish=True)
        page = browser.new_page(viewport={'width':width,'height':844})
        page.goto(url)
        ready(page)
        fill_owner(page)
        choose_file(page,selected)
        confirm = page.locator('#confirm')
        confirm.click()
        ready(page)
        dialog = page.locator('#dialog')
        expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
        expect(dialog.locator('.benefit-match-row')).to_have_count(3)
        expect(dialog.locator('.generation input:checked[value="'+models[0]+'"]')).to_have_count(2)
        expect(dialog.get_by_role('checkbox',name=models[2],exact=True)).to_be_checked()
        expect(dialog).to_contain_text(models[1])
        raw = 'D3P · Max/Max+/Ultra'
        first = dialog.get_by_role('group', name=models[0]+' '+raw, exact=True)
        for trim in trims:
            expect(first.get_by_role('checkbox', name=trim,exact=True)).to_be_checked()
        radar = dialog.get_by_role('group', name=models[0]+' D5M',exact=True)
        expect(radar.get_by_role('checkbox', name='保留原条件 · D5M')).to_be_checked()
        plus = dialog.get_by_role('group', name=models[2]+' Max+',exact=True)
        expect(plus.get_by_role('checkbox', name=trims[1],exact=True)).to_be_checked()
        expect(plus.locator('input:checked')).to_have_count(1)
        expect(plus).not_to_contain_text('其他车型版本')
        expect(confirm).to_be_in_viewport()
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth+1 && el.getBoundingClientRect().right<=innerWidth')
        page.locator('#cancel').click()
        expect(dialog).to_be_hidden()
        assert 'benefitMatches' not in read(campaign.connect)['draft']
        page.locator('[data-profile-action=match]').click()
        ready(page)
        first.get_by_role('checkbox',name='保留原条件 · '+raw).check()
        expect(first.locator('input:checked')).to_have_count(1)
        for trim in trims:
            first.get_by_role('checkbox', name=trim,exact=True).check()
        confirm.click()
        ready(page)
        expect(dialog).to_be_hidden()
        page.locator('#save').click()
        ready(page)
        saved = read(campaign.connect)
        assert not saved['published']['benefits']
        by_item = {r['details']:r for r in saved['draft']['benefits']}
        assert by_item['测试组合版']['version']==trims
        assert by_item['测试组合版']['sourceVersion']==raw
        assert by_item['测试雷达版']['version']=='D5M'
        assert by_item['测试专属版']['version']==trims[1]
        assert by_item['测试专属版']['model']==models[2]
        page.reload()
        ready(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        expect(dialog).to_be_hidden()
        page.locator('#publish').click()
        ready(page)
        expect(dialog).to_contain_text(raw+' → '+models[0]+' · '+'、'.join(trims))
        confirm.click()
        ready(page)
        assert read(campaign.connect)['published']==saved['draft']
        # The next workbook uses the same names across periods and must reuse both decisions.
        next_file = root/'权益一页纸 2027.1.5-2.3.xlsx'
        next_file.write_bytes(selected.read_bytes())
        choose_file(page,next_file)
        confirm.click()
        ready(page)
        expect(dialog).to_be_hidden()
        current = read(campaign.connect)
        assert len(current['draft']['benefits'])==6
        assert current['published']==saved['draft']
        # A removed candidate must not silently carry forward or alter the saved scope.
        report[models[0]+'by月']['C4']='后驱 Pro'
        report.save(root/LOCK_WORKBOOK)
        page.locator('#reload').click()
        ready(page)
        expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
        expect(dialog).to_contain_text('清单已移除 · 四驱 Ultra')
        expect(dialog.get_by_role('checkbox',name='四驱 Ultra',exact=True)).to_have_count(0)
        page.locator('#cancel').click()
        assert read(campaign.connect)==current
        page.close()


def check_joint_legacy_matches(browser, directory, width):
    base = '问界 M9 2026款'
    special = '问界 M9 Ultimate 2026款'
    limited = special+' 先行者'
    report = Workbook()
    sheet = report.active
    sheet.title = special+'by月'
    sheet.append(['指标','统计类型','分类'])
    sheet.append(['版本','数量','D5M 四驱 Ultra'])
    sheet.append(['版本','数量','后驱 Max'])
    report.save(Path(directory)/LOCK_WORKBOOK)
    report.close()
    with patch.dict(os.environ,SOP_SOURCE_DIR=directory), isolated_server(directory) as (url,store,*_):
        campaign = CampaignStore(store.root)
        campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name)
                         for i,name in enumerate([base,special,limited],2)],'验收',publish=True)
        raw = dict(id='onepage-a',model=base,version='M9 Ultimate 2026款 · D5M',
                   start='2026-12-01',end='',details='雷达行含代际名')
        rows = [raw,dict(raw,id='onepage-b',version='Max · M9 Ultimate 2026款',details='版本行含代际名'),
                dict(raw,id='onepage-c',baseModel=base,model=special+' / '+limited,version='',details='两行都是代际名')]
        initial = save(campaign.connect,dict(benefits=rows,rivals=[]),0,'验收',False)
        page = browser.new_page(viewport={'width':width,'height':844})
        page.goto(url)
        ready(page)
        fill_owner(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        dialog, title = page.locator('#dialog'), page.locator('#dialog-title')
        expect(title).to_have_text('确认购车权益匹配')
        expect(dialog.locator('.benefit-match-row')).to_have_count(3)
        expect(dialog.locator('.generation input:checked[value="'+special+'"]')).to_have_count(2)
        expect(dialog.locator('.generation input:checked[value="'+limited+'"]')).to_have_count(1)
        for trim in ['D5M 四驱 Ultra','后驱 Max']:
            expect(dialog.locator('.match-versions input:checked[value="'+trim+'"]')).to_have_count(1)
        assert read(campaign.connect)==initial
        page.locator('#cancel').click()
        expect(page.locator('#save')).to_be_disabled()
        page.locator('[data-profile-action=match]').click()
        ready(page)
        expect(title).to_have_text('确认购车权益匹配')
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth+1 && el.getBoundingClientRect().right<=innerWidth')
        page.locator('#confirm').click()
        ready(page)
        expect(dialog).to_be_hidden()
        page.locator('#save').click()
        ready(page)
        saved = read(campaign.connect)
        assert 'benefitScopes' not in saved
        assert [(r['model'],r['version'],r.get('sourceVersion')) for r in saved['draft']['benefits']]==[
            (special,'D5M 四驱 Ultra','D5M'),(special,'后驱 Max','Max'),(limited,'','')]
        assert not saved['published']['benefits']
        page.close()


def check_s9_matching(browser, directory, width):
    root=Path(directory)
    models=['享界 S9 2024款','享界 S9 2025款','享界 S9 2026款','享界 S9T 2026款']
    trims=['D3P 纯电 Max','D3P 增程 Ultra','D3P 纯电 Pro','D3P 旅行版']
    book=Workbook()
    book.remove(book.active)
    for name,trim in zip(models,trims):
        sheet=book.create_sheet(name+'by月')
        sheet.append(['指标','统计类型','分类'])
        sheet.append(['版本','数量',trim])
        sheet.append(['版本','数量','D5M 尊享版'])
    book.save(root/LOCK_WORKBOOK)
    book.close()
    selected=root/'权益一页纸 2026.12.1-2027.1.4.xlsx'
    book=Workbook()
    sheet=book.active
    for i,label in enumerate(['品牌','车型','代际名','主激光雷达','版本'],2):
        sheet[f'B{i}']=label
        sheet.merge_cells(f'B{i}:C{i}')
    for i,value in enumerate(['享界','S9','S9 老款'],2):
        sheet[f'X{i}']=value
        sheet.merge_cells(f'X{i}:Y{i}')
    sheet['X5']=sheet['Y5']='D3P'
    sheet['X6'],sheet['Y6']='增程版25','纯电版24'
    sheet['B9'],sheet['C9'],sheet['X9'],sheet['Y9']='明补','选配金','增程权益','纯电权益'
    book.save(selected)
    book.close()
    with patch.dict(os.environ,SOP_SOURCE_DIR=directory), isolated_server(directory) as (url,store,*_):
        campaign=CampaignStore(store.root)
        campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name)
                         for i,name in enumerate(models,2)],'验收',publish=True)
        page=browser.new_page(viewport={'width':width,'height':844})
        page.goto(url)
        ready(page)
        fill_owner(page)
        choose_file(page,selected)
        confirm,dialog=page.locator('#confirm'),page.locator('#dialog')
        confirm.click()
        ready(page)
        expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
        expect(dialog.locator('.benefit-match-row')).to_have_count(2)
        first=dialog.locator('.benefit-match-row').filter(has_text='增程版25')
        second=dialog.locator('.benefit-match-row').filter(has_text='纯电版24')
        for row,i in [(first,1),(second,0)]:
            expect(row.locator('strong')).to_have_text('享界 S9 老款')
            expect(row.get_by_role('checkbox',name=models[i],exact=True)).to_be_checked()
            expect(row.get_by_role('checkbox',name=trims[i],exact=True)).to_be_checked()
        expect(confirm).to_be_in_viewport()
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth+1 && el.getBoundingClientRect().right<=innerWidth')
        initial=read(campaign.connect)
        assert 'benefitMatches' not in initial['draft']
        page.locator('#cancel').click()
        expect(page.locator('[data-profile-action=match-versions]')).to_have_count(0)
        page.get_by_role('button',name='权益匹配',exact=True).click()
        ready(page)
        first.locator('.generation summary').click()
        extra=first.get_by_role('checkbox',name=models[2],exact=True)
        extra.check()
        expect(first.locator('.match-versions fieldset')).to_have_count(2)
        expect(first).to_contain_text(trims[2])
        expect(second).not_to_contain_text(trims[2])
        extra.uncheck()
        expect(first.locator('.match-versions fieldset')).to_have_count(1)
        confirm.click()
        ready(page)
        expect(dialog).to_be_hidden()
        assert read(campaign.connect)==initial
        page.locator('#save').click()
        ready(page)
        saved=read(campaign.connect)
        assert len(saved['draft']['benefitMatches'])==2
        assert not saved['published']['benefits']
        expected={'增程权益':(models[1],trims[1]),'纯电权益':(models[0],trims[0])}
        assert {r['details']:(r['model'],r['version']) for r in saved['draft']['benefits']}==expected
        page.reload()
        ready(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        expect(dialog).to_be_hidden()
        page.locator('#publish').click()
        ready(page)
        expect(dialog).to_contain_text('享界 S9 老款 · D3P · 增程版25 → '+models[1])
        confirm.click()
        ready(page)
        assert read(campaign.connect)['published']==saved['draft']
        next_file=root/'权益一页纸 2027.1.5-2.3.xlsx'
        next_file.write_bytes(selected.read_bytes())
        choose_file(page,next_file)
        confirm.click()
        ready(page)
        expect(dialog).to_be_hidden()
        rows=read(campaign.connect)['draft']['benefits']
        assert len(rows)==4 and all(expected[r['details']]==(r['model'],r['version']) for r in rows)
        page.close()


def check_clear(browser, directory, width):
    secret = 'test-proxy'
    with isolated_server(directory, proxy_secret=secret) as (url, store, *_):
        campaign = CampaignStore(store.root)
        rows = [dict(id=str(i),model=TARGET,version='',start=f'2026-0{i}-01',end=f'2026-0{i}-15',
                     details='历史权益') for i in (1,2)]
        original = dict(benefits=rows,rivals=[],benefitModelMatches={SOURCE:TARGET},
                        benefitVersionMatches={TARGET:{'Max':'后驱 Max'}})
        before = save(campaign.connect,original,0,'维护人',True)
        def open_page(admin):
            identity = dict(account='测试',roleName='管理员',roleCode='admin')
            page = browser.new_page(viewport={'width':width,'height':844},extra_http_headers={
                'X-Config-Proxy-Key':secret,'X-Config-Admin':'1' if admin else '0',
                'X-Config-User':'manager' if admin else 'member','Sop-Frame-Identity':quote(json.dumps(identity))})
            page.set_default_timeout(6000)
            page.goto(url)
            ready(page)
            page.locator('#data-tools').click()
            return page

        member = open_page(False)
        expect(member.locator('#benefit-import')).to_be_visible()
        expect(member.locator('#benefit-clear')).to_be_hidden()
        member.close()
        page = open_page(True)
        button = page.get_by_role('button',name='清空购车权益',exact=True)
        expect(button).to_be_in_viewport()
        button.click()
        ready(page)
        expect(page.locator('#dialog-body')).to_contain_text('2 条')
        expect(page.locator('#clear-benefit-matches')).not_to_be_checked()
        expect(page.locator('#confirm')).to_be_in_viewport()
        assert page.locator('#dialog').evaluate('d=>d.scrollWidth<=d.clientWidth')
        page.locator('#cancel').click()
        assert read(campaign.connect)==before

        page.locator('#data-tools').click()
        button.click()
        ready(page)
        if width<600:
            page.locator('#clear-benefit-matches').check()
        page.get_by_role('button',name='确认清空').click()
        ready(page)
        expect(page.locator('#dialog')).to_be_hidden()
        expect(page.locator('[data-view=benefits]')).to_have_attribute('aria-pressed','true')
        cleared = read(campaign.connect)
        expected = dict(benefits=[],rivals=[]) if width<600 else {**original,'benefits':[]}
        assert cleared['draft']==expected and cleared['published']==original
        page.reload()
        ready(page)
        page.locator('#publish').click()
        ready(page)
        expect(page.locator('#dialog-body')).to_contain_text('历史权益')
        if width<600:
            expect(page.locator('#dialog-body')).to_contain_text('移除 · 购车权益 · 版本匹配')
        page.locator('#confirm').click()
        ready(page)
        assert read(campaign.connect)['published']==expected
        page.close()


if __name__ == '__main__':
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel='msedge')
        for width in (1440, 390):
            with TemporaryDirectory() as directory, patch.dict(
                    os.environ, SHARED_DATA_ROOT=str(Path(directory) / 'shared')):
                check_s9_matching(browser, directory, width)
            with TemporaryDirectory() as directory:
                check_joint_legacy_matches(browser, directory, width)
            with TemporaryDirectory() as directory:
                check_clear(browser, directory, width)
            with TemporaryDirectory() as directory, patch.dict(
                    os.environ, SHARED_DATA_ROOT=str(Path(directory) / 'shared')):
                check_upload(browser, directory, width)
            with TemporaryDirectory() as directory, patch.dict(
                    os.environ, SHARED_DATA_ROOT=str(Path(directory) / 'shared')):
                check_version_matching(browser, directory, width)
        browser.close()
    print('One-page benefits upload, archive, draft, matching and readonly checks passed.')
