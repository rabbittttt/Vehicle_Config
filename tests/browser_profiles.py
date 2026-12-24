"""Exercise product-to-competitor relationships through the workbench editor."""
from tempfile import TemporaryDirectory
from io import BytesIO
from pathlib import Path
import os
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from playwright.sync_api import expect, sync_playwright

from browser_rules_check import sample_rules, fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from product_profiles import LOCK_WORKBOOK, read, save


def rule_fixture(directory):
    rules = sample_rules()
    rules['battery_rules'][0]['version'] = ['纯电', 'Ultra']
    rules['gen_names'].append(dict(id='future', source='车型预告', target='尊界 V800 2030款'))
    return rules


def lock_fixture(directory, first_version):
    book = Workbook()
    for index, (name, version) in enumerate([
        ('车型甲 2026款by月', first_version), ('车型甲 2027款by月', '其他年款'),
        ('车型甲 2026款by天', '日表版本')]):
        sheet = book.create_sheet() if index else book.active
        sheet.title = name
        for row in [('指标','统计类型','分类'), ('版本','数量',version), (None,None,'四驱旗舰版'),
                    (None,None,version), (None,'占比','占比专用'), ('电池','数量','电池类型')]:
            sheet.append(row)
    book.save(Path(directory) / LOCK_WORKBOOK)


def check(browser):
    with TemporaryDirectory() as directory, patch.dict(os.environ, SOP_SOURCE_DIR=directory), isolated_server(directory,data=rule_fixture(directory)) as (url, store, _, _):
        lock_fixture(directory, '长续航版')
        campaign = CampaignStore(store.root)
        combined='尚界 Z7&Z7T 2026款'
        models=['车型乙 2027款','车型甲 2026款','问界 M9 2025款','问界 M9 Ultra 2026款','问界 M9 2027款',
                combined,'尚界 Z7 2027款','智界RX 2027款','智界 RX 2028款']
        campaign.save(0, [dict(sheet='阶段汇总',row=i,col=1,value=name)
                          for i,name in enumerate(models,2)], '验收', publish=True)
        page = browser.new_page()
        page.goto(url)
        ready(page)
        page.locator('#data-tools').click()
        page.locator('#owner').fill('验收')
        page.locator('#data-tools').click()
        dialog = page.get_by_role('dialog')
        content = page.locator('#content')
        def check_tools():
            for width in (390, 1440):
                page.set_viewport_size({'width':width,'height':850})
                for name in ('template','import','export','data-tools'):
                    expect(page.locator('#'+name)).to_be_in_viewport()
                page.locator('#data-tools').click()
                expect(page.get_by_role('button',name='运行路径')).to_be_visible()
                page.locator('#data-tools').click()
            expect(page.locator('#export')).to_have_attribute('title','导出车型资料（Excel）')

        def download(control):
            with page.expect_download() as event:
                page.locator('#'+control).click()
                if control=='export':
                    page.locator('#confirm').click()
            book=load_workbook(BytesIO(event.value.path().read_bytes()))
            assert book.active.title=='车型与日程'
            assert book.sheetnames==['车型与日程','购车权益','营销事件','竞品车型','渠道门店数']
            return book

        def upload(book):
            raw=BytesIO()
            book.save(raw)
            with page.expect_file_chooser() as chooser:
                page.locator('#import').click()
            chooser.value.set_files({'name':'导入.xlsx','mimeType':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','buffer':raw.getvalue()})

        schedule_order=content.locator('.identity-name').all_text_contents()
        assert schedule_order==models
        shared_models=page.locator('#model option').all_text_contents()
        page.get_by_role('button',name='竞品车型',exact=True).click()
        families=content.locator('tbody th').all_text_contents()
        assert families==['问界 M9','智界 RX','尚界 Z7','尚界 Z7T','车型乙','车型甲']
        assert page.locator('#model option').all_text_contents()==shared_models
        assert page.locator('#rival-series option').all_text_contents()==['全部车系',*families]
        check_tools()
        first=content.get_by_label('车型甲的竞品车型',exact=True)
        second=content.get_by_label('车型乙的竞品车型',exact=True)
        m9=content.get_by_label('问界 M9的竞品车型',exact=True)
        z7=content.get_by_label('尚界 Z7的竞品车型',exact=True)
        z7t=content.get_by_label('尚界 Z7T的竞品车型',exact=True)
        expect(first).to_have_value('')
        expect(second).to_have_value('')
        expect(content.get_by_text('指导价')).to_have_count(0)
        first.fill('竞品一, 竞品二')
        first.press('Enter')
        expect(first).to_have_value('竞品一、竞品二')
        second.fill('竞品一')
        first.fill('')
        page.locator('#undo').click()
        expect(first).to_have_value('竞品一、竞品二')
        expect(first).to_have_attribute('type','text')
        first_row=content.get_by_role('row').filter(has=page.get_by_label('车型甲的竞品车型',exact=True))
        tiles=first_row.locator('.rival-tile')
        expect(tiles).to_have_text(['竞品一','竞品二'])
        expect(tiles.first).to_be_visible()
        for width in (390,1440):
            page.set_viewport_size({'width':width,'height':850})
            assert first_row.evaluate('el=>el.getBoundingClientRect().right<=innerWidth')
        expect(page.get_by_role('button', name='批量粘贴')).to_have_count(0)
        assert dict(list(download('export')['竞品车型'].values)[1:])['车型甲']=='竞品一、竞品二'
        book=download('template')
        sheet=book['竞品车型']
        assert [cell.value for cell in sheet[1]]==['车系','竞品车型']
        assert sheet.max_row==1
        sheet.append(['尊界 V800','竞品预告'])
        upload(book)
        expect(dialog).to_contain_text('尊界 V800')
        page.locator('#cancel').click()
        expect(content.get_by_role('rowheader',name='尊界 V800',exact=True)).to_have_count(0)
        sheet.delete_rows(sheet.max_row)
        sheet.append(['车型甲','竞品二'])
        upload(book)
        expect(dialog).to_contain_text('车型甲')
        page.locator('#cancel').click()
        expect(first).to_have_value('竞品一、竞品二')
        upload(book)
        dialog.get_by_role('button',name='应用到编辑区').click()
        expect(first).to_have_value('竞品二')
        expect(second).to_have_value('竞品一')
        legacy=Workbook()
        legacy.active.title='竞品车型'
        for row in [('车型','竞品车型'),(models[2],'竞品三、竞品四'),(models[3],'竞品四、竞品五'),(models[4],None),
                    (combined,'竞品六')]:
            legacy.active.append(row)
        upload(legacy)
        dialog.get_by_role('button',name='应用到编辑区').click()
        expect(m9).to_have_value('竞品三、竞品四、竞品五')
        expect(z7).to_have_value('竞品六')
        expect(z7t).to_have_value('竞品六')
        z7.fill('竞品七')
        expect(z7t).to_have_value('竞品六')
        m9.fill('')
        expect(m9).to_have_value('')
        expect(first).to_have_value('竞品二')
        page.locator('#undo').click()
        expect(m9).to_have_value('竞品三、竞品四、竞品五')
        exported=list(download('export')['竞品车型'].values)
        assert exported[0]==('车系','竞品车型')
        assert [row[0] for row in exported[1:]]==families
        by_family=dict(exported[1:])
        assert by_family['车型乙']=='竞品一' and by_family['车型甲']=='竞品二'
        assert by_family['问界 M9']=='竞品三、竞品四、竞品五'
        page.get_by_role('button',name='购车权益',exact=True).click()
        check_tools()
        expect(content.get_by_text('车型甲 2026款',exact=True)).to_be_visible()
        benefit_order=['问界 M9 2025款','问界 M9 2027款','问界 M9 Ultra 2026款','智界RX 2027款',
                       '智界 RX 2028款',combined,'尚界 Z7 2027款','车型乙 2027款','车型甲 2026款']
        assert content.locator('tbody th').all_text_contents()==benefit_order
        assert page.locator('#model option').all_text_contents()==shared_models
        expect(content.get_by_role('rowheader',name='问界 M9',exact=True)).to_have_count(0)
        book=download('template')
        sheet=book['购车权益']
        assert [c.value for c in sheet[1]]==['适用车型','权益分类','权益项目','权益内容','适用版本','生效日期','结束日期']
        assert sheet.max_row==1
        sheet.append(['尊界 V800 2030款','','','预告权益'])
        upload(book)
        expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
        expect(dialog.get_by_role('checkbox',name='保留原名')).to_be_checked()
        dialog.get_by_role('button',name='取消').click()
        expect(content).not_to_contain_text('预告权益')
        sheet['A2']='尚界 Z7T/Z7 2026款'
        upload(book)
        expect(dialog.get_by_role('checkbox',name=combined,exact=True)).to_be_checked()
        page.locator('#confirm').click()
        expect(page.locator('#dialog-title')).to_have_text('导入预览')
        expect(dialog).to_contain_text(combined)
        dialog.get_by_role('button',name='应用到编辑区').click()
        ready(page)
        expect(content.locator('tbody').filter(has=page.get_by_role('rowheader',name=combined))).to_contain_text('预告权益')
        page.locator('#undo').click()
        ready(page)
        expect(content).not_to_contain_text('预告权益')
        sheet.delete_rows(sheet.max_row)
        sheet['A2']='问界 M9 2025款'
        sheet['A3']='问界 M9 2027款'
        sheet['D2']='质保'
        sheet['D3']='充电'
        upload(book)
        dialog.get_by_role('button',name='应用到编辑区').click()
        assert [(r[0],r[4]) for r in list(download('export')['购车权益'].values)[1:]]==[
            ('问界 M9 2025款','质保'),('问界 M9 2027款','充电')]
        content.locator('tbody').filter(has=page.get_by_text('车型甲 2026款',exact=True)).get_by_role('button',name='新增权益').click()
        expect(dialog.get_by_label('权益名称')).to_have_count(0)
        versions=dialog.get_by_role('group',name='适用版本')
        all_versions=versions.get_by_label('全部版本')
        long_range=versions.get_by_label('长续航版')
        flagship=versions.get_by_label('四驱旗舰版')
        expect(versions.locator('label')).to_have_text(['全部版本','长续航版','四驱旗舰版'])
        expect(all_versions).to_be_checked()
        long_range.check()
        expect(all_versions).not_to_be_checked()
        long_range.uncheck()
        expect(all_versions).to_be_checked()
        flagship.check()
        all_versions.check()
        expect(flagship).not_to_be_checked()
        long_range.check()
        flagship.check()
        dialog.get_by_label('生效日期').fill('2020-01-01')
        dialog.get_by_label('结束日期').fill('2020-01-31')
        category=dialog.get_by_label('权益分类',exact=True)
        expect(category.locator('option')).to_have_text(['未分类','明补','暗补','其他权益'])
        category.select_option('明补')
        dialog.get_by_label('权益项目',exact=True).fill('ADS标准补贴')
        dialog.get_by_label('权益内容').fill('首年保养')
        dialog.get_by_role('button',name='应用').click()
        expect(content).not_to_contain_text('首年保养')
        page.get_by_label('有效日期').fill('2020-01-31')
        expect(content).to_contain_text('首年保养')
        expect(content).to_contain_text('长续航版、四驱旗舰版')
        exported = download('export')
        assert next(r[1] for r in list(exported['购车权益'].values)[1:] if r[4]=='首年保养')=='长续航版\n四驱旗舰版'
        upload(exported)
        expect(page.get_by_text('与当前资料一致',exact=True)).to_be_visible()
        page.set_viewport_size({'width':390,'height':844})
        table=content.locator('.profile-table')
        assert table.evaluate('table=>table.clientWidth <= table.parentElement.clientWidth')
        container=table.locator('..').bounding_box()
        group=table.locator('tbody').filter(has=page.get_by_text('车型甲 2026款',exact=True))
        lock_fixture(directory, '焕新版')
        group.get_by_role('button',name='编辑',exact=True).click()
        expect(category).to_have_value('明补')
        expect(dialog.get_by_label('权益项目',exact=True)).to_have_value('ADS标准补贴')
        expect(long_range).to_be_checked()
        expect(flagship).to_be_checked()
        expect(versions.locator('label')).to_have_text(['全部版本','焕新版','四驱旗舰版','长续航版'])
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth')
        page.locator('#cancel').click()
        group.get_by_role('button',name='新增权益').click()
        expect(versions.locator('label')).to_have_text(['全部版本','焕新版','四驱旗舰版'])
        page.locator('#cancel').click()
        for label in ('新增权益','编辑'):
            action=group.get_by_role('button',name=label,exact=True)
            expect(action).to_be_visible()
            bounds=action.bounding_box()
            assert container['x'] <= bounds['x'] and bounds['x']+bounds['width'] <= container['x']+container['width']
        page.set_viewport_size({'width':1440,'height':850})
        page.locator('#save').click()
        ready(page)
        page.locator('#publish').click()
        dialog.get_by_role('button',name='确认发布').click()
        expect(dialog).to_be_hidden()
        page.reload()
        ready(page)
        page.get_by_role('button',name='竞品车型',exact=True).click()
        expect(first).to_have_value('竞品二')
        expect(second).to_have_value('竞品一')
        expect(m9).to_have_value('竞品三、竞品四、竞品五')
        state=page.request.get(url+'api/profiles/state').json()
        assert state['draft']==state['published']
        assert next((r.get('category'), r.get('item')) for r in state['published']['benefits'] if r['details']=='首年保养')==('明补','ADS标准补贴')
        assert next(r['version'] for r in state['published']['benefits'] if r['details']=='首年保养')==['长续航版','四驱旗舰版']
        assert {r['name']:r['models'] for r in state['published']['rivals']}=={
            '竞品一':['车型乙'],'竞品二':['车型甲'],'竞品三':['问界 M9'],'竞品四':['问界 M9'],'竞品五':['问界 M9'],
            '竞品六':['尚界 Z7T'],'竞品七':['尚界 Z7']}
        page.set_viewport_size({'width':390,'height':844})
        assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
        page.get_by_role('button',name='变更记录',exact=True).click()
        expect(content.locator('tbody tr').first).to_contain_text('车型资料')
        content.locator('tbody tr').first.get_by_role('button',name='查看差异').click()
        expect(dialog).to_contain_text('购车权益')
        expect(dialog.get_by_role('cell',name='长续航版、四驱旗舰版',exact=True)).to_be_visible()
        expect(dialog).to_contain_text('竞品车型')
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth')
        dialog.locator('#cancel').click()
        # Start from benefits, import a vehicle and both profiles together, then undo and save from other subpages.
        page.locator('[data-tab=schedule]').click()
        page.locator('[data-view=benefits]').click()
        bundled=download('template')
        bundled['车型与日程'].append(['问界 M6 2030款','首发'])
        bundled['购车权益'].append(['问界 M6 2030款','','','跨页权益'])
        bundled['竞品车型'].append(['问界 M6','跨页竞品'])
        upload(bundled)
        expect(dialog).to_contain_text('跨页权益')
        page.locator('#confirm').click()
        expect(content).to_contain_text('跨页权益')
        page.locator('[data-view=rivals]').click()
        rival=content.get_by_label('问界 M6的竞品车型',exact=True)
        expect(rival).to_have_value('跨页竞品')
        page.locator('#undo').click()
        expect(rival).to_have_count(0)
        page.locator('[data-view=schedule]').click()
        expect(content).not_to_contain_text('问界 M6 2030款')
        page.locator('#redo').click()
        expect(content).to_contain_text('问界 M6 2030款')
        page.locator('#save').click()
        ready(page)
        page.reload()
        ready(page)
        expect(content).to_contain_text('问界 M6 2030款')
        page.locator('[data-view=benefits]').click()
        expect(content).to_contain_text('跨页权益')
        page.locator('[data-view=rivals]').click()
        expect(rival).to_have_value('跨页竞品')
        page.close()


def check_new_rival_series(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, *_):
        page = browser.new_page(viewport={'width':390, 'height':844})
        page.goto(url)
        ready(page)
        fill_owner(page)
        rivals_tab = page.locator('[data-view=rivals]')
        rivals_tab.click()
        add = page.get_by_role('button', name='新增车系', exact=True)
        dialog = page.get_by_role('dialog')
        name = dialog.get_by_label('车系', exact=True)
        confirm = dialog.get_by_role('button', name='添加', exact=True)
        field = page.get_by_label('问界 M9的竞品车型', exact=True)
        expect(add).to_be_in_viewport()
        expect(page.locator('.rival-table tbody tr')).to_have_count(0)
        add.click()
        expect(name).to_be_focused()
        name.fill('问界 M9')
        confirm.click()
        expect(field).to_have_value('')
        assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
        page.locator('#undo').click()
        expect(field).to_have_count(0)
        page.locator('#redo').click()
        expect(field).to_have_value('')
        page.locator('#save').click()
        ready(page)
        page.reload()
        ready(page)
        page.locator('[data-view=schedule]').click()
        expect(page.locator('#content')).not_to_contain_text('问界 M9')
        rivals_tab.click()
        expect(field).to_have_value('')
        page.set_viewport_size({'width':1440,'height':850})
        page.locator('#search').fill('问界 M9')
        page.locator('#rival-series').select_option('问界 M9')
        add.click()
        name.fill('问界M9 Ultra 2027款')
        confirm.click()
        expect(page.locator('#dialog-error')).to_contain_text('问界 M9')
        expect(dialog).to_be_visible()
        name.fill('问界 M6')
        dialog.get_by_label('竞品车型',exact=True).fill('竞\x0b品甲、竞品乙')
        confirm.click()
        expect(page.get_by_label('问界 M6的竞品车型',exact=True)).to_have_value('竞品甲、竞品乙')
        page.locator('#publish').click()
        expect(dialog).to_contain_text('问界 M9')
        dialog.get_by_role('button',name='确认发布').click()
        expect(dialog).to_be_hidden()
        with page.expect_download() as download:
            page.locator('#export').click()
            dialog.locator('[name=source]').select_option('published')
            dialog.get_by_role('button',name='下载 Excel').click()
        book = load_workbook(BytesIO(download.value.path().read_bytes()),read_only=True)
        try:
            assert list(book['竞品车型'].values) == [('车系','竞品车型'),('问界 M6','竞品甲、竞品乙'),('问界 M9',None)]
            assert book['车型与日程'].max_row == 1
        finally:
            book.close()
        remove = page.get_by_role('button',name='移除问界 M6',exact=True)
        field_m6 = page.get_by_label('问界 M6的竞品车型',exact=True)
        remove.click()
        dialog.get_by_role('button',name='取消').click()
        expect(field_m6).to_have_value('竞品甲、竞品乙')
        remove.click()
        dialog.get_by_role('button',name='移除',exact=True).click()
        expect(field_m6).to_have_count(0)
        page.locator('#undo').click()
        expect(field_m6).to_have_value('竞品甲、竞品乙')
        page.close()
        with isolated_server(directory, readonly=True) as (readonly_url, *_):
            viewer = browser.new_page()
            viewer.goto(readonly_url)
            ready(viewer)
            viewer.locator('[data-view=rivals]').click()
            expect(viewer.get_by_role('rowheader',name='问界 M9',exact=True)).to_be_visible()
            expect(viewer.get_by_role('button',name='新增车系',exact=True)).to_have_count(0)
            expect(viewer.locator('[data-profile-action=remove-series]')).to_have_count(0)
            viewer.close()


def check_schedule_roster(browser):
    for width in (1440,390):
        with TemporaryDirectory() as directory, isolated_server(directory) as (url, *_):
            page=browser.new_page(viewport={'width':width,'height':844})
            page.goto(url)
            ready(page)
            fill_owner(page)
            dialog=page.get_by_role('dialog')
            def open_view(name):
                page.locator(f'[data-view="{name}"]').click()
                ready(page)
            open_view('schedule')
            page.get_by_role('button',name='新增车型',exact=True).click()
            dialog.get_by_label('代际名',exact=True).fill('问界 M9 2027款')
            page.locator('#confirm').click()
            expect(dialog).to_be_hidden()
            open_view('benefits')
            expect(page.get_by_role('rowheader',name='问界 M9 2027款')).to_be_visible()
            open_view('rivals')
            field=page.get_by_label('问界 M9的竞品车型',exact=True)
            field.fill('竞品甲、竞品乙')
            field.press('Tab')
            page.locator('#save').click()
            ready(page)
            page.reload()
            ready(page)
            page.locator('[data-tab=reporting]').click()
            expect(page.locator('.report-matrix [data-model="问界 M9 2027款"]').first).to_be_visible()
            page.locator('[data-tab=schedule]').click()
            open_view('schedule')
            edit=page.locator('#content').get_by_role('button',name='编辑',exact=True)
            expect(page.locator('#content')).not_to_contain_text('删除车型')
            edit.click()
            remove=dialog.get_by_text('删除车型',exact=True)
            remove.click()
            page.locator('#cancel').click()
            expect(dialog).to_be_hidden()
            edit.click()
            remove.click()
            dialog.get_by_role('button',name='确认删除车型').click()
            expect(dialog).to_be_hidden()
            open_view('rivals')
            expect(field).to_have_count(0)
            page.locator('#undo').click()
            expect(field).to_have_value('竞品甲、竞品乙')
            page.locator('#redo').click()
            expect(field).to_have_count(0)
            open_view('schedule')
            page.locator('#save').click()
            ready(page)
            page.reload()
            ready(page)
            expect(edit).to_have_count(0)
            page.close()


def check_event_scopes(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url,store,*_):
        campaign = CampaignStore(store.root)
        page = browser.new_page(viewport={'width':1440,'height':900})
        page.set_default_timeout(6000)
        errors = []
        page.on('pageerror',lambda exc:errors.append(str(exc)))
        page.goto(url)
        ready(page)
        fill_owner(page)
        form = page.locator('.event-form')
        grid = page.locator('.event-table')
        def choice(name):
            return form.get_by_role('checkbox',name=name,exact=True)
        def add(title,*names):
            page.get_by_role('button',name='新增事件').click()
            form.get_by_label('事件名称').fill(title)
            for name in names:
                choice(name).check()
            page.locator('#confirm').click()
            expect(form).to_be_hidden()
        def titles(*names):
            expect(grid.locator('tbody th')).to_have_text(list(names))

        page.locator('[data-view=events]').click()
        add('全系活动','鸿蒙智行')
        add('品牌活动','问界')
        labels = ['鸿蒙智行','问界','智界','享界','尊界','尚界']
        assert page.locator('#brand option').all_text_contents()==['全部品牌',*labels[1:]]
        assert page.locator('#model option').all_text_contents()==['全部车型']
        page.locator('#save').click()
        ready(page)
        assert [r['models'] for r in read(campaign.connect)['draft']['events']]==[['鸿蒙智行'],['问界']]

        # Later additions qualify dynamically, without editing the existing events.
        a,b,c,d = '问界 M9 2026款','问界 M8 2027款','智界 RX 2027款','其他车型'
        campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name)
                         for i,name in enumerate([a,b,c,d],2)],'日程维护人',publish=True)
        page.reload()
        ready(page)
        page.locator('[data-view=events]').click()
        assert page.locator('#model option').count()==5
        for name in (a,b,c,d):
            page.locator('#model').select_option(name)
            if name in (a,b):
                titles('全系活动','品牌活动')
            else:
                titles('全系活动')
        page.locator('#clear-filters').click()
        page.locator('#brand').select_option('智界')
        page.locator('#year').select_option('2027')
        titles('全系活动')
        page.locator('#clear-filters').click()
        page.locator('#search').fill('问界M8')
        titles('全系活动','品牌活动')
        page.locator('#clear-filters').click()
        add('联动活动','问界','享界',c)
        page.locator('#model').select_option(c)
        titles('全系活动','联动活动')
        page.locator('#export').click()
        page.locator('.campaign-export-models summary').click()
        page.locator('.campaign-export').get_by_label(c,exact=True).check()
        with page.expect_download() as download:
            page.locator('#confirm').click()
        book = load_workbook(BytesIO(download.value.path().read_bytes()))
        assert [r[1:3] for r in list(book['营销事件'].values)[1:]]==[
            ('全系活动','鸿蒙智行'),('联动活动','问界、享界、'+c)]
        book.close()
        page.locator('#clear-filters').click()
        page.set_viewport_size({'width':390,'height':844})
        page.get_by_role('button',name='新增事件').click()
        expect(form.locator('.event-scopes label')).to_have_text(labels)
        assert form.evaluate('el=>el.scrollWidth<=el.clientWidth+1')
        form.get_by_label('事件名称').fill('指定车型')
        choice(a).check()
        choice('问界').check()
        expect(choice(b)).to_be_checked()
        expect(choice(a)).to_be_disabled()
        choice('鸿蒙智行').check()
        expect(choice('问界')).to_be_disabled()
        expect(choice(d)).to_be_checked()
        choice('鸿蒙智行').uncheck()
        expect(choice('问界')).to_be_checked()
        expect(choice(c)).not_to_be_checked()
        choice('问界').uncheck()
        expect(choice(a)).to_be_checked()
        expect(choice(b)).not_to_be_checked()
        page.locator('#confirm').click()
        expect(grid.locator('tr').filter(has_text='指定车型').locator('.rival-tile')).to_have_text(a)
        page.locator('#publish').click()
        expect(page.locator('#dialog')).to_contain_text('联动活动')
        page.locator('#confirm').click()
        ready(page)
        rows = read(campaign.connect)['published']['events']
        assert [r['models'] for r in rows]==[['鸿蒙智行'],['问界'],['问界','享界',c],[a]]
        assert not errors, errors
        page.close()


def check_marketing_events(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        a, b = '问界 M9 2026款', '智界 RX 2027款'
        names = [a,b,*(f'其他车型{i}' for i in range(8))]
        campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name)
                         for i,name in enumerate(names,2)], '验收', publish=True)
        page = browser.new_page(viewport={'width':1440,'height':900})
        errors = []
        page.on('pageerror',lambda exc:errors.append(str(exc)))
        page.goto(url)
        ready(page)
        fill_owner(page)
        page.locator('[data-view=events]').click()
        expect(page.locator('#content')).to_contain_text('暂无营销事件')
        page.locator('#model').select_option(a)
        page.get_by_role('button',name='新增事件').click()
        dialog = page.get_by_role('dialog')
        expect(dialog.get_by_label(a)).to_be_checked()
        dialog.get_by_label('事件时间').fill('2026-12-14')
        dialog.get_by_label('时分').fill('19:30')
        dialog.get_by_label('事件名称').fill('冬季\x0b发布会')
        dialog.get_by_label('搜索相关车型').fill('智界RX')
        dialog.get_by_label(b).check()
        page.locator('#confirm').click()
        grid = page.locator('.event-table')
        expect(grid.locator('tbody th')).to_have_text('冬季发布会')
        expect(grid.locator('.rival-tile')).to_have_text([a,b])
        expect(grid.locator('time')).to_have_text('2026-12-14 19:30')
        assert grid.locator('time').evaluate('el=>el.getClientRects().length===1')
        page.locator('#model').select_option('')
        page.locator('#brand').select_option('问界')
        page.locator('#year').select_option('2026')
        expect(grid).to_be_visible()
        page.locator('#brand').select_option('')
        page.locator('#year').select_option('2027')
        expect(grid).to_be_visible()
        page.locator('#search').fill('其他')
        expect(grid).to_have_count(0)
        page.locator('[data-clear]').click()
        page.locator('#save').click()
        ready(page)
        expect(page.locator('#save')).to_be_disabled()
        assert not read(campaign.connect)['published'].get('events')
        page.reload()
        ready(page)
        page.set_viewport_size({'width':390,'height':844})
        page.locator('[data-view=events]').click()
        expect(grid).to_be_visible()
        assert grid.evaluate('el=>el.scrollWidth<=el.parentElement.clientWidth')
        grid.get_by_text('编辑').click()
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth')
        dialog.get_by_label('时分').fill('')
        dialog.get_by_label(a).uncheck()
        dialog.get_by_label(b).uncheck()
        page.locator('#confirm').click()
        expect(page.locator('#dialog-error')).to_have_text('请选择相关车型')
        dialog.get_by_label(b).check()
        page.locator('#confirm').click()
        expect(grid.locator('time')).to_have_text('2026-12-14')
        expect(grid.locator('.rival-tile')).to_have_text(b)
        grid.get_by_text('移除').click()
        page.locator('#confirm').click()
        expect(grid).to_have_count(0)
        page.locator('#undo').click()
        expect(grid).to_be_visible()
        with page.expect_download() as download:
            page.locator('#export').click()
            page.locator('#confirm').click()
        book = load_workbook(BytesIO(download.value.path().read_bytes()))
        sheet = book['营销事件']
        assert [cell.value for cell in sheet[2]][:3] == ['2026-12-14','冬季发布会',b]
        sheet['B2'] = '冬季新品发布会'
        raw = BytesIO()
        book.save(raw)
        book.close()
        with page.expect_file_chooser() as chooser:
            page.locator('#import').click()
        chooser.value.set_files({'name':'车型资料.xlsx','mimeType':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','buffer':raw.getvalue()})
        expect(dialog).to_contain_text('冬季新品发布会')
        page.locator('#confirm').click()
        expect(grid.locator('tbody th')).to_have_text('冬季新品发布会')
        assert page.evaluate('document.documentElement.scrollWidth<=innerWidth')
        page.locator('#publish').click()
        expect(dialog).to_contain_text('冬季新品发布会')
        page.locator('#confirm').click()
        ready(page)
        published = read(campaign.connect)['published']['events']
        assert len(published)==1 and published[0]['models']==[b] and published[0]['name']=='冬季新品发布会'
        page.locator('[data-tab=history]').click()
        page.locator('[data-history-source=profiles]').first.click()
        expect(dialog).to_contain_text('相关车型')
        expect(dialog).to_contain_text('冬季新品发布会')
        assert not errors, errors
        page.close()


def check_concurrent_benefits(browser):
    with TemporaryDirectory() as directory, patch.dict(os.environ, SOP_SOURCE_DIR=directory), isolated_server(directory) as (url, store, *_):
        lock_fixture(directory, '长续航版')
        campaign = CampaignStore(store.root)
        model = '车型甲 2026款'
        campaign.save(0,[dict(sheet='阶段汇总',row=2,col=1,value=model)],'初始化',publish=True)
        row = dict(id='first',model=model,version='',start='2020-01-01',end='',details='原礼包')
        other = dict(row,id='second',details='原补贴')
        save(campaign.connect,dict(benefits=[row,other],rivals=[]),0,'初始化',True)
        desktop = browser.new_page()
        mobile = browser.new_page(viewport={'width':390,'height':844})
        for page in (desktop,mobile):
            page.goto(url)
            ready(page)
            fill_owner(page)
            page.locator('[data-view=benefits]').click()

        def edit(page, ident, field, value):
            page.locator(f'[data-profile-action=edit][data-id="{ident}"]').click()
            page.get_by_role('dialog').get_by_label(field).fill(value)
            page.get_by_role('button',name='应用',exact=True).click()
            ready(page)

        def save_page(page):
            page.locator('#save').click()
            ready(page)

        edit(desktop,'first','权益内容','桌面礼包')
        edit(mobile,'second','权益内容','手机补贴')
        edit(mobile,'first','结束日期','2099-01-01')
        save_page(desktop)
        save_page(mobile)
        expect(mobile.locator('#save')).to_be_disabled()
        expect(mobile.locator('#content')).to_contain_text('桌面礼包')
        assert read(campaign.connect)['draft']['benefits'] == [
            dict(row,details='桌面礼包',end='2099-01-01'),dict(other,details='手机补贴')]

        edit(desktop,'first','权益内容','桌面新礼包')
        edit(mobile,'first','权益内容','手机新礼包')
        save_page(desktop)
        save_page(mobile)
        dialog = mobile.get_by_role('dialog',name='解决保存冲突')
        conflict = dialog.get_by_role('group',name='购车权益',exact=False)
        expect(conflict).to_have_count(1)
        expect(conflict).to_contain_text('桌面新礼包')
        expect(conflict).to_contain_text('手机新礼包')
        dialog.get_by_role('button',name='取消',exact=True).click()
        expect(mobile.locator('#save')).to_be_enabled()
        save_page(mobile)
        conflict.get_by_label('保留我的值',exact=False).check()
        dialog.get_by_role('button',name='保存所选结果').click()
        expect(dialog).to_be_hidden()
        expect(mobile.locator('#save')).to_be_disabled()
        mobile.locator('#publish').click()
        mobile.get_by_role('button',name='确认发布').click()
        ready(mobile)
        assert read(campaign.connect)['published']['benefits']==[
            dict(row,details='手机新礼包',end='2099-01-01'),dict(other,details='手机补贴')]
        desktop.close()
        mobile.close()


def check_benefit_matching(browser):
    source = '尊界 V800/V680 2026款'
    target = '尊界 V680&V800 2026款'
    other = '尊界 V680 2026款'
    known = [other, '尊界 V680&V800 2025款', '尚界 V680&V800 2026款', target, '智界 RX 2027款']
    for width in (1440,390):
        with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
            campaign = CampaignStore(store.root)
            campaign.save(0,[dict(sheet='阶段汇总',row=i,col=1,value=name)
                             for i,name in enumerate(known,2)],'初始',publish=True)
            first = dict(id='one',model=source,version='D5M',start='2020-01-01',end='',
                         category='明补',item='选配金',details='选配权益')
            second = dict(first,id='two',version='D3P',category='暗补',details='其他补贴')
            exact = dict(first,id='three',model='智界RX 2027款')
            original = dict(benefits=[first,second,exact],rivals=[])
            save(campaign.connect,original,0,'一页纸导入',False)
            page = browser.new_page(viewport={'width':width,'height':844})
            page.goto(url)
            ready(page)
            fill_owner(page)
            page.locator('[data-view=benefits]').click()
            ready(page)
            dialog = page.get_by_role('dialog',name='确认购车权益匹配')
            suggested = dialog.get_by_role('checkbox',name=target,exact=True)
            expect(dialog.locator('.benefit-match-row')).to_have_count(1)
            expect(suggested).to_be_checked()
            expect(dialog.locator('input:checked')).to_have_count(1)
            expect(dialog).to_contain_text(source)
            expect(dialog).to_contain_text('2 条')
            assert dialog.evaluate('d=>d.scrollWidth<=d.clientWidth && d.getBoundingClientRect().right<=innerWidth')
            expect(page.locator('#confirm')).to_be_in_viewport()
            page.locator('#cancel').click()
            expect(page.locator('#save')).to_be_disabled()
            expect(page.get_by_role('rowheader',name=source)).to_be_visible()
            page.locator('[data-profile-action=match]').click()
            suggested.uncheck()
            dialog.get_by_role('checkbox',name=other,exact=True).check()
            page.locator('#confirm').click()
            ready(page)
            expect(page.locator('tbody').filter(has=page.get_by_role('rowheader',name=other,exact=True))).to_contain_text('其他补贴')
            page.locator('#undo').click()
            ready(page)
            expect(page.get_by_role('rowheader',name=source)).to_be_visible()
            # With only benefits pending, publishing on any tab still opens the review.
            page.locator('[data-view=schedule]').click()
            expect(page.locator('#content').get_by_text(source,exact=True)).to_have_count(0)
            expect(page.locator('#model option')).not_to_contain_text([source])
            page.locator('#publish').click()
            ready(page)
            expect(suggested).to_be_checked()
            page.locator('#confirm').click()
            ready(page)
            expect(page.locator('#dialog-title')).to_have_text('核对发布变更')
            expect(page.locator('#dialog-body')).to_contain_text(source+' → '+target)
            assert read(campaign.connect)['draft']==original
            page.locator('#cancel').click()
            page.locator('#save').click()
            ready(page)
            saved=read(campaign.connect)
            assert saved['draft']['benefits']==[
                dict(first,model=target,sourceId='one',sourceModel=source),
                dict(second,model=target,sourceId='two',sourceModel=source),exact]
            assert saved['draft']['benefitModelMatches']=={source:target}
            assert not saved['published']['benefits']
            page.reload()
            ready(page)
            page.locator('[data-view=benefits]').click()
            ready(page)
            expect(page.locator('#dialog')).to_be_hidden()
            expect(page.get_by_role('rowheader',name=source)).to_have_count(0)
            expect(page.get_by_role('rowheader',name=target,exact=True)).to_have_count(1)
            page.close()


def check_deferred_benefit_publication(browser):
    name = '车型甲 2026款'
    for width in (1440,390):
        for match in ('车型','版本'):
            with TemporaryDirectory() as directory, patch.dict(os.environ,SOP_SOURCE_DIR=directory), \
                    isolated_server(directory) as (url,store,rules,_):
                lock_fixture(directory,'后驱 Max')
                campaign = CampaignStore(store.root)
                campaign.save(0,[dict(sheet='阶段汇总',row=2,col=1,value=name)],'初始',publish=match=='版本')
                old = dict(id='onepage-a',model=name,version='',start='2026-12-01',end='',details='原权益')
                save(campaign.connect,dict(benefits=[old],rivals=[]),0,'初始',True)
                local_match = match=='版本' and width==390
                row = dict(old,model='原车名' if match=='车型' or local_match else name,
                           version='Max' if match=='版本' else '',details='待匹配权益')
                draft = dict(benefits=[row],rivals=[])
                if match=='车型':
                    rule = rules.get()['draft']
                    rule['data']['gen_names'][0]['target'] = '新代际'
                    rules.save(rule['data'],rule['revision'],'甲')
                    headings = ['车型与日程、小订首销填报、渠道门店数','代际规则、电池与选配']
                else:
                    draft['events'] = [dict(id='e',name='车展',time='2026-12-12',models=['智界'])]
                    draft['rivals'] = [dict(id='r',name='竞品甲',version='',price='',models=['车型甲'])]
                    headings = ['营销事件、竞品车型']
                saved = save(campaign.connect,draft,1,'甲',False)
                page = browser.new_page(viewport={'width':width,'height':844})
                page.goto(url)
                ready(page)
                fill_owner(page)
                dialog = page.locator('#dialog')
                if local_match:
                    # Changing the generation updates the version options in this dialog.
                    page.locator('[data-view=benefits]').click()
                    ready(page)
                    dialog.locator('.generation summary').click()
                    dialog.get_by_role('checkbox',name=name,exact=True).check()
                    expect(dialog.get_by_role('checkbox',name='后驱 Max',exact=True)).to_be_checked()
                    dialog.get_by_role('checkbox',name='保留原名',exact=True).check()
                    page.locator('#cancel').click()
                page.locator('#publish').click()
                ready(page)
                expect(page.locator('#dialog-title')).to_have_text('核对发布变更')
                expect(dialog.get_by_role('heading',level=3)).to_have_text(headings)
                expect(dialog).to_contain_text('购车权益 · 匹配待确认，本次不发布')
                expect(dialog).not_to_contain_text('待匹配权益')
                expect(page.locator('#confirm')).to_be_enabled()
                page.locator('#cancel').click()
                assert read(campaign.connect)==saved
                page.locator('#publish').click()
                ready(page)
                page.locator('#confirm').click()
                ready(page)
                expect(dialog).to_be_hidden()
                after = read(campaign.connect)
                if match=='车型':
                    assert after==saved
                    assert campaign.published()['revision']==1
                    assert rules.get()['published']['data']['gen_names'][0]['target']=='新代际'
                else:
                    assert after['draft']==draft and after['published']==dict(draft,benefits=[old])
                    history = page.request.get(url+'api/change-history').json()['history']
                    assert [h['kind'] for h in history if h['source']=='profiles']==['发布','保存草稿','发布']
                    if local_match:
                        expect(page.locator('#save')).to_be_disabled()
                # With no other changes, the next review must finish the pending match.
                page.locator('#publish').click()
                ready(page)
                expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
                if local_match:
                    dialog.locator('.generation summary').click()
                    dialog.get_by_role('checkbox',name=name,exact=True).check()
                page.locator('#confirm').click()
                ready(page)
                expect(page.locator('#dialog-title')).to_have_text('核对发布变更')
                expect(dialog).to_contain_text('待匹配权益')
                page.locator('#confirm').click()
                ready(page)
                expect(dialog).to_be_hidden()
                final = read(campaign.connect)
                assert final['draft']==final['published']
                assert final['published']['benefits'][0]['details']=='待匹配权益'
                if match=='版本':
                    assert list(final['published']['benefitMatches'].values())==[{name:'后驱 Max'}]
                    assert final['published']['benefits'][0]['model']==name
                page.close()


def check_benefit_periods(browser):
    with TemporaryDirectory() as directory, patch.dict(os.environ, SOP_SOURCE_DIR=directory), isolated_server(directory) as (url,store,*_):
        campaign = CampaignStore(store.root)
        model = '车型甲 2026款'
        lock_fixture(directory,'长续航版')
        campaign.save(0,[dict(sheet='阶段汇总',row=2,col=1,value=model)],'初始化',publish=True)
        first = dict(id='a',model=model,version=['长续航版','四驱旗舰版'],category='明补',item='选配金',
                     details='10,000 元',start='2026-12-01',end='2027-01-04')
        second = dict(first,id='b',start='2027-01-05',end='2027-01-31',version=first['version'][::-1])
        third = dict(first,id='c',start='2027-02-01',end='2027-02-28')
        records = [second,dict(first,id='gap',start='2027-03-02',end='2027-03-10'),third,first]
        for key,fields in [('version',dict(version='长续航版')),('item',dict(item='尾款减免')),
                           ('category',dict(category='暗补')),('details',dict(details='8,000 元'))]:
            records.append(dict(first,id=key,start='2027-03-01',end='2027-03-01',**fields))
        records += [dict(first,id='overlap',start='2027-03-10',end='2027-03-12'),
                    dict(first,id='leap',start='2028-02-28',end='2028-02-29'),
                    dict(first,id='long',start='2028-03-01',end='')]
        data = dict(benefits=records,rivals=[])
        save(campaign.connect,data,0,'验收',True)
        page = browser.new_page(viewport={'width':1440,'height':850})
        page.goto(url)
        ready(page)
        fill_owner(page)
        page.locator('[data-view=benefits]').click()
        ready(page)
        grid = page.locator('.profile-table')
        dates = grid.locator('.benefit-period')
        dialog = page.locator('#dialog')
        view = grid.get_by_role('button',name='查看 3 期')
        for day in ('2026-12-01','2027-01-04','2027-01-05','2027-02-28'):
            page.get_by_label('有效日期').fill(day)
            expect(dates).to_have_text(['2026-12-01 至 2027-02-28'])
        view.click()
        expect(dialog.locator('li[aria-current=date]')).to_contain_text('2027-02-01 至 2027-02-28')
        page.locator('#cancel').click()
        page.get_by_label('全部日期').check()
        expect(dates).to_have_count(len(records)-3)
        expect(grid).to_contain_text('2028-02-28 至 长期')
        page.locator('#search').fill('2027-01-05')
        expect(dates).to_have_text(['2026-12-01 至 2027-02-28'])
        page.locator('#search').fill('')
        with page.expect_download() as export:
            page.locator('#export').click()
            page.locator('#confirm').click()
        book = load_workbook(BytesIO(export.value.path().read_bytes()))
        rows = list(book['购车权益'].values)[1:]
        assert len(rows)==len(records)
        assert {r[-1]:r[2:4] for r in rows}=={r['id']:(r['start'],r['end'] or None) for r in records}
        book.close()
        page.set_viewport_size({'width':390,'height':844})
        view.click()
        periods = dialog.locator('.benefit-periods li')
        expect(periods.locator('span:first-child')).to_have_text([
            '2026-12-01 至 2027-01-04','2027-01-05 至 2027-01-31','2027-02-01 至 2027-02-28'])
        assert dialog.evaluate('el=>el.scrollWidth<=el.clientWidth')
        periods.nth(1).get_by_text('编辑').click()
        expect(dialog.get_by_label('生效日期')).to_have_value(second['start'])
        dialog.get_by_label('权益内容').fill('9,000 元')
        page.locator('#confirm').click()
        expect(view).to_have_count(0)
        expect(grid).to_contain_text('9,000 元')
        page.locator('#undo').click()
        view.click()
        periods.nth(1).get_by_text('移除').click()
        expect(dialog).to_contain_text('2027-01-05 至 2027-01-31')
        page.locator('#confirm').click()
        expect(view).to_have_count(0)
        page.locator('#save').click()
        ready(page)
        state = read(campaign.connect)
        assert state['draft']['benefits']==records[1:]
        assert state['published']==data
        page.close()


def check_onepage_display(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, *_):
        campaign = CampaignStore(store.root)
        known = '问界 M9 2026款'
        extra = '享界 S9 2026款'
        campaign.save(0,[dict(sheet='阶段汇总',row=2,col=1,value=known)],'初始化',publish=True)
        item = dict(id='gift',model='问界M9 2026款',version='D5M',start='2020-01-01',end='',
                    category='明补',item='随车精品',details='基础礼包\n升级礼包')
        second = dict(item,id='cash',model=extra,category='暗补',item='现车优惠',details='现车补贴')
        extra_item = dict(second,id='stock',model=known)
        for width in (1440,390):
            page = browser.new_page(viewport={'width':width,'height':844})
            page.goto(url)
            ready(page)
            if width==1440:
                # A file may be imported after the workbench was opened.
                save(campaign.connect,dict(benefits=[extra_item,second,item],rivals=[]),0,'一页纸导入',False)
            page.locator('[data-view=benefits]').click()
            ready(page)
            expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
            expect(page.locator('.benefit-match-row')).to_have_count(1)
            expect(page.get_by_role('checkbox',name='保留原名')).to_be_checked()
            page.locator('#cancel').click()
            grid=page.locator('.profile-table')
            expect(grid.get_by_role('rowheader')).to_have_count(2)
            first=grid.locator('tbody').filter(has=page.get_by_role('rowheader',name=known,exact=True))
            expect(first).to_contain_text('基础礼包\n升级礼包')
            expect(first.locator('.benefit-category')).to_have_text(['明补','暗补'])
            expect(first.locator('.benefit-item')).to_have_text(['随车精品','现车优惠'])
            expect(grid.get_by_role('rowheader',name=extra)).to_be_visible()
            assert grid.evaluate('table=>table.clientWidth<=table.parentElement.clientWidth')
            if width==390:
                assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
                page.get_by_role('button',name='筛选',exact=True).click()
            page.locator('#model').select_option(extra)
            expect(grid.get_by_role('rowheader')).to_have_text([extra])
            expect(grid.locator('.benefit-item')).to_have_text('现车优惠')
            page.close()


if __name__=='__main__':
    with sync_playwright() as pw:
        browser=pw.chromium.launch(channel='msedge')
        check(browser)
        check_benefit_matching(browser)
        check_deferred_benefit_publication(browser)
        check_onepage_display(browser)
        check_benefit_periods(browser)
        check_concurrent_benefits(browser)
        check_marketing_events(browser)
        check_event_scopes(browser)
        check_new_rival_series(browser)
        check_schedule_roster(browser)
        browser.close()
    print('Product benefits and many-to-many competitor workflows passed.')
