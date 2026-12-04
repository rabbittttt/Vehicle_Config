"""Exercise product-to-competitor relationships through the workbench editor."""
from tempfile import TemporaryDirectory
from io import BytesIO
from pathlib import Path
import os
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from playwright.sync_api import expect, sync_playwright

from browser_rules_check import SOURCE, fill_owner, isolated_server, ready
from campaign_store import CampaignStore
from product_profiles import LOCK_WORKBOOK


def rule_fixture(directory):
    source=Path(directory) / 'shared_config.py'
    rules=SOURCE.replace('["纯电", "长续航"]','["纯电", "Ultra"]')
    rules=rules.replace('GEN_DISPLAY_NAME_MAP = {', 'GEN_DISPLAY_NAME_MAP = {"车型预告": "尊界 V800 2030款", ')
    source.write_text(rules,encoding='utf-8')
    return source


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
    with TemporaryDirectory() as directory, patch.dict(os.environ, SOP_SOURCE_DIR=directory), isolated_server(directory,source=rule_fixture(directory)) as (url, store, _, _):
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
            assert set(book.sheetnames)=={'车型与日程','购车权益','竞品车型'}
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
        first.focus()
        first.evaluate('''el=>{
            const data=new DataTransfer();
            data.setData('text/plain','竞品一\\n竞品二');
            el.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
        }''')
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
        def batch():
            page.get_by_role('button',name='批量粘贴',exact=True).click()
            return dialog.get_by_role('textbox',name='竞品车型')
        paste=batch()
        dialog.get_by_role('combobox',name='车系').select_option('车型甲')
        paste.fill('竞品二、竞品三、竞品三')
        dialog.get_by_role('button',name='应用').click()
        expect(tiles).to_have_text(['竞品一','竞品二','竞品三'])
        page.locator('#undo').click()
        paste=batch()
        paste.fill('车型甲、竞品三\n未知车系、竞品四')
        dialog.get_by_role('button',name='应用').click()
        expect(dialog).to_contain_text('第 2 行车系不存在')
        expect(tiles).to_have_text(['竞品一','竞品二'])
        page.locator('#cancel').click()
        first.evaluate('''(el,text)=>{
            const data=new DataTransfer();
            data.setData('text/plain',text);
            el.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
        }''','车系\t竞品车型\r\n车型甲\t竞品二、竞品三\r\n车型乙\t竞品四')
        expect(dialog.get_by_role('combobox',name='车系')).to_have_value('')
        dialog.get_by_role('button',name='应用').click()
        expect(tiles).to_have_text(['竞品一','竞品二','竞品三'])
        expect(second).to_have_value('竞品一、竞品四')
        page.locator('#undo').click()
        expect(second).to_have_value('竞品一')
        expect(tiles).to_have_text(['竞品一','竞品二'])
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
        assert sheet.column_dimensions['G'].hidden
        assert [c.value for c in sheet[1]]==['车型','适用版本','生效日期','结束日期','权益内容','权益分类','编号']
        assert sheet.max_row==1
        sheet.append(['尊界 V800 2030款','','','','预告权益',''])
        upload(book)
        expect(page.locator('#error-notice')).to_contain_text('车型不存在')
        sheet.delete_rows(sheet.max_row)
        sheet['A2']='问界 M9 2025款'
        sheet['A3']='问界 M9 2027款'
        sheet['E2']='质保'
        sheet['E3']='充电'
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
        expect(category.locator('option')).to_have_text(['未分类','选配金','定向选配优惠','尾款减免','ADS标准补贴','随车礼包','积分赠送',
                                                        '未提车补贴','现车优惠','交付激励','展车优惠','增换购补贴','精英大客户'])
        category.select_option('ADS标准补贴')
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
        expect(category).to_have_value('ADS标准补贴')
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
        assert next(r.get('category') for r in state['published']['benefits'] if r['details']=='首年保养')=='ADS标准补贴'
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
        bundled['购车权益'].append(['问界 M6 2030款','','','','跨页权益',''])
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
        dialog.get_by_label('竞品车型',exact=True).fill('竞品甲、竞品乙')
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
            remove=page.locator('#content').get_by_role('button',name='删除车型',exact=True)
            remove.click()
            page.locator('#cancel').click()
            expect(dialog).to_be_hidden()
            expect(remove).to_be_visible()
            remove.click()
            page.locator('#confirm').click()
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
            expect(remove).to_have_count(0)
            page.close()


if __name__=='__main__':
    with sync_playwright() as pw:
        browser=pw.chromium.launch(channel='msedge')
        check(browser)
        check_new_rival_series(browser)
        check_schedule_roster(browser)
        browser.close()
    print('Product benefits and many-to-many competitor workflows passed.')
