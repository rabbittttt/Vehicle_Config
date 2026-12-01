"""Exercise product-to-competitor relationships through the workbench editor."""
from tempfile import TemporaryDirectory
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from playwright.sync_api import expect, sync_playwright

from browser_rules_check import SOURCE, isolated_server, ready
from campaign_store import CampaignStore


def rule_fixture(directory):
    source=Path(directory) / 'shared_config.py'
    source.write_text(SOURCE.replace('["纯电", "长续航"]','["纯电", "Ultra"]'),encoding='utf-8')
    return source


def check(browser):
    with TemporaryDirectory() as directory, isolated_server(directory,source=rule_fixture(directory)) as (url, store, _, _):
        campaign = CampaignStore(store.root)
        campaign.save(0, [dict(sheet='车型汇总',row=i,col=1,value=name)
                          for i,name in enumerate(('车型乙 2027款','车型甲 2026款'),2)], '验收', publish=True)
        page = browser.new_page()
        page.goto(url)
        ready(page)
        page.locator('#data-tools').click()
        page.locator('#owner').fill('验收')
        page.locator('#data-tools').click()
        dialog = page.get_by_role('dialog')
        content = page.locator('#content')
        def tools_for(title):
            for width in (390, 1440):
                page.set_viewport_size({'width':width,'height':850})
                for name in ('template','import','export','data-tools'):
                    expect(page.locator('#'+name)).to_be_in_viewport()
                page.locator('#data-tools').click()
                expect(page.get_by_role('button',name='运行路径')).to_be_visible()
                page.locator('#data-tools').click()
            expect(page.locator('#export')).to_have_attribute('title','导出'+title+'（Excel）')

        def download(control):
            with page.expect_download() as event:
                page.locator('#'+control).click()
            return load_workbook(BytesIO(event.value.path().read_bytes()))

        def upload(book):
            raw=BytesIO()
            book.save(raw)
            with page.expect_file_chooser() as chooser:
                page.locator('#import').click()
            chooser.value.set_files({'name':'导入.xlsx','mimeType':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','buffer':raw.getvalue()})

        schedule_order=content.locator('.identity-name').all_text_contents()
        assert schedule_order==['车型乙 2027款','车型甲 2026款']
        page.get_by_role('button',name='竞品车型',exact=True).click()
        assert content.locator('tbody th').all_text_contents()[:2]==schedule_order
        tools_for('竞品车型')
        first=content.get_by_label('车型甲 2026款的竞品车型')
        second=content.get_by_label('车型乙 2027款的竞品车型')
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
        assert dict(list(download('export').active.values)[1:])['车型甲 2026款']=='竞品一、竞品二'
        book=download('template')
        assert book.sheetnames==['竞品车型']
        sheet=book.active
        assert [cell.value for cell in sheet[1]]==['车型','竞品车型']
        own=next(row for row in sheet.iter_rows(min_row=2) if row[0].value=='车型甲 2026款')
        own[1].value='竞品二'
        upload(book)
        expect(dialog).to_contain_text('车型甲 2026款')
        page.locator('#cancel').click()
        expect(first).to_have_value('竞品一、竞品二')
        upload(book)
        dialog.get_by_role('button',name='应用到编辑区').click()
        expect(first).to_have_value('竞品二')
        expect(second).to_have_value('竞品一')
        exported=dict(list(download('export').active.values)[1:])
        assert exported['车型乙 2027款']=='竞品一' and exported['车型甲 2026款']=='竞品二'
        page.get_by_role('button',name='购车权益',exact=True).click()
        tools_for('购车权益')
        expect(content.get_by_text('车型甲 2026款',exact=True)).to_be_visible()
        assert content.locator('tbody th').all_text_contents()[:2]==schedule_order
        book=download('template')
        assert book.sheetnames==['购车权益']
        assert [c.value for c in book.active[1]]==['车型','适用版本','生效日期','结束日期','权益内容','编号']
        assert [book.active.cell(r,1).value for r in (2,3)]==schedule_order
        book.active['E2']='质保'
        upload(book)
        dialog.get_by_role('button',name='应用到编辑区').click()
        assert list(download('export').active.values)[1][4]=='质保'
        content.locator('tbody').filter(has=page.get_by_text('车型甲 2026款',exact=True)).get_by_role('button',name='新增权益').click()
        expect(dialog.get_by_label('权益名称')).to_have_count(0)
        versions=dialog.get_by_role('combobox',name='适用版本')
        assert set(versions.locator('option').all_text_contents())=={'全部版本','长续航版','长续航','Ultra'}
        versions.select_option('长续航版')
        dialog.get_by_label('生效日期').fill('2020-01-01')
        dialog.get_by_label('结束日期').fill('2020-01-31')
        dialog.get_by_label('权益内容').fill('首年保养')
        dialog.get_by_role('button',name='应用').click()
        expect(content).not_to_contain_text('首年保养')
        page.get_by_label('有效日期').fill('2020-01-31')
        expect(content).to_contain_text('首年保养')
        expect(content).to_contain_text('长续航版')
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
        state=page.request.get(url+'api/profiles/state').json()
        assert state['draft']==state['published']
        assert [r['models'] for r in state['published']['rivals']]==[['车型乙 2027款'],['车型甲 2026款']]
        page.set_viewport_size({'width':390,'height':844})
        assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
        page.get_by_role('button',name='变更记录',exact=True).click()
        expect(content.locator('tbody tr').first).to_contain_text('车型资料')
        page.close()


if __name__=='__main__':
    with sync_playwright() as pw:
        browser=pw.chromium.launch(channel='msedge')
        check(browser)
        browser.close()
    print('Product benefits and many-to-many competitor workflows passed.')
