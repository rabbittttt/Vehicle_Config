"""Exercise product-to-competitor relationships through the workbench editor."""
from tempfile import TemporaryDirectory

from playwright.sync_api import expect, sync_playwright

from browser_rules_check import isolated_server, ready
from campaign_store import CampaignStore


def check(browser):
    with TemporaryDirectory() as directory, isolated_server(directory) as (url, store, _, _):
        campaign = CampaignStore(store.root)
        campaign.save(0, [dict(sheet='车型汇总',row=i,col=1,value=name)
                          for i,name in enumerate(('产品甲 2026款','产品乙 2027款'),2)], '验收', publish=True)
        page = browser.new_page()
        page.goto(url)
        ready(page)
        page.locator('#data-tools').click()
        page.locator('#owner').fill('验收')
        page.locator('#data-tools').click()
        page.locator('#model').select_option('产品甲 2026款')
        page.get_by_role('button',name='竞品车型',exact=True).click()
        dialog = page.get_by_role('dialog')
        content = page.locator('#content')
        for rival in ('竞品一','竞品二'):
            page.get_by_role('button',name='新增竞品').click()
            dialog.get_by_label('竞品车型').fill(rival)
            dialog.get_by_label('指导价（万元）').fill('22.8')
            dialog.get_by_role('button',name='应用').click()
            expect(dialog).to_be_hidden()
        expect(content.locator('tbody tr')).to_have_count(2)
        page.locator('#model').select_option('产品乙 2027款')
        page.get_by_role('button',name='关联竞品').click()
        dialog.get_by_label('竞品一').check()
        dialog.get_by_label('竞品二').check()
        dialog.get_by_label('适用车型').select_option('产品甲 2026款')
        expect(dialog.get_by_label('竞品二')).to_be_checked()
        dialog.get_by_label('适用车型').select_option('产品乙 2027款')
        expect(dialog.get_by_label('竞品一')).to_be_checked()
        expect(dialog.get_by_label('竞品二')).to_be_checked()
        dialog.get_by_label('竞品二').uncheck()
        dialog.get_by_role('button',name='应用').click()
        expect(content.locator('tbody tr')).to_have_count(1)
        content.get_by_role('button',name='编辑').click()
        dialog.get_by_label('指导价（万元）').fill('21.8')
        dialog.get_by_role('button',name='应用').click()
        page.locator('#model').select_option('产品甲 2026款')
        expect(content).to_contain_text('21.8')
        page.get_by_role('button',name='关联竞品').click()
        dialog.get_by_label('竞品一').uncheck()
        dialog.get_by_role('button',name='应用').click()
        expect(content.locator('tbody tr')).to_have_count(1)
        expect(content).to_contain_text('竞品二')
        page.locator('#model').select_option('产品乙 2027款')
        expect(content).to_contain_text('竞品一')
        page.get_by_role('button',name='购车权益',exact=True).click()
        page.get_by_role('button',name='新增权益').click()
        dialog.get_by_label('权益名称').fill('首销权益')
        dialog.get_by_label('生效日期').fill('2020-01-01')
        dialog.get_by_label('结束日期').fill('2020-01-31')
        dialog.get_by_label('权益内容').fill('首年保养')
        dialog.get_by_role('button',name='应用').click()
        expect(content).not_to_contain_text('首年保养')
        page.get_by_label('有效日期').fill('2020-01-31')
        expect(content).to_contain_text('首年保养')
        page.locator('#save').click()
        ready(page)
        page.locator('#publish').click()
        dialog.get_by_role('button',name='确认发布').click()
        expect(dialog).to_be_hidden()
        page.reload()
        ready(page)
        page.get_by_role('button',name='竞品车型',exact=True).click()
        expect(content.locator('tbody tr')).to_have_count(2)
        state=page.request.get(url+'api/profiles/state').json()
        assert state['draft']==state['published']
        assert [r['models'] for r in state['published']['rivals']]==[['产品乙 2027款'],['产品甲 2026款']]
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
