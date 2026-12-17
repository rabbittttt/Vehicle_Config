"""Exercise in-place editing, safe dismissal and context-aware actions with synthetic data."""
import tempfile

from playwright.sync_api import expect, sync_playwright

from browser_campaign import check_draft_status_everywhere
from browser_rules_check import add_vehicle, fill_owner, isolated_server, ready, switch_view
from campaign_store import CampaignStore
import product_profiles


def check_header_actions(page, tab):
    actions = page.locator('header .top-actions :is(#template, #import, #export, #data-tools):visible')
    expected = ['template', 'import', 'export', 'data-tools']
    expect(actions).to_have_count(len(expected))
    assert actions.evaluate_all('buttons => buttons.map(button => button.id)') == expected
    if tab == 'history':
        for name in ('template', 'import', 'export'):
            expect(page.locator('#'+name)).to_be_disabled()
    boxes = [button.bounding_box() for button in actions.all()]
    center_y = boxes[0]['y'] + boxes[0]['height'] / 2
    assert all(box['y'] <= center_y <= box['y'] + box['height'] for box in boxes), tab
    assert all(left['x'] + left['width'] <= right['x'] + 1 for left, right in zip(boxes, boxes[1:])), tab
    assert boxes[0]['x'] >= 0 and boxes[-1]['x'] + boxes[-1]['width'] <= page.viewport_size['width'] + 1, tab
    reference = actions.first.evaluate("b => [b.offsetHeight, getComputedStyle(b).borderRadius, getComputedStyle(b).fontSize]")
    row_height = 36 if page.viewport_size["width"] <= 700 else 30
    for button in page.locator('#actions > button:visible').all():
        actual = button.evaluate("b => [b.offsetHeight, getComputedStyle(b).borderRadius, getComputedStyle(b).fontSize]")
        assert actual == [row_height, *reference[1:]] and row_height <= reference[0], (tab, button.inner_text(), actual, reference)
    if page.viewport_size['width'] > 700:
        nav = page.locator('header nav').bounding_box()
        assert nav['y'] <= center_y <= nav['y'] + nav['height'], tab
        assert nav['x'] + nav['width'] <= boxes[0]['x'] + 1, tab


def test_editor(browser):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory) as (url, store, rules, _):
        page = browser.new_page(viewport={"width": 1120, "height": 820})
        errors = []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.goto(url)
        ready(page)
        expect(page.locator("#publish")).to_be_disabled()
        expect(page.locator("#status")).to_have_text("配置草稿 · 无待发布变更")
        expect(page.locator("#status")).to_have_attribute("data-state", "clean")
        add = page.locator('[data-campaign-action="add-stage"]')
        add.click()
        name = page.get_by_label("代际名", exact=True)
        expect(name).to_be_focused()
        page.keyboard.press("Escape")
        expect(page.locator("#dialog")).to_be_hidden()
        expect(add).to_be_focused()
        add.click()
        name.fill("尚在填写的车型")
        name.press("Escape")
        expect(page.get_by_role("button", name="继续编辑")).to_be_focused()
        page.get_by_role("button", name="继续编辑").click()
        expect(name).to_have_value("尚在填写的车型")
        expect(name).to_be_focused()
        page.locator("#close").click()
        page.get_by_role("button", name="放弃输入").click()
        expect(add).to_be_focused()
        expect(page.locator("#save")).to_be_disabled()

        add.click()
        name.fill("未保存车型甲")
        page.get_by_label("小订开始日期", exact=True).fill("2026-11-01")
        page.get_by_label("小订结束日期", exact=True).fill("2026-11-03")
        page.locator("#confirm").click()
        ready(page)
        expect(page.locator("#content")).to_contain_text("未保存车型甲")
        page.keyboard.press("Control+z")
        expect(page.locator("#content")).not_to_contain_text("未保存车型甲")
        page.keyboard.press("Control+Shift+z")
        expect(page.locator("#content")).to_contain_text("未保存车型甲")
        check_draft_status_everywhere(page, "配置草稿 · 有未保存修改")
        expect(page.locator("#status")).to_have_attribute("data-state", "dirty")
        expect(page.locator("#export")).to_have_accessible_name("导出车型资料（Excel）")
        expect(page.locator("#template")).to_be_enabled()
        expect(page.locator("#import")).to_be_visible()
        expect(page.locator("#import")).to_have_accessible_name("导入")
        expect(page.locator("#import")).to_have_attribute("title", "导入车型资料（Excel）")
        switch_view(page, "reporting", "dailyOrders")
        expect(page.locator('[data-campaign-action=batch]')).to_have_count(0)
        expect(page.locator('.report-matrix tr[data-model="未保存车型甲"] [data-campaign-action=report-entry]')).to_be_visible()
        expect(page.locator("#export")).to_have_accessible_name("导出小订首销填报（Excel）")
        excel_captions = page.locator("#template span, #import span, #export span")

        switch_view(page, "generation", "gen_names")
        expect(excel_captions).to_have_text(["模板", "导入", "导出"])
        expect(page.locator("#template")).to_have_accessible_name("下载代际规则模板（Excel）")
        expect(page.locator("#import")).to_have_accessible_name("导入")
        expect(page.locator("#import")).to_have_attribute("title", "导入代际规则（Excel）")
        expect(page.locator("#export")).to_have_accessible_name("导出代际规则（Excel）")
        expect(page.locator("#publish")).to_be_enabled()
        page.locator('[data-rule-action="edit"]').click()
        target = page.locator('[name="target"]')
        original = target.input_value()
        target.fill("规则临时修改")
        page.locator("#cancel").click()
        page.get_by_role("button", name="继续编辑").click()
        target.fill(original)
        page.locator("#close").click()
        expect(page.locator("#dialog")).to_be_hidden()
        expect(page.locator("#save")).to_be_disabled()
        expect(page.locator("#status")).to_have_text("配置草稿 · 有未保存修改")

        switch_view(page, "options", "battery_rules")
        page.set_viewport_size({"width": 420, "height": 780})
        down = page.locator('[data-rule-action="down"]').first
        rule_id = down.get_attribute("data-rule-id")
        up = page.locator(f'[data-rule-id="{rule_id}"][data-rule-action="up"]')
        rule_scroll = page.locator("#content .scroll")
        down.scroll_into_view_if_needed()
        down.focus()
        rule_position = rule_scroll.evaluate("node => node.scrollLeft")
        assert rule_position > 0
        down.press("Enter")
        expect(up).to_be_focused()
        assert rule_scroll.evaluate("node => node.scrollLeft") == rule_position
        up.press("Enter")
        expect(down).to_be_focused()
        expect(page.locator("#save")).to_be_disabled()
        page.set_viewport_size({"width": 1120, "height": 820})
        page.locator("#search").fill("长续航")
        expect(page.locator("#content tbody tr")).to_have_count(1)
        expect(page.locator('[data-rule-action="up"],[data-rule-action="down"]')).to_have_count(0)
        page.locator("#search").fill("")
        extra = rules.get()["draft"]
        for i in range(40):
            extra["data"]["battery_rules"].append(dict(id=f"battery-{i}", generation=[f"代际{i}"], version=[], sku=[], capacity="80度"))
        rules.save(extra["data"], extra["revision"], "验收")
        page.locator("#reload").click()
        ready(page)
        boundary = page.locator('[data-rule-id="battery-37"][data-rule-action="down"]')
        boundary.press("Enter")
        expect(page.locator("#pagination")).to_contain_text("第 2 / 2 页")
        expect(boundary).to_be_focused()
        page.locator('[data-rule-id="battery-37"][data-rule-action="up"]').press("Enter")
        expect(page.locator("#pagination")).to_contain_text("第 1 / 2 页")
        assert not errors, errors
        page.close()


def test_reload_drafts(browser):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory) as (url, store, rules, _):
        campaign = CampaignStore(store.root)
        campaign.save(0, [dict(sheet="阶段汇总", row=2, col=1, value="问界 M9 2026款")], "验收", publish=True)
        page = browser.new_page(viewport={"width": 1120, "height": 820})
        page.route("**/api/session", lambda route: route.fulfill(status=503, json={"error":"会话暂不可用"}), times=1)
        page.goto(url)
        reload_button = page.locator("footer #reload")
        expect(page.locator("#error-notice")).to_have_text("会话暂不可用")
        reload_button.click()
        ready(page)
        expect(page.locator("#content")).to_contain_text("问界 M9 2026款")

        add_vehicle(page)
        switch_view(page, "schedule", "rivals")
        rival = page.get_by_label("问界 M9的竞品车型", exact=True)
        rival.fill("待定竞品")
        switch_view(page, "generation", "gen_names")
        page.locator('[data-rule-action="edit"]').click()
        page.locator('[name="target"]').fill("待定代际名")
        page.locator("#confirm").click()
        ready(page)

        def prompt(group):
            reload_button.click()
            dialog = page.get_by_role("dialog", name="放弃未保存的修改？")
            expect(dialog).to_contain_text(group)
            expect(dialog.get_by_role("button", name="取消", exact=True)).to_be_focused()
            return dialog

        switch_view(page, "schedule", "benefits")
        dialog = prompt("车型资料")
        dialog.get_by_role("button", name="取消", exact=True).click()
        switch_view(page, "schedule", "rivals")
        expect(rival).to_have_value("待定竞品")
        for tab, view, group in [
            ("schedule", "benefits", "车型资料"),
            ("options", "battery_rules", "代际规则、电池与选配"),
        ]:
            switch_view(page, tab, view)
            expect(page.locator("#save")).to_be_enabled()
            dialog = prompt(group)
            dialog.get_by_role("button", name="放弃修改并载入").click()
            expect(dialog).to_be_hidden()
            expect(page.locator("#notice")).to_have_text("已重新载入草稿")
            expect(page.locator("#save")).to_be_disabled()
        switch_view(page, "schedule", "rivals")
        expect(rival).to_have_value("")
        switch_view(page, "generation", "gen_names")
        expect(page.locator("#content")).not_to_contain_text("待定代际名")
        switch_view(page, "schedule", "schedule")
        expect(page.locator("#content")).not_to_contain_text("未保存车型甲")

        button_during_request = []
        def observe_reload(route):
            button_during_request.append((reload_button.is_visible(), reload_button.is_disabled()))
            route.continue_()
        page.route("**/api/campaign/state", observe_reload, times=1)
        reload_button.click()
        ready(page)
        assert button_during_request == [(True, True)]

        page.set_viewport_size({"width": 320, "height": 740})
        for tab, view in [("schedule","schedule"), ("schedule","benefits"), ("schedule","rivals"),
                          ("reporting","dailyOrders"), ("generation","gen_names"), ("options","battery_rules")]:
            switch_view(page, tab, view)
            expect(reload_button).to_have_accessible_name("重新载入草稿")
            expect(reload_button).to_be_in_viewport(ratio=1)
            expect(reload_button).to_be_enabled()
        switch_view(page, "history")
        expect(reload_button).to_have_accessible_name("刷新记录")
        expect(reload_button).to_be_in_viewport(ratio=1)
        expect(page.locator("#content")).to_contain_text("验收")
        draft = rules.get()["draft"]
        draft["data"]["gen_names"][0]["target"] = "刚保存的代际"
        rules.save(draft["data"], draft["revision"], "另一位维护人")
        reload_button.click()
        expect(page.locator("#content")).to_contain_text("另一位维护人")
        page.close()


def test_history_preview(browser):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory) as (url, store, rules, _):
        campaign = CampaignStore(store.root)
        edits = [dict(sheet='阶段汇总',row=i+2,col=1,value=f'车型{i}') for i in range(43)]
        campaign.save(0, edits, '日程维护人', publish=True)
        draft = rules.get()['draft']
        draft['data']['option_prices'][0]['price'] = 0
        rules.save(draft['data'], draft['revision'], '规则维护人')
        event = dict(id='a',time='2026-12-12',name='发布会 <A>',models=['问界'])
        product_profiles.save(campaign.connect,dict(benefits=[],rivals=[],events=[event]),0,'营销维护人',True)
        page = browser.new_page(viewport=dict(width=1440,height=900))
        page.goto(url)
        ready(page)
        switch_view(page, 'history')
        table = page.locator('.history-table')
        expect(table).to_contain_text('发布会 <A>')
        expect(table).to_contain_text('金额 3000 → 0')
        assert table.locator('th').last.bounding_box()['width'] > table.bounding_box()['width'] * .45
        row = table.locator('tr').filter(has_text='日程维护人')
        expect(row.locator('li')).to_have_count(6)
        toggle = row.locator('summary')
        expect(toggle).to_contain_text('展开其余 37 项变更')
        toggle.click()
        expect(row.locator('li')).to_have_count(40)
        row.get_by_role('button',name='加载更多').click()
        expect(row.locator('li')).to_have_count(43)
        expect(row.locator('li').last).to_contain_text('车型42')
        toggle.click()
        expect(row.locator('li:visible')).to_have_count(6)
        page.set_viewport_size(dict(width=390,height=844))
        toggle.click()
        expect(row.locator('li:visible')).to_have_count(43)
        assert table.evaluate('t=>t.parentElement.scrollWidth<=t.parentElement.clientWidth')
        row.get_by_role('button',name='查看差异').click()
        expect(page.locator('#dialog')).to_contain_text('车型0')
        page.close()


def test_readonly(browser):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory, readonly=True) as (url, store, rules, _):
        CampaignStore(store.root).save(0, [dict(sheet="阶段汇总", row=2, col=1, value="已发布车型")], "验收", publish=True)
        draft = rules.get()["draft"]
        draft["data"]["gen_names"][0]["target"] = "历史名称"
        rules.save(draft["data"], draft["revision"], "验收")
        page = browser.new_page()
        page.goto(url)
        ready(page)
        expect(page.locator("#status")).to_contain_text("只读")
        page.get_by_role("button", name="重新载入草稿", exact=True).click()
        expect(page.locator("#notice")).to_have_text("已重新载入草稿")
        page.locator("#data-tools").click()
        expect(page.locator("#reload-rules")).to_be_hidden()
        page.get_by_role("button", name="运行路径").click()
        for label, path in [
            ("车型资料、小订首销填报数据库", store.root / "campaigns" / "campaigns.sqlite3"),
            ("电池与选配、代际规则数据库", store.root / "rules" / "rules.sqlite3"),
        ]:
            term = page.locator("#dialog").get_by_text(label, exact=True)
            expect(term.locator("xpath=following-sibling::dd[1]")).to_have_text(str(path.resolve()))
        page.locator("#cancel").click()
        expect(page.locator("#content")).to_contain_text("已发布车型")
        expect(page.locator('[data-campaign-action="add-stage"]')).to_have_count(0)
        page.get_by_role("button", name="查看", exact=True).click()
        expect(page.locator("#dialog output").first).to_have_text("已发布车型")
        expect(page.locator("#confirm")).to_be_hidden()
        page.locator("#cancel").click()
        switch_view(page, "options", "option_prices")
        expect(page.locator("#content")).to_contain_text("天窗")
        expect(page.locator("[data-rule-action]")).to_have_count(0)
        expect(page.locator("#export")).to_be_enabled()
        switch_view(page, "history")
        for source_name in ("日程与填报", "订单规则"):
            expect(page.get_by_role("cell", name=source_name)).to_be_visible()
        rules_record = page.get_by_role("row").filter(has=page.get_by_role("cell", name="订单规则"))
        rules_record.get_by_role("button", name="查看差异").click()
        expect(page.locator("#dialog")).to_contain_text("历史名称")
        expect(page.get_by_role("button", name="恢复到编辑区")).to_have_count(0)
        expect(page.locator("#cancel")).to_have_text("关闭")
        page.locator("#cancel").click()
        expect(page.locator("#dialog")).to_be_hidden()
        page.close()


def test_publication_refreshes_other_drafts(browser, width=1120):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory) as (url, store, rules, _):
        campaign = CampaignStore(store.root)
        model = "问界 M9 2026款"
        campaign.save(0, [dict(sheet="阶段汇总", row=2, col=1, value=model)], "日程维护人")
        page = browser.new_page(viewport={"width": width, "height": 820})
        page.goto(url)
        ready(page)
        fill_owner(page)
        switch_view(page, "schedule", "benefits")
        page.locator("#publish").click()
        dialog = page.locator("#dialog")
        expect(dialog.get_by_role("heading", level=3)).to_have_text(["车型与日程、小订首销填报、渠道门店数"])

        # A colleague saves in two other modules after the preview was opened.
        benefit = dict(id="benefit", model=model, version="", details="核对期间新增的权益", start="2020-01-01", end="")
        product_profiles.save(campaign.connect, dict(benefits=[benefit], rivals=[]), 0, "权益维护人", False)
        rule = rules.get()["draft"]
        rule["data"]["gen_names"][0]["target"] = "核对期间修改的代际"
        rules.save(rule["data"], rule["revision"], "规则维护人")

        dialog.get_by_role("button", name="确认发布").click()
        expect(dialog).to_be_hidden()
        expect(page.locator("#content")).to_contain_text(benefit["details"])
        expect(page.locator("#status")).to_have_text("配置草稿 · 待发布")
        switch_view(page, "generation", "gen_names")
        expect(page.locator("#content")).to_contain_text("核对期间修改的代际")
        assert campaign.published()["revision"] == 1
        assert product_profiles.read(campaign.connect)["published"]["benefits"] == []
        assert rules.get()["published"]["data"]["gen_names"][0]["target"] != "核对期间修改的代际"
        page.close()


def test_publication_retry(browser, *, lose_campaign_response=False, concurrent_rule_save=False):
    with tempfile.TemporaryDirectory() as directory, isolated_server(directory) as (url, store, rules, source):
        campaign = CampaignStore(store.root)
        if lose_campaign_response:
            draft = rules.get()["draft"]
            draft["data"]["gen_names"][0]["target"] = "待发布代际"
            rules.save(draft["data"], draft["revision"], "测试维护人")

        page = browser.new_page()
        publications = []
        lost_response_status = []

        def publish_request(route):
            group = route.request.url.split("/api/")[1]
            publications.append(group)
            if lose_campaign_response and publications == ["campaign/publish"]:
                # Forward the real unsaved edits and discard only the response to the browser.
                response = route.fetch()
                lost_response_status.append(response.status)
                response.dispose()
                route.abort("failed")
            elif not lose_campaign_response and not concurrent_rule_save and len(publications) == 2:
                route.fulfill(status=503, json={"error": "规则服务暂时不可用"})
            else:
                route.continue_()

        page.route("**/api/*/publish", publish_request)
        page.goto(url)
        ready(page)
        fill_owner(page)
        if lose_campaign_response:
            # The home page must include a saved rule draft before opening any rule view.
            expect(page.locator("#status")).to_be_visible()
            expect(page.locator("#status")).to_have_text("配置草稿 · 待发布")
        else:
            switch_view(page, "generation", "gen_names")
            page.locator('[data-rule-action="edit"]').click()
            page.locator('[name="target"]').fill("待发布代际")
            page.locator("#confirm").click()
            ready(page)
            check_draft_status_everywhere(page, "配置草稿 · 有未保存修改")
            expect(page.locator("#status")).to_have_attribute("data-state", "dirty")
            switch_view(page, "generation", "gen_names")
            page.locator("#save").click()
            ready(page)
            check_draft_status_everywhere(page, "配置草稿 · 待发布")
            expect(page.locator("#status")).to_have_attribute("data-state", "pending")
        add_vehicle(page)
        switch_view(page, "history")
        expect(page.locator("#status")).to_have_text("配置草稿 · 有未保存修改")
        publish = page.get_by_role("button", name="发布", exact=True)
        confirm = page.get_by_role("button", name="确认发布", exact=True)
        dialog = page.locator("#dialog")
        publish.click()
        for group in ("车型与日程、小订首销填报、渠道门店数", "代际规则、电池与选配"):
            expect(dialog).to_contain_text(group)
        page.locator("#cancel").click()
        expect(dialog).to_be_hidden()
        assert publications == []
        assert campaign.published()["revision"] == 0
        assert rules.get()["published"]["data"]["gen_names"][0]["target"] != "待发布代际"


        publish.click()
        owner = dialog.get_by_label("本次维护人")
        expect(owner).to_have_count(1)
        owner.fill("统一发布维护人")
        if concurrent_rule_save:
            latest = rules.get()["draft"]
            latest["data"]["gen_names"][0]["target"] = "其他人保存的新代际"
            rules.save(latest["data"], latest["revision"], "其他维护人")
        confirm.click()
        if lose_campaign_response:
            expect(dialog).to_contain_text("代际规则、电池与选配尚未执行")
            assert lost_response_status == [200]
            first_attempt = ["campaign/publish"]
        else:
            expect(dialog).to_contain_text("规则草稿已被其他人修改" if concurrent_rule_save else "规则服务暂时不可用")
            expect(dialog).to_contain_text("已发布")
            first_attempt = ["campaign/publish", "rules/publish"]
        assert publications == first_attempt
        assert campaign.published()["revision"] == 1
        assert campaign.published()["sheets"][0]["rows"][1][0] == "未保存车型甲"
        assert rules.get()["published"]["data"]["gen_names"][0]["target"] != "待发布代际"

        dialog.get_by_role("button", name="重新核对", exact=True).click()
        expect(dialog.get_by_role("heading", level=3)).to_have_text(["代际规则、电池与选配"])
        expected_rule = "其他人保存的新代际" if concurrent_rule_save else "待发布代际"
        expect(dialog.locator(".diff")).to_contain_text(expected_rule)
        confirm.click()
        expect(dialog).to_be_hidden()
        expect(publish).to_be_disabled()
        check_draft_status_everywhere(page, "配置草稿 · 无待发布变更")
        expect(page.locator("#status")).to_have_attribute("data-state", "clean")
        assert publications == first_attempt + ["rules/publish"]
        assert campaign.published()["revision"] == 1
        assert rules.get()["published"]["data"]["gen_names"][0]["target"] == expected_rule
        assert campaign.history_page()["history"][0]["actor"] == "统一发布维护人"
        assert rules.history_page()["history"][0]["actor"] == "统一发布维护人"
        switch_view(page, "history")
        if not page.locator("header #search").is_visible():
            page.get_by_role("button", name="筛选", exact=True).click()
        page.locator("header #search").fill("统一发布维护人")
        records = page.locator("#content tbody tr")
        expect(records).to_have_count(2)
        for source_name in ("日程与填报", "订单规则"):
            expect(records.filter(has_text=source_name)).to_contain_text("统一发布维护人")
        page.close()


if __name__ == "__main__":
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel="msedge")
        test_editor(browser)
        test_reload_drafts(browser)
        test_publication_refreshes_other_drafts(browser)
        test_publication_retry(browser)
        test_publication_retry(browser, concurrent_rule_save=True)
        test_publication_retry(browser, lose_campaign_response=True)
        test_history_preview(browser)
        test_readonly(browser)
        browser.close()
    print("Workflow UX passed: editor workflows, draft reload, keyboard and mobile access, and readonly tools.")
