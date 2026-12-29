"""Exercise the shared brand filter across vehicle data, rules, and profiles."""
import tempfile
from pathlib import Path
from unittest.mock import patch

from playwright.sync_api import expect, sync_playwright

from browser_rules_check import isolated_server, ready
from campaign_store import CampaignStore
from product_profiles import save as save_profiles


def check_shared_header(page):
    shared = page.locator("header #brand, header #search, header #clear-filters, header .toolbar-action")
    vehicle_filters = [page.locator("header #model"), page.locator("header #year")]
    for width in (1440, 390):
        page.set_viewport_size({"width":width, "height":900})
        if width == 390:
            page.locator(".mobile-filter-toggle").click()
        page.wait_for_function("width => innerWidth === width", arg=width)
        for tab in page.locator("header [data-tab]").all():
            tab.click()
            views = page.locator("#view-tabs [data-view]:visible").all()
            for view in views or [None]:
                if view:
                    view.click()
                ready(page)
                if tab.get_attribute("data-tab") == "demand":
                    expect(page.locator('.demand-grid input[data-month="2026-11"]')).to_have_value("12")
                if view and view.get_attribute('data-view')=='benefits' and page.locator('#dialog').is_visible():
                    expect(page.locator('#dialog-title')).to_have_text('确认购车权益匹配')
                    expect(page.get_by_role("checkbox",name="保留原名")).to_be_checked()
                    page.locator('#confirm').click()
                    ready(page)
                for item in shared.all():
                    expect(item).to_be_visible()
                # Channel counts belong to brands, not individual vehicles or model years.
                stores = view is not None and view.get_attribute("data-view") == "channelStores"
                for item in vehicle_filters:
                    expect(item).to_be_visible(visible=not stores)
                controls = shared if stores else shared.or_(vehicle_filters[0]).or_(vehicle_filters[1])
                overlap = controls.evaluate_all("""items => {
                    const boxes = items.map(item => item.getBoundingClientRect());
                    return boxes.some((a, i) => boxes.slice(i+1).some(b =>
                        Math.min(a.right, b.right) > Math.max(a.left, b.left) &&
                        Math.min(a.bottom, b.bottom) > Math.max(a.top, b.top)));
                }""")
                assert not overlap, (width, tab.inner_text(), "overlapping header controls")
                for button in page.locator("#template, #import, #export").all():
                    if tab.get_attribute("data-tab") == "history":
                        expect(button).to_be_disabled()
                    else:
                        expect(button).to_be_enabled()
        if width == 390:
            page.locator(".mobile-filter-toggle").click()
        page.locator('[data-tab=schedule]').click()
    page.set_viewport_size({"width":1440, "height":900})


RULES = {'gen_names': [{'id': 'gen_names1', 'source': '首发甲', 'target': '问界 M7 2026款'},
               {'id': 'gen_names2', 'source': '首发乙', 'target': '智界 S7 2026款'},
               {'id': 'gen_names3', 'source': '预告车型', 'target': '尚界 Z7 2029款'}],
 'option_names': [{'id': 'option_names1', 'source': '通用别名', 'target': '通用选配'}],
 'merge_groups': [],
 'battery_rules': [{'id': 'battery_rules1',
                    'generation': ['M7', '2026'],
                    'version': [],
                    'sku': [],
                    'capacity': '61度'},
                   {'id': 'battery_rules2',
                    'generation': ['S7', '2026'],
                    'version': [],
                    'sku': [],
                    'capacity': '85度'}],
 'option_prices': [{'id': 'option_prices1',
                    'generation': '问界 M7 2026款',
                    'category': '外观',
                    'name': '珍珠白',
                    'price': 0,
                    'default': False,
                    'versions': [],
                    'match_versions': [],
                    'seat': ''},
                   {'id': 'option_prices2',
                    'generation': '智界 S7 2026款',
                    'category': '外观',
                    'name': '曜石黑',
                    'price': 0,
                    'default': False,
                    'versions': [],
                    'match_versions': [],
                    'seat': ''}]}


def check(browser):
    m7, m9, s7, other = "问界 M7 2026款", "问界 M9 2027款", "智界 S7 2026款", "示例车型 2025款"
    m9_ultra = "问界 M9 Ultra 2026款"
    with tempfile.TemporaryDirectory() as directory:
        with isolated_server(directory, data=RULES) as (url, store, _, _):
            campaign = CampaignStore(store.root)
            campaign.save(0, [{"sheet":"阶段汇总", "row":i, "col":1, "value":name}
                              for i, name in enumerate((m7, m9, m9_ultra, s7, other), 2)], "验收", publish=True)
            benefits = [dict(id=name, model=name, name=caption, version="", start="2020-01-01", end="", details="")
                        for name, caption in [(m7,"问界保养"), (s7,"智界保养"), ("尊界 S800 2024款","历史权益")]]
            rivals = [dict(id=key, name=key, version="", price="", models=[name])
                      for key, name in [("竞品甲",m9), ("竞品乙",m9_ultra), ("竞品丙","享界 S9T")]]
            save_profiles(campaign.connect, {"benefits":benefits, "rivals":rivals}, 0, "权益验收", False)
            page = browser.new_page(viewport={"width":1440, "height":900}, reduced_motion="reduce")
            page.goto(url)
            ready(page)
            # The isolated server has no SOP process. Check the unavailable
            # state first, then supply a monthly snapshot at the SOP boundary.
            page.locator('[data-tab=demand]').click()
            ready(page)
            expect(page.locator('#error-notice')).to_contain_text('要货计划服务尚未就绪')
            for selector in ('#template', '#import', '#export'):
                expect(page.locator(selector)).to_be_disabled()
            page.locator('[data-tab=schedule]').click()
            ready(page)
            snapshot = dict(ok=True, current="2026-11", months=["2026-11"],
                            rows=[dict(brand="问界", model=m7, values={"2026-11": 12})])
            with patch("demand_refresh._request", return_value=snapshot):
                check_shared_header(page)
            brand, model, year = (page.get_by_role("combobox", name=label, exact=True) for label in ("品牌", "车型", "年款"))
            content = page.locator("#content")
            expect(brand).to_have_value("")
            brands = brand.locator("option").all_text_contents()
            assert set(brands) == {"全部品牌", "问界", "智界", "其他"}
            page.locator("[data-view=benefits]").click()
            expect(brand.locator("option")).to_have_text(["全部品牌", "问界", "智界", "尊界", "其他"])
            assert "2029款" not in year.locator("option").all_text_contents()
            expect(content).not_to_contain_text("尚界 Z7")
            brand.select_option(label="尊界")
            expect(model.locator("option")).to_have_text(["全部车型", "尊界 S800 2024款"])
            expect(year.locator("option")).to_have_text(["全部年款", "2024款"])
            expect(content).to_contain_text("历史权益")
            expect(content).not_to_contain_text("问界保养")
            brand.select_option("")
            page.locator("[data-view=rivals]").click()
            assert set(brand.locator("option").all_text_contents()) == set(brands) | {"享界"}
            expect(content.get_by_label("享界 S9T的竞品车型")).to_have_value("竞品丙")
            expect(content).not_to_contain_text("尚界 Z7")
            page.locator("[data-tab=generation]").click()
            brand.select_option("尚界")
            expect(content).to_contain_text("尚界 Z7 2029款")
            brand.select_option("")
            page.locator("[data-tab=schedule]").click()
            model.select_option(m7)
            year.select_option("2026")
            brand.select_option(label="问界")
            expect(model).to_have_value(m7)
            expect(year).to_have_value("2026")
            assert set(model.locator("option").all_text_contents()) == {"全部车型", m7, m9, m9_ultra}
            model.select_option(m9_ultra)
            page.locator("[data-view=rivals]").click()
            series = page.get_by_role("combobox", name="车系", exact=True)
            expect(model).to_have_value(m9_ultra)
            expect(year).to_be_visible()
            expect(year).to_have_value("2026")
            assert set(series.locator("option").all_text_contents()) == {"全部车系","问界 M9"}
            assert content.locator("tbody th").all_text_contents() == ["问界 M9"]
            expect(content.get_by_label("问界 M9的竞品车型")).to_have_value("竞品甲、竞品乙")
            page.locator("#search").fill("竞品甲")
            page.locator("[data-view=benefits]").click()
            expect(page.locator("#search")).to_have_value("")
            expect(model).to_have_value(m9_ultra)
            expect(year).to_have_value("2026")
            expect(content).to_contain_text(m9_ultra)
            expect(content).not_to_contain_text(m9)
            page.locator("[data-view=rivals]").click()
            expect(page.locator("#search")).to_have_value("竞品甲")
            page.locator("#clear-filters").click()
            expect(brand).to_have_value("")
            expect(model).to_have_value("")
            expect(year).to_have_value("")
            expect(page.locator("#search")).to_have_value("")
            expect(page.locator("#clear-filters")).to_be_disabled()
            series.select_option("问界 M7")
            page.locator("[data-view=benefits]").click()
            expect(model).to_have_value("")
            page.locator("[data-view=rivals]").click()
            expect(series).to_have_value("问界 M7")
            page.locator("[data-view=schedule]").click()
            year.select_option("2026")
            brand.select_option(label="智界")
            expect(model).to_have_value("")
            expect(year).to_have_value("2026")
            expect(content).to_contain_text(s7)
            expect(content).not_to_contain_text(m7)
            year.select_option("")
            brand.select_option(label="问界")
            year.select_option("2027")
            brand.select_option(label="智界")
            expect(year).to_have_value("")
            for tab, view, included, excluded in [
                ("reporting","businessTotals", s7, m7),
                ("reporting","dailyOrders", s7, m7),
                ("schedule","benefits", "智界保养", "问界保养"),
                ("schedule","rivals", "智界 S7", "问界 M7"),
                ("generation","gen_names", "首发乙", "首发甲"),
                ("options","battery_rules", "85度", "61度"),
                ("options","option_prices", "曜石黑", "珍珠白"),
            ]:
                page.locator(f'[data-tab="{tab}"]').click()
                page.locator(f'[data-view="{view}"]').click()
                expect(brand).to_have_value("智界")
                expect(content).to_contain_text(included)
                expect(content).not_to_contain_text(excluded)
            page.locator("[data-view=option_names]").click()
            expect(content).to_contain_text("通用选配")
            page.locator("[data-tab=history]").click()
            expect(content).to_contain_text("权益验收")
            page.locator("[data-tab=schedule]").click()
            page.set_viewport_size({"width":390, "height":844})
            page.locator(".mobile-filter-toggle").click()
            expect(brand).to_be_in_viewport()
            expect(model).to_be_in_viewport()
            brand.select_option(label="其他")
            expect(content).to_contain_text(other)
            expect(content).not_to_contain_text(s7)
            brand.select_option(label="全部品牌")
            for name in (m7, m9, s7, other):
                expect(content).to_contain_text(name)
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
            page.close()


if __name__ == "__main__":
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel="msedge")
        check(browser)
        browser.close()
    print("Brand filtering across schedules, reporting, profiles, rules and narrow screens passed.")
