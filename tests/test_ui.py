"""用真正的瀏覽器操作介面；沒有可用的瀏覽器時略過。"""

import os
import threading
import time

import pytest
from playwright.sync_api import Error, sync_playwright

from fre import config
from fre.app.server import Server
from fre.app.service import Service
from fre.control import Control
from fre.library import Library
from fre.models import Cancelled, CompanyResult, Document, Event, EventKind, Reason, Status


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as playwright:
        path = os.environ.get("FRE_BROWSER_PATH")
        for options in ({"executable_path": path} if path else {}, {"channel": "msedge"}, {"channel": "chrome"}):
            try:
                instance = playwright.chromium.launch(**options)
                break
            except Error:
                continue
        else:
            pytest.skip("沒有可用的瀏覽器")
        yield instance
        instance.close()


def busy_run(companies, year, settings, control: Control, emit, continuous=False):
    """不連網，但事件和真正下載一樣密集。"""
    try:
        for company in companies:
            control.checkpoint()
            emit(Event(EventKind.STARTED, company.name))
            for _ in range(3):
                time.sleep(0.05)
                emit(Event(EventKind.FILE, company.name, "x.pdf"))
            result = CompanyResult(company.name, Status.NOT_FOUND, reasons=[Reason.CONTACT])
            emit(Event(EventKind.FINISHED, company.name, result=result))
    except Cancelled:
        pass
    emit(Event(EventKind.DONE))


@pytest.fixture
def page(browser, tmp_path, monkeypatch):
    monkeypatch.setattr("fre.app.service.runner.run", busy_run)
    config.Settings(save_dir=str(tmp_path / "files")).save()
    library = Library(tmp_path / "files", "HonHai")
    for quarter in (1, 2):
        doc = Document(f"https://x.test/{quarter}.pdf", title="<b>Report</b> 2024" if quarter == 1 else "")
        path = library.reserve(doc, f"HonHai_2024Q{quarter}.pdf")
        path.write_bytes(b"%PDF-1.4")
        library.record(doc, path, 2024, "web")
    server = Server(Service())
    threading.Thread(target=server.serve_forever, daemon=True).start()
    page = browser.new_page(viewport={"width": 1240, "height": 800})
    page.set_default_timeout(8000)
    errors = []
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.goto(server.url)
    page.select_option("#year", "2024")
    page.wait_for_selector(".cell.have")
    yield page
    page.close()
    server.closing.set()
    server.shutdown()
    server.server_close()
    assert errors == []


def title(page):
    return page.locator("#detail h2").inner_text().split("\n")[0]


def test_clicks_land_while_downloading(page):
    page.click("#start")
    page.wait_for_selector("#running:not([hidden])")
    for name in ("Acer", "MSI", "Delta", "Quanta", "Wistron"):
        button = page.locator(f"#name-{name}")
        button.scroll_into_view_if_needed()
        box = button.bounding_box()
        page.mouse.move(box["x"] + 5, box["y"] + 8)
        page.mouse.down()
        page.wait_for_timeout(120)  # 一般人按下到放開的時間，期間會有更新進來
        page.mouse.up()
        page.wait_for_selector(f"#detail h2:has-text('{name}')")
    assert "/51" in page.title()
    page.click("#stop")
    page.wait_for_selector("#idle:not([hidden])")


def test_detail_shows_titles_as_text(page):
    page.click("#name-HonHai")
    text = page.locator("#detail").inner_text()
    assert "<b>Report</b> 2024" in text and "2024Q2.pdf" in text
    assert not any(word in text for word in ("null", "undefined", "false"))


def test_keyboard_moves_between_companies(page):
    page.focus("#name-HonHai")
    page.keyboard.press("Enter")
    page.keyboard.press("ArrowDown")
    page.wait_for_selector("#detail h2:has-text('Liteon')")
    page.keyboard.press("Escape")
    assert page.is_hidden("#detail")
    assert page.evaluate("document.activeElement.id") == "name-Liteon"


def test_shift_selects_range_and_can_be_cleared(page):
    page.click("#pick-HonHai")
    page.click("#pick-Wistron", modifiers=["Shift"])
    assert page.inner_text("#start") == "下載選取的 5 家"
    page.click("#clear")
    assert page.inner_text("#start") == "下載全部 51 家"


def test_missing_contact_becomes_retry_after_saving(page):
    page.fill("#search", "Broadcom")
    page.click("#start")
    page.wait_for_selector("text=需要 SEC 信箱")
    page.fill("#contactEmail", "someone@example.com")
    page.click("#contact .primary")
    page.wait_for_selector("text=可以重試了")
    assert page.is_hidden("#contact")


def test_remove_company_asks_first(page):
    page.click("#openAdd")
    page.fill("#addName", "Beta")
    page.fill("#addUrl", "http://127.0.0.1:9/ir")
    page.click("#addSubmit")
    page.click("#addAnyway", timeout=30000)
    page.click("#detail >> text=移除公司")
    page.click("#removeDialog >> text=取消")
    assert title(page) == "Beta"
    page.click("#detail >> text=移除公司")
    page.click("#removeYes")
    page.wait_for_selector("#name-Beta", state="detached")


@pytest.mark.parametrize("width", [380, 720, 920, 1000, 1240, 1900])
def test_nothing_overflows_or_overlaps(page, width):
    page.set_viewport_size({"width": width, "height": 800})
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    overlaps = page.evaluate(
        """[...document.querySelectorAll('.row')].filter(r =>
        r.querySelector('.name').getBoundingClientRect().right > r.querySelector('.cell').getBoundingClientRect().left
        || r.lastChild.getBoundingClientRect().right > innerWidth + 1).length"""
    )
    assert overlaps == 0
    page.click("#name-HonHai")  # 明細開啟後清單變窄，也不該出現橫向捲動
    assert page.locator("#list").evaluate("e => e.scrollWidth <= e.clientWidth")
    gap = "e => e.clientWidth - e.querySelector('.row').lastChild.previousSibling.getBoundingClientRect().right"
    assert abs(page.locator("#list").evaluate(gap)) < 2  # 表格要填滿，不留空白欄


def test_report_groups_problems_with_next_step(page):
    page.check("#pick-Broadcom")
    page.check("#pick-TI")
    page.click("#start")
    page.wait_for_selector("#report .todo")
    assert "2 家需要 SEC 信箱" in page.inner_text("#report")
    page.click("#report .todo >> text=填寫信箱")
    page.fill("#sec_contact", "someone@example.com")
    page.click("#settingsForm button.primary")
    page.wait_for_selector("#report >> text=SEC 信箱已填好")
    page.click("#closeReport")
    assert page.is_hidden("#report")


def test_add_file_correct_period_and_undo(page, tmp_path):
    page.click("#name-HonHai")
    report = tmp_path / "scan.pdf"
    report.write_bytes(b"%PDF-1.7 manual")
    page.click("#quarter-2")
    with page.expect_file_chooser() as chooser:
        page.click("#menu >> text=加入 Q3 的檔案")
    chooser.value.set_files(report)
    page.wait_for_selector("#detail #slot-3")
    page.click("#slot-3 + ul button")
    page.click("#menu >> text=全年")
    page.wait_for_selector("#detail #slot-4")
    page.click("#toast >> text=復原")
    page.wait_for_selector("#detail #slot-3")
    page.click("#skipAll")
    page.wait_for_selector("#detail .issue", state="detached")
    assert page.locator("#detail .cell.skip").count() == 1


def test_favorites_filter(page):
    page.click("#star-Asus")
    page.wait_for_selector("#star-Asus[aria-pressed=true]")
    page.click("#filter-fav")
    assert page.locator(".row").count() == 1
    assert page.inner_text("#start") == "下載顯示的 1 家"


def test_first_run_sets_up_companies(browser, tmp_path):
    server = Server(Service())
    server.service.settings.save_dir = str(tmp_path / "files")
    threading.Thread(target=server.serve_forever, daemon=True).start()
    page = browser.new_page()
    page.set_default_timeout(8000)
    page.goto(server.url)
    page.wait_for_selector("#welcomeDialog[open]")
    page.uncheck("#regions input[value=美股]")
    page.uncheck("#regions input[value=其他地區]")
    page.click("#welcomeForm .primary")
    page.wait_for_selector("#welcomeDialog", state="hidden")
    page.wait_for_selector("#start:has-text('下載顯示的 19 家')")
    page.reload()
    page.wait_for_selector("#filter-fav[aria-pressed=true]")
    assert page.is_hidden("#welcomeDialog") and page.is_hidden("#contact")
    page.close()
    server.closing.set()
    server.shutdown()
    server.server_close()
