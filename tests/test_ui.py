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


@pytest.mark.parametrize("width", [380, 720, 1000, 1240, 1900])
def test_nothing_overflows_or_overlaps(page, width):
    page.set_viewport_size({"width": width, "height": 800})
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    overlaps = page.evaluate(
        """[...document.querySelectorAll('.row')].filter(r =>
        r.querySelector('.name').getBoundingClientRect().right > r.querySelector('.cell').getBoundingClientRect().left
        || r.lastChild.getBoundingClientRect().right > innerWidth + 1).length"""
    )
    assert overlaps == 0
