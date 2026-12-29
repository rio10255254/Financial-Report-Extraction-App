"""瀏覽器渲染（Playwright）。

原版每個函式各開一個 Firefox 並固定 sleep 5～60 秒；這裡改為等待網路靜止，
並限制同時開啟的瀏覽器數量。Playwright 物件不可跨執行緒，因此每次渲染各自啟動與關閉。
"""

from __future__ import annotations

import os
import re
import threading
from collections.abc import Callable
from dataclasses import dataclass

from .control import Control
from .matching import MINGUO_OFFSET, years_in
from .models import Reason, SourceError

PAGE_TIMEOUT = 40_000
MAX_CLICKS = 15
_LOAD_MORE = re.compile(r"^\s*(?:load|show|view|see) more|^\s*(?:載入|顯示|看|查看)更多|^\s*更多\s*$", re.I)


class BrowserUnavailable(SourceError):
    """沒有瀏覽器可用，或網站拒絕瀏覽器。"""


@dataclass(frozen=True)
class Snapshot:
    url: str
    html: str
    year_selected: bool  # 頁面已切換到目標年份


class BrowserPool:
    def __init__(self, headless: bool = True, limit: int = 2) -> None:
        self.headless = headless
        self._slots = threading.Semaphore(limit)

    def _launch(self, playwright):
        """依序嘗試指定路徑、Playwright 內建、系統已安裝的 Edge／Chrome。"""
        options: list[dict] = []
        if path := os.environ.get("FRE_BROWSER_PATH"):
            options.append({"executable_path": path})
        options += [{}, {"channel": "msedge"}, {"channel": "chrome"}]
        error = None
        for option in options:
            try:
                return playwright.chromium.launch(headless=self.headless, **option)
            except Exception as exc:  # noqa: BLE001 - Playwright 以同一種例外表示各種啟動失敗
                error = exc
        raise BrowserUnavailable(
            "找不到可用的瀏覽器，請安裝 Edge／Chrome 或執行 playwright install chromium"
        ) from error

    def render(self, url: str, year: int, control: Control, log: Callable[[str], None]) -> list[Snapshot]:
        try:
            from playwright.sync_api import Error, sync_playwright
        except ImportError as exc:
            raise BrowserUnavailable("未安裝 playwright") from exc
        while not self._slots.acquire(timeout=0.5):
            control.checkpoint()
        try:
            control.checkpoint()
            with sync_playwright() as playwright:
                browser = self._launch(playwright)
                try:
                    page = browser.new_page(locale="zh-TW", viewport={"width": 1600, "height": 1000})
                    page.set_default_timeout(5_000)
                    return _Renderer(page, year, control, log).run(url)
                except Error as exc:
                    raise BrowserUnavailable(f"瀏覽器讀取失敗：{str(exc).splitlines()[0]}") from exc
                finally:
                    browser.close()
        finally:
            self._slots.release()


class _Renderer:
    def __init__(self, page, year: int, control: Control, log: Callable[[str], None]) -> None:
        self.page, self.year, self.control, self.log = page, year, control, log
        self.snapshots: list[Snapshot] = []

    def run(self, url: str) -> list[Snapshot]:
        response = self.page.goto(url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
        self._settle()
        if response is not None and response.status in (401, 403):
            raise BrowserUnavailable(f"網站拒絕瀏覽器存取（HTTP {response.status}）", Reason.BLOCKED)
        self._expand()
        self._capture(False)
        self._select_year()
        self._click_year()
        return self.snapshots

    def _settle(self) -> None:
        from playwright.sync_api import TimeoutError as PlaywrightTimeout

        self.control.checkpoint()
        try:
            self.page.wait_for_load_state("networkidle", timeout=8_000)
        except PlaywrightTimeout:
            pass  # 有些網站持續輪詢，永遠不會靜止
        self.page.wait_for_timeout(500)

    def _expand(self) -> None:
        """捲到底並按「載入更多」，直到頁面不再增長。"""
        height = 0
        for _ in range(MAX_CLICKS):
            self.control.checkpoint()
            self.page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            button = self.page.locator("button, a, [role=button]").filter(has_text=_LOAD_MORE, visible=True).first
            if button.count() and not (button.get_attribute("href") or "").startswith("http"):
                self._try(button.click)
            self._settle()
            current = self.page.evaluate("document.body.scrollHeight")
            if current <= height:
                break
            height = current

    def _capture(self, year_selected: bool) -> None:
        for frame in self.page.frames:
            html = self._try(frame.content)
            if html:
                self.snapshots.append(Snapshot(frame.url, html, year_selected))

    def _try(self, action):
        from playwright.sync_api import Error

        try:
            return action()
        except Error:
            return None

    def _is_target(self, text: str) -> bool:
        text = text.strip()
        minguo = self.year - MINGUO_OFFSET
        return len(text) <= 14 and (
            years_in(text) == {self.year} or re.fullmatch(rf"{minguo}(?:\s*年度?)?", text) is not None
        )

    def _select_year(self) -> None:
        """切換所有含有目標年份的下拉選單（Compal 一頁就有四個）。"""
        for frame in self.page.frames:
            for index in range(self._try(frame.locator("select").count) or 0):
                select = frame.locator("select").nth(index)
                options = self._try(select.locator("option").all_text_contents) or []
                target = next((i for i, text in enumerate(options) if self._is_target(text)), None)
                if target is None:
                    continue
                self.control.checkpoint()
                # 外觀客製化的選單常把原生 select 藏起來，所以不要求可見
                if self._try(lambda s=select, t=target: s.select_option(index=t, force=True)) is not None:
                    self.log(f"已切換年份選單：{options[target].strip()}")
                    self._submit(select)
                    self._settle()
                    self._expand()
                    self._capture(True)

    def _submit(self, select) -> None:
        """有些網站選好年份後，還要按同一區塊裡的「查詢」。"""
        button = select.locator("xpath=ancestor::*[self::fieldset or self::form][1]//button").first
        if self._try(button.is_visible):
            self._try(lambda: button.click(timeout=1_500))

    def _click_year(self) -> None:
        """處理以按鈕、分頁籤或自製選單切換年份的網站（Nanya 等）。"""
        for opener in self._try(self.page.locator("button.dropdown-toggle, [aria-haspopup=listbox]").all) or []:
            if self._try(opener.is_visible):
                self._try(lambda o=opener: o.click(timeout=1_500))
        origin = self.page.url
        minguo = self.year - MINGUO_OFFSET
        pattern = re.compile(rf"^\s*(?:FY\s*)?(?:{self.year}|{minguo})\s*(?:年度?)?\s*$", re.I)
        targets = self.page.locator("button, a, li, summary, [role=tab], [role=option]").filter(has_text=pattern)
        for index in range(min(self._try(targets.count) or 0, 4)):
            self.control.checkpoint()
            target = targets.nth(index)
            if not self._try(target.is_visible):
                continue
            clicked = self._try(lambda t=target: (t.click(timeout=3_000), True))
            if clicked:
                self.log(f"已點選年份：{self.year}")
                self._settle()
                self._capture(True)
                if self.page.url.split("#")[0] != origin.split("#")[0]:
                    break  # 已換頁，原頁面的元素失效
