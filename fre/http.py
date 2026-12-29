"""HTTP 存取：重試、每個網站的節流、安全下載。"""

from __future__ import annotations

import os
import threading
import time
from pathlib import Path
from urllib.parse import urlsplit

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from . import __version__
from .control import Control
from .models import NotAReport, Reason, SourceError

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
TIMEOUT = (15, 45)
# 證交所只有查詢介面限制頻率，PDF 下載不受限
MIN_INTERVAL = {"doc.twse.com.tw/server-java": 3.0, "www.sec.gov": 0.2, "data.sec.gov": 0.2}
DEFAULT_INTERVAL = 0.3


class Http:
    """可由多個執行緒共用；同一網站的請求會自動錯開。"""

    def __init__(self, control: Control, sec_contact: str = "") -> None:
        self.control = control
        self.sec_contact = sec_contact.strip()
        self._local = threading.local()
        self._lock = threading.Lock()
        self._next_slot: dict[str, float] = {}
        self._resting_until: dict[str, float] = {}

    @property
    def _session(self) -> requests.Session:
        if not hasattr(self._local, "session"):
            session = requests.Session()
            retry = Retry(total=2, backoff_factor=1, status_forcelist=(429, 500, 502, 503, 504), raise_on_status=False)
            session.mount("https://", HTTPAdapter(max_retries=retry))
            session.mount("http://", HTTPAdapter(max_retries=retry))
            self._local.session = session
        return self._local.session

    def _headers(self, host: str, referer: str | None) -> dict[str, str]:
        if host == "sec.gov" or host.endswith(".sec.gov"):
            return {"User-Agent": f"financial-report-extraction/{__version__} {self.sec_contact}".strip()}
        headers = {"User-Agent": USER_AGENT, "Accept-Language": "zh-TW,zh;q=0.9,en;q=0.8"}
        if referer:
            headers["Referer"] = referer
        return headers

    def _throttle(self, host: str) -> None:
        with self._lock:
            now = time.monotonic()
            slot = max(now, self._next_slot.get(host, 0.0))
            self._next_slot[host] = slot + MIN_INTERVAL.get(host, DEFAULT_INTERVAL)
        if slot > now:
            self.control.sleep(slot - now)

    def rest(self, site: str, seconds: float) -> None:
        """網站表示查詢過多時先停手；繼續請求只會延長限制。"""
        self._resting_until[site] = time.monotonic() + seconds

    def resting(self, site: str) -> bool:
        return time.monotonic() < self._resting_until.get(site, 0.0)

    def get(self, url: str, **options) -> requests.Response:
        return self._request("GET", url, **options)

    def post(self, url: str, **options) -> requests.Response:
        return self._request("POST", url, **options)

    def _request(self, method: str, url: str, *, referer: str | None = None, **options) -> requests.Response:
        """成功才回傳；連線錯誤或 HTTP 錯誤一律轉為 SourceError。"""
        self.control.checkpoint()
        host = urlsplit(url).hostname or ""
        self._throttle(f"{host}/server-java" if "/server-java/" in url else host)
        try:
            response = self._session.request(
                method, url, headers=self._headers(host, referer), timeout=TIMEOUT, **options
            )
        except requests.RequestException as exc:
            raise SourceError(f"連線失敗 {host}：{type(exc).__name__}", Reason.NETWORK) from exc
        if not response.ok:
            response.close()
            if response.status_code in (401, 403):
                raise SourceError(f"{host} 拒絕存取（HTTP {response.status_code}）", Reason.BLOCKED)
            raise SourceError(f"{host} 回應 HTTP {response.status_code}")
        return response

    def download(self, response: requests.Response, target: Path, *, allow_html: bool = False) -> None:
        """寫入暫存檔並驗證內容，完整無誤才改為正式檔名，不會留下半份檔案。"""
        temp = target.with_name(target.name + ".part")
        try:
            with response, open(temp, "wb") as handle:
                head = b""
                for chunk in response.iter_content(64 * 1024):
                    self.control.checkpoint()
                    if len(head) < 1024:
                        head += chunk[:1024]
                        if len(head) >= 1024:
                            _validate(head, allow_html)
                    handle.write(chunk)
                _validate(head, allow_html)
            os.replace(temp, target)
        except (requests.RequestException, OSError) as exc:
            raise SourceError(f"下載中斷：{type(exc).__name__}: {exc}") from exc
        finally:
            temp.unlink(missing_ok=True)


def _validate(head: bytes, allow_html: bool) -> None:
    if b"%PDF-" in head[:1024]:
        return
    lowered = head.lower()
    if allow_html and (b"<html" in lowered or b"<?xml" in lowered or b"<!doctype" in lowered):
        return
    raise NotAReport("內容不是 PDF")
