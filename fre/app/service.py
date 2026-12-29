"""介面背後的狀態與動作，與 HTTP 無關。"""

from __future__ import annotations

import json
import queue
import threading
from collections import deque
from collections.abc import Sequence
from dataclasses import asdict, replace
from datetime import datetime
from pathlib import Path

from .. import __version__, config, runner, updates
from ..browser import BrowserPool
from ..control import Control
from ..http import Http
from ..library import Library, coverage
from ..models import Company, Event, EventKind, Reason, SourceError, Status
from ..pipeline import find_reports
from ..sources import Context

LOG_LIMIT = 400


def _region(company: Company) -> str:
    kinds = {s["type"] for s in company.sources}
    if company.label == config.CUSTOM_LABEL:
        return "自訂"
    return "台灣" if "twse" in kinds else "美股" if "edgar" in kinds else "其他地區"


def _homepage(company: Company, year: int) -> str:
    url = next((s["url"] for s in company.sources if s["type"] == "web"), "")
    return url.replace("{year}", str(year)).replace("{minguo}", str(year - 1911))


class Service:
    def __init__(self) -> None:
        self.settings = config.Settings.load()
        self._lock = threading.RLock()
        self._subscribers: set[queue.SimpleQueue] = set()
        self._logs: dict[str, deque[str]] = {}
        self._live: dict[str, str] = {}  # 公司 → waiting / working
        self._control: Control | None = None
        self._run: dict | None = None
        self._history = self._load_history()
        self._companies = {c.name: c for c in config.load_companies()}
        self.release: tuple[str, str] | None = None

    # ── 訂閱 ──

    def subscribe(self) -> queue.SimpleQueue:
        channel: queue.SimpleQueue = queue.SimpleQueue()
        with self._lock:
            self._subscribers.add(channel)
        return channel

    def unsubscribe(self, channel: queue.SimpleQueue) -> None:
        with self._lock:
            self._subscribers.discard(channel)

    @property
    def viewers(self) -> int:
        return len(self._subscribers)

    @property
    def busy(self) -> bool:
        """正在下載；循環執行的等待期間不算。"""
        with self._lock:
            return bool(self._run and self._run["done"] < self._run["total"])

    def _publish(self, kind: str, **data) -> None:
        with self._lock:
            for channel in self._subscribers:
                channel.put({"kind": kind, **data})

    def check_update(self) -> None:
        self.release = updates.newer_release()
        if self.release:
            self._publish("release", release=self.release)

    # ── 查詢 ──

    def _library(self, name: str) -> Library:
        return Library(Path(self.settings.save_dir), name)

    def _company(self, name: str) -> Company:
        try:
            return self._companies[name]
        except KeyError:
            raise ValueError(f"找不到公司：{name}") from None

    def row(self, company: Company, year: int) -> dict:
        files = self._library(company.name).files(year)
        with self._lock:
            last = self._history.get(str(year), {}).get(company.name)
            live = self._live.get(company.name, "") if self._run and self._run["year"] == year else ""
        return {
            "name": company.name,
            "label": "" if company.label == config.CUSTOM_LABEL else company.label,
            "region": _region(company),
            "home": _homepage(company, year),
            "sources": [s["type"] for s in company.sources],
            "coverage": coverage(files, year),
            "files": files,
            "last": last,
            "live": live,
        }

    def state(self, year: int) -> dict:
        return {
            "version": __version__,
            "year": year,
            "rows": [self.row(c, year) for c in self._companies.values()],
            "run": self.run_state(),
            "settings": asdict(self.settings),
            "release": self.release,
        }

    def run_state(self) -> dict | None:
        with self._lock:
            if not self._run:
                return None
            return {**self._run, "paused": bool(self._control and self._control.paused)}

    def log(self, name: str) -> list[str]:
        with self._lock:
            return list(self._logs.get(name, ()))

    def full_log(self) -> str:
        with self._lock:
            return "\n".join(f"[{name or '系統'}] {line}" for name, lines in self._logs.items() for line in lines)

    def file_path(self, name: str, filename: str) -> Path | None:
        return self._library(self._company(name).name).path_of(filename)

    # ── 執行 ──

    def start(self, names: Sequence[str], year: int, continuous: bool = False) -> None:
        companies = [self._company(n) for n in dict.fromkeys(names)]
        if not companies:
            raise ValueError("請先選擇公司")
        if not 2000 <= year <= datetime.now().year + 1:
            raise ValueError("年份超出範圍")
        with self._lock:
            if self._run:
                raise ValueError("正在下載中，請等待完成或先停止")
            self._control = control = Control()
            self._live = {c.name: "waiting" for c in companies}
            self._run = {
                "year": year, "total": len(companies), "done": 0, "files": 0,
                "continuous": continuous, "stopping": False,
            }  # fmt: skip
            for company in companies:
                self._logs.pop(company.name, None)
        self._publish("rows", year=year, rows=[self.row(c, year) for c in companies])
        self._publish("run", run=self.run_state())
        threading.Thread(
            target=runner.run,
            args=(companies, year, replace(self.settings), control, self._on_event),
            kwargs={"continuous": continuous},
            daemon=True,
        ).start()

    def pause(self, paused: bool) -> None:
        with self._lock:
            if self._control:
                self._control.pause() if paused else self._control.resume()
        self._publish("run", run=self.run_state())

    def stop(self) -> None:
        with self._lock:
            if self._control and self._run:
                self._run["stopping"] = True
                self._control.stop()
        self._publish("run", run=self.run_state())

    def _on_event(self, event: Event) -> None:
        name = event.company
        with self._lock:
            run = self._run
            if run is None:
                return
            year = run["year"]
            if event.kind is EventKind.LOG:
                line = f"{datetime.now():%H:%M:%S}  {event.message}"
                self._logs.setdefault(name, deque(maxlen=LOG_LIMIT)).append(line)
            elif event.kind is EventKind.STARTED:
                if run["done"] >= run["total"]:  # 循環執行的下一輪
                    run["done"] = 0
                self._live[name] = "working"
            elif event.kind is EventKind.FILE:
                run["files"] += 1
            elif event.kind is EventKind.FINISHED:
                run["done"] += 1
                self._live.pop(name, None)
                if event.result.status is not Status.CANCELLED:
                    self._remember(year, event.result)
            elif event.kind is EventKind.DONE:
                self._run = self._control = None
                self._live = {}
        if event.kind is EventKind.LOG:
            self._publish("log", name=name, line=line)
            return
        if event.kind is EventKind.DONE:
            self._publish("done", files=run["files"], stopped=run["stopping"])
        elif name in self._companies:
            self._publish("rows", year=year, rows=[self.row(self._companies[name], year)])
        self._publish("run", run=self.run_state())

    # ── 歷史 ──

    @staticmethod
    def _history_path() -> Path:
        return config.APP_DIR / "history.json"

    def _load_history(self) -> dict:
        try:
            data = json.loads(self._history_path().read_text("utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def _remember(self, year: int, result) -> None:
        self._history.setdefault(str(year), {})[result.company] = {
            "status": result.status.name,
            "source": result.source,
            "added": len(result.downloaded),
            "failed": result.failed,
            "notes": result.notes,
            "reasons": result.reasons,
            "time": datetime.now().isoformat(timespec="minutes"),
        }
        config.write_json(self._history_path(), self._history)

    # ── 公司與設定 ──

    def check_company(self, url: str, year: int) -> dict:
        """加入前先試抓一次，讓使用者知道網址對不對。"""
        config.validate_url(url)
        company = Company("測試", config.CUSTOM_LABEL, ({"type": "web", "url": url.strip()},), True)
        control = Control()
        context = Context(
            company, year, self.settings, Http(control), BrowserPool(self.settings.headless), control, lambda _: None
        )
        try:
            documents = find_reports(context, company.sources[0])
        except SourceError as exc:
            return {"count": 0, "message": str(exc), "blocked": exc.reason is Reason.BLOCKED}
        return {"count": len(documents), "samples": [d.title or d.url.rsplit("/", 1)[-1] for d in documents[:4]]}

    def add_company(self, name: str, url: str) -> None:
        company = config.add_company(name, url)
        self._reload()
        self._publish("reload", focus=company.name)

    def remove_company(self, name: str) -> None:
        if not config.remove_company(name):
            raise ValueError("只能移除自行加入的公司")
        self._reload()
        self._publish("reload")

    def _reload(self) -> None:
        self._companies = {c.name: c for c in config.load_companies()}

    def update_settings(self, changes: dict) -> None:
        self.settings = config.checked(self.settings, changes)
        self.settings.save()
        self._publish("reload")
