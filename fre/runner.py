"""多公司並行執行。介面層只透過事件得知進度，不與工作執行緒共用任何元件。"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from concurrent.futures import ThreadPoolExecutor, as_completed

from . import pipeline
from .browser import BrowserPool
from .config import Settings
from .control import Control
from .http import Http
from .models import Cancelled, Company, CompanyResult, Event, EventKind, Status
from .sources import Context

Emit = Callable[[Event], None]


def run_once(
    companies: Sequence[Company], year: int, settings: Settings, control: Control, emit: Emit
) -> list[CompanyResult]:
    http = Http(control, settings.sec_contact)
    browsers = BrowserPool(settings.headless)

    def work(company: Company) -> CompanyResult:
        def log(message: str) -> None:
            emit(Event(EventKind.LOG, company.name, message))

        try:
            control.checkpoint()
            emit(Event(EventKind.STARTED, company.name))
            ctx = Context(company, year, settings, http, browsers, control, log)
            result = pipeline.process(ctx, lambda name: emit(Event(EventKind.FILE, company.name, name)))
        except Cancelled:
            result = CompanyResult(company.name, Status.CANCELLED)
        except Exception as exc:  # noqa: BLE001 - 單一公司出錯不可影響其他公司
            result = CompanyResult(company.name, Status.FAILED, notes=[f"{type(exc).__name__}: {exc}"])
        emit(Event(EventKind.FINISHED, company.name, result.status.value, result))
        return result

    with ThreadPoolExecutor(max_workers=max(1, settings.workers)) as executor:
        return [future.result() for future in as_completed([executor.submit(work, c) for c in companies])]


def run(
    companies: Sequence[Company],
    year: int,
    settings: Settings,
    control: Control,
    emit: Emit,
    *,
    continuous: bool = False,
) -> list[CompanyResult]:
    """執行一次；continuous 時每隔 interval_hours 重跑，只下載新文件，直到停止。"""
    results: list[CompanyResult] = []
    try:
        while True:
            results = run_once(companies, year, settings, control, emit)
            if not continuous or control.stopped:
                return results
            emit(Event(EventKind.LOG, message=f"本輪結束，{settings.interval_hours:g} 小時後再次執行"))
            control.sleep(settings.interval_hours * 3600)
    except Cancelled:
        return results
    finally:
        emit(Event(EventKind.DONE))
