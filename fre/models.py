"""各層之間傳遞的資料結構。"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum


@dataclass(frozen=True)
class Document:
    """一份可下載的文件。"""

    url: str
    title: str = ""
    filename: str | None = None  # 來源能提供正式檔名時使用，否則由網址推導
    referer: str | None = None
    contexts: tuple[str, ...] = ()  # 判斷年份的輔助線索，依可信度排列
    allow_html: bool = False  # EDGAR 申報文件本身就是 HTML
    ticket_url: str | None = None  # 需先向此網址換取臨時下載連結（證交所）


@dataclass(frozen=True)
class Company:
    name: str
    label: str = ""
    sources: tuple[dict, ...] = ()
    minguo: bool = False  # 是否接受「113」這類不帶「年」字的民國年


class Status(StrEnum):
    OK = "完成"
    PARTIAL = "部分失敗"
    NOT_FOUND = "找不到文件"
    FAILED = "失敗"
    CANCELLED = "已停止"


class Reason(StrEnum):
    """來源失敗的原因，介面據此告訴使用者下一步能做什麼。"""

    BLOCKED = "blocked"
    BUSY = "busy"  # 暫時限制查詢，過一陣子會恢復
    CONTACT = "contact"
    NETWORK = "network"
    EMPTY = "empty"
    OTHER = "other"


@dataclass
class CompanyResult:
    company: str
    status: Status
    source: str = ""
    downloaded: list[str] = field(default_factory=list)
    existing: list[str] = field(default_factory=list)
    failed: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    reasons: list[Reason] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.status is Status.OK


class EventKind(StrEnum):
    LOG = "log"
    STARTED = "started"
    FILE = "file"
    FINISHED = "finished"
    DONE = "done"


@dataclass(frozen=True)
class Event:
    kind: EventKind
    company: str = ""
    message: str = ""
    result: CompanyResult | None = None


class SourceError(Exception):
    """來源無法使用（被阻擋、格式改變、缺少設定），應改試下一個來源。"""

    def __init__(self, message: str, reason: Reason = Reason.OTHER) -> None:
        super().__init__(message)
        self.reason = reason


class NotAReport(SourceError):
    """下載到的內容不是財報檔案（例如網頁）。"""


class Cancelled(Exception):
    """使用者按下停止。"""
