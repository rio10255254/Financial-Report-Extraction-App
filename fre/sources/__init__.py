"""財報來源。每個來源只負責「找出文件」，下載與篩選由 pipeline 統一處理。

新增來源：寫一個 discover(ctx, **設定) 函式並登記到 REGISTRY，就能在 companies.toml 使用。
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from ..browser import BrowserPool
from ..config import Settings
from ..control import Control
from ..http import Http
from ..models import Company, Document
from . import edgar, q4, twse, web


@dataclass
class Context:
    company: Company
    year: int
    settings: Settings
    http: Http
    browsers: BrowserPool
    control: Control
    log: Callable[[str], None]


REGISTRY: dict[str, Callable[..., list[Document]]] = {
    "twse": twse.discover,
    "q4": q4.discover,
    "edgar": edgar.discover,
    "web": web.discover,
}
