"""檢查 GitHub 上是否有新版本。"""

from __future__ import annotations

import re

import requests

from . import __version__

RELEASES = "https://api.github.com/repos/rio10255254/Financial-Report-Extraction-App/releases/latest"


def _parse(version: str) -> tuple[int, ...]:
    return tuple(int(n) for n in re.findall(r"\d+", version))


def newer_release() -> tuple[str, str] | None:
    """有新版本時回傳（版本, 下載頁）；沒有或無法查詢時回傳 None。"""
    try:
        response = requests.get(RELEASES, timeout=8)
        response.raise_for_status()
        release = response.json()
        tag, page = release["tag_name"], release["html_url"]
    except (requests.RequestException, ValueError, KeyError):
        return None
    return (tag, page) if _parse(tag) > _parse(__version__) else None
