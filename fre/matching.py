"""年份與關鍵字判斷。

原版以子字串比對年份：選 2024 時，網址中的「11398」因含有民國年 113 而誤中，
「1Q24」「Q1 FY24」卻比不到。這裡改為先「解析出文字提到哪些年份」，再判斷目標年份
是否在其中，並依線索可信度（標題 > 檔名 > 路徑 > 所在列 > 區塊標題）逐層決定。
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from datetime import date
from urllib.parse import unquote, unquote_plus, urlsplit

from .models import Document

MINGUO_OFFSET = 1911
_FIRST_YEAR = 1995

_SEP = r"[-_ .]*"
_FY = r"(?:FY|F|')?"
_NOT_FORM = r"(?!\d|-[QK]\b)"  # 避免把「Q1 10-Q」讀成 2010 年
_I = re.IGNORECASE

# 明確的「報告期間」標示，比單純的日期可信
_PERIOD_4 = [
    re.compile(rf"(?:Q[1-4]|[1-4]Q|H[12]|[12]H|FY){_SEP}{_FY}{_SEP}(20\d\d)(?!\d)", _I),
    re.compile(rf"(?<!\d)(20\d\d){_SEP}(?:Q[1-4]|[1-4]Q|H[12]|[12]H)(?!\d)", _I),
    re.compile(r"(?:fiscal(?: year)?|quarter(?: of)?|full[- ]year|year)[-_ ]+(20\d\d)(?!\d)", _I),
    re.compile(r"(?<!\d)(20\d\d)[-_ ]+(?:annual|fiscal|(?:first|second|third|fourth)[-_ ]quarter)", _I),
    re.compile(r"(?<!\d)(20\d\d)\s*年?度?\s*(?:第[一二三四]季|年報|年度)"),
]
_PERIOD_2 = [
    re.compile(rf"(?:Q[1-4]|[1-4]Q|H[12]|[12]H){_SEP}{_FY}{_SEP}(\d\d){_NOT_FORM}", _I),
    re.compile(r"(?<![\d.])(\d\d)(?:Q[1-4]|[1-4]Q)(?!\d)", _I),
    re.compile(rf"FY{_SEP}'?(\d\d)(?!\d)", _I),
]
_PERIOD_2_FALLBACK = re.compile(r"(?<![A-Z\d])Q(\d\d)[1-4](?!\d)", _I)  # Q241 = 2024 Q1
_MINGUO = [
    re.compile(r"(?<!\d)(\d{2,3})\s*年"),
    re.compile(r"(?<!\d)(1[0-4]\d)[-_ ]?(?:Q[1-4]|[1-4]Q)(?!\d)", _I),
    re.compile(r"(?:Q[1-4]|(?<!\d)[1-4]Q)[-_ ]?(1[0-4]\d)(?!\d)", _I),
]
_MINGUO_BARE = re.compile(r"(?<!\d)(1[0-4]\d)(?=\D|$|0[1-9](?!\d)|1[0-2](?!\d)|[1-4](?!\d))")
# 一般西元年；其後可接月份（202403）、日期（20240331）或季別（20241）
_PLAIN = re.compile(r"(?<!\d)(20\d\d)(?=\D|$|(?:0[1-9]|1[0-2])(?:\d\d)?(?!\d)|[1-4](?!\d))")

# CMS 的上傳日期資料夾，不代表報告年份
_UPLOAD_DIR = re.compile(r"/(?:uploads?|files)/20\d\d(?:/\d{2}|\d{2})/", _I)
_OPAQUE = re.compile(r"[0-9a-f]{16,}", _I)


def _max_year() -> int:
    return date.today().year + 2


def _collect(patterns: Iterable[re.Pattern], text: str, offset: int = 0) -> set[int]:
    found = {int(m[1]) + offset for p in patterns for m in p.finditer(text)}
    return {y for y in found if _FIRST_YEAR <= y <= _max_year()}


def years_in(text: str, *, bare_minguo: bool = False) -> set[int]:
    """回傳文字中提到的西元年份；若有明確的季別／會計年度標示，只採用那些。"""
    period = _collect(_PERIOD_4, text) | _collect(_PERIOD_2, text, 2000)
    period |= _collect(_MINGUO, text, MINGUO_OFFSET)
    if not period:
        period = _collect([_PERIOD_2_FALLBACK], text, 2000)
    if period:
        return period
    plain = _collect([_PLAIN], text)
    if not plain and bare_minguo:
        plain = _collect([_MINGUO_BARE], text, MINGUO_OFFSET)
    return plain


def url_filename(url: str) -> str:
    """網址中的檔名；部分 CMS 在檔名後面還接一段 UUID，因此優先取帶 .pdf 的那一段。"""
    segments = unquote(urlsplit(url).path).rstrip("/").split("/")
    return next((s for s in reversed(segments) if s.lower().endswith(".pdf")), segments[-1])


def _url_directory(url: str) -> str:
    path = unquote(urlsplit(url).path)
    path = path.rsplit("/", 1)[0] + "/"
    return _OPAQUE.sub("", _UPLOAD_DIR.sub("/", path))


def matches_year(doc: Document, year: int, *, bare_minguo: bool = False, default: bool = False) -> bool:
    """文件是否屬於目標年份。

    由最可信的線索開始，第一個提到年份的線索即為定論；完全沒有線索時回傳 default
    （頁面已切換到目標年份時為 True）。
    """
    query = unquote_plus(urlsplit(doc.url).query)
    tiers = [doc.title, _OPAQUE.sub("", url_filename(doc.url).replace("+", " ")), _url_directory(doc.url), query]
    for index, text in enumerate([*tiers, *doc.contexts]):
        # 裸民國年容易與流水號混淆，只在標題與檔名採用
        years = years_in(text, bare_minguo=bare_minguo and index < 2)
        if index >= len(tiers) and len(years) > 2:
            continue  # 列出一長串年份的是選單，不是這份文件的說明
        if years:
            return year in years
    return default


# ── 文件種類 ──

# 原版的排除字，任何情況都不要
_NEVER = re.compile(r"逐字稿|簡報|presentation", re.I)
# 附屬文件與公司治理文件；但名稱明確是財報時（如「2024 Annual Report and Proxy」）仍保留
_ANCILLARY = re.compile(
    r"transcript|webcast|slides?|\bdeck\b|script|remarks|proxy|vot(?:e|ing)|infographic|"
    r"monthly|月營收|月份營|營業額|月報|sustainab|\bESG\b|\bCSR\b|governance|polic(?:y|ies)|procedures?|code of|rules of|charter|authorized limits|"
    r"股東|議事|開會|董事會|永續|社會責任|規章|辦法|準則|政策",
    re.I,
)
_REPORT_STRONG = re.compile(
    r"financial (?:report|statement|result)|annual (?:report|securities)|(?:interim|half[- ]year|quarterly) .{0,20}report|"
    r"10 ?-?[KQ]\b|20 ?-?F\b|40 ?-?F\b|財務報|財報|年報|季報",
    re.I,
)
_REPORT = re.compile(
    r"financial|finance|earnings|results?|annual|quarter|report|statement|balance|interim|"
    r"(?<![A-Z0-9])(?:Q[1-4]|[1-4]Q)|財務|合併|個體|第[一二三四]季",
    re.I,
)


def _words(text: str) -> str:
    text = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", text)  # FinancialReport → Financial Report
    return re.sub(r"[-_+.\s]+", " ", text)


def is_ancillary(text: str) -> bool:
    """簡報、逐字稿、委託書、公司治理文件等，且名稱並未表明是財報。"""
    text = _words(text)
    return bool(_NEVER.search(text) or (_ANCILLARY.search(text) and not _REPORT_STRONG.search(text)))


def is_report(doc: Document) -> bool:
    """是否為財報。先看標題與檔名，仍不明確才參考所在列與區塊標題。"""
    name = _words(f"{doc.title} {url_filename(doc.url)} {doc.filename or ''}")
    if _NEVER.search(name):
        return False
    if _REPORT_STRONG.search(name):
        return True
    if _ANCILLARY.search(name):
        return False
    return bool(_REPORT.search(name) or any(_REPORT.search(_words(c)) for c in doc.contexts[:2]))
