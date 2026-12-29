"""單一公司的完整流程：找文件 → 篩選 → 下載 → 記錄。"""

from __future__ import annotations

import re
from collections.abc import Callable
from email.message import Message
from pathlib import Path

from .library import Library, sanitize
from .matching import is_report, url_filename, years_in
from .models import CompanyResult, Document, NotAReport, Reason, SourceError, Status
from .sources import REGISTRY, Context
from .sources.twse import resolve_ticket

_EXTENSION = re.compile(r"\.(pdf|html?|xml)$", re.I)
_OPAQUE_NAME = re.compile(r"^[0-9a-f-]{10,}$", re.I)
_GENERIC_TITLE = re.compile(
    r"^[\W\d]*(?:pdf|download|link|view(?: document)?|slides?|english|german|deutsch|中文|下載|檔案|檢視)?[\W\d]*$",
    re.I,
)
_MAX_NAME = 120


def _disposition_name(header: str | None) -> str | None:
    if not header:
        return None
    message = Message()
    message["Content-Disposition"] = header
    name = message.get_filename()
    if name:
        try:  # requests 以 latin-1 解讀標頭，中文檔名實際上是 UTF-8
            name = name.encode("latin-1").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return name


def _describe(doc: Document, stem: str) -> str:
    """網址沒有像樣的檔名時，改用標題、網址片段或所在列的說明。"""
    if doc.title and not _GENERIC_TITLE.match(doc.title):
        label = doc.title
    elif not _OPAQUE_NAME.match(stem) and re.search(r"[A-Za-z]{3,}.*(?:[A-Za-z]{3,}|20\d\d)", stem):
        return stem
    else:
        label = next((c for c in doc.contexts if not _GENERIC_TITLE.match(c)), "")
    label = label[:70].strip()
    # 流水號留一小段，讓不同文件的檔名可以區分
    return f"{label} {stem[-6:]}" if label and _OPAQUE_NAME.match(stem) else label or stem


def build_filename(company: str, year: int, doc: Document, disposition: str | None = None) -> str:
    name = doc.filename or url_filename(doc.url)
    if not _EXTENSION.search(name):
        name = _disposition_name(disposition) or name
    match = _EXTENSION.search(name)
    extension = match[0].lower() if match else ".pdf"
    stem = _EXTENSION.sub("", name).replace("+", " ")
    if not match or _OPAQUE_NAME.match(stem):
        stem = _describe(doc, stem)
    stem = sanitize(stem) or "document"
    if year not in years_in(stem, bare_minguo=True):
        stem = f"{year}_{stem}"
    return sanitize(company) + "_" + stem[:_MAX_NAME].rstrip(" ._") + extension


def _download(ctx: Context, library: Library, doc: Document, source: str) -> str:
    url = doc.url
    if doc.ticket_url:
        url = resolve_ticket(ctx.http, doc.ticket_url)
    response = ctx.http.get(url, referer=doc.referer, stream=True)
    name = build_filename(ctx.company.name, ctx.year, doc, response.headers.get("Content-Disposition"))
    target = library.reserve(doc, name)
    ctx.http.download(response, target, allow_html=doc.allow_html)
    library.record(doc, target, ctx.year, source)
    return target.name


def find_reports(ctx: Context, source: dict) -> list[Document]:
    options = {k: v for k, v in source.items() if k != "type"}
    ctx.log(f"來源 {source['type']}：搜尋 {ctx.year} 年文件")
    candidates = REGISTRY[source["type"]](ctx, **options)
    documents = [d for d in candidates if is_report(d) or not ctx.settings.reports_only]
    ctx.log(f"來源 {source['type']}：找到 {len(candidates)} 份，其中財報 {len(documents)} 份")
    if not documents:
        raise SourceError(f"沒有 {ctx.year} 年的財報", Reason.EMPTY)
    return documents


def process(ctx: Context, on_file: Callable[[str], None]) -> CompanyResult:
    """依序嘗試各來源；找不到文件或全部下載失敗時換下一個。"""
    result = CompanyResult(ctx.company.name, Status.NOT_FOUND)
    library = Library(Path(ctx.settings.save_dir), ctx.company.name)
    used: list[str] = []
    complete = False  # 至少一個來源的文件全數到手
    for source in ctx.company.sources:
        ctx.control.checkpoint()
        kind = source["type"]
        try:
            documents = find_reports(ctx, source)
        except SourceError as exc:
            result.notes.append(f"{kind}：{exc}")
            result.reasons.append(exc.reason)
            ctx.log(f"來源 {kind}：{exc}")
            continue
        succeeded, failed = _download_all(ctx, library, documents, result, on_file, kind)
        if succeeded:
            used.append(kind)
            complete = complete or not failed
            result.failed += failed
            if complete and not ctx.settings.all_sources:
                break
        else:
            result.notes.append(f"{kind}：找到 {len(documents)} 份但全部下載失敗")
            result.status = Status.FAILED
    if used:
        result.source = "+".join(used)
        result.status = Status.OK if complete else Status.PARTIAL
    result.reasons = list(dict.fromkeys(result.reasons))
    return result


def _download_all(
    ctx: Context,
    library: Library,
    documents: list[Document],
    result: CompanyResult,
    on_file: Callable[[str], None],
    source: str,
) -> tuple[int, list[str]]:
    succeeded, failed = 0, []
    for doc in documents:
        ctx.control.checkpoint()
        name = library.existing(doc)
        if name:
            result.existing.append(name)
            library.enrich(doc, ctx.year, source)
        else:
            label = doc.title or url_filename(doc.url)
            try:
                name = _download(ctx, library, doc, source)
            except NotAReport as exc:
                if ".pdf" in doc.url.lower() or doc.ticket_url:
                    failed.append(label)
                ctx.log(f"略過：{label}（{exc}）")  # 只是名稱像下載連結的一般網頁
                continue
            except SourceError as exc:
                failed.append(label)
                result.reasons.append(exc.reason)
                ctx.log(f"下載失敗：{label}（{exc}）")
                continue
            result.downloaded.append(name)
            on_file(name)
        succeeded += 1
    return succeeded, failed
