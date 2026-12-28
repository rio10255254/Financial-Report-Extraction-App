"""Q4 Inc. 投資人關係平台（許多美股公司使用）的公開 JSON feed。"""

from __future__ import annotations

from urllib.parse import urljoin

from ..matching import is_ancillary
from ..models import Document, SourceError


def discover(ctx, *, host: str) -> list[Document]:
    base = f"https://{host}/"
    response = ctx.http.get(
        urljoin(base, "feed/FinancialReport.svc/GetFinancialReportList"),
        params={
            "LanguageId": 1, "year": ctx.year, "pageSize": -1, "pageNumber": 0,
            "includeTags": "true", "excludeSelection": 1, "reportTypes": "",
        },
    )  # fmt: skip
    try:
        reports = response.json()["GetFinancialReportListResult"]
    except (ValueError, KeyError, TypeError) as exc:
        raise SourceError(f"{host} 的 feed 格式不符預期") from exc
    documents = []
    for report in reports or []:
        if report.get("ReportYear") != ctx.year:
            continue
        for item in report.get("Documents") or []:
            name = item.get("DocumentTitle") or ""
            if ctx.settings.reports_only and is_ancillary(name):
                continue  # 群組名稱「2024 Annual Report」底下也會放委託書
            url = urljoin(base, item.get("DocumentPath") or "")
            if url.lower().split("?")[0].endswith(".pdf"):
                title = f"{report.get('ReportTitle', '')} {name}".strip()
                documents.append(Document(url, title, referer=base))
    return documents
