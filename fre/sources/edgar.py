"""美國 SEC EDGAR：美股與在美掛牌公司的正式申報文件。

SEC 規定自動化程式在 User-Agent 提供聯絡信箱，否則會拒絕下載，
因此使用者未設定 sec_contact 時直接略過此來源。
"""

from __future__ import annotations

from ..models import Document, Reason, SourceError

FORMS = {"10-K", "10-Q", "20-F", "40-F", "10-K/A", "10-Q/A", "20-F/A", "40-F/A"}
API = "https://data.sec.gov/submissions/"


def _select(table: dict, cik: int, year: int) -> list[Document]:
    documents = []
    rows = zip(table["form"], table["reportDate"], table["accessionNumber"], table["primaryDocument"], strict=True)
    for form, period, accession, primary in rows:
        if form not in FORMS or not primary or not period.startswith(str(year)):
            continue
        url = f"https://www.sec.gov/Archives/edgar/data/{cik}/{accession.replace('-', '')}/{primary}"
        suffix = primary.rsplit(".", 1)[-1]
        name = f"{form.replace('/', '-')}_{period}.{suffix}"
        documents.append(Document(url, f"{form} {period}", filename=name, allow_html=True))
    return documents


def discover(ctx, *, cik: int) -> list[Document]:
    if "@" not in ctx.settings.sec_contact:
        raise SourceError("未設定 SEC 聯絡信箱，略過 EDGAR", Reason.CONTACT)
    response = ctx.http.get(f"{API}CIK{cik:010d}.json")
    try:
        filings = response.json()["filings"]
        documents = _select(filings["recent"], cik, ctx.year)
        for archive in filings.get("files", []):  # 較舊的申報放在分頁檔
            if archive["filingTo"] >= f"{ctx.year}-01-01" and archive["filingFrom"] <= f"{ctx.year + 1}-12-31":
                documents += _select(ctx.http.get(API + archive["name"]).json(), cik, ctx.year)
    except (ValueError, KeyError) as exc:
        raise SourceError("EDGAR 回應格式不符預期") from exc
    return documents
