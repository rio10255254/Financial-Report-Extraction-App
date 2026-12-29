"""臺灣證券交易所「公開資訊觀測站電子書」：所有上市櫃公司的財務報告 PDF。"""

from __future__ import annotations

import re
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit

from bs4 import BeautifulSoup

from ..matching import MINGUO_OFFSET
from ..models import Document, Reason, SourceError

ENDPOINT = "https://doc.twse.com.tw/server-java/t57sb01"


def _decode(content: bytes) -> str:
    if b"FOR SECURITY REASONS" in content:
        raise SourceError("證交所暫時拒絕存取（查詢過於頻繁或 IP 受限），請稍後再試", Reason.BLOCKED)
    return content.decode("big5", "replace")


def parse_listing(html: str, stock: str) -> list[Document]:
    documents = []
    for row in BeautifulSoup(html, "html.parser").find_all("tr"):
        cells = [cell.get_text(" ", strip=True) for cell in row.find_all("td", recursive=False)]
        if len(cells) < 8 or cells[0] != stock or not cells[7].lower().endswith(".pdf"):
            continue
        filename = cells[7]
        ticket = f"{ENDPOINT}?{urlencode({'step': 9, 'kind': 'A', 'co_id': stock, 'filename': filename})}"
        documents.append(Document(ticket, f"{cells[1]} {cells[5]}", filename, ticket_url=ticket))
    return documents


def discover(ctx, *, stock: str) -> list[Document]:
    response = ctx.http.get(
        ENDPOINT,
        params={
            "step": 1, "colorchg": 1, "co_id": stock, "year": ctx.year - MINGUO_OFFSET, "seamon": "", "mtype": "A",
        },
    )  # fmt: skip
    return parse_listing(_decode(response.content), stock)


def resolve_ticket(http, ticket_url: str) -> str:
    """證交所不提供固定網址，每次下載前要先換取臨時連結。"""
    response = http.post(ENDPOINT, data=dict(parse_qsl(urlsplit(ticket_url).query)))
    match = re.search(r"""href=['"]([^'"]+\.pdf)['"]""", _decode(response.content), re.I)
    if not match:
        raise SourceError("證交所未提供下載連結")
    return urljoin(ENDPOINT, match[1])
