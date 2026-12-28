"""從 HTML 取出文件連結與其上下文。靜態頁面與瀏覽器渲染後的頁面共用同一套邏輯。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from urllib.parse import unquote, urldefrag, urljoin, urlsplit

from bs4 import BeautifulSoup, Tag

from .models import Document

DEFAULT_LINK_PATTERN = r"\.pdf|download|file_url|getfile|get_ir|/documents/"
_PAGE_SKIP = re.compile(r"\.(?:pdf|xlsx?|docx?|pptx?|zip|jpe?g|png|mp[34]|ics)(?:$|\?)", re.I)
_HEADINGS = ["h1", "h2", "h3", "h4", "h5", "h6"]


@dataclass(frozen=True)
class PageLink:
    url: str
    text: str


@dataclass(frozen=True)
class Page:
    documents: list[Document]
    links: list[PageLink]


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _contexts(node: Tag) -> tuple[str, ...]:
    """所在列文字、最近的標題、祖先元素 id（折疊區塊常以年份命名）。"""
    row, ids = "", []
    for depth, parent in enumerate(node.parents):
        if parent.name in (None, "body", "html"):
            break
        if depth < 5:
            text = _clean(parent.get_text(" "))
            if len(text) <= 200:
                row = text
        if parent.get("id"):
            ids.append(str(parent["id"]))
    heading = node.find_previous(_HEADINGS)
    return tuple(t for t in (row, _clean(heading.get_text(" ")) if heading else "", *ids[:4]) if t)


def parse(html: str | bytes, base_url: str, link_pattern: str | None = None) -> Page:
    soup = BeautifulSoup(html, "html.parser")
    if base := soup.find("base", href=True):
        base_url = urljoin(base_url, base["href"])
    pattern = re.compile(link_pattern or DEFAULT_LINK_PATTERN, re.I)
    documents: dict[str, Document] = {}
    links: dict[str, PageLink] = {}
    for node in soup.select("a[href], [data-href]"):
        raw = (node.get("href") or node.get("data-href") or "").strip()
        try:
            url = urldefrag(urljoin(base_url, raw)).url
            scheme = urlsplit(url).scheme
        except ValueError:
            continue
        if not raw or raw.startswith("#") or scheme not in ("http", "https"):
            continue
        title = _clean(node.get_text(" ")) or str(node.get("title") or node.get("aria-label") or "")
        if pattern.search(unquote(url)):
            previous = documents.get(url)
            if previous is None or (not previous.title and title):
                documents[url] = Document(url, title[:200], referer=base_url, contexts=_contexts(node))
        if not _PAGE_SKIP.search(url):
            links.setdefault(url, PageLink(url, title[:200]))
    for option in soup.select("option[value]"):  # 以下拉選單跳頁的網站（Liteon、AcBel）
        if re.match(r"https?://|/\w", option["value"]):
            url = urljoin(base_url, option["value"])
            links.setdefault(url, PageLink(url, _clean(option.get_text(" "))))
    return Page(list(documents.values()), list(links.values()))
