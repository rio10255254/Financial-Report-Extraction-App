"""公司官網。取代原版 25 個各自為政的 fetch_pdf_links_* 函式。

依成本由低到高嘗試，找到就停：
1. 直接抓 HTML（多數網站足夠；而且許多網站只擋無頭瀏覽器）
2. 跟進標示目標年份的子頁面（AMD、Broadcom、Toshiba…）
3. 用瀏覽器渲染，切換年份選單、按「載入更多」（SK hynix、Compal、Nanya…）
4. 沿著「投資人關係／財務報告」等連結往下找（網站改版、網址失效時的後路）
"""

from __future__ import annotations

import re
from urllib.parse import urlsplit

from ..html import Page, PageLink, parse
from ..matching import MINGUO_OFFSET, is_report, matches_year, years_in
from ..models import Document, Reason, SourceError

MAX_YEAR_PAGES = 12
MAX_EXPLORE_PAGES = 8
_EXPLORE = re.compile(
    r"financial (?:report|statement|result|info)|quarterly|annual report|earnings|investor|"
    r"財務報|財報|季報|年報|財務資訊|財務報表|投資人|投資者|法人",
    re.I,
)
_BLOCK_MARKERS = ("perfdrive.com", "Just a moment...", "請稍候...", "_Incapsula_", "Captcha")


def _is_challenge(html: str, url: str) -> bool:
    return any(marker in html[:5000] or marker in url for marker in _BLOCK_MARKERS)


def _site(url: str) -> str:
    host = urlsplit(url).hostname or ""
    parts = host.split(".")
    short_suffix = len(parts) > 2 and len(parts[-1]) == 2 and parts[-2] in ("com", "co", "org", "net")
    return ".".join(parts[-3:] if short_suffix else parts[-2:])


class _Crawler:
    def __init__(self, ctx, link_pattern: str | None) -> None:
        self.ctx = ctx
        self.pattern = link_pattern
        self.visited: set[str] = set()

    def fetch(self, url: str) -> Page:
        self.visited.add(url)
        response = self.ctx.http.get(url)
        content_type = response.headers.get("Content-Type", "html").lower()
        if "html" not in content_type:
            raise SourceError(f"{url} 不是網頁")
        if _is_challenge(response.text, response.url):
            raise SourceError(f"{urlsplit(url).hostname} 要求人機驗證", Reason.BLOCKED)
        self.visited.add(response.url)
        return parse(response.content, response.url, self.pattern)

    def matching(self, page: Page, *, default: bool = False) -> list[Document]:
        ctx = self.ctx
        return [
            d
            for d in page.documents
            if matches_year(d, ctx.year, bare_minguo=ctx.company.minguo, default=default)
            and (is_report(d) or not ctx.settings.reports_only)
        ]

    def follow(self, links: list[PageLink], limit: int, *, default: bool = False) -> tuple[list[Document], list[Page]]:
        found: list[Document] = []
        pages: list[Page] = []
        for link in links[:limit]:
            try:
                page = self.fetch(link.url)
            except SourceError as exc:
                self.ctx.log(f"子頁面無法讀取：{exc}")
                continue
            pages.append(page)
            found += self.matching(page, default=default)
        return found, pages

    def year_links(self, page: Page, origin: str) -> list[PageLink]:
        """標示目標年份的同網站子頁面，像財報的排前面。"""
        year = self.ctx.year
        links = [
            link
            for link in page.links
            if link.url not in self.visited
            and _site(link.url) == _site(origin)
            and year in (years_in(link.text) or years_in(urlsplit(link.url).path))
        ]
        return sorted(links, key=lambda link: not _EXPLORE.search(f"{link.text} {link.url}"))

    def explore_links(self, page: Page, origin: str) -> list[PageLink]:
        scored = []
        for link in page.links:
            if link.url in self.visited or _site(link.url) != _site(origin):
                continue
            path = urlsplit(link.url).path.replace("-", " ").replace("_", " ")
            hits = len(set(m.lower() for m in _EXPLORE.findall(f"{link.text} {path}")))
            if hits:
                scored.append((-hits, len(link.url), link))
        return [link for *_, link in sorted(scored, key=lambda item: item[:2])]


def _dedupe(documents: list[Document]) -> list[Document]:
    return list({d.url: d for d in documents}.values())


def discover(ctx, *, url: str, link_pattern: str | None = None, render: str = "auto") -> list[Document]:
    url = url.replace("{year}", str(ctx.year)).replace("{minguo}", str(ctx.year - MINGUO_OFFSET))
    crawler = _Crawler(ctx, link_pattern)
    problems: list[SourceError] = []
    page: Page | None = None
    dated = str(ctx.year) in url  # 網址已指定年份時，頁面上未標年份的文件即屬於該年

    if render != "always":
        try:
            page = crawler.fetch(url)
            if found := crawler.matching(page, default=dated):
                return _dedupe(found)
            found, _ = crawler.follow(crawler.year_links(page, url), MAX_YEAR_PAGES, default=True)
            if found:
                return _dedupe(found)
        except SourceError as exc:
            problems.append(exc)

    if render != "never" and ctx.settings.browser != "never":
        ctx.log("靜態頁面找不到，改用瀏覽器")
        try:
            rendered = ctx.browsers.render(url, ctx.year, ctx.control, ctx.log)
            found = []
            if any(_is_challenge(s.html, s.url) for s in rendered[:1]):
                raise SourceError(f"{urlsplit(url).hostname} 要求人機驗證", Reason.BLOCKED)
            for snapshot in rendered:
                candidate = parse(snapshot.html, snapshot.url, link_pattern)
                found += crawler.matching(candidate, default=dated or snapshot.year_selected)
                page = candidate if page is None or len(candidate.links) > len(page.links) else page
            if found:
                return _dedupe(found)
            if page is not None:
                found, _ = crawler.follow(crawler.year_links(page, url), MAX_YEAR_PAGES, default=True)
                if found:
                    return _dedupe(found)
        except SourceError as exc:
            problems.append(exc)

    if page is not None:
        found, pages = crawler.follow(crawler.explore_links(page, url), MAX_EXPLORE_PAGES)
        for sub in [] if found else pages:
            found, _ = crawler.follow(crawler.year_links(sub, url), 4, default=True)
            if found:
                break
        if found:
            return _dedupe(found)
    if problems:
        blocked = next((p.reason for p in problems if p.reason is Reason.BLOCKED), problems[0].reason)
        raise SourceError("；".join(dict.fromkeys(map(str, problems))), blocked)
    return []
