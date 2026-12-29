"""以本機 HTTP 伺服器跑完整流程，不連外部網站。"""

import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pytest

from fre import http as fre_http
from fre import runner
from fre.config import Settings
from fre.control import Control
from fre.http import Http
from fre.library import Library, document_key
from fre.models import Company, Document, EventKind, Reason, SourceError, Status
from fre.pipeline import build_filename
from fre.sources import edgar, q4, twse

PDF = b"%PDF-1.7\n" + b"x" * 3000


class Site:
    def __init__(self):
        self.routes: dict[str, tuple[int, str, bytes]] = {}
        self.hits: list[str] = []
        self.delay = 0.0
        site = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                site.hits.append(self.path)
                time.sleep(site.delay)
                status, kind, body = site.routes.get(self.path, (404, "text/html", b""))
                self.send_response(status)
                self.send_header("Content-Type", kind)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *_):
                pass

        self.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.url = f"http://127.0.0.1:{self.server.server_port}"
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def html(self, path, body):
        self.routes[path] = (200, "text/html", body.encode())

    def pdf(self, path, body=PDF):
        self.routes[path] = (200, "application/pdf", body)


@pytest.fixture
def site(monkeypatch):
    monkeypatch.setattr(fre_http, "DEFAULT_INTERVAL", 0)
    s = Site()
    yield s
    s.server.shutdown()


def execute(tmp_path, *companies, control=None, on_event=None, **settings):
    events = []

    def emit(event):
        events.append(event)
        if on_event:
            on_event(event)

    options = Settings(save_dir=str(tmp_path / "out"), browser="never", **settings)
    results = runner.run(companies, 2024, options, control or Control(), emit)
    assert events[-1].kind is EventKind.DONE
    return {r.company: r for r in results}


def web(name, *urls, **options):
    return Company(name, sources=tuple({"type": "web", "url": u, **options} for u in urls))


def test_downloads_only_matching_reports_then_skips_existing(site, tmp_path):
    site.html("/ir", '<a href="/2024-10K.pdf">10-K</a><a href="/2023-10K.pdf">10-K</a><a href="/2024-policy.pdf">x</a>')
    site.pdf("/2024-10K.pdf")
    result = execute(tmp_path, web("A", site.url + "/ir"))["A"]
    assert result.status is Status.OK
    assert result.downloaded == ["A_2024-10K.pdf"]
    assert (tmp_path / "out/A/A_2024-10K.pdf").read_bytes() == PDF
    again = execute(tmp_path, web("A", site.url + "/ir"))["A"]
    assert (again.downloaded, again.existing) == ([], ["A_2024-10K.pdf"])
    assert site.hits.count("/2024-10K.pdf") == 1


def test_follows_year_page(site, tmp_path):
    site.html("/ir", '<a href="/q/2024">2024</a><a href="/q/2023">2023</a>')
    site.html("/q/2024", '<h2>Quarterly Results</h2><a href="/q1.pdf">Q1 report</a>')
    site.pdf("/q1.pdf")
    assert execute(tmp_path, web("A", site.url + "/ir"))["A"].downloaded == ["A_2024_q1.pdf"]
    assert "/q/2023" not in site.hits


def test_follows_year_dropdown_with_urls(site, tmp_path):
    site.html("/ir", '<select><option value="/y/2024">2024</option></select>')
    site.html("/y/2024", '<a href="/f.pdf">財務報告</a>')
    site.pdf("/f.pdf")
    assert execute(tmp_path, web("A", site.url + "/ir"))["A"].ok


def test_explores_investor_pages_when_url_has_no_reports(site, tmp_path):
    site.html("/", '<a href="/about">About</a><a href="/ir">Investor Relations</a>')
    site.html("/ir", '<a href="/2024Q1-financial-report.pdf">Q1</a>')
    site.pdf("/2024Q1-financial-report.pdf")
    assert execute(tmp_path, web("A", site.url + "/"))["A"].ok
    assert "/about" not in site.hits


def test_falls_back_when_first_source_cannot_download(site, tmp_path):
    site.html("/bad", '<a href="/gone-2024-10K.pdf">10-K</a>')
    site.html("/good", '<a href="/ok-2024-10K.pdf">10-K</a>')
    site.pdf("/ok-2024-10K.pdf")
    result = execute(tmp_path, web("A", site.url + "/bad", site.url + "/good"))["A"]
    assert result.status is Status.OK
    assert result.downloaded == ["A_ok-2024-10K.pdf"]


def test_html_error_page_is_not_saved_as_pdf(site, tmp_path):
    site.html("/ir", '<a href="/2024-10K.pdf">10-K</a>')
    site.html("/2024-10K.pdf", "<html>login</html>")
    result = execute(tmp_path, web("A", site.url + "/ir"))["A"]
    assert result.status is Status.FAILED
    assert [p.name for p in (tmp_path / "out/A").glob("*")] == []


def test_one_broken_company_does_not_affect_others(site, tmp_path):
    site.html("/ir", '<a href="/2024-10K.pdf">10-K</a>')
    site.pdf("/2024-10K.pdf")
    broken = Company("B", sources=({"type": "web", "unknown": 1},))
    results = execute(tmp_path, web("A", site.url + "/ir"), broken)
    assert results["A"].ok
    assert results["B"].status is Status.FAILED


def test_stop_while_paused(site, tmp_path):
    site.html("/ir", "")
    control = Control()
    control.pause()
    threading.Timer(0.2, control.stop).start()
    results = execute(tmp_path, web("A", site.url + "/ir"), control=control)
    assert results["A"].status is Status.CANCELLED
    assert site.hits == []


def test_pause_blocks_and_resume_continues(site, tmp_path):
    site.html("/ir", '<a href="/2024-10K.pdf">10-K</a>')
    site.pdf("/2024-10K.pdf")
    control = Control()
    control.pause()
    seen = []
    threading.Timer(0.3, lambda: (seen.extend(site.hits), control.resume())).start()
    assert execute(tmp_path, web("A", site.url + "/ir"), control=control)["A"].ok
    assert seen == []


def test_continuous_run_repeats_until_stopped(site, tmp_path):
    site.html("/ir", '<a href="/2024-10K.pdf">10-K</a>')
    site.pdf("/2024-10K.pdf")
    control, finished = Control(), []

    def emit(event):
        if event.kind is EventKind.FINISHED:
            finished.append(event.result)
            if len(finished) == 3:
                control.stop()

    options = Settings(save_dir=str(tmp_path), browser="never", interval_hours=0.05 / 3600)
    runner.run([web("A", site.url + "/ir")], 2024, options, control, emit, continuous=True)
    assert [len(r.downloaded) for r in finished] == [1, 0, 0]


# ── 檔名與紀錄 ──


def name(url, title="", **options):
    return build_filename("X", 2024, Document(url, title, **options))


def test_filenames():
    assert name("https://x.com/2024-10K.pdf") == "X_2024-10K.pdf"
    assert name("https://x.com/Q1%2B2024.pdf") == "X_Q1 2024.pdf"
    assert name("https://x.com/%E7%AC%AC1%E5%AD%A3.pdf") == "X_2024_第1季.pdf"
    assert name("https://x.com/136258966284328189.pdf", "2024 Review Report") == "X_2024 Review Report 328189.pdf"
    assert name("https://x.com/Get?id=7", "2024年第一季合併財務報告") == "X_2024年第一季合併財務報告.pdf"
    assert "/" not in name("https://x.com/..%2F..%2Fevil.pdf")


def test_disposition_filename_decodes_utf8():
    header = 'attachment; filename="' + "113年財報.pdf".encode().decode("latin-1") + '"'
    assert build_filename("X", 2024, Document("https://x.com/dl?id=1"), header) == "X_113年財報.pdf"


def test_same_name_from_different_urls_does_not_overwrite(tmp_path):
    library = Library(tmp_path, "X")
    a, b = Document("https://x.com/a/r.pdf"), Document("https://x.com/b/r.pdf")
    first = library.reserve(a, "r.pdf")
    first.write_bytes(PDF)
    library.record(a, first, 2024, "web")
    assert library.reserve(b, "r.pdf") != first
    assert library.reserve(a, "r.pdf") == first


def test_document_key_ignores_cdn_hash():
    one = "https://c.net/_7a28ece8d4752e7a3ab04995dd68d020/amd/r.pdf"
    two = "https://c.net/_11111111111111111111111111111111/amd/r.pdf"
    assert document_key(one) == document_key(two)


# ── 各來源解析 ──


class FakeResponse:
    def __init__(self, payload):
        self.payload = payload
        self.content = payload if isinstance(payload, bytes) else b""

    def json(self):
        return self.payload


class FakeContext:
    year = 2024

    def __init__(self, *payloads, contact="me@example.com"):
        self.settings = Settings(sec_contact=contact)
        queue = list(payloads)
        self.http = Http(Control())
        self.http.get = lambda *_, **__: FakeResponse(queue.pop(0))


def test_twse_listing():
    row = "<tr>" + "".join(
        f"<td>{c}</td>"
        for c in ("2317", "113 年 第一季", "財務報告書", "", "", "IFRSs合併財報", "", "<a>202401_2317_AI1.pdf</a>", "4,207,765")
    ) + "</tr>"  # fmt: skip
    html = f"<table><tr><td>證券代號</td></tr>{row}{row.replace('.pdf', '.doc')}</table>".encode("big5")
    (doc,) = twse.discover(FakeContext(html), stock="2317")
    assert doc.filename == "202401_2317_AI1.pdf"
    assert "合併財報" in doc.title


def test_twse_is_left_alone_after_refusing():
    ctx = FakeContext(b"FOR SECURITY REASONS, ...")  # 只備一次回應，再發請求就會出錯
    for stock in ("2317", "2382"):
        with pytest.raises(SourceError, match="暫時限制") as error:
            twse.discover(ctx, stock=stock)
        assert error.value.reason is Reason.BUSY
    with pytest.raises(SourceError, match="暫時限制"):
        twse.resolve_ticket(ctx.http, "https://doc.twse.com.tw/x?step=9")


def test_q4_feed_filters_year_and_type():
    items = [
        {"DocumentTitle": "10-K", "DocumentPath": "https://c/x.pdf"},
        {"DocumentTitle": "Proxy statement", "DocumentPath": "https://c/p.pdf"},
        {"DocumentTitle": "Web", "DocumentPath": "https://c/x"},
    ]
    feed = {"GetFinancialReportListResult": [
        {"ReportTitle": "Fourth Quarter 2024", "ReportYear": 2024, "Documents": items},
        {"ReportTitle": "Old", "ReportYear": 2023, "Documents": items},
    ]}  # fmt: skip
    (doc,) = q4.discover(FakeContext(feed), host="ir.example.com")
    assert doc.title == "Fourth Quarter 2024 10-K"


def test_edgar_reads_recent_and_archived_filings():
    def table(*rows):
        keys = ("form", "reportDate", "accessionNumber", "primaryDocument")
        return {k: [r[i] for r in rows] for i, k in enumerate(keys)}

    recent = table(("10-Q", "2024-09-30", "0-24-1", "b.htm"), ("8-K", "2024-09-30", "0-24-2", "c.htm"))
    archives = [
        {"name": "a.json", "filingFrom": "2023-01-01", "filingTo": "2024-06-30"},
        {"name": "z.json", "filingFrom": "2001-01-01", "filingTo": "2010-01-01"},
    ]
    ctx = FakeContext(
        {"filings": {"recent": recent, "files": archives}}, table(("10-Q", "2024-03-31", "0-24-0", "a.htm"))
    )
    assert [d.filename for d in edgar.discover(ctx, cik=1)] == ["10-Q_2024-09-30.htm", "10-Q_2024-03-31.htm"]


def test_edgar_needs_contact():
    with pytest.raises(SourceError, match="信箱"):
        edgar.discover(FakeContext(contact=""), cik=1)


def test_contact_only_sent_to_sec():
    http = fre_http.Http(Control(), "me@example.com")
    assert "me@example.com" in http._headers("www.sec.gov", None)["User-Agent"]
    for host in ("example.com", "notsec.gov", "sec.gov.evil.com"):
        assert "me@example.com" not in str(http._headers(host, None))
