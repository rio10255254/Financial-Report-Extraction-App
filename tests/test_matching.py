import pytest

from fre.matching import is_report, matches_year, url_filename, years_in
from fre.models import Document


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("2024 Annual Report", {2024}),
        ("1Q24 Earnings Release", {2024}),
        ("Q1 FY24 results", {2024}),
        ("Q4F24", {2024}),
        ("BHE-Earnings-Release-Q32024", {2024}),
        ("Q3'24", {2024}),
        ("2024Q1", {2024}),
        ("Q241", {2024}),
        ("113年第一季", {2024}),
        ("113Q4 合併", {2024}),
        ("第99年度", {2010}),
        ("20240331", {2024}),
        ("202401_2317_AI1", {2024}),
        # 公布日期不算報告年份
        ("2024-12-03 Q3 FY25 results", {2025}),
        ("Q1 10-Q", set()),
        ("doc_11398", set()),
        ("serial 2031391", set()),
        ("Audit report", set()),
    ],
)
def test_years_in(text, expected):
    assert years_in(text) == expected


def test_bare_minguo_only_when_allowed():
    assert years_in("113聯發科技年報") == set()
    assert years_in("113聯發科技年報", bare_minguo=True) == {2024}


def year_ok(url, title="", contexts=(), **options):
    return matches_year(Document(url, title, contexts=contexts), 2024, **options)


def test_title_beats_filename_and_directory():
    assert year_ok("https://x.com/2025/report.pdf", "Q4 2024 results")
    assert not year_ok("https://x.com/2024/report.pdf", "Q4 2023 results")


def test_directory_used_when_name_has_no_year():
    assert year_ok("https://x.com/Financial%20Reports/2024/%E7%AC%AC1%E5%AD%A3.pdf")


def test_upload_directory_is_not_a_report_year():
    assert not year_ok("https://x.com/wp-content/uploads/2024/05/report.pdf")


def test_original_false_positive_is_fixed():
    assert not year_ok("https://x.com/files/doc_11398/2019-annual.pdf", bare_minguo=True)


def test_year_menu_in_context_is_ignored():
    assert not year_ok("https://x.com/a.pdf", "第一季", ("年份 2022 2023 2024 2025",))
    assert year_ok("https://x.com/a.pdf", "PDF", ("Q3 2024 Earnings Release",))


def test_default_applies_only_without_any_evidence():
    assert year_ok("https://x.com/a.pdf", default=True)
    assert not year_ok("https://x.com/2023.pdf", default=True)


def test_filename_before_uuid():
    assert url_filename("https://x.com/d/FY24%20Report.pdf/df6369a9-b645?t=1") == "FY24 Report.pdf"


@pytest.mark.parametrize(
    ("name", "title", "expected"),
    [
        ("2024-10K.pdf", "", True),
        ("2024Q4FinancialReportTC.pdf", "Slides", True),
        ("Plexus-2024-Annual-Report-and-2025-Proxy-Statement.pdf", "", True),
        ("x.pdf", "113 年 第一季 IFRSs合併財報", True),
        ("Q4-Earnings-Presentation.pdf", "", False),
        ("a.pdf", "法說會簡報", False),
        ("Q4-Transcript.pdf", "", False),
        ("2025-Proxy-Statement.pdf", "", False),
        ("Intellectual_Property_Management_Policy_2024.pdf", "", False),
        ("2024股東常會議事錄_tw.pdf", "", False),
        ("2024-01-monthly-sales.pdf", "", False),
        ("abc.pdf", "PDF", False),
    ],
)
def test_is_report(name, title, expected):
    assert is_report(Document(f"https://x.com/{name}", title)) is expected


def test_is_report_uses_context_but_policy_name_wins():
    assert is_report(Document("https://x.com/abc.pdf", "PDF", contexts=("Quarterly Results",)))
    assert not is_report(Document("https://x.com/policy.pdf", "", contexts=("Financial Reports",)))
