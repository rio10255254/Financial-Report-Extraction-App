import json
from datetime import date

import pytest

from fre.library import MANIFEST, Library, coverage
from fre.matching import period_of
from fre.models import Document


@pytest.mark.parametrize(
    ("text", "period"),
    [
        ("202401_2317_AI1.pdf", 1),
        ("202404_2317_AI1.pdf", 4),
        ("Micron_10-Q_2024-02-29.htm", 1),
        ("10-Q_2024-06-30", 2),
        ("Q3 FY24 CFO Commentary", 3),
        ("FY2024-1Q-en.pdf", 1),
        ("2024 First Quarter Results", 1),
        ("2024年第三季合併財報", 3),
        ("2024 年年報", 4),
        ("AMD 2024 Annual Report", 4),
        ("Semi-Annual Report 2024", 2),
        ("Half-Year Report 2024", 2),
        ("Q1 Q2 Q3 Q4 下載", None),
        ("Rules of Endorsement 2024", None),
    ],
)
def test_period_of(text, period):
    assert period_of(text) == period


def test_period_uses_first_clue_that_answers():
    assert period_of("PDF", "2024Q2.pdf", "Q3") == 2


def test_coverage_separates_missing_from_not_yet_published():
    files = [{"period": 1}]
    assert coverage(files, 2024, date(2024, 9, 15)) == ["have", "missing", "pending", "pending"]
    assert coverage(files, 2024, date(2025, 4, 1)) == ["have", "missing", "missing", "missing"]


def test_manifest_from_2_0_is_upgraded(tmp_path):
    folder = tmp_path / "Acme"
    folder.mkdir()
    (folder / "Acme_2024_Q1.pdf").write_bytes(b"%PDF")
    (folder / MANIFEST).write_text(json.dumps({"a.com/q1.pdf?": "Acme_2024_Q1.pdf"}), "utf-8")
    doc = Document("https://a.com/q1.pdf", title="Q2 report")
    library = Library(tmp_path, "Acme")
    assert library.existing(doc) == "Acme_2024_Q1.pdf"
    assert [f["period"] for f in library.files(2024)] == [1]
    library.enrich(doc, 2024, "web")
    assert Library(tmp_path, "Acme").files(2024)[0]["period"] == 2


def test_path_of_only_returns_recorded_files(tmp_path):
    (tmp_path / "secret.txt").write_text("x")
    library = Library(tmp_path, "Acme")
    path = library.reserve(Document("https://a.com/a.pdf"), "a.pdf")
    path.write_bytes(b"%PDF")
    library.record(Document("https://a.com/a.pdf"), path, 2024, "web")
    assert library.path_of("a.pdf") == path
    assert library.path_of("../secret.txt") is None
