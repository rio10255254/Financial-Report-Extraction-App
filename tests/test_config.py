import ast
from pathlib import Path

import pytest

from fre import config
from fre.sources import REGISTRY

LEGACY = Path(__file__).parents[1] / "legacy" / "FRE-v1.0.1.py"
RENAMED = {"samina": "sanmina"}  # 原版拼字錯誤


def test_every_original_company_is_kept():
    tree = ast.parse(LEGACY.read_text("utf-8"))
    urls = next(
        ast.literal_eval(n.value)
        for n in tree.body
        if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "") == "site_urls"
    )
    original = {RENAMED.get(n.lower(), n.lower()) for n in urls}
    assert {c.name.lower() for c in config.builtin_companies()} == original


def test_company_list_is_well_formed():
    companies = config.builtin_companies()
    assert len({c.name for c in companies}) == len(companies) == 51
    for company in companies:
        assert company.sources
        assert all(s["type"] in REGISTRY for s in company.sources)


def test_custom_company_roundtrip():
    config.add_company(" ACME ", "https://acme.example/ir")
    assert config.load_companies()[-1].name == "ACME"
    assert config.remove_company("ACME")
    assert not config.remove_company("ACME")


def test_custom_company_overrides_builtin():
    config.add_company("amd", "https://example.com/ir")
    matches = [c for c in config.load_companies() if c.name.lower() == "amd"]
    assert [c.label for c in matches] == ["自訂"]


@pytest.mark.parametrize(
    ("name", "url"), [("", "https://x.com"), ("../evil", "https://x.com"), ("..", "https://x.com"), ("A", "x.com")]
)
def test_invalid_company_rejected(name, url):
    with pytest.raises(ValueError):
        config.add_company(name, url)


def test_settings_roundtrip_ignores_unknown_keys():
    settings = config.Settings(workers=2, sec_contact="a@b.c")
    settings.save()
    path = config.APP_DIR / "settings.json"
    path.write_text(path.read_text("utf-8").replace("{", '{"old_key": 1,', 1), "utf-8")
    assert config.Settings.load() == settings
