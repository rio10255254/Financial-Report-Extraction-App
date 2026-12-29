import json
import threading
import time

import pytest
import requests

from fre import config
from fre.app import desktop
from fre.app.server import Server
from fre.app.service import Service
from fre.library import Library
from fre.models import CompanyResult, Document, Event, EventKind, Reason, Status


@pytest.fixture
def app(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "APP_DIR", tmp_path / "home")
    config.Settings(save_dir=str(tmp_path / "files")).save()
    server = Server(Service())
    threading.Thread(target=server.serve_forever, daemon=True).start()
    yield server
    server.closing.set()
    server.shutdown()
    server.server_close()


def call(app, path, body=None, **headers):
    url = f"http://127.0.0.1:{app.server_port}/api/{path}"
    headers = {"X-Token": app.token, **headers}
    return requests.request("GET" if body is None else "POST", url, json=body, headers=headers, timeout=5)


def rows(app, year=2024):
    return {r["name"]: r for r in call(app, f"state?year={year}").json()["rows"]}


def save(app, name="AMD", filename="AMD_2024_Q1.pdf", content=b"%PDF-1"):
    library = Library(app.service._library(name).folder.parent, name)
    doc = Document(f"https://x.com/{filename}")
    path = library.reserve(doc, filename)
    path.write_bytes(content)
    library.record(doc, path, 2024, "web")
    return path


def test_rejects_other_sites_and_missing_token(app):
    assert call(app, "state?year=2024", **{"X-Token": "wrong"}).status_code == 401
    assert call(app, "state?year=2024", Host="evil.example").status_code == 403
    assert call(app, "stop", {}, **{"X-Token": ""}).status_code == 401


def test_static_files_have_safe_types(app):
    base = f"http://127.0.0.1:{app.server_port}"
    page = requests.get(base + "/", timeout=5)
    assert "script-src 'self'" in page.headers["Content-Security-Policy"]
    assert app.token not in page.text
    assert requests.get(base + "/app.js", timeout=5).headers["Content-Type"].startswith("text/javascript")


def test_state_shows_coverage_and_serves_file(app):
    save(app)
    row = rows(app)["AMD"]
    assert row["coverage"] == ["have", "missing", "missing", "missing"]
    assert call(app, "file?name=AMD&file=AMD_2024_Q1.pdf").content == b"%PDF-1"
    assert call(app, "file?name=AMD&file=../../home/settings.json").status_code == 404
    assert not rows(app, 2023)["AMD"]["files"]


def test_downloaded_html_is_sandboxed(app):
    save(app, filename="AMD_10-K_2024.htm", content=b"<script>1</script>")
    policy = call(app, "file?name=AMD&file=AMD_10-K_2024.htm").headers["Content-Security-Policy"]
    assert policy.startswith("sandbox;") and "allow-scripts" not in policy


def test_run_reports_progress_and_remembers_reason(app, monkeypatch):
    release = threading.Event()

    def fake(companies, year, settings, control, emit, continuous=False):
        name = companies[0].name
        emit(Event(EventKind.STARTED, name))
        emit(Event(EventKind.LOG, name, "搜尋中"))
        release.wait(5)
        result = CompanyResult(name, Status.FAILED, notes=["edgar：需要信箱"], reasons=[Reason.CONTACT])
        emit(Event(EventKind.FINISHED, name, result=result))
        emit(Event(EventKind.DONE))

    monkeypatch.setattr("fre.app.service.runner.run", fake)
    channel = app.service.subscribe()
    assert call(app, "run", {"names": ["Broadcom"], "year": 2024}).ok
    assert call(app, "run", {"names": ["AMD"], "year": 2024}).status_code == 400
    release.set()
    kinds = []
    while "done" not in kinds:
        kinds.append(channel.get(timeout=5)["kind"])
    assert {"rows", "log", "run"} <= set(kinds)
    assert app.service.run_state() is None and not app.service.busy
    assert "搜尋中" in call(app, "log?name=Broadcom").json()[0]
    # 重新啟動後仍記得
    assert Service().row(app.service._companies["Broadcom"], 2024)["last"]["reasons"] == ["contact"]


@pytest.mark.parametrize(
    "bad",
    [
        {"workers": 99}, {"workers": "x"}, {"interval_hours": 0}, {"sec_contact": "nope"}, {"theme": "pink"},
        {"save_dir": "relative/path"}, {"save_dir": ""}, {"reports_only": "yes"}, {"unknown": 1},
        {"interval_hours": "nan"},
    ],
)  # fmt: skip
def test_bad_settings_are_not_saved(app, bad):
    before = config.Settings.load()
    assert call(app, "settings", bad).status_code == 400
    assert config.Settings.load() == before


def test_settings_from_form_values(app):
    assert call(app, "settings", {"workers": "2", "interval_hours": "1.5", "theme": "dark"}).ok
    saved = config.Settings.load()
    assert (saved.workers, saved.interval_hours, saved.theme) == (2, 1.5, "dark")


def test_custom_company_lifecycle(app):
    assert call(app, "company/add", {"name": "Acme", "url": "https://acme.test/ir"}).ok
    assert rows(app)["Acme"]["region"] == "自訂"
    assert call(app, "company/remove", {"name": "AMD"}).status_code == 400
    assert call(app, "company/remove", {"name": "Acme"}).ok
    assert "Acme" not in rows(app)


def test_reveal_uses_recorded_path(app, monkeypatch):
    opened = []
    monkeypatch.setattr(desktop, "reveal", opened.append)
    path = save(app)
    assert call(app, "reveal", {"name": "AMD", "file": path.name}).ok
    assert opened == [path]


def test_exits_after_last_window_closes(app, monkeypatch):
    monkeypatch.setattr("fre.app.server.IDLE_EXIT", 0.5)
    monkeypatch.setattr("fre.app.server.STARTUP_GRACE", 60)
    monkeypatch.setattr("fre.app.server.HEARTBEAT", 0.2)
    threading.Thread(target=app.watch, daemon=True).start()
    stream = requests.get(f"http://127.0.0.1:{app.server_port}/api/events?token={app.token}", stream=True, timeout=5)
    time.sleep(1.5)
    assert not app.closing.is_set()
    stream.close()
    assert app.closing.wait(6)


def test_history_file_damage_is_ignored(app):
    config.APP_DIR.mkdir(exist_ok=True)
    (config.APP_DIR / "history.json").write_text(json.dumps([1]), "utf-8")
    assert Service().state(2024)["rows"]


def test_damaged_settings_are_set_aside(tmp_path):
    from fre.app.main import _start_service

    config.APP_DIR.mkdir(parents=True)
    (config.APP_DIR / "settings.json").write_text("{broken", "utf-8")
    assert _start_service().settings == config.Settings()
    assert (config.APP_DIR / "settings.broken").read_text("utf-8") == "{broken"


def upload(app, content, **query):
    url = f"http://127.0.0.1:{app.server_port}/api/file/add"
    params = {"name": "AMD", "file": "Q2 report.pdf", "year": 2024, **query}
    return requests.post(url, params=params, data=content, headers={"X-Token": app.token}, timeout=5)


def test_manual_file_fills_gap(app):
    assert upload(app, b"%PDF-1").json()["period"] == 2
    assert upload(app, b"%PDF-2", file="scan.pdf", period=3).json()["period"] == 3
    row = rows(app)["AMD"]
    assert row["coverage"] == ["missing", "have", "have", "missing"]
    assert upload(app, b"%PDF-1").ok  # 同一份再加一次不會重複
    assert len(rows(app)["AMD"]["files"]) == 2


def test_manual_file_is_checked(app, tmp_path):
    assert upload(app, b"<html>").status_code == 400
    assert upload(app, b"%PDF", name="Nobody").status_code == 400
    assert upload(app, b"%PDF", period=9).status_code == 400
    assert upload(app, b"%PDF", file="../../evil.pdf").ok
    saved = [p for p in tmp_path.rglob("*") if p.is_file() and p.read_bytes() == b"%PDF"]
    assert [p.parent.name for p in saved] == ["AMD"]
    assert not list(tmp_path.rglob(".upload-*"))


def test_period_can_be_corrected_and_stays(app):
    path = save(app)
    assert call(app, "file/period", {"name": "AMD", "file": path.name, "period": 3}).ok
    library = app.service._library("AMD")
    library.enrich(Document(f"https://x.com/{path.name}"), 2024, "web")
    assert rows(app)["AMD"]["coverage"] == ["missing", "missing", "have", "missing"]
    assert call(app, "file/period", {"name": "AMD", "file": path.name, "period": None}).ok
    assert "have" not in rows(app)["AMD"]["coverage"]


def test_files_are_locked_while_downloading(app):
    path = save(app)
    app.service._live = {"AMD": "working"}
    assert call(app, "file/period", {"name": "AMD", "file": path.name, "period": 3}).status_code == 400


def test_skipped_quarters_apply_to_every_year(app):
    save(app)
    assert call(app, "company/skip", {"name": "AMD", "slots": [1, 3]}).ok
    assert rows(app)["AMD"]["coverage"] == ["have", "missing", "skip", "missing"]
    assert rows(app, 2023)["AMD"]["coverage"] == ["skip", "missing", "skip", "missing"]
    assert call(app, "company/skip", {"name": "AMD", "slots": [7]}).status_code == 400


def test_preferences_survive_restart(app):
    assert call(app, "company/favorite", {"name": "AMD", "on": True}).ok
    assert call(app, "prefs", {"filter": "fav"}).ok
    for bad in ({"skip": {}}, {"favorites": ["Nobody"]}, {"welcomed": "yes"}, {"x": 1}):
        assert call(app, "prefs", bad).status_code == 400
    state = Service().state(2024)
    assert state["prefs"]["filter"] == "fav" and state["prefs"]["welcomed"]
    assert [r["name"] for r in state["rows"] if r["favorite"]] == ["AMD"]


def test_favorites_download_first(app, monkeypatch):
    order = []
    monkeypatch.setattr(
        "fre.app.service.runner.run", lambda companies, *_, **__: order.extend(c.name for c in companies)
    )
    app.service.set_favorite("Samsung", True)
    assert call(app, "run", {"names": ["HonHai", "AMD", "Samsung"], "year": 2024}).ok
    time.sleep(0.2)
    assert order == ["Samsung", "HonHai", "AMD"]
