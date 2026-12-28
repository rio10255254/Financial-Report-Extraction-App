import pytest

from fre import config


@pytest.fixture(autouse=True)
def isolated_home(tmp_path, monkeypatch):
    """測試不可碰到使用者真正的設定檔。"""
    monkeypatch.setattr(config, "APP_DIR", tmp_path / "home")
