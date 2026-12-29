"""使用者設定與公司清單。"""

from __future__ import annotations

import json
import os
import re
import tomllib
from dataclasses import asdict, dataclass, fields, replace
from importlib import resources
from pathlib import Path

from .models import Company

CUSTOM_LABEL = "自訂"
APP_DIR = Path(os.environ.get("FRE_HOME") or Path.home() / ".fre")


@dataclass
class Settings:
    save_dir: str = str(Path.home() / "FinancialReports")
    workers: int = 4
    browser: str = "auto"  # auto / never
    headless: bool = True
    reports_only: bool = True  # 只要財報；關閉則同年份的所有 PDF 都下載
    all_sources: bool = False  # 不在第一個成功的來源停下，全部來源都抓
    interval_hours: float = 24.0  # 循環執行的間隔
    sec_contact: str = ""  # SEC 規定自動化程式須提供聯絡信箱；只會送給 sec.gov
    theme: str = "auto"  # auto / light / dark

    @classmethod
    def load(cls, path: Path | None = None) -> Settings:
        path = path or APP_DIR / "settings.json"
        try:
            raw = json.loads(path.read_text("utf-8"))
        except FileNotFoundError:
            return cls()
        except (OSError, ValueError) as exc:
            raise ValueError(f"設定檔無法讀取：{path}（{exc}）") from exc
        known = {f.name for f in fields(cls)}
        return cls(**{k: v for k, v in raw.items() if k in known})

    def save(self, path: Path | None = None) -> None:
        write_json(path or APP_DIR / "settings.json", asdict(self))


def checked(settings: Settings, changes: dict) -> Settings:
    """套用介面送來的變更；型別或範圍不對就拒絕，不寫入壞掉的設定。"""
    known = {f.name: type(getattr(settings, f.name)) for f in fields(settings)}
    clean: dict = {}
    for key, value in changes.items():
        if key not in known:
            raise ValueError(f"沒有這個設定：{key}")
        kind = known[key]
        if kind is bool and not isinstance(value, bool):
            raise ValueError(f"{key} 必須是開或關")
        try:
            clean[key] = value if kind is bool else kind(value)
        except (TypeError, ValueError):
            raise ValueError("請輸入數字") from None
        if kind is str:
            clean[key] = clean[key].strip()
    result = replace(settings, **clean)
    if not 1 <= result.workers <= 8:
        raise ValueError("同時處理的公司數需為 1 到 8")
    if not 0.5 <= result.interval_hours <= 24 * 30:
        raise ValueError("檢查間隔需為 0.5 小時到 30 天")
    if result.sec_contact and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", result.sec_contact):
        raise ValueError("信箱格式不正確")
    if result.theme not in ("auto", "light", "dark") or result.browser not in ("auto", "never"):
        raise ValueError("設定值不正確")
    if "save_dir" in clean:
        folder = Path(result.save_dir).expanduser()
        if not result.save_dir or not folder.is_absolute():
            raise ValueError("請輸入完整的資料夾路徑")
        try:
            folder.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ValueError(f"無法使用這個資料夾：{exc.strerror}") from None
        result.save_dir = str(folder)
    return result


def write_json(path: Path, data: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), "utf-8")
    temp.replace(path)


def builtin_companies() -> list[Company]:
    data = tomllib.loads(resources.files("fre").joinpath("companies.toml").read_text("utf-8"))
    return [
        Company(c["name"], c.get("label", ""), tuple(c["sources"]), c.get("minguo", False)) for c in data["company"]
    ]


def _custom_path() -> Path:
    return APP_DIR / "companies.json"


def custom_companies() -> list[Company]:
    try:
        raw: dict[str, str] = json.loads(_custom_path().read_text("utf-8"))
    except FileNotFoundError:
        return []
    return [Company(name, CUSTOM_LABEL, ({"type": "web", "url": url},), True) for name, url in raw.items()]


def load_companies() -> list[Company]:
    """內建清單加上使用者自行新增的公司；同名時以使用者的為準。"""
    merged = {c.name.lower(): c for c in builtin_companies()}
    merged.update({c.name.lower(): c for c in custom_companies()})
    return list(merged.values())


def validate_url(url: str) -> None:
    if not re.match(r"https?://[^/\s]+\S*$", url.strip()):
        raise ValueError("網址必須以 http:// 或 https:// 開頭")


def add_company(name: str, url: str) -> Company:
    name, url = name.strip(), url.strip()
    if not name or re.search(r'[\\/:*?"<>|\x00-\x1f]', name) or name.strip(". ") != name:
        raise ValueError('公司名稱不可空白，也不可包含 \\ / : * ? " < > |')
    validate_url(url)
    current = {c.name: c.sources[0]["url"] for c in custom_companies()}
    current[name] = url
    write_json(_custom_path(), current)
    return Company(name, CUSTOM_LABEL, ({"type": "web", "url": url},), True)


def remove_company(name: str) -> bool:
    current = {c.name: c.sources[0]["url"] for c in custom_companies()}
    if name not in current:
        return False
    del current[name]
    write_json(_custom_path(), current)
    return True
