"""使用者設定與公司清單。"""

from __future__ import annotations

import json
import os
import re
import tomllib
from dataclasses import asdict, dataclass, fields
from importlib import resources
from pathlib import Path

from .models import Company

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
    dark_mode: bool = False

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
        _write_json(path or APP_DIR / "settings.json", asdict(self))


def _write_json(path: Path, data: object) -> None:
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
    return [Company(name, "自訂", ({"type": "web", "url": url},), True) for name, url in raw.items()]


def load_companies() -> list[Company]:
    """內建清單加上使用者自行新增的公司；同名時以使用者的為準。"""
    merged = {c.name.lower(): c for c in builtin_companies()}
    merged.update({c.name.lower(): c for c in custom_companies()})
    return list(merged.values())


def add_company(name: str, url: str) -> Company:
    name, url = name.strip(), url.strip()
    if not name or re.search(r'[\\/:*?"<>|\x00-\x1f]', name) or name.strip(". ") != name:
        raise ValueError('公司名稱不可空白，也不可包含 \\ / : * ? " < > |')
    if not re.match(r"https?://[^/\s]+", url):
        raise ValueError("網址必須以 http:// 或 https:// 開頭")
    current = {c.name: c.sources[0]["url"] for c in custom_companies()}
    current[name] = url
    _write_json(_custom_path(), current)
    return Company(name, "自訂", ({"type": "web", "url": url},), True)


def remove_company(name: str) -> bool:
    current = {c.name: c.sources[0]["url"] for c in custom_companies()}
    if name not in current:
        return False
    del current[name]
    _write_json(_custom_path(), current)
    return True
