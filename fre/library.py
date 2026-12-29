"""已下載檔案的紀錄：避免重複下載，並回答「這家公司這一年還缺哪一季」。"""

from __future__ import annotations

import hashlib
import json
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urlsplit

from .matching import period_of, url_filename, years_in
from .models import Document

MANIFEST = ".manifest.json"
SLOTS = (1, 2, 3, 4)  # 第 4 格為全年：第四季財報與年報擇一即可


def sanitize(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", name).strip(" ._")


def document_key(url: str) -> str:
    """CDN 會在路徑插入隨部署改變的雜湊；去掉後才能認出是同一份文件。"""
    parts = urlsplit(url)
    path = re.sub(r"/_?[0-9a-f]{20,}(?=/)", "", parts.path)
    return f"{parts.hostname}{path}?{re.sub(r'(^|&)t=[0-9]+', '', parts.query)}"


def _upgrade(entry: str | dict) -> dict:
    """2.0 的紀錄只有檔名，年份與季別由檔名推回。"""
    if isinstance(entry, dict):
        return entry
    years = years_in(entry, bare_minguo=True)
    return {"file": entry, "title": "", "year": max(years) if years else None, "period": period_of(entry), "source": ""}


class Library:
    def __init__(self, root: Path, company: str) -> None:
        self.folder = root / sanitize(company)
        self._path = self.folder / MANIFEST
        try:
            raw = json.loads(self._path.read_text("utf-8"))
            self._entries: dict[str, dict] = {k: _upgrade(v) for k, v in raw.items()}
        except (FileNotFoundError, ValueError, AttributeError):
            self._entries = {}

    def _present(self, entry: dict) -> bool:
        return (self.folder / entry["file"]).is_file()

    def existing(self, doc: Document) -> str | None:
        entry = self._entries.get(document_key(doc.url))
        return entry["file"] if entry and self._present(entry) else None

    def enrich(self, doc: Document, year: int, source: str) -> None:
        """替舊版紀錄補上標題與季別。"""
        entry = self._entries.get(document_key(doc.url))
        if entry and "saved" not in entry:
            self.record(doc, self.folder / entry["file"], year, source)

    def files(self, year: int) -> list[dict]:
        found = [e for e in self._entries.values() if e["year"] == year and self._present(e)]
        return sorted(found, key=lambda e: (e["period"] or 9, e["file"]))

    def path_of(self, name: str) -> Path | None:
        """只交出紀錄中的檔案，呼叫端傳來的名稱不會被當成路徑使用。"""
        entry = next((e for e in self._entries.values() if e["file"] == name), None)
        return self.folder / entry["file"] if entry and self._present(entry) else None

    def reserve(self, doc: Document, name: str) -> Path:
        """不同文件同名時加上短雜湊，避免互相覆蓋。"""
        self.folder.mkdir(parents=True, exist_ok=True)
        key = document_key(doc.url)
        owner = next((k for k, e in self._entries.items() if e["file"] == name), None)
        if owner not in (None, key) and (self.folder / name).exists():
            stem, dot, extension = name.rpartition(".")
            name = f"{stem}_{hashlib.sha1(key.encode()).hexdigest()[:6]}{dot}{extension}"
        return self.folder / name

    def record(self, doc: Document, path: Path, year: int, source: str) -> None:
        self._entries[document_key(doc.url)] = {
            "file": path.name,
            "title": doc.title,
            "year": year,
            "period": period_of(doc.title, doc.filename or "", url_filename(doc.url), path.name, *doc.contexts[:2]),
            "source": source,
            "saved": datetime.now().isoformat(timespec="seconds"),
        }
        self._save()

    def add_file(self, source: Path, filename: str, year: int, period: int | None) -> dict:
        """收下使用者自行下載的 PDF（source 會被移走）；沒指定季別時由檔名判斷。"""
        with source.open("rb") as stream:
            if b"%PDF" not in stream.read(1024):
                raise ValueError(f"{filename} 不是 PDF 檔")
            stream.seek(0)
            digest = hashlib.file_digest(stream, "sha1").hexdigest()
        key = f"manual:{digest}"
        name = sanitize(filename)
        if not name.startswith(f"{self.folder.name}_"):
            name = f"{self.folder.name}_{name}"
        if known := self._entries.get(key):
            name = known["file"]
        elif (self.folder / name).exists():
            name = f"{Path(name).stem}_{digest[:6]}.pdf"
        source.replace(self.folder / name)
        self._entries[key] = {
            "file": name,
            "title": "",
            "year": year,
            "period": period or period_of(filename),
            "source": "manual",
            "saved": datetime.now().isoformat(timespec="seconds"),
        }
        self._save()
        return self._entries[key]

    def set_period(self, name: str, period: int | None) -> None:
        entry = next((e for e in self._entries.values() if e["file"] == name), None)
        if entry is None:
            raise ValueError("找不到這個檔案")
        entry["period"] = period
        entry.setdefault("saved", "")  # 避免下次檢查時又被自動判斷蓋掉
        self._save()

    def _save(self) -> None:
        temp = self._path.with_suffix(".tmp")
        temp.write_text(json.dumps(self._entries, ensure_ascii=False, indent=1), "utf-8")
        temp.replace(self._path)


def _expected_by(year: int, slot: int) -> date:
    """一般公司最晚公布的時間：季報為季末後 60 天，年報為次年 3 月底。"""
    if slot == 4:
        return date(year + 1, 3, 31)
    return date(year, slot * 3 + 1, 1) + timedelta(days=60)


def coverage(files: list[dict], year: int, today: date | None = None) -> list[str]:
    """四個格子各自的狀態：have 已有、missing 缺少、pending 尚未到公布時間。"""
    today = today or date.today()
    held = {f["period"] for f in files}
    return ["have" if slot in held else "missing" if today > _expected_by(year, slot) else "pending" for slot in SLOTS]
