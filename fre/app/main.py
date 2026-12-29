"""啟動介面。已有執行中的程式時直接開它的視窗，不會重複啟動。"""

from __future__ import annotations

import json
import threading

import requests

from .. import config
from . import desktop
from .server import Server
from .service import Service


def _instance_path():
    return config.APP_DIR / "instance.json"


def _running_url() -> str | None:
    try:
        url = json.loads(_instance_path().read_text("utf-8"))["url"]
        base, token = url.split("/#")
        response = requests.get(f"{base}/api/log", headers={"X-Token": token}, timeout=2)
        return url if response.ok else None
    except (OSError, ValueError, KeyError, requests.RequestException):
        return None


def _start_service() -> Service:
    """設定檔損壞時改名保留並以預設值啟動；沒有主控台的視窗程式無法靠錯誤訊息求助。"""
    try:
        return Service()
    except (ValueError, TypeError):
        for path in config.APP_DIR.glob("*.json"):
            try:
                json.loads(path.read_text("utf-8"))
            except ValueError:
                path.replace(path.with_suffix(".broken"))
        return Service()


def main(open_window: bool = True) -> None:
    if url := _running_url():
        desktop.open_window(url)
        return
    service = _start_service()
    server = Server(service)
    config.write_json(_instance_path(), {"url": server.url})
    _instance_path().chmod(0o600)
    threading.Thread(target=server.watch, daemon=True).start()
    threading.Thread(target=service.check_update, daemon=True).start()
    print(f"介面已開啟；若視窗沒有出現，請用瀏覽器開啟 {server.url}")
    if open_window:
        desktop.open_window(server.url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        service.stop()
    finally:
        server.closing.set()
        _instance_path().unlink(missing_ok=True)
