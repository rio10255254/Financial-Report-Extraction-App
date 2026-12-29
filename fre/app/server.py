"""只綁定 127.0.0.1 的 HTTP 服務。

任何網站都能對 localhost 發送請求，因此每個 API 都要求啟動時產生的隨機權杖，
並檢查 Host 標頭以防 DNS rebinding。
"""

from __future__ import annotations

import hmac
import json
import queue
import re
import secrets
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib import resources
from urllib.parse import parse_qs, quote, urlsplit

from . import desktop
from .service import Service

HEARTBEAT = 5.0
IDLE_EXIT = 12.0
STARTUP_GRACE = 90.0  # 冷開機時瀏覽器可能很慢
MAX_BODY = 64 * 1024
MAX_UPLOAD = 200 * 1024 * 1024
# 不用 mimetypes：Windows 登錄檔可能把 .js 對應成純文字，瀏覽器會拒絕執行
_STATIC = {
    "/": ("index.html", "text/html"),
    "/app.css": ("app.css", "text/css"),
    "/app.js": ("app.js", "text/javascript"),
    "/icon.svg": ("icon.svg", "image/svg+xml"),
}
_PAGE_POLICY = "default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'"


class Server(ThreadingHTTPServer):
    daemon_threads = True

    def __init__(self, service: Service, port: int = 0) -> None:
        super().__init__(("127.0.0.1", port), Handler)
        self.service = service
        self.token = secrets.token_urlsafe(24)
        self.closing = threading.Event()

    @property
    def url(self) -> str:
        return f"http://127.0.0.1:{self.server_port}/#{self.token}"

    def watch(self) -> None:
        """視窗都關閉後結束程式；正在下載則先做完這一輪，不留下看不見的背景程式。"""
        last_seen = time.monotonic() + STARTUP_GRACE - IDLE_EXIT
        while not self.closing.wait(1):
            if self.service.viewers or self.service.busy:
                last_seen = time.monotonic()
            elif time.monotonic() - last_seen > IDLE_EXIT:
                self.closing.set()
        self.shutdown()


class Handler(BaseHTTPRequestHandler):
    server: Server
    protocol_version = "HTTP/1.1"

    def log_message(self, *_args) -> None:
        pass

    def do_GET(self) -> None:
        self._dispatch("GET")

    def do_POST(self) -> None:
        self._dispatch("POST")

    # ── 共用 ──

    def _dispatch(self, method: str) -> None:
        self.route = urlsplit(self.path)
        self.query = {k: v[0] for k, v in parse_qs(self.route.query).items()}
        try:
            if not re.fullmatch(rf"(?:127\.0\.0\.1|localhost):{self.server.server_port}", self.headers.get("Host", "")):
                return self._error(403, "不允許的來源")
            if method == "GET" and self.route.path in _STATIC:
                return self._static(*_STATIC[self.route.path])
            supplied = self.headers.get("X-Token") or self.query.get("token", "")
            if not hmac.compare_digest(supplied.encode(), self.server.token.encode()):
                return self._error(401, "連線已失效，請重新開啟程式")
            action = getattr(self, f"{method.lower()}_{self.route.path.removeprefix('/api/').replace('/', '_')}", None)
            if action is None or not self.route.path.startswith("/api/"):
                return self._error(404, "找不到")
            action()
        except ValueError as exc:
            self._error(400, str(exc))
        except (BrokenPipeError, ConnectionResetError):
            self.close_connection = True

    def _send(self, status: int, kind: str, body: bytes, **headers: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Cache-Control", "no-store")
        for key, value in headers.items():
            self.send_header(key.replace("_", "-"), value)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, data: object, status: int = 200) -> None:
        self._send(status, "application/json; charset=utf-8", json.dumps(data, ensure_ascii=False).encode())

    def _error(self, status: int, message: str) -> None:
        self.close_connection = True  # 可能還有未讀的內容
        self._json({"error": message}, status)

    def _static(self, name: str, kind: str) -> None:
        body = resources.files("fre.app").joinpath("static", name).read_bytes()
        self._send(200, f"{kind}; charset=utf-8", body, Content_Security_Policy=_PAGE_POLICY)

    def _body(self) -> dict:
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 <= length <= MAX_BODY:
            raise ValueError("內容過大")
        data = json.loads(self.rfile.read(length) or b"{}")
        if not isinstance(data, dict):
            raise ValueError("格式錯誤")
        return data

    def _year(self, value: object) -> int:
        year = int(str(value))
        if not 1990 <= year <= 2100:
            raise ValueError("年份超出範圍")
        return year

    # ── 查詢 ──

    def get_state(self) -> None:
        self._json(self.server.service.state(self._year(self.query.get("year"))))

    def get_log(self) -> None:
        self._json(self.server.service.log(self.query.get("name", "")))

    def get_log_file(self) -> None:
        body = self.server.service.full_log().encode("utf-8-sig")
        self._send(200, "text/plain; charset=utf-8", body, Content_Disposition='attachment; filename="fre-log.txt"')

    def get_file(self) -> None:
        name = self.query.get("file", "")
        path = self.server.service.file_path(self.query.get("name", ""), name)
        if path is None:
            return self._error(404, "檔案已不在資料夾中")
        kind = "application/pdf" if path.suffix.lower() == ".pdf" else "text/html"
        headers = {"Content_Disposition": f"inline; filename*=UTF-8''{quote(name)}"}
        if kind == "text/html":  # EDGAR 文件是外部內容，不可取得本服務的權限
            headers["Content_Security_Policy"] = "sandbox; default-src 'none'; style-src 'unsafe-inline'; img-src data:"
        self._send(200, kind, path.read_bytes(), **headers)

    def get_events(self) -> None:
        channel = self.server.service.subscribe()
        try:
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            self.end_headers()
            self.close_connection = True
            while not self.server.closing.is_set():
                try:
                    message = f"data: {json.dumps(channel.get(timeout=HEARTBEAT), ensure_ascii=False)}\n\n"
                except queue.Empty:
                    message = ": heartbeat\n\n"  # 讓已關閉的視窗被偵測到
                self.wfile.write(message.encode())
                self.wfile.flush()
        except OSError:
            pass
        finally:
            self.server.service.unsubscribe(channel)

    # ── 動作 ──

    def _done(self) -> None:
        self._json({"ok": True})

    def post_run(self) -> None:
        data = self._body()
        self.server.service.start(data.get("names") or [], self._year(data.get("year")), data.get("continuous") is True)
        self._done()

    def post_pause(self) -> None:
        self.server.service.pause(self._body().get("paused") is True)
        self._done()

    def post_stop(self) -> None:
        self._body()
        self.server.service.stop()
        self._done()

    def post_settings(self) -> None:
        self.server.service.update_settings(self._body())
        self._done()

    def post_company_check(self) -> None:
        data = self._body()
        self._json(self.server.service.check_company(str(data.get("url", "")), self._year(data.get("year"))))

    def post_company_add(self) -> None:
        data = self._body()
        self.server.service.add_company(str(data.get("name", "")), str(data.get("url", "")))
        self._done()

    def post_company_remove(self) -> None:
        self.server.service.remove_company(str(self._body().get("name", "")))
        self._done()

    def post_prefs(self) -> None:
        self.server.service.update_prefs(self._body())
        self._done()

    def post_company_favorite(self) -> None:
        data = self._body()
        self.server.service.set_favorite(str(data.get("name", "")), data.get("on") is True)
        self._done()

    def post_company_skip(self) -> None:
        data = self._body()
        self.server.service.set_skipped(str(data.get("name", "")), data.get("slots"))
        self._done()

    def post_file_period(self) -> None:
        data = self._body()
        self.server.service.set_period(str(data.get("name", "")), str(data.get("file", "")), data.get("period"))
        self._done()

    def post_file_add(self) -> None:
        """內容就是檔案本身；檔名等資訊放在網址參數。"""
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 < length <= MAX_UPLOAD:
            raise ValueError("檔案是空的，或超過 200 MB")

        def chunks():
            left = length
            while left and (chunk := self.rfile.read(min(left, 1 << 16))):
                left -= len(chunk)
                yield chunk
            if left:
                raise ValueError("檔案沒有傳完，請再試一次")

        query = self.query
        entry = self.server.service.add_file(
            query.get("name", ""),
            query.get("file", "檔案.pdf"),
            self._year(query.get("year")),
            query.get("period"),
            chunks(),
        )
        self._json({"file": entry["file"], "period": entry["period"]})

    def post_reveal(self) -> None:
        data, service = self._body(), self.server.service
        target = desktop.root_folder(service.settings.save_dir)
        if name := data.get("name"):
            path = service.file_path(name, data.get("file", ""))
            target = path or service._library(service._company(name).name).folder
        desktop.reveal(target)
        self._done()

    def post_pick_folder(self) -> None:
        self._body()
        self._json({"path": desktop.pick_folder(self.server.service.settings.save_dir)})
