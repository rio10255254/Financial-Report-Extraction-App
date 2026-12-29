"""與作業系統打交道：開視窗、開資料夾、選資料夾。"""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
import sys
import webbrowser
from pathlib import Path

_PICKER = """
import sys, tkinter
from tkinter import filedialog
root = tkinter.Tk(); root.withdraw(); root.attributes("-topmost", True)
sys.stdout.buffer.write((filedialog.askdirectory(initialdir=sys.argv[1]) or "").encode())
"""


def _spawn(*command: str) -> None:
    subprocess.Popen(command, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def _app_browser() -> str | None:
    """支援 --app 獨立視窗的瀏覽器；Windows 10 以上必有 Edge。"""
    system = platform.system()
    if system == "Windows":
        relative = [r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"]
        roots = [os.environ.get(k) for k in ("ProgramFiles(x86)", "ProgramFiles", "LocalAppData")]
        candidates = [str(Path(root, r)) for r in relative for root in roots if root]
    elif system == "Darwin":
        candidates = [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        ]
    else:
        names = ("google-chrome", "chromium", "chromium-browser", "microsoft-edge")
        candidates = [path for name in names if (path := shutil.which(name))]
    return next((c for c in candidates if Path(c).is_file()), None)


def open_window(url: str) -> None:
    if browser := _app_browser():
        try:
            _spawn(browser, f"--app={url}", "--window-size=1240,860")
            return
        except OSError:
            pass
    webbrowser.open_new(url)


def root_folder(save_dir: str) -> Path:
    folder = Path(save_dir).expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def reveal(path: Path) -> None:
    """在檔案總管中開啟資料夾；path 是檔案時選取它。"""
    if not path.exists():
        raise ValueError("還沒有下載任何檔案")
    system = platform.system()
    try:
        if system == "Windows":
            if path.is_file():
                subprocess.Popen(f'explorer /select,"{path}"')
            else:
                os.startfile(path)  # type: ignore[attr-defined]
        elif system == "Darwin":
            _spawn("open", *(["-R"] if path.is_file() else []), str(path))
        else:
            _spawn("xdg-open", str(path if path.is_dir() else path.parent))
    except OSError as exc:
        raise ValueError("無法開啟檔案總管") from exc


def pick_folder(initial: str) -> str:
    """以獨立行程開啟原生的資料夾選擇視窗；取消時回傳空字串。"""
    try:
        result = subprocess.run([sys.executable, "-c", _PICKER, initial], capture_output=True, timeout=600)
    except (OSError, subprocess.TimeoutExpired):
        result = None
    if result is None or result.returncode:
        raise ValueError("這台電腦無法開啟選擇視窗，請直接輸入路徑")
    return result.stdout.decode()
