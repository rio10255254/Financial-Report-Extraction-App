"""圖形介面。

工作執行緒只把 Event 放進佇列，所有元件更新都在主執行緒的 _drain() 進行
（原版從背景執行緒直接改元件，是偶發卡死的來源）。
"""

from __future__ import annotations

import os
import platform
import queue
import subprocess
import threading
import tkinter as tk
import webbrowser
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox
from urllib.parse import quote

import ttkbootstrap as ttk
from ttkbootstrap.constants import BOTH, DANGER, END, INFO, LEFT, PRIMARY, RIGHT, SECONDARY, SUCCESS, WARNING, X, Y

from . import __version__, config, runner, updates
from .control import Control
from .models import Event, EventKind, Status

FEEDBACK_EMAIL = "rio91527@gmail.com"
LIGHT, DARK = "flatly", "darkly"
_PENDING = "等待中"


def open_folder(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)
    if platform.system() == "Windows":
        os.startfile(path)  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["open" if platform.system() == "Darwin" else "xdg-open", str(path)])


class App:
    def __init__(self, root: ttk.Window, settings: config.Settings) -> None:
        self.root = root
        self.settings = settings
        self.events: queue.Queue = queue.Queue()
        self.control: Control | None = None
        root.title(f"財報擷取系統 v{__version__}")
        root.geometry("1180x760")
        root.minsize(960, 600)
        self._build_toolbar()
        self._build_body()
        self._build_buttons()
        self._reload_companies()
        self._set_running(False)
        root.protocol("WM_DELETE_WINDOW", self._close)
        root.after(100, self._drain)
        threading.Thread(target=self._check_update, daemon=True).start()

    # ── 版面 ──

    def _build_toolbar(self) -> None:
        bar = ttk.Frame(self.root, padding=(12, 12, 12, 4))
        bar.pack(fill=X)
        ttk.Label(bar, text="擷取年份").pack(side=LEFT)
        this_year = date.today().year
        self.year = ttk.Combobox(bar, width=6, state="readonly", values=[str(y) for y in range(this_year, 2009, -1)])
        self.year.set(str(this_year))
        self.year.pack(side=LEFT, padx=(6, 20))
        ttk.Label(bar, text="新增公司").pack(side=LEFT)
        self.new_name = ttk.Entry(bar, width=14)
        self.new_name.pack(side=LEFT, padx=(6, 4))
        ttk.Label(bar, text="財報網址").pack(side=LEFT)
        self.new_url = ttk.Entry(bar, width=44)
        self.new_url.pack(side=LEFT, padx=(6, 4))
        ttk.Button(bar, text="加入", command=self.add_company, bootstyle=PRIMARY).pack(side=LEFT)
        self.version = ttk.Label(bar, text=f"v{__version__}")
        self.version.pack(side=RIGHT)

    def _build_body(self) -> None:
        body = ttk.Panedwindow(self.root, orient="horizontal")
        body.pack(fill=BOTH, expand=True, padx=12, pady=6)

        left = ttk.Frame(body)
        columns = {"name": ("公司", 160), "status": ("狀態", 90), "files": ("新增／已有", 80), "source": ("來源", 90)}
        self.table = ttk.Treeview(left, columns=list(columns), show="headings", selectmode="extended")
        for key, (text, width) in columns.items():
            self.table.heading(key, text=text)
            self.table.column(key, width=width, anchor="w")
        self._scrollable(left, self.table)
        self.table.tag_configure("good", foreground="#18a058")
        self.table.tag_configure("bad", foreground="#e0483e")
        self.table.tag_configure("busy", foreground="#e08e0b")
        self.table.bind("<<TreeviewSelect>>", lambda _: self._update_run_label())
        self.table.bind("<Double-1>", self._show_details)
        self.table.bind("<Delete>", self.remove_selected)
        body.add(left, weight=2)

        right = ttk.Notebook(body)
        self.files = self._text_tab(right, "已下載檔案")
        self.output = self._text_tab(right, "執行紀錄")
        body.add(right, weight=3)

    def _scrollable(self, parent, widget) -> None:
        bar = ttk.Scrollbar(parent, command=widget.yview)
        widget.configure(yscrollcommand=bar.set)
        bar.pack(side=RIGHT, fill=Y)
        widget.pack(side=LEFT, fill=BOTH, expand=True)

    def _text_tab(self, notebook, title: str) -> tk.Text:
        frame = ttk.Frame(notebook)
        text = tk.Text(frame, wrap="word", state="disabled", relief="flat", padx=8, pady=6)
        self._scrollable(frame, text)
        notebook.add(frame, text=title)
        return text

    def _build_buttons(self) -> None:
        bar = ttk.Frame(self.root, padding=(12, 4, 12, 12))
        bar.pack(fill=X)
        self.run_button = ttk.Button(bar, text="全部執行", width=16, command=self.run, bootstyle=SUCCESS)
        self.pause_button = ttk.Button(bar, text="暫停", command=self.pause, bootstyle=WARNING)
        self.stop_button = ttk.Button(bar, text="停止", command=self.stop, bootstyle=DANGER)
        for button in (self.run_button, self.pause_button, self.stop_button):
            button.pack(side=LEFT, padx=(0, 6))
        self.continuous = tk.BooleanVar(value=False)
        self.continuous_check = ttk.Checkbutton(
            bar, text=f"循環執行（每 {self.settings.interval_hours:g} 小時）", variable=self.continuous
        )
        self.continuous_check.pack(side=LEFT, padx=10)
        self.progress = ttk.Label(bar, text="")
        self.progress.pack(side=LEFT, padx=10)
        self.settings_button = ttk.Button(bar, text="設定", command=self.open_settings, bootstyle=SECONDARY)
        for button in (
            self.settings_button,
            ttk.Button(bar, text="切換深淺色", command=self.toggle_theme, bootstyle=SECONDARY),
            ttk.Button(bar, text="意見反映", command=self.send_feedback, bootstyle=SECONDARY),
            ttk.Button(bar, text="儲存紀錄", command=self.save_output, bootstyle=SECONDARY),
            ttk.Button(
                bar, text="開啟資料夾", command=lambda: open_folder(Path(self.settings.save_dir)), bootstyle=INFO
            ),
        ):
            button.pack(side=RIGHT, padx=(6, 0))

    # ── 公司清單 ──

    def _reload_companies(self) -> None:
        self.companies = {c.name: c for c in config.load_companies()}
        self.results: dict = {}
        self.table.delete(*self.table.get_children())
        for company in self.companies.values():
            text = f"{company.name} {company.label}".strip()
            self.table.insert("", END, iid=company.name, values=(text, "", "", ""))

    def add_company(self) -> None:
        try:
            company = config.add_company(self.new_name.get(), self.new_url.get())
        except ValueError as exc:
            messagebox.showerror("無法新增", str(exc))
            return
        self._reload_companies()
        self.new_name.delete(0, END)
        self.new_url.delete(0, END)
        self.table.selection_set(company.name)
        self.table.see(company.name)
        self._append(self.output, f"已新增 {company.name}，按「執行選取」即可下載\n")

    def remove_selected(self, _event=None) -> None:
        custom = {c.name for c in config.custom_companies()}
        names = [n for n in self.table.selection() if n in custom]
        if self.control or not names:
            return
        if messagebox.askyesno("移除公司", f"從清單移除 {'、'.join(names)}？（已下載的檔案會保留）"):
            for name in names:
                config.remove_company(name)
            self._reload_companies()

    def _show_details(self, _event) -> None:
        name = self.table.focus()
        if not name:
            return
        lines = [f"來源：{s['type']}　{s.get('url') or s.get('host') or s.get('stock') or s.get('cik')}"
                 for s in self.companies[name].sources]  # fmt: skip
        if result := self.results.get(name):
            lines += ["", f"狀態：{result.status.value}", *result.notes, *(f"未下載：{f}" for f in result.failed)]
        messagebox.showinfo(name, "\n".join(lines))

    # ── 執行控制 ──

    def _update_run_label(self) -> None:
        count = len(self.table.selection())
        self.run_button.configure(text=f"執行選取（{count}）" if count else "全部執行")

    def _set_running(self, running: bool) -> None:
        idle, busy = ("disabled", "normal") if running else ("normal", "disabled")
        for widget in (self.run_button, self.continuous_check, self.settings_button, self.new_name, self.new_url):
            widget.configure(state=idle)
        for widget in (self.pause_button, self.stop_button):
            widget.configure(state=busy)
        self.pause_button.configure(text="暫停")

    def run(self) -> None:
        if self.control:
            return
        names = self.table.selection() or self.table.get_children()
        chosen = [self.companies[n] for n in names]
        self.results = {}
        self.total = len(chosen)
        for name in self.table.get_children():
            self._row(name, _PENDING if name in names else "", "", "")
        self._append(self.output, f"開始：{self.year.get()} 年，{len(chosen)} 家公司\n")
        self.control = Control()
        self._set_running(True)
        threading.Thread(
            target=runner.run,
            args=(chosen, int(self.year.get()), self.settings, self.control, self.events.put),
            kwargs={"continuous": self.continuous.get()},
            daemon=True,
        ).start()

    def pause(self) -> None:
        if not self.control:
            return
        if self.control.paused:
            self.control.resume()
            self.pause_button.configure(text="暫停")
        else:
            self.control.pause()
            self.pause_button.configure(text="繼續")

    def stop(self) -> None:
        if self.control:
            self.control.stop()
            self.stop_button.configure(state="disabled")
            self._append(self.output, "正在停止…\n")

    # ── 事件 ──

    def _drain(self) -> None:
        for _ in range(200):  # 每次限量，避免大量紀錄時介面停頓
            try:
                event = self.events.get_nowait()
            except queue.Empty:
                break
            self._handle(event)
        self.root.after(100, self._drain)

    def _handle(self, event: Event) -> None:
        match event.kind:
            case EventKind.LOG:
                self._append(
                    self.output, f"[{event.company}] {event.message}\n" if event.company else f"{event.message}\n"
                )
            case EventKind.STARTED:
                self._row(event.company, "處理中", "", "", "busy")
            case EventKind.FILE:
                self._append(self.files, f"{event.message}\n")
            case EventKind.FINISHED:
                result = event.result
                self.results[event.company] = result
                tag = "good" if result.ok else "" if result.status is Status.CANCELLED else "bad"
                count = f"{len(result.downloaded)}／{len(result.existing)}"
                self._row(event.company, result.status.value, count, result.source, tag)
                self._append(
                    self.output, "".join(f"[{event.company}] {n}\n" for n in result.notes) if not result.ok else ""
                )
                self.progress.configure(text=f"{len(self.results)}/{self.total}")
            case EventKind.DONE:
                failed = [n for n, r in self.results.items() if not r.ok and r.status is not Status.CANCELLED]
                self._append(self.output, f"結束。需要留意：{'、'.join(failed) or '無'}\n")
                self.control = None
                self._set_running(False)
                self._update_run_label()

    def _row(self, name: str, status: str, files: str, source: str, tag: str = "") -> None:
        self.table.item(name, values=(self.table.set(name, "name"), status, files, source), tags=(tag,) if tag else ())

    @staticmethod
    def _append(box: tk.Text, text: str) -> None:
        if text:
            box.configure(state="normal")
            box.insert(END, text)
            box.see(END)
            box.configure(state="disabled")

    # ── 其他功能 ──

    def open_settings(self) -> None:
        SettingsDialog(self)

    def apply_settings(self) -> None:
        self.settings.save()
        self.continuous_check.configure(text=f"循環執行（每 {self.settings.interval_hours:g} 小時）")

    def toggle_theme(self) -> None:
        self.settings.dark_mode = not self.settings.dark_mode
        ttk.Style().theme_use(DARK if self.settings.dark_mode else LIGHT)
        self.settings.save()

    def save_output(self) -> None:
        path = filedialog.asksaveasfilename(
            defaultextension=".txt", initialfile=f"fre_log_{date.today()}.txt", filetypes=[("文字檔", "*.txt")]
        )
        if path:
            Path(path).write_text(self.output.get("1.0", END), "utf-8")

    def send_feedback(self) -> None:
        subject = quote(f"版本 {__version__} 意見反映 - {date.today()}")
        body = quote("請在此輸入您的意見...")
        webbrowser.open_new(f"https://mail.google.com/mail/?view=cm&fs=1&to={FEEDBACK_EMAIL}&su={subject}&body={body}")

    def _check_update(self) -> None:
        if release := updates.newer_release():
            self.events.put(Event(EventKind.LOG, message=f"有新版本 {release[0]}：{release[1]}"))

    def _close(self) -> None:
        if self.control:
            if not messagebox.askokcancel("結束", "仍在下載，確定要結束嗎？"):
                return
            self.control.stop()
        self.root.destroy()


class SettingsDialog:
    def __init__(self, app: App) -> None:
        self.app = app
        s = app.settings
        self.window = ttk.Toplevel(app.root)
        self.window.title("設定")
        self.window.transient(app.root)
        frame = ttk.Frame(self.window, padding=16)
        frame.pack(fill=BOTH, expand=True)
        self.save_dir = tk.StringVar(value=s.save_dir)
        self.workers = tk.StringVar(value=str(s.workers))
        self.interval = tk.StringVar(value=f"{s.interval_hours:g}")
        self.contact = tk.StringVar(value=s.sec_contact)
        self.reports_only = tk.BooleanVar(value=s.reports_only)
        self.all_sources = tk.BooleanVar(value=s.all_sources)
        self.browser = tk.BooleanVar(value=s.browser != "never")
        rows = [("存檔資料夾", self.save_dir), ("同時處理公司數（1–8）", self.workers),
                ("循環間隔（小時）", self.interval), ("SEC 聯絡信箱", self.contact)]  # fmt: skip
        for index, (label, variable) in enumerate(rows):
            ttk.Label(frame, text=label).grid(row=index, column=0, sticky="w", pady=5)
            ttk.Entry(frame, textvariable=variable, width=46).grid(row=index, column=1, padx=8)
        ttk.Button(frame, text="瀏覽", command=self._browse, bootstyle=SECONDARY).grid(row=0, column=2)
        ttk.Label(frame, text="美國 SEC 要求自動化程式提供信箱，未填則略過 EDGAR 來源；信箱只會送給 sec.gov。").grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        checks = [("只下載財報（關閉則下載同年份所有 PDF）", self.reports_only),
                  ("所有來源都抓，不在第一個成功的來源停下", self.all_sources),
                  ("必要時使用瀏覽器讀取動態網頁", self.browser)]  # fmt: skip
        for index, (label, variable) in enumerate(checks, start=5):
            ttk.Checkbutton(frame, text=label, variable=variable).grid(
                row=index, column=0, columnspan=3, sticky="w", pady=4
            )
        ttk.Button(frame, text="儲存", command=self._save, bootstyle=PRIMARY).grid(row=8, column=2, pady=(10, 0))

    def _browse(self) -> None:
        if folder := filedialog.askdirectory(parent=self.window, initialdir=self.save_dir.get()):
            self.save_dir.set(folder)

    def _save(self) -> None:
        try:
            workers, interval = int(self.workers.get()), float(self.interval.get())
            if not (1 <= workers <= 8 and interval >= 0.5 and self.save_dir.get().strip()):
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "設定有誤", "公司數需為 1–8，間隔至少 0.5 小時，且須指定存檔資料夾", parent=self.window
            )
            return
        s = self.app.settings
        s.save_dir, s.workers, s.interval_hours = self.save_dir.get().strip(), workers, interval
        s.sec_contact = self.contact.get().strip()
        s.reports_only, s.all_sources = self.reports_only.get(), self.all_sources.get()
        s.browser = "auto" if self.browser.get() else "never"
        self.app.apply_settings()
        self.window.destroy()


def main() -> None:
    settings = config.Settings.load()
    root = ttk.Window(themename=DARK if settings.dark_mode else LIGHT)
    App(root, settings)
    root.mainloop()
