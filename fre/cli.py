"""命令列介面；沒有子命令時開啟圖形介面。"""

from __future__ import annotations

import argparse
import signal
import sys
from dataclasses import replace
from datetime import date

from . import __version__, config, runner
from .control import Control
from .models import Company, Event, EventKind, Status


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="fre", description="財報擷取系統")
    parser.add_argument("--version", action="version", version=__version__)
    commands = parser.add_subparsers(dest="command")
    commands.add_parser("gui", help="開啟圖形介面（預設）")

    run = commands.add_parser("run", help="下載財報")
    run.add_argument("companies", nargs="*", metavar="公司", help="公司名稱，省略則全部")
    run.add_argument("-y", "--year", type=int, default=date.today().year, help="西元年份（預設今年）")
    run.add_argument("-o", "--output", help="存檔目錄")
    run.add_argument("-w", "--workers", type=int, help="同時處理的公司數")
    run.add_argument("--everything", action="store_true", help="同年份的所有 PDF 都下載，不限財報")
    run.add_argument("--all-sources", action="store_true", help="所有來源都抓，不在第一個成功的來源停下")
    run.add_argument("--no-browser", action="store_true", help="不使用瀏覽器")
    run.add_argument("--watch", type=float, metavar="小時", help="循環執行，每隔幾小時檢查新文件")
    run.add_argument("-v", "--verbose", action="store_true", help="顯示詳細過程")

    commands.add_parser("list", help="列出公司清單")
    add = commands.add_parser("add", help="新增公司")
    add.add_argument("name")
    add.add_argument("url")
    remove = commands.add_parser("remove", help="移除自行新增的公司")
    remove.add_argument("name")
    return parser


def _pick(names: list[str]) -> list[Company]:
    companies = config.load_companies()
    if not names:
        return companies
    index = {key.lower(): c for c in companies for key in (c.name, c.label) if key}
    unknown = [n for n in names if n.lower() not in index]
    if unknown:
        raise ValueError(f"找不到公司：{', '.join(unknown)}（用 fre list 查看清單）")
    return [index[n.lower()] for n in names]


def _run(args: argparse.Namespace) -> int:
    settings = config.Settings.load()
    overrides = {
        "save_dir": args.output,
        "workers": args.workers,
        "reports_only": False if args.everything else None,
        "all_sources": args.all_sources or None,
        "browser": "never" if args.no_browser else None,
        "interval_hours": args.watch,
    }
    settings = replace(settings, **{k: v for k, v in overrides.items() if v is not None})
    companies = _pick(args.companies)
    control = Control()
    signal.signal(signal.SIGINT, lambda *_: control.stop())

    def show(event: Event) -> None:
        if event.kind is EventKind.FILE:
            print(f"  ↓ {event.message}", flush=True)
        elif event.kind is EventKind.LOG and (args.verbose or not event.company):
            print(f"    [{event.company}] {event.message}", flush=True)
        elif event.kind is EventKind.FINISHED:
            r = event.result
            print(
                f"[{r.status.value}] {r.company}：新增 {len(r.downloaded)}、已有 {len(r.existing)}（{r.source or '-'}）"
            )
            if not r.ok:
                for note in [*r.notes, *(f"未下載：{f}" for f in r.failed)]:
                    print(f"    {note}")

    results = runner.run(companies, args.year, settings, control, show, continuous=args.watch is not None)
    good = sum(r.ok for r in results)
    print(f"\n完成 {good}/{len(results)} 家，檔案位於 {settings.save_dir}")
    if problems := [r.company for r in results if not r.ok]:
        print("需要留意：" + "、".join(problems))
    if any(r.status is Status.CANCELLED for r in results):
        return 130
    return 0 if good == len(results) else 1


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        if args.command == "run":
            return _run(args)
        if args.command == "list":
            for c in config.load_companies():
                print(f"{c.name:<12} {c.label:<8} {' → '.join(s['type'] for s in c.sources)}")
        elif args.command == "add":
            print(f"已新增 {config.add_company(args.name, args.url).name}")
        elif args.command == "remove":
            if not config.remove_company(args.name):
                raise ValueError(f"自訂清單中沒有 {args.name}")
            print(f"已移除 {args.name}")
        else:
            from .app.main import main as gui_main

            gui_main()
    except ValueError as exc:
        print(f"錯誤：{exc}", file=sys.stderr)
        return 2
    return 0
