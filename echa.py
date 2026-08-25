"""ECHA C&L inventory 命令列工具。

用法::

    python echa.py substance update
    python echa.py substance clear
    python echa.py classification sync 71-43-2 100.000.685
    python echa.py classification clear --file cas_list.txt
    python echa.py show 71-43-2
    python echa.py export --file cas_list.txt --output output.xlsx
    python echa.py gui

在 Windows 主控台中，--file 與 --output 不帶路徑（或整個省略）會開啟系統
內建的檔案選擇器；輸出被導向檔案／管線時則自動停用，不影響腳本執行。
加上 --no-dialog 或設定 ECHA_NO_DIALOG=1 可強制關閉。

substance 可簡寫成 sub，classification 可簡寫成 cls：

    python echa.py sub update
    python echa.py cls sync 71-43-2

物質識別碼可直接混用 CAS No.（71-43-2）與 ECHA RML ID（100.000.685），
格式會自動辨識。
"""

from __future__ import annotations

import argparse
import asyncio
import json
import sys
from pathlib import Path

import dialogs
import pipeline
import progress


class _Ask:
    """旗標有給但沒帶值時的哨符，代表「開檔案選擇器」。"""

    def __repr__(self) -> str:  # pragma: no cover - 只在錯誤訊息中出現
        return "<選擇檔案>"


ASK = _Ask()


def _read_identifier_file(source: str) -> list[str]:
    """Read one identifier per line; '-' reads stdin, '#' starts a comment."""

    if source == "-":
        content = sys.stdin.read()
    else:
        content = Path(source).read_text(encoding="utf-8-sig")

    return [
        line.strip()
        for line in content.splitlines()
        if line.strip() and not line.lstrip().startswith("#")
    ]


def _dialogs_enabled(args) -> bool:
    return not getattr(args, "no_dialog", False) and dialogs.is_available()


def _ask_identifier_file(parser: argparse.ArgumentParser, args) -> str:
    """跳出 Windows 檔案選擇器挑識別碼清單；取消則沿用原本的錯誤訊息。"""

    if not _dialogs_enabled(args):
        parser.error("請直接給定識別碼或使用 --file")

    selected = dialogs.ask_open_file(title="選擇識別碼清單（每行一個 CAS No. 或 RML ID）")
    if selected is None:
        parser.error("已取消選擇檔案")
    return selected


def _collect_identifiers(
    parser: argparse.ArgumentParser,
    args,
    *,
    prompt_if_empty: bool = False,
) -> list[str]:
    identifiers = list(args.identifiers)
    source = args.file

    if source is ASK or (source is None and not identifiers and prompt_if_empty):
        source = _ask_identifier_file(parser, args)

    if source:
        try:
            identifiers.extend(_read_identifier_file(source))
        except OSError as error:
            parser.error(f"cannot read --file {source!r}: {error}")
    return identifiers


def _resolve_excel_output(
    parser: argparse.ArgumentParser,
    args,
    value,
    *,
    fallback: str = "output.xlsx",
) -> str | None:
    """ASK 代表要開「另存新檔」；對話框不可用時退回預設檔名。"""

    if value is not ASK:
        return value
    if not _dialogs_enabled(args):
        return fallback

    selected = dialogs.ask_save_file(
        title="選擇 Excel 輸出位置",
        initial_name=fallback,
    )
    if selected is None:
        parser.error("已取消選擇輸出檔案")
    return selected


def _add_identifier_arguments(subparser: argparse.ArgumentParser) -> None:
    subparser.add_argument(
        "identifiers",
        nargs="*",
        metavar="ID",
        help="CAS No. 或 ECHA RML ID，可混用",
    )
    subparser.add_argument(
        "--file",
        nargs="?",
        const=ASK,
        metavar="PATH",
        help=(
            "每行一個識別碼的 UTF-8 文字檔；'-' 表示讀取 stdin；"
            "不帶路徑則開啟檔案選擇器"
        ),
    )
    subparser.add_argument(
        "--category-source",
        action="append",
        dest="category_sources",
        metavar="SOURCE",
        help="ECHA 分類來源，可重複指定（預設：industry）",
    )


def _print_json(payload) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def _format_reports(results) -> str:
    lines: list[str] = []
    for result in results:
        identifier = result["identifier"]
        if result["status"] == "invalid":
            lines.append(f"{identifier}: 識別碼格式無法辨識")
            continue
        if result["status"] == "not_found":
            lines.append(f"{identifier}: 本地資料庫查無此物質")
            continue

        for substance in result["substances"]:
            header = f"{identifier}  {substance['rml_id']}  {substance['name']}"
            lines.append(header)
            if not substance["reports"]:
                lines.append("    （尚未同步分類資料，請先執行 classification sync）")
                continue
            for index, report in enumerate(substance["reports"], start=1):
                label = f"{report['category_source']}/{report['data_source'] or '-'}"
                updated = report["last_update_date"] or "-"
                lines.append(
                    f"  [{index}] {label}  更新 {updated}  "
                    f"({report['classification_id']})"
                )
                lines.append(
                    "      H-Code : "
                    + (", ".join(report["hazard_statement_codes"]) or "-")
                )
                lines.append(
                    "      圖示   : "
                    + (", ".join(report["pictogram_codes"]) or "-")
                )
                lines.append(
                    "      警語   : "
                    + (", ".join(report["signal_word_codes"]) or "-")
                )
    return "\n".join(lines)


def _run_substance_update(parser, args) -> int:
    count = asyncio.run(
        pipeline.update_substances(max_concurrency=args.max_concurrency)
    )
    _print_json({"substances": count})
    return 0


def _run_substance_clear(parser, args) -> int:
    if not args.yes:
        parser.error("substance clear 會刪除所有物質與分類資料，請加上 --yes 確認")
    _print_json(pipeline.clear_substances())
    return 0


def _run_classification_sync(parser, args) -> int:
    identifiers = _collect_identifiers(parser, args, prompt_if_empty=True)
    if not identifiers:
        parser.error("請直接給定識別碼或使用 --file")

    category_sources = tuple(
        args.category_sources or pipeline.DEFAULT_CATEGORY_SOURCES
    )
    summary = asyncio.run(
        pipeline.sync_classifications(
            identifiers,
            category_sources=category_sources,
            refresh_substances_if_missing=not args.no_refresh_substances,
            max_reports=args.max_reports,
            max_concurrency=args.max_concurrency,
            progress=progress.TqdmReporter(),
        )
    )
    output_excel = _resolve_excel_output(parser, args, args.output_excel)
    if output_excel:
        results = pipeline.lookup(identifiers, category_sources=category_sources)
        rows = pipeline.build_excel_rows(results, all_reports=args.all_reports)
        summary["output_excel"] = str(pipeline.write_excel(rows, output_excel))
    _print_json(summary)

    return int(
        bool(summary["invalid"] or summary["not_found"] or summary["errors"])
    )


def _run_classification_clear(parser, args) -> int:
    identifiers = _collect_identifiers(
        parser,
        args,
        prompt_if_empty=not args.all,
    )
    if not identifiers and not args.all:
        parser.error("請給定識別碼、使用 --file，或加上 --all 清除全部分類")

    summary = pipeline.clear_classifications(
        None if args.all and not identifiers else identifiers,
        category_sources=args.category_sources,
    )
    _print_json(summary)
    return int(bool(summary["invalid"] or summary["not_found"]))


def _run_show(parser, args) -> int:
    identifiers = _collect_identifiers(parser, args, prompt_if_empty=True)
    if not identifiers:
        parser.error("請直接給定識別碼或使用 --file")

    results = pipeline.lookup(
        identifiers,
        category_sources=tuple(
            args.category_sources or pipeline.DEFAULT_CATEGORY_SOURCES
        ),
    )
    if args.json:
        _print_json(results)
    else:
        print(_format_reports(results))

    return int(any(result["status"] != "ok" for result in results))


def _run_export(parser, args) -> int:
    identifiers = _collect_identifiers(parser, args, prompt_if_empty=True)
    if not identifiers:
        parser.error("請直接給定識別碼或使用 --file")

    output = _resolve_excel_output(parser, args, args.output)
    results = pipeline.lookup(
        identifiers,
        category_sources=tuple(
            args.category_sources or pipeline.DEFAULT_CATEGORY_SOURCES
        ),
    )
    rows = pipeline.build_excel_rows(results, all_reports=args.all_reports)
    _print_json({"output_excel": str(pipeline.write_excel(rows, output))})
    return int(any(result["status"] != "ok" for result in results))


def _run_gui(parser, args) -> int:
    # 延後匯入：Textual 載入約要 0.3 秒，純 CLI 用法不該付這個成本。
    import gui

    return gui.run()


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=Path(sys.executable).name if getattr(sys, "frozen", False) else "echa.py",
        description="查詢與同步 ECHA C&L inventory 的分類、危害聲明與 GHS 圖示。",
    )
    parser.add_argument(
        "--no-dialog",
        action="store_true",
        help="不要開啟 Windows 檔案選擇器，缺少參數時直接報錯",
    )
    commands = parser.add_subparsers(dest="command", required=True)

    substance = commands.add_parser(
        "substance",
        aliases=["sub"],
        help="物質清單維護",
    )
    substance_commands = substance.add_subparsers(
        dest="substance_command",
        required=True,
    )

    substance_update = substance_commands.add_parser(
        "update",
        help="從 ECHA 下載並更新本地物質清單",
    )
    substance_update.add_argument(
        "--max-concurrency",
        type=int,
        default=3,
        metavar="N",
        help="同時發出的 ECHA 請求數，1-3（預設：3）",
    )
    substance_update.set_defaults(handler=_run_substance_update)

    substance_clear = substance_commands.add_parser(
        "clear",
        help="清空物質清單（連帶刪除分類資料）",
    )
    substance_clear.add_argument(
        "--yes",
        action="store_true",
        help="確認執行刪除",
    )
    substance_clear.set_defaults(handler=_run_substance_clear)

    classification = commands.add_parser(
        "classification",
        aliases=["cls"],
        help="分類報告維護",
    )
    classification_commands = classification.add_subparsers(
        dest="classification_command",
        required=True,
    )

    classification_sync = classification_commands.add_parser(
        "sync",
        help="向 ECHA 抓取分類、危害聲明與 GHS 圖示",
    )
    _add_identifier_arguments(classification_sync)
    classification_sync.add_argument(
        "--no-refresh-substances",
        action="store_true",
        help="識別碼在本地查無資料時，不重新下載 ECHA 物質清單",
    )
    classification_sync.add_argument(
        "--max-reports",
        type=int,
        default=None,
        metavar="N",
        help="每個來源只抓 displayOrder 最前面的 N 份報告（預設：全部）",
    )
    classification_sync.add_argument(
        "--output-excel",
        nargs="?",
        const=ASK,
        metavar="PATH",
        help="同步完成後一併輸出 .xlsx；不帶路徑則開啟另存新檔對話框",
    )
    classification_sync.add_argument(
        "--all-reports",
        action="store_true",
        help="Excel 輸出每份分類報告（預設只取每個來源的第一份）",
    )
    classification_sync.add_argument(
        "--max-concurrency",
        type=int,
        default=3,
        metavar="N",
        help="同時發出的 ECHA 請求數，1-3（預設：3）",
    )
    classification_sync.set_defaults(handler=_run_classification_sync)

    classification_clear = classification_commands.add_parser(
        "clear",
        help="刪除本地分類報告",
    )
    _add_identifier_arguments(classification_clear)
    classification_clear.add_argument(
        "--all",
        action="store_true",
        help="清除所有分類報告",
    )
    classification_clear.set_defaults(handler=_run_classification_clear)

    show = commands.add_parser(
        "show",
        help="列出物質每份分類報告的 H-Code 與圖示代號",
    )
    _add_identifier_arguments(show)
    show.add_argument("--json", action="store_true", help="以 JSON 輸出")
    show.set_defaults(handler=_run_show)

    export = commands.add_parser("export", help="將本地查詢結果輸出成 .xlsx")
    _add_identifier_arguments(export)
    export.add_argument(
        "--output",
        "-o",
        nargs="?",
        const=ASK,
        default=ASK,
        metavar="PATH",
        help="輸出檔案路徑；未指定時開啟另存新檔對話框（預設：output.xlsx）",
    )
    export.add_argument(
        "--all-reports",
        action="store_true",
        help="輸出每份分類報告（預設只取每個來源的第一份）",
    )
    export.set_defaults(handler=_run_export)

    gui_command = commands.add_parser(
        "gui",
        help="開啟全螢幕操作介面（搜尋框、檔案匯入、輸出位置、進度）",
    )
    gui_command.set_defaults(handler=_run_gui)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if getattr(args, "max_concurrency", 3) not in (1, 2, 3):
        parser.error("--max-concurrency must be between 1 and 3")
    if getattr(args, "max_reports", None) is not None and args.max_reports < 1:
        parser.error("--max-reports must be 1 or greater")

    return args.handler(parser, args)


if __name__ == "__main__":
    raise SystemExit(main())
