"""ECHA C&L Inventory 的 Textual 介面（`python gui.py`，打包成 ECHA-GUI.exe）。

分成兩個分頁：

* 分類查詢 —— 主流程。貼上或匯入一批識別碼，按「抓取分類」一次取得結果
  （本機有就直接用，缺的才向 ECHA 要），確認後匯出 Excel。
* 物質清單 —— 瀏覽與維護。分頁瀏覽並搜尋本機資料庫裡的物質，單獨抓取某一筆
  的分類，以及物質清單本身的更新與清空。

兩個分頁各有一條進度條，TextualReporter 用 scope 區分要更新哪一條。

pipeline 本身是 async，因此工作直接跑在 Textual 的事件迴圈裡；
阻塞的呼叫（Win32 檔案對話框、大量 DB 寫入）改丟到工作執行緒避免凍結畫面。
"""

from __future__ import annotations

import asyncio
import math
import sys
from pathlib import Path
from typing import Any

from textual import on, work
from textual.app import App, ComposeResult
from textual.containers import Grid, Horizontal, Vertical
from textual.screen import ModalScreen
from textual.widgets import (
    Button,
    Checkbox,
    DataTable,
    Footer,
    Header,
    Input,
    Label,
    ProgressBar,
    RichLog,
    Static,
    TabbedContent,
    TabPane,
)

import dialogs
import pipeline

RESULT_COLUMNS = ("識別碼", "RML ID", "名稱", "資料來源", "更新", "H-Code", "圖示", "警語")
SUBSTANCE_COLUMNS = ("RML ID", "CAS No.", "EC No.", "名稱", "分類")
CLASSIFICATION_COLUMNS = ("來源", "資料來源", "更新", "H-Code", "圖示", "警語")

#: 這個 GUI 固定用 industry 來源；要換或要多來源請用 CLI 的 --category-source。
CATEGORY_SOURCES = ("industry",)

#: 每個來源只抓 displayOrder 最前面的一份分類報告 —— 匯出本來就只用第一份，
#: 多抓的每一份都要多兩個請求（危害聲明 + GHS 圖示）卻永遠用不到。
#: 這裡的「第一份」與 build_excel_rows 取的第一份是同一份（排序方式相同）。
MAX_REPORTS = 1

#: 物質清單每頁筆數。整份 25000 筆塞進 DataTable 要兩秒多，分頁後每次都在數十毫秒。
PAGE_SIZE = 100


class _NullStream:
    """吃掉 api.py 內部 tqdm 的輸出，避免它蓋掉 Textual 的畫面。"""

    def write(self, _text: str) -> int:
        return 0

    def flush(self) -> None:
        pass

    def isatty(self) -> bool:
        return False


class TextualReporter:
    """把 pipeline 的進度回報畫到指定分頁的那一條進度條上。

    scope 是 widget id 的前綴（query / browse）。畫面只顯示 substances 那一層
    （「化學物質 3/12」），細節層的個別請求不進畫面，需要時看訊息區。
    """

    _LEVEL = "substances"

    def __init__(self, app: "ECHAApp", scope: str) -> None:
        self._app = app
        self._scope = scope

    def _widgets(self):
        try:
            return (
                self._app.query_one(f"#{self._scope}-bar", ProgressBar),
                self._app.query_one(f"#{self._scope}-label", Label),
            )
        except Exception:
            return None, None

    def message(self, text: str) -> None:
        self._app.log_line(text)

    def open(self, key: str, *, description: str, total: int) -> None:
        if key != self._LEVEL:
            return
        bar, label = self._widgets()
        if bar is not None:
            bar.update(total=max(total, 1), progress=0)
        if label is not None:
            label.update(description)

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        if key != self._LEVEL:
            return
        bar, label = self._widgets()
        if label is not None and description is not None:
            label.update(description)
        if bar is not None and advance:
            bar.advance(advance)

    def close(self, key: str) -> None:
        if key != self._LEVEL:
            return
        bar, _ = self._widgets()
        if bar is not None:
            bar.update(progress=bar.total or 1)


class ConfirmScreen(ModalScreen[bool]):
    """破壞性動作的二次確認，等同 CLI 的 --yes。"""

    CSS = """
    ConfirmScreen { align: center middle; }
    #confirm-box {
        grid-size: 2;
        grid-gutter: 1 2;
        grid-rows: 1fr 3;
        padding: 1 2;
        width: 60;
        height: 11;
        border: thick $error;
        background: $surface;
    }
    #confirm-text { column-span: 2; content-align: center middle; }
    """
    BINDINGS = [("escape", "dismiss_false", "取消")]

    def __init__(self, message: str) -> None:
        super().__init__()
        self._message = message

    def compose(self) -> ComposeResult:
        with Grid(id="confirm-box"):
            yield Label(self._message, id="confirm-text")
            yield Button("取消", id="confirm-no")
            yield Button("確定刪除", id="confirm-yes", variant="error")

    @on(Button.Pressed, "#confirm-yes")
    def _yes(self) -> None:
        self.dismiss(True)

    @on(Button.Pressed, "#confirm-no")
    def _no(self) -> None:
        self.dismiss(False)

    def action_dismiss_false(self) -> None:
        self.dismiss(False)


class ECHAApp(App):
    """分類查詢分頁跑主流程，物質清單分頁做瀏覽與維護。"""

    TITLE = "ECHA C&L Inventory"
    CSS = """
    .row { height: 3; }
    .row Label { width: 10; content-align: left middle; height: 3; }
    .row Input { width: 1fr; }
    .row Button { width: 16; margin-left: 1; }
    /* 沒有按鈕的列補上等寬佔位，讓欄位右緣與上下對齊 */
    .row .spacer { width: 17; height: 3; }
    .actions { height: 3; align-horizontal: center; }
    .actions Button { margin: 0 1; }
    .options { height: 1; align-horizontal: center; }
    .options Checkbox { height: 1; border: none; padding: 0; background: transparent; }

    /* 標題列：標題靠左，進度條靠最右 */
    .section-header { height: 1; padding: 0 1; }
    .section-header .title { width: auto; height: 1; }
    .section-header .grow { width: 1fr; height: 1; }
    .section-header Label.prog-label {
        width: 20; height: 1; color: $text-muted; text-align: right;
    }
    .section-header ProgressBar { width: 16; height: 1; margin-left: 1; }

    /* 分頁區吃剩餘空間，表格用 fr 收縮；否則版面總高超過視窗時
       整個 Screen 會往上捲，分頁標籤與表單會被推到畫面外。 */
    #tabs { height: 1fr; }
    TabPane { padding: 0 1; overflow: hidden; }

    #form { height: auto; }
    #results { height: 1fr; min-height: 3; }

    #substance-form { height: auto; }
    #pager { height: 3; align-horizontal: center; }
    #pager Button { width: 14; margin: 0 1; }
    #page-label { width: 40; content-align: center middle; height: 3; }
    #substance-table { height: 2fr; min-height: 3; }
    #substance-classifications { height: 1fr; min-height: 2; }

    #log { height: 4; margin: 0 2 1 2; border: round $panel; }
    """
    BINDINGS = [
        ("ctrl+q", "quit", "離開"),
        ("f5", "fetch", "抓取分類"),
        ("f7", "export", "匯出"),
    ]

    def __init__(self) -> None:
        super().__init__()
        self._selected_rml_id: str | None = None
        self._page = 0
        self._page_count = 1

    def compose(self) -> ComposeResult:
        yield Header()
        with TabbedContent(id="tabs"):
            with TabPane("分類查詢", id="tab-query"):
                with Vertical(id="form"):
                    with Horizontal(classes="row"):
                        yield Label("識別碼")
                        yield Input(
                            placeholder="71-43-2 100.000.685（空白或逗號分隔）",
                            id="identifiers",
                        )
                        yield Button("匯入檔案…", id="import-file")
                    with Horizontal(classes="row"):
                        yield Label("輸出")
                        yield Input(
                            value=str(Path.cwd() / "output.xlsx"),
                            placeholder="output.xlsx",
                            id="output",
                        )
                        yield Button("瀏覽…", id="browse-output")
                    with Horizontal(classes="actions"):
                        yield Button("抓取分類 (F5)", id="fetch", variant="primary")
                        yield Button("匯出 Excel (F7)", id="export", variant="success")
                    with Horizontal(classes="options"):
                        yield Checkbox(
                            "全部重抓（不勾選時只向 ECHA 補本機缺少的）",
                            id="refetch",
                        )
                with Horizontal(classes="section-header"):
                    yield Label("結果", classes="title")
                    yield Static(classes="grow")
                    yield Label("", id="query-label", classes="prog-label")
                    yield ProgressBar(id="query-bar", show_eta=False, total=1)
                yield DataTable(id="results", zebra_stripes=True, cursor_type="row")

            with TabPane("物質清單", id="tab-substances"):
                with Vertical(id="substance-form"):
                    with Horizontal(classes="row"):
                        yield Label("搜尋")
                        yield Input(
                            placeholder="名稱、CAS No.、EC No. 或 RML ID 的片段",
                            id="substance-search",
                        )
                        yield Static(classes="spacer")
                    with Horizontal(classes="actions"):
                        yield Button("更新物質清單", id="substance-update")
                        yield Button(
                            "清空物質清單", id="substance-clear", variant="error"
                        )
                    with Horizontal(id="pager"):
                        yield Button("‹ 上一頁", id="page-prev")
                        yield Label("", id="page-label")
                        yield Button("下一頁 ›", id="page-next")
                yield DataTable(
                    id="substance-table", zebra_stripes=True, cursor_type="row"
                )
                with Horizontal(classes="actions"):
                    yield Button(
                        "抓取此物質的分類", id="fetch-one", variant="primary"
                    )
                with Horizontal(classes="section-header"):
                    yield Label("分類清單", classes="title")
                    yield Static(classes="grow")
                    yield Label("", id="browse-label", classes="prog-label")
                    yield ProgressBar(id="browse-bar", show_eta=False, total=1)
                yield DataTable(
                    id="substance-classifications",
                    zebra_stripes=True,
                    cursor_type="row",
                )

        yield RichLog(id="log", markup=True, wrap=True)
        yield Footer()

    def on_mount(self) -> None:
        self.query_one("#results", DataTable).add_columns(*RESULT_COLUMNS)
        self.query_one("#substance-table", DataTable).add_columns(*SUBSTANCE_COLUMNS)
        self.query_one("#substance-classifications", DataTable).add_columns(
            *CLASSIFICATION_COLUMNS
        )
        self.query_one("#fetch-one", Button).disabled = True
        self.log_line(
            "[dim]輸入或匯入識別碼後按「抓取分類」，本機已有的直接用，"
            "缺的會向 ECHA 取得。[/dim]"
        )
        self._reload_substances()

    # ------------------------------------------------------------------ 工具

    def log_line(self, text: str) -> None:
        self.query_one("#log", RichLog).write(text)

    def _identifiers(self) -> list[str]:
        raw = self.query_one("#identifiers", Input).value
        return [part for part in raw.replace(",", " ").split() if part]

    def _require_identifiers(self) -> list[str] | None:
        identifiers = self._identifiers()
        if not identifiers:
            self.notify("請先輸入識別碼或匯入檔案", severity="warning")
            return None
        return identifiers

    def _set_busy(self, busy: bool) -> None:
        for button_id in (
            "fetch",
            "export",
            "import-file",
            "browse-output",
            "substance-update",
            "substance-clear",
        ):
            self.query_one(f"#{button_id}", Button).disabled = busy
        self.query_one("#fetch-one", Button).disabled = (
            busy or self._selected_rml_id is None
        )
        # 抓取中鎖住清單與搜尋：換一列會觸發 RowHighlighted 去載入別的物質，
        # 讓畫面上的分類與進度條跟正在抓的物質對不上。
        self.query_one("#substance-search", Input).disabled = busy
        self.query_one("#substance-table", DataTable).disabled = busy
        if busy:
            self.query_one("#page-prev", Button).disabled = True
            self.query_one("#page-next", Button).disabled = True
        else:
            self._update_pager_buttons()

    async def _lookup(self, identifiers: list[str]) -> list[dict[str, Any]]:
        return await asyncio.to_thread(
            pipeline.lookup, identifiers, category_sources=CATEGORY_SOURCES
        )

    def _clear_results(self) -> None:
        self.query_one("#results", DataTable).clear()

    def _add_reports(
        self,
        identifier: str,
        rml_id: str,
        name: str,
        reports: list[dict[str, Any]],
    ) -> int:
        """把一個物質的分類報告加進結果表，回傳新增列數。"""

        if not reports:
            self.log_line(
                f"[yellow]{identifier}[/yellow]：ECHA 上沒有 industry 分類資料"
            )
            return 0

        table = self.query_one("#results", DataTable)
        for report in reports:
            table.add_row(
                identifier,
                rml_id,
                name,
                report["data_source"] or "-",
                report["last_update_date"] or "-",
                ", ".join(report["hazard_statement_codes"]) or "-",
                ", ".join(report["pictogram_codes"]) or "-",
                ", ".join(report["signal_word_codes"]) or "-",
            )
        return len(reports)

    def _add_result(self, result) -> int:
        """把一筆 lookup 結果加進結果表，回傳新增列數。"""

        identifier = result["identifier"]
        if result["status"] != "ok":
            reason = (
                "識別碼格式無法辨識"
                if result["status"] == "invalid"
                else "ECHA 物質清單中查無此識別碼"
            )
            self.log_line(f"[yellow]{identifier}[/yellow]：{reason}")
            return 0
        return sum(
            self._add_reports(
                identifier,
                substance["rml_id"],
                substance["name"],
                substance["reports"],
            )
            for substance in result["substances"]
        )

    def _fill_results(self, results) -> None:
        self._clear_results()
        rows = sum(self._add_result(result) for result in results)
        self.log_line(f"[green]完成[/green]：{rows} 筆分類報告")

    # ------------------------------------------------------------ 檔案對話框

    @work(group="dialog", exclusive=True)
    async def _pick_input_file(self) -> None:
        selected = await asyncio.to_thread(
            dialogs.ask_open_file,
            title="選擇識別碼清單（每行一個 CAS No. 或 RML ID）",
            force=True,
        )
        self.refresh(layout=True)
        if selected is None:
            return
        try:
            content = Path(selected).read_text(encoding="utf-8-sig")
        except OSError as error:
            self.notify(f"讀取失敗：{error}", severity="error")
            return
        identifiers = [
            line.strip()
            for line in content.splitlines()
            if line.strip() and not line.lstrip().startswith("#")
        ]
        self.query_one("#identifiers", Input).value = " ".join(identifiers)
        self.log_line(f"已載入 {len(identifiers)} 筆識別碼（{selected}）")

    @work(group="dialog", exclusive=True)
    async def _pick_output_file(self) -> None:
        current = Path(self.query_one("#output", Input).value or "output.xlsx")
        selected = await asyncio.to_thread(
            dialogs.ask_save_file,
            title="選擇 Excel 輸出位置",
            initial_name=current.name,
            force=True,
        )
        self.refresh(layout=True)
        if selected is not None:
            self.query_one("#output", Input).value = selected

    # ------------------------------------------------------------ 抓取分類

    async def _fetch_from_echa(
        self,
        identifiers: list[str],
        *,
        scope: str,
        on_substance=None,
    ) -> bool:
        """向 ECHA 取得分類報告；回傳是否順利跑完。

        on_substance 會在每個物質抓完的當下被呼叫，用來邊抓邊上畫面。
        呼叫端負責 _set_busy，這裡只做抓取與訊息。
        """

        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            summary = await pipeline.sync_classifications(
                identifiers,
                category_sources=CATEGORY_SOURCES,
                max_reports=MAX_REPORTS,
                progress=TextualReporter(self, scope),
                on_substance=on_substance,
            )
        except Exception as error:
            self.log_line(f"[red]抓取失敗[/red]：{error}")
            self.notify(str(error), severity="error")
            return False
        finally:
            sys.stdout, sys.stderr = stdout, stderr

        for label, key in (("無法辨識", "invalid"), ("查無此物質", "not_found")):
            if summary[key]:
                self.log_line(f"[yellow]{label}[/yellow]：{', '.join(summary[key])}")
        for error_record in summary["errors"]:
            self.log_line(f"[red]{error_record.get('stage')}[/red]：{error_record}")
        self.log_line(
            f"已從 ECHA 取得 {len(summary['processed'])} 個物質的分類"
            f"（{len(summary['errors'])} 個錯誤）"
        )
        return True

    @staticmethod
    def _missing_identifiers(results) -> list[str]:
        """挑出本機還沒有分類資料的識別碼；格式錯誤的不用白跑一趟。"""

        missing = []
        for result in results:
            if result["status"] == "invalid":
                continue
            if result["status"] == "not_found" or not any(
                substance["reports"] for substance in result["substances"]
            ):
                missing.append(result["identifier"])
        return missing

    @work(group="job", exclusive=True)
    async def _run_fetch(self) -> None:
        identifiers = self._require_identifiers()
        if identifiers is None:
            return
        refetch = self.query_one("#refetch", Checkbox).value

        self._clear_results()
        self._set_busy(True)
        try:
            results = await self._lookup(identifiers)
            targets = identifiers if refetch else self._missing_identifiers(results)
            pending = set(targets)

            # 本機已經有資料的先上畫面，剩下的邊抓邊補。
            rows = sum(
                self._add_result(result)
                for result in results
                if result["identifier"] not in pending
            )

            if targets:
                self.log_line(f"向 ECHA 取得 {len(targets)} 筆識別碼的分類…")

                def on_substance(summary: dict[str, Any]) -> None:
                    nonlocal rows
                    rows += self._add_reports(
                        summary["identifier"],
                        summary["rml_id"],
                        summary["name"],
                        pipeline.substance_reports(
                            summary["rml_id"], category_sources=CATEGORY_SOURCES
                        ),
                    )

                await self._fetch_from_echa(
                    targets, scope="query", on_substance=on_substance
                )
            else:
                self.log_line(
                    "[dim]全部都有本機資料，直接顯示"
                    "（要重抓請勾選「重新向 ECHA 抓取」）[/dim]"
                )

            self.log_line(f"[green]完成[/green]：{rows} 筆分類報告")
        except Exception as error:
            self.log_line(f"[red]抓取分類失敗[/red]：{error}")
            self.notify(str(error), severity="error")
        finally:
            self._set_busy(False)

    @work(group="job", exclusive=True)
    async def _run_export(self) -> None:
        identifiers = self._require_identifiers()
        if identifiers is None:
            return
        output = self.query_one("#output", Input).value.strip() or "output.xlsx"
        self._set_busy(True)
        try:
            results = await self._lookup(identifiers)
            rows = pipeline.build_excel_rows(results)
            path = await asyncio.to_thread(pipeline.write_excel, rows, output)
            self._fill_results(results)
            self.log_line(f"[green]已匯出[/green]：{path}")
            self.notify(f"已匯出 {path}")
        except Exception as error:
            self.log_line(f"[red]匯出失敗[/red]：{error}")
            self.notify(str(error), severity="error")
        finally:
            self._set_busy(False)

    # ---------------------------------------------------------- 物質清單分頁

    def _search_term(self) -> str:
        return self.query_one("#substance-search", Input).value

    def _update_pager_buttons(self) -> None:
        self.query_one("#page-prev", Button).disabled = self._page <= 0
        self.query_one("#page-next", Button).disabled = (
            self._page >= self._page_count - 1
        )

    @work(group="substance-page", exclusive=True)
    async def _reload_substances(self) -> None:
        """載入目前這一頁；exclusive 讓連續輸入只有最後一次生效。"""

        query = self._search_term()
        try:
            total = await asyncio.to_thread(pipeline.count_substances, query)
            self._page_count = max(1, math.ceil(total / PAGE_SIZE))
            self._page = min(max(self._page, 0), self._page_count - 1)
            rows = await asyncio.to_thread(
                pipeline.search_substances,
                query,
                limit=PAGE_SIZE,
                offset=self._page * PAGE_SIZE,
            )
        except Exception as error:
            self.log_line(f"[red]讀取物質清單失敗[/red]：{error}")
            return

        table = self.query_one("#substance-table", DataTable)
        table.clear()
        for row in rows:
            table.add_row(
                row["rml_id"],
                row["cas_number"] or "-",
                row["ec_number"] or "-",
                row["name"],
                str(row["classification_count"]),
                key=row["rml_id"],
            )

        scope = f"符合「{query.strip()}」" if query.strip() else "全部"
        self.query_one("#page-label", Label).update(
            f"第 {self._page + 1} / {self._page_count} 頁　{scope} {total} 筆"
        )
        self._update_pager_buttons()

        self._selected_rml_id = None
        self.query_one("#fetch-one", Button).disabled = True
        self.query_one("#substance-classifications", DataTable).clear()

    @work(group="substance-detail", exclusive=True)
    async def _load_classifications(self, rml_id: str) -> None:
        """列出該物質的分類報告（純讀本機資料庫，不連網）。"""

        try:
            results = await self._lookup([rml_id])
        except Exception as error:
            self.log_line(f"[red]讀取分類失敗[/red]：{error}")
            return

        table = self.query_one("#substance-classifications", DataTable)
        table.clear()
        for result in results:
            for substance in result["substances"]:
                for report in substance["reports"]:
                    table.add_row(
                        report["category_source"],
                        report["data_source"] or "-",
                        report["last_update_date"] or "-",
                        ", ".join(report["hazard_statement_codes"]) or "-",
                        ", ".join(report["pictogram_codes"]) or "-",
                        ", ".join(report["signal_word_codes"]) or "-",
                    )

    @work(group="job", exclusive=True)
    async def _run_fetch_one(self) -> None:
        rml_id = self._selected_rml_id
        if rml_id is None:
            self.notify("請先在清單中選一個物質", severity="warning")
            return
        self._set_busy(True)
        try:
            await self._fetch_from_echa([rml_id], scope="browse")
        finally:
            self._selected_rml_id = rml_id
            self._set_busy(False)
        self._load_classifications(rml_id)

    @work(group="job", exclusive=True)
    async def _run_substance_update(self) -> None:
        self._set_busy(True)
        self.log_line("開始更新 ECHA 物質清單，檔案很大請稍候…")
        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            # update_substances 內部有大量同步的 Excel 解析與 DB 寫入，
            # 丟到工作執行緒跑自己的事件迴圈，避免畫面整個凍住。
            count = await asyncio.to_thread(
                lambda: asyncio.run(pipeline.update_substances())
            )
        except Exception as error:
            self.log_line(f"[red]更新失敗[/red]：{error}")
            self.notify(str(error), severity="error")
            return
        finally:
            sys.stdout, sys.stderr = stdout, stderr
            self._set_busy(False)
        self.log_line(f"[green]物質清單已更新[/green]：{count} 筆")
        self.notify(f"物質清單已更新：{count} 筆")
        self._reload_substances()

    @work(group="job", exclusive=True)
    async def _run_substance_clear(self) -> None:
        confirmed = await self.push_screen_wait(
            ConfirmScreen("清空物質清單會連帶刪除所有分類資料，確定嗎？")
        )
        if not confirmed:
            self.log_line("[dim]已取消清空物質清單[/dim]")
            return

        self._set_busy(True)
        try:
            summary = await asyncio.to_thread(pipeline.clear_substances)
        except Exception as error:
            self.log_line(f"[red]清空失敗[/red]：{error}")
            self.notify(str(error), severity="error")
            return
        finally:
            self._set_busy(False)
        self.query_one("#results", DataTable).clear()
        self.log_line(f"[green]已清空[/green]：{summary}")
        self.notify("物質清單與分類資料已清空", severity="warning")
        self._page = 0
        self._reload_substances()

    # ------------------------------------------------------------ 事件繫結

    @on(Button.Pressed, "#import-file")
    def _on_import_file(self) -> None:
        self._pick_input_file()

    @on(Button.Pressed, "#browse-output")
    def _on_browse_output(self) -> None:
        self._pick_output_file()

    @on(Button.Pressed, "#fetch")
    def _on_fetch(self) -> None:
        self._run_fetch()

    @on(Button.Pressed, "#export")
    def _on_export(self) -> None:
        self._run_export()

    @on(Button.Pressed, "#fetch-one")
    def _on_fetch_one(self) -> None:
        self._run_fetch_one()

    @on(Button.Pressed, "#substance-update")
    def _on_substance_update(self) -> None:
        self._run_substance_update()

    @on(Button.Pressed, "#substance-clear")
    def _on_substance_clear(self) -> None:
        self._run_substance_clear()

    @on(Button.Pressed, "#page-prev")
    def _on_page_prev(self) -> None:
        if self._page > 0:
            self._page -= 1
            self._reload_substances()

    @on(Button.Pressed, "#page-next")
    def _on_page_next(self) -> None:
        if self._page < self._page_count - 1:
            self._page += 1
            self._reload_substances()

    @on(Input.Submitted, "#identifiers")
    def _on_submit(self) -> None:
        self._run_fetch()

    @on(Input.Changed, "#substance-search")
    def _on_search_changed(self) -> None:
        # 換了搜尋條件就回到第一頁，否則會停在不存在的頁碼上。
        self._page = 0
        self._reload_substances()

    @on(DataTable.RowHighlighted, "#substance-table")
    def _on_substance_highlighted(self, event: DataTable.RowHighlighted) -> None:
        rml_id = event.row_key.value
        if rml_id is None:
            return
        self._selected_rml_id = rml_id
        self.query_one("#fetch-one", Button).disabled = False
        self._load_classifications(rml_id)

    def action_fetch(self) -> None:
        self._run_fetch()

    def action_export(self) -> None:
        self._run_export()


def run() -> int:
    pipeline.create_tables()
    ECHAApp().run()
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
