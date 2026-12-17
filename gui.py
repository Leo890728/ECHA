"""ECHA C&L Inventory 的全螢幕介面（`python gui.py`，打包成 ECHA-GUI.exe）。

版面仿 ECHA CHEM 的物質頁：

* 左欄 —— 兩個分頁：「物質清單」（搜尋本機資料庫或 ECHA、分頁）與「暫存清單」
  （匯入一批識別碼，本機沒有的向 ECHA 補抓；可匯出 Excel）。選一列即在右側顯示該物質。
* 中欄 —— Identity：物質的主要識別資訊與分類報告清單。
* 右欄 —— 危害卡片：警示語、結構圖、GHS 圖示、危害聲明（目前選的那份報告）。

更新／清空物質清單在左上角選單（Ctrl+P）；設定在 F2，記錄在 F8。
"""

from __future__ import annotations

import asyncio
import io
import math
import subprocess
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Any

import resvg_py
from PIL import Image as PILImage
from PIL import ImageDraw
from rich.text import Text
from sqlmodel import Session, select
from textual import on, work
from textual.app import App, ComposeResult, SystemCommand
from textual.coordinate import Coordinate
from textual.containers import Grid, Horizontal, Vertical, VerticalScroll
from textual.screen import ModalScreen
from textual.widgets import (
    Button,
    DataTable,
    Footer,
    Header,
    Input,
    Label,
    ProgressBar,
    RadioButton,
    RadioSet,
    RichLog,
    Static,
    Switch,
    TabbedContent,
    TabPane,
    TextArea,
)

# textual-image 在 import 時偵測終端機支援的圖形協定（Sixel / TGP / 半格字元），
# 所以要在 App 啟動前載入。
from textual_image.widget import Image as TerminalImage

import api
import dialogs
import log_file
import pipeline
import settings as app_settings
from error_text import describe_error, describe_error_record
from hazard_zh import hazard_statement_zh
from models.classification_ghs_pictogram import ClassificationGHSPictogramLink
from models.classification_hazard_statement import ClassificationHazardStatementLink
from models.ghs_pictogram import GHSPictogram
from models.hazard_statements import HazardStatement
from models.substance_identities import SubstanceIdentity
from models.substances import Substance

#: Excel 匯出用 industry 第一份報告（同 CLI export 的預設）。
CATEGORY_SOURCES = ("industry",)

#: 向 ECHA 抓分類時，每個來源先抓幾份報告的細節（危害聲明 + GHS 圖示）；
#: 其他報告只存摘要，選到時才補抓。
MAX_REPORTS = 1

#: 物質清單每頁筆數。整份 25000 筆塞進 DataTable 要兩秒多，分頁後每次都在數十毫秒。
PAGE_SIZE = 100

#: 終端機畫不出 SVG，圖示改用代碼加中文名稱的方框表示。
PICTOGRAM_NAMES = {
    "GHS01": "爆炸物",
    "GHS02": "易燃",
    "GHS03": "氧化性",
    "GHS04": "加壓氣體",
    "GHS05": "腐蝕性",
    "GHS06": "急毒性",
    "GHS07": "刺激／有害",
    "GHS08": "健康危害",
    "GHS09": "環境危害",
}

#: 前四個來自物質清單，其餘來自 SubstanceIdentities（選到物質時才向 ECHA 補抓）。
IDENTITY_FIELDS = (
    ("Name", "name"),
    ("EC number", "ec_number"),
    ("CAS number", "cas_number"),
    ("RML ID", "rml_id"),
    ("Description", "description"),
    ("Molecular formula", "molecular_formula"),
    ("IUPAC name", "iupac_name"),
    ("InChI identifier", "inchi"),
    ("SMILES code", "smiles"),
)

#: 新介面列出調和分類（CLP Annex VI）與業界自行分類；調和的排在前面。
#: ECHA API 的路徑用美式拼法 harmonized。Excel 匯出仍只用 industry（同舊介面）。
REPORT_SOURCES = ("harmonized", "industry")
SOURCE_LABELS = {"harmonized": "調和", "industry": "業界"}

#: 匯入時每批比對幾筆本機資料；批次之間更新進度條。
LOOKUP_BATCH = 50

#: ECHA 線上搜尋每頁筆數。
ECHA_PAGE_SIZE = 50

#: 選到沒有識別資訊的物質後，停留這麼久才向 ECHA 抓；用方向鍵快速掃過清單時不會每列都打一次 API。
IDENTITY_FETCH_DELAY = 0.6


#: 圖示轉成點陣圖的邊長（像素）；實際顯示大小由 CSS 的格數決定。
PICTOGRAM_PIXELS = 160


@lru_cache(maxsize=None)
def pictogram_image(code: str, svg: bytes) -> PILImage.Image | None:
    """把資料庫裡的 SVG 圖示轉成 PIL 圖片；同一個代碼只轉一次。"""

    try:
        png = resvg_py.svg_to_bytes(
            svg_string=svg.decode("utf-8-sig"),
            width=PICTOGRAM_PIXELS,
            height=PICTOGRAM_PIXELS,
        )
    except (UnicodeDecodeError, ValueError):
        return None
    symbol = PILImage.open(io.BytesIO(bytes(png))).convert("RGBA")

    # SVG 的菱形內部是透明的，深色終端機上會變成黑底；
    # 菱形頂點就在畫布四邊中點，先墊一塊白色菱形再疊上去，四角維持透明。
    size = symbol.width
    image = PILImage.new("RGBA", symbol.size, (0, 0, 0, 0))
    ImageDraw.Draw(image).polygon(
        [(size / 2, 0), (size - 1, size / 2), (size / 2, size - 1), (0, size / 2)],
        fill=(255, 255, 255, 255),
    )
    image = PILImage.alpha_composite(image, symbol)

    # 顯示區是 9×4 格（一格約 1:2，即 9:8）。左右補透明邊讓圖剛好填滿，
    # 菱形中心就落在第 4.5 格，和下方置中的 5 字元代碼對齊。
    canvas = PILImage.new("RGBA", (round(size * 9 / 8), size), (0, 0, 0, 0))
    canvas.paste(image, ((canvas.width - size) // 2, 0))
    return canvas


def structure_image(data: bytes | None) -> PILImage.Image | None:
    if not data:
        return None
    try:
        image = PILImage.open(io.BytesIO(data))
        image.load()
    except (OSError, ValueError):
        return None
    return image


def substance_detail(rml_id: str) -> dict[str, Any] | None:
    """物質的識別資訊與所有分類報告的摘要（含細節還沒抓的報告）。"""

    with Session(api.engine) as session:
        substance = session.get(Substance, rml_id)
        if substance is None:
            return None

        detail: dict[str, Any] = {
            "rml_id": substance.rml_id,
            "ec_number": substance.ec_number,
            "cas_number": substance.cas_number,
            "name": substance.name,
            "identity_fetched": False,
            "structure": None,
            "reports": pipeline.classification_reports(
                session,
                rml_id=rml_id,
                category_sources=REPORT_SOURCES,
                include_pending=True,
            ),
        }
        identity = session.get(SubstanceIdentity, rml_id)
        if identity is not None:
            detail.update(
                identity_fetched=True,
                description=identity.description,
                molecular_formula=identity.molecular_formula,
                iupac_name=identity.iupac_name,
                inchi=identity.inchi,
                smiles=identity.smiles,
                structure=structure_image(identity.structure_image),
            )
        return detail


def report_detail(classification_id: str) -> dict[str, Any]:
    """一份分類報告的警示語、危害聲明（含說明）與 GHS 圖示。"""

    with Session(api.engine) as session:
        statements = session.exec(
            select(ClassificationHazardStatementLink, HazardStatement)
            .join(
                HazardStatement,
                HazardStatement.code
                == ClassificationHazardStatementLink.hazard_statement_code,
            )
            .where(ClassificationHazardStatementLink.classification_id == classification_id)
            .order_by(
                ClassificationHazardStatementLink.display_order,
                ClassificationHazardStatementLink.id,
            )
        ).all()
        hazard_statements: list[tuple[str, str]] = []
        seen: set[str] = set()
        signal_words: set[str] = set()
        for link, statement in statements:
            if link.signal_word_code:
                signal_words.add(link.signal_word_code)
            if statement.code in seen:
                continue
            seen.add(statement.code)
            hazard_statements.append((statement.code, statement.description))

        pictograms = session.exec(
            select(GHSPictogram)
            .join(
                ClassificationGHSPictogramLink,
                ClassificationGHSPictogramLink.ghs_pictogram_code == GHSPictogram.code,
            )
            .where(ClassificationGHSPictogramLink.classification_id == classification_id)
            .order_by(GHSPictogram.code)
        ).all()

        # 同一份報告裡只要有一句是 Danger，整份就標 Danger。
        signal_word = (
            "Danger" if "Dgr" in signal_words
            else "Warning" if "Wng" in signal_words
            else None
        )
        return {
            "signal_word": signal_word,
            "hazard_statements": hazard_statements,
            "pictograms": [
                (
                    p.code,
                    p.description,
                    pictogram_image(p.code, p.pictogram) if p.pictogram else None,
                )
                for p in pictograms
            ],
        }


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


def parse_identifiers(text: str) -> list[str]:
    """把貼上或檔案內容拆成識別碼：空白、逗號、換行分隔，# 開頭的行是註解。"""

    identifiers: list[str] = []
    for line in text.splitlines():
        if line.lstrip().startswith("#"):
            continue
        identifiers.extend(part for part in line.replace(",", " ").split() if part)
    return identifiers


class ImportScreen(ModalScreen[list[str] | None]):
    """匯入識別碼到暫存清單：直接貼上，或從文字檔載入。"""

    CSS = """
    ImportScreen { align: center middle; }
    #import-box {
        width: 70;
        height: 24;
        padding: 1 2;
        border: thick $primary;
        background: $surface;
    }
    #import-title { text-style: bold; }
    #import-hint { color: $text-muted; margin-bottom: 1; }
    #import-text { height: 1fr; }
    #import-actions { height: 3; margin-top: 1; }
    #import-actions .grow { width: 1fr; }
    #import-actions Button { margin-left: 1; }
    """
    BINDINGS = [("escape", "cancel", "取消")]

    def __init__(self, initial_text: str = "") -> None:
        super().__init__()
        self._initial_text = initial_text

    def compose(self) -> ComposeResult:
        with Vertical(id="import-box"):
            yield Static("匯入到暫存清單", id="import-title")
            yield Static(
                "貼上 CAS No. 或 RML ID（換行、空白或逗號分隔，# 開頭為註解）；"
                "本機沒有的會向 ECHA 取得。",
                id="import-hint",
            )
            yield TextArea(self._initial_text, id="import-text")
            with Horizontal(id="import-actions"):
                yield Button("從檔案載入…", id="import-file")
                yield Static(classes="grow")
                yield Button("取消", id="import-cancel")
                yield Button("匯入", id="import-ok", variant="primary")

    def on_mount(self) -> None:
        self.query_one("#import-text", TextArea).focus()

    @on(Button.Pressed, "#import-file")
    @work(group="import-dialog", exclusive=True)
    async def _load_file(self) -> None:
        selected = await asyncio.to_thread(
            dialogs.ask_open_file,
            title="選擇識別碼清單（每行一個 CAS No. 或 RML ID）",
            force=True,
        )
        self.app.refresh(layout=True)
        if selected is None:
            return
        try:
            content = Path(selected).read_text(encoding="utf-8-sig")
        except OSError as error:
            self.notify(f"讀取失敗：{error}", severity="error")
            return
        area = self.query_one("#import-text", TextArea)
        existing = area.text.rstrip()
        area.text = f"{existing}\n{content}" if existing else content

    @on(Button.Pressed, "#import-ok")
    def _ok(self) -> None:
        identifiers = parse_identifiers(self.query_one("#import-text", TextArea).text)
        if not identifiers:
            self.notify("沒有可匯入的識別碼", severity="warning")
            return
        self.dismiss(identifiers)

    @on(Button.Pressed, "#import-cancel")
    def action_cancel(self) -> None:
        self.dismiss(None)


class SettingsScreen(ModalScreen[dict[str, Any] | None]):
    """設定視窗：目前只有危害聲明的顯示語言。"""

    CSS = """
    SettingsScreen { align: center middle; }
    #settings-box {
        width: 50;
        height: auto;
        padding: 1 2;
        border: thick $primary;
        background: $surface;
    }
    #settings-title { text-style: bold; margin-bottom: 1; }
    #settings-note { color: $text-muted; margin-top: 1; }
    #settings-actions { height: 3; margin-top: 1; align-horizontal: right; }
    #danger-title { text-style: bold; color: $error; margin-top: 1; }
    #danger-row { height: 3; }
    #danger-row Static { width: 1fr; color: $text-muted; content-align: left middle; height: 3; margin-left: 2; }
    #settings-actions Button { margin-left: 1; }
    """
    BINDINGS = [("escape", "cancel", "取消")]

    def __init__(self, values: dict[str, Any]) -> None:
        super().__init__()
        self._values = dict(values)

    def compose(self) -> ComposeResult:
        zh = self._values.get("hazard_language") == "zh"
        with Vertical(id="settings-box"):
            yield Static("設定", id="settings-title")
            yield Label("危害聲明語言")
            with RadioSet(id="hazard-language"):
                yield RadioButton("繁體中文", value=zh, id="lang-zh")
                yield RadioButton("English（ECHA 原文）", value=not zh, id="lang-en")
            yield Static(
                "中文依《危害性化學品標示及通識規則》附表一，"
                "環境危害等附表未收錄的代碼依匡騰 GHS 對照表；"
                "EUH 系列沒有中文，仍顯示英文。",
                id="settings-note",
            )
            yield Label("危險操作", id="danger-title")
            with Horizontal(id="danger-row"):
                yield Button("清空物質清單…", id="settings-clear-substances", variant="error")
                yield Static("刪除本機所有物質、分類報告與暫存清單")
            with Horizontal(id="settings-actions"):
                yield Button("取消", id="settings-cancel")
                yield Button("儲存", id="settings-save", variant="primary")

    @on(Button.Pressed, "#settings-save")
    def _save(self) -> None:
        pressed = self.query_one("#hazard-language", RadioSet).pressed_button
        self._values["hazard_language"] = (
            "en" if pressed is not None and pressed.id == "lang-en" else "zh"
        )
        self.dismiss(self._values)

    @on(Button.Pressed, "#settings-cancel")
    def action_cancel(self) -> None:
        self.dismiss(None)

    @on(Button.Pressed, "#settings-clear-substances")
    def _clear_substances(self) -> None:
        # 先關掉設定再跳確認；未儲存的設定變更不保留。
        self.dismiss(None)
        self.app.action_clear_substances()


# ------------------------------------------------------------------ 記錄

#: 等級 → （圖示, 顏色）
LOG_LEVELS = {
    "info": ("·", "dim"),
    "success": ("✓", "green"),
    "warning": ("⚠", "yellow"),
    "error": ("✗", "red"),
}

#: pipeline 會把本機沒有的識別碼整串列在訊息裡；GUI 改成筆數，清單放到明細。
_PIPELINE_SEARCH_PREFIX = "向 ECHA 搜尋本機沒有的物質: "

#: 記錄畫面每筆最多列出的明細行數。
LOG_DETAIL_LIMIT = 200


@dataclass
class LogEntry:
    level: str
    text: str
    details: tuple[str, ...] = ()
    time: datetime = field(default_factory=datetime.now)

    def headline(self) -> Text:
        icon, color = LOG_LEVELS[self.level]
        line = Text.assemble(
            (self.time.strftime("%H:%M:%S "), "dim"), (f"{icon} ", color), self.text
        )
        if self.details:
            line.append(f"（{len(self.details)} 筆明細）", style="dim")
        return line


class StatusBar(Horizontal):
    """畫面底部一行：最新一則訊息＋還沒看過的警告／錯誤數；點一下開記錄。"""

    DEFAULT_CSS = """
    StatusBar { height: 1; background: $panel; padding: 0 1; }
    StatusBar #status-text { width: 1fr; text-wrap: nowrap; text-overflow: ellipsis; }
    StatusBar #status-counts { width: auto; margin-left: 2; }
    """

    def compose(self) -> ComposeResult:
        yield Static("", id="status-text")
        yield Static("", id="status-counts")

    def show(self, entry: LogEntry | None, warnings: int, errors: int) -> None:
        self.query_one("#status-text", Static).update(entry.headline() if entry else "")
        counts = Text()
        if warnings:
            counts.append(f"⚠ {warnings}  ", style="yellow")
        if errors:
            counts.append(f"✗ {errors}  ", style="bold red")
        counts.append("F8 記錄", style="dim")
        self.query_one("#status-counts", Static).update(counts)

    def on_click(self) -> None:
        self.app.action_show_log()


def copy_text(app: App, text: str) -> None:
    """複製到剪貼簿：終端機（OSC 52）不一定支援，Windows 另外交給 clip.exe。"""

    app.copy_to_clipboard(text)
    if sys.platform == "win32":
        try:
            subprocess.run(
                ["clip"], input=text.encode("utf-16"), check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except OSError:
            pass


class LogScreen(ModalScreen[list[str] | None]):
    """F8：完整記錄。可只看警告與錯誤；上次匯入有問題的識別碼可複製或重新匯入。

    關閉時回傳要重新匯入的識別碼（None 表示單純關閉）。
    """

    CSS = """
    LogScreen { align: center middle; }
    #log-box {
        width: 90%;
        height: 85%;
        padding: 0 1;
        border: thick $primary;
        border-title-align: left;
        background: $surface;
    }
    #log-toolbar { height: 3; align-vertical: middle; }
    #log-toolbar Label { margin: 1 1 0 1; }
    #log-toolbar .grow { width: 1fr; }
    #log-view { height: 1fr; border: round $panel; }
    #log-problems { height: auto; color: $text-muted; margin-top: 1; }
    #log-actions { height: 3; }
    #log-actions .grow { width: 1fr; }
    #log-actions Button { margin-left: 1; }
    """
    BINDINGS = [("escape", "close", "關閉"), ("f8", "close", "關閉")]

    def __init__(self, entries: list[LogEntry], problems: dict[str, bool]) -> None:
        super().__init__()
        self._entries = entries
        #: 上次匯入有問題的識別碼 → 是否值得重試（連線錯誤等；格式錯誤、查無資料不算）
        self._problems = problems

    def compose(self) -> ComposeResult:
        with Vertical(id="log-box") as box:
            box.border_title = "記錄"
            with Horizontal(id="log-toolbar"):
                yield Switch(id="log-only-problems")
                yield Label("只看警告與錯誤")
                yield Static(classes="grow")
            yield RichLog(id="log-view", wrap=True)
            yield Static("", id="log-problems")
            with Horizontal(id="log-actions"):
                yield Button("複製問題識別碼", id="log-copy")
                yield Button("重新匯入可重試的", id="log-retry", variant="primary")
                yield Static(classes="grow")
                yield Button("關閉 (Esc)", id="log-close")

    def on_mount(self) -> None:
        self._redraw()
        retry = self._retryable()
        self.query_one("#log-copy", Button).disabled = not self._problems
        self.query_one("#log-retry", Button).disabled = not retry
        self.query_one("#log-retry", Button).label = f"重新匯入可重試的（{len(retry)}）"
        self.query_one("#log-problems", Static).update(
            f"上次匯入有 {len(self._problems)} 筆識別碼有問題，其中 {len(retry)} 筆是連線"
            "或伺服器錯誤，可以重試；格式錯誤或 ECHA 查無的請修正後再匯入。"
            if self._problems
            else "上次匯入沒有問題。"
        )

    def _retryable(self) -> list[str]:
        return [identifier for identifier, retry in self._problems.items() if retry]

    def _only_problems(self) -> bool:
        return self.query_one("#log-only-problems", Switch).value

    def add(self, entry: LogEntry) -> None:
        """記錄畫面開著時也會有新訊息進來。"""

        if not self._only_problems() or entry.level in ("warning", "error"):
            self._write(entry)

    def _write(self, entry: LogEntry) -> None:
        view = self.query_one("#log-view", RichLog)
        view.write(entry.headline())
        for detail in entry.details[:LOG_DETAIL_LIMIT]:
            view.write(Text(f"           {detail}", style="dim"))
        if len(entry.details) > LOG_DETAIL_LIMIT:
            view.write(Text(f"           …還有 {len(entry.details) - LOG_DETAIL_LIMIT} 筆", style="dim"))

    def _redraw(self) -> None:
        self.query_one("#log-view", RichLog).clear()
        only_problems = self._only_problems()
        for entry in self._entries:
            if not only_problems or entry.level in ("warning", "error"):
                self._write(entry)

    @on(Switch.Changed, "#log-only-problems")
    def _on_filter(self) -> None:
        self._redraw()

    @on(Button.Pressed, "#log-copy")
    def _copy(self) -> None:
        copy_text(self.app, "\n".join(self._problems))
        self.notify(f"已複製 {len(self._problems)} 筆識別碼")

    @on(Button.Pressed, "#log-retry")
    def _retry(self) -> None:
        self.dismiss(self._retryable())

    @on(Button.Pressed, "#log-close")
    def action_close(self) -> None:
        self.dismiss(None)


SPINNER_FRAMES = "⠋⠙⠹⠸⠼⠴⠦⠧⠇⠏"


#: 匯入暫存清單的步驟（ImportReporter 依 pipeline 回報的 key 對應到第幾步）。
IMPORT_STEPS = ("比對本機資料", "向 ECHA 搜尋物質", "請求物質資料", "加入暫存清單")

#: 更新物質清單的步驟（UpdateReporter 對應 api.fetch_substances 的 download / parse / rows）。
UPDATE_STEPS = ("下載 ECHA 物質清單", "讀取 Excel", "比對物質", "寫入資料庫")


class JobPanel(Vertical):
    """長時間工作時蓋在清單位置的進度面板：步驟清單＋目前步驟的進度條。

    ✓ 比對本機資料
    ⠹ 向 ECHA 搜尋物質   3/5
    · 請求物質資料
    · 加入暫存清單
    ████████░░░░░░  60%
    71-43-2
    """

    DEFAULT_CSS = """
    JobPanel {
        height: auto;
        width: 1fr;
        margin: 2 1;
        padding: 1 2;
        border: round $primary;
        border-title-align: center;
    }
    JobPanel .job-step { height: 1; color: $text-muted; }
    JobPanel .job-step.active { color: $text; text-style: bold; }
    JobPanel .job-step.done { color: $success; }
    JobPanel .job-step.skipped { color: $text-disabled; }
    JobPanel #job-bar { margin-top: 1; width: 1fr; }
    JobPanel #job-bar Bar { width: 1fr; }
    JobPanel .job-detail {
        height: 1;
        color: $text-muted;
        text-overflow: ellipsis;
        text-wrap: nowrap;
    }
    """

    def __init__(self, steps: tuple[str, ...], **kwargs: Any) -> None:
        super().__init__(**kwargs)
        self.STEPS = steps
        #: 每個步驟的狀態：pending / active / done / skipped
        self._states = ["pending"] * len(steps)
        self._counts = [""] * len(steps)
        self._frame = 0

    def compose(self) -> ComposeResult:
        for index in range(len(self.STEPS)):
            yield Static("", classes="job-step", id=f"job-step-{index}")
        yield ProgressBar(id="job-bar", show_eta=False, total=None)
        yield Static("", id="job-detail", classes="job-detail")
        yield Static("", id="job-subdetail", classes="job-detail")

    def on_mount(self) -> None:
        self._timer = self.set_interval(0.1, self._tick, pause=True)

    # ---------------------------------------------------------- 對外介面

    def start(self, title: str) -> None:
        self.border_title = title
        self._states = ["pending"] * len(self.STEPS)
        self._counts = [""] * len(self.STEPS)
        self.set_detail("")
        self.set_subdetail("")
        self.display = True
        self._timer.resume()
        self.begin(0)

    def stop(self) -> None:
        self._timer.pause()
        self.display = False

    def begin(self, step: int, total: int | None = None) -> None:
        """進入第 step 步；之前還沒開始的步驟算「略過」。total=None 為不定進度。"""

        for index in range(step):
            if self._states[index] == "active":
                self._states[index] = "done"
            elif self._states[index] == "pending":
                self._states[index] = "skipped"
        self._states[step] = "active"
        self._counts[step] = f"0/{total}" if total else ""
        self.query_one("#job-bar", ProgressBar).update(total=total, progress=0)
        self.set_detail("")
        self.set_subdetail("")
        self._render_steps()

    def advance(self, step: int, count: str | None = None, amount: int = 1) -> None:
        self.query_one("#job-bar", ProgressBar).advance(amount)
        if count is not None:
            self._counts[step] = count
            self._render_steps()

    def set_detail(self, text: str) -> None:
        self.query_one("#job-detail", Static).update(text)

    def set_subdetail(self, text: str) -> None:
        self.query_one("#job-subdetail", Static).update(text)

    # ------------------------------------------------------------ 繪製

    def _tick(self) -> None:
        self._frame = (self._frame + 1) % len(SPINNER_FRAMES)
        self._render_steps()

    def _render_steps(self) -> None:
        for index, name in enumerate(self.STEPS):
            state = self._states[index]
            icon = {
                "pending": "·",
                "active": SPINNER_FRAMES[self._frame],
                "done": "✓",
                "skipped": "–",
            }[state]
            suffix = "（略過）" if state == "skipped" else ""
            count = f"  {self._counts[index]}" if self._counts[index] else ""
            step = self.query_one(f"#job-step-{index}", Static)
            step.update(f"{icon} {name}{suffix}{count}")
            step.set_classes(f"job-step {state}")


class ImportReporter:
    """把 pipeline 的進度回報畫到匯入用的 JobPanel 上。

    search → 第 2 步（向 ECHA 搜尋本機沒有的物質）；substances → 第 3 步；
    details 是每個物質底下的個別請求，只顯示在第二行細節。
    """

    _STEP = {"search": 1, "substances": 2}

    def __init__(self, app: "ECHAApp", panel: JobPanel) -> None:
        self._app = app
        self._panel = panel
        self._details = (0, 0)

    def message(self, text: str) -> None:
        self._app.log_line(text)

    def open(self, key: str, *, description: str, total: int) -> None:
        if key in self._STEP:
            self._panel.begin(self._STEP[key], total or None)
        elif key == "details":
            self._details = (0, total)
            self._panel.set_subdetail(f"分類報告細節 0/{total}" if total else "")

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        if key in self._STEP:
            if detail is not None:
                self._panel.set_detail(detail)
            if advance:
                count = description.split()[-1] if description else None
                self._panel.advance(self._STEP[key], count)
        elif key == "details" and advance:
            done, total = self._details
            self._details = (done + advance, total)
            self._panel.set_subdetail(f"分類報告細節 {done + advance}/{total}")

    def close(self, key: str) -> None:
        if key == "details":
            self._panel.set_subdetail("")


class UpdateReporter:
    """更新物質清單的進度回報。

    pipeline.update_substances 在工作執行緒跑自己的事件迴圈（Excel 解析與寫入是同步的），
    所以每次回報都要用 call_from_thread 轉回畫面執行緒；rows 每筆都回報，
    這裡累積起來每 0.1 秒才畫一次。
    """

    _STEP = {"download": 0, "parse": 1, "rows": 2, "commit": 3}
    _INTERVAL = 0.1

    def __init__(self, app: "ECHAApp", panel: JobPanel) -> None:
        self._app = app
        self._panel = panel
        self._total = 0
        self._done = 0
        self._pending = 0
        self._detail: str | None = None
        self._last = 0.0

    def _post(self, callback: Any, *args: Any) -> None:
        self._app.call_from_thread(callback, *args)

    def message(self, text: str) -> None:
        self._post(self._app.log_line, text)

    def open(self, key: str, *, description: str, total: int) -> None:
        if key not in self._STEP:
            return
        if key == "rows":
            self._total, self._done, self._pending = total, 0, 0
        self._post(self._panel.begin, self._STEP[key], total or None)

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        if key != "rows":
            return
        self._pending += advance
        if detail is not None:
            self._detail = detail
        if time.monotonic() - self._last >= self._INTERVAL:
            self._flush()

    def close(self, key: str) -> None:
        if key == "rows":
            self._flush()

    def _flush(self) -> None:
        self._last = time.monotonic()
        if not self._pending:
            return
        amount, self._pending = self._pending, 0
        self._done += amount
        self._post(self._panel.advance, 2, f"{self._done:,}/{self._total:,}", amount)
        if self._detail is not None:
            self._post(self._panel.set_detail, self._detail)


class ECHAApp(App):
    TITLE = "ECHA C&L Inventory"
    CSS = """
    #main { height: 1fr; }

    /* ---------- 左欄 ---------- */
    #sidebar { width: 46; border: round $primary; }
    #sidebar TabPane { padding: 0; }
    #sidebar Input { margin: 0 0 1 0; }
    #search-row { height: 4; }
    #search-row Input { width: 1fr; }
    #search-echa { width: 12; min-width: 12; }
    #search-source { height: 1; color: $text-muted; padding: 0 1; }
    #substance-table, #staged-table { height: 1fr; }
    /* 上框線 1 行＋按鈕 1 行（compact 按鈕沒有框，高 1） */
    #pager { height: 2; align-horizontal: center; border-top: solid $panel; }
    #pager Button { min-width: 5; width: 5; }
    #page-label { width: 1fr; height: 1; content-align: center middle; }
    #list-body { height: 1fr; }
    #staged-actions { height: 3; }
    #staged-actions Button { width: 1fr; min-width: 8; margin: 0 1 0 0; }
    #staged-count { height: 1; color: $text-muted; padding: 0 1; }

    /* ---------- 中欄 Identity ---------- */
    #identity { width: 1fr; padding: 0 2; }
    #identity-body { height: 1fr; }
    #action-bar { height: 4; border-top: solid $panel; align-horizontal: right; }
    #browse-progress { width: 1fr; height: 3; align-vertical: middle; }
    #browse-label { width: auto; height: 1; margin-right: 2; color: $text-muted; }
    #browse-bar { width: 1fr; height: 1; }
    #browse-bar Bar { width: 1fr; }
    #identity-header { height: 3; margin-top: 1; }
    #identity-title { width: 1fr; text-style: bold; content-align: left middle; height: 3; }
    #toggle-staged { min-width: 16; }
    .section { text-style: bold; margin-top: 1; height: 1; }
    .field { height: auto; }
    .field-key { width: 20; color: $text-muted; text-style: underline; }
    .field-value { width: 1fr; }
    #report-title { text-style: bold; margin-top: 1; height: 1; }
    /* 固定高度：切換物質時版面不跳動，報告多時在表內捲動 */
    #report-table { height: 12; margin-top: 1; }
    #report-hint { color: $text-muted; height: auto; }
    #fetch-one { margin-left: 2; }

    /* ---------- 右欄 危害卡片 ---------- */
    #hazard-card {
        width: 44;
        border: heavy $foreground;
        padding: 0 1;
    }
    #signal-row { height: auto; }
    #report-caption { width: 1fr; height: auto; color: $text-muted; }
    #signal-word { width: auto; padding: 0 1; }
    #signal-word.warning { background: $warning 30%; color: $warning; }
    #signal-word.danger { background: $error 30%; color: $error; }
    #structure { height: 12; margin-top: 1; align: center middle; }
    .structure-image { width: auto; height: 12; }
    .structure-empty {
        width: 1fr;
        height: 12;
        border: dashed $panel;
        content-align: center middle;
        color: $text-muted;
    }
    /* 卡片內寬 40 格：一排 4 個，放不下就自動換到下一排 */
    #pictograms {
        grid-size: 4;
        grid-columns: 9;
        grid-rows: 5;
        grid-gutter: 0 1;
        height: auto;
        margin-top: 1;
    }
    /* 終端機一格約為 1:2，寬 8 格、高 4 格大致是正方形 */
    .pictogram { width: 9; height: 5; }
    .pictogram-image { width: 9; height: 4; }
    .pictogram Label { width: 9; height: 1; text-align: center; color: $text-muted; }
    .pictogram-text {
        width: 9; height: 4;
        border: round $error;
        content-align: center middle;
        text-align: center;
        color: $error;
    }
    .pictogram-empty { column-span: 4; color: $text-muted; }
    #hazard-title { text-style: bold; margin: 1 0 1 0; }
    #hazard-statements { height: 1fr; }
    /* 代碼固定寬度，說明換行時對齊在代碼右側（懸掛縮排） */
    .hazard { height: auto; margin-bottom: 1; }
    .hazard-code { width: 6; text-style: bold; }
    .hazard-text { width: 1fr; }

    """
    BINDINGS = [
        ("ctrl+q", "quit", "離開"),
        ("f5", "import", "匯入"),
        ("f6", "fetch_one", "抓取此物質"),
        ("left_square_bracket", "prev_report", "上一份報告"),
        ("right_square_bracket", "next_report", "下一份報告"),
        ("f2", "settings", "設定"),
        ("delete", "remove_staged", "移出暫存"),
        ("f8", "show_log", "記錄"),
    ]

    def __init__(self) -> None:
        super().__init__()
        self._page = 0
        self._page_count = 1
        self._selected_rml_id: str | None = None
        #: 目前物質的報告摘要（依顯示順序）與右側卡片正在顯示的那一份。
        self._reports: list[dict[str, Any]] = []
        #: 右側卡片目前畫的內容，換語言時用它重畫而不必重新讀資料庫。
        self._shown_report: tuple[Any, Any, bool] = (None, None, False)
        self._settings = app_settings.load()
        #: 有抓取工作在跑（F5 查詢、F6、自動抓取）；同時只跑一個。
        self._busy = False
        #: 正在向 ECHA 抓分類的物質，畫面切回來時要顯示載入中。
        self._fetching: set[str] = set()
        #: 暫存清單內的 RML ID，用來切換「加入／移出暫存」按鈕。
        self._staged_ids: set[str] = set()
        #: 這次執行已自動抓過的物質；ECHA 上本來就沒有分類的不會一直重抓。
        self._auto_fetched: set[str] = set()
        self._selected_report_id: str | None = None
        #: 物質清單目前顯示的來源：本機資料庫（邊打邊搜）或 ECHA（按 Enter / 按鈕）。
        self._source = "local"
        #: 這次執行的全部記錄；底部狀態列顯示最後一則，F8 看全部。
        self._log_entries: list[LogEntry] = []
        #: 上次開記錄畫面之後新增的警告／錯誤數。
        self._unseen = {"warning": 0, "error": 0}
        #: 上次匯入有問題的識別碼 → 是否值得重試。
        self._import_problems: dict[str, bool] = {}
        #: 本機物質清單筆數（重讀清單時更新），選單說明用。
        self._local_count: int | None = None

    # ---------------------------------------------------------------- 版面

    def compose(self) -> ComposeResult:
        yield Header(icon="☰")
        with Horizontal(id="main"):
            with Vertical(id="sidebar"):
                with TabbedContent(id="side-tabs"):
                    with TabPane("物質清單", id="tab-list"):
                        with Horizontal(id="search-row"):
                            yield Input(
                                placeholder="名稱 / CAS / EC / RML ID",
                                id="substance-search",
                            )
                            yield Button("查 ECHA", id="search-echa")
                        yield Static(
                            "本機清單・按 Enter 或「查 ECHA」改查線上",
                            id="search-source",
                        )
                        with Vertical(id="list-body"):
                            yield DataTable(
                                id="substance-table", cursor_type="row", zebra_stripes=True
                            )
                            # 更新物質清單時取代清單的位置顯示進度。
                            yield JobPanel(UPDATE_STEPS, id="update-panel")
                        with Horizontal(id="pager"):
                            yield Button("‹", id="page-prev", compact=True)
                            yield Label("", id="page-label")
                            yield Button("›", id="page-next", compact=True)
                        # 更新物質清單在左上角選單（命令面板）裡，說明附本機筆數與更新時間。
                    with TabPane("暫存清單", id="tab-staged"):
                        yield Input(
                            placeholder="篩選名稱 / CAS / EC / RML ID",
                            id="staged-filter",
                        )
                        with Horizontal(id="staged-actions"):
                            yield Button("匯入… (F5)", id="import", variant="primary")
                            yield Button("匯出 Excel", id="export", variant="success")
                            yield Button("清空", id="staged-clear", variant="error")
                        yield Static("", id="staged-count")
                        yield DataTable(
                            id="staged-table", cursor_type="row", zebra_stripes=True
                        )
                        # 匯入時取代清單的位置顯示進度。
                        yield JobPanel(IMPORT_STEPS, id="import-panel")

            with Vertical(id="identity"):
                with VerticalScroll(id="identity-body"):
                    with Horizontal(id="identity-header"):
                        yield Static("Identity", id="identity-title")
                        yield Button("＋ 加入暫存", id="toggle-staged")
                    yield Static("Main identifiers", classes="section")
                    for label, key in IDENTITY_FIELDS:
                        with Horizontal(classes="field"):
                            yield Static(label, classes="field-key")
                            yield Static("-", classes="field-value", id=f"f-{label.replace(' ', '-').lower()}")
                    yield Static("分類報告", id="report-title")
                    yield DataTable(id="report-table", cursor_type="row", zebra_stripes=True)
                    yield Static("", id="report-hint")
                # 固定在中欄最底部：左邊是抓取進度（只在抓取時出現），右邊是按鈕。
                with Horizontal(id="action-bar"):
                    with Horizontal(id="browse-progress"):
                        yield Label("", id="browse-label")
                        yield ProgressBar(id="browse-bar", show_eta=False, total=1)
                    yield Button("向 ECHA 抓取此物質 (F6)", id="fetch-one", variant="primary")

            with Vertical(id="hazard-card"):
                with Horizontal(id="signal-row"):
                    yield Static("", id="report-caption")
                    yield Static("", id="signal-word")
                yield Vertical(id="structure")
                yield Grid(id="pictograms")
                yield Static("危害聲明", id="hazard-title")
                yield VerticalScroll(id="hazard-statements")

        yield StatusBar(id="status-bar")
        yield Footer()

    def on_mount(self) -> None:
        self.query_one("#substance-table", DataTable).add_columns("CAS No.", "名稱", "分類")
        self.query_one("#staged-table", DataTable).add_columns("CAS No.", "名稱", "分類")
        self.query_one("#import-panel").display = False
        self.query_one("#update-panel").display = False
        self._refresh_status()
        log_file.append(datetime.now(), "info", "──── 啟動 ECHA GUI ────")
        self._reload_staged()
        self.query_one("#report-table", DataTable).add_columns(
            "#", "來源", "資料來源", "占比", "更新"
        )
        self.query_one("#fetch-one", Button).disabled = True
        self.query_one("#browse-progress").display = False
        self._reload_substances()
        self._load_detail(None)

    # ---------------------------------------------------------------- 工具

    def log_line(self, text: str) -> None:
        """pipeline 進度回報的訊息（純文字）。"""

        if text.startswith(_PIPELINE_SEARCH_PREFIX):
            identifiers = [
                part.strip()
                for part in text[len(_PIPELINE_SEARCH_PREFIX):].split(",")
                if part.strip()
            ]
            self.log_event(
                f"向 ECHA 搜尋本機沒有的 {len(identifiers)} 筆識別碼", details=identifiers
            )
        else:
            self.log_event(text)

    def log_event(
        self, text: str, level: str = "info", details: list[str] | tuple[str, ...] = ()
    ) -> None:
        entry = LogEntry(level, text, tuple(details))
        self._log_entries.append(entry)
        log_file.append(entry.time, level, text, entry.details)
        if level in self._unseen:
            self._unseen[level] += 1
        if isinstance(self.screen, LogScreen):
            self.screen.add(entry)
        self._refresh_status()

    def _refresh_status(self) -> None:
        self.query_one(StatusBar).show(
            self._log_entries[-1] if self._log_entries else None,
            self._unseen["warning"],
            self._unseen["error"],
        )

    def action_show_log(self) -> None:
        if isinstance(self.screen, LogScreen):
            return
        self._unseen = {"warning": 0, "error": 0}
        self._refresh_status()

        def done(retry: list[str] | None) -> None:
            if retry:
                self.action_import("\n".join(retry))

        self.push_screen(LogScreen(self._log_entries, dict(self._import_problems)), done)

    def _set_field(self, label: str, value: str | None) -> None:
        widget_id = f"#f-{label.replace(' ', '-').lower()}"
        self.query_one(widget_id, Static).update(value or "-")

    def _set_busy(self, busy: bool, *, lock_inputs: bool = True) -> None:
        self._busy = busy
        for selector in (
            "#import", "#export", "#staged-clear", "#search-echa"
        ):
            self.query_one(selector).disabled = busy
        self.query_one("#substance-search").disabled = busy and lock_inputs
        self.query_one("#fetch-one", Button).disabled = (
            busy or self._selected_rml_id is None
        )

    # ------------------------------------------------------------ 右側詳細

    async def _show_detail(self, detail: dict[str, Any] | None) -> None:
        for label, key in IDENTITY_FIELDS:
            self._set_field(label, detail.get(key) if detail and key else None)

        structure = self.query_one("#structure", Vertical)
        await structure.remove_children()
        if detail and detail["structure"] is not None:
            await structure.mount(
                TerminalImage(detail["structure"], classes="structure-image")
            )
        else:
            if detail is None:
                text = "結構圖"
            elif not detail["identity_fetched"]:
                text = "向 ECHA 取得結構圖…"
            else:
                text = "ECHA 沒有提供結構圖"
            await structure.mount(Static(text, classes="structure-empty"))

        self._fill_reports(detail["reports"] if detail else [], detail is not None)

        fetching = detail is not None and detail["rml_id"] in self._fetching
        self._set_fetch_loading(fetching)
        if fetching:
            self.query_one("#report-hint", Static).update("向 ECHA 取得分類報告…")
        if detail is not None:
            self._update_substance_count(detail["rml_id"], len(detail["reports"]))
        self._update_staged_button()

    def _set_fetch_loading(self, loading: bool) -> None:
        """抓取整個物質時，報告清單與危害聲明蓋上 LoadingIndicator。"""

        for selector in ("#report-table", "#hazard-statements"):
            self.query_one(selector).loading = loading

    def _update_substance_count(self, rml_id: str, count: int) -> None:
        """抓完後同步左側物質清單的「分類」欄。"""

        for selector in ("#substance-table", "#staged-table"):
            table = self.query_one(selector, DataTable)
            try:
                row = table.get_row_index(rml_id)
            except Exception:
                continue
            table.update_cell_at(Coordinate(row, 2), str(count) if count else "-")

    def _fill_reports(self, reports: list[dict[str, Any]], has_substance: bool) -> None:
        """填中欄的報告清單；保留原本選的那份，沒有就選第一份。"""

        self._reports = reports
        table = self.query_one("#report-table", DataTable)
        table.clear()
        for index, report in enumerate(reports, start=1):
            percentage = report["notification_percentage"]
            table.add_row(
                str(index),
                SOURCE_LABELS.get(report["category_source"], report["category_source"]),
                report["data_source"] or "-",
                f"{percentage:.0f}%"
                if report["category_source"] != "harmonized" and percentage
                else "-",
                (report["last_update_date"] or "-")[:10],
                key=report["classification_id"],
            )
        self.query_one("#report-title", Static).update(
            f"分類報告（{len(reports)}）" if reports else "分類報告"
        )
        hint = self.query_one("#report-hint", Static)
        if not has_substance:
            hint.update("← 從左側清單選一個物質")
        elif not reports:
            hint.update("本機沒有分類資料，按下方按鈕向 ECHA 抓取。")
        else:
            hint.update("[dim]用 [ / ] 或點選切換右側顯示的報告[/dim]")

        ids = [report["classification_id"] for report in reports]
        target = self._selected_report_id if self._selected_report_id in ids else None
        target = target or (ids[0] if ids else None)
        if target is not None:
            table.move_cursor(row=ids.index(target), animate=False)
        # 換了物質一定要重畫卡片；沒有報告時 target 是 None，
        # 不強制的話會因為「跟目前選的一樣」而留著上一個物質的內容。
        self._select_report(target, force=True)

    def _select_report(
        self, classification_id: str | None, *, force: bool = False
    ) -> None:
        if classification_id == self._selected_report_id and not force:
            return
        self._selected_report_id = classification_id
        self._load_report(classification_id)

    async def _show_report(
        self,
        report: dict[str, Any] | None,
        content: dict[str, Any] | None,
        *,
        loading: bool = False,
    ) -> None:
        self._shown_report = (report, content, loading)
        caption = self.query_one("#report-caption", Static)
        if report is None:
            caption.update("")
        else:
            index = self._reports.index(report) + 1
            caption.update(
                f"報告 {index}/{len(self._reports)}・"
                f"{SOURCE_LABELS.get(report['category_source'], report['category_source'])}"
                f"・{report['data_source'] or '-'}"
            )

        signal = self.query_one("#signal-word", Static)
        signal.remove_class("warning", "danger")
        signal_word = content["signal_word"] if content else None
        if signal_word:
            signal.update(
                f"{signal_word} ({'Dgr' if signal_word == 'Danger' else 'Wng'})"
            )
            signal.add_class(signal_word.lower())
        else:
            signal.update("")

        pictograms = self.query_one("#pictograms", Grid)
        await pictograms.remove_children()
        items = content["pictograms"] if content else []
        if items:
            await pictograms.mount_all(
                self._pictogram_widget(code, description, image)
                for code, description, image in items
            )
        elif not loading:
            await pictograms.mount(Static("無 GHS 圖示", classes="pictogram-empty"))

        statements = self.query_one("#hazard-statements", VerticalScroll)
        await statements.remove_children()
        rows = content["hazard_statements"] if content else []
        if loading:
            pass  # 由 _load_report 在 #hazard-statements 蓋上 LoadingIndicator
        elif rows:
            await statements.mount_all(
                Horizontal(
                    Static(code, classes="hazard-code"),
                    Static(self._hazard_text(code, description), classes="hazard-text"),
                    classes="hazard",
                )
                for code, description in rows
            )
        else:
            await statements.mount(Static("-", classes="hazard"))

    def _hazard_text(self, code: str, english: str) -> str:
        if self._settings.get("hazard_language") != "zh":
            return english
        chinese = hazard_statement_zh(code)
        # 附表沒有的代碼保留英文，並標示出來，免得誤以為是翻譯。
        return chinese if chinese is not None else f"{english} [dim](無中文)[/dim]"

    def action_settings(self) -> None:
        def apply(values: dict[str, Any] | None) -> None:
            if values is None:
                return
            self._settings = values
            try:
                app_settings.save(values)
            except OSError as error:
                self.log_event(f"儲存設定失敗：{describe_error(error)}", "error")
            report, content, loading = self._shown_report
            self.run_worker(
                self._show_report(report, content, loading=loading),
                group="report",
                exclusive=True,
            )

        self.push_screen(SettingsScreen(self._settings), apply)

    @work(group="report", exclusive=True)
    async def _load_report(self, classification_id: str | None) -> None:
        report = next(
            (r for r in self._reports if r["classification_id"] == classification_id),
            None,
        )
        if report is None:
            await self._show_report(None, None)
            return

        if report["details_pending"]:
            # 這份只存了摘要：先顯示載入中，補抓危害聲明與圖示。
            await self._show_report(report, None, loading=True)
            statements = self.query_one("#hazard-statements")
            statements.loading = True
            stdout, stderr = sys.stdout, sys.stderr
            sys.stdout = sys.stderr = _NullStream()
            try:
                await pipeline.fetch_report_details(
                    report["category_source"], classification_id
                )
            except Exception as error:
                self.log_event(f"取得分類報告細節失敗：{describe_error(error)}", "error")
                if classification_id == self._selected_report_id:
                    await self._show_report(report, None)
                return
            finally:
                sys.stdout, sys.stderr = stdout, stderr
                statements.loading = self._selected_rml_id in self._fetching
            report["details_pending"] = False

        content = await asyncio.to_thread(report_detail, classification_id)
        if classification_id == self._selected_report_id:
            await self._show_report(report, content)

    @on(DataTable.RowHighlighted, "#report-table")
    def _on_report_row(self, event: DataTable.RowHighlighted) -> None:
        self._select_report(event.row_key.value)

    def _step_report(self, delta: int) -> None:
        table = self.query_one("#report-table", DataTable)
        if not self._reports:
            return
        row = min(max(table.cursor_row + delta, 0), len(self._reports) - 1)
        table.move_cursor(row=row)

    def action_prev_report(self) -> None:
        self._step_report(-1)

    def action_next_report(self) -> None:
        self._step_report(1)

    @staticmethod
    def _pictogram_widget(
        code: str, description: str, image: PILImage.Image | None
    ) -> Vertical:
        """有圖就畫圖，沒有（或轉檔失敗）就退回文字方框。"""

        name = PICTOGRAM_NAMES.get(code, description)
        if image is None:
            body = Static(code, classes="pictogram-text")
        else:
            body = TerminalImage(image, classes="pictogram-image")
            body.tooltip = f"{code} {name}"
        return Vertical(body, Label(code), classes="pictogram")

    def _select(self, rml_id: str | None) -> None:
        self._selected_rml_id = rml_id
        self.query_one("#fetch-one", Button).disabled = rml_id is None
        self._update_staged_button()
        self._load_detail(rml_id)

    @work(group="detail", exclusive=True)
    async def _load_detail(self, rml_id: str | None) -> None:
        if rml_id is None:
            await self._show_detail(None)
            return
        try:
            detail = await asyncio.to_thread(substance_detail, rml_id)
        except Exception as error:
            self.log_event(f"讀取物質失敗：{describe_error(error)}", "error")
            return
        if rml_id != self._selected_rml_id:
            return
        await self._show_detail(detail)
        if detail is None or rml_id in self._fetching:
            return
        needs_reports = not detail["reports"] and rml_id not in self._auto_fetched
        if not needs_reports and detail["identity_fetched"]:
            return

        # 停留一下仍是這一筆才去抓；用方向鍵掃過清單時不會每列都打 API。
        # 換到別列時 exclusive worker 會取消這裡的 sleep。
        await asyncio.sleep(IDENTITY_FETCH_DELAY)
        if needs_reports and not self._busy:
            # 本機沒有分類報告：整個物質抓一次（含識別資訊與結構圖）。
            # 交給獨立的 worker，換物質時不會被取消，避免寫到一半的資料。
            self._auto_fetched.add(rml_id)
            self._fetch_substance(rml_id, auto=True)
            return
        if detail["identity_fetched"]:
            return

        structure = self.query_one("#structure")
        structure.loading = True
        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            outcomes = await pipeline.fetch_identities([rml_id])
        finally:
            sys.stdout, sys.stderr = stdout, stderr
            structure.loading = False
        if outcomes.get(rml_id) is not None:
            self.log_event(
                f"取得 {rml_id} 的識別資訊失敗：{describe_error(outcomes[rml_id])}", "error"
            )
            return
        detail = await asyncio.to_thread(substance_detail, rml_id)
        if rml_id == self._selected_rml_id:
            await self._show_detail(detail)

    # ---------------------------------------------------------- 物質清單

    def _update_pager(self) -> None:
        self.query_one("#page-prev", Button).disabled = self._page <= 0
        self.query_one("#page-next", Button).disabled = (
            self._page >= self._page_count - 1
        )

    async def _local_page(self, query: str) -> tuple[int, list[dict[str, Any]]]:
        total = await asyncio.to_thread(pipeline.count_substances, query)
        self._page_count = max(1, math.ceil(total / PAGE_SIZE))
        self._page = min(max(self._page, 0), self._page_count - 1)
        rows = await asyncio.to_thread(
            pipeline.search_substances,
            query,
            limit=PAGE_SIZE,
            offset=self._page * PAGE_SIZE,
        )
        return total, rows

    async def _echa_page(self, query: str) -> tuple[int, list[dict[str, Any]]]:
        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            total, rows = await pipeline.search_echa_substances(
                query, page=self._page, page_size=ECHA_PAGE_SIZE
            )
        finally:
            sys.stdout, sys.stderr = stdout, stderr
        self._page_count = max(1, math.ceil(total / ECHA_PAGE_SIZE))
        return total, rows

    @work(group="substance-page", exclusive=True)
    async def _reload_substances(self) -> None:
        query = self.query_one("#substance-search", Input).value.strip()
        source_label = self.query_one("#search-source", Static)
        echa = self._source == "echa"
        if echa:
            source_label.update(f"ECHA 線上搜尋「{query}」中…")
        try:
            total, rows = await (self._echa_page(query) if echa else self._local_page(query))
        except Exception as error:
            self.log_event(f"讀取物質清單失敗：{describe_error(error)}", "error")
            if echa:
                source_label.update("ECHA 搜尋失敗・按 Enter 重試")
            return

        source_label.update(
            "ECHA 線上結果・已存入本機清單" if echa
            else "本機清單・按 Enter 或「查 ECHA」改查線上"
        )

        table = self.query_one("#substance-table", DataTable)
        table.clear()
        for row in rows:
            table.add_row(
                row["cas_number"] or "-",
                row["name"],
                str(row["classification_count"]) if row["classification_count"] else "-",
                key=row["rml_id"],
            )
        self.query_one("#page-label", Label).update(
            f"{self._page + 1} / {self._page_count} 頁・{total:,} 筆"
        )
        self._update_pager()
        try:
            self._local_count = await asyncio.to_thread(pipeline.substance_count)
        except Exception:
            pass

    def _list_status(self) -> str:
        """本機 25,587 筆・12-17 14:12 更新（選單裡「更新物質清單」的說明用）。"""

        updated_at = self._settings.get("substances_updated_at")
        try:
            stamp = datetime.fromisoformat(updated_at)
            pattern = "%m-%d %H:%M" if stamp.year == datetime.now().year else "%Y-%m-%d"
            when = f"{stamp:{pattern}} 更新"
        except (TypeError, ValueError):
            when = "尚無更新紀錄"
        count = "?" if self._local_count is None else f"{self._local_count:,}"
        return f"本機 {count} 筆・{when}"

    @on(Input.Changed, "#substance-search")
    def _on_search(self) -> None:
        # 一改字就回到本機邊打邊搜；線上搜尋只在明確要求時才打 API。
        self._source = "local"
        self._page = 0
        self._reload_substances()

    @on(Input.Submitted, "#substance-search")
    @on(Button.Pressed, "#search-echa")
    def _on_search_echa(self) -> None:
        if not self.query_one("#substance-search", Input).value.strip():
            self.notify("請先輸入要在 ECHA 搜尋的文字", severity="warning")
            return
        self._source = "echa"
        self._page = 0
        self._reload_substances()

    @on(Button.Pressed, "#page-prev")
    def _on_prev(self) -> None:
        if self._page > 0:
            self._page -= 1
            self._reload_substances()

    @on(Button.Pressed, "#page-next")
    def _on_next(self) -> None:
        if self._page < self._page_count - 1:
            self._page += 1
            self._reload_substances()

    @on(DataTable.RowHighlighted, "#substance-table")
    def _on_substance_row(self, event: DataTable.RowHighlighted) -> None:
        self._select(event.row_key.value)

    # ---------------------------------------------------------- 暫存清單

    async def _sync(
        self, identifiers: list[str], scope: str, reporter: Any = None
    ) -> dict[str, Any]:
        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            summary = await pipeline.sync_classifications(
                identifiers,
                category_sources=REPORT_SOURCES,
                # 每個來源的報告摘要全存（同一個請求就有），細節只先抓第一份，
                # 其他報告在使用者切換過去時才補抓。
                max_reports=None,
                detail_reports=MAX_REPORTS,
                progress=reporter or TextualReporter(self, scope),
            )
        finally:
            sys.stdout, sys.stderr = stdout, stderr
        errors = summary["errors"]
        if errors:
            self.log_event(
                f"已從 ECHA 取得 {len(summary['processed'])} 個物質，"
                f"過程中有 {len(errors)} 個錯誤",
                "error",
                details=[describe_error_record(record) for record in errors],
            )
        else:
            self.log_event(
                f"已從 ECHA 取得 {len(summary['processed'])} 個物質", "success"
            )
        return summary

    async def _lookup_with_progress(
        self, identifiers: list[str], panel: JobPanel
    ) -> list[dict[str, Any]]:
        """分批比對本機資料，讓匯入面板的第一步有進度（約 2.5 ms／筆）。"""

        total = len(identifiers)
        panel.begin(0, total)
        results: list[dict[str, Any]] = []
        for start in range(0, total, LOOKUP_BATCH):
            batch = identifiers[start : start + LOOKUP_BATCH]
            results.extend(await asyncio.to_thread(self._lookup_all, batch))
            panel.advance(0, f"{start + len(batch)}/{total}", amount=len(batch))
        return results

    @staticmethod
    def _lookup_all(identifiers: list[str]) -> list[dict[str, Any]]:
        return pipeline.lookup(
            identifiers, category_sources=REPORT_SOURCES, include_pending=True
        )

    @work(group="staged-list", exclusive=True)
    async def _reload_staged(self) -> None:
        query = self.query_one("#staged-filter", Input).value
        try:
            rows, staged_ids = await asyncio.to_thread(
                lambda: (pipeline.staged_substances(query), pipeline.staged_rml_ids())
            )
        except Exception as error:
            self.log_event(f"讀取暫存清單失敗：{describe_error(error)}", "error")
            return
        self._staged_ids = set(staged_ids)
        total = len(staged_ids)
        table = self.query_one("#staged-table", DataTable)
        table.clear()
        for row in rows:
            table.add_row(
                row["cas_number"] or "-",
                row["name"],
                str(row["classification_count"]) if row["classification_count"] else "-",
                key=row["rml_id"],
            )
        shown = f"顯示 {len(rows)} / {total} 筆" if query.strip() else f"共 {total} 筆"
        self.query_one("#staged-count", Static).update(
            shown + "・Delete 移出選取的物質" if total else "暫存清單是空的・按「匯入」或在右側「＋ 加入暫存」"
        )
        self.query_one("#side-tabs", TabbedContent).get_tab("tab-staged").label = (
            f"暫存清單 ({total})" if total else "暫存清單"
        )
        self._update_staged_button()

    def _update_staged_button(self) -> None:
        button = self.query_one("#toggle-staged", Button)
        rml_id = self._selected_rml_id
        button.disabled = rml_id is None
        staged = rml_id is not None and rml_id in self._staged_ids
        button.label = "－ 移出暫存" if staged else "＋ 加入暫存"
        button.variant = "default" if staged else "primary"

    @on(Input.Changed, "#staged-filter")
    def _on_staged_filter(self) -> None:
        self._reload_staged()

    @on(DataTable.RowHighlighted, "#staged-table")
    def _on_staged_row(self, event: DataTable.RowHighlighted) -> None:
        self._select(event.row_key.value)

    @on(Button.Pressed, "#toggle-staged")
    @work(group="staged-edit")
    async def _toggle_staged(self) -> None:
        rml_id = self._selected_rml_id
        if rml_id is None:
            return
        if rml_id in self._staged_ids:
            await asyncio.to_thread(pipeline.remove_staged, [rml_id])
            self._staged_ids.discard(rml_id)
            self.notify("已移出暫存清單")
        else:
            await asyncio.to_thread(pipeline.add_staged, [rml_id])
            self._staged_ids.add(rml_id)
            self.notify("已加入暫存清單")
        self._update_staged_button()
        self._reload_staged()

    @work(group="staged-edit")
    async def action_remove_staged(self) -> None:
        table = self.query_one("#staged-table", DataTable)
        if self.focused is not table or not table.row_count:
            return
        rml_id = table.coordinate_to_cell_key(table.cursor_coordinate).row_key.value
        await asyncio.to_thread(pipeline.remove_staged, [rml_id])
        self._staged_ids.discard(rml_id)
        self._reload_staged()

    def action_import(self, initial_text: str = "") -> None:
        if self._busy:
            self.notify("還有抓取工作在進行，請稍候", severity="warning")
            return
        self.query_one("#side-tabs", TabbedContent).active = "tab-staged"

        def start(identifiers: list[str] | None) -> None:
            if identifiers:
                self._run_import(identifiers)

        self.push_screen(ImportScreen(initial_text), start)

    @on(Button.Pressed, "#import")
    def _on_import(self) -> None:
        self.action_import()

    @work(group="job", exclusive=True)
    async def _run_import(self, identifiers: list[str]) -> None:
        """本機沒有（或沒有分類）的先向 ECHA 取得，再把找到的物質全部加入暫存清單。"""

        self._set_busy(True)
        panel = self.query_one("#import-panel", JobPanel)
        table = self.query_one("#staged-table", DataTable)
        count = self.query_one("#staged-count", Static)
        table.display = count.display = False
        panel.start(f"匯入 {len(identifiers)} 筆識別碼")
        problems: dict[str, bool] = {}
        try:
            results = await self._lookup_with_progress(identifiers, panel)
            missing = [
                result["identifier"]
                for result in results
                if result["status"] == "not_found"
                or (
                    result["status"] == "ok"
                    and not any(s["reports"] for s in result["substances"])
                )
            ]
            if missing:
                summary = await self._sync(missing, "query", ImportReporter(self, panel))
                for record in summary["errors"]:
                    subject = record.get("identifier") or record.get("rml_id")
                    if subject:
                        problems[subject] = True

            panel.begin(3)
            if missing:
                # 只重查剛向 ECHA 取得的那些，其他的結果不會變。
                refreshed = {
                    result["identifier"]: result
                    for result in await asyncio.to_thread(self._lookup_all, missing)
                }
                results = [refreshed.get(r["identifier"], r) for r in results]
            rml_ids = [
                substance["rml_id"]
                for result in results
                for substance in result["substances"]
            ]
            added = await asyncio.to_thread(pipeline.add_staged, rml_ids)
            for label, status in (("格式無法辨識", "invalid"), ("ECHA 查無此物質", "not_found")):
                failed = [r["identifier"] for r in results if r["status"] == status]
                for identifier in failed:
                    problems.setdefault(identifier, False)
                if failed:
                    self.log_event(f"{label} {len(failed)} 筆", "warning", details=failed)
            self.log_event(
                f"匯入完成：{len(identifiers)} 筆識別碼，新增 {added} 個物質到暫存清單"
                + (f"，{len(problems)} 筆有問題（F8 查看）" if problems else ""),
                "warning" if problems else "success",
            )
        except Exception as error:
            message = describe_error(error)
            self.log_event(f"匯入失敗：{message}", "error")
            self.notify(message, severity="error", title="匯入失敗")
        finally:
            panel.stop()
            table.display = count.display = True
            self._import_problems = problems
            self._set_busy(False)
        self._reload_staged()

    # ------------------------------------------------------ 物質清單維護

    def get_system_commands(self, screen: Any):
        yield from super().get_system_commands(screen)
        yield SystemCommand(
            "更新物質清單",
            f"從 ECHA 下載 REACH 註冊物質清單（{self._list_status()}）",
            self.action_update_substances,
        )
        yield SystemCommand(
            "清空物質清單…", "刪除本機所有物質、分類報告與暫存清單", self.action_clear_substances
        )
        yield SystemCommand("匯入到暫存清單…", "貼上或載入識別碼", self.action_import)
        yield SystemCommand("記錄", "查看這次執行的訊息與錯誤", self.action_show_log)

    def action_update_substances(self) -> None:
        if self._busy:
            self.notify("還有抓取工作在進行，請稍候", severity="warning")
            return
        self._run_update()

    @work(group="job", exclusive=True)
    async def _run_update(self) -> None:
        self.query_one("#side-tabs", TabbedContent).active = "tab-list"
        panel = self.query_one("#update-panel", JobPanel)
        table = self.query_one("#substance-table", DataTable)
        self._set_busy(True)
        table.display = False
        panel.start("更新物質清單")
        self.log_event("開始從 ECHA 更新物質清單…")
        reporter = UpdateReporter(self, panel)
        stdout, stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _NullStream()
        try:
            before = await asyncio.to_thread(pipeline.substance_count)
            # Excel 解析與大量寫入是同步的，丟到工作執行緒跑自己的事件迴圈，畫面才不會凍住。
            after = await asyncio.to_thread(
                lambda: asyncio.run(pipeline.update_substances(progress=reporter))
            )
        except Exception as error:
            message = describe_error(error)
            self.log_event(f"更新物質清單失敗：{message}", "error")
            self.notify(message, severity="error", title="更新物質清單失敗")
            return
        finally:
            sys.stdout, sys.stderr = stdout, stderr
            panel.stop()
            table.display = True
            self._set_busy(False)

        self._settings["substances_updated_at"] = datetime.now().isoformat(timespec="seconds")
        try:
            app_settings.save(self._settings)
        except OSError as error:
            self.log_event(f"儲存更新時間失敗：{describe_error(error)}", "error")
        self.log_event(
            f"物質清單已更新：共 {after:,} 筆（新增 {max(after - before, 0):,} 筆）",
            "success",
        )
        self._reload_substances()

    def action_clear_substances(self) -> None:
        if self._busy:
            self.notify("還有抓取工作在進行，請稍候", severity="warning")
            return
        self._run_substance_clear()

    @work(group="job", exclusive=True)
    async def _run_substance_clear(self) -> None:
        count = await asyncio.to_thread(pipeline.substance_count)
        confirmed = await self.push_screen_wait(
            ConfirmScreen(
                f"清空物質清單會刪除本機 {count:,} 個物質、所有分類報告，"
                f"以及暫存清單（{len(self._staged_ids):,} 筆），無法復原。確定嗎？"
            )
        )
        if not confirmed:
            self.log_event("已取消清空物質清單")
            return

        self._set_busy(True)
        try:
            summary = await asyncio.to_thread(pipeline.clear_substances)
        except Exception as error:
            message = describe_error(error)
            self.log_event(f"清空物質清單失敗：{message}", "error")
            self.notify(message, severity="error", title="清空失敗")
            return
        finally:
            self._set_busy(False)

        self._settings["substances_updated_at"] = None
        try:
            app_settings.save(self._settings)
        except OSError as error:
            self.log_event(f"儲存設定失敗：{describe_error(error)}", "error")
        self._auto_fetched.clear()
        self.log_event(
            f"已清空物質清單：刪除 {summary['substances_deleted']:,} 個物質、"
            f"{summary['classifications_deleted']:,} 份分類報告",
            "warning",
        )
        self._page = 0
        self._select(None)
        self._reload_substances()
        self._reload_staged()

    @work(group="job", exclusive=True)
    async def _run_export(self) -> None:
        """匯出整份暫存清單（不受篩選影響），用 industry 第一份報告，同舊介面。"""

        if self._busy:
            self.notify("還有抓取工作在進行，請稍候", severity="warning")
            return
        rml_ids = await asyncio.to_thread(pipeline.staged_rml_ids)
        if not rml_ids:
            self.notify("暫存清單是空的", severity="warning")
            return

        output: str | None = str(Path.cwd() / "output.xlsx")
        if dialogs.is_available(force=True):
            output = await asyncio.to_thread(
                dialogs.ask_save_file,
                title="選擇 Excel 輸出位置",
                initial_name="output.xlsx",
                force=True,
            )
            self.refresh(layout=True)
            if output is None:
                return

        self._set_busy(True)
        try:
            results = await asyncio.to_thread(
                pipeline.lookup, rml_ids, category_sources=CATEGORY_SOURCES
            )
            rows = pipeline.build_excel_rows(results)
            path = await asyncio.to_thread(pipeline.write_excel, rows, output)
            self.log_event(f"已匯出 {len(rml_ids)} 個物質：{path}", "success")
        except Exception as error:
            message = describe_error(error)
            self.log_event(f"匯出失敗：{message}", "error")
            self.notify(message, severity="error", title="匯出失敗")
        finally:
            self._set_busy(False)

    @on(Button.Pressed, "#export")
    def _on_export(self) -> None:
        self._run_export()

    @on(Button.Pressed, "#staged-clear")
    @work(group="staged-edit")
    async def _clear_staged(self) -> None:
        if not self._staged_ids:
            return
        confirmed = await self.push_screen_wait(
            ConfirmScreen(f"確定清空暫存清單（{len(self._staged_ids)} 個物質）？\n物質與分類資料不會被刪除。")
        )
        if not confirmed:
            return
        await asyncio.to_thread(pipeline.clear_staged)
        self._staged_ids.clear()
        self._reload_staged()

    # ---------------------------------------------------------- 單筆抓取

    @work(group="fetch")
    async def _fetch_substance(self, rml_id: str, *, auto: bool = False) -> None:
        """向 ECHA 抓一個物質的分類（F6 或選到沒有報告的物質時自動觸發）。

        自動抓取不鎖搜尋框與清單，抓的時候可以繼續瀏覽別的物質；
        切回來時依 _fetching 顯示載入中。
        """

        if self._busy:
            return
        self._fetching.add(rml_id)
        self._set_busy(True, lock_inputs=not auto)
        progress = self.query_one("#browse-progress")
        progress.display = True
        if rml_id == self._selected_rml_id:
            self._set_fetch_loading(True)
            self.query_one("#report-hint", Static).update("向 ECHA 取得分類報告…")
        if auto:
            self.log_event(f"本機沒有 {rml_id} 的分類報告，向 ECHA 取得…")
        try:
            await self._sync([rml_id], "browse")
        except Exception as error:
            message = describe_error(error)
            self.log_event(f"抓取 {rml_id} 失敗：{message}", "error")
            self.notify(message, severity="error", title="抓取失敗")
        finally:
            self._fetching.discard(rml_id)
            self._set_busy(False)
            progress.display = False
            if rml_id == self._selected_rml_id:
                self._set_fetch_loading(False)
        if rml_id == self._selected_rml_id:
            self._load_detail(rml_id)

    def _run_fetch_one(self) -> None:
        if self._selected_rml_id is None:
            return
        if self._busy:
            self.notify("還有抓取工作在進行，請稍候", severity="warning")
            return
        self._fetch_substance(self._selected_rml_id)

    @on(Button.Pressed, "#fetch-one")
    def _on_fetch_one(self) -> None:
        self._run_fetch_one()

    def action_fetch_one(self) -> None:
        self._run_fetch_one()


def run() -> int:
    pipeline.create_tables()
    ECHAApp().run()
    return 0


if __name__ == "__main__":
    raise SystemExit(run())
