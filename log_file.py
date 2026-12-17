"""GUI 記錄寫到資料庫旁的 echa.log（與 settings.json 同一個資料夾）。

一則一行：「2026-12-17 13:49:57 ERROR 訊息」，明細以縮排接在下面。
超過 LOG_MAX_BYTES 時改名成 echa.log.1（只留一份舊檔）再重新開始。
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import api

LOG_MAX_BYTES = 1_000_000

LEVEL_NAMES = {
    "info": "INFO",
    "success": "OK",
    "warning": "WARN",
    "error": "ERROR",
}


def log_path() -> Path:
    return Path(api.engine.url.database).resolve().parent / "echa.log"


def format_entry(
    time: datetime, level: str, text: str, details: tuple[str, ...] | list[str] = ()
) -> str:
    lines = [f"{time:%Y-%m-%d %H:%M:%S} {LEVEL_NAMES.get(level, level.upper()):<5} {text}"]
    lines.extend(f"    {detail}" for detail in details)
    return "\n".join(lines) + "\n"


def append(
    time: datetime,
    level: str,
    text: str,
    details: tuple[str, ...] | list[str] = (),
    *,
    path: Path | None = None,
) -> None:
    """寫一則記錄；寫不進去（唯讀、被鎖住）就算了，不影響畫面。"""

    target = path or log_path()
    try:
        if target.exists() and target.stat().st_size > LOG_MAX_BYTES:
            target.replace(target.with_name(target.name + ".1"))
        with target.open("a", encoding="utf-8") as handle:
            handle.write(format_entry(time, level, text, details))
    except OSError:
        pass
