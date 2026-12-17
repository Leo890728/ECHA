"""使用者設定（存在資料庫旁的 settings.json）。

開發時與 database.db 同一個資料夾；打包成 exe 時在 %LOCALAPPDATA%\\ECHA。
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import api

#: hazard_language：危害聲明顯示語言，"zh"（繁體中文）或 "en"（ECHA 原文）。
#: substances_updated_at：上次從 ECHA 更新物質清單的時間（ISO 8601），沒更新過為 None。
DEFAULTS: dict[str, Any] = {
    "hazard_language": "zh",
    "substances_updated_at": None,
}


def settings_path() -> Path:
    return Path(api.engine.url.database).resolve().parent / "settings.json"


def load() -> dict[str, Any]:
    values = dict(DEFAULTS)
    try:
        stored = json.loads(settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return values
    if isinstance(stored, dict):
        values.update({key: stored[key] for key in DEFAULTS if key in stored})
    return values


def save(values: dict[str, Any]) -> None:
    data = {key: values.get(key, default) for key, default in DEFAULTS.items()}
    settings_path().write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )
