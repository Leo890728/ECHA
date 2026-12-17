"""把例外與 pipeline 的錯誤紀錄轉成給人看的中文。

pipeline 的錯誤紀錄（_error_record）長這樣：
{"stage": "classifications", "error": "ReadTimeout: ...", "identifier": "71-43-2",
 "rml_id": "100.000.685", "category_source": "industry", ...}
error 已經是「例外類別名稱: 訊息」的字串，所以這裡兩種輸入都要能處理。
"""

from __future__ import annotations

import re
from typing import Any

STAGE_LABELS = {
    "search_substance": "搜尋物質",
    "identity": "識別資訊",
    "classifications": "分類報告",
    "hazard_statements": "危害聲明",
    "ghs_pictograms": "GHS 圖示",
}

SOURCE_LABELS = {"harmonized": "調和", "industry": "業界"}

#: httpx.HTTPStatusError 的訊息：Client error '404 Not Found' for url '...'
_STATUS_PATTERN = re.compile(r"'(\d{3}) ")

_MAX_LENGTH = 120


def _status_text(status: int) -> str:
    if status == 404:
        return "ECHA 查無資料（404）"
    if status == 429:
        return "請求太頻繁，ECHA 暫時拒絕（429），請稍後再試"
    if status in (401, 403):
        return f"ECHA 拒絕存取（{status}）"
    if status >= 500:
        return f"ECHA 伺服器錯誤（{status}），請稍後再試"
    return f"ECHA 回應錯誤（{status}）"


def describe_error(error: BaseException | str) -> str:
    """一句話說明錯誤；認不得的就保留原訊息的第一行。"""

    status: int | None = None
    if isinstance(error, BaseException):
        name, message = type(error).__name__, str(error)
        response = getattr(error, "response", None)
        status = getattr(response, "status_code", None)
    else:
        name, separator, message = str(error).partition(": ")
        if not separator:
            name, message = "", str(error)

    if not isinstance(status, int):
        match = _STATUS_PATTERN.search(message) if name == "HTTPStatusError" else None
        status = int(match.group(1)) if match else None
    if status is not None:
        return _status_text(status)

    if "Timeout" in name:
        return "連線逾時，請檢查網路或稍後再試"
    if name in ("ConnectError", "ConnectTimeout"):
        return "無法連線到 ECHA，請檢查網路"
    if name in ("ReadError", "WriteError", "RemoteProtocolError", "NetworkError"):
        return "連線中斷，請稍後再試"
    if name == "JSONDecodeError":
        return "ECHA 回傳的資料格式不正確"
    if name == "OperationalError" and "locked" in message:
        return "資料庫忙碌中（可能有其他程式開著同一個資料庫）"

    first_line = (message.strip().splitlines() or [name or "未知錯誤"])[0]
    if len(first_line) > _MAX_LENGTH:
        first_line = first_line[: _MAX_LENGTH - 1] + "…"
    return first_line


def describe_error_record(record: dict[str, Any]) -> str:
    """71-43-2・業界分類報告：連線逾時，請檢查網路或稍後再試"""

    subject = record.get("identifier") or record.get("rml_id") or "?"
    stage = record.get("stage", "")
    what = STAGE_LABELS.get(stage, stage)
    source = SOURCE_LABELS.get(record.get("category_source", ""), "")
    if source and stage == "classifications":
        what = f"{source}{what}"
    elif source:
        what = f"{source}報告的{what}"
    return f"{subject}・{what}：{describe_error(record.get('error', ''))}"
