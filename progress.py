"""同步流程的進度回報介面。

pipeline 只透過 ProgressReporter 回報進度，實際怎麼呈現由呼叫端決定：
CLI 用 TqdmReporter（維持原本的巢狀進度條），GUI 用 Textual 的 ProgressBar，
測試與函式庫用途則用預設的 NullReporter 保持安靜。
"""

from __future__ import annotations

from typing import Protocol


class ProgressReporter(Protocol):
    """pipeline 回報進度的最小介面。"""

    def message(self, text: str) -> None:
        """顯示一行不屬於任何進度條的訊息。"""

    def open(self, key: str, *, description: str, total: int) -> None:
        """建立名為 key 的進度條。"""

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        """推進進度，並可更新標題或右側細節。"""

    def close(self, key: str) -> None:
        """關閉名為 key 的進度條。"""


class NullReporter:
    """預設實作：完全不輸出。"""

    def message(self, text: str) -> None:
        pass

    def open(self, key: str, *, description: str, total: int) -> None:
        pass

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        pass

    def close(self, key: str) -> None:
        pass


class TqdmReporter:
    """CLI 實作：維持原本的雙層 tqdm 進度條外觀。"""

    #: key 對應 tqdm 的 position 與是否在結束後留下痕跡
    _LAYOUT = {
        "search": (1, True),
        "substances": (1, True),
        "details": (2, False),
        "rows": (2, False),
    }
    #: 沒有可數的進度（下載、解析檔案），CLI 不畫進度條。
    _SILENT = {"download", "parse", "commit"}

    def __init__(self) -> None:
        import tqdm

        self._tqdm = tqdm
        self._bars: dict[str, object] = {}

    def message(self, text: str) -> None:
        self._tqdm.tqdm.write(text)

    def open(self, key: str, *, description: str, total: int) -> None:
        self.close(key)
        if key in self._SILENT:
            return
        position, leave = self._LAYOUT.get(key, (None, True))
        self._bars[key] = self._tqdm.tqdm(
            total=total,
            desc=description,
            unit="項",
            dynamic_ncols=True,
            position=position,
            leave=leave,
        )

    def update(
        self,
        key: str,
        *,
        advance: int = 0,
        description: str | None = None,
        detail: str | None = None,
    ) -> None:
        bar = self._bars.get(key)
        if bar is None:
            return
        # 先不刷新地改好文字，再讓 update() 一次畫出來；分兩次刷新會出現
        # 「描述已經是 4/4、條子還在 3/4」這種錯格的中間幀。
        if description is not None:
            bar.set_description(description, refresh=False)
        if detail is not None:
            bar.set_postfix_str(detail, refresh=False)
        if advance:
            bar.update(advance)
        elif description is not None or detail is not None:
            bar.refresh()

    def close(self, key: str) -> None:
        bar = self._bars.pop(key, None)
        if bar is not None:
            bar.close()
