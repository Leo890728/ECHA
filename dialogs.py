"""Windows 原生檔案選擇對話框。

透過 ctypes 呼叫 comdlg32 的 GetOpenFileNameW / GetSaveFileNameW，
不引入額外套件，也不需要 tkinter（ECHA.spec 已將其排除）。

在非 Windows、非互動（輸出被導向）或設定 ECHA_NO_DIALOG 時一律停用，
確保腳本與排程不會因為跳出視窗而卡住。
"""

from __future__ import annotations

import os
import sys

TEXT_FILTER = "文字檔 (*.txt)\0*.txt\0所有檔案 (*.*)\0*.*\0"
EXCEL_FILTER = "Excel 活頁簿 (*.xlsx)\0*.xlsx\0所有檔案 (*.*)\0*.*\0"

_OFN_OVERWRITEPROMPT = 0x00000002
_OFN_HIDEREADONLY = 0x00000004
_OFN_NOCHANGEDIR = 0x00000008
_OFN_ALLOWMULTISELECT = 0x00000200
_OFN_PATHMUSTEXIST = 0x00000800
_OFN_FILEMUSTEXIST = 0x00001000
_OFN_EXPLORER = 0x00080000

_MAX_BUFFER = 32768


def is_available(*, force: bool = False) -> bool:
    """對話框只在 Windows 的互動終端機中啟用。

    force=True 用於 GUI：Textual 會接管 sys.stdout 讓 isatty() 失真，
    但既然人已經在操作 GUI，互動性本來就成立。
    """

    if sys.platform != "win32":
        return False
    if os.environ.get("ECHA_NO_DIALOG"):
        return False
    if force:
        return True
    try:
        return sys.stdin.isatty() and sys.stdout.isatty()
    except (AttributeError, ValueError):
        return False


if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    class _OPENFILENAMEW(ctypes.Structure):
        _fields_ = [
            ("lStructSize", wintypes.DWORD),
            ("hwndOwner", wintypes.HWND),
            ("hInstance", wintypes.HINSTANCE),
            ("lpstrFilter", wintypes.LPCWSTR),
            ("lpstrCustomFilter", wintypes.LPWSTR),
            ("nMaxCustFilter", wintypes.DWORD),
            ("nFilterIndex", wintypes.DWORD),
            ("lpstrFile", wintypes.LPWSTR),
            ("nMaxFile", wintypes.DWORD),
            ("lpstrFileTitle", wintypes.LPWSTR),
            ("nMaxFileTitle", wintypes.DWORD),
            ("lpstrInitialDir", wintypes.LPCWSTR),
            ("lpstrTitle", wintypes.LPCWSTR),
            ("Flags", wintypes.DWORD),
            ("nFileOffset", wintypes.WORD),
            ("nFileExtension", wintypes.WORD),
            ("lpstrDefExt", wintypes.LPCWSTR),
            ("lCustData", wintypes.LPARAM),
            ("lpfnHook", wintypes.LPVOID),
            ("lpTemplateName", wintypes.LPCWSTR),
            ("pvReserved", wintypes.LPVOID),
            ("dwReserved", wintypes.DWORD),
            ("FlagsEx", wintypes.DWORD),
        ]

    def _ensure_com() -> None:
        """對話框的 shell 元件需要 COM；已初始化時的錯誤可忽略。"""

        try:
            ctypes.windll.ole32.CoInitializeEx(None, 0x2)  # APARTMENTTHREADED
        except OSError:
            pass

    def _console_window() -> int:
        """取得主控台視窗，讓對話框以它為父視窗而不會被蓋住。"""

        try:
            return ctypes.windll.kernel32.GetConsoleWindow() or 0
        except OSError:
            return 0

    def _build_struct(
        *,
        title: str,
        file_filter: str,
        initial_name: str,
        flags: int,
        default_extension: str | None,
    ) -> tuple[_OPENFILENAMEW, ctypes.Array]:
        file_buffer = ctypes.create_unicode_buffer(initial_name, _MAX_BUFFER)
        filter_buffer = ctypes.create_unicode_buffer(file_filter)

        options = _OPENFILENAMEW()
        options.lStructSize = ctypes.sizeof(_OPENFILENAMEW)
        options.hwndOwner = _console_window()
        options.lpstrFilter = ctypes.cast(filter_buffer, wintypes.LPCWSTR)
        options.nFilterIndex = 1
        options.lpstrFile = ctypes.cast(file_buffer, wintypes.LPWSTR)
        options.nMaxFile = _MAX_BUFFER
        options.lpstrTitle = title
        options.Flags = flags
        options.lpstrDefExt = default_extension
        return options, file_buffer

    def _split_selection(buffer: ctypes.Array) -> list[str]:
        parts = [part for part in buffer[:].split("\0") if part]
        if len(parts) <= 1:
            return parts
        directory, *names = parts
        return [os.path.join(directory, name) for name in names]

else:  # pragma: no cover - 只在非 Windows 匯入時使用

    def _ensure_com() -> None:
        pass

    def _build_struct(**_kwargs):
        raise OSError("檔案對話框僅支援 Windows")

    def _split_selection(_buffer):
        return []


def ask_open_files(
    *,
    title: str = "選擇檔案",
    file_filter: str = TEXT_FILTER,
    multiple: bool = False,
    force: bool = False,
) -> list[str]:
    """開啟「開啟舊檔」對話框；使用者取消或失敗時回傳空清單。"""

    if not is_available(force=force):
        return []

    flags = (
        _OFN_EXPLORER
        | _OFN_HIDEREADONLY
        | _OFN_NOCHANGEDIR
        | _OFN_PATHMUSTEXIST
        | _OFN_FILEMUSTEXIST
    )
    if multiple:
        flags |= _OFN_ALLOWMULTISELECT

    try:
        _ensure_com()
        options, file_buffer = _build_struct(
            title=title,
            file_filter=file_filter,
            initial_name="",
            flags=flags,
            default_extension=None,
        )
        if not ctypes.windll.comdlg32.GetOpenFileNameW(ctypes.byref(options)):
            return []
    except OSError:
        return []

    return _split_selection(file_buffer)


def ask_open_file(
    *,
    title: str = "選擇檔案",
    file_filter: str = TEXT_FILTER,
    force: bool = False,
) -> str | None:
    """開啟單選的「開啟舊檔」對話框。"""

    selection = ask_open_files(title=title, file_filter=file_filter, force=force)
    return selection[0] if selection else None


def ask_save_file(
    *,
    title: str = "另存新檔",
    file_filter: str = EXCEL_FILTER,
    initial_name: str = "",
    default_extension: str = "xlsx",
    force: bool = False,
) -> str | None:
    """開啟「另存新檔」對話框；使用者取消或失敗時回傳 None。"""

    if not is_available(force=force):
        return None

    try:
        _ensure_com()
        options, file_buffer = _build_struct(
            title=title,
            file_filter=file_filter,
            initial_name=initial_name,
            flags=(
                _OFN_EXPLORER
                | _OFN_HIDEREADONLY
                | _OFN_NOCHANGEDIR
                | _OFN_PATHMUSTEXIST
                | _OFN_OVERWRITEPROMPT
            ),
            default_extension=default_extension,
        )
        if not ctypes.windll.comdlg32.GetSaveFileNameW(ctypes.byref(options)):
            return None
    except OSError:
        return None

    return file_buffer.value or None
