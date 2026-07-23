# ECHA C&L Inventory CLI

用命令列查詢與同步 ECHA C&L Inventory 的物質分類、危害聲明及 GHS 圖示，並可匯出 Excel。

## Windows 執行檔

可從 GitHub Releases 下載單檔 `ECHA.exe`。首次執行後，資料庫會儲存在：

```text
%LOCALAPPDATA%\ECHA\database.db
```

## 常用指令

```powershell
ECHA.exe substance update
ECHA.exe classification sync 71-43-2
ECHA.exe show 71-43-2
ECHA.exe export 71-43-2 --output output.xlsx
```

使用 `ECHA.exe --help` 查看完整參數。

## 從原始碼執行

本專案需要 Python 3.12 與 [uv](https://docs.astral.sh/uv/)：

```powershell
uv sync
uv run python echa.py --help
```

## 建立 Windows EXE

```powershell
uv run --isolated --no-project --python 3.12 `
  --with-requirements requirement.txt `
  --with pyinstaller `
  pyinstaller --noconfirm --clean ECHA.spec
```

成品會建立於 `dist\ECHA.exe`。
