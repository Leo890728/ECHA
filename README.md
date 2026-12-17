# ECHA C&L Inventory

查詢與同步 ECHA C&L Inventory 的物質分類、危害聲明及 GHS 圖示，並可匯出 Excel。

## Windows 執行檔

分成兩個獨立的單檔執行檔，可從 GitHub Releases 下載：

| 執行檔 | 用途 |
| --- | --- |
| `ECHA-CLI.exe` | 命令列，適合腳本、排程與批次作業 |
| `ECHA-GUI.exe` | 全螢幕介面，雙擊即可開啟 |

兩者共用同一個資料庫，首次執行後會儲存在：

```text
%LOCALAPPDATA%\ECHA\database.db
```

## ECHA CLI

```powershell
ECHA-CLI.exe substance update
ECHA-CLI.exe classification sync 71-43-2
ECHA-CLI.exe show 71-43-2
ECHA-CLI.exe export 71-43-2 --output output.xlsx
```

使用 `ECHA-CLI.exe --help` 查看完整參數。

## ECHA GUI

雙擊 `ECHA-GUI.exe`，或在終端機執行：

```powershell
ECHA-GUI.exe
```

分成兩個分頁。介面固定使用 `industry` 來源；要換來源或一次要多個來源請用
CLI 的 `--category-source`。

**分類查詢** —— 主流程。貼上或匯入一批識別碼，按「抓取分類」一次取得結果：
本機已經有的直接顯示，缺的才向 ECHA 要。確認結果後再匯出 Excel。

| 按鍵 | 動作 |
| --- | --- |
| `F5` / Enter | 抓取分類（本機有就用本機，缺的才連網） |
| `F7` | 匯出 .xlsx 到「輸出」欄位的路徑 |
| `Ctrl+Q` | 離開 |

不勾「全部重抓」時只會向 ECHA 補本機缺少的識別碼，已經有資料的直接顯示；
勾起來則忽略本機資料整批重抓。

介面只抓每個物質 **第一份** 分類報告（依 ECHA 的 `display_order`），因為匯出
本來就只用第一份 —— 多抓的每一份都要多兩個請求（危害聲明 + GHS 圖示）卻用不到。
多數物質在 ECHA 上本來就只有一份，但少數（例如苯）有十幾份，差距就很明顯。

要保留全部報告請改用 CLI，它預設抓全部：

```powershell
ECHA-CLI.exe cls sync 71-43-2                      # 抓全部
ECHA-CLI.exe cls sync 71-43-2 --max-reports 1      # 只抓第一份（同介面行為）
ECHA-CLI.exe export 71-43-2 --all-reports          # 匯出每一份
```

注意抓取會先清掉該物質既有的分類再寫入，所以用介面重抓一個原本存有多份報告的
物質，資料庫裡只會剩第一份。

**物質清單** —— 瀏覽與維護。分頁瀏覽資料庫裡的物質（每頁 100 筆），可用名稱、
CAS No.、EC No. 或 RML ID 的片段搜尋。點選一筆會在下方顯示它的分類清單，
「分類」欄顯示該物質已存幾份報告。這個分頁上還有：

- **抓取此物質的分類** — 在物質清單下方，只抓選中的那一筆。
  抓取進度顯示在「分類清單」標題列的最右側
- **更新物質清單** — 從 ECHA 重新下載完整清單（等同 `sub update`）
- **清空物質清單** — 連帶刪除所有分類資料，會先跳確認視窗（等同 `sub clear --yes`）

「匯入檔案…」與「瀏覽…」會開啟 Windows 內建的檔案選擇器。
建議在 Windows Terminal 中執行以獲得完整的滑鼠與配色支援。

## 用滑鼠選檔案

在 Windows 主控台中直接執行，`--file` 與 `--output` 會改用系統內建的檔案選擇器：

```powershell
ECHA-CLI.exe show --file                 # 跳出「開啟舊檔」挑識別碼清單
ECHA-CLI.exe export --file               # 輸入、輸出各跳一次對話框
ECHA-CLI.exe cls sync 71-43-2 --output-excel
```

`show` / `export` / `cls sync` 若完全沒給識別碼，也會直接跳出選擇器。

輸出被導向檔案或管線時（例如 `ECHA-CLI.exe show 71-43-2 --json > out.json`）會自動
停用對話框，維持原本的錯誤訊息與 exit code，不影響腳本與排程。要強制關閉可加
`--no-dialog` 或設定環境變數 `ECHA_NO_DIALOG=1`。

## 從原始碼執行

本專案需要 Python 3.12 與 [uv](https://docs.astral.sh/uv/)：

```powershell
uv sync
uv run python echa.py --help   # CLI
uv run python gui.py           # GUI
```

## 建立 Windows EXE

```powershell
uv run --isolated --no-project --python 3.12 `
  --with-requirements requirement.txt `
  --with pyinstaller `
  pyinstaller --noconfirm --clean ECHA.spec
```

成品會建立於 `dist\ECHA-CLI.exe` 與 `dist\ECHA-GUI.exe`。
