# ECHA C&L Inventory

查詢與同步 ECHA C&L Inventory 的物質分類、危害聲明及 GHS 圖示，並可匯出 Excel。

![ECHA GUI：物質清單、Identity 與分類報告、危害卡片](docs/images/gui-main.png)

## Windows 執行檔

分成兩個獨立的單檔執行檔，可從 [GitHub Releases](https://github.com/Leo890728/ECHA/releases/latest) 下載：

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

版面仿 ECHA CHEM 的物質頁，分成三欄（截圖見本頁最上方）：

- **左欄** —— 兩個分頁
  - **物質清單**：分頁瀏覽本機資料庫的物質，打字即時搜尋名稱、CAS No.、EC No.
    或 RML ID；按 Enter 或「查 ECHA」改查線上（也找得到只在 C&L Inventory、
    沒有 REACH 註冊的物質，查到的會存進本機）。
  - **暫存清單**：要整理、匯出的物質。可篩選；「匯入…」貼上或載入一批識別碼，
    本機沒有的會向 ECHA 取得，過程顯示步驟與進度；「匯出 Excel」匯出整份清單；
    `Delete` 移出選取的物質。清單存在資料庫，下次開啟還在。
- **中欄 Identity** —— 名稱、EC / CAS / RML ID、分子式、IUPAC 名稱、InChI、SMILES，
  以及這個物質的分類報告清單（調和分類排前面，接著業界自行分類）。右上角
  「＋ 加入暫存」／「－ 移出暫存」。
- **右欄危害卡片** —— 目前選的那份報告的警示語、結構圖、GHS 圖示與危害聲明。

![暫存清單：篩選、匯入、匯出 Excel](docs/images/gui-staged.png)

選到本機沒有分類報告的物質會自動向 ECHA 抓取；要重抓按 `F6`。報告的摘要
一次全抓，危害聲明與 GHS 圖示等細節在切換到那份報告時才補抓。

| 按鍵 | 動作 |
| --- | --- |
| `[` / `]` | 上一份／下一份分類報告 |
| `F5` | 匯入識別碼到暫存清單 |
| `F6` | 向 ECHA 重抓目前的物質 |
| `F2` | 設定（危害聲明語言；危險操作：清空物質清單） |
| `F8` | 記錄（只看警告與錯誤、複製或重新匯入有問題的識別碼） |
| `Ctrl+P` | 選單（也可點左上角 ☰）：更新物質清單、清空物質清單… |
| `Ctrl+Q` | 離開 |

![左上角選單（Ctrl+P）：更新物質清單，說明附本機筆數與更新時間](docs/images/gui-menu.png)

危害聲明預設顯示繁體中文（依《危害性化學品標示及通識規則》附表一，環境危害
等附表未收錄的代碼依 GHS 對照表；EUH 系列沒有中文，顯示英文），可在 `F2` 改成
ECHA 原文。

底部狀態列顯示最新一則訊息與未讀的警告／錯誤數；完整記錄同時寫到資料庫旁的
`echa.log`（超過 1 MB 會換成 `echa.log.1`）。設定存在同一個資料夾的
`settings.json`。

Excel 匯出與 CLI 的 `export` 相同，只用每個物質 industry 來源的第一份報告。
要匯出每一份請用 CLI：

```powershell
ECHA-CLI.exe export 71-43-2 --all-reports
```

GHS 圖示與結構圖在支援 Sixel 的終端機（例如 Windows Terminal 1.22 以上）會顯示
實際圖片，其他終端機以半格字元近似。建議在 Windows Terminal 中執行以獲得完整的
滑鼠與配色支援。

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
