<p align="center">
  <img src="./outlook_archiver/app_icon.png" alt="Outlook Archiver Icon" width="96" />
</p>

<h1 align="center">Outlook 附件自動分類歸檔工具（V1.3.1）</h1>

<p align="center">
  專為 <strong>Windows 桌面版 Classic Outlook</strong> 設計的 CAD 圖檔與來信附件自動分類歸檔工具
</p>

<p align="center">
  <a href="https://github.com/kw31304/cadfile/releases/latest"><strong>👉 前往 GitHub Releases 下載最新執行檔 (OutlookArchiver_V1.3.1.zip)</strong></a>
</p>

---

## 功能特色

- **Markdown 兩階段規則分類（`rules.md`）**
  - 第一階段依序比對 **主旨、寄件人、Email、附件檔名**（整封連動）；若皆未命中，第二階段再比對 **信件內文**。
  - 內建視覺化規則編輯器，支援新增、排序、刪除與即時搜尋。
- **日期時間批次資料夾與信件內容紀錄**
  - 依收件時間自動建立 `廠商名稱\YYYY-MM-DD_AMHHMM\` 子資料夾，同名檔案自動編號 `_1`、`_2` 不覆蓋。
  - 自動產生輕量 `_信件內容.html`，保留主旨、寄件人、附件清單、Yahoo Mail 快速搜尋連結與信件內文。
- **防重複下載與檔案指紋完整性檢查**
  - 以 SQLite `state.db` 記錄已處理信件與檔案 **SHA-256 指紋**。
  - 報表頁提供 **「🔍 檢查缺檔 / 變更」**：刪除缺檔可從 Outlook 自動補回原路徑；已被修改的圖檔則保留修改版，並於同資料夾另存 `_原始檔`（同步寫入資料庫與報表）。
- **已歸檔報表與智慧搜尋**
  - 支援廠商篩選、檔名/料號關鍵字與彈性數字日期時間（如 `10220240`、`10221440`、`單井 11200345`），切換分頁與搜尋前自動刷新最新紀錄。
- **系統列常駐 & 一鍵 Windows 自動排程**
  - 關閉主視窗自動縮至右下角系統列常駐；支援 `--auto` 靜默背景排程與 GUI 一鍵建立 / 移除 `OutlookAttachmentArchiver` 工作排程。
- **每日一檔日誌與來源區分**
  - 依日期產生 `logs\archiver_YYYY-MM-DD.log`，最多保留 **15 天**，每筆紀錄自動標記 `[排程自動]`、`[手動執行]` 或 `[手動補檔]`。
- **可攜式多使用者設定（`config.json`）**
  - 個人輸出根目錄、掃描天數與目標信箱皆存於同目錄 `config.json`，同事各自下載免安裝 Python 即可直接使用。

---

## 系統需求

- **作業系統**：Windows 10 / Windows 11
- **郵件軟體**：Microsoft **Classic Outlook**（傳統桌面版 `OUTLOOK.EXE`）
  > ⚠️ 不支援 Windows「新版 Outlook（Outlook new / `olk.exe`）」，因新版不提供本機 COM 自動化介面。

---

## 同事快速下載與使用

1. 前往 [**Releases 頁面**](https://github.com/kw31304/cadfile/releases/latest) 下載 **`OutlookArchiver_V1.3.1.zip`**。
2. 解壓縮至本機任意資料夾（例如 `D:\OutlookArchiver\`），雙擊執行 **`OutlookArchiver_V1.3.1.exe`**。
3. 確認「輸出根目錄」與「分類規則設定 (`rules.md`)」，建議先執行 **模擬測試 (Dry-Run)** 確認分類結果無誤後，再開始正式歸檔或設定 **⏰ 自動排程**。

詳細操作與常見問題請參閱：[`outlook_archiver/README.md`](./outlook_archiver/README.md)

---

## 專案目錄結構

```text
.
├── README.md                          # GitHub 專案首頁說明
└── outlook_archiver/
    ├── README.md                      # 同事端完整操作手冊（隨 Release 壓縮包附帶）
    ├── SPEC.md                        # 系統架構與規格說明
    ├── outlook_archiver.py            # 核心引擎（COM 連線、規則比對、指紋驗證與日誌輪替）
    ├── outlook_archiver_gui.py        # PySide6 視覺介面（執行監控、規則編輯、報表、系統匣與排程設定）
    ├── rules.example.md               # 分類規則範本檔
    ├── test_outlook_archiver.py       # 單元與整合測試（15 項測試案例）
    ├── build_exe.bat                  # PyInstaller 單檔打包腳本
    ├── run_gui.bat / run_archiver.bat # 本機 Python 環境啟動腳本
    ├── version_info.txt               # Windows EXE 版本中繼資料
    └── app_icon.*                     # 應用程式圖示素材（SVG / PNG / ICO）
```

---

## 開發與測試（Python 原始碼環境）

```bat
cd outlook_archiver
.venv\Scripts\python.exe -X utf8 -m unittest -v test_outlook_archiver.py
run_gui.bat
```

重新打包獨立執行檔請執行：

```bat
cd outlook_archiver
build_exe.bat
```
