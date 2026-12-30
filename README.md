<div align="center">

# 🌊 南化水庫防汛檢討報告自動化管線

**豪雨／颱風事件從資料下載、數據彙整、全圖表繪製到 Word／PDF 報告一鍵產出**

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white)
![ETL](https://img.shields.io/badge/ETL-Data%20Pipeline-0f766e?style=flat-square)
![Report Automation](https://img.shields.io/badge/Report-Word%20%2F%20PDF-2b579a?style=flat-square)

</div>

---

## ✨ 功能特色

- **一鍵產報告**：雙擊啟動檔即可完成資料下載、彙整、圖表繪製與 Word／PDF 報告產出
- **自動偵測區間**：自動辨識日報表日期區間，缺少的區間自動補抓
- **使用區與程式區分離**：操作介面、範本與產出報告集中在使用區，核心程式與測試放在 `src/`
- **完整產出包**：每份報告附 Word、PDF、CSV、事件摘要 JSON 與圖表資料夾

## 🛠️ 技術棧

Python · ETL／爬蟲 · 圖表繪製 · Word／PDF 報告生成 · PowerShell 啟動腳本 · 單元測試

---

---

## 目錄結構（使用區 vs. 程式區）

```text
auto_report/
├── 點兩下產報告.bat          # 【使用區】滑鼠雙擊即可啟動
├── 產出報告/                 # 【使用區】每次產出的獨立報告資料夾 <開始日>_<結束日>/
├── templates/                # 【使用區】Word 報告範本 (base_report.docx, report_template.docx)
├── .env / .env.example       # 【使用區】南化系統帳密 (.env 不進 Git)
├── README.md                 # 【使用區】操作說明
├── requirements.txt          # Python 套件清單
├── .gitignore
└── src/                      # 【程式區】所有程式碼與測試
    ├── run_report.ps1        # PowerShell 啟動腳本
    ├── tests/                # 單元測試
    └── auto_report/          # 核心 Python 套件 (etl, charts, stats, report_builder, crawler...)
```

---

## 使用方式

### 1. 首次設定（換新電腦時才需執行）
1. 複製 `auto_report\.env.example` 改名為 `auto_report\.env`，填入 `NANHUA_USER` 與 `NANHUA_PASS`。
2. 直接點兩下 `auto_report\點兩下產報告.bat`，系統會自動建立 `.venv` 並安裝套件。

### 2. 日常產報告（滑鼠雙擊）
1. 點兩下 `auto_report\點兩下產報告.bat`。
2. 視窗顯示自動從 `2.資料\水庫運轉\` 偵測的日期區間：
   - **直接按 Enter**：使用偵測區間產報告。
   - **輸入自訂起迄日（`YYYY-MM-DD`）**：若 `2.資料\` 缺少該區間日報表，程式會自動透過模組 1 補抓，再產出報告。
3. 完成後自動開啟專屬資料夾：`auto_report\產出報告\<開始日>_<結束日>\`（內含 `防汛檢討報告_<起>_<迄>.docx`、`.pdf`、`output.csv`、`event_summary.json`、`figures\`）。

### 3. 進階指令（PowerShell）
```powershell
$env:PYTHONPATH = "auto_report\src"

# 單元測試
auto_report\.venv\Scripts\python.exe -m unittest discover -s auto_report\src\tests -v

# 手動執行模組 1 爬蟲
auto_report\.venv\Scripts\python.exe -m auto_report.crawler --start 2026-08-21 --end 2026-08-26 --out 2.資料

# 手動執行完整報告管線
auto_report\.venv\Scripts\python.exe -m auto_report.run_all --start 2026-08-21 --end 2026-08-26
```
