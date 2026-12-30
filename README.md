# 南化水庫防汛檢討報告自動化管線 (`auto_report`)

將南化水庫豪雨/颱風事件從 **資料下載 → 數據彙整 → 全圖表繪製 → Word/PDF 報告產出** 一鍵自動化，取代傳統人工貼上 Excel、Grapher/Surfer 繪圖與手動改 Word 數字的流程。

---

## 目錄結構

```text
auto_report/
├── config.py             # 事件日期、測站座標、徐昇式權重、簡報時刻設定
├── etl.py                # 模組 2：解析水庫運轉/雨量/水位/濁度/含砂 XML 與 CODIS CSV，產出 output.csv
├── charts.py             # 模組 3：以 matplotlib + scipy 繪製圖 1-2, 2-1, 2-2, 3-1, 3-2, 3-3~3-8
├── stats.py              # 統計引擎：計算蓄水變化、放水體積、NSE 效率係數等並輸出 event_summary.json
├── pptx_extract.py       # 從第 1~6 報簡報 (.pptx) 自動擷取圖 3-10~3-15
├── build_template.py     # 由 base_report.docx 建立 Jinja2 Word 範本 (report_template.docx)
├── report_builder.py     # 模組 4：以 docxtpl 套版產出 .docx 並透過 Word COM 匯出 .pdf
├── run_all.py            # 模組 2 -> 3 -> 4 單一執行入口
├── crawler/              # 模組 1：三大網站自動下載爬蟲與統一 CLI
│   ├── wrasb_forecast.py # 南區水資源分署庫區預報雨量 (QPESUMS_WRF)
│   ├── nanhua_web.py     # 南化水庫多功能預警資訊管理系統 (運轉/雨量/水位/濁度/10分鐘報表)
│   ├── codis_rain.py     # 中央氣象署 CODIS 4 站逐日觀測 CSV
│   └── cli.py            # CLI 入口 (`python -m auto_report.crawler`)
├── templates/            # Word 範本目錄 (`base_report.docx`, `report_template.docx`)
├── tests/                # 單元測試
└── .env.example          # 南化預警系統帳密環境變數範本
```

---

## 1. 首次環境設定

在事件資料夾（`auto_report/` 的上一層目錄）開啟 PowerShell：

```powershell
python -m venv auto_report\.venv
auto_report\.venv\Scripts\pip.exe install -r auto_report\requirements.txt
```

建立本機 `.env`（**不會被 Git 上傳**）並填入南化水庫多功能預警資訊管理系統帳密：

```powershell
Copy-Item auto_report\.env.example auto_report\.env
# 編輯 auto_report\.env，填入 NANHUA_USER 與 NANHUA_PASS
```

---

## 2. 模組 1：自動下載三大網站資料

先執行 `--dry-run` 測試三個網站連線與表單狀態：

```powershell
auto_report\.venv\Scripts\python.exe -m auto_report.crawler --start 2026-08-21 --end 2026-08-26 --out auto_report\output\crawler_test --dry-run
```

實際下載全部資料（或指定 `--sources wrasb,nanhua,codis`）：

```powershell
auto_report\.venv\Scripts\python.exe -m auto_report.crawler --start 2026-08-21 --end 2026-08-26 --out 2.資料
```

---

## 3. 模組 2～4：一鍵產出數據、全部圖表與 Word/PDF 報告

### 方式 A：滑鼠雙擊（最簡單）
直接點兩下 `auto_report\點兩下產報告.bat`：
- 若為新電腦首次執行，會自動建立 `.venv` 並安裝套件。
- 畫面會顯示從 `2.資料/水庫運轉/` 自動偵測到的事件起迄日期（直接按 **Enter** 即可沿用，或自行輸入 `YYYY-MM-DD` 覆寫）。
- 完成後自動開啟 `auto_report/output/` 資料夾。

### 方式 B：PowerShell 指令
確認 `2.資料/`、`3.tank_model/`、`4.諮詢簡報歷程/`、`5.繪圖/` 資料就緒後執行：

```powershell
# 自動偵測 2.資料/水庫運轉/ 日期區間
auto_report\.venv\Scripts\python.exe auto_report\run_all.py

# 或手動指定起迄日期
auto_report\.venv\Scripts\python.exe auto_report\run_all.py --start 2026-08-21 --end 2026-08-26
```

### 資料區間如何界定？
1. **預設自動偵測**：掃描 `2.資料/水庫運轉/南化水庫運轉日報表_YYYY年MM月DD日.xls` 的檔名日期，自動取最早～最晚日期（每一日皆擷取 `1～24 時`，即起始日 `01:00` 至結束日隔天 `00:00`）。
2. **手動指定**：執行 `.bat` 時輸入自訂日期，或加上 `--start` / `--end` 參數覆寫。
3. **備援預設值**：若找不到日報表，才退回 `config.py` 的 `EVENT_START` / `EVENT_END`。

輸出結果位於 `auto_report/output/`：
- `output.csv`、`coordinates.dat`（標準化水庫運轉與測站雨量數據）
- `event_summary.json`（事件統計摘要）
- `figures/fig1_2.png` ～ `fig3_15.png`（全數 300 DPI 圖表）
- `防汛檢討報告_自動產出.docx` 與 `防汛檢討報告_自動產出.pdf`

---

## 4. 下次新事件只需修改的地方

1. 修改 `auto_report/config.py` 中的 `EVENT_START`、`EVENT_END` 與 `BRIEFING_CASES`。
2. 將新事件下載的原始檔案放入 `2.資料/`（或直接用模組 1 抓到 `2.資料/`）、簡報放入 `4.諮詢簡報歷程/`。
3. 執行 `auto_report\.venv\Scripts\python.exe auto_report\run_all.py`。
4. 報告內僅「圖 1-1（氣象署總雨量）」與「圖 3-16（固定 SOP 流程圖）」維持靜態插圖，若有新事件可於產出之 `.docx` 中替換圖 1-1。
