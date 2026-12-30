@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

cd /d "%~dp0.."

echo ========================================================
echo   南化水庫防汛檢討報告 - 一鍵產出工具
echo ========================================================
echo.

if not exist "auto_report\.venv\Scripts\python.exe" (
    echo [初始化] 找不到虛擬環境，正在建立 auto_report\.venv 並安裝套件...
    python -m venv auto_report\.venv
    if errorlevel 1 (
        echo [錯誤] 建立虛擬環境失敗，請確認已安裝 Python。
        pause
        exit /b 1
    )
    auto_report\.venv\Scripts\pip.exe install -r auto_report\requirements.txt
    if errorlevel 1 (
        echo [錯誤] 安裝套件失敗。
        pause
        exit /b 1
    )
)

for /f "delims=" %%i in ('auto_report\.venv\Scripts\python.exe -c "from auto_report.etl import detect_event_date_range; s, e = detect_event_date_range(); print(f'{s} ~ {e}')"') do set "DETECTED_RANGE=%%i"
echo 目前自動偵測之事件區間 (依 2.資料\水庫運轉\ 日報表): %DETECTED_RANGE%
echo.
set "START_DATE="
set "END_DATE="
set /p "START_DATE=請輸入開始日期 (YYYY-MM-DD，直接按 Enter 使用自動偵測): "
if not "%START_DATE%"=="" (
    set /p "END_DATE=請輸入結束日期 (YYYY-MM-DD): "
)

set "ARGS="
if not "%START_DATE%"=="" set "ARGS=%ARGS% --start %START_DATE%"
if not "%END_DATE%"=="" set "ARGS=%ARGS% --end %END_DATE%"

echo.
echo [執行中] 正在產出數據、圖表與 Word/PDF 報告...
auto_report\.venv\Scripts\python.exe auto_report\run_all.py %ARGS%
if errorlevel 1 (
    echo.
    echo [錯誤] 產出過程發生異常，請檢視上方訊息。
    pause
    exit /b 1
)

echo.
echo [完成] 已產出至 auto_report\output\ ，正在開啟資料夾...
explorer "auto_report\output"
pause
