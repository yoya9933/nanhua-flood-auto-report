[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

Write-Host "========================================================"
Write-Host "  南化水庫防汛檢討報告 - 一鍵產出工具"
Write-Host "========================================================"
Write-Host ""

$PyExe = Join-Path $RootDir "auto_report\.venv\Scripts\python.exe"
if (-not (Test-Path $PyExe)) {
    Write-Host "[初始化] 找不到虛擬環境，正在建立 auto_report\.venv 並安裝套件..."
    python -m venv "auto_report\.venv"
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[錯誤] 建立虛擬環境失敗，請確認已安裝 Python。"
        Read-Host "按 Enter 鍵關閉視窗"
        exit 1
    }
    & "auto_report\.venv\Scripts\pip.exe" install -r "auto_report\requirements.txt"
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[錯誤] 安裝套件失敗。"
        Read-Host "按 Enter 鍵關閉視窗"
        exit 1
    }
}

$Detected = & $PyExe -c "from auto_report.etl import detect_event_date_range; s, e = detect_event_date_range(); print(f'{s} ~ {e}')"
Write-Host "目前自動偵測之事件區間 (依 2.資料\水庫運轉\ 日報表): $Detected"
Write-Host ""

$StartDate = (Read-Host "請輸入開始日期 (YYYY-MM-DD，直接按 Enter 使用自動偵測)").Trim()
$EndDate = ""
if ($StartDate -ne "") {
    $EndDate = (Read-Host "請輸入結束日期 (YYYY-MM-DD)").Trim()
}

$ArgsList = @("auto_report\run_all.py")
if ($StartDate -ne "") { $ArgsList += @("--start", $StartDate) }
if ($EndDate -ne "") { $ArgsList += @("--end", $EndDate) }

Write-Host ""
Write-Host "[執行中] 正在產出數據、圖表與 Word/PDF 報告..."
& $PyExe @ArgsList
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "[錯誤] 產出過程發生異常，請檢視上方訊息。"
    Read-Host "按 Enter 鍵關閉視窗"
    exit 1
}

Write-Host ""
Write-Host "[完成] 已產出至 auto_report\output\ ！"
if ($env:AUTO_REPORT_NO_EXPLORER -ne "1") {
    Start-Process explorer.exe (Join-Path $RootDir "auto_report\output")
}
Read-Host "按 Enter 鍵關閉視窗"
