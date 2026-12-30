[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$RepoDir = Split-Path -Parent $PSScriptRoot
$RootDir = Split-Path -Parent $RepoDir
Set-Location $RootDir

$env:PYTHONPATH = $PSScriptRoot

Write-Host "========================================================"
Write-Host "  南化水庫防汛檢討報告 - 一鍵產出工具"
Write-Host "========================================================"
Write-Host ""

$PyExe = Join-Path $RepoDir ".venv\Scripts\python.exe"
if (-not (Test-Path $PyExe)) {
    Write-Host "[初始化] 找不到虛擬環境，正在建立 auto_report\.venv 並安裝套件..."
    python -m venv (Join-Path $RepoDir ".venv")
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[錯誤] 建立虛擬環境失敗，請確認已安裝 Python。"
        Read-Host "按 Enter 鍵關閉視窗"
        exit 1
    }
    & (Join-Path $RepoDir ".venv\Scripts\pip.exe") install -r (Join-Path $RepoDir "requirements.txt")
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
$EventName = ""
if ($StartDate -ne "") {
    $EndDate = (Read-Host "請輸入結束日期 (YYYY-MM-DD)").Trim()
    $EventName = (Read-Host "請輸入事件名稱 (直接按 Enter 自動命名)").Trim()
}

$ArgsList = @("-m", "auto_report.run_all")
if ($StartDate -ne "") { $ArgsList += @("--start", $StartDate) }
if ($EndDate -ne "") { $ArgsList += @("--end", $EndDate) }
if ($EventName -ne "") { $ArgsList += @("--event-name", $EventName) }

Write-Host ""
Write-Host "[執行中] 正在產出數據、圖表與 Word/PDF 報告..."
& $PyExe @ArgsList
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "[錯誤] 產出過程發生異常，請檢視上方訊息。"
    Read-Host "按 Enter 鍵關閉視窗"
    exit 1
}

$LastDirFile = Join-Path $RepoDir "產出報告\.last_report_dir.txt"
$TargetOpenDir = if (Test-Path $LastDirFile) { (Get-Content $LastDirFile -Raw -Encoding UTF8).Trim() } else { Join-Path $RepoDir "產出報告" }
Write-Host ""
Write-Host "[完成] 已產出至 $TargetOpenDir ！"
if ($env:AUTO_REPORT_NO_EXPLORER -ne "1") {
    Start-Process explorer.exe $TargetOpenDir
}
Read-Host "按 Enter 鍵關閉視窗"
