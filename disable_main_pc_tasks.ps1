$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  메인 PC 자동 업데이트 스케줄러 비활성화 (삼성 노트북 전담 전환용)" -ForegroundColor Cyan
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host ""

$tasks = Get-ScheduledTask -TaskName "StockScreener_*", "KiwoomInvestorFlow_*" -ErrorAction SilentlyContinue
if (-not $tasks) {
    Write-Host "[안내] 이 PC에 등록된 StockScreener 작업 스케줄러가 없습니다." -ForegroundColor Yellow
    exit 0
}

foreach ($t in $tasks) {
    Disable-ScheduledTask -TaskName $t.TaskName | Out-Null
    Write-Host "  [비활성화] $($t.TaskName)" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "★ 메인 PC의 자동 업데이트 스케줄러를 모두 껐습니다." -ForegroundColor Green
Write-Host "  - 이제 이 PC에서는 편하게 소스 수정 & GitHub 푸시만 하시면 됩니다."
Write-Host "  - 삼성 노트북이 다음 주기(1~10분 내)에 최신 소스를 자동으로 받아 업데이트합니다."
Write-Host "  - 나중에 이 PC에서 다시 자동 업데이트를 켜려면 [PC_자동업데이트_등록.bat] 를 실행하세요."
Write-Host ""
Get-ScheduledTask -TaskName "StockScreener_*", "KiwoomInvestorFlow_*" -ErrorAction SilentlyContinue |
    Select-Object TaskName, State | Format-Table -AutoSize
