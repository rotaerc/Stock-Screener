$ErrorActionPreference = "Stop"
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbs = Join-Path $dir "run_hidden.vbs"
$cfg = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 40) `
    -MultipleInstances Queue

# 기존 중복 기업리포트 단독 스케줄 정리 (StockScreener_Reports로 통합)
foreach ($old in @("StockReports_0804", "StockReports_0915", "StockReports_1305", "StockReports_1603", "StockReports_1758")) {
    Unregister-ScheduledTask -TaskName $old -Confirm:$false -ErrorAction SilentlyContinue
}

# 1. 미국 모닝 브리핑 (화~토 05:15 EDT / 06:15 EST — 스크립트가 서머타임 자동 판별)
$actUs = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" us" -WorkingDirectory $dir
$trUs = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Tuesday,Wednesday,Thursday,Friday,Saturday -At "05:15"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Tuesday,Wednesday,Thursday,Friday,Saturday -At "06:15")
)
Register-ScheduledTask -TaskName "StockScreener_US" -Action $actUs -Trigger $trUs -Settings $cfg `
    -Description "PC-First US Morning Briefing (NY DST auto-detect)" -Force | Out-Null

# 2. 국내 NXT 프리마켓 10분 단위 (평일 월~금 08:00~08:49)
$actKr = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" kr" -WorkingDirectory $dir
$trKrPre = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:00"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:10"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:20"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:30"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:40"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:49")
)
Register-ScheduledTask -TaskName "StockScreener_KR_Pre" -Action $actKr -Trigger $trKrPre -Settings $cfg `
    -Description "PC-First KR NXT Pre-Market every 10 min (08:00-08:49 KST)" -Force | Out-Null

# 3. 국내 테마맵 · 브리핑·섹터 · 당일 투자자 동향 10분 단위 (평일 08:00~20:05 상시 + PC 부팅/로그온 즉시 캐치업 + 15:37 마감 + 20:02 최종)
$actKrTick = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" kr_tick" -WorkingDirectory $dir
$trKrLoop = New-ScheduledTaskTrigger -Daily -At "00:00"
$repTemplate = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 10) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trKrLoop.Repetition = $repTemplate.Repetition
$trKrLogon = New-ScheduledTaskTrigger -AtLogOn
$repLogon = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 10) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trKrLogon.Repetition = $repLogon.Repetition
$trKrDay = @(
    $trKrLoop,
    $trKrLogon,
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "15:37"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "20:02")
)
Register-ScheduledTask -TaskName "StockScreener_KR_Day" -Action $actKrTick -Trigger $trKrDay -Settings $cfg `
    -Description "PC-First KR ThemeMap/Briefing/InvestorFlow every 10 min (08:00-20:05 KST + AtLogOn + StartWhenAvailable)" -Force | Out-Null

# 4. 기업 리포트 + 산업 리포트 (매일 08:01 / 09:12[+산업] / 13:02 / 16:00[+산업])
$actRep = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" reports" -WorkingDirectory $dir
$trRep = @(
    (New-ScheduledTaskTrigger -Daily -At "08:01"),
    (New-ScheduledTaskTrigger -Daily -At "09:12"),
    (New-ScheduledTaskTrigger -Daily -At "13:02"),
    (New-ScheduledTaskTrigger -Daily -At "16:00")
)
Register-ScheduledTask -TaskName "StockScreener_Reports" -Action $actRep -Trigger $trRep -Settings $cfg `
    -Description "PC-First Corporate + Twice-Daily Industry Reports (09:12 & 16:00)" -Force | Out-Null

# 5. 코스피/코스닥 200 스크리너 (평일 07:32 + 매일 16:12[오후 재고순환 2차 확인 포함])
$actScr = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" screener" -WorkingDirectory $dir
$trScr = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "07:32"),
    (New-ScheduledTaskTrigger -Daily -At "16:12")
)
Register-ScheduledTask -TaskName "StockScreener_Screener" -Action $actScr -Trigger $trScr -Settings $cfg `
    -Description "PC-First KOSPI/KOSDAQ 200 Screener (07:32 & 16:12 KST)" -Force | Out-Null

# 6. 반도체 재고순환 (통계청 매월 말일 08:00 발표 직후 반영 -> 평일 08:10 KST)
$actSemi = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" semicon" -WorkingDirectory $dir
$trSemi = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:10"
Register-ScheduledTask -TaskName "StockScreener_Semicon" -Action $actSemi -Trigger $trSemi -Settings $cfg `
    -Description "PC-First KOSIS Semiconductor Inventory Cycle (Weekdays 08:10 KST after 08:00 release)" -Force | Out-Null

# 7. 웹 '즉시 업데이트 -> 수급 브리핑(키움)' 원격 실행 브리지 (1분 간격 초경량 폴링 + 로그온 즉시 시작)
$cfgBridge = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 15) `
    -MultipleInstances IgnoreNew
$actBridge = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" poll_remote" -WorkingDirectory $dir
$trBridge = New-ScheduledTaskTrigger -Daily -At "00:00"
$repBridge = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 1) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trBridge.Repetition = $repBridge.Repetition
$trBridgeLogon = New-ScheduledTaskTrigger -AtLogOn
$repBridgeLogon = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 1) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trBridgeLogon.Repetition = $repBridgeLogon.Repetition
Register-ScheduledTask -TaskName "StockScreener_RemoteBridge" -Action $actBridge -Trigger @($trBridge, $trBridgeLogon) -Settings $cfgBridge `
    -Description "Web Remote Trigger Bridge for PC-only Kiwoom Flow (polls GitHub every 1 min + AtLogOn)" -Force | Out-Null

# 8. 키움 수급 동향 (외국인·연기금·사모펀드 — 평일 16:20 정규장 마감 확정 + 18:00 최종 확정)
$actFlow = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" flow" -WorkingDirectory $dir
$trFlow = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "16:20"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "18:00")
)
Register-ScheduledTask -TaskName "StockScreener_Flow" -Action $actFlow -Trigger $trFlow -Settings $cfg `
    -Description "PC-First Kiwoom Investor Flow (Weekdays 16:20 & 18:00 KST)" -Force | Out-Null

Write-Host "[OK] 8 PC-First Scheduled Tasks registered successfully!"
Get-ScheduledTask -TaskName "StockScreener_*", "KiwoomInvestorFlow_*" | ForEach-Object {
    $info = Get-ScheduledTaskInfo -TaskName $_.TaskName
    [PSCustomObject]@{
        TaskName = $_.TaskName
        State = $_.State
        Triggers = $_.Triggers.Count
        NextRunTime = $info.NextRunTime
    }
} | Format-Table -AutoSize
