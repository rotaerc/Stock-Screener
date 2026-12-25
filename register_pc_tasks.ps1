param(
    [string]$UserPassword = ""
)

$ErrorActionPreference = "Stop"
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbs = Join-Path $dir "run_hidden.vbs"
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$curUser = "$env:USERDOMAIN\$env:USERNAME"

function Register-OrUpdateTask {
    param(
        [string]$TaskName,
        $Action,
        $Trigger,
        $Settings,
        [string]$Description
    )
    $existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($UserPassword) {
        Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings `
            -User $curUser -Password $UserPassword -RunLevel Highest -Description $Description -Force | Out-Null
    } elseif ($existing -and ($existing.Principal.LogonType -eq "Password")) {
        # 이미 '로그온 여부와 관계없이 실행(Password)'으로 등록된 작업은 인증 정보를 보존한 채 트리거·설정만 갱신
        Set-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings | Out-Null
    } else {
        Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings `
            -Description $Description -Force | Out-Null
    }
}

$cfg = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -WakeToRun `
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
Register-OrUpdateTask -TaskName "StockScreener_US" -Action $actUs -Trigger $trUs -Settings $cfg `
    -Description "PC-First US Morning Briefing (NY DST auto-detect)"

# 1-2. 미국 모닝 뉴스 신규 기사 자동 보강 (월~토 06:30~09:00 30분 간격 · 신규 기사 있을 때만 갱신)
$actUsNews = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" us_news" -WorkingDirectory $dir
$trUsNews = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "06:30"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "07:00"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "07:30"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "08:00"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "08:30"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "09:00")
)
Register-OrUpdateTask -TaskName "StockScreener_US_News" -Action $actUsNews -Trigger $trUsNews -Settings $cfg `
    -Description "PC-First US Morning News refresh up to 09:00 KST (only commits on new stories)"

# 2. 국내 NXT 프리마켓 마감 정밀 트리거 (평일 월~금 08:49 · 08:00~08:48 2분 주기는 StockScreener_KR_Day가 담당)
$actKr = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" kr" -WorkingDirectory $dir
$trKrPre = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:49")
)
Register-OrUpdateTask -TaskName "StockScreener_KR_Pre" -Action $actKr -Trigger $trKrPre -Settings $cfg `
    -Description "PC-First KR NXT Pre-Market close trigger (08:49 KST)"

# 3. 국내 테마맵 · 마켓맵 · 브리핑·섹터 · 당일 투자자 동향 · 나스닥선물/코스피
#    - 평일 08:00~15:30: 2분 단위 / 15:31~20:05(애프터마켓): 5분 단위 (+ 15:37 마감 확정 / 20:02 최종 마감 / 로그온·부팅 즉시 캐치업)
$cfgKrDay = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -WakeToRun `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 10) `
    -MultipleInstances IgnoreNew
$actKrTick = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" kr_tick" -WorkingDirectory $dir
$trKr2m = New-ScheduledTaskTrigger -Daily -At "00:00"
$rep2m = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 2) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trKr2m.Repetition = $rep2m.Repetition
$trKr5m = New-ScheduledTaskTrigger -Daily -At "00:00"
$rep5m = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trKr5m.Repetition = $rep5m.Repetition
$trKrLogon = New-ScheduledTaskTrigger -AtLogOn
$repLogon = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trKrLogon.Repetition = $repLogon.Repetition
$trKrDay = @(
    $trKr2m,
    $trKr5m,
    $trKrLogon,
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "15:37"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "20:02")
)
if ($isAdmin) {
    $trKrBoot = New-ScheduledTaskTrigger -AtStartup
    $repBoot = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
    $trKrBoot.Repetition = $repBoot.Repetition
    $trKrDay += $trKrBoot
}
Register-OrUpdateTask -TaskName "StockScreener_KR_Day" -Action $actKrTick -Trigger $trKrDay -Settings $cfgKrDay `
    -Description "PC-First KR Briefing every 2m (08:00-15:30) and 5m (15:35-20:05 KST)"

# 4. 기업 리포트 + 산업 리포트 (매일 08:01 / 09:12[+산업] / 13:02 / 16:00[+산업])
$actRep = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" reports" -WorkingDirectory $dir
$trRep = @(
    (New-ScheduledTaskTrigger -Daily -At "08:01"),
    (New-ScheduledTaskTrigger -Daily -At "09:12"),
    (New-ScheduledTaskTrigger -Daily -At "13:02"),
    (New-ScheduledTaskTrigger -Daily -At "16:00")
)
Register-OrUpdateTask -TaskName "StockScreener_Reports" -Action $actRep -Trigger $trRep -Settings $cfg `
    -Description "PC-First Corporate + Twice-Daily Industry Reports (09:12 & 16:00)"

# 5. 코스피/코스닥 200 스크리너 + 닷컴 vs AI 1일 1회 확정 종가 (매일 20:08 KST 1회 실행)
$actScr = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" screener" -WorkingDirectory $dir
$trScr = @(
    (New-ScheduledTaskTrigger -Daily -At "20:08")
)
Register-OrUpdateTask -TaskName "StockScreener_Screener" -Action $actScr -Trigger $trScr -Settings $cfg `
    -Description "PC-First KOSPI/KOSDAQ 200 Screener + Dotcom vs AI (Daily 20:08 KST)"

# 6. 반도체 재고순환 + 트렌드포스 주간 리포트 (평일 08:10 KST)
$actSemi = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" semicon" -WorkingDirectory $dir
$trSemi = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "08:10"
Register-OrUpdateTask -TaskName "StockScreener_Semicon" -Action $actSemi -Trigger $trSemi -Settings $cfg `
    -Description "PC-First KOSIS Semiconductor Cycle + TrendForce Weekly Radar (Weekdays 08:10 KST)"

# 7. 웹 '즉시 업데이트 -> 수급 브리핑(키움)' 원격 실행 브리지 (1분 간격 초경량 폴링 + 로그온/부팅 즉시 시작)
$cfgBridge = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -WakeToRun `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 15) `
    -MultipleInstances IgnoreNew
$actBridge = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" poll_remote" -WorkingDirectory $dir
$trBridge = New-ScheduledTaskTrigger -Daily -At "00:00"
$repBridge = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 1) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trBridge.Repetition = $repBridge.Repetition
$trBridgeLogon = New-ScheduledTaskTrigger -AtLogOn
$repBridgeLogon = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 1) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
$trBridgeLogon.Repetition = $repBridgeLogon.Repetition
$trBridgeAll = @($trBridge, $trBridgeLogon)
if ($isAdmin) {
    $trBridgeBoot = New-ScheduledTaskTrigger -AtStartup
    $repBridgeBoot = New-ScheduledTaskTrigger -Once -At "00:00" -RepetitionInterval (New-TimeSpan -Minutes 1) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 59)
    $trBridgeBoot.Repetition = $repBridgeBoot.Repetition
    $trBridgeAll += $trBridgeBoot
}
Register-OrUpdateTask -TaskName "StockScreener_RemoteBridge" -Action $actBridge -Trigger $trBridgeAll -Settings $cfgBridge `
    -Description "Web Remote Trigger Bridge for PC-only Kiwoom Flow (polls GitHub every 1 min + AtLogOn/AtStartup)"

# 8. 키움 수급 동향 (외국인·연기금·사모펀드 — 평일 16:20 정규장 마감 확정 + 18:00 최종 확정)
$actFlow = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" flow" -WorkingDirectory $dir
$trFlow = @(
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "16:20"),
    (New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At "18:00")
)
Register-OrUpdateTask -TaskName "StockScreener_Flow" -Action $actFlow -Trigger $trFlow -Settings $cfg `
    -Description "PC-First Kiwoom Investor Flow (Weekdays 16:20 & 18:00 KST)"

# 9. 미국 거시지표(CPI·고용) + WTI·디젤 스프레드 (매일 새벽 01:00 KST — 미국 주요 지표 발표 직후 반영)
$actMacroNight = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" macro_night" -WorkingDirectory $dir
$trMacroNight = @(
    (New-ScheduledTaskTrigger -Daily -At "01:00")
)
Register-OrUpdateTask -TaskName "StockScreener_MacroNight" -Action $actMacroNight -Trigger $trMacroNight -Settings $cfg `
    -Description "PC-First US Macro Indicators + WTI/Diesel Spread (Daily 01:00 KST)"

# 10. 국내·해외 주요 경제 뉴스 모닝 브리핑 (매일 아침 06:30 KST — 장중/저녁 중요 속보는 kr_tick이 15분마다 자동 감시)
$actEconNews = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`" econ_news" -WorkingDirectory $dir
$trEconNews = @(
    (New-ScheduledTaskTrigger -Daily -At "06:30")
)
Register-OrUpdateTask -TaskName "StockScreener_EconNews" -Action $actEconNews -Trigger $trEconNews -Settings $cfg `
    -Description "PC-First Domestic & Global Economic News Morning Briefing (Daily 06:30 KST)"

Write-Host "[OK] 10 PC-First Scheduled Tasks registered successfully!"
Get-ScheduledTask -TaskName "StockScreener_*", "KiwoomInvestorFlow_*" -ErrorAction SilentlyContinue | ForEach-Object {
    $info = Get-ScheduledTaskInfo -TaskName $_.TaskName
    [PSCustomObject]@{
        TaskName = $_.TaskName
        State = $_.State
        LogonType = $_.Principal.LogonType
        Triggers = $_.Triggers.Count
        NextRunTime = $info.NextRunTime
    }
} | Format-Table -AutoSize
