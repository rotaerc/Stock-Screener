$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $dir

Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  삼성 노트북 24시간 무중단 재발방지 보강 (재부팅·절전·와이파이 차단)" -ForegroundColor Cyan
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host ""

# 관리자 권한 확인
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "[오류] 관리자 권한으로 실행해 주세요! (배치파일을 더블클릭하면 자동 상승됩니다)" -ForegroundColor Red
    exit 1
}

# 1. 야간 Windows Update 강제 자동 재부팅 차단 (공식 Microsoft 정책)
Write-Host "[1/5] 야간 Windows 자동 업데이트 강제 재부팅 방지 설정 중..." -ForegroundColor Yellow
try {
    $wuAu = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU"
    if (-not (Test-Path $wuAu)) { New-Item -Path $wuAu -Force | Out-Null }
    # 로그온 사용자가 있을 때 강제 자동 재부팅 금지
    New-ItemProperty -Path $wuAu -Name "NoAutoRebootWithLoggedOnUsers" -Value 1 -PropertyType DWord -Force | Out-Null
    # 업데이트 자동 다운로드 후 설치 시점은 수동(강제 재부팅 예방)
    New-ItemProperty -Path $wuAu -Name "AUOptions" -Value 3 -PropertyType DWord -Force | Out-Null
    # 활성 시간 07:00 ~ 01:00 (최대 18시간) 확장
    $ux = "HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings"
    if (Test-Path $ux) {
        New-ItemProperty -Path $ux -Name "ActiveHoursStart" -Value 7 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $ux -Name "ActiveHoursEnd" -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $ux -Name "IsActiveHoursEnabled" -Value 1 -PropertyType DWord -Force | Out-Null
    }
    Write-Host "  [OK] 야간 Windows Update 강제 재부팅 방지 적용 완료" -ForegroundColor Green
} catch {
    Write-Host "  [경고] Windows Update 정책 일부 설정 실패: $_" -ForegroundColor DarkYellow
}

# 2. 전원·절전·최대절전·덮개·와이파이 절전 완전 해제 (AC/DC 모두)
Write-Host "[2/5] 전원·덮개·최대절전·와이파이 절전 해제 적용 중..." -ForegroundColor Yellow
try {
    # 절전/최대절전/디스크 끄기 해제 (AC & DC)
    & powercfg /change standby-timeout-ac 0 2>$null | Out-Null
    & powercfg /change hibernate-timeout-ac 0 2>$null | Out-Null
    & powercfg /change disk-timeout-ac 0 2>$null | Out-Null
    & powercfg /change standby-timeout-dc 0 2>$null | Out-Null
    & powercfg /change hibernate-timeout-dc 0 2>$null | Out-Null
    & powercfg /change monitor-timeout-ac 5 2>$null | Out-Null

    # 덮개 닫을 때 동작: 전원 연결 시 아무 것도 안 함 (0)
    $subButtons = "4f971e89-eebd-4455-a8de-9e59040e7347"
    $lidAction  = "5ca83367-6e45-459f-a27b-476b1d01c936"
    & powercfg /setacvalueindex SCHEME_CURRENT $subButtons $lidAction 0 2>$null | Out-Null

    # 무선 어댑터(Wi-Fi) 절전 모드 -> 전원 연결 시 최고 성능 (0)
    $subWifi = "19cbb8fa-5279-450e-9fac-8a3d5fedd0c1"
    $wifiPs  = "12bbebe6-58d6-4636-95bb-3217ef867c1a"
    & powercfg /setacvalueindex SCHEME_CURRENT $subWifi $wifiPs 0 2>$null | Out-Null

    # 절전 해제 타이머 허용 (AC = 1)
    $subSleep = "238c9fa8-0aad-41ed-83f4-97be242c8f20"
    $wakeTmr  = "bd3b718a-0680-4d9d-8ab2-e1d2b4ac806d"
    & powercfg /setacvalueindex SCHEME_CURRENT $subSleep $wakeTmr 1 2>$null | Out-Null

    & powercfg /setactive SCHEME_CURRENT 2>$null | Out-Null
    Write-Host "  [OK] 절전=안함 / 최대절전=안함 / 덮개(AC)=안함 / Wi-Fi 절전=해제 / 깨우기타이머=허용" -ForegroundColor Green
} catch {
    Write-Host "  [경고] powercfg 일부 설정 생략: $_" -ForegroundColor DarkYellow
}

# 3. 최신 소스 동기화
Write-Host "[3/5] 최신 소스 GitHub 동기화 중..." -ForegroundColor Yellow
& git fetch origin main 2>$null
& git reset --hard origin/main 2>$null
Write-Host "  [OK] 최신 소스 반영 완료" -ForegroundColor Green

# 4. 작업 스케줄러 재등록 (선택: 로그인 화면에서도 자동 실행되도록 Windows 비밀번호 등록)
Write-Host "[4/5] 작업 스케줄러 8종 재등록 (부팅 트리거 + WakeToRun 포함)..." -ForegroundColor Yellow
Write-Host ""
Write-Host "  ※ 만약 정전·강제재부팅으로 Windows 로그인 화면에 멈춰 있더라도" -ForegroundColor Cyan
Write-Host "    백그라운드에서 스케줄러가 계속 돌게 하려면 Windows 로그인 비밀번호를 1회 등록할 수 있습니다." -ForegroundColor Cyan
Write-Host "    (비밀번호는 파일에 저장되지 않고 Windows 작업 스케줄러 보안 저장소에만 등록됩니다)" -ForegroundColor DarkGray
$usePw = Read-Host "  Windows 로그인 비밀번호를 등록해 '로그온 없이도 실행' 모드로 바꿀까요? (Y/N)"
$plainPw = ""
if ($usePw -match "^[Yy]") {
    $sec = Read-Host "  현재 계정($env:USERNAME)의 Windows 로그인 비밀번호 입력 (PIN이 아닌 계정 비밀번호)" -AsSecureString
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { $plainPw = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) } finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

$regPs1 = Join-Path $dir "register_pc_tasks.ps1"
if ($plainPw) {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $regPs1 -UserPassword $plainPw
    if ($LASTEXITCODE -ne 0) {
        Write-Host "  [주의] 비밀번호 등록 실패 (PIN 대신 실제 Windows 계정 비밀번호가 필요합니다). 일반 모드로 재등록합니다..." -ForegroundColor DarkYellow
        & powershell -NoProfile -ExecutionPolicy Bypass -File $regPs1
    }
} else {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $regPs1
}
$plainPw = ""

# 5. 즉시 1회 테스트 업데이트로 정상 가동 확인
Write-Host ""
Write-Host "[5/5] 즉시 1회 테스트 업데이트(kr) 실행 중..." -ForegroundColor Yellow
$pyExe = "python"
$pyTxt = Join-Path $dir "_python_path.txt"
if (Test-Path $pyTxt) {
    $cand = (Get-Content $pyTxt -Raw).Trim()
    if ($cand -and (Test-Path $cand)) { $pyExe = $cand }
}
& $pyExe (Join-Path $dir "local_auto_updater.py") kr --force
if ($LASTEXITCODE -eq 0) {
    Write-Host ""
    Write-Host "======================================================================" -ForegroundColor Green
    Write-Host "  ★ 삼성 노트북 24시간 무중단 재발방지 보강 + 즉시 갱신 완료!" -ForegroundColor Green
    Write-Host "======================================================================" -ForegroundColor Green
} else {
    Write-Host "  [주의] 즉시 업데이트 오류 — local_auto_updater.log를 확인해 주세요." -ForegroundColor Red
}
