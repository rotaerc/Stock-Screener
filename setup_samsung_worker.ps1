$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $dir

Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  삼성 노트북 24시간 자동 업데이트 워커(Worker) 원클릭 설치" -ForegroundColor Cyan
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  작업 폴더: $dir"
Write-Host ""

# 1. Python 3 확인
Write-Host "[1/7] Python 3 설치 확인 중..." -ForegroundColor Yellow
$pyCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pyCmd) {
    $localApp = $env:LOCALAPPDATA
    foreach ($ver in @("Python313", "Python312", "Python311", "Python310", "Python39")) {
        $cand = Join-Path $localApp "Programs\Python\$ver\python.exe"
        if (Test-Path $cand) {
            $pyExe = $cand
            break
        }
    }
} else {
    $pyExe = $pyCmd.Source
}
if (-not $pyExe) {
    Write-Host "[오류] Python 3가 설치되어 있지 않습니다." -ForegroundColor Red
    Write-Host "  -> https://www.python.org/downloads/ 에서 Python 3.12+ 설치 시" -ForegroundColor Red
    Write-Host "     'Add python.exe to PATH' 체크 후 이 스크립트를 다시 실행해 주세요." -ForegroundColor Red
    exit 1
}
$pyVerOut = & $pyExe --version 2>&1
Write-Host "  [OK] $pyVerOut ($pyExe)" -ForegroundColor Green

# 2. Git 확인
Write-Host "[2/7] Git 설치 및 저장소 확인 중..." -ForegroundColor Yellow
$gitCmd = Get-Command git -ErrorAction SilentlyContinue
if (-not $gitCmd) {
    Write-Host "[오류] Git이 설치되어 있지 않습니다." -ForegroundColor Red
    Write-Host "  -> https://git-scm.com/download/win 에서 Git 설치 후 다시 실행해 주세요." -ForegroundColor Red
    exit 1
}
$gitVerOut = & git --version 2>&1
Write-Host "  [OK] $gitVerOut" -ForegroundColor Green

if (-not (Test-Path (Join-Path $dir ".git"))) {
    Write-Host "[오류] 현재 폴더에 .git 저장소가 없습니다." -ForegroundColor Red
    Write-Host "  -> 아래 명령으로 GitHub에서 먼저 클론한 뒤 해당 폴더에서 실행해 주세요:" -ForegroundColor Yellow
    Write-Host "     git clone https://github.com/rotaerc/Stock-Screener.git" -ForegroundColor White
    exit 1
}

# Git 사용자명/이메일 기본 설정 (미설정 시 커밋 실패 방지)
$curName = (& git config user.name 2>$null)
$curEmail = (& git config user.email 2>$null)
if (-not $curName) {
    & git config user.name "StockScreener Worker"
    Write-Host "  -> git user.name 자동 설정: StockScreener Worker"
}
if (-not $curEmail) {
    & git config user.email "worker@stock-screener.local"
    Write-Host "  -> git user.email 자동 설정: worker@stock-screener.local"
}

# 3. .env 파일 확인
Write-Host "[3/7] API 키(.env) 파일 확인 중..." -ForegroundColor Yellow
$envPath = Join-Path $dir ".env"
if (Test-Path $envPath) {
    Write-Host "  [OK] .env 파일 확인됨 (키움·KOSIS·텔레그램 연동 가능)" -ForegroundColor Green
} else {
    Write-Host "  [주의] .env 파일이 아직 없습니다!" -ForegroundColor DarkYellow
    Write-Host "    - 메인 PC의 'C:\Clode Source\kospi200 Croling\.env' 파일을 이 폴더로 복사해 주세요." -ForegroundColor DarkYellow
    Write-Host "    - (.env 없이도 국내/미국/리포트/스크리너는 동작하지만, 키움 수급·KOSIS·텔레그램은 .env 필요)" -ForegroundColor DarkYellow
}

# 4. Python 필수 패키지 설치
Write-Host "[4/7] Python 필수 패키지 설치/확인 중 (requirements.txt)..." -ForegroundColor Yellow
$reqPath = Join-Path $dir "requirements.txt"
if (Test-Path $reqPath) {
    & $pyExe -m pip install --upgrade -r $reqPath
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[오류] pip install 실패 — 인터넷 연결을 확인해 주세요." -ForegroundColor Red
        exit 1
    }
    Write-Host "  [OK] 필수 패키지 설치 완료" -ForegroundColor Green
}

# 5. 워커 자동 동기화 모드(.worker_mode) 활성화
Write-Host "[5/7] 자동 소스 동기화 모드(.worker_mode) 활성화 중..." -ForegroundColor Yellow
$workerFlag = Join-Path $dir ".worker_mode"
$stamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
"worker_enabled=$stamp`r`nhost=$env:COMPUTERNAME`r`n" | Set-Content -Path $workerFlag -Encoding UTF8
Write-Host "  [OK] .worker_mode 생성 완료" -ForegroundColor Green
Write-Host "  -> 이제 메인 PC에서 소스를 수정해 GitHub에 푸시하면, 이 노트북이 매 실행 전 자동으로 최신 소스를 받아 실행합니다." -ForegroundColor Gray

# 6. 24시간 전원 옵션 적용 (AC 전원 시 절전 해제 + 화면 5분 후 끄기)
Write-Host "[6/7] 24시간 가동용 전원 옵션 설정 중 (전원 연결 시 절전 해제)..." -ForegroundColor Yellow
try {
    & powercfg /change standby-timeout-ac 0 2>$null | Out-Null
    & powercfg /change hibernate-timeout-ac 0 2>$null | Out-Null
    & powercfg /change monitor-timeout-ac 5 2>$null | Out-Null
    Write-Host "  [OK] 전원 연결 시 절전/최대절전=안 함, 모니터 끄기=5분 적용 완료" -ForegroundColor Green
} catch {
    Write-Host "  [참고] 전원 옵션 일부 설정 생략 (수동 확인 권장)" -ForegroundColor DarkYellow
}

# 7. Windows 작업 스케줄러 7종 등록 + GitHub 연결 확인
Write-Host "[7/7] Windows 작업 스케줄러 등록 및 GitHub 연결 확인 중..." -ForegroundColor Yellow
$regPs1 = Join-Path $dir "register_pc_tasks.ps1"
if (-not (Test-Path $regPs1)) {
    Write-Host "[오류] register_pc_tasks.ps1 파일을 찾을 수 없습니다." -ForegroundColor Red
    exit 1
}
& powershell -NoProfile -ExecutionPolicy Bypass -File $regPs1
if ($LASTEXITCODE -ne 0) {
    Write-Host "[오류] 작업 스케줄러 등록 중 오류가 발생했습니다." -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "  -> GitHub 원격 저장소 연결 테스트 중 (최초 1회 로그인 창이 뜰 수 있습니다)..." -ForegroundColor Cyan
& git ls-remote origin main 2>&1 | Select-Object -First 2
if ($LASTEXITCODE -eq 0) {
    Write-Host "  [OK] GitHub 원격 연결 정상!" -ForegroundColor Green
} else {
    Write-Host "  [주의] GitHub 로그인(자격 증명)이 필요합니다. 'git push' 또는 GitHub 로그인을 1회 완료해 주세요." -ForegroundColor DarkYellow
}

Write-Host ""
Write-Host "======================================================================" -ForegroundColor Green
Write-Host "  ★ 삼성 노트북 24시간 자동 업데이트 워커 설치 완료!" -ForegroundColor Green
Write-Host "======================================================================" -ForegroundColor Green
Write-Host ""
Write-Host "[필수 체크리스트]" -ForegroundColor Cyan
Write-Host "  1. Samsung Settings(삼성 설정) -> 배터리 보호(80% 또는 85% 충전 제한) 켜기"
Write-Host "  2. 제어판 -> 전원 옵션 -> '덮개를 닫을 때 수행되는 작업' -> 전원 사용 시 [아무 것도 안 함]"
Write-Host "  3. 기존 메인 PC에서 [메인PC_자동업데이트_끄기.bat] 실행 (2대 동시 푸시 방지)"
Write-Host ""

$ans = Read-Host "지금 바로 1회 테스트 업데이트(kr)를 실행해 볼까요? (Y/N)"
if ($ans -match "^[Yy]") {
    Write-Host ""
    Write-Host "▶ 테스트 실행 중: python local_auto_updater.py kr --force" -ForegroundColor Cyan
    & $pyExe (Join-Path $dir "local_auto_updater.py") kr --force
    if ($LASTEXITCODE -eq 0) {
        Write-Host ""
        Write-Host "★ 테스트 업데이트 및 GitHub 푸시 성공!" -ForegroundColor Green
    } else {
        Write-Host ""
        Write-Host "[주의] 테스트 중 오류가 발생했습니다. local_auto_updater.log 를 확인해 주세요." -ForegroundColor Red
    }
}
