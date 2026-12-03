$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $dir

Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  삼성 노트북 24시간 자동 업데이트 워커(Worker) 원클릭 설치" -ForegroundColor Cyan
Write-Host "======================================================================" -ForegroundColor Cyan
Write-Host "  작업 폴더: $dir"
Write-Host ""

# 1. 실제 Python 3 탐색 (Windows Store 가짜 WindowsApps\python.exe 스텁 자동 제외!)
Write-Host "[1/7] Python 3 설치 확인 중..." -ForegroundColor Yellow

function Test-RealPython([string]$exePath) {
    if (-not $exePath -or -not (Test-Path $exePath)) { return $null }
    if ($exePath -match "WindowsApps") { return $null }
    try {
        $out = & $exePath -c "import sys; print(sys.version.split()[0])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $out -match "^3\.") {
            return ("Python " + ($out | Select-Object -First 1).ToString().Trim())
        }
    } catch {}
    return $null
}

$pyExe = $null
$pyVerOut = $null
$candidates = New-Object System.Collections.Generic.List[string]

# (a) PATH에서 WindowsApps 제외한 모든 python.exe
Get-Command python -All -ErrorAction SilentlyContinue | ForEach-Object {
    if ($_.Source -and ($_.Source -notmatch "WindowsApps")) {
        $candidates.Add($_.Source)
    }
}
# (b) py 런처 (Python 설치 시 기본 포함)
$pyLauncher = Get-Command py -ErrorAction SilentlyContinue
if ($pyLauncher) {
    try {
        $pFromPy = & py -3 -c "import sys; print(sys.executable)" 2>$null
        if ($LASTEXITCODE -eq 0 -and $pFromPy) {
            $candidates.Add(($pFromPy | Select-Object -First 1).ToString().Trim())
        }
    } catch {}
}
# (c) 표준 설치 폴더 전체 스캔 (사용자 로컬 + Program Files + C:\Python*)
foreach ($root in @(
    (Join-Path $env:LOCALAPPDATA "Programs\Python"),
    "C:\Program Files",
    "C:\"
)) {
    if (Test-Path $root) {
        Get-ChildItem -Path $root -Directory -Filter "Python3*" -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending | ForEach-Object {
                $c = Join-Path $_.FullName "python.exe"
                if (Test-Path $c) { $candidates.Add($c) }
            }
    }
}

foreach ($c in ($candidates | Select-Object -Unique)) {
    $v = Test-RealPython $c
    if ($v) {
        $pyExe = $c
        $pyVerOut = $v
        break
    }
}

if (-not $pyExe) {
    Write-Host ""
    Write-Host "[오류] 실제 Python 3가 아직 설치되어 있지 않습니다!" -ForegroundColor Red
    Write-Host "  (Windows 기본 가짜 python.exe 링크만 감지되었습니다)" -ForegroundColor DarkYellow
    Write-Host ""
    Write-Host "  아래 순서대로 Python을 먼저 설치한 뒤, 이 파일을 다시 더블클릭해 주세요:" -ForegroundColor Yellow
    Write-Host "  1) https://www.python.org/downloads/ 접속 -> 노란 버튼 [Download Python 3.xx] 클릭" -ForegroundColor White
    Write-Host "  2) 설치 창 맨 아래 [V] Add python.exe to PATH 꼭 체크 -> [Install Now] 클릭" -ForegroundColor White
    Write-Host "  3) 설치 완료 후 이 [삼성노트북_24시간서버_설치.bat] 다시 더블클릭!" -ForegroundColor White
    exit 1
}
Write-Host "  [OK] $pyVerOut ($pyExe)" -ForegroundColor Green

# run_hidden.vbs가 WindowsApps 가짜 링크를 타지 않도록 검증된 실제 경로를 UTF-16으로 저장
$pyExe | Set-Content -Path (Join-Path $dir "_python_path.txt") -Encoding Unicode

# 2. Git 확인
Write-Host "[2/7] Git 설치 및 저장소 확인 중..." -ForegroundColor Yellow
$gitCmd = Get-Command git -ErrorAction SilentlyContinue
if (-not $gitCmd) {
    Write-Host "[오류] Git이 설치되어 있지 않습니다." -ForegroundColor Red
    Write-Host "  -> https://git-scm.com/download/win 에서 Git 설치 후 다시 실행해 주세요." -ForegroundColor Red
    exit 1
}
$gitVerOut = (& git --version 2>$null | Select-Object -First 1)
Write-Host "  [OK] $gitVerOut" -ForegroundColor Green

if (-not (Test-Path (Join-Path $dir ".git"))) {
    Write-Host "[오류] 현재 폴더에 .git 저장소가 없습니다." -ForegroundColor Red
    Write-Host "  -> git clone https://github.com/rotaerc/Stock-Screener.git 후 해당 폴더에서 실행해 주세요." -ForegroundColor Yellow
    exit 1
}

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

# 7. Windows 작업 스케줄러 7종 등록 + GitHub 쓰기(로그인) 확인
Write-Host "[7/7] Windows 작업 스케줄러 등록 및 GitHub 로그인 확인 중..." -ForegroundColor Yellow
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
Write-Host "  -> GitHub 쓰기(푸시) 권한 확인 중... (로그인 창이 뜨면 GitHub 계정으로 로그인해 주세요!)" -ForegroundColor Cyan
& git push --dry-run origin main
if ($LASTEXITCODE -eq 0) {
    Write-Host "  [OK] GitHub 로그인 및 푸시 권한 정상!" -ForegroundColor Green
} else {
    Write-Host "  [주의] GitHub 로그인이 완료되지 않았습니다. 로그인 창에서 'Sign in with your browser'로 로그인해 주세요." -ForegroundColor DarkYellow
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
    Write-Host "▶ 테스트 실행 중: local_auto_updater.py kr --force" -ForegroundColor Cyan
    & $pyExe (Join-Path $dir "local_auto_updater.py") kr --force
    if ($LASTEXITCODE -eq 0) {
        Write-Host ""
        Write-Host "★ 테스트 업데이트 및 GitHub 푸시 성공!" -ForegroundColor Green
    } else {
        Write-Host ""
        Write-Host "[주의] 테스트 중 오류가 발생했습니다. local_auto_updater.log 를 확인해 주세요." -ForegroundColor Red
    }
}
