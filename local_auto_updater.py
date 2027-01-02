# -*- coding: utf-8 -*-
"""
PC 우선(PC-First) · GitHub Actions 백업 협동 자동 업데이트 러너
===========================================================================
- 내 PC가 켜져 있을 때는 Windows 작업 스케줄러가 GitHub Actions보다 2~8분 먼저
  이 스크립트를 백그라운드(숨김 창)로 실행하여 직접 크롤링·index.html 생성·GitHub 푸시까지 완료합니다.
- 완료 시 pc_sync_state.json 에 각 모드별 최근 PC 갱신 시각(UTC epoch)을 함께 커밋·푸시합니다.
- 잠시 뒤 GitHub Actions 스케줄이 돌면 pc_sync_state.json 을 확인해,
  PC가 방금 이미 업데이트했으면 중복 실행을 자동으로 건너뛰고(skip),
  PC가 꺼져 있었을 때만 GitHub Actions 가 자동으로 백업 업데이트합니다.

사용법:
  python local_auto_updater.py us            # 미국 모닝 브리핑 (서머타임 자동 판별)
  python local_auto_updater.py kr            # 국내 시장 · NXT · 41개 테마맵
  python local_auto_updater.py reports       # 기업 리포트 (09시/16시대에는 산업 리포트 포함)
  python local_auto_updater.py screener      # 코스피/코스닥 200 스크리너 + KOSIS 반도체
  python local_auto_updater.py all           # 전체 일괄 갱신
  python local_auto_updater.py <mode> --force  # 시간대 조건 무시하고 강제 실행
"""

import json
import os
import subprocess
import sys
import time
from datetime import datetime, timezone, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
KST = timezone(timedelta(hours=9))
LOCK_PATH = os.path.join(HERE, "_updater.lock")
LOG_PATH = os.path.join(HERE, "local_auto_updater.log")
SYNC_STATE_PATH = os.path.join(HERE, "pc_sync_state.json")
REMOTE_STATE_PATH = os.path.join(HERE, "_remote_bridge_state.json")
WORKER_MODE_PATH = os.path.join(HERE, ".worker_mode")
WORKER_REQ_HASH_PATH = os.path.join(HERE, "_worker_req_hash.txt")
WORKER_TASKS_HASH_PATH = os.path.join(HERE, "_worker_tasks_hash.txt")
US_NEWS_CHECK_TS_PATH = os.path.join(HERE, "_us_news_check_ts.txt")
US_MACRO_REL_CHECK_TS_PATH = os.path.join(HERE, "_us_macro_rel_check_ts.txt")
ECON_BRK_CHECK_TS_PATH = os.path.join(HERE, "_econ_brk_check_ts.txt")

# Git 커밋 대상 데이터/웹 결과물 (개인 .env 나 미완성 코드 파일은 절대 건드리지 않음)
PUBLISH_FILES = [
    "index.html",
    "version.json",
    "web_screener.json",
    "web_flow.json",
    "pc_sync_state.json",
    "telegram_notify_state.json",
    "hankyung_reports.json",
    "industry_reports.json",
    "op_estimate_history.json",
    "op_baseline.json",
    "quarterly_op_archive.json",
    "kr_stock_valuations.json",
    "kr_investor_history.json",
    "kr_adr.json",
    "kr_newhighs.json",
    "kr_sector_history.json",
    "kr_semco_ibiden.json",
    "kr_econ_news.json",
    "kr_private_trust.json",
    "strategy_yearend.json",
    "investor_flow.json",
    "semicon_cycle.json",
    "trendforce_weekly.json",
    "macro_realestate.json",
    "kb_realestate_regions.json",
    "us_macro_indicators.json",
    "energy_spread.json",
    "customs_memory_export.json",
    "customs_substrate_export.json",
    "customs_substrate_equip.json",
    "substrate_equip_companies.json",
    "customs_sector_trade.json",
    "sector_trade_companies.json",
    "market_calendar.json",
    "dart_orders_history.json",
    "customs_ten_day.json",
    "semicon_leading.json",
    "global_ai_demand.json",
    "us_market.json",
    "us_market_map.json",
    "naver_us_codes.json",
    "global_newhighs.json",
    "kr_market.json",
    "kospi_top200_latest.xlsx",
    "kosdaq_top200_latest.xlsx",
]


def _now_kst():
    return datetime.now(KST)


def _log(msg):
    ts = _now_kst().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line, flush=True)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def _trim_log_if_large():
    try:
        if os.path.isfile(LOG_PATH) and os.path.getsize(LOG_PATH) > 512 * 1024:
            with open(LOG_PATH, "r", encoding="utf-8", errors="replace") as f:
                lines = f.readlines()
            with open(LOG_PATH, "w", encoding="utf-8") as f:
                f.writelines(lines[-1500:])
    except Exception:
        pass


def _is_pid_alive(pid):
    try:
        pid = int(pid)
        if pid <= 0:
            return False
        if os.name == "nt":
            res = subprocess.run(
                ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                capture_output=True, text=True, timeout=10,
                creationflags=0x08000000,
            )
            return str(pid) in (res.stdout or "")
        os.kill(pid, 0)
        return True
    except Exception:
        return True


def _acquire_lock(timeout_sec=600, stale_sec=1500):
    deadline = time.time() + timeout_sec
    logged_wait = False
    while True:
        if os.path.exists(LOCK_PATH):
            try:
                age = time.time() - os.path.getmtime(LOCK_PATH)
                dead_pid = False
                try:
                    with open(LOCK_PATH, "r", encoding="utf-8") as lf:
                        txt = lf.read()
                    for tok in txt.split():
                        if tok.startswith("pid="):
                            old_pid = int(tok.split("=", 1)[1])
                            if old_pid != os.getpid() and not _is_pid_alive(old_pid):
                                dead_pid = True
                except Exception:
                    pass
                if dead_pid or age > stale_sec:
                    _log(f"종료/오래된 락 파일({int(age)}초 경과) 자동 정리 후 진행합니다.")
                    os.remove(LOCK_PATH)
            except Exception:
                pass
        try:
            fd = os.open(LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(f"pid={os.getpid()} started={_now_kst().isoformat()}\n")
            return True
        except FileExistsError:
            if not logged_wait:
                _log("다른 업데이트 작업이 실행 중이라 완료를 대기합니다...")
                logged_wait = True
            if time.time() >= deadline:
                _log("다른 로컬 업데이트 작업이 10분 이상 점유 중이라 이번 실행을 건너뜁니다.")
                return False
            time.sleep(5)
        except Exception as e:
            _log(f"락 생성 경고({e}) — 계속 진행")
            return True


def _release_lock():
    try:
        if os.path.exists(LOCK_PATH):
            os.remove(LOCK_PATH)
    except Exception:
        pass


def _run_cmd(cmd, timeout=1200):
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["GIT_TERMINAL_PROMPT"] = "0"
    env["GCM_INTERACTIVE"] = "never"
    # Windows C-runtime은 POSIX TZ('Asia/Seoul')를 인식 못해 UTC로 폴백하므로 Linux/macOS에서만 설정
    if os.name != "nt":
        env["TZ"] = "Asia/Seoul"
    creationflags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
    try:
        res = subprocess.run(
            cmd,
            cwd=HERE,
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            creationflags=creationflags,
        )
        return res
    except subprocess.TimeoutExpired:
        class _TimeoutRes:
            returncode = 124
            stdout = ""
            stderr = f"명령 시간 초과 ({timeout}초): {' '.join(map(str, cmd[:3]))}"
        return _TimeoutRes()


def _is_ny_dst_now():
    """뉴욕 현재 서머타임(EDT) 여부를 판별합니다 (zoneinfo 우선, 실패 시 미국 규칙 계산)."""
    try:
        from zoneinfo import ZoneInfo
        dt_ny = datetime.now(ZoneInfo("America/New_York"))
        return bool(dt_ny.dst() and dt_ny.dst().total_seconds() > 0)
    except Exception:
        # 미국 서머타임 규칙: 3월 둘째 일요일 ~ 11월 첫째 일요일
        now_utc = datetime.now(timezone.utc)
        y = now_utc.year
        # 3월 둘째 일요일
        mar1 = datetime(y, 3, 1, tzinfo=timezone.utc)
        dst_start = mar1 + timedelta(days=(6 - mar1.weekday()) % 7 + 7, hours=7)
        # 11월 첫째 일요일
        nov1 = datetime(y, 11, 1, tzinfo=timezone.utc)
        dst_end = nov1 + timedelta(days=(6 - nov1.weekday()) % 7, hours=6)
        return dst_start <= now_utc < dst_end


def _has_kosis_key():
    if os.environ.get("KOSIS_API_KEY"):
        return True
    env_p = os.path.join(HERE, ".env")
    if os.path.isfile(env_p):
        try:
            with open(env_p, "r", encoding="utf-8-sig") as f:
                for ln in f:
                    if ln.strip().startswith("KOSIS_API_KEY=") and len(ln.strip().split("=", 1)[1].strip().strip("\"'")) > 5:
                        return True
        except Exception:
            pass
    return False


def _has_data_go_kr_key():
    if os.environ.get("DATA_GO_KR_API_KEY"):
        return True
    env_p = os.path.join(HERE, ".env")
    if os.path.isfile(env_p):
        try:
            with open(env_p, "r", encoding="utf-8-sig") as f:
                for ln in f:
                    if ln.strip().startswith("DATA_GO_KR_API_KEY=") and len(ln.strip().split("=", 1)[1].strip().strip("\"'")) > 5:
                        return True
        except Exception:
            pass
    return False


def _cleanup_stuck_git_state():
    """이전 실행에서 남은 미완료 rebase/merge 상태를 안전하게 정리합니다."""
    git_dir = os.path.join(HERE, ".git")
    if os.path.isdir(os.path.join(git_dir, "rebase-merge")) or os.path.isdir(os.path.join(git_dir, "rebase-apply")):
        _run_cmd(["git", "rebase", "--abort"], timeout=20)
    if os.path.isfile(os.path.join(git_dir, "MERGE_HEAD")):
        _run_cmd(["git", "merge", "--abort"], timeout=20)


def _merge_remote_prefer_local():
    """원격 origin/main과 충돌이 나도 내 PC의 최신 결과물(PUBLISH_FILES)을 우선해 자동 병합합니다."""
    _cleanup_stuck_git_state()
    r_m = _run_cmd(["git", "merge", "-X", "ours", "origin/main", "--no-edit"], timeout=45)
    if r_m.returncode == 0:
        return True
    # 바이너리(.xlsx) 등 add/add 충돌 시 로컬 PUBLISH_FILES는 ours, 원격 트리거는 theirs로 강제 정리
    r_u = _run_cmd(["git", "diff", "--name-only", "--diff-filter=U"], timeout=20)
    unmerged = [ln.strip() for ln in (r_u.stdout or "").splitlines() if ln.strip()]
    if unmerged:
        for fn in unmerged:
            if fn == "pc_remote_trigger.json":
                _run_cmd(["git", "checkout", "--theirs", "--", fn], timeout=15)
            else:
                _run_cmd(["git", "checkout", "--ours", "--", fn], timeout=15)
            _run_cmd(["git", "add", "--", fn], timeout=15)
        r_cm = _run_cmd(["git", "commit", "--no-edit"], timeout=30)
        if r_cm.returncode == 0:
            return True
    _cleanup_stuck_git_state()
    return False


def _is_worker_mode():
    return os.path.isfile(WORKER_MODE_PATH)


def _ensure_worker_requirements():
    """워커 전용 PC에서 requirements.txt 변경 시 패키지를 자동 동기화합니다."""
    req_path = os.path.join(HERE, "requirements.txt")
    if not os.path.isfile(req_path):
        return
    try:
        import hashlib
        with open(req_path, "rb") as f:
            cur_hash = hashlib.md5(f.read()).hexdigest()
        prev_hash = ""
        if os.path.isfile(WORKER_REQ_HASH_PATH):
            with open(WORKER_REQ_HASH_PATH, "r", encoding="utf-8") as f:
                prev_hash = f.read().strip()
        if cur_hash != prev_hash:
            _log("  -> [워커모드] requirements.txt 변경 감지 → 패키지 자동 설치")
            rp = _run_cmd([sys.executable, "-m", "pip", "install", "-q", "-r", req_path], timeout=300)
            if rp.returncode == 0:
                with open(WORKER_REQ_HASH_PATH, "w", encoding="utf-8") as f:
                    f.write(cur_hash)
                _log("  -> [워커모드] 패키지 동기화 완료")
            else:
                _log(f"  [경고] pip install 실패: {rp.stderr.strip()[-180:]}")
    except Exception as e:
        _log(f"  [경고] requirements 자동 체크 오류: {e}")


def _ensure_worker_tasks():
    """워커 전용 PC에서 register_pc_tasks.ps1 변경 시 작업 스케줄러를 자동 재등록합니다."""
    if os.name != "nt":
        return
    ps1_path = os.path.join(HERE, "register_pc_tasks.ps1")
    if not os.path.isfile(ps1_path):
        return
    try:
        import hashlib
        with open(ps1_path, "rb") as f:
            cur_hash = hashlib.md5(f.read()).hexdigest()
        prev_hash = ""
        if os.path.isfile(WORKER_TASKS_HASH_PATH):
            with open(WORKER_TASKS_HASH_PATH, "r", encoding="utf-8") as f:
                prev_hash = f.read().strip()
        if cur_hash != prev_hash:
            _log("  -> [워커모드] register_pc_tasks.ps1 변경 감지 → 작업 스케줄러 자동 갱신")
            rp = _run_cmd(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1_path],
                timeout=60,
            )
            if rp.returncode == 0:
                with open(WORKER_TASKS_HASH_PATH, "w", encoding="utf-8") as f:
                    f.write(cur_hash)
                _log("  -> [워커모드] 작업 스케줄러 자동 갱신 완료!")
            else:
                _log(f"  [경고] 작업 스케줄러 자동 갱신 실패(관리자 권한 필요 시 PC_자동업데이트_등록.bat 1회 실행): {rp.stderr.strip()[-160:]}")
    except Exception as e:
        _log(f"  [경고] 작업 스케줄러 자동 체크 오류: {e}")


def _sync_from_github():
    _cleanup_stuck_git_state()
    r1 = _run_cmd(["git", "fetch", "origin", "main"], timeout=45)
    if r1.returncode != 0:
        _log(f"[경고] git fetch 실패: {r1.stderr.strip()[:160]}")
        return
    if _is_worker_mode():
        # 24시간 수집 전용 워커 PC: 메인 PC가 GitHub에 올린 최신 소스를 충돌 없이 100% 동기화 (.env 등은 .gitignore로 보존)
        r_head_before = _run_cmd(["git", "rev-parse", "--short", "HEAD"], timeout=15)
        r_rst = _run_cmd(["git", "reset", "--hard", "origin/main"], timeout=45)
        if r_rst.returncode == 0:
            r_head_after = _run_cmd(["git", "rev-parse", "--short", "HEAD"], timeout=15)
            hb = (r_head_before.stdout or "").strip()
            ha = (r_head_after.stdout or "").strip()
            if hb and ha and hb != ha:
                _log(f"  -> [워커모드] 최신 소스 자동 반영 완료 ({hb} -> {ha})")
            _ensure_worker_requirements()
            _ensure_worker_tasks()
            return
        _log(f"[경고] 워커모드 reset 실패 → 일반 pull로 폴백: {r_rst.stderr.strip()[:160]}")

    r2 = _run_cmd(["git", "pull", "--rebase", "--autostash", "origin", "main"], timeout=60)
    if r2.returncode != 0:
        _log(f"[경고] git pull --rebase 충돌 → 로컬 우선 자동 병합(merge -X ours)으로 복구 시도")
        _cleanup_stuck_git_state()
        if _merge_remote_prefer_local():
            _log("★ 원격 분기 자동 병합 복구 완료")
        else:
            _log(f"[경고] 자동 병합 복구 실패: {r2.stderr.strip()[:160]}")


def _record_pc_sync_state(modes_updated):
    state = {"host": "PC", "updatedAt": "", "modes": {}}
    had_alert = False
    if os.path.isfile(SYNC_STATE_PATH):
        try:
            with open(SYNC_STATE_PATH, "r", encoding="utf-8") as f:
                old = json.load(f)
            if isinstance(old, dict):
                state["modes"] = dict(old.get("modes") or {})
                if float(old.get("lastAlertTs") or 0) > 0:
                    had_alert = True
        except Exception:
            pass
    now_ts = int(time.time())
    now_str = _now_kst().strftime("%Y-%m-%d %H:%M")
    state["host"] = "PC"
    # 워커 전용 PC(.worker_mode)가 아닌 메인 노트북에서 원격 수급 백업만 실행한 경우,
    # 기존 삼성 노트북 워커의 중단 경고 상태(lastAlertTs)를 보존하고 오복구 알림을 막습니다.
    if not _is_worker_mode():
        had_alert = False
        try:
            if os.path.isfile(SYNC_STATE_PATH):
                _old_st = json.load(open(SYNC_STATE_PATH, "r", encoding="utf-8")) or {}
                if _old_st.get("lastAlertTs"):
                    state["lastAlertTs"] = _old_st["lastAlertTs"]
                if _old_st.get("lastAlertAt"):
                    state["lastAlertAt"] = _old_st["lastAlertAt"]
        except Exception:
            pass
    state["updatedAt"] = now_str
    for m in modes_updated:
        state["modes"][m] = {"ts": now_ts, "at": now_str}
    with open(SYNC_STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)
    return had_alert


def _verify_index_html_integrity():
    """배포 직전 index.html 핵심 함수 누락·손상 여부를 점검합니다 (에디터 미저장 버퍼 사고 방지)."""
    idx_path = os.path.join(HERE, "index.html")
    ver_path = os.path.join(HERE, "version.json")
    if not os.path.isfile(idx_path):
        return False, "index.html 없음"
    try:
        with open(idx_path, "r", encoding="utf-8") as f:
            html = f.read()
    except Exception as e:
        return False, f"index.html 읽기 실패: {e}"

    required_tokens = [
        "const PAGE_BUILD_ID = ",
        "function initAutoRefreshWatcher()",
        "function selectHomeView(",
        "function selectKrMarketView(",
        "function renderKrThemeMapBottom(",
        "function applyNavState(",
    ]
    missing = [tok for tok in required_tokens if tok not in html]
    if missing:
        return False, f"index.html 핵심 코드 누락({', '.join(missing[:3])}) — 배포 중단"

    if os.path.isfile(ver_path):
        try:
            with open(ver_path, "r", encoding="utf-8") as vf:
                v = json.load(vf)
            bid = str(v.get("buildId") or "")
            if bid and f'const PAGE_BUILD_ID = "{bid}"' not in html:
                return False, f"version.json({bid})과 index.html PAGE_BUILD_ID 불일치"
        except Exception as e:
            return False, f"version.json 검증 실패: {e}"
    return True, "OK"


def _publish_to_github(mode_label):
    ok_html, html_msg = _verify_index_html_integrity()
    if not ok_html:
        _log(f"[치명] {html_msg} (GitHub 푸시 취소 — 에디터에 열려 있는 kospi200_yoy.py 상태 확인 필요)")
        return False
    existing = [f for f in PUBLISH_FILES if os.path.isfile(os.path.join(HERE, f))]
    if not existing:
        return False
    r_add = _run_cmd(["git", "add"] + existing, timeout=30)
    if r_add.returncode != 0:
        _log(f"[오류] git add 실패: {r_add.stderr.strip()[:160]}")
        return False
    r_diff = _run_cmd(["git", "diff", "--staged", "--quiet"], timeout=20)
    if r_diff.returncode == 0:
        _log("변경된 파일이 없어 커밋을 건너뜁니다.")
        return True
    msg = f"PC auto-update: {mode_label} ({_now_kst().strftime('%Y-%m-%d %H:%M')})"
    r_cm = _run_cmd(["git", "commit", "-m", msg], timeout=30)
    if r_cm.returncode != 0:
        _log(f"[오류] git commit 실패: {r_cm.stderr.strip()[:160]}")
        return False

    r_push = _run_cmd(["git", "push", "origin", "main"], timeout=60)
    if r_push.returncode == 0:
        _log(f"★ GitHub 푸시 완료: {msg}")
        return True

    # 원격에 동시 커밋이 생겼으면(GitHub Actions/원격 트리거 등) 로컬 최신 데이터 우선 병합 후 재푸시
    _log("원격 변경 감지 → 로컬 우선 병합 후 재푸시 시도...")
    _run_cmd(["git", "fetch", "origin", "main"], timeout=45)
    if not _merge_remote_prefer_local():
        _log("[오류] 원격 병합 실패 — 다음 주기 재시도")
        return False
    r_push2 = _run_cmd(["git", "push", "origin", "main"], timeout=60)
    if r_push2.returncode == 0:
        _log(f"★ GitHub 병합 재푸시 완료: {msg}")
        return True
    _log(f"[오류] git push 최종 실패: {r_push2.stderr.strip()[:200]}")
    return False


def _has_due_us_macro_release(now_ts=None):
    """us_macro_indicators.json의 upcomingFeed 발표 예정 시각이 +1분~+90분 경과했는지 판별.
    실제 발표 직후 3분 간격으로 감지하여 즉시 수집·웹 갱신·텔레그램 알림을 트리거합니다."""
    now_ts = float(now_ts if now_ts is not None else time.time())
    # 3분(180초) 쿨다운 체크 (발표 직후 데이터 전파 지연 시 3분마다 재시도)
    try:
        if os.path.isfile(US_MACRO_REL_CHECK_TS_PATH):
            last_chk = float(open(US_MACRO_REL_CHECK_TS_PATH, "r", encoding="utf-8").read().strip() or 0)
            if (now_ts - last_chk) < 180:
                return False, []
    except Exception:
        pass

    um_path = os.path.join(HERE, "us_macro_indicators.json")
    if not os.path.isfile(um_path):
        return False, []
    try:
        with open(um_path, "r", encoding="utf-8") as f:
            um = json.load(f) or {}
    except Exception:
        return False, []

    due_labels = []
    for ev in (um.get("upcomingFeed") or []):
        if not isinstance(ev, dict):
            continue
        du = str(ev.get("dateUtc") or "").strip()
        if not du:
            continue
        try:
            dt_utc = datetime.fromisoformat(du.replace("Z", "+00:00"))
            rel_ts = dt_utc.timestamp()
            elapsed = now_ts - rel_ts
            # 예정 발표 시각 +1분 ~ +90분 이내이면 즉시 감지 대상
            if 60 <= elapsed <= 5400:
                due_labels.append(str(ev.get("shortKo") or ev.get("indicatorId") or ""))
        except Exception:
            continue
    return (len(due_labels) > 0), due_labels


def _should_send_telegram(mode, force):
    if force:
        return True
    # 반도체 재고순환·트렌드포스(08:10)·새벽 거시/유가(01:00) 정기 체크는 텔레그램 알림 생략 (수동 --force 시에만 발송)
    if mode in ("semicon", "trendforce", "macro_night", "us_news"):
        return False
    if mode != "kr":
        return True
    now = _now_kst()
    # 08:00~08:59 NXT 프리마켓 2분 단위 갱신 중에는 08:00(개장)/08:30(중반)/08:49(마감) 핵심 시점에만 알림
    if now.hour == 8:
        return now.minute in (0, 1, 30, 31, 49)
    # 09:00~15:34 KRX 정규장 2분 단위 갱신 중에는 09:00/10:00/12:00/14:00 핵심 정시 체크포인트에만 알림 (텔레그램 도배 방지)
    if (9 <= now.hour <= 14) or (now.hour == 15 and now.minute <= 34):
        return (now.hour in (9, 10, 12, 14) and now.minute <= 1)
    # 15:35~15:39 KRX 정규장 마감은 15:37 1회만 알림
    if now.hour == 15 and 35 <= now.minute <= 39:
        return now.minute == 37
    # 15:40~19:59 NXT 애프터마켓 5분 단위 갱신 중에는 텔레그램 생략 (20:02 최종 마감만 발송)
    if (now.hour == 15 and now.minute >= 40) or (16 <= now.hour <= 19):
        return False
    # 20:00~20:05 NXT 최종 마감은 20:02 1회만 알림
    if now.hour == 20:
        return now.minute == 2
    return True


def _should_run_kr_tick(now, last_ts, now_epoch=None):
    """kr_tick 실행 여부를 판별합니다.
    - 평일(월~금) 08:00~15:30: 2분 단위 (:00, :02, ..., :30)
    - 평일(월~금) 15:31~20:05: 5분 단위 (:35, :40, ..., :05) + 15:37(정규장 마감)/20:02(최종 마감)
    """
    hm_min = now.hour * 60 + now.minute
    if now.weekday() >= 5 or hm_min < 8 * 60 or hm_min > 20 * 60 + 5:
        return False
    cur_epoch = time.time() if now_epoch is None else float(now_epoch)
    age = (cur_epoch - float(last_ts or 0)) if last_ts else 1e9

    # 08:00 ~ 15:30: 2분 단위
    if hm_min <= 15 * 60 + 30:
        if age < 60:
            return False
        if (now.minute % 2 != 0) and age < 150:
            return False
        return True

    # 15:31 ~ 20:05: 5분 단위 (+ 15:37 정규장 마감 / 20:02 NXT 최종 마감 정밀 실행)
    is_close_pin = hm_min in (15 * 60 + 37, 20 * 60 + 2)
    if is_close_pin:
        return age >= 60
    if age < 120:
        return False
    if (now.minute % 5 != 0) and age < 330:
        return False
    return True


def run_update(mode, force=False, dry_run=False):
    mode = str(mode or "").strip().lower()
    now = _now_kst()

    # kr_tick: 평일 08:00~15:30(2분 단위) / 15:31~20:05(5분 단위 + 15:37/20:02 마감)
    # + 매일 새벽 01:00~01:25 KST에 미국 거시지표·WTI/디젤 스프레드(macro_night) 1회 자동 실행 (잠금/로그오프 상태 보장)
    if mode == "kr_tick":
        if not force:
            st = {}
            if os.path.isfile(SYNC_STATE_PATH):
                try:
                    with open(SYNC_STATE_PATH, "r", encoding="utf-8") as f:
                        st = json.load(f) or {}
                except Exception:
                    st = {}
            # 미국 10대 핵심 거시지표(CPI·PCE·고용·GDP·FOMC 등) 예정 발표 시각 직후(+1분~+90분) 자동 감지
            _has_due_um, _due_um_labels = _has_due_us_macro_release()
            if _has_due_um:
                mode = "us_macro_release"
            if mode == "kr_tick" and now.hour == 1 and 0 <= now.minute <= 25:
                last_mn_at = str(((st.get("modes") or {}).get("macro_night") or {}).get("at") or "")
                if not last_mn_at.startswith(now.strftime("%Y-%m-%d")):
                    mode = "macro_night"
            # 매일 아침 06:30~06:55 KST 국내·해외 주요 경제 뉴스 정기 1회 갱신
            if mode == "kr_tick" and now.hour == 6 and 30 <= now.minute <= 55:
                last_en_at = str(((st.get("modes") or {}).get("econ_news") or {}).get("at") or "")
                if not last_en_at.startswith(now.strftime("%Y-%m-%d")):
                    mode = "econ_news"
            # 미국 모닝 브리핑 신규 뉴스 자동 갱신 (월~토 06:18~09:02 KST, 15분 간격 · 평일 08시대는 kr 모드에 편승)
            if mode == "kr_tick" and now.weekday() <= 5:
                _hm_now = now.hour * 60 + now.minute
                _start_hm = (5 * 60 + 25) if _is_ny_dst_now() else (6 * 60 + 18)
                _in_us_news_win = (_start_hm <= _hm_now < 8 * 60) or (now.weekday() == 5 and _start_hm <= _hm_now <= 9 * 60 + 2)
                if _in_us_news_win:
                    _last_un = 0.0
                    try:
                        if os.path.isfile(US_NEWS_CHECK_TS_PATH):
                            _last_un = float(open(US_NEWS_CHECK_TS_PATH, "r", encoding="utf-8").read().strip() or 0)
                    except Exception:
                        _last_un = 0.0
                    if (time.time() - _last_un) >= 900:
                        mode = "us_news"
            if mode == "kr_tick":
                last_ts = float(((st.get("modes") or {}).get("kr") or {}).get("ts") or 0)
                if _should_run_kr_tick(now, last_ts):
                    mode = "kr"
                else:
                    # 평일·주말 07:00~23:30 KST 사이 15분 간격으로 중요 경제 속보 감시 (신규 속보 있을 때만 갱신·알림)
                    _hm_b = now.hour * 60 + now.minute
                    if 7 * 60 <= _hm_b <= 23 * 60 + 30:
                        _last_eb = 0.0
                        try:
                            if os.path.isfile(ECON_BRK_CHECK_TS_PATH):
                                _last_eb = float(open(ECON_BRK_CHECK_TS_PATH, "r", encoding="utf-8").read().strip() or 0)
                        except Exception:
                            _last_eb = 0.0
                        if (time.time() - _last_eb) >= 900:
                            mode = "econ_breaking"
                    if mode == "kr_tick":
                        return 0
        else:
            mode = "kr"

    # 미국 모닝 브리핑은 서머타임(EDT: 05시대) / 표준시(EST: 06시대) 자동 판별
    if mode == "us" and not force:
        is_edt = _is_ny_dst_now()
        if is_edt and now.hour == 6:
            _log("서머타임(EDT) 기간이므로 06시 예약 실행은 건너뜁니다 (05:15 완료).")
            return 0
        if (not is_edt) and now.hour == 5:
            _log("겨울 표준시(EST) 기간이므로 05시 예약 실행은 건너뜁니다 (06:15 실행 예정).")
            return 0

    if dry_run:
        _log(f"[DRY-RUN] mode={mode}, force={force}, kst={now.strftime('%H:%M')}, ny_edt={_is_ny_dst_now()}")
        return 0

    _trim_log_if_large()
    if not _acquire_lock():
        return 0

    py = sys.executable
    try:
        _log(f"=== PC 직접 업데이트 시작: mode={mode} (KST {now.strftime('%H:%M')}) ===")
        _sync_from_github()

        updated_modes = []
        notify_mode = mode

        if mode == "us":
            r = _run_cmd([py, "us_market.py", "--no-push"], timeout=300)
            if r.returncode != 0:
                _log(f"[오류] us_market.py 실패(code={r.returncode}): {r.stderr.strip()[-240:]}")
                return r.returncode
            try:
                with open(US_NEWS_CHECK_TS_PATH, "w", encoding="utf-8") as _uf:
                    _uf.write(str(int(time.time())))
            except Exception:
                pass
            updated_modes.append("us")

        elif mode == "us_macro_release":
            um_path = os.path.join(HERE, "us_macro_indicators.json")
            prev_sig = ""
            try:
                if os.path.isfile(um_path):
                    prev_sig = str((json.load(open(um_path, "r", encoding="utf-8")) or {}).get("dataSig") or "")
            except Exception:
                prev_sig = ""
            _log("  -> [미국 거시지표 발표 감지] us_macro_indicators.py 즉시 수집 실행 중...")
            rum = _run_cmd([py, "us_macro_indicators.py", "--no-build"], timeout=120)
            try:
                with open(US_MACRO_REL_CHECK_TS_PATH, "w", encoding="utf-8") as _mf:
                    _mf.write(str(int(time.time())))
            except Exception:
                pass
            if rum.returncode != 0:
                _log(f"  [경고] us_macro_indicators.py 실패: {rum.stderr.strip()[-180:]}")
                return rum.returncode
            new_sig = ""
            try:
                if os.path.isfile(um_path):
                    new_sig = str((json.load(open(um_path, "r", encoding="utf-8")) or {}).get("dataSig") or "")
            except Exception:
                new_sig = ""
            if (not force) and prev_sig and new_sig == prev_sig:
                _log("  -> [미국 거시지표 발표 대기] 실제 수치 아직 미반영 — 3분 뒤 재확인")
                return 0
            _log("  -> [미국 거시지표 발표 반영!] index.html 갱신 및 알림 발송 진행")
            _run_cmd([py, "kospi200_yoy.py", "--html", "--no-push"], timeout=180)
            updated_modes.append("us_macro")
            notify_mode = "us_macro_release"

        elif mode == "econ_news":
            _log("  -> [주요 경제 뉴스 · 06:30 정기] kr_econ_news.py --build 실행 중...")
            ren = _run_cmd([py, "kr_econ_news.py", "--build"], timeout=120)
            try:
                with open(ECON_BRK_CHECK_TS_PATH, "w", encoding="utf-8") as _ef:
                    _ef.write(str(int(time.time())))
            except Exception:
                pass
            if ren.returncode != 0:
                _log(f"[오류] kr_econ_news.py 실패(code={ren.returncode}): {ren.stderr.strip()[-200:]}")
                return ren.returncode
            updated_modes.append("econ_news")
            notify_mode = "econ_news"

        elif mode == "econ_breaking":
            _log("  -> [중요 경제 속보 감시] kr_econ_news.py --breaking-only 실행 중...")
            reb = _run_cmd([py, "kr_econ_news.py", "--breaking-only", "--build"], timeout=90)
            try:
                with open(ECON_BRK_CHECK_TS_PATH, "w", encoding="utf-8") as _ef:
                    _ef.write(str(int(time.time())))
            except Exception:
                pass
            if reb.returncode != 0:
                _log(f"  [경고] 중요 경제 속보 체크 실패: {reb.stderr.strip()[-180:]}")
                return reb.returncode
            if "BREAKING_NEW=1" not in (reb.stdout or ""):
                _log("  -> [중요 경제 속보] 신규 속보 없음 — 커밋 생략")
                return 0
            _log("  -> [🚨 중요 경제 속보 감지!] index.html 갱신 및 즉시 알림 진행")
            updated_modes.append("econ_breaking")
            notify_mode = "econ_breaking"

        elif mode == "us_news":
            _log("  -> [미국 모닝 뉴스 체크] us_market.py --news-only 실행 중...")
            rn = _run_cmd([py, "us_market.py", "--news-only", "--build", "--no-push"], timeout=90)
            try:
                with open(US_NEWS_CHECK_TS_PATH, "w", encoding="utf-8") as _uf:
                    _uf.write(str(int(time.time())))
            except Exception:
                pass
            if rn.returncode != 0:
                _log(f"  [경고] 미국 모닝 뉴스 갱신 실패: {rn.stderr.strip()[-180:]}")
                return rn.returncode
            if "US_NEWS_CHANGED=1" not in (rn.stdout or ""):
                _log("  -> [미국 모닝 뉴스] 새로운 뉴스 없음 — 커밋 생략")
                return 0
            _log("  -> [미국 모닝 뉴스] 신규 기사 감지 → index.html 갱신 완료")
            updated_modes.append("us_news")

        elif mode == "kr":
            # 평일 08:00~09:02 KST에는 15분마다 미국 모닝 뉴스 신규 기사도 함께 체크 (2~3초)
            if now.weekday() < 5 and (now.hour == 8 or (now.hour == 9 and now.minute <= 2)):
                try:
                    _last_un = 0.0
                    if os.path.isfile(US_NEWS_CHECK_TS_PATH):
                        _last_un = float(open(US_NEWS_CHECK_TS_PATH, "r", encoding="utf-8").read().strip() or 0)
                    if (time.time() - _last_un) >= 900:
                        _log("  -> [미국 모닝 뉴스 · 09시까지 자동갱신] us_market.py --news-only 실행 중...")
                        _rn = _run_cmd([py, "us_market.py", "--news-only", "--no-push"], timeout=60)
                        with open(US_NEWS_CHECK_TS_PATH, "w", encoding="utf-8") as _uf:
                            _uf.write(str(int(time.time())))
                        if "US_NEWS_CHANGED=1" in (_rn.stdout or ""):
                            _log("  -> [미국 모닝 뉴스] 신규 기사 반영 완료!")
                            updated_modes.append("us_news")
                except Exception as _une:
                    _log(f"  [경고] 미국 모닝 뉴스 체크 오류(계속 진행): {_une}")
            # 일본 도쿄거래소(TSE 15:30 마감) 직후 하루 1회 일본 52주·역사적 신고가 최종 마감 반영
            if now.weekday() < 5 and now.hour == 15 and 34 <= now.minute <= 50:
                try:
                    _nh_need_jp = True
                    _nh_path = os.path.join(HERE, "global_newhighs.json")
                    if os.path.isfile(_nh_path):
                        with open(_nh_path, "r", encoding="utf-8") as _nf:
                            _njp = (json.load(_nf) or {}).get("jp") or {}
                        if _njp.get("tradeDate") == now.strftime("%Y-%m-%d") and _njp.get("sessionStatus") == "장마감":
                            _nh_need_jp = False
                    if _nh_need_jp:
                        _log("  -> [일본 신고가 · TSE 마감] global_newhighs.py --jp-only 실행 중...")
                        rjp = _run_cmd([py, "global_newhighs.py", "--jp-only", "--no-build"], timeout=120)
                        if rjp.returncode != 0:
                            _log(f"  [경고] 일본 신고가 갱신 오류(계속 진행): {rjp.stderr.strip()[-180:]}")
                except Exception as _e:
                    _log(f"  [경고] 일본 신고가 체크 오류(계속 진행): {_e}")
            # 정규장 마감(15:37) 및 NXT 최종 마감(20:02) 시 투자자 기간별 히스토리(일간·주간·월간·연간) 1초 증분 반영
            if now.weekday() < 5 and ((now.hour == 15 and 35 <= now.minute <= 45) or (now.hour == 20 and 0 <= now.minute <= 10)):
                try:
                    _log("  -> [투자자 기간별 히스토리] kr_investor_history.py 증분 갱신")
                    r_ih = _run_cmd([py, "kr_investor_history.py", "--no-build"], timeout=60)
                    _log("  -> [국내 섹터 주간·월간·연간] kr_sector_history.py 갱신")
                    _run_cmd([py, "kr_sector_history.py"], timeout=90)
                    _log("  -> [반도체 시차 0일 선행 보드] semicon_leading.py 갱신")
                    _run_cmd([py, "semicon_leading.py", "--no-build"], timeout=60)
                    if _has_data_go_kr_key():
                        _log("  -> [기판 수출·단가·선행 보드] customs_substrate_export.py 갱신")
                        _run_cmd([py, "customs_substrate_export.py", "--no-build"], timeout=90)
                        _log("  -> [기판 장비 사이클·선행 보드] customs_substrate_equip.py 갱신")
                        _run_cmd([py, "customs_substrate_equip.py", "--no-build"], timeout=90)
                        _log("  -> [기판 장비 4개사 시군구·DART 추적] substrate_equip_companies.py 갱신")
                        _run_cmd([py, "substrate_equip_companies.py", "--no-build"], timeout=90)
                        _log("  -> [업종별 수출입 사이클] customs_sector_trade.py 갱신")
                        _run_cmd([py, "customs_sector_trade.py", "--no-build"], timeout=150)
                        _log("  -> [관세청 10일 잠정 수출입] customs_ten_day.py 갱신")
                        _run_cmd([py, "customs_ten_day.py", "--no-build"], timeout=60)
                        _log("  -> [업종별 주요기업 시군구 수출입] sector_trade_companies.py 갱신")
                        _run_cmd([py, "sector_trade_companies.py", "--no-build"], timeout=150)
                    _run_cmd([py, "market_calendar.py", "--no-build"], timeout=30)
                    _run_cmd([py, "dart_orders_history.py", "--no-build"], timeout=120)
                    if r_ih.returncode != 0:
                        _log(f"  [경고] kr_investor_history.py 오류(계속 진행): {r_ih.stderr.strip()[-160:]}")
                except Exception as _ihe:
                    _log(f"  [경고] kr_investor_history.py 예외(계속 진행): {_ihe}")
            # 평일 아침 10:10경 (10:08~10:25) 전일 사모 시총대비 TOP50 → 당일 투신 순매수 교차 포착 (1일 1회 + 텔레그램 알림)
            if now.weekday() < 5 and now.hour == 10 and 8 <= now.minute <= 25:
                try:
                    _pt_path = os.path.join(HERE, "kr_private_trust.json")
                    _pt_done_today = False
                    if os.path.isfile(_pt_path):
                        with open(_pt_path, "r", encoding="utf-8") as _ptf:
                            _pt_d = json.load(_ptf) or {}
                        if str(_pt_d.get("latestDate") or "") == now.strftime("%Y-%m-%d"):
                            _pt_done_today = True
                    if not _pt_done_today:
                        _log("  -> [💼→🏦 사모→투신 10:10 교차 포착] private_to_trust.py 실행 중...")
                        _rpt = _run_cmd([py, "private_to_trust.py", "--no-build"], timeout=60)
                        if _rpt.returncode == 0:
                            _log("  -> [💼→🏦 사모→투신] 텔레그램 알림 발송 중...")
                            _run_cmd([py, "telegram_notify.py", "private_trust"], timeout=30)
                            updated_modes.append("private_trust")
                        else:
                            _log(f"  [경고] private_to_trust.py 오류(계속 진행): {_rpt.stderr.strip()[-180:]}")
                except Exception as _pte:
                    _log(f"  [경고] 사모→투신 10:10 체크 예외(계속 진행): {_pte}")
            _log("  -> [국내장] kr_market.py 실행 중...")
            # 장중 15분마다 중요 경제 속보 동시 체크 (신규 속보 발견 시 즉시 텔레그램 발송 + kr_econ_news.json 반영)
            try:
                _last_eb = 0.0
                if os.path.isfile(ECON_BRK_CHECK_TS_PATH):
                    _last_eb = float(open(ECON_BRK_CHECK_TS_PATH, "r", encoding="utf-8").read().strip() or 0)
                if (time.time() - _last_eb) >= 900:
                    _reb = _run_cmd([py, "kr_econ_news.py", "--breaking-only"], timeout=60)
                    with open(ECON_BRK_CHECK_TS_PATH, "w", encoding="utf-8") as _ef:
                        _ef.write(str(int(time.time())))
                    if "BREAKING_NEW=1" in (_reb.stdout or ""):
                        _log("  -> [🚨 중요 경제 속보 감지(장중)] 텔레그램 즉시 알림 발송!")
                        _run_cmd([py, "telegram_notify.py", "econ_breaking"], timeout=30)
                        updated_modes.append("econ_breaking")
            except Exception as _ebe:
                _log(f"  [경고] 장중 속보 체크 오류(계속 진행): {_ebe}")
            r = _run_cmd([py, "kr_market.py", "--no-push"], timeout=300)
            if r.returncode != 0:
                _log(f"[오류] kr_market.py 실패(code={r.returncode}): {r.stderr.strip()[-240:]}")
                return r.returncode
            _log("  -> [국내장] kr_market.py 완료")
            updated_modes.append("kr")

        elif mode in ("reports", "reports_ind"):
            include_ind = (mode == "reports_ind") or force or (now.hour in (9, 16))
            if include_ind:
                _log("  -> [산업 리포트 · 매일 2회] industry_reports.py 실행")
                ri = _run_cmd([py, "industry_reports.py", "--no-push"], timeout=300)
                if ri.returncode != 0:
                    _log(f"  [경고] industry_reports.py 오류(계속 진행): {ri.stderr.strip()[-180:]}")
                else:
                    updated_modes.append("industry")
            _log("  -> [기업 리포트] kospi200_yoy.py --reports 실행")
            rr = _run_cmd([py, "kospi200_yoy.py", "--reports", "--no-push"], timeout=360)
            if rr.returncode != 0:
                _log(f"[오류] kospi200_yoy.py --reports 실패(code={rr.returncode}): {rr.stderr.strip()[-240:]}")
                return rr.returncode
            updated_modes.append("reports")
            notify_mode = "reports"

        elif mode == "flow":
            _log("  -> [수급 브리핑 · 키움 REST API] kiwoom_flow.py 실행")
            rf = _run_cmd([py, "kiwoom_flow.py", "--no-push"], timeout=360)
            if rf.returncode != 0:
                _log(f"[오류] kiwoom_flow.py 실패(code={rf.returncode}): {rf.stderr.strip()[-240:]}")
                return rf.returncode
            for _ln in (rf.stdout or "").splitlines():
                if any(k in _ln for k in ("저장 완료", "아직 없습니다", "최신일:")):
                    _log("  " + _ln.strip())
            updated_modes.append("flow")
            notify_mode = "flow"

        elif mode == "macro_night":
            _log("  -> [미국 10대 거시지표 · 새벽 01:00] us_macro_indicators.py 실행")
            rum = _run_cmd([py, "us_macro_indicators.py", "--no-build"], timeout=150)
            if rum.returncode != 0:
                _log(f"  [경고] us_macro_indicators.py 오류(계속 진행): {rum.stderr.strip()[-180:]}")
            _log("  -> [WTI·디젤 스프레드 · 새벽 01:00] energy_spread.py 실행")
            ren = _run_cmd([py, "energy_spread.py", "--no-build"], timeout=120)
            if ren.returncode != 0:
                _log(f"  [경고] energy_spread.py 오류(계속 진행): {ren.stderr.strip()[-180:]}")
            _log("  -> [웹 빌드] kospi200_yoy.py --html 실행")
            rh = _run_cmd([py, "kospi200_yoy.py", "--html", "--no-push"], timeout=180)
            if rh.returncode != 0:
                _log(f"[오류] index.html 빌드 실패(code={rh.returncode}): {rh.stderr.strip()[-240:]}")
                return rh.returncode
            updated_modes.append("macro_night")

        elif mode == "semicon":
            _log("  -> [미 금리·한국 부동산 · 08:10] macro_realestate.py 실행")
            rre = _run_cmd([py, "macro_realestate.py", "--no-build"], timeout=120)
            if rre.returncode != 0:
                _log(f"  [경고] macro_realestate.py 오류(계속 진행): {rre.stderr.strip()[-180:]}")
            _log("  -> [KB 18개 지역 아파트 · 08:10] kb_realestate_regions.py 실행")
            rkb = _run_cmd([py, "kb_realestate_regions.py", "--no-build"], timeout=120)
            if rkb.returncode != 0:
                _log(f"  [경고] kb_realestate_regions.py 오류(계속 진행): {rkb.stderr.strip()[-180:]}")
            _log("  -> [미국 10대 거시지표 · 08:10] us_macro_indicators.py 실행")
            rum = _run_cmd([py, "us_macro_indicators.py", "--no-build"], timeout=120)
            if rum.returncode != 0:
                _log(f"  [경고] us_macro_indicators.py 오류(계속 진행): {rum.stderr.strip()[-180:]}")
            _log("  -> [WTI·디젤 스프레드 · 08:10] energy_spread.py 실행")
            ren = _run_cmd([py, "energy_spread.py", "--no-build"], timeout=90)
            if ren.returncode != 0:
                _log(f"  [경고] energy_spread.py 오류(계속 진행): {ren.stderr.strip()[-180:]}")
            if _has_data_go_kr_key():
                _log("  -> [관세청 메모리 수출·단가 · 08:10] customs_memory_export.py 실행")
                rcm = _run_cmd([py, "customs_memory_export.py", "--no-build"], timeout=90)
                if rcm.returncode != 0:
                    _log(f"  [경고] customs_memory_export.py 오류(계속 진행): {rcm.stderr.strip()[-180:]}")
                elif "CUSTOMS_MEM_NEW_MONTH=1" in (rcm.stdout or ""):
                    _log("  -> [🚢 관세청 메모리 수출 신규 확정월 감지!] 텔레그램 알림 발송")
                    _run_cmd([py, "telegram_notify.py", "customs_memory"], timeout=30)
                    updated_modes.append("customs_memory")
                _log("  -> [관세청 기판 수출·단가·사이클 · 08:10] customs_substrate_export.py 실행")
                rcs = _run_cmd([py, "customs_substrate_export.py", "--no-build"], timeout=90)
                if rcs.returncode != 0:
                    _log(f"  [경고] customs_substrate_export.py 오류(계속 진행): {rcs.stderr.strip()[-180:]}")
                _log("  -> [관세청 기판 장비 사이클 · 08:10] customs_substrate_equip.py 실행")
                rcse = _run_cmd([py, "customs_substrate_equip.py", "--no-build"], timeout=90)
                if rcse.returncode != 0:
                    _log(f"  [경고] customs_substrate_equip.py 오류(계속 진행): {rcse.stderr.strip()[-180:]}")
                _log("  -> [기판 장비 4개사 시군구·DART 추적 · 08:10] substrate_equip_companies.py 실행")
                rsec = _run_cmd([py, "substrate_equip_companies.py", "--no-build"], timeout=90)
                if rsec.returncode != 0:
                    _log(f"  [경고] substrate_equip_companies.py 오류(계속 진행): {rsec.stderr.strip()[-180:]}")
                _log("  -> [업종별 수출입 사이클(9섹터+반도체장비수입) · 08:10] customs_sector_trade.py 실행")
                rcst = _run_cmd([py, "customs_sector_trade.py", "--no-build"], timeout=150)
                if rcst.returncode != 0:
                    _log(f"  [경고] customs_sector_trade.py 오류(계속 진행): {rcst.stderr.strip()[-180:]}")
                _log("  -> [업종별 주요기업 시군구 수출입(41개사) · 08:10] sector_trade_companies.py 실행")
                rstc = _run_cmd([py, "sector_trade_companies.py", "--no-build"], timeout=150)
                if rstc.returncode != 0:
                    _log(f"  [경고] sector_trade_companies.py 오류(계속 진행): {rstc.stderr.strip()[-180:]}")
                _log("  -> [관세청 10일 잠정 수출입 · 08:10] customs_ten_day.py 실행")
                _run_cmd([py, "customs_ten_day.py", "--no-build"], timeout=60)
            _log("  -> [증시 캘린더 · 08:10] market_calendar.py 실행")
            _run_cmd([py, "market_calendar.py", "--no-build"], timeout=30)
            _log("  -> [OpenDART 장기 수주 추이 · 08:10] dart_orders_history.py 실행")
            _run_cmd([py, "dart_orders_history.py", "--no-build"], timeout=120)
            _log("  -> [반도체 시차 0일 선행 보드 · 08:10] semicon_leading.py 실행")
            rsl = _run_cmd([py, "semicon_leading.py", "--no-build"], timeout=60)
            if rsl.returncode != 0:
                _log(f"  [경고] semicon_leading.py 오류(계속 진행): {rsl.stderr.strip()[-180:]}")
            _log("  -> [글로벌 AI 수요 (TSMC·빅테크 CapEx) · 08:10] global_ai_demand.py 실행")
            rga = _run_cmd([py, "global_ai_demand.py", "--no-build"], timeout=90)
            if rga.returncode != 0:
                _log(f"  [경고] global_ai_demand.py 오류(계속 진행): {rga.stderr.strip()[-180:]}")
            elif "TSMC_NEW_MONTH=1" in (rga.stdout or ""):
                _log("  -> [🇹🇼 TSMC 신규 월매출 발표 감지!] 텔레그램 알림 발송")
                _run_cmd([py, "telegram_notify.py", "tsmc_monthly"], timeout=30)
                updated_modes.append("tsmc_monthly")
            _now_d = _now_kst()
            if (_now_d.month == 12 and _now_d.day >= 28) or (_now_d.month == 1) or (_now_d.month == 2 and _now_d.day <= 5):
                _log("  -> [전략 #1 연말 ±5% → 1월말 효과] strategy_yearend.py 갱신")
                rsy = _run_cmd([py, "strategy_yearend.py"], timeout=180)
                if rsy.returncode != 0:
                    _log(f"  [경고] strategy_yearend.py 오류(계속 진행): {rsy.stderr.strip()[-180:]}")
            _log("  -> [트렌드포스 주간 리포트 · 08:10] trendforce_weekly.py 실행")
            rtf = _run_cmd([py, "trendforce_weekly.py", "--no-build" if _has_kosis_key() else "--no-push"], timeout=240)
            if rtf.returncode != 0:
                _log(f"  [경고] trendforce_weekly.py 오류(계속 진행): {rtf.stderr.strip()[-180:]}")
            else:
                updated_modes.append("trendforce")
            if not _has_kosis_key():
                _log("KOSIS_API_KEY가 없어 통계청 반도체 재고순환은 건너뜁니다 (트렌드포스만 반영).")
            else:
                _log("  -> [반도체 재고순환 · 08:10] kosis_semicon.py 실행")
                rk = _run_cmd([py, "kosis_semicon.py", "--no-push"], timeout=180)
                if rk.returncode != 0:
                    _log(f"[오류] kosis_semicon.py 실패(code={rk.returncode}): {rk.stderr.strip()[-240:]}")
                    return rk.returncode
                updated_modes.append("semicon")

        elif mode == "trendforce":
            _log("  -> [트렌드포스 주간 리포트] trendforce_weekly.py 실행")
            rtf = _run_cmd([py, "trendforce_weekly.py", "--no-push"], timeout=240)
            if rtf.returncode != 0:
                _log(f"[오류] trendforce_weekly.py 실패(code={rtf.returncode}): {rtf.stderr.strip()[-240:]}")
                return rtf.returncode
            updated_modes.append("trendforce")

        elif mode == "screener":
            # 트렌드포스 주간 리포트·현물가 (월요일 저녁 발간분 포함 저녁 20:08에도 체크)
            _log("  -> [투자자 기간별 히스토리] kr_investor_history.py 증분 갱신")
            _run_cmd([py, "kr_investor_history.py", "--no-build"], timeout=60)
            _log("  -> [국내 섹터 주간·월간·연간] kr_sector_history.py 갱신")
            _run_cmd([py, "kr_sector_history.py"], timeout=90)
            _log("  -> [트렌드포스 주간 리포트] trendforce_weekly.py 실행")
            rtf_s = _run_cmd([py, "trendforce_weekly.py", "--no-build"], timeout=240)
            if rtf_s.returncode != 0:
                _log(f"  [경고] trendforce_weekly.py 오류(계속 진행): {rtf_s.stderr.strip()[-180:]}")
            else:
                updated_modes.append("trendforce")
            # 통계청 반도체 재고순환은 오전 08:10 단독 스케줄(StockScreener_Semicon) 및 오후 16:12(2차 확인)에 실행
            if _has_kosis_key() and (force or now.hour >= 12):
                _log("  -> [반도체 재고순환] kosis_semicon.py 실행")
                _run_cmd([py, "kosis_semicon.py", "--no-push"], timeout=180)
                updated_modes.append("semicon")
            _log("  -> [코스피/코스닥 200] kospi200_yoy.py --screener 실행")
            rs = _run_cmd([py, "kospi200_yoy.py", "--screener", "--no-push"], timeout=1500)
            if rs.returncode != 0:
                _log(f"[오류] kospi200_yoy.py --screener 실패(code={rs.returncode}): {rs.stderr.strip()[-240:]}")
                return rs.returncode
            updated_modes.append("screener")

        elif mode == "all":
            _run_cmd([py, "trendforce_weekly.py", "--no-build"], timeout=240)
            if _has_data_go_kr_key():
                _run_cmd([py, "customs_memory_export.py", "--no-build"], timeout=90)
                _run_cmd([py, "customs_substrate_export.py", "--no-build"], timeout=90)
                _run_cmd([py, "customs_substrate_equip.py", "--no-build"], timeout=90)
                _run_cmd([py, "substrate_equip_companies.py", "--no-build"], timeout=90)
                _run_cmd([py, "customs_sector_trade.py", "--no-build"], timeout=150)
                _run_cmd([py, "sector_trade_companies.py", "--no-build"], timeout=150)
            _run_cmd([py, "semicon_leading.py", "--no-build"], timeout=60)
            _run_cmd([py, "global_ai_demand.py", "--no-build"], timeout=90)
            if _has_kosis_key():
                _run_cmd([py, "kosis_semicon.py", "--no-push"], timeout=180)
            _run_cmd([py, "us_market.py", "--no-push"], timeout=300)
            _run_cmd([py, "kr_market.py", "--no-push"], timeout=300)
            _run_cmd([py, "industry_reports.py", "--no-push"], timeout=300)
            ra = _run_cmd([py, "kospi200_yoy.py", "--no-push"], timeout=1500)
            if ra.returncode != 0:
                _log(f"[오류] kospi200_yoy.py 전체 실행 실패: {ra.stderr.strip()[-240:]}")
                return ra.returncode
            updated_modes.extend(["us", "kr", "industry", "reports", "screener"])
            notify_mode = "all"

        else:
            _log(f"[오류] 알 수 없는 모드: {mode}")
            return 2

        had_worker_alert = _record_pc_sync_state(updated_modes)

        # index.html 무결성 통과 시에만 텔레그램 중복 체크·발송 → 갱신된 telegram_notify_state.json을 같은 커밋에 함께 푸시
        ok_html_pre, _ = _verify_index_html_integrity()
        if ok_html_pre:
            if had_worker_alert:
                _run_cmd([py, "telegram_notify.py", "worker_recovered"], timeout=30)

            if _should_send_telegram(mode, force):
                r_tg = _run_cmd([py, "telegram_notify.py", notify_mode], timeout=30)
                if r_tg.stdout and r_tg.stdout.strip():
                    for ln in r_tg.stdout.strip().splitlines():
                        _log(f"  {ln.strip()}")
            else:
                _log(f"텔레그램 정기 알림 제외 구간(mode={mode}) — 발송 생략")

        _publish_to_github(mode)

        _log(f"=== PC 직접 업데이트 완료: mode={mode} ===")
        return 0
    finally:
        _release_lock()


def check_pc_fresh_skip(mode, cron=""):
    """GitHub Actions 예약 실행(schedule) 시 PC가 이미 방금 업데이트했는지(또는 정상 가동 중인지) 확인합니다."""
    if not os.path.isfile(SYNC_STATE_PATH):
        return ""
    try:
        with open(SYNC_STATE_PATH, "r", encoding="utf-8") as f:
            d = json.load(f)
        modes = d.get("modes") or {}
        now = time.time()
        # GitHub Actions 크론이 1~2시간 지연 실행되어도 PC가 직전 슬롯을 이미 완료했으면 중복 실행 방지
        limits = {"kr": 240, "reports": 7200, "us": 10800, "screener": 10800, "semicon": 10800, "econ_news": 7200}
        lim = limits.get(mode, 3600)
        ent = modes.get(mode) or {}
        age = now - float(ent.get("ts") or 0)
        if age < lim:
            # 09:15 / 16:03 산업 리포트 포함 슬롯은 industry 갱신도 함께 확인
            if mode == "reports" and cron in ("15 0 * * *", "3 7 * * *"):
                ind_age = now - float((modes.get("industry") or {}).get("ts") or 0)
                if ind_age >= lim:
                    return ""
            return f"PC already updated '{mode}' {int(age)}s ago ({ent.get('at', '-')})"

        # 평일 장중(08:00~20:05)에 삼성 노트북 워커가 최근 15분 내 정상 하트비트를 보내고 있으면
        # 지연된 GitHub Actions 백업 크론의 이중 실행·알림을 차단
        latest_ts = max((float(v.get("ts") or 0) for v in modes.values() if isinstance(v, dict)), default=0.0)
        if latest_ts > 0 and (now - latest_ts) < 900 and mode in ("reports", "kr", "semicon"):
            return f"PC worker is alive (last heartbeat {int(now - latest_ts)}s ago) — skip delayed backup '{mode}'"
    except Exception:
        pass
    return ""


def poll_remote_trigger():
    """웹페이지 '즉시 업데이트 → 수급 브리핑(PC 자동실행)' 원격 요청 신호를 1분마다 초경량 확인합니다."""
    # 다른 업데이트가 이미 실행 중이면 굳이 대기하지 않고 다음 분에 확인
    if os.path.exists(LOCK_PATH):
        return 0
    state = {"lastSha": "", "lastTriggerId": ""}
    if os.path.isfile(REMOTE_STATE_PATH):
        try:
            with open(REMOTE_STATE_PATH, "r", encoding="utf-8") as f:
                old = json.load(f)
            if isinstance(old, dict):
                state.update(old)
        except Exception:
            pass

    r_ls = _run_cmd(["git", "ls-remote", "origin", "refs/heads/main"], timeout=15)
    if r_ls.returncode != 0 or not r_ls.stdout.strip():
        return 0
    remote_sha = r_ls.stdout.strip().split()[0]
    if remote_sha == state.get("lastSha"):
        return 0

    # 원격 커밋이 바뀐 경우에만 fetch 후 pc_remote_trigger.json 확인
    r_ft = _run_cmd(["git", "fetch", "origin", "main", "--quiet"], timeout=30)
    if r_ft.returncode != 0:
        return 0
    state["lastSha"] = remote_sha

    r_show = _run_cmd(["git", "show", "origin/main:pc_remote_trigger.json"], timeout=15)
    trig = None
    if r_show.returncode == 0 and r_show.stdout.strip():
        try:
            trig = json.loads(r_show.stdout)
        except Exception:
            trig = None

    def _save_state():
        try:
            with open(REMOTE_STATE_PATH, "w", encoding="utf-8") as f:
                json.dump(state, f, ensure_ascii=False)
        except Exception:
            pass

    if not isinstance(trig, dict):
        _save_state()
        return 0

    tid = str(trig.get("id") or "").strip()
    tmode = str(trig.get("mode") or "").strip().lower()
    req_ts = float(trig.get("ts") or 0)
    age_sec = time.time() - req_ts if req_ts > 0 else 0

    if (not tid) or tid == state.get("lastTriggerId") or age_sec > 900:
        _save_state()
        return 0

    if tmode not in ("flow", "kr", "us", "reports", "semicon", "screener"):
        state["lastTriggerId"] = tid
        _save_state()
        return 0

    # 원격 pc_sync_state.json 확인: 이미 다른 PC(삼성 노트북 워커 등)가 이 요청을 완료했으면 중복 실행 방지
    r_sync = _run_cmd(["git", "show", "origin/main:pc_sync_state.json"], timeout=15)
    if r_sync.returncode == 0 and r_sync.stdout.strip():
        try:
            sync_obj = json.loads(r_sync.stdout) or {}
            modes_map = sync_obj.get("modes") or {}
            mode_done_ts = float((modes_map.get(tmode) or {}).get("ts") or 0)
            if req_ts > 0 and mode_done_ts >= req_ts:
                state["lastTriggerId"] = tid
                _save_state()
                return 0
            # 메인 노트북(.worker_mode 없음)은 워커 PC가 최근 15분 내 정상 가동 중이면 75초 대기해 워커 우선 처리
            if not _is_worker_mode():
                latest_hb = max((float(v.get("ts") or 0) for v in modes_map.values() if isinstance(v, dict)), default=0.0)
                worker_alive = (latest_hb > 0 and (time.time() - latest_hb) < 900)
                if worker_alive and age_sec < 75:
                    # lastSha를 저장하지 않아 다음 1분 폴링 때 완료 여부를 다시 확인
                    return 0
        except Exception:
            pass

    state["lastTriggerId"] = tid
    _save_state()
    _log(f"★ 웹 원격 실행 신호 수신: mode={tmode} (id={tid}, 요청={trig.get('requestedAt', '-')}) -> 내 PC 즉시 실행!")
    return run_update(tmode, force=True, dry_run=False)


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "poll_remote":
        sys.exit(poll_remote_trigger())
    if len(sys.argv) >= 3 and sys.argv[1] == "--check-skip":
        reason = check_pc_fresh_skip(sys.argv[2], sys.argv[3] if len(sys.argv) >= 4 else "")
        if reason:
            print(reason)
        sys.exit(0)
    if len(sys.argv) < 2:
        print("Usage: python local_auto_updater.py <us|kr|reports|reports_ind|screener|all> [--force] [--dry-run]")
        sys.exit(1)
    arg_mode = sys.argv[1]
    arg_force = "--force" in sys.argv[2:]
    arg_dry = "--dry-run" in sys.argv[2:]
    sys.exit(run_update(arg_mode, force=arg_force, dry_run=arg_dry))
