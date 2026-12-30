# -*- coding: utf-8 -*-
"""
텔레그램 업데이트 완료 알림 발송 모듈
===========================================================================
- .env 파일 또는 환경변수(GitHub Secrets)에서 TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID 로드
- 토큰이 설정되어 있지 않으면 오류 없이 조용히 건너뜁니다.
- 사용법:
    python telegram_notify.py test       # 연결 테스트 (CHAT_ID 미설정 시 최근 메시지에서 숫자 ID 자동 조회)
    python telegram_notify.py us         # 미국 모닝 브리핑 업데이트 요약 알림
    python telegram_notify.py reports    # 기업 리포트 업데이트 요약 알림
    python telegram_notify.py screener   # 한국 스크리너 업데이트 요약 알림
    python telegram_notify.py flow       # 키움 수급 업데이트 요약 알림
    python telegram_notify.py semicon    # 반도체 재고순환 업데이트 요약 알림
    python telegram_notify.py all        # 전체 업데이트 요약 알림
"""

import hashlib
import json
import os
import sys
import time
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(HERE, ".env")
NOTIFY_STATE_FILENAME = "telegram_notify_state.json"
DASHBOARD_URL = "https://rotaerc.github.io/Stock-Screener/"
KST = timezone(timedelta(hours=9))


def _sha256_short(obj):
    raw = json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:24]


def _file_md5_short(path):
    if not os.path.isfile(path):
        return ""
    try:
        h = hashlib.md5()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()[:16]
    except Exception:
        return ""


def _load_notify_state(here=HERE):
    p = os.path.join(here, NOTIFY_STATE_FILENAME)
    d = _read_json(p)
    if isinstance(d, dict) and isinstance(d.get("modes"), dict):
        return d
    return {"updatedAt": "", "modes": {}}


def _save_notify_state(state, here=HERE):
    p = os.path.join(here, NOTIFY_STATE_FILENAME)
    state["updatedAt"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [경고] {NOTIFY_STATE_FILENAME} 저장 실패: {e}")


def _build_mode_fingerprint(mode, here=HERE):
    """모드별 실제 콘텐츠 기준 결정적 지문(SHA-256) 생성 — 시각(now_kst) 변화만으로는 절대 바뀌지 않음."""
    m = str(mode or "all").strip().lower()

    if m == "us":
        d = _read_json(os.path.join(here, "us_market.json")) or {}
        mn = d.get("morning") or {}
        idx_map = {x["symbol"]: x for x in (mn.get("majorIndices") or []) if isinstance(x, dict) and x.get("symbol")}
        mac_map = {x["symbol"]: x for x in (mn.get("macroIndicators") or []) if isinstance(x, dict) and x.get("symbol")}
        fg = mn.get("fearGreed") or {}
        ss = sorted(mn.get("sectorStrength") or [], key=lambda x: x.get("avgChg1d") or -999, reverse=True)
        payload = {
            "tradeDate": d.get("tradeDate") or "",
            "indices": [
                [sym, (idx_map.get(sym) or {}).get("price"), (idx_map.get(sym) or {}).get("chg1d")]
                for sym in ("^GSPC", "^IXIC", "^DJI", "^RUT", "^SOX")
            ],
            "krLead": [
                [sym, (mac_map.get(sym) or {}).get("price"), (mac_map.get(sym) or {}).get("chg1d")]
                for sym in ("KRX:K2I1!", "KRX:KQI1!", "EWY")
            ],
            "fg": round(fg["score"]) if fg.get("score") is not None else None,
            "topThemes": [[x.get("name"), x.get("avgChg1d")] for x in ss[:3]],
            "krImpactKo": mn.get("krImpactKo") or "",
        }
        return _sha256_short(payload)

    if m == "reports":
        d = _read_json(os.path.join(here, "hankyung_reports.json")) or {}
        by_dt = d.get("byDate") or {}
        latest_dt = sorted(by_dt.keys(), reverse=True)[0] if by_dt else (d.get("date") or "")
        reps = by_dt.get(latest_dt) or d.get("reports") or []
        ups = [r for r in reps if isinstance(r, dict) and r.get("target_change") == "상향"]
        news = [r for r in reps if isinstance(r, dict) and r.get("target_change") == "신규"]
        up_names = sorted({r.get("stock_name") or "" for r in ups if r.get("stock_name")})
        new_names = sorted({r.get("stock_name") or "" for r in news if r.get("stock_name")})
        # 같은 날짜에 단순 '유지' 리포트 건수만 늘고 목표가 상향/신규 종목·건수가 동일하면 중복 알림 차단
        return _sha256_short({
            "corpDate": latest_dt,
            "upCount": len(ups),
            "newCount": len(news),
            "upNames": up_names,
            "newNames": new_names,
        })

    if m == "flow":
        d = _read_json(os.path.join(here, "investor_flow.json")) or {}
        by_dt = d.get("byDate") or {}
        latest_dt = sorted(by_dt.keys(), reverse=True)[0] if by_dt else ""
        snap = by_dt.get(latest_dt) or {}
        invs = snap.get("investors") or snap
        summary = {}
        for key in ("foreign", "pension", "private", "trust"):
            ent = invs.get(key) or {}
            summary[key] = {
                "buy": [[b.get("name", ""), b.get("amount", b.get("net"))] for b in (ent.get("buy") or [])[:5]],
                "sell": [[s.get("name", ""), s.get("amount", s.get("net"))] for s in (ent.get("sell") or [])[:5]],
            }
        return _sha256_short({"latestDate": latest_dt, "summary": summary})

    if m == "screener":
        v = _read_json(os.path.join(here, "version.json")) or {}
        kh = v.get("kospiHash") or _file_md5_short(os.path.join(here, "kospi_top200_latest.xlsx"))
        qh = v.get("kosdaqHash") or _file_md5_short(os.path.join(here, "kosdaq_top200_latest.xlsx"))
        op_h = _file_md5_short(os.path.join(here, "op_estimate_history.json"))
        return _sha256_short({"kospiHash": kh, "kosdaqHash": qh, "opHistHash": op_h})

    if m == "semicon":
        d = _read_json(os.path.join(here, "semicon_cycle.json")) or {}
        ser = d.get("series") or []
        acts = [s for s in ser if s.get("cycle") is not None and not s.get("isForecast")]
        fcs = [s for s in ser if s.get("cycle") is not None and s.get("isForecast")]
        last_a = acts[-1] if acts else {}
        return _sha256_short({
            "actual": [last_a.get("ym"), last_a.get("cycle"), last_a.get("phase")],
            "forecasts": [[x.get("ym"), x.get("cycle")] for x in fcs],
        })

    if m == "us_macro_release":
        um = _read_json(os.path.join(here, "us_macro_indicators.json")) or {}
        return _sha256_short({
            "dataSig": um.get("dataSig") or "",
            "changedLabels": um.get("changedLabels") or [],
        })

    if m == "econ_news":
        en = _read_json(os.path.join(here, "kr_econ_news.json")) or {}
        return _sha256_short({
            "morningAt": (en.get("morningUpdatedAt") or "")[:10],
            "dom": [x.get("title") for x in (en.get("domestic") or [])[:5]],
            "glb": [x.get("title") for x in (en.get("global") or [])[:5]],
        })

    if m == "econ_breaking":
        en = _read_json(os.path.join(here, "kr_econ_news.json")) or {}
        nb = en.get("latestNewBreaking") or []
        return _sha256_short({
            "titles": [x.get("title") for x in nb[:5]],
        })

    if m == "private_trust":
        pt = _read_json(os.path.join(here, "kr_private_trust.json")) or {}
        lt = pt.get("latest") or {}
        return _sha256_short({
            "tradeDate": lt.get("tradeDate") or pt.get("latestDate") or "",
            "prevDate": lt.get("prevDate") or "",
            "matched": [[x.get("code"), x.get("trustAmt")] for x in (lt.get("matched") or [])[:12]],
        })

    if m == "tsmc_monthly":
        ga = _read_json(os.path.join(here, "global_ai_demand.json")) or {}
        ts = (ga.get("tsmc") or {}).get("summary") or {}
        return _sha256_short({
            "latestYm": ts.get("latestYm") or "",
            "revNtdB": ts.get("revNtdB"),
        })

    if m == "customs_memory":
        cm = _read_json(os.path.join(here, "customs_memory_export.json")) or {}
        return _sha256_short({
            "latestYm": cm.get("latestYm") or "",
            "dataSig": cm.get("dataSig") or "",
        })

    if m == "macro":
        tf = _read_json(os.path.join(here, "trendforce_weekly.json")) or {}
        um = _read_json(os.path.join(here, "us_macro_indicators.json")) or {}
        en = _read_json(os.path.join(here, "energy_spread.json")) or {}
        cm = _read_json(os.path.join(here, "customs_memory_export.json")) or {}
        radar = tf.get("weeklyRadar") or []
        latest_radar = radar[0] if radar and isinstance(radar[0], dict) else {}
        return _sha256_short({
            "tfDate": tf.get("latestDate") or "",
            "tfRadarCnt": len(radar),
            "tfRadarTop": latest_radar.get("title") or latest_radar.get("issue") or "",
            "usMacroSig": um.get("dataSig") or um.get("lastDataChangeAt") or "",
            "energySig": en.get("dataSig") or en.get("lastDataChangeAt") or "",
            "customsMemSig": cm.get("dataSig") or cm.get("latestYm") or "",
        })

    if m == "realestate":
        kb = _read_json(os.path.join(here, "kb_realestate_regions.json")) or {}
        re_d = _read_json(os.path.join(here, "macro_realestate.json")) or {}
        return _sha256_short({
            "kbLatestYm": kb.get("latestYm") or "",
            "kbUpdateDate": kb.get("kbUpdateDate") or "",
            "reLatestYm": re_d.get("latestYm") or "",
        })

    if m == "kr":
        return _sha256_short({"text": _build_kr_text(here)})

    # "all" 또는 기타: 주요 4대 콘텐츠 지문 조합
    return _sha256_short({
        "us": _build_mode_fingerprint("us", here),
        "kr": _build_mode_fingerprint("kr", here),
        "reports": _build_mode_fingerprint("reports", here),
        "screener": _build_mode_fingerprint("screener", here),
    })


def seed_notify_state(here=HERE):
    """현재 디스크의 최신 콘텐츠 지문을 telegram_notify_state.json에 초기 기록(알림 발송 없음)."""
    state = _load_notify_state(here)
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
    now_ts = int(time.time())
    modes = state.setdefault("modes", {})
    for m in ("us", "kr", "reports", "screener", "flow", "semicon", "macro", "realestate", "all"):
        modes[m] = {
            "sig": _build_mode_fingerprint(m, here),
            "sentAt": now_str,
            "sentTs": now_ts,
            "head": f"seed:{m}",
        }
    _save_notify_state(state, here)
    return state


def _load_telegram_cfg(env_path=ENV_PATH):
    cfg = {}
    if os.path.isfile(env_path):
        try:
            with open(env_path, "r", encoding="utf-8-sig") as f:
                for raw in f:
                    line = raw.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    k, v = line.split("=", 1)
                    k = k.strip()
                    v = v.strip().strip('"').strip("'")
                    if k in ("TELEGRAM_BOT_TOKEN", "TELEGRAM_CHAT_ID") and v:
                        cfg[k] = v
        except Exception:
            pass
    for k in ("TELEGRAM_BOT_TOKEN", "TELEGRAM_CHAT_ID"):
        val = (os.environ.get(k) or "").strip()
        if val:
            cfg[k] = val
    return cfg.get("TELEGRAM_BOT_TOKEN", ""), cfg.get("TELEGRAM_CHAT_ID", "")


def _read_json(path):
    if not os.path.isfile(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _fmt_pct(v):
    if v is None:
        return "-"
    try:
        n = float(v)
        return f"{n:+.2f}%"
    except Exception:
        return "-"


def send_telegram_message(text, token=None, chat_id=None):
    tok, cid = _load_telegram_cfg()
    tok = (token or tok or "").strip()
    cid = (chat_id or cid or "").strip()
    if not tok or not cid:
        return False
    try:
        r = requests.post(
            f"https://api.telegram.org/bot{tok}/sendMessage",
            json={
                "chat_id": cid,
                "text": text,
                "disable_web_page_preview": True,
            },
            timeout=12,
        )
        if r.status_code == 200:
            print("  ★ 텔레그램 알림 발송 완료!")
            return True
        print(f"  [경고] 텔레그램 발송 실패 (HTTP {r.status_code})")
        return False
    except Exception as e:
        print(f"  [경고] 텔레그램 발송 오류: {e}")
        return False


def discover_chat_id(token):
    """봇에게 보낸 최근 메시지에서 숫자 chat_id 자동 탐색"""
    if not token:
        return None
    try:
        r = requests.get(f"https://api.telegram.org/bot{token}/getUpdates", timeout=10)
        if r.status_code != 200:
            return None
        results = (r.json() or {}).get("result") or []
        for item in reversed(results):
            msg = item.get("message") or item.get("edited_message") or {}
            chat = msg.get("chat") or {}
            cid = chat.get("id")
            if cid is not None:
                return str(cid)
        return None
    except Exception:
        return None


def _build_us_text(here=HERE):
    d = _read_json(os.path.join(here, "us_market.json")) or {}
    m = d.get("morning") or {}
    td = d.get("tradeDate") or "-"
    idx_map = {x["symbol"]: x for x in (m.get("majorIndices") or [])}
    mac_map = {x["symbol"]: x for x in (m.get("macroIndicators") or [])}
    spx = idx_map.get("^GSPC") or {}
    ixic = idx_map.get("^IXIC") or {}
    sox = idx_map.get("^SOX") or {}
    ewy = mac_map.get("EWY") or {}
    krw = mac_map.get("KRW=X") or {}
    tnx = mac_map.get("^TNX") or {}
    us2y = mac_map.get("US02Y") or {}
    k2i = mac_map.get("KRX:K2I1!") or {}
    kqi = mac_map.get("KRX:KQI1!") or {}
    fg = m.get("fearGreed") or {}
    ss = sorted(m.get("sectorStrength") or [], key=lambda x: x.get("avgChg1d") or -999, reverse=True)
    top_themes = ", ".join(f"{x['name']}({_fmt_pct(x.get('avgChg1d'))})" for x in ss[:3])

    lines = [
        f"🌅 [미국 모닝 브리핑 업데이트 · {td}]",
        f"• S&P500 {_fmt_pct(spx.get('chg1d'))} | 나스닥 {_fmt_pct(ixic.get('chg1d'))} | SOX {_fmt_pct(sox.get('chg1d'))}",
    ]
    sub = []
    if k2i.get("chg1d") is not None:
        sub.append(f"코스피야선 {_fmt_pct(k2i.get('chg1d'))}")
    if kqi.get("chg1d") is not None:
        sub.append(f"코스닥야선 {_fmt_pct(kqi.get('chg1d'))}")
    if ewy.get("chg1d") is not None:
        sub.append(f"EWY {_fmt_pct(ewy.get('chg1d'))}")
    if krw.get("price") is not None:
        sub.append(f"환율 {krw['price']:,.1f}원")
    if tnx.get("price") is not None:
        sub.append(f"미10년 {tnx['price']:.2f}%")
    if us2y.get("price") is not None:
        sub.append(f"미2년 {us2y['price']:.2f}%")
    if fg.get("score") is not None:
        sub.append(f"공포탐욕 {round(fg['score'])}({fg.get('ratingKo', '')})")
    if sub:
        lines.append("• " + " · ".join(sub))
    if top_themes:
        lines.append(f"• 강세 테마: {top_themes}")
    if m.get("krImpactKo"):
        lines.append(f"• 한국장 영향: {m['krImpactKo']}")
    lines.append(f"👉 {DASHBOARD_URL}")
    return "\n".join(lines)


def _build_reports_text(here=HERE):
    d = _read_json(os.path.join(here, "hankyung_reports.json")) or {}
    by_dt = d.get("byDate") or {}
    latest_dt = sorted(by_dt.keys(), reverse=True)[0] if by_dt else (d.get("date") or "-")
    reps = by_dt.get(latest_dt) or d.get("reports") or []
    ups = [r for r in reps if r.get("target_change") == "상향"]
    news = [r for r in reps if r.get("target_change") == "신규"]
    up_names = []
    seen = set()
    for r in ups:
        nm = r.get("stock_name") or ""
        if nm and nm not in seen:
            seen.add(nm)
            up_names.append(nm)
        if len(up_names) >= 6:
            break

    lines = [
        f"📰 [기업 리포트 업데이트 · {latest_dt}]",
        f"• 총 {len(reps)}건 (목표가 상향 {len(ups)}건 · 신규 {len(news)}건)",
    ]
    if up_names:
        lines.append(f"• 목표가 상향: {', '.join(up_names)}")
    lines.append(f"👉 {DASHBOARD_URL}")
    return "\n".join(lines)


def _build_screener_text(here=HERE):
    now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
    lines = [
        f"📊 [한국 스크리너 업데이트 완료]",
        f"• 코스피/코스닥 상위 200 영업이익 추정치 및 반도체 사이클 갱신 ({now_kst})",
        f"👉 {DASHBOARD_URL}",
    ]
    return "\n".join(lines)


def _build_flow_text(here=HERE):
    d = _read_json(os.path.join(here, "investor_flow.json")) or {}
    by_dt = d.get("byDate") or {}
    latest_dt = sorted(by_dt.keys(), reverse=True)[0] if by_dt else "-"
    snap = by_dt.get(latest_dt) or {}
    invs = snap.get("investors") or snap
    lines = [f"🏦 [키움 수급 업데이트 · {latest_dt}]"]
    for key, label in (("foreign", "외국인"), ("pension", "연기금"), ("private", "사모펀드"), ("trust", "투신")):
        buys = ((invs.get(key) or {}).get("buy") or [])[:3]
        if buys:
            names = ", ".join(b.get("name", "") for b in buys if b.get("name"))
            lines.append(f"• {label} TOP3: {names}")
    lines.append(f"👉 {DASHBOARD_URL}")
    return "\n".join(lines)


def _build_semicon_text(here=HERE):
    d = _read_json(os.path.join(here, "semicon_cycle.json")) or {}
    ser = d.get("series") or []
    acts = [s for s in ser if s.get("cycle") is not None and not s.get("isForecast")]
    fcs = [s for s in ser if s.get("cycle") is not None and s.get("isForecast")]
    lines = ["🔄 [반도체 재고순환지표 업데이트]"]
    if acts:
        a = acts[-1]
        lines.append(f"• 확정({a['ym']}): 재고순환 {a['cycle']:+.2f}%p [{a.get('phase', '')}]")
    if fcs:
        fc_txt = ", ".join(f"{x['ym']}(E) {x['cycle']:+.1f}%p" for x in fcs)
        lines.append(f"• 10년 평균 예측: {fc_txt}")
    lines.append(f"👉 {DASHBOARD_URL}")
    return "\n".join(lines)


def _build_kr_text(here=HERE):
    d = _read_json(os.path.join(here, "kr_market.json")) or {}
    td = d.get("tradeDate") or "-"
    sess = d.get("sessionLabel") or "국내 시장 · NXT"
    is_krx = (d.get("defaultMode") == "KRX")
    top_val = (d.get("krxTopVal") if is_krx else d.get("nxtTopVal")) or []
    nxt_up = (d.get("nxtTopUp") or [])[:4]
    chg_key = "krxChg" if is_krx else "nxtChg"
    val_key = "krxValEok" if is_krx else "nxtValEok"
    ss_key = "avgKrxChg" if is_krx else "avgNxtChg"
    ss = sorted(d.get("sectorStrength") or [], key=lambda x: x.get(ss_key) or -999, reverse=True)
    idx_map = {x["code"]: x for x in (d.get("indices") or [])}
    kp = idx_map.get("KOSPI") or {}
    kq = idx_map.get("KOSDAQ") or {}
    lines = [f"🇰🇷 [국내 시장 · NXT 업데이트 · {td}]", f"• 구분: {sess}"]
    if kp.get("price") is not None and kq.get("price") is not None:
        lines.append(f"• 코스피 {kp['price']:,.2f}({_fmt_pct(kp.get('chgPct'))}) | 코스닥 {kq['price']:,.2f}({_fmt_pct(kq.get('chgPct'))})")
    if top_val:
        lbl = "KRX 거래대금 TOP" if is_krx else "NXT 거래대금 TOP"
        v_txt = ", ".join(f"{x['name']}({_fmt_pct(x.get(chg_key))}, {int(round(x.get(val_key) or 0)):,}억)" for x in top_val[:4])
        lines.append(f"• {lbl}: {v_txt}")
    if nxt_up:
        u_txt = ", ".join(f"{x['name']}({_fmt_pct(x.get('nxtChg'))})" for x in nxt_up[:4])
        lines.append(f"• NXT 급등 TOP: {u_txt}")
    if ss:
        t_txt = ", ".join(f"{x['name']}({_fmt_pct(x.get(ss_key))})" for x in ss[:3])
        lines.append(f"• 강세 섹터: {t_txt}")
    lines.append(f"👉 {DASHBOARD_URL}")
    return "\n".join(lines)


def check_and_alert_worker_stall(here=HERE, stale_min=30, cooldown_min=180):
    """GitHub Actions 백업 실행 시 삼성 노트북(워커 PC) 중단 여부를 점검하고 텔레그램 경고 알림 발송 (3시간 쿨다운)."""
    now_dt = datetime.now(KST)
    hm_min = now_dt.hour * 60 + now_dt.minute
    # 평일(월~금) 08:05 ~ 20:05 KST 구간에서만 중단 경고 발송
    if now_dt.weekday() >= 5 or hm_min < 8 * 60 + 5 or hm_min > 20 * 60 + 5:
        return False

    sync_path = os.path.join(here, "pc_sync_state.json")
    st = _read_json(sync_path) or {}
    modes = st.get("modes") or {}
    latest_ts = 0.0
    latest_at = st.get("updatedAt") or "-"
    for ent in modes.values():
        if isinstance(ent, dict):
            ts = float(ent.get("ts") or 0)
            if ts > latest_ts:
                latest_ts = ts
                latest_at = ent.get("at") or latest_at

    # 장중 2분 주기 구간(08:15~15:35 KST)은 15분 이상 중단 시 즉시 경고, 애프터마켓은 30분 기준
    eff_stale_min = 15 if (8 * 60 + 15 <= hm_min <= 15 * 60 + 35) else stale_min
    now_ts = time.time()
    age_sec = (now_ts - latest_ts) if latest_ts > 0 else 1e9
    if age_sec < eff_stale_min * 60:
        return False

    last_alert_ts = float(st.get("lastAlertTs") or 0)
    if last_alert_ts > 0 and (now_ts - last_alert_ts) < cooldown_min * 60:
        print(f"  [안내] 워커 중단 경고 쿨다운 중 ({int((now_ts - last_alert_ts) // 60)}분 전 발송됨)")
        return False

    tok, cid = _load_telegram_cfg()
    if not tok or not cid:
        print("  [안내] TELEGRAM 미설정으로 워커 중단 경고 생략")
        return False

    age_min = int(age_sec // 60)
    age_txt = f"{age_min // 60}시간 {age_min % 60}분 전" if age_min >= 60 else f"{age_min}분 전"
    text = "\n".join([
        "⚠️ [삼성 노트북 워커 중단 감지]",
        f"• 마지막 PC 업데이트: {latest_at} (약 {age_txt})",
        "• 현재 GitHub Actions 백업으로 자동 전환되어 운영 중입니다.",
        "• 2분 국내장·키움 수급 정상화를 위해 삼성 노트북 전원·로그인 화면·와이파이를 확인해 주세요.",
        f"👉 {DASHBOARD_URL}",
    ])
    ok = send_telegram_message(text, token=tok, chat_id=cid)
    if ok:
        st["lastAlertTs"] = int(now_ts)
        st["lastAlertAt"] = now_dt.strftime("%Y-%m-%d %H:%M")
        try:
            with open(sync_path, "w", encoding="utf-8") as f:
                json.dump(st, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
        print(f"  ★ 워커 중단 경고 텔레그램 발송 완료 (마지막 PC: {latest_at})")
    return ok


def notify_update(mode="all", here=HERE, force=False):
    """외부 스크립트 또는 GitHub Actions에서 호출하는 통합 알림 함수.
    직전 발송과 동일한 콘텐츠(지문 일치)이면 중복 알림을 자동으로 건너뜁니다.
    """
    tok, cid = _load_telegram_cfg()
    if not tok or not cid:
        print("  [안내] TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID 미설정으로 텔레그램 알림 생략")
        return False

    m = str(mode or "all").strip().lower()
    if m == "worker_alert":
        return check_and_alert_worker_stall(here=here)
    if m == "worker_recovered":
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
        text = "\n".join([
            f"✅ [삼성 노트북 워커 복구 완료 · {now_kst}]",
            "• PC 직접 자동 업데이트(2분 국내장·키움 수급·스크리너)가 정상 재개되었습니다.",
            f"👉 {DASHBOARD_URL}",
        ])
        return send_telegram_message(text, token=tok, chat_id=cid)

    state = _load_notify_state(here)
    prev_ent = (state.get("modes") or {}).get(m) or {}
    cur_sig = _build_mode_fingerprint(m, here)
    now_ts = time.time()

    if not force:
        if prev_ent.get("sig") and prev_ent.get("sig") == cur_sig:
            print(
                f"  [중복 생략] '{m}' 알림 내용이 직전 발송({prev_ent.get('sentAt') or '-'})과 동일하여 "
                "텔레그램 발송을 건너뜁니다."
            )
            return False
        if m == "kr":
            prev_ts = float(prev_ent.get("sentTs") or 0)
            if prev_ts > 0 and (now_ts - prev_ts) < 600:
                print(
                    f"  [쿨다운 생략] 'kr' 알림이 직전 발송({prev_ent.get('sentAt') or '-'}) 후 "
                    f"{int((now_ts - prev_ts) // 60)}분 경과(10분 미만)로 건너뜁니다."
                )
                return False

    if m == "us":
        text = _build_us_text(here)
    elif m == "kr":
        text = _build_kr_text(here)
    elif m == "reports":
        text = _build_reports_text(here)
    elif m == "screener":
        text = _build_screener_text(here)
    elif m == "flow":
        text = _build_flow_text(here)
    elif m == "semicon":
        text = _build_semicon_text(here)
    elif m == "econ_news":
        en = _read_json(os.path.join(here, "kr_econ_news.json")) or {}
        dom = (en.get("domestic") or [])[:3]
        glb = (en.get("global") or [])[:3]
        brk = en.get("breaking") or []
        today_str = datetime.now(KST).strftime("%Y-%m-%d")
        lines = [f"📰 [아침 주요 경제 뉴스 · {today_str} 06:30]"]
        if brk:
            lines.append(f"🚨 주요 속보: {brk[0].get('title', '')} ({brk[0].get('press', '')})")
        if dom:
            lines.append("🇰🇷 국내 주요 뉴스")
            for x in dom:
                lines.append(f"• {x.get('title', '')} ({x.get('press', '')})")
        if glb:
            lines.append("🌍 해외 주요 뉴스")
            for x in glb:
                lines.append(f"• {x.get('title', '')} ({x.get('press', '')})")
        lines.append(f"👉 {DASHBOARD_URL}")
        text = "\n".join(lines)
    elif m == "econ_breaking":
        en = _read_json(os.path.join(here, "kr_econ_news.json")) or {}
        nb = en.get("latestNewBreaking") or []
        if not nb:
            print("  [안내] 발송할 신규 중요 경제 속보가 없어 텔레그램 알림을 건너뜁니다.")
            return False
        now_hm = datetime.now(KST).strftime("%m/%d %H:%M KST")
        lines = [f"🚨 [중요 경제 속보 · {now_hm}]"]
        for x in nb[:3]:
            lines.append(f"• [{x.get('cat') or '속보'}] {x.get('title', '')}")
            lines.append(f"  - {x.get('press', '')} ({x.get('pubKst', '')}) {x.get('link', '')}")
        lines.append(f"👉 대시보드: {DASHBOARD_URL}")
        text = "\n".join(lines)
    elif m == "us_macro_release":
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
        um = _read_json(os.path.join(here, "us_macro_indicators.json")) or {}
        changed = set(um.get("changedLabels") or [])
        recent = um.get("recentFeed") or []
        picked = [r for r in recent if r.get("shortKo") in changed] if changed else recent[:3]
        if not picked:
            picked = recent[:3]
        lines = [f"🇺🇸 [미국 거시지표 실제 발표 반영 · {now_kst}]"]
        for r in picked[:5]:
            unit = r.get("unit") or ""
            act = r.get("actual")
            fc = r.get("forecast")
            prv = r.get("previous")
            lbl = r.get("surpriseLabel") or ""
            lines.append(
                f"• {r.get('shortKo')}: 실제 {act}{unit} (예상 {fc if fc is not None else '-'}{unit} · 이전 {prv if prv is not None else '-'}{unit}) — {lbl}"
            )
        lines.append(f"👉 {DASHBOARD_URL}")
        text = "\n".join(lines)
    elif m == "private_trust":
        pt = _read_json(os.path.join(here, "kr_private_trust.json")) or {}
        lt = pt.get("latest") or {}
        td = lt.get("tradeDate") or pt.get("latestDate") or "-"
        pd = lt.get("prevDate") or "-"
        hm = lt.get("capturedHm") or pt.get("capturedHm") or "10:10"
        matched = lt.get("matched") or []
        lines = [
            f"💼→🏦 [사모 시총대비 → {hm} 투신 교차 매수 · {td}]",
            f"• 전일({pd}) 사모 시총대비 TOP{lt.get('privatePoolCount') or 50} 중 당일 투신 순매수: {len(matched)}종목",
        ]
        if matched:
            for idx, r in enumerate(matched[:10], 1):
                chg_s = _fmt_pct(r.get("chgPct"))
                ta = f"+{float(r['trustAmt']):.1f}억" if r.get("trustAmt") is not None else "-"
                tm = f", 시총비 {float(r['trustMcapPct']):.2f}%" if r.get("trustMcapPct") is not None else ""
                pa = f"+{float(r['prevPrivateAmt']):.1f}억" if r.get("prevPrivateAmt") is not None else "-"
                lines.append(f"{idx}. {r.get('name')}({chg_s}) | 사모#{r.get('prevRank')}({pa}) → 투신 {ta}{tm}")
            if len(matched) > 10:
                lines.append(f"  … 외 {len(matched) - 10}종목 (대시보드 국내 브리핑 → 사모→투신 탭 확인)")
        else:
            lines.append("• 금일 10:10 기준 전일 사모 시총대비 TOP50과 겹치는 투신 순매수 종목이 없습니다.")
        lines.append(f"👉 {DASHBOARD_URL}")
        text = "\n".join(lines)
    elif m == "tsmc_monthly":
        ga = _read_json(os.path.join(here, "global_ai_demand.json")) or {}
        ts = (ga.get("tsmc") or {}).get("summary") or {}
        cx = (ga.get("bigTechCapex") or {}).get("summary") or {}
        ym = ts.get("latestYm") or "-"
        lines = [
            f"🇹🇼 [TSMC 월별 매출 발표 · {ym}]",
            f"• 월매출: NT${ts.get('revNtdB') or '-'}B (YoY {_fmt_pct(ts.get('revYoY'))} · MoM {_fmt_pct(ts.get('revMoM'))})",
            f"• 3개월 이동합 YoY: {_fmt_pct(ts.get('rev3mYoY'))} (관세청 확정보다 5일 선행)",
            f"• 참고 빅테크 4사 CapEx({cx.get('latestQ') or '-'}): ${cx.get('totalB') or '-'}B (YoY {_fmt_pct(cx.get('yoy'))})",
            f"👉 {DASHBOARD_URL}",
        ]
        text = "\n".join(lines)
    elif m == "customs_memory":
        cm = _read_json(os.path.join(here, "customs_memory_export.json")) or {}
        sm = cm.get("summary") or {}
        ym = cm.get("latestYm") or sm.get("latestYm") or "-"
        lines = [
            f"🚢 [관세청 메모리 수출·단가 확정 · {ym}]",
            f"• 총 메모리 수출액: ${sm.get('totalB') or '-'}B (MoM {_fmt_pct(sm.get('totalMoM'))} · YoY {_fmt_pct(sm.get('totalYoY'))})",
            f"• DRAM (HBM 포함): ${sm.get('dramB') or '-'}B · 단가 ${sm.get('dramAsp') or '-'}k/kg (MoM {_fmt_pct(sm.get('dramAspMoM'))})",
            f"• NAND (플래시): ${sm.get('nandB') or '-'}B · 단가 ${sm.get('nandAsp') or '-'}k/kg (MoM {_fmt_pct(sm.get('nandAspMoM'))})",
            f"• 참고 MCP(8542323000): ${sm.get('mcpB') or '-'}B · 단가 ${sm.get('mcpAsp') or '-'}k/kg",
            f"👉 {DASHBOARD_URL}",
        ]
        text = "\n".join(lines)
    elif m == "macro":
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
        tf = _read_json(os.path.join(here, "trendforce_weekly.json")) or {}
        en = _read_json(os.path.join(here, "energy_spread.json")) or {}
        cm = _read_json(os.path.join(here, "customs_memory_export.json")) or {}
        es = en.get("summary") or {}
        cms = cm.get("summary") or {}
        lines = [
            f"🔄 [반도체 · 매크로 사이클 업데이트 완료 · {now_kst}]",
            f"• 트렌드포스 최신: {tf.get('latestDate') or '-'} (Weekly Radar {len(tf.get('weeklyRadar') or [])}호)",
            f"• 관세청 메모리({cm.get('latestYm') or '-'}): 총 ${cms.get('totalB') or '-'}B · DRAM ${cms.get('dramAsp') or '-'}k/kg · NAND ${cms.get('nandAsp') or '-'}k/kg",
            f"• WTI ${es.get('wti') or '-'} / 디젤 스프레드 ${es.get('dCrack') or '-'} · 미국 15대 거시지표 갱신 완료",
            f"👉 {DASHBOARD_URL}",
        ]
        text = "\n".join(lines)
    elif m == "realestate":
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
        kb = _read_json(os.path.join(here, "kb_realestate_regions.json")) or {}
        re_d = _read_json(os.path.join(here, "macro_realestate.json")) or {}
        lines = [
            f"🏘️ [부동산 (KB 아파트) 업데이트 완료 · {now_kst}]",
            f"• KB 18개 지역 비교 최신월: {kb.get('latestYm') or '-'} (기준일 {kb.get('kbUpdateDate') or '-'})",
            f"• 미·한 기준금리 vs 서울 아파트·코스피 최신월: {re_d.get('latestYm') or '-'}",
            f"👉 {DASHBOARD_URL}",
        ]
        text = "\n".join(lines)
    else:
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
        us_part = _build_us_text(here).splitlines()[1] if os.path.isfile(os.path.join(here, "us_market.json")) else ""
        lines = [
            f"🚀 [전체 대시보드 업데이트 완료 · {now_kst}]",
            "• 미국 모닝 브리핑 · 기업 리포트 · 코스피/코스닥 200 스크리너 갱신 완료",
        ]
        if us_part:
            lines.append(us_part)
        lines.append(f"👉 {DASHBOARD_URL}")
        text = "\n".join(lines)

    ok = send_telegram_message(text, token=tok, chat_id=cid)
    if ok:
        state.setdefault("modes", {})[m] = {
            "sig": cur_sig,
            "sentAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
            "sentTs": int(now_ts),
            "head": (text.splitlines()[0] if text else "")[:80],
        }
        _save_notify_state(state, here)
    return ok


def main():
    args = [a.strip() for a in sys.argv[1:] if a.strip()]
    force = any(a.lower() == "--force" for a in args)
    pos = [a for a in args if not a.startswith("--")]
    arg = (pos[0] if pos else "test").lower()
    if arg == "seed":
        st = seed_notify_state(HERE)
        print(f"★ {NOTIFY_STATE_FILENAME} 초기 지문 시딩 완료 ({len(st.get('modes') or {})}개 모드)")
        sys.exit(0)
    if arg == "test":
        tok, cid = _load_telegram_cfg()
        if not tok:
            print("[오류] .env 파일에 TELEGRAM_BOT_TOKEN 이 설정되지 않았습니다.")
            print("  예) TELEGRAM_BOT_TOKEN=123456789:ABCdef...")
            sys.exit(1)
        if not cid:
            print("TELEGRAM_CHAT_ID 가 비어있어 최근 봇 메시지에서 Chat ID를 자동 탐색합니다...")
            found = discover_chat_id(tok)
            if not found:
                print("[안내] Chat ID를 찾지 못했습니다. 방금 만든 본인 텔레그램 봇 대화방에 '안녕' 메시지를 한 번 보낸 뒤 다시 실행해 주세요.")
                sys.exit(1)
            cid = found
            print(f"★ Chat ID 자동 탐색 성공: {cid}")
            print(f"  -> .env 파일과 GitHub Secrets에 TELEGRAM_CHAT_ID={cid} 를 등록해 주세요!")
        now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST")
        ok = send_telegram_message(
            f"✅ [Stock Screener 텔레그램 알림 테스트 성공]\n• 시각: {now_kst}\n• 앞으로 업데이트가 완료되면 이 대화방으로 자동 알림이 옵니다.\n👉 {DASHBOARD_URL}",
            token=tok,
            chat_id=cid,
        )
        sys.exit(0 if ok else 1)

    notify_update(arg, HERE, force=force)


if __name__ == "__main__":
    main()
