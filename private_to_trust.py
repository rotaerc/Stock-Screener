# -*- coding: utf-8 -*-
"""
전날 사모펀드 시총대비 수급주 → 아침 10:10 장중 투신 순매수 교차 포착기 (private_to_trust.py)
===========================================================================
1. investor_flow.json 에서 전 영업일(prevDate < today) 사모펀드 순매수 중
   시총 2,000억 이상 · 시총대비 %순 TOP 50 (사모 시총대비 수급주) 추출
2. 키움 REST API 장중 가집계(ka10063 금액 기준 + ka10065 수량 기준)로
   당일 10:10 KST 시점 투신(invsr=3000) 순매수 종목(KOSPI + KOSDAQ) 수집
3. 교집합(전일 사모 시총대비 TOP50 ∩ 당일 투신 순매수 > 0)을 추출해
   kr_private_trust.json 에 저장 (최근 15영업일 히스토리 누적)

사용법:
  python private_to_trust.py              # 수집 + index.html 재빌드
  python private_to_trust.py --no-build   # 수집만 (JSON 저장)
  python private_to_trust.py --prev-date 2026-12-29  # 기준 전일 수동 지정
"""

import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON = os.path.join(HERE, "kr_private_trust.json")
KST = timezone(timedelta(hours=9))

sys.path.insert(0, HERE)
import kiwoom_flow as kf

MIN_PRIVATE_MCAP = 2000.0  # 억원 (사모 시총대비 TOP 50 기준과 동일)
PRIVATE_TOP_N = 50
HISTORY_MAX_DAYS = 15


def _read_existing():
    if not os.path.isfile(OUT_JSON):
        return {}
    try:
        with open(OUT_JSON, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _fetch_ka10063_trust(token, mrkt_tp, env_mode="prod"):
    """키움 ka10063 (장중투자자별매매요청 · 금액 기준)으로 투신(3000) 장중 순매수 수집."""
    base_url = kf.get_base_url(env_mode)
    url = f"{base_url}/api/dostk/mrkcond"
    mkt_label = "KOSPI" if str(mrkt_tp) == "001" else "KOSDAQ"
    out = {}
    cont_yn = "N"
    next_key = ""

    for _page in range(3):
        headers = {
            "Content-Type": "application/json;charset=UTF-8",
            "authorization": f"Bearer {token}",
            "api-id": "ka10063",
            "cont-yn": cont_yn,
            "next-key": next_key,
        }
        body = {
            "mrkt_tp": str(mrkt_tp),
            "amt_qty_tp": "1",       # 1: 금액 (백만원)
            "invsr": "3000",         # 3000: 투신
            "frgn_all": "0",
            "smtm_netprps_tp": "0",
            "stex_tp": "3",          # 통합
        }
        resp = requests.post(url, headers=headers, json=body, timeout=15)
        data = resp.json()
        rc = data.get("return_code")
        if rc not in (None, 0, "0"):
            raise RuntimeError(f"ka10063({mkt_label}) 오류 code={rc}: {data.get('return_msg')}")
        rows = data.get("opmr_invsr_trde")
        if not isinstance(rows, list):
            rows = next((v for v in data.values() if isinstance(v, list)), [])
        for r in rows:
            if not isinstance(r, dict):
                continue
            m_cd = re.search(r"(\d{6})", str(r.get("stk_cd") or ""))
            if not m_cd:
                continue
            code = m_cd.group(1)
            name = str(r.get("stk_nm") or "").strip()
            if not name or kf.is_etf_or_etn(name):
                continue
            net_mil = kf._parse_signed_num(r.get("netprps_amt"))
            buy_mil = kf._parse_abs_num(r.get("buy_amt"))
            cur_prc = kf._parse_abs_num(r.get("cur_prc"))
            flu_rt = kf._parse_signed_num(r.get("flu_rt"))
            if net_mil is None:
                continue
            net_eok = round(net_mil / 100.0, 2)
            buy_eok = round(buy_mil / 100.0, 2) if buy_mil is not None else None
            out[code] = {
                "code": code,
                "name": name,
                "market": mkt_label,
                "trustAmt": net_eok,
                "trustBuyAmt": buy_eok,
                "price": int(round(cur_prc)) if cur_prc is not None else None,
                "chgPct": round(flu_rt, 2) if flu_rt is not None else None,
                "src": "ka10063",
            }
        if str(resp.headers.get("cont-yn") or "").upper() == "Y" and resp.headers.get("next-key"):
            cont_yn = "Y"
            next_key = resp.headers.get("next-key")
            time.sleep(0.25)
        else:
            break
    return out


def _fetch_ka10065_trust_buy(token, mrkt_tp, env_mode="prod"):
    """키움 ka10065 (장중투자자별매매상위 · 수량 기준 순매수 상위)로 투신(3000) 보완 수집."""
    base_url = kf.get_base_url(env_mode)
    url = f"{base_url}/api/dostk/rkinfo"
    mkt_label = "KOSPI" if str(mrkt_tp) == "001" else "KOSDAQ"
    out = {}
    headers = {
        "Content-Type": "application/json;charset=UTF-8",
        "authorization": f"Bearer {token}",
        "api-id": "ka10065",
        "cont-yn": "N",
        "next-key": "",
    }
    body = {
        "trde_tp": "1",      # 1: 순매수 상위
        "mrkt_tp": str(mrkt_tp),
        "orgn_tp": "3000",   # 3000: 투신
    }
    try:
        resp = requests.post(url, headers=headers, json=body, timeout=15)
        data = resp.json()
        rows = data.get("opmr_invsr_trde_upper")
        if not isinstance(rows, list):
            rows = next((v for v in data.values() if isinstance(v, list)), [])
        for r in rows:
            if not isinstance(r, dict):
                continue
            m_cd = re.search(r"(\d{6})", str(r.get("stk_cd") or ""))
            if not m_cd:
                continue
            code = m_cd.group(1)
            name = str(r.get("stk_nm") or "").strip()
            if not name or kf.is_etf_or_etn(name):
                continue
            net_qty = kf._parse_signed_num(r.get("netslmt"))
            if net_qty is None or net_qty <= 0:
                continue
            out[code] = {
                "code": code,
                "name": name,
                "market": mkt_label,
                "trustQty": int(round(net_qty)),
                "src": "ka10065",
            }
    except Exception as e:
        print(f"  [경고] ka10065({mkt_label}) 보완 조회 실패: {e}")
    return out


def _extract_prev_private_top50(flow_store, today_dash, explicit_prev_date=None):
    by_date = flow_store.get("byDate") or {}
    mcap_map = flow_store.get("marketCaps") or {}
    all_dates = sorted(by_date.keys(), reverse=True)
    if explicit_prev_date and explicit_prev_date in by_date:
        prev_date = explicit_prev_date
    else:
        prev_date = next((d for d in all_dates if d < today_dash), None)
        if not prev_date and all_dates:
            prev_date = all_dates[0]
    if not prev_date:
        return "", []

    snap = by_date.get(prev_date) or {}
    priv_buy = ((snap.get("investors") or {}).get("private") or {}).get("buy") or []
    rows = []
    seen = set()
    for r in priv_buy:
        cd = str(r.get("code") or "").strip()
        if not cd or cd in seen:
            continue
        seen.add(cd)
        amt = float(r.get("netAmt") or 0)
        mc = float(mcap_map.get(cd) or 0)
        if amt <= 0 or mc < MIN_PRIVATE_MCAP:
            continue
        mcap_pct = round(amt / mc * 100.0, 3)
        rows.append({
            "code": cd,
            "name": str(r.get("name") or "").strip(),
            "market": str(r.get("market") or "KOSPI"),
            "mcap": round(mc, 0),
            "prevPrivateAmt": round(amt, 1),
            "prevMcapPct": mcap_pct,
            "prevPrice": r.get("price"),
            "prevChgPct": r.get("chgPct"),
        })
    rows.sort(key=lambda x: (x["prevMcapPct"], x["prevPrivateAmt"]), reverse=True)
    top50 = rows[:PRIVATE_TOP_N]
    for idx, it in enumerate(top50, 1):
        it["prevRank"] = idx
    return prev_date, top50


def collect_private_to_trust(explicit_prev_date=None):
    now_kst = datetime.now(KST)
    today_dash = now_kst.strftime("%Y-%m-%d")
    cfg = kf.load_env(os.path.join(HERE, ".env"))
    appkey = cfg.get("KIWOOM_APPKEY", "")
    secretkey = cfg.get("KIWOOM_SECRETKEY", "")
    env_mode = cfg.get("KIWOOM_ENV", "prod")
    if not appkey or not secretkey:
        raise RuntimeError("KIWOOM_APPKEY / KIWOOM_SECRETKEY 미설정")

    flow_store = kf.load_investor_flow(HERE)
    prev_date, priv_top50 = _extract_prev_private_top50(flow_store, today_dash, explicit_prev_date)
    if not prev_date or not priv_top50:
        raise RuntimeError("전일 사모펀드 시총대비 수급주(investor_flow.json) 데이터가 없습니다.")

    print(f"전일({prev_date}) 사모 시총대비 TOP {len(priv_top50)} → 당일({today_dash}) 장중 투신 순매수 교차 탐색 시작...")
    token = kf.get_kiwoom_token(appkey, secretkey, env_mode=env_mode)

    # 당일 장중 투신 순매수 수집 (KOSPI + KOSDAQ, ka10063 금액 + ka10065 수량)
    trust_map = {}
    for mkt_name, mkt_code in kf.MARKETS:
        m63 = _fetch_ka10063_trust(token, mkt_code, env_mode=env_mode)
        trust_map.update(m63)
        time.sleep(0.25)
        m65 = _fetch_ka10065_trust_buy(token, mkt_code, env_mode=env_mode)
        for cd, it65 in m65.items():
            if cd in trust_map:
                trust_map[cd]["trustQty"] = it65.get("trustQty")
            else:
                trust_map[cd] = {
                    "code": cd,
                    "name": it65["name"],
                    "market": it65["market"],
                    "trustAmt": None,
                    "trustQty": it65.get("trustQty"),
                    "price": None,
                    "chgPct": None,
                    "src": "ka10065",
                }
        time.sleep(0.25)

    # 네이버 실시간가 보완 (ka10065 단독 포착 종목의 현재가·추정금액 계산)
    need_px = [p for p in priv_top50 if p["code"] in trust_map and trust_map[p["code"]].get("trustAmt") is None]
    if need_px:
        for p in need_px:
            cd = p["code"]
            t_ent = trust_map[cd]
            ref_px = p.get("prevPrice") or 0
            if ref_px > 0 and t_ent.get("trustQty"):
                t_ent["trustAmt"] = round(t_ent["trustQty"] * ref_px / 1e8, 2)
                t_ent["price"] = ref_px

    # 교집합 산출 (전일 사모 TOP50 중 당일 투신 순매수 > 0)
    matched = []
    for p in priv_top50:
        cd = p["code"]
        t_ent = trust_map.get(cd)
        if not t_ent:
            continue
        t_amt = t_ent.get("trustAmt")
        t_qty = t_ent.get("trustQty") or 0
        if (t_amt is not None and t_amt > 0) or (t_amt is None and t_qty > 0):
            mc = float(p.get("mcap") or 0)
            t_mcap_pct = round(t_amt / mc * 100.0, 3) if (t_amt is not None and mc > 0) else None
            matched.append({
                "code": cd,
                "name": p["name"],
                "market": p["market"],
                "mcap": p["mcap"],
                "prevRank": p["prevRank"],
                "prevPrivateAmt": p["prevPrivateAmt"],
                "prevMcapPct": p["prevMcapPct"],
                "prevChgPct": p["prevChgPct"],
                "trustAmt": t_amt,
                "trustQty": t_ent.get("trustQty"),
                "trustMcapPct": t_mcap_pct,
                "price": t_ent.get("price") or p.get("prevPrice"),
                "chgPct": t_ent.get("chgPct"),
            })

    # 투신 시총대비 매수강도 → 투신 순매수 금액순 정렬
    matched.sort(key=lambda x: ((x.get("trustMcapPct") or 0), (x.get("trustAmt") or 0)), reverse=True)

    # 참고: 당일 장중 투신 전체 순매수 상위 12종목 (시총 2,000억↑)
    mcap_map = flow_store.get("marketCaps") or {}
    top_trust_all = []
    for cd, t_ent in trust_map.items():
        amt = t_ent.get("trustAmt")
        if amt is None or amt <= 0:
            continue
        mc = float(mcap_map.get(cd) or 0)
        top_trust_all.append({
            "code": cd,
            "name": t_ent["name"],
            "market": t_ent["market"],
            "mcap": round(mc, 0) if mc > 0 else None,
            "trustAmt": amt,
            "trustMcapPct": round(amt / mc * 100.0, 3) if mc > 0 else None,
            "price": t_ent.get("price"),
            "chgPct": t_ent.get("chgPct"),
            "inPrevPrivate": any(p["code"] == cd for p in priv_top50),
        })
    top_trust_all.sort(key=lambda x: x["trustAmt"], reverse=True)
    top_trust_all = top_trust_all[:12]

    now_str = now_kst.strftime("%Y-%m-%d %H:%M KST")
    snap_time = now_kst.strftime("%H:%M")

    existing = _read_existing()
    hist_by_date = dict(existing.get("byDate") or {})
    snap_obj = {
        "tradeDate": today_dash,
        "prevDate": prev_date,
        "capturedAt": now_str,
        "capturedHm": snap_time,
        "privatePoolCount": len(priv_top50),
        "trustBuyPoolCount": sum(1 for v in trust_map.values() if (v.get("trustAmt") or 0) > 0 or (v.get("trustQty") or 0) > 0),
        "matchedCount": len(matched),
        "matched": matched,
        "topTrustAll": top_trust_all,
    }
    hist_by_date[today_dash] = snap_obj
    keep_dates = sorted(hist_by_date.keys(), reverse=True)[:HISTORY_MAX_DAYS]
    hist_by_date = {d: hist_by_date[d] for d in keep_dates}

    out = {
        "updatedAt": now_str,
        "latestDate": today_dash,
        "prevDate": prev_date,
        "capturedHm": snap_time,
        "dates": keep_dates,
        "latest": snap_obj,
        "byDate": hist_by_date,
    }
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(
        f"★ 저장 완료: {OUT_JSON} (전일 {prev_date} 사모 TOP{len(priv_top50)} ∩ 당일 {today_dash} {snap_time} 투신 순매수 = {len(matched)}종목)"
    )
    for idx, m in enumerate(matched[:10], 1):
        print(
            f"   {idx}. {m['name']}({m['code']}) {m.get('chgPct')}% | "
            f"전일사모 #{m['prevRank']}(+{m['prevPrivateAmt']}억, {m['prevMcapPct']}%) → 투신 +{m['trustAmt']}억"
        )
    print(f"PRIV_TRUST_DATE={today_dash}")
    print(f"PRIV_TRUST_MATCHED={len(matched)}")
    return out


def main():
    args = sys.argv[1:]
    no_build = any(a.lower() == "--no-build" for a in args)
    prev_dt = None
    for i, a in enumerate(args):
        if a.lower() == "--prev-date" and i + 1 < len(args):
            prev_dt = args[i + 1].strip()
    collect_private_to_trust(explicit_prev_date=prev_dt)
    if not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
