# -*- coding: utf-8 -*-
"""
WTI 원유(CL=F) · 미국 ULSD 디젤(HO=F) · 디젤 크랙 스프레드 & 3-2-1 정제마진 자동 수집기
======================================================================================
- 출처: Yahoo Finance v8 선물 시계열 (무료·API 키 불필요)
  * WTI 원유 선물 (CL=F, $/bbl)
  * NY Harbor ULSD 디젤 선물 (HO=F, $/gal -> ×42 = $/bbl)
  * RBOB 가솔린 선물 (RB=F, $/gal -> ×42 = $/bbl)
- 산출 지표:
  * 디젤 크랙 스프레드 = (HO × 42) - WTI ($/bbl)
  * 가솔린 크랙 스프레드 = (RB × 42) - WTI ($/bbl)
  * 3-2-1 정제마진 = (2 × RB × 42 + 1 × HO × 42) / 3 - WTI ($/bbl)
- 2종 시계열 동시 저장:
  * daily (최근 5년 일봉 -> 3개월/1년/3년/5년 정밀 차트)
  * monthly (2000.09~현재 월봉 -> 최대 26년 장기 사이클 차트)

사용법:
  python energy_spread.py              # 수집 -> energy_spread.json 저장 -> index.html 갱신
  python energy_spread.py --no-build   # JSON 저장만 수행
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ENERGY_JSON_PATH = os.path.join(HERE, "energy_spread.json")
KST = timezone(timedelta(hours=9))
GAL_PER_BBL = 42.0

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)


def _fetch_yahoo_series(symbol, rng, interval):
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range={rng}&interval={interval}"
    r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
    r.raise_for_status()
    res = (r.json().get("chart") or {}).get("result") or []
    if not res:
        return {}
    ts_list = res[0].get("timestamp") or []
    closes = ((res[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or []
    out = {}
    for t, c in zip(ts_list, closes):
        if c is None or c <= 0:
            continue
        dt = datetime.fromtimestamp(t, tz=timezone.utc)
        key = dt.strftime("%Y-%m") if interval == "1mo" else dt.strftime("%Y-%m-%d")
        out[key] = float(c)
    return out


def _build_joined_rows(wti_map, ho_map, rb_map):
    common_keys = sorted(set(wti_map.keys()) & set(ho_map.keys()))
    rows = []
    for k in common_keys:
        wti = wti_map[k]
        ho_gal = ho_map[k]
        diesel_bbl = ho_gal * GAL_PER_BBL
        diesel_crack = diesel_bbl - wti
        rb_gal = rb_map.get(k)
        gas_bbl = (rb_gal * GAL_PER_BBL) if rb_gal else None
        gas_crack = (gas_bbl - wti) if gas_bbl is not None else None
        crack_321 = ((2.0 * gas_bbl + diesel_bbl) / 3.0 - wti) if gas_bbl is not None else None
        rows.append({
            "d": k,
            "wti": round(wti, 2),
            "hoGal": round(ho_gal, 4),
            "diesel": round(diesel_bbl, 2),
            "dCrack": round(diesel_crack, 2),
            "gCrack": round(gas_crack, 2) if gas_crack is not None else None,
            "c321": round(crack_321, 2) if crack_321 is not None else None,
        })
    return rows


def _pct(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur / prev - 1.0) * 100.0, 2)


def _classify_spread(val, avg_val):
    if val is None:
        return "NEU", "집계중"
    if val >= 40.0:
        return "HOT", "초강세 · 인플레 경고"
    if val >= 28.0:
        return "STRONG", "강세 · 정제마진 호조"
    if val >= 15.0:
        return "NORMAL", "정상 범위"
    return "WEAK", "위축 · 경기 둔화 신호"


def collect_energy_spread(here=HERE):
    print("▶ WTI 원유(CL=F) · ULSD 디젤(HO=F) · 가솔린(RB=F) 스프레드 수집 시작...")
    wti_d = _fetch_yahoo_series("CL=F", "5y", "1d")
    ho_d = _fetch_yahoo_series("HO=F", "5y", "1d")
    rb_d = _fetch_yahoo_series("RB=F", "5y", "1d")

    wti_m = _fetch_yahoo_series("CL=F", "max", "1mo")
    ho_m = _fetch_yahoo_series("HO=F", "max", "1mo")
    rb_m = _fetch_yahoo_series("RB=F", "max", "1mo")

    daily = _build_joined_rows(wti_d, ho_d, rb_d)
    monthly = _build_joined_rows(wti_m, ho_m, rb_m)

    # 최신 일봉의 월이 monthly 마지막과 다르면 보강
    if daily and monthly:
        last_d = daily[-1]
        last_ym = last_d["d"][:7]
        if monthly[-1]["d"] == last_ym:
            monthly[-1] = {**last_d, "d": last_ym}
        elif last_ym > monthly[-1]["d"]:
            monthly.append({**last_d, "d": last_ym})

    lt = daily[-1] if daily else (monthly[-1] if monthly else {})
    prev_1d = daily[-2] if len(daily) >= 2 else {}
    prev_1m = daily[-22] if len(daily) >= 22 else {}
    prev_1y = daily[-252] if len(daily) >= 252 else {}

    all_cracks = [r["dCrack"] for r in monthly if r.get("dCrack") is not None]
    avg_crack_all = round(sum(all_cracks) / len(all_cracks), 2) if all_cracks else 22.0
    cracks_5y = [r["dCrack"] for r in daily if r.get("dCrack") is not None]
    avg_crack_5y = round(sum(cracks_5y) / len(cracks_5y), 2) if cracks_5y else avg_crack_all

    st_code, st_label = _classify_spread(lt.get("dCrack"), avg_crack_all)

    summary = {
        "latestDate": lt.get("d") or "",
        "wti": lt.get("wti"),
        "wtiChg1d": _pct(lt.get("wti"), prev_1d.get("wti")),
        "wtiChg1m": _pct(lt.get("wti"), prev_1m.get("wti")),
        "wtiChg1y": _pct(lt.get("wti"), prev_1y.get("wti")),
        "hoGal": lt.get("hoGal"),
        "diesel": lt.get("diesel"),
        "dieselChg1d": _pct(lt.get("diesel"), prev_1d.get("diesel")),
        "dieselChg1m": _pct(lt.get("diesel"), prev_1m.get("diesel")),
        "dCrack": lt.get("dCrack"),
        "dCrackDiff1d": round(lt["dCrack"] - prev_1d["dCrack"], 2) if (lt.get("dCrack") is not None and prev_1d.get("dCrack") is not None) else None,
        "dCrackDiff1m": round(lt["dCrack"] - prev_1m["dCrack"], 2) if (lt.get("dCrack") is not None and prev_1m.get("dCrack") is not None) else None,
        "gCrack": lt.get("gCrack"),
        "c321": lt.get("c321"),
        "avgCrackAll": avg_crack_all,
        "avgCrack5y": avg_crack_5y,
        "statusCode": st_code,
        "statusLabel": st_label,
        "startYm": monthly[0]["d"] if monthly else "",
    }

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "summary": summary,
        "daily": daily,
        "monthly": monthly,
    }

    # 실제 가격·거래일 변경 감지용 시그니처 (주말/휴장 동일 수치 재실행 시 NEW 오탐 방지)
    now_kst = datetime.now(KST)
    data_sig = f"{summary.get('latestDate') or ''}|{summary.get('wti')}|{summary.get('diesel')}|{summary.get('dCrack')}"
    out_path = os.path.join(here, "energy_spread.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as pf:
                prev_data = json.load(pf) or {}
        except Exception:
            prev_data = {}
    prev_sig = str(prev_data.get("dataSig") or "")
    if prev_sig and prev_sig == data_sig:
        last_changed_at = prev_data.get("lastChangedAt") or now_kst.strftime("%Y-%m-%d %H:%M")
    else:
        last_changed_at = now_kst.strftime("%Y-%m-%d %H:%M") if prev_data else (summary.get("latestDate") or now_kst.strftime("%Y-%m-%d %H:%M"))

    payload["dataSig"] = data_sig
    payload["lastChangedAt"] = last_changed_at

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] WTI=${summary['wti']} / 디젤=${summary['diesel']}/bbl (${summary['hoGal']}/gal) / "
        f"디젤 스프레드=${summary['dCrack']:+.2f}/bbl (장기평균 ${avg_crack_all}) / 3-2-1=${summary['c321']}"
    )
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes · 일봉 {len(daily)}일 · 월봉 {len(monthly)}개월 · 변경시각: {last_changed_at})")
    return payload


def main():
    args = set(sys.argv[1:])
    collect_energy_spread(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
