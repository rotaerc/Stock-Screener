# -*- coding: utf-8 -*-
"""
미국 개별 종목 · ETF → 네이버 증권(stock.naver.com) 정확한 로이터 코드(reutersCode) 매핑·캐시 모듈
=============================================================================================
- 네이버 증권 해외주식 URL은 거래소별로 접미사가 다름:
  * NASDAQ: NVDA.O, ANT.O, SPCX.O, QQQ.O, SMH.O
  * NYSE/AMEX 일반: TSM, JPM, SPY, XLK
  * NYSE/Arca 특수(.K): IONQ.K, XLRE.K
  * 클래스주: BRK.B -> BRKb
- ac.stock.naver.com/ac 공식 자동완성 API로 정확한 reutersCode를 조회하고
  naver_us_codes.json에 영구 캐시하여 신규 종목만 증분 조회합니다.
"""

import json
import os
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
CACHE_PATH = os.path.join(HERE, "naver_us_codes.json")
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)


def _load_cache(here=HERE):
    p = os.path.join(here, "naver_us_codes.json")
    if os.path.isfile(p):
        try:
            d = json.load(open(p, "r", encoding="utf-8"))
            if isinstance(d, dict):
                return d
        except Exception:
            pass
    return {}


def _save_cache(cache, here=HERE):
    p = os.path.join(here, "naver_us_codes.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def _query_one(sym):
    s = str(sym or "").strip().upper()
    if not s:
        return s, ""
    q = s.replace(".B", "b").replace(".A", "a") if "." in s else s
    try:
        r = requests.get(
            "https://ac.stock.naver.com/ac",
            params={"q": q, "target": "stock,etf"},
            headers={"User-Agent": UA},
            timeout=8,
        )
        if r.status_code != 200:
            return s, ""
        items = (r.json() or {}).get("items") or []
        us_items = [x for x in items if x.get("nationCode") == "USA" and x.get("reutersCode")]
        if not us_items:
            return s, ""
        q_up = q.upper()
        # 1) code 또는 reutersCode 앞부분이 정확히 일치하는 항목 우선
        for x in us_items:
            rc = str(x.get("reutersCode") or "").strip()
            cd = str(x.get("code") or "").strip().upper()
            rc_base = rc.split(".")[0].upper()
            if cd in (s, q_up) or rc_base in (s, q_up):
                return s, rc
        return s, ""
    except Exception:
        return s, ""


def resolve_naver_us_codes(symbols, here=HERE, max_workers=12):
    """주어진 미국 티커 목록의 네이버 로이터코드를 캐시 우선 조회하고 전체 매핑 dict 반환."""
    cache = _load_cache(here)
    norm_syms = sorted({str(s or "").strip().upper() for s in (symbols or []) if str(s or "").strip()})
    missing = [s for s in norm_syms if s not in cache]
    if missing:
        updated = 0
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            futs = [pool.submit(_query_one, s) for s in missing]
            for fut in as_completed(futs):
                s, rc = fut.result()
                if rc:
                    cache[s] = rc
                    updated += 1
        if updated > 0:
            _save_cache(cache, here)
            print(f"  [OK] 네이버 미국주식 코드 매핑 {updated}/{len(missing)}개 신규 저장 (총 {len(cache)}개)")
    return {s: cache[s] for s in norm_syms if s in cache}


def collect_all_dashboard_us_codes(here=HERE):
    """us_market.json · us_market_map.json · global_newhighs.json의 모든 미국 티커를 일괄 매핑."""
    syms = set()
    um_p = os.path.join(here, "us_market.json")
    if os.path.isfile(um_p):
        um = json.load(open(um_p, "r", encoding="utf-8")) or {}
        for x in (um.get("stocks") or []):
            if x.get("symbol"): syms.add(x["symbol"])
        for x in (um.get("sectorEtfs") or []):
            if x.get("symbol"): syms.add(x["symbol"])
        for x in (um.get("indices") or []):
            if x.get("symbol"): syms.add(x["symbol"])
        mn = um.get("morning") or {}
        for x in (mn.get("bigTech") or []):
            if x.get("symbol"): syms.add(x["symbol"])
        for th in (mn.get("sectorStrength") or []):
            for st in (th.get("stocks") or []):
                if st.get("symbol"): syms.add(st["symbol"])
    mm_p = os.path.join(here, "us_market_map.json")
    if os.path.isfile(mm_p):
        mm = json.load(open(mm_p, "r", encoding="utf-8")) or {}
        for k in ("ALL", "NASDAQ", "NYSE"):
            for x in (mm.get(k) or []):
                if x.get("c"): syms.add(x["c"])
    nh_p = os.path.join(here, "global_newhighs.json")
    if os.path.isfile(nh_p):
        nh = json.load(open(nh_p, "r", encoding="utf-8")) or {}
        us_nh = nh.get("us") or {}
        for k in ("high52", "ath"):
            for x in (us_nh.get(k) or []):
                if x.get("symbol"): syms.add(x["symbol"])

    code_map = resolve_naver_us_codes(syms, here=here)
    # us_market.json에도 최신 naverCodeMap 반영
    if os.path.isfile(um_p):
        um = json.load(open(um_p, "r", encoding="utf-8")) or {}
        um["naverCodeMap"] = _load_cache(here)
        with open(um_p, "w", encoding="utf-8") as f:
            json.dump(um, f, ensure_ascii=False, separators=(",", ":"))
    return code_map


if __name__ == "__main__":
    m = collect_all_dashboard_us_codes(HERE)
    print(f"총 매핑 완료: {len(m)}개")
    for k in ("NVDA", "AAPL", "ANT", "SPCX", "TSM", "BRK.B", "IONQ", "XLRE", "QQQ", "SPY", "SMH"):
        print(f"  {k:6s} -> {m.get(k)}")
