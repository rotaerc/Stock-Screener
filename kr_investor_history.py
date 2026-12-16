# -*- coding: utf-8 -*-
"""
국내 시장 투자자별 매매동향 5년치 일별 컴팩트 히스토리 수집기
==========================================================================
- 소스: 네이버 증권 투자자별 일별 매매동향 API (stock.naver.com/api/domestic/market/trend/daily)
       + 네이버 증권 코스피/코스닥 일봉 종가 API
- 대상: 코스피(KOSPI) · 코스닥(KOSDAQ) · 코스피200 선물(FUT, 금액+계약수)
- 거래소: KRX 정규장 + NXT 대체거래소 (웹에서 KRX+NXT 통합/분리 및 주간·월간·연간 즉시 집계)
- 저장 포맷 (초경량 튜플, 최근 5년 ~1,212영업일 ≈ 260KB):
  row = [dt, idxKp, idxKq, krxKp, krxKq, fut, futQty, nxtKpOrNull, nxtKqOrNull]
  각 배열은 fields = ["ind","frg","inst","fin","trust","priv","pension","ins","bank","etcCorp"] 순서
- 증분 갱신: 기존 5년치 파일이 있으면 최근 100영업일(1페이지)만 ~0.8초 만에 재수집해 병합
"""

import json
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_PATH = os.path.join(HERE, "kr_investor_history.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)
HDR = {
    "User-Agent": UA,
    "Referer": "https://stock.naver.com/market/stock/kr/trend/trader",
}

FIELDS = ["ind", "frg", "inst", "fin", "trust", "priv", "pension", "ins", "bank", "etcCorp"]


def _parse_row_arr(net_amounts, is_fut=False):
    amts = {str(a.get("investorGubun") or ""): a for a in (net_amounts or [])}

    def _val(code):
        a = amts.get(code)
        if not a:
            return 0.0
        try:
            if is_fut:
                return round((int(a.get("buyPrice") or 0) - int(a.get("sellPrice") or 0)) / 100.0, 1)
            return round(int(a.get("diffValue") or 0) / 1e8, 1)
        except Exception:
            return 0.0

    def _qty(code):
        a = amts.get(code)
        if not a:
            return 0
        try:
            return int(a.get("diffValue") or 0)
        except Exception:
            return 0

    fin = _val("1000")
    ins = _val("2000")
    trust = _val("3000")
    priv = _val("3100")
    bank = _val("4000")
    etc_fin = _val("5000")
    pension = _val("6000")
    etc_corp = _val("7100")
    ind = _val("8000")
    frg = _val("9000")
    inst = round(fin + ins + trust + priv + bank + etc_fin + pension, 1)

    arr = [ind, frg, inst, fin, trust, priv, pension, ins, bank, etc_corp]
    if not is_fut:
        return arr, None

    qf = _qty("1000")
    qi = _qty("2000")
    qt = _qty("3000")
    qp = _qty("3100")
    qb = _qty("4000")
    qe = _qty("5000")
    qpen = _qty("6000")
    q_arr = [
        _qty("8000"),
        _qty("9000"),
        qf + qi + qt + qp + qb + qe + qpen,
        qf,
        qt,
        qp,
        qpen,
        qi,
        qb,
        _qty("7100"),
    ]
    return arr, q_arr


def _fetch_daily_pages(trade_type, market_type, max_pages=14, min_bizdate="20220101"):
    is_fut = (market_type == "FUT")
    out = {}
    for pg in range(max_pages):
        url = (
            "https://stock.naver.com/api/domestic/market/trend/daily"
            f"?tradeType={trade_type}&marketType={market_type}&startIdx={pg}&pageSize=100"
        )
        try:
            r = requests.get(url, headers=HDR, timeout=12)
            if r.status_code != 200:
                break
            d = r.json() or {}
        except Exception:
            break
        content = d.get("content") or []
        if not content:
            break
        stop_early = False
        for row in content:
            bd = str(row.get("bizdate") or "").strip()
            if len(bd) != 8 or not bd.isdigit():
                continue
            if bd < min_bizdate:
                stop_early = True
                continue
            dt_fmt = f"{bd[:4]}-{bd[4:6]}-{bd[6:8]}"
            if dt_fmt not in out:
                out[dt_fmt] = _parse_row_arr(row.get("netAmounts"), is_fut=is_fut)
        if stop_early or d.get("last"):
            break
    return out


def _fetch_index_daily(code, start_ymd="20220101"):
    end_ymd = (datetime.now(KST) + timedelta(days=5)).strftime("%Y%m%d")
    url = f"https://api.stock.naver.com/chart/domestic/index/{code}/day?startDateTime={start_ymd}0000&endDateTime={end_ymd}0000"
    out = {}
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=12)
        if r.status_code == 200:
            for item in (r.json() or []):
                ld = str(item.get("localDate") or "").strip()
                cp = item.get("closePrice")
                if len(ld) == 8 and cp is not None:
                    out[f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"] = round(float(cp), 2)
    except Exception:
        pass
    return out


def _zero_arr(is_int=False):
    return [0] * len(FIELDS) if is_int else [0.0] * len(FIELDS)


def _compact_nums(arr, is_int=False):
    if arr is None:
        return None
    if is_int:
        return [int(x) for x in arr]
    out = []
    for x in arr:
        v = round(float(x), 1)
        out.append(int(v) if v == int(v) else v)
    return out


def update_kr_investor_history(full=False):
    t0 = time.time()
    prev = {}
    if not full and os.path.isfile(OUT_PATH):
        try:
            with open(OUT_PATH, "r", encoding="utf-8") as f:
                prev = json.load(f) or {}
        except Exception:
            prev = {}

    prev_days = prev.get("days") if (isinstance(prev.get("days"), list) and prev.get("schema") == 2) else []
    has_full_seed = len(prev_days) >= 800
    min_year = datetime.now(KST).year - 4
    min_bizdate = f"{min_year}0101"
    min_dt_str = f"{min_year}-01-01"

    if has_full_seed and not full:
        krx_pages = 1
        nxt_pages = 1
        idx_start = (datetime.now(KST) - timedelta(days=200)).strftime("%Y%m%d")
        mode_lbl = "증분(최근 100영업일)"
    else:
        krx_pages = 14
        nxt_pages = 6
        idx_start = min_bizdate
        mode_lbl = f"전체 5년({min_year}~현재)"

    print(f"[투자자 히스토리] 수집 시작 ({mode_lbl})...")
    tasks = {
        "KRX_KOSPI": lambda: _fetch_daily_pages("KRX", "KOSPI", max_pages=krx_pages, min_bizdate=min_bizdate),
        "NXT_KOSPI": lambda: _fetch_daily_pages("NXT", "KOSPI", max_pages=nxt_pages, min_bizdate=min_bizdate),
        "KRX_KOSDAQ": lambda: _fetch_daily_pages("KRX", "KOSDAQ", max_pages=krx_pages, min_bizdate=min_bizdate),
        "NXT_KOSDAQ": lambda: _fetch_daily_pages("NXT", "KOSDAQ", max_pages=nxt_pages, min_bizdate=min_bizdate),
        "KRX_FUT": lambda: _fetch_daily_pages("KRX", "FUT", max_pages=krx_pages, min_bizdate=min_bizdate),
        "IDX_KOSPI": lambda: _fetch_index_daily("KOSPI", start_ymd=idx_start),
        "IDX_KOSDAQ": lambda: _fetch_index_daily("KOSDAQ", start_ymd=idx_start),
    }
    res = {}
    with ThreadPoolExecutor(max_workers=7) as ex:
        futs = {ex.submit(fn): k for k, fn in tasks.items()}
        for f in as_completed(futs):
            k = futs[f]
            try:
                res[k] = f.result() or {}
            except Exception as e:
                print(f"  [경고] {k} 수집 오류: {e}")
                res[k] = {}

    krx_kp = res["KRX_KOSPI"]
    nxt_kp = res["NXT_KOSPI"]
    krx_kq = res["KRX_KOSDAQ"]
    nxt_kq = res["NXT_KOSDAQ"]
    krx_fut = res["KRX_FUT"]
    idx_kp = res["IDX_KOSPI"]
    idx_kq = res["IDX_KOSDAQ"]

    fresh_dates = sorted(set(krx_kp.keys()) | set(krx_kq.keys()))
    if not fresh_dates:
        print("  [경고] 수집된 일별 투자자 데이터가 없어 기존 파일 유지")
        return prev

    days_map = {}
    if has_full_seed and not full:
        for row in prev_days:
            if isinstance(row, list) and row and str(row[0]) >= min_dt_str:
                days_map[str(row[0])] = row

    for dt in fresh_dates:
        if dt < min_dt_str:
            continue
        kkp = (krx_kp.get(dt) or (_zero_arr(), None))[0]
        kkq = (krx_kq.get(dt) or (_zero_arr(), None))[0]
        ft_v, ft_q = krx_fut.get(dt) or (_zero_arr(), _zero_arr(True))
        ft_q = ft_q or _zero_arr(True)
        nkp = (nxt_kp.get(dt)[0] if dt in nxt_kp else None)
        nkq = (nxt_kq.get(dt)[0] if dt in nxt_kq else None)

        prev_row = days_map.get(dt)
        ik = idx_kp.get(dt)
        iq = idx_kq.get(dt)
        if ik is None and prev_row and len(prev_row) >= 3:
            ik = prev_row[1]
        if iq is None and prev_row and len(prev_row) >= 3:
            iq = prev_row[2]

        days_map[dt] = [
            dt,
            ik,
            iq,
            _compact_nums(kkp),
            _compact_nums(kkq),
            _compact_nums(ft_v),
            _compact_nums(ft_q, is_int=True),
            _compact_nums(nkp) if nkp is not None else None,
            _compact_nums(nkq) if nkq is not None else None,
        ]

    days_out = [days_map[k] for k in sorted(days_map.keys())]
    payload = {
        "schema": 2,
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
        "latestDate": days_out[-1][0] if days_out else "",
        "fields": FIELDS,
        "days": days_out,
    }
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    elapsed = time.time() - t0
    print(
        f"[투자자 히스토리] 저장 완료: {OUT_PATH} ({os.path.getsize(OUT_PATH):,} bytes · "
        f"총 {len(days_out)}영업일 ({days_out[0][0]} ~ {days_out[-1][0]}) · {elapsed:.1f}초)"
    )
    return payload


if __name__ == "__main__":
    full_flag = "--full" in sys.argv
    no_build = "--no-build" in sys.argv
    update_kr_investor_history(full=full_flag)
    if not no_build:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
        except Exception as e:
            print(f"[경고] index.html 빌드 실패: {e}")
