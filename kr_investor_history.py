# -*- coding: utf-8 -*-
"""
국내 시장 일간·주간·월간·연간 투자자별 매매동향 히스토리 수집기
==========================================================================
- 소스: 네이버 증권 투자자별 일별 매매동향 API (stock.naver.com/api/domestic/market/trend/daily)
       + 네이버 증권 코스피/코스닥 일봉 종가 API
- 대상: 코스피(KOSPI) · 코스닥(KOSDAQ) · 코스피200 선물(FUT, 금액+계약수)
- 거래소: 통합(COMBINED=KRX+NXT) · KRX 정규장 · NXT 대체거래소
- 집계 구간:
  · daily   : 최근 120영업일 (약 6개월 일별)
  · weekly  : 최근 104주 (약 2년 주간)
  · monthly : 최근 60개월 (5년 월간, 2022~현재)
  · yearly  : 최근 5년 (2022~현재 연간)
- 증분 갱신: 기존 kr_investor_history.json이 있으면 최근 100영업일(1페이지)만 빠르게 재수집해 병합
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


def _fetch_daily_pages(trade_type, market_type, max_pages=13, min_bizdate="20220101"):
    """네이버 일별 투자자 매매동향 페이지를 수집해 {YYYY-MM-DD: (val_arr, qty_arr)} 반환."""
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


def _add_arr(a, b, is_int=False):
    if is_int:
        return [int(a[i]) + int(b[i]) for i in range(len(FIELDS))]
    return [round(float(a[i]) + float(b[i]), 1) for i in range(len(FIELDS))]


def _make_daily_record(dt, krx_kp, nxt_kp, krx_kq, nxt_kq, krx_fut, idx_kp, idx_kq):
    kkp = (krx_kp.get(dt) or (_zero_arr(), None))[0]
    nkp = (nxt_kp.get(dt) or (_zero_arr(), None))[0]
    kkq = (krx_kq.get(dt) or (_zero_arr(), None))[0]
    nkq = (nxt_kq.get(dt) or (_zero_arr(), None))[0]
    ft_v, ft_q = krx_fut.get(dt) or (_zero_arr(), _zero_arr(True))
    ft_q = ft_q or _zero_arr(True)
    has_nxt = (dt in nxt_kp) or (dt in nxt_kq)

    v = {
        "COMBINED": {
            "KOSPI": _add_arr(kkp, nkp) if has_nxt else list(kkp),
            "KOSDAQ": _add_arr(kkq, nkq) if has_nxt else list(kkq),
            "FUT": list(ft_v),
            "FUT_QTY": list(ft_q),
        },
        "KRX": {
            "KOSPI": list(kkp),
            "KOSDAQ": list(kkq),
            "FUT": list(ft_v),
            "FUT_QTY": list(ft_q),
        },
    }
    if has_nxt:
        v["NXT"] = {
            "KOSPI": list(nkp),
            "KOSDAQ": list(nkq),
        }
    return {
        "key": dt,
        "label": dt[2:],
        "start": dt,
        "end": dt,
        "days": 1,
        "idx": {
            "KOSPI": idx_kp.get(dt),
            "KOSDAQ": idx_kq.get(dt),
        },
        "v": v,
    }


def _aggregate_buckets(daily_records, key_fn, label_fn):
    groups = {}
    for rec in sorted(daily_records, key=lambda x: x["key"]):
        k = key_fn(rec["key"])
        g = groups.get(k)
        if g is None:
            g = {
                "key": k,
                "start": rec["key"],
                "end": rec["key"],
                "days": 0,
                "idx": {"KOSPI": None, "KOSDAQ": None},
                "v": {
                    "COMBINED": {"KOSPI": _zero_arr(), "KOSDAQ": _zero_arr(), "FUT": _zero_arr(), "FUT_QTY": _zero_arr(True)},
                    "KRX": {"KOSPI": _zero_arr(), "KOSDAQ": _zero_arr(), "FUT": _zero_arr(), "FUT_QTY": _zero_arr(True)},
                    "NXT": {"KOSPI": _zero_arr(), "KOSDAQ": _zero_arr()},
                },
                "_hasNxt": False,
            }
            groups[k] = g
        g["end"] = rec["key"]
        g["days"] += int(rec.get("days") or 1)
        if rec["idx"].get("KOSPI") is not None:
            g["idx"]["KOSPI"] = rec["idx"]["KOSPI"]
        if rec["idx"].get("KOSDAQ") is not None:
            g["idx"]["KOSDAQ"] = rec["idx"]["KOSDAQ"]
        rv = rec["v"]
        for vn in ("COMBINED", "KRX"):
            for mk in ("KOSPI", "KOSDAQ", "FUT"):
                g["v"][vn][mk] = _add_arr(g["v"][vn][mk], rv[vn][mk])
            g["v"][vn]["FUT_QTY"] = _add_arr(g["v"][vn]["FUT_QTY"], rv[vn]["FUT_QTY"], is_int=True)
        if "NXT" in rv:
            g["_hasNxt"] = True
            for mk in ("KOSPI", "KOSDAQ"):
                g["v"]["NXT"][mk] = _add_arr(g["v"]["NXT"][mk], rv["NXT"][mk])

    out = []
    for k in sorted(groups.keys()):
        g = groups[k]
        if not g.pop("_hasNxt", False):
            g["v"].pop("NXT", None)
        g["label"] = label_fn(k, g["start"], g["end"])
        out.append(g)
    return out


def _iso_week_key(dt_str):
    y, m, d = map(int, dt_str.split("-"))
    iso_y, iso_w, _ = datetime(y, m, d).isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


def _week_label(k, s, e):
    if s == e:
        return f"{s[2:]} ({k[-3:]})"
    return f"{s[2:]}~{e[5:]}"


def _merge_buckets(prev_list, new_list, min_fresh_date):
    """이전 버킷 중 min_fresh_date 이전에 완전히 종료된 과거 버킷은 보존하고, 최신 구간 버킷은 새 계산으로 교체."""
    by_key = {}
    for b in (prev_list or []):
        if isinstance(b, dict) and b.get("key") and str(b.get("end") or "") < min_fresh_date:
            by_key[b["key"]] = b
    for b in (new_list or []):
        # 새 버킷이 min_fresh_date에 걸쳐 부분 합산되지 않도록: start가 min_fresh_date 이후거나 기존에 없는 키만 교체
        if b["key"] in by_key and str(b.get("start") or "") == min_fresh_date:
            continue
        by_key[b["key"]] = b
    return [by_key[k] for k in sorted(by_key.keys())]


def update_kr_investor_history(full=False):
    t0 = time.time()
    prev = {}
    if not full and os.path.isfile(OUT_PATH):
        try:
            with open(OUT_PATH, "r", encoding="utf-8") as f:
                prev = json.load(f) or {}
        except Exception:
            prev = {}

    has_full_seed = bool(prev.get("monthly") and len(prev.get("monthly") or []) >= 36)
    min_year = datetime.now(KST).year - 4
    min_bizdate = f"{min_year}0101"

    if has_full_seed and not full:
        # 증분 갱신: 최근 100영업일(1페이지 ~ 5개월)만 초고속 수집
        krx_pages = 1
        nxt_pages = 1
        idx_start = (datetime.now(KST) - timedelta(days=200)).strftime("%Y%m%d")
        mode_lbl = "증분(최근 100영업일)"
    else:
        # 최초 시드: 최근 5년치 전체 수집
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

    all_dates = sorted(set(krx_kp.keys()) | set(krx_kq.keys()))
    if not all_dates:
        print("  [경고] 수집된 일별 투자자 데이터가 없어 기존 파일 유지")
        return prev

    daily_recs = [
        _make_daily_record(dt, krx_kp, nxt_kp, krx_kq, nxt_kq, krx_fut, idx_kp, idx_kq)
        for dt in all_dates
    ]

    fresh_weekly = _aggregate_buckets(daily_recs, _iso_week_key, _week_label)
    fresh_monthly = _aggregate_buckets(daily_recs, lambda d: d[:7], lambda k, s, e: k)

    if has_full_seed and not full:
        # 첫 수집 날짜가 월/주 중간에 걸린 버킷은 제외하고 완전한 최근 월/주만 병합
        first_dt = all_dates[0]
        first_wk = _iso_week_key(first_dt)
        first_mo = first_dt[:7]

        # daily: 기존 + 신규 병합 후 최근 120영업일 유지
        d_map = {r["key"]: r for r in (prev.get("daily") or []) if isinstance(r, dict) and r.get("key")}
        for r in daily_recs:
            d_map[r["key"]] = r
        daily_out = [d_map[k] for k in sorted(d_map.keys())][-120:]

        # weekly: first_wk보다 큰 완전 주간만 덮어쓰기 후 최근 104주 유지
        w_map = {r["key"]: r for r in (prev.get("weekly") or []) if isinstance(r, dict) and r.get("key")}
        for r in fresh_weekly:
            if r["key"] > first_wk or r["key"] not in w_map:
                w_map[r["key"]] = r
        weekly_out = [w_map[k] for k in sorted(w_map.keys())][-104:]

        # monthly: first_mo보다 큰 완전 월간만 덮어쓰기 후 최근 60개월 유지
        m_map = {r["key"]: r for r in (prev.get("monthly") or []) if isinstance(r, dict) and r.get("key")}
        for r in fresh_monthly:
            if r["key"] > first_mo or r["key"] not in m_map:
                m_map[r["key"]] = r
        monthly_out = [m_map[k] for k in sorted(m_map.keys())][-60:]
    else:
        daily_out = daily_recs[-120:]
        weekly_out = fresh_weekly[-104:]
        monthly_out = fresh_monthly[-60:]

    # yearly는 완전한 월간 버킷을 연도별로 정확히 합산 (5년치 100% 무오차!)
    yearly_out = _aggregate_buckets(monthly_out, lambda m_key: m_key[:4], lambda k, s, e: f"{k}년")

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
        "latestDate": daily_out[-1]["key"] if daily_out else "",
        "fields": FIELDS,
        "daily": daily_out,
        "weekly": weekly_out,
        "monthly": monthly_out,
        "yearly": yearly_out,
    }
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    elapsed = time.time() - t0
    print(
        f"[투자자 히스토리] 저장 완료: {OUT_PATH} ({os.path.getsize(OUT_PATH):,} bytes · "
        f"일간 {len(daily_out)}일 / 주간 {len(weekly_out)}주 / 월간 {len(monthly_out)}개월 / 연간 {len(yearly_out)}년 · "
        f"최신 {payload['latestDate']} · {elapsed:.1f}초)"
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
