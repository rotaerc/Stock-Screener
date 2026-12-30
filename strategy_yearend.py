#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
strategy_yearend.py
───────────────────────────────────────────────────────────────────────────────
전략 #1: 연말 마지막 거래일 ±5% 급락·급등 종목 → 익년 1월 마지막 거래일 성적 (10년 백테스트)

- 유니버스: 각 연도 마지막 거래일 시점의 KRX 공식 KOSPI 200 + KOSDAQ 150 실제 편입 종목
            (Point-in-Time, 생존편향 제거)
- 조건 A (급락 반전): 연도 마지막 거래일 등락률 <= -5.0%
- 조건 B (급등 추세): 연도 마지막 거래일 등락률 >= +5.0%
- 수익률: 익년 1월 마지막 거래일 종가 / 전년도 마지막 거래일 종가 - 1
- 교차검증: KRX 전종목 시세(MDCSTAT01501) + 키움 REST API 일봉 수정주가(ka10081)
            + 네이버 fchart 일봉(백업) — 액면분할/권리락 등 자본변동 자동 보정,
            1월 중 최고 수익률(Max High) & 최대 낙폭(MDD) 함께 산출
- 최신 연말(예: 2026-12-30)이 1월말 전이면 실시간 관찰 대상 종목도 별도 수록
"""

import json
import math
import os
import re
import statistics
import sys
import time
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

OUT_JSON = os.path.join(HERE, "strategy_yearend.json")
KST = timezone(timedelta(hours=9))

KRX_URL = "https://data.krx.co.kr/comm/bldAttendant/getJsonData.cmd"
KRX_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Referer": "https://data.krx.co.kr/contents/MDC/MDI/mdiLoader/index.cmd?menuId=MDC0201010106",
}
NAVER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
}

THRESHOLD_PCT = 5.0
LOOKBACK_YEARS = 10


def _pnum(v):
    if v is None:
        return None
    s = str(v).replace(",", "").replace("+", "").strip()
    if not s or s == "-":
        return None
    try:
        return float(s)
    except Exception:
        return None


def _fmt_dt(yyyymmdd):
    s = str(yyyymmdd or "").replace("-", "").replace("/", "")
    if len(s) == 8:
        return f"{s[:4]}-{s[4:6]}-{s[6:8]}"
    return s


def _fetch_fchart_series(symbol, count=3200):
    """네이버 fchart 일봉 (수정주가) 조회 -> {YYYYMMDD: {o, h, l, c, v}}"""
    url = (
        f"https://fchart.stock.naver.com/sise.nhn"
        f"?symbol={symbol}&timeframe=day&count={count}&requestType=0"
    )
    r = requests.get(url, headers=NAVER_HEADERS, timeout=20)
    r.raise_for_status()
    items = re.findall(r'data="([^"]+)"', r.text)
    out = {}
    for row in items:
        parts = row.split("|")
        if len(parts) < 5:
            continue
        dt = parts[0].strip()
        try:
            o = float(parts[1])
            h = float(parts[2])
            l = float(parts[3])
            c = float(parts[4])
            v = float(parts[5]) if len(parts) > 5 else 0.0
            if c > 0:
                out[dt] = {"o": o, "h": h, "l": l, "c": c, "v": v}
        except Exception:
            continue
    return out


def _get_trading_calendar_and_benchmarks():
    """
    네이버 fchart에서 KPI200(코스피200)과 229200(KODEX 코스닥150) / KOSDAQ 일봉을 받아
    연도별 12월 마지막 거래일과 익년 1월 마지막 거래일, 지수 벤치마크 수익률을 추출.
    """
    kpi200 = _fetch_fchart_series("KPI200", count=3500)
    kospi = _fetch_fchart_series("KOSPI", count=3500)
    kosdaq = _fetch_fchart_series("KOSDAQ", count=3500)
    ksq150_etf = _fetch_fchart_series("229200", count=3500)

    dates = sorted(kpi200.keys())
    if not dates:
        raise RuntimeError("KPI200 거래일 조회 실패")

    latest_dt = dates[-1]
    latest_yr = int(latest_dt[:4])
    latest_mm = int(latest_dt[4:6])

    # 완성된 10개년 구간: latest_dt가 12월이면 (latest_yr-10 .. latest_yr-1)이 10개년 완성,
    # latest_dt가 1~11월이고 1월말이 지났으면 (latest_yr-10 .. latest_yr-1) 중 Jan 완료분.
    pairs = []
    for yr in range(latest_yr - 12, latest_yr + 1):
        dec_days = [d for d in dates if d.startswith(f"{yr}12")]
        if not dec_days:
            continue
        dec_last = dec_days[-1]
        # 해당 연도 12월이 아직 끝나지 않았는지 확인 (예: 12월 27일 이전이면 미완성)
        if yr == latest_yr and int(dec_last[6:8]) < 28:
            continue
        jan_days = [d for d in dates if d.startswith(f"{yr + 1}01")]
        jan_complete = False
        jan_last = None
        if jan_days:
            # 익년 2월 이후 거래일이 있거나, 1월 28일 이후로 1월 마감된 경우
            feb_or_later = [d for d in dates if d >= f"{yr + 1}0201"]
            if feb_or_later:
                jan_complete = True
                jan_last = jan_days[-1]
            else:
                jan_last = jan_days[-1]

        # 전년도(yr) 연간 코스피지수 상승률 (예: 2025→2026.01 행에는 2025년 코스피 연간 등락률)
        prev_dec_days = [d for d in dates if d.startswith(f"{yr - 1}12")]
        prev_yr_kospi_ret = None
        if prev_dec_days and dec_last in kospi and prev_dec_days[-1] in kospi:
            prev_yr_kospi_ret = round((kospi[dec_last]["c"] / kospi[prev_dec_days[-1]]["c"] - 1.0) * 100.0, 2)

        # 벤치마크 1월 수익률
        k200_ret = None
        kq150_ret = None
        kq_ret = None
        if jan_last and dec_last in kpi200 and jan_last in kpi200:
            k200_ret = round((kpi200[jan_last]["c"] / kpi200[dec_last]["c"] - 1.0) * 100.0, 2)
        if jan_last and dec_last in ksq150_etf and jan_last in ksq150_etf:
            kq150_ret = round((ksq150_etf[jan_last]["c"] / ksq150_etf[dec_last]["c"] - 1.0) * 100.0, 2)
        if jan_last and dec_last in kosdaq and jan_last in kosdaq:
            kq_ret = round((kosdaq[jan_last]["c"] / kosdaq[dec_last]["c"] - 1.0) * 100.0, 2)

        pairs.append({
            "year": yr,
            "prevDecDate": prev_dec_days[-1] if prev_dec_days else None,
            "decDate": dec_last,
            "janDate": jan_last if jan_complete else None,
            "janInProgressDate": (jan_last if (jan_last and not jan_complete) else None),
            "isComplete": jan_complete,
            "bench": {
                "kospi200": k200_ret,
                "kosdaq150": kq150_ret if kq150_ret is not None else kq_ret,
                "kosdaq": kq_ret,
                "prevYearKospi": prev_yr_kospi_ret,
            },
        })

    completed = [p for p in pairs if p["isComplete"]][-LOOKBACK_YEARS:]
    live = [p for p in pairs if not p["isComplete"]]
    live_latest = live[-1] if live else None
    return completed, live_latest, latest_dt


def _fetch_krx_index_constituents(ind_idx, ind_idx2, trd_dd):
    """KRX MDCSTAT00601: 특정 거래일 시점 KOSPI200(1/028) 또는 KOSDAQ150(2/203) 구성종목"""
    for attempt in range(3):
        try:
            r = requests.post(
                KRX_URL,
                data={
                    "bld": "dbms/MDC/STAT/standard/MDCSTAT00601",
                    "indIdx": str(ind_idx),
                    "indIdx2": str(ind_idx2),
                    "trdDd": str(trd_dd),
                },
                headers=KRX_HEADERS,
                timeout=20,
            )
            r.raise_for_status()
            out = r.json().get("output", [])
            if out:
                return out
        except Exception as e:
            if attempt == 2:
                print(f"[WARN] KRX MDCSTAT00601 실패 ({ind_idx}/{ind_idx2} {trd_dd}): {e}")
            time.sleep(0.5 * (attempt + 1))
    return []


def _fetch_krx_all_stocks_on_date(trd_dd):
    """KRX MDCSTAT01501: 특정 거래일 전종목 시세 {code: row}"""
    for attempt in range(3):
        try:
            r = requests.post(
                KRX_URL,
                data={
                    "bld": "dbms/MDC/STAT/standard/MDCSTAT01501",
                    "mktId": "ALL",
                    "trdDd": str(trd_dd),
                },
                headers=KRX_HEADERS,
                timeout=25,
            )
            r.raise_for_status()
            out = r.json().get("OutBlock_1", [])
            if out:
                return {str(x.get("ISU_SRT_CD", "")).strip(): x for x in out}
        except Exception as e:
            if attempt == 2:
                print(f"[WARN] KRX MDCSTAT01501 실패 ({trd_dd}): {e}")
            time.sleep(0.5 * (attempt + 1))
    return {}


class KiwoomDailyClient:
    """키움 REST API ka10081 (수정주가 일봉) 헬퍼 — 토큰 발급 실패 시 우아하게 비활성화"""

    def __init__(self):
        self.token = None
        self.base_url = None
        self.enabled = False
        self.calls = 0
        self.verified = 0
        try:
            import kiwoom_flow
            cfg = kiwoom_flow.load_env()
            appkey = cfg.get("KIWOOM_APPKEY", "").strip()
            secret = cfg.get("KIWOOM_SECRETKEY", "").strip()
            env_mode = cfg.get("KIWOOM_ENV", "prod").strip() or "prod"
            if appkey and secret:
                tok = kiwoom_flow.get_kiwoom_token(appkey, secret, env_mode=env_mode)
                if tok:
                    self.token = tok
                    self.base_url = kiwoom_flow.get_base_url(env_mode)
                    self.enabled = True
        except Exception as e:
            print(f"[INFO] 키움 API 비활성 (백업 소스 사용): {e}")

    def fetch_window(self, code, jan_date, dec_date, start_date=None):
        """
        ka10081(upd_stkpc_tp='1')으로 jan_date 기준 과거 일봉을 가져와
        start_date(또는 dec_date) ~ jan_date 구간 {YYYYMMDD: {o,h,l,c}} 반환.
        """
        if not self.enabled or not jan_date:
            return None
        cut_date = start_date or dec_date
        try:
            self.calls += 1
            r = requests.post(
                self.base_url + "/api/dostk/chart",
                headers={
                    "Content-Type": "application/json;charset=UTF-8",
                    "authorization": f"Bearer {self.token}",
                    "api-id": "ka10081",
                },
                json={
                    "stk_cd": str(code),
                    "base_dt": str(jan_date),
                    "upd_stkpc_tp": "1",
                },
                timeout=12,
            )
            if r.status_code != 200:
                return None
            d = r.json()
            rows = d.get("stk_dt_pole_chart_qry") or []
            if not rows:
                return None
            res = {}
            for row in rows:
                dt = str(row.get("dt", "")).strip()
                if not dt:
                    continue
                if dt < cut_date:
                    break
                if dt > jan_date:
                    continue
                c = _pnum(row.get("cur_prc"))
                h = _pnum(row.get("high_pric"))
                l = _pnum(row.get("low_pric"))
                o = _pnum(row.get("open_pric"))
                if c and c > 0:
                    res[dt] = {
                        "o": abs(o) if o else abs(c),
                        "h": abs(h) if h else abs(c),
                        "l": abs(l) if l else abs(c),
                        "c": abs(c),
                    }
            if dec_date in res and jan_date in res:
                self.verified += 1
                return res
            return None
        except Exception:
            return None


def _calc_stats(trades, yearly_rows):
    """종목 단위 + 연도 동일비중 포트폴리오 통계 계산"""
    rets = [t["janRetPct"] for t in trades if t.get("janRetPct") is not None]
    alphas = [t["alphaPct"] for t in trades if t.get("alphaPct") is not None]
    max_highs = [t["janMaxHighPct"] for t in trades if t.get("janMaxHighPct") is not None]
    mdds = [t["janMaxLowPct"] for t in trades if t.get("janMaxLowPct") is not None]

    n = len(rets)
    if n == 0:
        return {
            "count": 0,
            "avgRet": None,
            "medianRet": None,
            "winRate": None,
            "winCount": 0,
            "avgAlpha": None,
            "avgMaxHigh": None,
            "avgMaxLow": None,
            "best": None,
            "worst": None,
            "activeYears": 0,
            "yearAvgRet": None,
            "yearWinRate": None,
            "yearWinCount": 0,
            "cumCompoundRet": None,
        }

    wins = [r for r in rets if r > 0]
    sorted_t = sorted([t for t in trades if t.get("janRetPct") is not None], key=lambda x: x["janRetPct"])
    worst = sorted_t[0]
    best = sorted_t[-1]

    # 연도별 동일비중 수익률 집계
    yr_rets = []
    for yr_row in yearly_rows:
        if yr_row.get("avgRet") is not None:
            yr_rets.append(yr_row["avgRet"])
    cum = 1.0
    for r in yr_rets:
        cum *= (1.0 + r / 100.0)
    cum_pct = round((cum - 1.0) * 100.0, 2) if yr_rets else None
    yr_wins = sum(1 for r in yr_rets if r > 0)

    return {
        "count": n,
        "avgRet": round(sum(rets) / n, 2),
        "medianRet": round(statistics.median(rets), 2),
        "winRate": round(len(wins) / n * 100.0, 1),
        "winCount": len(wins),
        "avgAlpha": round(sum(alphas) / len(alphas), 2) if alphas else None,
        "avgMaxHigh": round(sum(max_highs) / len(max_highs), 2) if max_highs else None,
        "avgMaxLow": round(sum(mdds) / len(mdds), 2) if mdds else None,
        "best": {
            "year": best["year"],
            "code": best["code"],
            "name": best["name"],
            "market": best["market"],
            "decRetPct": best["decRetPct"],
            "janRetPct": best["janRetPct"],
        },
        "worst": {
            "year": worst["year"],
            "code": worst["code"],
            "name": worst["name"],
            "market": worst["market"],
            "decRetPct": worst["decRetPct"],
            "janRetPct": worst["janRetPct"],
        },
        "activeYears": len(yr_rets),
        "yearAvgRet": round(sum(yr_rets) / len(yr_rets), 2) if yr_rets else None,
        "yearWinRate": round(yr_wins / len(yr_rets) * 100.0, 1) if yr_rets else None,
        "yearWinCount": yr_wins,
        "cumCompoundRet": cum_pct,
    }


def _build_side_summary(trades, completed_pairs, market_filter="ALL"):
    """market_filter ('ALL' | 'KOSPI200' | 'KOSDAQ150') 별 연도별 + 전체 요약 생성"""
    if market_filter != "ALL":
        f_trades = [t for t in trades if t["market"] == market_filter]
    else:
        f_trades = list(trades)

    by_year = {}
    for t in f_trades:
        by_year.setdefault(t["year"], []).append(t)

    yearly_rows = []
    for p in completed_pairs:
        yr = p["year"]
        ys = by_year.get(yr, [])
        rets = [t["janRetPct"] for t in ys if t.get("janRetPct") is not None]
        alphas = [t["alphaPct"] for t in ys if t.get("alphaPct") is not None]
        wins = sum(1 for r in rets if r > 0)
        b_k200 = p["bench"].get("kospi200")
        b_kq150 = p["bench"].get("kosdaq150")
        if market_filter == "KOSPI200":
            bench_val = b_k200
        elif market_filter == "KOSDAQ150":
            bench_val = b_kq150
        else:
            vals = [v for v in (b_k200, b_kq150) if v is not None]
            bench_val = round(sum(vals) / len(vals), 2) if vals else None

        yearly_rows.append({
            "year": yr,
            "decDate": _fmt_dt(p["decDate"]),
            "janDate": _fmt_dt(p["janDate"]),
            "count": len(rets),
            "avgRet": round(sum(rets) / len(rets), 2) if rets else None,
            "medianRet": round(statistics.median(rets), 2) if rets else None,
            "winCount": wins,
            "winRate": round(wins / len(rets) * 100.0, 1) if rets else None,
            "avgAlpha": round(sum(alphas) / len(alphas), 2) if alphas else None,
            "benchRet": bench_val,
            "benchK200": b_k200,
            "benchKq150": b_kq150,
            "prevYearKospiRet": p["bench"].get("prevYearKospi"),
            "topPick": max(ys, key=lambda x: x["janRetPct"])["name"] if ys else None,
            "topRet": max(ys, key=lambda x: x["janRetPct"])["janRetPct"] if ys else None,
        })

    return {
        "stats": _calc_stats(f_trades, yearly_rows),
        "yearly": yearly_rows,
    }


def run_backtest():
    t0 = time.time()
    print("[전략 #1] 연말 마지막 거래일 ±5% 급락·급등 → 1월말 성적 (10년 백테스트) 시작")

    completed_pairs, live_latest, latest_dt = _get_trading_calendar_and_benchmarks()
    print(
        f"  완성 구간 {len(completed_pairs)}개년: "
        f"{completed_pairs[0]['year']}({completed_pairs[0]['decDate']}->{completed_pairs[0]['janDate']}) ~ "
        f"{completed_pairs[-1]['year']}({completed_pairs[-1]['decDate']}->{completed_pairs[-1]['janDate']})"
    )
    if live_latest:
        print(f"  최신 연말 관찰 구간: {live_latest['year']} ({live_latest['decDate']})")

    kiwoom = KiwoomDailyClient()
    print(f"  키움 REST API ka10081 교차검증: {'활성' if kiwoom.enabled else '비활성(KRX+네이버 백업)'}")

    naver_cache = {}

    def get_naver_window(code, start_dt, end_dt, req_dec=None, req_jan=None):
        if code not in naver_cache:
            try:
                naver_cache[code] = _fetch_fchart_series(code, count=3500)
            except Exception:
                naver_cache[code] = {}
        s = naver_cache[code]
        if not s:
            return None
        win = {d: v for d, v in s.items() if start_dt <= d <= end_dt}
        d0 = req_dec or start_dt
        d1 = req_jan or end_dt
        if d0 in win and d1 in win:
            return win
        return None

    drop_trades = []
    rise_trades = []
    universe_meta = []

    for p in completed_pairs:
        yr = p["year"]
        prev_dec_dt = p.get("prevDecDate")
        dec_dt = p["decDate"]
        jan_dt = p["janDate"]

        k200 = _fetch_krx_index_constituents("1", "028", dec_dt)
        k150 = _fetch_krx_index_constituents("2", "203", dec_dt)
        jan_all = _fetch_krx_all_stocks_on_date(jan_dt)
        prev_dec_all = _fetch_krx_all_stocks_on_date(prev_dec_dt) if prev_dec_dt else {}

        # 중복 코드 방지 (KOSPI200 우선)
        seen = set()
        univ = []
        for row in k200:
            cd = str(row.get("ISU_SRT_CD", "")).strip()
            if cd and cd not in seen:
                seen.add(cd)
                univ.append((row, "KOSPI200"))
        for row in k150:
            cd = str(row.get("ISU_SRT_CD", "")).strip()
            if cd and cd not in seen:
                seen.add(cd)
                univ.append((row, "KOSDAQ150"))

        yr_drops = 0
        yr_rises = 0

        for row, mkt in univ:
            code = str(row.get("ISU_SRT_CD", "")).strip()
            name = str(row.get("ISU_ABBRV", "")).strip()
            dec_ret = _pnum(row.get("FLUC_RT"))
            dec_close_raw = _pnum(row.get("TDD_CLSPRC"))
            mktcap = _pnum(row.get("MKTCAP"))
            if dec_ret is None or dec_close_raw is None or dec_close_raw <= 0:
                continue

            side = None
            if dec_ret <= -THRESHOLD_PCT:
                side = "DROP"
            elif dec_ret >= THRESHOLD_PCT:
                side = "RISE"
            else:
                continue

            # 1) KRX 원시 종가 기반 1월말 수익률
            jan_row = jan_all.get(code)
            jan_close_raw = _pnum(jan_row.get("TDD_CLSPRC")) if jan_row else None
            krx_raw_ret = None
            if jan_close_raw and jan_close_raw > 0:
                krx_raw_ret = (jan_close_raw / dec_close_raw - 1.0) * 100.0

            # 2) 키움 ka10081 수정주가 일봉 조회 (액면분할/권리락 보정 + 1월 최고/최저 + 전년도 연간 상승률)
            win = kiwoom.fetch_window(code, jan_dt, dec_dt, start_date=prev_dec_dt or dec_dt)
            price_src = "키움(수정주가)"
            if not win:
                win = get_naver_window(code, prev_dec_dt or dec_dt, jan_dt, req_dec=dec_dt, req_jan=jan_dt)
                price_src = "네이버(수정주가)" if win else "KRX(원시종가)"

            jan_ret = None
            jan_max_high = None
            jan_max_low = None
            prev_yr_ret = None
            adj_corrected = False

            if win and dec_dt in win and jan_dt in win:
                c0 = win[dec_dt]["c"]
                c1 = win[jan_dt]["c"]
                jan_ret = round((c1 / c0 - 1.0) * 100.0, 2)
                if prev_dec_dt and prev_dec_dt in win and win[prev_dec_dt]["c"] > 0:
                    prev_yr_ret = round((c0 / win[prev_dec_dt]["c"] - 1.0) * 100.0, 2)
                jan_only = [v for d, v in win.items() if d > dec_dt]
                if jan_only:
                    hi = max(v["h"] for v in jan_only)
                    lo = min(v["l"] for v in jan_only)
                    jan_max_high = round((hi / c0 - 1.0) * 100.0, 2)
                    jan_max_low = round((lo / c0 - 1.0) * 100.0, 2)
                if krx_raw_ret is not None and abs(jan_ret - krx_raw_ret) >= 1.0:
                    adj_corrected = True
            elif krx_raw_ret is not None:
                jan_ret = round(krx_raw_ret, 2)
            else:
                # 1월 중 상장폐지/거래정지 등 예외
                continue

            if prev_yr_ret is None and prev_dec_dt:
                nwin = get_naver_window(code, prev_dec_dt, dec_dt, req_dec=prev_dec_dt, req_jan=dec_dt)
                if nwin and prev_dec_dt in nwin and dec_dt in nwin and nwin[prev_dec_dt]["c"] > 0:
                    prev_yr_ret = round((nwin[dec_dt]["c"] / nwin[prev_dec_dt]["c"] - 1.0) * 100.0, 2)
                elif code in prev_dec_all:
                    pc_raw = _pnum(prev_dec_all[code].get("TDD_CLSPRC"))
                    if pc_raw and pc_raw > 0:
                        prev_yr_ret = round((dec_close_raw / pc_raw - 1.0) * 100.0, 2)

            bench_ret = p["bench"]["kospi200"] if mkt == "KOSPI200" else p["bench"]["kosdaq150"]
            alpha = round(jan_ret - bench_ret, 2) if (bench_ret is not None and jan_ret is not None) else None

            rec = {
                "year": yr,
                "decDate": _fmt_dt(dec_dt),
                "janDate": _fmt_dt(jan_dt),
                "code": code,
                "name": name,
                "market": mkt,
                "side": side,
                "prevYearRetPct": prev_yr_ret,
                "decClose": int(round(dec_close_raw)),
                "decRetPct": round(dec_ret, 2),
                "janClose": int(round(jan_close_raw)) if jan_close_raw else None,
                "janRetPct": jan_ret,
                "benchRetPct": bench_ret,
                "alphaPct": alpha,
                "janMaxHighPct": jan_max_high,
                "janMaxLowPct": jan_max_low,
                "mktCapEok": round(mktcap / 1e8) if mktcap else None,
                "priceSource": price_src,
                "adjCorrected": adj_corrected,
            }
            if side == "DROP":
                drop_trades.append(rec)
                yr_drops += 1
            else:
                rise_trades.append(rec)
                yr_rises += 1

            if kiwoom.enabled:
                time.sleep(0.06)

        universe_meta.append({
            "year": yr,
            "decDate": _fmt_dt(dec_dt),
            "janDate": _fmt_dt(jan_dt),
            "kospi200Count": len(k200),
            "kosdaq150Count": len(k150),
            "dropCount": yr_drops,
            "riseCount": yr_rises,
            "benchK200": p["bench"]["kospi200"],
            "benchKq150": p["bench"]["kosdaq150"],
            "prevYearKospiRet": p["bench"].get("prevYearKospi"),
        })
        print(f"  {yr} ({dec_dt}->{jan_dt}): 급락 {yr_drops}건 | 급등 {yr_rises}건")
        time.sleep(0.15)

    # 최신 연말(예: 2026-12-30) 실시간 관찰 리스트
    live_watchlist = None
    if live_latest:
        l_yr = live_latest["year"]
        l_prev_dec = live_latest.get("prevDecDate")
        l_dec = live_latest["decDate"]
        l_jan_cur = live_latest.get("janInProgressDate")
        k200 = _fetch_krx_index_constituents("1", "028", l_dec)
        k150 = _fetch_krx_index_constituents("2", "203", l_dec)
        cur_all = _fetch_krx_all_stocks_on_date(l_jan_cur) if l_jan_cur else {}
        l_prev_all = _fetch_krx_all_stocks_on_date(l_prev_dec) if l_prev_dec else {}

        seen = set()
        l_drops = []
        l_rises = []
        for rows_m, mkt in ((k200, "KOSPI200"), (k150, "KOSDAQ150")):
            for row in rows_m:
                code = str(row.get("ISU_SRT_CD", "")).strip()
                if not code or code in seen:
                    continue
                seen.add(code)
                dec_ret = _pnum(row.get("FLUC_RT"))
                dec_close = _pnum(row.get("TDD_CLSPRC"))
                mktcap = _pnum(row.get("MKTCAP"))
                if dec_ret is None or not dec_close:
                    continue
                side = "DROP" if dec_ret <= -THRESHOLD_PCT else ("RISE" if dec_ret >= THRESHOLD_PCT else None)
                if not side:
                    continue
                cur_row = cur_all.get(code)
                cur_close = _pnum(cur_row.get("TDD_CLSPRC")) if cur_row else None
                cur_ret = round((cur_close / dec_close - 1.0) * 100.0, 2) if (cur_close and dec_close) else None
                l_prev_yr_ret = None
                if l_prev_dec:
                    nwin = get_naver_window(code, l_prev_dec, l_dec, req_dec=l_prev_dec, req_jan=l_dec)
                    if nwin and l_prev_dec in nwin and l_dec in nwin and nwin[l_prev_dec]["c"] > 0:
                        l_prev_yr_ret = round((nwin[l_dec]["c"] / nwin[l_prev_dec]["c"] - 1.0) * 100.0, 2)
                    elif code in l_prev_all:
                        pc_raw = _pnum(l_prev_all[code].get("TDD_CLSPRC"))
                        if pc_raw and pc_raw > 0:
                            l_prev_yr_ret = round((dec_close / pc_raw - 1.0) * 100.0, 2)
                item = {
                    "year": l_yr,
                    "decDate": _fmt_dt(l_dec),
                    "code": code,
                    "name": str(row.get("ISU_ABBRV", "")).strip(),
                    "market": mkt,
                    "side": side,
                    "prevYearRetPct": l_prev_yr_ret,
                    "decClose": int(round(dec_close)),
                    "decRetPct": round(dec_ret, 2),
                    "mktCapEok": round(mktcap / 1e8) if mktcap else None,
                    "curDate": _fmt_dt(l_jan_cur) if l_jan_cur else None,
                    "curClose": int(round(cur_close)) if cur_close else None,
                    "curRetPct": cur_ret,
                }
                if side == "DROP":
                    l_drops.append(item)
                else:
                    l_rises.append(item)

        l_drops.sort(key=lambda x: x["decRetPct"])
        l_rises.sort(key=lambda x: x["decRetPct"], reverse=True)
        live_watchlist = {
            "year": l_yr,
            "decDate": _fmt_dt(l_dec),
            "targetMonth": f"{l_yr + 1}-01",
            "inProgressDate": _fmt_dt(l_jan_cur) if l_jan_cur else None,
            "prevYearKospiRet": live_latest["bench"].get("prevYearKospi"),
            "dropCount": len(l_drops),
            "riseCount": len(l_rises),
            "drops": l_drops,
            "rises": l_rises,
        }
        print(f"  [최신 관찰] {l_yr} ({l_dec}): 급락 {len(l_drops)}종목 | 급등 {len(l_rises)}종목")

    # 정렬: 최신 연도 우선, 같은 연도 내에서는 1월 수익률 내림차순
    drop_trades.sort(key=lambda x: (-x["year"], -(x["janRetPct"] if x["janRetPct"] is not None else -999)))
    rise_trades.sort(key=lambda x: (-x["year"], -(x["janRetPct"] if x["janRetPct"] is not None else -999)))

    summary = {
        "drop": {
            "ALL": _build_side_summary(drop_trades, completed_pairs, "ALL"),
            "KOSPI200": _build_side_summary(drop_trades, completed_pairs, "KOSPI200"),
            "KOSDAQ150": _build_side_summary(drop_trades, completed_pairs, "KOSDAQ150"),
        },
        "rise": {
            "ALL": _build_side_summary(rise_trades, completed_pairs, "ALL"),
            "KOSPI200": _build_side_summary(rise_trades, completed_pairs, "KOSPI200"),
            "KOSDAQ150": _build_side_summary(rise_trades, completed_pairs, "KOSDAQ150"),
        },
    }

    now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
    payload = {
        "strategyId": "yearend_5pct_jan_effect",
        "title": "연말 마지막 거래일 ±5% → 1월말 효과",
        "updatedAt": now_kst,
        "latestMarketDate": _fmt_dt(latest_dt),
        "thresholdPct": THRESHOLD_PCT,
        "periodLabel": f"{completed_pairs[0]['year']}~{completed_pairs[-1]['year']} ({len(completed_pairs)}개년)",
        "universeDesc": "각 연도 마지막 거래일 시점 KRX 공식 KOSPI 200 + KOSDAQ 150 실제 편입 종목 (생존편향 제거)",
        "verification": {
            "krxPointInTime": True,
            "kiwoomEnabled": kiwoom.enabled,
            "kiwoomCalls": kiwoom.calls,
            "kiwoomVerified": kiwoom.verified,
            "totalTrades": len(drop_trades) + len(rise_trades),
            "adjCorrectedCount": sum(1 for t in drop_trades + rise_trades if t.get("adjCorrected")),
        },
        "universeByYear": universe_meta,
        "summary": summary,
        "trades": {
            "drop": drop_trades,
            "rise": rise_trades,
        },
        "liveWatchlist": live_watchlist,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    elapsed = round(time.time() - t0, 1)
    d_all = summary["drop"]["ALL"]["stats"]
    r_all = summary["rise"]["ALL"]["stats"]
    print(f"\n[완료] {OUT_JSON} 저장 ({elapsed}초)")
    print(
        f"  📉 연말 -5% 이하 급락 ({d_all['count']}건): "
        f"평균 {d_all['avgRet']:+.2f}% | 중앙값 {d_all['medianRet']:+.2f}% | "
        f"승률 {d_all['winRate']:.1f}% ({d_all['winCount']}/{d_all['count']}) | "
        f"벤치마크대비 {d_all['avgAlpha']:+.2f}%p | 연도동일비중 평균 {d_all['yearAvgRet']:+.2f}% (10년 누적 {d_all['cumCompoundRet']:+.1f}%)"
    )
    print(
        f"  📈 연말 +5% 이상 급등 ({r_all['count']}건): "
        f"평균 {r_all['avgRet']:+.2f}% | 중앙값 {r_all['medianRet']:+.2f}% | "
        f"승률 {r_all['winRate']:.1f}% ({r_all['winCount']}/{r_all['count']}) | "
        f"벤치마크대비 {r_all['avgAlpha']:+.2f}%p | 연도동일비중 평균 {r_all['yearAvgRet']:+.2f}% (10년 누적 {r_all['cumCompoundRet']:+.1f}%)"
    )
    return payload


if __name__ == "__main__":
    run_backtest()
