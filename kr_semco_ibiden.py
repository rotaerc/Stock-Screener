# -*- coding: utf-8 -*-
"""
삼성전기(009150 · KRX) vs 이비덴(4062.T · TSE) 실시간 당일 · 주간 · 월간 · 연간 동조화 비교 수집기
====================================================================================================
- 당일 실시간 분봉 (09:00 ~ 15:30 KST — 한국·일본 시차 0시간, TSE 점심휴장 11:30~12:30):
  * 삼성전기: 네이버 증권 1분봉 API + 실시간 KRX/NXT 체결가 (지연 0초)
  * 이비덴: Yahoo Finance 4062.T 1분봉 (폴백: TradingView TSE:4062 5분봉)
- 일봉 3년 (2024-01-01 ~ 현재, 주간·월간·연간 비교용):
  * 삼성전기: 네이버 증권 일봉 API (KRX 확정 종가)
  * 이비덴: 네이버 해외주식 일봉 API (폴백: Yahoo Finance 4062.T 3년 일봉)
- 장중 2분 주기 실행 시 일봉 히스토리는 당일 캐시를 재사용하여 < 1초 내 초고속 증분 갱신

사용법:
  python kr_semco_ibiden.py             # 수집 -> kr_semco_ibiden.json 저장
  python kr_semco_ibiden.py --build     # 수집 -> kr_semco_ibiden.json + index.html 갱신
"""

import json
import os
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON_PATH = os.path.join(HERE, "kr_semco_ibiden.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)
NAVER_HDR = {"User-Agent": UA, "Referer": "https://stock.naver.com/"}
YH_HDR = {"User-Agent": UA}


def _num(v):
    if v is None or v == "":
        return None
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def _fetch_semco_realtime():
    """네이버 실시간 API에서 삼성전기(009150) 현재가·전일종가·등락률·NXT 시세 조회."""
    try:
        r = requests.get(
            "https://polling.finance.naver.com/api/realtime/domestic/stock/009150",
            headers=NAVER_HDR,
            timeout=8,
        )
        if r.status_code != 200:
            return {}
        arr = (r.json().get("datas") or [])
        if not arr:
            return {}
        d = arr[0]
        cur = _num(d.get("closePrice"))
        chg = _num(d.get("compareToPreviousClosePrice"))
        pct = _num(d.get("fluctuationsRatio"))
        prev = None
        if cur is not None and chg is not None:
            # Naver compareToPreviousClosePrice is signed or unsigned depending on compareToPreviousPrice.code
            code_dir = str(((d.get("compareToPreviousPrice") or {}).get("code")) or "")
            signed_chg = -abs(chg) if code_dir in ("4", "5") else abs(chg)
            prev = round(cur - signed_chg, 2)
        nxt = d.get("overMarketPriceInfo") or {}
        nxt_p = _num(nxt.get("overPrice"))
        nxt_pct = _num(nxt.get("fluctuationsRatio"))
        td = str(d.get("localTradedAt") or "")[:10]
        return {
            "price": cur,
            "prevClose": prev,
            "chgPct": round(pct, 2) if pct is not None else None,
            "tradeDate": td,
            "nxtPrice": nxt_p,
            "nxtChgPct": round(nxt_pct, 2) if nxt_pct is not None else None,
            "nxtStatus": str(nxt.get("overMarketStatus") or ""),
        }
    except Exception:
        return {}


def _fetch_semco_minute(trade_date):
    """네이버 1분봉 API에서 삼성전기(009150) 당일 09:00~15:30 체결가 조회 ({HH:MM: price})."""
    dt8 = str(trade_date or "").replace("-", "")[:8]
    if len(dt8) != 8:
        dt8 = datetime.now(KST).strftime("%Y%m%d")
    try:
        r = requests.get(
            "https://api.stock.naver.com/chart/domestic/item/009150/minute",
            params={"startDateTime": f"{dt8}0900", "endDateTime": f"{dt8}1535"},
            headers=NAVER_HDR,
            timeout=8,
        )
        if r.status_code != 200:
            return {}
        arr = r.json()
        if not isinstance(arr, list):
            return {}
        out = {}
        for b in arr:
            ldt = str(b.get("localDateTime") or "")
            p = _num(b.get("currentPrice"))
            if len(ldt) >= 12 and p and p > 0:
                hhmm = f"{ldt[8:10]}:{ldt[10:12]}"
                if "09:00" <= hhmm <= "15:30":
                    out[hhmm] = p
        return out
    except Exception:
        return {}


def _fetch_ibiden_intraday():
    """Yahoo Finance 4062.T 1분봉 조회 -> (trade_date, prev_close, cur_price, {HH:MM: price})."""
    try:
        r = requests.get(
            "https://query1.finance.yahoo.com/v8/finance/chart/4062.T?range=1d&interval=1m",
            headers=YH_HDR,
            timeout=10,
        )
        if r.status_code == 200:
            res = ((r.json().get("chart") or {}).get("result") or [None])[0]
            if res:
                meta = res.get("meta") or {}
                prev_close = _num(meta.get("chartPreviousClose") or meta.get("previousClose"))
                reg_price = _num(meta.get("regularMarketPrice"))
                ts = res.get("timestamp") or []
                closes = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
                pts = {}
                tdate = ""
                for t, c in zip(ts, closes):
                    if c is None or c <= 0:
                        continue
                    dt = datetime.fromtimestamp(t, tz=KST)
                    tdate = dt.strftime("%Y-%m-%d")
                    hhmm = dt.strftime("%H:%M")
                    if "09:00" <= hhmm <= "15:30":
                        pts[hhmm] = round(float(c), 1)
                if pts:
                    return tdate, prev_close, reg_price, pts
    except Exception:
        pass

    # 폴백: TradingView TSE:4062 5분봉
    try:
        sys.path.insert(0, HERE)
        import us_market as um
        bars = um._fetch_tv_extended_bars("TSE:4062", "5", 90) or []
        by_dt = {}
        for b in bars:
            if len(b) >= 5 and b[4]:
                dt = datetime.fromtimestamp(float(b[0]), tz=KST)
                d_s = dt.strftime("%Y-%m-%d")
                by_dt.setdefault(d_s, {})[dt.strftime("%H:%M")] = round(float(b[4]), 1)
        if by_dt:
            dates = sorted(by_dt.keys())
            td = dates[-1]
            pts = by_dt[td]
            prev_c = None
            if len(dates) >= 2:
                prev_pts = by_dt[dates[-2]]
                prev_c = prev_pts[sorted(prev_pts.keys())[-1]]
            cur_p = pts[sorted(pts.keys())[-1]]
            return td, prev_c, cur_p, pts
    except Exception:
        pass
    return "", None, None, {}


def _fetch_semco_daily(start_str, end_str):
    try:
        r = requests.get(
            "https://api.stock.naver.com/chart/domestic/item/009150/day",
            params={"startDateTime": start_str, "endDateTime": end_str},
            headers=NAVER_HDR,
            timeout=10,
        )
        if r.status_code == 200:
            arr = r.json()
            if isinstance(arr, list):
                pm = {}
                for b in arr:
                    ld = str(b.get("localDate") or "")
                    cp = _num(b.get("closePrice"))
                    if len(ld) == 8 and cp and cp > 0:
                        pm[f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"] = round(cp, 1)
                if pm:
                    return pm
    except Exception:
        pass
    # 폴백: Yahoo 009150.KS
    try:
        r = requests.get(
            "https://query1.finance.yahoo.com/v8/finance/chart/009150.KS?range=3y&interval=1d",
            headers=YH_HDR,
            timeout=10,
        )
        if r.status_code == 200:
            res = ((r.json().get("chart") or {}).get("result") or [None])[0]
            if res:
                ts = res.get("timestamp") or []
                cl = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
                return {
                    datetime.fromtimestamp(t, tz=KST).strftime("%Y-%m-%d"): round(float(c), 1)
                    for t, c in zip(ts, cl) if c and c > 0
                }
    except Exception:
        pass
    return {}


def _fetch_ibiden_daily(start_str, end_str):
    try:
        r = requests.get(
            "https://api.stock.naver.com/chart/foreign/item/4062.T/day",
            params={"startDateTime": start_str, "endDateTime": end_str},
            headers=NAVER_HDR,
            timeout=10,
        )
        if r.status_code == 200:
            arr = r.json()
            if isinstance(arr, list):
                pm = {}
                for b in arr:
                    ld = str(b.get("localDate") or "")
                    cp = _num(b.get("closePrice"))
                    if len(ld) == 8 and cp and cp > 0:
                        pm[f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"] = round(cp, 1)
                if pm:
                    return pm
    except Exception:
        pass
    # 폴백: Yahoo 4062.T
    try:
        r = requests.get(
            "https://query1.finance.yahoo.com/v8/finance/chart/4062.T?range=3y&interval=1d",
            headers=YH_HDR,
            timeout=10,
        )
        if r.status_code == 200:
            res = ((r.json().get("chart") or {}).get("result") or [None])[0]
            if res:
                ts = res.get("timestamp") or []
                cl = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
                return {
                    datetime.fromtimestamp(t, tz=KST).strftime("%Y-%m-%d"): round(float(c), 1)
                    for t, c in zip(ts, cl) if c and c > 0
                }
    except Exception:
        pass
    return {}


def _downsample_intraday(semco_min, ibiden_min, semco_prev, ibiden_prev):
    """09:00~15:30 2분 단위 정렬(또는 실제 타임스탬프 병합)로 가볍고 정밀한 당일 시계열 생성.
    TSE 점심휴장(11:31~12:29) 구간은 이비덴 값을 null로 남겨 차트에서 점심 휴장을 정확히 표현."""
    all_times = sorted(set(semco_min.keys()) | set(ibiden_min.keys()))
    if not all_times:
        return []
    # 2분 단위 샘플링 (첫/마지막 시점 및 11:30/12:30 경계는 항상 포함)
    kept = []
    last_t = all_times[-1]
    for i, t in enumerate(all_times):
        mm = int(t[3:5])
        if i == 0 or t == last_t or t in ("09:00", "11:30", "12:30", "15:20", "15:30") or (mm % 2 == 0):
            kept.append(t)

    rows = []
    last_s = None
    last_ib = None
    for t in kept:
        sp = semco_min.get(t)
        if sp is not None:
            last_s = sp
        # 도쿄장 점심 휴장(11:31~12:29)은 이비덴 직전가 이어붙이지 않고 None 유지
        in_tse_lunch = ("11:31" <= t <= "12:29")
        ip = None if in_tse_lunch else ibiden_min.get(t)
        if ip is not None:
            last_ib = ip
        elif not in_tse_lunch and last_ib is not None and t <= (max(ibiden_min.keys()) if ibiden_min else ""):
            ip = last_ib

        s_use = last_s if (sp is None and last_s is not None) else sp
        s_pct = round((s_use / semco_prev - 1.0) * 100.0, 2) if (s_use and semco_prev and semco_prev > 0) else None
        i_pct = round((ip / ibiden_prev - 1.0) * 100.0, 2) if (ip and ibiden_prev and ibiden_prev > 0) else None
        rows.append([
            t,
            round(s_use, 0) if s_use is not None else None,
            s_pct,
            round(ip, 1) if ip is not None else None,
            i_pct,
        ])
    return rows


def collect_semco_ibiden(here=HERE, force_daily=False):
    out_path = os.path.join(here, "kr_semco_ibiden.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as f:
                prev_data = json.load(f) or {}
        except Exception:
            prev_data = {}

    now_dt = datetime.now(KST)
    start_year = max(2024, now_dt.year - 2)
    start_str = f"{start_year}01010000"
    end_str = now_dt.strftime("%Y%m%d2359")

    # 일봉 3년치는 기존 데이터가 오늘 날짜에 이미 갱신되었고 600일 이상 있으면 재사용(장중 2분 주기 초고속화)
    prev_daily = prev_data.get("daily") or []
    daily_synced_day = str(prev_data.get("dailySyncedDate") or "")
    need_daily = force_daily or (len(prev_daily) < 500) or (daily_synced_day != now_dt.strftime("%Y-%m-%d"))

    with ThreadPoolExecutor(max_workers=4) as ex:
        fut_srt = ex.submit(_fetch_semco_realtime)
        fut_ib_in = ex.submit(_fetch_ibiden_intraday)
        fut_sd = ex.submit(_fetch_semco_daily, start_str, end_str) if need_daily else None
        fut_id = ex.submit(_fetch_ibiden_daily, start_str, end_str) if need_daily else None

        semco_rt = fut_srt.result() or {}
        ib_date, ib_prev, ib_cur, ib_min = fut_ib_in.result()
        semco_dmap = fut_sd.result() if fut_sd else {}
        ibiden_dmap = fut_id.result() if fut_id else {}

    # 거래일 결정
    trade_date = semco_rt.get("tradeDate") or ib_date or now_dt.strftime("%Y-%m-%d")
    semco_min = _fetch_semco_minute(trade_date)

    # 일봉 병합 (기존 일봉 보존 + 신규 일봉 덮어쓰기)
    s_daily = {r[0]: r[1] for r in prev_daily if len(r) >= 3 and r[1] is not None}
    i_daily = {r[0]: r[2] for r in prev_daily if len(r) >= 3 and r[2] is not None}
    if semco_dmap:
        s_daily.update(semco_dmap)
    if ibiden_dmap:
        i_daily.update(ibiden_dmap)

    # 당일 실시간 가격을 일봉 최신일에 반영 (KRX 정규장 분봉 최종가 우선, 없으면 실시간가)
    semco_krx_last = semco_min[sorted(semco_min.keys())[-1]] if semco_min else None
    if trade_date:
        if semco_krx_last is not None:
            s_daily[trade_date] = round(float(semco_krx_last), 1)
        elif semco_rt.get("price") and trade_date not in s_daily:
            s_daily[trade_date] = round(float(semco_rt["price"]), 1)
    if ib_cur and (ib_date or trade_date):
        i_daily[ib_date or trade_date] = round(float(ib_cur), 1)

    all_dates = sorted(set(s_daily.keys()) | set(i_daily.keys()))
    daily_rows = []
    last_sp, last_ip = None, None
    for d in all_dates:
        sp = s_daily.get(d)
        ip = i_daily.get(d)
        if sp is not None:
            last_sp = sp
        if ip is not None:
            last_ip = ip
        if last_sp is not None and last_ip is not None:
            daily_rows.append([d, round(last_sp, 1), round(last_ip, 1)])

    # 전일 종가 보강 (당일 등락률 기준선)
    semco_prev = semco_rt.get("prevClose")
    if not semco_prev:
        prev_s_dates = [d for d in sorted(s_daily.keys()) if d < trade_date]
        if prev_s_dates:
            semco_prev = s_daily[prev_s_dates[-1]]
    if not ib_prev:
        prev_i_dates = [d for d in sorted(i_daily.keys()) if d < (ib_date or trade_date)]
        if prev_i_dates:
            ib_prev = i_daily[prev_i_dates[-1]]

    semco_cur = semco_rt.get("price") or (semco_min[sorted(semco_min.keys())[-1]] if semco_min else (daily_rows[-1][1] if daily_rows else None))
    ib_cur_use = ib_cur or (ib_min[sorted(ib_min.keys())[-1]] if ib_min else (daily_rows[-1][2] if daily_rows else None))

    semco_chg = semco_rt.get("chgPct")
    if semco_chg is None and semco_cur and semco_prev:
        semco_chg = round((semco_cur / semco_prev - 1.0) * 100.0, 2)
    ib_chg = round((ib_cur_use / ib_prev - 1.0) * 100.0, 2) if (ib_cur_use and ib_prev) else None

    intraday_rows = _downsample_intraday(semco_min, ib_min, semco_prev, ib_prev)
    # 휴장/장전 등으로 당일 분봉이 비어 있으면 기존 분봉 보존
    if not intraday_rows and prev_data.get("intraday"):
        intraday_rows = prev_data["intraday"]

    payload = {
        "updatedAt": now_dt.strftime("%Y-%m-%d %H:%M KST"),
        "tradeDate": trade_date,
        "ibidenDate": ib_date or trade_date,
        "dailySyncedDate": now_dt.strftime("%Y-%m-%d") if (semco_dmap or ibiden_dmap) else daily_synced_day,
        "semco": {
            "code": "009150",
            "name": "삼성전기",
            "market": "KRX",
            "currency": "KRW",
            "price": round(semco_cur, 0) if semco_cur is not None else None,
            "prevClose": round(semco_prev, 0) if semco_prev is not None else None,
            "chgPct": semco_chg,
            "nxtPrice": semco_rt.get("nxtPrice"),
            "nxtChgPct": semco_rt.get("nxtChgPct"),
            "nxtStatus": semco_rt.get("nxtStatus") or "",
        },
        "ibiden": {
            "code": "4062.T",
            "name": "이비덴 (Ibiden)",
            "market": "TSE",
            "currency": "JPY",
            "price": round(ib_cur_use, 1) if ib_cur_use is not None else None,
            "prevClose": round(ib_prev, 1) if ib_prev is not None else None,
            "chgPct": ib_chg,
        },
        "intraday": intraday_rows,
        "daily": daily_rows,
    }

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] 삼성전기 vs 이비덴 저장 완료: kr_semco_ibiden.json ({os.path.getsize(out_path):,} bytes) | "
        f"삼성전기 {payload['semco']['price']}({semco_chg:+.2f}%) · 이비덴 ¥{payload['ibiden']['price']}({ib_chg:+.2f}%) | "
        f"당일 {len(intraday_rows)}pts · 일봉 {len(daily_rows)}일"
    )
    return payload


def main():
    args = {a.lower() for a in sys.argv[1:]}
    collect_semco_ibiden(HERE, force_daily=("--force-daily" in args))
    if "--build" in args:
        import kospi200_yoy as ky
        ky.build_web_dashboard(HERE)


if __name__ == "__main__":
    main()
