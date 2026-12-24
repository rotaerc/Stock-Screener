# -*- coding: utf-8 -*-
"""
국내 44개 테마·섹터 일별 지수 히스토리 수집기 (주간 · 월간 · 연간 상승/하락 그래프용)
========================================================================================
- kr_market.py의 KR_THEME_BASKETS (44개 테마 핵심 구성종목) + 코스피(KOSPI) 일봉 종가를
  네이버 증권 공식 차트 API(/day)로 2024-01-01 ~ 현재까지 병렬 수집
- 각 섹터별 일별 동일가중(Equal-Weight) 누적 지수(기준일=100.0) 산출
- 결과: kr_sector_history.json (~150KB) -> 웹에서 주간·월간·연간 상승/하락 막대 그래프 & 누적 추이 선 그래프 표시

사용법:
  python kr_sector_history.py              # 수집 -> kr_sector_history.json 저장
  python kr_sector_history.py --build      # 수집 -> kr_sector_history.json + index.html 갱신
"""

import json
import os
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON_PATH = os.path.join(HERE, "kr_sector_history.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)
NAVER_HDR = {"User-Agent": UA, "Referer": "https://stock.naver.com/"}


def _num(v):
    if v is None or v == "":
        return None
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def _fetch_item_daily(code, start_str, end_str):
    """네이버 증권 일봉 종가 조회 (종목코드 -> {YYYY-MM-DD: close})."""
    try:
        r = requests.get(
            f"https://api.stock.naver.com/chart/domestic/item/{code}/day",
            params={"startDateTime": start_str, "endDateTime": end_str},
            headers=NAVER_HDR,
            timeout=10,
        )
        if r.status_code != 200:
            return code, {}
        arr = r.json()
        if not isinstance(arr, list):
            return code, {}
        pm = {}
        for b in arr:
            ld = str(b.get("localDate") or "").strip()
            cp = _num(b.get("closePrice"))
            if len(ld) == 8 and cp is not None and cp > 0:
                pm[f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"] = cp
        return code, pm
    except Exception:
        return code, {}


def _fetch_index_daily(idx_code, start_str, end_str):
    """네이버 증권 지수 일봉 종가 조회 (KOSPI / KOSDAQ)."""
    try:
        r = requests.get(
            f"https://api.stock.naver.com/chart/domestic/index/{idx_code}/day",
            params={"startDateTime": start_str, "endDateTime": end_str},
            headers=NAVER_HDR,
            timeout=10,
        )
        if r.status_code != 200:
            return {}
        arr = r.json()
        if not isinstance(arr, list):
            return {}
        pm = {}
        for b in arr:
            ld = str(b.get("localDate") or "").strip()
            cp = _num(b.get("closePrice"))
            if len(ld) == 8 and cp is not None and cp > 0:
                pm[f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"] = cp
        return pm
    except Exception:
        return {}


def _build_equal_weight_index(dates, member_codes, price_maps):
    """구성 종목들의 일별 수익률 평균(동일가중)으로 기준=100.0 지수 시계열 생성.
    일별 이상치(상장초기/분할 극단값)는 ±35% 클램핑으로 안정화."""
    n = len(dates)
    if n == 0:
        return []
    idx = [100.0]
    for i in range(1, n):
        d_prev = dates[i - 1]
        d_cur = dates[i]
        rets = []
        for cd in member_codes:
            pm = price_maps.get(cd)
            if not pm:
                continue
            p0 = pm.get(d_prev)
            p1 = pm.get(d_cur)
            if p0 and p1 and p0 > 0 and p1 > 0:
                r = (p1 / p0) - 1.0
                if -0.35 <= r <= 0.35:
                    rets.append(r)
        avg_r = (sum(rets) / len(rets)) if rets else 0.0
        idx.append(round(idx[-1] * (1.0 + avg_r), 2))
    return idx


def _calc_stock_period_returns(dates, member_list, price_maps):
    """각 종목의 최근 1주(5거래일)·1개월(21거래일)·연초대비(YTD)·1년(250거래일) 등락률 요약."""
    if not dates:
        return []
    d_last = dates[-1]
    cur_yr = d_last[:4]
    # 직전 연도 마지막 거래일 (YTD 기준)
    ytd_base = None
    for d in reversed(dates):
        if d[:4] < cur_yr:
            ytd_base = d
            break
    if not ytd_base:
        ytd_base = dates[0]

    d_1w = dates[-6] if len(dates) >= 6 else dates[0]
    d_1m = dates[-22] if len(dates) >= 22 else dates[0]
    d_1y = dates[-251] if len(dates) >= 251 else dates[0]
    d_5y = dates[0]

    def _ret(pm, d0, d1):
        p0 = pm.get(d0)
        p1 = pm.get(d1)
        if not p0 or not p1 or p0 <= 0:
            return None
        return round((p1 / p0 - 1.0) * 100.0, 2)

    out = []
    for cd, nm in member_list:
        pm = price_maps.get(cd) or {}
        if not pm:
            continue
        # 5년 수익률은 해당 종목 상장일/최초 거래일이 2022-01보다 늦으면 첫 거래일 기준 산출
        first_d = min(pm.keys()) if pm else d_5y
        base_5y = d_5y if d_5y in pm else first_d
        out.append({
            "c": cd,
            "n": nm,
            "w1": _ret(pm, d_1w, d_last),
            "m1": _ret(pm, d_1m, d_last),
            "ytd": _ret(pm, ytd_base, d_last),
            "y1": _ret(pm, d_1y, d_last),
            "y5": _ret(pm, base_5y, d_last),
        })
    return out


def collect_kr_sector_history(here=HERE):
    sys.path.insert(0, here)
    import kr_market as km

    now_dt = datetime.now(KST)
    # 5개년(2022-01-01 ~ 현재) 수집 -> 5년간 누적 + 2022~2026 연간·월간·주간 전체 지원
    start_year = max(2022, now_dt.year - 4)
    start_str = f"{start_year}01010000"
    end_str = now_dt.strftime("%Y%m%d2359")

    baskets = km.KR_THEME_BASKETS
    all_codes = sorted({cd for _tid, _tnm, _ico, _nq, mems in baskets for cd, _nm, _desc in mems})
    print(f"▶ 국내 {len(baskets)}개 섹터 주간·월간·연간 히스토리 수집 시작 ({start_year}-01-01 ~ 현재 · {len(all_codes)}종목)...")

    price_maps = {}
    kospi_pm = {}
    kosdaq_pm = {}

    with ThreadPoolExecutor(max_workers=24) as ex:
        fut_kp = ex.submit(_fetch_index_daily, "KOSPI", start_str, end_str)
        fut_kq = ex.submit(_fetch_index_daily, "KOSDAQ", start_str, end_str)
        futs = [ex.submit(_fetch_item_daily, cd, start_str, end_str) for cd in all_codes]
        for fut in as_completed(futs):
            cd, pm = fut.result()
            if pm:
                price_maps[cd] = pm
        kospi_pm = fut_kp.result()
        kosdaq_pm = fut_kq.result()

    # 기준 거래일 달력: KOSPI 거래일 기준
    dates = sorted(kospi_pm.keys())
    if not dates:
        all_d = set()
        for pm in price_maps.values():
            all_d.update(pm.keys())
        dates = sorted(all_d)

    if len(dates) < 20:
        print("  [경고] 거래일 데이터가 너무 적어 저장을 중단합니다.")
        return None

    # KOSPI / KOSDAQ 기준=100 지수화
    def _norm_idx(pm):
        base = None
        arr = []
        last_v = 100.0
        for d in dates:
            p = pm.get(d)
            if p and p > 0:
                if base is None:
                    base = p
                last_v = round((p / base) * 100.0, 2)
            arr.append(last_v)
        return arr

    kospi_idx = _norm_idx(kospi_pm)
    kosdaq_idx = _norm_idx(kosdaq_pm)

    sectors = []
    for tid, tnm, ico, _nq, mems in baskets:
        m_codes = [cd for cd, _nm, _desc in mems]
        m_pairs = [(cd, nm) for cd, nm, _desc in mems]
        idx_series = _build_equal_weight_index(dates, m_codes, price_maps)
        stocks_ret = _calc_stock_period_returns(dates, m_pairs, price_maps)
        sectors.append({
            "id": tid,
            "name": tnm,
            "icon": ico,
            "cnt": len(m_codes),
            "idx": idx_series,
            "stocks": stocks_ret,
        })

    payload = {
        "updatedAt": now_dt.strftime("%Y-%m-%d %H:%M KST"),
        "startDate": dates[0],
        "endDate": dates[-1],
        "dayCount": len(dates),
        "dates": dates,
        "kospi": kospi_idx,
        "kosdaq": kosdaq_idx,
        "sectors": sectors,
    }

    out_path = os.path.join(here, "kr_sector_history.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] 국내 섹터 히스토리 저장 완료: kr_sector_history.json ({os.path.getsize(out_path):,} bytes) | "
        f"{len(sectors)}개 섹터 · {len(dates)}영업일 ({dates[0]} ~ {dates[-1]})"
    )
    return payload


def main():
    args = set(sys.argv[1:])
    collect_kr_sector_history(HERE)
    if "--build" in args:
        import kospi200_yoy as ky
        ky.build_web_dashboard(HERE)


if __name__ == "__main__":
    main()
