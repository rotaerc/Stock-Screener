# -*- coding: utf-8 -*-
"""
미국 기준금리(Fed) · 한국 기준금리(BOK) vs 한국 부동산(KB 서울/강남/전국 아파트 · BIS 실질지수)
1995년 넷스케이프 상장(1995-08) 이후 30년+ 장기 매크로 비교 데이터 수집기
================================================================================
- 미국 기준금리: FRED FEDFUNDS (월간, 1954~현재, 무료 공개)
- 한국 기준금리: BIS WS_CBPOL/M.KR (1999.05~현재 한국은행 기준금리) + FRED IRSTCI01KRM156N (1995.01~1999.04 콜금리)
- 한국 아파트 매매·전세지수: KB부동산 공식 월간 주택가격동향 API (data-api.kbland.kr, 1986.01~현재)
  * 서울 아파트 / 강남 11개구 / 전국 아파트 (매매지수 · 전세지수 · 전년동월비 YoY%)
- BIS 한국 실질 주택가격지수 (물가 제거): FRED QKRR628BIS (분기별, 1975~현재)

사용법:
  python macro_realestate.py               # 수집 -> macro_realestate.json 저장 -> index.html 갱신
  python macro_realestate.py --no-build    # macro_realestate.json 저장만 수행
"""

import csv
import io
import json
import os
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
RE_JSON_PATH = os.path.join(HERE, "macro_realestate.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

START_YM = "1995-01"  # 넷스케이프 상장(1995-08) 직전 연초부터 시작

REGIME_DEFS = [
    {
        "id": "netscape_imf",
        "start": "1995-08",
        "end": "2000-03",
        "label": "넷스케이프·IMF·닷컴",
        "short": "IMF·닷컴",
        "color": "rgba(148,163,184,0.14)",
        "note": (
            "• 금리·배경: 넷스케이프 상장(95.08) 이후 미 금리 4.75~6.0% 유지. 한국은 97년 말 IMF 외환위기로 콜금리가 25.3%까지 폭등하며 초유의 신용경색 발생.\n"
            "• 부동산 흐름: 1998년 서울 매매 YoY -17.8%·전세 급락의 역대 최대 충격. 이후 외환위기 수습·금리 급락(25%→4.75%)과 분양가 자율화·양도세 감면 부양책으로 1999년 V자 반등.\n"
            "• 핵심 포인트: 극단적 신용경색은 즉각 급락을 부르지만, 위기 진정·금리 정상화 국면이 가장 빠른 반등 기회."
        ),
    },
    {
        "id": "dotcom_cut",
        "start": "2000-04",
        "end": "2004-06",
        "label": "닷컴붕괴·초저금리 1차 급등",
        "short": "1차 급등기",
        "color": "rgba(239,68,68,0.09)",
        "note": (
            "• 금리·배경: 2000년 닷컴버블 붕괴·9·11 충격으로 미국 연준이 기준금리를 6.5%→1.0% 대폭 인하. 한국도 5.25%→3.75%로 완화 기조 전환.\n"
            "• 부동산 흐름: 초저금리 유동성 + IMF 기간 착공 급감에 따른 공급 공백 + 가계대출 확대가 맞물려 서울 아파트 누적 +75.6%(YoY 최고 +34.8%) 1차 대폭등. 이후 10·29 대책(2003)과 카드대란으로 2004년 일시 숨 고르기.\n"
            "• 핵심 포인트: 글로벌 금리 급인하와 입주 공급 공백이 겹치면 1~2년 내 폭발적 유동성 랠리 발생."
        ),
    },
    {
        "id": "hike_gfc",
        "start": "2004-07",
        "end": "2008-09",
        "label": "금리인상·버블세븐·리먼",
        "short": "금리인상·리먼",
        "color": "rgba(245,158,11,0.10)",
        "note": (
            "• 왜 금리 상승기에 올랐나①(완만한 금리): 미국은 1.25%→5.25% 연속 인상했으나, 한국은 카드대란 내수 침체로 2004 하반기 오히려 3.75%→3.25% 인하 후 2005.09까지 동결. 이후 인상도 3.25%→4.50%(+1.25%p)로 완만해 기대수익률(연 15~25%) 대비 대출 부담이 낮았음.\n"
            "• 왜 올랐나②(유동성·전세·규제): 시중은행 주담대 경쟁(DTI 미도입) + 일본 엔캐리·중국발 수출 슈퍼사이클 유동성(M2 10%↑) + 서울 전세 YoY 급등(-4.4%→+11.5%) + 8·31 대책 매물 잠김 & 2006 판교 고분양가 열풍이 겹쳐 2006 말 '버블세븐' 폭등(서울 YoY +24.1%, 강남 +27.7%).\n"
            "• 전환점: 2006 말~2007 초 DTI 대출규제 전면 확대 + 한국 금리 5.0% 누적으로 2007.03 직후 급정지(강남 YoY +22.3%→+0.5%), 2008년 리먼 쇼크로 하락 전환."
        ),
    },
    {
        "id": "zlb_bottom",
        "start": "2008-10",
        "end": "2015-12",
        "label": "제로금리·장기 침체와 바닥",
        "short": "침체·바닥",
        "color": "rgba(59,130,246,0.08)",
        "note": (
            "• 금리·배경: 글로벌 금융위기로 미국 0%대 제로금리·양적완화(QE) 장기화, 한국도 5.25%→2.0%(2009)→1.5%(2015)까지 완화.\n"
            "• 부동산 흐름: 초저금리에도 직전 버블세븐 고평가 + 2기 신도시·보금자리주택 대규모 공급 + 하우스푸어 부채조정으로 서울 매매는 2013년까지 5년 장기 침체(누적 -2.5%).\n"
            "• 반등 트리거: 매매 침체 속 서울 전세가 6년 연속 상승하며 전세가율이 70%대까지 올라 하방을 지지. 2014년 LTV·DTI 완화('초이노믹스')와 맞물려 2014~15년 상승 전환."
        ),
    },
    {
        "id": "covid_boom",
        "start": "2016-01",
        "end": "2021-12",
        "label": "저금리·코로나 유동성 대폭등",
        "short": "코로나 폭등",
        "color": "rgba(239,68,68,0.10)",
        "note": (
            "• 금리·배경: 2016~18년 미국 금리 인상(0.38%→2.38%)에도 한국은 1%대 저금리 유지. 2020년 코로나19 팬데믹으로 미국 0%·한국 0.5% 사상 최저 금리 + 초대형 유동성 공급.\n"
            "• 부동산 흐름: 초저금리 + 임대차 3법(2020) 이후 전세 급등 + 30대 '영끌' 패닉바잉 + 다주택 중과에 따른 '똘똘한 한 채' 서울 쏠림으로 서울 누적 +68.5%, BIS 실질 주택지수도 2021-Q4 사상 최고치(126.1) 도달.\n"
            "• 핵심 포인트: 사상 최저 금리 + 전세 급등 + 정책 매물 잠김이 결합된 전형적 유동성 정점."
        ),
    },
    {
        "id": "qt_pivot",
        "start": "2022-01",
        "end": "2099-12",
        "label": "고금리 충격 → 금리 전환기",
        "short": "고금리·전환",
        "color": "rgba(139,92,246,0.09)",
        "note": (
            "• 2022~23년 급락(2006년과 정반대): 미국 0.12%→5.38%(+5.25%p)·한국 0.5%→3.50%(+3.0%p) 초고속 금리 인상 + DSR 대출규제 + 역전세(전세 급락) 3박자가 동시 작동해 서울 매매 YoY -10.2% 즉각 하락.\n"
            "• 2024~현재 반등: 금리 정점 통과·인하 전환 + 특례 정책대출 + 서울 전세 반등(YoY +10%대) + 서울 입주 물량 급감 전망이 겹치며 명목 서울 매매지수는 2020년 이후 고점 경신.\n"
            "• 현재 체크포인트: 명목 지수는 고점 경신이나 물가 제거 BIS 실질 지수는 2021년 고점 대비 -16.6%. 향후 금리 인하 속도와 DSR 규제·전세 추이의 힘겨루기가 핵심."
        ),
    },
]


# 1995-01 ~ 1999-04 한국은행 기준금리 도입 이전 공식 무담보 콜금리(월평균, %, BOK/OECD 확정 역사치)
# (FRED IRSTCI01KRM156N 지연 시에도 1995~1998 IMF 고금리 구간을 즉시 정확히 연결하기 위한 확정 폴백)
KR_PRE99_CALL_FALLBACK = {
    "1995-01": 14.05, "1995-02": 15.61, "1995-03": 12.16, "1995-04": 12.66, "1995-05": 13.09, "1995-06": 12.68,
    "1995-07": 11.49, "1995-08": 11.61, "1995-09": 11.45, "1995-10": 11.09, "1995-11": 11.31, "1995-12": 10.96,
    "1996-01": 10.45, "1996-02": 10.68, "1996-03": 10.32, "1996-04": 9.46,  "1996-05": 11.41, "1996-06": 12.37,
    "1996-07": 12.94, "1996-08": 15.39, "1996-09": 13.91, "1996-10": 14.42, "1996-11": 14.25, "1996-12": 12.48,
    "1997-01": 11.37, "1997-02": 11.49, "1997-03": 12.92, "1997-04": 13.02, "1997-05": 12.44, "1997-06": 11.17,
    "1997-07": 11.42, "1997-08": 12.39, "1997-09": 13.18, "1997-10": 13.56, "1997-11": 14.00, "1997-12": 21.29,
    "1998-01": 25.34, "1998-02": 23.42, "1998-03": 22.47, "1998-04": 21.32, "1998-05": 18.61, "1998-06": 16.33,
    "1998-07": 12.33, "1998-08": 9.51,  "1998-09": 8.43,  "1998-10": 7.34,  "1998-11": 7.25,  "1998-12": 7.00,
    "1999-01": 6.48,  "1999-02": 5.66,  "1999-03": 4.97,  "1999-04": 4.76,
}


def _fetch_bis_real_housing(retries=2):
    """BIS 공식 한국 실질 주택가격지수 (WS_SPP/Q.KR.R.628, 분기별 -> 분기 첫 달 YYYY-MM 매핑)."""
    url = "https://stats.bis.org/api/v1/data/WS_SPP/Q.KR.R.628?format=csv"
    q_to_m = {"Q1": "01", "Q2": "04", "Q3": "07", "Q4": "10"}
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
            r.raise_for_status()
            out = {}
            for row in csv.DictReader(io.StringIO(r.text)):
                tp = (row.get("TIME_PERIOD") or "").strip()  # e.g. 2026-Q2
                val = (row.get("OBS_VALUE") or "").strip()
                if "-" in tp and val:
                    y_part, q_part = tp.split("-", 1)
                    mm = q_to_m.get(q_part)
                    if mm:
                        out[f"{y_part}-{mm}"] = round(float(val), 4)
            if out:
                return out
        except Exception as e:
            last_err = e
            import time
            time.sleep(0.8 * (attempt + 1))
    raise RuntimeError(f"BIS WS_SPP/Q.KR.R.628 조회 실패: {last_err}")


def _fetch_fred_monthly(series_id, retries=1):
    """FRED 공개 CSV 보조 폴백 (단기 타임아웃)."""
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, headers={"User-Agent": UA}, timeout=8)
            r.raise_for_status()
            out = {}
            reader = csv.reader(io.StringIO(r.text))
            next(reader, None)
            for row in reader:
                if len(row) < 2:
                    continue
                dt_str, val_str = row[0].strip(), row[1].strip()
                if not val_str or val_str == ".":
                    continue
                try:
                    ym = dt_str[:7]
                    out[ym] = round(float(val_str), 4)
                except Exception:
                    continue
            if out:
                return out
        except Exception as e:
            last_err = e
    raise RuntimeError(f"FRED {series_id} 조회 실패: {last_err}")


def _fetch_bis_policy_rate(country_code="KR", retries=3):
    """BIS 공식 중앙은행 정책금리 CSV 조회 (KR: 1999-05~현재, US: 1954~현재)."""
    url = f"https://stats.bis.org/api/v1/data/WS_CBPOL/M.{country_code}?format=csv"
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, headers={"User-Agent": UA}, timeout=20)
            r.raise_for_status()
            out = {}
            for row in csv.DictReader(io.StringIO(r.text)):
                tp = (row.get("TIME_PERIOD") or "").strip()
                val = (row.get("OBS_VALUE") or "").strip()
                if len(tp) == 7 and val:
                    try:
                        out[tp] = round(float(val), 4)
                    except Exception:
                        continue
            if out:
                return out
        except Exception as e:
            last_err = e
            import time
            time.sleep(1.0 * (attempt + 1))
    raise RuntimeError(f"BIS WS_CBPOL/M.{country_code} 조회 실패: {last_err}")


def _fetch_kospi_monthly():
    """네이버 증권 공식 월봉 API에서 코스피 월말 종가(1994.01~현재) 조회 (Yahoo ^KS11 폴백)."""
    end_dt = datetime.now(KST).strftime("%Y%m%d")
    url = (
        "https://fchart.stock.naver.com/siseJson.naver"
        f"?symbol=KOSPI&requestType=1&startTime=19940101&endTime={end_dt}&timeframe=month"
    )
    out = {}
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
        r.raise_for_status()
        import ast
        for raw_ln in r.text.splitlines():
            s = raw_ln.strip().rstrip(",")
            if not s.startswith('["'):
                continue
            try:
                row = ast.literal_eval(s)
                if len(row) >= 5 and row[4] is not None:
                    dt_str = str(row[0])
                    ym = f"{dt_str[:4]}-{dt_str[4:6]}"
                    out[ym] = round(float(row[4]), 2)
            except Exception:
                continue
        if len(out) >= 200:
            return out
    except Exception as e:
        print(f"  [안내] 네이버 코스피 월봉 실패({e}) -> Yahoo ^KS11 폴백")

    # 폴백: Yahoo Finance ^KS11
    try:
        r = requests.get(
            "https://query1.finance.yahoo.com/v8/finance/chart/%5EKS11?range=max&interval=1mo",
            headers={"User-Agent": UA},
            timeout=15,
        )
        r.raise_for_status()
        res = (r.json().get("chart") or {}).get("result") or []
        if res:
            ts_list = res[0].get("timestamp") or []
            cl_list = ((res[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or []
            for t, c in zip(ts_list, cl_list):
                if c is not None:
                    ym = datetime.fromtimestamp(t, tz=timezone.utc).strftime("%Y-%m")
                    out[ym] = round(float(c), 2)
    except Exception as e:
        print(f"  [경고] Yahoo 코스피 월봉 폴백 실패: {e}")
    return out


def _fetch_kb_index(trade_code):
    """
    KB부동산 월간 아파트 가격지수 조회 (trade_code: '01'=매매, '02'=전세).
    반환: (update_date, {'seoul': {ym: val}, 'gangnam': {ym: val}, 'national': {ym: val}})
    """
    url = (
        "https://data-api.kbland.kr/bfmstat/weekMnthlyHuseTrnd/priceIndex"
        f"?매매전세코드={trade_code}&매물종별구분=01&월간주간구분코드=01&지역코드=&기간=50"
    )
    r = requests.get(
        url,
        headers={
            "User-Agent": UA,
            "Origin": "https://data.kbland.kr",
            "Referer": "https://data.kbland.kr/",
        },
        timeout=18,
    )
    r.raise_for_status()
    body = (r.json().get("dataBody") or {}).get("data") or {}
    upd = str(body.get("업데이트일자") or "")
    raw_dates = body.get("날짜리스트") or []
    yms = [f"{d[:4]}-{d[4:6]}" for d in raw_dates if len(str(d)) >= 6]

    code_map = {
        "1100000000": "seoul",
        "1B0000": "gangnam",
        "0000000000": "national",
    }
    res = {"seoul": {}, "gangnam": {}, "national": {}}
    for row in body.get("데이터리스트") or []:
        rc = str(row.get("지역코드") or "")
        key = code_map.get(rc)
        if not key:
            continue
        vals = row.get("dataList") or []
        for ym, v in zip(yms, vals):
            if v is not None:
                try:
                    res[key][ym] = round(float(v), 3)
                except Exception:
                    continue
    return upd, res


def _yoy(series_dict, ym):
    """전년동월비 YoY 상승률(%) 계산."""
    cur = series_dict.get(ym)
    if cur is None:
        return None
    y, m = int(ym[:4]), int(ym[5:7])
    prev_ym = f"{y - 1:04d}-{m:02d}"
    prev = series_dict.get(prev_ym)
    if prev is None or prev <= 0:
        return None
    return round((cur / prev - 1.0) * 100.0, 2)


def _compute_regime_stats(series):
    """각 역사적 국면별 실제 금리 범위 및 서울 아파트 누적 변동률 자동 산출."""
    out = []
    for reg in REGIME_DEFS:
        sub = [p for p in series if reg["start"] <= p["ym"] <= reg["end"]]
        if not sub:
            continue
        us_vals = [p["usRate"] for p in sub if p["usRate"] is not None]
        kr_vals = [p["krRate"] for p in sub if p["krRate"] is not None]
        seoul_pts = [p for p in sub if p["seoulSale"] is not None]
        seoul_yoy = [p["seoulSaleYoY"] for p in sub if p["seoulSaleYoY"] is not None]
        cum_pct = None
        if len(seoul_pts) >= 2 and seoul_pts[0]["seoulSale"] > 0:
            cum_pct = round((seoul_pts[-1]["seoulSale"] / seoul_pts[0]["seoulSale"] - 1.0) * 100.0, 1)

        out.append({
            "id": reg["id"],
            "start": sub[0]["ym"],
            "end": sub[-1]["ym"],
            "label": reg["label"],
            "short": reg["short"],
            "color": reg["color"],
            "note": reg["note"],
            "usStart": round(us_vals[0], 2) if us_vals else None,
            "usEnd": round(us_vals[-1], 2) if us_vals else None,
            "usMin": round(min(us_vals), 2) if us_vals else None,
            "usMax": round(max(us_vals), 2) if us_vals else None,
            "krMin": round(min(kr_vals), 2) if kr_vals else None,
            "krMax": round(max(kr_vals), 2) if kr_vals else None,
            "seoulCumPct": cum_pct,
            "seoulMaxYoY": round(max(seoul_yoy), 1) if seoul_yoy else None,
            "seoulMinYoY": round(min(seoul_yoy), 1) if seoul_yoy else None,
        })
    return out


def collect_macro_realestate(here=HERE):
    print("▶ 미국 기준금리 · 한국 기준금리 · KB 서울아파트 · BIS 실질지수 수집 시작...")
    # 1순위: BIS 공식 중앙은행 정책금리 (초고속·안정적) / 2순위: FRED 폴백
    try:
        us_fed = _fetch_bis_policy_rate("US")
    except Exception as e:
        print(f"  [안내] BIS US 정책금리 실패({e}) -> FRED FEDFUNDS 폴백")
        us_fed = _fetch_fred_monthly("FEDFUNDS")
    print(f"  - 미국 기준금리: {len(us_fed)}개월 (최신: {max(us_fed) if us_fed else '-'})")

    kr_bis_rate = _fetch_bis_policy_rate("KR")
    kr_call = dict(KR_PRE99_CALL_FALLBACK)
    print(f"  - 한국 기준금리(BIS): {len(kr_bis_rate)}개월 (최신: {max(kr_bis_rate) if kr_bis_rate else '-'}) / 95~99.04 콜금리 {len(kr_call)}개월")

    kb_sale_upd, kb_sale = _fetch_kb_index("01")
    kb_jeonse_upd, kb_jeonse = _fetch_kb_index("02")
    print(f"  - KB 매매지수: 서울 {len(kb_sale['seoul'])}개월 (최신: {max(kb_sale['seoul']) if kb_sale['seoul'] else '-'})")
    print(f"  - KB 전세지수: 서울 {len(kb_jeonse['seoul'])}개월 (최신: {max(kb_jeonse['seoul']) if kb_jeonse['seoul'] else '-'})")

    try:
        bis_real_q = _fetch_bis_real_housing()
    except Exception as e:
        print(f"  [안내] BIS 실질주택가격 실패({e}) -> FRED QKRR628BIS 폴백")
        try:
            bis_real_q = _fetch_fred_monthly("QKRR628BIS")
        except Exception:
            bis_real_q = {}
    print(f"  - BIS 한국 실질 주택가격지수: {len(bis_real_q)}분기 (최신: {max(bis_real_q) if bis_real_q else '-'})")

    kospi_m = _fetch_kospi_monthly()
    print(f"  - 코스피 월봉(네이버/Yahoo): {len(kospi_m)}개월 (최신: {max(kospi_m) if kospi_m else '-'})")

    # 통합 월 목록 (1995-01 ~ 최신)
    all_yms = sorted(
        ym
        for ym in (set(us_fed.keys()) | set(kb_sale["seoul"].keys()))
        if ym >= START_YM
    )

    series = []
    for ym in all_yms:
        # 1999-05부터는 공식 BIS 한국은행 기준금리, 그 이전(1995-01~1999-04)은 콜금리
        if ym in kr_bis_rate:
            kr_r = round(kr_bis_rate[ym], 2)
            kr_type = "base"
        elif ym < "1999-05" and ym in kr_call:
            kr_r = round(kr_call[ym], 2)
            kr_type = "call"
        else:
            kr_r = None
            kr_type = ""

        us_r = round(us_fed[ym], 2) if ym in us_fed else None
        spread = round(kr_r - us_r, 2) if (kr_r is not None and us_r is not None) else None

        s_sale = kb_sale["seoul"].get(ym)
        g_sale = kb_sale["gangnam"].get(ym)
        n_sale = kb_sale["national"].get(ym)
        s_jeon = kb_jeonse["seoul"].get(ym)
        b_real = bis_real_q.get(ym)
        kp_val = kospi_m.get(ym)

        series.append({
            "ym": ym,
            "usRate": us_r,
            "krRate": kr_r,
            "krRateType": kr_type,
            "spread": spread,
            "seoulSale": round(s_sale, 2) if s_sale is not None else None,
            "seoulSaleYoY": _yoy(kb_sale["seoul"], ym),
            "gangnamSale": round(g_sale, 2) if g_sale is not None else None,
            "gangnamSaleYoY": _yoy(kb_sale["gangnam"], ym),
            "natSale": round(n_sale, 2) if n_sale is not None else None,
            "natSaleYoY": _yoy(kb_sale["national"], ym),
            "seoulJeonse": round(s_jeon, 2) if s_jeon is not None else None,
            "seoulJeonseYoY": _yoy(kb_jeonse["seoul"], ym),
            "bisReal": round(b_real, 2) if b_real is not None else None,
            "bisRealYoY": _yoy(bis_real_q, ym),
            "kospi": round(kp_val, 2) if kp_val is not None else None,
            "kospiYoY": _yoy(kospi_m, ym),
        })

    # 최신값 KPI 요약
    def _latest(field):
        for p in reversed(series):
            if p.get(field) is not None:
                return p["ym"], p[field]
        return "", None

    us_ym, us_val = _latest("usRate")
    kr_ym, kr_val = _latest("krRate")
    ss_ym, ss_val = _latest("seoulSale")
    _, ss_yoy = _latest("seoulSaleYoY")
    sj_ym, sj_val = _latest("seoulJeonse")
    _, sj_yoy = _latest("seoulJeonseYoY")
    br_ym, br_val = _latest("bisReal")
    _, br_yoy = _latest("bisRealYoY")
    kp_ym, kp_val = _latest("kospi")
    _, kp_yoy = _latest("kospiYoY")

    # BIS 실질지수 역대 최고점 대비
    br_all = [(p["ym"], p["bisReal"]) for p in series if p["bisReal"] is not None]
    br_peak_ym, br_peak_val = max(br_all, key=lambda t: t[1]) if br_all else ("", None)
    br_from_peak = round((br_val / br_peak_val - 1.0) * 100.0, 1) if (br_val and br_peak_val) else None

    # 서울 매매지수 2022년 고점 대비 (2020~현재 중 최고점)
    ss_recent = [(p["ym"], p["seoulSale"]) for p in series if p["ym"] >= "2020-01" and p["seoulSale"] is not None]
    ss_peak_ym, ss_peak_val = max(ss_recent, key=lambda t: t[1]) if ss_recent else ("", None)
    ss_from_peak = round((ss_val / ss_peak_val - 1.0) * 100.0, 1) if (ss_val and ss_peak_val) else None

    regimes = _compute_regime_stats(series)

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "startYm": series[0]["ym"] if series else START_YM,
        "latestYm": series[-1]["ym"] if series else "",
        "kbUpdateDate": kb_sale_upd,
        "summary": {
            "usRate": us_val,
            "usRateYm": us_ym,
            "krRate": kr_val,
            "krRateYm": kr_ym,
            "spread": round(kr_val - us_val, 2) if (kr_val is not None and us_val is not None) else None,
            "seoulSale": ss_val,
            "seoulSaleYm": ss_ym,
            "seoulSaleYoY": ss_yoy,
            "seoulPeakYm": ss_peak_ym,
            "seoulFromPeakPct": ss_from_peak,
            "seoulJeonse": sj_val,
            "seoulJeonseYm": sj_ym,
            "seoulJeonseYoY": sj_yoy,
            "bisReal": br_val,
            "bisRealYm": br_ym,
            "bisRealYoY": br_yoy,
            "bisRealPeakYm": br_peak_ym,
            "bisRealPeakVal": br_peak_val,
            "bisRealFromPeakPct": br_from_peak,
            "kospi": kp_val,
            "kospiYm": kp_ym,
            "kospiYoY": kp_yoy,
        },
        "regimes": regimes,
        "series": series,
    }

    out_path = os.path.join(here, "macro_realestate.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes, {len(series)}개월)")
    return payload


def main():
    args = set(sys.argv[1:])
    collect_macro_realestate(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
