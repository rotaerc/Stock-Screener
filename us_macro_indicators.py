# -*- coding: utf-8 -*-
"""
미국 핵심 거시경제 지표 (예상치 vs 실제치 · 발표 일정 · 최대 50년 장기 시계열) 자동 수집기
=======================================================================================
- TradingView 공개 경제캘린더 API (economic-calendar.tradingview.com/events)
  * 최근 18개월 실제 발표치(actual) · 시장 예상치(forecast) · 이전치(previous) · 서프라이즈
  * 향후 45일 발표 예정 일정(KST) 및 컨센서스 예상치
- TradingView 공개 Economics WebSocket (data.tradingview.com)
  * 1년 / 3년 / 10년 / 최대(최대 50년) 월간·분기 장기 시계열 일괄 수집
- 선별된 미국 10대 핵심 지표:
  [물가] CPI(YoY), 근원 CPI(YoY), 근원 PCE(YoY), PPI(YoY)
  [고용] 시간당 임금상승률(YoY), 실업률
  [경기·성장] ISM 제조업 PMI, 소매판매(MoM), 실질 GDP(QoQ)
  [통화정책] 연준 기준금리(FOMC)

사용법:
  python us_macro_indicators.py              # 수집 -> us_macro_indicators.json 저장 -> index.html 갱신
  python us_macro_indicators.py --no-build   # us_macro_indicators.json 저장만 수행
"""

import json
import os
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

import requests
from bs4 import BeautifulSoup

HERE = os.path.dirname(os.path.abspath(__file__))
MACRO_JSON_PATH = os.path.join(HERE, "us_macro_indicators.json")
KST = timezone(timedelta(hours=9))
EPOCH_UTC = datetime(1970, 1, 1, tzinfo=timezone.utc)

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
TV_HDR = {
    "User-Agent": UA,
    "Origin": "https://www.tradingview.com",
    "Referer": "https://www.tradingview.com/",
}

# 선별된 미국 10대 핵심 거시지표 정의
# polarity:
#   "lower_friendly"  -> 물가·실업률 등: 예상 하회 시 증시/금리인하 우호(비둘기), 상회 시 부담(매파)
#   "higher_friendly" -> 고용·PMI·소비·GDP: 예상 상회 시 경기 견조, 하회 시 경기 둔화
#   "neutral"         -> 기준금리 등
INDICATORS = [
    {
        "id": "cpi_yoy",
        "nameKo": "미국 CPI (소비자물가)",
        "shortKo": "CPI (YoY)",
        "category": "물가",
        "ticker": "ECONOMICS:USIRYY",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 2.0,
        "refLabel": "연준 목표 2.0%",
        "polarity": "lower_friendly",
        "color": "#dc2626",
        "desc": "미국 소비자물가지수 전년동월비. 연준 금리 결정과 증시 변동성에 가장 큰 영향을 미치는 대표 인플레이션 지표.",
    },
    {
        "id": "cpi_mom",
        "nameKo": "미국 CPI (전월비 MoM)",
        "shortKo": "CPI (MoM)",
        "category": "물가",
        "ticker": "ECONOMICS:USIRMM",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 0.2,
        "refLabel": "연율 2% 기준 0.2%",
        "polarity": "lower_friendly",
        "color": "#ef4444",
        "desc": "미국 소비자물가지수 전월대비 증감률. 기저효과를 배제하고 최근 한 달의 단기 인플레이션 모멘텀을 가장 빠르게 포착 (월 0.17~0.2% ≈ 연율 2%).",
    },
    {
        "id": "core_cpi_yoy",
        "nameKo": "미국 근원 CPI",
        "shortKo": "근원 CPI (YoY)",
        "category": "물가",
        "ticker": "ECONOMICS:USCIR",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 2.0,
        "refLabel": "목표 2.0%",
        "polarity": "lower_friendly",
        "color": "#ea580c",
        "desc": "변동성이 큰 식료품·에너지를 제외한 소비자물가. 기조적 인플레이션(주거비·서비스물가) 추세를 판단하는 핵심 지표.",
    },
    {
        "id": "core_cpi_mom",
        "nameKo": "미국 근원 CPI (전월비 MoM)",
        "shortKo": "근원 CPI (MoM)",
        "category": "물가",
        "ticker": "ECONOMICS:USCIRMM",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 0.2,
        "refLabel": "연율 2% 기준 0.2%",
        "polarity": "lower_friendly",
        "color": "#f97316",
        "desc": "식료품·에너지를 제외한 근원 소비자물가 전월대비 증감률. 연준이 기조 물가의 가속·둔화 전환점을 확인할 때 가장 민감하게 보는 월간 지표.",
    },
    {
        "id": "core_pce_yoy",
        "nameKo": "미국 근원 PCE 물가",
        "shortKo": "근원 PCE (YoY)",
        "category": "물가",
        "ticker": "ECONOMICS:USCPCEPIAC",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 2.0,
        "refLabel": "연준 공식목표 2.0%",
        "polarity": "lower_friendly",
        "color": "#d97706",
        "desc": "미국 연준(Fed)이 통화정책 공식 물가 목표(2.0%) 기준으로 삼는 개인소비지출 근원 물가지수.",
    },
    {
        "id": "ppi_yoy",
        "nameKo": "미국 PPI (생산자물가)",
        "shortKo": "PPI (YoY)",
        "category": "물가",
        "ticker": "ECONOMICS:USPPIYY",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 2.0,
        "refLabel": "기준 2.0%",
        "polarity": "lower_friendly",
        "color": "#b45309",
        "desc": "기업 도매 출하단계 물가지수. CPI와 PCE에 1~2개월 선행해 기업 원가 압력과 물가 방향을 예고.",
    },
    {
        "id": "infl_exp_1y",
        "nameKo": "미국 1년 기대 인플레이션 (미시간대)",
        "shortKo": "기대인플레 (1년)",
        "category": "물가",
        "ticker": "ECONOMICS:USMIE1Y",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 2.0,
        "refLabel": "연준 목표 2.0%",
        "polarity": "lower_friendly",
        "color": "#be123c",
        "desc": "미시간대 소비자심리조사 1년 기대 인플레이션(속보·확정). 소비자의 단기 물가 상승 기대가 임금·가격 전가로 이어지는지 가늠하는 핵심 지표.",
    },
    {
        "id": "infl_exp_5y",
        "nameKo": "미국 5년 기대 인플레이션 (미시간대)",
        "shortKo": "기대인플레 (5년)",
        "category": "물가",
        "ticker": "ECONOMICS:USMIE5Y",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 3.0,
        "refLabel": "안착 경계선 3.0%",
        "polarity": "lower_friendly",
        "color": "#9f1239",
        "desc": "미시간대 5~10년 장기 기대 인플레이션. 연준(FOMC)이 장기 인플레이션 기대 안착(anchored) 여부를 판단할 때 가장 중시하는 지표(3.0% 상회 시 매파 경계).",
    },
    {
        "id": "wage_yoy",
        "nameKo": "미국 시간당 임금상승률 (YoY)",
        "shortKo": "임금상승률 (YoY)",
        "category": "고용",
        "ticker": "ECONOMICS:USAHEYY",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 3.0,
        "refLabel": "연준 안정선 3.0%",
        "polarity": "lower_friendly",
        "color": "#2563eb",
        "desc": "미국 민간 비농업 근로자의 시간당 평균임금 전년동월비. 연준이 서비스 인플레이션·임금-물가 악순환 여부를 판단하는 핵심 고용·물가 지표.",
    },
    {
        "id": "unemployment",
        "nameKo": "미국 실업률",
        "shortKo": "실업률",
        "category": "고용",
        "ticker": "ECONOMICS:USUR",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 4.0,
        "refLabel": "완전고용 4.0%",
        "polarity": "lower_friendly",
        "color": "#0284c7",
        "desc": "미국 경제활동인구 대비 실업자 비율. 저점 대비 0.5%p 이상 급등 시 경기침체 신호(샴의 법칙)로 해석.",
    },
    {
        "id": "ism_mfg",
        "nameKo": "ISM 제조업 PMI",
        "shortKo": "ISM 제조업 PMI",
        "category": "경기",
        "ticker": "ECONOMICS:USBCOI",
        "unit": "pt",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 50.0,
        "refLabel": "확장/위축 50.0",
        "polarity": "higher_friendly",
        "color": "#0f766e",
        "desc": "미국 제조업 구매관리자지수(50↑ 확장, 50↓ 위축). 글로벌 제조업 사이클과 한국 수출·반도체 업황의 최선행 지표.",
    },
    {
        "id": "retail_mom",
        "nameKo": "미국 소매판매 (MoM)",
        "shortKo": "소매판매 (MoM)",
        "category": "경기",
        "ticker": "ECONOMICS:USRSMM",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 0.0,
        "refLabel": "0.0%",
        "polarity": "higher_friendly",
        "color": "#059669",
        "desc": "미국 GDP의 약 70%를 차지하는 민간 소비 체력을 매월 가장 빠르게 보여주는 전월비 소매판매 증감률.",
    },
    {
        "id": "gdp_qoq",
        "nameKo": "미국 실질 GDP (QoQ 연율)",
        "shortKo": "실질 GDP (QoQ)",
        "category": "경기",
        "ticker": "ECONOMICS:USGDPQQ",
        "unit": "%",
        "decimals": 1,
        "wsScale": 1.0,
        "refLine": 0.0,
        "refLabel": "역성장 0.0%",
        "polarity": "higher_friendly",
        "color": "#7c3aed",
        "desc": "미국 분기별 실질 경제성장률(전기비 연율). 속보치(Adv) → 잠정치(2nd) → 확정치(Final) 순으로 발표.",
    },
    {
        "id": "fed_rate",
        "nameKo": "미국 연준 기준금리 (FOMC)",
        "shortKo": "연준 기준금리",
        "category": "금리",
        "ticker": "ECONOMICS:USINTR",
        "unit": "%",
        "decimals": 2,
        "wsScale": 1.0,
        "refLine": None,
        "refLabel": "",
        "polarity": "neutral",
        "color": "#1e293b",
        "desc": "연방공개시장위원회(FOMC)가 결정하는 미국 기준금리 상단. 글로벌 증시 밸류에이션·채권금리·환율의 핵심 기준.",
    },
    {
        "id": "yield_spread_10y2y",
        "nameKo": "미국 장단기 금리 스프레드 (10Y-2Y)",
        "shortKo": "장단기 금리차 (10Y-2Y)",
        "category": "금리",
        "ticker": "FRED:T10Y2Y",
        "unit": "%p",
        "decimals": 2,
        "wsScale": 1.0,
        "refLine": 0.0,
        "refLabel": "역전 경계 0.00%p",
        "polarity": "higher_friendly",
        "color": "#4f46e5",
        "desc": "미국 국채 10년물과 2년물 금리 차이(FRED T10Y2Y). 0%p 아래(역전)는 고금리·경기둔화 경계 신호이며, 장기 역전 후 0%p 상향 돌파(정상화·스티프닝) 국면에서 경기 침체 여부를 주시.",
    },
]


def _ts_to_ym(ts):
    """Windows에서도 1970년 이전 음수 UNIX 타임스탬프를 안전하게 YYYY-MM으로 변환."""
    dt = EPOCH_UTC + timedelta(seconds=float(ts))
    return dt.strftime("%Y-%m")


def _utc_iso_to_kst_str(iso_str):
    if not iso_str:
        return ""
    try:
        dt = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
        return dt.astimezone(KST).strftime("%Y-%m-%d %H:%M")
    except Exception:
        return iso_str[:16]


def _utc_iso_to_date_kst(iso_str):
    if not iso_str:
        return ""
    try:
        dt = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
        return dt.astimezone(KST).strftime("%Y-%m-%d")
    except Exception:
        return iso_str[:10]


def _num(v):
    if v is None:
        return None
    try:
        f = float(v)
        return f if f == f else None
    except Exception:
        return None


def _fetch_calendar_window(dt_from, dt_to, retries=2):
    """TradingView 경제캘린더 API에서 지정 구간의 미국 이벤트 수집 (재시도 포함)."""
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(
                "https://economic-calendar.tradingview.com/events",
                params={
                    "from": dt_from.strftime("%Y-%m-%dT00:00:00.000Z"),
                    "to": dt_to.strftime("%Y-%m-%dT23:59:59.000Z"),
                    "countries": "US",
                },
                headers=TV_HDR,
                timeout=20,
            )
            r.raise_for_status()
            return r.json().get("result") or []
        except Exception as e:
            last_err = e
    raise RuntimeError(f"{dt_from:%Y-%m-%d}~{dt_to:%Y-%m-%d}: {last_err}")


def _fetch_all_calendar_events():
    """최근 18개월 과거 발표 + 향후 60일 예정 일정을 60일 단위로 누락 없이 조회."""
    now_utc = datetime.now(timezone.utc)
    windows = []
    cur = now_utc - timedelta(days=540)
    end_future = now_utc + timedelta(days=60)
    while cur <= end_future:
        nxt = min(cur + timedelta(days=59), end_future)
        windows.append((cur, nxt))
        cur = nxt + timedelta(days=1)

    all_events = []
    with ThreadPoolExecutor(max_workers=6) as pool:
        futs = [pool.submit(_fetch_calendar_window, w0, w1) for w0, w1 in windows]
        for fut in as_completed(futs):
            try:
                all_events.extend(fut.result() or [])
            except Exception as e:
                print(f"  [경고] 캘린더 구간 조회 일부 실패: {e}")

    by_id = {}
    for e in all_events:
        eid = str(e.get("id") or f"{e.get('ticker')}_{e.get('date')}_{e.get('title')}")
        by_id[eid] = e
    return sorted(by_id.values(), key=lambda x: str(x.get("date") or ""))


def _fetch_fred_t10y2y_monthly():
    """FRED T10Y2Y 일별 CSV에서 50년 월말 시계열(1976~현재)과 최신 거래일 스프레드 수집."""
    try:
        r = requests.get(
            "https://fred.stlouisfed.org/graph/fredgraph.csv?id=T10Y2Y",
            headers={"User-Agent": UA},
            timeout=15,
        )
        if r.status_code != 200:
            return [], None, []
        by_ym = {}
        latest_dt = ""
        latest_val = None
        for ln in r.text.splitlines()[1:]:
            ln = ln.strip()
            if not ln or ln.endswith(".") or "," not in ln:
                continue
            dt_s, v_s = ln.split(",", 1)
            v = _num(v_s)
            if v is None:
                continue
            v = round(v, 2)
            ym = dt_s[:7]
            by_ym[ym] = (dt_s, v)
            latest_dt, latest_val = dt_s, v
        yms = sorted(by_ym.keys())
        series = [{"ym": ym, "v": by_ym[ym][1]} for ym in yms]
        # 최근 12개월 월말 스냅샷 이력 생성
        recent_12 = []
        for idx in range(len(yms) - 1, max(-1, len(yms) - 13), -1):
            ym = yms[idx]
            dt_s, val = by_ym[ym]
            prev_val = by_ym[yms[idx - 1]][1] if idx > 0 else None
            stype = "COOL" if val >= 0 else "HOT"
            slbl = "정상(+)" if val >= 0 else "역전(-)"
            recent_12.append({
                "dateUtc": f"{dt_s}T21:00:00.000Z",
                "dateKst": dt_s,
                "date": dt_s,
                "ym": ym,
                "period": ym,
                "title": "US 10Y-2Y Treasury Spread (FRED T10Y2Y)",
                "actual": val,
                "forecast": None,
                "previous": prev_val,
                "surprise": None,
                "surpriseType": stype,
                "surpriseLabel": slbl,
            })
        latest_rel = recent_12[0] if recent_12 else None
        return series, latest_rel, recent_12
    except Exception as e:
        print(f"  [경고] FRED T10Y2Y 수집 실패: {e}")
        return [], None, []


def _fetch_tv_history_series(spec):
    """TradingView WebSocket에서 단일 ECONOMICS 지표의 최대 600개월(50년) 시계열 수집."""
    sys.path.insert(0, HERE)
    import us_market as um

    sym = spec["ticker"]
    scale = float(spec.get("wsScale", 1.0))
    dec = int(spec.get("decimals", 1))
    bars = um._fetch_tv_extended_bars(sym, resolution="1M", count=600)
    by_ym = {}
    for b in bars or []:
        if len(b) < 5 or b[4] is None:
            continue
        try:
            ym = _ts_to_ym(b[0])
            val = round(float(b[4]) * scale, dec)
            by_ym[ym] = val
        except Exception:
            continue
    return [{"ym": ym, "v": by_ym[ym]} for ym in sorted(by_ym.keys())]


def _eval_surprise(actual, forecast, polarity):
    if actual is None or forecast is None:
        return None, "NONE", ""
    diff = round(actual - forecast, 3)
    if abs(diff) < 1e-6:
        return 0.0, "INLINE", "예상 부합"
    if diff > 0:
        if polarity == "lower_friendly":
            return diff, "HOT", "예상 상회 (부담)"
        elif polarity == "higher_friendly":
            return diff, "BEAT", "예상 상회 (호조)"
        return diff, "UP", "예상 상회"
    else:
        if polarity == "lower_friendly":
            return diff, "COOL", "예상 하회 (우호)"
        elif polarity == "higher_friendly":
            return diff, "MISS", "예상 하회 (둔화)"
        return diff, "DN", "예상 하회"


def _normalize_event_val(spec, val):
    v = _num(val)
    if v is None:
        return None
    # NFP 캘린더 값은 천명(K) 단위 그대로(-6, 144 등), 혹시 명 단위로 큰 값이 오면 보정
    if spec["id"] == "nfp" and abs(v) > 5000:
        v = v / 1000.0
    return round(v, int(spec.get("decimals", 1)))


def _fetch_cleveland_fed_nowcast():
    """클리블랜드 연은 Inflation Nowcasting 공식 페이지에서 MoM(CPI·근원CPI) 및 YoY(CPI·근원CPI·근원PCE) 실시간 예상치 수집."""
    out = {}  # {ind_id: [{"ym": "2026-12", "v": 3.44, "updated": "12/16"}, ...]}
    try:
        r = requests.get(
            "https://www.clevelandfed.org/indicators-and-data/inflation-nowcasting",
            headers={"User-Agent": UA},
            timeout=15,
        )
        if r.status_code != 200:
            return out
        soup = BeautifulSoup(r.text, "html.parser")
        tables = soup.find_all("table")
        # Month 테이블 2개 판별: MoM(절대값 < 1.5 수준) / YoY(절대값 >= 1.0 수준)
        mom_tbl = None
        yoy_tbl = None
        month_tbls = []
        for tb in tables:
            trs = tb.find_all("tr")
            if len(trs) < 2:
                continue
            hdr = [c.get_text(" ", strip=True).lower() for c in trs[0].find_all(["th", "td"])]
            if len(hdr) >= 5 and hdr[0] == "month" and "core cpi" in hdr and "core pce" in hdr:
                month_tbls.append(tb)
                first_row = [c.get_text(" ", strip=True) for c in trs[1].find_all(["th", "td"])]
                v_test = _num(first_row[1]) if len(first_row) > 1 else None
                if v_test is not None and abs(v_test) < 1.2 and mom_tbl is None:
                    mom_tbl = tb
                elif v_test is not None and abs(v_test) >= 1.2 and yoy_tbl is None:
                    yoy_tbl = tb
        if mom_tbl is None and len(month_tbls) >= 1:
            mom_tbl = month_tbls[0]
        if yoy_tbl is None and len(month_tbls) >= 2:
            yoy_tbl = month_tbls[1]

        def _parse_tbl(tb, col_map):
            if tb is None:
                return
            for tr in tb.find_all("tr")[1:]:
                cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
                if len(cells) < 5:
                    continue
                m_lbl = cells[0]
                try:
                    dt_m = datetime.strptime(m_lbl, "%B %Y")
                    ym = dt_m.strftime("%Y-%m")
                except Exception:
                    continue
                upd = cells[5] if len(cells) > 5 else ""
                for ci, iid in col_map.items():
                    v = _num(cells[ci])
                    if v is not None:
                        out.setdefault(iid, []).append({
                            "ym": ym,
                            "v": round(v, 2),
                            "updated": upd,
                            "source": "클리블랜드 연은 나우캐스트",
                            "sourceShort": "연은 예상",
                        })

        _parse_tbl(mom_tbl, {1: "cpi_mom", 2: "core_cpi_mom"})
        _parse_tbl(yoy_tbl, {1: "cpi_yoy", 2: "core_cpi_yoy", 4: "core_pce_yoy"})
        for iid in out:
            out[iid].sort(key=lambda x: x["ym"])
    except Exception as e:
        print(f"  [경고] 클리블랜드 연은 나우캐스트 수집 실패: {e}")
    return out


# 공식 FOMC 금리결정 회의 일정 (날짜, SEP 점도표 포함 여부) — 2027년 10월은 전략회의(금리결정 없음)
FOMC_SCHEDULE = [
    ("2027-01-27", False),
    ("2027-03-17", True),
    ("2027-04-28", False),
    ("2027-06-09", True),
    ("2027-07-28", False),
    ("2027-09-15", True),
    ("2027-11-17", True),
    ("2028-01-26", False),
]
_ZQ_MONTH_CODE = {1: "F", 2: "G", 3: "H", 4: "J", 5: "K", 6: "M", 7: "N", 8: "Q", 9: "U", 10: "V", 11: "X", 12: "Z"}


def _days_in_month(y, m):
    if m == 12:
        return 31
    return (datetime(y, m + 1, 1) - datetime(y, m, 1)).days


def _fetch_fred_effr(fallback_rate):
    try:
        r = requests.get("https://fred.stlouisfed.org/graph/fredgraph.csv?id=DFF", headers={"User-Agent": UA}, timeout=10)
        if r.status_code == 200:
            lines = [ln.strip() for ln in r.text.splitlines() if ln.strip() and not ln.endswith(".")]
            if len(lines) >= 2:
                dt_s, val_s = lines[-1].split(",", 1)
                v = _num(val_s)
                if v is not None:
                    return round(v, 3), dt_s
    except Exception:
        pass
    return round(fallback_rate, 3), ""


def _fetch_zq_history(y, m):
    """Yahoo Finance에서 CBOT 30일 연방기금금리 선물(ZQ) 3개월 일봉 종가 수집."""
    sym = f"ZQ{_ZQ_MONTH_CODE[m]}{str(y)[-2:]}.CBT"
    try:
        r = requests.get(
            f"https://query1.finance.yahoo.com/v8/finance/chart/{sym}?range=3mo&interval=1d",
            headers={"User-Agent": UA},
            timeout=10,
        )
        if r.status_code != 200:
            return sym, {}
        res = (r.json().get("chart", {}).get("result") or [None])[0]
        if not res:
            return sym, {}
        ts_list = res.get("timestamp") or []
        closes = ((res.get("indicators", {}).get("quote") or [{}])[0]).get("close") or []
        by_dt = {}
        for ts, c in zip(ts_list, closes):
            if c is None:
                continue
            dt_s = datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d")
            by_dt[dt_s] = round(100.0 - float(c), 4)  # 내재 금리(%)
        return sym, by_dt
    except Exception:
        return sym, {}


def _compute_fomc_snapshot(rate_by_ym, meetings_meta, effr, target_high):
    """CME FedWatch 방식: 월별 ZQ 내재금리 -> FOMC 회의별 사후 내재금리 및 마르코프 25bp 확률분포 산출."""
    meeting_ym_set = {(y, m) for y, m, _, _, _ in meetings_meta}
    # 현재 기준금리 구간 인덱스(0 = 현재 구간 [target_high-0.25, target_high])
    dist = {0: 1.0}  # {step_offset_from_current: prob}
    prev_rate = effr
    out_meetings = []

    for y, m, d, dt_str, has_sep in meetings_meta:
        ny, nm = (y + 1, 1) if m == 12 else (y, m + 1)
        next_has_fomc = (ny, nm) in meeting_ym_set
        r_cur_m = rate_by_ym.get((y, m))
        r_nxt_m = rate_by_ym.get((ny, nm))
        n_days = _days_in_month(y, m)
        rem_days = n_days - d

        # CME FedWatch 공식: 익월에 FOMC가 없으면 익월 선물 내재금리가 회의 직후 순수 금리
        if (not next_has_fomc) and (r_nxt_m is not None):
            r_end = r_nxt_m
        elif r_cur_m is not None and rem_days >= 6:
            r_end = (r_cur_m * n_days - d * prev_rate) / rem_days
            # 극단적 노이즈 방지 (익월 선물이 있으면 합리적 범위 내 보정)
            if r_nxt_m is not None:
                r_end = max(min(r_end, max(prev_rate, r_nxt_m) + 0.35), min(prev_rate, r_nxt_m) - 0.35)
        elif r_nxt_m is not None:
            r_end = r_nxt_m
        elif r_cur_m is not None:
            r_end = r_cur_m
        else:
            r_end = prev_rate

        delta_step = (r_end - prev_rate) / 0.25
        # 단일 회의 인상/동결/인하 확률 (최대 ±2스텝 = ±50bp 분해)
        if delta_step >= 0:
            if delta_step <= 1.0:
                p_up2, p_up1, p_hold, p_dn1, p_dn2 = 0.0, delta_step, 1.0 - delta_step, 0.0, 0.0
            else:
                s2 = min(1.0, delta_step - 1.0)
                p_up2, p_up1, p_hold, p_dn1, p_dn2 = s2, 1.0 - s2, 0.0, 0.0, 0.0
        else:
            abs_d = -delta_step
            if abs_d <= 1.0:
                p_up2, p_up1, p_hold, p_dn1, p_dn2 = 0.0, 0.0, 1.0 - abs_d, abs_d, 0.0
            else:
                s2 = min(1.0, abs_d - 1.0)
                p_up2, p_up1, p_hold, p_dn1, p_dn2 = 0.0, 0.0, 0.0, 1.0 - s2, s2

        # 마르코프 전이로 누적 목표금리 구간 분포 갱신
        trans = [(2, p_up2), (1, p_up1), (0, p_hold), (-1, p_dn1), (-2, p_dn2)]
        nxt_dist = {}
        for st, pr in dist.items():
            if pr <= 1e-6:
                continue
            for mv, mp in trans:
                if mp <= 1e-6:
                    continue
                nxt_dist[st + mv] = nxt_dist.get(st + mv, 0.0) + pr * mp
        dist = nxt_dist

        cum_hike = sum(v for k, v in dist.items() if k > 0) * 100.0
        cum_hold = dist.get(0, 0.0) * 100.0
        cum_cut = sum(v for k, v in dist.items() if k < 0) * 100.0

        out_meetings.append({
            "date": dt_str,
            "label": f"{y}.{m:02d}.{d:02d}",
            "hasSep": has_sep,
            "impliedRate": round(r_end, 3),
            "stepBp": round((r_end - prev_rate) * 100.0, 1),
            "stepHikePct": round((p_up1 + p_up2) * 100.0, 1),
            "stepHike50Pct": round(p_up2 * 100.0, 1),
            "stepHoldPct": round(p_hold * 100.0, 1),
            "stepCutPct": round((p_dn1 + p_dn2) * 100.0, 1),
            "cumHikePct": round(cum_hike, 1),
            "cumHoldPct": round(cum_hold, 1),
            "cumCutPct": round(cum_cut, 1),
            "dist": {k: round(v * 100.0, 1) for k, v in dist.items() if v >= 0.0005},
        })
        prev_rate = r_end

    return out_meetings


def _collect_fed_watch(current_upper_rate=4.25):
    """CBOT 30일 연방기금금리 선물(ZQ) 기반 CME FedWatch 방식 미국 금리 인상/동결/인하 확률 수집."""
    now_kst = datetime.now(KST)
    today_date = now_kst.date()
    target_high = round(float(current_upper_rate or 4.25), 2)
    target_low = round(target_high - 0.25, 2)
    effr, effr_date = _fetch_fred_effr(target_high - 0.125)

    upcoming_meta = []
    ym_needed = set()
    for dt_s, has_sep in FOMC_SCHEDULE:
        dt_obj = datetime.strptime(dt_s, "%Y-%m-%d").date()
        if dt_obj >= today_date:
            upcoming_meta.append((dt_obj.year, dt_obj.month, dt_obj.day, dt_s, has_sep))
            ym_needed.add((dt_obj.year, dt_obj.month))
            ny, nm = (dt_obj.year + 1, 1) if dt_obj.month == 12 else (dt_obj.year, dt_obj.month + 1)
            ym_needed.add((ny, nm))
    upcoming_meta = upcoming_meta[:7]  # 향후 7회 FOMC (약 1년)
    if not upcoming_meta:
        return None

    # 필요한 모든 월물 ZQ 선물 3개월 일봉 병렬 수집
    zq_hist = {}  # {(y, m): {dt: implied_rate}}
    with ThreadPoolExecutor(max_workers=8) as pool:
        futs = {pool.submit(_fetch_zq_history, y, m): (y, m) for y, m in sorted(ym_needed)}
        for fut in as_completed(futs):
            ym = futs[fut]
            try:
                _, by_dt = fut.result()
                if by_dt:
                    zq_hist[ym] = by_dt
            except Exception:
                pass

    if not zq_hist:
        return None

    # 최신 거래일 및 공통 일자 시계열 구축
    all_dates = sorted({dt for dmap in zq_hist.values() for dt in dmap.keys()})
    if not all_dates:
        return None
    as_of_date = all_dates[-1]

    def _rates_on_date(dt_target):
        out = {}
        for ym, dmap in zq_hist.items():
            # 해당 날짜 이하 가장 최근 종가 사용 (휴일/결측 보정)
            val = dmap.get(dt_target)
            if val is None:
                prev_dts = [d for d in dmap.keys() if d <= dt_target]
                if prev_dts:
                    val = dmap[max(prev_dts)]
            if val is not None:
                out[ym] = val
        return out

    latest_rates = _rates_on_date(as_of_date)
    latest_meetings = _compute_fomc_snapshot(latest_rates, upcoming_meta, effr, target_high)
    if not latest_meetings:
        return None

    # D-day 추가 및 활성 금리 구간(band) 결정
    active_steps = set([0, 1])
    for mt in latest_meetings:
        d_obj = datetime.strptime(mt["date"], "%Y-%m-%d").date()
        mt["dDay"] = (d_obj - today_date).days
        for k, pr in mt["dist"].items():
            if pr >= 1.0:
                active_steps.add(k)
    min_st = max(-3, min(active_steps))
    max_st = min(5, max(active_steps))
    band_steps = list(range(min_st, max_st + 1))

    def _band_label(step_k):
        lo = target_low + step_k * 0.25
        hi = target_high + step_k * 0.25
        return f"{lo:.2f}~{hi:.2f}%"

    rate_bands = [{"step": k, "label": _band_label(k), "isCurrent": (k == 0)} for k in band_steps]
    for mt in latest_meetings:
        mt["bandProbs"] = {str(k): mt["dist"].get(k, 0.0) for k in band_steps}
        del mt["dist"]

    # 최근 3개월 일별 추이 (다음 FOMC 인상 확률 & 연중 최고 내재금리)
    hist_series = []
    for dt in all_dates[-65:]:
        r_map = _rates_on_date(dt)
        if not r_map:
            continue
        snap = _compute_fomc_snapshot(r_map, upcoming_meta, effr, target_high)
        if not snap:
            continue
        nxt = snap[0]
        pk = max(x["impliedRate"] for x in snap)
        hist_series.append({
            "date": dt,
            "hikePct": nxt["stepHikePct"],
            "holdPct": nxt["stepHoldPct"],
            "cutPct": nxt["stepCutPct"],
            "nextRate": nxt["impliedRate"],
            "peakRate": round(pk, 3),
        })

    # 1일 전 / 1주 전 / 1개월 전 대비 인상 확률 변화
    def _hist_back(days_back):
        if len(hist_series) <= 1:
            return None
        target_d = (datetime.strptime(as_of_date, "%Y-%m-%d").date() - timedelta(days=days_back)).strftime("%Y-%m-%d")
        cands = [x for x in hist_series[:-1] if x["date"] <= target_d]
        return cands[-1] if cands else hist_series[0]

    h1d = hist_series[-2] if len(hist_series) >= 2 else None
    h1w = _hist_back(7)
    h1m = _hist_back(30)

    nxt_m = dict(latest_meetings[0])
    nxt_m["prev1dHikePct"] = h1d["hikePct"] if h1d else None
    nxt_m["prev1wHikePct"] = h1w["hikePct"] if h1w else None
    nxt_m["prev1mHikePct"] = h1m["hikePct"] if h1m else None

    peak_mt = max(latest_meetings, key=lambda x: x["impliedRate"])
    ye_mt = latest_meetings[-1]
    priced_hikes_peak = round((peak_mt["impliedRate"] - effr) / 0.25, 2)
    priced_hikes_ye = round((ye_mt["impliedRate"] - effr) / 0.25, 2)

    print(
        f"  [OK] CME FedWatch(ZQ 선물) | 현재 {target_low:.2f}~{target_high:.2f}% (EFFR {effr:.2f}%) | "
        f"다음 FOMC({nxt_m['date']} D-{nxt_m['dDay']}): 인상 {nxt_m['stepHikePct']:.1f}% · 동결 {nxt_m['stepHoldPct']:.1f}% · 인하 {nxt_m['stepCutPct']:.1f}% | "
        f"최고 내재금리 {peak_mt['impliedRate']:.2f}% ({peak_mt['date']}, {priced_hikes_peak:+.2f}회)"
    )

    return {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "asOfDate": as_of_date,
        "effr": effr,
        "effrDate": effr_date,
        "targetLow": target_low,
        "targetHigh": target_high,
        "targetBand": f"{target_low:.2f}~{target_high:.2f}%",
        "nextMeeting": nxt_m,
        "peakImpliedRate": peak_mt["impliedRate"],
        "peakMeetingDate": peak_mt["date"],
        "yearEndImpliedRate": ye_mt["impliedRate"],
        "yearEndMeetingDate": ye_mt["date"],
        "pricedHikesPeak": priced_hikes_peak,
        "pricedHikesYearEnd": priced_hikes_ye,
        "rateBands": rate_bands,
        "meetings": latest_meetings,
        "history": hist_series,
    }


def _fetch_atlanta_fed_gdpnow():
    """애틀랜타 연은 GDPNow 공식 페이지에서 다음 분기 실질 GDP(QoQ 연율) 실시간 추정치 수집."""
    try:
        r = requests.get(
            "https://www.atlantafed.org/cqer/research/gdpnow",
            headers={"User-Agent": UA},
            timeout=15,
        )
        if r.status_code != 200:
            return None
        txt = re.sub(r"\s+", " ", r.text)
        m = re.search(
            r"On\s+([A-Za-z]+\s+\d+)(?:,\s*\d{4})?,\s*the\s+GDPNow\s+model\s+estimate\s+for\s+real\s+GDP\s+growth[^.]{0,120}?(first|second|third|fourth)\s+quarter\s+of\s+(\d{4})\s+is\s+([+-]?\d+\.\d+)\s*percent",
            txt,
            re.I,
        )
        if not m:
            return None
        upd_str = m.group(1)
        q_word = m.group(2).lower()
        yr = int(m.group(3))
        val = round(float(m.group(4)), 1)
        q_map = {"first": ("03", "Q1"), "second": ("06", "Q2"), "third": ("09", "Q3"), "fourth": ("12", "Q4")}
        q_mo, q_tag = q_map[q_word]
        return {
            "ym": f"{yr}-{q_mo}",
            "period": f"{q_tag} {yr}",
            "v": val,
            "updated": upd_str,
            "source": "애틀랜타 연은 GDPNow",
            "sourceShort": "GDPNow",
        }
    except Exception as e:
        print(f"  [경고] 애틀랜타 연은 GDPNow 수집 실패: {e}")
        return None


def collect_us_macro_indicators(here=HERE):
    print("▶ 미국 10대 핵심 거시지표 (예상 vs 실제 · 50년 시계열) 수집 시작...")
    now_utc = datetime.now(timezone.utc)
    now_kst = datetime.now(KST)
    now_iso = now_utc.strftime("%Y-%m-%dT%H:%M:%S")

    # 1. 경제 캘린더 이벤트 수집 (과거 24개월 + 향후 60일) + 연준 공식 나우캐스트(CPI/PCE/GDP)
    events = _fetch_all_calendar_events()
    print(f"  - TradingView 미국 경제캘린더 이벤트 {len(events):,}건 로드")
    cleveland_nc = _fetch_cleveland_fed_nowcast()
    atlanta_gdp = _fetch_atlanta_fed_gdpnow()
    if cleveland_nc:
        print(f"  - 클리블랜드 연은 Inflation Nowcast 로드: {', '.join(cleveland_nc.keys())}")
    if atlanta_gdp:
        print(f"  - 애틀랜타 연은 GDPNow 로드: {atlanta_gdp['period']} = {atlanta_gdp['v']}% ({atlanta_gdp['updated']})")

    # 티커별 이벤트 매핑
    events_by_ticker = {}
    for e in events:
        tk = str(e.get("ticker") or "")
        if not tk:
            continue
        events_by_ticker.setdefault(tk, []).append(e)

    # 2. 지표별 장기 시계열 병렬 수집 (최대 50년, TradingView WS 초고속 0.5초)
    hist_by_id = {}
    t10y2y_latest = None
    t10y2y_recent = []
    with ThreadPoolExecutor(max_workers=6) as pool:
        futs = {pool.submit(_fetch_tv_history_series, spec): spec["id"] for spec in INDICATORS}
        for fut in as_completed(futs):
            iid = futs[fut]
            try:
                hist_by_id[iid] = fut.result() or []
            except Exception as e:
                print(f"  [경고] {iid} 장기 시계열 수집 실패: {e}")
                hist_by_id[iid] = []
    # 장단기 금리차(10Y-2Y)는 FRED 일별 CSV가 빠르면 보강, 아니면 TradingView WS 600개월 시계열에서 최신/최근12개월 자동 구성
    sp_ser = hist_by_id.get("yield_spread_10y2y") or []
    if not sp_ser:
        sp_ser, t10y2y_latest, t10y2y_recent = _fetch_fred_t10y2y_monthly()
        if sp_ser:
            hist_by_id["yield_spread_10y2y"] = sp_ser
    if sp_ser and t10y2y_latest is None:
        for idx in range(len(sp_ser) - 1, max(-1, len(sp_ser) - 13), -1):
            pt = sp_ser[idx]
            ym = pt["ym"]
            val = round(float(pt["v"]), 2)
            prev_val = round(float(sp_ser[idx - 1]["v"]), 2) if idx > 0 else None
            stype = "COOL" if val >= 0 else "HOT"
            slbl = "정상(+)" if val >= 0 else "역전(-)"
            t10y2y_recent.append({
                "dateUtc": f"{ym}-28T21:00:00.000Z",
                "dateKst": ym,
                "date": ym,
                "ym": ym,
                "period": ym,
                "title": "US 10Y-2Y Treasury Spread (FRED T10Y2Y)",
                "actual": val,
                "forecast": None,
                "previous": prev_val,
                "surprise": None,
                "surpriseType": stype,
                "surpriseLabel": slbl,
            })
        t10y2y_latest = t10y2y_recent[0] if t10y2y_recent else None

    indicators_out = []
    recent_feed = []
    upcoming_feed = []

    for spec in INDICATORS:
        iid = spec["id"]
        tk = spec["ticker"]
        ev_list = events_by_ticker.get(tk, [])

        # GDP는 Adv/2nd/Final이 같은 ticker를 쓰므로 중요 이벤트 전체 유지, 기타는 title 충돌 방지
        released = []
        upcoming = []
        for e in ev_list:
            dt_iso = str(e.get("date") or "")
            act = _normalize_event_val(spec, e.get("actual"))
            fc = _normalize_event_val(spec, e.get("forecast"))
            prev = _normalize_event_val(spec, e.get("previous"))
            ref_dt = str(e.get("referenceDate") or "")[:7]
            period_lbl = str(e.get("referencePeriod") or e.get("period") or "")
            kst_str = _utc_iso_to_kst_str(dt_iso)
            kst_date = _utc_iso_to_date_kst(dt_iso)
            sub_title = str(e.get("title") or "")

            rec = {
                "dateUtc": dt_iso,
                "dateKst": kst_str,
                "date": kst_date,
                "ym": ref_dt or kst_date[:7],
                "period": period_lbl,
                "title": sub_title,
                "actual": act,
                "forecast": fc,
                "previous": prev,
            }
            if act is not None:
                diff, stype, slbl = _eval_surprise(act, fc, spec["polarity"])
                rec["surprise"] = diff
                rec["surpriseType"] = stype
                rec["surpriseLabel"] = slbl
                released.append(rec)
            elif dt_iso >= now_iso:
                # D-day 계산 (KST 날짜 기준)
                try:
                    d_target = datetime.strptime(kst_date, "%Y-%m-%d").date()
                    dday = (d_target - now_kst.date()).days
                except Exception:
                    dday = None
                rec["dDay"] = dday
                upcoming.append(rec)

        released.sort(key=lambda x: x["dateUtc"], reverse=True)
        upcoming.sort(key=lambda x: x["dateUtc"])

        latest_rel = released[0] if released else None
        next_rel = upcoming[0] if upcoming else None
        if iid == "yield_spread_10y2y" and t10y2y_latest is not None:
            latest_rel = t10y2y_latest
            released = list(t10y2y_recent)

        # 장기 시계열에 최신 발표치 보강 (WS가 1개월 늦을 경우 최신 캘린더 발표치 반영)
        series = list(hist_by_id.get(iid) or [])
        if latest_rel and latest_rel["actual"] is not None and latest_rel["ym"]:
            sym_map = {p["ym"]: p["v"] for p in series}
            # 같은 ym이 없으면 최신값 추가, 있으면 최신값 유지/갱신
            if latest_rel["ym"] not in sym_map:
                sym_map[latest_rel["ym"]] = latest_rel["actual"]
            series = [{"ym": k, "v": sym_map[k]} for k in sorted(sym_map.keys())]

        # 최근 24회 발표의 예상치를 시계열 포인트에 매핑 (1년/3년 차트에서 예상치 점 오버레이용)
        fc_by_ym = {}
        for rel in released[:24]:
            if rel["ym"] and rel["forecast"] is not None:
                fc_by_ym.setdefault(rel["ym"], rel["forecast"])
        for pt in series:
            if pt["ym"] in fc_by_ym:
                pt["fc"] = fc_by_ym[pt["ym"]]

        # 최근 12회 발표 이력
        recent_12 = released[:12]

        # 캘린더 피드용 추가 (일간 시장 지표인 장단기 금리차는 공식 발표 피드에서 제외)
        if latest_rel and iid != "yield_spread_10y2y":
            recent_feed.append({
                "indicatorId": iid,
                "shortKo": spec["shortKo"],
                "category": spec["category"],
                "unit": spec["unit"],
                "decimals": spec["decimals"],
                **latest_rel,
            })
        if next_rel:
            upcoming_feed.append({
                "indicatorId": iid,
                "shortKo": spec["shortKo"],
                "category": spec["category"],
                "unit": spec["unit"],
                "decimals": spec["decimals"],
                **next_rel,
            })

        # 다음달(또는 다음 분기) 차트 표시용 예상치 리스트 구성 (시장 컨센서스 최우선 + 연준 공식 나우캐스트 보강)
        last_series_ym = series[-1]["ym"] if series else ""
        next_forecasts = []
        fc_by_ym = {}
        # 1) TradingView 캘린더의 공식 시장 컨센서스
        for uev in upcoming:
            u_ym = uev.get("ym") or ""
            u_fc = uev.get("forecast")
            if u_ym and u_fc is not None and (not last_series_ym or u_ym > last_series_ym):
                if u_ym not in fc_by_ym:
                    fc_by_ym[u_ym] = {
                        "ym": u_ym,
                        "v": u_fc,
                        "source": "시장 컨센서스",
                        "sourceShort": "컨센서스",
                        "updated": "",
                        "releaseDate": uev.get("dateKst") or uev.get("date") or "",
                        "period": uev.get("period") or u_ym,
                        "isConsensus": True,
                    }
        # 2) 클리블랜드 연은 나우캐스트 (CPI / 근원CPI / 근원PCE)
        for nc in (cleveland_nc.get(iid) or []):
            nc_ym = nc["ym"]
            if last_series_ym and nc_ym <= last_series_ym:
                continue
            if nc_ym not in fc_by_ym:
                rel_match = next((u for u in upcoming if u.get("ym") == nc_ym), None)
                fc_by_ym[nc_ym] = {
                    "ym": nc_ym,
                    "v": nc["v"],
                    "source": nc["source"],
                    "sourceShort": nc["sourceShort"],
                    "updated": nc.get("updated") or "",
                    "releaseDate": (rel_match.get("dateKst") if rel_match else "") or "",
                    "period": (rel_match.get("period") if rel_match else "") or nc_ym,
                    "isConsensus": False,
                }
        # 3) 애틀랜타 연은 GDPNow (실질 GDP)
        if iid == "gdp_qoq" and atlanta_gdp and (not last_series_ym or atlanta_gdp["ym"] > last_series_ym):
            g_ym = atlanta_gdp["ym"]
            if g_ym not in fc_by_ym:
                fc_by_ym[g_ym] = {
                    "ym": g_ym,
                    "v": atlanta_gdp["v"],
                    "source": atlanta_gdp["source"],
                    "sourceShort": atlanta_gdp["sourceShort"],
                    "updated": atlanta_gdp.get("updated") or "",
                    "releaseDate": "",
                    "period": atlanta_gdp.get("period") or g_ym,
                    "isConsensus": False,
                }
        next_forecasts = [fc_by_ym[k] for k in sorted(fc_by_ym.keys())][:2]

        indicators_out.append({
            "id": iid,
            "nameKo": spec["nameKo"],
            "shortKo": spec["shortKo"],
            "category": spec["category"],
            "ticker": tk,
            "unit": spec["unit"],
            "decimals": spec["decimals"],
            "refLine": spec["refLine"],
            "refLabel": spec["refLabel"],
            "polarity": spec["polarity"],
            "color": spec["color"],
            "desc": spec["desc"],
            "latest": latest_rel,
            "nextRelease": next_rel,
            "nextForecasts": next_forecasts,
            "recentReleases": recent_12,
            "historyCount": len(series),
            "historyStart": series[0]["ym"] if series else "",
            "historyEnd": series[-1]["ym"] if series else "",
            "series": series,
        })
        lt_txt = (
            f"실제={latest_rel['actual']}{spec['unit']} / 예상={latest_rel['forecast']}{spec['unit']} ({latest_rel['date']})"
            if latest_rel else "발표이력 없음"
        )
        nx_txt = f"다음={next_rel['dateKst']} (D-{next_rel['dDay']})" if next_rel else "예정 없음"
        print(f"  [OK] {spec['shortKo']:16s} | {len(series):3d}개월({series[0]['ym'] if series else '-'}~{series[-1]['ym'] if series else '-'}) | {lt_txt} | {nx_txt}")

    recent_feed.sort(key=lambda x: x["dateUtc"], reverse=True)
    upcoming_feed.sort(key=lambda x: x["dateUtc"])

    # 실제 발표 수치 변경 감지용 시그니처 (updatedAt 변경만으로 NEW가 뜨지 않도록 방지)
    sig_parts = []
    cur_map = {}
    for ind in sorted(indicators_out, key=lambda x: x["id"]):
        lt = ind.get("latest") or {}
        part = f"{ind['id']}:{lt.get('date') or ''}:{lt.get('actual')}:{lt.get('forecast')}"
        sig_parts.append(part)
        cur_map[ind["id"]] = (part, ind.get("shortKo") or ind["id"])
    data_sig = "|".join(sig_parts)

    out_path = os.path.join(here, "us_macro_indicators.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as pf:
                prev_data = json.load(pf) or {}
        except Exception:
            prev_data = {}

    prev_sig = str(prev_data.get("dataSig") or "")
    prev_map = {}
    for p_ind in (prev_data.get("indicators") or []):
        if isinstance(p_ind, dict) and p_ind.get("id"):
            plt = p_ind.get("latest") or {}
            prev_map[p_ind["id"]] = f"{p_ind['id']}:{plt.get('date') or ''}:{plt.get('actual')}:{plt.get('forecast')}"

    if prev_sig and prev_sig == data_sig:
        last_changed_at = prev_data.get("lastChangedAt") or now_kst.strftime("%Y-%m-%d %H:%M")
        changed_labels = prev_data.get("changedLabels") or []
    elif prev_map:
        changed_labels = [lbl for iid, (part, lbl) in cur_map.items() if prev_map.get(iid) != part]
        if not changed_labels and recent_feed:
            changed_labels = [recent_feed[0].get("shortKo") or "거시지표"]
        last_changed_at = now_kst.strftime("%Y-%m-%d %H:%M")
    else:
        latest_rf = recent_feed[0] if recent_feed else {}
        last_changed_at = latest_rf.get("dateKst") or now_kst.strftime("%Y-%m-%d %H:%M")
        top_dt = str(latest_rf.get("date") or "")
        changed_labels = list(dict.fromkeys(
            r.get("shortKo") for r in recent_feed if r.get("date") == top_dt and r.get("shortKo")
        ))[:4]

    # 미국 연준 기준금리 최신 상단 추출 후 CME FedWatch(ZQ 선물) 금리 인상/동결/인하 확률 수집
    fed_ind = next((x for x in indicators_out if x["id"] == "fed_rate"), None)
    cur_fed_upper = None
    if fed_ind and (fed_ind.get("latest") or {}).get("actual") is not None:
        cur_fed_upper = fed_ind["latest"]["actual"]
    elif fed_ind and fed_ind.get("series"):
        cur_fed_upper = fed_ind["series"][-1]["v"]
    fed_watch = _collect_fed_watch(cur_fed_upper or 4.25)

    payload = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "lastChangedAt": last_changed_at,
        "changedLabels": changed_labels,
        "indicators": indicators_out,
        "recentFeed": recent_feed,
        "upcomingFeed": upcoming_feed,
        "fedWatch": fed_watch,
    }

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes · 변경시각: {last_changed_at})")
    return payload


def main():
    args = set(sys.argv[1:])
    collect_us_macro_indicators(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
