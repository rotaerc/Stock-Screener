# -*- coding: utf-8 -*-
"""
미국 · 일본 52주 신고가 및 역사적 신고가(ATH) 일별 자동 수집기
===========================================================================
- TradingView 공개 스크리너 API (america / japan) 활용
  * 미국 (NYSE · NASDAQ · AMEX): 시총 $3억↑ & 거래대금 $100만↑ 보통주·ADR 대상
    - 52주 신고가 (당일 고가 >= 52주 최고가)
    - 역사적 신고가 (당일 고가 >= 사상 최고가 High.All)
  * 일본 (도쿄증권거래소 TSE): 시총 ¥100억↑ & 거래대금 ¥5,000만↑ 보통주 대상
    - 52주 신고가 (당일 고가 >= 52주 최고가)
    - 역사적 신고가 (당일 고가 >= 사상 최고가 High.All)
- 일본 종목명 한글 자동 번역 + 영구 캐시 + 주요 대형주 한글명 사전
- 최근 14거래일 일별 아카이브 저장 및 연속 신고가 일수(streak) 자동 산출

사용법:
  python global_newhighs.py               # 미·일 전체 수집 + index.html 갱신
  python global_newhighs.py --no-build    # global_newhighs.json 저장만 수행
  python global_newhighs.py --jp-only --no-build  # 일본장 마감 직후(15:37) 일본만 갱신
  python global_newhighs.py --us-only --no-build  # 미국장 마감 직후 미국만 갱신
"""

import json
import os
import re
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
NH_JSON_PATH = os.path.join(HERE, "global_newhighs.json")

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

TV_HEADERS = {
    "User-Agent": UA,
    "Content-Type": "application/json",
    "Origin": "https://www.tradingview.com",
    "Referer": "https://www.tradingview.com/",
}

KST = timezone(timedelta(hours=9))

# FactSet / TradingView 20개 섹터 → 한국어
TV_SECTOR_KO = {
    "Electronic Technology": "반도체·전자",
    "Technology Services": "SW·IT서비스",
    "Health Technology": "바이오·제약",
    "Health Services": "의료서비스",
    "Finance": "금융",
    "Process Industries": "화학·소재",
    "Producer Manufacturing": "기계·제조",
    "Transportation": "운송·해운",
    "Retail Trade": "유통·소매",
    "Distribution Services": "도매·상사",
    "Consumer Services": "소비서비스",
    "Consumer Non-Durables": "필수소비재",
    "Consumer Durables": "내구소비재",
    "Energy Minerals": "에너지",
    "Non-Energy Minerals": "광업·금속",
    "Industrial Services": "산업·건설",
    "Commercial Services": "상업서비스",
    "Communications": "통신",
    "Utilities": "유틸리티",
    "Miscellaneous": "기타",
}

# 주요 산업(Industry) → 한국어 요약
TV_INDUSTRY_KO = {
    "Semiconductors": "반도체",
    "Biotechnology": "바이오테크",
    "Pharmaceuticals: Major": "대형 제약",
    "Pharmaceuticals: Other": "제약",
    "Medical Specialties": "의료기기",
    "Aerospace & Defense": "항공·방산",
    "Packaged Software": "패키지 SW",
    "Internet Software/Services": "인터넷·클라우드",
    "Information Technology Services": "IT 서비스",
    "Electronic Components": "전자부품",
    "Electronic Equipment/Instruments": "전자장비·계측",
    "Electronic Production Equipment": "반도체·전자장비",
    "Telecommunications Equipment": "통신장비",
    "Computer Processing Hardware": "컴퓨터 하드웨어",
    "Major Banks": "대형 은행",
    "Regional Banks": "지방 은행",
    "Investment Managers": "자산운용",
    "Investment Banks/Brokers": "투자은행·증권",
    "Financial Conglomerates": "금융지주",
    "Multi-Line Insurance": "종합보험",
    "Property/Casualty Insurance": "손해보험",
    "Life/Health Insurance": "생명보험",
    "Real Estate Investment Trusts": "리츠(REITs)",
    "Real Estate Development": "부동산 개발",
    "Industrial Machinery": "산업기계",
    "Electrical Products": "전력기기·전기",
    "Auto Parts: OEM": "자동차부품",
    "Motor Vehicles": "완성차",
    "Marine Shipping": "해운",
    "Airlines": "항공",
    "Trucking": "육상운송",
    "Railroads": "철도",
    "Chemicals: Specialty": "특수화학",
    "Chemicals: Major Diversified": "종합화학",
    "Industrial Specialties": "산업소재",
    "Precious Metals": "귀금속·금광",
    "Steel": "철강",
    "Other Metals/Minerals": "비철금속·광물",
    "Oil & Gas Production": "석유·가스 생산",
    "Integrated Oil": "종합에너지",
    "Oilfield Services/Equipment": "유전서비스·장비",
    "Electric Utilities": "전력 유틸리티",
    "Engineering & Construction": "엔지니어링·건설",
    "Wholesale Distributors": "종합상사·도매",
    "Department Stores": "백화점",
    "Specialty Stores": "전문소매",
    "Food Retail": "식품소매",
    "Internet Retail": "이커머스",
    "Restaurants": "외식·프랜차이즈",
    "Hotels/Resorts/Cruise lines": "호텔·레저",
    "Movies/Entertainment": "엔터테인먼트",
    "Broadcasting": "방송·미디어",
    "Hospital/Nursing Management": "병원·요양관리",
    "Wireless Telecommunications": "무선통신",
    "Major Telecommunications": "종합통신",
    "Building Products": "건자재",
    "Metal Fabrication": "금속가공",
    "Containers/Packaging": "포장·용기",
    "Food: Major Diversified": "종합식품",
    "Beverages: Non-Alcoholic": "음료",
    "Apparel/Footwear": "의류·신발",
    "Recreational Products": "레저·게임",
    "Miscellaneous Commercial Services": "비즈니스 서비스",
    "Personnel Services": "인재·HR 서비스",
}

# 일본 대표 상장사 한글명 사전 (자연스러운 국내 표기 우선)
JP_NAME_KO_OVERRIDES = {
    "7203": "도요타자동차",
    "8035": "도쿄일렉트론",
    "6857": "어드반테스트",
    "6146": "디스코",
    "6920": "레이저텍",
    "9984": "소프트뱅크그룹",
    "6758": "소니그룹",
    "7974": "닌텐도",
    "8306": "미쓰비시UFJ금융",
    "8316": "미쓰이스미토모금융",
    "8411": "미즈호금융",
    "8766": "도쿄해상홀딩스",
    "8725": "MS&AD보험",
    "8630": "SOMPO홀딩스",
    "8591": "오릭스",
    "8604": "노무라홀딩스",
    "6501": "히타치제작소",
    "6503": "미쓰비시전기",
    "6504": "후지전기",
    "7011": "미쓰비시중공업",
    "7012": "가와사키중공업",
    "7013": "IHI",
    "8058": "미쓰비시상사",
    "8031": "미쓰이물산",
    "8001": "이토추상사",
    "8002": "마루베니",
    "8053": "스미토모상사",
    "9983": "패스트리테일링(유니클로)",
    "6861": "키엔스",
    "4063": "신에츠화학",
    "6098": "리크루트홀딩스",
    "9432": "NTT",
    "9433": "KDDI",
    "9434": "소프트뱅크",
    "4519": "주가이제약",
    "4568": "다이이찌산쿄",
    "4502": "다케다약품",
    "4503": "아스텔라스제약",
    "4578": "오츠카홀딩스",
    "6702": "후지쓰",
    "6701": "NEC",
    "6723": "르네사스",
    "6981": "무라타제작소",
    "6971": "교세라",
    "6762": "TDK",
    "6594": "니덱",
    "6367": "다이킨공업",
    "6273": "SMC",
    "6954": "화낙",
    "6506": "야스카와전기",
    "7741": "HOYA",
    "7735": "스크린홀딩스",
    "7751": "캐논",
    "5803": "후지쿠라",
    "5802": "스미토모전기공업",
    "5801": "후루카와전기공업",
    "9101": "일본우선(NYK)",
    "9104": "상선미쓰이(MOL)",
    "9107": "가와사키기선",
    "9110": "NS유나이티드해운",
    "7267": "혼다",
    "7269": "스즈키",
    "7270": "스바루",
    "7201": "닛산자동차",
    "6902": "덴소",
    "5108": "브리지스톤",
    "5401": "일본제철",
    "5411": "JFE홀딩스",
    "5713": "스미토모금속광산",
    "5020": "ENEOS홀딩스",
    "1605": "INPEX",
    "8801": "미쓰이부동산",
    "8802": "미쓰비시지소",
    "8830": "스미토모부동산",
    "3382": "세븐&아이홀딩스",
    "8267": "이온(AEON)",
    "2914": "JT(일본담배)",
    "2802": "아지노모토",
    "4661": "오리엔탈랜드(디즈니)",
    "9020": "JR동일본",
    "9022": "JR도카이",
    "9201": "일본항공(JAL)",
    "9202": "ANA홀딩스",
    "4972": "소켄화학",
    "6145": "닛토쿠(일특엔지니어링)",
    "6744": "노미방재",
    "8237": "마쓰야",
    "8070": "도쿄산업",
    "6062": "참케어코퍼레이션",
}

TV_COLS = [
    "name", "description", "exchange", "type", "subtype", "is_primary",
    "close", "high", "low", "open", "change", "volume", "Value.Traded",
    "market_cap_basic", "sector", "industry",
    "price_52_week_high", "price_52_week_low", "High.All", "High.All.Date",
    "Perf.W", "Perf.1M", "Perf.3M", "Perf.YTD", "Perf.Y",
    "relative_volume_10d_calc", "currency",
]

US_BAD_NAME_RE = re.compile(
    r"\b(?:WARRANTS?|RIGHTS?|UNITS?|PREFERRED|DEPOSITARY|NOTES|BONDS?|TRUST|FUND|ACQUISITION\s+CORP|ETF)\b",
    re.IGNORECASE,
)

MAX_HISTORY_DAYS = 14
MAX_LIST_ITEMS = 60


def _load_existing():
    if not os.path.exists(NH_JSON_PATH):
        return {}
    try:
        with open(NH_JSON_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _load_us_ko_lookup():
    """us_market.py에서 빅테크 한글명 & 종목 1줄 설명 사전을 재사용."""
    names = {}
    descs = {}
    try:
        import us_market as um
        for sym, ko_name, _grp in getattr(um, "BIG_TECH_CORE", []):
            names[sym] = ko_name
        for sym, desc in getattr(um, "US_STOCK_DESC_KO", {}).items():
            descs[sym] = desc
    except Exception:
        pass
    return names, descs


def _num(x):
    if x is None:
        return None
    try:
        v = float(x)
        return v if v == v else None  # NaN guard
    except Exception:
        return None


def _is_clean_us(sym, name, subtype):
    if not sym or len(sym) > 5:
        return False
    if not re.fullmatch(r"[A-Z]{1,5}", sym):
        return False
    sub = str(subtype or "").lower()
    if sub in ("preferred", "warrant", "unit", "right", "convertible", "etf", "fund"):
        return False
    if US_BAD_NAME_RE.search(str(name or "")):
        return False
    return True


def _is_clean_jp(sym, name, subtype):
    if not sym or not re.fullmatch(r"[0-9A-Z]{4}", sym):
        return False
    sub = str(subtype or "").lower()
    if sub in ("preferred", "warrant", "unit", "right", "etf", "fund"):
        return False
    up = str(name or "").upper()
    if any(w in up for w in ("ETF", "ETN", "REIT INDEX", "NEXT FUNDS", "MAXIS")):
        return False
    return True


def _fetch_trade_date(yahoo_sym, default_tz_offset):
    """Yahoo Finance 지수 메타에서 정확한 최근 거래일(YYYY-MM-DD) 조회."""
    try:
        r = requests.get(
            f"https://query1.finance.yahoo.com/v8/finance/chart/{yahoo_sym}?range=5d&interval=1d",
            headers={"User-Agent": UA},
            timeout=10,
        )
        if r.status_code == 200:
            res = (r.json().get("chart") or {}).get("result") or []
            if res:
                ts_list = res[0].get("timestamp") or []
                if ts_list:
                    gmt_off = (res[0].get("meta") or {}).get("gmtoffset", default_tz_offset * 3600)
                    dt = datetime.fromtimestamp(ts_list[-1], tz=timezone(timedelta(seconds=gmt_off)))
                    return dt.strftime("%Y-%m-%d")
    except Exception:
        pass
    now_tz = datetime.now(timezone(timedelta(hours=default_tz_offset)))
    return now_tz.strftime("%Y-%m-%d")


def _translate_ja_batch(items_dict, name_cache):
    """일본어 종목명(ja) → 한국어 배치 번역 (캐시 활용으로 중복 호출 제거)."""
    to_translate = []
    for sym, ja_name in items_dict.items():
        if sym in JP_NAME_KO_OVERRIDES:
            name_cache[sym] = JP_NAME_KO_OVERRIDES[sym]
            continue
        if sym in name_cache and name_cache[sym]:
            continue
        if ja_name:
            to_translate.append((sym, ja_name))

    if not to_translate:
        return

    # 20개씩 묶어서 Google 번역 공개 엔드포인트로 초고속 번역
    chunk_size = 20
    for i in range(0, len(to_translate), chunk_size):
        chunk = to_translate[i : i + chunk_size]
        lines_in = [ja for _, ja in chunk]
        q = "\n".join(lines_in)
        translated = None
        try:
            r = requests.get(
                "https://clients5.google.com/translate_a/t",
                params={"client": "dict-chrome-ex", "sl": "ja", "tl": "ko", "q": q},
                headers={"User-Agent": UA},
                timeout=10,
            )
            if r.status_code == 200:
                j = r.json()
                if isinstance(j, list) and j:
                    raw_out = j[0] if isinstance(j[0], str) else (j[0][0] if isinstance(j[0], list) and j[0] else "")
                    parts = [p.strip() for p in str(raw_out).split("\n")]
                    if len(parts) == len(chunk):
                        translated = parts
        except Exception:
            translated = None

        if translated:
            for (sym, ja), ko in zip(chunk, translated):
                # 한자만 그대로 남은 경우를 대비해 깨끗이 정리
                ko_clean = ko.strip()
                if ko_clean and ko_clean != ja:
                    name_cache[sym] = ko_clean
                else:
                    # 원문이 한자 위주여서 번역이 그대로 나오면 영문명 폴백을 쓰도록 빈값 보류
                    name_cache[sym] = ko_clean or ja
        else:
            for sym, ja in chunk:
                name_cache.setdefault(sym, ja)
        time.sleep(0.15)


def _scan_tv(market, filters, lang="en", limit=120):
    url = f"https://scanner.tradingview.com/{market}/scan"
    payload = {
        "filter": filters,
        "options": {"lang": lang},
        "markets": [market],
        "columns": TV_COLS,
        "sort": {"sortBy": "Value.Traded", "sortOrder": "desc"},
        "range": [0, limit],
    }
    r = requests.post(url, headers=TV_HEADERS, json=payload, timeout=18)
    r.raise_for_status()
    return r.json()


def _parse_rows(raw_json, market, us_names, us_descs, jp_ja_map=None, name_cache=None):
    rows = raw_json.get("data") or []
    items = []
    seen_sym = set()
    for row in rows:
        tv_sym = row.get("s") or ""
        d = dict(zip(TV_COLS, row.get("d") or []))
        sym = str(d.get("name") or "").strip().upper()
        if not sym or sym in seen_sym:
            continue
        desc_en = str(d.get("description") or sym).strip()
        subtype = d.get("subtype")

        if market == "us":
            if not _is_clean_us(sym, desc_en, subtype):
                continue
        else:
            if not _is_clean_jp(sym, desc_en, subtype):
                continue

        close = _num(d.get("close"))
        high = _num(d.get("high"))
        vol = _num(d.get("volume"))
        val_traded = _num(d.get("Value.Traded"))
        mcap = _num(d.get("market_cap_basic"))
        h52 = _num(d.get("price_52_week_high"))
        ath = _num(d.get("High.All"))
        if close is None or high is None or close <= 0 or high <= 0 or not vol or vol <= 0:
            continue

        chg1d = _num(d.get("change"))
        perf_w = _num(d.get("Perf.W"))
        perf_1m = _num(d.get("Perf.1M"))
        perf_ytd = _num(d.get("Perf.YTD"))
        perf_y = _num(d.get("Perf.Y"))
        rvol = _num(d.get("relative_volume_10d_calc"))
        sec_en = str(d.get("sector") or "Miscellaneous").strip()
        ind_en = str(d.get("industry") or "").strip()
        sec_ko = TV_SECTOR_KO.get(sec_en, sec_en or "기타")
        ind_ko = TV_INDUSTRY_KO.get(ind_en, ind_en)

        is_ath = bool(ath and ath > 0 and high >= ath * 0.9995)
        close_to_high = round((close - high) / high * 100.0, 2) if high > 0 else None
        from_ath_pct = round((close - ath) / ath * 100.0, 2) if (ath and ath > 0) else None
        ath_date_ts = _num(d.get("High.All.Date"))
        ath_date_str = ""
        if ath_date_ts and ath_date_ts > 0:
            try:
                ath_date_str = datetime.fromtimestamp(ath_date_ts, tz=KST).strftime("%Y-%m")
            except Exception:
                ath_date_str = ""

        is_recent_ipo = (perf_y is None)
        is_strong_close = (close_to_high is not None and close_to_high >= -1.0 and (chg1d or 0) > 0)

        if market == "us":
            name_ko = us_names.get(sym, "")
            desc_ko = us_descs.get(sym, "")
            val_unit = round(val_traded / 1e6, 2) if val_traded else 0.0   # $M
            mcap_unit = round(mcap / 1e9, 2) if mcap else 0.0              # $B
            name_ja = ""
        else:
            name_ja = (jp_ja_map or {}).get(sym, "")
            name_ko = JP_NAME_KO_OVERRIDES.get(sym) or (name_cache or {}).get(sym) or name_ja or desc_en
            desc_ko = ""
            val_unit = round(val_traded / 1e8, 2) if val_traded else 0.0   # 억 엔
            mcap_unit = round(mcap / 1e8, 1) if mcap else 0.0              # 억 엔

        seen_sym.add(sym)
        items.append({
            "symbol": sym,
            "tvSymbol": tv_sym,
            "exchange": str(d.get("exchange") or ""),
            "name": desc_en,
            "nameKo": name_ko,
            "nameJa": name_ja,
            "descKo": desc_ko,
            "close": round(close, 2) if market == "us" else round(close, 1),
            "high": round(high, 2) if market == "us" else round(high, 1),
            "chg1d": round(chg1d, 2) if chg1d is not None else 0.0,
            "perfW": round(perf_w, 2) if perf_w is not None else None,
            "perf1m": round(perf_1m, 2) if perf_1m is not None else None,
            "perfYtd": round(perf_ytd, 2) if perf_ytd is not None else None,
            "rvol": round(rvol, 2) if rvol is not None else None,
            "valTraded": val_unit,     # US: $M, JP: 억 엔
            "mcap": mcap_unit,         # US: $B, JP: 억 엔
            "sector": sec_en,
            "sectorKo": sec_ko,
            "industry": ind_en,
            "industryKo": ind_ko,
            "high52": round(h52, 2) if h52 else None,
            "ath": round(ath, 2) if ath else None,
            "isAth": is_ath,
            "athDate": ath_date_str,
            "fromAthPct": from_ath_pct,
            "closeToHighPct": close_to_high,
            "strongClose": is_strong_close,
            "recentIpo": is_recent_ipo,
            "streak": 1,
        })

    return items


def _sector_breakdown(items):
    cnt = Counter(it["sectorKo"] for it in items if it.get("sectorKo"))
    return [{"sectorKo": k, "count": v} for k, v in cnt.most_common(12)]


def _apply_streaks(current_items, history_mkt, current_date, list_key):
    """이전 거래일 아카이브와 비교해 연속 신고가 일수(streak) 계산."""
    prev_dates = sorted([dt for dt in history_mkt.keys() if dt < current_date], reverse=True)
    if not prev_dates:
        return
    prev_sets = []
    for dt in prev_dates[:10]:
        snap = history_mkt.get(dt) or {}
        syms = {x.get("symbol") for x in (snap.get(list_key) or []) if x.get("symbol")}
        prev_sets.append(syms)

    for it in current_items:
        sym = it["symbol"]
        streak = 1
        for sset in prev_sets:
            if sym in sset:
                streak += 1
            else:
                break
        it["streak"] = streak


def _trim_ko_summary(raw_html, max_chars=175):
    """네이버 기업개요 HTML(<br> 포함)에서 핵심 1~2문장만 깔끔하게 추출."""
    if not raw_html:
        return ""
    txt = re.sub(r"<br\s*/?>", " ", str(raw_html), flags=re.IGNORECASE)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    if len(txt) <= max_chars:
        return txt
    # 문장 경계(. 또는 다.) 기준으로 자연스럽게 자르기
    cut = txt[:max_chars]
    m = re.search(r"^(.*?(?:다\.|니다\.|요\.|\.)\s*)", cut)
    if m and len(m.group(1).strip()) >= 45:
        # 2문장까지 가능하면 포함
        rest = cut[len(m.group(1)):]
        m2 = re.search(r"^(.*?(?:다\.|니다\.|요\.|\.)\s*)", rest)
        if m2 and len((m.group(1) + m2.group(1)).strip()) <= max_chars:
            return (m.group(1) + m2.group(1)).strip()
        return m.group(1).strip()
    return cut.rstrip(" ,;") + "…"


def _fetch_single_naver_overview(sym, exchange, market):
    """네이버 해외주식 overview API에서 공식 한글 기업명 + 기업소개 조회."""
    ex = str(exchange or "").upper()
    if market == "jp":
        candidates = [f"{sym}.T"]
    elif ex == "NASDAQ":
        candidates = [f"{sym}.O", sym]
    elif ex == "AMEX":
        candidates = [f"{sym}.A", sym, f"{sym}.O"]
    else:  # NYSE 등
        candidates = [sym, f"{sym}.O", f"{sym}.A"]

    for code in candidates:
        try:
            r = requests.get(
                f"https://api.stock.naver.com/stock/{code}/overview",
                headers={"User-Agent": UA},
                timeout=7,
            )
            if r.status_code == 200:
                j = r.json()
                summary = _trim_ko_summary(j.get("summary") or "")
                cname = str(j.get("companyName") or "").strip()
                if summary or cname:
                    return cname, summary
        except Exception:
            continue

    # 미국 종목 폴백: Nasdaq company-profile API + 한국어 번역
    if market == "us":
        try:
            r = requests.get(
                f"https://api.nasdaq.com/api/company/{sym}/company-profile",
                headers={
                    "User-Agent": UA,
                    "Accept": "application/json",
                    "Origin": "https://www.nasdaq.com",
                    "Referer": "https://www.nasdaq.com/",
                },
                timeout=8,
            )
            if r.status_code == 200:
                raw_en = (((r.json().get("data") or {}).get("CompanyDescription") or {}).get("value") or "").strip()
                if raw_en:
                    # 앞 2문장만 추출 후 번역
                    sents = re.split(r"(?<=[.!?])\s+", raw_en)
                    short_en = " ".join(sents[:2])[:320]
                    tr = requests.get(
                        "https://clients5.google.com/translate_a/t",
                        params={"client": "dict-chrome-ex", "sl": "en", "tl": "ko", "q": short_en},
                        headers={"User-Agent": UA},
                        timeout=8,
                    )
                    if tr.status_code == 200:
                        tj = tr.json()
                        ko_raw = tj[0] if isinstance(tj, list) and tj and isinstance(tj[0], str) else ""
                        if ko_raw:
                            return "", _trim_ko_summary(ko_raw)
        except Exception:
            pass
    return "", ""


def _enrich_company_overviews(items, market, desc_cache, us_descs):
    """신고가 종목 리스트에 한글 기업소개(descKo) 및 미국 한글 기업명 보강 (병렬+영구캐시)."""
    to_fetch = []
    for it in items:
        sym = it["symbol"]
        cache_key = f"{market}:{sym}"
        # 기존 수동 큐레이션 설명이 있고 캐시에도 있으면 우선 활용
        cached = desc_cache.get(cache_key)
        if isinstance(cached, dict) and cached.get("descKo"):
            if not it.get("descKo"):
                it["descKo"] = cached["descKo"]
            if market == "us" and not it.get("nameKo") and cached.get("nameKo"):
                it["nameKo"] = cached["nameKo"]
            continue
        if market == "us" and us_descs.get(sym):
            it["descKo"] = us_descs[sym]
            desc_cache[cache_key] = {"nameKo": it.get("nameKo") or "", "descKo": it["descKo"]}
            continue
        to_fetch.append((sym, it.get("exchange") or "", cache_key))

    if not to_fetch:
        return

    # 중복 심볼 제거
    unique_jobs = {}
    for sym, exch, ck in to_fetch:
        unique_jobs.setdefault(ck, (sym, exch))

    fetched = {}
    with ThreadPoolExecutor(max_workers=8) as pool:
        futs = {
            pool.submit(_fetch_single_naver_overview, sym, exch, market): ck
            for ck, (sym, exch) in unique_jobs.items()
        }
        for fut in as_completed(futs):
            ck = futs[fut]
            try:
                cname, summary = fut.result()
                if summary or cname:
                    fetched[ck] = {"nameKo": cname, "descKo": summary}
                    desc_cache[ck] = fetched[ck]
            except Exception:
                pass

    for it in items:
        ck = f"{market}:{it['symbol']}"
        info = desc_cache.get(ck)
        if isinstance(info, dict):
            if info.get("descKo") and not it.get("descKo"):
                it["descKo"] = info["descKo"]
            if market == "us" and info.get("nameKo") and not it.get("nameKo"):
                it["nameKo"] = info["nameKo"]


def collect_market_newhighs(market, us_names, us_descs, name_cache, desc_cache):
    """단일 시장('us' 또는 'jp')의 52주 신고가 및 역사적 신고가 수집."""
    if market == "us":
        tv_mkt = "america"
        base_filters = [
            {"left": "type", "operation": "in_range", "right": ["stock", "dr"]},
            {"left": "subtype", "operation": "not_in_range", "right": ["preferred", "warrant", "unit", "right", "convertible"]},
            {"left": "exchange", "operation": "in_range", "right": ["NASDAQ", "NYSE", "AMEX"]},
            {"left": "market_cap_basic", "operation": "greater", "right": 300_000_000},
            {"left": "Value.Traded", "operation": "greater", "right": 1_000_000},
            {"left": "volume", "operation": "greater", "right": 0},
        ]
        trade_date = _fetch_trade_date("^GSPC", -5)
        session_status = "장마감"
        criteria_label = "NYSE·NASDAQ·AMEX · 시총 $3억↑ · 거래대금 $100만↑"
    else:
        tv_mkt = "japan"
        base_filters = [
            {"left": "type", "operation": "in_range", "right": ["stock", "dr"]},
            {"left": "subtype", "operation": "not_in_range", "right": ["preferred", "warrant", "unit", "right"]},
            {"left": "is_primary", "operation": "equal", "right": True},
            {"left": "exchange", "operation": "equal", "right": "TSE"},
            {"left": "market_cap_basic", "operation": "greater", "right": 10_000_000_000},
            {"left": "Value.Traded", "operation": "greater", "right": 50_000_000},
            {"left": "volume", "operation": "greater", "right": 0},
        ]
        trade_date = _fetch_trade_date("^N225", 9)
        now_kst = datetime.now(KST)
        is_jp_live = (
            now_kst.weekday() < 5
            and trade_date == now_kst.strftime("%Y-%m-%d")
            and (9, 0) <= (now_kst.hour, now_kst.minute) < (15, 32)
        )
        session_status = "장중" if is_jp_live else "장마감"
        criteria_label = "도쿄거래소(TSE) · 시총 ¥100억↑ · 거래대금 ¥5,000만↑"

    f_52 = base_filters + [{"left": "high", "operation": "egreater", "right": "price_52_week_high"}]
    f_ath = base_filters + [{"left": "high", "operation": "egreater", "right": "High.All"}]

    raw_52 = _scan_tv(tv_mkt, f_52, lang="en", limit=120)
    raw_ath = _scan_tv(tv_mkt, f_ath, lang="en", limit=120)

    jp_ja_map = {}
    if market == "jp":
        try:
            raw_52_ja = _scan_tv(tv_mkt, f_52, lang="ja", limit=120)
            for row in raw_52_ja.get("data") or []:
                vals = row.get("d") or []
                if len(vals) >= 2 and vals[0]:
                    jp_ja_map[str(vals[0]).strip().upper()] = str(vals[1] or "").strip()
            raw_ath_ja = _scan_tv(tv_mkt, f_ath, lang="ja", limit=120)
            for row in raw_ath_ja.get("data") or []:
                vals = row.get("d") or []
                if len(vals) >= 2 and vals[0]:
                    jp_ja_map.setdefault(str(vals[0]).strip().upper(), str(vals[1] or "").strip())
            _translate_ja_batch(jp_ja_map, name_cache)
        except Exception as e:
            print(f"  [경고] 일본어 종목명 조회/번역 일부 실패: {e}")

    list_52 = _parse_rows(raw_52, market, us_names, us_descs, jp_ja_map, name_cache)
    list_ath = _parse_rows(raw_ath, market, us_names, us_descs, jp_ja_map, name_cache)

    # ATH 세트 교차 동기화 (ATH는 항상 isAth=True)
    ath_syms = {x["symbol"] for x in list_ath}
    for x in list_52:
        if x["symbol"] in ath_syms:
            x["isAth"] = True
    for x in list_ath:
        x["isAth"] = True

    # 52W 리스트에 빠진 ATH 종목이 있으면 보강 (동일 거래일 정렬 유지)
    syms_52 = {x["symbol"] for x in list_52}
    for x in list_ath:
        if x["symbol"] not in syms_52:
            list_52.append(dict(x))
            syms_52.add(x["symbol"])
    list_52.sort(key=lambda x: x.get("valTraded", 0), reverse=True)
    list_ath.sort(key=lambda x: x.get("valTraded", 0), reverse=True)

    # 최종 노출 종목(최대 MAX_LIST_ITEMS)에 대해 한글 기업소개 & 기업명 병렬 보강
    top_52 = list_52[:MAX_LIST_ITEMS]
    top_ath = list_ath[:MAX_LIST_ITEMS]
    _enrich_company_overviews(top_52 + top_ath, market, desc_cache, us_descs)

    # 총 종목 수 (클린 필터 적용 후 실제 건수 반영)
    raw_52_total = raw_52.get("totalCount") or len(list_52)
    raw_ath_total = raw_ath.get("totalCount") or len(list_ath)
    total_52 = len(list_52) if raw_52_total <= 120 else raw_52_total
    total_ath = len(list_ath) if raw_ath_total <= 120 else raw_ath_total

    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")
    return {
        "market": market,
        "tradeDate": trade_date,
        "sessionStatus": session_status,
        "criteria": criteria_label,
        "updatedAt": now_str,
        "high52Count": total_52,
        "athCount": total_ath,
        "strongClose52Count": sum(1 for x in list_52 if x.get("strongClose")),
        "strongCloseAthCount": sum(1 for x in list_ath if x.get("strongClose")),
        "sectorBreakdown52": _sector_breakdown(list_52),
        "sectorBreakdownAth": _sector_breakdown(list_ath),
        "high52": top_52,
        "ath": top_ath,
    }


def collect_global_newhighs(markets=("us", "jp"), here=HERE):
    """미국·일본 52주/역사적 신고가 수집 후 global_newhighs.json 저장."""
    existing = _load_existing()
    name_cache = dict(existing.get("nameCache") or {})
    desc_cache = dict(existing.get("descCache") or {})
    history = dict(existing.get("history") or {})
    history.setdefault("us", {})
    history.setdefault("jp", {})

    us_names, us_descs = _load_us_ko_lookup()
    out = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "us": existing.get("us") or {},
        "jp": existing.get("jp") or {},
        "history": history,
        "nameCache": name_cache,
        "descCache": desc_cache,
    }

    for mkt in markets:
        try:
            snap = collect_market_newhighs(mkt, us_names, us_descs, name_cache, desc_cache)
            # 연속 신고가 일수 계산
            _apply_streaks(snap["high52"], history[mkt], snap["tradeDate"], "high52")
            _apply_streaks(snap["ath"], history[mkt], snap["tradeDate"], "ath")

            out[mkt] = snap
            # 일별 히스토리 아카이브 저장 (최근 MAX_HISTORY_DAYS 거래일 유지)
            history[mkt][snap["tradeDate"]] = {
                "tradeDate": snap["tradeDate"],
                "sessionStatus": snap["sessionStatus"],
                "updatedAt": snap["updatedAt"],
                "high52Count": snap["high52Count"],
                "athCount": snap["athCount"],
                "strongClose52Count": snap["strongClose52Count"],
                "strongCloseAthCount": snap["strongCloseAthCount"],
                "sectorBreakdown52": snap["sectorBreakdown52"],
                "sectorBreakdownAth": snap["sectorBreakdownAth"],
                "high52": snap["high52"],
                "ath": snap["ath"],
            }
            keep_dates = sorted(history[mkt].keys(), reverse=True)[:MAX_HISTORY_DAYS]
            history[mkt] = {k: history[mkt][k] for k in keep_dates}
            print(
                f"  [OK] {mkt.upper()} 신고가 ({snap['tradeDate']} · {snap['sessionStatus']}): "
                f"52주 신고가 {snap['high52Count']}종목 / 역사적 신고가 {snap['athCount']}종목"
            )
        except Exception as e:
            print(f"  [경고] {mkt.upper()} 신고가 수집 실패 (이전 데이터 유지): {e}")

    out["history"] = history
    out["nameCache"] = name_cache
    out["descCache"] = desc_cache

    out_path = os.path.join(here, "global_newhighs.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes)")
    return out


def main():
    args = set(sys.argv[1:])
    if "--jp-only" in args:
        markets = ("jp",)
    elif "--us-only" in args:
        markets = ("us",)
    else:
        markets = ("us", "jp")

    print(f"▶ 미·일 52주·역사적 신고가 수집 시작 (대상: {', '.join(m.upper() for m in markets)})")
    collect_global_newhighs(markets=markets, here=HERE)

    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
