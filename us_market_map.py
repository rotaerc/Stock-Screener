# -*- coding: utf-8 -*-
"""
미국 시장 마켓맵 (S&P500·나스닥 대형주 업종별 시총/거래대금 트리맵 · 일간 1D & 주간 5D) 수집기
=======================================================================================
- TradingView 공개 America Scanner API(1회 호출 ~0.5초)로 미국 시총 상위 대형주 450종목 스캔
- 듀얼클래스(GOOG/GOOGL/GOOGM 등) 자동 중복 제거 + 핵심 글로벌 반도체 ADR(TSM·ASML) 및
  신규 빅테크(ANT 앤트로픽 · SPCX 스페이스X) 포함
- 일간 등락률(1D) + 주간 등락률(5D, Perf.W) + 시가총액($B) + 거래대금($B) 저장
- 결과 저장: us_market_map.json (지연 로딩)

사용법:
  python us_market_map.py            # us_market_map.json 저장
  python us_market_map.py --build    # 저장 후 index.html 갱신
"""

import json
import os
import re
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON_PATH = os.path.join(HERE, "us_market_map.json")
KST = timezone(timedelta(hours=9))

TV_HDR = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
    "Origin": "https://www.tradingview.com",
    "Referer": "https://www.tradingview.com/",
}

# 한국어 약칭 매핑 (주요 미국 대형주)
KO_NAME_MAP = {
    "NVDA": "엔비디아", "AAPL": "애플", "MSFT": "마이크로소프트", "GOOGL": "알파벳", "AMZN": "아마존",
    "META": "메타", "TSLA": "테슬라", "AVGO": "브로드컴", "TSM": "TSMC", "BRK.B": "버크셔",
    "LLY": "일라이릴리", "WMT": "월마트", "JPM": "JP모건", "V": "비자", "MA": "마스터카드",
    "ORCL": "오라클", "XOM": "엑슨모빌", "COST": "코스트코", "NFLX": "넷플릭스", "JNJ": "존슨앤존슨",
    "PG": "P&G", "HD": "홈디포", "BAC": "뱅크오브아메리카", "ABBV": "애브비", "CVX": "셰브론",
    "KO": "코카콜라", "PEP": "펩시코", "MRK": "머크", "AMD": "AMD", "MU": "마이크론",
    "ANT": "앤트로픽", "SPCX": "스페이스X", "ASML": "ASML", "CRM": "세일즈포스", "PLTR": "팔란티어",
    "CSCO": "시스코", "ADBE": "어도비", "IBM": "IBM", "QCOM": "퀄컴", "INTC": "인텔",
    "TXN": "텍사스인스트루먼트", "AMAT": "어플라이드머티", "LRCX": "램리서치", "KLAC": "KLA",
    "ANET": "아리스타", "NOW": "서비스나우", "INTU": "인튜이트", "PANW": "팔로알토", "CRWD": "크라우드스트라이크",
    "APP": "앱러빈", "UBER": "우버", "DIS": "디즈니", "TMUS": "T모바일", "VZ": "버라이즌", "T": "AT&T",
    "GS": "골드만삭스", "MS": "모건스탠리", "WFC": "웰스파고", "C": "씨티그룹", "BLK": "블랙록",
    "SCHW": "찰스슈왑", "AXP": "아멕스", "UNH": "유나이티드헬스", "TMO": "써모피셔", "ISRG": "인튜이티브서지컬",
    "AMGN": "암젠", "GILD": "길리어드", "PFE": "화이자", "GE": "GE에어로스페이스", "GEV": "GE버노바",
    "CAT": "캐터필러", "RTX": "RTX", "LMT": "록히드마틴", "BA": "보잉", "HON": "허니웰",
    "UNP": "유니온퍼시픽", "ETN": "이튼", "DE": "디어", "MCD": "맥도날드", "NKE": "나이키",
    "SBUX": "스타벅스", "BKNG": "부킹홀딩스", "LOW": "로우스", "PM": "필립모리스", "MO": "알트리아",
    "COP": "코노코필립스", "SLB": "슐럼버거", "NEE": "넥스트에라", "CEG": "컨스텔레이션", "VST": "비스트라",
    "LIN": "린데", "FCX": "프리포트맥모란", "NEM": "뉴몬트", "AMT": "아메리칸타워", "PLD": "프로로지스",
    "EQIX": "에퀴닉스", "ARM": "ARM", "MRVL": "마벨", "SNDK": "샌디스크", "WDC": "웨스턴디지털",
    "STX": "씨게이트", "COHR": "코히런트", "LITE": "루멘텀", "VRT": "버티브", "SMCI": "슈퍼마이크로",
    "HOOD": "로빈후드", "COIN": "코인베이스", "MSTR": "스트래티지", "SPOT": "스포티파이", "SHOP": "쇼피파이",
}

# 듀얼클래스 종목 중 제외할 보조 클래스 (대표 클래스만 유지)
SKIP_DUAL_SYMS = {
    "GOOG", "GOOGM", "GOOGN", "BRK.A", "FOX", "NWS", "UHAL.B", "BF.A", "HEI.A",
    "CWEN.A", "LEN.B", "MOGA", "BIO.B", "Z", "LBRDA", "LILA", "DISCK",
}

# 반드시 포함할 글로벌 핵심 ADR (거래소/유형 필터와 무관하게 보강)
PINNED_SYMS = ["NYSE:TSM", "NASDAQ:ASML", "NYSE:NVO", "NASDAQ:ARM", "NASDAQ:ANT", "NASDAQ:SPCX"]


def _map_sector_ko(tv_sector, tv_industry, sym=""):
    sec = str(tv_sector or "").strip()
    ind = str(tv_industry or "").strip()
    il = ind.lower()
    sl = sec.lower()

    if sym in ("NVDA", "AVGO", "AMD", "MU", "TSM", "ASML", "INTC", "QCOM", "TXN", "AMAT", "LRCX", "KLAC", "ARM", "MRVL", "ADI", "NXPI", "MPWR", "ON", "TER", "ENTG", "WDC", "STX", "SNDK", "COHR", "LITE"):
        return "반도체 · 장비"
    if "semiconductor" in il:
        return "반도체 · 장비"
    if sym in ("AAPL", "DELL", "HPE", "HPQ", "ANET", "CSCO", "SMCI", "GLW", "APH", "TEL", "VRT"):
        return "IT 하드웨어 · 네트워크"
    if sym in ("MSFT", "GOOGL", "META", "ORCL", "ANT", "CRM", "NOW", "PLTR", "ADBE", "INTU", "IBM", "PANW", "CRWD", "APP", "NFLX", "SPOT", "UBER", "SHOP", "ACN", "SNPS", "CDNS", "ADSK", "FTNT", "WDAY", "SNOW", "NET", "DDOG", "ZS"):
        return "소프트웨어 · AI · 플랫폼"
    if sym in ("SPCX", "GE", "RTX", "LMT", "BA", "NOC", "GD", "LHX", "HWM", "RKLB", "ASTS"):
        return "우주 · 방산 · 항공"
    if sym in ("AMZN", "TSLA", "HD", "MCD", "BKNG", "LOW", "NKE", "SBUX", "TJX", "CMG", "MAR", "GM", "F", "ABNB", "MELI"):
        return "임의소비재 · 유통"
    if "software" in il or "internet" in il or "data processing" in il or "information technology" in il:
        return "소프트웨어 · AI · 플랫폼"
    if "electronic" in sl or "computer" in il or "telecommunications equipment" in il:
        return "IT 하드웨어 · 네트워크"
    if "communication" in sl or "telecommunication" in il or "media" in il or "broadcasting" in il:
        return "통신 · 미디어"
    if "finance" in sl or "bank" in il or "insurance" in il or "investment" in il or "financial" in il:
        return "금융 · 결제"
    if "health" in sl or "pharma" in il or "biotech" in il or "medical" in il:
        return "헬스케어 · 제약"
    if "energy" in sl or "oil" in il or "gas" in il or "coal" in il:
        return "에너지"
    if "utilities" in sl or "electric" in il:
        return "유틸리티 · 전력"
    if "aerospace" in il or "defense" in il:
        return "우주 · 방산 · 항공"
    if "industrial" in sl or "producer" in sl or "transportation" in sl or "commercial services" in sl:
        return "산업재 · 운송"
    if "consumer non-durables" in sl or "food" in il or "beverage" in il or "tobacco" in il or "household" in il:
        return "필수소비재"
    if "retail" in sl or "consumer" in sl:
        return "임의소비재 · 유통"
    if "non-energy minerals" in sl or "process industries" in sl or "chemical" in il or "metal" in il:
        return "소재 · 원자재"
    if "real estate" in il or "reit" in il:
        return "리츠 · 부동산"
    return "산업재 · 기타"


def _clean_short_en(desc, sym):
    if sym in KO_NAME_MAP:
        return KO_NAME_MAP[sym]
    s = str(desc or sym).strip()
    s = re.sub(r",?\s+(Inc\.?|Corp\.?|Corporation|Ltd\.?|PLC|plc|N\.V\.|S\.A\.|Co\.?|Holdings|Group|Company|Class\s+[A-Z]|Common Stock).*$", "", s, flags=re.I).strip()
    return s[:18] if s else sym


def _scan_tv_us(payload):
    r = requests.post(
        "https://scanner.tradingview.com/america/scan",
        headers=TV_HDR,
        json=payload,
        timeout=18,
    )
    r.raise_for_status()
    return (r.json() or {}).get("data") or []


def collect_us_market_map(here=HERE):
    cols = [
        "name", "description", "sector", "industry", "close",
        "change", "Perf.W", "market_cap_basic", "Value.Traded", "exchange", "typespecs",
    ]
    rows = _scan_tv_us({
        "columns": cols,
        "filter": [
            {"left": "type", "operation": "in_range", "right": ["stock", "dr"]},
            {"left": "exchange", "operation": "in_range", "right": ["NASDAQ", "NYSE"]},
            {"left": "market_cap_basic", "operation": "nempty"},
            {"left": "close", "operation": "nempty"},
        ],
        "sort": {"sortBy": "market_cap_basic", "sortOrder": "desc"},
        "range": [0, 480],
    })

    # 핵심 ADR/신규 대형주 보강 조회
    try:
        pin_rows = _scan_tv_us({
            "symbols": {"tickers": PINNED_SYMS, "query": {"types": []}},
            "columns": cols,
        })
        rows = list(rows) + list(pin_rows)
    except Exception:
        pass

    # 기존 us_market.py의 한글 설명 매핑 재활용
    desc_ko_map = {}
    try:
        sys.path.insert(0, here)
        import us_market as um
        desc_ko_map = getattr(um, "US_STOCK_DESC_KO", {}) or {}
    except Exception:
        pass

    seen_sym = set()
    seen_base = set()
    all_items = []
    for row in rows:
        d = row.get("d") or []
        if len(d) < 10:
            continue
        sym = str(d[0] or "").strip()
        if not sym or sym in seen_sym or sym in SKIP_DUAL_SYMS:
            continue
        # 우선주/워런트/권리주 제외 (BRK.B 제외하고 '/' 또는 '.' 포함 티커 정리)
        if "/" in sym or (sym.count(".") > 0 and sym != "BRK.B"):
            continue
        tspecs = d[10] if len(d) > 10 and isinstance(d[10], list) else []
        if any(x in tspecs for x in ("preferred", "etf", "fund", "warrant")):
            continue
        desc = str(d[1] or "")
        if "Depository Shs" in desc or "Preferred" in desc or "Pfd" in desc:
            continue

        # 동일 회사 중복 클래스 제거 (시가총액 순으로 이미 정렬되어 있으므로 첫 번째 대표주 유지)
        base_key = re.sub(r"[^a-z0-9]", "", re.sub(r"(class\s+[a-z]|inc\.?|corp\.?|ltd\.?|plc|holdings|company|group).*$", "", desc, flags=re.I).lower())[:14]
        if base_key and base_key in seen_base and sym not in KO_NAME_MAP:
            continue

        mcap_raw = d[7]
        close_raw = d[4]
        chg1_raw = d[5]
        chg5_raw = d[6]
        val_raw = d[8]
        exch = str(d[9] or "").upper()
        if not mcap_raw or mcap_raw <= 0 or not close_raw:
            continue

        mcap_b = round(float(mcap_raw) / 1e9, 1)
        val_b = round(float(val_raw or 0.0) / 1e9, 2)
        sec_ko = _map_sector_ko(d[2], d[3], sym)
        ko_nm = _clean_short_en(desc, sym)

        seen_sym.add(sym)
        if base_key:
            seen_base.add(base_key)

        all_items.append({
            "c": sym,
            "n": ko_nm,
            "e": exch,
            "s": sec_ko,
            "m": mcap_b,
            "p": round(float(close_raw), 2),
            "r": round(float(chg1_raw or 0.0), 2),
            "w": round(float(chg5_raw), 2) if chg5_raw is not None else round(float(chg1_raw or 0.0), 2),
            "v": val_b,
            "d": desc_ko_map.get(sym) or str(d[3] or d[2] or ""),
        })

    all_items.sort(key=lambda x: x["m"], reverse=True)
    top_all = all_items[:220]
    top_nasdaq = [x for x in all_items if x["e"] == "NASDAQ"][:120]
    top_nyse = [x for x in all_items if x["e"] == "NYSE"][:120]

    now_kst = datetime.now(KST)
    # 거래일은 기존 us_market.json에서 가져오거나 오늘 날짜
    trade_date = ""
    us_p = os.path.join(here, "us_market.json")
    if os.path.isfile(us_p):
        try:
            trade_date = (json.load(open(us_p, "r", encoding="utf-8")) or {}).get("tradeDate") or ""
        except Exception:
            pass

    payload = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M"),
        "tradeDate": trade_date or now_kst.strftime("%Y-%m-%d"),
        "ALL": top_all,
        "NASDAQ": top_nasdaq,
        "NYSE": top_nyse,
    }
    out_path = os.path.join(here, "us_market_map.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] 미국 마켓맵 저장 완료: us_market_map.json ({os.path.getsize(out_path):,} bytes) | "
        f"전체 {len(top_all)} · 나스닥 {len(top_nasdaq)} · NYSE {len(top_nyse)}종목"
    )
    return payload


def main():
    args = {a.lower() for a in sys.argv[1:]}
    collect_us_market_map(HERE)
    if "--build" in args:
        sys.path.insert(0, HERE)
        import kospi200_yoy as ky
        ky.build_web_dashboard(HERE)


if __name__ == "__main__":
    main()
