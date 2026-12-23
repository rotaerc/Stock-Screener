# -*- coding: utf-8 -*-
"""
국내(코스피 · 코스닥) 52주 신고가 및 역사적 신고가(ATH) 자동 수집기
===========================================================================
- TradingView 공개 Korea 스크리너 API (KRX: KOSPI · KOSDAQ) 활용
  * 대상: 시가총액 500억↑ & 당일 거래대금 5억↑ 보통주·외국기업 (SPAC/리츠/초소형 잡주 필터)
  * 52주 신고가: 당일 고가(high) >= 52주 최고가(price_52_week_high)
  * 역사적 신고가(ATH): 당일 고가(high) >= 사상 최고가(High.All)
- 종목명 정제('보통주' 제거, 영문명 종목은 네이버 증권 API로 한글명 자동 보강)
- 최근 14거래일 일별 아카이브 저장 + 연속 신고가 일수(streak) 자동 산출

사용법:
  python kr_newhighs.py               # 수집 -> kr_newhighs.json 저장
  python kr_newhighs.py --build       # 수집 -> kr_newhighs.json + index.html 갱신
"""

import json
import os
import re
import sys
from collections import Counter
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
KR_NH_JSON_PATH = os.path.join(HERE, "kr_newhighs.json")
KST = timezone(timedelta(hours=9))

TV_SCAN_URL = "https://scanner.tradingview.com/korea/scan"
TV_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Content-Type": "application/json",
    "Origin": "https://www.tradingview.com",
    "Referer": "https://www.tradingview.com/",
}

MIN_MCAP_KRW = 50_000_000_000   # 시가총액 500억 이상
MIN_VAL_KRW = 500_000_000       # 당일 거래대금 5억 이상
MAX_HISTORY_DAYS = 14


def _sector_ko(sec, ind):
    try:
        import global_newhighs as gn
        s_ko = gn.TV_SECTOR_KO.get(sec or "", sec or "기타")
        i_ko = gn.TV_INDUSTRY_KO.get(ind or "", "")
        return s_ko, i_ko
    except Exception:
        return (sec or "기타"), (ind or "")


def _fmt_mcap_krw(mcap_krw):
    if not mcap_krw or mcap_krw <= 0:
        return "-"
    eok = float(mcap_krw) / 1e8
    if eok >= 10000:
        jo = eok / 10000.0
        return f"{jo:.1f}조" if jo < 100 else f"{jo:.0f}조"
    return f"{int(round(eok)):,}억"


def _load_local_name_map(here):
    """kr_market.json / web_screener.json 등에서 6자리 코드 -> 한글 종목명·테마·시장 매핑 로드."""
    name_map = {}
    mkt_map = {}
    theme_map = {}
    for fn in ("kr_market.json", "web_screener.json"):
        p = os.path.join(here, fn)
        if not os.path.isfile(p):
            continue
        try:
            with open(p, "r", encoding="utf-8") as f:
                d = json.load(f)
            if fn == "kr_market.json" and isinstance(d, dict):
                for key in ("krxTopVal", "krxTopUp", "nxtTopVal", "nxtTopUp"):
                    for s in (d.get(key) or []):
                        cd = str(s.get("code") or "").strip().zfill(6)
                        if cd and s.get("name"):
                            name_map[cd] = s["name"]
                        if cd and s.get("market"):
                            mkt_map[cd] = s["market"]
                for sec in (d.get("sectorStrength") or []):
                    sn = sec.get("name") or ""
                    for s in (sec.get("stocks") or []):
                        cd = str(s.get("code") or "").strip().zfill(6)
                        if cd and s.get("name"):
                            name_map[cd] = s["name"]
                        if cd and s.get("market"):
                            mkt_map[cd] = s["market"]
                        if cd and sn and cd not in theme_map:
                            theme_map[cd] = sn
            elif fn == "web_screener.json" and isinstance(d, dict):
                db = d.get("db") or {}
                for mkt, obj in db.items():
                    sh = (obj.get("sheets") or [None])[0]
                    if not sh:
                        continue
                    for r in (sh.get("rows") or []):
                        v = r.get("v") or []
                        if len(v) >= 2 and v[0] and v[1]:
                            cd = str(v[0]).strip().zfill(6)
                            name_map[cd] = str(v[1]).strip()
                            mkt_map[cd] = mkt
        except Exception:
            pass
    return name_map, mkt_map, theme_map


def _resolve_naver_korean_name(code):
    """TradingView가 영문명만 반환한 종목(신규상장 등)을 네이버 증권 API로 한글명 조회."""
    try:
        r = requests.get(
            f"https://m.stock.naver.com/api/stock/{code}/basic",
            headers={"User-Agent": TV_HEADERS["User-Agent"]},
            timeout=5,
        )
        if r.status_code == 200:
            j = r.json()
            nm = (j.get("stockName") or "").strip()
            ex = ((j.get("stockExchangeType") or {}).get("name") or "").upper()
            mkt = "KOSDAQ" if "KOSDAQ" in ex else ("KOSPI" if "KOSPI" in ex else "")
            return nm, mkt
    except Exception:
        pass
    return "", ""


def _clean_kr_name(code, raw_desc, name_map, mkt_map, detected_mkt):
    cd = str(code or "").strip()
    if cd in name_map:
        return name_map[cd], (detected_mkt or mkt_map.get(cd) or "KOSPI")
    nm = str(raw_desc or "").strip()
    # 뒤쪽 '보통주' 제거 (예: 'HDC현대산업개발보통주' -> 'HDC현대산업개발')
    nm = re.sub(r"보통주$", "", nm).strip()
    # 한글이 하나도 없으면(영문명만 있으면) 네이버 API로 한글명 보강
    if not re.search(r"[가-힣]", nm):
        nv_nm, nv_mkt = _resolve_naver_korean_name(cd)
        if nv_nm:
            nm = nv_nm
        if not detected_mkt and nv_mkt:
            detected_mkt = nv_mkt
    return (nm or cd), (detected_mkt or mkt_map.get(cd) or "KOSPI")


def _detect_market_from_indexes(indexes):
    if not isinstance(indexes, list):
        return ""
    for item in indexes:
        if not isinstance(item, dict):
            continue
        pn = str(item.get("proname") or "").upper()
        nm = str(item.get("name") or "").upper()
        if "KOSDAQ" in pn or "KOSDAQ" in nm:
            return "KOSDAQ"
        if "KOSPI" in pn or "KOSPI" in nm:
            return "KOSPI"
    return ""


def _scan_tv_kr(high_col):
    payload = {
        "filter": [
            {"left": "type", "operation": "equal", "right": "stock"},
            {"left": "subtype", "operation": "in_range", "right": ["common", "foreign-issuer"]},
            {"left": "exchange", "operation": "in_range", "right": ["KRX"]},
            {"left": "market_cap_basic", "operation": "egreater", "right": MIN_MCAP_KRW},
            {"left": "Value.Traded", "operation": "egreater", "right": MIN_VAL_KRW},
            {"left": "high", "operation": "egreater", "right": high_col},
        ],
        "options": {"lang": "ko"},
        "markets": ["korea"],
        "symbols": {"query": {"types": []}, "tickers": []},
        "columns": [
            "name", "description", "close", "high", "change",
            "price_52_week_high", "High.All", "market_cap_basic",
            "Value.Traded", "sector", "industry", "indexes",
        ],
        "sort": {"sortBy": "market_cap_basic", "sortOrder": "desc"},
        "range": [0, 150],
    }
    r = requests.post(TV_SCAN_URL, headers=TV_HEADERS, json=payload, timeout=15)
    r.raise_for_status()
    return (r.json().get("data") or [])


def _is_spac_or_excluded(name):
    s = str(name or "").upper()
    return ("스팩" in s) or ("SPAC" in s) or ("리츠" in s) or ("인프라" in s and "맥쿼리" not in s)


def _normalize_rows(raw_rows, ath_codes, name_map, mkt_map, theme_map):
    out = []
    seen = set()
    for row in raw_rows:
        d = row.get("d") or []
        if len(d) < 12:
            continue
        code = str(d[0] or "").strip()
        if not code or code in seen:
            continue
        det_mkt = _detect_market_from_indexes(d[11])
        name, market = _clean_kr_name(code, d[1], name_map, mkt_map, det_mkt)
        if _is_spac_or_excluded(name):
            continue
        seen.add(code)

        close_p = float(d[2]) if d[2] is not None else None
        high_p = float(d[3]) if d[3] is not None else None
        chg1d = round(float(d[4]), 2) if d[4] is not None else None
        h52 = float(d[5]) if d[5] is not None else None
        h_all = float(d[6]) if d[6] is not None else None
        mcap = float(d[7]) if d[7] is not None else 0.0
        val_krw = float(d[8]) if d[8] is not None else 0.0
        sec_ko, ind_ko = _sector_ko(d[9], d[10])
        is_ath = (code in ath_codes) or (high_p is not None and h_all is not None and h_all > 0 and high_p >= h_all * 0.999)

        out.append({
            "code": code,
            "name": name,
            "market": market,
            "price": int(round(close_p)) if close_p is not None else None,
            "high": int(round(high_p)) if high_p is not None else None,
            "chg1d": chg1d,
            "high52": int(round(h52)) if h52 is not None else None,
            "highAll": int(round(h_all)) if h_all is not None else None,
            "mcapEok": round(mcap / 1e8, 1),
            "mcapLabel": _fmt_mcap_krw(mcap),
            "valEok": round(val_krw / 1e8, 1),
            "sector": sec_ko,
            "industry": ind_ko or sec_ko,
            "theme": theme_map.get(code, ""),
            "isAth": bool(is_ath),
            "streak": 1,
        })
    return out


def _compute_streaks(items, history, cur_date, list_key):
    prev_dates = sorted([dt for dt in history.keys() if dt < cur_date], reverse=True)
    for it in items:
        cd = it["code"]
        streak = 1
        for dt in prev_dates:
            snap = history.get(dt) or {}
            codes = {x.get("code") for x in (snap.get(list_key) or [])}
            if cd in codes:
                streak += 1
            else:
                break
        it["streak"] = streak


def _summarize_sectors(items):
    cnt = Counter(x.get("sector") or "기타" for x in items)
    return [{"sector": k, "count": v} for k, v in cnt.most_common(12)]


def collect_kr_newhighs(here=HERE):
    out_path = os.path.join(here, "kr_newhighs.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as f:
                prev_data = json.load(f) or {}
        except Exception:
            prev_data = {}

    now_kst = datetime.now(KST)
    # 거래일 산정: kr_market.json의 tradeDate 우선, 없으면 오늘(주말이면 직전 금요일)
    trade_date = ""
    km_path = os.path.join(here, "kr_market.json")
    if os.path.isfile(km_path):
        try:
            with open(km_path, "r", encoding="utf-8") as f:
                km = json.load(f) or {}
                trade_date = str(km.get("tradeDate") or "").strip()
        except Exception:
            pass
    if not trade_date:
        dt = now_kst
        if dt.weekday() == 5:
            dt -= timedelta(days=1)
        elif dt.weekday() == 6:
            dt -= timedelta(days=2)
        trade_date = dt.strftime("%Y-%m-%d")

    name_map, mkt_map, theme_map = _load_local_name_map(here)

    try:
        raw_52 = _scan_tv_kr("price_52_week_high")
        raw_ath = _scan_tv_kr("High.All")
    except Exception as e:
        print(f"  [경고] 국내 신고가 TradingView 스캔 실패: {e}")
        return prev_data

    ath_codes = {str((r.get("d") or [""])[0]).strip() for r in raw_ath}
    all_52 = _normalize_rows(raw_52, ath_codes, name_map, mkt_map, theme_map)
    all_ath = _normalize_rows(raw_ath, ath_codes, name_map, mkt_map, theme_map)

    # ATH는 반드시 52주 신고가 목록에도 포함되도록 보정
    c52 = {x["code"] for x in all_52}
    for x in all_ath:
        if x["code"] not in c52:
            all_52.append(dict(x))
            c52.add(x["code"])
    all_52.sort(key=lambda x: x.get("mcapEok") or 0, reverse=True)
    all_ath.sort(key=lambda x: x.get("mcapEok") or 0, reverse=True)

    history = dict(prev_data.get("history") or {})
    # 오늘 스캔 결과가 비어 있고(장전 등) 기존 오늘/최근 데이터가 있으면 기존 데이터 유지
    if not all_52 and prev_data.get("latest") and (prev_data["latest"].get("high52") or []):
        print("  [안내] 국내 신고가 스캔 결과 0건(장전/휴장) — 기존 기록 보존")
        return prev_data

    _compute_streaks(all_52, history, trade_date, "high52")
    _compute_streaks(all_ath, history, trade_date, "ath")

    kp52 = [x for x in all_52 if x["market"] == "KOSPI"]
    kq52 = [x for x in all_52 if x["market"] == "KOSDAQ"]
    kp_ath = [x for x in all_ath if x["market"] == "KOSPI"]
    kq_ath = [x for x in all_ath if x["market"] == "KOSDAQ"]

    snap = {
        "tradeDate": trade_date,
        "high52Count": len(all_52),
        "athCount": len(all_ath),
        "kospi52Count": len(kp52),
        "kosdaq52Count": len(kq52),
        "kospiAthCount": len(kp_ath),
        "kosdaqAthCount": len(kq_ath),
        "topSectors": _summarize_sectors(all_52),
        "high52": all_52,
        "ath": all_ath,
    }
    history[trade_date] = snap
    # 최근 MAX_HISTORY_DAYS일만 유지
    keep_dates = sorted(history.keys(), reverse=True)[:MAX_HISTORY_DAYS]
    history = {k: history[k] for k in keep_dates}

    payload = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "tradeDate": trade_date,
        "criteria": "시총 500억↑ · 당일 거래대금 5억↑ (코스피·코스닥 보통주, 스팩/리츠 제외)",
        "latest": snap,
        "history": history,
    }
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] 국내 신고가 저장 완료: kr_newhighs.json ({os.path.getsize(out_path):,} bytes) | "
        f"52주 {len(all_52)}(코스피 {len(kp52)} · 코스닥 {len(kq52)}) · 역사적 {len(all_ath)}(코스피 {len(kp_ath)} · 코스닥 {len(kq_ath)})"
    )
    return payload


def main():
    args = set(sys.argv[1:])
    collect_kr_newhighs(HERE)
    if "--build" in args:
        import kospi200_yoy as ky
        ky.build_web_dashboard(HERE)


if __name__ == "__main__":
    main()
