# -*- coding: utf-8 -*-
"""
글로벌 AI 수요 선행 지표 수집기 (global_ai_demand.py)
===========================================================================
1. TSMC(2330.TW) 월별 매출 & YoY / MoM / 3M 모멘텀 (매월 10일경 발표 · 관세청보다 5일 선행)
   - 출처: FinMind TaiwanStockMonthRevenue (data_id=2330, 2017-12 ~ 최신)
   - 동시 비교 월봉 주가: 필라델피아 반도체(^SOX) · 마이크론(MU) · SK하이닉스(000660) · TSMC(TSM)
2. 미국 빅테크 4사 (MSFT · GOOGL · META · AMZN) 분기별 AI 설비투자(CapEx, $B) & 합산 YoY
   - 출처: 미국 SEC EDGAR 공식 XBRL Company Facts API (10-Q / 10-K, 캘린더 분기 정렬)
   - MSFT(0000789019), GOOGL(0001652044), META(0001326801): PaymentsToAcquirePropertyPlantAndEquipment
   - AMZN(0001018724): PaymentsToAcquireProductiveAssets

사용법:
  python global_ai_demand.py              # 수집 + index.html 재빌드
  python global_ai_demand.py --no-build   # 수집만 (JSON 저장)
"""

import hashlib
import json
import os
import subprocess
import sys
import xml.etree.ElementTree as ET
from datetime import date, datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON = os.path.join(HERE, "global_ai_demand.json")
KST = timezone(timedelta(hours=9))
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
SEC_HEADERS = {
    "User-Agent": "StockScreenerDashboard research@stockscreener.local",
    "Accept-Encoding": "gzip, deflate",
}

BIGTECH_CFG = [
    ("MSFT", "Microsoft", "0000789019", "PaymentsToAcquirePropertyPlantAndEquipment"),
    ("GOOGL", "Alphabet", "0001652044", "PaymentsToAcquirePropertyPlantAndEquipment"),
    ("META", "Meta", "0001326801", "PaymentsToAcquirePropertyPlantAndEquipment"),
    ("AMZN", "Amazon", "0001018724", "PaymentsToAcquireProductiveAssets"),
]


def _read_existing():
    if not os.path.isfile(OUT_JSON):
        return {}
    try:
        with open(OUT_JSON, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _pct(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur / prev - 1.0) * 100.0, 1)


def _fetch_tsmc_monthly():
    url = "https://api.finmindtrade.com/api/v4/data?dataset=TaiwanStockMonthRevenue&data_id=2330&start_date=2017-01-01"
    r = requests.get(url, headers=HEADERS, timeout=20)
    r.raise_for_status()
    rows = (r.json().get("data") or [])
    by_ym = {}
    for it in rows:
        ry = it.get("revenue_year")
        rm = it.get("revenue_month")
        rev = it.get("revenue")
        if not ry or not rm or not rev:
            continue
        ym = f"{int(ry):04d}-{int(rm):02d}"
        by_ym[ym] = {
            "ym": ym,
            "revNtdB": round(float(rev) / 1e9, 2),  # NT$ Billions
            "announceDate": str(it.get("create_time") or "")[:10],
        }
    return by_ym


def _fetch_yf_monthly(symbol):
    """Yahoo Finance 10년 월봉 종가({YYYY-MM: close})."""
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range=10y&interval=1mo"
    out = {}
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code != 200:
            return out
        res = ((r.json().get("chart") or {}).get("result") or [None])[0]
        if not res:
            return out
        ts_list = res.get("timestamp") or []
        closes = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
        for t, c in zip(ts_list, closes):
            if c is None:
                continue
            dt = datetime.fromtimestamp(int(t), tz=timezone.utc)
            ym = dt.strftime("%Y-%m")
            out[ym] = round(float(c), 2)
    except Exception as e:
        print(f"  [경고] Yahoo 월봉 {symbol} 조회 오류: {e}")
    return out


def _fetch_hynix_monthly():
    out = {}
    try:
        url = "https://fchart.stock.naver.com/sise.nhn?symbol=000660&timeframe=month&count=150&requestType=0"
        r = requests.get(url, headers=HEADERS, timeout=15)
        r.raise_for_status()
        root = ET.fromstring(r.text)
        for it in root.findall(".//item"):
            parts = (it.attrib.get("data") or "").split("|")
            if len(parts) >= 5 and len(parts[0]) >= 6 and parts[0][:6].isdigit():
                ym = f"{parts[0][:4]}-{parts[0][4:6]}"
                out[ym] = int(round(float(parts[4])))
    except Exception as e:
        print(f"  [경고] 네이버 SK하이닉스 월봉 조회 오류: {e}")
    return out


def _calendar_quarter(end_str):
    y = int(end_str[:4])
    m = int(end_str[5:7])
    q = (m - 1) // 3 + 1
    return f"{y}-Q{q}"


def _extract_sec_quarterly_capex(cik, tag):
    """SEC EDGAR companyfacts에서 단독 분기 CapEx($B, 캘린더 분기 기준) 추출."""
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    r = requests.get(url, headers=SEC_HEADERS, timeout=25)
    r.raise_for_status()
    usgaap = (r.json().get("facts") or {}).get("us-gaap") or {}
    units = ((usgaap.get(tag) or {}).get("units") or {}).get("USD") or []

    # (start, end)별 가장 최신 filed 값 선택
    span_map = {}
    for u in units:
        if u.get("form") not in ("10-Q", "10-K"):
            continue
        st = u.get("start")
        en = u.get("end")
        val = u.get("val")
        filed = str(u.get("filed") or "")
        if not st or not en or val is None:
            continue
        try:
            d0 = date.fromisoformat(st)
            d1 = date.fromisoformat(en)
            days = (d1 - d0).days
        except Exception:
            continue
        if days < 70 or days > 385:
            continue
        key = (st, en)
        prev = span_map.get(key)
        if not prev or filed >= prev["filed"]:
            span_map[key] = {"start": st, "end": en, "days": days, "val": float(val), "filed": filed}

    # 같은 회계연도 start 기준으로 기간 버킷(Q1/Q2/Q3/FY) 및 단독 분기 분리
    by_start = {}
    standalone = {}  # end_date -> val
    for rec in span_map.values():
        d = rec["days"]
        if 75 <= d <= 105:
            # 단독 분기 직접 보고됨
            standalone[rec["end"]] = rec["val"]
            by_start.setdefault(rec["start"], {})["3M_" + rec["end"]] = rec
        elif 165 <= d <= 198:
            by_start.setdefault(rec["start"], {})["6M"] = rec
        elif 255 <= d <= 288:
            by_start.setdefault(rec["start"], {})["9M"] = rec
        elif 350 <= d <= 385:
            by_start.setdefault(rec["start"], {})["12M"] = rec

    # YTD 차감으로 Q2 / Q3 / Q4 단독 분기 복원 (직접 보고가 없는 경우)
    for st, grp in by_start.items():
        # Q1 찾기 (start가 동일한 3M)
        q1_rec = next((v for k, v in grp.items() if k.startswith("3M_")), None)
        m6 = grp.get("6M")
        m9 = grp.get("9M")
        m12 = grp.get("12M")
        if m6 and q1_rec and m6["end"] not in standalone:
            diff = m6["val"] - q1_rec["val"]
            if diff >= 0:
                standalone[m6["end"]] = diff
        if m9 and m6 and m9["end"] not in standalone:
            diff = m9["val"] - m6["val"]
            if diff >= 0:
                standalone[m9["end"]] = diff
        if m12 and m9 and m12["end"] not in standalone:
            diff = m12["val"] - m9["val"]
            if diff >= 0:
                standalone[m12["end"]] = diff

    # 캘린더 분기 매핑 (2019-Q1 ~ 최신)
    q_map = {}
    for en, val in sorted(standalone.items()):
        if en < "2018-01-01":
            continue
        cq = _calendar_quarter(en)
        q_map[cq] = round(val / 1e9, 2)  # USD Billions
    return q_map


def _next_tsmc_release_hint(latest_ym):
    if not latest_ym or "-" not in latest_ym:
        return "매월 10일경 전월 매출 공개"
    try:
        y, m = int(latest_ym[:4]), int(latest_ym[5:7])
        nm_y, nm_m = (y + 1, 1) if m == 12 else (y, m + 1)
        rel_y, rel_m = (nm_y + 1, 1) if nm_m == 12 else (nm_y, nm_m + 1)
        return f"{rel_y}-{rel_m:02d}-10경 ({nm_y}-{nm_m:02d} 매출)"
    except Exception:
        return "매월 10일경 전월 매출 공개"


def collect_global_ai_demand():
    now_kst = datetime.now(KST)
    existing = _read_existing()
    prev_tsmc_ym = str(((existing.get("tsmc") or {}).get("latestYm")) or "")
    prev_sig = str(existing.get("dataSig") or "")

    print("글로벌 AI 수요 지표(TSMC 월매출 + 빅테크 4사 CapEx) 수집 시작...")

    # 1. TSMC monthly revenue + SOX / MU / SK하이닉스 / TSM monthly closes
    tsmc_raw = _fetch_tsmc_monthly()
    sox_map = _fetch_yf_monthly("^SOX")
    mu_map = _fetch_yf_monthly("MU")
    tsm_map = _fetch_yf_monthly("TSM")
    hyn_map = _fetch_hynix_monthly()

    sorted_yms = sorted(ym for ym in tsmc_raw.keys() if ym >= "2018-01")
    tsmc_series = []
    for i, ym in enumerate(sorted_yms):
        rec = tsmc_raw[ym]
        rev = rec["revNtdB"]
        y, m = int(ym[:4]), int(ym[5:7])
        prev_yoy = tsmc_raw.get(f"{y - 1:04d}-{m:02d}")
        prev_mom = tsmc_raw.get(f"{y - 1:04d}-12" if m == 1 else f"{y:04d}-{m - 1:02d}")
        prev3 = tsmc_raw.get(sorted_yms[i - 3]) if i >= 3 else None

        # 3개월 이동합계 YoY (월별 일시 변동 제거한 추세선)
        rev3_yoy = None
        if i >= 2:
            cur3_yms = [sorted_yms[i - 2], sorted_yms[i - 1], ym]
            yoy3_yms = [f"{int(x[:4]) - 1:04d}-{x[5:7]}" for x in cur3_yms]
            if all(k in tsmc_raw for k in yoy3_yms):
                s_cur = sum(tsmc_raw[k]["revNtdB"] for k in cur3_yms)
                s_prv = sum(tsmc_raw[k]["revNtdB"] for k in yoy3_yms)
                rev3_yoy = _pct(s_cur, s_prv)

        tsmc_series.append({
            "ym": ym,
            "revNtdB": rev,
            "revYoY": _pct(rev, prev_yoy["revNtdB"] if prev_yoy else None),
            "revMoM": _pct(rev, prev_mom["revNtdB"] if prev_mom else None),
            "rev3mYoY": rev3_yoy,
            "rev3m": _pct(rev, prev3["revNtdB"] if prev3 else None),
            "announceDate": rec["announceDate"],
            "sox": sox_map.get(ym),
            "mu": mu_map.get(ym),
            "tsm": tsm_map.get(ym),
            "hynix": hyn_map.get(ym),
        })

    tsmc_lt = tsmc_series[-1] if tsmc_series else {}
    tsmc_prv = tsmc_series[-2] if len(tsmc_series) >= 2 else {}
    tsmc_peak = max((r for r in tsmc_series if r.get("revYoY") is not None), key=lambda r: r["revYoY"], default={})
    tsmc_rev_peak = max(tsmc_series, key=lambda r: r["revNtdB"], default={})
    print(
        f"  - [TSMC 월매출] {tsmc_series[0]['ym'] if tsmc_series else '-'} ~ {tsmc_lt.get('ym')} ({len(tsmc_series)}개월) · "
        f"NT${tsmc_lt.get('revNtdB')}B (YoY {tsmc_lt.get('revYoY')}% · 3M합 YoY {tsmc_lt.get('rev3mYoY')}%)"
    )

    # 2. Big Tech 4 Quarterly CapEx (SEC EDGAR)
    bt_maps = {}
    for sym, name, cik, tag in BIGTECH_CFG:
        try:
            bt_maps[sym] = _extract_sec_quarterly_capex(cik, tag)
            q_keys = sorted(bt_maps[sym].keys())
            print(f"  - [SEC {sym}] {len(q_keys)}분기 ({q_keys[0] if q_keys else '-'} ~ {q_keys[-1] if q_keys else '-'}) · 최신 ${bt_maps[sym].get(q_keys[-1]) if q_keys else '-'}B")
        except Exception as e:
            print(f"  [경고] SEC {sym} CapEx 수집 실패: {e}")
            bt_maps[sym] = {}

    # 4사 모두 확보된 캘린더 분기만 합산 (2019-Q1 ~ 최신 공통 분기)
    common_qs = sorted(
        set(bt_maps["MSFT"].keys())
        & set(bt_maps["GOOGL"].keys())
        & set(bt_maps["META"].keys())
        & set(bt_maps["AMZN"].keys())
    )
    all_q_map = {}
    capex_series = []
    for q in common_qs:
        msft = bt_maps["MSFT"][q]
        googl = bt_maps["GOOGL"][q]
        meta = bt_maps["META"][q]
        amzn = bt_maps["AMZN"][q]
        tot = round(msft + googl + meta + amzn, 2)
        all_q_map[q] = tot
        if q < "2019-Q1":
            continue
        qy, qn = int(q[:4]), int(q[-1])
        prev_yoy_tot = all_q_map.get(f"{qy - 1}-Q{qn}")
        prev_q_key = f"{qy - 1}-Q4" if qn == 1 else f"{qy}-Q{qn - 1}"
        prev_qoq_tot = all_q_map.get(prev_q_key)
        # TTM (최근 4분기 합산)
        ttm_keys = []
        cy, cn = qy, qn
        for _ in range(4):
            ttm_keys.append(f"{cy}-Q{cn}")
            cn -= 1
            if cn == 0:
                cn = 4
                cy -= 1
        ttm = round(sum(all_q_map[k] for k in ttm_keys), 2) if all(k in all_q_map for k in ttm_keys) else None
        capex_series.append({
            "q": q,
            "msft": msft,
            "googl": googl,
            "meta": meta,
            "amzn": amzn,
            "totalB": tot,
            "yoy": _pct(tot, prev_yoy_tot),
            "qoq": _pct(tot, prev_qoq_tot),
            "ttmB": ttm,
        })

    cx_lt = capex_series[-1] if capex_series else {}
    cx_prv = capex_series[-2] if len(capex_series) >= 2 else {}
    print(
        f"  - [빅테크 4사 CapEx] {capex_series[0]['q'] if capex_series else '-'} ~ {cx_lt.get('q')} ({len(capex_series)}분기) · "
        f"합계 ${cx_lt.get('totalB')}B (YoY {cx_lt.get('yoy')}% · TTM ${cx_lt.get('ttmB')}B)"
    )

    # 종합 진단 문구 (글로벌 AI 칩 수요 vs 한국 메모리 괴리 판별)
    tsmc_yoy = tsmc_lt.get("revYoY")
    tsmc_3yoy = tsmc_lt.get("rev3mYoY")
    cx_yoy = cx_lt.get("yoy")
    if (tsmc_yoy is not None and tsmc_yoy >= 20) and (cx_yoy is not None and cx_yoy >= 30):
        ai_verdict = "🔥 글로벌 AI 칩·설비투자 수요 초강세 지속"
        ai_tone = "up"
        ai_desc = f"TSMC 매출 YoY {tsmc_yoy:+.1f}% · 빅테크 4사 CapEx YoY {cx_yoy:+.1f}%로 AI 인프라 수요 자체는 견조합니다. 한국 메모리 주가가 약하다면 수요 붕괴보다 단기 수급·현물가 조정 요인 비중이 큽니다."
    elif (tsmc_yoy is not None and tsmc_yoy >= 10) or (cx_yoy is not None and cx_yoy >= 15):
        ai_verdict = "🟢 글로벌 AI 수요 확장 유지 (속도 점검 구간)"
        ai_tone = "recover"
        ai_desc = f"TSMC 매출 YoY {tsmc_yoy if tsmc_yoy is not None else '-'}% · 빅테크 CapEx YoY {cx_yoy if cx_yoy is not None else '-'}%로 성장세는 유지 중이나 증가율 피크아웃 여부를 주시해야 합니다."
    else:
        ai_verdict = "⚠️ 글로벌 AI 수요 둔화 경계"
        ai_tone = "warn"
        ai_desc = "TSMC 매출 증가율과 빅테크 설비투자 모멘텀이 동반 둔화 구간입니다."

    sig_src = {
        "tsmcYm": tsmc_lt.get("ym"),
        "tsmcRev": tsmc_lt.get("revNtdB"),
        "capexQ": cx_lt.get("q"),
        "capexTot": cx_lt.get("totalB"),
    }
    data_sig = hashlib.sha256(json.dumps(sig_src, sort_keys=True).encode("utf-8")).hexdigest()[:16]
    changed = (data_sig != prev_sig)
    new_tsmc_month = bool(prev_tsmc_ym and tsmc_lt.get("ym") and str(tsmc_lt["ym"]) > prev_tsmc_ym)

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "diagnosis": {"label": ai_verdict, "tone": ai_tone, "desc": ai_desc},
        "tsmc": {
            "source": "TSMC 월별 매출 (FinMind / TWSE 2330 · 매월 10일경 발표)",
            "startYm": tsmc_series[0]["ym"] if tsmc_series else "",
            "latestYm": tsmc_lt.get("ym") or "",
            "nextReleaseHint": _next_tsmc_release_hint(tsmc_lt.get("ym")),
            "summary": {
                "latestYm": tsmc_lt.get("ym") or "",
                "announceDate": tsmc_lt.get("announceDate") or "",
                "revNtdB": tsmc_lt.get("revNtdB"),
                "revYoY": tsmc_lt.get("revYoY"),
                "revMoM": tsmc_lt.get("revMoM"),
                "rev3mYoY": tsmc_lt.get("rev3mYoY"),
                "prevRevYoY": tsmc_prv.get("revYoY"),
                "yoyPeak": {"ym": tsmc_peak.get("ym"), "val": tsmc_peak.get("revYoY")},
                "revPeak": {"ym": tsmc_rev_peak.get("ym"), "val": tsmc_rev_peak.get("revNtdB")},
                "sox": tsmc_lt.get("sox"),
                "mu": tsmc_lt.get("mu"),
                "hynix": tsmc_lt.get("hynix"),
            },
            "series": tsmc_series,
        },
        "bigTechCapex": {
            "source": "미국 SEC EDGAR 공식 XBRL (10-Q/10-K · MSFT·GOOGL·META·AMZN)",
            "startQ": capex_series[0]["q"] if capex_series else "",
            "latestQ": cx_lt.get("q") or "",
            "summary": {
                "latestQ": cx_lt.get("q") or "",
                "totalB": cx_lt.get("totalB"),
                "yoy": cx_lt.get("yoy"),
                "qoq": cx_lt.get("qoq"),
                "prevYoY": cx_prv.get("yoy"),
                "ttmB": cx_lt.get("ttmB"),
                "msft": cx_lt.get("msft"),
                "googl": cx_lt.get("googl"),
                "meta": cx_lt.get("meta"),
                "amzn": cx_lt.get("amzn"),
            },
            "series": capex_series,
        },
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"★ 저장 완료: {OUT_JSON}")
    print(f"GLOBAL_AI_CHANGED={'1' if changed else '0'}")
    print(f"TSMC_NEW_MONTH={'1' if new_tsmc_month else '0'}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    collect_global_ai_demand()
    if not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
