# -*- coding: utf-8 -*-
"""
관세청 기판(패키지기판·MLB/PCB·CCL) 수출액·수출단가·P×Q 사이클 & 시차 0일 선행 보드 수집기
====================================================================================================
- 출처 1 (월간 확정치): 공공데이터포털 관세청_품목별 수출입실적(GW) Open API
  (https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList)
  * HS 8534002000 (패키지기판 · FC-BGA/FC-CSP/BGA/COF): 수출액($M) · 수출단가($/kg) · 중량(kg)
  * HS 8534009000 (고다층 AI서버 MLB · HDI · 일반 PCB): 수출액($M) · 수출단가($/kg) · 중량(kg)
  * HS 8534001000 (수동소자 내장 기판 · PCB 합계 포함)
  * HS 7410211000 (동박적층판 CCL · 기판 핵심 선행 원재료): 수출액($M) · 수출단가($/kg) · 중량(kg)
  * HS 8532240000 (MLCC · 삼성전기 동반 참고 지표): 수출액($M) · 수출단가($/kg) · 중량(kg)
- 출처 2 (시차 0일 선행 보드):
  * 국내 기판 5대장 월봉 종가 & 외국인/기관 20일 누적 수급 (네이버 금융 API)
    - 삼성전기(009150 · FC-BGA/MLCC), 이수페타시스(007660 · AI MLB), 심텍(222800 · 메모리 기판),
      대덕전자(353200 · FC-BGA/MLB), 두산(000150 · CCL 전자BG)
  * 글로벌 기판 선행 피어 1년 일봉 상대강도 (Yahoo Finance)
    - 이비덴(4062.T), 유니마이크론(3037.TW), 난야PCB(8046.TW), 킨서스(3189.TW), TTM(TTMI)
  * 12F 영업이익 추정치 리비전 & 밸류에이션 (op_estimate_history.json · kr_stock_valuations.json)
- 증분 캐싱: 확정된 과거 연도(2018~전전년)는 customs_substrate_export.json 캐시 재사용,
  매일 실행 시 최근 1~2개 연도만 관세청 API 조회 + 시차 0일 선행 보드 실시간 갱신.

사용법:
    python customs_substrate_export.py              # 수집 + index.html 재빌드
    python customs_substrate_export.py --no-build   # 수집만 (JSON 저장)
    python customs_substrate_export.py --full       # 2018년부터 전 기간 관세청 재수집
"""

import concurrent.futures
import hashlib
import json
import os
import subprocess
import sys
import time
import urllib.parse
import xml.etree.ElementTree as ET
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(HERE, ".env")
OUT_JSON = os.path.join(HERE, "customs_substrate_export.json")
KST = timezone(timedelta(hours=9))

API_URL = "https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList"
HS_PCB_PARENT = "8534"
HS_PKG = "8534002000"      # 반도체 패키지기판 (FC-BGA · FC-CSP · BGA · COF)
HS_MLB = "8534009000"      # 기타 인쇄회로 (고다층 AI서버 MLB · HDI · 일반 PCB)
HS_PAS = "8534001000"      # 수동소자 형성 기판 (보조)
HS_CCL_PARENT = "741021"
HS_CCL = "7410211000"      # 인쇄회로판 제조용 동박적층판 (CCL)
HS_MLCC_PARENT = "853224"
HS_MLCC = "8532240000"     # 다층 세라믹 축전기 (MLCC 참고)

START_YEAR = 2018

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    )
}

KR_SUBSTRATE_STOCKS = [
    {"code": "009150", "key": "semco", "name": "삼성전기", "role": "FC-BGA · MLCC", "hs": "8534002000 · 853224", "yf": "009150.KS", "color": "#7c3aed"},
    {"code": "007660", "key": "isupetasys", "name": "이수페타시스", "role": "AI 고다층 MLB", "hs": "8534009000", "yf": "007660.KS", "color": "#dc2626"},
    {"code": "222800", "key": "simmtech", "name": "심텍", "role": "메모리 패키지기판", "hs": "8534002000", "yf": "222800.KQ", "color": "#0284c7"},
    {"code": "353200", "key": "daeduck", "name": "대덕전자", "role": "FC-BGA · MLB", "hs": "8534002000 · 8534009000", "yf": "353200.KS", "color": "#0d9488"},
    {"code": "000150", "key": "doosan", "name": "두산", "role": "AI CCL (전자BG)", "hs": "7410211000", "yf": "000150.KS", "color": "#d97706"},
]


def _load_api_key(env_path=ENV_PATH):
    val = (os.environ.get("DATA_GO_KR_API_KEY") or "").strip()
    if val:
        return val
    if os.path.isfile(env_path):
        try:
            with open(env_path, "r", encoding="utf-8-sig") as f:
                for raw in f:
                    line = raw.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    k, v = line.split("=", 1)
                    if k.strip() == "DATA_GO_KR_API_KEY":
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return ""


def _read_json(path):
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _parse_num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("%", "").replace("+", "").strip()
    try:
        return float(s)
    except Exception:
        return 0.0


def _pct_chg(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur - prev) / prev * 100.0, 1)


def _next_release_hint(latest_ym):
    if not latest_ym or "-" not in latest_ym:
        return "매월 15일경 전월 확정치 공개"
    try:
        y, m = int(latest_ym[:4]), int(latest_ym[5:7])
        nm_y, nm_m = (y + 1, 1) if m == 12 else (y, m + 1)
        rel_y, rel_m = (nm_y + 1, 1) if nm_m == 12 else (nm_y, nm_m + 1)
        return f"{rel_y}-{rel_m:02d}-15경 ({nm_y}-{nm_m:02d} 확정치)"
    except Exception:
        return "매월 15일경 전월 확정치 공개"


def _pq_phase(q_yoy, p_yoy):
    if q_yoy is None or p_yoy is None:
        return {"code": "unknown", "label": "데이터 산출", "tone": "neutral", "desc": ""}
    if q_yoy > 0 and p_yoy <= 0:
        return {
            "code": "recover",
            "label": "🟢 바닥 선행 (Q↑·P↓)",
            "tone": "recover",
            "desc": "단가는 바닥이나 수출 중량(물량) 먼저 반등 — 기판주 선행 강세 구간",
        }
    if q_yoy > 0 and p_yoy > 0:
        return {
            "code": "expand",
            "label": "🔥 슈퍼사이클 (Q↑·P↑)",
            "tone": "up",
            "desc": "물량과 kg당 수출단가가 동반 상승 — 고부가 믹스·실적 폭발 국면",
        }
    if q_yoy <= 0 and p_yoy > 0:
        return {
            "code": "slowdown",
            "label": "⚠️ 고점 경계 (Q↓·P↑)",
            "tone": "warn",
            "desc": "단가는 높게 유지되나 물량 역성장 — 실적 피크아웃 경계 구간",
        }
    return {
        "code": "contract",
        "label": "🔵 침체·조정 (Q↓·P↓)",
        "tone": "down",
        "desc": "물량과 단가가 동반 위축되는 조정 국면",
    }


def _fetch_customs_group_year(encoded_key, hs_parent, year, retries=3):
    """관세청 품목별 수출입실적 API에서 특정 hsSgn의 연도별 월간 수출액/중량 수집."""
    strt = f"{year}01"
    end = f"{year}12"
    url = (
        f"{API_URL}?serviceKey={encoded_key}"
        f"&strtYymm={strt}&endYymm={end}&hsSgn={hs_parent}"
    )
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, timeout=25)
            r.raise_for_status()
            txt = r.text.strip()
            if not txt.startswith("<"):
                raise RuntimeError(f"Non-XML response: {txt[:160]}")
            root = ET.fromstring(txt)
            rc = (root.findtext(".//resultCode") or root.findtext(".//returnReasonCode") or "").strip()
            rm = (root.findtext(".//resultMsg") or root.findtext(".//errMsg") or "").strip()
            if rc and rc not in ("00", "0", "000"):
                raise RuntimeError(f"API error rc={rc} msg={rm}")
            by_ym = {}
            for it in root.findall(".//item"):
                yr_raw = (it.findtext("year") or "").strip()
                if not yr_raw or yr_raw == "총계" or "." not in yr_raw:
                    continue
                parts = yr_raw.split(".")
                if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                    continue
                ym = f"{int(parts[0]):04d}-{int(parts[1]):02d}"
                hs = (it.findtext("hsCode") or "").strip()
                try:
                    exp_dlr = float(it.findtext("expDlr") or 0)
                    exp_wgt = float(it.findtext("expWgt") or 0)
                except Exception:
                    continue
                rec = by_ym.setdefault(ym, {})
                slot = rec.setdefault(hs, [0.0, 0.0])
                slot[0] += exp_dlr
                slot[1] += exp_wgt
            return by_ym
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"{year}년 관세청 HS {hs_parent} 조회 실패: {last_err}")


def _fetch_year_all(encoded_key, year):
    """한 연도의 PCB(8534) + CCL(741021) + MLCC(853224) 병렬 조회 후 월별 레코드 병합."""
    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as ex:
        f_pcb = ex.submit(_fetch_customs_group_year, encoded_key, HS_PCB_PARENT, year)
        f_ccl = ex.submit(_fetch_customs_group_year, encoded_key, HS_CCL_PARENT, year)
        f_mlcc = ex.submit(_fetch_customs_group_year, encoded_key, HS_MLCC_PARENT, year)
        pcb_m = f_pcb.result()
        ccl_m = f_ccl.result()
        mlcc_m = f_mlcc.result()

    all_yms = sorted(set(pcb_m.keys()) | set(ccl_m.keys()) | set(mlcc_m.keys()))
    out = {}
    for ym in all_yms:
        pm = pcb_m.get(ym) or {}
        cm = ccl_m.get(ym) or {}
        mm = mlcc_m.get(ym) or {}

        pkg_u, pkg_w = pm.get(HS_PKG, [0.0, 0.0])
        mlb_u, mlb_w = pm.get(HS_MLB, [0.0, 0.0])
        pas_u, pas_w = pm.get(HS_PAS, [0.0, 0.0])
        ccl_u, ccl_w = cm.get(HS_CCL, [0.0, 0.0])
        mlcc_u, mlcc_w = mm.get(HS_MLCC, [0.0, 0.0])

        if pkg_u > 0 or mlb_u > 0 or ccl_u > 0:
            out[ym] = {
                "ym": ym,
                "pkgUsd": pkg_u, "pkgWgt": pkg_w,
                "mlbUsd": mlb_u, "mlbWgt": mlb_w,
                "pasUsd": pas_u, "pasWgt": pas_w,
                "cclUsd": ccl_u, "cclWgt": ccl_w,
                "mlccUsd": mlcc_u, "mlccWgt": mlcc_w,
            }
    return out


def _fetch_naver_monthly(code):
    """네이버 금융 월봉 차트에서 국내 종목 월말 종가(수정주가) 수집 ({YYYY-MM: close})."""
    out = {}
    try:
        url = f"https://fchart.stock.naver.com/sise.nhn?symbol={code}&timeframe=month&count=150&requestType=0"
        r = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        root = ET.fromstring(r.text)
        for it in root.findall(".//item"):
            parts = (it.attrib.get("data") or "").split("|")
            if len(parts) >= 5 and len(parts[0]) >= 6 and parts[0][:6].isdigit():
                ym = f"{parts[0][:4]}-{parts[0][4:6]}"
                try:
                    close = int(float(parts[4]))
                    if close > 0:
                        out[ym] = close
                except Exception:
                    pass
    except Exception as e:
        print(f"  [경고] 네이버 {code} 월봉 조회 실패: {e}")
    return out


def _fetch_naver_trend(code, name, pages=4, page_size=60):
    """네이버 모바일 API에서 일별 종가·외국인/기관 순매수(억원)·외국인 보유비중 수집."""
    raw_rows = {}
    cursor_bd = ""
    for pg in range(1, pages + 1):
        url = (
            f"https://m.stock.naver.com/api/stock/{code}/trend?pageSize={page_size}&bizdate={cursor_bd}"
            if cursor_bd
            else f"https://m.stock.naver.com/api/stock/{code}/trend?pageSize={page_size}&page=1"
        )
        try:
            r = requests.get(url, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                break
            arr = r.json()
            if not isinstance(arr, list) or not arr:
                break
            oldest_bd = ""
            for it in arr:
                bd = str(it.get("bizdate") or "").strip()
                if len(bd) != 8 or not bd.isdigit():
                    continue
                oldest_bd = bd
                d_str = f"{bd[:4]}-{bd[4:6]}-{bd[6:8]}"
                close = _parse_num(it.get("closePrice"))
                frg_q = _parse_num(it.get("foreignerPureBuyQuant"))
                inst_q = _parse_num(it.get("organPureBuyQuant"))
                hold_pct = _parse_num(it.get("foreignerHoldRatio"))
                frg_amt = round(frg_q * close / 1e8, 1) if close > 0 else 0.0
                inst_amt = round(inst_q * close / 1e8, 1) if close > 0 else 0.0
                raw_rows[d_str] = {
                    "d": d_str,
                    "close": int(round(close)),
                    "frgAmt": frg_amt,
                    "instAmt": inst_amt,
                    "holdPct": round(hold_pct, 2),
                }
            if not oldest_bd or oldest_bd == cursor_bd:
                break
            cursor_bd = oldest_bd
        except Exception as e:
            print(f"  [경고] {name}({code}) 네이버 수급 page={pg} 조회 오류: {e}")
            break

    dates = sorted(raw_rows.keys())
    daily = []
    for i, d_str in enumerate(dates):
        rec = dict(raw_rows[d_str])
        w20 = dates[max(0, i - 19): i + 1]
        w5 = dates[max(0, i - 4): i + 1]
        rec["frg20d"] = round(sum(raw_rows[k]["frgAmt"] for k in w20), 1)
        rec["inst20d"] = round(sum(raw_rows[k]["instAmt"] for k in w20), 1)
        rec["frg5d"] = round(sum(raw_rows[k]["frgAmt"] for k in w5), 1)
        daily.append(rec)

    daily = daily[-180:]
    summary = {}
    if daily:
        lt = daily[-1]
        prev20 = daily[-21] if len(daily) >= 21 else daily[0]
        prev5 = daily[-6] if len(daily) >= 6 else daily[0]
        frg20 = lt["frg20d"]
        frg5 = lt["frg5d"]
        hold_diff = round(lt["holdPct"] - prev20["holdPct"], 2)
        if frg20 > 500 and frg5 > 0:
            sig, tone = "🔥 외국인 강력 매집", "up"
        elif frg20 > 0 and frg5 > 0:
            sig, tone = "🟢 외국인 순매수 유입", "up"
        elif frg20 <= 0 and frg5 > 100:
            sig, tone = "🟢 단기 매수 전환 조짐", "recover"
        elif frg20 < -500 and frg5 < 0:
            sig, tone = "🔴 외국인 강한 이탈 지속", "down"
        elif frg20 < 0:
            sig, tone = "⚠️ 외국인 20일 순매도 우위", "warn"
        else:
            sig, tone = "🟡 수급 중립·관망", "neutral"

        summary = {
            "code": code,
            "name": name,
            "latestDate": lt["d"],
            "close": lt["close"],
            "ret20d": round((lt["close"] / prev20["close"] - 1) * 100, 1) if prev20["close"] > 0 else None,
            "ret5d": round((lt["close"] / prev5["close"] - 1) * 100, 1) if prev5["close"] > 0 else None,
            "frg1d": lt["frgAmt"],
            "frg5d": frg5,
            "frg20d": frg20,
            "inst20d": lt["inst20d"],
            "holdPct": lt["holdPct"],
            "holdPct20dDiff": hold_diff,
            "signal": sig,
            "tone": tone,
        }
    return {"code": code, "name": name, "summary": summary, "daily": daily}


def _fetch_yf_daily(symbol):
    """Yahoo Finance v8 차트 API에서 1년 일봉 종가({YYYY-MM-DD: close}) 수집."""
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range=1y&interval=1d"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code != 200:
            return {}
        res = ((r.json().get("chart") or {}).get("result") or [None])[0]
        if not res:
            return {}
        ts_list = res.get("timestamp") or []
        closes = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
        out = {}
        if symbol.endswith(".KS") or symbol.endswith(".KQ") or symbol.endswith(".T"):
            tz = KST
        elif symbol.endswith(".TW"):
            tz = timezone(timedelta(hours=8))
        else:
            tz = timezone(timedelta(hours=-5))
        for t, c in zip(ts_list, closes):
            if c is None or c <= 0:
                continue
            dt = datetime.fromtimestamp(int(t), tz=tz).strftime("%Y-%m-%d")
            out[dt] = round(float(c), 2)
        return out
    except Exception as e:
        print(f"  [경고] Yahoo {symbol} 조회 실패: {e}")
        return {}


def _build_global_substrate_peers():
    """글로벌 기판 선행 피어 (이비덴 · 대만 ABF 3사 · TTM) vs 국내 기판주 1년 일봉 상대강도."""
    syms = {
        "SEMCO": "009150.KS",
        "ISUPETASYS": "007660.KS",
        "SIMMTECH": "222800.KQ",
        "DAEDUCK": "353200.KS",
        "DOOSAN": "000150.KS",
        "IBIDEN": "4062.T",
        "UNIMICRON": "3037.TW",
        "NANYAPCB": "8046.TW",
        "KINSUS": "3189.TW",
        "TTMI": "TTMI",
    }
    raw = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
        futs = {k: ex.submit(_fetch_yf_daily, s) for k, s in syms.items()}
        for k, f in futs.items():
            raw[k] = f.result() or {}

    all_dates = sorted(set().union(*(d.keys() for d in raw.values() if d)))
    if not all_dates:
        return {"dates": [], "series": {}, "cards": [], "leadSignal": "데이터 대기", "leadTone": "neutral"}

    filled = {}
    for k in syms:
        dmap = raw.get(k) or {}
        arr = []
        last_v = None
        for dt in all_dates:
            if dt in dmap:
                last_v = dmap[dt]
            arr.append(last_v)
        filled[k] = arr

    req_keys = [k for k in ("SEMCO", "ISUPETASYS", "IBIDEN", "UNIMICRON", "NANYAPCB", "TTMI") if raw.get(k)]
    start_idx = 0
    for i in range(len(all_dates)):
        if all(filled[k][i] is not None for k in req_keys):
            start_idx = i
            break
    dates = all_dates[start_idx:]
    for k in list(filled.keys()):
        filled[k] = filled[k][start_idx:]

    # 대만 ABF 3대장 동일가중 지수 (유니마이크론 + 난야PCB + 킨서스, 시작=100)
    tw_keys = [k for k in ("UNIMICRON", "NANYAPCB", "KINSUS") if filled.get(k) and filled[k][0]]
    if tw_keys:
        tw_idx = []
        bases = {k: filled[k][0] for k in tw_keys}
        for i in range(len(dates)):
            vals = [filled[k][i] / bases[k] * 100.0 for k in tw_keys if filled[k][i]]
            tw_idx.append(round(sum(vals) / len(vals), 2) if vals else None)
        filled["TW_ABF"] = tw_idx

    # 국내 기판 4대장 동일가중 지수 (삼성전기 + 이수페타시스 + 심텍 + 대덕전자, 시작=100)
    kr_keys = [k for k in ("SEMCO", "ISUPETASYS", "SIMMTECH", "DAEDUCK") if filled.get(k) and filled[k][0]]
    if kr_keys:
        kr_idx = []
        bases = {k: filled[k][0] for k in kr_keys}
        for i in range(len(dates)):
            vals = [filled[k][i] / bases[k] * 100.0 for k in kr_keys if filled[k][i]]
            kr_idx.append(round(sum(vals) / len(vals), 2) if vals else None)
        filled["KR_PCB"] = kr_idx

    def _ret(arr, lookback):
        if not arr or len(arr) <= lookback or not arr[-1] or not arr[-1 - lookback]:
            return None
        return round((arr[-1] / arr[-1 - lookback] - 1) * 100.0, 1)

    kr_20 = _ret(filled.get("KR_PCB"), 20)
    card_defs = [
        ("SEMCO", "삼성전기", "009150", "원", "#7c3aed", "국내 FC-BGA"),
        ("ISUPETASYS", "이수페타시스", "007660", "원", "#dc2626", "국내 AI MLB"),
        ("SIMMTECH", "심텍", "222800", "원", "#0284c7", "메모리 기판"),
        ("DAEDUCK", "대덕전자", "353200", "원", "#0d9488", "FC-BGA·MLB"),
        ("IBIDEN", "이비덴 (일본)", "4062.T", "¥", "#2563eb", "글로벌 ABF 1위"),
        ("TW_ABF", "대만 ABF 3사", "TW_ABF", "pt", "#ea580c", "유니마이크론·난야·킨서스"),
        ("TTMI", "TTM Tech (미국)", "TTMI", "$", "#475569", "북미 AI MLB"),
        ("UNIMICRON", "유니마이크론 (대만)", "3037.TW", "NT$", "#f97316", "대만 ABF 1위"),
    ]
    cards = []
    for k, label, ticker, unit, color, role in card_defs:
        arr = filled.get(k) or []
        if not arr or arr[-1] is None:
            continue
        r5 = _ret(arr, 5)
        r20 = _ret(arr, 20)
        r60 = _ret(arr, 60)
        spread = round(r20 - kr_20, 1) if (k not in ("SEMCO", "ISUPETASYS", "SIMMTECH", "DAEDUCK") and r20 is not None and kr_20 is not None) else None
        cards.append({
            "key": k,
            "label": label,
            "ticker": ticker,
            "unit": unit,
            "color": color,
            "role": role,
            "latest": arr[-1],
            "ret5d": r5,
            "ret20d": r20,
            "ret60d": r60,
            "vsKr20d": spread,
        })

    # 글로벌 선행 피어 (이비덴 + 대만 ABF 3사 + TTMI) 20일 평균
    lead_20s = [c["ret20d"] for c in cards if c["key"] in ("IBIDEN", "TW_ABF", "TTMI") and c["ret20d"] is not None]
    lead_avg20 = round(sum(lead_20s) / len(lead_20s), 1) if lead_20s else None
    lead_spread = round(lead_avg20 - kr_20, 1) if (lead_avg20 is not None and kr_20 is not None) else None

    if lead_avg20 is None:
        lead_sig, lead_tone = "데이터 대기", "neutral"
    elif lead_avg20 >= 5 and (lead_spread is not None and lead_spread >= 4):
        lead_sig, lead_tone = f"🟢 글로벌 기판 피어 선행 강세 (20일 {lead_avg20:+.1f}% · 국내 대비 {lead_spread:+.1f}%p)", "up"
    elif lead_avg20 >= 3:
        lead_sig, lead_tone = f"🔥 글로벌 기판 동반 강세 (피어 3축 20일 {lead_avg20:+.1f}%)", "up"
    elif lead_avg20 <= -5:
        lead_sig, lead_tone = f"🔴 글로벌 기판 피어 동반 약세 (20일 {lead_avg20:+.1f}% · 하방 경계)", "down"
    elif lead_avg20 < 0 and (lead_spread is not None and lead_spread <= -4):
        lead_sig, lead_tone = f"⚠️ 글로벌 기판 피어 먼저 둔화 ({lead_avg20:+.1f}% · 국내 대비 {lead_spread:+.1f}%p)", "warn"
    else:
        lead_sig, lead_tone = f"🟡 글로벌 기판 피어 혼조·횡보 (20일 {lead_avg20:+.1f}%)", "neutral"

    keep_keys = [k for k in ("KR_PCB", "SEMCO", "ISUPETASYS", "SIMMTECH", "DAEDUCK", "IBIDEN", "TW_ABF", "TTMI") if k in filled]
    return {
        "latestDate": dates[-1] if dates else "",
        "dates": dates,
        "series": {k: filled[k] for k in keep_keys},
        "cards": cards,
        "krAvg20d": kr_20,
        "leadAvg20d": lead_avg20,
        "leadSpread20d": lead_spread,
        "leadSignal": lead_sig,
        "leadTone": lead_tone,
    }


def _build_consensus_section():
    op = _read_json(os.path.join(HERE, "op_estimate_history.json"))
    val = _read_json(os.path.join(HERE, "kr_stock_valuations.json"))
    op_stocks = op.get("stocks") or {}
    val_stocks = val.get("stocks") or {}

    out = {"quarter": op.get("quarter") or "", "items": []}
    for st in KR_SUBSTRATE_STOCKS:
        code, name, role = st["code"], st["name"], st["role"]
        oe = op_stocks.get(code) or {}
        ve = val_stocks.get(code) or {}
        hist = oe.get("history") or []
        total_pct = oe.get("totalPct")
        if total_pct is None and len(hist) >= 2 and hist[0].get("v") and hist[-1].get("v"):
            try:
                total_pct = round((float(hist[-1]["v"]) / float(hist[0]["v"]) - 1) * 100.0, 2)
            except Exception:
                total_pct = None
        up_cnt = int(oe.get("upCount") or 0)
        dn_cnt = int(oe.get("downCount") or 0)
        if (total_pct is not None and total_pct >= 1.0) or up_cnt >= dn_cnt + 2:
            rev_sig, rev_tone = "🟢 추정치 상향 추세", "up"
        elif (total_pct is not None and total_pct <= -1.0) or dn_cnt >= up_cnt + 2:
            rev_sig, rev_tone = "🔴 추정치 하향 전환", "down"
        elif hist or total_pct is not None:
            rev_sig, rev_tone = "🟡 추정치 횡보·정체", "warn"
        else:
            rev_sig, rev_tone = "⚪ 추정치 데이터 대기", "neutral"

        p = ve.get("p")
        tp = ve.get("tp")
        upside = round((tp / p - 1) * 100.0, 1) if (p and tp and p > 0) else None
        out["items"].append({
            "code": code,
            "name": name,
            "role": role,
            "hs": st.get("hs") or "",
            "mc": ve.get("mc") or "",
            "price": p,
            "targetPrice": tp,
            "upsidePct": upside,
            "per": ve.get("per"),
            "f12Per": ve.get("f12"),
            "pbr": ve.get("pbr"),
            "totalPct": total_pct,
            "upCount": up_cnt,
            "downCount": dn_cnt,
            "memo": oe.get("memo") or "",
            "history": [{"d": str(h.get("d") or "")[:10], "v": round(float(h.get("v") or 0), 1)} for h in hist[-20:]],
            "signal": rev_sig,
            "tone": rev_tone,
        })
    return out


def collect_customs_substrate(full_refresh=False):
    raw_key = _load_api_key()
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 설정되지 않아 관세청 기판 수출 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    prev_sig = str(existing.get("dataSig") or "")
    prev_latest_ym = str(existing.get("latestYm") or "")
    prev_change_at = str(existing.get("lastDataChangeAt") or "")

    # 기존 캐시 로드 (확정된 과거 연도는 재사용)
    month_map = {}
    if not full_refresh:
        for row in (existing.get("series") or []):
            if not isinstance(row, dict) or not row.get("ym"):
                continue
            ym = str(row["ym"])
            if row.get("pkgUsd") is not None and row.get("mlbUsd") is not None:
                month_map[ym] = {
                    "ym": ym,
                    "pkgUsd": float(row.get("pkgUsd") or 0),
                    "pkgWgt": float(row.get("pkgWgt") or 0),
                    "mlbUsd": float(row.get("mlbUsd") or 0),
                    "mlbWgt": float(row.get("mlbWgt") or 0),
                    "pasUsd": float(row.get("pasUsd") or 0),
                    "pasWgt": float(row.get("pasWgt") or 0),
                    "cclUsd": float(row.get("cclUsd") or 0),
                    "cclWgt": float(row.get("cclWgt") or 0),
                    "mlccUsd": float(row.get("mlccUsd") or 0),
                    "mlccWgt": float(row.get("mlccWgt") or 0),
                }

    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        cached_cnt = sum(1 for k in month_map if k.startswith(f"{y}-"))
        if full_refresh or y >= min_refresh_year or cached_cnt < 12:
            years_to_fetch.append(y)

    print(f"관세청 기판(패키지기판·MLB·CCL·MLCC) 수출·단가 수집 시작 (조회 연도: {years_to_fetch})...")
    for y in years_to_fetch:
        ym_data = _fetch_year_all(encoded_key, y)
        for ym, rec in ym_data.items():
            month_map[ym] = rec
        print(f"  - {y}년: {len(ym_data)}개월 수집 완료")
        if len(years_to_fetch) > 1:
            time.sleep(0.15)

    if not month_map:
        raise RuntimeError("수집된 월별 관세청 기판 수출 데이터가 없습니다.")

    # 국내 기판 5대장 월봉 종가 + 실시간 수급 + 글로벌 피어 병렬 수집
    print("  - 국내 기판 5대장 월봉·외국인 수급 & 글로벌 기판 피어 병렬 수집 중...")
    monthly_maps = {}
    supply_map = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=10) as ex:
        fut_m = {st["key"]: ex.submit(_fetch_naver_monthly, st["code"]) for st in KR_SUBSTRATE_STOCKS}
        fut_s = {st["code"]: ex.submit(_fetch_naver_trend, st["code"], st["name"]) for st in KR_SUBSTRATE_STOCKS}
        fut_peers = ex.submit(_build_global_substrate_peers)

        for k, f in fut_m.items():
            monthly_maps[k] = f.result() or {}
        for code, f in fut_s.items():
            supply_map[code] = f.result() or {"code": code, "summary": {}, "daily": []}
        peers = fut_peers.result() or {}

    stocks_current = {}
    for st in KR_SUBSTRATE_STOCKS:
        k = st["key"]
        mp = monthly_maps.get(k) or {}
        c_ym = sorted(mp.keys())[-1] if mp else ""
        stocks_current[k] = {
            "code": st["code"],
            "name": st["name"],
            "role": st["role"],
            "color": st["color"],
            "currentYm": c_ym,
            "currentPrice": mp.get(c_ym) if c_ym else None,
        }

    # 월별 시계열 및 파생 지표 계산
    sorted_yms = sorted(month_map.keys())
    series = []
    by_ym_out = {}
    for ym in sorted_yms:
        rec = month_map[ym]
        pkg_u, pkg_w = rec["pkgUsd"], rec["pkgWgt"]
        mlb_u, mlb_w = rec["mlbUsd"], rec["mlbWgt"]
        pas_u, pas_w = rec["pasUsd"], rec["pasWgt"]
        ccl_u, ccl_w = rec["cclUsd"], rec["cclWgt"]
        mlcc_u, mlcc_w = rec["mlccUsd"], rec["mlccWgt"]

        pcb_u = pkg_u + mlb_u + pas_u
        pcb_w = pkg_w + mlb_w + pas_w

        row = {
            "ym": ym,
            "pkgM": round(pkg_u / 1e6, 1),
            "mlbM": round(mlb_u / 1e6, 1),
            "pcbM": round(pcb_u / 1e6, 1),
            "cclM": round(ccl_u / 1e6, 1),
            "mlccM": round(mlcc_u / 1e6, 1),
            "pkgAsp": round(pkg_u / pkg_w, 1) if pkg_w > 0 else None,
            "mlbAsp": round(mlb_u / mlb_w, 1) if mlb_w > 0 else None,
            "pcbAsp": round(pcb_u / pcb_w, 1) if pcb_w > 0 else None,
            "cclAsp": round(ccl_u / ccl_w, 1) if ccl_w > 0 else None,
            "mlccAsp": round(mlcc_u / mlcc_w, 1) if mlcc_w > 0 else None,
            "pkgUsd": int(round(pkg_u)), "pkgWgt": int(round(pkg_w)),
            "mlbUsd": int(round(mlb_u)), "mlbWgt": int(round(mlb_w)),
            "pasUsd": int(round(pas_u)), "pasWgt": int(round(pas_w)),
            "pcbWgt": int(round(pcb_w)),
            "cclUsd": int(round(ccl_u)), "cclWgt": int(round(ccl_w)),
            "mlccUsd": int(round(mlcc_u)), "mlccWgt": int(round(mlcc_w)),
            "semco": monthly_maps.get("semco", {}).get(ym),
            "isupetasys": monthly_maps.get("isupetasys", {}).get(ym),
            "simmtech": monthly_maps.get("simmtech", {}).get(ym),
            "daeduck": monthly_maps.get("daeduck", {}).get(ym),
            "doosan": monthly_maps.get("doosan", {}).get(ym),
        }
        series.append(row)
        by_ym_out[ym] = row

    # MoM / YoY / 3M 모멘텀 계산
    for i, row in enumerate(series):
        ym = row["ym"]
        y, m = int(ym[:4]), int(ym[5:7])
        prev_row = series[i - 1] if i > 0 else None
        prev3_row = series[i - 3] if i >= 3 else None
        yoy_row = by_ym_out.get(f"{y - 1:04d}-{m:02d}")

        for pfx in ("pkg", "mlb", "pcb", "ccl", "mlcc"):
            row[f"{pfx}MoM"] = _pct_chg(row[f"{pfx}M"], prev_row[f"{pfx}M"] if prev_row else None)
            row[f"{pfx}YoY"] = _pct_chg(row[f"{pfx}M"], yoy_row[f"{pfx}M"] if yoy_row else None)
            row[f"{pfx}AspMoM"] = _pct_chg(row[f"{pfx}Asp"], prev_row[f"{pfx}Asp"] if prev_row else None)
            row[f"{pfx}AspYoY"] = _pct_chg(row[f"{pfx}Asp"], yoy_row[f"{pfx}Asp"] if yoy_row else None)
            row[f"{pfx}Asp3m"] = _pct_chg(row[f"{pfx}Asp"], prev3_row[f"{pfx}Asp"] if prev3_row else None)
            row[f"{pfx}WgtYoY"] = _pct_chg(row[f"{pfx}Wgt"], yoy_row[f"{pfx}Wgt"] if yoy_row else None)

        for st in KR_SUBSTRATE_STOCKS:
            sk = st["key"]
            row[f"{sk}MoM"] = _pct_chg(row[sk], prev_row[sk] if prev_row else None)
            row[f"{sk}YoY"] = _pct_chg(row[sk], yoy_row[sk] if yoy_row else None)

    latest = series[-1]
    prev_m = series[-2] if len(series) >= 2 else None

    def _peak_of(field):
        cands = [r for r in series if r.get(field) is not None]
        if not cands:
            return {"ym": "", "val": None}
        pk = max(cands, key=lambda r: r[field])
        return {"ym": pk["ym"], "val": pk[field]}

    pkg_phase = _pq_phase(latest.get("pkgWgtYoY"), latest.get("pkgAspYoY"))
    mlb_phase = _pq_phase(latest.get("mlbWgtYoY"), latest.get("mlbAspYoY"))
    ccl_phase = _pq_phase(latest.get("cclWgtYoY"), latest.get("cclAspYoY"))
    pcb_phase = _pq_phase(latest.get("pcbWgtYoY"), latest.get("pcbAspYoY"))

    consensus = _build_consensus_section()

    # 외국인 수급 5대장 합산 20일
    frg20_total = round(sum((supply_map[c].get("summary") or {}).get("frg20d") or 0 for c in supply_map), 1)
    frg5_total = round(sum((supply_map[c].get("summary") or {}).get("frg5d") or 0 for c in supply_map), 1)
    if frg20_total > 1000 and frg5_total > 0:
        sup_ov_sig, sup_ov_tone = f"🔥 외국인 기판 5대장 순매수 ({frg20_total:+,.0f}억)", "up"
    elif frg20_total > 0:
        sup_ov_sig, sup_ov_tone = f"🟢 외국인 20일 순매수 우위 ({frg20_total:+,.0f}억)", "up"
    elif frg20_total <= 0 and frg5_total > 300:
        sup_ov_sig, sup_ov_tone = f"🟢 단기 매수 전환 조짐 (5일 {frg5_total:+,.0f}억)", "recover"
    elif frg20_total < -1000 and frg5_total < 0:
        sup_ov_sig, sup_ov_tone = f"🔴 외국인 5대장 순매도 지속 ({frg20_total:+,.0f}억)", "down"
    else:
        sup_ov_sig, sup_ov_tone = f"⚠️ 외국인 수급 혼조·약세 ({frg20_total:+,.0f}억)", "warn"

    pillars = [
        {"name": "패키지기판 P×Q (8534002000)", "signal": pkg_phase["label"], "tone": pkg_phase["tone"]},
        {"name": "고다층 MLB P×Q (8534009000)", "signal": mlb_phase["label"], "tone": mlb_phase["tone"]},
        {"name": "선행 원재료 CCL (7410211000)", "signal": ccl_phase["label"], "tone": ccl_phase["tone"]},
        {"name": "글로벌 기판 피어 (이비덴·대만ABF·TTM)", "signal": peers.get("leadSignal") or "-", "tone": peers.get("leadTone") or "neutral"},
        {"name": "국내 기판 5대장 외국인 20일 수급", "signal": sup_ov_sig, "tone": sup_ov_tone},
    ]
    bull_cnt = sum(1 for p in pillars if p["tone"] in ("up", "recover"))
    bear_cnt = sum(1 for p in pillars if p["tone"] in ("down", "warn"))
    if bull_cnt >= 4:
        ov_label, ov_tone = f"🔥 기판 업황 강세 우위 ({bull_cnt}/5 긍정)", "up"
    elif bull_cnt >= 3 and bear_cnt <= 1:
        ov_label, ov_tone = f"🟢 기판 사이클 확장·개선 ({bull_cnt}/5 긍정)", "up"
    elif bear_cnt >= 4:
        ov_label, ov_tone = f"🔴 기판 업황 둔화·경계 ({bear_cnt}/5 경계)", "down"
    elif bear_cnt > bull_cnt:
        ov_label, ov_tone = f"⚠️ 신중·선별 대응 (경계 {bear_cnt} · 긍정 {bull_cnt})", "warn"
    else:
        ov_label, ov_tone = f"🟡 품목별 차별화 장세 (긍정 {bull_cnt} · 경계 {bear_cnt})", "neutral"

    sig_payload = {
        "latestYm": latest["ym"],
        "count": len(series),
        "tail": [
            [r["ym"], r["pkgM"], r["mlbM"], r["cclM"], r["pkgAsp"], r["mlbAsp"], r["cclAsp"]]
            for r in series[-3:]
        ],
    }
    data_sig = hashlib.sha256(
        json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")
    ).hexdigest()[:16]

    now_str = now_kst.strftime("%Y-%m-%d %H:%M KST")
    changed = (data_sig != prev_sig)
    new_month = bool(prev_latest_ym and latest["ym"] > prev_latest_ym)
    last_change_at = now_str if (changed or not prev_change_at) else prev_change_at

    out = {
        "updatedAt": now_str,
        "lastDataChangeAt": last_change_at,
        "dataSig": data_sig,
        "latestYm": latest["ym"],
        "startYm": series[0]["ym"],
        "monthCount": len(series),
        "source": "관세청 품목별 수출입실적(GW) · 네이버 금융 · Yahoo Finance",
        "hsMapping": {
            "pkg": {"code": HS_PKG, "label": "반도체 패키지기판 (FC-BGA · FC-CSP · BGA · COF)"},
            "mlb": {"code": HS_MLB, "label": "고다층 MLB · AI서버 기판 · HDI · 일반 PCB"},
            "ccl": {"code": HS_CCL, "label": "동박적층판 CCL (기판 핵심 선행 원재료)"},
            "mlcc": {"code": HS_MLCC, "label": "MLCC 다층 세라믹 축전기 (참고)"},
        },
        "overall": {
            "label": ov_label,
            "tone": ov_tone,
            "bullCount": bull_cnt,
            "bearCount": bear_cnt,
            "pillars": pillars,
        },
        "summary": {
            "latestYm": latest["ym"],
            "prevYm": prev_m["ym"] if prev_m else "",
            "pcbM": latest["pcbM"],
            "pkgM": latest["pkgM"],
            "mlbM": latest["mlbM"],
            "cclM": latest["cclM"],
            "mlccM": latest["mlccM"],
            "pcbAsp": latest["pcbAsp"],
            "pkgAsp": latest["pkgAsp"],
            "mlbAsp": latest["mlbAsp"],
            "cclAsp": latest["cclAsp"],
            "mlccAsp": latest["mlccAsp"],
            "pcbMoM": latest["pcbMoM"],
            "pkgMoM": latest["pkgMoM"],
            "mlbMoM": latest["mlbMoM"],
            "cclMoM": latest["cclMoM"],
            "pcbYoY": latest["pcbYoY"],
            "pkgYoY": latest["pkgYoY"],
            "mlbYoY": latest["mlbYoY"],
            "cclYoY": latest["cclYoY"],
            "mlccYoY": latest["mlccYoY"],
            "pkgAspMoM": latest["pkgAspMoM"],
            "mlbAspMoM": latest["mlbAspMoM"],
            "cclAspMoM": latest["cclAspMoM"],
            "pkgAspYoY": latest["pkgAspYoY"],
            "mlbAspYoY": latest["mlbAspYoY"],
            "cclAspYoY": latest["cclAspYoY"],
            "mlccAspYoY": latest["mlccAspYoY"],
            "pkgAsp3m": latest["pkgAsp3m"],
            "mlbAsp3m": latest["mlbAsp3m"],
            "cclAsp3m": latest["cclAsp3m"],
            "pkgWgtYoY": latest["pkgWgtYoY"],
            "mlbWgtYoY": latest["mlbWgtYoY"],
            "cclWgtYoY": latest["cclWgtYoY"],
            "pcbWgtYoY": latest["pcbWgtYoY"],
            "phases": {
                "pkg": pkg_phase,
                "mlb": mlb_phase,
                "ccl": ccl_phase,
                "pcb": pcb_phase,
            },
            "peaks": {
                "pcbM": _peak_of("pcbM"),
                "pkgAsp": _peak_of("pkgAsp"),
                "mlbAsp": _peak_of("mlbAsp"),
                "cclM": _peak_of("cclM"),
                "cclAsp": _peak_of("cclAsp"),
            },
            "stocksCurrent": stocks_current,
            "nextReleaseHint": _next_release_hint(latest["ym"]),
        },
        "series": series,
        "leading": {
            "supply": supply_map,
            "frg20Total": frg20_total,
            "frg5Total": frg5_total,
            "supplySignal": sup_ov_sig,
            "supplyTone": sup_ov_tone,
            "globalPeers": peers,
            "consensus": consensus,
        },
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(
        f"★ 저장 완료: {OUT_JSON} ({series[0]['ym']} ~ {latest['ym']}, {len(series)}개월, {os.path.getsize(OUT_JSON):,} bytes)\n"
        f"   최신({latest['ym']}): PCB 총 ${latest['pcbM']:.1f}M "
        f"(패키지 ${latest['pkgM']:.1f}M · ${latest['pkgAsp']}/kg / MLB ${latest['mlbM']:.1f}M · ${latest['mlbAsp']}/kg)\n"
        f"   선행원재료 CCL: ${latest['cclM']:.1f}M · ${latest['cclAsp']}/kg (YoY {latest['cclYoY']}%)\n"
        f"   종합 판정: {ov_label} | 글로벌 피어: {peers.get('leadSignal')}"
    )
    print(f"CUSTOMS_SUB_CHANGED={'1' if changed else '0'}")
    print(f"CUSTOMS_SUB_NEW_MONTH={'1' if new_month else '0'}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_customs_substrate(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
