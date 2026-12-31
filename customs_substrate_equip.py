# -*- coding: utf-8 -*-
"""
관세청 기판 장비(레이저 드릴·TGV·PCB 공정·광학검사 AOI) 수출·수입·단가·P×Q 사이클 & 선행 보드 수집기
====================================================================================================
- 출처 1 (월간 확정치): 공공데이터포털 관세청_품목별 수출입실적(GW) Open API
  (https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList)
  * HS 8456111000 (인쇄회로용 레이저 가공기계 · 레이저 드릴러/TGV): 수출액($M)·단가($/kg)·수입액($M)
  * HS 8479892010 (인쇄회로조립품 전용 제조기계 · PCB 공정/습식/실장): 수출액($M)·단가($/kg)·수입액($M)
  * HS 9031499000 (광학식 검사·측정기기 · FC-BGA AOI/3D SPI): 수출액($M)·단가($/kg)·수입액($M)
  * 핵심 기판장비 합계(CORE = 8456111000 + 8479892010) 수출/수입 및 3개월 이동합 YoY (장비 월별 변동성 보정)
- 출처 2 (시차 0일 선행 보드):
  * 국내 기판장비 6대장 월봉 종가 & 외국인/기관 20일 누적 수급 (네이버 금융 API)
    - 이오테크닉스(039030 · 레이저 드릴러), 필옵틱스(161580 · 유리기판 TGV),
      기가비스(420770 · FC-BGA AOI/AOR), 태성(323280 · PCB 습식/유리기판 식각),
      인텍플러스(064290 · FC-BGA 외관검사), 고영(098460 · 3D PCB/SMT 검사)
  * 글로벌 기판장비 선행 피어 1년 일봉 상대강도 (Yahoo Finance)
    - MKS Instruments(MKSI · Atotech/ESI), KLA(KLAC · Orbotech), Camtek(CAMT),
      Ushio(6925.T · 기판 노광기), LPKF(LPK.DE · TGV 레이저),
      대만 PCB 장비 2사(Machvision 3563.TW · C Sun 2467.TW)
  * 12F 영업이익 추정치 리비전 & 밸류에이션 (op_estimate_history.json · kr_stock_valuations.json)
- 증분 캐싱: 확정된 과거 연도(2018~전전년)는 customs_substrate_equip.json 캐시 재사용.

사용법:
    python customs_substrate_equip.py              # 수집 + index.html 재빌드
    python customs_substrate_equip.py --no-build   # 수집만 (JSON 저장)
    python customs_substrate_equip.py --full       # 2018년부터 전 기간 관세청 재수집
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
OUT_JSON = os.path.join(HERE, "customs_substrate_equip.json")
KST = timezone(timedelta(hours=9))

API_URL = "https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList"
HS_LASER_PARENT = "845611"
HS_LASER = "8456111000"      # 인쇄회로·조립품 제조용 레이저 가공기계 (레이저 드릴 · TGV)
HS_PCBMFG_PARENT = "847989"
HS_PCBMFG = "8479892010"     # 인쇄회로조립품 전용 제조기계 (습식 · 공정 · 실장)
HS_AOI_PARENT = "903149"
HS_AOI = "9031499000"        # 광학식 검사·측정기기 (FC-BGA AOI · 3D SPI)

START_YEAR = 2018

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    )
}

KR_EQUIP_STOCKS = [
    {"code": "039030", "key": "eotechnics", "name": "이오테크닉스", "role": "레이저 드릴·마커", "hs": "8456111000", "yf": "039030.KQ", "color": "#7c3aed"},
    {"code": "161580", "key": "philoptics", "name": "필옵틱스", "role": "유리기판 TGV 레이저", "hs": "845611 · 848630", "yf": "161580.KQ", "color": "#dc2626"},
    {"code": "420770", "key": "gigavis", "name": "기가비스", "role": "FC-BGA AOI·AOR", "hs": "903149 · 845611", "yf": "420770.KQ", "color": "#2563eb"},
    {"code": "323280", "key": "taesung", "name": "태성", "role": "PCB 습식·TGV 식각", "hs": "847989 · 854330", "yf": "323280.KQ", "color": "#0d9488"},
    {"code": "064290", "key": "intekplus", "name": "인텍플러스", "role": "FC-BGA 외관검사", "hs": "903149 · 903141", "yf": "064290.KQ", "color": "#ea580c"},
    {"code": "098460", "key": "kohyoung", "name": "고영", "role": "3D PCB·SMT 검사", "hs": "9031499000", "yf": "098460.KQ", "color": "#475569"},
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
            "label": "🟢 발주 회복 (Q↑·P↓)",
            "tone": "recover",
            "desc": "단가는 낮으나 출하 대수·물량이 먼저 반등 — 장비주 선행 강세 구간",
        }
    if q_yoy > 0 and p_yoy > 0:
        return {
            "code": "expand",
            "label": "🔥 증설 호황 (Q↑·P↑)",
            "tone": "up",
            "desc": "장비 출하 물량과 kg당 고사양 단가가 동반 상승 — 기판사 CapEx 확장 국면",
        }
    if q_yoy <= 0 and p_yoy > 0:
        return {
            "code": "slowdown",
            "label": "⚠️ 피크 경계 (Q↓·P↑)",
            "tone": "warn",
            "desc": "고사양 단가는 유지되나 물량(출하) 둔화 — 증설 사이클 후반 경계 구간",
        }
    return {
        "code": "contract",
        "label": "🔵 투자 휴지기 (Q↓·P↓)",
        "tone": "down",
        "desc": "물량과 단가가 동반 위축되는 기판사 설비투자 공백기",
    }


def _fetch_customs_group_year(encoded_key, hs_parent, target_hs, year, retries=3):
    """관세청 API에서 특정 hsSgn의 연도별 월간 수출(exp) 및 수입(imp) 금액·중량 수집."""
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
                hs = (it.findtext("hsCode") or "").strip()
                if hs != target_hs:
                    continue
                ym = f"{int(parts[0]):04d}-{int(parts[1]):02d}"
                try:
                    ed = float(it.findtext("expDlr") or 0)
                    ew = float(it.findtext("expWgt") or 0)
                    imd = float(it.findtext("impDlr") or 0)
                    imw = float(it.findtext("impWgt") or 0)
                except Exception:
                    continue
                rec = by_ym.setdefault(ym, [0.0, 0.0, 0.0, 0.0])
                rec[0] += ed
                rec[1] += ew
                rec[2] += imd
                rec[3] += imw
            return by_ym
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"{year}년 관세청 HS {hs_parent} 조회 실패: {last_err}")


def _fetch_year_all(encoded_key, year):
    """한 연도의 레이저 가공기(8456111000) + PCB 제조기(8479892010) + 광학검사 AOI(9031499000) 병렬 조회."""
    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as ex:
        f_las = ex.submit(_fetch_customs_group_year, encoded_key, HS_LASER_PARENT, HS_LASER, year)
        f_mfg = ex.submit(_fetch_customs_group_year, encoded_key, HS_PCBMFG_PARENT, HS_PCBMFG, year)
        f_aoi = ex.submit(_fetch_customs_group_year, encoded_key, HS_AOI_PARENT, HS_AOI, year)
        las_m = f_las.result()
        mfg_m = f_mfg.result()
        aoi_m = f_aoi.result()

    all_yms = sorted(set(las_m.keys()) | set(mfg_m.keys()) | set(aoi_m.keys()))
    out = {}
    for ym in all_yms:
        l_ed, l_ew, l_id, l_iw = las_m.get(ym, [0.0, 0.0, 0.0, 0.0])
        m_ed, m_ew, m_id, m_iw = mfg_m.get(ym, [0.0, 0.0, 0.0, 0.0])
        a_ed, a_ew, a_id, a_iw = aoi_m.get(ym, [0.0, 0.0, 0.0, 0.0])
        if (l_ed + m_ed + a_ed) > 0:
            out[ym] = {
                "ym": ym,
                "laserExpUsd": l_ed, "laserExpWgt": l_ew, "laserImpUsd": l_id, "laserImpWgt": l_iw,
                "mfgExpUsd": m_ed, "mfgExpWgt": m_ew, "mfgImpUsd": m_id, "mfgImpWgt": m_iw,
                "aoiExpUsd": a_ed, "aoiExpWgt": a_ew, "aoiImpUsd": a_id, "aoiImpWgt": a_iw,
            }
    return out


def _fetch_naver_monthly(code):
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
        if frg20 > 300 and frg5 > 0:
            sig, tone = "🔥 외국인 강력 매집", "up"
        elif frg20 > 0 and frg5 > 0:
            sig, tone = "🟢 외국인 순매수 유입", "up"
        elif frg20 <= 0 and frg5 > 80:
            sig, tone = "🟢 단기 매수 전환 조짐", "recover"
        elif frg20 < -300 and frg5 < 0:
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
        elif symbol.endswith(".DE"):
            tz = timezone(timedelta(hours=1))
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


def _build_global_equip_peers():
    """글로벌 기판장비 선행 피어 (MKS/Atotech · KLA/Orbotech · Camtek · Ushio · LPKF · 대만장비) vs 국내 6대장."""
    syms = {
        "EOTECH": "039030.KQ",
        "PHILOPTICS": "161580.KQ",
        "GIGAVIS": "420770.KQ",
        "TAESUNG": "323280.KQ",
        "INTEK": "064290.KQ",
        "KOHYOUNG": "098460.KQ",
        "MKSI": "MKSI",
        "KLAC": "KLAC",
        "CAMT": "CAMT",
        "USHIO": "6925.T",
        "LPKF": "LPK.DE",
        "MACHVISION": "3563.TW",
        "CSUN": "2467.TW",
    }
    raw = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=10) as ex:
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

    req_keys = [k for k in ("EOTECH", "PHILOPTICS", "GIGAVIS", "MKSI", "KLAC", "USHIO") if raw.get(k)]
    start_idx = 0
    for i in range(len(all_dates)):
        if all(filled[k][i] is not None for k in req_keys):
            start_idx = i
            break
    dates = all_dates[start_idx:]
    for k in list(filled.keys()):
        filled[k] = filled[k][start_idx:]

    # 국내 기판장비 6대장 동일가중 지수 (시작=100)
    kr_keys = [k for k in ("EOTECH", "PHILOPTICS", "GIGAVIS", "TAESUNG", "INTEK", "KOHYOUNG") if filled.get(k) and filled[k][0]]
    if kr_keys:
        bases = {k: filled[k][0] for k in kr_keys}
        filled["KR_SUB_EQ"] = [
            round(sum(filled[k][i] / bases[k] * 100.0 for k in kr_keys if filled[k][i]) / len(kr_keys), 2)
            for i in range(len(dates))
        ]

    # 대만 PCB/기판장비 2사 지수 (Machvision + C Sun, 시작=100)
    tw_keys = [k for k in ("MACHVISION", "CSUN") if filled.get(k) and filled[k][0]]
    if tw_keys:
        bases = {k: filled[k][0] for k in tw_keys}
        filled["TW_PCB_EQ"] = [
            round(sum(filled[k][i] / bases[k] * 100.0 for k in tw_keys if filled[k][i]) / len(tw_keys), 2)
            for i in range(len(dates))
        ]

    # 글로벌 기판장비 핵심 4축 지수 (MKSI + KLAC + USHIO + LPKF, 시작=100)
    gl_keys = [k for k in ("MKSI", "KLAC", "USHIO", "LPKF") if filled.get(k) and filled[k][0]]
    if gl_keys:
        bases = {k: filled[k][0] for k in gl_keys}
        filled["GL_SUB_EQ"] = [
            round(sum(filled[k][i] / bases[k] * 100.0 for k in gl_keys if filled[k][i]) / len(gl_keys), 2)
            for i in range(len(dates))
        ]

    def _ret(arr, lookback):
        if not arr or len(arr) <= lookback or not arr[-1] or not arr[-1 - lookback]:
            return None
        return round((arr[-1] / arr[-1 - lookback] - 1) * 100.0, 1)

    kr_20 = _ret(filled.get("KR_SUB_EQ"), 20)
    card_defs = [
        ("EOTECH", "이오테크닉스", "039030", "원", "#7c3aed", "레이저 드릴"),
        ("PHILOPTICS", "필옵틱스", "161580", "원", "#dc2626", "유리기판 TGV"),
        ("GIGAVIS", "기가비스", "420770", "원", "#2563eb", "FC-BGA AOI"),
        ("TAESUNG", "태성", "323280", "원", "#0d9488", "습식·TGV 식각"),
        ("MKSI", "MKS (Atotech·ESI)", "MKSI", "$", "#0284c7", "도금·레이저드릴"),
        ("KLAC", "KLA (Orbotech)", "KLAC", "$", "#4f46e5", "AOI·DI 노광기"),
        ("USHIO", "Ushio (일본)", "6925.T", "¥", "#ea580c", "기판 노광기 1위"),
        ("LPKF", "LPKF (독일 TGV)", "LPK.DE", "€", "#b45309", "유리기판 레이저"),
        ("TW_PCB_EQ", "대만 기판장비 2사", "TW_EQ", "pt", "#64748b", "목덕AOI·지성열처리"),
        ("CAMT", "Camtek (미국)", "CAMT", "$", "#059669", "패키징·기판 검사"),
    ]
    cards = []
    for k, label, ticker, unit, color, role in card_defs:
        arr = filled.get(k) or []
        if not arr or arr[-1] is None:
            continue
        r5 = _ret(arr, 5)
        r20 = _ret(arr, 20)
        r60 = _ret(arr, 60)
        is_kr = k in ("EOTECH", "PHILOPTICS", "GIGAVIS", "TAESUNG", "INTEK", "KOHYOUNG")
        spread = round(r20 - kr_20, 1) if (not is_kr and r20 is not None and kr_20 is not None) else None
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

    lead_20s = [c["ret20d"] for c in cards if c["key"] in ("MKSI", "KLAC", "USHIO", "LPKF", "TW_PCB_EQ") and c["ret20d"] is not None]
    lead_avg20 = round(sum(lead_20s) / len(lead_20s), 1) if lead_20s else None
    lead_spread = round(lead_avg20 - kr_20, 1) if (lead_avg20 is not None and kr_20 is not None) else None

    if lead_avg20 is None:
        lead_sig, lead_tone = "데이터 대기", "neutral"
    elif lead_avg20 >= 5 and (lead_spread is not None and lead_spread >= 4):
        lead_sig, lead_tone = f"🟢 글로벌 기판장비 선행 강세 (20일 {lead_avg20:+.1f}% · 국내 대비 {lead_spread:+.1f}%p)", "up"
    elif lead_avg20 >= 3:
        lead_sig, lead_tone = f"🔥 글로벌 기판장비 동반 강세 (피어 5축 20일 {lead_avg20:+.1f}%)", "up"
    elif lead_avg20 <= -5:
        lead_sig, lead_tone = f"🔴 글로벌 기판장비 동반 약세 (20일 {lead_avg20:+.1f}% · 하방 경계)", "down"
    elif lead_avg20 < 0 and (lead_spread is not None and lead_spread <= -4):
        lead_sig, lead_tone = f"⚠️ 글로벌 기판장비 먼저 둔화 ({lead_avg20:+.1f}% · 국내 대비 {lead_spread:+.1f}%p)", "warn"
    else:
        lead_sig, lead_tone = f"🟡 글로벌 기판장비 혼조·횡보 (20일 {lead_avg20:+.1f}%)", "neutral"

    keep_keys = [k for k in ("KR_SUB_EQ", "EOTECH", "PHILOPTICS", "GIGAVIS", "MKSI", "KLAC", "USHIO", "LPKF", "TW_PCB_EQ") if k in filled]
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


def _build_consensus_section(supply_map):
    op = _read_json(os.path.join(HERE, "op_estimate_history.json"))
    val = _read_json(os.path.join(HERE, "kr_stock_valuations.json"))
    op_stocks = op.get("stocks") or {}
    val_stocks = val.get("stocks") or {}

    out = {"quarter": op.get("quarter") or "", "items": []}
    for st in KR_EQUIP_STOCKS:
        code, name, role = st["code"], st["name"], st["role"]
        oe = op_stocks.get(code) or {}
        ve = val_stocks.get(code) or {}
        sup_sm = (supply_map.get(code) or {}).get("summary") or {}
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
            rev_sig, rev_tone = "⚪ 컨센서스 미커버", "neutral"

        p = ve.get("p") or sup_sm.get("close")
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


def collect_customs_substrate_equip(full_refresh=False):
    raw_key = _load_api_key()
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 설정되지 않아 관세청 기판 장비 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    prev_sig = str(existing.get("dataSig") or "")
    prev_latest_ym = str(existing.get("latestYm") or "")
    prev_change_at = str(existing.get("lastDataChangeAt") or "")

    month_map = {}
    if not full_refresh:
        for row in (existing.get("series") or []):
            if not isinstance(row, dict) or not row.get("ym"):
                continue
            ym = str(row["ym"])
            if row.get("laserExpUsd") is not None and row.get("mfgExpUsd") is not None:
                month_map[ym] = {
                    "ym": ym,
                    "laserExpUsd": float(row.get("laserExpUsd") or 0),
                    "laserExpWgt": float(row.get("laserExpWgt") or 0),
                    "laserImpUsd": float(row.get("laserImpUsd") or 0),
                    "laserImpWgt": float(row.get("laserImpWgt") or 0),
                    "mfgExpUsd": float(row.get("mfgExpUsd") or 0),
                    "mfgExpWgt": float(row.get("mfgExpWgt") or 0),
                    "mfgImpUsd": float(row.get("mfgImpUsd") or 0),
                    "mfgImpWgt": float(row.get("mfgImpWgt") or 0),
                    "aoiExpUsd": float(row.get("aoiExpUsd") or 0),
                    "aoiExpWgt": float(row.get("aoiExpWgt") or 0),
                    "aoiImpUsd": float(row.get("aoiImpUsd") or 0),
                    "aoiImpWgt": float(row.get("aoiImpWgt") or 0),
                }

    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        cached_cnt = sum(1 for k in month_map if k.startswith(f"{y}-"))
        if full_refresh or y >= min_refresh_year or cached_cnt < 12:
            years_to_fetch.append(y)

    print(f"관세청 기판 장비(레이저·PCB제조기·AOI) 수출·수입·단가 수집 시작 (조회 연도: {years_to_fetch})...")
    for y in years_to_fetch:
        ym_data = _fetch_year_all(encoded_key, y)
        for ym, rec in ym_data.items():
            month_map[ym] = rec
        print(f"  - {y}년: {len(ym_data)}개월 수집 완료")
        if len(years_to_fetch) > 1:
            time.sleep(0.15)

    if not month_map:
        raise RuntimeError("수집된 월별 관세청 기판 장비 데이터가 없습니다.")

    print("  - 국내 기판장비 6대장 월봉·외국인 수급 & 글로벌 기판장비 피어 병렬 수집 중...")
    monthly_maps = {}
    supply_map = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=12) as ex:
        fut_m = {st["key"]: ex.submit(_fetch_naver_monthly, st["code"]) for st in KR_EQUIP_STOCKS}
        fut_s = {st["code"]: ex.submit(_fetch_naver_trend, st["code"], st["name"]) for st in KR_EQUIP_STOCKS}
        fut_peers = ex.submit(_build_global_equip_peers)

        for k, f in fut_m.items():
            monthly_maps[k] = f.result() or {}
        for code, f in fut_s.items():
            supply_map[code] = f.result() or {"code": code, "summary": {}, "daily": []}
        peers = fut_peers.result() or {}

    stocks_current = {}
    for st in KR_EQUIP_STOCKS:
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

    sorted_yms = sorted(month_map.keys())
    series = []
    by_ym_out = {}
    for ym in sorted_yms:
        rec = month_map[ym]
        l_ed, l_ew, l_id, l_iw = rec["laserExpUsd"], rec["laserExpWgt"], rec["laserImpUsd"], rec["laserImpWgt"]
        m_ed, m_ew, m_id, m_iw = rec["mfgExpUsd"], rec["mfgExpWgt"], rec["mfgImpUsd"], rec["mfgImpWgt"]
        a_ed, a_ew, a_id, a_iw = rec["aoiExpUsd"], rec["aoiExpWgt"], rec["aoiImpUsd"], rec["aoiImpWgt"]

        core_ed = l_ed + m_ed
        core_ew = l_ew + m_ew
        core_id = l_id + m_id
        core_iw = l_iw + m_iw

        row = {
            "ym": ym,
            "laserM": round(l_ed / 1e6, 2),
            "mfgM": round(m_ed / 1e6, 2),
            "coreM": round(core_ed / 1e6, 2),
            "aoiM": round(a_ed / 1e6, 1),
            "laserImpM": round(l_id / 1e6, 2),
            "mfgImpM": round(m_id / 1e6, 2),
            "coreImpM": round(core_id / 1e6, 2),
            "aoiImpM": round(a_id / 1e6, 1),
            "laserAsp": round(l_ed / l_ew, 1) if l_ew > 0 else None,
            "mfgAsp": round(m_ed / m_ew, 1) if m_ew > 0 else None,
            "coreAsp": round(core_ed / core_ew, 1) if core_ew > 0 else None,
            "aoiAsp": round(a_ed / a_ew, 1) if a_ew > 0 else None,
            "laserExpUsd": int(round(l_ed)), "laserExpWgt": int(round(l_ew)),
            "laserImpUsd": int(round(l_id)), "laserImpWgt": int(round(l_iw)),
            "mfgExpUsd": int(round(m_ed)), "mfgExpWgt": int(round(m_ew)),
            "mfgImpUsd": int(round(m_id)), "mfgImpWgt": int(round(m_iw)),
            "coreExpWgt": int(round(core_ew)),
            "aoiExpUsd": int(round(a_ed)), "aoiExpWgt": int(round(a_ew)),
            "aoiImpUsd": int(round(a_id)), "aoiImpWgt": int(round(a_iw)),
        }
        for st in KR_EQUIP_STOCKS:
            sk = st["key"]
            row[sk] = monthly_maps.get(sk, {}).get(ym)
        series.append(row)
        by_ym_out[ym] = row

    # 3개월 이동합계(장비 월별 변동성 보정) + MoM/YoY 계산
    for i, row in enumerate(series):
        w3 = series[max(0, i - 2): i + 1]
        if len(w3) == 3:
            row["laser3mM"] = round(sum(r["laserM"] for r in w3), 2)
            row["mfg3mM"] = round(sum(r["mfgM"] for r in w3), 2)
            row["core3mM"] = round(sum(r["coreM"] for r in w3), 2)
            row["coreImp3mM"] = round(sum(r["coreImpM"] for r in w3), 2)
            row["aoi3mM"] = round(sum(r["aoiM"] for r in w3), 1)
            row["aoiImp3mM"] = round(sum(r["aoiImpM"] for r in w3), 1)
            # 3개월 누적 가중평균 단가 & 물량 (장비 단가 노이즈 평활화)
            for pfx, u_k, w_k in (
                ("laser", "laserExpUsd", "laserExpWgt"),
                ("mfg", "mfgExpUsd", "mfgExpWgt"),
                ("aoi", "aoiExpUsd", "aoiExpWgt"),
            ):
                su = sum(r[u_k] for r in w3)
                sw = sum(r[w_k] for r in w3)
                row[f"{pfx}3mAsp"] = round(su / sw, 1) if sw > 0 else None
                row[f"{pfx}3mWgt"] = sw
            c_su = sum(r["laserExpUsd"] + r["mfgExpUsd"] for r in w3)
            c_sw = sum(r["coreExpWgt"] for r in w3)
            row["core3mAsp"] = round(c_su / c_sw, 1) if c_sw > 0 else None
            row["core3mWgt"] = c_sw
        else:
            for k in ("laser3mM", "mfg3mM", "core3mM", "coreImp3mM", "aoi3mM", "aoiImp3mM",
                      "laser3mAsp", "mfg3mAsp", "aoi3mAsp", "core3mAsp",
                      "laser3mWgt", "mfg3mWgt", "aoi3mWgt", "core3mWgt"):
                row[k] = None

    for i, row in enumerate(series):
        ym = row["ym"]
        y, m = int(ym[:4]), int(ym[5:7])
        prev_row = series[i - 1] if i > 0 else None
        yoy_row = by_ym_out.get(f"{y - 1:04d}-{m:02d}")

        for pfx in ("laser", "mfg", "core", "aoi"):
            row[f"{pfx}MoM"] = _pct_chg(row[f"{pfx}M"], prev_row[f"{pfx}M"] if prev_row else None)
            row[f"{pfx}YoY"] = _pct_chg(row[f"{pfx}M"], yoy_row[f"{pfx}M"] if yoy_row else None)
            row[f"{pfx}3mYoY"] = _pct_chg(row[f"{pfx}3mM"], yoy_row[f"{pfx}3mM"] if yoy_row else None)
            row[f"{pfx}AspYoY"] = _pct_chg(row[f"{pfx}Asp"], yoy_row[f"{pfx}Asp"] if yoy_row else None)
            row[f"{pfx}3mAspYoY"] = _pct_chg(row[f"{pfx}3mAsp"], yoy_row[f"{pfx}3mAsp"] if yoy_row else None)
            row[f"{pfx}3mWgtYoY"] = _pct_chg(row[f"{pfx}3mWgt"], yoy_row[f"{pfx}3mWgt"] if yoy_row else None)

        row["coreImp3mYoY"] = _pct_chg(row["coreImp3mM"], yoy_row["coreImp3mM"] if yoy_row else None)
        row["aoiImp3mYoY"] = _pct_chg(row["aoiImp3mM"], yoy_row["aoiImp3mM"] if yoy_row else None)
        row["laserImpYoY"] = _pct_chg(row["laserImpM"], yoy_row["laserImpM"] if yoy_row else None)
        row["mfgImpYoY"] = _pct_chg(row["mfgImpM"], yoy_row["mfgImpM"] if yoy_row else None)

        for st in KR_EQUIP_STOCKS:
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

    # 장비는 월별 출하 편차가 크므로 3개월 이동 가중평균 기반 P×Q 국면 판정 사용
    laser_phase = _pq_phase(latest.get("laser3mWgtYoY"), latest.get("laser3mAspYoY"))
    mfg_phase = _pq_phase(latest.get("mfg3mWgtYoY"), latest.get("mfg3mAspYoY"))
    aoi_phase = _pq_phase(latest.get("aoi3mWgtYoY"), latest.get("aoi3mAspYoY"))
    core_phase = _pq_phase(latest.get("core3mWgtYoY"), latest.get("core3mAspYoY"))

    # 국내 기판사 CapEx 선행 수입 시그널 (핵심장비 3M 수입 YoY)
    imp3_yoy = latest.get("coreImp3mYoY")
    if imp3_yoy is not None and imp3_yoy >= 20:
        capex_sig, capex_tone = f"🔥 국내 기판사 증설 CapEx 급증 (3M 수입 {imp3_yoy:+.1f}%)", "up"
    elif imp3_yoy is not None and imp3_yoy > 0:
        capex_sig, capex_tone = f"🟢 국내 기판사 설비 도입 회복 (3M 수입 {imp3_yoy:+.1f}%)", "recover"
    elif imp3_yoy is not None and imp3_yoy <= -15:
        capex_sig, capex_tone = f"🔴 국내 기판사 증설 둔화 (3M 수입 {imp3_yoy:+.1f}%)", "down"
    else:
        capex_sig, capex_tone = f"🟡 국내 기판사 설비 도입 보합 (3M 수입 {imp3_yoy if imp3_yoy is not None else '-'}%)", "neutral"

    consensus = _build_consensus_section(supply_map)

    frg20_total = round(sum((supply_map[c].get("summary") or {}).get("frg20d") or 0 for c in supply_map), 1)
    frg5_total = round(sum((supply_map[c].get("summary") or {}).get("frg5d") or 0 for c in supply_map), 1)
    if frg20_total > 500 and frg5_total > 0:
        sup_ov_sig, sup_ov_tone = f"🔥 외국인 장비 6대장 순매수 ({frg20_total:+,.0f}억)", "up"
    elif frg20_total > 0:
        sup_ov_sig, sup_ov_tone = f"🟢 외국인 20일 순매수 우위 ({frg20_total:+,.0f}억)", "up"
    elif frg20_total <= 0 and frg5_total > 150:
        sup_ov_sig, sup_ov_tone = f"🟢 단기 매수 전환 조짐 (5일 {frg5_total:+,.0f}억)", "recover"
    elif frg20_total < -500 and frg5_total < 0:
        sup_ov_sig, sup_ov_tone = f"🔴 외국인 6대장 순매도 지속 ({frg20_total:+,.0f}억)", "down"
    else:
        sup_ov_sig, sup_ov_tone = f"⚠️ 외국인 수급 혼조·약세 ({frg20_total:+,.0f}억)", "warn"

    pillars = [
        {"name": "레이저 드릴·TGV P×Q (8456111000)", "signal": laser_phase["label"], "tone": laser_phase["tone"]},
        {"name": "PCB 전용 제조기 P×Q (8479892010)", "signal": mfg_phase["label"], "tone": mfg_phase["tone"]},
        {"name": "국내 기판사 증설 CapEx (장비 수입)", "signal": capex_sig, "tone": capex_tone},
        {"name": "글로벌 기판장비 피어 (MKS·KLA·Ushio·LPKF)", "signal": peers.get("leadSignal") or "-", "tone": peers.get("leadTone") or "neutral"},
        {"name": "국내 기판장비 6대장 외국인 20일 수급", "signal": sup_ov_sig, "tone": sup_ov_tone},
    ]
    bull_cnt = sum(1 for p in pillars if p["tone"] in ("up", "recover"))
    bear_cnt = sum(1 for p in pillars if p["tone"] in ("down", "warn"))
    if bull_cnt >= 4:
        ov_label, ov_tone = f"🔥 기판장비 증설 사이클 강세 ({bull_cnt}/5 긍정)", "up"
    elif bull_cnt >= 3 and bear_cnt <= 1:
        ov_label, ov_tone = f"🟢 기판장비 발주 개선 우위 ({bull_cnt}/5 긍정)", "up"
    elif bear_cnt >= 4:
        ov_label, ov_tone = f"🔴 기판장비 투자 둔화·경계 ({bear_cnt}/5 경계)", "down"
    elif bear_cnt > bull_cnt:
        ov_label, ov_tone = f"⚠️ 신중·선별 대응 (경계 {bear_cnt} · 긍정 {bull_cnt})", "warn"
    else:
        ov_label, ov_tone = f"🟡 공정별 차별화 장세 (긍정 {bull_cnt} · 경계 {bear_cnt})", "neutral"

    sig_payload = {
        "latestYm": latest["ym"],
        "count": len(series),
        "tail": [
            [r["ym"], r["laserM"], r["mfgM"], r["aoiM"], r["coreImpM"]]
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
            "laser": {"code": HS_LASER, "label": "인쇄회로용 레이저 가공기계 (레이저 드릴 · 유리기판 TGV)"},
            "mfg": {"code": HS_PCBMFG, "label": "인쇄회로조립품 전용 제조기계 (PCB 습식·공정·실장)"},
            "aoi": {"code": HS_AOI, "label": "광학식 측정·검사기기 (FC-BGA AOI · 3D SPI)"},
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
            "coreM": latest["coreM"],
            "laserM": latest["laserM"],
            "mfgM": latest["mfgM"],
            "aoiM": latest["aoiM"],
            "coreImpM": latest["coreImpM"],
            "laserImpM": latest["laserImpM"],
            "mfgImpM": latest["mfgImpM"],
            "aoiImpM": latest["aoiImpM"],
            "core3mM": latest["core3mM"],
            "laser3mM": latest["laser3mM"],
            "mfg3mM": latest["mfg3mM"],
            "coreImp3mM": latest["coreImp3mM"],
            "aoi3mM": latest["aoi3mM"],
            "aoiImp3mM": latest["aoiImp3mM"],
            "coreAsp": latest["coreAsp"],
            "laserAsp": latest["laserAsp"],
            "mfgAsp": latest["mfgAsp"],
            "aoiAsp": latest["aoiAsp"],
            "laser3mAsp": latest["laser3mAsp"],
            "mfg3mAsp": latest["mfg3mAsp"],
            "aoi3mAsp": latest["aoi3mAsp"],
            "core3mAsp": latest["core3mAsp"],
            "core3mYoY": latest["core3mYoY"],
            "laser3mYoY": latest["laser3mYoY"],
            "mfg3mYoY": latest["mfg3mYoY"],
            "aoi3mYoY": latest["aoi3mYoY"],
            "coreImp3mYoY": latest["coreImp3mYoY"],
            "aoiImp3mYoY": latest["aoiImp3mYoY"],
            "laser3mAspYoY": latest["laser3mAspYoY"],
            "mfg3mAspYoY": latest["mfg3mAspYoY"],
            "aoi3mAspYoY": latest["aoi3mAspYoY"],
            "core3mAspYoY": latest["core3mAspYoY"],
            "laser3mWgtYoY": latest["laser3mWgtYoY"],
            "mfg3mWgtYoY": latest["mfg3mWgtYoY"],
            "aoi3mWgtYoY": latest["aoi3mWgtYoY"],
            "core3mWgtYoY": latest["core3mWgtYoY"],
            "phases": {
                "laser": laser_phase,
                "mfg": mfg_phase,
                "aoi": aoi_phase,
                "core": core_phase,
            },
            "capexSignal": capex_sig,
            "capexTone": capex_tone,
            "peaks": {
                "core3mM": _peak_of("core3mM"),
                "laser3mM": _peak_of("laser3mM"),
                "mfg3mM": _peak_of("mfg3mM"),
                "coreImp3mM": _peak_of("coreImp3mM"),
                "aoi3mM": _peak_of("aoi3mM"),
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
        f"   최신({latest['ym']}): 핵심장비 3M합 ${latest['core3mM']}M (YoY {latest['core3mYoY']}%) "
        f"[레이저 3M ${latest['laser3mM']}M({latest['laser3mYoY']}%) / PCB제조기 3M ${latest['mfg3mM']}M({latest['mfg3mYoY']}%)]\n"
        f"   국내 증설 CapEx(핵심장비 3M 수입): ${latest['coreImp3mM']}M (YoY {latest['coreImp3mYoY']}%) | AOI 3M 수출 ${latest['aoi3mM']}M\n"
        f"   종합 판정: {ov_label} | 글로벌 피어: {peers.get('leadSignal')}"
    )
    print(f"CUSTOMS_SUB_EQ_CHANGED={'1' if changed else '0'}")
    print(f"CUSTOMS_SUB_EQ_NEW_MONTH={'1' if new_month else '0'}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_customs_substrate_equip(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
