# -*- coding: utf-8 -*-
"""
코스피/코스닥 시총 상위 200개 영업이익 성장·수익성 스크리너 (최종 .xlsx 엑셀 전용 버전)
===================================================================================================
[주요 기능]
1. 네이버 금융 실시간 시가총액 순위 API/웹 연동 (우선주·ETF·스팩 자동 제외)
   -> 1단계 수집 시 네이버 실시간 '현재가' 및 '오늘등락율(%)' 동시 추출
2. 실적 발표 시즌(예: SK하이닉스 등 2026/09 발표 완료 종목)에서 예상실적(OP_2026/09(E), YoY_2026/09(E,%))이
   비어있을 때 3분기 확정 실적 데이터를 예상실적에 동일하게 복사하여 통과 판정 누락 원천 방지
3. 통과 조건 중 E1, E2의 영업이익 성장률(YoY)이 둘 다 마이너스(< 0)인 기업은 통과 대상에서 제외
4. 26년 대비 27년 연간 이익 성장 + 연간 이익률 상승 기업 중:
   - E3 예측치가 있는 기업은 'E0 < E1 < E2 < E3' 연속 성장 기업 추출 ("E0~E3")
   - E3 예측치가 아직 없는(빈칸인) 기업은 'E0 < E1 < E2' 연속 성장 기업도 함께 추출 ("E0~E2(E3미집계)")
5. 한 번 실행으로 KOSPI·KOSDAQ 시총 상위 200개를 연속 수집하여 각각의 통합 엑셀(.xlsx) 파일 자동 생성
"""

import html as html_lib
import io
import json
import os
import re
import shutil
import sys
import subprocess
import time
from datetime import datetime, timedelta, timezone

import pandas as pd
import requests

# 엑셀(.xlsx) 저장을 위한 openpyxl 라이브러리 자동 확인 및 설치
try:
    import openpyxl
except ImportError:
    print("[알림] 엑셀(.xlsx) 파일 생성을 위해 openpyxl 라이브러리를 자동 설치합니다...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

# 기본 실행 대상 시장 리스트 (한 번 실행 시 KOSPI, KOSDAQ 순서로 모두 생성)
MARKETS = ["KOSPI", "KOSDAQ"]
TOP_N = 200

BASE = "https://wcomp.fnguide.com"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
DELAY = 1.0

SNP_CONSOL = "M"
NEG_BASE_YOY = True
HIGH_GROWTH = 50.0
E3_JUMP = 20.0       
E3_MIN_YOY = 20.0    

ETF_PREFIXES = (
    "KODEX ", "TIGER ", "KBSTAR ", "RISE ", "ACE ", "SOL ", "HANARO ",
    "KOSEF ", "ARIRANG ", "PLUS ", "TIMEFOLIO ", "WON ", "1Q ", "히어로즈 ",
    "마이티 ", "파워 ", "에셋플러스 ", "마이다스 ", "트러스톤 ", "엔젤 ",
    "FOCUS ", "TREX ", "MASTER ", "VITA ", "UNICORN ", "KoAct ", "BNK ", "메리츠 "
)

# 재무 Snapshot 데이터가 없는 인프라펀드/ETF성 종목 제외 목록
EXCLUDED_CODES = {
    "088980",  # 맥쿼리인프라
    "415640",  # KB발해인프라
}
EXCLUDED_NAMES = {
    "맥쿼리인프라",
    "KB발해인프라",
}


def make_session():
    s = requests.Session()
    s.headers.update({
        "User-Agent": UA,
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
        "X-Requested-With": "XMLHttpRequest",
    })
    try:
        s.get(BASE + "/", headers={"Accept": "text/html"}, timeout=20)
    except Exception:
        pass
    return s


def is_common_stock(code, name, end_type="stock"):
    """우선주, ETF, ETN, 스팩 및 지정 제외 종목(인프라펀드 등)을 제외하고 순수 보통주만 판별"""
    if not (len(code) == 6 and code.isdigit() and code.endswith("0")):
        return False
    if not name:
        return False
    if code in EXCLUDED_CODES or name in EXCLUDED_NAMES:
        return False
    if end_type and str(end_type).lower() not in ("stock", ""):
        return False
    if name.endswith(("우", "우B", "우C", "우(전환)")):
        return False
    if name.startswith(ETF_PREFIXES) or "ETN" in name or "스팩" in name or "SPAC" in name:
        return False
    return True


def _num(x):
    if pd.isna(x): return None
    s = str(x).replace(",", "").strip()
    if s in ("", "-", "null", "None", "nan", "NaN"): return None
    try: return float(s)
    except ValueError: return None


def get_market_cap_top(market="KOSPI", top_n=200):
    """네이버 금융에서 실시간 시가총액 순위대로 종목(보통주) + 현재가/오늘등락율 수집"""
    print(f"[1단계] {market} 시가총액 상위 {top_n}개 종목(우선주·ETF 제외) 및 실시간 등락율 수집 중...")
    result = []
    naver_quote_map = {}  # {code: (cur_price, change_rate)}
    seen = set()
    headers = {"User-Agent": UA, "Accept": "application/json"}

    # 1차: 네이버 모바일 주식 시가총액 API (현재가 및 등락율 동시 제공)
    for page in range(1, 8):
        try:
            url = f"https://m.stock.naver.com/api/stocks/marketValue/{market}?page={page}&pageSize=100"
            r = requests.get(url, headers=headers, timeout=15)
            if r.status_code != 200:
                break
            stocks = r.json().get("stocks", [])
            if not stocks:
                break
            for item in stocks:
                code = str(item.get("itemCode", "")).strip()
                name = str(item.get("stockName", "")).strip()
                end_type = str(item.get("stockEndType", "stock")).strip()
                if code not in seen and is_common_stock(code, name, end_type):
                    seen.add(code)
                    result.append((code, name))
                    
                    # 네이버 실시간 현재가 및 등락률 추출
                    n_price = _num(item.get("closePrice"))
                    n_rate = _num(item.get("fluctuationsRatio"))
                    cmp_info = item.get("compareToPreviousPrice") or {}
                    if n_rate is not None and n_rate > 0 and str(cmp_info.get("code")) in ("4", "5"):
                        n_rate = -n_rate
                    naver_quote_map[code] = (n_price, n_rate)
                    
                    if len(result) >= top_n:
                        return result, naver_quote_map
        except Exception:
            break

    # 2차(예비): 네이버 PC 금융 시가총액 페이지 파싱
    sosok = 0 if market == "KOSPI" else 1
    for page in range(1, 10):
        try:
            url = f"https://finance.naver.com/sise/sise_market_sum.naver?sosok={sosok}&page={page}"
            r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
            try:
                html = r.content.decode("utf-8")
            except UnicodeDecodeError:
                html = r.content.decode("cp949", errors="replace")
            
            trs = re.findall(r'<tr[^>]*>(.*?)</tr>', html, re.DOTALL)
            found_any = False
            for tr in trs:
                m_item = re.search(r'<a\s+href="/item/main\.naver\?code=(\d{6})"\s+class="tltle">([^<]+)</a>', tr)
                if not m_item:
                    continue
                found_any = True
                code, name = m_item.group(1).strip(), m_item.group(2).strip()
                if code not in seen and is_common_stock(code, name):
                    seen.add(code)
                    result.append((code, name))
                    
                    nums = re.findall(r'<td\s+class="number">\s*([\d,]+)\s*</td>', tr)
                    n_price = _num(nums[0]) if nums else None
                    m_rt = re.search(r'([+-]?\d+\.\d+)\s*%', tr)
                    n_rate = float(m_rt.group(1)) if m_rt else None
                    naver_quote_map[code] = (n_price, n_rate)
                    
                    if len(result) >= top_n:
                        return result, naver_quote_map
            if not found_any:
                break
        except Exception:
            break

    return result, naver_quote_map


def _fetch(code, sess, freq):
    r = sess.get(BASE + "/CompanyInfo/getCnsPerforTrend",
                 params={"cmp_cd": code, "consol_typ": "C",
                         "freq_typ": freq, "data_typ": "1"},
                 headers={"Referer": f"{BASE}/CompanyInfo/Consensus"
                                     f"?c_id=AA&menu_type=01&cmp_cd={code}"},
                 timeout=25)
    r.raise_for_status()
    ds = r.json().get("dataset", {})
    header, rows = ds.get("header", []), ds.get("data", [])
    if not header:
        raise RuntimeError(f"header 없음(freq={freq})")
    cd2ym = {h["CD"]: h["YYMM"] for h in header}
    periods = sorted(
        [(h["YYMM"], str(h.get("EP_CHK", "")).strip().upper() == "E") for h in header],
        key=lambda t: t[0])

    def row_of(ac, want):
        for x in rows:
            if x.get("AC_CODE") != ac:
                continue
            nm = str(x.get("NAME", "")).strip()
            if want == "value" and nm in ("매출액", "영업이익"):
                return x
            if want == "yoy" and "전년동기대비" in nm:
                return x
        return None

    def series(ac, want):
        row = row_of(ac, want)
        return {ym: _num(row.get(cd)) for cd, ym in cd2ym.items()} if row else {}

    def raw_series(ac, want):
        row = row_of(ac, want)
        return ({ym: (str(row.get(cd)).strip() if row.get(cd) is not None else "")
                 for cd, ym in cd2ym.items()} if row else {})

    return {
        "periods": periods,
        "sales": series("121000", "value"),
        "op":    series("121450", "value"),
        "op_yoy": series("121450", "yoy"),
        "op_yoy_raw": raw_series("121450", "yoy"),
    }


def op_margin(op_val, sales_val):
    if op_val is None or sales_val is None or sales_val <= 0:
        return None
    return round(op_val / sales_val * 100, 2)


def calc_yoy(cur, prev):
    if cur is None or prev is None or prev == 0:
        return None, ""
    num = round((cur - prev) / abs(prev) * 100, 2)
    if prev > 0 and cur > 0:
        return num, f"{num:.2f}"
    label = "적자전환" if prev > 0 else ("흑자전환" if cur > 0 else "적자지속")
    return (num if (NEG_BASE_YOY and cur > 0) else None), label


def prev_year(ym):
    y, mth = ym.split("/")
    return f"{int(y) - 1}/{mth}"


def _parse_sectors_from_snapshot_html(html_text):
    """
    FnGuide Snapshot 상단 corp_group1 영역에서 거래소 업종(섹터1)과 WI26 업종(섹터2)을 추출
    예: '코스피 전기·전자' -> '전기전자', 'WI26 반도체' -> '반도체'
    """
    sector1, sector2 = "", ""
    if not html_text:
        return sector1, sector2

    m_grp = re.search(r'<p\s+class="stxt_group">(.*?)</p>', html_text, re.DOTALL)
    target_html = m_grp.group(1) if m_grp else html_text[:15000]
    spans = re.findall(r'<span\s+class="stxt[^"]*">(.*?)</span>', target_html, re.DOTALL)

    for raw in spans:
        txt = html_lib.unescape(re.sub(r'<[^>]+>', '', raw)).strip()
        if not txt:
            continue
        if not sector1 and (txt.startswith("코스피") or txt.startswith("코스닥")):
            s1 = re.sub(r'^(?:코스피|코스닥)\s*', '', txt).strip()
            s1 = re.sub(r'[·ㆍ\xb7]', '', s1)
            sector1 = s1
        elif not sector2 and txt.upper().startswith("WI"):
            s2 = re.sub(r'^WI\d*\s*', '', txt, flags=re.IGNORECASE).strip()
            s2 = re.sub(r'[·ㆍ\xb7]', '', s2)
            sector2 = s2

    return sector1, sector2


def get_price_info_from_snapshot(code, sess, naver_fallback=None):
    """
    1순위: 네이버 실시간 현재가/등락률 + FnGuide 52주 최고가 및 섹터(업종/WI26) 결합
    2순위: FnGuide Snapshot 페이지의 '종가/전일대비/수익률' 텍스트 정밀 파싱
    3순위: 개별 네이버 모바일 basic API 호출
    """
    n_price, n_rate = naver_fallback if naver_fallback else (None, None)
    cur_price, change_rate, high_52w = n_price, n_rate, None
    sector1, sector2 = "", ""

    try:
        page = f"{BASE}/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd={code}"
        r = sess.get(page, headers={"Accept": "text/html", "X-Requested-With": None}, timeout=25)
        if r.status_code == 200:
            html = r.text
            sector1, sector2 = _parse_sectors_from_snapshot_html(html)
            idx_siset = html.find('시세현황')
            if idx_siset != -1:
                sub_html = html[idx_siset:idx_siset+3500]
                clean_text = re.sub(r'<[^>]+>', ' ', sub_html)
                clean_text = re.sub(r'\s+', ' ', clean_text)
                
                m_quote = re.search(
                    r'종가[^0-9]*?([\d,]+)\s*/\s*([+-]?[\d,]+)\s*/\s*([+-]?\d+(?:\.\d+)?)',
                    clean_text
                )
                if m_quote:
                    if cur_price is None:
                        cur_price = _num(m_quote.group(1))
                    if change_rate is None:
                        change_rate = _num(m_quote.group(3))
                else:
                    if cur_price is None:
                        m_close = re.search(r'종가[^0-9]*?([\d,]+)', clean_text)
                        if m_close:
                            cur_price = _num(m_close.group(1))
                    if change_rate is None:
                        m_rate = re.search(r'(?:종가|전일대비|수익률|등락률)[^%]*?([+-]?\d+(?:\.\d+)?)\s*%?', clean_text)
                        if m_rate:
                            change_rate = _num(m_rate.group(1))
                
                # 52주 최고가 파싱
                m_high = re.search(r'52주[^0-9]*?최고가[^0-9]*?([\d,]+)', clean_text)
                if m_high:
                    high_52w = _num(m_high.group(1))
    except Exception:
        pass

    if cur_price is None or change_rate is None:
        try:
            url = f"https://m.stock.naver.com/api/stock/{code}/basic"
            r_nav = requests.get(url, headers={"User-Agent": UA, "Accept": "application/json"}, timeout=10)
            if r_nav.status_code == 200:
                d = r_nav.json()
                if cur_price is None:
                    cur_price = _num(d.get("closePrice"))
                if change_rate is None:
                    rt = _num(d.get("fluctuationsRatio"))
                    cmp_info = d.get("compareToPreviousPrice") or {}
                    if rt is not None and rt > 0 and str(cmp_info.get("code")) in ("4", "5"):
                        rt = -rt
                    change_rate = rt
        except Exception:
            pass

    return cur_price, change_rate, high_52w, sector1, sector2


def _fetch_snp_q(code, sess):
    page = f"{BASE}/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd={code}"

    def call():
        return sess.get(BASE + "/CompanyInfo/getSnpFinancial",
                        params={"cmp_cd": code, "consol_typ": SNP_CONSOL, "freq_typ": "Q"},
                        headers={"Referer": page}, timeout=25)

    ds = {}
    try:
        r = call()
        r.raise_for_status()
        ds = r.json().get("dataset") or {}
    except Exception:
        pass
    if not ds.get("header") or not ds.get("data"):
        sess.get(page, headers={"Accept": "text/html", "X-Requested-With": None}, timeout=25)
        time.sleep(0.5)
        r = call()
        r.raise_for_status()
        ds = r.json().get("dataset") or {}
    header, rows = ds.get("header") or [], ds.get("data") or []
    if not header or not rows:
        raise RuntimeError("Snapshot 분기 header/data 없음")

    yms = [h["YYMM"] for h in header]
    if len(set(yms)) != len(yms):
        raise RuntimeError(f"분기 기간 중복 {yms}")
    periods = sorted(
        [(h["YYMM"], str(h.get("EP_CHK") or "").strip().upper() == "E") for h in header],
        key=lambda t: t[0])

    def row(label):
        for x in rows:
            if re.sub(r"\s+", "", str(x.get("NAME", ""))) == label:
                return {h["YYMM"]: _num(x.get(h["CD"])) for h in header}
        return None

    sales, op = row("매출액"), row("영업이익(발표기준)")
    if sales is None or op is None:
        raise RuntimeError("매출액 / 영업이익(발표기준) 행 없음")
    if not any(v is not None for v in op.values()):
        raise RuntimeError("영업이익(발표기준) 값 없음")

    op_yoy, op_yoy_raw = {}, {}
    for ym in yms:
        op_yoy[ym], op_yoy_raw[ym] = calc_yoy(op.get(ym), op.get(prev_year(ym)))
    return {"periods": periods, "sales": sales, "op": op,
            "op_yoy": op_yoy, "op_yoy_raw": op_yoy_raw}


def assign_roles(periods, op=None):
    """
    실제 영업이익(op) 데이터가 존재하는 확정 분기만 actual로 인정하되,
    실적 시즌에 3분기(예: 2026/09)가 방금 발표되어 8개 분기 중 '실적 6개 + 추정 2개'가 된 경우,
    발표된 최신 분기(2026/09)를 예상실적(E1) 자리에 동일하게 배정하여 누락을 방지합니다.
    """
    if op is not None:
        actual_idx = [i for i, (ym, e) in enumerate(periods) if not e and op.get(ym) is not None]
        if not actual_idx:
            actual_idx = [i for i, (_, e) in enumerate(periods) if not e]
    else:
        actual_idx = [i for i, (_, e) in enumerate(periods) if not e]

    if not actual_idx:
        raise RuntimeError("실적 분기가 없음")
    b = actual_idx[-1]
    after = [periods[i][0] for i in range(b + 1, len(periods))]

    # ★ 실적 시즌 핵심 처리: 최신 분기(예: 2026/09)가 실적으로 전환되어 추정치(after)가 2개만 남은 경우
    if len(after) == 2 and len(actual_idx) >= 2:
        b_prev = actual_idx[-2]
        announced_ym = periods[b][0]
        return {
            "actuals": [periods[i][0] for i in actual_idx],
            "base": periods[b_prev][0],       # E0 (예: 2026/06)
            "E1": announced_ym,               # E1 (예: 2026/09 - 발표된 실적을 E1 예상실적 자리에 투입)
            "E2": after[0],                   # E2 (예: 2026/12(E))
            "E3": after[1],                   # E3 (예: 2027/03(E))
            "announced_e1": announced_ym,
            "shifted": {                      # 이동 후 윈도우도 보관하여 교차 검증
                "base": announced_ym,
                "E1": after[0],
                "E2": after[1],
            }
        }

    if len(after) < 2:
        raise RuntimeError("추정 분기가 2개 미만")
    return {
        "actuals": [periods[i][0] for i in actual_idx],
        "base": periods[b][0],
        "E1": after[0],
        "E2": after[1],
        "E3": after[2] if len(after) > 2 else None,
        "announced_e1": None,
        "shifted": None,
    }


def assign_years(periods):
    est = [ym for ym, e in periods if e]
    if len(est) < 2:
        raise RuntimeError("추정 연도가 2개 미만")
    return est[0], est[1]


def _eval_window(base_ym, e1_ym, e2_ym, yoy_map, op_map, sales_map, cond2, is_announced_e1=False):
    """주어진 (base, E1, E2) 분기 조합에 대해 성장조건(①), 분기마진(③), 통과 여부를 판정"""
    yb = yoy_map.get(base_ym)
    y1 = yoy_map.get(e1_ym)
    y2 = yoy_map.get(e2_ym)

    both_neg = (y1 is not None and y2 is not None and y1 < 0 and y2 < 0)
    acc1 = (yb is not None and y1 is not None and y1 > yb) and not both_neg
    acc2 = (yb is not None and y2 is not None and y2 > yb) and not both_neg
    high = (y1 is not None and y2 is not None and y1 >= HIGH_GROWTH and y2 >= HIGH_GROWTH)

    growth_label = "가속" if (acc1 or acc2) else ("고성장" if high else "")
    cond1 = (acc1 or acc2 or high) and not both_neg

    m_base = op_margin(op_map.get(base_ym), sales_map.get(base_ym))
    m_e1 = op_margin(op_map.get(e1_ym), sales_map.get(e1_ym))
    m_e2 = op_margin(op_map.get(e2_ym), sales_map.get(e2_ym))

    cond3 = (m_base is not None and m_e1 is not None and m_e2 is not None
             and m_e1 > m_base and m_e2 > m_e1)

    # ★ 실적 발표 종목 어닝 서프라이즈 보호 로직
    if not cond3 and is_announced_e1:
        op_b, op_1, op_2 = op_map.get(base_ym), op_map.get(e1_ym), op_map.get(e2_ym)
        if (m_base is not None and m_e1 is not None and m_e2 is not None
                and m_e1 > m_base and m_e2 > m_base
                and op_b is not None and op_1 is not None and op_2 is not None
                and op_b < op_1 < op_2):
            cond3 = True

    return {
        "passed": bool(cond1 and cond2 and cond3),
        "cond1": cond1,
        "cond3": cond3,
        "growth_label": growth_label,
        "yb": yb, "y1": y1, "y2": y2,
        "m_base": m_base, "m_e1": m_e1, "m_e2": m_e2,
    }


def build_record(code, name, q, a, price_info):
    op, yoy, qs = dict(q["op"]), dict(q["op_yoy"]), dict(q["sales"])
    R = assign_roles(q["periods"], op)
    Y1, Y2 = assign_years(a["periods"])
    if len(price_info) >= 5:
        cur_price, change_rate, high_52w, sector1, sector2 = price_info[:5]
    else:
        cur_price, change_rate, high_52w = price_info[:3]
        sector1, sector2 = "", ""
    announced_e1 = R.get("announced_e1")
    
    rec = {
        "종목코드": code, 
        "종목명": name,
        "섹터1": sector1,
        "섹터2": sector2,
        "현재가": cur_price,
        "오늘등락율(%)": change_rate,
        "52주최고가": high_52w
    }
    
    if cur_price is not None and high_52w is not None and high_52w > 0:
        drop_pct = round((high_52w - cur_price) / high_52w * 100, 2)
        rec["52주최고가대비하락률(%)"] = drop_pct
        rec["52주최고가대비30%이상하락"] = drop_pct >= 30.0
    else:
        rec["52주최고가대비하락률(%)"] = None
        rec["52주최고가대비30%이상하락"] = False

    for ym, is_e in q["periods"]: 
        rec[f"OP_{ym}" + ("(E)" if is_e else "")] = op.get(ym)

    # ★ 실적 발표로 인해 3분기(예: 2026/09)가 확정 실적으로 들어온 경우 예상실적(E)에도 같은 데이터 입력
    if announced_e1 and op.get(announced_e1) is not None:
        rec[f"OP_{announced_e1}"] = op.get(announced_e1)
        rec[f"OP_{announced_e1}(E)"] = op.get(announced_e1)

    for role in ["base", "E1", "E2"] + (["E3"] if R["E3"] else []):
        ym = R[role]
        pym = prev_year(ym)
        val = op.get(pym)
        
        if val is None and op.get(ym) is not None and yoy.get(ym) is not None:
            f = 1.0 + yoy.get(ym) / 100.0
            if f > 0: 
                val = round(op.get(ym) / f, 2)
        if val is not None:
            op[pym] = val
            
        if f"OP_{pym}" in rec: 
            if rec.get(f"OP_{pym}") is None:
                rec[f"OP_{pym}"] = val
        elif f"OP_{pym}(E)" in rec: 
            if rec.get(f"OP_{pym}(E)") is None:
                rec[f"OP_{pym}(E)"] = val
        else: 
            rec[f"OP_{pym}(전년)"] = val

    def first_valid(*vals):
        for v in vals:
            if v is not None:
                return v
        return None

    for role in ("base", "E1", "E2", "E3"):
        if not R.get(role): continue
        ym = R[role]
        y_val = yoy.get(ym)
        
        if y_val is None:
            pym = prev_year(ym)
            op_curr = first_valid(op.get(ym), rec.get(f"OP_{ym}"), rec.get(f"OP_{ym}(E)"))
            op_prev = first_valid(op.get(pym), rec.get(f"OP_{pym}"), rec.get(f"OP_{pym}(E)"), rec.get(f"OP_{pym}(전년)"))
            
            if op_curr is not None and op_prev is not None and op_prev != 0:
                y_val, _ = calc_yoy(op_curr, op_prev)
        yoy[ym] = y_val
                
        tag = "기준" if role == "base" else "E"
        rec[f"YoY_{ym}({tag},%)"] = y_val

        # ★ 발표된 분기(예: 2026/09)는 YoY(E,%)와 YoY(기준,%) 양쪽에 모두 같은 데이터를 넣어 빈칸 방지
        if ym == announced_e1 and y_val is not None:
            rec[f"YoY_{ym}(E,%)"] = y_val
            rec[f"YoY_{ym}(기준,%)"] = y_val

    # --- 연간 영업이익 및 연간 영업이익률 계산 ---
    op_y1 = a["op"].get(Y1)
    op_y2 = a["op"].get(Y2)
    rec[f"연간OP_{Y1}(E)"] = op_y1
    rec[f"연간OP_{Y2}(E)"] = op_y2
    y_op_growth, _ = calc_yoy(op_y2, op_y1)
    rec["연간OP_성장률(%)"] = y_op_growth
    cond_annual_op_up = (op_y1 is not None and op_y2 is not None and op_y2 > op_y1 and op_y2 > 0)
    rec["연간OP_차년>당해"] = bool(cond_annual_op_up)

    m1 = op_margin(op_y1, a["sales"].get(Y1))
    m2 = op_margin(op_y2, a["sales"].get(Y2))
    rec[f"연간영업이익률_{Y1}(E,%)"] = m1
    rec[f"연간영업이익률_{Y2}(E,%)"] = m2
    rec["연간마진_개선폭(%p)"] = round(m2 - m1, 2) if (m1 is not None and m2 is not None) else None
    cond2 = m1 is not None and m2 is not None and m2 > m1
    rec["연간마진_차년>당해"] = cond2

    qm = {}
    for role in ("base", "E1", "E2", "E3"):
        ym = R.get(role)
        if not ym:
            continue
        qm[role] = op_margin(op.get(ym), qs.get(ym))
        tag = "기준" if role == "base" else "E"
        rec[f"분기영업이익률_{ym}({tag},%)"] = qm[role]
        if ym == announced_e1 and qm[role] is not None:
            rec[f"분기영업이익률_{ym}(E,%)"] = qm[role]
            rec[f"분기영업이익률_{ym}(기준,%)"] = qm[role]

    # ★ 발표 분기를 E1(예상실적)에 넣은 평가(eval_main)와 이동 후 평가(eval_shift) 교차 검증
    eval_main = _eval_window(
        R["base"], R["E1"], R["E2"], yoy, op, qs, cond2,
        is_announced_e1=bool(announced_e1)
    )
    eval_shift = None
    if R.get("shifted"):
        sh = R["shifted"]
        eval_shift = _eval_window(
            sh["base"], sh["E1"], sh["E2"], yoy, op, qs, cond2,
            is_announced_e1=True
        )

    yb = eval_main["yb"]
    y1 = eval_main["y1"]
    y2 = eval_main["y2"]
    y3 = yoy.get(R["E3"]) if R.get("E3") else None

    rec["가속폭_E1-기준(%p)"] = round(y1 - yb, 2) if (yb is not None and y1 is not None) else None
    rec["가속폭_E2-기준(%p)"] = round(y2 - yb, 2) if (yb is not None and y2 is not None) else None
    rec["가속폭_E3-E2(%p)"] = round(y3 - y2, 2) if (y2 is not None and y3 is not None) else None

    rec["성장조건"] = eval_main["growth_label"] or (eval_shift["growth_label"] if eval_shift else "")
    rec["분기마진_기준<E1<E2"] = bool(eval_main["cond3"] or (eval_shift and eval_shift["cond3"]))
    rec["통과"] = bool(eval_main["passed"] or (eval_shift and eval_shift["passed"]))

    rec["E3반등"], rec["E3반등사유"] = False, ""
    if R["E3"]:
        e3 = R["E3"]
        raw3 = q.get("op_yoy_raw", {}).get(e3, "")
        rec["YoY_E3표기"] = raw3
        m_e2 = qm.get("E2")
        m_e3 = qm.get("E3")
        
        turn = "흑자전환" in raw3
        jump = (y2 is not None and y3 is not None
                and (y3 - y2) >= E3_JUMP and y3 >= E3_MIN_YOY)
        margin_up = m_e2 is not None and m_e3 is not None and m_e3 > m_e2
        
        if (turn or jump) and margin_up:
            rec["E3반등"] = True
            rec["E3반등사유"] = "흑자전환" if turn else "급반등"

    # 메인 조건 통과 + E3에서도 추가 반등 성공 여부
    rec["통과+E3반등"] = bool(rec["통과"] and rec["E3반등"])

    # -------------------------------------------------------------------------
    # ★ [연속이익성장 조건]
    # 1) 26년보다 내년(27년) 연간 영업이익 성장 (cond_annual_op_up)
    # 2) 연간 영업이익률 상승 (cond2: 연간마진_차년>당해)
    # 3) 분기 영업이익 연속 성장:
    #    - E3 예측치가 있는 경우: E0 < E1 < E2 < E3 ("E0~E3")
    #    - E3 예측치가 아직 없는(빈칸) 경우: E0 < E1 < E2 ("E0~E2(E3미집계)")
    # -------------------------------------------------------------------------
    op_e0 = first_valid(op.get(R["base"]), rec.get(f"OP_{R['base']}"), rec.get(f"OP_{R['base']}(E)"))
    op_e1 = first_valid(op.get(R["E1"]), rec.get(f"OP_{R['E1']}"), rec.get(f"OP_{R['E1']}(E)"))
    op_e2 = first_valid(op.get(R["E2"]), rec.get(f"OP_{R['E2']}"), rec.get(f"OP_{R['E2']}(E)"))
    op_e3 = first_valid(op.get(R["E3"]), rec.get(f"OP_{R['E3']}"), rec.get(f"OP_{R['E3']}(E)")) if R.get("E3") else None

    cond_e0_to_e2 = (
        op_e0 is not None and op_e1 is not None and op_e2 is not None
        and (op_e0 < op_e1 < op_e2)
        and op_e2 > 0
    )

    if op_e3 is not None:
        cond_q_op_seq = bool(cond_e0_to_e2 and (op_e2 < op_e3) and op_e3 > 0)
        seq_type = "E0~E3" if cond_q_op_seq else ""
        target_end_op = op_e3
    else:
        cond_q_op_seq = bool(cond_e0_to_e2)
        seq_type = "E0~E2(E3미집계)" if cond_q_op_seq else ""
        target_end_op = op_e2

    rec["분기OP_연속성장"] = bool(cond_q_op_seq)
    rec["연속성장구간"] = seq_type

    if op_e0 is not None and target_end_op is not None and op_e0 != 0:
        rec["OP성장률_최종대비E0(%)"] = round((target_end_op - op_e0) / abs(op_e0) * 100, 2)
    else:
        rec["OP성장률_최종대비E0(%)"] = None

    rec["연속이익성장(연간+분기)"] = bool(cond_annual_op_up and cond2 and cond_q_op_seq)
            
    return rec, R, (Y1, Y2)


def fill_missing_base_from_estimate(df):
    """
    실적 시즌 과도기에 동일 분기(예: 2026/09)에 대해
    1) 확정 실적(OP_2026/09)만 있고 예상실적(OP_2026/09(E))이 비어있는 경우 -> 예상실적에 같은 데이터 복사
    2) 예상실적(OP_2026/09(E))만 있고 기준(OP_2026/09 / YoY(기준,%))이 비어있는 경우 -> 상호 보완
    """
    for col in list(df.columns):
        if col.startswith("OP_") and not col.endswith("(E)") and not col.endswith("(전년)"):
            ym = col.replace("OP_", "")
            est_col = f"OP_{ym}(E)"
            if est_col in df.columns:
                df[est_col] = df[est_col].fillna(df[col])

            yoy_base = f"YoY_{ym}(기준,%)"
            yoy_est = f"YoY_{ym}(E,%)"
            if yoy_base in df.columns and yoy_est in df.columns:
                df[yoy_est] = df[yoy_est].fillna(df[yoy_base])
                df[yoy_base] = df[yoy_base].fillna(df[yoy_est])

            opm_base = f"분기영업이익률_{ym}(기준,%)"
            opm_est = f"분기영업이익률_{ym}(E,%)"
            if opm_base in df.columns and opm_est in df.columns:
                df[opm_est] = df[opm_est].fillna(df[opm_base])
                df[opm_base] = df[opm_base].fillna(df[opm_est])

    yoy_base_cols = [c for c in df.columns if c.startswith("YoY_") and c.endswith("(기준,%)")]
    for yoy_base_col in yoy_base_cols:
        ym = yoy_base_col.replace("YoY_", "").replace("(기준,%)", "")
        pym = prev_year(ym)
        
        op_act_col = f"OP_{ym}"
        op_est_col = f"OP_{ym}(E)"
        yoy_est_col = f"YoY_{ym}(E,%)"
        
        if yoy_est_col in df.columns:
            df[yoy_base_col] = df[yoy_base_col].fillna(df[yoy_est_col])
            df[yoy_est_col] = df[yoy_est_col].fillna(df[yoy_base_col])
            
        missing_mask = df[yoy_base_col].isna()
        if missing_mask.any():
            for idx in df[missing_mask].index:
                cur_val = None
                if op_act_col in df.columns and pd.notna(df.at[idx, op_act_col]):
                    cur_val = df.at[idx, op_act_col]
                elif op_est_col in df.columns and pd.notna(df.at[idx, op_est_col]):
                    cur_val = df.at[idx, op_est_col]
                    
                prev_val = None
                for p_col in (f"OP_{pym}", f"OP_{pym}(E)", f"OP_{pym}(전년)"):
                    if p_col in df.columns and pd.notna(df.at[idx, p_col]):
                        prev_val = df.at[idx, p_col]
                        break
                        
                if cur_val is not None and prev_val is not None and prev_val != 0:
                    y_num, _ = calc_yoy(float(cur_val), float(prev_val))
                    if y_num is not None:
                        df.at[idx, yoy_base_col] = y_num
                        if yoy_est_col in df.columns and pd.isna(df.at[idx, yoy_est_col]):
                            df.at[idx, yoy_est_col] = y_num
                        
    return df


def _current_quarter_ym(dt=None):
    d = dt or datetime.now()
    q_month = ((d.month - 1) // 3 + 1) * 3
    return f"{d.year}/{q_month:02d}"


def _find_current_q_op_col(cols, dt=None):
    cur_q = _current_quarter_ym(dt)
    exact = f"OP_{cur_q}(E)"
    if exact in cols:
        return cur_q, exact
    op_e_cols = sorted([c for c in cols if str(c).startswith("OP_") and str(c).endswith("(E)")])
    for c in op_e_cols:
        ym = str(c).replace("OP_", "").replace("(E)", "")
        if ym >= cur_q:
            return ym, c
    if op_e_cols:
        c0 = op_e_cols[0]
        return str(c0).replace("OP_", "").replace("(E)", ""), c0
    return cur_q, None


def _normalize_op_history_points(pts):
    """타임스탬프(d) 기준 중복 제거·시간순 정렬 후 연속 동일 수치 압축"""
    by_dt = {}
    for pt in pts or []:
        d = str(pt.get("d") or "").strip()
        v = pt.get("v")
        if not d or v is None:
            continue
        by_dt[d] = round(float(v), 2)
    cleaned = []
    for d in sorted(by_dt.keys()):
        v = by_dt[d]
        if not cleaned or round(cleaned[-1]["v"], 2) != v:
            cleaned.append({"d": d, "v": v})
    return cleaned


def _recompute_op_history_entry(entry, quarter_label):
    hist = _normalize_op_history_points(entry.get("history") or [])
    entry["history"] = hist
    up_cnt, down_cnt = 0, 0
    for i in range(1, len(hist)):
        prev_v = hist[i - 1].get("v")
        cur_v = hist[i].get("v")
        if prev_v is None or cur_v is None:
            continue
        if round(cur_v, 2) > round(prev_v, 2):
            up_cnt += 1
        elif round(cur_v, 2) < round(prev_v, 2):
            down_cnt += 1

    first_v = hist[0].get("v") if hist else None
    last_v = hist[-1].get("v") if hist else None
    total_pct = None
    if first_v is not None and last_v is not None and first_v != 0:
        total_pct = round((last_v - first_v) / abs(first_v) * 100.0, 2)

    prev_y_v = entry.get("prevYearVal")
    net_up = bool(first_v is not None and last_v is not None and round(last_v, 2) > round(first_v, 2))
    net_down = bool(first_v is not None and last_v is not None and round(last_v, 2) < round(first_v, 2))

    # 전년 동기 대비 이익이 현저히 적거나(전년동기의 50% 미만) 최초 기준 이익이 20억 미만이면 % 왜곡 방지를 위해 강조 제외
    low_base_excluded = False
    if first_v is None or last_v is None or abs(first_v) < 20.0:
        low_base_excluded = True
    elif net_up and (last_v <= 0 or (prev_y_v is not None and prev_y_v > 0 and last_v < prev_y_v * 0.5)):
        low_base_excluded = True
    elif net_down and (first_v <= 0 or (prev_y_v is not None and prev_y_v > 0 and first_v < prev_y_v * 0.5)):
        low_base_excluded = True

    level = 0
    if not low_base_excluded and total_pct is not None:
        if net_up:
            if total_pct >= 20.0:
                level = 4
            elif total_pct >= 15.0:
                level = 3
            elif total_pct >= 10.0:
                level = 2
            elif total_pct >= 5.0:
                level = 1
        elif net_down:
            if total_pct <= -20.0:
                level = -4
            elif total_pct <= -15.0:
                level = -3
            elif total_pct <= -10.0:
                level = -2
            elif total_pct <= -5.0:
                level = -1

    lvl_labels = {
        1: "상향 1단계(+5%↑)", 2: "상향 2단계(+10%↑)", 3: "상향 3단계(+15%↑)", 4: "상향 4단계(+20%↑)",
        -1: "하향 1단계(-5%↓)", -2: "하향 2단계(-10%↓)", -3: "하향 3단계(-15%↓)", -4: "하향 4단계(-20%↓)",
    }
    name = entry.get("name") or ""
    lines = [f"[{name} · {quarter_label}(E) 분기 예상 영업이익 추적]"]
    if len(hist) <= 1:
        if first_v is not None:
            lines.append(f"• {hist[0]['d']}: {first_v:,.2f}억 (변동 없음)")
        else:
            lines.append("• 추적 데이터 없음")
    else:
        pct_txt = f"{total_pct:+.2f}%" if total_pct is not None else "-"
        lvl_txt = f" · {lvl_labels[level]}" if level in lvl_labels else ""
        lines.append(f"• 누적 변동률: {pct_txt}{lvl_txt} (상향 {up_cnt}회 ▲ / 하향 {down_cnt}회 ▼)")
        if prev_y_v is not None:
            ex_note = " (※ 저기저/전년비 급감으로 강조 제외)" if (low_base_excluded and (net_up or net_down) and abs(total_pct or 0) >= 5.0) else ""
            lines.append(f"• 전년동기({prev_year(quarter_label)}) 실적: {prev_y_v:,.2f}억{ex_note}")
        lines.append("────────────────────────")
        for idx_h, pt in enumerate(hist[-10:]):
            dt_s, v_s = pt.get("d", ""), pt.get("v")
            if v_s is None:
                continue
            if idx_h == 0 and len(hist) <= 10:
                lines.append(f"• {dt_s}: {v_s:,.2f}억 (기준)")
            else:
                orig_i = len(hist) - min(10, len(hist)) + idx_h
                pv = hist[orig_i - 1].get("v") if orig_i > 0 else None
                if pv is not None:
                    df = round(v_s - pv, 2)
                    arrow = "▲" if df > 0 else ("▼" if df < 0 else "=")
                    p_str = f" / {df / abs(pv) * 100:+.2f}%" if pv != 0 else ""
                    lines.append(f"• {dt_s}: {v_s:,.2f}억 ({arrow} {df:+,.2f}{p_str})")
                else:
                    lines.append(f"• {dt_s}: {v_s:,.2f}억")

    entry["upCount"] = up_cnt
    entry["downCount"] = down_cnt
    entry["firstVal"] = first_v
    entry["lastVal"] = last_v
    entry["totalPct"] = total_pct
    entry["netUp"] = net_up
    entry["level"] = level
    entry["memo"] = "\n".join(lines)
    return entry


def _load_op_estimate_history(here):
    p = os.path.join(here, "op_estimate_history.json")
    if os.path.isfile(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and isinstance(data.get("stocks"), dict):
                return data
        except Exception:
            pass
    cur_q = _current_quarter_ym()
    return {"quarter": cur_q, "col": f"OP_{cur_q}(E)", "updatedAt": "", "stocks": {}}


def _save_op_estimate_history(here, data):
    p = os.path.join(here, "op_estimate_history.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _ingest_snapshot_to_op_history(hist_data, rows_iter, snap_label, quarter_ym, op_col):
    """(code, name, val[, prev_year_val]) 목록을 현재 분기 예상 영업이익 추적 이력에 반영합니다."""
    if hist_data.get("quarter") != quarter_ym:
        hist_data["quarter"] = quarter_ym
        hist_data["col"] = op_col
        hist_data["stocks"] = {}

    stocks = hist_data["stocks"]
    for item in rows_iter:
        if len(item) >= 4:
            cd, nm, val, prev_y_val = item[0], item[1], item[2], item[3]
        else:
            cd, nm, val = item[0], item[1], item[2]
            prev_y_val = None
        if not cd or val is None:
            continue
        v_r = round(float(val), 2)
        ent = stocks.get(cd)
        if not ent:
            ent = {"name": nm, "history": [{"d": snap_label, "v": v_r}]}
            stocks[cd] = ent
        else:
            if nm:
                ent["name"] = nm
            h = list(ent.get("history") or [])
            h.append({"d": snap_label, "v": v_r})
            ent["history"] = _normalize_op_history_points(h)
        if prev_y_val is not None:
            ent["prevYearVal"] = round(float(prev_y_val), 2)
        _recompute_op_history_entry(ent, quarter_ym)
    hist_data["updatedAt"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return hist_data


def update_op_estimate_history_from_df(here, df_all, snap_dt=None):
    """스크리너 실행 직후 DataFrame에서 현재 분기 예상 영업이익 변화를 추적·저장합니다."""
    if df_all is None or df_all.empty or "종목코드" not in df_all.columns:
        return _load_op_estimate_history(here)
    cols = df_all.columns.tolist()
    q_ym, op_col = _find_current_q_op_col(cols, snap_dt)
    if not op_col:
        return _load_op_estimate_history(here)

    py_ym = prev_year(q_ym)
    prev_y_col = next((c for c in (f"OP_{py_ym}", f"OP_{py_ym}(전년)", f"OP_{py_ym}(E)") if c in cols), None)

    hist_data = _load_op_estimate_history(here)
    snap_label = (snap_dt or datetime.now()).strftime("%Y-%m-%d %H:%M")
    rows_iter = []
    for _, row in df_all.iterrows():
        raw_cd = str(row.get("종목코드", "") or "").strip()
        if not raw_cd:
            continue
        cd = raw_cd.split(".")[0].zfill(6)
        nm = str(row.get("종목명", "") or "").strip()
        v = _num(row.get(op_col))
        pv = _num(row.get(prev_y_col)) if prev_y_col else None
        if v is not None:
            rows_iter.append((cd, nm, v, pv))

    _ingest_snapshot_to_op_history(hist_data, rows_iter, snap_label, q_ym, op_col)
    for _cd, _ent in hist_data.get("stocks", {}).items():
        _recompute_op_history_entry(_ent, q_ym)
    _save_op_estimate_history(here, hist_data)
    return hist_data


def sync_op_history_from_excels(here):
    """
    폴더 및 엑셀백업 내 모든 과거 통합시트 엑셀(.xlsx)을 시간순으로 스캔하여
    현재 분기 예상 영업이익 추적 이력(op_estimate_history.json)을 보강/최신화합니다.
    """
    cur_q = _current_quarter_ym()
    op_col = f"OP_{cur_q}(E)"
    py_ym = prev_year(cur_q)
    hist_data = _load_op_estimate_history(here)
    if hist_data.get("quarter") != cur_q:
        hist_data = {"quarter": cur_q, "col": op_col, "updatedAt": "", "stocks": {}}

    excel_files = []
    seen_names = set()
    for d in [here, os.path.join(here, "엑셀백업")]:
        if not os.path.isdir(d):
            continue
        for fn in os.listdir(d):
            if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                continue
            if "_통합시트_" in fn and fn not in seen_names:
                m_ts = re.search(r"(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})", fn)
                if m_ts:
                    ts_key = f"{m_ts.group(1)}-{m_ts.group(2)}-{m_ts.group(3)} {m_ts.group(4)}:{m_ts.group(5)}"
                    excel_files.append((ts_key, os.path.join(d, fn)))
                    seen_names.add(fn)

    if not excel_files:
        return hist_data

    excel_files.sort(key=lambda x: x[0])
    for ts_label, fpath in excel_files:
        try:
            wb = openpyxl.load_workbook(fpath, read_only=True, data_only=True)
            ws = wb[wb.sheetnames[0]]
            it_rows = ws.iter_rows(values_only=True)
            header = [str(c or "").strip() for c in next(it_rows, [])]
            if "종목코드" not in header or op_col not in header:
                wb.close()
                continue
            c_idx = header.index("종목코드")
            n_idx = header.index("종목명") if "종목명" in header else -1
            o_idx = header.index(op_col)
            py_col = next((c for c in (f"OP_{py_ym}", f"OP_{py_ym}(전년)", f"OP_{py_ym}(E)") if c in header), None)
            py_idx = header.index(py_col) if py_col else -1
            rows_iter = []
            for row in it_rows:
                if len(row) <= max(c_idx, o_idx):
                    continue
                raw_cd = str(row[c_idx] or "").strip()
                if not raw_cd:
                    continue
                cd = raw_cd.split(".")[0].zfill(6)
                nm = str(row[n_idx] or "").strip() if (n_idx >= 0 and len(row) > n_idx) else ""
                v = _num(row[o_idx])
                pv = _num(row[py_idx]) if (py_idx >= 0 and len(row) > py_idx) else None
                if v is not None:
                    rows_iter.append((cd, nm, v, pv))
            wb.close()
            _ingest_snapshot_to_op_history(hist_data, rows_iter, ts_label, cur_q, op_col)
        except Exception:
            continue

    for _cd, _ent in hist_data.get("stocks", {}).items():
        _recompute_op_history_entry(_ent, cur_q)
    _save_op_estimate_history(here, hist_data)
    return hist_data


OP_BASELINE_DATE = "2026-11-18"


def _extract_est_map_from_excel(xlsx_path):
    """엑셀 통합시트(1번째 시트)에서 {종목코드: {OP_*(E)/연간OP_*(E): 수치}} 딕셔너리 추출"""
    est_by_code = {}
    prev_df = pd.read_excel(xlsx_path, sheet_name=0, dtype={"종목코드": str})
    if "종목코드" not in prev_df.columns:
        return est_by_code
    est_cols = [
        c for c in prev_df.columns
        if (str(c).startswith("OP_") or str(c).startswith("연간OP_")) and str(c).endswith("(E)")
    ]
    for _, row in prev_df.iterrows():
        raw_cd = str(row.get("종목코드", "")).strip()
        if not raw_cd or raw_cd.lower() == "nan":
            continue
        cd = raw_cd.split(".")[0].zfill(6)
        row_est = {}
        for col in est_cols:
            v = _num(row.get(col))
            if v is not None:
                row_est[str(col)] = round(float(v), 2)
        if row_est:
            est_by_code[cd] = row_est
    return est_by_code


def _build_or_load_op_baseline(here, target_date=OP_BASELINE_DATE):
    """
    고정 기준일(기본 2026-11-18)의 KOSPI/KOSDAQ 예상이익 기준 스냅샷(op_baseline.json)을 로드하거나
    해당 날짜 엑셀 파일에서 자동 생성·저장합니다. (GitHub Actions에서도 동일 기준 유지)
    """
    b_path = os.path.join(here, "op_baseline.json")
    data = {}
    if os.path.isfile(b_path):
        try:
            with open(b_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict) and loaded.get("baselineDate") == target_date:
                data = loaded
        except Exception:
            data = {}

    if not data:
        data = {"baselineDate": target_date, "markets": {}}
    markets_map = data.setdefault("markets", {})

    compact_dt = target_date.replace("-", "")
    search_dirs = [here, os.path.join(here, "엑셀백업")]
    changed = False
    for mkt in MARKETS:
        prefix = f"{mkt.lower()}_top{TOP_N}"
        if markets_map.get(prefix, {}).get("estimates"):
            continue
        matches = []
        for d in search_dirs:
            if not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                    continue
                if (fn.startswith(f"{prefix}_통합시트_{compact_dt}") or fn.startswith(f"{prefix}_전체_{compact_dt}")):
                    full_p = os.path.join(d, fn)
                    if os.path.isfile(full_p):
                        matches.append(full_p)
        if matches:
            matches.sort(key=lambda p: (os.path.basename(p), os.path.getmtime(p)), reverse=True)
            chosen = matches[0]
            try:
                est_by_code = _extract_est_map_from_excel(chosen)
                if est_by_code:
                    markets_map[prefix] = {
                        "filename": os.path.basename(chosen),
                        "estimates": est_by_code,
                    }
                    changed = True
            except Exception as e:
                print(f"  [알림] 기준일({target_date}) 엑셀({os.path.basename(chosen)}) 로드 실패: {e}")

    if changed:
        try:
            with open(b_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
        except Exception as e:
            print(f"  [알림] op_baseline.json 저장 실패: {e}")
    return data


def _record_daily_op_snapshot(here, prefix, snap_date, est_by_code, max_days=7):
    """op_baseline.json 의 dailySnapshots 에 날짜별(YYYY-MM-DD) 예상이익 스냅샷을 저장(최근 N일 유지)."""
    if not snap_date or not est_by_code:
        return
    data = _build_or_load_op_baseline(here, OP_BASELINE_DATE)
    daily = data.setdefault("dailySnapshots", {})
    day_entry = daily.setdefault(snap_date, {})
    day_entry[prefix] = est_by_code
    # 최근 max_days 개 날짜만 보관
    keep_dates = sorted(daily.keys(), reverse=True)[:max_days]
    data["dailySnapshots"] = {k: daily[k] for k in keep_dates}
    b_path = os.path.join(here, "op_baseline.json")
    try:
        with open(b_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    except Exception as e:
        print(f"  [알림] dailySnapshots 저장 실패: {e}")


def _count_est_map_diffs(old_map, cur_map):
    """두 예상이익 스냅샷({code: {col: val}}) 사이에서 변동된 셀 개수를 반환합니다."""
    if not old_map or not cur_map:
        return 0
    diff_cnt = 0
    for cd, cur_cols in cur_map.items():
        old_cols = old_map.get(cd)
        if not old_cols or not isinstance(cur_cols, dict):
            continue
        for col, new_v in cur_cols.items():
            old_v = old_cols.get(col)
            if old_v is None or new_v is None:
                continue
            if round(float(new_v), 2) != round(float(old_v), 2):
                diff_cnt += 1
    return diff_cnt


def _load_prev_day_estimates(here, prefix, current_date_str, cur_est_map=None):
    """
    현재 데이터 날짜(current_date_str, YYYY-MM-DD)보다 이전인 가장 최근 영업일(어제 기준)
    예상이익 스냅샷을 (prev_date_str, {code: {col: val}}) 형태로 반환합니다.
    만약 직전일 스냅샷이 현재 데이터와 완전히 동일(예: 새벽 지연 실행 / 휴일 / 장전 미갱신)한 경우,
    실제 변동이 존재하는 가장 최근 이전 스냅샷으로 자동 보정합니다.
    """
    data = _build_or_load_op_baseline(here, OP_BASELINE_DATE)
    daily = data.get("dailySnapshots") or {}
    cur_d = str(current_date_str or "")[:10]

    # 1) op_baseline.json 에 누적 저장된 dailySnapshots 에서 current_date_str 미만 최신일 탐색
    prev_dates = sorted(
        [d for d, m_map in daily.items() if (not cur_d or d < cur_d) and isinstance(m_map, dict) and m_map.get(prefix)],
        reverse=True,
    )
    if prev_dates:
        if cur_est_map:
            for p_dt in prev_dates:
                cand_map = daily[p_dt][prefix]
                if _count_est_map_diffs(cand_map, cur_est_map) > 0:
                    return p_dt, cand_map
        p_dt = prev_dates[0]
        return p_dt, daily[p_dt][prefix]

    # 2) 로컬 폴더 / 엑셀백업 에서 current_date_str 이전 가장 최근 통합시트 엑셀 스캔 후 캐시
    cands = []
    for d_path in [here, os.path.join(here, "엑셀백업")]:
        if not os.path.isdir(d_path):
            continue
        for fn in os.listdir(d_path):
            if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                continue
            if fn.startswith(f"{prefix}_통합시트_") or fn.startswith(f"{prefix}_전체_"):
                m_ts = re.search(r"(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})", fn)
                if not m_ts:
                    continue
                f_date = f"{m_ts.group(1)}-{m_ts.group(2)}-{m_ts.group(3)}"
                if cur_d and f_date >= cur_d:
                    continue
                cands.append((f_date, fn, os.path.join(d_path, fn)))
    if cands:
        cands.sort(key=lambda x: (x[0], x[1]), reverse=True)
        f_date, _, full_p = cands[0]
        try:
            est_map = _extract_est_map_from_excel(full_p)
            if est_map:
                _record_daily_op_snapshot(here, prefix, f_date, est_map)
                return f_date, est_map
        except Exception:
            pass

    return "", {}


def _load_latest_prev_estimates(here, prefix):
    """
    고정 기준일(OP_BASELINE_DATE, 기본 2026-11-18)의 예상이익(OP_*(E), 연간OP_*(E)) 데이터를
    {(종목코드, 컬럼명): 수치} 형태로 반환합니다.
    기준일 데이터가 없으면 폴더 내 가장 최근 이전 엑셀 파일로 대체합니다.
    """
    baseline = _build_or_load_op_baseline(here, OP_BASELINE_DATE)
    mkt_entry = (baseline.get("markets") or {}).get(prefix)
    if mkt_entry and mkt_entry.get("estimates"):
        b_date = baseline.get("baselineDate") or OP_BASELINE_DATE
        b_fn = mkt_entry.get("filename") or f"{prefix}_{b_date}"
        prev_map = {}
        for cd, cols_dict in mkt_entry["estimates"].items():
            for col, v in cols_dict.items():
                if v is not None:
                    prev_map[(cd, col)] = float(v)
        if prev_map:
            return f"{b_date} 기준 ({b_fn})", prev_map

    candidates = []
    latest_fallback = None
    search_dirs = [here, os.path.join(here, "엑셀백업")]
    try:
        for d in search_dirs:
            if not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                    continue
                full_p = os.path.join(d, fn)
                if not os.path.isfile(full_p):
                    continue
                if fn.startswith(f"{prefix}_통합시트_") or fn.startswith(f"{prefix}_전체_"):
                    candidates.append(full_p)
                elif fn == f"{prefix}_latest.xlsx" and latest_fallback is None:
                    latest_fallback = full_p
    except Exception:
        return None, {}

    if not candidates and latest_fallback:
        candidates.append(latest_fallback)

    if not candidates:
        return None, {}

    # 파일명 타임스탬프 및 수정시간 기준 가장 최신 파일 선택
    candidates.sort(key=lambda p: (os.path.basename(p), os.path.getmtime(p)), reverse=True)
    latest_path = candidates[0]

    prev_map = {}
    try:
        est_by_code = _extract_est_map_from_excel(latest_path)
        for cd, cols_dict in est_by_code.items():
            for col, v in cols_dict.items():
                prev_map[(cd, col)] = float(v)
    except Exception as e:
        print(f"  [알림] 이전 엑셀 파일({os.path.basename(latest_path)}) 비교 데이터 로드 실패: {e}")
        return None, {}

    return os.path.basename(latest_path), prev_map


def run_market(market, sess, here):
    print(f"\n{'='*80}")
    print(f" ▶ [{market}] 시가총액 상위 {TOP_N}개 종목 스크리닝 시작")
    print(f"{'='*80}")

    universe, naver_quote_map = get_market_cap_top(market, TOP_N)
    n = len(universe)
    if not n:
        raise RuntimeError(f"{market} 종목 리스트를 가져오지 못했습니다.")
    print(f"  총 {n}개 종목 대상 스크리닝 시작 (시총 1~5위: {', '.join(nm for _, nm in universe[:5])})\n")

    print(f"[2·3단계] [{market}] 분기·연간 데이터 및 주가(현재가/오늘등락율/52주최고가) 수집 + 필터...")
    rows, errors = [], []
    for i, (code, name) in enumerate(universe, 1):
        fallback_quote = naver_quote_map.get(code, (None, None))
        try:
            q = _fetch_snp_q(code, sess)
            time.sleep(0.3)
            a = _fetch(code, sess, "Y")
            time.sleep(0.3)
            price_info = get_price_info_from_snapshot(code, sess, naver_fallback=fallback_quote)
            
            rec, R, YY = build_record(code, name, q, a, price_info)
        except Exception as e:
            rec = {
                "종목코드": code,
                "종목명": name,
                "섹터1": "",
                "섹터2": "",
                "현재가": fallback_quote[0],
                "오늘등락율(%)": fallback_quote[1],
                "통과": False,
                "E3반등": False,
                "통과+E3반등": False,
                "연속이익성장(연간+분기)": False,
                "연속성장구간": ""
            }
            errors.append((code, name, str(e)[:80]))
        rows.append(rec)
        
        tags = []
        if rec.get("통과+E3반등"):
            tags.append("★★통과+E3반등")
        elif rec.get("통과"):
            tags.append("★통과")
        elif rec.get("E3반등"):
            tags.append("E3반등")
        if rec.get("연속이익성장(연간+분기)"):
            tags.append(f"◆연속성장({rec.get('연속성장구간')})")
        status_str = " / ".join(tags) if tags else "일반"
        
        rt_val = rec.get("오늘등락율(%)")
        rt_str = f"{rt_val:+.2f}%" if isinstance(rt_val, (int, float)) else "None"
        sec_str = f"{rec.get('섹터1', '')}/{rec.get('섹터2', '')}".strip("/")
        print(f"  [{market}] ({i}/{n}) {name} ({sec_str}) [{status_str}] 현재가: {rec.get('현재가')}원 (오늘등락율: {rt_str}), 52주최고가: {rec.get('52주최고가')}원 (하락률: {rec.get('52주최고가대비하락률(%)')}%)")
        time.sleep(DELAY)

    full = pd.DataFrame(rows)
    
    # OP_YYYY/09 확정 실적 <-> OP_YYYY/09(E) 예상실적 양방향 보완
    full = fill_missing_base_from_estimate(full)

    stamp = datetime.now().strftime("%Y%m%d_%H%M")

    def custom_sort(cols):
        fixed_front = [
            '종목코드', '종목명', '섹터1', '섹터2', '현재가', '오늘등락율(%)', '52주최고가',
            '52주최고가대비하락률(%)', '52주최고가대비30%이상하락',
            '통과', 'E3반등', '통과+E3반등', '연속이익성장(연간+분기)', '연속성장구간', '성장조건', 'E3반등사유'
        ]
        # 그룹 A: 분기별 영업이익 상세(접힘) + 요약(표시)
        op_detail = sorted([c for c in cols if c.startswith("OP_")])
        op_summary = [c for c in ['분기OP_연속성장', 'OP성장률_최종대비E0(%)'] if c in cols]

        # 그룹 B: 분기별 YoY 상세(접힘) + 가속폭 요약(표시)
        yoy_detail = sorted([c for c in cols if c.startswith("YoY_")])
        yoy_summary = [c for c in ['가속폭_E1-기준(%p)', '가속폭_E2-기준(%p)', '가속폭_E3-E2(%p)'] if c in cols]

        # 그룹 C: 분기별 영업이익률 상세(접힘) + 분기마진 요약(표시)
        qm_detail = sorted([c for c in cols if c.startswith("분기영업이익률_")])
        qm_summary = [c for c in ['분기마진_기준<E1<E2'] if c in cols]

        # 그룹 D: 연간 영업이익·이익률 상세(접힘) + 연간 요약(표시)
        ann_summary_names = ('연간OP_성장률(%)', '연간OP_차년>당해', '연간마진_개선폭(%p)', '연간마진_차년>당해')
        ann_detail = sorted([
            c for c in cols
            if (c.startswith("연간OP_") and c not in ann_summary_names) or c.startswith("연간영업이익률_")
        ])
        ann_summary = [c for c in ann_summary_names if c in cols]

        ordered = (
            [c for c in fixed_front if c in cols]
            + op_detail + op_summary
            + yoy_detail + yoy_summary
            + qm_detail + qm_summary
            + ann_detail + ann_summary
        )
        remaining = sorted([c for c in cols if c not in ordered])
        return ordered + remaining

    def apply_excel_ux(ws, cols, prev_map=None, prev_filename=None, op_hist_stocks=None):
        """
        각 시트에:
        1) 자동 필터
        2) 틀 고정(1행 + 종목코드~섹터2)
        3) 4대 상세 열 그룹화([+] 접기)
        4) 1행 주요 제목 셀에 스크리닝 조건/지표 설명 메모(Comment) 삽입
        5) 직전 엑셀 파일 대비 예상이익(OP_*(E), 연간OP_*(E)) 상향 시 빨간색, 하향 시 파란색 셀 배경 채우기 + 변동 내역 메모 삽입
        6) 분기별·연간 영업이익(OP), YoY, 영업이익률 등 연도별 구간을 진한 세로선 테두리로 구분
        """
        from openpyxl.comments import Comment
        from openpyxl.styles import Border, PatternFill, Side
        from openpyxl.utils import get_column_letter

        # 1) 1행 전체 제목줄 자동 필터
        if ws.max_column >= 1 and ws.max_row >= 1:
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(ws.max_row, 1)}"

        # 2) 틀 고정: 상단 1행(제목) + 좌측 A~D열(종목코드, 종목명, 섹터1, 섹터2) 고정
        ws.freeze_panes = "E2"

        # 3) 오른쪽 상세 데이터 4개 그룹 접기/펼치기([+] / [-]) 설정
        ws.sheet_properties.outlinePr.summaryRight = True
        ann_summary_names = ('연간OP_성장률(%)', '연간OP_차년>당해', '연간마진_개선폭(%p)', '연간마진_차년>당해')
        group_predicates = [
            lambda c: c.startswith("OP_"),                                                          # 그룹 A: 분기 OP
            lambda c: c.startswith("YoY_"),                                                         # 그룹 B: 분기 YoY
            lambda c: c.startswith("분기영업이익률_"),                                                # 그룹 C: 분기 이익률
            lambda c: (c.startswith("연간OP_") and c not in ann_summary_names) or c.startswith("연간영업이익률_"),  # 그룹 D: 연간 상세
        ]
        for pred in group_predicates:
            idxs = [i + 1 for i, c in enumerate(cols) if pred(c)]
            if idxs:
                start_col = get_column_letter(min(idxs))
                end_col = get_column_letter(max(idxs))
                ws.column_dimensions.group(start_col, end_col, outline_level=1, hidden=True)

        # 4) 1행 주요 제목 셀에 조건/지표 설명 메모(Comment) 삽입
        header_comments = {
            "섹터1": "에프앤가이드 거래소 업종 분류\n(예: 전기전자, 제약, 운송장비부품 등)",
            "섹터2": "에프앤가이드 WI26(WICS) 세부 섹터 분류\n(예: 반도체, 건강관리, 자동차 등)",
            "52주최고가대비하락률(%)": "(52주최고가 - 현재가) / 52주최고가 × 100 (%)",
            "52주최고가대비30%이상하락": "52주 최고가 대비 현재가가 30% 이상 하락(조정)한 종목 여부",
            "통과": (
                "[메인 스크리닝 통과 조건 (①+②+③ 동시 충족)]\n"
                "① 분기 영업이익 YoY 가속(E1>E0 또는 E2>E0) 또는 고성장(E1·E2 모두 ≥50%)\n"
                "   * 단, E1·E2 YoY가 둘 다 마이너스(<0)면 제외\n"
                "② 연간 영업이익률 개선 (차년도 > 당해연도)\n"
                "③ 분기 영업이익률 연속 개선 (E0 < E1 < E2)"
            ),
            "E3반등": (
                "[E3(3번째 추정 분기) 반등 조건]\n"
                "• E3 영업이익률 > E2 영업이익률 (분기 마진 상승) 이면서\n"
                "• E3 YoY가 '흑자전환'이거나, E2 대비 +20%p 이상 급반등(이면서 E3 YoY ≥ 20%)"
            ),
            "통과+E3반등": (
                "[통과 + E3 추가반등]\n"
                "메인 '통과' 조건(①+②+③)을 만족하면서 동시에 'E3반등' 조건까지 충족한 핵심 종목"
            ),
            "연속이익성장(연간+분기)": (
                "[연속이익성장 (연간+분기) 통과 조건]\n"
                "① 연간 영업이익 성장 (차년도 > 당해연도 & 차년도 > 0)\n"
                "② 연간 영업이익률 상승 (차년도 > 당해연도)\n"
                "③ 분기 영업이익 연속 증가:\n"
                "   - E3 예측치 존재 시: E0 < E1 < E2 < E3 (4분기 연속)\n"
                "   - E3 미집계(빈칸) 시: E0 < E1 < E2 (3분기 연속)"
            ),
            "연속성장구간": (
                "• E0~E3: 4개 분기 연속 영업이익 증가\n"
                "• E0~E2(E3미집계): E3 컨센서스 미집계 상태에서 E0~E2 3개 분기 연속 영업이익 증가"
            ),
            "성장조건": (
                "• 가속: E1 또는 E2의 영업이익 YoY가 기준 분기(E0) YoY보다 상승\n"
                "• 고성장: E1과 E2의 영업이익 YoY가 모두 50% 이상"
            ),
            "E3반등사유": (
                "• 흑자전환: E3 분기 전년동기대비 흑자전환 + 분기마진 상승\n"
                "• 급반등: E3 YoY가 E2 YoY 대비 +20%p 이상 상승(최소 20% 이상) + 분기마진 상승"
            ),
            "분기OP_연속성장": "분기 영업이익(억원)이 매 분기 연속 증가(E0 < E1 < E2 [< E3])했는지 여부\n(상단 [+] 버튼으로 분기별 영업이익 상세 열을 펼칠 수 있습니다)",
            "OP성장률_최종대비E0(%)": "기준 분기(E0) 영업이익 대비 최종 추정 분기(E3 또는 E2) 영업이익의 성장률(%)",
            "가속폭_E1-기준(%p)": "E1 분기 영업이익 YoY(%) - 기준 분기(E0) 영업이익 YoY(%) (%p 차이)\n(상단 [+] 버튼으로 분기별 YoY 상세 열을 펼칠 수 있습니다)",
            "가속폭_E2-기준(%p)": "E2 분기 영업이익 YoY(%) - 기준 분기(E0) 영업이익 YoY(%) (%p 차이)",
            "가속폭_E3-E2(%p)": "E3 분기 영업이익 YoY(%) - E2 분기 영업이익 YoY(%) (%p 차이)",
            "분기마진_기준<E1<E2": "분기 영업이익률이 기준(E0) < E1 < E2 순서로 연속 상승했는지 여부\n(상단 [+] 버튼으로 분기별 영업이익률 상세 열을 펼칠 수 있습니다)",
            "연간OP_성장률(%)": "당해연도(E) 대비 차년도(E) 연간 영업이익 성장률(%)\n(상단 [+] 버튼으로 연간 상세 열을 펼칠 수 있습니다)",
            "연간OP_차년>당해": "차년도(E) 연간 영업이익이 당해연도(E)보다 크고 흑자(>0)인지 여부",
            "연간마진_개선폭(%p)": "차년도(E) 연간 영업이익률(%) - 당해연도(E) 연간 영업이익률(%) (%p 차이)",
            "연간마진_차년>당해": "차년도(E) 연간 영업이익률이 당해연도(E)보다 상승했는지 여부",
        }
        for c_idx, col_name in enumerate(cols, 1):
            desc = header_comments.get(col_name)
            if not desc:
                if (col_name.startswith("OP_") or col_name.startswith("연간OP_")) and col_name.endswith("(E)"):
                    desc = (
                        f"[{col_name}]\n컨센서스 예상 영업이익(억원)\n"
                        f"• 기준일({OP_BASELINE_DATE}) 대비 상향(▲): <5% 연빨강 / 5~10% 진빨강 / 10%↑ 매우진빨강\n"
                        f"• 기준일({OP_BASELINE_DATE}) 대비 하향(▼): <5% 연파랑 / 5~10% 진파랑 / 10%↓ 매우진파랑"
                    )
            if desc:
                line_cnt = desc.count("\n") + 1
                cm = Comment(desc, "Screener")
                cm.width = 380
                cm.height = max(120, (line_cnt + 2) * 26)
                ws.cell(row=1, column=c_idx).comment = cm

        # 5) 직전 엑셀 파일과 예상이익(OP_*(E), 연간OP_*(E)) 비교하여 3단계 강도별 셀 색상 채우기 + 변동 내역 메모 삽입
        up_cnt, down_cnt = 0, 0
        if prev_map and "종목코드" in cols and ws.max_row >= 2:
            from openpyxl.styles import Font
            fill_up_1 = PatternFill(start_color="FFE0E4", end_color="FFE0E4", fill_type="solid")    # 상향 <5%: 연빨강
            fill_up_2 = PatternFill(start_color="FF9AA8", end_color="FF9AA8", fill_type="solid")    # 상향 5~10%: 중간 진빨강
            fill_up_3 = PatternFill(start_color="E11D48", end_color="E11D48", fill_type="solid")    # 상향 10%↑: 아주 진빨강
            fill_down_1 = PatternFill(start_color="D6E9FA", end_color="D6E9FA", fill_type="solid")  # 하향 <5%: 연파랑
            fill_down_2 = PatternFill(start_color="7EB8F0", end_color="7EB8F0", fill_type="solid")  # 하향 5~10%: 중간 진파랑
            fill_down_3 = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")  # 하향 10%↓: 아주 진파랑
            font_up_2 = Font(color="7F1D1D", bold=True)
            font_down_2 = Font(color="172554", bold=True)
            font_strong = Font(color="FFFFFF", bold=True)

            code_col_idx = cols.index("종목코드") + 1
            est_col_pairs = [
                (i + 1, c) for i, c in enumerate(cols)
                if (c.startswith("OP_") or c.startswith("연간OP_")) and c.endswith("(E)")
            ]
            ref_label = f"\n  (비교: {prev_filename})" if prev_filename else ""
            for r_idx in range(2, ws.max_row + 1):
                raw_cd = str(ws.cell(row=r_idx, column=code_col_idx).value or "").strip()
                if not raw_cd:
                    continue
                cd = raw_cd.split(".")[0].zfill(6)
                for c_idx, col_name in est_col_pairs:
                    old_val = prev_map.get((cd, col_name))
                    if old_val is None:
                        continue
                    cell_obj = ws.cell(row=r_idx, column=c_idx)
                    new_val = _num(cell_obj.value)
                    if new_val is None:
                        continue
                    old_r, new_r = round(old_val, 2), round(new_val, 2)
                    if new_r != old_r:
                        diff = new_r - old_r
                        pct_val = (diff / abs(old_r) * 100.0) if old_r != 0 else None
                        abs_pct = abs(pct_val) if pct_val is not None else 0.0
                        pct_str = f" ({pct_val:+.2f}%)" if pct_val is not None else ""
                        if new_r > old_r:
                            if abs_pct >= 10.0:
                                cell_obj.fill = fill_up_3
                                cell_obj.font = font_strong
                            elif abs_pct >= 5.0:
                                cell_obj.fill = fill_up_2
                                cell_obj.font = font_up_2
                            else:
                                cell_obj.fill = fill_up_1
                            up_cnt += 1
                            head = f"[예상이익 상향 ▲]{ref_label}"
                        else:
                            if abs_pct >= 10.0:
                                cell_obj.fill = fill_down_3
                                cell_obj.font = font_strong
                            elif abs_pct >= 5.0:
                                cell_obj.fill = fill_down_2
                                cell_obj.font = font_down_2
                            else:
                                cell_obj.fill = fill_down_1
                            down_cnt += 1
                            head = f"[예상이익 하향 ▼]{ref_label}"
                        memo_txt = (
                            f"{head}\n"
                            f"• 기준({OP_BASELINE_DATE}): {old_r:,.2f}\n"
                            f"• 현재: {new_r:,.2f}\n"
                            f"• 증감: {diff:+,.2f}{pct_str}\n"
                        )
                        cm = Comment(memo_txt, "Screener")
                        cm.width = 360
                        cm.height = 160
                        cell_obj.comment = cm

        # 5-2) 현재 분기 예상 영업이익 누적 상향/하향 이력 -> 종목명 셀 단계별 진한 색상 + 변동 이력 메모
        if op_hist_stocks and "종목코드" in cols and "종목명" in cols and ws.max_row >= 2:
            from openpyxl.styles import Font as _Font
            name_fills = {
                1: PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid"),
                2: PatternFill(start_color="FECDD3", end_color="FECDD3", fill_type="solid"),
                3: PatternFill(start_color="FB7185", end_color="FB7185", fill_type="solid"),
                4: PatternFill(start_color="DC2626", end_color="DC2626", fill_type="solid"),
                -1: PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid"),
                -2: PatternFill(start_color="BFDBFE", end_color="BFDBFE", fill_type="solid"),
                -3: PatternFill(start_color="60A5FA", end_color="60A5FA", fill_type="solid"),
                -4: PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid"),
            }
            name_fonts = {
                1: _Font(color="9F1239", bold=True),
                2: _Font(color="881337", bold=True),
                3: _Font(color="4C0519", bold=True),
                4: _Font(color="FFFFFF", bold=True),
                -1: _Font(color="1E40AF", bold=True),
                -2: _Font(color="1E3A8A", bold=True),
                -3: _Font(color="0F172A", bold=True),
                -4: _Font(color="FFFFFF", bold=True),
            }
            cd_idx_e = cols.index("종목코드") + 1
            nm_idx_e = cols.index("종목명") + 1
            for r_idx in range(2, ws.max_row + 1):
                raw_cd = str(ws.cell(row=r_idx, column=cd_idx_e).value or "").strip()
                if not raw_cd:
                    continue
                cd = raw_cd.split(".")[0].zfill(6)
                ent = op_hist_stocks.get(cd)
                if not ent:
                    continue
                nm_cell = ws.cell(row=r_idx, column=nm_idx_e)
                lvl = int(ent.get("level") or 0)
                if lvl in name_fills:
                    nm_cell.fill = name_fills[lvl]
                    nm_cell.font = name_fonts[lvl]
                memo_h = ent.get("memo") or ""
                if memo_h and len(ent.get("history") or []) >= 2:
                    cm_h = Comment(memo_h, "OP Tracker")
                    cm_h.width = 400
                    cm_h.height = max(140, (memo_h.count("\n") + 2) * 22)
                    nm_cell.comment = cm_h

        # 6) 분기·연간 이익(OP), YoY, 영업이익률 등 연도(YYYY)가 바뀌는 경계마다 진한 세로선(medium) 테두리 적용
        def _metric_year_key(col_name):
            m = re.match(r"^(OP_|YoY_|분기영업이익률_|연간OP_|연간영업이익률_)(\d{4})/", str(col_name))
            return (m.group(1), m.group(2)) if m else None

        col_keys = [_metric_year_key(c) for c in cols]
        thick_side = Side(style="medium", color="000000")
        border_targets = []  # [(c_idx, need_left, need_right)]
        for idx, key in enumerate(col_keys):
            if key is None:
                continue
            prev_key = col_keys[idx - 1] if idx > 0 else None
            next_key = col_keys[idx + 1] if idx + 1 < len(col_keys) else None
            need_left = (prev_key != key)
            need_right = (next_key != key)
            if need_left or need_right:
                border_targets.append((idx + 1, need_left, need_right))

        if border_targets and ws.max_row >= 1:
            for r_idx in range(1, ws.max_row + 1):
                for c_idx, need_left, need_right in border_targets:
                    cell_obj = ws.cell(row=r_idx, column=c_idx)
                    old_b = cell_obj.border
                    cell_obj.border = Border(
                        left=thick_side if need_left else (old_b.left if old_b else None),
                        right=thick_side if need_right else (old_b.right if old_b else None),
                        top=old_b.top if old_b else None,
                        bottom=old_b.bottom if old_b else None,
                    )

        return up_cnt, down_cnt
    
    full = full[custom_sort(full.columns.tolist())]

    # 1. 전체 종목: 시가총액 순서(1위~200위) 그대로 유지
    df_all = full.copy().reset_index(drop=True)
    
    # 2. 통과 종목: 가속폭 내림차순 정렬
    df_pass = full[full["통과"] == True].copy()
    acc_col = "가속폭_E1-기준(%p)"
    if not df_pass.empty and acc_col in df_pass.columns:
        df_pass = df_pass.sort_values(acc_col, ascending=False, na_position="last")
    df_pass = df_pass.reset_index(drop=True)
    
    # 3. E3반등 후보 (미통과 종목 중 E3 반등): 흑자전환 우선, 가속폭_E3-E2 내림차순 정렬
    if "E3반등" in full.columns:
        df_reb = full[(full["E3반등"] == True) & (full["통과"] != True)].copy()
        if not df_reb.empty and "E3반등사유" in df_reb.columns and "가속폭_E3-E2(%p)" in df_reb.columns:
            df_reb["_turn"] = (df_reb["E3반등사유"] == "흑자전환").astype(int)
            df_reb = df_reb.sort_values(["_turn", "가속폭_E3-E2(%p)"],
                                        ascending=[False, False], na_position="last")
            df_reb = df_reb.drop(columns="_turn").reset_index(drop=True)
    else:
        df_reb = full.iloc[0:0]

    # 4. 통과 또는 반등 종목 중 30% 이상 하락한 종목 필터
    passed_or_reb = full[(full["통과"] == True) | (full["E3반등"] == True)].copy()
    target_down30 = passed_or_reb[passed_or_reb["52주최고가대비30%이상하락"] == True].copy()

    if not target_down30.empty and "52주최고가대비하락률(%)" in target_down30.columns:
        target_down30 = target_down30.sort_values("52주최고가대비하락률(%)", ascending=False).reset_index(drop=True)

    # 5. 통과한 종목 중에서 E3에서 추가 반등까지 한 기업 리스트 (통과 == True & E3반등 == True)
    df_pass_and_reb = full[(full["통과"] == True) & (full["E3반등"] == True)].copy()
    if not df_pass_and_reb.empty and "가속폭_E3-E2(%p)" in df_pass_and_reb.columns:
        df_pass_and_reb = df_pass_and_reb.sort_values("가속폭_E3-E2(%p)", ascending=False, na_position="last")
    df_pass_and_reb = df_pass_and_reb.reset_index(drop=True)

    # 6. 연간 이익 성장 + 연간 마진 상승 + 분기 이익(E0~E3 또는 E3미집계시 E0~E2) 연속 성장 기업
    df_seq_growth = full[full["연속이익성장(연간+분기)"] == True].copy()
    if not df_seq_growth.empty:
        df_seq_growth["_is_e3"] = (df_seq_growth["연속성장구간"] == "E0~E3").astype(int)
        sort_cols = ["_is_e3"] + (["OP성장률_최종대비E0(%)"] if "OP성장률_최종대비E0(%)" in df_seq_growth.columns else [])
        df_seq_growth = df_seq_growth.sort_values(sort_cols, ascending=[False] * len(sort_cols), na_position="last")
        df_seq_growth = df_seq_growth.drop(columns="_is_e3").reset_index(drop=True)

    # =========================================================================
    # ★ 8개 시트가 하나로 묶인 통합 엑셀(.xlsx) 파일 1개만 저장
    #   (7_예상이익상향, 8_예상이익하향 시트 포함)
    # =========================================================================
    prefix = f"{market.lower()}_top{TOP_N}"
    prev_filename, prev_est_map = _load_latest_prev_estimates(here, prefix)
    p_xlsx_multi = os.path.join(here, f"{prefix}_통합시트_{stamp}.xlsx")

    # 7·8. 직전 파일 대비 예상이익(OP_*(E), 연간OP_*(E)) 상향 / 하향 기업 추출
    est_compare_cols = [
        c for c in full.columns
        if (c.startswith("OP_") or c.startswith("연간OP_")) and c.endswith("(E)")
    ]
    up_cnt_by_idx, down_cnt_by_idx = {}, {}
    if prev_est_map and "종목코드" in full.columns and est_compare_cols:
        for row_idx, row in full.iterrows():
            raw_cd = str(row.get("종목코드", "") or "").strip()
            if not raw_cd:
                continue
            cd = raw_cd.split(".")[0].zfill(6)
            u_c, d_c = 0, 0
            for col in est_compare_cols:
                old_v = prev_est_map.get((cd, col))
                new_v = _num(row.get(col))
                if old_v is None or new_v is None:
                    continue
                old_r, new_r = round(old_v, 2), round(new_v, 2)
                if new_r > old_r:
                    u_c += 1
                elif new_r < old_r:
                    d_c += 1
            if u_c > 0:
                up_cnt_by_idx[row_idx] = u_c
            if d_c > 0:
                down_cnt_by_idx[row_idx] = d_c

    if up_cnt_by_idx:
        up_order = sorted(up_cnt_by_idx.keys(), key=lambda i: (-up_cnt_by_idx[i], i))
        df_est_up = full.loc[up_order].copy().reset_index(drop=True)
    else:
        df_est_up = full.iloc[0:0].copy()

    if down_cnt_by_idx:
        down_order = sorted(down_cnt_by_idx.keys(), key=lambda i: (-down_cnt_by_idx[i], i))
        df_est_down = full.loc[down_order].copy().reset_index(drop=True)
    else:
        df_est_down = full.iloc[0:0].copy()

    # 현재 분기 예상 영업이익 누적 추적 이력 업데이트
    op_hist_data = update_op_estimate_history_from_df(here, df_all)
    op_hist_stocks = op_hist_data.get("stocks", {})

    # 오늘자 일별 스냅샷을 op_baseline.json(dailySnapshots)에 자동 저장 (내일 '어제 기준' 비교용)
    try:
        today_snap_map = {}
        if "종목코드" in df_all.columns and est_compare_cols:
            for _, row in df_all.iterrows():
                raw_cd = str(row.get("종목코드", "") or "").strip()
                if not raw_cd:
                    continue
                cd = raw_cd.split(".")[0].zfill(6)
                row_e = {}
                for col in est_compare_cols:
                    v_n = _num(row.get(col))
                    if v_n is not None:
                        row_e[str(col)] = round(float(v_n), 2)
                if row_e:
                    today_snap_map[cd] = row_e
        if today_snap_map:
            _record_daily_op_snapshot(here, prefix, datetime.now().strftime("%Y-%m-%d"), today_snap_map)
    except Exception:
        pass

    all_up_cnt, all_down_cnt = 0, 0
    with pd.ExcelWriter(p_xlsx_multi, engine="openpyxl") as writer:
        sheets_to_write = [
            ("1_전체", df_all),
            ("2_통과", df_pass),
            ("3_E3반등", df_reb),
            ("4_30퍼하락", target_down30),
            ("5_통과후E3반등", df_pass_and_reb),
            ("6_연속이익성장(E3및E2)", df_seq_growth),
            ("7_예상이익상향", df_est_up),
            ("8_예상이익하향", df_est_down),
        ]
        for s_name, s_df in sheets_to_write:
            s_df.to_excel(writer, sheet_name=s_name, index=False)
            u_cnt, d_cnt = apply_excel_ux(
                writer.sheets[s_name],
                s_df.columns.tolist(),
                prev_map=prev_est_map,
                prev_filename=prev_filename,
                op_hist_stocks=op_hist_stocks
            )
            if s_name == "1_전체":
                all_up_cnt, all_down_cnt = u_cnt, d_cnt

    print(f"\n[{market} 통합 엑셀(.xlsx) 저장 완료: {os.path.basename(p_xlsx_multi)}]")
    if prev_filename:
        print(f"  - 직전 파일({prev_filename}) 대비 예상이익 변동(색채우기+메모): 상향(빨간색) {all_up_cnt}셀 / 하향(파란색) {all_down_cnt}셀")
    else:
        print("  - 비교할 이전 엑셀 파일이 없어 예상이익 변동 색채우기는 생략되었습니다.")
    print(f"  - 시트 1 [1_전체] 전체 종목 (시총순): {len(df_all)}개")
    print(f"  - 시트 2 [2_통과] 통과 종목: {len(df_pass)}개")
    print(f"  - 시트 3 [3_E3반등] E3반등 후보 (미통과 중): {len(df_reb)}개")
    print(f"  - 시트 4 [4_30퍼하락] 통과/반등 중 30% 하락: {len(target_down30)}개")
    print(f"  - 시트 5 [5_통과후E3반등] 통과 + E3 추가반등 기업: {len(df_pass_and_reb)}개")
    if not df_pass_and_reb.empty:
        print(f"     ★ 해당 기업: {', '.join(df_pass_and_reb['종목명'].tolist())}")
    print(f"  - 시트 6 [6_연속이익성장(E3및E2)] 연간이익·마진성장 + 분기연속성장: {len(df_seq_growth)}개")
    if not df_seq_growth.empty:
        e3_list = df_seq_growth[df_seq_growth["연속성장구간"] == "E0~E3"]["종목명"].tolist()
        e2_list = df_seq_growth[df_seq_growth["연속성장구간"] == "E0~E2(E3미집계)"]["종목명"].tolist()
        if e3_list:
            print(f"     ◆ [E0~E3 4분기 연속성장 ({len(e3_list)}개)]: {', '.join(e3_list)}")
        if e2_list:
            print(f"     ◇ [E0~E2 3분기 연속성장·E3미집계 ({len(e2_list)}개)]: {', '.join(e2_list)}")
    print(f"  - 시트 7 [7_예상이익상향] 예상이익 상향(▲) 기업: {len(df_est_up)}개")
    print(f"  - 시트 8 [8_예상이익하향] 예상이익 하향(▼) 기업: {len(df_est_down)}개")
    
    if errors:
        print(f"\n      [{market} 조회 실패 {len(errors)}종목]:")
        for c, nm, e in errors[:10]:
            print(f"        {c} {nm}: {e}")

    return p_xlsx_multi


def _clean_json_val(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        if pd.isna(v):
            return None
        return v
    s = str(v).strip()
    if s in ("", "None", "nan", "NaN"):
        return None
    if s.upper() == "TRUE":
        return True
    if s.upper() == "FALSE":
        return False
    return s


def _extract_market_excel_for_web(here, market):
    prefix = f"{market.lower()}_top{TOP_N}"
    candidates = []
    latest_copy_path = os.path.join(here, f"{prefix}_latest.xlsx")
    search_dirs = [here, os.path.join(here, "엑셀백업")]
    try:
        for d in search_dirs:
            if not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                    continue
                if fn.startswith(f"{prefix}_통합시트_") or fn.startswith(f"{prefix}_전체_"):
                    full_p = os.path.join(d, fn)
                    if os.path.isfile(full_p):
                        candidates.append(full_p)
    except Exception:
        pass

    if candidates:
        candidates.sort(key=lambda p: (os.path.basename(p), os.path.getmtime(p)), reverse=True)
        newest_cand = candidates[0]
        if os.path.isfile(latest_copy_path) and (os.path.getmtime(latest_copy_path) > os.path.getmtime(newest_cand) + 10):
            src_path = latest_copy_path
        else:
            src_path = newest_cand
            try:
                if os.path.abspath(src_path) != os.path.abspath(latest_copy_path):
                    shutil.copy2(src_path, latest_copy_path)
            except Exception:
                pass
    elif os.path.isfile(latest_copy_path):
        src_path = latest_copy_path
    else:
        return None

    wb = openpyxl.load_workbook(src_path, data_only=True)
    if not wb.sheetnames:
        return None

    base_fn = os.path.basename(src_path)
    m_ts = re.search(r"(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})", base_fn)
    if m_ts:
        updated_at = f"{m_ts.group(1)}-{m_ts.group(2)}-{m_ts.group(3)} {m_ts.group(4)}:{m_ts.group(5)}"
    else:
        wb_mod = getattr(wb.properties, "modified", None)
        if wb_mod is not None:
            from datetime import timedelta as _td
            updated_at = (wb_mod + _td(hours=9)).strftime("%Y-%m-%d %H:%M")
        else:
            updated_at = datetime.fromtimestamp(os.path.getmtime(src_path)).strftime("%Y-%m-%d %H:%M")

    ann_summary_names = ('연간OP_성장률(%)', '연간OP_차년>당해', '연간마진_개선폭(%p)', '연간마진_차년>당해')

    def get_col_group(c_name):
        if c_name.startswith("OP_"):
            return "A"
        if c_name.startswith("YoY_"):
            return "B"
        if c_name.startswith("가속폭_"):
            return "E"
        if c_name.startswith("분기영업이익률_"):
            return "C"
        if (c_name.startswith("연간OP_") and c_name not in ann_summary_names) or c_name.startswith("연간영업이익률_"):
            return "D"
        return ""

    def get_year_key(c_name):
        m = re.match(r"^(OP_|YoY_|분기영업이익률_|연간OP_|연간영업이익률_)(\d{4})/", str(c_name))
        return (m.group(1), m.group(2)) if m else None

    ws0 = wb[wb.sheetnames[0]]
    raw_cols = [str(ws0.cell(1, c).value or "").strip() for c in range(1, ws0.max_column + 1)]
    year_keys = [get_year_key(c) for c in raw_cols]

    columns_meta = []
    for idx, c_name in enumerate(raw_cols):
        cell_h = ws0.cell(1, idx + 1)
        h_comment = cell_h.comment.text.strip() if (cell_h.comment and cell_h.comment.text) else ""
        yk = year_keys[idx]
        prev_yk = year_keys[idx - 1] if idx > 0 else None
        next_yk = year_keys[idx + 1] if idx + 1 < len(year_keys) else None
        columns_meta.append({
            "name": c_name,
            "group": get_col_group(c_name),
            "comment": h_comment,
            "borderL": bool(yk is not None and prev_yk != yk),
            "borderR": bool(yk is not None and next_yk != yk),
        })

    code_col_idx = raw_cols.index("종목코드") if "종목코드" in raw_cols else -1
    est_col_idxs = {
        idx for idx, c in enumerate(raw_cols)
        if (c.startswith("OP_") or c.startswith("연간OP_")) and c.endswith("(E)")
    }
    base_label, base_est_map = _load_latest_prev_estimates(here, prefix)
    use_fixed_baseline = bool(base_est_map and OP_BASELINE_DATE in str(base_label or ""))
    baseline_date_str = OP_BASELINE_DATE if use_fixed_baseline else ""
    sheets_data = []
    total_up, total_down = 0, 0

    for s_name in wb.sheetnames:
        if use_fixed_baseline and s_name in ("7_예상이익상향", "8_예상이익하향"):
            # 기준일(2026-11-18) 비교 결과로 아래에서 최신 재구성
            continue
        ws = wb[s_name]
        rows_list = []
        s_up, s_down = 0, 0
        for r_idx in range(2, ws.max_row + 1):
            first_val = ws.cell(r_idx, 1).value
            second_val = ws.cell(r_idx, 2).value if ws.max_column >= 2 else None
            if first_val is None and second_val is None:
                continue
            vals = []
            tones = {}
            notes = {}
            row_code = ""
            if code_col_idx >= 0:
                raw_cd = ws.cell(r_idx, code_col_idx + 1).value
                if raw_cd is not None and str(raw_cd).strip():
                    row_code = str(raw_cd).strip().split(".")[0].zfill(6)

            for c_idx in range(1, len(raw_cols) + 1):
                cell = ws.cell(r_idx, c_idx)
                v = _clean_json_val(cell.value)
                if (c_idx - 1) == code_col_idx and v is not None:
                    v = str(v).split(".")[0].zfill(6)
                vals.append(v)

                col_i = c_idx - 1
                if use_fixed_baseline and col_i in est_col_idxs:
                    old_v = base_est_map.get((row_code, raw_cols[col_i])) if row_code else None
                    new_v = _num(v)
                    if old_v is not None and new_v is not None:
                        old_r, new_r = round(float(old_v), 2), round(float(new_v), 2)
                        if new_r != old_r:
                            diff = new_r - old_r
                            pct_val = (diff / abs(old_r) * 100.0) if old_r != 0 else None
                            abs_p = abs(pct_val) if pct_val is not None else 0.0
                            tier = 3 if abs_p >= 10.0 else (2 if abs_p >= 5.0 else 1)
                            direction = "up" if new_r > old_r else "down"
                            tones[str(col_i)] = f"{direction}{tier}"
                            pct_str = f" ({pct_val:+.2f}%)" if pct_val is not None else ""
                            head = "[예상이익 상향 ▲]" if direction == "up" else "[예상이익 하향 ▼]"
                            notes[str(col_i)] = (
                                f"{head}\n"
                                f"  (비교: {base_label})\n"
                                f"• 기준({OP_BASELINE_DATE}): {old_r:,.2f}\n"
                                f"• 현재: {new_r:,.2f}\n"
                                f"• 증감: {diff:+,.2f}{pct_str}"
                            )
                            if direction == "up":
                                s_up += 1
                            else:
                                s_down += 1
                    continue

                note_txt = cell.comment.text.strip() if (cell.comment and cell.comment.text) else ""
                if note_txt:
                    notes[str(col_i)] = note_txt

                rgb = ""
                try:
                    if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color:
                        rgb = str(cell.fill.start_color.rgb or "").upper()
                except Exception:
                    rgb = ""

                direction = ""
                tier_from_rgb = 1
                if rgb.endswith("E11D48"):
                    direction, tier_from_rgb = "up", 3
                elif rgb.endswith("FF9AA8"):
                    direction, tier_from_rgb = "up", 2
                elif rgb.endswith("FFE0E4") or rgb.endswith("FFC7CE"):
                    direction, tier_from_rgb = "up", 1
                elif rgb.endswith("1D4ED8"):
                    direction, tier_from_rgb = "down", 3
                elif rgb.endswith("7EB8F0"):
                    direction, tier_from_rgb = "down", 2
                elif rgb.endswith("D6E9FA") or rgb.endswith("BDD7EE"):
                    direction, tier_from_rgb = "down", 1

                if direction:
                    tier = tier_from_rgb
                    if note_txt:
                        m_pct = re.search(r"\(([+-]?\d+(?:\.\d+)?)%\)", note_txt)
                        if m_pct:
                            abs_p = abs(float(m_pct.group(1)))
                            if abs_p >= 10.0:
                                tier = 3
                            elif abs_p >= 5.0:
                                tier = 2
                            else:
                                tier = 1
                    tones[str(col_i)] = f"{direction}{tier}"
                    if direction == "up":
                        s_up += 1
                    else:
                        s_down += 1

            rows_list.append({
                "v": vals,
                "t": tones if tones else None,
                "n": notes if notes else None,
            })

        if s_name == "1_전체":
            total_up, total_down = s_up, s_down

        sheets_data.append({
            "name": s_name,
            "count": len(rows_list),
            "rows": rows_list,
        })

    # 기존 6시트 엑셀 또는 기준일(2026-11-18) 재계산 시 '7_예상이익상향', '8_예상이익하향' 탭을 자동 생성
    existing_names = {s["name"] for s in sheets_data}
    all_sheet = next((s for s in sheets_data if s["name"] == "1_전체"), sheets_data[0] if sheets_data else None)
    if all_sheet:
        if "7_예상이익상향" not in existing_names:
            up_rows = [
                r for r in all_sheet["rows"]
                if r.get("t") and any(v.startswith("up") for v in r["t"].values())
            ]
            up_rows.sort(key=lambda r: -sum(1 for v in (r.get("t") or {}).values() if v.startswith("up")))
            sheets_data.append({
                "name": "7_예상이익상향",
                "count": len(up_rows),
                "rows": up_rows,
            })
        if "8_예상이익하향" not in existing_names:
            down_rows = [
                r for r in all_sheet["rows"]
                if r.get("t") and any(v.startswith("down") for v in r["t"].values())
            ]
            down_rows.sort(key=lambda r: -sum(1 for v in (r.get("t") or {}).values() if v.startswith("down")))
            sheets_data.append({
                "name": "8_예상이익하향",
                "count": len(down_rows),
                "rows": down_rows,
            })

    # 현재 엑셀의 일별 스냅샷 확보 및 고정기준(11/18) + 직전일(어제 기준) 비교 데이터 함께 탑재
    cur_date_str = updated_at[:10]
    cur_snap_map = {}
    if all_sheet and code_col_idx >= 0:
        for r in all_sheet["rows"]:
            cd = str(r["v"][code_col_idx] or "").strip()
            if not cd:
                continue
            row_e = {}
            for ci in est_col_idxs:
                vn = _num(r["v"][ci]) if ci < len(r["v"]) else None
                if vn is not None:
                    row_e[raw_cols[ci]] = round(float(vn), 2)
            if row_e:
                cur_snap_map[cd] = row_e
        if cur_snap_map and re.match(r"^\d{4}-\d{2}-\d{2}$", cur_date_str):
            _record_daily_op_snapshot(here, prefix, cur_date_str, cur_snap_map)

    base_data_all = _build_or_load_op_baseline(here, OP_BASELINE_DATE)
    base_est_by_code = ((base_data_all.get("markets") or {}).get(prefix) or {}).get("estimates") or {}
    prev_date_str, prev_est_by_code = _load_prev_day_estimates(here, prefix, cur_date_str, cur_est_map=cur_snap_map)

    return {
        "market": market,
        "filename": base_fn,
        "downloadFile": f"{prefix}_latest.xlsx",
        "updatedAt": updated_at,
        "baselineDate": baseline_date_str,
        "baseCompare": {"date": OP_BASELINE_DATE, "estimates": base_est_by_code},
        "prevCompare": {"date": prev_date_str, "estimates": prev_est_by_code},
        "upCount": total_up,
        "downCount": total_down,
        "columns": columns_meta,
        "sheets": sheets_data,
    }


def _summarize_pdf_text(text, title=""):
    """PDF 추출 텍스트에서 투자포인트·핵심 문장 3~4개를 자동 정리합니다."""
    if not text:
        return [title] if title else ["PDF 원문 텍스트를 추출하지 못했습니다. 원문 PDF 보기를 이용해 주세요."]

    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]

    bullets = []
    # ■, , •, – 로 시작하는 불릿 문단 우선 수집
    cur_buf = ""
    for ln in lines:
        if any(k in ln for k in ("Compliance notice", "당보고서공표일", "Stock Indicator", "STOCK DATA", "COMPANY DATA", "K-IFRS", "자료 :")):
            if cur_buf:
                bullets.append(cur_buf.strip())
                cur_buf = ""
            continue
        if re.match(r"^[■•●◆▶\-–]\s*", ln):
            if cur_buf:
                bullets.append(cur_buf.strip())
            cur_buf = re.sub(r"^[■•●◆▶\-–]\s*", "", ln)
        elif cur_buf:
            if len(cur_buf) < 220 and not re.match(r"^[\d\.,\-\+\s%]+$", ln):
                cur_buf += " " + ln
            else:
                bullets.append(cur_buf.strip())
                cur_buf = ""
    if cur_buf:
        bullets.append(cur_buf.strip())

    clean_bullets = []
    for b in bullets:
        b = re.sub(r"\s+", " ", b).strip()
        if len(b) >= 25 and not re.match(r"^[\d\s\.,%\-\+]+$", b):
            if len(b) > 220:
                b = b[:217].rstrip() + "..."
            clean_bullets.append(b)
        if len(clean_bullets) >= 4:
            break

    if clean_bullets:
        return clean_bullets

    # 불릿이 없는 일반 문단형 PDF (SK증권 등) 처리
    joined = " ".join(ln for ln in lines[:45] if len(ln) >= 12 and not re.match(r"^[\d\s\.,%\-\+/]+$", ln))
    sents = re.split(r"(?<=[다요함임음]\.)\s+", joined)
    picked = []
    for s in sents:
        s = s.strip()
        if len(s) >= 25 and not any(skip in s for skip in ("Compliance", "http", "sks.co.kr", "@")):
            if len(s) > 220:
                s = s[:217].rstrip() + "..."
            picked.append(s)
        if len(picked) >= 3:
            break
    return picked if picked else ([title] if title else ["핵심 요약 추출 불가 — 원문 PDF를 참고하세요."])


def _parse_krw_amount(num_str, unit_str=""):
    v = _num(num_str)
    if v is None:
        return None
    if "만" in str(unit_str):
        return v * 10000.0
    return v


def _extract_target_change_info(first_text, last_text, target_price):
    """
    리포트 1~2페이지 본문 및 마지막 페이지 '2년간 목표주가 변동추이' 표에서
    (target_change, prev_target_price, target_change_pct)를 정밀 추출합니다.
    """
    curr_tp = _num(target_price)
    if curr_tp is None or curr_tp <= 0:
        return "없음", None, None

    head = (first_text or "")[:3000]
    head_flat = re.sub(r"\s+", " ", head)

    # 1. 신규 커버리지 개시 여부
    if (
        re.search(r"(?:목표주가|목표가|TP)[^\.]{0,35}(?:신규|개시|편입)", head_flat)
        or "커버리지 개시" in head_flat
        or "커버리지를 개시" in head_flat
        or "신규편입" in head_flat[:1200]
    ):
        return "신규", None, None

    prev_tp = None
    chg_pct = None

    # 2A. 본문에서 '기존 A(만)원에서 B(만)원으로 상향/하향' 패턴 추출
    m_from_to = re.search(
        r"(?:목표주가|목표가|TP)[^\.]{0,35}?(?:기존|직전|이전)?\s*([\d,\.]+)\s*(만?원)\s*(?:에서|→|->|~)\s*([\d,\.]+)\s*(만?원)",
        head_flat,
    )
    if m_from_to:
        p_old = _parse_krw_amount(m_from_to.group(1), m_from_to.group(2))
        p_new = _parse_krw_amount(m_from_to.group(3), m_from_to.group(4))
        if p_old and p_new and p_old > 0:
            prev_tp = round(p_old)
            chg_pct = round((p_new - p_old) / p_old * 100.0, 1)

    # 2B. 요약표 '목표주가 100,000 120,000 ▼/▲' (유진/SK 등) 패턴 추출
    if chg_pct is None:
        m_tbl = re.search(r"목표주가\s+([\d,]{3,})\s+([\d,]{3,})\s*([▲▼↑↓])", head_flat)
        if m_tbl:
            v1, v2 = _num(m_tbl.group(1)), _num(m_tbl.group(2))
            if v1 and v2 and v2 > 0 and abs(v1 - curr_tp) <= max(100, curr_tp * 0.02):
                prev_tp = round(v2)
                chg_pct = round((v1 - v2) / v2 * 100.0, 1)

    # 2C. 본문에서 '목표주가 ... 18% 상향/하향' 명시 퍼센트 추출
    if chg_pct is None:
        m_pct = re.search(
            r"(?:목표주가|목표가|TP)[^\.]{0,55}?([+-]?\d+(?:\.\d+)?)\s*%\s*(?<!우)(상향|하향)",
            head_flat,
        )
        if m_pct:
            pct_v = abs(float(m_pct.group(1)))
            if 0.1 <= pct_v <= 500.0:
                dir_word = m_pct.group(2)
                chg_pct = round(pct_v if dir_word == "상향" else -pct_v, 1)
                denom = 1.0 + chg_pct / 100.0
                if denom > 0:
                    prev_tp = round(curr_tp / denom)

    # 3. 마지막 페이지 '투자의견 및 목표주가 변동추이' 법정 공시 표에서 직전 목표가 추출
    if prev_tp is None and last_text:
        hist_rows = []
        for ln in last_text.splitlines():
            m_h = re.search(r"(20\d{2}[-./]\d{2}[-./]\d{2})[^\d]{1,35}?([\d,]{3,})(?:\s|$)", ln)
            if not m_h:
                continue
            dt_s = m_h.group(1).replace(".", "-").replace("/", "-")
            tp_v = _num(m_h.group(2))
            if tp_v is not None and 500 <= tp_v <= 50000000:
                hist_rows.append((dt_s, tp_v))
        if len(hist_rows) >= 2:
            # 날짜 오름차순 정렬 (중복 날짜 제거 후 마지막 2건 비교)
            dedup = []
            for dt_s, tp_v in hist_rows:
                if dedup and dedup[-1][0] == dt_s and dedup[-1][1] == tp_v:
                    continue
                dedup.append((dt_s, tp_v))
            if len(dedup) >= 2:
                dedup.sort(key=lambda x: x[0])
                last_tp = dedup[-1][1]
                prev_cand = dedup[-2][1]
                if abs(last_tp - curr_tp) <= max(100, curr_tp * 0.02) and prev_cand > 0:
                    prev_tp = round(prev_cand)
                    chg_pct = round((curr_tp - prev_cand) / prev_cand * 100.0, 1)

    # 4. 최종 변동 구분 결정
    if chg_pct is not None:
        if chg_pct > 0.1:
            return "상향", prev_tp, chg_pct
        if chg_pct < -0.1:
            return "하향", prev_tp, chg_pct
        return "유지", prev_tp, 0.0

    # 퍼센트·직전가가 안 잡힌 경우에만 목표주가 인접 텍스트로 방향 판별 ('우상향' 제외)
    m_dir = re.search(r"(?:목표주가|목표가|TP)[^\.]{0,40}?(?<!우)(상향|하향|유지|↑|▲|↓|▼)", head_flat)
    if m_dir:
        tok = m_dir.group(1)
        if tok in ("상향", "↑", "▲"):
            return "상향", prev_tp, None
        if tok in ("하향", "↓", "▼"):
            return "하향", prev_tp, None
        return "유지", prev_tp, 0.0

    return "유지", prev_tp, None


def _detect_target_change(text, target_price):
    chg, _, _ = _extract_target_change_info(text, "", target_price)
    return chg


def _extract_pdf_price_info(text):
    """PDF 본문에서 현재주가와 상승여력(%)을 보조 추출합니다."""
    cur_price, upside_pct = None, None
    if not text:
        return cur_price, upside_pct
    head = text[:2500]
    m_p = re.search(r"(?:현재주가|현재가|종가)\s*(?:\([^)]*\))?\s*[:：]?\s*([\d,]+)\s*원", head)
    if m_p:
        cur_price = _num(m_p.group(1))
    m_u = re.search(r"상승여력\s*[:：]?\s*([+-]?\d+(?:\.\d+)?)\s*%", head)
    if m_u:
        upside_pct = _num(m_u.group(1))
    return cur_price, upside_pct


def _norm_report_broker(b):
    s = re.sub(r"\s+", "", str(b or "")).lower()
    s = re.sub(r"(투자증권|금융투자|증권|리서치|센터)$", "", s)
    return s


def _norm_report_title(t):
    return re.sub(r"[^0-9a-zA-Z가-힣]", "", str(t or "")).lower()


def _dedup_reports_list(rep_list):
    """
    같은 날 한경·네이버 리포트가 겹칠 경우 '먼저 읽은 1건'만 유지합니다.
    (종목코드 + 정규화 증권사 동일, 또는 종목코드 + 정규화 제목 동일/포함 시 중복 제거)
    """
    if not isinstance(rep_list, list):
        return []
    out = []
    seen_broker = set()
    seen_titles = {}
    for r in rep_list:
        if not isinstance(r, dict):
            continue
        cd = str(r.get("stock_code") or "").strip().zfill(6)
        nb = _norm_report_broker(r.get("broker"))
        nt = _norm_report_title(r.get("title"))
        if cd and nb and (cd, nb) in seen_broker:
            continue
        if cd and nt:
            prev_ts = seen_titles.get(cd) or []
            if any(
                pt and (nt == pt or (min(len(nt), len(pt)) >= 8 and (nt in pt or pt in nt)))
                for pt in prev_ts
            ):
                continue
        out.append(r)
        if cd and nb:
            seen_broker.add((cd, nb))
        if cd and nt:
            seen_titles.setdefault(cd, []).append(nt)
    return out


def _is_same_report_broker_title(nb1, nt1, nb2, nt2):
    """같은 증권사 + 같은(또는 핵심 포함) 제목인지 판별"""
    if not (nb1 and nb2 and nb1 == nb2):
        return False
    if not (nt1 and nt2):
        return False
    if nt1 == nt2:
        return True
    return min(len(nt1), len(nt2)) >= 6 and (nt1 in nt2 or nt2 in nt1)


def _dedup_reports_by_date_map(by_date, lookback_cal_days=5):
    """
    날짜별 리포트 딕셔너리(by_date)를 오래된 날짜 -> 최신 날짜 순으로 훑으며:
    1) 같은 날 내부의 한경/네이버 중복 제거(먼저 읽은 1건 유지)
    2) 직전 영업일(최대 lookback_cal_days일 이내 이전 날짜)에 이미 존재한
       '같은 증권사 + 같은 제목' 리포트는 다음날 중복 등록하지 않고 제거합니다.
    중복 제거 후 0건이 된 날짜 키는 자동으로 제외합니다.
    """
    if not isinstance(by_date, dict):
        return {}
    sorted_asc = sorted(k for k, v in by_date.items() if isinstance(v, list) and len(v) > 0)
    cleaned = {}
    # 최근 lookback_cal_days 일 동안 기록된 (dt_obj, norm_broker, norm_title)
    recent_prev = []  # list of (datetime, nb, nt)
    for dt_k in sorted_asc:
        try:
            dt_obj = datetime.strptime(dt_k[:10], "%Y-%m-%d")
        except Exception:
            dt_obj = None
        day_list = _dedup_reports_list(by_date[dt_k])
        kept = []
        for r in day_list:
            nb = _norm_report_broker(r.get("broker"))
            nt = _norm_report_title(r.get("title"))
            is_prev_dup = False
            if dt_obj is not None and nb and nt:
                for p_dt, p_nb, p_nt in recent_prev:
                    diff_d = (dt_obj - p_dt).days
                    if 0 < diff_d <= lookback_cal_days and _is_same_report_broker_title(nb, nt, p_nb, p_nt):
                        is_prev_dup = True
                        break
            if is_prev_dup:
                continue
            kept.append(r)
        if kept:
            cleaned[dt_k] = kept
            if dt_obj is not None:
                for r in kept:
                    nb = _norm_report_broker(r.get("broker"))
                    nt = _norm_report_title(r.get("title"))
                    if nb and nt:
                        recent_prev.append((dt_obj, nb, nt))
                # 오래된 캐시 정리
                recent_prev = [x for x in recent_prev if (dt_obj - x[0]).days <= lookback_cal_days]
    return cleaned


def fetch_hankyung_reports(here, target_date=None, lookback_days=0):
    """
    한경 컨센서스(https://consensus.hankyung.com/analysis/list?skinType=business)에서
    오늘자(또는 최근 영업일/지정 기간) 기업 리포트 목록 및 PDF를 다운로드·정리하여
    hankyung_reports.json에 최대 60일 치 일자별 이력(byDate)으로 누적 저장합니다.
    """
    json_path = os.path.join(here, "hankyung_reports.json")
    by_date = {}
    existing_by_idx = {}
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                old_data = json.load(f)
            if isinstance(old_data.get("byDate"), dict):
                for dt_k, rep_list in old_data["byDate"].items():
                    if isinstance(rep_list, list):
                        by_date[dt_k] = rep_list
            elif old_data.get("date") and isinstance(old_data.get("reports"), list):
                by_date[old_data["date"]] = old_data["reports"]
            for rep_list in by_date.values():
                for rep in rep_list:
                    if rep.get("report_idx"):
                        existing_by_idx[str(rep["report_idx"])] = rep
        except Exception:
            pass

    try:
        from pypdf import PdfReader
    except ImportError:
        PdfReader = None

    end_dt = datetime.strptime(target_date, "%Y-%m-%d") if target_date else datetime.now()
    today_str = end_dt.strftime("%Y-%m-%d")
    hdr = {"User-Agent": UA}
    base_list_url = "https://consensus.hankyung.com/analysis/list?skinType=business"

    def _next_business_day_str(dt_obj):
        nxt = dt_obj + timedelta(days=1)
        while nxt.weekday() >= 5:
            nxt += timedelta(days=1)
        return nxt.strftime("%Y-%m-%d")

    def _prev_business_day_str(dt_obj):
        prv = dt_obj - timedelta(days=1)
        while prv.weekday() >= 5:
            prv -= timedelta(days=1)
        return prv.strftime("%Y-%m-%d")

    now_kst = datetime.now()
    is_after_18 = (lookback_days == 0 and not target_date and now_kst.hour >= 18)
    next_bday_str = _next_business_day_str(end_dt)
    prev_bday_str = _prev_business_day_str(end_dt)
    had_existing_dates = {d for d, lst in by_date.items() if isinstance(lst, list) and len(lst) > 0}

    def _assign_report_date(idx_key, raw_dt):
        """
        - 18시 이후 새로 올라온 리포트: 다음 영업일(다음날)로 배정
        - 00시~17:59 당일 올라온 리포트: 당일 배정
        - 이미 기존에 저장된 리포트: 최초 배정된 날짜 그대로 유지
        """
        cached = existing_by_idx.get(idx_key)
        if cached and cached.get("date"):
            return cached["date"], bool(cached.get("after18")), cached.get("orig_date")
        if lookback_days > 0 or target_date:
            return raw_dt, False, None
        if is_after_18 and raw_dt == today_str:
            return next_bday_str, True, raw_dt
        if not is_after_18 and raw_dt < today_str and raw_dt in had_existing_dates:
            return today_str, True, raw_dt
        return raw_dt, False, None

    print(f"\n{'='*80}")
    if lookback_days > 0:
        start_str = (end_dt - timedelta(days=lookback_days)).strftime("%Y-%m-%d")
        print(f" ▶ 한경 컨센서스 기업 리포트 수집 중 ({start_str} ~ {today_str})...")
    else:
        start_str = prev_bday_str
        cutoff_msg = f"18시 이후 → {next_bday_str} 배정" if is_after_18 else f"전일 18시↑ + 금일 0시↑ → {today_str} 배정"
        print(f" ▶ 한경 컨센서스 기업 리포트 수집 중 ({start_str} ~ {today_str} · {cutoff_msg})...")

    def parse_page(url_to_get):
        r = requests.get(url_to_get, headers=hdr, timeout=20)
        r.raise_for_status()
        p_html = r.content.decode("utf-8", errors="replace")
        trs = re.findall(r"<tr[^>]*>(.*?)</tr>", p_html, re.S)
        items = []
        for tr in trs[1:]:
            tds = re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)
            if len(tds) < 6:
                continue

            def cln(s):
                return html_lib.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", s))).strip()

            dt = cln(tds[0])
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", dt):
                continue
            m_a = re.search(r'<a[^>]*href="([^"]*downpdf\?report_idx=(\d+))"[^>]*>(.*?)</a>', tds[1], re.S)
            if m_a:
                idx = m_a.group(2)
                raw_title = cln(m_a.group(3))
            else:
                m_idx = re.search(r"downpdf\?report_idx=(\d+)", tr)
                idx = m_idx.group(1) if m_idx else ""
                raw_title = cln(tds[1])

            m_st = re.match(r"^(.+?)\((\d{6})\)\s*(.*)$", raw_title)
            if m_st:
                st_name, st_code, title = m_st.group(1).strip(), m_st.group(2).strip(), m_st.group(3).strip()
            else:
                st_name, st_code, title = "", "", raw_title

            items.append({
                "date": dt,
                "stock_name": st_name,
                "stock_code": st_code,
                "title": title,
                "target_price": cln(tds[2]),
                "opinion": cln(tds[3]),
                "analyst": cln(tds[4]),
                "broker": cln(tds[5]),
                "report_idx": idx,
                "pdf_url": f"https://consensus.hankyung.com/analysis/downpdf?report_idx={idx}" if idx else "",
            })
        return items

    try:
        collected = []
        try:
            if lookback_days > 0:
                seen_idx = set()
                for pg in range(1, 6):
                    url_pg = f"{base_list_url}&sdate={start_str}&edate={today_str}&pagenum=80&now_page={pg}"
                    pg_items = parse_page(url_pg)
                    if not pg_items:
                        break
                    added = 0
                    for it in pg_items:
                        key = it.get("report_idx") or f"{it['date']}_{it['stock_code']}_{it['title']}"
                        if key not in seen_idx and start_str <= it["date"] <= today_str:
                            seen_idx.add(key)
                            collected.append(it)
                            added += 1
                    if len(pg_items) < 80 or added == 0:
                        break
            else:
                # 직전 영업일(전일 18시 이후 신규분 포착) ~ 금일 함께 조회
                url_range = f"{base_list_url}&sdate={start_str}&edate={today_str}&pagenum=80&now_page=1"
                collected = [it for it in parse_page(url_range) if start_str <= it["date"] <= today_str]
                # 주말·장전 등으로 범위 내 리포트가 아예 없으면 가장 최근 올라온 날짜 리포트 사용
                if not collected:
                    latest_items = parse_page(f"{base_list_url}&pagenum=40&now_page=1")
                    if latest_items:
                        latest_dt = latest_items[0]["date"]
                        collected = [it for it in latest_items if it["date"] == latest_dt]
        except Exception as e_hk:
            print(f"  [경고] 한경 컨센서스 일시 장애({e_hk}) → 네이버 증권 리포트 수집은 계속 진행합니다.")
            collected = []

        grouped_new = {}
        for it in collected:
            idx = str(it.get("report_idx") or "")
            disp_dt, is_a18, orig_dt = _assign_report_date(idx, it["date"])
            it["date"] = disp_dt
            if is_a18:
                it["after18"] = True
                if orig_dt:
                    it["orig_date"] = orig_dt
            grouped_new.setdefault(disp_dt, []).append(it)

        for dt_key, dt_items in sorted(grouped_new.items(), reverse=True):
            dt_final = []
            seen_hk_idx = set()
            for it in dt_items:
                idx = str(it.get("report_idx") or "")
                if idx and idx in seen_hk_idx:
                    continue
                if idx:
                    seen_hk_idx.add(idx)
                cached = existing_by_idx.get(idx)
                if cached and (cached.get("curated") or cached.get("summary")):
                    dt_final.append(cached)
                    continue

                # 디스크에 PDF 파일을 남기지 않고 메모리(BytesIO)에서 바로 요약 후 자동 폐기
                pdf_text, last_text = "", ""
                if idx and it.get("pdf_url") and PdfReader is not None:
                    try:
                        rp = requests.get(it["pdf_url"], headers={**hdr, "Referer": base_list_url}, timeout=20)
                        if rp.status_code == 200 and rp.content.startswith(b"%PDF"):
                            reader = PdfReader(io.BytesIO(rp.content))
                            pdf_text = "\n".join((p.extract_text() or "") for p in reader.pages[:2])
                            if len(reader.pages) >= 1:
                                last_text = reader.pages[-1].extract_text() or ""
                    except Exception:
                        pdf_text, last_text = "", ""

                cur_p, up_p = _extract_pdf_price_info(pdf_text)
                if cur_p is not None:
                    it["current_price"] = cur_p
                if up_p is not None:
                    it["upside_pct"] = up_p
                chg, prev_tp, chg_pct = _extract_target_change_info(pdf_text, last_text, it.get("target_price"))
                it["target_change"] = chg
                if prev_tp is not None:
                    it["prev_target_price"] = prev_tp
                if chg_pct is not None:
                    it["target_change_pct"] = chg_pct
                it["summary"] = _summarize_pdf_text(pdf_text, it.get("title", ""))
                it["source"] = "한경"
                it["curated"] = False
                dt_final.append(it)
                existing_by_idx[idx] = it
                time.sleep(0.15)
            # 기존 해당 날짜에 먼저 읽혀 저장된 한경/네이버 리포트를 우선 보존하고 신규 비겹침분만 추가
            prev_existing = _dedup_reports_list(by_date.get(dt_key, []))
            by_date[dt_key] = _dedup_reports_list(prev_existing + dt_final)
            print(f"  - [{dt_key}] 한경 리포트 반영 완료 (중복제거 후 {len(by_date[dt_key])}건)")

        # ---------------------------------------------------------------------
        # ★ 네이버 증권(stock.naver.com/research/company) 비겹침 리포트 추가 병합
        # ---------------------------------------------------------------------
        def _norm_broker(b):
            s = re.sub(r"\s+", "", str(b or "")).lower()
            s = re.sub(r"(투자증권|증권|투자|리서치센터|리서치)$", "", s)
            return s

        def _norm_title(t):
            return re.sub(r"[^0-9a-z가-힣]+", "", str(t or "").lower())

        def _summarize_naver_html(raw_html, fallback_title=""):
            if not raw_html:
                return []
            txt = re.sub(r"<br\s*/?>", "\n", str(raw_html), flags=re.I)
            txt = re.sub(r"</p\s*>", "\n", txt, flags=re.I)
            txt = html_lib.unescape(re.sub(r"<[^>]+>", " ", txt))
            lines = []
            for ln in txt.splitlines():
                ln = re.sub(r'^[\s"“”\'■•●◆▶\-–]+', "", ln).strip()
                ln = re.sub(r"\s+", " ", ln)
                if len(ln) >= 20:
                    if len(ln) > 220:
                        ln = ln[:217].rstrip() + "..."
                    lines.append(ln)
                if len(lines) >= 4:
                    break
            return lines if lines else ([fallback_title] if fallback_title else [])

        def _detect_target_change_strict(txt, tp):
            if not tp or str(tp).strip() in ("0", "", "-"):
                return "없음"
            if not txt:
                return ""
            head = txt[:2200]
            if re.search(r"목표주가[^\n]{0,30}(신규|개시|편입)", head) or "커버리지 개시" in head or "커버리지를 개시" in head:
                return "신규"
            if re.search(r"목표주가[^\n]{0,30}(상향|↑|▲)", head) or ("목표주가" in head and "상향" in head[:1400]):
                return "상향"
            if re.search(r"목표주가[^\n]{0,30}(하향|↓|▼)", head) or ("목표주가" in head and "하향" in head[:1400]):
                return "하향"
            if re.search(r"목표주가[^\n]{0,30}유지", head):
                return "유지"
            return ""

        try:
            naver_min_date = start_str
            naver_max_date = today_str
            naver_raw_list = []
            for pg in range(1, 7):
                r_nv = requests.get(
                    f"https://m.stock.naver.com/api/research/company?page={pg}&pageSize=50",
                    headers=hdr,
                    timeout=15,
                )
                if r_nv.status_code != 200:
                    break
                arr = r_nv.json()
                if not isinstance(arr, list) or not arr:
                    break
                oldest_on_page = ""
                for item in arr:
                    wdt = str(item.get("writeDate") or "").strip()
                    if not re.match(r"^\d{4}-\d{2}-\d{2}$", wdt):
                        continue
                    oldest_on_page = wdt
                    if naver_min_date <= wdt <= naver_max_date:
                        naver_raw_list.append(item)
                if oldest_on_page and oldest_on_page < naver_min_date:
                    break
                time.sleep(0.1)

            if naver_raw_list:
                nv_by_dt = {}
                for item in naver_raw_list:
                    rid = str(item.get("researchId") or "").strip()
                    nv_idx = f"naver_{rid}"
                    disp_dt, is_a18, orig_dt = _assign_report_date(nv_idx, item["writeDate"])
                    item["_disp_date"] = disp_dt
                    item["_after18"] = is_a18
                    item["_orig_date"] = orig_dt
                    nv_by_dt.setdefault(disp_dt, []).append(item)

                for dt_key, nv_items in sorted(nv_by_dt.items(), reverse=True):
                    # 해당 날짜의 기존 리포트(먼저 읽은 순서 유지)를 기준으로 중복 제거
                    existing_day = _dedup_reports_list(by_date.get(dt_key, []))
                    for r in existing_day:
                        if not r.get("source"):
                            r["source"] = "네이버" if str(r.get("report_idx", "")).startswith("naver_") else "한경"

                    seen_broker_keys = {
                        (str(r.get("stock_code") or "").zfill(6), _norm_report_broker(r.get("broker")))
                        for r in existing_day
                    }
                    seen_titles = [
                        (str(r.get("stock_code") or "").zfill(6), _norm_report_title(r.get("title")))
                        for r in existing_day
                    ]
                    existing_nv_idxs = {
                        str(r.get("report_idx") or "")
                        for r in existing_day
                        if str(r.get("report_idx") or "").startswith("naver_")
                    }

                    # 직전 날짜들(최대 5일 이내)에 이미 수집된 같은 증권사+같은 제목 리포트 목록 확보
                    prev_day_bt = []
                    try:
                        _cur_d_obj = datetime.strptime(dt_key[:10], "%Y-%m-%d")
                    except Exception:
                        _cur_d_obj = None
                    if _cur_d_obj is not None:
                        for _pdk, _plst in by_date.items():
                            if _pdk >= dt_key or not isinstance(_plst, list):
                                continue
                            try:
                                _pd_obj = datetime.strptime(_pdk[:10], "%Y-%m-%d")
                            except Exception:
                                continue
                            if 0 < (_cur_d_obj - _pd_obj).days <= 5:
                                for _pr in _plst:
                                    _pnb = _norm_report_broker(_pr.get("broker"))
                                    _pnt = _norm_report_title(_pr.get("title"))
                                    if _pnb and _pnt:
                                        prev_day_bt.append((_pnb, _pnt))

                    nv_added = []
                    for nv in nv_items:
                        rid = str(nv.get("researchId") or "").strip()
                        st_code = str(nv.get("itemCode") or "").strip().zfill(6)
                        st_name = str(nv.get("itemName") or "").strip()
                        broker = str(nv.get("brokerName") or "").strip()
                        title = str(nv.get("title") or "").strip()
                        if not rid or not st_code:
                            continue

                        nv_idx = f"naver_{rid}"
                        if nv_idx in existing_nv_idxs:
                            continue

                        nb = _norm_report_broker(broker)
                        nt = _norm_report_title(title)
                        # 전날(최대 5일 이내)에 이미 올라온 같은 증권사+같은 제목이면 업데이트 제외
                        if any(_is_same_report_broker_title(nb, nt, pnb, pnt) for pnb, pnt in prev_day_bt):
                            continue
                        # 먼저 읽은 리포트(한경 또는 기존 네이버)와 종목+증권사 또는 종목+제목이 겹치면 제외
                        if (st_code, nb) in seen_broker_keys:
                            continue
                        if nt and any(
                            sc == st_code and st and (nt == st or (min(len(nt), len(st)) >= 8 and (nt in st or st in nt)))
                            for sc, st in seen_titles
                        ):
                            continue

                        cached_nv = existing_by_idx.get(nv_idx)
                        if cached_nv and cached_nv.get("summary"):
                            cached_nv["source"] = "네이버"
                            nv_added.append(cached_nv)
                            seen_broker_keys.add((st_code, nb))
                            seen_titles.append((st_code, nt))
                            continue

                        # 네이버 상세 API 호출 (목표가, 투자의견, 작성일 현재가, 본문요약, 원문 PDF 링크)
                        rc = {}
                        try:
                            r_det = requests.get(
                                f"https://m.stock.naver.com/api/research/company/{rid}",
                                headers=hdr,
                                timeout=15,
                            )
                            if r_det.status_code == 200:
                                rc = (r_det.json() or {}).get("researchContent") or {}
                        except Exception:
                            rc = {}

                        gp_num = _num(rc.get("goalPrice"))
                        tp_str = f"{int(round(gp_num)):,}" if (gp_num is not None and gp_num > 0) else "0"
                        opinion = str(rc.get("opinion") or "").strip() or "투자의견없음"
                        cur_p = _num(rc.get("priceAtWriteDate"))
                        attach_url = str(rc.get("attachUrl") or "").strip()
                        raw_content = str(rc.get("content") or "")

                        summary_lines = _summarize_naver_html(raw_content, title)
                        plain_content = html_lib.unescape(re.sub(r"<[^>]+>", " ", raw_content))
                        chg, prev_tp, chg_pct = _extract_target_change_info(plain_content, "", tp_str)

                        # 본문에 직전 목표가·상향율이 없거나 요약이 부족하면 PDF 1페이지·마지막 페이지를 메모리에서 확인
                        pdf_text, last_text = "", ""
                        need_pdf = (tp_str != "0" and chg_pct is None and chg != "신규") or len(summary_lines) < 2
                        if need_pdf and attach_url.lower().endswith(".pdf") and PdfReader is not None:
                            try:
                                rp = requests.get(attach_url, headers=hdr, timeout=15)
                                if rp.status_code == 200 and rp.content.startswith(b"%PDF"):
                                    reader = PdfReader(io.BytesIO(rp.content))
                                    pdf_text = "\n".join((p.extract_text() or "") for p in reader.pages[:2])
                                    if len(reader.pages) >= 1:
                                        last_text = reader.pages[-1].extract_text() or ""
                            except Exception:
                                pdf_text, last_text = "", ""

                        if pdf_text or last_text:
                            chg2, prev_tp2, chg_pct2 = _extract_target_change_info(
                                plain_content + "\n" + pdf_text, last_text, tp_str
                            )
                            chg = chg2
                            if prev_tp2 is not None:
                                prev_tp = prev_tp2
                            if chg_pct2 is not None:
                                chg_pct = chg_pct2
                        if len(summary_lines) < 2 and pdf_text:
                            summary_lines = _summarize_pdf_text(pdf_text, title)
                        if not summary_lines:
                            summary_lines = [title]

                        rep_obj = {
                            "date": dt_key,
                            "stock_name": st_name,
                            "stock_code": st_code,
                            "title": title,
                            "target_price": tp_str,
                            "target_change": chg,
                            "opinion": opinion,
                            "analyst": "",
                            "broker": broker,
                            "report_idx": nv_idx,
                            "pdf_url": attach_url,
                            "naver_url": f"https://stock.naver.com/research/company/{rid}",
                            "source": "네이버",
                            "curated": False,
                            "summary": summary_lines,
                        }
                        if nv.get("_after18"):
                            rep_obj["after18"] = True
                            if nv.get("_orig_date"):
                                rep_obj["orig_date"] = nv["_orig_date"]
                        if prev_tp is not None:
                            rep_obj["prev_target_price"] = prev_tp
                        if chg_pct is not None:
                            rep_obj["target_change_pct"] = chg_pct
                        if cur_p is not None and cur_p > 0:
                            rep_obj["current_price"] = cur_p
                        nv_added.append(rep_obj)
                        existing_by_idx[nv_idx] = rep_obj
                        seen_broker_keys.add((st_code, nb))
                        seen_titles.append((st_code, nt))
                        time.sleep(0.08)

                    by_date[dt_key] = _dedup_reports_list(existing_day + nv_added)
                    print(f"  - [{dt_key}] 네이버 비겹침 리포트 +{len(nv_added)}건 병합 (중복제거 후 총 {len(by_date[dt_key])}건)")
        except Exception as e_nv:
            print(f"  [경고] 네이버 리포트 병합 중 오류(한경 데이터는 정상 유지): {e_nv}")

        # 최근 3개월(90일) 종목별 리포트 발간 횟수 및 내역 집계 (네이버 90일 전체 + 한경 저장분 통합 중복제거)
        report_counts_3m = dict(old_data.get("reportCounts3m") or {}) if "old_data" in locals() and isinstance(old_data, dict) else {}
        report_history_3m = dict(old_data.get("reportHistory3m") or {}) if "old_data" in locals() and isinstance(old_data, dict) else {}
        try:
            from concurrent.futures import ThreadPoolExecutor
            cutoff_90d = (datetime.now() - timedelta(days=90)).strftime("%Y-%m-%d")
            target_codes_3m = {
                str(r.get("stock_code") or "").strip().zfill(6)
                for lst in by_date.values() if isinstance(lst, list)
                for r in lst if r.get("stock_code")
            }
            # 모든 날짜 리스트 당일 중복 + 전날(±5일) 같은 증권사·같은 제목 중복 제거
            by_date = _dedup_reports_by_date_map(by_date)

            seen_3m_entries = {}  # code -> list of (date, norm_broker, norm_title, raw_broker, raw_title)
            def _add_3m_unique(cd, wdt, brk, ttl):
                nb = _norm_report_broker(brk)
                nt = _norm_report_title(ttl)
                raw_b = str(brk or "").strip()
                raw_t = re.sub(r"\s+", " ", str(ttl or "")).strip()
                if len(raw_t) > 48:
                    raw_t = raw_t[:47].rstrip() + "…"
                lst_e = seen_3m_entries.setdefault(cd, [])
                for ed, eb, et, _, _ in lst_e:
                    if nb and eb and nb == eb:
                        if ed == wdt:
                            return
                        # 18시 롤오버/등록 시차(±1~2일)로 같은 증권사+같은 제목이 겹칠 때도 1회만 카운트
                        if nt and et and (nt == et or (min(len(nt), len(et)) >= 8 and (nt in et or et in nt))):
                            return
                lst_e.append((wdt, nb, nt, raw_b, raw_t))

            # 1) 저장된 한경/네이버 리포트 중 최근 90일 반영
            for dt_k, lst in by_date.items():
                if not isinstance(lst, list):
                    continue
                for r in lst:
                    orig_d = str(r.get("orig_date") or r.get("date") or dt_k)
                    if orig_d < cutoff_90d:
                        continue
                    cd = str(r.get("stock_code") or "").strip().zfill(6)
                    if cd in target_codes_3m:
                        _add_3m_unique(cd, orig_d, r.get("broker"), r.get("title"))

            # 2) 네이버 리서치 최근 90일 전체 페이지 병렬 스캔 (약 2~3초)
            def _fetch_nv_page_3m(pg_num):
                try:
                    rr = requests.get(
                        f"https://m.stock.naver.com/api/research/company?page={pg_num}&pageSize=100",
                        headers=hdr,
                        timeout=12,
                    )
                    if rr.status_code == 200:
                        arr_p = rr.json()
                        return arr_p if isinstance(arr_p, list) else []
                except Exception:
                    pass
                return []

            reached_cutoff = False
            with ThreadPoolExecutor(max_workers=8) as ex:
                for base_pg in range(1, 65, 8):
                    batch = list(range(base_pg, min(base_pg + 8, 65)))
                    results = list(ex.map(_fetch_nv_page_3m, batch))
                    for arr_p in results:
                        if not arr_p:
                            reached_cutoff = True
                            continue
                        for item in arr_p:
                            wdt = str(item.get("writeDate") or "").strip()
                            if not wdt or len(wdt) < 10:
                                continue
                            if wdt < cutoff_90d:
                                reached_cutoff = True
                                continue
                            cd = str(item.get("itemCode") or "").strip().zfill(6)
                            if cd in target_codes_3m:
                                _add_3m_unique(cd, wdt, item.get("brokerName"), item.get("title"))
                    if reached_cutoff:
                        break

            for cd in target_codes_3m:
                ent_list = seen_3m_entries.get(cd) or []
                if ent_list:
                    ent_list.sort(key=lambda x: x[0], reverse=True)
                    report_counts_3m[cd] = len(ent_list)
                    report_history_3m[cd] = [[x[0], x[3], x[4]] for x in ent_list]
            print(f"  - [3개월 발간통계] {len(target_codes_3m)}종목 최근 90일 리포트 발간 횟수·내역 집계 완료")
        except Exception as e_3m:
            print(f"  [경고] 최근 3개월 발간 횟수 집계 중 오류(기존값 유지): {e_3m}")

        # 최대 60일 이전까지만 보관 (60일 초과 데이터 자동 정리 + 당일/전날 최종 중복 제거)
        cutoff_str = (datetime.now() - timedelta(days=60)).strftime("%Y-%m-%d")
        pruned_raw = {
            d: lst for d, lst in sorted(by_date.items(), reverse=True)
            if d >= cutoff_str and isinstance(lst, list) and len(lst) > 0
        }
        pruned_by_date = _dedup_reports_by_date_map(pruned_raw)
        sorted_dates = sorted(pruned_by_date.keys(), reverse=True)
        latest_date = sorted_dates[0] if sorted_dates else today_str
        latest_reports = pruned_by_date.get(latest_date, [])
        active_codes_60d = {
            str(r.get("stock_code") or "").strip().zfill(6)
            for lst in pruned_by_date.values() for r in lst if r.get("stock_code")
        }
        pruned_counts_3m = {cd: report_counts_3m[cd] for cd in sorted(active_codes_60d) if cd in report_counts_3m}
        pruned_history_3m = {cd: report_history_3m[cd] for cd in sorted(active_codes_60d) if cd in report_history_3m}

        payload = {
            "date": latest_date,
            "updatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "retentionDays": 60,
            "sourceUrl": base_list_url,
            "dates": sorted_dates,
            "byDate": pruned_by_date,
            "reports": latest_reports,
            "reportCounts3m": pruned_counts_3m,
            "reportHistory3m": pruned_history_3m,
        }
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        total_saved = sum(len(v) for v in pruned_by_date.values())
        print(f" ★ 한경·네이버 통합 기업 리포트 저장 완료: 최신일 {latest_date}({len(latest_reports)}건) / 총 {len(sorted_dates)}일 · {total_saved}건 (최대 60일 보관)")
        print(f"{'='*80}")
        return payload
    except Exception as e:
        print(f"  [경고] 한경 리포트 수집 중 오류 발생(기존 데이터 유지): {e}")
        return _load_hankyung_reports(here)


def _load_hankyung_reports(here):
    json_path = os.path.join(here, "hankyung_reports.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data.get("byDate"), dict):
                dt = data.get("date") or ""
                reps = data.get("reports") or []
                data["byDate"] = {dt: reps} if (dt and reps) else {}
            data["byDate"] = _dedup_reports_by_date_map(data["byDate"])
            data["dates"] = sorted(data["byDate"].keys(), reverse=True)
            if data["dates"]:
                data["date"] = data["dates"][0]
                data["reports"] = data["byDate"][data["date"]]
            return data
        except Exception:
            pass
    return {"date": "", "updatedAt": "", "retentionDays": 60, "sourceUrl": "https://consensus.hankyung.com/analysis/list?skinType=business", "dates": [], "byDate": {}, "reports": []}


def _load_investor_flow(here):
    json_path = os.path.join(here, "investor_flow.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("byDate", {})
                data.setdefault("byWeek", {})
                data["dates"] = sorted(data["byDate"].keys(), reverse=True)
                data["weeks"] = sorted(data["byWeek"].keys(), reverse=True)
                data["latestDate"] = data["dates"][0] if data["dates"] else ""
                data["latestWeek"] = data["weeks"][0] if data["weeks"] else ""
                return data
        except Exception:
            pass
    return {"updatedAt": "", "latestDate": "", "latestWeek": "", "dates": [], "weeks": [], "byDate": {}, "byWeek": {}}


def _load_semicon_cycle(here):
    json_path = os.path.join(here, "semicon_cycle.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("series", [])
                data.setdefault("source", {})
                return data
        except Exception:
            pass
    return {"updatedAt": "", "hasKosisData": False, "latestMonth": "", "source": {}, "series": []}


def _load_trendforce_weekly(here):
    json_path = os.path.join(here, "trendforce_weekly.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("weeklyRadar", [])
                data.setdefault("spotPrices", {"dram": [], "nand": []})
                data.setdefault("weeklySpotReports", [])
                data.setdefault("researchReports", [])
                return data
        except Exception:
            pass
    return {
        "updatedAt": "",
        "latestDate": "",
        "source": "TrendForce",
        "weeklyRadar": [],
        "spotPrices": {"dramUpdatedAt": "", "nandUpdatedAt": "", "dram": [], "nand": []},
        "weeklySpotReports": [],
        "researchReports": [],
    }


def _load_macro_realestate(here):
    json_path = os.path.join(here, "macro_realestate.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("summary", {})
                data.setdefault("regimes", [])
                data.setdefault("series", [])
                return data
        except Exception:
            pass
    return {"updatedAt": "", "startYm": "1995-01", "latestYm": "", "summary": {}, "regimes": [], "series": []}


def _load_kb_realestate_regions(here):
    json_path = os.path.join(here, "kb_realestate_regions.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("yms", [])
                data.setdefault("regions", [])
                return data
        except Exception:
            pass
    return {"updatedAt": "", "kbUpdateDate": "", "startYm": "1995-01", "latestYm": "", "yms": [], "regions": []}


def _load_us_macro_indicators(here):
    json_path = os.path.join(here, "us_macro_indicators.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("indicators", [])
                data.setdefault("recentFeed", [])
                data.setdefault("upcomingFeed", [])
                return data
        except Exception:
            pass
    return {"updatedAt": "", "indicators": [], "recentFeed": [], "upcomingFeed": []}


def _load_us_market(here):
    json_path = os.path.join(here, "us_market.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("indices", [])
                data.setdefault("sectorEtfs", [])
                data.setdefault("sectorFlows", [])
                data.setdefault("stocks", [])
                return data
        except Exception:
            pass
    return {"updatedAt": "", "tradeDate": "", "universeCount": 0, "indices": [], "sectorEtfs": [], "sectorFlows": [], "stocks": [], "summary": {}}


def _load_global_newhighs(here):
    json_path = os.path.join(here, "global_newhighs.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                # nameCache는 웹 대시보드에 불필요하므로 제외하여 용량 경량화
                return {
                    "updatedAt": data.get("updatedAt") or "",
                    "us": data.get("us") or {},
                    "jp": data.get("jp") or {},
                    "history": data.get("history") or {"us": {}, "jp": {}},
                }
        except Exception:
            pass
    return {"updatedAt": "", "us": {}, "jp": {}, "history": {"us": {}, "jp": {}}}


def _load_kr_market(here):
    json_path = os.path.join(here, "kr_market.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.setdefault("indices", [])
                data.setdefault("bullets", [])
                data.setdefault("nxtTopVal", [])
                data.setdefault("nxtTopUp", [])
                data.setdefault("nxtThemeFlow", [])
                data.setdefault("sectorStrength", [])
                data.setdefault("news", [])
                return data
        except Exception:
            pass
    return {"updatedAt": "", "tradeDate": "", "sessionLabel": "", "defaultMode": "NXT", "indices": [], "bullets": [], "nxtTopVal": [], "nxtTopUp": [], "nxtThemeFlow": [], "sectorStrength": [], "news": []}


def _load_industry_reports(here):
    json_path = os.path.join(here, "industry_reports.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict) and isinstance(d.get("byDate"), dict):
                return d
        except Exception:
            pass
    return {
        "latestDate": "",
        "updatedAt": "",
        "retentionDays": 30,
        "scheduleInfo": "매일 2회 자동 업데이트 (09:15 · 16:03 KST)",
        "sources": {
            "hankyung": "https://consensus.hankyung.com/analysis/list?skinType=industry",
            "naver": "https://stock.naver.com/research/industry",
        },
        "dates": [],
        "byDate": {},
    }


def build_web_dashboard(here):
    """
    최신 KOSPI / KOSDAQ 통합 엑셀(.xlsx) 파일 및 한경 기업 리포트(hankyung_reports.json)를 읽어
    웹 브라우저 및 GitHub Pages에서 무료로 바로 열람 가능한 index.html 파일을 생성합니다.
    """
    print(f"\n{'='*80}")
    print(" ▶ 웹페이지(index.html) 대시보드 생성 중...")
    datasets = {}
    for mkt in MARKETS:
        data = _extract_market_excel_for_web(here, mkt)
        if data:
            datasets[mkt] = data
            print(f"  - [{mkt}] 데이터 로드 완료: {data['filename']} (시트 {len(data['sheets'])}개, 상향 {data['upCount']}셀 / 하향 {data['downCount']}셀)")

    if not datasets:
        print("  [경고] 변환할 엑셀(.xlsx) 파일을 찾지 못해 index.html 생성을 건너뜁니다.")
        return None

    reports_data = _load_hankyung_reports(here)
    print(f"  - [리포트] 한경 기업 리포트 로드 완료: {len(reports_data.get('reports', []))}건 (기준일: {reports_data.get('date', '-')})")

    industry_reports_data = _load_industry_reports(here)
    _ind_latest_dt = industry_reports_data.get("latestDate") or ""
    _ind_latest_cnt = len((industry_reports_data.get("byDate") or {}).get(_ind_latest_dt, []))
    print(f"  - [산업리포트] 한경+네이버 산업 리포트 로드 완료: {_ind_latest_cnt}건 (최신일: {_ind_latest_dt or '-'} · 보관 {len(industry_reports_data.get('dates', []))}일)")

    flow_data = _load_investor_flow(here)
    print(f"  - [수급동향] 키움 수급 로드 완료: 일간 {len(flow_data.get('dates', []))}일 / 주간 {len(flow_data.get('weeks', []))}주 (최신: {flow_data.get('latestDate') or '-'})")

    semicon_data = _load_semicon_cycle(here)
    print(f"  - [반도체사이클] 통계청 재고순환 로드: {len(semicon_data.get('series', []))}개월 (통계청 최신월: {semicon_data.get('latestMonth') or '미연동'})")

    trendforce_data = _load_trendforce_weekly(here)
    print(f"  - [트렌드포스] Weekly Radar {len(trendforce_data.get('weeklyRadar', []))}호 · 주간 현물 {len(trendforce_data.get('weeklySpotReports', []))}주 · 반도체 리서치 {len(trendforce_data.get('researchReports', []))}건 (최신: {trendforce_data.get('latestDate') or '-'})")

    realestate_data = _load_macro_realestate(here)
    print(f"  - [금리·부동산] 미·한 기준금리 vs KB서울아파트 로드: {len(realestate_data.get('series', []))}개월 ({realestate_data.get('startYm') or '-'} ~ {realestate_data.get('latestYm') or '-'})")

    us_macro_data = _load_us_macro_indicators(here)
    print(f"  - [미국거시지표] 10대 핵심지표 로드: {len(us_macro_data.get('indicators', []))}개 · 예정일정 {len(us_macro_data.get('upcomingFeed', []))}건 (업데이트: {us_macro_data.get('updatedAt') or '-'})")

    kb_reg_data = _load_kb_realestate_regions(here)
    print(f"  - [KB부동산지역] {len(kb_reg_data.get('regions', []))}개 지역 로드 ({kb_reg_data.get('startYm') or '-'} ~ {kb_reg_data.get('latestYm') or '-'})")

    us_data = _load_us_market(here)
    print(f"  - [미국시장] 미국 거래대금·섹터 로드: {len(us_data.get('stocks', []))}종목 · 섹터ETF {len(us_data.get('sectorEtfs', []))}개 (거래일: {us_data.get('tradeDate') or '-'})")

    newhighs_data = _load_global_newhighs(here)
    _nh_us = newhighs_data.get("us") or {}
    _nh_jp = newhighs_data.get("jp") or {}
    print(f"  - [미·일신고가] 미국 52주 {_nh_us.get('high52Count', 0)}/역사적 {_nh_us.get('athCount', 0)} ({_nh_us.get('tradeDate') or '-'}) · 일본 52주 {_nh_jp.get('high52Count', 0)}/역사적 {_nh_jp.get('athCount', 0)} ({_nh_jp.get('tradeDate') or '-'})")

    kr_data = _load_kr_market(here)
    print(f"  - [국내시장] 국내 브리핑·NXT·섹터 로드: NXT {kr_data.get('nxtActiveCount', 0)}종목 · 국내 {len(kr_data.get('sectorStrength', []))}테마 ({kr_data.get('sessionLabel') or '-'})")

    op_hist_raw = _load_op_estimate_history(here)
    op_hist_compact = {
        "quarter": op_hist_raw.get("quarter", _current_quarter_ym()),
        "col": op_hist_raw.get("col", ""),
        "stocks": {
            cd: {
                "lv": int(ent.get("level") or 0),
                "u": int(ent.get("upCount") or 0),
                "d": int(ent.get("downCount") or 0),
                "p": ent.get("totalPct"),
                "m": ent.get("memo") or "",
            }
            for cd, ent in (op_hist_raw.get("stocks") or {}).items()
        },
    }
    up_tracked_cnt = sum(1 for v in op_hist_compact["stocks"].values() if v["lv"] >= 1)
    down_tracked_cnt = sum(1 for v in op_hist_compact["stocks"].values() if v["lv"] <= -1)
    print(f"  - [분기OP추적] {op_hist_compact['quarter']}(E) 추적 {len(op_hist_compact['stocks'])}종목 (상향 강조 {up_tracked_cnt}종목 / 하향 강조 {down_tracked_cnt}종목)")

    json_payload = json.dumps(datasets, ensure_ascii=False).replace("</", "<\\/")
    reports_payload = json.dumps(reports_data, ensure_ascii=False).replace("</", "<\\/")
    op_hist_payload = json.dumps(op_hist_compact, ensure_ascii=False).replace("</", "<\\/")
    # index.html 초기 로딩 속도 유지를 위해 최근 31일(일간) + 14주(주간)만 인라인 내장하고,
    # 1년치 전체 데이터(investor_flow.json)는 웹에서 비동기 fetch()로 즉시 병합 로딩
    _all_d = flow_data.get("dates") or []
    _all_w = flow_data.get("weeks") or []
    _inline_d = _all_d[:31]
    _inline_w = _all_w[:14]
    flow_inline = {
        "updatedAt": flow_data.get("updatedAt") or "",
        "latestDate": flow_data.get("latestDate") or "",
        "latestWeek": flow_data.get("latestWeek") or "",
        "dates": _inline_d,
        "weeks": _inline_w,
        "totalDays": len(_all_d),
        "totalWeeks": len(_all_w),
        "hasFullArchive": (len(_all_d) > len(_inline_d)) or (len(_all_w) > len(_inline_w)),
        "marketCaps": flow_data.get("marketCaps") or {},
        "closeDates": flow_data.get("closeDates") or [],
        "dailyCloses": flow_data.get("dailyCloses") or {},
        "byDate": {k: flow_data["byDate"][k] for k in _inline_d if k in (flow_data.get("byDate") or {})},
        "byWeek": {k: flow_data["byWeek"][k] for k in _inline_w if k in (flow_data.get("byWeek") or {})},
    }
    flow_payload = json.dumps(flow_inline, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    semicon_payload = json.dumps(semicon_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    trendforce_payload = json.dumps(trendforce_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    realestate_payload = json.dumps(realestate_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    us_macro_payload = json.dumps(us_macro_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    kb_reg_payload = json.dumps(kb_reg_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    us_payload = json.dumps(us_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    newhighs_payload = json.dumps(newhighs_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    kr_payload = json.dumps(kr_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    industry_reports_payload = json.dumps(industry_reports_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    _now_kst = datetime.now(timezone(timedelta(hours=9)))
    page_build_id = _now_kst.strftime("%Y%m%d_%H%M%S")
    import hashlib as _hashlib

    def _md5_short(s, n=10):
        return _hashlib.md5(s.encode("utf-8")).hexdigest()[:n]

    try:
        with open(os.path.abspath(__file__), "rb") as _sf:
            _ui_hash = _hashlib.md5(_sf.read()).hexdigest()[:12]
    except Exception:
        _ui_hash = page_build_id

    _pc_sync_at = ""
    _pc_sync_ts = 0
    try:
        _pc_sync_path = os.path.join(here, "pc_sync_state.json")
        if os.path.isfile(_pc_sync_path):
            with open(_pc_sync_path, "r", encoding="utf-8") as _psf:
                _psd = json.load(_psf) or {}
            _pc_sync_at = str(_psd.get("updatedAt") or "")
            for _ent in (_psd.get("modes") or {}).values():
                if isinstance(_ent, dict):
                    _t = int(_ent.get("ts") or 0)
                    if _t > _pc_sync_ts:
                        _pc_sync_ts = _t
                        if _ent.get("at"):
                            _pc_sync_at = str(_ent.get("at"))
    except Exception:
        pass

    page_versions = {
        "buildId": page_build_id,
        "updatedAt": _now_kst.strftime("%Y-%m-%d %H:%M:%S"),
        "uiHash": _ui_hash,
        "screenerHash": _md5_short(json_payload + op_hist_payload),
        "krHash": _md5_short(kr_payload),
        "usHash": _md5_short(us_payload),
        "nhHash": _md5_short(newhighs_payload),
        "flowHash": _md5_short(flow_payload),
        "semiconHash": _md5_short(semicon_payload),
        "tfHash": _md5_short(trendforce_payload),
        "reHash": _md5_short(realestate_payload),
        "usMacroHash": _md5_short(us_macro_payload),
        "kbRegHash": _md5_short(kb_reg_payload),
        "repHash": _md5_short(reports_payload),
        "indHash": _md5_short(industry_reports_payload),
        "krAt": kr_data.get("updatedAt") or "",
        "usAt": us_data.get("updatedAt") or "",
        "pcAt": _pc_sync_at,
        "pcTs": _pc_sync_ts,
    }
    page_versions_json = json.dumps(page_versions, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    try:
        with open(os.path.join(here, "version.json"), "w", encoding="utf-8") as _vf:
            json.dump(page_versions, _vf, ensure_ascii=False)
    except Exception:
        pass

    html_content = f"""<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>KOSPI · KOSDAQ 200 영업이익 성장·수익성 스크리너</title>
  <link rel="icon" type="image/svg+xml" href="favicon.svg?v=1" />
  <link rel="icon" type="image/png" sizes="192x192" href="favicon.png?v=1" />
  <link rel="shortcut icon" href="favicon.ico?v=1" />
  <link rel="apple-touch-icon" href="favicon.png?v=1" />
  <style>
    :root {{
      --bg: #f4f6fb;
      --card: #ffffff;
      --text: #1e293b;
      --muted: #64748b;
      --border: #cbd5e1;
      --border-light: #e2e8f0;
      --primary: #2563eb;
      --primary-bg: #eff6ff;
      --kospi: #1d4ed8;
      --kosdaq: #059669;
      --up-bg: #ffc7ce;
      --up-text: #9c0006;
      --down-bg: #bdd7ee;
      --down-text: #0c4a6e;
      --pass-bg: #dcfce7;
      --pass-text: #166534;
      --header-bg: #1e293b;
      --header-text: #f8fafc;
    }}
    * {{ box-sizing: border-box; }}
    html, body {{
      height: 100%;
    }}
    body {{
      margin: 0;
      font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, 'Malgun Gothic', '맑은 고딕', sans-serif;
      background: #f8fafc;
      color: var(--text);
      font-size: 13px;
      display: flex;
      flex-direction: column;
      height: 100vh;
      overflow: hidden;
    }}
    /* 상단 슬림 화이트 헤더 (MONEYLAND 스타일) */
    .topbar {{
      background: #ffffff;
      color: #0f172a;
      height: 48px;
      padding: 0 14px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      flex-shrink: 0;
      border-bottom: 1px solid #e2e8f0;
      z-index: 50;
    }}
    .topbar-left {{
      display: flex;
      align-items: center;
      gap: 10px;
      min-width: 0;
    }}
    .menu-toggle-btn {{
      width: 32px;
      height: 32px;
      border: 1px solid #e2e8f0;
      background: #f8fafc;
      border-radius: 7px;
      font-size: 16px;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      color: #334155;
      transition: background 0.15s;
    }}
    .menu-toggle-btn:hover {{
      background: #e2e8f0;
    }}
    .brand-logo {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 15.5px;
      font-weight: 900;
      letter-spacing: -0.4px;
      color: #1e3a8a;
      white-space: nowrap;
      cursor: pointer;
    }}
    .brand-icon {{
      width: 26px;
      height: 26px;
      border-radius: 7px;
      display: block;
      flex-shrink: 0;
      box-shadow: 0 1px 3px rgba(30, 58, 138, 0.22);
    }}
    .top-date-chip {{
      font-size: 11.5px;
      font-weight: 700;
      color: #475569;
      background: #f1f5f9;
      padding: 4px 9px;
      border-radius: 7px;
      white-space: nowrap;
    }}
    .top-visitor-chip {{
      display: none;
      align-items: center;
      gap: 4px;
      font-size: 11.5px;
      font-weight: 800;
      color: #0f766e;
      background: #f0fdfa;
      border: 1px solid #99f6e4;
      padding: 3px 9px;
      border-radius: 7px;
      white-space: nowrap;
      cursor: help;
    }}
    .sidebar-visitor-box {{
      margin-top: 8px;
      padding: 7px 10px;
      background: #f0fdfa;
      border: 1px solid #99f6e4;
      border-radius: 8px;
      font-size: 11px;
      font-weight: 700;
      color: #0f766e;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }}
    .topbar-center {{
      display: flex;
      align-items: center;
      gap: 10px;
      flex: 1;
      max-width: 640px;
      min-width: 0;
    }}
    .global-search {{
      width: 250px;
      max-width: 100%;
      padding: 6px 11px;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      font-size: 12px;
      background: #f8fafc;
      outline: none;
    }}
    .global-search:focus {{
      background: #fff;
      border-color: #2563eb;
      box-shadow: 0 0 0 2px rgba(37,99,235,0.14);
    }}
    .top-disclaimer {{
      font-size: 11px;
      color: #94a3b8;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    .top-actions {{
      display: flex;
      align-items: center;
      gap: 6px;
      flex-shrink: 0;
    }}
    .dl-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      background: #f1f5f9;
      color: #1e293b;
      text-decoration: none;
      padding: 5px 10px;
      border-radius: 7px;
      font-weight: 700;
      font-size: 11.5px;
      border: 1px solid #cbd5e1;
      transition: all 0.15s;
      white-space: nowrap;
    }}
    .dl-btn:hover {{
      background: #e2e8f0;
      border-color: #94a3b8;
    }}
    /* 좌측 사이드바 + 우측 메인 콘텐츠 셸 */
    .app-shell {{
      flex: 1;
      min-height: 0;
      display: flex;
      position: relative;
      overflow: hidden;
    }}
    .sidebar {{
      width: 186px;
      background: #ffffff;
      border-right: 1px solid #e2e8f0;
      padding: 10px 8px 16px;
      overflow-y: auto;
      flex-shrink: 0;
      display: flex;
      flex-direction: column;
      gap: 12px;
      transition: width 0.18s ease, padding 0.18s ease;
    }}
    body.sidebar-collapsed .sidebar {{
      width: 0;
      padding-left: 0;
      padding-right: 0;
      border-right: none;
      overflow: hidden;
    }}
    .nav-section {{
      display: flex;
      flex-direction: column;
      gap: 2px;
    }}
    .nav-section-title {{
      font-size: 10.5px;
      font-weight: 700;
      color: #94a3b8;
      padding: 4px 10px 3px;
      letter-spacing: 0.2px;
      white-space: nowrap;
    }}
    .nav-item {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      width: 100%;
      border: none;
      background: transparent;
      color: #334155;
      padding: 7px 10px;
      border-radius: 8px;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      text-align: left;
      text-decoration: none;
      white-space: nowrap;
      transition: background 0.12s, color 0.12s;
    }}
    .nav-item:hover {{
      background: #f1f5f9;
      color: #0f172a;
    }}
    .nav-item.active {{
      background: #1d4ed8;
      color: #ffffff;
      box-shadow: 0 2px 6px rgba(29,78,216,0.28);
    }}
    .nav-item-left {{
      display: inline-flex;
      align-items: center;
      gap: 7px;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    .nav-badge {{
      font-size: 10.5px;
      font-weight: 800;
      padding: 1px 6px;
      border-radius: 999px;
      background: #f1f5f9;
      color: #475569;
    }}
    .nav-item.active .nav-badge {{
      background: rgba(255,255,255,0.24);
      color: #ffffff;
    }}
    .nav-badge.up {{ background: #ffe4e6; color: #be123c; }}
    .nav-badge.down {{ background: #dbeafe; color: #1d4ed8; }}
    .nav-badge.new {{ background: #ede9fe; color: #6d28d9; }}
    .nav-divider {{
      height: 1px;
      background: #f1f5f9;
      margin: 2px 6px;
    }}
    .sidebar-backdrop {{
      display: none;
      position: fixed;
      inset: 48px 0 0 0;
      background: rgba(15,23,42,0.35);
      z-index: 39;
    }}
    .container {{
      flex: 1;
      min-width: 0;
      min-height: 0;
      display: flex;
      flex-direction: column;
      padding: 10px 14px 10px;
      overflow: hidden;
    }}
    .page-header {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 8px;
      flex-shrink: 0;
    }}
    .page-title-group {{
      display: flex;
      align-items: baseline;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .page-title {{
      margin: 0;
      font-size: 18px;
      font-weight: 900;
      color: #0f172a;
      letter-spacing: -0.4px;
    }}
    .page-subtitle {{
      font-size: 12px;
      color: #64748b;
      font-weight: 600;
    }}
    .meta-badges {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      align-items: center;
      font-size: 11.5px;
    }}
    .meta-pill {{
      background: var(--card);
      border: 1px solid var(--border);
      padding: 4px 9px;
      border-radius: 999px;
      font-weight: 600;
    }}
    .meta-pill.up {{
      background: var(--up-bg);
      color: var(--up-text);
      border-color: #f8a5b0;
    }}
    .meta-pill.down {{
      background: var(--down-bg);
      color: var(--down-text);
      border-color: #93c5fd;
    }}
    .sheet-tabs {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 8px;
      background: transparent;
      padding: 0;
      flex-shrink: 0;
    }}
    .sheet-btn {{
      border: 1px solid #cbd5e1;
      background: #ffffff;
      color: #334155;
      padding: 5px 11px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      transition: all 0.15s;
    }}
    .sheet-btn:hover {{
      background: #f1f5f9;
    }}
    .sheet-btn.active {{
      background: #2563eb;
      color: #fff;
      border-color: #2563eb;
      box-shadow: 0 2px 6px rgba(37,99,235,0.22);
    }}
    .sheet-count {{
      background: rgba(100,116,139,0.14);
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 11px;
    }}
    .sheet-btn.active .sheet-count {{
      background: rgba(255,255,255,0.24);
      color: #fff;
    }}
    .sheet-btn.tab-up {{
      background: #fff1f2;
      color: #9f1239;
      border-color: #fda4af;
    }}
    .sheet-btn.tab-up:hover {{
      background: #ffe4e6;
    }}
    .sheet-btn.tab-up.active {{
      background: #be123c;
      color: #fff;
      border-color: #be123c;
    }}
    .sheet-btn.tab-up.active .sheet-count {{
      background: rgba(255,255,255,0.25);
      color: #fff;
    }}
    .sheet-btn.tab-down {{
      background: #eff6ff;
      color: #1e40af;
      border-color: #93c5fd;
    }}
    .sheet-btn.tab-down:hover {{
      background: #dbeafe;
    }}
    .sheet-btn.tab-down.active {{
      background: #1d4ed8;
      color: #fff;
      border-color: #1d4ed8;
    }}
    .sheet-btn.tab-down.active .sheet-count {{
      background: rgba(255,255,255,0.25);
      color: #fff;
    }}
    .meta-pill.clickable {{
      cursor: pointer;
      transition: transform 0.12s;
    }}
    .meta-pill.clickable:hover {{
      transform: translateY(-1px);
      filter: brightness(0.96);
    }}
    .controls-panel {{
      background: var(--card);
      border: 1px solid var(--border-light);
      border-radius: 9px;
      padding: 7px 10px;
      margin-bottom: 8px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-shrink: 0;
    }}
    .filter-left, .group-right {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .search-input, .select-box {{
      padding: 5px 9px;
      border: 1px solid var(--border);
      border-radius: 7px;
      font-size: 12px;
      outline: none;
    }}
    .search-input {{
      width: 195px;
    }}
    .search-input:focus, .select-box:focus {{
      border-color: var(--primary);
      box-shadow: 0 0 0 2px rgba(37,99,235,0.15);
    }}
    .grp-btn {{
      border: 1px solid var(--border);
      background: #f8fafc;
      color: #334155;
      padding: 5px 9px;
      border-radius: 7px;
      font-size: 11.5px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.15s;
    }}
    .grp-btn.open {{
      background: #dbeafe;
      color: #1e40af;
      border-color: #93c5fd;
    }}
    .table-wrap {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 9px;
      overflow: auto;
      flex: 1;
      min-height: 0;
      position: relative;
      box-shadow: 0 2px 6px rgba(0,0,0,0.04);
    }}
    .pagination-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-top: 8px;
      padding: 6px 12px;
      background: var(--card);
      border: 1px solid var(--border-light);
      border-radius: 9px;
      flex-shrink: 0;
      font-size: 12px;
    }}
    .page-controls {{
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .pg-btn {{
      border: 1px solid var(--border);
      background: #f8fafc;
      color: var(--text);
      padding: 4px 10px;
      border-radius: 6px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.12s;
    }}
    .pg-btn:hover:not(:disabled) {{
      background: #e2e8f0;
    }}
    .pg-btn:disabled {{
      opacity: 0.45;
      cursor: not-allowed;
    }}
    .pg-info {{
      font-weight: 700;
      color: #1e293b;
      padding: 0 6px;
    }}
    table {{
      border-collapse: separate;
      border-spacing: 0;
      width: max-content;
      min-width: 100%;
      font-size: 12px;
    }}
    thead th {{
      position: sticky;
      top: 0;
      z-index: 20;
      background: var(--header-bg);
      color: var(--header-text);
      padding: 6px 5px;
      font-weight: 700;
      font-size: 11.5px;
      line-height: 1.25;
      text-align: center;
      white-space: pre-line;
      border-bottom: 2px solid #0f172a;
      border-right: 1px solid #334155;
      cursor: pointer;
      user-select: none;
    }}
    thead th.has-tip {{
      text-decoration: underline dotted rgba(147,197,253,0.75);
      text-underline-offset: 2px;
    }}
    thead th:hover {{
      background: #334155;
    }}
    tbody td {{
      padding: 5px 6px;
      border-bottom: 1px solid var(--border-light);
      border-right: 1px solid var(--border-light);
      white-space: nowrap;
      background: #fff;
    }}
    tbody tr:nth-child(even) td {{
      background: #f8fafc;
    }}
    tbody tr:hover td:not(.tone-up1):not(.tone-up2):not(.tone-up3):not(.tone-down1):not(.tone-down2):not(.tone-down3):not(.name-up1):not(.name-up2):not(.name-up3):not(.name-up4):not(.name-down1):not(.name-down2):not(.name-down3):not(.name-down4) {{
      background: #eef2ff !important;
    }}
    /* 현재 분기 예상 영업이익 누적 상향/하향 4단계 농도 색상 (±5% / ±10% / ±15% / ±20%↑↓) */
    td.name-up1 {{
      background: #fff1f2 !important;
      color: #9f1239;
      box-shadow: inset 3px 0 0 #fda4af;
      cursor: help;
    }}
    td.name-up2 {{
      background: #fecdd3 !important;
      color: #881337;
      box-shadow: inset 3px 0 0 #f43f5e;
      cursor: help;
    }}
    td.name-up3 {{
      background: #fb7185 !important;
      color: #4c0519;
      box-shadow: inset 3px 0 0 #be123c;
      cursor: help;
    }}
    td.name-up4 {{
      background: #dc2626 !important;
      color: #ffffff !important;
      box-shadow: inset 3px 0 0 #7f1d1d;
      cursor: help;
    }}
    td.name-up4 strong {{ color: #ffffff !important; }}
    td.name-up4 .ext-link {{ background: rgba(255,255,255,0.22); color: #ffffff; }}
    td.name-down1 {{
      background: #eff6ff !important;
      color: #1e40af;
      box-shadow: inset 3px 0 0 #93c5fd;
      cursor: help;
    }}
    td.name-down2 {{
      background: #bfdbfe !important;
      color: #1e3a8a;
      box-shadow: inset 3px 0 0 #3b82f6;
      cursor: help;
    }}
    td.name-down3 {{
      background: #60a5fa !important;
      color: #0f172a;
      box-shadow: inset 3px 0 0 #1d4ed8;
      cursor: help;
    }}
    td.name-down4 {{
      background: #1d4ed8 !important;
      color: #ffffff !important;
      box-shadow: inset 3px 0 0 #1e3a8a;
      cursor: help;
    }}
    td.name-down4 strong {{ color: #ffffff !important; }}
    td.name-down4 .ext-link {{ background: rgba(255,255,255,0.22); color: #ffffff; }}
    .op-cnt-badge {{
      display: inline-block;
      margin-left: 3px;
      padding: 0px 4px;
      border-radius: 4px;
      font-size: 10px;
      font-weight: 800;
      vertical-align: middle;
    }}
    .op-cnt-1 {{ background: #ffe4e6; color: #be123c; }}
    .op-cnt-2 {{ background: #fda4af; color: #881337; }}
    .op-cnt-3 {{ background: #be123c; color: #ffffff; }}
    .op-cnt-4 {{ background: #7f1d1d; color: #fef08a; }}
    /* 틀 고정 (종목코드~섹터2) */
    .freeze-on th.sticky-col-0, .freeze-on td.sticky-col-0 {{
      position: sticky; left: 0px; z-index: 15; min-width: 58px; max-width: 58px;
    }}
    .freeze-on th.sticky-col-1, .freeze-on td.sticky-col-1 {{
      position: sticky; left: 58px; z-index: 15; min-width: 130px; max-width: 130px;
      overflow: hidden; text-overflow: ellipsis;
    }}
    .freeze-on th.sticky-col-2, .freeze-on td.sticky-col-2 {{
      position: sticky; left: 188px; z-index: 15; min-width: 72px; max-width: 72px;
      overflow: hidden; text-overflow: ellipsis;
    }}
    .freeze-on th.sticky-col-3, .freeze-on td.sticky-col-3 {{
      position: sticky; left: 260px; z-index: 15; min-width: 78px; max-width: 78px;
      overflow: hidden; text-overflow: ellipsis;
      border-right: 2px solid #475569 !important;
    }}
    .freeze-on thead th.sticky-col-0,
    .freeze-on thead th.sticky-col-1,
    .freeze-on thead th.sticky-col-2,
    .freeze-on thead th.sticky-col-3 {{
      z-index: 30;
    }}
    /* 연도별 경계 진한 세로선 */
    th.b-left, td.b-left {{
      border-left: 2px solid #1e293b !important;
    }}
    th.b-right, td.b-right {{
      border-right: 2px solid #1e293b !important;
    }}
    /* 예상이익 상향/하향 3단계 농도 셀 (<5% / 5~10% / 10%↑↓) */
    td.tone-up1 {{
      background: #ffe4e6 !important;
      color: #9f1239;
      font-weight: 700;
      cursor: help;
    }}
    td.tone-up2 {{
      background: #fca5a5 !important;
      color: #7f1d1d;
      font-weight: 800;
      cursor: help;
    }}
    td.tone-up3 {{
      background: #dc2626 !important;
      color: #ffffff !important;
      font-weight: 800;
      cursor: help;
    }}
    td.tone-down1 {{
      background: #dbeafe !important;
      color: #1e40af;
      font-weight: 700;
      cursor: help;
    }}
    td.tone-down2 {{
      background: #93c5fd !important;
      color: #172554;
      font-weight: 800;
      cursor: help;
    }}
    td.tone-down3 {{
      background: #1d4ed8 !important;
      color: #ffffff !important;
      font-weight: 800;
      cursor: help;
    }}
    .legend-bar {{
      display: inline-flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 4px;
      font-size: 11px;
      font-weight: 700;
    }}
    .lg-chip {{
      padding: 2px 6px;
      border-radius: 5px;
      border: 1px solid rgba(0,0,0,0.08);
    }}
    .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
    .center {{ text-align: center; }}
    .pos {{ color: #dc2626; font-weight: 700; }}
    .neg {{ color: #2563eb; font-weight: 700; }}
    .badge-true {{
      display: inline-block;
      background: var(--pass-bg);
      color: var(--pass-text);
      font-weight: 800;
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 11px;
    }}
    .badge-false {{
      color: #cbd5e1;
    }}
    .q-icon {{
      display: inline-block;
      margin-left: 4px;
      width: 15px;
      height: 15px;
      line-height: 15px;
      border-radius: 50%;
      background: #3b82f6;
      color: #fff;
      font-size: 10px;
      text-align: center;
      cursor: help;
    }}
    .ext-link {{
      display: inline-block;
      margin-left: 4px;
      padding: 1px 4px;
      font-size: 10px;
      border-radius: 4px;
      background: #e2e8f0;
      color: #334155;
      text-decoration: none;
      font-weight: 700;
    }}
    .ext-link:hover {{
      background: #cbd5e1;
    }}
    .tooltip-box {{
      position: fixed;
      z-index: 9999;
      background: #0f172a;
      color: #f8fafc;
      padding: 10px 13px;
      border-radius: 9px;
      font-size: 12px;
      line-height: 1.55;
      max-width: 360px;
      white-space: pre-wrap;
      box-shadow: 0 8px 24px rgba(0,0,0,0.3);
      border: 1px solid #334155;
      pointer-events: none;
      display: none;
    }}
    .mkt-btn.active-REPORTS {{
      background: #7c3aed;
      color: #fff;
      border-color: #7c3aed;
      box-shadow: 0 2px 8px rgba(124,58,237,0.28);
    }}
    .rep-badge-link {{
      display: inline-block;
      margin-left: 3px;
      padding: 1px 4px;
      font-size: 10px;
      border-radius: 4px;
      background: #ede9fe;
      color: #6d28d9;
      text-decoration: none;
      font-weight: 800;
      cursor: pointer;
      border: 1px solid #c4b5fd;
    }}
    .rep-badge-link:hover {{
      background: #ddd6fe;
    }}
    .reports-view {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
    }}
    .reports-view.active {{
      display: flex;
    }}
    .reports-grid-wrap {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding: 2px 2px 14px;
    }}
    .reports-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(460px, 1fr));
      gap: 12px;
    }}
    .rep-card {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 11px;
      padding: 13px 15px;
      display: flex;
      flex-direction: column;
      gap: 8px;
      box-shadow: 0 2px 6px rgba(0,0,0,0.04);
      transition: border-color 0.15s, box-shadow 0.15s;
    }}
    .rep-card:hover {{
      border-color: #93c5fd;
      box-shadow: 0 4px 12px rgba(37,99,235,0.09);
    }}
    .rep-card.highlight {{
      border: 2px solid #7c3aed;
      box-shadow: 0 0 0 4px rgba(124,58,237,0.16);
    }}
    .rep-card-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      border-bottom: 1px solid var(--border-light);
      padding-bottom: 8px;
    }}
    .rep-stock-title {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 6px;
    }}
    .rep-stock-name {{
      font-size: 15px;
      font-weight: 800;
      color: #0f172a;
    }}
    .rep-code {{
      font-size: 11.5px;
      color: #64748b;
      font-weight: 600;
    }}
    .rep-pill {{
      font-size: 11px;
      font-weight: 700;
      padding: 2px 7px;
      border-radius: 999px;
    }}
    .rep-pill.chg-상향 {{ background: #ffe4e6; color: #be123c; border: 1px solid #fda4af; }}
    .rep-pill.chg-하향 {{ background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; }}
    .rep-pill.chg-신규 {{ background: #ede9fe; color: #6d28d9; border: 1px solid #c4b5fd; }}
    .rep-pill.chg-유지 {{ background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }}
    .rep-pill.chg-없음 {{ background: #f8fafc; color: #94a3b8; border: 1px solid #e2e8f0; }}
    .rep-pill.scr-pass {{ background: #dcfce7; color: #166534; }}
    .rep-pill.scr-seq {{ background: #fef3c7; color: #92400e; }}
    .rep-pill.scr-up {{ background: #fee2e2; color: #b91c1c; }}
    .rep-target-box {{
      text-align: right;
      font-size: 12px;
      line-height: 1.35;
    }}
    .rep-target-price {{
      font-size: 14px;
      font-weight: 800;
      color: #1e3a8a;
    }}
    .rep-headline {{
      font-size: 13.5px;
      font-weight: 800;
      color: #1e293b;
      line-height: 1.4;
    }}
    .rep-meta-row {{
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      font-size: 11.5px;
      color: #475569;
      background: #f8fafc;
      padding: 5px 9px;
      border-radius: 7px;
    }}
    .rep-summary-list {{
      margin: 0;
      padding-left: 17px;
      display: flex;
      flex-direction: column;
      gap: 4px;
      font-size: 12.5px;
      line-height: 1.5;
      color: #334155;
    }}
    .rep-card-foot {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      margin-top: auto;
      padding-top: 6px;
      border-top: 1px dashed var(--border-light);
    }}
    .rep-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 4px 9px;
      border-radius: 6px;
      font-size: 11.5px;
      font-weight: 700;
      text-decoration: none;
      cursor: pointer;
      border: 1px solid var(--border);
      background: #f8fafc;
      color: #1e293b;
    }}
    .rep-btn:hover {{ background: #e2e8f0; }}
    .rep-btn.pdf {{
      background: #fef2f2;
      color: #b91c1c;
      border-color: #fecaca;
    }}
    .rep-btn.pdf:hover {{ background: #fee2e2; }}
    .rep-btn.scr {{
      background: #eff6ff;
      color: #1d4ed8;
      border-color: #bfdbfe;
    }}
    .rep-btn.scr:hover {{ background: #dbeafe; }}
    .rep-sheet-card {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      margin-bottom: 14px;
      overflow: hidden;
      box-shadow: 0 1px 3px rgba(15,23,42,0.05);
    }}
    .rep-sheet-head {{
      padding: 10px 14px;
      background: linear-gradient(135deg, #f8fafc 0%, #eff6ff 100%);
      border-bottom: 1px solid #dbeafe;
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
    }}
    .rep-sheet-title {{
      font-size: 13.5px;
      font-weight: 800;
      color: #1e3a8a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .rep-sheet-wrap {{
      overflow-x: auto;
    }}
    .rep-sheet-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12.2px;
    }}
    .rep-sheet-tbl th {{
      background: #f8fafc;
      color: #475569;
      font-weight: 800;
      font-size: 11.5px;
      padding: 7px 10px;
      border-bottom: 1px solid var(--border);
      text-align: left;
      white-space: nowrap;
    }}
    .rep-sheet-tbl th.num, .rep-sheet-tbl td.num {{ text-align: right; }}
    .rep-sheet-tbl th.ctr, .rep-sheet-tbl td.ctr {{ text-align: center; }}
    .rep-sheet-tbl td {{
      padding: 7px 10px;
      border-bottom: 1px solid #f1f5f9;
      color: #1e293b;
      vertical-align: middle;
    }}
    .rep-sheet-tbl tbody tr:hover td {{ background: #f8fafc; }}
    .rep-sheet-tbl tbody tr.row-up td {{ background: #fff7f8; }}
    .rep-sheet-tbl tbody tr.row-up:hover td {{ background: #ffeef0; }}
    .rep-scr-mini {{
      display: inline-flex;
      align-items: center;
      gap: 2px;
      margin-left: 5px;
      padding: 1px 6px;
      border-radius: 5px;
      border: 1px solid #bfdbfe;
      background: #eff6ff;
      color: #1d4ed8;
      font-size: 10.5px;
      font-weight: 800;
      cursor: pointer;
      vertical-align: middle;
      line-height: 1.4;
      transition: all 0.14s ease;
    }}
    .rep-scr-mini:hover {{
      background: #dbeafe;
      border-color: #60a5fa;
      color: #1e40af;
    }}
    .rep-sheet-link {{
      color: #0f172a;
      font-weight: 700;
      cursor: pointer;
    }}
    .rep-sheet-link:hover {{ color: #2563eb; text-decoration: underline; }}
    .rep-tp-up {{ color: #dc2626; font-weight: 800; white-space: nowrap; }}
    .rep-tp-down {{ color: #2563eb; font-weight: 800; white-space: nowrap; }}
    .rep-tp-new {{ color: #6d28d9; font-weight: 800; white-space: nowrap; }}
    .rep-tp-old {{ color: #94a3b8; font-weight: 600; text-decoration: line-through; margin-right: 3px; font-size: 11.5px; }}
    .rep-3m-badge {{
      display: inline-block;
      padding: 1px 7px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 800;
      white-space: nowrap;
    }}
    .rep-3m-badge.hi {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .rep-3m-badge.mid {{ background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }}
    .rep-3m-badge.low {{ background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }}
    .rep-flow-cell {{
      display: inline-flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 2px;
      line-height: 1.2;
      white-space: nowrap;
    }}
    .rep-flow-sum {{
      font-size: 12px;
      font-weight: 800;
      letter-spacing: -0.01em;
    }}
    .rep-flow-sum.buy {{ color: #dc2626; }}
    .rep-flow-sum.sell {{ color: #2563eb; }}
    .rep-flow-mcap {{
      font-size: 10px;
      font-weight: 600;
      color: #64748b;
      margin-left: 3px;
    }}
    .rep-flow-parts {{
      display: inline-flex;
      flex-wrap: nowrap;
      gap: 3px;
      font-size: 10px;
      font-weight: 700;
    }}
    .rep-flow-p {{
      padding: 0 4px;
      border-radius: 3px;
    }}
    .rep-flow-p.buy {{ background: #fef2f2; color: #b91c1c; border: 1px solid #fecaca; }}
    .rep-flow-p.sell {{ background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; }}
    .live-quote-box {{
      position: fixed;
      z-index: 10100;
      display: none;
      width: 248px;
      background: #ffffff;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      box-shadow: 0 10px 28px rgba(15, 23, 42, 0.18);
      padding: 10px 12px;
      pointer-events: none;
      color: #0f172a;
    }}
    .lq-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      margin-bottom: 4px;
    }}
    .lq-name {{ font-size: 13px; font-weight: 800; color: #0f172a; }}
    .lq-stat {{
      font-size: 10px;
      font-weight: 800;
      padding: 1px 6px;
      border-radius: 999px;
      background: #dcfce7;
      color: #15803d;
    }}
    .lq-stat.closed {{ background: #f1f5f9; color: #64748b; }}
    .lq-stat.nxt-pre {{ background: #fef3c7; color: #b45309; }}
    .lq-stat.nxt-after {{ background: #ede9fe; color: #6d28d9; }}
    .lq-price-row {{
      display: flex;
      align-items: baseline;
      gap: 7px;
      margin-bottom: 5px;
    }}
    .lq-price {{ font-size: 18px; font-weight: 900; letter-spacing: -0.3px; }}
    .lq-chg {{ font-size: 12.5px; font-weight: 800; }}
    .lq-up {{ color: #dc2626; }}
    .lq-down {{ color: #2563eb; }}
    .lq-flat {{ color: #475569; }}
    .lq-ohl {{
      display: flex;
      justify-content: space-between;
      font-size: 10.5px;
      color: #64748b;
      padding: 4px 0 6px;
      border-top: 1px dashed #e2e8f0;
    }}
    .lq-chart {{
      width: 100%;
      height: auto;
      display: block;
      border-radius: 6px;
      border: 1px solid #f1f5f9;
      background: #fafafa;
    }}
    .lq-nxt-chart-wrap {{
      border: 1px solid #e2e8f0;
      border-radius: 6px;
      background: linear-gradient(180deg, #f8fafc 0%, #ffffff 100%);
      padding: 5px 6px 4px;
    }}
    .lq-nxt-chart-hd {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      font-size: 9.5px;
      font-weight: 800;
      color: #6d28d9;
      margin-bottom: 3px;
    }}
    .lq-nxt-chart-img-box {{
      position: relative;
      height: 68px;
      border-radius: 4px;
      background-image:
        linear-gradient(to bottom, rgba(148,163,184,0.16) 1px, transparent 1px),
        linear-gradient(to right, rgba(148,163,184,0.12) 1px, transparent 1px);
      background-size: 100% 22px, 25% 100%;
      overflow: hidden;
    }}
    .lq-nxt-chart-img {{
      width: 100%;
      height: 100%;
      object-fit: fill;
      display: block;
    }}
    .lq-nxt-chart-img.up {{
      filter: brightness(0) saturate(100%) invert(23%) sepia(89%) saturate(4200%) hue-rotate(350deg) brightness(92%) contrast(102%);
    }}
    .lq-nxt-chart-img.down {{
      filter: brightness(0) saturate(100%) invert(31%) sepia(93%) saturate(2600%) hue-rotate(210deg) brightness(96%) contrast(102%);
    }}
    .lq-nxt-axis {{
      display: flex;
      justify-content: space-between;
      font-size: 9px;
      color: #94a3b8;
      margin-top: 2px;
      font-variant-numeric: tabular-nums;
    }}
    .lq-foot {{
      margin-top: 4px;
      font-size: 10px;
      color: #94a3b8;
      text-align: right;
    }}
    .flow-view {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
      overflow: hidden;
    }}
    .flow-view.active {{ display: flex; }}
    .flow-body-wrap {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding-right: 4px;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }}
    .flow-mode-group {{
      display: inline-flex;
      background: #f1f5f9;
      border: 1px solid var(--border-light);
      border-radius: 8px;
      padding: 2px;
      gap: 2px;
    }}
    .flow-mode-btn {{
      border: none;
      background: transparent;
      color: #475569;
      padding: 5px 10px;
      border-radius: 6px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
    }}
    .flow-mode-btn.active {{
      background: #2563eb;
      color: #fff;
      box-shadow: 0 1px 2px rgba(37,99,235,0.25);
    }}
    .flow-mode-btn.mkt-kp.active {{
      background: var(--kospi);
      color: #fff;
    }}
    .flow-mode-btn.mkt-kq.active {{
      background: var(--kosdaq);
      color: #fff;
    }}
    .flow-overlap-box {{
      background: linear-gradient(135deg, #fff7ed 0%, #fef2f2 100%);
      border: 1px solid #fed7aa;
      border-radius: 10px;
      padding: 10px 14px;
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}
    .flow-overlap-title {{
      font-size: 12.5px;
      font-weight: 800;
      color: #9a3412;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .flow-overlap-chips {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }}
    .flow-ov-chip {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: #fff;
      border: 1px solid #fdba74;
      border-radius: 999px;
      padding: 3px 10px;
      font-size: 12px;
      font-weight: 700;
      color: #7c2d12;
      cursor: pointer;
    }}
    .flow-ov-chip:hover {{ background: #ffedd5; }}
    .flow-ov-chip.sell {{
      border-color: #93c5fd;
      color: #1e3a8a;
    }}
    .flow-ov-chip.sell:hover {{ background: #dbeafe; }}
    .flow-cols-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 12px;
      align-items: start;
    }}
    .flow-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-radius: 10px;
      overflow: hidden;
      box-shadow: 0 1px 3px rgba(15,23,42,0.04);
      display: flex;
      flex-direction: column;
    }}
    .flow-card-head {{
      padding: 10px 12px;
      background: #f8fafc;
      border-bottom: 1px solid var(--border-light);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }}
    .flow-card-title {{
      font-size: 14px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .flow-subhead {{
      padding: 6px 12px;
      font-size: 11.5px;
      font-weight: 800;
      display: flex;
      align-items: center;
      justify-content: space-between;
    }}
    .flow-subhead.buy {{ background: #fef2f2; color: #b91c1c; border-bottom: 1px solid #fecaca; }}
    .flow-subhead.sell {{ background: #eff6ff; color: #1d4ed8; border-top: 1px solid #bfdbfe; border-bottom: 1px solid #bfdbfe; }}
    .flow-tbl-scroll {{
      width: 100%;
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
    }}
    .flow-mini-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
    }}
    .flow-mini-tbl th {{
      background: #f8fafc;
      color: #475569;
      font-weight: 700;
      font-size: 11px;
      padding: 5px 6px;
      border-bottom: 1px solid var(--border-light);
      text-align: right;
    }}
    .flow-mini-tbl th:nth-child(1), .flow-mini-tbl th:nth-child(2) {{ text-align: left; }}
    .flow-mini-tbl td {{
      padding: 5px 6px;
      border-bottom: 1px solid #f1f5f9;
      text-align: right;
      white-space: nowrap;
    }}
    .flow-mini-tbl td:nth-child(1) {{ text-align: center; color: #94a3b8; font-weight: 700; width: 26px; }}
    .flow-mini-tbl td:nth-child(2) {{ text-align: left; white-space: normal; }}
    .flow-mini-tbl tr:hover td {{ background: #f8fafc; }}
    .flow-amt-up {{ color: #dc2626; font-weight: 800; }}
    .flow-amt-down {{ color: #2563eb; font-weight: 800; }}
    .flow-mcap-hi-up {{
      background: #fee2e2;
      color: #991b1b;
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 4px;
      display: inline-block;
    }}
    .flow-mcap-hi-down {{
      background: #dbeafe;
      color: #1e3a8a;
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 4px;
      display: inline-block;
    }}
    .flow-streak-hi {{
      font-weight: 800;
      padding: 1px 6px;
      border-radius: 999px;
      font-size: 11px;
      display: inline-block;
    }}
    .flow-streak-hi.buy {{ background: #dc2626; color: #fff; }}
    .flow-streak-hi.sell {{ background: #1d4ed8; color: #fff; }}
    .flow-streak-mid {{
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 999px;
      font-size: 11px;
      display: inline-block;
    }}
    .flow-streak-mid.buy {{ background: #fee2e2; color: #991b1b; }}
    .flow-streak-mid.sell {{ background: #dbeafe; color: #1e40af; }}
    .flow-insight-box {{
      background: linear-gradient(135deg, #f8fafc 0%, #eff6ff 100%);
      border: 1px solid #bfdbfe;
      border-radius: 10px;
      padding: 11px 14px;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }}
    .flow-insight-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .flow-insight-title {{
      font-size: 13px;
      font-weight: 800;
      color: #1e3a8a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .flow-regime-badge {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      font-size: 11.5px;
      font-weight: 800;
      padding: 2px 9px;
      border-radius: 999px;
    }}
    .flow-regime-badge.bull {{ background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }}
    .flow-regime-badge.mix {{ background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }}
    .flow-regime-badge.bear {{ background: #dbeafe; color: #1e3a8a; border: 1px solid #93c5fd; }}
    .flow-insight-lead {{
      font-size: 12.5px;
      line-height: 1.55;
      color: #1e293b;
      background: #ffffff;
      border: 1px solid #dbeafe;
      border-radius: 8px;
      padding: 8px 11px;
    }}
    .flow-insight-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
    }}
    .flow-insight-item {{
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 12px;
      line-height: 1.5;
      color: #334155;
    }}
    .flow-insight-item-hd {{
      font-weight: 800;
      font-size: 12px;
      margin-bottom: 3px;
      display: flex;
      align-items: center;
      gap: 5px;
    }}
    .flow-ins-link {{
      font-weight: 800;
      color: #0f172a;
      cursor: pointer;
      text-decoration: underline;
      text-decoration-color: #cbd5e1;
      text-underline-offset: 2px;
    }}
    .flow-ins-link:hover {{ color: #2563eb; text-decoration-color: #2563eb; }}
    @media (max-width: 960px) {{
      .flow-insight-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    .home-view {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
      overflow: hidden;
    }}
    .home-view.active {{ display: flex; }}
    .home-body-wrap {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding-right: 4px;
      display: flex;
      flex-direction: column;
      gap: 14px;
    }}
    .home-split-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
    }}
    .home-mkt-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-top: 3px solid var(--kospi);
      border-radius: 10px;
      padding: 12px 14px;
      box-shadow: 0 1px 3px rgba(15,23,42,0.04);
      display: flex;
      flex-direction: column;
      gap: 8px;
    }}
    .home-mkt-card.kq {{ border-top-color: var(--kosdaq); }}
    .home-mkt-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      flex-wrap: wrap;
    }}
    .home-mkt-title {{
      font-size: 14.5px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .home-net-strip {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }}
    .home-net-pill {{
      font-size: 11.5px;
      font-weight: 700;
      padding: 3px 8px;
      border-radius: 6px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      color: #334155;
    }}
    .home-net-pill.up {{ background: #fef2f2; border-color: #fecaca; color: #b91c1c; }}
    .home-net-pill.down {{ background: #eff6ff; border-color: #bfdbfe; color: #1d4ed8; }}
    .home-mkt-lead {{
      font-size: 12.2px;
      line-height: 1.55;
      color: #1e293b;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 7px;
      padding: 7px 10px;
    }}
    .home-mkt-bullets {{
      display: flex;
      flex-direction: column;
      gap: 5px;
      font-size: 12px;
      line-height: 1.5;
      color: #334155;
    }}
    .home-mkt-foot {{
      margin-top: auto;
      padding-top: 6px;
      border-top: 1px dashed #e2e8f0;
      display: flex;
      justify-content: flex-end;
    }}
    .home-sec-card {{
      background: linear-gradient(135deg, #ffffff 0%, #f8fafc 100%);
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      padding: 13px 15px;
      display: flex;
      flex-direction: column;
      gap: 10px;
    }}
    .home-sec-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
    }}
    .home-sec-title {{
      font-size: 14.5px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .home-sec-summary {{
      font-size: 12.5px;
      line-height: 1.6;
      color: #1e293b;
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      border-radius: 8px;
      padding: 9px 12px;
    }}
    .home-sec-bars {{
      display: flex;
      flex-direction: column;
      gap: 7px;
    }}
    .home-sec-row {{
      display: grid;
      grid-template-columns: 140px 1fr 120px;
      align-items: center;
      gap: 10px;
      font-size: 12px;
    }}
    .home-sec-name {{
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 4px;
      flex-wrap: wrap;
    }}
    .home-sec-bar-wrap {{
      display: flex;
      flex-direction: column;
      gap: 3px;
    }}
    .home-sec-track {{
      height: 10px;
      background: #f1f5f9;
      border-radius: 999px;
      overflow: hidden;
      display: flex;
    }}
    .home-sec-fill-kp {{ background: #2563eb; height: 100%; }}
    .home-sec-fill-kq {{ background: #10b981; height: 100%; }}
    .home-sec-stocks {{
      font-size: 11px;
      color: #475569;
      line-height: 1.35;
    }}
    .home-sec-stat {{
      text-align: right;
      font-weight: 800;
      color: #dc2626;
      white-space: nowrap;
    }}
    .home-both-badge {{
      display: inline-block;
      font-size: 9.5px;
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 999px;
      background: #fef3c7;
      color: #92400e;
      border: 1px solid #fcd34d;
    }}
    .home-top15-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
    }}
    @media (max-width: 1100px) {{
      .home-split-grid, .home-top15-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 680px) {{
      .home-sec-row {{ grid-template-columns: minmax(0, 1fr); gap: 4px; }}
      .home-sec-stat {{ text-align: left; }}
    }}
    .flow-mkt-tag {{
      display: inline-block;
      font-size: 9.5px;
      font-weight: 700;
      padding: 0px 4px;
      border-radius: 3px;
      margin-left: 3px;
      vertical-align: middle;
    }}
    .flow-mkt-tag.kp {{ background: #dbeafe; color: #1d4ed8; }}
    .flow-mkt-tag.kq {{ background: #d1fae5; color: #047857; }}
    .flow-co-tag {{
      display: inline-block;
      font-size: 9.5px;
      font-weight: 800;
      padding: 0px 4px;
      border-radius: 3px;
      margin-left: 3px;
      background: #ffedd5;
      color: #c2410c;
    }}
    .flow-empty-guide {{
      background: #fff;
      border: 1px dashed #93c5fd;
      border-radius: 12px;
      padding: 26px 24px;
      max-width: 760px;
      margin: 18px auto;
      line-height: 1.7;
      color: #334155;
    }}
    .flow-empty-guide h3 {{ margin: 0 0 10px; color: #1e3a8a; font-size: 16px; }}
    .flow-empty-guide code {{
      background: #f1f5f9;
      padding: 2px 6px;
      border-radius: 4px;
      font-size: 12px;
      color: #0f172a;
    }}
    .semicon-view {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
      overflow: hidden;
    }}
    .semicon-view.active {{ display: flex; }}
    .semi-body-wrap {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding-right: 4px;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }}
    .semi-kpi-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
    }}
    .semi-kpi-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-radius: 10px;
      padding: 11px 14px;
      box-shadow: 0 1px 2px rgba(15,23,42,0.03);
      display: flex;
      flex-direction: column;
      gap: 4px;
    }}
    .semi-kpi-label {{
      font-size: 11.5px;
      font-weight: 700;
      color: #64748b;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }}
    .semi-kpi-val {{
      font-size: 20px;
      font-weight: 900;
      color: #0f172a;
      letter-spacing: -0.02em;
    }}
    .semi-kpi-val.up {{ color: #dc2626; }}
    .semi-kpi-val.down {{ color: #2563eb; }}
    .semi-kpi-sub {{
      font-size: 11px;
      color: #475569;
      font-weight: 600;
    }}
    .semi-phase-badge {{
      display: inline-block;
      padding: 1px 8px;
      border-radius: 999px;
      font-size: 10.5px;
      font-weight: 800;
    }}
    .semi-phase-badge.recover {{ background: #dcfce7; color: #15803d; border: 1px solid #86efac; }}
    .semi-phase-badge.expand {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .semi-phase-badge.slowdown {{ background: #ffedd5; color: #c2410c; border: 1px solid #fdba74; }}
    .semi-phase-badge.contract {{ background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; }}
    .semi-chart-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-radius: 10px;
      padding: 12px 14px;
      box-shadow: 0 1px 3px rgba(15,23,42,0.04);
      display: flex;
      flex-direction: column;
      gap: 8px;
    }}
    .semi-chart-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .semi-chart-title {{
      font-size: 13.5px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .semi-legend {{
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
      font-size: 11px;
      font-weight: 700;
      color: #475569;
    }}
    .semi-leg-dot {{
      display: inline-block;
      width: 9px;
      height: 9px;
      border-radius: 999px;
      margin-right: 4px;
      vertical-align: middle;
    }}
    .semi-split-grid {{
      display: grid;
      grid-template-columns: 1.25fr 1fr;
      gap: 12px;
    }}
    .semi-svg-wrap {{
      position: relative;
      width: 100%;
      overflow: hidden;
    }}
    .semi-svg-wrap svg {{
      display: block;
      width: 100%;
      height: auto;
      user-select: none;
    }}
    .semi-tbl-wrap {{
      max-height: 300px;
      overflow: auto;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
    }}
    .semi-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 11.5px;
    }}
    .semi-tbl th {{
      position: sticky;
      top: 0;
      background: #f8fafc;
      color: #334155;
      font-weight: 800;
      padding: 7px 8px;
      border-bottom: 1px solid #cbd5e1;
      text-align: right;
      white-space: nowrap;
      z-index: 2;
    }}
    .semi-tbl th.ctr, .semi-tbl td.ctr {{ text-align: center; }}
    .semi-tbl td {{
      padding: 6px 8px;
      border-bottom: 1px solid #f1f5f9;
      text-align: right;
      white-space: nowrap;
      color: #1e293b;
      font-weight: 600;
    }}
    .semi-tbl tbody tr:hover td {{ background: #f8fafc; }}
    .era-kpi-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 8px;
    }}
    .era-kpi {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 8px 11px;
      display: flex;
      flex-direction: column;
      gap: 2px;
    }}
    .era-kpi-top {{
      font-size: 11px;
      font-weight: 800;
      color: #475569;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }}
    .era-kpi-val {{
      font-size: 17px;
      font-weight: 900;
      color: #0f172a;
      letter-spacing: -0.02em;
      display: flex;
      align-items: baseline;
      gap: 6px;
      flex-wrap: wrap;
    }}
    .era-kpi-sub {{
      font-size: 10.8px;
      color: #64748b;
      font-weight: 600;
      line-height: 1.35;
    }}
    .era-hover-bar {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px 14px;
      padding: 6px 10px;
      border-radius: 7px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      font-size: 11.5px;
      color: #334155;
      min-height: 30px;
    }}
    .era-mode-group {{
      display: inline-flex;
      border: 1px solid #cbd5e1;
      border-radius: 7px;
      overflow: hidden;
      background: #f8fafc;
    }}
    .era-mode-btn {{
      border: none;
      background: transparent;
      padding: 4px 9px;
      font-size: 11px;
      font-weight: 800;
      color: #475569;
      cursor: pointer;
    }}
    .era-mode-btn.active {{
      background: #0f172a;
      color: #ffffff;
    }}
    .era-ev-strip {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 5px;
      padding: 8px 10px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
    }}
    .era-ev-strip-title {{
      font-size: 11px;
      font-weight: 800;
      color: #334155;
      margin-right: 4px;
    }}
    .era-ev-pill {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 3px 8px;
      border-radius: 999px;
      border: 1px solid #fde68a;
      background: #fffbeb;
      color: #92400e;
      font-size: 11px;
      font-weight: 800;
      cursor: pointer;
      transition: all 0.14s ease;
    }}
    .era-ev-pill:hover, .era-ev-pill.active {{
      background: #f59e0b;
      border-color: #d97706;
      color: #ffffff;
      transform: translateY(-1px);
    }}
    .era-ev-pill.peak {{
      border-color: #bfdbfe;
      background: #eff6ff;
      color: #1d4ed8;
    }}
    .era-ev-pill.peak:hover, .era-ev-pill.peak.active {{
      background: #2563eb;
      border-color: #1d4ed8;
      color: #ffffff;
    }}
    .era-ev-pill.post {{
      border-color: #cbd5e1;
      background: #f1f5f9;
      color: #475569;
    }}
    .era-ev-pill.post:hover, .era-ev-pill.post.active {{
      background: #475569;
      border-color: #334155;
      color: #ffffff;
    }}
    .tf-grid-2 {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 12px;
    }}
    .tf-card {{
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 14px 16px;
      box-shadow: 0 1px 3px rgba(15,23,42,0.03);
      min-width: 0;
    }}
    .tf-card-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 10px;
      flex-wrap: wrap;
    }}
    .tf-card-title {{
      font-size: 14px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .tf-card-sub {{
      font-size: 11px;
      color: #64748b;
      font-weight: 600;
    }}
    .tf-spot-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
    }}
    .tf-spot-tbl th {{
      text-align: left;
      font-size: 10.5px;
      font-weight: 700;
      color: #64748b;
      padding: 5px 6px;
      border-bottom: 1px solid #e2e8f0;
      white-space: nowrap;
    }}
    .tf-spot-tbl th.num, .tf-spot-tbl td.num {{
      text-align: right;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }}
    .tf-spot-tbl td {{
      padding: 6px 6px;
      border-bottom: 1px solid #f1f5f9;
      color: #1e293b;
      font-weight: 600;
    }}
    .tf-spot-tbl tr:last-child td {{ border-bottom: none; }}
    .tf-week-strip {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 12px;
    }}
    .tf-pill {{
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #334155;
      border-radius: 999px;
      padding: 4px 11px;
      font-size: 11.5px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.14s ease;
    }}
    .tf-pill:hover {{ border-color: #6366f1; color: #4338ca; background: #eef2ff; }}
    .tf-pill.active {{ background: #4f46e5; border-color: #4f46e5; color: #ffffff; }}
    .tf-summary-box {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-left: 4px solid #4f46e5;
      border-radius: 8px;
      padding: 11px 13px;
      font-size: 12.8px;
      line-height: 1.65;
      color: #1e293b;
      margin-bottom: 12px;
    }}
    .tf-sub-box {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 12px 13px;
      font-size: 12.5px;
      line-height: 1.65;
      color: #334155;
    }}
    .tf-sub-box h4 {{
      margin: 0 0 6px 0;
      font-size: 12.5px;
      font-weight: 800;
      display: flex;
      align-items: center;
      gap: 5px;
    }}
    .tf-res-list {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 11px;
    }}
    .tf-res-card {{
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 11px;
      padding: 13px 15px;
      display: flex;
      flex-direction: column;
      gap: 7px;
      transition: border-color 0.14s, box-shadow 0.14s;
    }}
    .tf-res-card:hover {{
      border-color: #93c5fd;
      box-shadow: 0 3px 10px rgba(37,99,235,0.06);
    }}
    .tf-res-meta {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 5px;
      font-size: 10.5px;
      font-weight: 700;
    }}
    .tf-cat-badge {{
      padding: 2px 7px;
      border-radius: 999px;
      background: #eef2ff;
      color: #4338ca;
      border: 1px solid #c7d2fe;
    }}
    .tf-comp-badge {{
      padding: 2px 6px;
      border-radius: 999px;
      background: #f1f5f9;
      color: #334155;
      border: 1px solid #e2e8f0;
    }}
    .tf-res-title {{
      font-size: 13.5px;
      font-weight: 800;
      color: #0f172a;
      line-height: 1.45;
    }}
    .tf-res-title-en {{
      font-size: 11px;
      color: #64748b;
      line-height: 1.35;
    }}
    .tf-res-bullets {{
      margin: 0;
      padding-left: 16px;
      display: flex;
      flex-direction: column;
      gap: 5px;
      font-size: 12.2px;
      line-height: 1.6;
      color: #334155;
    }}
    .tf-link {{
      font-size: 11.5px;
      font-weight: 700;
      color: #2563eb;
      text-decoration: none;
    }}
    .tf-link:hover {{ text-decoration: underline; }}
    .tf-radar-split {{
      display: grid;
      grid-template-columns: minmax(0, 1.08fr) minmax(0, 0.92fr);
      gap: 16px;
      align-items: start;
    }}
    .tf-radar-bullets {{
      margin: 10px 0 0 0;
      padding-left: 18px;
      display: flex;
      flex-direction: column;
      gap: 9px;
      font-size: 13px;
      line-height: 1.65;
      color: #1e293b;
    }}
    .tf-radar-img-box {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 8px;
      text-align: center;
    }}
    .tf-radar-img-box img {{
      width: 100%;
      height: auto;
      border-radius: 6px;
      display: block;
      cursor: zoom-in;
    }}
    .tf-radar-legend {{
      display: flex;
      flex-wrap: wrap;
      justify-content: center;
      gap: 6px 10px;
      margin-top: 7px;
      font-size: 10.8px;
      font-weight: 700;
      color: #475569;
    }}
    @keyframes tfPulse {{
      0%, 100% {{ box-shadow: 0 0 0 0 rgba(22, 163, 74, 0.42); }}
      50% {{ box-shadow: 0 0 0 6px rgba(22, 163, 74, 0); }}
    }}
    .tf-top-new-btn {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 5px 10px;
      border-radius: 999px;
      border: 1px solid #16a34a;
      background: linear-gradient(135deg, #ecfdf5 0%, #dcfce7 100%);
      color: #15803d;
      font-size: 11.5px;
      font-weight: 800;
      cursor: pointer;
      white-space: nowrap;
      animation: tfPulse 2.2s infinite;
      transition: transform 0.12s, background 0.12s;
    }}
    .tf-top-new-btn:hover {{
      background: #16a34a;
      color: #ffffff;
      transform: translateY(-1px);
    }}
    .worker-pill {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      height: 28px;
      padding: 0 9px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 800;
      cursor: pointer;
      white-space: nowrap;
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #475569;
    }}
    .worker-pill.ok {{
      border-color: #bbf7d0;
      background: #f0fdf4;
      color: #15803d;
    }}
    .worker-pill.warn {{
      border-color: #fca5a5;
      background: #fef2f2;
      color: #dc2626;
    }}
    @media (max-width: 768px) {{
      .worker-pill.ok, .worker-pill.idle, .worker-pill-dt, .tf-top-new-btn {{ display: none; }}
      .worker-pill.warn {{ padding: 0 6px; font-size: 10.5px; }}
    }}
    .tf-upd-banner {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 9px 14px;
      margin-bottom: 10px;
      border-radius: 10px;
      border: 1px solid #86efac;
      background: linear-gradient(90deg, #f0fdf4 0%, #ecfdf5 60%, #eff6ff 100%);
      color: #14532d;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(22, 163, 74, 0.08);
      transition: border-color 0.14s, transform 0.12s;
    }}
    .tf-upd-banner:hover {{
      border-color: #16a34a;
      transform: translateY(-1px);
    }}
    .tf-upd-banner-left {{
      display: flex;
      align-items: center;
      gap: 8px;
      min-width: 0;
      flex: 1;
      flex-wrap: wrap;
    }}
    .tf-new-tag {{
      display: inline-flex;
      align-items: center;
      padding: 2px 7px;
      border-radius: 999px;
      background: #16a34a;
      color: #ffffff;
      font-size: 10px;
      font-weight: 900;
      letter-spacing: 0.4px;
      flex-shrink: 0;
    }}
    .tf-upd-banner-title {{
      font-size: 12.5px;
      font-weight: 800;
      color: #0f172a;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      max-width: 100%;
    }}
    .tf-upd-banner-actions {{
      display: inline-flex;
      align-items: center;
      gap: 8px;
      flex-shrink: 0;
    }}
    .tf-upd-go {{
      font-size: 11.5px;
      font-weight: 800;
      color: #15803d;
      background: #ffffff;
      border: 1px solid #86efac;
      border-radius: 999px;
      padding: 3px 10px;
      white-space: nowrap;
    }}
    .tf-upd-dismiss {{
      background: transparent;
      border: none;
      color: #64748b;
      font-size: 15px;
      line-height: 1;
      padding: 2px 4px;
      cursor: pointer;
      border-radius: 4px;
    }}
    .tf-upd-dismiss:hover {{ color: #0f172a; background: rgba(15,23,42,0.06); }}
    .nav-badge.tf-new {{
      background: #16a34a;
      color: #ffffff;
      border-color: #15803d;
      font-weight: 900;
    }}
    @media (max-width: 960px) {{
      .tf-grid-2, .tf-res-list, .tf-radar-split {{ grid-template-columns: 1fr; }}
      .tf-upd-banner {{ padding: 8px 10px; }}
      .tf-upd-banner-title {{ white-space: normal; font-size: 12px; }}
    }}
    .era-ev-tip {{
      position: fixed;
      z-index: 9999;
      pointer-events: none;
      width: 330px;
      max-width: calc(100vw - 24px);
      background: #ffffff;
      border: 1.5px solid #cbd5e1;
      border-radius: 10px;
      padding: 11px 13px;
      box-shadow: 0 12px 28px rgba(15, 23, 42, 0.22);
      display: none;
      color: #0f172a;
      line-height: 1.48;
    }}
    .era-ev-tip-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      margin-bottom: 5px;
      padding-bottom: 6px;
      border-bottom: 1px solid #e2e8f0;
    }}
    .era-ev-tip-title {{
      font-size: 12.5px;
      font-weight: 900;
      color: #0f172a;
    }}
    .era-ev-tip-dd {{
      font-size: 10.5px;
      font-weight: 800;
      padding: 1px 6px;
      border-radius: 999px;
      white-space: nowrap;
    }}
    .era-ev-tip-meta {{
      font-size: 11px;
      font-weight: 700;
      color: #64748b;
      margin-bottom: 7px;
    }}
    .era-ev-tip-row {{
      font-size: 11.5px;
      color: #334155;
      margin-top: 5px;
    }}
    .era-ev-tip-row b {{
      display: inline-block;
      margin-right: 4px;
    }}
    .pe-top50-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-top: 3px solid #7c3aed;
      border-radius: 10px;
      box-shadow: 0 1px 3px rgba(15,23,42,0.04);
      overflow: hidden;
    }}
    .pe-top50-head {{
      padding: 11px 14px;
      background: linear-gradient(135deg, #faf5ff, #f8fafc);
      border-bottom: 1px solid #e9d5ff;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
    }}
    .pe-top50-title {{
      font-size: 14px;
      font-weight: 800;
      color: #4c1d95;
      display: flex;
      align-items: center;
      gap: 7px;
      flex-wrap: wrap;
    }}
    .pe-filter-pills {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      flex-wrap: wrap;
    }}
    .pe-pill-btn {{
      border: 1px solid #cbd5e1;
      background: #fff;
      color: #334155;
      border-radius: 999px;
      padding: 3px 10px;
      font-size: 11.5px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.12s;
    }}
    .pe-pill-btn:hover {{ background: #f1f5f9; }}
    .pe-pill-btn.active {{ background: #6d28d9; color: #fff; border-color: #6d28d9; }}
    .pe-tbl-wrap {{
      overflow-x: auto;
    }}
    .pe-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
    }}
    .pe-tbl th {{
      background: #f8fafc;
      color: #334155;
      font-weight: 800;
      padding: 8px 10px;
      border-bottom: 1px solid #cbd5e1;
      text-align: right;
      white-space: nowrap;
    }}
    .pe-tbl th.lft, .pe-tbl td.lft {{ text-align: left; }}
    .pe-tbl th.ctr, .pe-tbl td.ctr {{ text-align: center; }}
    .pe-tbl td {{
      padding: 7px 10px;
      border-bottom: 1px solid #f1f5f9;
      text-align: right;
      white-space: nowrap;
      color: #1e293b;
      font-weight: 600;
    }}
    .pe-tbl tbody tr:hover td {{ background: #faf5ff; }}
    .pe-tbl tbody tr.pe-row-r1 td {{ background: #fffbeb; }}
    .pe-tbl tbody tr.pe-row-r1:hover td {{ background: #fef3c7; }}
    .pe-rank-badge {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 800;
      cursor: help;
    }}
    .pe-rank-badge.r1 {{ background: #fef3c7; color: #b45309; border: 1px solid #f59e0b; }}
    .pe-rank-badge.r3 {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .pe-rank-badge.r5 {{ background: #ede9fe; color: #6d28d9; border: 1px solid #c4b5fd; }}
    .pe-rank-badge.rn {{ background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }}
    .pe-mcap-pct-hi {{
      display: inline-block;
      background: #fef2f2;
      color: #dc2626;
      border: 1px solid #fecaca;
      border-radius: 6px;
      padding: 1px 6px;
      font-weight: 900;
    }}
    .wl-top-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      background: #fef3c7;
      color: #92400e;
      border: 1px solid #fcd34d;
      padding: 5px 10px;
      border-radius: 7px;
      font-size: 11.5px;
      font-weight: 800;
      cursor: pointer;
      white-space: nowrap;
      transition: all 0.14s;
    }}
    .wl-top-btn:hover {{ background: #fde68a; border-color: #f59e0b; }}
    .wl-top-btn.has-items {{ background: #f59e0b; color: #fff; border-color: #d97706; }}
    .wl-top-btn.has-items:hover {{ background: #d97706; }}
    .wl-star-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border: none;
      background: transparent;
      color: #cbd5e1;
      font-size: 13px;
      line-height: 1;
      padding: 0 3px 0 0;
      margin: 0;
      cursor: pointer;
      vertical-align: middle;
      transition: color 0.12s, transform 0.12s;
    }}
    .wl-star-btn:hover {{ color: #f59e0b; transform: scale(1.18); }}
    .wl-star-btn.on {{ color: #f59e0b; }}
    .flow-rep-r-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 16px;
      height: 16px;
      padding: 0 4px;
      margin-left: 3px;
      border-radius: 4px;
      border: 1px solid #93c5fd;
      background: #dbeafe;
      color: #1d4ed8;
      font-size: 10px;
      font-weight: 900;
      line-height: 1;
      cursor: pointer;
      vertical-align: middle;
      transition: all 0.12s;
    }}
    .flow-rep-r-btn:hover {{
      background: #2563eb;
      color: #fff;
      border-color: #1d4ed8;
      transform: translateY(-0.5px);
    }}
    .flow-rep-r-btn.up {{
      background: #fee2e2;
      color: #dc2626;
      border-color: #fca5a5;
    }}
    .flow-rep-r-btn.up:hover {{
      background: #dc2626;
      color: #fff;
      border-color: #b91c1c;
    }}
    .wl-modal-backdrop {{
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.48);
      z-index: 10000;
      display: none;
      align-items: center;
      justify-content: center;
      padding: 16px;
    }}
    .wl-modal-backdrop.open {{ display: flex; }}
    .wl-modal {{
      background: #fff;
      border-radius: 14px;
      width: 100%;
      max-width: 560px;
      max-height: 86vh;
      display: flex;
      flex-direction: column;
      box-shadow: 0 20px 50px rgba(15, 23, 42, 0.28);
      overflow: hidden;
    }}
    .wl-modal-head {{
      padding: 14px 18px;
      background: linear-gradient(135deg, #fffbeb, #fef3c7);
      border-bottom: 1px solid #fde68a;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }}
    .wl-modal-title {{
      font-size: 15px;
      font-weight: 900;
      color: #78350f;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .wl-modal-close {{
      border: none;
      background: rgba(255,255,255,0.7);
      color: #78350f;
      width: 28px;
      height: 28px;
      border-radius: 8px;
      font-size: 15px;
      font-weight: 800;
      cursor: pointer;
    }}
    .wl-modal-close:hover {{ background: #fde68a; }}
    .wl-modal-body {{
      padding: 14px 18px;
      overflow-y: auto;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }}
    .wl-toolbar {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .wl-chip-list {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      min-height: 54px;
      max-height: 240px;
      overflow-y: auto;
      padding: 10px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      align-content: flex-start;
    }}
    .wl-chip {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 999px;
      padding: 3px 9px;
      font-size: 12px;
      font-weight: 700;
      color: #0f172a;
    }}
    .wl-chip-cd {{ font-size: 10.5px; color: #64748b; font-weight: 600; }}
    .wl-chip-x {{
      border: none;
      background: transparent;
      color: #94a3b8;
      cursor: pointer;
      font-size: 12px;
      font-weight: 800;
      padding: 0 2px;
    }}
    .wl-chip-x:hover {{ color: #dc2626; }}
    .wl-export-row {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
    }}
    .wl-exp-btn {{
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #0f172a;
      border-radius: 9px;
      padding: 10px 8px;
      font-size: 12.5px;
      font-weight: 800;
      cursor: pointer;
      text-align: center;
      transition: all 0.14s;
    }}
    .wl-exp-btn:hover {{ background: #e2e8f0; }}
    .wl-exp-btn.primary {{
      background: #2563eb;
      color: #fff;
      border-color: #1d4ed8;
    }}
    .wl-exp-btn.primary:hover {{ background: #1d4ed8; }}
    .wl-exp-btn:disabled {{ opacity: 0.45; cursor: not-allowed; }}
    .wl-guide-box {{
      background: #f0fdf4;
      border: 1px solid #bbf7d0;
      border-radius: 9px;
      padding: 10px 12px;
      font-size: 11.5px;
      line-height: 1.55;
      color: #166534;
    }}
    .wl-toast {{
      position: fixed;
      bottom: 22px;
      left: 50%;
      transform: translateX(-50%) translateY(16px);
      background: #0f172a;
      color: #fff;
      padding: 8px 16px;
      border-radius: 999px;
      font-size: 12.5px;
      font-weight: 700;
      box-shadow: 0 8px 24px rgba(15,23,42,0.28);
      z-index: 10050;
      opacity: 0;
      pointer-events: none;
      transition: opacity 0.18s, transform 0.18s;
    }}
    .wl-toast.show {{ opacity: 1; transform: translateX(-50%) translateY(0); }}
    .us-view {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
      overflow: hidden;
    }}
    .us-view.active {{ display: flex; }}
    .us-body-wrap {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding-right: 4px;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }}
    .us-body-wrap > *, .semi-body-wrap > * {{
      flex-shrink: 0;
    }}
    .us-idx-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
    }}
    .kr-idx-body {{
      display: flex;
      align-items: flex-end;
      justify-content: space-between;
      gap: 10px;
      margin-top: 2px;
      min-width: 0;
    }}
    .kr-idx-left {{
      display: flex;
      flex-direction: column;
      gap: 2px;
      min-width: 0;
      flex: 0 0 auto;
    }}
    .kr-idx-spark-box {{
      flex: 1 1 128px;
      min-width: 88px;
      max-width: 175px;
      display: flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 2px;
    }}
    .kr-idx-spark-svg {{
      width: 100%;
      height: 48px;
      display: block;
      overflow: visible;
    }}
    .kr-idx-spark-hl {{
      font-size: 9.8px;
      font-weight: 700;
      color: #64748b;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
      display: flex;
      gap: 6px;
      align-items: center;
    }}
    .us-idx-card {{
      background: #fff;
      border: 1px solid var(--border-light);
      border-radius: 10px;
      padding: 10px 13px;
      box-shadow: 0 1px 2px rgba(15,23,42,0.03);
      display: flex;
      flex-direction: column;
      gap: 4px;
    }}
    .us-idx-top {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      font-size: 12px;
      font-weight: 800;
      color: #0f172a;
    }}
    .us-idx-price {{
      font-size: 18px;
      font-weight: 900;
      color: #0f172a;
      display: flex;
      align-items: baseline;
      gap: 7px;
    }}
    .us-idx-sub {{
      font-size: 11px;
      font-weight: 700;
      color: #64748b;
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .us-etf-grid {{
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 7px;
    }}
    .us-etf-tile {{
      border-radius: 8px;
      padding: 8px 9px;
      border: 1px solid #e2e8f0;
      cursor: pointer;
      transition: transform 0.12s, box-shadow 0.12s;
      display: flex;
      flex-direction: column;
      gap: 2px;
    }}
    .us-etf-tile:hover {{ transform: translateY(-1px); box-shadow: 0 3px 10px rgba(15,23,42,0.08); }}
    .us-etf-tile.active {{ outline: 2px solid #1d4ed8; outline-offset: 1px; }}
    .us-etf-tile.up2 {{ background: #fee2e2; border-color: #fca5a5; color: #991b1b; }}
    .us-etf-tile.up1 {{ background: #fef2f2; border-color: #fecaca; color: #b91c1c; }}
    .us-etf-tile.flat {{ background: #f8fafc; border-color: #e2e8f0; color: #334155; }}
    .us-etf-tile.dn1 {{ background: #eff6ff; border-color: #bfdbfe; color: #1d4ed8; }}
    .us-etf-tile.dn2 {{ background: #dbeafe; border-color: #93c5fd; color: #1e3a8a; }}
    .us-sig-badge {{
      display: inline-block;
      padding: 2px 7px;
      border-radius: 999px;
      font-size: 10.5px;
      font-weight: 800;
      white-space: nowrap;
    }}
    .us-sig-badge.accum {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .us-sig-badge.dist {{ background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; }}
    .us-sig-badge.surge {{ background: #fef3c7; color: #b45309; border: 1px solid #fcd34d; }}
    .us-rvol-hi {{
      display: inline-block;
      padding: 1px 6px;
      border-radius: 5px;
      background: #fef3c7;
      color: #b45309;
      border: 1px solid #fcd34d;
      font-weight: 900;
    }}
    .us-flow-row {{
      display: grid;
      grid-template-columns: 115px 1fr 110px;
      align-items: center;
      gap: 10px;
      font-size: 12px;
      padding: 4px 0;
    }}
    .us-flow-bar-track {{
      height: 11px;
      background: #f1f5f9;
      border-radius: 999px;
      overflow: hidden;
      display: flex;
    }}
    /* ===== KB 아파트 2개 지역 비교 대시보드 ===== */
    .kb-sel-bar {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      padding: 11px 14px;
      margin-bottom: 12px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      box-shadow: 0 1px 4px rgba(15,23,42,0.04);
    }}
    .kb-sel-pair {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 7px;
    }}
    .kb-sel-box {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #f8fafc;
      border: 1.5px solid #cbd5e1;
      border-radius: 9px;
      padding: 4px 8px;
    }}
    .kb-sel-box.a {{ border-color: #fca5a5; background: #fef2f2; }}
    .kb-sel-box.b {{ border-color: #93c5fd; background: #eff6ff; }}
    .kb-sel-dot {{
      width: 9px;
      height: 9px;
      border-radius: 999px;
      flex-shrink: 0;
    }}
    .kb-sel-box select {{
      border: none;
      background: transparent;
      font-size: 13px;
      font-weight: 800;
      color: #0f172a;
      outline: none;
      cursor: pointer;
    }}
    .kb-swap-btn {{
      border: 1px solid #cbd5e1;
      background: #fff;
      color: #334155;
      border-radius: 8px;
      padding: 5px 9px;
      font-size: 12px;
      font-weight: 800;
      cursor: pointer;
    }}
    .kb-swap-btn:hover {{ background: #f1f5f9; }}
    .kb-kpi-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 12px;
    }}
    .kb-kpi-card {{
      background: #fff;
      border: 1.5px solid #cbd5e1;
      border-radius: 12px;
      padding: 12px 14px;
      display: flex;
      flex-direction: column;
      gap: 4px;
      box-shadow: 0 1px 4px rgba(15,23,42,0.04);
    }}
    .kb-kpi-card.a {{ border-top: 3px solid #dc2626; }}
    .kb-kpi-card.b {{ border-top: 3px solid #2563eb; }}
    .kb-kpi-card.diff {{ border-top: 3px solid #0f766e; background: linear-gradient(180deg, #f8fafc 0%, #ffffff 100%); }}
    .kb-rank-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      font-variant-numeric: tabular-nums;
    }}
    .kb-rank-tbl th {{
      background: #f8fafc;
      color: #475569;
      font-weight: 800;
      font-size: 11px;
      padding: 7px 9px;
      border-bottom: 1px solid #cbd5e1;
      text-align: right;
      white-space: nowrap;
    }}
    .kb-rank-tbl th.left, .kb-rank-tbl td.left {{ text-align: left; }}
    .kb-rank-tbl td {{
      padding: 7px 9px;
      border-bottom: 1px solid #f1f5f9;
      text-align: right;
      color: #0f172a;
      white-space: nowrap;
    }}
    .kb-rank-tbl tbody tr {{ cursor: pointer; }}
    .kb-rank-tbl tbody tr:hover td {{ background: #f8fafc; }}
    .kb-rank-tbl tbody tr.is-a td {{ background: #fef2f2; }}
    .kb-rank-tbl tbody tr.is-b td {{ background: #eff6ff; }}
    @media (max-width: 900px) {{
      .kb-kpi-grid {{ grid-template-columns: minmax(0, 1fr); gap: 8px; }}
    }}
    @media (max-width: 640px) {{
      .kb-sel-bar {{ padding: 9px 10px; }}
      .kb-sel-pair {{ width: 100%; }}
      .kb-sel-box {{ flex: 1; min-width: 0; }}
      .kb-sel-box select {{ width: 100%; font-size: 12px; }}
      .kb-rank-tbl {{ font-size: 11px; }}
      .kb-rank-tbl th, .kb-rank-tbl td {{ padding: 6px 5px; }}
      .kb-hide-mob {{ display: none; }}
    }}
    /* ===== 미국 10대 핵심 거시지표 (예상 vs 실제 · 1년/3년/10년/최대) ===== */
    .um-grid {{
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 9px;
      margin-bottom: 12px;
    }}
    .um-card {{
      background: #fff;
      border: 1.5px solid #cbd5e1;
      border-radius: 11px;
      padding: 10px 11px;
      cursor: pointer;
      transition: all 0.14s ease;
      display: flex;
      flex-direction: column;
      gap: 4px;
      box-shadow: 0 1px 4px rgba(15,23,42,0.04);
    }}
    .um-card:hover {{
      border-color: #64748b;
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(15,23,42,0.08);
    }}
    .um-card.active {{
      border-color: #2563eb;
      background: linear-gradient(180deg, #eff6ff 0%, #ffffff 100%);
      box-shadow: 0 0 0 3px rgba(37,99,235,0.14);
    }}
    .um-card-top {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 4px;
      font-size: 11.5px;
      font-weight: 800;
      color: #1e293b;
    }}
    .um-cat-pill {{
      font-size: 9.5px;
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 999px;
      background: #f1f5f9;
      color: #475569;
      white-space: nowrap;
    }}
    .um-cat-pill.물가 {{ background: #fee2e2; color: #b91c1c; }}
    .um-cat-pill.고용 {{ background: #dbeafe; color: #1d4ed8; }}
    .um-cat-pill.경기 {{ background: #dcfce7; color: #15803d; }}
    .um-cat-pill.금리 {{ background: #e2e8f0; color: #0f172a; }}
    .um-val-row {{
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 6px;
      margin-top: 2px;
    }}
    .um-val {{
      font-size: 20px;
      font-weight: 900;
      color: #0f172a;
      font-variant-numeric: tabular-nums;
      letter-spacing: -0.02em;
    }}
    .um-surp {{
      display: inline-flex;
      align-items: center;
      padding: 1px 6px;
      border-radius: 5px;
      font-size: 10px;
      font-weight: 800;
      white-space: nowrap;
    }}
    .um-surp.HOT, .um-surp.MISS {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .um-surp.COOL, .um-surp.BEAT {{ background: #dcfce7; color: #15803d; border: 1px solid #86efac; }}
    .um-surp.INLINE, .um-surp.UP, .um-surp.DN, .um-surp.NONE {{ background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }}
    .um-sub {{
      font-size: 11px;
      color: #64748b;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
    }}
    .um-foot {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 4px;
      font-size: 10.2px;
      color: #64748b;
      border-top: 1px dashed #e2e8f0;
      padding-top: 4px;
      margin-top: 2px;
    }}
    .um-dday {{
      color: #1d4ed8;
      font-weight: 800;
      background: #dbeafe;
      padding: 0 5px;
      border-radius: 4px;
      white-space: nowrap;
    }}
    .um-bottom-split {{
      display: grid;
      grid-template-columns: minmax(0, 1.15fr) minmax(0, 1fr);
      gap: 12px;
      align-items: start;
    }}
    .um-rel-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      font-variant-numeric: tabular-nums;
    }}
    .um-rel-tbl th {{
      background: #f8fafc;
      color: #475569;
      font-weight: 800;
      font-size: 11px;
      padding: 7px 8px;
      border-bottom: 1px solid #cbd5e1;
      text-align: right;
      white-space: nowrap;
    }}
    .um-rel-tbl th.left, .um-rel-tbl td.left {{ text-align: left; }}
    .um-rel-tbl td {{
      padding: 7px 8px;
      border-bottom: 1px solid #f1f5f9;
      text-align: right;
      color: #0f172a;
      white-space: nowrap;
    }}
    .um-rel-tbl tr:hover td {{ background: #f8fafc; }}
    .um-feed-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 7px 9px;
      border-bottom: 1px solid #f1f5f9;
      cursor: pointer;
      transition: background 0.1s;
      font-size: 12px;
    }}
    .um-feed-row:last-child {{ border-bottom: none; }}
    .um-feed-row:hover {{ background: #f8fafc; }}
    @media (max-width: 1200px) {{
      .um-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
    }}
    @media (max-width: 920px) {{
      .um-bottom-split {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 640px) {{
      .um-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 7px; }}
      .um-card {{ padding: 8px 9px; }}
      .um-val {{ font-size: 17px; }}
      .um-rel-tbl {{ font-size: 11px; }}
      .um-rel-tbl th, .um-rel-tbl td {{ padding: 6px 5px; }}
    }}
    /* ===== 미국 기준금리 · 한국 부동산 장기 비교 ===== */
    .re-kpi-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 12px;
    }}
    .re-kpi-card {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      padding: 12px 14px;
      display: flex;
      flex-direction: column;
      gap: 4px;
      box-shadow: 0 1px 4px rgba(15,23,42,0.04);
    }}
    .re-kpi-lbl {{
      font-size: 11.5px;
      font-weight: 800;
      color: #475569;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }}
    .re-kpi-dt {{
      font-size: 10px;
      font-weight: 700;
      color: #64748b;
      background: #f1f5f9;
      padding: 1px 6px;
      border-radius: 999px;
    }}
    .re-kpi-val {{
      font-size: 22px;
      font-weight: 900;
      color: #0f172a;
      font-variant-numeric: tabular-nums;
      letter-spacing: -0.02em;
    }}
    .re-kpi-sub {{
      font-size: 11.5px;
      font-weight: 700;
      color: #64748b;
    }}
    .re-ctrl-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 10px;
    }}
    .re-ctrl-grp {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .re-legend {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 12px;
      font-size: 11.5px;
      font-weight: 700;
      color: #334155;
      margin-bottom: 6px;
    }}
    .re-leg-item {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
    }}
    .re-leg-dot {{
      width: 11px;
      height: 3.5px;
      border-radius: 2px;
      display: inline-block;
    }}
    .re-regime-wrap {{
      width: 100%;
      overflow-x: hidden;
    }}
    .re-regime-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      table-layout: auto;
    }}
    .re-regime-tbl th {{
      background: #f8fafc;
      color: #475569;
      font-weight: 800;
      font-size: 11.5px;
      padding: 8px 9px;
      border-bottom: 1px solid #cbd5e1;
      text-align: left;
      white-space: nowrap;
    }}
    .re-regime-tbl td {{
      padding: 9px 9px;
      border-bottom: 1px solid #f1f5f9;
      color: #1e293b;
      vertical-align: top;
      line-height: 1.52;
      font-variant-numeric: tabular-nums;
      white-space: normal !important;
      word-break: keep-all;
      overflow-wrap: break-word;
    }}
    .re-regime-tbl td.re-nowrap {{
      white-space: nowrap !important;
    }}
    .re-regime-tbl tr:hover td {{ background: #f8fafc; }}
    .re-note-list {{
      display: flex;
      flex-direction: column;
      gap: 5px;
      white-space: normal !important;
    }}
    .re-note-line {{
      font-size: 11.8px;
      line-height: 1.56;
      color: #334155;
      white-space: normal !important;
      word-break: keep-all;
      overflow-wrap: break-word;
    }}
    .re-mob-regimes {{ display: none; flex-direction: column; gap: 8px; }}
    .re-mob-reg-card {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 10px 11px;
      background: #fff;
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}
    @media (max-width: 820px) {{
      .re-regime-wrap {{ display: none; }}
      .re-mob-regimes {{ display: flex; }}
    }}
    .re-note-line b {{ color: #0f172a; font-weight: 800; }}
    .re-takeaway-box {{
      margin-top: 12px;
      background: linear-gradient(135deg, #f8fafc 0%, #eff6ff 100%);
      border: 1px solid #bfdbfe;
      border-left: 4px solid #2563eb;
      border-radius: 10px;
      padding: 12px 14px;
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}
    .re-takeaway-title {{
      font-size: 13px;
      font-weight: 900;
      color: #1e3a8a;
    }}
    .re-takeaway-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
      margin-top: 2px;
    }}
    .re-takeaway-card {{
      background: #fff;
      border: 1px solid #dbeafe;
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 11.5px;
      line-height: 1.5;
      color: #334155;
      word-break: keep-all;
    }}
    @media (max-width: 900px) {{
      .re-takeaway-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 900px) {{
      .re-kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }}
    }}
    @media (max-width: 640px) {{
      .re-kpi-card {{ padding: 10px 10px; }}
      .re-kpi-val {{ font-size: 18px; }}
      .re-regime-tbl {{ font-size: 11.5px; }}
      .re-regime-tbl th, .re-regime-tbl td {{ padding: 6px 7px; }}
    }}
    /* ===== 미국·일본 신고가 (한 화면 · 섹터별 그룹 심플 뷰) ===== */
    .nh-topbar {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      padding: 9px 12px;
      margin-bottom: 10px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }}
    .nh-topbar-left, .nh-topbar-right {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .nh-toggle-pill {{
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #475569;
      border-radius: 999px;
      padding: 5px 10px;
      font-size: 11.5px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.14s;
      white-space: nowrap;
    }}
    .nh-toggle-pill:hover {{ background: #e2e8f0; }}
    .nh-toggle-pill.active {{
      background: #0f172a;
      color: #fff;
      border-color: #0f172a;
    }}
    .nh-dual-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
      align-items: start;
    }}
    .nh-mkt-panel {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      overflow: hidden;
      box-shadow: 0 1px 6px rgba(15,23,42,0.04);
    }}
    .nh-mkt-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      padding: 10px 13px;
      background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
      color: #fff;
    }}
    .nh-mkt-head.jp {{
      background: linear-gradient(135deg, #1e293b 0%, #334155 100%);
    }}
    .nh-mkt-title {{
      display: flex;
      align-items: center;
      gap: 6px;
      font-size: 14px;
      font-weight: 900;
    }}
    .nh-mkt-dt {{
      font-size: 11px;
      font-weight: 700;
      color: #cbd5e1;
      background: rgba(255,255,255,0.12);
      padding: 2px 7px;
      border-radius: 999px;
    }}
    .nh-mkt-dt.live {{
      background: rgba(34,197,94,0.28);
      color: #bbf7d0;
    }}
    .nh-mkt-stats {{
      display: flex;
      align-items: center;
      gap: 5px;
      font-size: 11.5px;
      font-weight: 800;
    }}
    .nh-stat-chip {{
      padding: 2px 8px;
      border-radius: 999px;
      background: rgba(255,255,255,0.14);
      color: #f8fafc;
      white-space: nowrap;
    }}
    .nh-stat-chip.ath {{
      background: rgba(251,191,36,0.25);
      color: #fde68a;
      border: 1px solid rgba(251,191,36,0.45);
    }}
    .nh-sec-list {{
      padding: 9px 10px;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }}
    .nh-sec-group {{
      border: 1px solid #e2e8f0;
      border-radius: 9px;
      overflow: hidden;
      background: #fff;
    }}
    .nh-sec-hd {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      padding: 6px 10px;
      background: #f8fafc;
      border-bottom: 1px solid #e2e8f0;
      border-left: 3px solid #2563eb;
      font-size: 12px;
      font-weight: 800;
      color: #0f172a;
    }}
    .nh-sec-hd.has-ath {{
      border-left-color: #d97706;
    }}
    .nh-sec-cnt {{
      font-size: 11px;
      font-weight: 700;
      color: #64748b;
      display: flex;
      align-items: center;
      gap: 5px;
    }}
    .nh-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 6px 10px;
      border-bottom: 1px solid #f1f5f9;
      font-size: 12.5px;
      font-variant-numeric: tabular-nums;
      transition: background 0.1s;
    }}
    .nh-row:last-child {{ border-bottom: none; }}
    .nh-row:hover {{ background: #f8fafc; }}
    .nh-row.is-ath {{ background: #fffdf5; }}
    .nh-row.is-ath:hover {{ background: #fef9e7; }}
    .nh-row-left {{
      display: flex;
      align-items: center;
      gap: 6px;
      min-width: 0;
      flex: 1;
    }}
    .nh-sym-link {{
      color: #0f172a;
      font-weight: 900;
      font-size: 12.5px;
      text-decoration: none;
      flex-shrink: 0;
      min-width: 44px;
    }}
    .nh-sym-link:hover {{ color: #2563eb; text-decoration: underline; }}
    .nh-name {{
      color: #334155;
      font-weight: 600;
      font-size: 12px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      min-width: 0;
    }}
    .nh-row-right {{
      display: flex;
      align-items: center;
      gap: 8px;
      flex-shrink: 0;
    }}
    .nh-col-guide {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 4px 19px 0;
      font-size: 10.5px;
      font-weight: 700;
      color: #94a3b8;
    }}
    .nh-mcap {{
      font-weight: 700;
      color: #334155;
      font-size: 11.5px;
      text-align: right;
      min-width: 58px;
    }}
    .nh-chg {{
      font-weight: 900;
      font-size: 12px;
      text-align: right;
      min-width: 52px;
    }}
    .nh-val {{
      font-weight: 600;
      font-size: 11px;
      color: #64748b;
      text-align: right;
      min-width: 52px;
    }}
    .nh-badge {{
      display: inline-flex;
      align-items: center;
      padding: 1px 5px;
      border-radius: 4px;
      font-size: 10px;
      font-weight: 800;
      white-space: nowrap;
      flex-shrink: 0;
    }}
    .nh-badge.ath {{ background: #fef3c7; color: #b45309; border: 1px solid #fcd34d; }}
    .nh-badge.w52 {{ background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }}
    .nh-badge.streak {{ background: #ede9fe; color: #6d28d9; }}
    .nh-mob-jump {{ display: none; gap: 6px; margin-bottom: 8px; }}
    .nh-mob-jump button {{
      flex: 1;
      border: 1px solid #cbd5e1;
      background: #fff;
      color: #0f172a;
      border-radius: 8px;
      padding: 6px 8px;
      font-size: 12px;
      font-weight: 800;
      cursor: pointer;
    }}
    .nh-hover-card {{
      position: fixed;
      z-index: 9999;
      pointer-events: none;
      width: 345px;
      max-width: calc(100vw - 24px);
      background: #ffffff;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      box-shadow: 0 14px 34px rgba(15,23,42,0.18), 0 2px 8px rgba(15,23,42,0.08);
      padding: 12px 14px;
      display: none;
      color: #0f172a;
      font-size: 12px;
      line-height: 1.45;
    }}
    .nh-hover-card.show {{ display: block; }}
    .nh-hv-head {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 6px;
    }}
    .nh-hv-sym {{
      font-size: 14px;
      font-weight: 900;
      color: #0f172a;
    }}
    .nh-hv-sub {{
      font-size: 11px;
      color: #64748b;
      font-weight: 600;
      margin-top: 1px;
    }}
    .nh-hv-desc {{
      background: #f8fafc;
      border-left: 3px solid #2563eb;
      border-radius: 6px;
      padding: 7px 9px;
      font-size: 11.8px;
      line-height: 1.52;
      color: #1e293b;
      margin: 7px 0 9px;
      word-break: keep-all;
    }}
    .nh-hv-desc.ath {{
      border-left-color: #d97706;
      background: #fffdf5;
    }}
    .nh-hv-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 6px;
      border-top: 1px solid #e2e8f0;
      padding-top: 8px;
      font-variant-numeric: tabular-nums;
    }}
    .nh-hv-cell-lbl {{
      font-size: 10px;
      font-weight: 700;
      color: #64748b;
    }}
    .nh-hv-cell-val {{
      font-size: 11.8px;
      font-weight: 800;
      color: #0f172a;
      margin-top: 1px;
    }}
    @media (hover: none) {{
      .nh-hover-card {{ display: none !important; }}
    }}
    @media (max-width: 980px) {{
      .nh-dual-grid {{ grid-template-columns: minmax(0, 1fr); }}
      .nh-mob-jump {{ display: flex; }}
    }}
    /* ===== 미국 모닝 브리핑 (모바일 + PC 최적화) ===== */
    .usm-hero {{
      background: #fff;
      border: 1px solid #cbd5e1;
      border-radius: 14px;
      overflow: hidden;
      box-shadow: 0 2px 10px rgba(15,23,42,0.05);
    }}
    .usm-hero-head {{
      background: linear-gradient(135deg, #0f172a 0%, #1e293b 55%, #1e3a8a 100%);
      color: #fff;
      padding: 14px 18px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
    }}
    .usm-hero-title {{
      font-size: 16px;
      font-weight: 900;
      letter-spacing: -0.02em;
      display: flex;
      align-items: center;
      gap: 8px;
    }}
    .usm-hero-pills {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      align-items: center;
    }}
    .usm-pill {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 4px 10px;
      border-radius: 999px;
      font-size: 11.5px;
      font-weight: 800;
      white-space: nowrap;
    }}
    .usm-pill.bull {{ background: rgba(239,68,68,0.22); color: #fecaca; border: 1px solid rgba(248,113,113,0.45); }}
    .usm-pill.bear {{ background: rgba(59,130,246,0.24); color: #bfdbfe; border: 1px solid rgba(96,165,250,0.45); }}
    .usm-pill.neu {{ background: rgba(148,163,184,0.22); color: #e2e8f0; border: 1px solid rgba(203,213,225,0.35); }}
    .usm-pill.kr-pos {{ background: rgba(16,185,129,0.22); color: #a7f3d0; border: 1px solid rgba(52,211,153,0.45); }}
    .usm-pill.kr-neg {{ background: rgba(245,158,11,0.24); color: #fde68a; border: 1px solid rgba(251,191,36,0.45); }}
    .usm-bullets {{
      padding: 13px 18px;
      display: flex;
      flex-direction: column;
      gap: 9px;
      background: #fff;
    }}
    .usm-bullet {{
      display: flex;
      align-items: flex-start;
      gap: 10px;
      font-size: 13.5px;
      line-height: 1.58;
      color: #1e293b;
      font-weight: 500;
    }}
    .usm-btag {{
      flex-shrink: 0;
      min-width: 72px;
      text-align: center;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 11px;
      font-weight: 800;
      background: #eff6ff;
      color: #1d4ed8;
      border: 1px solid #bfdbfe;
      margin-top: 2px;
    }}
    .usm-btag.kr {{ background: #ecfdf5; color: #047857; border-color: #a7f3d0; }}
    .usm-btag.mac {{ background: #fef3c7; color: #b45309; border-color: #fde68a; }}
    .usm-btag.sec {{ background: #f3e8ff; color: #7e22ce; border-color: #d8b4fe; }}
    .usm-sec-title {{
      font-size: 14px;
      font-weight: 900;
      color: #0f172a;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 10px;
    }}
    .usm-idx-grid {{
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 10px;
    }}
    .usm-idx-card {{
      background: #fff;
      border: 1px solid #e2e8f0;
      border-top: 3px solid #94a3b8;
      border-radius: 12px;
      padding: 12px 13px;
      text-decoration: none;
      color: inherit;
      display: flex;
      flex-direction: column;
      gap: 4px;
      transition: transform 0.12s, box-shadow 0.12s;
      box-shadow: 0 1px 3px rgba(15,23,42,0.03);
    }}
    .usm-idx-card:hover {{ transform: translateY(-2px); box-shadow: 0 6px 16px rgba(15,23,42,0.08); }}
    .usm-idx-card.up {{ border-top-color: #dc2626; background: linear-gradient(180deg, #fffafa 0%, #ffffff 42%); }}
    .usm-idx-card.dn {{ border-top-color: #2563eb; background: linear-gradient(180deg, #f8fbff 0%, #ffffff 42%); }}
    .usm-idx-name {{ font-size: 12.5px; font-weight: 900; color: #0f172a; display: flex; justify-content: space-between; align-items: center; gap: 4px; }}
    .usm-idx-val {{ font-size: 19px; font-weight: 900; color: #0f172a; letter-spacing: -0.02em; font-variant-numeric: tabular-nums; }}
    .usm-idx-chg {{ font-size: 13.5px; font-weight: 900; display: flex; align-items: baseline; gap: 6px; font-variant-numeric: tabular-nums; }}
    .usm-idx-meta {{ font-size: 11px; color: #64748b; font-weight: 700; display: flex; gap: 8px; flex-wrap: wrap; margin-top: 2px; }}
    .usm-split {{
      display: grid;
      grid-template-columns: 1.7fr 1fr;
      gap: 12px;
      align-items: stretch;
    }}
    .usm-card {{
      background: #fff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 14px 16px;
      box-shadow: 0 1px 3px rgba(15,23,42,0.03);
      min-width: 0;
      max-width: 100%;
    }}
    .usm-macro-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 8px;
    }}
    .usm-macro-tile {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 9px 10px;
      background: #f8fafc;
      text-decoration: none;
      color: inherit;
      display: flex;
      flex-direction: column;
      gap: 3px;
      transition: background 0.12s, border-color 0.12s;
    }}
    .usm-macro-tile:hover {{ background: #eff6ff; border-color: #93c5fd; }}
    .usm-macro-cat {{ font-size: 10px; font-weight: 800; color: #64748b; display: flex; justify-content: space-between; }}
    .usm-macro-lbl {{ font-size: 11.5px; font-weight: 800; color: #1e293b; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
    .usm-macro-val {{ font-size: 15.5px; font-weight: 900; color: #0f172a; font-variant-numeric: tabular-nums; }}
    .usm-macro-chg {{ font-size: 11.5px; font-weight: 800; font-variant-numeric: tabular-nums; }}
    .usm-fg-wrap {{
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      height: 100%;
      gap: 12px;
    }}
    .usm-fg-score-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
    }}
    .usm-fg-num {{ font-size: 38px; font-weight: 900; line-height: 1; letter-spacing: -0.03em; font-variant-numeric: tabular-nums; }}
    .usm-fg-badge {{
      padding: 5px 12px;
      border-radius: 999px;
      font-size: 12.5px;
      font-weight: 900;
    }}
    .usm-fg-bar-wrap {{ position: relative; padding-top: 14px; padding-bottom: 4px; }}
    .usm-fg-bar {{
      height: 14px;
      border-radius: 999px;
      background: linear-gradient(90deg, #dc2626 0%, #f97316 25%, #94a3b8 50%, #22c55e 75%, #15803d 100%);
      box-shadow: inset 0 1px 2px rgba(0,0,0,0.15);
    }}
    .usm-fg-pin {{
      position: absolute;
      top: 0;
      transform: translateX(-50%);
      width: 0;
      height: 0;
      border-left: 7px solid transparent;
      border-right: 7px solid transparent;
      border-top: 11px solid #0f172a;
    }}
    .usm-fg-ticks {{
      display: flex;
      justify-content: space-between;
      font-size: 10px;
      font-weight: 700;
      color: #64748b;
      margin-top: 5px;
    }}
    .usm-fg-hist {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 7px;
    }}
    .usm-fg-hbox {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 7px 6px;
      text-align: center;
    }}
    .usm-fg-hlbl {{ font-size: 10.5px; color: #64748b; font-weight: 700; }}
    .usm-fg-hval {{ font-size: 14px; color: #0f172a; font-weight: 900; margin-top: 2px; font-variant-numeric: tabular-nums; }}
    .usm-bt-grid {{
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 8px;
    }}
    .usm-bt-tile {{
      border-radius: 10px;
      padding: 9px 10px;
      border: 1px solid #e2e8f0;
      text-decoration: none;
      display: flex;
      flex-direction: column;
      gap: 2px;
      transition: transform 0.12s, box-shadow 0.12s;
    }}
    .usm-bt-tile:hover {{ transform: translateY(-1px); box-shadow: 0 4px 10px rgba(15,23,42,0.08); }}
    .usm-bt-tile.up2 {{ background: #fee2e2; border-color: #fca5a5; color: #991b1b; }}
    .usm-bt-tile.up1 {{ background: #fef2f2; border-color: #fecaca; color: #b91c1c; }}
    .usm-bt-tile.flat {{ background: #f8fafc; border-color: #e2e8f0; color: #334155; }}
    .usm-bt-tile.dn1 {{ background: #eff6ff; border-color: #bfdbfe; color: #1d4ed8; }}
    .usm-bt-tile.dn2 {{ background: #dbeafe; border-color: #93c5fd; color: #1e3a8a; }}
    .usm-two-col {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
    }}
    .usm-mini-list {{
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}
    .usm-mini-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 7px 9px;
      border-radius: 8px;
      background: #f8fafc;
      border: 1px solid #f1f5f9;
      font-size: 12.5px;
      text-decoration: none;
      color: inherit;
    }}
    .usm-mini-row:hover {{ background: #eff6ff; border-color: #bfdbfe; }}
    .usm-news-list {{
      display: flex;
      flex-direction: column;
      gap: 7px;
    }}
    .usm-news-item {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 10px;
      padding: 10px 12px;
      border-radius: 10px;
      border: 1px solid #e2e8f0;
      background: #fff;
      text-decoration: none;
      color: #0f172a;
      transition: background 0.12s, border-color 0.12s;
    }}
    .usm-news-item:hover {{ background: #f8fafc; border-color: #93c5fd; }}
    .usm-news-title {{
      font-size: 13.5px;
      font-weight: 700;
      line-height: 1.48;
      color: #0f172a;
      word-break: keep-all;
    }}
    .usm-news-meta {{
      display: flex;
      align-items: center;
      gap: 6px;
      margin-top: 4px;
      font-size: 11px;
      color: #64748b;
      font-weight: 700;
    }}
    .usm-press-badge {{
      padding: 1px 7px;
      border-radius: 5px;
      background: #f1f5f9;
      color: #334155;
      font-weight: 800;
    }}
    .usm-link-btn {{
      border: 1px solid #cbd5e1;
      background: #fff;
      color: #1d4ed8;
      border-radius: 7px;
      padding: 3px 9px;
      font-size: 11.5px;
      font-weight: 800;
      cursor: pointer;
    }}
    .usm-link-btn:hover {{ background: #eff6ff; border-color: #93c5fd; }}
    /* ===== 섹터 강도 보드 (SECTOR STRENGTH) ===== */
    .usm-ss-badge {{
      display: inline-block;
      background: #fef3c7;
      color: #b45309;
      font-size: 10px;
      font-weight: 900;
      letter-spacing: 0.06em;
      padding: 2px 7px;
      border-radius: 5px;
      margin-right: 6px;
      vertical-align: middle;
    }}
    .usm-ss-toolbar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 11px;
    }}
    .usm-ss-filters {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .usm-ss-pill {{
      border: 1px solid #e2e8f0;
      background: #f8fafc;
      color: #334155;
      border-radius: 999px;
      padding: 4px 11px;
      font-size: 12px;
      font-weight: 800;
      cursor: pointer;
      transition: all 0.12s;
    }}
    .usm-ss-pill:hover {{ border-color: #94a3b8; }}
    .usm-ss-pill.active-all {{ background: #0f172a; color: #fff; border-color: #0f172a; }}
    .usm-ss-pill.up {{ background: #fef2f2; color: #dc2626; border-color: #fecaca; }}
    .usm-ss-pill.active-up {{ background: #dc2626; color: #fff; border-color: #dc2626; }}
    .usm-ss-pill.dn {{ background: #eff6ff; color: #2563eb; border-color: #bfdbfe; }}
    .usm-ss-pill.active-dn {{ background: #2563eb; color: #fff; border-color: #2563eb; }}
    .usm-ss-grid {{
      display: grid;
      grid-template-columns: repeat(7, minmax(0, 1fr));
      gap: 7px;
    }}
    .usm-ss-tile {{
      border-radius: 10px;
      padding: 10px 10px 8px;
      cursor: pointer;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      min-height: 82px;
      border: 1px solid transparent;
      transition: transform 0.12s, box-shadow 0.12s, filter 0.12s;
      user-select: none;
    }}
    .usm-ss-tile:hover {{ transform: translateY(-2px); box-shadow: 0 5px 14px rgba(15,23,42,0.12); filter: brightness(0.98); }}
    .usm-ss-tname {{
      font-size: 11.5px;
      font-weight: 900;
      line-height: 1.25;
      display: flex;
      align-items: flex-start;
      gap: 4px;
      word-break: keep-all;
    }}
    .usm-ss-tpct {{
      font-size: 15.5px;
      font-weight: 900;
      margin: 4px 0 2px;
      letter-spacing: -0.02em;
      font-variant-numeric: tabular-nums;
    }}
    .usm-ss-tcnt {{
      font-size: 10px;
      font-weight: 700;
      opacity: 0.82;
    }}
    .usm-ss-tile.lvl-u4 {{ background: #ef4444; color: #fff; border-color: #dc2626; }}
    .usm-ss-tile.lvl-u3 {{ background: #f87171; color: #fff; border-color: #ef4444; }}
    .usm-ss-tile.lvl-u2 {{ background: #fca5a5; color: #7f1d1d; border-color: #f87171; }}
    .usm-ss-tile.lvl-u1 {{ background: #fecaca; color: #991b1b; border-color: #fca5a5; }}
    .usm-ss-tile.lvl-u0 {{ background: #fff1f2; color: #be123c; border-color: #fecdd3; }}
    .usm-ss-tile.lvl-flat {{ background: #f8fafc; color: #475569; border-color: #e2e8f0; }}
    .usm-ss-tile.lvl-d0 {{ background: #eff6ff; color: #1d4ed8; border-color: #dbeafe; }}
    .usm-ss-tile.lvl-d1 {{ background: #dbeafe; color: #1e40af; border-color: #bfdbfe; }}
    .usm-ss-tile.lvl-d2 {{ background: #93c5fd; color: #1e3a8a; border-color: #60a5fa; }}
    .usm-ss-tile.lvl-d3 {{ background: #3b82f6; color: #fff; border-color: #2563eb; }}
    .usm-ss-tile.lvl-d4 {{ background: #1d4ed8; color: #fff; border-color: #1e40af; }}
    .usm-kr-box {{
      background: linear-gradient(135deg, #ecfdf5 0%, #f0fdf4 100%);
      border: 1px solid #a7f3d0;
      border-radius: 10px;
      padding: 10px 12px;
      margin-bottom: 12px;
    }}
    .usm-kr-title {{ font-size: 11.5px; font-weight: 900; color: #065f46; margin-bottom: 6px; }}
    .usm-kr-chips {{ display: flex; flex-wrap: wrap; gap: 6px; }}
    .usm-kr-chip {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      padding: 4px 9px;
      border-radius: 999px;
      background: #fff;
      border: 1px solid #6ee7b7;
      color: #065f46;
      font-size: 12px;
      font-weight: 800;
      text-decoration: none;
    }}
    .usm-kr-chip:hover {{ background: #059669; color: #fff; border-color: #059669; }}
    .usm-pop-stock {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 10px 12px;
      background: #fff;
      display: flex;
      flex-direction: column;
      gap: 6px;
    }}
    .usm-pop-stock:hover {{ border-color: #93c5fd; background: #fafcff; }}
    .usm-pop-top {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }}
    .usm-pop-name-wrap {{
      display: flex;
      align-items: baseline;
      gap: 6px;
      flex-wrap: wrap;
      min-width: 0;
    }}
    .usm-pop-sym {{
      font-size: 14px;
      font-weight: 900;
      color: #1d4ed8;
      text-decoration: none;
    }}
    .usm-pop-sym:hover {{ text-decoration: underline; }}
    .usm-pop-ko {{ font-size: 13.5px; font-weight: 800; color: #0f172a; }}
    .usm-pop-eng {{ font-size: 11px; font-weight: 600; color: #64748b; }}
    .usm-pop-metrics {{
      display: flex;
      align-items: center;
      gap: 8px;
      font-variant-numeric: tabular-nums;
      flex-shrink: 0;
    }}
    .usm-pop-chg {{
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 12.5px;
      font-weight: 900;
    }}
    .usm-pop-chg.up {{ background: #fee2e2; color: #dc2626; }}
    .usm-pop-chg.dn {{ background: #dbeafe; color: #2563eb; }}
    .usm-pop-chg.flat {{ background: #f1f5f9; color: #475569; }}
    .usm-pop-desc {{
      font-size: 12.5px;
      color: #334155;
      line-height: 1.48;
      background: #f8fafc;
      border-radius: 7px;
      padding: 6px 9px;
      word-break: keep-all;
    }}
    .usm-pop-news {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 8px;
      font-size: 11.5px;
      color: #475569;
      padding-top: 2px;
    }}
    .usm-pop-news a.usm-pop-nlink {{
      color: #1e293b;
      text-decoration: none;
      font-weight: 600;
      line-height: 1.4;
      flex: 1;
      min-width: 0;
    }}
    .usm-pop-news a.usm-pop-nlink:hover {{ color: #1d4ed8; text-decoration: underline; }}
    .usm-pop-actions {{
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
      padding-top: 2px;
    }}
    .usm-pop-act {{
      display: inline-flex;
      align-items: center;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 11px;
      font-weight: 700;
      text-decoration: none;
      background: #f1f5f9;
      color: #334155;
      border: 1px solid #e2e8f0;
    }}
    .usm-pop-act:hover {{ background: #eff6ff; color: #1d4ed8; border-color: #93c5fd; }}
    /* ===== GitHub 수동 업데이트 모달 ===== */
    .gh-upd-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      height: 30px;
      padding: 0 10px;
      border-radius: 7px;
      border: 1px solid #93c5fd;
      background: linear-gradient(135deg, #eff6ff 0%, #dbeafe 100%);
      color: #1d4ed8;
      font-size: 12px;
      font-weight: 800;
      cursor: pointer;
      white-space: nowrap;
      transition: all 0.12s;
    }}
    .gh-upd-btn:hover {{ background: #1d4ed8; color: #fff; border-color: #1d4ed8; }}
    .gh-upd-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
      margin-bottom: 12px;
    }}
    .gh-run-card {{
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      padding: 11px 12px;
      background: #fff;
      cursor: pointer;
      text-align: left;
      display: flex;
      flex-direction: column;
      gap: 3px;
      transition: all 0.12s;
    }}
    .gh-run-card:hover:not(:disabled) {{ border-color: #2563eb; background: #eff6ff; transform: translateY(-1px); }}
    .gh-run-card:disabled {{ opacity: 0.55; cursor: not-allowed; }}
    .gh-run-card-title {{ font-size: 13px; font-weight: 900; color: #0f172a; }}
    .gh-run-card-sub {{ font-size: 11px; font-weight: 700; color: #64748b; }}
    .gh-status-box {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 10px 12px;
      background: #f8fafc;
      font-size: 12.5px;
      color: #1e293b;
      margin-bottom: 12px;
      line-height: 1.5;
    }}
    .gh-status-box.ok {{ background: #ecfdf5; border-color: #a7f3d0; color: #065f46; }}
    .gh-status-box.run {{ background: #eff6ff; border-color: #93c5fd; color: #1e40af; }}
    .gh-status-box.err {{ background: #fef2f2; border-color: #fca5a5; color: #991b1b; }}
    .gh-token-box {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 11px 12px;
      background: #fff;
      font-size: 12px;
      color: #334155;
    }}
    .gh-token-row {{
      display: flex;
      gap: 6px;
      margin: 7px 0;
    }}
    .gh-token-input {{
      flex: 1;
      min-width: 0;
      padding: 7px 10px;
      border: 1px solid #cbd5e1;
      border-radius: 7px;
      font-size: 12.5px;
      font-family: monospace;
    }}
    .gh-guide-ol {{
      margin: 7px 0 0;
      padding-left: 17px;
      font-size: 11.5px;
      color: #475569;
      line-height: 1.55;
    }}
    /* ===== 국내 테마맵 (좌: 버블맵 / 우: 선택 테마 일중추이·관련주) ===== */
    .krm-tm-split {{
      display: grid;
      grid-template-columns: minmax(0, 1.05fr) minmax(0, 1fr);
      gap: 12px;
      align-items: start;
    }}
    .krm-tm-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 10px;
    }}
    .krm-bubble-wrap {{
      width: 100%;
      max-width: 660px;
      margin: 0 auto;
      position: relative;
      user-select: none;
    }}
    .krm-bubble-wrap svg {{
      width: 100%;
      height: auto;
      display: block;
    }}
    .krm-bubble-g {{
      cursor: pointer;
      transition: opacity 0.14s ease;
    }}
    .krm-bubble-g:hover circle.krm-b-main {{
      filter: brightness(1.07);
    }}
    .krm-intra-grid {{
      display: flex;
      flex-direction: column;
      gap: 10px;
    }}
    .krm-intra-svg-wrap {{
      width: 100%;
      position: relative;
    }}
    .krm-intra-svg-wrap svg {{
      width: 100%;
      height: auto;
      display: block;
    }}
    .krm-leg-list {{
      display: flex;
      flex-direction: column;
      gap: 6px;
      max-height: 450px;
      overflow-y: auto;
      padding-right: 4px;
    }}
    .krm-leg-rank {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 18px;
      height: 16px;
      padding: 0 4px;
      border-radius: 4px;
      background: #e2e8f0;
      color: #475569;
      font-size: 10px;
      font-weight: 800;
      flex-shrink: 0;
    }}
    .krm-leg-item {{
      display: flex;
      flex-direction: column;
      gap: 3px;
      padding: 7px 10px;
      border-radius: 8px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      text-decoration: none;
      color: #0f172a;
      font-size: 12.5px;
      transition: background 0.12s, border-color 0.12s;
    }}
    .krm-leg-item:hover {{
      background: #eff6ff;
      border-color: #93c5fd;
    }}
    .krm-leg-top {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }}
    .krm-leg-desc {{
      font-size: 11px;
      color: #475569;
      line-height: 1.38;
      padding-left: 19px;
      word-break: keep-all;
    }}
    .krm-leg-swatch {{
      width: 12px;
      height: 3.5px;
      border-radius: 99px;
      flex-shrink: 0;
    }}
    /* ===== 산업 리포트 (한경 + 네이버 통합 · 중요도순) ===== */
    .ind-top-card {{
      background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 60%, #1d4ed8 100%);
      color: #fff;
      border-radius: 14px;
      padding: 15px 18px;
      margin-bottom: 12px;
      box-shadow: 0 4px 16px rgba(15, 23, 42, 0.14);
    }}
    .ind-top-head {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 10px;
    }}
    .ind-top-title {{
      font-size: 15.5px;
      font-weight: 900;
      display: flex;
      align-items: center;
      gap: 7px;
    }}
    .ind-focus-strip {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 10px;
    }}
    .ind-focus-chip {{
      background: rgba(255, 255, 255, 0.14);
      border: 1px solid rgba(255, 255, 255, 0.24);
      color: #f8fafc;
      font-size: 11.5px;
      font-weight: 800;
      padding: 4px 10px;
      border-radius: 999px;
      cursor: pointer;
      transition: background 0.15s;
    }}
    .ind-focus-chip:hover {{ background: rgba(255, 255, 255, 0.26); }}
    .ind-top3-list {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
    }}
    .ind-top3-item {{
      background: rgba(255, 255, 255, 0.10);
      border: 1px solid rgba(255, 255, 255, 0.18);
      border-radius: 10px;
      padding: 9px 11px;
      cursor: pointer;
      transition: background 0.15s, transform 0.12s;
      min-width: 0;
    }}
    .ind-top3-item:hover {{ background: rgba(255, 255, 255, 0.18); transform: translateY(-1px); }}
    .ind-rep-list {{
      display: flex;
      flex-direction: column;
      gap: 10px;
      padding-bottom: 16px;
    }}
    .ind-rep-card {{
      background: #fff;
      border: 1px solid #e2e8f0;
      border-left: 4px solid #cbd5e1;
      border-radius: 12px;
      padding: 13px 16px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
      min-width: 0;
      max-width: 100%;
    }}
    .ind-rep-card.grade-core {{ border-left-color: #dc2626; background: linear-gradient(180deg, #fffafa 0%, #ffffff 36%); }}
    .ind-rep-card.grade-notable {{ border-left-color: #2563eb; }}
    .ind-rep-card.grade-routine {{ opacity: 0.88; }}
    .ind-rep-meta {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 7px;
      font-size: 11.5px;
    }}
    .ind-rank-num {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 24px;
      height: 22px;
      padding: 0 6px;
      border-radius: 6px;
      background: #0f172a;
      color: #fff;
      font-weight: 900;
      font-size: 11px;
    }}
    .ind-grade-badge {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      padding: 2px 8px;
      border-radius: 999px;
      font-weight: 800;
      font-size: 11px;
    }}
    .ind-grade-badge.core {{ background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }}
    .ind-grade-badge.notable {{ background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; }}
    .ind-grade-badge.normal {{ background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }}
    /* 산업 리포트 Top Pick 국내기업 강조 박스 */
    .ind-tp-box {{
      margin: 8px 0 9px;
      padding: 9px 12px;
      border-radius: 10px;
      background: linear-gradient(135deg, #fffbeb 0%, #fef2f2 100%);
      border: 1px solid #fecaca;
    }}
    .ind-tp-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .ind-tp-label {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      font-size: 11.5px;
      font-weight: 900;
      color: #b91c1c;
      margin-right: 2px;
    }}
    .ind-tp-chip {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 3px 9px;
      border-radius: 999px;
      background: #ffffff;
      border: 1.2px solid #f87171;
      color: #991b1b;
      font-size: 11.5px;
      font-weight: 800;
      text-decoration: none;
      transition: all 0.14s ease;
    }}
    .ind-tp-chip:hover {{
      background: #dc2626;
      border-color: #dc2626;
      color: #ffffff;
    }}
    .ind-tp-chip .ind-tp-role {{
      font-size: 10px;
      font-weight: 700;
      padding: 1px 5px;
      border-radius: 4px;
      background: #fee2e2;
      color: #b91c1c;
    }}
    .ind-tp-chip:hover .ind-tp-role {{
      background: rgba(255, 255, 255, 0.22);
      color: #ffffff;
    }}
    .ind-tp-note {{
      margin-top: 6px;
      font-size: 11.8px;
      line-height: 1.45;
      color: #7f1d1d;
      font-weight: 600;
      word-break: keep-all;
    }}
    .ind-top-tp-chip {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 3px 9px;
      border-radius: 999px;
      background: rgba(254, 243, 199, 0.16);
      border: 1px solid rgba(253, 224, 71, 0.45);
      color: #fef08a;
      font-size: 11.5px;
      font-weight: 800;
      cursor: pointer;
      text-decoration: none;
      transition: background 0.14s ease;
    }}
    .ind-top-tp-chip:hover {{
      background: rgba(254, 243, 199, 0.28);
      color: #ffffff;
    }}
    .ind-sector-pill {{
      background: #eff6ff;
      color: #1e40af;
      border: 1px solid #bfdbfe;
      font-weight: 800;
      font-size: 11px;
      padding: 2px 8px;
      border-radius: 6px;
      cursor: pointer;
    }}
    .ind-src-pill {{
      font-size: 10.5px;
      font-weight: 800;
      padding: 2px 7px;
      border-radius: 6px;
    }}
    .ind-src-pill.both {{ background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }}
    .ind-src-pill.hk {{ background: #ffedd5; color: #9a3412; }}
    .ind-src-pill.nv {{ background: #dcfce7; color: #166534; }}
    .ind-reason-pill {{
      font-size: 10.5px;
      font-weight: 700;
      color: #6d28d9;
      background: #f5f3ff;
      border: 1px solid #ddd6fe;
      padding: 1px 7px;
      border-radius: 999px;
    }}
    .ind-rep-title {{
      font-size: 15px;
      font-weight: 900;
      color: #0f172a;
      line-height: 1.4;
      margin-bottom: 6px;
      word-break: keep-all;
    }}
    .ind-rep-sub {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      font-size: 12px;
      color: #475569;
      font-weight: 600;
      margin-bottom: 9px;
    }}
    .ind-rep-bullets {{
      margin: 0 0 10px 0;
      padding-left: 17px;
      display: flex;
      flex-direction: column;
      gap: 5px;
      font-size: 12.8px;
      line-height: 1.55;
      color: #1e293b;
      word-break: keep-all;
    }}
    .ind-rep-foot {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      padding-top: 8px;
      border-top: 1px dashed #e2e8f0;
    }}
    .ind-stocks-row {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 5px;
    }}
    .ind-stock-chip {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      padding: 3px 8px;
      border-radius: 999px;
      background: #f0fdf4;
      border: 1px solid #bbf7d0;
      color: #166534;
      font-size: 11.5px;
      font-weight: 800;
      text-decoration: none;
    }}
    .ind-stock-chip:hover {{ background: #dcfce7; border-color: #4ade80; }}
    .ind-actions-row {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 6px;
      margin-left: auto;
    }}
    @media (max-width: 900px) {{
      .ind-top3-list {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 1040px) {{
      .krm-tm-split {{ grid-template-columns: minmax(0, 1fr); }}
      .krm-leg-list {{ max-height: none; overflow-y: visible; padding-right: 0; }}
    }}
    @media (max-width: 640px) {{
      #krSubTabs {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); width: 100%; gap: 4px; }}
      #krSubTabs .flow-mode-btn {{ text-align: center; justify-content: center; padding: 7px 4px; font-size: 11.5px; letter-spacing: -0.02em; }}
      .krm-leg-top {{ flex-wrap: wrap; gap: 4px; }}
      .krm-leg-desc {{ padding-left: 10px; }}
      .krm-tm-head {{ gap: 6px; }}
    }}
    /* 한국 마켓맵 (코스피200 · 코스닥150 업종별 시총 트리맵) */
    .krmm-card {{
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 13px;
      padding: 8px;
      box-shadow: 0 4px 16px rgba(15, 23, 42, 0.14);
      overflow: hidden;
    }}
    .krmm-canvas {{
      position: relative;
      width: 100%;
      height: clamp(420px, calc(100vh - 275px), 610px);
      background: #1e293b;
      border-radius: 7px;
      overflow: hidden;
      user-select: none;
    }}
    .krmm-sec-box {{
      position: absolute;
      box-sizing: border-box;
      border: 1.5px solid #0f172a;
      background: #1e293b;
      overflow: hidden;
    }}
    .krmm-sec-head {{
      position: absolute;
      left: 0;
      right: 0;
      top: 0;
      height: 19px;
      line-height: 19px;
      padding: 0 5px;
      background: #1e293b;
      color: #f1f5f9;
      font-size: 11px;
      font-weight: 800;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 4px;
      white-space: nowrap;
      overflow: hidden;
      cursor: pointer;
      z-index: 2;
    }}
    .krmm-sec-head:hover {{
      background: #334155;
      color: #ffffff;
    }}
    .krmm-sec-name {{
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }}
    .krmm-tile {{
      position: absolute;
      box-sizing: border-box;
      border: 0.75px solid rgba(15, 23, 42, 0.55);
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      text-align: center;
      text-decoration: none;
      color: #ffffff;
      overflow: hidden;
      padding: 1px 2px;
      line-height: 1.15;
      transition: filter 0.1s ease, box-shadow 0.1s ease;
    }}
    .krmm-tile:hover {{
      filter: brightness(1.1);
      box-shadow: inset 0 0 0 2px #ffffff;
      z-index: 5;
    }}
    .krmm-t-name {{
      font-weight: 800;
      text-shadow: 0 1px 2px rgba(0, 0, 0, 0.35);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      max-width: 96%;
    }}
    .krmm-t-pct {{
      font-weight: 700;
      font-variant-numeric: tabular-nums;
      text-shadow: 0 1px 2px rgba(0, 0, 0, 0.32);
      white-space: nowrap;
    }}
    .krmm-t-price {{
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      opacity: 0.88;
      white-space: nowrap;
    }}
    .krmm-legend {{
      display: inline-flex;
      align-items: center;
      gap: 3px;
      font-size: 11px;
      font-weight: 700;
      color: #475569;
    }}
    .krmm-leg-sw {{
      width: 14px;
      height: 11px;
      border-radius: 2px;
      display: inline-block;
    }}
    @media (max-width: 640px) {{
      .krmm-card {{ padding: 5px; }}
      .krmm-canvas {{ height: 470px; }}
      .krmm-sec-head {{ height: 17px; line-height: 17px; font-size: 10px; }}
      #btnKrTabNqKospi {{ grid-column: 1 / -1; }}
    }}
    /* 나스닥 100 선물 vs 코스피 장중(08:00~20:00) 오버레이 */
    .krnq-kpi-grid {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 10px;
    }}
    .krnq-kpi {{
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 10px 13px;
      box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
      min-width: 0;
    }}
    .krnq-kpi-top {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      font-size: 12px;
      font-weight: 800;
      color: #475569;
      margin-bottom: 4px;
    }}
    .krnq-kpi-val {{
      display: flex;
      align-items: baseline;
      gap: 7px;
      flex-wrap: wrap;
      font-variant-numeric: tabular-nums;
    }}
    .krnq-kpi-price {{
      font-size: 18px;
      font-weight: 900;
      color: #0f172a;
    }}
    .krnq-kpi-chg {{
      font-size: 13.5px;
      font-weight: 800;
    }}
    .krnq-kpi-sub {{
      margin-top: 3px;
      font-size: 11px;
      color: #64748b;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
    }}
    @media (max-width: 960px) {{
      .krnq-kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }}
    }}
    @media (max-width: 640px) {{
      .krnq-kpi {{ padding: 8px 10px; }}
      .krnq-kpi-price {{ font-size: 15px; }}
      .krnq-kpi-chg {{ font-size: 12px; }}
    }}
    /* 당일(08:00~20:00) 투자자 매매동향 차트 & HTS 요약표 */
    .krinv-top-grid {{
      display: grid;
      grid-template-columns: minmax(0, 1.35fr) minmax(0, 1fr);
      gap: 12px;
      margin-bottom: 12px;
    }}
    .krinv-card {{
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 14px;
      padding: 11px 14px;
      box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
      min-width: 0;
    }}
    .krinv-card-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      margin-bottom: 7px;
    }}
    .krinv-card-title {{
      font-size: 14px;
      font-weight: 800;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .krinv-sub-note {{
      font-size: 11.5px;
      color: #64748b;
      font-weight: 600;
    }}
    .krinv-toolbar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      margin-bottom: 8px;
      padding: 7px 10px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 11px;
    }}
    .krinv-btn-group {{
      display: inline-flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 4px;
      background: #e2e8f0;
      padding: 3px;
      border-radius: 9px;
    }}
    .krinv-btn {{
      border: none;
      background: transparent;
      color: #475569;
      font-size: 12px;
      font-weight: 700;
      padding: 5px 10px;
      border-radius: 7px;
      cursor: pointer;
      transition: all 0.14s ease;
      white-space: nowrap;
    }}
    .krinv-btn.active {{
      background: #ffffff;
      color: #0f172a;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.12);
    }}
    .krinv-hts-tbl {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12.5px;
      font-variant-numeric: tabular-nums;
    }}
    .krinv-hts-tbl th {{
      background: #f1f5f9;
      color: #334155;
      font-weight: 800;
      padding: 7px 8px;
      border: 1px solid #cbd5e1;
      text-align: center;
      white-space: nowrap;
    }}
    .krinv-hts-tbl td {{
      padding: 6px 9px;
      border: 1px solid #e2e8f0;
      text-align: right;
      font-weight: 700;
      white-space: nowrap;
    }}
    .krinv-hts-tbl td.lbl {{
      text-align: left;
      font-weight: 800;
      color: #1e293b;
      padding-left: 10px;
    }}
    .krinv-hts-tbl tr.row-ind td.lbl {{ background: #fef2f2; }}
    .krinv-hts-tbl tr.row-frg td.lbl {{ background: #fefce8; }}
    .krinv-hts-tbl tr.row-inst td.lbl {{ background: #f0fdf4; }}
    .krinv-hts-tbl tr.row-inst td {{ background: #f8fafc; font-weight: 800; }}
    .krinv-hts-tbl tr.row-sub td.lbl {{ background: #f8fafc; color: #475569; font-weight: 700; padding-left: 16px; }}
    .pct-up {{ color: #dc2626 !important; }}
    .pct-down {{ color: #2563eb !important; }}
    .krinv-pos {{ color: #dc2626; }}
    .krinv-neg {{ color: #2563eb; }}
    .krinv-zer {{ color: #64748b; }}
    .krinv-leg-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 5px;
      margin-bottom: 7px;
    }}
    .krinv-chip {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 3px 9px;
      border-radius: 999px;
      border: 1px solid #cbd5e1;
      background: #ffffff;
      font-size: 11.5px;
      font-weight: 700;
      color: #334155;
      cursor: pointer;
      user-select: none;
      transition: all 0.14s ease;
    }}
    .krinv-chip.off {{
      opacity: 0.42;
      background: #f8fafc;
      text-decoration: line-through;
    }}
    .krinv-dot {{
      width: 8px;
      height: 8px;
      border-radius: 50%;
      flex-shrink: 0;
    }}
    .krinv-chart-wrap {{
      position: relative;
      width: 100%;
      overflow: hidden;
    }}
    .krinv-chart-wrap svg {{
      max-height: 410px;
      margin: 0 auto;
    }}
    .krinv-hover-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px 11px;
      padding: 5px 10px;
      margin-bottom: 6px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      font-size: 11.5px;
      font-variant-numeric: tabular-nums;
      min-height: 30px;
    }}
    .krinv-bar-list {{
      display: flex;
      flex-direction: column;
      gap: 7px;
      margin-top: 6px;
    }}
    .krinv-bar-row {{
      display: grid;
      grid-template-columns: 74px minmax(0, 1fr) 74px;
      align-items: center;
      gap: 8px;
      font-size: 12px;
      font-variant-numeric: tabular-nums;
    }}
    .krinv-bar-track {{
      position: relative;
      height: 16px;
      background: #f1f5f9;
      border-radius: 4px;
      overflow: hidden;
    }}
    .krinv-bar-zero {{
      position: absolute;
      left: 50%;
      top: 0;
      bottom: 0;
      width: 1px;
      background: #94a3b8;
    }}
    .krinv-bar-fill {{
      position: absolute;
      top: 2px;
      bottom: 2px;
      border-radius: 3px;
    }}
    .krinv-multi-grid {{
      display: grid;
      grid-template-columns: minmax(0, 1fr);
      gap: 12px;
    }}
    @media (max-width: 1040px) {{
      .krinv-top-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 640px) {{
      .krinv-card {{ padding: 11px 10px; }}
      .krinv-toolbar {{ padding: 8px; gap: 6px; }}
      .krinv-btn {{ font-size: 11px; padding: 5px 7px; }}
      .krinv-chip {{ font-size: 11px; padding: 3px 8px; }}
      .krinv-hts-tbl {{ font-size: 11.5px; }}
      .krinv-hts-tbl th, .krinv-hts-tbl td {{ padding: 5px 6px; }}
    }}
    @media (max-width: 1280px) {{
      .usm-ss-grid {{ grid-template-columns: repeat(5, minmax(0, 1fr)); }}
    }}
    @media (max-width: 1150px) {{
      .us-etf-grid {{ grid-template-columns: repeat(4, minmax(0, 1fr)); }}
      .usm-idx-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
      .usm-split {{ grid-template-columns: minmax(0, 1fr); }}
      .usm-bt-grid {{ grid-template-columns: repeat(4, minmax(0, 1fr)); }}
    }}
    @media (max-width: 900px) {{
      .us-idx-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
      .us-etf-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
      .usm-two-col {{ grid-template-columns: minmax(0, 1fr); }}
      .usm-ss-grid {{ grid-template-columns: repeat(4, minmax(0, 1fr)); }}
    }}
    @media (max-width: 640px) {{
      .us-idx-grid {{ grid-template-columns: minmax(0, 1fr); }}
      .us-etf-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
      .us-flow-row {{ grid-template-columns: minmax(0, 1fr); gap: 3px; }}
      #usMarketView .controls-panel, #krMarketView .controls-panel,
      #homeView .controls-panel, #flowView .controls-panel, #reportsView .controls-panel, #industryReportsView .controls-panel {{ padding: 8px 10px; }}
      #usMarketView .filter-left, #krMarketView .filter-left,
      #homeView .filter-left, #flowView .filter-left, #reportsView .filter-left, #industryReportsView .filter-left,
      #homeView .group-right, #flowView .group-right, #reportsView .group-right, #industryReportsView .group-right {{ width: 100%; min-width: 0; }}
      #usSubTabs {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); width: 100%; gap: 4px; }}
      #usSubTabs .flow-mode-btn {{ text-align: center; justify-content: center; padding: 7px 6px; font-size: 12px; }}
      .nh-topbar {{ padding: 8px 10px; }}
      .nh-topbar-left, .nh-topbar-right {{ width: 100%; }}
      #nhSearchInput {{ width: 100% !important; min-width: 0; }}
      .nh-row {{ padding: 6px 8px; gap: 5px; }}
      .nh-row-right {{ gap: 6px; }}
      .nh-val {{ display: none; }}
      .nh-mcap {{ min-width: 52px; font-size: 11px; }}
      .nh-chg {{ min-width: 46px; font-size: 11.5px; }}
      .date-nav-pill {{ display: flex !important; width: 100%; max-width: 100%; box-sizing: border-box; }}
      .date-nav-pill select {{ flex: 1; min-width: 0; width: 100%; max-width: 100%; font-size: 12px; }}
      .date-nav-pill .pg-btn {{ flex-shrink: 0; padding: 4px 8px; }}
      #flowView .flow-mode-group, #homeView .flow-mode-group {{
        display: flex;
        flex-wrap: wrap;
        width: 100%;
        max-width: 100%;
        box-sizing: border-box;
      }}
      #flowView .flow-mode-group .flow-mode-btn, #homeView .flow-mode-group .flow-mode-btn {{
        flex: 1 1 auto;
        justify-content: center;
        text-align: center;
        font-size: 11.5px;
        padding: 6px 5px;
        white-space: normal;
        line-height: 1.25;
      }}
      #flowSearchInput, #repSearchInput, #usSearchInput, #indSearchInput,
      #flowSideSelect, #flowSortSelect, #repSortSelect, #usSectorSelect, #usSortSelect, #indSortSelect {{
        width: 100% !important;
        max-width: 100%;
        min-width: 0;
        box-sizing: border-box;
      }}
      #repBrokerSelect, #repChangeSelect, #indSectorSelect, #indSourceSelect {{
        flex: 1 1 130px;
        min-width: 0;
        max-width: 100%;
      }}
      #industryReportsView .flow-mode-group {{
        display: flex;
        flex-wrap: wrap;
        width: 100%;
        max-width: 100%;
      }}
      #industryReportsView .flow-mode-group .flow-mode-btn {{
        flex: 1 1 auto;
        justify-content: center;
        text-align: center;
        font-size: 11.5px;
        padding: 6px 5px;
      }}
      .ind-rep-card {{ padding: 11px 12px; }}
      .ind-rep-title {{ font-size: 14px; }}
      .ind-rep-bullets {{ font-size: 12.2px; padding-left: 15px; }}
      .ind-actions-row {{ margin-left: 0; width: 100%; }}
      .flow-mini-tbl {{ font-size: 11px; }}
      .flow-mini-tbl th, .flow-mini-tbl td {{ padding: 4px 5px; }}
      .flow-card-head {{ flex-wrap: wrap; padding: 8px 10px; }}
      .flow-card-title {{ font-size: 13px; }}
      .home-mkt-card, .home-sec-card {{ padding: 10px 12px; min-width: 0; max-width: 100%; }}
      .rep-sheet-head {{ padding: 9px 10px; }}
      .rep-sheet-tbl {{ font-size: 11.5px; }}
      .rep-sheet-tbl th, .rep-sheet-tbl td {{ padding: 5px 6px; }}
      .rep-sheet-tbl td:nth-child(3) {{ min-width: 185px; max-width: 245px; white-space: normal; line-height: 1.38; }}
      .usm-mini-row {{ flex-wrap: wrap; gap: 4px 6px; font-size: 12px; min-width: 0; }}
      .usm-sec-title {{ flex-wrap: wrap; gap: 4px; }}
      .usm-hero-head {{ padding: 12px 14px; }}
      .usm-hero-title {{ font-size: 15px; }}
      .usm-bullets {{ padding: 11px 13px; gap: 8px; }}
      .usm-bullet {{ flex-direction: column; gap: 4px; font-size: 13px; }}
      .usm-btag {{ min-width: 0; align-self: flex-start; }}
      .usm-idx-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }}
      .usm-idx-card.span-mob {{ grid-column: 1 / -1; }}
      .usm-idx-val {{ font-size: 17px; }}
      .usm-macro-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 7px; }}
      .usm-bt-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 6px; }}
      .usm-ss-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 6px; }}
      .usm-ss-tile {{ min-height: 74px; padding: 8px 8px 7px; }}
      .usm-ss-tname {{ font-size: 11px; }}
      .usm-ss-tpct {{ font-size: 13.5px; }}
      .usm-card {{ padding: 12px; }}
      .usm-news-item {{ padding: 10px; }}
      .usm-news-title {{ font-size: 13px; }}
      .wl-modal-backdrop {{ padding: 8px; }}
      .wl-modal {{ max-height: 90vh; border-radius: 12px; }}
      .wl-modal-head {{ padding: 11px 14px; }}
      .wl-modal-body {{ padding: 11px 14px; }}
    }}
    @media (max-width: 1080px) {{
      .semi-kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
      .semi-split-grid {{ grid-template-columns: minmax(0, 1fr); }}
      .era-kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    }}
    @media (max-width: 600px) {{
      .semi-kpi-grid {{ grid-template-columns: minmax(0, 1fr); }}
      .era-kpi-grid {{ grid-template-columns: minmax(0, 1fr); }}
      .topbar-center {{ display: none; }}
    }}
    @media (max-width: 1180px) {{
      .flow-cols-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
    @media (max-width: 768px) {{
      body {{ height: auto; overflow: auto; overflow-x: clip; }}
      .app-shell {{ overflow: visible; }}
      .top-disclaimer, .top-date-chip, .top-visitor-chip {{ display: none !important; }}
      .us-idx-grid.kr-idx-pc-only {{ display: none !important; }}
      .topbar {{ padding: 0 8px; gap: 6px; }}
      .topbar-left, .top-actions {{ flex-shrink: 0; gap: 5px; }}
      #navBackBtn {{ white-space: nowrap; flex-shrink: 0; padding: 0 8px !important; }}
      .brand-logo span {{ display: none; }}
      .global-search {{ width: 120px; font-size: 12px; padding: 4px 8px; }}
      .gh-upd-btn, .wl-top-btn {{ padding: 0 8px; font-size: 11.5px; height: 28px; white-space: nowrap; }}
      .sidebar {{
        position: fixed;
        top: 48px;
        bottom: 0;
        left: 0;
        z-index: 40;
        width: 210px;
        transform: translateX(-100%);
        transition: transform 0.2s ease;
        box-shadow: 4px 0 18px rgba(0,0,0,0.16);
      }}
      body.mobile-nav-open .sidebar {{
        transform: translateX(0);
        width: 210px;
        padding: 10px 8px 16px;
      }}
      body.mobile-nav-open .sidebar-backdrop {{
        display: block;
      }}
      .container {{ flex: none; width: 100%; min-width: 0; overflow: visible; padding: 10px 10px 18px; }}
      .us-view, .us-body-wrap, .semi-view, .semi-body-wrap,
      .home-view, .home-body-wrap, .flow-view, .flow-body-wrap,
      .reports-view, .reports-grid-wrap {{ overflow: visible; padding-right: 0; min-width: 0; }}
      .flow-card, .rep-sheet-card, .report-card {{ min-width: 0; max-width: 100%; }}
      .table-wrap {{ max-height: 68vh; min-height: 320px; }}
      .search-input {{ width: 150px; }}
      .reports-grid {{ grid-template-columns: minmax(0, 1fr); }}
    }}
  </style>
</head>
<body>
  <header class="topbar">
    <div class="topbar-left">
      <button class="menu-toggle-btn" id="menuToggleBtn" onclick="toggleSidebar()" title="좌측 메뉴 접기/펼치기">☰</button>
      <button class="menu-toggle-btn" id="navBackBtn" onclick="window.history.back()" title="이전 페이지로 돌아가기 (브라우저 뒤로가기 동일)" style="width:auto; padding:0 9px; font-size:12px; font-weight:800; color:#334155; gap:3px; white-space:nowrap; flex-shrink:0;">← 뒤로</button>
      <div class="brand-logo" onclick="selectDefaultHomeByTime()" title="시간대별 메인 화면(09시 전 미국 · 09시 이후 국내)으로 이동">
        <img src="favicon.svg" alt="R" class="brand-icon" />
        <span>STOCK SCREENER</span>
      </div>
      <span class="top-date-chip" id="topDateChip"></span>
      <span class="top-visitor-chip" id="topVisitorChip" title="오늘 방문자(브라우저당 1일 1회) · 누적 방문자 · 한국시간(KST) 기준"></span>
    </div>
    <div class="topbar-center">
      <input type="text" id="globalSearchInput" class="global-search" placeholder="🔍 한국 종목 통합 검색 (Enter)" />
      <span class="top-disclaimer">본 자료는 투자 참고용이며 수치상 오류가 있을 수 있습니다.</span>
    </div>
    <div class="top-actions" id="dlActions"></div>
  </header>

  <div class="app-shell">
    <aside class="sidebar" id="sidebarNav"></aside>
    <div class="sidebar-backdrop" onclick="closeMobileNav()"></div>

    <main class="container">
      <div class="page-header">
        <div class="page-title-group">
          <h1 class="page-title" id="pageTitle">KOSPI 상위 200</h1>
          <span class="page-subtitle" id="pageSubtitle">영업이익 성장·수익성 스크리너</span>
        </div>
        <div class="meta-badges" id="metaBadges"></div>
      </div>

      <div id="tfUpdateBanner" class="tf-upd-banner" style="display:none;" onclick="selectTrendforceView()"></div>

      <div class="sheet-tabs" id="sheetTabs"></div>

    <div class="controls-panel" id="screenerControls">
      <div class="filter-left">
        <div class="flow-mode-group" id="screenerCompareTabs" title="예상이익 상향/하향 셀 비교 기준 선택">
          <button class="flow-mode-btn active" id="btnCmpBase" onclick="setScreenerCompareMode('BASE')">📌 11/18 기준</button>
          <button class="flow-mode-btn" id="btnCmpPrev" onclick="setScreenerCompareMode('PREV')">🕒 어제 기준</button>
        </div>
        <input type="text" id="searchInput" class="search-input" placeholder="🔍 종목명 / 코드 / 섹터 검색..." />
        <select id="sectorSelect" class="select-box">
          <option value="">전체 섹터</option>
        </select>
        <select id="toneSelect" class="select-box">
          <option value="">전체 (예상이익 변동 무관)</option>
          <option value="qop1">🔥 현재분기 OP 누적 +5% 이상 (상향 1단계↑)</option>
          <option value="qop2">🔥 현재분기 OP 누적 +10% 이상 (상향 2단계↑)</option>
          <option value="qop3">🔥🔥 현재분기 OP 누적 +15% 이상 (상향 3단계↑)</option>
          <option value="qop4">🔥🔥 현재분기 OP 누적 +20% 이상 (상향 4단계)</option>
          <option value="qopd1">❄️ 현재분기 OP 누적 -5% 이하 (하향 1단계↓)</option>
          <option value="qopd2">❄️ 현재분기 OP 누적 -10% 이하 (하향 2단계↓)</option>
          <option value="qopd3">❄️❄️ 현재분기 OP 누적 -15% 이하 (하향 3단계↓)</option>
          <option value="qopd4">❄️❄️ 현재분기 OP 누적 -20% 이하 (하향 4단계)</option>
          <option value="up">▲ 예상이익 상향 전체 (11/18 기준)</option>
          <option value="up5">▲ 예상이익 +5% 이상 상향 (11/18 기준)</option>
          <option value="up10">▲▲ 예상이익 +10% 이상 대폭 상향 (11/18 기준)</option>
          <option value="down">▼ 예상이익 하향 전체 (11/18 기준)</option>
          <option value="down5">▼ 예상이익 -5% 이하 하향 (11/18 기준)</option>
          <option value="down10">▼▼ 예상이익 -10% 이하 대폭 하향 (11/18 기준)</option>
        </select>
        <span id="rowCountLabel" style="font-weight:700; color:#475569;"></span>
      </div>
      <div class="group-right">
        <button class="grp-btn" id="btnGrpA" onclick="toggleGroup('A')">➕ 분기OP 상세</button>
        <button class="grp-btn" id="btnGrpB" onclick="toggleGroup('B')">➕ 분기YoY 상세</button>
        <button class="grp-btn" id="btnGrpE" onclick="toggleGroup('E')">➕ 가속폭 상세</button>
        <button class="grp-btn" id="btnGrpC" onclick="toggleGroup('C')">➕ 분기이익률 상세</button>
        <button class="grp-btn" id="btnGrpD" onclick="toggleGroup('D')">➕ 연간 상세</button>
        <button class="grp-btn" id="btnGrpAll" onclick="toggleAllGroups()">📂 상세 전체 펼치기</button>
        <button class="grp-btn open" id="btnFreeze" onclick="toggleFreeze()">📌 좌측 틀고정 ON</button>
      </div>
    </div>

    <div class="table-wrap freeze-on" id="tableWrap">
      <table id="dataTable">
        <thead id="tableHead"></thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>

    <div class="pagination-bar" id="paginationBar">
      <div class="page-controls">
        <span style="font-weight:700; color:#475569;">보기 방식:</span>
        <select id="pageSizeSelect" class="select-box" onchange="onPageSizeChange()">
          <option value="0" selected>전체 스크롤 보기 (기본 · 세로 스크롤)</option>
          <option value="20">20줄씩 페이지 나누기</option>
          <option value="30">30줄씩 페이지 나누기</option>
          <option value="50">50줄씩 페이지 나누기</option>
        </select>
        <span id="pageRangeInfo" style="color:#64748b; font-weight:600;"></span>
      </div>
      <div class="legend-bar">
        <span style="color:#475569;">종목명(분기OP 누적):</span>
        <span class="lg-chip" style="background:#fff1f2; color:#9f1239; border-left:3px solid #fda4af;">▲5%</span>
        <span class="lg-chip" style="background:#fecdd3; color:#881337; border-left:3px solid #f43f5e;">▲10%</span>
        <span class="lg-chip" style="background:#fb7185; color:#4c0519; border-left:3px solid #be123c;">▲15%</span>
        <span class="lg-chip" style="background:#dc2626; color:#fff; border-left:3px solid #7f1d1d;">▲20%↑</span>
        <span class="lg-chip" style="background:#eff6ff; color:#1e40af; border-left:3px solid #93c5fd;">▼5%</span>
        <span class="lg-chip" style="background:#bfdbfe; color:#1e3a8a; border-left:3px solid #3b82f6;">▼10%</span>
        <span class="lg-chip" style="background:#60a5fa; color:#0f172a; border-left:3px solid #1d4ed8;">▼15%</span>
        <span class="lg-chip" style="background:#1d4ed8; color:#fff; border-left:3px solid #1e3a8a;">▼20%↓</span>
        <span style="color:#cbd5e1; margin:0 2px;">|</span>
        <span style="color:#475569;" id="cellLegendLabel">셀 변동({OP_BASELINE_DATE[5:].replace('-', '/')} 기준):</span>
        <span class="lg-chip" style="background:#ffe4e6; color:#9f1239;">▲&lt;5%</span>
        <span class="lg-chip" style="background:#fca5a5; color:#7f1d1d;">▲5~10%</span>
        <span class="lg-chip" style="background:#dc2626; color:#fff;">▲10%↑</span>
        <span class="lg-chip" style="background:#dbeafe; color:#1e40af;">▼&lt;5%</span>
        <span class="lg-chip" style="background:#93c5fd; color:#172554;">▼5~10%</span>
        <span class="lg-chip" style="background:#1d4ed8; color:#fff;">▼10%↓</span>
      </div>
      <div class="page-controls" id="pageNavGroup">
        <button class="pg-btn" id="btnFirstPage" onclick="goToPage(1)">⏮ 처음</button>
        <button class="pg-btn" id="btnPrevPage" onclick="goToPage(currentPage - 1)">◀ 이전</button>
        <span class="pg-info" id="pageNumInfo">1 / 1</span>
        <button class="pg-btn" id="btnNextPage" onclick="goToPage(currentPage + 1)">다음 ▶</button>
        <button class="pg-btn" id="btnLastPage" onclick="goToPage(totalPages)">끝 ⏭</button>
      </div>
      <div class="page-controls" id="scrollTopGroup" style="display:none;">
        <button class="pg-btn" onclick="document.getElementById('tableWrap').scrollTop = 0">⬆ 맨 위로</button>
      </div>
    </div>

    <div class="reports-view" id="reportsView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="date-nav-pill" style="display:inline-flex; align-items:center; gap:4px; background:#eff6ff; padding:3px 6px; border-radius:8px; border:1px solid #bfdbfe;">
            <button class="pg-btn" id="btnPrevRepDate" onclick="stepReportDate(1)" title="이전 날짜 리포트">◀</button>
            <select id="repDateSelect" class="select-box" style="font-weight:800; color:#1e3a8a; border-color:#93c5fd;" onchange="onReportDateChange()"></select>
            <button class="pg-btn" id="btnNextRepDate" onclick="stepReportDate(-1)" title="다음 날짜 리포트">▶</button>
          </div>
          <input type="text" id="repSearchInput" class="search-input" style="width:225px;" placeholder="🔍 종목명 / 증권사 / 내용 (전체기간 검색)" />
          <select id="repBrokerSelect" class="select-box">
            <option value="">전체 증권사</option>
          </select>
          <select id="repChangeSelect" class="select-box">
            <option value="">목표가 변동 전체</option>
            <option value="상향">▲ 목표가 상향</option>
            <option value="신규">★ 신규편입</option>
            <option value="유지">유지</option>
            <option value="하향">▼ 목표가 하향</option>
          </select>
          <select id="repSortSelect" class="select-box" style="font-weight:700; color:#1e293b;" onchange="renderReportsGrid()">
            <option value="priority" selected>정렬: 목표가상향율순 → 예상이익상향 → 괴리율순</option>
            <option value="wkFlow">정렬: 주간 3주체 순매수 큰순</option>
            <option value="cnt3m">정렬: 최근 3개월 발간 많은순</option>
            <option value="gap">정렬: 괴리율 높은순</option>
            <option value="estUp">정렬: 예상이익 상향 우선</option>
            <option value="latest">정렬: 원문 등록순</option>
          </select>
          <span id="repCountLabel" style="font-weight:700; color:#475569;"></span>
        </div>
        <div class="group-right">
          <div class="flow-mode-group">
            <button class="flow-mode-btn active" id="btnRepViewSheet" onclick="setReportViewMode('SHEET')">📋 리포트 장표</button>
            <button class="flow-mode-btn" id="btnRepViewCards" onclick="setReportViewMode('CARDS')">📰 리포트 상세</button>
          </div>
          <a class="rep-btn" href="https://consensus.hankyung.com/analysis/list?skinType=business" target="_blank">🌐 한경 원문</a>
          <a class="rep-btn" href="https://stock.naver.com/research/company" target="_blank">💚 네이버 리서치</a>
        </div>
      </div>
      <div class="reports-grid-wrap" id="reportsGridWrap">
        <div id="reportsSummarySheet"></div>
        <div class="reports-grid" id="reportsGrid"></div>
      </div>
    </div>

    <div class="reports-view" id="industryReportsView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="date-nav-pill" style="display:inline-flex; align-items:center; gap:4px; background:#eff6ff; padding:3px 6px; border-radius:8px; border:1px solid #bfdbfe;">
            <button class="pg-btn" id="btnPrevIndDate" onclick="stepIndDate(1)" title="이전 날짜 산업 리포트">◀</button>
            <select id="indDateSelect" class="select-box" style="font-weight:800; color:#1e3a8a; border-color:#93c5fd;" onchange="onIndDateChange()"></select>
            <button class="pg-btn" id="btnNextIndDate" onclick="stepIndDate(-1)" title="다음 날짜 산업 리포트">▶</button>
          </div>
          <input type="text" id="indSearchInput" class="search-input" style="width:215px;" placeholder="🔍 제목 / 산업 / 증권사 / 내용 검색..." oninput="renderIndustryReportsView()" />
          <select id="indSectorSelect" class="select-box" onchange="renderIndustryReportsView()">
            <option value="">전체 산업</option>
          </select>
          <select id="indSourceSelect" class="select-box" onchange="renderIndustryReportsView()">
            <option value="">전체 출처 (한경+네이버)</option>
            <option value="BOTH">⭐ 한경+네이버 동시등재</option>
            <option value="HK">한경 컨센서스</option>
            <option value="NV">네이버 금융</option>
          </select>
          <select id="indSortSelect" class="select-box" style="font-weight:700; color:#1e293b;" onchange="renderIndustryReportsView()">
            <option value="importance" selected>정렬: 🔥 중요도순 (핵심 우선)</option>
            <option value="pages">정렬: 📄 리포트 분량(페이지)순</option>
            <option value="reads">정렬: 👀 네이버 조회수순</option>
            <option value="sector">정렬: 🏭 산업별 묶어보기</option>
          </select>
          <span id="indCountLabel" style="font-weight:700; color:#475569;"></span>
        </div>
        <div class="group-right">
          <div class="flow-mode-group" id="indGradeTabs">
            <button class="flow-mode-btn active" id="btnIndGrAll" onclick="setIndGradeFilter('ALL')">전체</button>
            <button class="flow-mode-btn" id="btnIndGrCore" onclick="setIndGradeFilter('CORE')">🔥 핵심만</button>
            <button class="flow-mode-btn" id="btnIndGrNotable" onclick="setIndGradeFilter('TOP')">⭐ 핵심+주목</button>
            <button class="flow-mode-btn" id="btnIndOnlyTopPick" onclick="toggleIndOnlyTopPick()" title="Top Pick·최선호주·추천 국내기업을 제시한 리포트만 보기">🎯 탑픽 제시만</button>
            <button class="flow-mode-btn" id="btnIndHideRoutine" onclick="toggleIndHideRoutine()" title="단순 Daily/Weekly/스냅샷 숨김">🧹 정기체크 숨김</button>
          </div>
          <a class="rep-btn" href="https://consensus.hankyung.com/analysis/list?skinType=industry" target="_blank">🌐 한경 산업분석</a>
          <a class="rep-btn" href="https://stock.naver.com/research/industry" target="_blank">💚 네이버 산업분석</a>
        </div>
      </div>
      <div class="reports-grid-wrap" id="indReportsWrap">
        <div id="indTopBriefing"></div>
        <div class="ind-rep-list" id="indReportsList"></div>
      </div>
    </div>

    <div class="home-view" id="homeView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="flow-mode-group">
            <button class="flow-mode-btn active" id="btnHomeDaily" onclick="selectHomeView('DAILY')">📅 일간 브리핑 (1년)</button>
            <button class="flow-mode-btn" id="btnHomeWeekly" onclick="selectHomeView('WEEKLY')">📆 주간 브리핑 (1년)</button>
          </div>
          <div class="date-nav-pill" style="display:inline-flex; align-items:center; gap:4px; background:#eff6ff; padding:3px 6px; border-radius:8px; border:1px solid #bfdbfe;">
            <button class="pg-btn" id="btnPrevHomePeriod" onclick="stepHomePeriod(1)" title="이전 날짜/주">◀</button>
            <select id="homePeriodSelect" class="select-box" style="font-weight:800; color:#1e3a8a; border-color:#93c5fd;" onchange="onHomePeriodChange()"></select>
            <button class="pg-btn" id="btnNextHomePeriod" onclick="stepHomePeriod(-1)" title="다음 날짜/주">▶</button>
          </div>
        </div>
        <div class="group-right">
          <button class="rep-btn scr" onclick="selectFlowView(currentFlowMode)">🏦 수급 상세표</button>
          <button class="rep-btn" onclick="selectMarketAndSheet('KOSPI', '1_전체')">📊 KOSPI 200</button>
          <button class="rep-btn" onclick="selectMarketAndSheet('KOSDAQ', '1_전체')">🚀 KOSDAQ 200</button>
          <button class="rep-btn" onclick="selectReportsView('', '')">📰 오늘의 리포트</button>
        </div>
      </div>
      <div class="home-body-wrap" id="homeBodyWrap">
        <div class="home-split-grid" id="homeMarketSplit"></div>
        <div id="homeSectorPanel"></div>
        <div class="home-top15-grid" id="homeTop15Grid"></div>
      </div>
    </div>

    <div class="flow-view" id="flowView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="flow-mode-group">
            <button class="flow-mode-btn active" id="btnFlowDaily" onclick="selectFlowView('DAILY', 'ALL')">📅 일간 수급 (1년)</button>
            <button class="flow-mode-btn" id="btnFlowWeekly" onclick="selectFlowView('WEEKLY', 'ALL')">📆 주간 수급 (1년)</button>
            <button class="flow-mode-btn" id="btnFlowPrivateTop50" onclick="selectFlowView('DAILY', 'PRIVATE_TOP50')">💼 사모 시총대비 수급</button>
          </div>
          <div class="flow-mode-group" id="flowMarketTabs">
            <button class="flow-mode-btn active" id="btnFlowMktAll" onclick="setFlowMarket('')">전체</button>
            <button class="flow-mode-btn mkt-kp" id="btnFlowMktKP" onclick="setFlowMarket('KOSPI')">📊 KOSPI</button>
            <button class="flow-mode-btn mkt-kq" id="btnFlowMktKQ" onclick="setFlowMarket('KOSDAQ')">🚀 KOSDAQ</button>
          </div>
          <div class="date-nav-pill" style="display:inline-flex; align-items:center; gap:4px; background:#eff6ff; padding:3px 6px; border-radius:8px; border:1px solid #bfdbfe;">
            <button class="pg-btn" id="btnPrevFlowPeriod" onclick="stepFlowPeriod(1)" title="이전 날짜/주">◀</button>
            <select id="flowPeriodSelect" class="select-box" style="font-weight:800; color:#1e3a8a; border-color:#93c5fd;" onchange="onFlowPeriodChange()"></select>
            <button class="pg-btn" id="btnNextFlowPeriod" onclick="stepFlowPeriod(-1)" title="다음 날짜/주">▶</button>
          </div>
          <input type="text" id="flowSearchInput" class="search-input" style="width:170px;" placeholder="🔍 종목명 / 코드 검색..." />
          <select id="flowSideSelect" class="select-box">
            <option value="BOTH">순매수 + 순매도</option>
            <option value="BUY">▲ 순매수만 보기</option>
            <option value="SELL">▼ 순매도만 보기</option>
          </select>
          <select id="flowSortSelect" class="select-box" style="font-weight:700; color:#1e293b;">
            <option value="amt" selected>정렬: 순매매 금액순</option>
            <option value="mcapPct">정렬: 시총대비 %순</option>
            <option value="chgPct">정렬: 주가 등락률순</option>
            <option value="streak">정렬: 연속 등장순</option>
          </select>
        </div>
        <div class="group-right">
          <span style="font-size:11px; color:#64748b; font-weight:600;">🏦 키움 REST API (외·연·사 · ETF/시총3천억↓ 제외 · 단위: 억원)</span>
        </div>
      </div>
      <div class="flow-body-wrap" id="flowBodyWrap">
        <div id="flowInsightBox"></div>
        <div id="flowOverlapBox"></div>
        <div class="flow-cols-grid" id="flowGrid"></div>
      </div>
    </div>

    <div class="semicon-view" id="semiconView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="flow-mode-group" id="semiRangeTabs">
            <button class="flow-mode-btn" id="btnSemiR3" onclick="setSemiconRange(36)">3년</button>
            <button class="flow-mode-btn active" id="btnSemiR5" onclick="setSemiconRange(60)">5년</button>
            <button class="flow-mode-btn" id="btnSemiR10" onclick="setSemiconRange(120)">10년</button>
            <button class="flow-mode-btn" id="btnSemiRAll" onclick="setSemiconRange(0)">전체</button>
          </div>
          <div class="flow-mode-group" id="semiOverlayTabs">
            <button class="flow-mode-btn active" id="btnSemiOvSam" onclick="setSemiconOverlay('SAMSUNG')">🔵 삼성전자</button>
            <button class="flow-mode-btn" id="btnSemiOvHyn" onclick="setSemiconOverlay('HYNIX')">🟣 SK하이닉스</button>
            <button class="flow-mode-btn" id="btnSemiOvBoth" onclick="setSemiconOverlay('BOTH')">📊 둘 다 (지수화)</button>
            <button class="flow-mode-btn" id="btnSemiOvNone" onclick="setSemiconOverlay('NONE')">주가 숨김</button>
          </div>
        </div>
        <div class="group-right">
          <a class="rep-btn" href="https://kosis.kr/statHtml/statHtml.do?orgId=101&tblId=DT_1F02001&conn_path=I2" target="_blank">🏛️ 통계청 KOSIS 원문</a>
          <a class="rep-btn" href="https://finance.naver.com/item/main.naver?code=005930" target="_blank" data-live-code="005930">삼성전자</a>
          <a class="rep-btn" href="https://finance.naver.com/item/main.naver?code=000660" target="_blank" data-live-code="000660">SK하이닉스</a>
        </div>
      </div>
      <div class="semi-body-wrap" id="semiconBodyWrap"></div>
    </div>

    <div class="semicon-view" id="sp500EraView">
      <div class="semi-body-wrap" id="sp500EraBodyWrap"></div>
    </div>

    <div class="semicon-view" id="trendforceView">
      <div class="semi-body-wrap" id="trendforceBodyWrap"></div>
    </div>

    <div class="semicon-view" id="realEstateView">
      <div class="semi-body-wrap" id="realEstateBodyWrap"></div>
    </div>

    <div class="semicon-view" id="usMacroView">
      <div class="semi-body-wrap" id="usMacroBodyWrap"></div>
    </div>

    <div class="semicon-view" id="kbCompareView">
      <div class="semi-body-wrap" id="kbCompareBodyWrap"></div>
    </div>

    <div class="us-view" id="usMarketView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="flow-mode-group" id="usSubTabs">
            <button class="flow-mode-btn active" id="btnUsTabMorning" onclick="setUsTab('MORNING')">🌅 모닝 브리핑</button>
            <button class="flow-mode-btn" id="btnUsTabThemeMap" onclick="setUsTab('THEMEMAP')">🫧 테마맵</button>
            <button class="flow-mode-btn" id="btnUsTabNewHigh" onclick="setUsTab('NEWHIGH')">🏆 신고가 (미·일)</button>
            <button class="flow-mode-btn" id="btnUsTabVol" onclick="setUsTab('VOLUME')">🔥 거래대금 TOP</button>
            <button class="flow-mode-btn" id="btnUsTabSurge" onclick="setUsTab('SURGE')">⚡ 거래량 급증 · 매집</button>
            <button class="flow-mode-btn" id="btnUsTabSector" onclick="setUsTab('SECTOR')">🧭 섹터 자금 흐름</button>
          </div>
          <select id="usSectorSelect" class="select-box" onchange="setUsSector(this.value)">
            <option value="">전체 섹터</option>
          </select>
          <input type="text" id="usSearchInput" class="search-input" style="width:175px;" placeholder="🔍 티커 / 종목명 / 산업..." oninput="renderUsMarketView()" />
          <select id="usSortSelect" class="select-box" style="font-weight:700; color:#1e293b;" onchange="renderUsMarketView()">
            <option value="dollarVol" selected>정렬: 거래대금순 ($B)</option>
            <option value="rvol">정렬: 거래량 배수(RVOL)순</option>
            <option value="chg1d">정렬: 일간 등락률순</option>
            <option value="chg5d">정렬: 주간(5일) 등락률순</option>
            <option value="chg1m">정렬: 1개월 등락률순</option>
            <option value="turnover">정렬: 시총 회전율(%)순</option>
          </select>
        </div>
        <div class="group-right" id="usEtfPeriodWrap">
          <div class="flow-mode-group" title="섹터 ETF 히트맵 수익률 기준">
            <button class="flow-mode-btn active" id="btnUsEtf1D" onclick="setUsEtfPeriod('1D')">1일</button>
            <button class="flow-mode-btn" id="btnUsEtf5D" onclick="setUsEtfPeriod('5D')">5일</button>
            <button class="flow-mode-btn" id="btnUsEtf1M" onclick="setUsEtfPeriod('1M')">1개월</button>
          </div>
        </div>
      </div>
      <div class="us-body-wrap" id="usMarketBodyWrap"></div>
    </div>

    <div class="us-view" id="krMarketView">
      <div class="controls-panel" style="margin-bottom:10px;">
        <div class="filter-left">
          <div class="flow-mode-group" id="krSubTabs">
            <button class="flow-mode-btn active" id="btnKrTabThemeMap" onclick="setKrTab('THEMEMAP')">🫧 테마맵</button>
            <button class="flow-mode-btn" id="btnKrTabMarketMap" onclick="setKrTab('MARKETMAP')">🗺️ 마켓맵</button>
            <button class="flow-mode-btn" id="btnKrTabBriefing" onclick="setKrTab('BRIEFING')">🇰🇷 브리핑·섹터</button>
            <button class="flow-mode-btn" id="btnKrTabInvestor" onclick="setKrTab('INVESTOR')">📈 투자자 동향</button>
            <button class="flow-mode-btn" id="btnKrTabNqKospi" onclick="setKrTab('NQKOSPI')">🌐 나스닥선물·코스피</button>
          </div>
        </div>
        <div class="group-right">
          <div class="flow-mode-group" title="국내 시장 시세 기준 선택">
            <button class="flow-mode-btn active" id="btnKrModeKrx" onclick="setKrMarketMode('KRX')">🏛️ 정규장</button>
            <button class="flow-mode-btn" id="btnKrModeNxt" onclick="setKrMarketMode('NXT')">⚡ NXT 시간외</button>
          </div>
        </div>
      </div>
      <div class="us-body-wrap" id="krMarketBodyWrap"></div>
    </div>
    </main>
  </div>

  <div class="tooltip-box" id="tooltipBox"></div>
  <div class="live-quote-box" id="liveQuoteBox"></div>
  <div class="wl-modal-backdrop" id="usThemeModal" onclick="if(event.target===this)closeUsThemeModal()">
    <div class="wl-modal" style="max-width:680px; width:94vw;">
      <div class="wl-modal-head">
        <div class="wl-modal-title" id="usThemeModalTitle" style="display:flex; flex-wrap:wrap; align-items:center; gap:6px;">테마 상세</div>
        <button class="wl-modal-close" onclick="closeUsThemeModal()" title="닫기">✕</button>
      </div>
      <div class="wl-modal-body" id="usThemeModalBody" style="max-height:78vh; overflow-y:auto;"></div>
    </div>
  </div>
  <div class="wl-modal-backdrop" id="ghUpdateModal" onclick="if(event.target===this)closeGhUpdateModal()">
    <div class="wl-modal" style="max-width:500px; width:94vw;">
      <div class="wl-modal-head">
        <div class="wl-modal-title">🔄 GitHub 즉시 업데이트 실행</div>
        <button class="wl-modal-close" onclick="closeGhUpdateModal()" title="닫기">✕</button>
      </div>
      <div class="wl-modal-body" id="ghUpdateModalBody" style="max-height:80vh; overflow-y:auto;"></div>
    </div>
  </div>
  <div class="wl-modal-backdrop" id="watchlistModal" onclick="if(event.target===this)closeWatchlistModal()">
    <div class="wl-modal">
      <div class="wl-modal-head">
        <div class="wl-modal-title">⭐ 영웅문4 관심종목 내보내기 (<span id="wlModalCnt">0</span>종목)</div>
        <button class="wl-modal-close" onclick="closeWatchlistModal()" title="닫기">✕</button>
      </div>
      <div class="wl-modal-body">
        <div class="wl-toolbar">
          <button class="pe-pill-btn active" onclick="addCurrentViewToWatchlist()">➕ 현재 화면 종목 모두 담기</button>
          <button class="pe-pill-btn" style="color:#dc2626; border-color:#fecaca;" onclick="clearWatchlist()">🗑️ 전체 비우기</button>
        </div>
        <div class="wl-chip-list" id="wlChipList"></div>
        <div class="wl-export-row">
          <button class="wl-exp-btn primary" id="btnWlXls" onclick="downloadHeroXls()">📥 영웅문 엑셀(.xls)</button>
          <button class="wl-exp-btn" id="btnWlTxt" onclick="downloadHeroTxt()">📄 텍스트(.txt)</button>
          <button class="wl-exp-btn" id="btnWlCopy" onclick="copyHeroCodes()">📋 코드 복사</button>
        </div>
        <div class="wl-guide-box">
          <b>📌 영웅문4 [0130] 관심종목에 3초 만에 넣는 법</b><br/>
          1. 영웅문4 <b>[0130] 관심종목</b> → <b>[등록]</b> → <b>[새그룹]</b> 생성<br/>
          2. <b>[관심종목 가져오기]</b> → <b>Excel 화일(.xls)</b> 또는 <b>텍스트(.txt)</b> 선택<br/>
          3. <b>[전체 추가]</b> → <b>[적용]</b> 클릭 *(서버저장 시 모바일 영웅문S# 자동 연동)*
        </div>
      </div>
    </div>
  </div>
  <div class="wl-toast" id="wlToast"></div>

  <script>
    const PAGE_BUILD_ID = "{page_build_id}";
    let _activeBuildId = PAGE_BUILD_ID;
    const PAGE_VERSIONS = {page_versions_json};
    const DB = {json_payload};
    let REPORTS_DATA = {reports_payload};
    const OP_HIST = {op_hist_payload};
    let FLOW_DATA = {flow_payload};
    let SEMICON_DATA = {semicon_payload};
    let TRENDFORCE_DATA = {trendforce_payload};
    let REALESTATE_DATA = {realestate_payload};
    let US_MACRO_DATA = {us_macro_payload};
    let KB_REG_DATA = {kb_reg_payload};
    let US_DATA = {us_payload};
    let GLOBAL_NH_DATA = {newhighs_payload};
    let KR_DATA = {kr_payload};
    let INDUSTRY_REPORTS_DATA = {industry_reports_payload};
    let IND_BY_DATE = (INDUSTRY_REPORTS_DATA && INDUSTRY_REPORTS_DATA.byDate) ? INDUSTRY_REPORTS_DATA.byDate : {{}};
    let IND_DATES = Object.keys(IND_BY_DATE).sort().reverse();
    let currentIndDate = IND_DATES[0] || (INDUSTRY_REPORTS_DATA && INDUSTRY_REPORTS_DATA.latestDate) || '';
    let currentIndGrade = 'ALL'; // 'ALL' | 'CORE' | 'TOP'
    let currentIndHideRoutine = false;
    let currentIndOnlyTopPick = false;
    const OP_HIST_STOCKS = (OP_HIST && OP_HIST.stocks) ? OP_HIST.stocks : {{}};
    const marketKeys = Object.keys(DB);
    let currentViewMode = 'SCREENER'; // 'SCREENER' | 'REPORTS'
    let currentCompareMode = 'BASE'; // 'BASE' (11/18 기준) | 'PREV' (어제 기준)
    let currentMarket = marketKeys.includes('KOSPI') ? 'KOSPI' : marketKeys[0];
    let currentSheetIdx = 0;
    let openGroups = {{ A: false, B: false, E: false, C: false, D: false }};
    let freezeOn = true;
    let sortColIdx = -1;
    let sortAsc = true;
    let pageSize = 0;
    let currentPage = 1;
    let totalPages = 1;
    let highlightReportCode = '';

    let REPORTS_BY_DATE = {{}};
    let REPORT_DATES = [];
    let currentReportDate = '';
    const REPORTS_BY_CODE = {{}};

    function _rebuildReportsIndex(keepSelection = false) {{
      const prevLatest = REPORT_DATES[0] || '';
      const wasLatest = (!currentReportDate || currentReportDate === prevLatest);
      REPORTS_BY_DATE = (REPORTS_DATA && REPORTS_DATA.byDate && Object.keys(REPORTS_DATA.byDate).length > 0)
        ? REPORTS_DATA.byDate
        : (REPORTS_DATA && REPORTS_DATA.date ? {{ [REPORTS_DATA.date]: (REPORTS_DATA.reports || []) }} : {{}});
      REPORT_DATES = Object.keys(REPORTS_BY_DATE).sort().reverse();
      if (!keepSelection || wasLatest || (currentReportDate !== 'ALL' && !REPORT_DATES.includes(currentReportDate))) {{
        currentReportDate = REPORT_DATES[0] || (REPORTS_DATA && REPORTS_DATA.date) || '';
      }}
      Object.keys(REPORTS_BY_CODE).forEach(k => delete REPORTS_BY_CODE[k]);
      REPORT_DATES.forEach(dt => {{
        (REPORTS_BY_DATE[dt] || []).forEach(rep => {{
          if (rep.stock_code) {{
            const cd6 = String(rep.stock_code).trim().padStart(6, '0');
            if (!REPORTS_BY_CODE[cd6]) REPORTS_BY_CODE[cd6] = [];
            REPORTS_BY_CODE[cd6].push({{ ...rep, _bucketDate: dt }});
          }}
        }});
      }});
    }}

    function _rebuildIndustryReportsIndex(keepSelection = false) {{
      const prevLatest = IND_DATES[0] || '';
      const wasLatest = (!currentIndDate || currentIndDate === prevLatest);
      IND_BY_DATE = (INDUSTRY_REPORTS_DATA && INDUSTRY_REPORTS_DATA.byDate) ? INDUSTRY_REPORTS_DATA.byDate : {{}};
      IND_DATES = Object.keys(IND_BY_DATE).sort().reverse();
      if (!keepSelection || wasLatest || (currentIndDate !== 'ALL' && !IND_DATES.includes(currentIndDate))) {{
        currentIndDate = IND_DATES[0] || (INDUSTRY_REPORTS_DATA && INDUSTRY_REPORTS_DATA.latestDate) || '';
      }}
    }}

    _rebuildReportsIndex(false);

    const STOCK_LOOKUP = {{}};
    marketKeys.forEach(mkt => {{
      const d = DB[mkt];
      const cols = d.columns.map(c => c.name);
      const priceIdx = cols.indexOf('현재가');
      const rateIdx = cols.indexOf('오늘등락율(%)');
      const passIdx = cols.indexOf('통과');
      const seqIdx = cols.indexOf('연속이익성장(연간+분기)');
      const sec1Idx = cols.indexOf('섹터1');
      const sec2Idx = cols.indexOf('섹터2');
      const allSheet = d.sheets[0];
      if (!allSheet) return;
      allSheet.rows.forEach(r => {{
        const cd = String(r.v[0] || '');
        if (!cd) return;
        const hasUp = r.t ? Object.values(r.t).some(v => String(v).startsWith('up')) : false;
        const s1 = sec1Idx >= 0 ? String(r.v[sec1Idx] || '').trim() : '';
        const s2 = sec2Idx >= 0 ? String(r.v[sec2Idx] || '').trim() : '';
        STOCK_LOOKUP[cd] = {{
          market: mkt,
          price: priceIdx >= 0 ? r.v[priceIdx] : null,
          rate: rateIdx >= 0 ? r.v[rateIdx] : null,
          passed: passIdx >= 0 ? !!r.v[passIdx] : false,
          seqGrowth: seqIdx >= 0 ? !!r.v[seqIdx] : false,
          hasEstUp: hasUp,
          sector1: s1,
          sector2: s2,
          sector: s2 || s1 || ''
        }};
      }});
    }});

    function getStockSector(code) {{
      const cd = String(code || '').trim();
      if (!cd) return '기타';
      if (STOCK_LOOKUP[cd] && STOCK_LOOKUP[cd].sector) return STOCK_LOOKUP[cd].sector;
      // 우선주(예: 005935 삼성전자우)는 보통주(005930) 섹터 자동 상속
      const baseCd = cd.slice(0, 5) + '0';
      if (STOCK_LOOKUP[baseCd] && STOCK_LOOKUP[baseCd].sector) return STOCK_LOOKUP[baseCd].sector;
      return '기타';
    }}

    const SHEET_LABELS = {{
      "1_전체": "1_전체 (시총순)",
      "2_통과": "2_통과 ★",
      "3_E3반등": "3_E3반등",
      "4_30퍼하락": "4_30%이상하락",
      "5_통과후E3반등": "5_통과+E3반등 ★★",
      "6_연속이익성장(E3및E2)": "6_연속이익성장 ◆",
      "7_예상이익상향": "7_예상이익상향 ▲",
      "8_예상이익하향": "8_예상이익하향 ▼"
    }};

    function initApp() {{
      if (window.innerWidth <= 768) {{
        freezeOn = false;
        const wrap = document.getElementById('tableWrap');
        const btn = document.getElementById('btnFreeze');
        wrap.classList.remove('freeze-on');
        btn.classList.remove('open');
        btn.textContent = '📌 좌측 틀고정 OFF';
      }}
      renderDownloadButtons();
      renderTopDateChip();
      initReportsFilters();
      initFlowControls();

      document.getElementById('searchInput').addEventListener('input', () => {{ currentPage = 1; renderTableBody(); }});
      document.getElementById('sectorSelect').addEventListener('change', () => {{ currentPage = 1; renderTableBody(); }});
      document.getElementById('toneSelect').addEventListener('change', () => {{ currentPage = 1; renderTableBody(); }});

      document.getElementById('repSearchInput').addEventListener('input', renderReportsGrid);
      document.getElementById('repBrokerSelect').addEventListener('change', renderReportsGrid);
      document.getElementById('repChangeSelect').addEventListener('change', () => {{ renderSidebar(); renderReportsGrid(); }});

      document.getElementById('flowSearchInput').addEventListener('input', renderFlowView);
      document.getElementById('flowSideSelect').addEventListener('change', renderFlowView);
      document.getElementById('flowSortSelect').addEventListener('change', renderFlowView);

      document.getElementById('globalSearchInput').addEventListener('keydown', (e) => {{
        if (e.key === 'Enter') handleGlobalSearch(e.target.value);
      }});

      const hasUsMorning = US_DATA && US_DATA.morning && (US_DATA.morning.majorIndices || []).length > 0;
      const hasKrMarket = KR_DATA && ((KR_DATA.sectorStrength || []).length > 0 || (KR_DATA.indices || []).length > 0);
      const hasFlowData = FLOW_DATA && ((FLOW_DATA.dates && FLOW_DATA.dates.length > 0) || (FLOW_DATA.weeks && FLOW_DATA.weeks.length > 0));
      const kstHour = new Date(Date.now() + 9 * 3600 * 1000).getUTCHours();

      // 자동 새로고침 직후 직전 보던 화면·선택 테마 복원
      let restoredAutoState = null;
      try {{
        const rawRest = sessionStorage.getItem('stock_screener_auto_restore_v1');
        if (rawRest) {{
          sessionStorage.removeItem('stock_screener_auto_restore_v1');
          const parsed = JSON.parse(rawRest);
          if (parsed && parsed.state && parsed.state.view && (Date.now() - (parsed.ts || 0)) < 60000) {{
            restoredAutoState = parsed.state;
          }}
        }}
      }} catch (e) {{}}

      isRestoringHistory = true;
      try {{
        if (restoredAutoState) {{
          applyNavState(restoredAutoState);
        }} else if (kstHour >= 9 && hasKrMarket) {{
          selectKrMarketView('THEMEMAP');
        }} else if (hasUsMorning) {{
          selectUsMarketView('MORNING');
        }} else if (hasKrMarket) {{
          selectKrMarketView('THEMEMAP');
        }} else if (hasFlowData) {{
          selectHomeView('DAILY');
        }} else {{
          renderSidebar();
          selectMarket(currentMarket);
        }}
      }} finally {{
        isRestoringHistory = false;
      }}
      pushNavHistory(true);
      loadFullFlowArchive();
      initVisitorCounter();
      initAutoRefreshWatcher();
      if (restoredAutoState && typeof showWlToast === 'function') {{
        setTimeout(() => showWlToast('✅ 최신 데이터로 자동 새로고침 완료'), 300);
      }}
      window.addEventListener('popstate', (e) => {{
        if (e.state && e.state.view) {{
          applyNavState(e.state);
        }}
      }});
    }}

    // ================= 최신 콘텐츠 자동 감지 & 무중단 자동 새로고침 =================
    let _autoRefreshPendingId = '';
    let _lastVersionCheckTs = 0;
    let _lastUserInputTs = 0;
    let _autoReloadInFlight = false;
    let _hotSwapInFlight = false;
    let _pendingVersionObj = null;

    function _isUserBusyForReload() {{
      if (document.querySelector('.wl-modal-backdrop.open')) return true;
      const ae = document.activeElement;
      if (ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA') && (Date.now() - _lastUserInputTs) < 20000) return true;
      return false;
    }}
    function _isUserTyping() {{
      const ae = document.activeElement;
      return !!(ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA') && (Date.now() - _lastUserInputTs) < 8000);
    }}
    function _readReloadGuard() {{
      try {{
        const raw = sessionStorage.getItem('stock_screener_reload_guard_v1');
        if (raw) return JSON.parse(raw);
      }} catch (e) {{}}
      return null;
    }}
    function _executeAutoReload(newBuildId) {{
      if (_autoReloadInFlight) return;
      const now = Date.now();
      const prev = _readReloadGuard();
      let tries = 1;
      if (prev && prev.buildId === newBuildId) {{
        if ((now - (prev.ts || 0)) < 15000) return;
        if ((prev.tries || 0) >= 2) return;
        tries = (prev.tries || 0) + 1;
      }}
      _autoReloadInFlight = true;
      try {{
        sessionStorage.setItem('stock_screener_reload_guard_v1', JSON.stringify({{
          buildId: newBuildId,
          tries,
          ts: now,
        }}));
        sessionStorage.setItem('stock_screener_auto_restore_v1', JSON.stringify({{
          ts: now,
          state: captureNavState(),
        }}));
      }} catch (e) {{}}
      if (typeof showWlToast === 'function') {{
        showWlToast('✨ 새 화면 버전 반영 — 자동 새로고침 중...');
      }}
      setTimeout(() => {{
        try {{
          const u = new URL(window.location.href);
          u.searchParams.set('_v', tries > 1 ? `${{newBuildId}}_${{Date.now()}}` : newBuildId);
          window.location.replace(u.toString());
        }} catch (e) {{
          window.location.reload();
        }}
      }}, 850);
    }}

    function _captureViewScrolls() {{
      const ids = ['krMarketBodyWrap', 'usMarketBodyWrap', 'homeBodyWrap', 'flowBodyWrap', 'semiconBodyWrap', 'sp500EraBodyWrap', 'trendforceBodyWrap', 'reportsGrid', 'indBodyWrap'];
      const map = {{ _winY: window.scrollY || 0 }};
      ids.forEach(id => {{
        const el = document.getElementById(id);
        if (el) map[id] = el.scrollTop || 0;
      }});
      return map;
    }}
    function _restoreViewScrolls(map) {{
      if (!map) return;
      Object.keys(map).forEach(k => {{
        if (k === '_winY') return;
        const el = document.getElementById(k);
        if (el) el.scrollTop = map[k];
      }});
      if (typeof map._winY === 'number' && Math.abs((window.scrollY || 0) - map._winY) > 2) {{
        window.scrollTo(0, map._winY);
      }}
    }}

    async function _hotSwapUpdatedData(v) {{
      if (_hotSwapInFlight || _autoReloadInFlight) return;
      const tasks = [];
      const q = encodeURIComponent(v.buildId || String(Date.now()));
      const addTask = (key, hashField, file, label) => {{
        if (v[hashField] && v[hashField] !== PAGE_VERSIONS[hashField]) {{
          tasks.push({{ key, hashField, file, label, newHash: v[hashField] }});
        }}
      }};
      addTask('kr', 'krHash', 'kr_market.json', '국내장');
      addTask('us', 'usHash', 'us_market.json', '미국장');
      addTask('nh', 'nhHash', 'global_newhighs.json', '미·일 신고가');
      addTask('flow', 'flowHash', 'investor_flow.json', '수급');
      addTask('semicon', 'semiconHash', 'semicon_cycle.json', '반도체·닷컴AI');
      addTask('tf', 'tfHash', 'trendforce_weekly.json', '트렌드포스');
      addTask('re', 'reHash', 'macro_realestate.json', '금리·부동산');
      addTask('usmacro', 'usMacroHash', 'us_macro_indicators.json', '미국 거시지표');
      addTask('kbreg', 'kbRegHash', 'kb_realestate_regions.json', 'KB 아파트 지역');
      addTask('rep', 'repHash', 'hankyung_reports.json', '기업리포트');
      addTask('ind', 'indHash', 'industry_reports.json', '산업리포트');

      if (!tasks.length) {{
        _activeBuildId = v.buildId;
        return;
      }}

      _hotSwapInFlight = true;
      try {{
        const results = await Promise.all(tasks.map(t =>
          fetch(`${{t.file}}?v=${{q}}`, {{ cache: 'no-store' }})
            .then(r => (r.ok ? r.json() : null))
            .catch(() => null)
        ));

        const updatedKeys = new Set();
        const updatedLabels = [];
        let allOk = true;

        tasks.forEach((t, idx) => {{
          const data = results[idx];
          if (!data || typeof data !== 'object') {{
            allOk = false;
            return;
          }}
          if (t.key === 'kr') {{
            KR_DATA = data;
          }} else if (t.key === 'us') {{
            US_DATA = data;
          }} else if (t.key === 'nh') {{
            GLOBAL_NH_DATA = data;
          }} else if (t.key === 'flow') {{
            const prevD0 = (FLOW_DATA && FLOW_DATA.dates && FLOW_DATA.dates[0]) || '';
            const prevW0 = (FLOW_DATA && FLOW_DATA.weeks && FLOW_DATA.weeks[0]) || '';
            const wasLatestD = (!currentFlowKeyByMode.DAILY || currentFlowKeyByMode.DAILY === prevD0);
            const wasLatestW = (!currentFlowKeyByMode.WEEKLY || currentFlowKeyByMode.WEEKLY === prevW0);
            data.byDate = data.byDate || {{}};
            data.byWeek = data.byWeek || {{}};
            data.dates = Object.keys(data.byDate).sort().reverse();
            data.weeks = Object.keys(data.byWeek).sort().reverse();
            FLOW_DATA = data;
            fullFlowArchiveLoaded = true;
            _privateAnnualCacheMap = {{}};
            if (wasLatestD && data.dates.length) currentFlowKeyByMode.DAILY = data.dates[0];
            if (wasLatestW && data.weeks.length) currentFlowKeyByMode.WEEKLY = data.weeks[0];
            currentFlowKey = currentFlowKeyByMode[currentFlowMode] || '';
            if (typeof refreshFlowPeriodSelect === 'function') refreshFlowPeriodSelect();
          }} else if (t.key === 'semicon') {{
            SEMICON_DATA = data;
          }} else if (t.key === 'tf') {{
            TRENDFORCE_DATA = data;
          }} else if (t.key === 're') {{
            REALESTATE_DATA = data;
          }} else if (t.key === 'usmacro') {{
            US_MACRO_DATA = data;
          }} else if (t.key === 'kbreg') {{
            KB_REG_DATA = data;
          }} else if (t.key === 'rep') {{
            REPORTS_DATA = data;
            _rebuildReportsIndex(true);
            if (typeof initReportsFilters === 'function') initReportsFilters();
          }} else if (t.key === 'ind') {{
            INDUSTRY_REPORTS_DATA = data;
            _rebuildIndustryReportsIndex(true);
          }}
          PAGE_VERSIONS[t.hashField] = t.newHash;
          updatedKeys.add(t.key);
          updatedLabels.push(t.label);
        }});

        if (allOk) {{
          _activeBuildId = v.buildId;
          PAGE_VERSIONS.buildId = v.buildId;
          PAGE_VERSIONS.updatedAt = v.updatedAt || PAGE_VERSIONS.updatedAt;
          if (v.pcTs) PAGE_VERSIONS.pcTs = v.pcTs;
          if (v.pcAt) PAGE_VERSIONS.pcAt = v.pcAt;
        }}

        if (updatedKeys.size > 0) {{
          const savedScrolls = _captureViewScrolls();
          const vm = currentViewMode;
          const shouldReRender =
            (vm === 'KR' && updatedKeys.has('kr')) ||
            (vm === 'US' && (updatedKeys.has('us') || updatedKeys.has('nh'))) ||
            (vm === 'FLOW' && updatedKeys.has('flow')) ||
            ((vm === 'SEMICON' || vm === 'ERA') && updatedKeys.has('semicon')) ||
            (vm === 'TRENDFORCE' && updatedKeys.has('tf')) ||
            (vm === 'REALESTATE' && updatedKeys.has('re')) ||
            (vm === 'US_MACRO' && updatedKeys.has('usmacro')) ||
            (vm === 'KB_COMPARE' && updatedKeys.has('kbreg')) ||
            (vm === 'REPORTS' && updatedKeys.has('rep')) ||
            (vm === 'IND_REPORTS' && updatedKeys.has('ind')) ||
            (vm === 'HOME' && (updatedKeys.has('kr') || updatedKeys.has('us') || updatedKeys.has('flow') || updatedKeys.has('rep') || updatedKeys.has('ind')));

          if (shouldReRender) {{
            if (vm === 'KR') renderKrMarketView();
            else if (vm === 'US') renderUsMarketView();
            else if (vm === 'FLOW') renderFlowView();
            else if (vm === 'SEMICON') renderSemiconView();
            else if (vm === 'ERA') renderSp500EraView();
            else if (vm === 'TRENDFORCE') renderTrendforceView();
            else if (vm === 'REALESTATE') renderRealEstateView();
            else if (vm === 'US_MACRO') renderUsMacroView();
            else if (vm === 'KB_COMPARE') renderKbCompareView();
            else if (vm === 'REPORTS') {{
              if (typeof updateReportsHeaderAndBadges === 'function') updateReportsHeaderAndBadges();
              renderReportsGrid();
            }} else if (vm === 'IND_REPORTS') renderIndustryReportsView();
            else if (vm === 'HOME') renderHomeView();
            _restoreViewScrolls(savedScrolls);
          }}
          if (typeof renderSidebar === 'function') renderSidebar();
          if (typeof renderDownloadButtons === 'function') renderDownloadButtons();
          if (typeof renderTfUpdateBanner === 'function') renderTfUpdateBanner();

          if (typeof showWlToast === 'function') {{
            const tm = (v.krAt && updatedKeys.has('kr')) ? ` · ${{String(v.krAt).slice(-5)}}` : '';
            showWlToast(updatedKeys.has('tf')
              ? `🛰️ 트렌드포스 새 리포트 업데이트됨 · 상단 NEW 배너에서 바로 보기`
              : `✨ 최신 ${{updatedLabels.join('·')}} 반영됨${{tm}}`);
          }}
        }}
      }} catch (e) {{
        // 네트워크 일시 오류 시 다음 60초 주기에 자동 재시도
      }} finally {{
        _hotSwapInFlight = false;
      }}
    }}

    function _processVersionUpdate(v) {{
      if (!v || !v.buildId || !_activeBuildId || v.buildId === _activeBuildId) return;
      const uiChanged = Boolean(v.uiHash && PAGE_VERSIONS.uiHash && v.uiHash !== PAGE_VERSIONS.uiHash);
      const scrChanged = Boolean(v.screenerHash && PAGE_VERSIONS.screenerHash && v.screenerHash !== PAGE_VERSIONS.screenerHash);
      const needsFullReload = uiChanged || scrChanged;

      if (needsFullReload) {{
        if (_isUserBusyForReload()) {{
          _autoRefreshPendingId = v.buildId;
          _pendingVersionObj = v;
          if (typeof showWlToast === 'function') {{
            showWlToast('🔄 새 버전 도착 — 입력/창을 닫으면 자동 반영됩니다');
          }}
        }} else {{
          _executeAutoReload(v.buildId);
        }}
        return;
      }}

      // 데이터(JSON)만 갱신된 경우: 페이지 전체 새로고침 없이 백그라운드 무깜박 교체!
      if (_isUserTyping()) {{
        _pendingVersionObj = v;
        return;
      }}
      _hotSwapUpdatedData(v);
    }}

    function checkNewContentVersion(force = false) {{
      if (window.location.protocol !== 'http:' && window.location.protocol !== 'https:') return;
      if (_autoReloadInFlight || _hotSwapInFlight) return;
      if (!force && document.hidden) return;
      const now = Date.now();
      if (!force && (now - _lastVersionCheckTs) < 20000) return;
      _lastVersionCheckTs = now;
      if (_pendingVersionObj) {{
        const pv = _pendingVersionObj;
        const uiOrScr = Boolean((pv.uiHash && pv.uiHash !== PAGE_VERSIONS.uiHash) || (pv.screenerHash && pv.screenerHash !== PAGE_VERSIONS.screenerHash));
        if (uiOrScr ? !_isUserBusyForReload() : !_isUserTyping()) {{
          _pendingVersionObj = null;
          _autoRefreshPendingId = '';
          _processVersionUpdate(pv);
          return;
        }}
      }}
      fetch(`version.json?t=${{now}}`, {{ cache: 'no-store' }})
        .then(r => (r.ok ? r.json() : null))
        .then(v => _processVersionUpdate(v))
        .catch(() => {{}});
    }}
    function initAutoRefreshWatcher() {{
      if (window.location.protocol !== 'http:' && window.location.protocol !== 'https:') return;
      try {{
        const curU = new URL(window.location.href);
        if (curU.searchParams.has('_v')) {{
          curU.searchParams.delete('_v');
          window.history.replaceState(window.history.state, '', curU.pathname + curU.search + curU.hash);
        }}
      }} catch (e) {{}}
      document.addEventListener('input', () => {{ _lastUserInputTs = Date.now(); }}, true);
      setTimeout(() => checkNewContentVersion(true), 4000);
      setInterval(() => checkNewContentVersion(false), 60000);
      setInterval(() => {{
        if (_pendingVersionObj) {{
          const pv = _pendingVersionObj;
          const uiOrScr = Boolean((pv.uiHash && pv.uiHash !== PAGE_VERSIONS.uiHash) || (pv.screenerHash && pv.screenerHash !== PAGE_VERSIONS.screenerHash));
          if (uiOrScr ? !_isUserBusyForReload() : !_isUserTyping()) {{
            _pendingVersionObj = null;
            _autoRefreshPendingId = '';
            _processVersionUpdate(pv);
          }}
        }} else if (_autoRefreshPendingId && !_isUserBusyForReload()) {{
          const bid = _autoRefreshPendingId;
          _autoRefreshPendingId = '';
          _executeAutoReload(bid);
        }}
      }}, 5000);
      document.addEventListener('visibilitychange', () => {{
        if (!document.hidden) checkNewContentVersion(false);
      }});
      window.addEventListener('focus', () => checkNewContentVersion(false));
      window.addEventListener('pageshow', (e) => {{
        if (e && e.persisted) checkNewContentVersion(true);
      }});
    }}

    let VISITOR_STATS = {{ today: null, total: null, views: null }};
    function _renderVisitorStats() {{
      const chip = document.getElementById('topVisitorChip');
      const sb = document.getElementById('sidebarVisitorBox');
      const hasData = (VISITOR_STATS.today !== null || VISITOR_STATS.total !== null);
      if (!hasData) return;
      const tStr = VISITOR_STATS.today !== null ? VISITOR_STATS.today.toLocaleString('ko-KR') : '-';
      const totStr = VISITOR_STATS.total !== null ? VISITOR_STATS.total.toLocaleString('ko-KR') : '-';
      const vStr = VISITOR_STATS.views !== null ? ` · 총 조회 ${{VISITOR_STATS.views.toLocaleString('ko-KR')}}회` : '';
      const tip = `한국시간(KST) 기준 방문자 통계 (같은 브라우저는 하루 1명으로 집계)${{vStr}}`;
      if (chip) {{
        chip.style.display = 'inline-flex';
        chip.textContent = `👀 오늘 ${{tStr}} · 누적 ${{totStr}}`;
        chip.title = tip;
      }}
      if (sb) {{
        sb.style.display = 'flex';
        sb.title = tip;
        sb.innerHTML = `<span>👀 방문자</span><span>오늘 <b>${{tStr}}</b> · 누적 <b>${{totStr}}</b></span>`;
      }}
    }}

    function initVisitorCounter() {{
      const ns = 'rotaerc-stock-screener';
      const nowKst = new Date(Date.now() + 9 * 60 * 60 * 1000);
      const ymd = nowKst.toISOString().slice(0, 10).replace(/-/g, '');
      const dayKey = `day-${{ymd}}`;
      const lsKey = 'stock_screener_visit_day_v1';
      const isLiveHost = (window.location.hostname || '').endsWith('github.io');
      let alreadyCountedToday = false;
      try {{
        alreadyCountedToday = (localStorage.getItem(lsKey) === ymd);
      }} catch (e) {{}}
      const shouldHitVisitor = isLiveHost && !alreadyCountedToday;
      const opVisitor = shouldHitVisitor ? 'hit' : 'get';
      const opViews = isLiveHost ? 'hit' : 'get';

      const fetchCnt = (op, key) =>
        fetch(`https://abacus.jasoncameron.dev/${{op}}/${{ns}}/${{key}}`)
          .then(r => (r.ok ? r.json() : null))
          .then(d => (d && typeof d.value === 'number' && d.value >= 0 ? d.value : null))
          .catch(() => null);

      Promise.all([
        fetchCnt(opVisitor, dayKey),
        fetchCnt(opVisitor, 'total'),
        fetchCnt(opViews, 'views'),
      ]).then(([todayVal, totalVal, viewsVal]) => {{
        if (shouldHitVisitor && (todayVal !== null || totalVal !== null)) {{
          try {{ localStorage.setItem(lsKey, ymd); }} catch (e) {{}}
        }}
        VISITOR_STATS = {{
          today: todayVal !== null ? todayVal : 0,
          total: totalVal !== null ? totalVal : 0,
          views: viewsVal,
        }};
        _renderVisitorStats();
      }});
    }}

    let fullFlowArchiveLoaded = false;
    function loadFullFlowArchive() {{
      if (fullFlowArchiveLoaded || !FLOW_DATA || !FLOW_DATA.hasFullArchive) return;
      if (window.location.protocol !== 'http:' && window.location.protocol !== 'https:') return;
      const ver = encodeURIComponent(FLOW_DATA.updatedAt || String(Date.now()));
      fetch(`investor_flow.json?v=${{ver}}`)
        .then(r => (r.ok ? r.json() : null))
        .then(full => {{
          if (!full || typeof full !== 'object') return;
          if (full.byDate) FLOW_DATA.byDate = Object.assign({{}}, full.byDate, FLOW_DATA.byDate || {{}});
          if (full.byWeek) FLOW_DATA.byWeek = Object.assign({{}}, full.byWeek, FLOW_DATA.byWeek || {{}});
          if (full.marketCaps) FLOW_DATA.marketCaps = Object.assign({{}}, full.marketCaps, FLOW_DATA.marketCaps || {{}});
          if (full.closeDates && full.closeDates.length) FLOW_DATA.closeDates = full.closeDates;
          if (full.dailyCloses) FLOW_DATA.dailyCloses = Object.assign({{}}, full.dailyCloses, FLOW_DATA.dailyCloses || {{}});
          FLOW_DATA.dates = Object.keys(FLOW_DATA.byDate || {{}}).sort().reverse();
          FLOW_DATA.weeks = Object.keys(FLOW_DATA.byWeek || {{}}).sort().reverse();
          FLOW_DATA.totalDays = FLOW_DATA.dates.length;
          FLOW_DATA.totalWeeks = FLOW_DATA.weeks.length;
          FLOW_DATA.hasFullArchive = false;
          fullFlowArchiveLoaded = true;
          refreshFlowPeriodSelect();
          renderSidebar();
          if (currentViewMode === 'HOME') renderHomeView();
          else if (currentViewMode === 'FLOW') renderFlowView();
          else if (currentViewMode === 'REPORTS') renderReportsGrid();
        }})
        .catch(() => {{}});
    }}

    let isRestoringHistory = false;
    let navHistoryBatchDepth = 0;
    let lastPushedStateJson = '';

    function captureNavState() {{
      return {{
        view: currentViewMode,
        market: currentMarket,
        sheetIdx: currentSheetIdx,
        cmpMode: currentCompareMode,
        flowMode: currentFlowMode,
        flowSubTab: currentFlowSubTab,
        privateWindow: currentPrivateWindow,
        flowKey: currentFlowKey,
        flowKeyDaily: currentFlowKeyByMode.DAILY || '',
        flowKeyWeekly: currentFlowKeyByMode.WEEKLY || '',
        flowMarket: currentFlowMarket,
        repViewMode: currentReportViewMode,
        repDate: currentReportDate,
        repChange: document.getElementById('repChangeSelect') ? document.getElementById('repChangeSelect').value : '',
        indDate: currentIndDate,
        semiRange: currentSemiconRange,
        semiOverlay: currentSemiconOverlay,
        usTab: currentUsTab,
        usSector: currentUsSector,
        usEtfPeriod: currentUsEtfPeriod,
        usTmSel: currentUsTmSelectedId,
        usTmSort: currentUsTmStockSort,
        krTab: currentKrTab,
        krMarketMode: currentKrMarketMode,
        krTmSel: currentKrTmSelectedId,
        krTmSort: currentKrTmStockSort,
        krInvMkt: currentKrInvMarket,
        krInvVenue: currentKrInvVenue,
        krInvPreset: currentKrInvPreset,
        krMmMkt: currentKrMmMarket,
        krMmSize: currentKrMmSizeBy,
        krMmSec: currentKrMmSector,
        krNqMode: currentKrNqMode,
        search: document.getElementById('searchInput') ? document.getElementById('searchInput').value : '',
      }};
    }}

    function pushNavHistory(replace = false) {{
      if (isRestoringHistory || navHistoryBatchDepth > 0) return;
      const st = captureNavState();
      const key = JSON.stringify(st);
      if (!replace && key === lastPushedStateJson) return;
      lastPushedStateJson = key;
      const hash = '#' + String(st.view || 'home').toLowerCase();
      try {{
        if (replace) window.history.replaceState(st, '', hash);
        else window.history.pushState(st, '', hash);
      }} catch (e) {{}}
    }}

    function withSingleHistory(fn) {{
      navHistoryBatchDepth += 1;
      try {{
        fn();
      }} finally {{
        navHistoryBatchDepth -= 1;
      }}
      pushNavHistory(false);
    }}

    function applyNavState(st) {{
      if (!st || !st.view) return;
      isRestoringHistory = true;
      try {{
        if (st.flowMode) currentFlowMode = st.flowMode;
        if (st.flowSubTab) currentFlowSubTab = st.flowSubTab;
        if (st.privateWindow && [1, 3, 5].includes(Number(st.privateWindow))) currentPrivateWindow = Number(st.privateWindow);
        if (st.cmpMode && st.cmpMode !== currentCompareMode) {{
          currentCompareMode = st.cmpMode;
          applyScreenerCompareAll(currentCompareMode);
        }}
        if (st.flowKeyDaily !== undefined) currentFlowKeyByMode.DAILY = st.flowKeyDaily || '';
        if (st.flowKeyWeekly !== undefined) currentFlowKeyByMode.WEEKLY = st.flowKeyWeekly || '';
        if (st.flowKey !== undefined) {{
          currentFlowKey = st.flowKey || '';
          currentFlowKeyByMode[currentFlowMode] = currentFlowKey;
        }}
        if (st.flowMarket !== undefined) currentFlowMarket = st.flowMarket || '';
        if (st.repViewMode) currentReportViewMode = st.repViewMode;
        if (st.repDate) {{
          currentReportDate = st.repDate;
          const ds = document.getElementById('repDateSelect');
          if (ds) ds.value = currentReportDate;
          refreshReportBrokers();
          updateReportDateNavButtons();
        }}
        if (st.search !== undefined && document.getElementById('searchInput')) {{
          document.getElementById('searchInput').value = st.search;
        }}

        if (st.semiRange !== undefined) currentSemiconRange = Number(st.semiRange) || 0;
        if (st.semiOverlay) currentSemiconOverlay = st.semiOverlay;
        if (st.usTab) currentUsTab = st.usTab;
        if (st.usSector !== undefined) currentUsSector = st.usSector || '';
        if (st.usEtfPeriod) currentUsEtfPeriod = st.usEtfPeriod;
        if (st.usTmSel !== undefined) currentUsTmSelectedId = st.usTmSel || '';
        if (st.usTmSort) currentUsTmStockSort = st.usTmSort;
        if (st.krTab) currentKrTab = st.krTab;
        if (st.krMarketMode) currentKrMarketMode = st.krMarketMode;
        if (st.krTmSel !== undefined) currentKrTmSelectedId = st.krTmSel || '';
        if (st.krTmSort) currentKrTmStockSort = st.krTmSort;
        if (st.krInvMkt) currentKrInvMarket = st.krInvMkt;
        if (st.krInvVenue) currentKrInvVenue = st.krInvVenue;
        if (st.krInvPreset) currentKrInvPreset = st.krInvPreset;
        if (st.krMmMkt) currentKrMmMarket = st.krMmMkt;
        if (st.krMmSize) currentKrMmSizeBy = st.krMmSize;
        if (st.krMmSec !== undefined) currentKrMmSector = st.krMmSec || '';
        if (st.krNqMode) currentKrNqMode = st.krNqMode;

        if (st.view === 'HOME') {{
          selectHomeView(st.flowMode || 'DAILY');
        }} else if (st.view === 'FLOW') {{
          selectFlowView(st.flowMode || 'DAILY', st.flowSubTab || 'ALL');
          setFlowMarket(st.flowMarket || '');
        }} else if (st.view === 'SEMICON') {{
          selectSemiconView();
        }} else if (st.view === 'ERA') {{
          selectSp500EraView();
        }} else if (st.view === 'TRENDFORCE') {{
          selectTrendforceView();
        }} else if (st.view === 'REALESTATE') {{
          selectRealEstateView();
        }} else if (st.view === 'US_MACRO') {{
          selectUsMacroView();
        }} else if (st.view === 'KB_COMPARE') {{
          selectKbCompareView();
        }} else if (st.view === 'US') {{
          selectUsMarketView(st.usTab || 'MORNING');
        }} else if (st.view === 'KR') {{
          selectKrMarketView(st.krTab || 'BRIEFING');
        }} else if (st.view === 'REPORTS') {{
          selectReportsView('', st.repChange || '', st.repViewMode || 'SHEET');
        }} else if (st.view === 'IND_REPORTS') {{
          selectIndustryReportsView(st.indDate || currentIndDate);
        }} else {{
          currentSheetIdx = typeof st.sheetIdx === 'number' ? st.sheetIdx : 0;
          selectMarket(st.market || currentMarket);
        }}
        lastPushedStateJson = JSON.stringify(captureNavState());
      }} finally {{
        isRestoringHistory = false;
      }}
    }}

    function toggleSidebar() {{
      if (window.innerWidth <= 768) {{
        document.body.classList.toggle('mobile-nav-open');
      }} else {{
        document.body.classList.toggle('sidebar-collapsed');
      }}
    }}

    function closeMobileNav() {{
      document.body.classList.remove('mobile-nav-open');
    }}

    function renderTopDateChip() {{
      const d = DB[currentMarket] || DB[marketKeys[0]];
      const dtStr = (d && d.updatedAt) ? d.updatedAt : (REPORTS_DATA.date || '');
      document.getElementById('topDateChip').textContent = `🕒 ${{dtStr}}`;
    }}

    function handleGlobalSearch(rawQuery) {{
      const q = String(rawQuery || '').trim();
      if (!q) return;
      const ql = q.toLowerCase();
      // 현재 시장에 매칭되면 현재 시장, 아니면 다른 시장에서 검색
      const checkMkt = (mkt) => {{
        const d = DB[mkt];
        if (!d || !d.sheets[0]) return false;
        return d.sheets[0].rows.some(r =>
          String(r.v[0] || '').toLowerCase().includes(ql) ||
          String(r.v[1] || '').toLowerCase().includes(ql)
        );
      }};
      let targetMkt = checkMkt(currentMarket) ? currentMarket : marketKeys.find(m => checkMkt(m));
      if (targetMkt) {{
        selectMarket(targetMkt);
        currentSheetIdx = 0;
        renderSheetTabs();
        document.getElementById('searchInput').value = q;
        document.getElementById('sectorSelect').value = '';
        document.getElementById('toneSelect').value = '';
        currentPage = 1;
        renderTable();
      }} else {{
        selectReportsView();
        document.getElementById('repSearchInput').value = q;
        renderReportsGrid();
      }}
    }}

    function getAllStoredReportsList() {{
      const merged = [];
      REPORT_DATES.forEach(dt => {{
        (REPORTS_BY_DATE[dt] || []).forEach(r => merged.push(r));
      }});
      return merged;
    }}

    function getActiveReportsList() {{
      if (currentReportDate === 'ALL') {{
        return getAllStoredReportsList();
      }}
      return REPORTS_BY_DATE[currentReportDate] || REPORTS_DATA.reports || [];
    }}

    function initReportsFilters() {{
      const dateSel = document.getElementById('repDateSelect');
      const totalAll = REPORT_DATES.reduce((acc, dt) => acc + (REPORTS_BY_DATE[dt] || []).length, 0);
      const dateOpts = REPORT_DATES.map((dt, i) => {{
        const cnt = (REPORTS_BY_DATE[dt] || []).length;
        const tag = i === 0 ? ' · 최신' : '';
        return `<option value="${{dt}}">📅 ${{dt}} (${{cnt}}건)${{tag}}</option>`;
      }}).join('');
      const allOpt = REPORT_DATES.length > 1
        ? `<option value="ALL">🗂️ 전체 보관기간 (최근 ${{REPORT_DATES.length}}일 · ${{totalAll}}건)</option>`
        : '';
      dateSel.innerHTML = dateOpts + allOpt;
      if (currentReportDate) dateSel.value = currentReportDate;
      refreshReportBrokers();
      updateReportDateNavButtons();
    }}

    function refreshReportBrokers() {{
      const reps = getActiveReportsList();
      const brokers = Array.from(new Set(reps.map(r => r.broker).filter(Boolean))).sort();
      const sel = document.getElementById('repBrokerSelect');
      const prev = sel.value;
      sel.innerHTML = `<option value="">전체 증권사 (${{brokers.length}})</option>` +
        brokers.map(b => `<option value="${{escapeHtml(b)}}">${{escapeHtml(b)}}</option>`).join('');
      if (brokers.includes(prev)) sel.value = prev;
    }}

    function updateReportDateNavButtons() {{
      const btnPrev = document.getElementById('btnPrevRepDate');
      const btnNext = document.getElementById('btnNextRepDate');
      if (!btnPrev || !btnNext) return;
      if (currentReportDate === 'ALL' || REPORT_DATES.length <= 1) {{
        btnPrev.disabled = true;
        btnNext.disabled = true;
        return;
      }}
      const idx = REPORT_DATES.indexOf(currentReportDate);
      btnPrev.disabled = (idx < 0 || idx >= REPORT_DATES.length - 1);
      btnNext.disabled = (idx <= 0);
    }}

    function stepReportDate(delta) {{
      if (currentReportDate === 'ALL') return;
      const idx = REPORT_DATES.indexOf(currentReportDate);
      const nextIdx = idx + delta;
      if (nextIdx >= 0 && nextIdx < REPORT_DATES.length) {{
        currentReportDate = REPORT_DATES[nextIdx];
        document.getElementById('repDateSelect').value = currentReportDate;
        onReportDateChange();
      }}
    }}

    function onReportDateChange() {{
      currentReportDate = document.getElementById('repDateSelect').value || REPORT_DATES[0] || '';
      highlightReportCode = '';
      refreshReportBrokers();
      updateReportDateNavButtons();
      if (currentViewMode === 'REPORTS') {{
        updateReportsHeaderAndBadges();
        renderSidebar();
        renderReportsGrid();
        pushNavHistory();
      }}
    }}

    function onPageSizeChange() {{
      pageSize = parseInt(document.getElementById('pageSizeSelect').value, 10) || 0;
      currentPage = 1;
      renderTableBody();
    }}

    function goToPage(p) {{
      if (p < 1) p = 1;
      if (p > totalPages) p = totalPages;
      currentPage = p;
      renderTableBody();
      document.getElementById('tableWrap').scrollTop = 0;
    }}

    const TF_SEEN_STORAGE_KEY = 'tf_last_seen_key_v1';

    function _getTfUpdateInfo() {{
      const tf = TRENDFORCE_DATA || {{}};
      const radars = tf.weeklyRadar || [];
      const spots = tf.weeklySpotReports || [];
      const ress = tf.researchReports || [];
      const r0 = radars[0] || null;
      const s0 = spots[0] || null;
      const p0 = ress[0] || null;
      const latestDate = tf.latestDate || (r0 && r0.date) || (p0 && p0.date) || (s0 && s0.date) || '';
      const key = [latestDate, (r0 && r0.url) || '', (s0 && s0.url) || '', (p0 && p0.url) || ''].join('|');
      let seenKey = '';
      try {{ seenKey = localStorage.getItem(TF_SEEN_STORAGE_KEY) || ''; }} catch (e) {{}}
      const hasData = Boolean(r0 || s0 || p0);
      const hasNew = hasData && Boolean(key) && (seenKey !== key);

      // 가장 최신 항목(날짜 비교, 동률 시 Weekly Radar 우선) 제목 선정
      const cands = [];
      if (r0) cands.push({{ date: r0.date || '', prio: 3, kind: `Weekly Radar ${{r0.issue || ''}}`.trim(), title: r0.titleKo || r0.titleEn || '' }});
      if (s0) cands.push({{ date: s0.date || '', prio: 2, kind: '주간 메모리 현물 시황', title: s0.titleKo || s0.titleEn || '' }});
      if (p0) cands.push({{ date: p0.date || '', prio: 1, kind: `반도체 리서치 (${{p0.category || '반도체'}})`, title: p0.titleKo || p0.titleEn || '' }});
      cands.sort((a, b) => (b.date.localeCompare(a.date) || (b.prio - a.prio)));
      const top = cands[0] || {{ date: latestDate, kind: '트렌드포스 주간 리포트', title: '' }};
      const shortDate = (top.date || latestDate) ? String(top.date || latestDate).slice(5).replace('-', '/') : '';
      return {{
        hasNew,
        key,
        latestDate: top.date || latestDate,
        shortDate,
        kind: top.kind,
        headline: top.title,
        totalCount: radars.length + spots.length + ress.length,
      }};
    }}

    function _markTfUpdateSeen() {{
      const info = _getTfUpdateInfo();
      if (info.key) {{
        try {{ localStorage.setItem(TF_SEEN_STORAGE_KEY, info.key); }} catch (e) {{}}
      }}
    }}

    function dismissTfUpdateBanner(ev) {{
      if (ev) ev.stopPropagation();
      _markTfUpdateSeen();
      renderTfUpdateBanner();
      renderDownloadButtons();
      renderSidebar();
    }}

    function renderTfUpdateBanner() {{
      const el = document.getElementById('tfUpdateBanner');
      if (!el) return;
      const info = _getTfUpdateInfo();
      if (!info.hasNew || currentViewMode === 'TRENDFORCE') {{
        el.style.display = 'none';
        el.innerHTML = '';
        return;
      }}
      el.style.display = 'flex';
      el.innerHTML = `
        <div class="tf-upd-banner-left">
          <span class="tf-new-tag">NEW</span>
          <span style="font-size:12px; font-weight:800; color:#15803d; white-space:nowrap;">🛰️ 트렌드포스 업데이트 (${{escapeHtml(info.shortDate || info.latestDate)}} · ${{escapeHtml(info.kind)}})</span>
          <span class="tf-upd-banner-title">${{escapeHtml(info.headline)}}</span>
        </div>
        <div class="tf-upd-banner-actions">
          <span class="tf-upd-go">바로 보기 →</span>
          <button type="button" class="tf-upd-dismiss" onclick="dismissTfUpdateBanner(event)" title="알림 닫기">×</button>
        </div>
      `;
    }}

    function _buildWorkerStatusPillHtml() {{
      const pcTs = Number((PAGE_VERSIONS && PAGE_VERSIONS.pcTs) || 0);
      const pcAt = (PAGE_VERSIONS && PAGE_VERSIONS.pcAt) ? String(PAGE_VERSIONS.pcAt) : '';
      if (!pcTs) return '';
      const kst = new Date(Date.now() + 9 * 3600 * 1000);
      const dow = kst.getUTCDay(); // 0=Sun, 6=Sat
      const hm = kst.getUTCHours() * 60 + kst.getUTCMinutes();
      const inMarket = (dow >= 1 && dow <= 5 && hm >= 8 * 60 + 15 && hm <= 20 * 60 + 5);
      const ageMin = Math.max(0, Math.floor((Date.now() / 1000 - pcTs) / 60));
      const shortAt = pcAt ? pcAt.slice(5) : '-';
      if (inMarket && ageMin >= 20) {{
        const ageTxt = ageMin >= 60 ? `${{Math.floor(ageMin / 60)}}시간 ${{ageMin % 60}}분` : `${{ageMin}}분`;
        return `<button class="worker-pill warn" id="workerStatusPill" onclick="openGhUpdateModal()" title="삼성 노트북 마지막 업데이트: ${{escapeHtml(pcAt)}} (${{ageTxt}} 전) · GitHub Actions 백업 가동 중 · 클릭하여 수동 업데이트">⚠️ 워커 중단<span class="worker-pill-dt"> (${{escapeHtml(shortAt)}})</span></button>`;
      }}
      if (inMarket) {{
        return `<button class="worker-pill ok" id="workerStatusPill" onclick="openGhUpdateModal()" title="삼성 노트북 24시간 워커 정상 가동 중 · 마지막 PC 갱신: ${{escapeHtml(pcAt)}}">🟢 워커 정상</button>`;
      }}
      return `<button class="worker-pill idle" id="workerStatusPill" onclick="openGhUpdateModal()" title="장외 대기 중 · 삼성 노트북 마지막 PC 갱신: ${{escapeHtml(pcAt)}}">💻 워커 대기</button>`;
    }}

    function renderDownloadButtons() {{
      const box = document.getElementById('dlActions');
      const wlCnt = WATCHLIST.length;
      const tfInfo = _getTfUpdateInfo();
      const tfNewBtn = (tfInfo.hasNew && currentViewMode !== 'TRENDFORCE')
        ? `<button class="tf-top-new-btn" id="tfTopNewBtn" onclick="selectTrendforceView()" title="트렌드포스 새 리포트 (${{escapeHtml(tfInfo.shortDate)}}): ${{escapeHtml(tfInfo.headline)}}">🛰️ 트렌드포스 NEW</button>`
        : '';
      const workerPill = _buildWorkerStatusPillHtml();
      const updBtn = `<button class="gh-upd-btn" id="ghUpdateTopBtn" onclick="openGhUpdateModal()" title="폰/PC에서 GitHub Actions 즉시 업데이트 실행">🔄 업데이트</button>`;
      const wlBtn = `<button class="wl-top-btn ${{wlCnt > 0 ? 'has-items' : ''}}" id="wlTopBtn" onclick="openWatchlistModal()" title="종목 옆 ☆을 눌러 모아둔 뒤 영웅문4 [0130] 관심종목 가져오기 파일로 다운로드">⭐ 영웅문 (<span id="wlTopCnt">${{wlCnt}}</span>)</button>`;
      box.innerHTML = workerPill + tfNewBtn + updBtn + wlBtn;
    }}

    function renderSidebar() {{
      const nav = document.getElementById('sidebarNav');
      const reps = getActiveReportsList();
      const repUp = reps.filter(r => r.target_change === '상향').length;
      const repNew = reps.filter(r => r.target_change === '신규').length;
      const repDown = reps.filter(r => r.target_change === '하향').length;
      const curRepChg = document.getElementById('repChangeSelect') ? document.getElementById('repChangeSelect').value : '';

      const curD = DB[currentMarket] || DB[marketKeys[0]];
      const curSheetName = (curD && curD.sheets[currentSheetIdx]) ? curD.sheets[currentSheetIdx].name : '';
      const sheetCountOf = (name) => {{
        const s = curD ? curD.sheets.find(x => x.name === name) : null;
        return s ? s.count : 0;
      }};

      const isScr = (currentViewMode === 'SCREENER');
      const isRep = (currentViewMode === 'REPORTS');

      const mktItems = marketKeys.map(m => {{
        const icon = m === 'KOSPI' ? '📊' : '🚀';
        const label = m === 'KOSPI' ? '코스피' : (m === 'KOSDAQ' ? '코스닥' : m);
        const active = (isScr && currentMarket === m) ? 'active' : '';
        return `<button class="nav-item ${{active}}" onclick="selectMarketAndSheet('${{m}}', '1_전체')">
          <span class="nav-item-left"><span>${{icon}}</span><span>${{label}}</span></span>
        </button>`;
      }}).join('');

      const dlLinks = marketKeys.map(m => {{
        const d = DB[m];
        return `<a class="nav-item" href="${{d.downloadFile}}" download="${{d.filename}}">
          <span class="nav-item-left"><span>📥</span><span>${{m}} 엑셀(.xlsx)</span></span>
        </a>`;
      }}).join('');

      const kstHourNav = new Date(Date.now() + 9 * 3600 * 1000).getUTCHours();
      const isKrHomeTime = (kstHourNav >= 9);
      const indNavList = IND_BY_DATE[currentIndDate] || (IND_DATES.length ? IND_BY_DATE[IND_DATES[0]] : []) || [];
      const indCoreNavCnt = indNavList.filter(r => r.importanceGrade === 'CORE').length;
      nav.innerHTML = `
        <div class="nav-section">
          <div class="nav-section-title">미국 시장</div>
          <button class="nav-item ${{currentViewMode === 'US' ? 'active' : ''}}" onclick="selectUsMarketView('MORNING')">
            <span class="nav-item-left"><span>🌅</span><span>미국 모닝 브리핑</span></span>
            ${{!isKrHomeTime ? '<span class="nav-badge" style="background:#dbeafe; color:#1d4ed8;">HOME</span>' : ''}}
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">국내 시장</div>
          <button class="nav-item ${{currentViewMode === 'KR' ? 'active' : ''}}" onclick="selectKrMarketView()">
            <span class="nav-item-left"><span>🇰🇷</span><span>국내 브리핑</span></span>
            ${{isKrHomeTime ? '<span class="nav-badge" style="background:#dbeafe; color:#1d4ed8;">HOME</span>' : ''}}
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">수급 동향 (키움)</div>
          <button class="nav-item ${{currentViewMode === 'HOME' ? 'active' : ''}}" onclick="selectHomeView(currentFlowMode)">
            <span class="nav-item-left"><span>🧠</span><span>수급 브리핑</span></span>
          </button>
          <button class="nav-item ${{currentViewMode === 'FLOW' ? 'active' : ''}}" onclick="selectFlowView(currentFlowMode || 'DAILY', currentFlowSubTab || 'ALL')">
            <span class="nav-item-left"><span>🏦</span><span>일간·주간·사모 수급</span></span>
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">기업 리포트</div>
          <button class="nav-item ${{isRep && currentReportViewMode === 'SHEET' && !curRepChg ? 'active' : ''}}" onclick="selectReportsView('', '', 'SHEET')">
            <span class="nav-item-left"><span>📋</span><span>리포트 장표</span></span>
            <span class="nav-badge">${{reps.length}}</span>
          </button>
          <button class="nav-item ${{isRep && currentReportViewMode === 'CARDS' && !curRepChg ? 'active' : ''}}" onclick="selectReportsView('', '', 'CARDS')">
            <span class="nav-item-left"><span>📰</span><span>오늘의 리포트</span></span>
            <span class="nav-badge">${{reps.length}}</span>
          </button>
          <button class="nav-item ${{isRep && curRepChg === '상향' ? 'active' : ''}}" onclick="selectReportsView('', '상향')">
            <span class="nav-item-left"><span>📈</span><span>목표가 상향</span></span>
            <span class="nav-badge up">${{repUp}}</span>
          </button>
          <button class="nav-item ${{isRep && curRepChg === '신규' ? 'active' : ''}}" onclick="selectReportsView('', '신규')">
            <span class="nav-item-left"><span>✨</span><span>신규 커버리지</span></span>
            <span class="nav-badge new">${{repNew}}</span>
          </button>
          <button class="nav-item ${{isRep && curRepChg === '하향' ? 'active' : ''}}" onclick="selectReportsView('', '하향')">
            <span class="nav-item-left"><span>📉</span><span>목표가 하향</span></span>
            <span class="nav-badge down">${{repDown}}</span>
          </button>
          <button class="nav-item ${{currentViewMode === 'IND_REPORTS' ? 'active' : ''}}" onclick="selectIndustryReportsView()">
            <span class="nav-item-left"><span>🏭</span><span>산업 리포트</span></span>
            <span class="nav-badge ${{indCoreNavCnt > 0 ? 'up' : ''}}">${{indNavList.length}}</span>
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">한국 스크리너</div>
          ${{mktItems}}
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">반도체 · 매크로 사이클</div>
          <button class="nav-item ${{currentViewMode === 'SEMICON' ? 'active' : ''}}" onclick="selectSemiconView()">
            <span class="nav-item-left"><span>🔄</span><span>반도체 재고순환</span></span>
          </button>
          <button class="nav-item ${{currentViewMode === 'ERA' ? 'active' : ''}}" onclick="selectSp500EraView()">
            <span class="nav-item-left"><span>📈</span><span>닷컴 vs AI (8년 비교)</span></span>
          </button>
          <button class="nav-item ${{currentViewMode === 'TRENDFORCE' ? 'active' : ''}}" onclick="selectTrendforceView()">
            <span class="nav-item-left"><span>📊</span><span>트렌드포스 주간 리포트</span></span>
            ${{(() => {{
              const ti = _getTfUpdateInfo();
              return ti.hasNew
                ? `<span class="nav-badge tf-new">NEW</span>`
                : `<span class="nav-badge">${{ti.totalCount}}</span>`;
            }})()}}
          </button>
          <button class="nav-item ${{currentViewMode === 'US_MACRO' ? 'active' : ''}}" onclick="selectUsMacroView()">
            <span class="nav-item-left"><span>🇺🇸</span><span>미국 거시지표 (CPI·고용)</span></span>
            <span class="nav-badge">10대</span>
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">부동산 (KB 아파트)</div>
          <button class="nav-item ${{currentViewMode === 'KB_COMPARE' ? 'active' : ''}}" onclick="selectKbCompareView()">
            <span class="nav-item-left"><span>🏘️</span><span>KB 아파트 지역 비교</span></span>
            <span class="nav-badge">18지역</span>
          </button>
          <button class="nav-item ${{currentViewMode === 'REALESTATE' ? 'active' : ''}}" onclick="selectRealEstateView()">
            <span class="nav-item-left"><span>🏠</span><span>미 금리 · 한국 부동산</span></span>
            <span class="nav-badge">95~</span>
          </button>
        </div>
        <div class="nav-divider"></div>
        <div class="nav-section">
          <div class="nav-section-title">다운로드 · 원문</div>
          <button class="nav-item" onclick="closeMobileNav(); openGhUpdateModal();">
            <span class="nav-item-left"><span>🔄</span><span>즉시 업데이트 실행</span></span>
          </button>
          ${{dlLinks}}
          <a class="nav-item" href="https://consensus.hankyung.com/analysis/list?skinType=business" target="_blank">
            <span class="nav-item-left"><span>🌐</span><span>한경 컨센서스</span></span>
          </a>
          <a class="nav-item" href="https://stock.naver.com/research/company" target="_blank">
            <span class="nav-item-left"><span>💚</span><span>네이버 리서치</span></span>
          </a>
        </div>
      `;
      _renderVisitorStats();
    }}

    function selectMarketAndSheet(mkt, sheetName) {{
      closeMobileNav();
      withSingleHistory(() => {{
        selectMarket(mkt);
        if (sheetName) selectSheetByName(sheetName);
      }});
    }}

    function setScreenerVisibility(showScreener) {{
      if (typeof hideFloatingTips === 'function') hideFloatingTips();
      const showRep = (!showScreener && currentViewMode === 'REPORTS');
      const showIndRep = (!showScreener && currentViewMode === 'IND_REPORTS');
      const showFlow = (!showScreener && currentViewMode === 'FLOW');
      const showHome = (!showScreener && currentViewMode === 'HOME');
      const showSemi = (!showScreener && currentViewMode === 'SEMICON');
      const showEra = (!showScreener && currentViewMode === 'ERA');
      const showTf = (!showScreener && currentViewMode === 'TRENDFORCE');
      const showRe = (!showScreener && currentViewMode === 'REALESTATE');
      const showUm = (!showScreener && currentViewMode === 'US_MACRO');
      const showKb = (!showScreener && currentViewMode === 'KB_COMPARE');
      const showUs = (!showScreener && currentViewMode === 'US');
      const showKr = (!showScreener && currentViewMode === 'KR');
      document.getElementById('sheetTabs').style.display = showScreener ? 'flex' : 'none';
      document.getElementById('screenerControls').style.display = showScreener ? 'flex' : 'none';
      document.getElementById('tableWrap').style.display = showScreener ? 'block' : 'none';
      document.getElementById('paginationBar').style.display = showScreener ? 'flex' : 'none';
      document.getElementById('reportsView').classList.toggle('active', showRep);
      const irv = document.getElementById('industryReportsView');
      if (irv) irv.classList.toggle('active', showIndRep);
      const fv = document.getElementById('flowView');
      if (fv) fv.classList.toggle('active', showFlow);
      const hv = document.getElementById('homeView');
      if (hv) hv.classList.toggle('active', showHome);
      const sv = document.getElementById('semiconView');
      if (sv) sv.classList.toggle('active', showSemi);
      const ev = document.getElementById('sp500EraView');
      if (ev) ev.classList.toggle('active', showEra);
      const tfv = document.getElementById('trendforceView');
      if (tfv) tfv.classList.toggle('active', showTf);
      const rev = document.getElementById('realEstateView');
      if (rev) rev.classList.toggle('active', showRe);
      const umv = document.getElementById('usMacroView');
      if (umv) umv.classList.toggle('active', showUm);
      const kbv = document.getElementById('kbCompareView');
      if (kbv) kbv.classList.toggle('active', showKb);
      const uv = document.getElementById('usMarketView');
      if (uv) uv.classList.toggle('active', showUs);
      const kv = document.getElementById('krMarketView');
      if (kv) kv.classList.toggle('active', showKr);
      if (typeof renderTfUpdateBanner === 'function') renderTfUpdateBanner();
      if (typeof renderDownloadButtons === 'function') renderDownloadButtons();
    }}

    // ================= 미국 모닝 브리핑 · 거래대금 · 모멘텀 · 섹터 자금 흐름 =================
    let currentUsTab = 'MORNING'; // 'MORNING' | 'THEMEMAP' | 'NEWHIGH' | 'VOLUME' | 'SURGE' | 'SECTOR'
    let currentNhMarket = 'us'; // 'us' | 'jp'
    let currentNhType = 'high52'; // 'high52' | 'ath'
    let currentNhDate = ''; // '' = latest
    let currentNhSector = '';
    let currentNhSort = 'valTraded';
    let currentNhQuery = '';
    let currentNhStrongOnly = false;
    let currentNhExcludeIpo = false;
    let currentUsSector = '';
    let currentUsEtfPeriod = '1D'; // '1D' | '5D' | '1M'
    let currentUsSsFilter = 'ALL'; // 'ALL' | 'UP' | 'DN'
    let currentUsSsSort = 'ABS'; // 'ABS' | 'DESC' | 'ASC' | 'NAME'
    let currentUsSsPeriod = '1D'; // '1D' | '5D'
    let currentUsSsQuery = '';

    function _usSsLevelClass(v) {{
      if (v === null || v === undefined || isNaN(Number(v))) return 'lvl-flat';
      const n = Number(v);
      if (n >= 6.0) return 'lvl-u4';
      if (n >= 3.5) return 'lvl-u3';
      if (n >= 1.8) return 'lvl-u2';
      if (n >= 0.5) return 'lvl-u1';
      if (n > 0) return 'lvl-u0';
      if (n === 0) return 'lvl-flat';
      if (n > -0.5) return 'lvl-d0';
      if (n > -1.8) return 'lvl-d1';
      if (n > -3.5) return 'lvl-d2';
      if (n > -6.0) return 'lvl-d3';
      return 'lvl-d4';
    }}

    function setUsSsFilter(f) {{ currentUsSsFilter = f || 'ALL'; renderUsSectorStrengthBoard(); }}
    function setUsSsPeriod(p) {{ currentUsSsPeriod = p || '1D'; renderUsSectorStrengthBoard(); }}
    function setUsSsSort(s) {{ currentUsSsSort = s || 'ABS'; renderUsSectorStrengthBoard(); }}
    function setUsSsQuery(q) {{ currentUsSsQuery = q || ''; renderUsSectorStrengthBoard(); }}

    function _findKrCodeByName(name) {{
      if (!name) return null;
      try {{
        const target = String(name).trim().replace(/\\s+/g, '');
        const markets = (typeof DB !== 'undefined' && DB) ? Object.keys(DB) : [];
        for (const mk of markets) {{
          const sheets = (DB[mk] && DB[mk].sheets) ? DB[mk].sheets : [];
          for (const sh of sheets) {{
            for (const row of (sh.rows || [])) {{
              const nm = String(row['종목명'] || '').trim().replace(/\\s+/g, '');
              const cd = String(row['종목코드'] || '').trim();
              if (nm === target && /^\\d{{6}}$/.test(cd)) return cd;
            }}
          }}
        }}
        if (typeof FLOW_DATA !== 'undefined' && FLOW_DATA && FLOW_DATA.byDate) {{
          const latestDay = (FLOW_DATA.dates || [])[0];
          const dayObj = latestDay ? FLOW_DATA.byDate[latestDay] : null;
          if (dayObj) {{
            for (const inv of Object.keys(dayObj)) {{
              const invObj = dayObj[inv];
              if (!invObj || typeof invObj !== 'object') continue;
              for (const side of ['buy', 'sell']) {{
                for (const it of (invObj[side] || [])) {{
                  if (String(it.name || '').trim().replace(/\\s+/g, '') === target && it.code) return it.code;
                }}
              }}
            }}
          }}
        }}
      }} catch (e) {{
        return null;
      }}
      return null;
    }}

    function openUsThemeModal(themeId) {{
      const list = ((US_DATA && US_DATA.morning && US_DATA.morning.sectorStrength) || []);
      const item = list.find(x => x.id === themeId);
      if (!item) return;
      const modal = document.getElementById('usThemeModal');
      const titleEl = document.getElementById('usThemeModalTitle');
      const bodyEl = document.getElementById('usThemeModalBody');
      if (!modal || !titleEl || !bodyEl) return;

      titleEl.innerHTML = `
        <span>${{item.icon || '📊'}} ${{escapeHtml(item.name)}}</span>
        <span class="usm-pop-chg ${{item.avgChg1d > 0 ? 'up' : (item.avgChg1d < 0 ? 'dn' : 'flat')}}">1일 ${{_usFmtPct(item.avgChg1d)}}</span>
        <span style="font-size:12px; color:#64748b; font-weight:700;">5일 <b class="${{_usPctCls(item.avgChg5d)}}">${{_usFmtPct(item.avgChg5d)}}</b></span>
      `;

      const krItems = (item.krStockList && item.krStockList.length)
        ? item.krStockList
        : String(item.krStocks || '').split('·').map(s => ({{ name: s.trim(), code: '' }})).filter(x => x.name);
      const krHtml = krItems.length ? `
        <div class="usm-kr-box">
          <div class="usm-kr-title">🇰🇷 한국 증시 연동 · 국내 대표 관련주 (클릭 시 네이버 증권 바로가기)</div>
          <div class="usm-kr-chips">
            ${{krItems.map(kObj => {{
              const kn = kObj.name;
              const cleanName = kn.replace(/\\(.*?\\)/g, '').trim();
              const cd = kObj.code || _findKrCodeByName(cleanName);
              const href = cd
                ? `https://stock.naver.com/domestic/stock/${{cd}}/price`
                : `https://stock.naver.com/search?q=${{encodeURIComponent(cleanName)}}`;
              const liveAttr = cd ? `data-live-code="${{cd}}" data-live-name="${{escapeHtml(kn)}}"` : '';
              return `<a class="usm-kr-chip" href="${{href}}" target="_blank" rel="noopener noreferrer" ${{liveAttr}}>${{escapeHtml(kn)}} ↗</a>`;
            }}).join('')}}
          </div>
        </div>
      ` : '';

      const rowsHtml = (item.stocks || []).map((s, idx) => {{
        const c1 = s.chg1d;
        const chgCls = (c1 > 0) ? 'up' : ((c1 < 0) ? 'dn' : 'flat');
        const krNewsUrl = `https://news.google.com/search?q=${{encodeURIComponent((s.nameKo || s.symbol) + ' ' + s.symbol + ' 주가')}}&hl=ko&gl=KR&ceid=KR:ko`;
        const stockNewsHtml = (s.news && s.news.title) ? `
          <div class="usm-pop-news">
            <span style="flex-shrink:0;">📰</span>
            <a class="usm-pop-nlink" href="${{escapeHtml(s.news.link)}}" target="_blank" rel="noopener noreferrer">
              ${{escapeHtml(s.news.title)}}
              <span style="color:#64748b; font-weight:700; margin-left:5px;">(${{escapeHtml(s.news.press || '뉴스')}}${{s.news.pubKst ? ' · ' + escapeHtml(s.news.pubKst) : ''}})</span>
            </a>
          </div>
        ` : '';
        return `
          <div class="usm-pop-stock">
            <div class="usm-pop-top">
              <div class="usm-pop-name-wrap">
                <span style="font-size:11px; color:#94a3b8; font-weight:900;">${{idx + 1}}</span>
                <a class="usm-pop-sym" href="https://www.tradingview.com/symbols/${{s.symbol}}/" target="_blank" rel="noopener noreferrer">${{s.symbol}}</a>
                <span class="usm-pop-ko">${{escapeHtml(s.nameKo || '')}}</span>
                ${{s.engName && s.engName !== s.symbol ? `<span class="usm-pop-eng">${{escapeHtml(s.engName)}}</span>` : ''}}
              </div>
              <div class="usm-pop-metrics">
                <span style="font-size:13px; font-weight:800; color:#0f172a;">$${{s.price ? Number(s.price).toFixed(2) : '-'}}</span>
                <span class="usm-pop-chg ${{chgCls}}">${{_usFmtPct(c1)}}</span>
              </div>
            </div>
            <div style="display:flex; gap:10px; font-size:11px; color:#64748b; font-weight:700; flex-wrap:wrap;">
              <span>5일 <b class="${{_usPctCls(s.chg5d)}}">${{_usFmtPct(s.chg5d)}}</b></span>
              ${{s.dollarVolB ? `<span>거래대금 <b style="color:#334155;">$${{Number(s.dollarVolB).toFixed(2)}}B</b></span>` : ''}}
            </div>
            ${{s.desc ? `<div class="usm-pop-desc">📌 ${{escapeHtml(s.desc)}}</div>` : ''}}
            ${{stockNewsHtml}}
            <div class="usm-pop-actions">
              <a class="usm-pop-act" href="${{krNewsUrl}}" target="_blank" rel="noopener noreferrer">🇰🇷 한국어 뉴스 ↗</a>
              <a class="usm-pop-act" href="https://www.tradingview.com/symbols/${{s.symbol}}/" target="_blank" rel="noopener noreferrer">📈 TradingView 차트 ↗</a>
              <a class="usm-pop-act" href="https://finance.yahoo.com/quote/${{s.symbol}}/" target="_blank" rel="noopener noreferrer">📊 Yahoo Finance ↗</a>
            </div>
          </div>
        `;
      }}).join('');

      const tNews = item.news || [];
      const themeNewsHtml = tNews.length ? `
        <div style="margin-top:14px;">
          <div style="font-size:12.5px; font-weight:900; color:#0f172a; margin-bottom:7px;">📰 [${{escapeHtml(item.name)}}] 최근 한국어 주요 뉴스</div>
          <div class="usm-news-list">
            ${{tNews.map(n => `
              <a class="usm-news-item" style="padding:8px 10px;" href="${{escapeHtml(n.link)}}" target="_blank" rel="noopener noreferrer">
                <div style="min-width:0; flex:1;">
                  <div class="usm-news-title" style="font-size:12.5px;">${{escapeHtml(n.title)}}</div>
                  <div class="usm-news-meta">
                    <span class="usm-press-badge">${{escapeHtml(n.press)}}</span>
                    <span>${{escapeHtml(n.pubKst || '')}}</span>
                  </div>
                </div>
                <span style="color:#94a3b8; font-size:13px; font-weight:800; flex-shrink:0;">↗</span>
              </a>
            `).join('')}}
          </div>
        </div>
      ` : '';

      bodyEl.innerHTML = `
        ${{krHtml}}
        <div style="font-size:12.5px; font-weight:900; color:#0f172a; margin-bottom:8px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:4px;">
          <span>🇺🇸 미국 테마 구성 종목 (${{(item.stocks || []).length}}종목 · 상승 ${{item.upCount || 0}} / 하락 ${{item.downCount || 0}})</span>
          <span style="font-size:11px; color:#64748b; font-weight:600;">상승률 높은 순 정렬</span>
        </div>
        <div class="usm-mini-list" style="gap:8px;">${{rowsHtml}}</div>
        ${{themeNewsHtml}}
      `;
      modal.classList.add('open');
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    function closeUsThemeModal() {{
      const modal = document.getElementById('usThemeModal');
      if (modal) modal.classList.remove('open');
      const lq = document.getElementById('liveQuoteBox');
      if (lq) lq.style.display = 'none';
    }}

    // ================= GitHub Actions 원클릭 수동 업데이트 (브라우저 localStorage PAT) =================
    const GH_OWNER = 'rotaerc';
    const GH_REPO = 'Stock-Screener';
    const GH_WORKFLOW = 'main.yml';
    const GH_TOKEN_STORAGE_KEY = 'stock_screener_gh_pat_v1';
    let _ghPollTimer = null;
    let _ghTriggerStartedAt = 0;
    let _ghLastRun = null;
    let _ghStatusMsg = '';
    let _ghStatusType = ''; // '' | 'run' | 'ok' | 'err'
    let _ghEditingToken = false;

    function _getGhToken() {{
      try {{ return (localStorage.getItem(GH_TOKEN_STORAGE_KEY) || '').trim(); }} catch (e) {{ return ''; }}
    }}

    function saveGhToken() {{
      const inp = document.getElementById('ghTokenInput');
      if (!inp) return;
      const val = inp.value.trim();
      if (!val) {{
        _ghStatusType = 'err';
        _ghStatusMsg = '토큰을 입력한 뒤 저장을 눌러주세요.';
        renderGhUpdateModal();
        return;
      }}
      try {{
        localStorage.setItem(GH_TOKEN_STORAGE_KEY, val);
        _ghEditingToken = false;
        _ghStatusType = 'ok';
        _ghStatusMsg = '✅ 토큰이 이 기기 브라우저에 안전하게 저장되었습니다. 이제 위 버튼을 눌러 바로 업데이트할 수 있습니다.';
      }} catch (e) {{
        _ghStatusType = 'err';
        _ghStatusMsg = '브라우저 저장소(localStorage)에 저장할 수 없습니다 (시크릿 모드 여부 확인).';
      }}
      renderGhUpdateModal();
    }}

    function clearGhToken() {{
      try {{ localStorage.removeItem(GH_TOKEN_STORAGE_KEY); }} catch (e) {{}}
      _ghEditingToken = false;
      _ghStatusType = '';
      _ghStatusMsg = '저장된 토큰을 삭제했습니다.';
      renderGhUpdateModal();
    }}

    function _fmtKstShort(isoStr) {{
      if (!isoStr) return '-';
      try {{
        const d = new Date(isoStr);
        const kst = new Date(d.getTime() + 9 * 3600 * 1000);
        const mm = String(kst.getUTCMonth() + 1).padStart(2, '0');
        const dd = String(kst.getUTCDate()).padStart(2, '0');
        const hh = String(kst.getUTCHours()).padStart(2, '0');
        const mi = String(kst.getUTCMinutes()).padStart(2, '0');
        return `${{mm}}/${{dd}} ${{hh}}:${{mi}} KST`;
      }} catch (e) {{
        return isoStr;
      }}
    }}

    async function fetchGhLatestRun() {{
      const tok = _getGhToken();
      const hdrs = {{ 'Accept': 'application/vnd.github+json' }};
      if (tok) hdrs['Authorization'] = `Bearer ${{tok}}`;
      try {{
        const res = await fetch(
          `https://api.github.com/repos/${{GH_OWNER}}/${{GH_REPO}}/actions/workflows/${{GH_WORKFLOW}}/runs?per_page=1&_t=${{Date.now()}}`,
          {{ headers: hdrs }}
        );
        if (!res.ok) return null;
        const j = await res.json();
        const run = (j.workflow_runs || [])[0] || null;
        _ghLastRun = run;
        if (run && _ghTriggerStartedAt > 0) {{
          const createdMs = new Date(run.created_at).getTime();
          if (createdMs >= _ghTriggerStartedAt - 15000) {{
            if (run.status === 'completed') {{
              clearInterval(_ghPollTimer);
              _ghPollTimer = null;
              _ghTriggerStartedAt = 0;
              if (run.conclusion === 'success') {{
                _ghStatusType = 'ok';
                if (_ghLastTriggeredVal && _ghLastTriggeredVal.includes('수급')) {{
                  _ghStatusMsg = `📡 [수급 브리핑] 실행 신호를 내 PC로 전달했습니다! 내 PC가 켜져 있으면 1~2분 안에 키움 API로 수집 완료 후 웹페이지가 자동 새로고침됩니다.`;
                }} else {{
                  _ghStatusMsg = `🎉 업데이트 실행 완료! (GitHub Pages 반영까지 약 20~30초 후 자동 새로고침됩니다.)`;
                }}
              }} else {{
                _ghStatusType = 'err';
                _ghStatusMsg = `⚠️ 워크플로가 '${{run.conclusion || '실패'}}' 상태로 종료되었습니다. 아래 로그 링크에서 확인해 주세요.`;
              }}
            }} else {{
              const sec = Math.max(0, Math.round((Date.now() - createdMs) / 1000));
              const stKo = run.status === 'in_progress' ? '실행 중' : '대기 중';
              _ghStatusType = 'run';
              _ghStatusMsg = `⚙️ GitHub Actions ${{stKo}}... (${{sec}}초 경과 · 완료되면 자동 표시됩니다)`;
            }}
          }}
        }}
        renderGhUpdateModal();
        return run;
      }} catch (e) {{
        return null;
      }}
    }}

    let _ghLastTriggeredVal = '';
    async function triggerGhWorkflow(modeVal, label) {{
      const tok = _getGhToken();
      if (!tok) {{
        _ghEditingToken = true;
        _ghStatusType = 'err';
        _ghStatusMsg = '먼저 아래에 GitHub 무료 토큰을 1회 입력·저장해 주세요. (토큰 없이 실행하려면 하단 GitHub Actions 바로가기를 눌러주세요.)';
        renderGhUpdateModal();
        return;
      }}
      _ghLastTriggeredVal = String(modeVal || '');
      _ghStatusType = 'run';
      _ghStatusMsg = `🚀 [${{label}}] 업데이트 요청을 GitHub에 전송하는 중...`;
      renderGhUpdateModal();
      try {{
        const res = await fetch(
          `https://api.github.com/repos/${{GH_OWNER}}/${{GH_REPO}}/actions/workflows/${{GH_WORKFLOW}}/dispatches`,
          {{
            method: 'POST',
            headers: {{
              'Authorization': `Bearer ${{tok}}`,
              'Accept': 'application/vnd.github+json',
              'Content-Type': 'application/json',
              'X-GitHub-Api-Version': '2022-11-28',
            }},
            body: JSON.stringify({{ ref: 'main', inputs: {{ mode: modeVal }} }}),
          }}
        );
        if (res.status === 204 || res.ok) {{
          _ghTriggerStartedAt = Date.now();
          _ghStatusType = 'run';
          _ghStatusMsg = `✅ [${{label}}] 실행 요청 완료! GitHub 서버 시작 대기 중... (5초마다 자동 확인)`;
          renderGhUpdateModal();
          if (_ghPollTimer) clearInterval(_ghPollTimer);
          setTimeout(fetchGhLatestRun, 3500);
          _ghPollTimer = setInterval(fetchGhLatestRun, 5000);
        }} else {{
          let detail = '';
          try {{ const j = await res.json(); detail = j.message || ''; }} catch (e) {{}}
          _ghStatusType = 'err';
          if (res.status === 401) {{
            _ghStatusMsg = `❌ 토큰 인증 실패 (401). 토큰이 만료되었거나 잘못 복사되었습니다. 토큰을 다시 저장해 주세요.`;
          }} else if (res.status === 403 || res.status === 404) {{
            _ghStatusMsg = `❌ 권한 부족 (${{res.status}}). 토큰 발급 시 '${{GH_REPO}}' 저장소의 Actions: Read and write 권한이 선택되었는지 확인해 주세요. ${{detail}}`;
          }} else {{
            _ghStatusMsg = `❌ 요청 실패 (HTTP ${{res.status}}): ${{detail}}`;
          }}
          renderGhUpdateModal();
        }}
      }} catch (e) {{
        _ghStatusType = 'err';
        _ghStatusMsg = `❌ 네트워크 오류로 요청하지 못했습니다. 인터넷 연결을 확인해 주세요.`;
        renderGhUpdateModal();
      }}
    }}

    function renderGhUpdateModal() {{
      const body = document.getElementById('ghUpdateModalBody');
      if (!body) return;
      const tok = _getGhToken();
      const hasTok = !!tok;
      const maskedTok = hasTok ? (tok.slice(0, 10) + '••••' + tok.slice(-4)) : '';
      const isRunning = (_ghStatusType === 'run');

      const modes = [
        {{ val: '미국 시장만 (30초)', icon: '🌅', title: '미국 모닝 브리핑', sub: '지수·매크로·48테마·뉴스 (약 30초)' }},
        {{ val: '국내 브리핑만 (30초)', icon: '🇰🇷', title: '국내 브리핑', sub: '테마맵·투자자 동향·NXT·43테마 (약 30초)' }},
        {{ val: '수급 브리핑만 (PC 자동실행)', icon: '🏦', title: '수급 브리핑', sub: '키움 외인·연기금·사모 (내 PC 자동실행)' }},
        {{ val: '리포트만 (1~2분)', icon: '📰', title: '기업 리포트만', sub: '한경·네이버 최신 리포트 (약 1~2분)' }},
        {{ val: '스크리너만 (13분)', icon: '📊', title: '한국 스크리너만', sub: '코스피·코스닥 200 (약 13분)' }},
        {{ val: '전체 (리포트+스크리너+미국)', icon: '🚀', title: '전체 업데이트', sub: '미국 + 국내 브리핑 + 리포트 + 스크리너' }},
      ];

      let lastRunHtml = '';
      if (_ghLastRun) {{
        const r = _ghLastRun;
        const stBadge = r.status === 'completed'
          ? (r.conclusion === 'success' ? '🟢 성공' : `🔴 ${{r.conclusion || '실패'}}`)
          : (r.status === 'in_progress' ? '🔵 실행 중' : '🟡 대기 중');
        lastRunHtml = `
          <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; font-size:11.5px; color:#475569; margin-bottom:10px; padding:7px 10px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; flex-wrap:wrap;">
            <span>최근 실행: <b>${{stBadge}}</b> (${{_fmtKstShort(r.updated_at || r.created_at)}})</span>
            <a href="${{escapeHtml(r.html_url)}}" target="_blank" rel="noopener noreferrer" style="color:#1d4ed8; font-weight:800; text-decoration:none;">실행 로그 ↗</a>
          </div>
        `;
      }}

      const statusHtml = _ghStatusMsg ? `
        <div class="gh-status-box ${{_ghStatusType}}">
          <div>${{escapeHtml(_ghStatusMsg)}}</div>
          ${{_ghStatusType === 'ok' && _ghLastRun && _ghLastRun.status === 'completed' ? `<button class="pe-pill-btn active" style="margin-top:8px;" onclick="window.location.reload(true)">🔄 최신 화면 새로고침</button>` : ''}}
        </div>
      ` : '';

      const tokenBoxHtml = (hasTok && !_ghEditingToken) ? `
        <div class="gh-token-box" style="display:flex; align-items:center; justify-content:space-between; gap:8px; flex-wrap:wrap; background:#f0fdf4; border-color:#bbf7d0;">
          <span style="font-weight:800; color:#166534;">🔑 이 기기에 토큰 저장됨 <code style="font-weight:600; font-size:11px;">${{escapeHtml(maskedTok)}}</code></span>
          <div style="display:flex; gap:6px;">
            <button class="usm-link-btn" onclick="_ghEditingToken=true; renderGhUpdateModal();">변경</button>
            <button class="usm-link-btn" style="color:#dc2626;" onclick="clearGhToken()">삭제</button>
          </div>
        </div>
      ` : `
        <div class="gh-token-box">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; flex-wrap:wrap;">
            <b style="color:#0f172a;">🔑 GitHub 무료 토큰 1회 저장 (내 기기 전용)</b>
            <a href="https://github.com/settings/personal-access-tokens/new" target="_blank" rel="noopener noreferrer" style="color:#1d4ed8; font-weight:800; text-decoration:none; font-size:11.5px;">토큰 발급 페이지 열기 ↗</a>
          </div>
          <div class="gh-token-row">
            <input type="password" id="ghTokenInput" class="gh-token-input" placeholder="github_pat_... 붙여넣기" autocomplete="off" />
            <button class="pe-pill-btn active" onclick="saveGhToken()">저장</button>
          </div>
          <ol class="gh-guide-ol">
            <li>위 <b>토큰 발급 페이지</b>에서 이름 입력 (예: <code>stock-update</code>) · 만료기간 <code>1년</code> 등 선택</li>
            <li><b>Repository access</b> → <code>Only select repositories</code> → <b>Stock-Screener</b> 선택</li>
            <li><b>Permissions → Repository permissions → Actions</b> 를 <b>Read and write</b> 로 선택 후 <b>Generate token</b> → 복사해서 위에 붙여넣기</li>
          </ol>
          <div style="margin-top:6px; font-size:11px; color:#64748b;">🔒 토큰은 내 폰/PC 브라우저(<code>localStorage</code>)에만 저장되며 코드나 서버에는 저장되지 않습니다.</div>
        </div>
      `;

      body.innerHTML = `
        <div style="font-size:12px; color:#475569; margin-bottom:10px; line-height:1.5;">
          GitHub 자동 스케줄이 지연될 때 원하는 항목을 누르면 즉시 업데이트가 시작됩니다.
        </div>
        <div class="gh-upd-grid">
          ${{modes.map(m => `
            <button class="gh-run-card" ${{isRunning ? 'disabled' : ''}} onclick="triggerGhWorkflow('${{m.val}}', '${{m.title}}')">
              <span class="gh-run-card-title">${{m.icon}} ${{m.title}}</span>
              <span class="gh-run-card-sub">${{m.sub}}</span>
            </button>
          `).join('')}}
        </div>
        ${{statusHtml}}
        ${{lastRunHtml}}
        ${{tokenBoxHtml}}
        <div style="margin-top:11px; display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap; font-size:11.5px;">
          <a href="https://github.com/${{GH_OWNER}}/${{GH_REPO}}/actions/workflows/${{GH_WORKFLOW}}" target="_blank" rel="noopener noreferrer" style="color:#475569; font-weight:700; text-decoration:none;">🔗 토큰 없이 GitHub Actions 직접 열기 ↗</a>
          <button class="usm-link-btn" onclick="fetchGhLatestRun()">상태 새로고침</button>
        </div>
      `;
    }}

    function openGhUpdateModal() {{
      const modal = document.getElementById('ghUpdateModal');
      if (!modal) return;
      _ghEditingToken = false;
      renderGhUpdateModal();
      modal.classList.add('open');
      fetchGhLatestRun();
    }}

    function closeGhUpdateModal() {{
      const modal = document.getElementById('ghUpdateModal');
      if (modal) modal.classList.remove('open');
      if (_ghPollTimer) {{
        clearInterval(_ghPollTimer);
        _ghPollTimer = null;
      }}
    }}

    document.addEventListener('keydown', (e) => {{
      if (e.key === 'Escape') {{
        closeUsThemeModal();
        closeGhUpdateModal();
      }}
    }});

    function renderUsSectorStrengthBoard() {{
      const host = document.getElementById('usmSectorStrengthBody');
      if (!host) return;
      const all = ((US_DATA && US_DATA.morning && US_DATA.morning.sectorStrength) || []);
      if (!all.length) {{
        host.innerHTML = `<div style="padding:18px; text-align:center; color:#94a3b8; font-size:13px;">섹터 강도 데이터가 없습니다.</div>`;
        return;
      }}
      const fld = currentUsSsPeriod === '5D' ? 'avgChg5d' : 'avgChg1d';
      const upAll = all.filter(x => (Number(x[fld]) || 0) > 0).length;
      const dnAll = all.filter(x => (Number(x[fld]) || 0) < 0).length;

      const q = (currentUsSsQuery || '').trim().toLowerCase();
      let list = all.filter(x => {{
        const v = Number(x[fld]) || 0;
        if (currentUsSsFilter === 'UP' && v <= 0) return false;
        if (currentUsSsFilter === 'DN' && v >= 0) return false;
        if (q) {{
          const hay = `${{x.name}} ${{x.krStocks || ''}} ${{(x.stocks || []).map(s => s.symbol + ' ' + s.nameKo).join(' ')}}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }}
        return true;
      }});

      list.sort((a, b) => {{
        const va = Number(a[fld]) || 0;
        const vb = Number(b[fld]) || 0;
        if (currentUsSsSort === 'DESC') return vb - va;
        if (currentUsSsSort === 'ASC') return va - vb;
        if (currentUsSsSort === 'NAME') return String(a.name).localeCompare(String(b.name), 'ko');
        return Math.abs(vb) - Math.abs(va);
      }});

      const toolbarHtml = `
        <div class="usm-ss-toolbar">
          <div class="usm-ss-filters">
            <button class="usm-ss-pill ${{currentUsSsFilter === 'ALL' ? 'active-all' : ''}}" onclick="setUsSsFilter('ALL')">전체 ${{all.length}}</button>
            <button class="usm-ss-pill up ${{currentUsSsFilter === 'UP' ? 'active-up' : ''}}" onclick="setUsSsFilter('UP')">▲ 상승 ${{upAll}}</button>
            <button class="usm-ss-pill dn ${{currentUsSsFilter === 'DN' ? 'active-dn' : ''}}" onclick="setUsSsFilter('DN')">▼ 하락 ${{dnAll}}</button>
            <div class="flow-mode-group" style="margin-left:2px;">
              <button class="flow-mode-btn ${{currentUsSsPeriod === '1D' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setUsSsPeriod('1D')">1일</button>
              <button class="flow-mode-btn ${{currentUsSsPeriod === '5D' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setUsSsPeriod('5D')">5일</button>
            </div>
          </div>
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
            <input type="text" class="search-input" style="width:155px; padding:4px 9px; font-size:12px;" placeholder="🔍 테마·한국종목 검색" value="${{escapeHtml(currentUsSsQuery)}}" oninput="setUsSsQuery(this.value)" />
            <select class="select-box" style="padding:4px 8px; font-size:12px; font-weight:700;" onchange="setUsSsSort(this.value)">
              <option value="ABS" ${{currentUsSsSort === 'ABS' ? 'selected' : ''}}>등락폭 큰 순</option>
              <option value="DESC" ${{currentUsSsSort === 'DESC' ? 'selected' : ''}}>상승률 높은 순</option>
              <option value="ASC" ${{currentUsSsSort === 'ASC' ? 'selected' : ''}}>하락률 큰 순</option>
              <option value="NAME" ${{currentUsSsSort === 'NAME' ? 'selected' : ''}}>가나다 순</option>
            </select>
          </div>
        </div>
      `;

      const gridHtml = list.length ? `
        <div class="usm-ss-grid">
          ${{list.map(x => {{
            const v = x[fld];
            const lvl = _usSsLevelClass(v);
            return `<div class="usm-ss-tile ${{lvl}}" onclick="openUsThemeModal('${{x.id}}')" title="${{escapeHtml(x.name)}} · 한국 관련주: ${{escapeHtml(x.krStocks || '-')}}">
              <div class="usm-ss-tname"><span>${{x.icon || '📊'}}</span><span>${{escapeHtml(x.name)}}</span></div>
              <div class="usm-ss-tpct">${{_usFmtPct(v)}}</div>
              <div class="usm-ss-tcnt">${{x.count}}종목 ›</div>
            </div>`;
          }}).join('')}}
        </div>
      ` : `<div style="padding:22px; text-align:center; color:#94a3b8; font-size:13px;">검색 조건에 맞는 테마 섹터가 없습니다.</div>`;

      host.innerHTML = toolbarHtml + gridHtml;
    }}

    function populateUsSectorSelect() {{
      const sel = document.getElementById('usSectorSelect');
      if (!sel || !US_DATA) return;
      const secs = [{{ k: 'SEMICON', lbl: '반도체 (SMH)' }}].concat(
        (US_DATA.sectorFlows || []).map(x => ({{ k: x.sector, lbl: x.sectorKo || x.sector }}))
      );
      sel.innerHTML = `<option value="">전체 섹터</option>` + secs.map(s => `<option value="${{escapeHtml(s.k)}}">${{escapeHtml(s.lbl)}}</option>`).join('');
      sel.value = currentUsSector;
    }}

    function selectUsMarketView(tab = null) {{
      closeMobileNav();
      currentViewMode = 'US';
      if (tab) currentUsTab = tab;
      setScreenerVisibility(false);
      populateUsSectorSelect();
      updateUsControlButtons();
      renderSidebar();
      renderUsMarketView();
      pushNavHistory();
    }}

    function setUsTab(tab) {{
      currentUsTab = tab || 'MORNING';
      const sortSel = document.getElementById('usSortSelect');
      if (sortSel) {{
        if (currentUsTab === 'SURGE') sortSel.value = 'rvol';
        else if (currentUsTab === 'VOLUME') sortSel.value = 'dollarVol';
      }}
      updateUsControlButtons();
      renderSidebar();
      renderUsMarketView();
      pushNavHistory();
    }}

    function setUsSector(sec, scrollToList = false) {{
      currentUsSector = (currentUsSector === sec && sec !== '') ? '' : (sec || '');
      const sel = document.getElementById('usSectorSelect');
      if (sel) sel.value = currentUsSector;
      renderUsMarketView();
      if (scrollToList && currentUsSector) {{
        const tblCard = document.getElementById('usStockTableCard');
        if (tblCard) tblCard.scrollIntoView({{ behavior: 'smooth', block: 'nearest' }});
      }}
    }}

    function setUsEtfPeriod(p) {{
      currentUsEtfPeriod = p || '1D';
      updateUsControlButtons();
      renderUsMarketView();
    }}

    function updateUsControlButtons() {{
      const bM = document.getElementById('btnUsTabMorning');
      const bTM = document.getElementById('btnUsTabThemeMap');
      const bNH = document.getElementById('btnUsTabNewHigh');
      const bV = document.getElementById('btnUsTabVol');
      const bS = document.getElementById('btnUsTabSurge');
      const bSec = document.getElementById('btnUsTabSector');
      if (bM) bM.classList.toggle('active', currentUsTab === 'MORNING');
      if (bTM) bTM.classList.toggle('active', currentUsTab === 'THEMEMAP');
      if (bNH) bNH.classList.toggle('active', currentUsTab === 'NEWHIGH');
      if (bV) bV.classList.toggle('active', currentUsTab === 'VOLUME');
      if (bS) bS.classList.toggle('active', currentUsTab === 'SURGE');
      if (bSec) bSec.classList.toggle('active', currentUsTab === 'SECTOR');
      const hideTableCtrl = (currentUsTab === 'MORNING' || currentUsTab === 'THEMEMAP' || currentUsTab === 'NEWHIGH');
      ['usSectorSelect', 'usSearchInput', 'usSortSelect', 'usEtfPeriodWrap'].forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.style.display = hideTableCtrl ? 'none' : '';
      }});
      const e1 = document.getElementById('btnUsEtf1D');
      const e5 = document.getElementById('btnUsEtf5D');
      const em = document.getElementById('btnUsEtf1M');
      if (e1) e1.classList.toggle('active', currentUsEtfPeriod === '1D');
      if (e5) e5.classList.toggle('active', currentUsEtfPeriod === '5D');
      if (em) em.classList.toggle('active', currentUsEtfPeriod === '1M');
    }}

    function _usFmtPct(v) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      return `${{n > 0 ? '+' : ''}}${{n.toFixed(2)}}%`;
    }}

    function _usPctCls(v) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '';
      return Number(v) > 0 ? 'pct-up' : (Number(v) < 0 ? 'pct-down' : '');
    }}

    function _usFmtMacroPrice(m) {{
      if (m.price === null || m.price === undefined) return '-';
      const p = Number(m.price);
      if (m.symbol === 'KRW=X') return `${{p.toLocaleString('ko-KR', {{ maximumFractionDigits: 1 }})}}원`;
      if (m.unit === '%' || m.symbol === '^TNX' || m.symbol === 'US02Y') return `${{p.toFixed(2)}}%`;
      if (m.symbol === 'BTC-USD') return `$${{Math.round(p).toLocaleString('en-US')}}`;
      if (m.unit === '$') return `$${{p.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}`;
      return p.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
    }}

    function _usFmtMacroChg(m) {{
      if (m.chgMode === 'bp' && m.absChg !== null && m.absChg !== undefined) {{
        const bp = Math.round(Number(m.absChg) * 100);
        return `${{bp > 0 ? '+' : ''}}${{bp}}bp (${{_usFmtPct(m.chg1d)}})`;
      }}
      if (m.chgMode === 'krw' && m.absChg !== null && m.absChg !== undefined) {{
        const d = Number(m.absChg);
        return `${{d > 0 ? '+' : ''}}${{d.toFixed(1)}}원 (${{_usFmtPct(m.chg1d)}})`;
      }}
      if (m.chgMode === 'pt' && m.absChg !== null && m.absChg !== undefined) {{
        const d = Number(m.absChg);
        return `${{d > 0 ? '+' : ''}}${{d.toFixed(2)}} (${{_usFmtPct(m.chg1d)}})`;
      }}
      return _usFmtPct(m.chg1d);
    }}

    function renderUsMorningView(ud, wrap) {{
      const m = ud.morning || {{}};
      const majors = m.majorIndices || [];
      const macros = m.macroIndicators || [];
      const fg = m.fearGreed || null;
      const bigTech = m.bigTech || [];
      const news = m.news || [];
      const bullets = m.bullets || [];
      const etfs = [...(ud.sectorEtfs || [])].sort((a, b) => (Number(b.chg1d) || -999) - (Number(a.chg1d) || -999));
      const topVolStocks = (ud.stocks || []).slice(0, 6);

      document.getElementById('pageTitle').textContent = '🌅 미국 증시 모닝 브리핑';
      document.getElementById('pageSubtitle').textContent = '뉴욕 5대 지수 마감 · 채권·환율·원자재·VIX · CNN 공포탐욕 지수 · 빅테크/반도체 · 밤사이 주요 뉴스 (매일 장 마감 후 자동 갱신)';
      const _nhUs52 = (GLOBAL_NH_DATA && GLOBAL_NH_DATA.us && GLOBAL_NH_DATA.us.high52Count) || 0;
      const _nhJp52 = (GLOBAL_NH_DATA && GLOBAL_NH_DATA.jp && GLOBAL_NH_DATA.jp.high52Count) || 0;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 미국 거래일: ${{ud.tradeDate || '-'}}</span>
        <span class="meta-pill">🕒 업데이트: ${{ud.updatedAt || '-'}}</span>
        ${{m.regimeKo ? `<span class="meta-pill ${{m.regime === 'BULL' || m.regime === 'MILD_UP' ? 'up' : (m.regime === 'BEAR' || m.regime === 'MILD_DN' ? 'down' : '')}}">${{escapeHtml(m.regimeKo)}}</span>` : ''}}
        ${{fg ? `<span class="meta-pill">🧭 공포·탐욕 ${{Math.round(fg.score)}}점 (${{escapeHtml(fg.ratingKo)}})</span>` : ''}}
        ${{(_nhUs52 || _nhJp52) ? `<span class="meta-pill clickable" onclick="setUsTab('NEWHIGH')" style="background:#fef3c7; color:#92400e; border-color:#fcd34d;">🏆 신고가 미 ${{_nhUs52}} · 일 ${{_nhJp52}}</span>` : ''}}
      `;

      if (!majors.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🌅 미국 모닝 브리핑 데이터가 아직 수집되지 않았습니다</h3><p><code>python us_market.py</code> 실행 시 지수·거시지표·CNN 공포탐욕·뉴스가 자동 반영됩니다.</p></div>`;
        return;
      }}

      // 1) 모닝 브리핑 히어로 요약 카드
      const regCls = (m.regime === 'BULL' || m.regime === 'MILD_UP') ? 'bull' : ((m.regime === 'BEAR' || m.regime === 'MILD_DN') ? 'bear' : 'neu');
      const krCls = m.krImpact === 'POS' ? 'kr-pos' : (m.krImpact === 'NEG' ? 'kr-neg' : 'neu');
      const tagClsMap = {{ '지수 마감': '', '한국장 영향': 'kr', '거시·심리': 'mac', '섹터·주도주': 'sec' }};
      const heroHtml = `
        <div class="usm-hero">
          <div class="usm-hero-head">
            <div class="usm-hero-title">🌅 ${{escapeHtml(ud.tradeDate || '')}} 뉴욕증시 마감 핵심 브리핑</div>
            <div class="usm-hero-pills">
              <span class="usm-pill ${{regCls}}">📈 ${{escapeHtml(m.regimeKo || '마감 요약')}}</span>
              <span class="usm-pill ${{krCls}}">🇰🇷 ${{escapeHtml(m.krImpactKo || '한국장 중립')}}</span>
              <span class="usm-pill neu" style="cursor:pointer;" onclick="const el=document.getElementById('usmSectorStrengthCard'); if(el) el.scrollIntoView({{behavior:'smooth', block:'start'}});">🧱 섹터 강도 보드 (${{(m.sectorStrength || []).length}}) ↓</span>
            </div>
          </div>
          <div class="usm-bullets">
            ${{bullets.map(b => `
              <div class="usm-bullet">
                <span class="usm-btag ${{tagClsMap[b.tag] || ''}}">${{escapeHtml(b.tag || '요약')}}</span>
                <span>${{escapeHtml(b.text || '')}}</span>
              </div>
            `).join('')}}
          </div>
        </div>
      `;

      // 2) 미국 5대 주요 지수 마감 카드 (PC 5열 / 모바일 2열 + 반도체 풀폭)
      const idxHtml = `
        <div>
          <div class="usm-sec-title">
            <span>📊 미국 주요 지수 마감 시황</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">카드 클릭 → TradingView 차트</span>
          </div>
          <div class="usm-idx-grid">
            ${{majors.map((x, idx) => {{
              const c = x.chg1d;
              const dirCls = (c > 0) ? 'up' : ((c < 0) ? 'dn' : '');
              const absTxt = (x.absChg !== null && x.absChg !== undefined)
                ? `${{Number(x.absChg) > 0 ? '+' : ''}}${{Number(x.absChg).toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}`
                : '';
              const priceTxt = (x.price !== null && x.price !== undefined)
                ? Number(x.price).toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})
                : '-';
              const mobSpan = (idx === majors.length - 1 && majors.length % 2 === 1) ? 'span-mob' : '';
              return `<a class="usm-idx-card ${{dirCls}} ${{mobSpan}}" href="https://www.tradingview.com/symbols/${{encodeURIComponent(x.tvSymbol || x.symbol)}}/" target="_blank">
                <div class="usm-idx-name">
                  <span>${{escapeHtml(x.label)}}</span>
                  <span style="font-size:10.5px; color:#64748b; font-weight:700;">${{escapeHtml(x.symbol.replace('^',''))}}</span>
                </div>
                <div class="usm-idx-val">${{priceTxt}}</div>
                <div class="usm-idx-chg ${{_usPctCls(c)}}">
                  <span>${{_usFmtPct(c)}}</span>
                  <span style="font-size:11.5px; opacity:0.85;">${{absTxt}}</span>
                </div>
                <div class="usm-idx-meta">
                  <span>5일 <b class="${{_usPctCls(x.chg5d)}}">${{_usFmtPct(x.chg5d)}}</b></span>
                  <span>1개월 <b class="${{_usPctCls(x.chg1m)}}">${{_usFmtPct(x.chg1m)}}</b></span>
                </div>
              </a>`;
            }}).join('')}}
          </div>
        </div>
      `;

      // 3) 핵심 시장·거시 지표 8종 + CNN 공포·탐욕 지수 게이지
      const fgScore = fg ? Math.max(0, Math.min(100, Number(fg.score))) : null;
      const fgColor = fgScore === null ? '#64748b' : (fgScore < 25 ? '#dc2626' : (fgScore < 45 ? '#ea580c' : (fgScore <= 55 ? '#475569' : (fgScore < 75 ? '#16a34a' : '#15803d'))));
      const fgBg = fgScore === null ? '#f1f5f9' : (fgScore < 25 ? '#fee2e2' : (fgScore < 45 ? '#ffedd5' : (fgScore <= 55 ? '#f1f5f9' : (fgScore < 75 ? '#dcfce7' : '#bbf7d0'))));
      const fgHtml = fg ? `
        <div class="usm-card">
          <div class="usm-fg-wrap">
            <div>
              <div class="usm-sec-title" style="margin-bottom:8px;">
                <span>🧭 CNN 공포·탐욕 지수</span>
                <a href="https://edition.cnn.com/markets/fear-and-greed" target="_blank" style="font-size:11px; color:#2563eb; text-decoration:none; font-weight:700;">CNN 원문 ↗</a>
              </div>
              <div class="usm-fg-score-row">
                <div class="usm-fg-num" style="color:${{fgColor}};">${{Math.round(fgScore)}}</div>
                <span class="usm-fg-badge" style="background:${{fgBg}}; color:${{fgColor}};">${{escapeHtml(fg.ratingKo)}}</span>
              </div>
              <div class="usm-fg-bar-wrap">
                <div class="usm-fg-pin" style="left:${{fgScore.toFixed(1)}}%;"></div>
                <div class="usm-fg-bar"></div>
                <div class="usm-fg-ticks">
                  <span>0 극공포</span><span>25 공포</span><span>50 중립</span><span>75 탐욕</span><span>100</span>
                </div>
              </div>
            </div>
            <div class="usm-fg-hist">
              <div class="usm-fg-hbox">
                <div class="usm-fg-hlbl">직전 마감</div>
                <div class="usm-fg-hval">${{fg.prevClose !== null && fg.prevClose !== undefined ? Math.round(fg.prevClose) : '-'}}</div>
              </div>
              <div class="usm-fg-hbox">
                <div class="usm-fg-hlbl">1주일 전</div>
                <div class="usm-fg-hval">${{fg.prev1Week !== null && fg.prev1Week !== undefined ? Math.round(fg.prev1Week) : '-'}}</div>
              </div>
              <div class="usm-fg-hbox">
                <div class="usm-fg-hlbl">1개월 전</div>
                <div class="usm-fg-hval">${{fg.prev1Month !== null && fg.prev1Month !== undefined ? Math.round(fg.prev1Month) : '-'}}</div>
              </div>
            </div>
          </div>
        </div>
      ` : '';

      const macroSplitHtml = `
        <div class="usm-split" style="${{fg ? '' : 'grid-template-columns:1fr;'}}">
          <div class="usm-card">
            <div class="usm-sec-title">
              <span>🌐 핵심 시장 · 거시 지표 (미 10Y·2Y 금리 · 야간선물 · 환율 · 원자재)</span>
              <span style="font-size:11px; color:#64748b; font-weight:600;">클릭 → 차트</span>
            </div>
            <div class="usm-macro-grid">
              ${{macros.map(x => `
                <a class="usm-macro-tile" style="${{x.category === '한국야선' ? 'border-color:#c7d2fe; background:#f8faff;' : ''}}" href="https://www.tradingview.com/symbols/${{encodeURIComponent(x.tvSymbol || x.symbol)}}/" target="_blank">
                  <div class="usm-macro-cat">
                    <span style="${{x.category === '한국야선' ? 'color:#4f46e5;' : ''}}">${{escapeHtml(x.category)}}${{x.category === '한국야선' && x.tradeDate ? ` · ${{escapeHtml(String(x.tradeDate).slice(5).replace('-', '/'))}}` : ''}}</span>
                    <span>5일 <b class="${{_usPctCls(x.chg5d)}}">${{_usFmtPct(x.chg5d)}}</b></span>
                  </div>
                  <div class="usm-macro-lbl">${{escapeHtml(x.label)}}</div>
                  <div class="usm-macro-val">${{_usFmtMacroPrice(x)}}</div>
                  <div class="usm-macro-chg ${{_usPctCls(x.chg1d)}}">${{_usFmtMacroChg(x)}}</div>
                </a>
              `).join('')}}
            </div>
          </div>
          ${{fgHtml}}
        </div>
      `;

      // 4) 빅테크 M7 + 반도체 핵심주 11종 히트맵 타일
      const btHtml = `
        <div class="usm-card">
          <div class="usm-sec-title">
            <span>💻 빅테크 M7 · 미국 반도체 핵심주 마감 등락</span>
            <button class="usm-link-btn" onclick="setUsTab('VOLUME')">전체 거래대금 TOP →</button>
          </div>
          <div class="usm-bt-grid">
            ${{bigTech.map(b => {{
              const v = b.chg1d;
              const cls = (v === null || v === undefined) ? 'flat'
                : (v >= 2.0 ? 'up2' : (v > 0.1 ? 'up1' : (v <= -2.0 ? 'dn2' : (v < -0.1 ? 'dn1' : 'flat'))));
              return `<a class="usm-bt-tile ${{cls}}" href="https://www.tradingview.com/symbols/${{b.symbol}}/" target="_blank" title="${{b.symbol}} (${{b.nameKo}}) · 5일 ${{_usFmtPct(b.chg5d)}} · 대금 $${{b.dollarVolB ? b.dollarVolB.toFixed(1) : '-'}}B">
                <div style="display:flex; justify-content:space-between; align-items:center; font-size:11.5px; font-weight:900;">
                  <span>${{b.symbol}}</span>
                  <span style="font-size:10px; opacity:0.8;">${{escapeHtml(b.group)}}</span>
                </div>
                <div style="font-size:11px; font-weight:700; opacity:0.9; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${{escapeHtml(b.nameKo)}}</div>
                <div style="font-size:15px; font-weight:900; margin-top:2px;">${{_usFmtPct(v)}}</div>
                <div style="font-size:10.5px; opacity:0.82; font-weight:700;">$${{b.price ? Number(b.price).toFixed(2) : '-'}}</div>
              </a>`;
            }}).join('')}}
          </div>
        </div>
      `;

      // 5) 섹터 강약 요약 + 거래대금 TOP 6 이슈 종목 (2열 PC / 1열 모바일)
      const topSec = etfs.slice(0, 4);
      const botSec = etfs.slice(-3).reverse();
      const secAndStocksHtml = `
        <div class="usm-two-col">
          <div class="usm-card">
            <div class="usm-sec-title">
              <span>🧭 섹터 ETF 강세 · 약세 요약</span>
              <button class="usm-link-btn" onclick="setUsTab('SECTOR')">섹터 자금 흐름 →</button>
            </div>
            <div style="font-size:11px; font-weight:800; color:#dc2626; margin-bottom:5px;">▲ 강세 상위 섹터</div>
            <div class="usm-mini-list" style="margin-bottom:10px;">
              ${{topSec.map(e => `
                <div class="usm-mini-row" style="cursor:pointer;" onclick="currentUsSector='${{e.symbol === 'SMH' ? 'SEMICON' : e.sector}}'; setUsTab('VOLUME');">
                  <span style="font-weight:800; color:#0f172a;"><b style="color:#1d4ed8;">${{e.symbol}}</b> · ${{escapeHtml(e.label)}}</span>
                  <span style="display:flex; gap:10px; align-items:center;">
                    <span style="font-size:11px; color:#64748b;">5일 ${{_usFmtPct(e.chg5d)}}</span>
                    <b class="${{_usPctCls(e.chg1d)}}" style="min-width:56px; text-align:right;">${{_usFmtPct(e.chg1d)}}</b>
                  </span>
                </div>
              `).join('')}}
            </div>
            <div style="font-size:11px; font-weight:800; color:#2563eb; margin-bottom:5px;">▼ 상대 약세 / 하위 섹터</div>
            <div class="usm-mini-list">
              ${{botSec.map(e => `
                <div class="usm-mini-row" style="cursor:pointer;" onclick="currentUsSector='${{e.symbol === 'SMH' ? 'SEMICON' : e.sector}}'; setUsTab('VOLUME');">
                  <span style="font-weight:800; color:#0f172a;"><b style="color:#1d4ed8;">${{e.symbol}}</b> · ${{escapeHtml(e.label)}}</span>
                  <span style="display:flex; gap:10px; align-items:center;">
                    <span style="font-size:11px; color:#64748b;">5일 ${{_usFmtPct(e.chg5d)}}</span>
                    <b class="${{_usPctCls(e.chg1d)}}" style="min-width:56px; text-align:right;">${{_usFmtPct(e.chg1d)}}</b>
                  </span>
                </div>
              `).join('')}}
            </div>
          </div>

          <div class="usm-card">
            <div class="usm-sec-title">
              <span>🔥 밤사이 거래대금 TOP 6 핵심주</span>
              <button class="usm-link-btn" onclick="setUsTab('VOLUME')">60종목 전체 →</button>
            </div>
            <div class="usm-mini-list">
              ${{topVolStocks.map((s, idx) => `
                <a class="usm-mini-row" href="https://www.tradingview.com/symbols/${{s.symbol}}/" target="_blank">
                  <span style="display:flex; align-items:center; gap:7px; min-width:0;">
                    <span style="font-size:11px; font-weight:900; color:#64748b; width:16px;">${{idx + 1}}</span>
                    <b style="color:#1d4ed8;">${{s.symbol}}</b>
                    <span style="font-weight:700; color:#0f172a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${{escapeHtml(s.name)}}</span>
                  </span>
                  <span style="display:flex; align-items:center; gap:9px; flex-shrink:0;">
                    <span style="font-size:11.5px; color:#475569; font-weight:800;">$${{s.dollarVolB ? s.dollarVolB.toFixed(1) : '-'}}B</span>
                    <b class="${{_usPctCls(s.chg1d)}}" style="min-width:56px; text-align:right;">${{_usFmtPct(s.chg1d)}}</b>
                  </span>
                </a>
              `).join('')}}
            </div>
          </div>
        </div>
      `;

      // 6) 밤사이 미국 마감 주요 뉴스 · 이슈 (TOP 10)
      const newsHtml = `
        <div class="usm-card">
          <div class="usm-sec-title">
            <span>📰 밤사이 뉴욕증시 마감 주요 뉴스 · 이슈</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">Google 뉴스 한국어 자동 수집</span>
          </div>
          <div class="usm-news-list">
            ${{news.length ? news.map((n, idx) => `
              <a class="usm-news-item" href="${{escapeHtml(n.link)}}" target="_blank" rel="noopener noreferrer">
                <div style="min-width:0; flex:1;">
                  <div class="usm-news-title"><span style="color:#2563eb; font-weight:900; margin-right:6px;">${{idx + 1}}.</span>${{escapeHtml(n.title)}}</div>
                  <div class="usm-news-meta">
                    <span class="usm-press-badge">${{escapeHtml(n.press)}}</span>
                    <span>${{escapeHtml(n.pubKst || '')}}</span>
                  </div>
                </div>
                <span style="color:#94a3b8; font-size:14px; font-weight:800; flex-shrink:0;">↗</span>
              </a>
            `).join('') : '<div style="padding:18px; text-align:center; color:#94a3b8; font-size:13px;">수집된 마감 뉴스가 없습니다.</div>'}}
          </div>
        </div>
      `;

      // 3.5) SECTOR STRENGTH · 미국 세부 테마 섹터 강도 보드 (한국장 연동)
      const ssCount = (m.sectorStrength || []).length;
      const sectorStrengthHtml = `
        <div class="usm-card" id="usmSectorStrengthCard">
          <div class="usm-sec-title" style="margin-bottom:10px;">
            <span><span class="usm-ss-badge">SECTOR STRENGTH</span>섹터 강도 보드 <span style="font-size:11.5px; color:#64748b; font-weight:600;">전체 ${{ssCount}}개 · 셀 클릭 시 미국 종목 & 🇰🇷 한국 관련주 상세</span></span>
          </div>
          <div id="usmSectorStrengthBody"></div>
        </div>
      `;

      wrap.innerHTML = heroHtml + idxHtml + macroSplitHtml + sectorStrengthHtml + btHtml + secAndStocksHtml + newsHtml;
      renderUsSectorStrengthBoard();
    }}

    // ================= 미국 테마맵 (좌: 버블맵 / 우: 60일 일간 차트 · 관련주 · 한국 관련주) =================
    let currentUsTmPeriod = '1D'; // '1D' | '5D'
    let currentUsTmFilter = 'ALL'; // 'ALL' | 'UP' | 'DN'
    let currentUsTmSelectedId = '';
    let currentUsTmStockSort = 'CHG'; // 'CHG' (강한 순) | 'MCAP' (시총 순) | 'VAL' (대금 순)

    function setUsTmPeriod(p) {{ currentUsTmPeriod = p || '1D'; renderUsMarketView(); }}
    function setUsTmFilter(f) {{ currentUsTmFilter = f || 'ALL'; renderUsMarketView(); }}
    function setUsTmStockSort(s) {{ currentUsTmStockSort = s || 'CHG'; renderUsThemeMapRight(); }}
    function selectUsTmTheme(id) {{
      if (typeof hideFloatingTips === 'function') hideFloatingTips();
      currentUsTmSelectedId = id || '';
      renderUsThemeMapBubbles();
      renderUsThemeMapRight();
    }}

    function renderUsThemeMapBubbles() {{
      const box = document.getElementById('usmBubbleSvgBox');
      if (!box) return;
      const m = (US_DATA && US_DATA.morning) || {{}};
      const all = (m.sectorStrength || []).filter(x => x.id !== 'us_top10');
      const getVal = (x) => Number(currentUsTmPeriod === '5D' ? x.avgChg5d : x.avgChg1d) || 0;

      const list = all.filter(x => {{
        const v = getVal(x);
        if (currentUsTmFilter === 'UP' && v <= 0) return false;
        if (currentUsTmFilter === 'DN' && v >= 0) return false;
        return true;
      }});
      if (!list.length) {{
        box.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">해당 조건의 미국 테마가 없습니다.</div>`;
        return;
      }}
      if (!currentUsTmSelectedId || !list.some(x => x.id === currentUsTmSelectedId)) {{
        const top = [...list].sort((a, b) => Math.abs(getVal(b)) - Math.abs(getVal(a)))[0];
        if (top) currentUsTmSelectedId = top.id;
      }}

      const metrics = list.map(x => Math.abs(getVal(x)));
      const minM = Math.min(...metrics), maxM = Math.max(...metrics);
      const span = Math.max(0.001, maxM - minM);

      const rawNodes = list.map((x, idx) => {{
        const norm = (metrics[idx] - minM) / span;
        const r = 20 + Math.pow(norm, 0.72) * 35;
        return {{ id: x.id, name: x.name, val: getVal(x), count: x.count, r, item: x }};
      }});

      const packed = _packKrThemeBubbles(rawNodes);
      let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
      packed.forEach(p => {{
        minX = Math.min(minX, p.x - p.r); maxX = Math.max(maxX, p.x + p.r);
        minY = Math.min(minY, p.y - p.r); maxY = Math.max(maxY, p.y + p.r);
      }});
      const margin = 14;
      const vbX = (minX - margin).toFixed(1), vbY = (minY - margin).toFixed(1);
      const vbW = Math.max(200, (maxX - minX + margin * 2)).toFixed(1);
      const vbH = Math.max(200, (maxY - minY + margin * 2)).toFixed(1);

      const bubblesSvg = packed.map(p => {{
        const col = _krBubbleColors(p.val);
        const isSel = (p.id === currentUsTmSelectedId);
        const pctTxt = `${{p.val > 0 ? '+' : ''}}${{p.val.toFixed(1)}}%`;
        const cleanName = p.name.replace(/\\s*\\/\\s*/g, '/');
        let fontSz = p.r >= 46 ? 12 : (p.r >= 36 ? 10.4 : (p.r >= 28 ? 9 : 7.6));
        const pctSz = p.r >= 46 ? 12.6 : (p.r >= 36 ? 11 : (p.r >= 28 ? 9.4 : 8));
        const maxChars = p.r >= 46 ? 7 : (p.r >= 36 ? 6 : (p.r >= 28 ? 5 : 4));
        let nameLines = [];
        if (cleanName.length <= maxChars) {{
          nameLines = [cleanName];
        }} else if (p.r >= 33 && (cleanName.includes('/') || cleanName.includes('('))) {{
          const sep = cleanName.includes('/') ? '/' : '(';
          const parts = cleanName.split(sep);
          const l1 = parts[0].slice(0, maxChars + 1);
          const l2 = (sep === '(' ? '(' : '') + parts.slice(1).join(sep);
          nameLines = [l1, l2.length > maxChars + 1 ? l2.slice(0, maxChars) + '…' : l2];
        }} else {{
          nameLines = [cleanName.slice(0, maxChars) + '…'];
        }}
        const topStocks = (p.item.stocks || []).slice(0, 3).map(s => `${{s.symbol}}(${{_usFmtPct(s.chg1d)}})`).join(', ');
        const tip = `[${{p.name}}] ${{currentUsTmPeriod === '5D' ? '5일' : '1일'}} ${{_usFmtPct(p.val)}}\\n• 대표 미국주: ${{topStocks}}\\n• 🇰🇷 한국 관련주: ${{p.item.krStocks || '-'}}\\n(클릭 시 오른쪽 60일 일간 차트 표시)`;

        const textHtml = nameLines.length === 2
          ? `<text x="${{p.x.toFixed(1)}}" y="${{(p.y - fontSz * 0.65).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[0])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + fontSz * 0.45).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[1])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + fontSz * 1.55).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{pctSz}}" font-weight="800" opacity="0.95">${{pctTxt}}</text>`
          : `<text x="${{p.x.toFixed(1)}}" y="${{(p.y - 2).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[0])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + pctSz + 1.5).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{pctSz}}" font-weight="800" opacity="0.95">${{pctTxt}}</text>`;
        const selRing = isSel
          ? `<circle cx="${{p.x.toFixed(1)}}" cy="${{p.y.toFixed(1)}}" r="${{(p.r + 3.2).toFixed(1)}}" fill="none" stroke="#0f172a" stroke-width="2.8" stroke-dasharray="5 3"/>`
          : '';
        return `<g class="krm-bubble-g" onclick="selectUsTmTheme('${{p.id}}')" data-tip="${{escapeHtml(tip)}}">
          ${{selRing}}
          <circle class="krm-b-main" cx="${{p.x.toFixed(1)}}" cy="${{p.y.toFixed(1)}}" r="${{p.r.toFixed(1)}}" fill="${{col.fill}}" stroke="${{isSel ? '#ffffff' : col.stroke}}" stroke-width="${{isSel ? '2.5' : '1.2'}}"/>
          ${{textHtml}}
        </g>`;
      }}).join('');

      box.innerHTML = `<svg viewBox="${{vbX}} ${{vbY}} ${{vbW}} ${{vbH}}" preserveAspectRatio="xMidYMid meet">${{bubblesSvg}}</svg>`;
      bindTooltips();
    }}

    function drawUsTheme60Chart(container, stocks) {{
      if (!container) return;
      const m = (US_DATA && US_DATA.morning) || {{}};
      const dates = m.daily60Dates || [];
      const curves = m.daily60Curves || {{}};
      const n = dates.length;
      if (n < 2) {{
        container.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">60일 일간 추이 데이터가 없습니다.</div>`;
        return;
      }}
      const series = stocks.slice(0, 6).map((s, si) => {{
        const raw = curves[s.symbol];
        const vals = raw ? raw.slice(0, n) : new Array(n).fill(null);
        return {{ symbol: s.symbol, name: `${{s.symbol}} ${{s.nameKo || ''}}`.trim(), color: KRM_LINE_COLORS[si % KRM_LINE_COLORS.length], vals }};
      }});
      const allVals = series.flatMap(s => s.vals.filter(v => v !== null && v !== undefined));
      if (!allVals.length) {{
        container.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">선택한 미국 테마 종목의 60일 일간 데이터가 없습니다.</div>`;
        return;
      }}
      let yMin = Math.min(0, ...allVals), yMax = Math.max(0, ...allVals);
      const yPad = Math.max(5, (yMax - yMin) * 0.12);
      yMin -= yPad; yMax += yPad;

      const W = 620, H = 248;
      const padL = 50, padR = 14, padT = 16, padB = 28;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const xOf = (i) => padL + (i / (n - 1)) * plotW;
      const yOf = (v) => padT + (1 - (v - yMin) / (yMax - yMin)) * plotH;

      let gridHtml = '';
      for (let g = 0; g <= 4; g++) {{
        const f = g / 4, y = padT + f * plotH, v = yMax - f * (yMax - yMin);
        gridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{W - padR}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        gridHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" fill="#64748b" font-weight="600">${{v > 0 ? '+' : ''}}${{Math.round(v)}}%</text>`;
      }}
      const y0 = yOf(0);
      gridHtml += `<line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{W - padR}}" y2="${{y0.toFixed(1)}}" stroke="#64748b" stroke-width="1.3" stroke-dasharray="4 3"/>`;

      const tickIdxs = Array.from(new Set([0, Math.floor((n - 1) * 0.25), Math.floor((n - 1) * 0.5), Math.floor((n - 1) * 0.75), n - 1]));
      const xLblHtml = tickIdxs.map((ti, idx) => {{
        const mmdd = (dates[ti] || '').slice(5).replace('-', '/');
        const isLast = (idx === tickIdxs.length - 1);
        return `<text x="${{xOf(ti).toFixed(1)}}" y="${{H - 9}}" text-anchor="middle" font-size="10.5" fill="${{isLast ? '#0f172a' : '#64748b'}}" font-weight="${{isLast ? '700' : '600'}}">${{mmdd}}</text>`;
      }}).join('');

      const pathsHtml = series.map((s, si) => {{
        let d = '', started = false;
        s.vals.forEach((v, i) => {{
          if (v === null || v === undefined) {{ started = false; return; }}
          d += `${{started ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yOf(v).toFixed(1)}} `;
          started = true;
        }});
        return d ? `<path id="usmD60Path_${{si}}" d="${{d}}" fill="none" stroke="${{s.color}}" stroke-width="2.1" stroke-linejoin="round" opacity="0.92"/>` : '';
      }}).join('');
      const dotsHtml = series.map((s, si) =>
        `<circle id="usmD60Dot_${{si}}" cx="0" cy="0" r="4" fill="${{s.color}}" stroke="#fff" stroke-width="1.8" style="display:none;"/>`
      ).join('');

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="xMidYMid meet">
          ${{gridHtml}}${{pathsHtml}}${{xLblHtml}}
          <line id="usmD60Cross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          ${{dotsHtml}}
          <rect id="usmD60Hit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>
      `;
      const svg = container.querySelector('svg');
      const hit = container.querySelector('#usmD60Hit');
      const cross = container.querySelector('#usmD60Cross');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        let idx = Math.round(((e.clientX - rect.left) / rect.width * W - padL) / plotW * (n - 1));
        idx = Math.max(0, Math.min(n - 1, idx));
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        const rowsAt = [];
        series.forEach((s, si) => {{
          const dot = container.querySelector(`#usmD60Dot_${{si}}`);
          const v = s.vals[idx];
          if (v !== null && v !== undefined) {{
            if (dot) {{ dot.setAttribute('cx', cx); dot.setAttribute('cy', yOf(v)); dot.style.display = ''; }}
            rowsAt.push({{ name: s.name, v }});
          }} else if (dot) dot.style.display = 'none';
        }});
        rowsAt.sort((a, b) => b.v - a.v);
        const lines = [`[${{dates[idx]}}] 60일 누적등락률`].concat(rowsAt.map(r => `• ${{r.name}}: ${{r.v > 0 ? '+' : ''}}${{r.v.toFixed(1)}}%`));
        tipBox.textContent = lines.join('\\n');
        tipBox.style.display = 'block';
        positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none';
        series.forEach((_s, si) => {{ const dot = container.querySelector(`#usmD60Dot_${{si}}`); if (dot) dot.style.display = 'none'; }});
        tipBox.style.display = 'none';
      }};
    }}

    function highlightUsD60Line(activeSi) {{
      for (let i = 0; i < 6; i++) {{
        const p = document.getElementById(`usmD60Path_${{i}}`);
        if (!p) continue;
        if (activeSi < 0) {{ p.setAttribute('stroke-width', '2.1'); p.setAttribute('opacity', '0.92'); }}
        else if (i === activeSi) {{ p.setAttribute('stroke-width', '3.6'); p.setAttribute('opacity', '1'); }}
        else {{ p.setAttribute('stroke-width', '1.4'); p.setAttribute('opacity', '0.25'); }}
      }}
    }}

    function renderUsThemeMapRight() {{
      const host = document.getElementById('usmTheme60Card');
      if (!host) return;
      const m = (US_DATA && US_DATA.morning) || {{}};
      const all = m.sectorStrength || [];
      const item = all.find(x => x.id === currentUsTmSelectedId) || all[0];
      if (!item) return;

      const avgV = currentUsTmPeriod === '5D' ? item.avgChg5d : item.avgChg1d;
      const usMcapLookup = {{}};
      ((US_DATA && US_DATA.stocks) || []).forEach(st => {{ if (st.symbol && st.mcapB) usMcapLookup[st.symbol] = Number(st.mcapB); }});
      const getUsMcap = (s) => Number(s.mcapB ?? usMcapLookup[s.symbol] ?? 0) || 0;
      const fmtUsMcap = (b) => {{
        if (!b || b <= 0) return '';
        if (b >= 1000) return `$${{(b / 1000).toFixed(2)}}T`;
        if (b >= 10) return `$${{Math.round(b).toLocaleString('en-US')}}B`;
        return `$${{b.toFixed(1)}}B`;
      }};
      const sortedStocks = [...(item.stocks || [])].sort((a, b) => {{
        if (currentUsTmStockSort === 'MCAP') {{
          const ma = getUsMcap(a), mb = getUsMcap(b);
          if (mb !== ma) return mb - ma;
          return (Number(b.dollarVolB) || 0) - (Number(a.dollarVolB) || 0);
        }}
        if (currentUsTmStockSort === 'VAL') return (Number(b.dollarVolB) || 0) - (Number(a.dollarVolB) || 0);
        const ca = Number(currentUsTmPeriod === '5D' ? a.chg5d : a.chg1d) || -999;
        const cb = Number(currentUsTmPeriod === '5D' ? b.chg5d : b.chg1d) || -999;
        return cb - ca;
      }});
      const chartStocks = sortedStocks.slice(0, 6);
      const d60Map = m.daily60Curves || {{}};
      const d60Dates = m.daily60Dates || [];
      const d60Range = d60Dates.length >= 2
        ? `${{d60Dates[0].slice(5).replace('-', '/')}} ~ ${{d60Dates[d60Dates.length - 1].slice(5).replace('-', '/')}}`
        : '';

      const krItems = (item.krStockList && item.krStockList.length)
        ? item.krStockList
        : String(item.krStocks || '').split('·').map(s => ({{ name: s.trim(), code: '' }})).filter(x => x.name);
      const krBarHtml = krItems.length ? `
        <div class="usm-kr-box" style="margin:8px 0 4px; padding:8px 10px;">
          <div class="usm-kr-title" style="margin-bottom:4px;">🇰🇷 한국 연동 관련주 (호버→실시간주가 · 클릭→네이버)</div>
          <div class="usm-kr-chips">
            ${{krItems.map(kObj => {{
              const cd = kObj.code || _findKrCodeByName(kObj.name.replace(/\\(.*?\\)/g, '').trim());
              const href = cd ? `https://stock.naver.com/domestic/stock/${{cd}}/price` : `https://stock.naver.com/search?q=${{encodeURIComponent(kObj.name)}}`;
              const liveAttr = cd ? `data-live-code="${{cd}}" data-live-name="${{escapeHtml(kObj.name)}}"` : '';
              return `<a class="usm-kr-chip" style="padding:3px 8px; font-size:11.5px;" href="${{href}}" target="_blank" rel="noopener noreferrer" ${{liveAttr}}>${{escapeHtml(kObj.name)}} ↗</a>`;
            }}).join('')}}
          </div>
        </div>
      ` : '';

      const legHtml = sortedStocks.map((s, si) => {{
        const inChart = si < 6;
        const col = KRM_LINE_COLORS[si % KRM_LINE_COLORS.length];
        const chg = currentUsTmPeriod === '5D' ? s.chg5d : s.chg1d;
        const cArr = d60Map[s.symbol];
        const ret60 = (cArr && cArr.length) ? cArr[cArr.length - 1] : null;
        const ret60Html = (ret60 !== null && ret60 !== undefined)
          ? `<span class="${{_usPctCls(ret60)}}" style="font-size:11px; font-weight:800; opacity:0.9;">(${{ret60 > 0 ? '+' : ''}}${{Math.round(ret60)}}%)</span>`
          : '';
        const mcStr = fmtUsMcap(getUsMcap(s));
        const markerHtml = inChart
          ? `<span class="krm-leg-swatch" style="background:${{col}};"></span>`
          : `<span class="krm-leg-rank">${{si + 1}}</span>`;
        const hoverAttr = inChart
          ? `onmouseenter="highlightUsD60Line(${{si}})" onmouseleave="highlightUsD60Line(-1)"`
          : '';
        return `<a class="krm-leg-item" href="https://www.tradingview.com/symbols/${{s.symbol}}/" target="_blank" rel="noopener noreferrer" ${{hoverAttr}}>
          <div class="krm-leg-top">
            <span style="display:flex; align-items:center; gap:7px; min-width:0;">
              ${{markerHtml}}
              <b style="color:#1d4ed8;">${{s.symbol}}</b>
              <b style="color:#0f172a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${{escapeHtml(s.nameKo || '')}}</b>
              ${{mcStr ? `<span style="font-size:10px; color:#64748b; font-weight:700; flex-shrink:0;">${{mcStr}}</span>` : ''}}
            </span>
            <span style="display:flex; align-items:center; gap:7px; flex-shrink:0; font-variant-numeric:tabular-nums;">
              <span class="${{_usPctCls(chg)}}" style="font-size:12px; font-weight:800; color:#334155;">$${{s.price ? Number(s.price).toFixed(2) : '-'}}</span>
              <b class="${{_usPctCls(chg)}}" style="min-width:54px; text-align:right;">${{_usFmtPct(chg)}}</b>
              ${{ret60Html}}
            </span>
          </div>
          ${{s.desc ? `<div class="krm-leg-desc">${{escapeHtml(s.desc)}}</div>` : ''}}
        </a>`;
      }}).join('');

      host.innerHTML = `
        <div class="krm-tm-head">
          <div style="display:flex; align-items:center; gap:7px; flex-wrap:wrap;">
            <span style="font-size:15px; font-weight:900; color:#0f172a;">${{item.icon || ''}} ${{escapeHtml(item.name)}}</span>
            <span class="usm-pop-chg ${{avgV > 0 ? 'up' : (avgV < 0 ? 'dn' : 'flat')}}">${{currentUsTmPeriod === '5D' ? '5일' : '1일'}} ${{_usFmtPct(avgV)}}</span>
            <span style="font-size:11px; color:#64748b; font-weight:700;">60일 누적등락률 ${{d60Range ? '(' + d60Range + ')' : ''}}</span>
          </div>
          <div style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentUsTmStockSort === 'CHG' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setUsTmStockSort('CHG')">강한 순</button>
              <button class="flow-mode-btn ${{currentUsTmStockSort === 'MCAP' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setUsTmStockSort('MCAP')">시총 순</button>
              <button class="flow-mode-btn ${{currentUsTmStockSort === 'VAL' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setUsTmStockSort('VAL')">대금 순</button>
            </div>
            <button class="usm-link-btn" onclick="openUsThemeModal('${{item.id}}')">뉴스·상세 ↗</button>
          </div>
        </div>
        <div class="krm-intra-grid">
          <div class="krm-intra-svg-wrap" id="usmTheme60Svg"></div>
          ${{krBarHtml}}
          <div>
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:5px; font-size:11.5px; font-weight:800; color:#334155;">
              <span>🇺🇸 미국 구성 종목 (${{sortedStocks.length}}종목 · ( ) 안은 60일 상승률)</span>
              <span style="font-size:10.5px; color:#64748b; font-weight:600;">호버→선 강조 · 클릭→차트</span>
            </div>
            <div class="krm-leg-list">${{legHtml}}</div>
          </div>
        </div>
      `;
      drawUsTheme60Chart(document.getElementById('usmTheme60Svg'), chartStocks);
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    function renderUsThemeMapView(ud, wrap) {{
      const m = ud.morning || {{}};
      const all = (m.sectorStrength || []).filter(x => x.id !== 'us_top10');
      const getVal = (x) => Number(currentUsTmPeriod === '5D' ? x.avgChg5d : x.avgChg1d) || 0;
      const upCnt = all.filter(x => getVal(x) > 0).length;
      const dnCnt = all.filter(x => getVal(x) < 0).length;

      document.getElementById('pageTitle').textContent = '🫧 미국 테마맵 · 60일 추이';
      document.getElementById('pageSubtitle').textContent = '미국 47개 핵심 테마 원형 버블맵 · 버블 클릭 시 오른쪽에 미국 관련주 60일 누적등락률 & 🇰🇷 한국 연동 관련주 표시';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 미국 거래일: ${{ud.tradeDate || '-'}}</span>
        <span class="meta-pill">🫧 ${{all.length}}개 테마 (상승 ${{upCnt}} / 하락 ${{dnCnt}})</span>
        <span class="meta-pill">🕒 업데이트: ${{ud.updatedAt || '-'}}</span>
      `;
      if (!all.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🫧 미국 테마맵 데이터가 없습니다</h3><p><code>python us_market.py</code> 실행 시 미국 테마맵과 60일 추이가 자동 반영됩니다.</p></div>`;
        return;
      }}
      const bubbleCardHtml = `
        <div class="usm-card">
          <div class="krm-tm-head">
            <div style="font-size:13px; font-weight:900; color:#0f172a;">
              🫧 미국 주요 테마 버블맵 <span style="font-size:11.5px; color:#64748b; font-weight:600;">· 많이 오르거나 내린 테마일수록 큰 원 · 클릭 시 오른쪽 60일 추이</span>
            </div>
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              <div class="flow-mode-group">
                <button class="flow-mode-btn ${{currentUsTmPeriod === '1D' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setUsTmPeriod('1D')">1일 등락</button>
                <button class="flow-mode-btn ${{currentUsTmPeriod === '5D' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setUsTmPeriod('5D')">5일 등락</button>
              </div>
              <button class="usm-ss-pill ${{currentUsTmFilter === 'ALL' ? 'active-all' : ''}}" onclick="setUsTmFilter('ALL')">전체 ${{all.length}}</button>
              <button class="usm-ss-pill up ${{currentUsTmFilter === 'UP' ? 'active-up' : ''}}" onclick="setUsTmFilter('UP')">▲ 상승 ${{upCnt}}</button>
              <button class="usm-ss-pill dn ${{currentUsTmFilter === 'DN' ? 'active-dn' : ''}}" onclick="setUsTmFilter('DN')">▼ 하락 ${{dnCnt}}</button>
            </div>
          </div>
          <div class="krm-bubble-wrap" id="usmBubbleSvgBox"></div>
        </div>
      `;
      const rightCardHtml = `<div class="usm-card" id="usmTheme60Card"></div>`;
      wrap.innerHTML = `<div class="krm-tm-split">${{bubbleCardHtml}}${{rightCardHtml}}</div>`;
      renderUsThemeMapBubbles();
      renderUsThemeMapRight();
    }}

    function setNhBucket(mkt, tp) {{
      if (tp) currentNhType = tp;
      renderUsMarketView();
    }}
    function setNhDate(dt) {{ currentNhDate = dt || ''; renderUsMarketView(); }}
    function setNhQuery(q) {{
      currentNhQuery = q || '';
      const inp = document.getElementById('nhSearchInput');
      const pos = inp ? inp.selectionStart : null;
      renderUsMarketView();
      const inp2 = document.getElementById('nhSearchInput');
      if (inp2) {{
        inp2.focus();
        if (pos !== null) {{
          try {{ inp2.setSelectionRange(pos, pos); }} catch (_e) {{}}
        }}
      }}
    }}
    function toggleNhStrongOnly() {{ currentNhStrongOnly = !currentNhStrongOnly; renderUsMarketView(); }}

    function _nhFmtPrice(v, mkt) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      return mkt === 'us'
        ? `$${{n.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}`
        : `¥${{Math.round(n).toLocaleString('ko-KR')}}`;
    }}
    function _nhFmtVal(v, mkt) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      if (mkt === 'us') {{
        return n >= 1000 ? `$${{(n / 1000).toFixed(1)}}B` : `$${{Math.round(n)}}M`;
      }}
      return n >= 1000 ? `¥${{(n / 1000).toFixed(1)}}천억` : `¥${{n.toFixed(1)}}억`;
    }}
    function _nhFmtMcap(v, mkt) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      if (mkt === 'us') {{
        return n >= 1000 ? `$${{(n / 1000).toFixed(2)}}T` : `$${{n.toFixed(1)}}B`;
      }}
      return n >= 10000 ? `¥${{(n / 10000).toFixed(2)}}조` : `¥${{Math.round(n).toLocaleString('ko-KR')}}억`;
    }}

    let _nhHoverMap = {{}};

    function _ensureNhHoverEl() {{
      let el = document.getElementById('nhHoverCard');
      if (!el) {{
        el = document.createElement('div');
        el.id = 'nhHoverCard';
        el.className = 'nh-hover-card';
        document.body.appendChild(el);
      }}
      return el;
    }}

    function _positionNhHover(e, el) {{
      const pad = 14;
      const w = el.offsetWidth || 345;
      const h = el.offsetHeight || 190;
      let x = (e.clientX || 0) + 16;
      let y = (e.clientY || 0) + 14;
      if (x + w + pad > window.innerWidth) x = Math.max(pad, (e.clientX || 0) - w - 16);
      if (y + h + pad > window.innerHeight) y = Math.max(pad, window.innerHeight - h - pad);
      el.style.left = `${{x}}px`;
      el.style.top = `${{y}}px`;
    }}

    function showNhHover(e, key) {{
      const entry = _nhHoverMap[key];
      if (!entry) return;
      const {{ x, mkt }} = entry;
      const isJp = (mkt === 'jp');
      const el = _ensureNhHoverEl();
      const titleName = isJp
        ? (x.nameKo || x.nameJa || x.name)
        : (x.nameKo ? `${{x.nameKo}}` : x.name);
      const subOrig = isJp
        ? [x.nameJa, x.name].filter(Boolean).join(' · ')
        : (x.nameKo && x.nameKo !== x.name ? x.name : '');
      const secTxt = [x.sectorKo, x.industryKo].filter(Boolean).join(' · ');
      const typePill = x.isAth
        ? `<span class="nh-badge ath">👑 역사적 신고가</span>`
        : `<span class="nh-badge w52">52주 신고가</span>`;
      const descHtml = x.descKo
        ? `<div class="nh-hv-desc ${{x.isAth ? 'ath' : ''}}">📝 ${{escapeHtml(x.descKo)}}</div>`
        : `<div class="nh-hv-desc" style="color:#64748b;">${{escapeHtml(secTxt || '상장 기업')}}</div>`;
      const athTxt = x.isAth
        ? `<span style="color:#b45309;">👑 사상 최고</span>`
        : (x.ath ? `${{_nhFmtPrice(x.ath, mkt)}} (${{x.fromAthPct !== null && x.fromAthPct !== undefined ? x.fromAthPct.toFixed(0) + '%' : '-'}})` : '-');
      el.innerHTML = `
        <div class="nh-hv-head">
          <div style="min-width:0;">
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              <span class="nh-hv-sym">${{escapeHtml(x.symbol)}}</span>
              <span style="font-weight:800; color:#1e293b;">${{escapeHtml(titleName)}}</span>
            </div>
            ${{subOrig ? `<div class="nh-hv-sub">${{escapeHtml(subOrig)}}</div>` : ''}}
            <div class="nh-hv-sub">${{escapeHtml(x.exchange || (isJp ? 'TSE' : 'US'))}} · ${{escapeHtml(secTxt)}}</div>
          </div>
          ${{typePill}}
        </div>
        ${{descHtml}}
        <div class="nh-hv-grid">
          <div><div class="nh-hv-cell-lbl">종가 / 고가</div><div class="nh-hv-cell-val">${{_nhFmtPrice(x.close, mkt)}}<div style="font-size:10px; color:#64748b; font-weight:600;">고 ${{_nhFmtPrice(x.high, mkt)}}</div></div></div>
          <div><div class="nh-hv-cell-lbl">1일 / 1개월</div><div class="nh-hv-cell-val"><span class="${{_usPctCls(x.chg1d)}}">${{_usFmtPct(x.chg1d)}}</span><div style="font-size:10px; font-weight:700;" class="${{_usPctCls(x.perf1m)}}">1M ${{_usFmtPct(x.perf1m)}}</div></div></div>
          <div><div class="nh-hv-cell-lbl">거래대금 / RVOL</div><div class="nh-hv-cell-val">${{_nhFmtVal(x.valTraded, mkt)}}<div style="font-size:10px; color:#64748b; font-weight:700;">RVOL ${{x.rvol ? x.rvol.toFixed(2) + 'x' : '-'}}</div></div></div>
          <div><div class="nh-hv-cell-lbl">시가총액</div><div class="nh-hv-cell-val">${{_nhFmtMcap(x.mcap, mkt)}}</div></div>
          <div><div class="nh-hv-cell-lbl">연초대비(YTD)</div><div class="nh-hv-cell-val ${{_usPctCls(x.perfYtd)}}">${{_usFmtPct(x.perfYtd)}}</div></div>
          <div><div class="nh-hv-cell-lbl">역사적 고점</div><div class="nh-hv-cell-val" style="font-size:11px;">${{athTxt}}</div></div>
        </div>
      `;
      el.classList.add('show');
      _positionNhHover(e, el);
    }}

    function moveNhHover(e) {{
      const el = document.getElementById('nhHoverCard');
      if (el && el.classList.contains('show')) _positionNhHover(e, el);
    }}

    function hideNhHover() {{
      const el = document.getElementById('nhHoverCard');
      if (el) el.classList.remove('show');
    }}

    function _nhBuildMarketPanel(mkt, snap, tp, q) {{
      const isJp = (mkt === 'jp');
      const rawList = (snap && snap[tp]) ? snap[tp] : [];
      const filtered = rawList.filter(x => {{
        if (currentNhStrongOnly && !x.strongClose) return false;
        if (q) {{
          const hay = `${{x.symbol}} ${{x.name}} ${{x.nameKo || ''}} ${{x.nameJa || ''}} ${{x.sectorKo || ''}} ${{x.industryKo || ''}} ${{x.descKo || ''}}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }}
        return true;
      }});

      // 같은 섹터끼리 묶기 (종목 수 많은 순 -> 동수면 섹터 거래대금 합계순)
      const secMap = {{}};
      filtered.forEach(x => {{
        const sk = x.sectorKo || '기타';
        if (!secMap[sk]) secMap[sk] = {{ sectorKo: sk, items: [], totalVal: 0, athCnt: 0 }};
        secMap[sk].items.push(x);
        secMap[sk].totalVal += Number(x.valTraded) || 0;
        if (x.isAth) secMap[sk].athCnt += 1;
      }});
      const groups = Object.values(secMap).sort((a, b) => {{
        if (b.items.length !== a.items.length) return b.items.length - a.items.length;
        return b.totalVal - a.totalVal;
      }});
      // 각 섹터 내 정렬: 역사적 신고가 우선 -> 거래대금 큰 순
      groups.forEach(g => {{
        g.items.sort((a, b) => {{
          if (Boolean(b.isAth) !== Boolean(a.isAth)) return b.isAth ? 1 : -1;
          return (Number(b.valTraded) || 0) - (Number(a.valTraded) || 0);
        }});
      }});

      const groupsHtml = groups.length
        ? groups.map(g => {{
            const rowsHtml = g.items.map(x => {{
              const tvUrl = `https://www.tradingview.com/chart/?symbol=${{encodeURIComponent(x.tvSymbol || x.symbol)}}`;
              const dispName = isJp
                ? (x.nameKo || x.nameJa || x.name)
                : (x.nameKo ? `${{x.nameKo}} (${{x.name}})` : x.name);
              const hKey = `${{mkt}}_${{x.symbol}}`;
              _nhHoverMap[hKey] = {{ x, mkt }};
              const typeBadge = x.isAth
                ? `<span class="nh-badge ath">👑 역사적</span>`
                : `<span class="nh-badge w52">52주</span>`;
              const streakBadge = (x.streak || 1) >= 2
                ? `<span class="nh-badge streak">⚡${{x.streak}}일</span>`
                : '';
              return `<div class="nh-row ${{x.isAth ? 'is-ath' : ''}}" onmouseenter="showNhHover(event, '${{escapeHtml(hKey)}}')" onmousemove="moveNhHover(event)" onmouseleave="hideNhHover()">
                <div class="nh-row-left">
                  <a class="nh-sym-link" href="${{tvUrl}}" target="_blank" rel="noopener noreferrer">${{escapeHtml(x.symbol)}}</a>
                  <span class="nh-name">${{escapeHtml(dispName)}}</span>
                  ${{typeBadge}}${{streakBadge}}
                </div>
                <div class="nh-row-right">
                  <span class="nh-chg ${{_usPctCls(x.chg1d)}}">${{_usFmtPct(x.chg1d)}}</span>
                  <span class="nh-mcap" title="시가총액">${{_nhFmtMcap(x.mcap, mkt)}}</span>
                  <span class="nh-val" title="거래대금">${{_nhFmtVal(x.valTraded, mkt)}}</span>
                </div>
              </div>`;
            }}).join('');
            return `<div class="nh-sec-group">
              <div class="nh-sec-hd ${{g.athCnt > 0 ? 'has-ath' : ''}}">
                <span>${{escapeHtml(g.sectorKo)}}</span>
                <span class="nh-sec-cnt">
                  <span>${{g.items.length}}종목</span>
                  ${{g.athCnt > 0 ? `<span class="nh-badge ath">👑 ${{g.athCnt}}</span>` : ''}}
                </span>
              </div>
              <div>${{rowsHtml}}</div>
            </div>`;
          }}).join('')
        : `<div style="padding:28px 12px; text-align:center; color:#64748b; font-size:12.5px; font-weight:700;">조건에 맞는 신고가 종목이 없습니다.</div>`;

      const flag = isJp ? '🇯🇵 일본' : '🇺🇸 미국';
      const sess = isJp && snap.sessionStatus ? ` ${{snap.sessionStatus}}` : '';
      const isLive = isJp && snap.sessionStatus === '장중';
      return `<div class="nh-mkt-panel" id="nhPanel_${{mkt}}">
        <div class="nh-mkt-head ${{isJp ? 'jp' : ''}}">
          <div class="nh-mkt-title">
            <span>${{flag}}</span>
            <span class="nh-mkt-dt ${{isLive ? 'live' : ''}}">${{escapeHtml(snap.tradeDate || '-')}}${{escapeHtml(sess)}}</span>
          </div>
          <div class="nh-mkt-stats">
            <span class="nh-stat-chip">52주 ${{snap.high52Count || 0}}</span>
            <span class="nh-stat-chip ath">👑 역사적 ${{snap.athCount || 0}}</span>
          </div>
        </div>
        <div class="nh-col-guide">
          <span>종목 · 섹터별 (마우스 오버: 기업소개)</span>
          <span class="nh-row-right"><span class="nh-chg" style="color:#94a3b8; font-weight:700;">등락</span><span class="nh-mcap" style="color:#94a3b8; font-weight:700;">시총</span><span class="nh-val" style="color:#94a3b8; font-weight:700;">대금</span></span>
        </div>
        <div class="nh-sec-list">${{groupsHtml}}</div>
      </div>`;
    }}

    function renderUsNewHighView(wrap) {{
      const nh = GLOBAL_NH_DATA || {{ us: {{}}, jp: {{}}, history: {{ us: {{}}, jp: {{}} }} }};
      const usLatest = nh.us || {{}};
      const jpLatest = nh.jp || {{}};
      const histAll = nh.history || {{ us: {{}}, jp: {{}} }};
      const tp = (currentNhType === 'ath') ? 'ath' : 'high52';

      const allDateSet = new Set([
        ...Object.keys(histAll.us || {{}}),
        ...Object.keys(histAll.jp || {{}}),
      ]);
      const allDates = [...allDateSet].sort().reverse();
      const useDate = (currentNhDate && allDateSet.has(currentNhDate)) ? currentNhDate : '';

      const usSnap = useDate
        ? ((histAll.us && histAll.us[useDate]) || usLatest)
        : usLatest;
      const jpSnap = useDate
        ? ((histAll.jp && histAll.jp[useDate]) || jpLatest)
        : jpLatest;

      document.getElementById('pageTitle').textContent = '🏆 미국 · 일본 신고가 (섹터별)';
      document.getElementById('pageSubtitle').textContent = '미국(NYSE·NASDAQ·AMEX) · 일본(TSE) 52주 신고가 & 역사적 신고가를 섹터별로 한눈에 비교';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🇺🇸 미국: 52주 ${{usSnap.high52Count || 0}} · 👑 역사적 ${{usSnap.athCount || 0}} (${{usSnap.tradeDate || '-'}})</span>
        <span class="meta-pill">🇯🇵 일본: 52주 ${{jpSnap.high52Count || 0}} · 👑 역사적 ${{jpSnap.athCount || 0}} (${{jpSnap.tradeDate || '-'}})</span>
        <span class="meta-pill">🕒 ${{nh.updatedAt || '-'}}</span>
      `;

      if (!(usLatest.high52 || []).length && !(jpLatest.high52 || []).length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🏆 미·일 신고가 데이터가 아직 수집되지 않았습니다</h3><p><code>python global_newhighs.py</code> 실행 시 미국·일본 52주 신고가 및 역사적 신고가가 매일 자동 정리됩니다.</p></div>`;
        return;
      }}

      const dateOptsHtml = `<option value="" ${{!useDate ? 'selected' : ''}}>최신 (미 ${{usLatest.tradeDate || '-'}} · 일 ${{jpLatest.tradeDate || '-'}})</option>` +
        allDates.map(dt => `<option value="${{escapeHtml(dt)}}" ${{dt === useDate ? 'selected' : ''}}>${{dt}}</option>`).join('');

      const topBarHtml = `
        <div class="nh-topbar">
          <div class="nh-topbar-left">
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{tp === 'high52' ? 'active' : ''}}" onclick="setNhBucket(null, 'high52')">🔥 전체 (52주 · 역사적)</button>
              <button class="flow-mode-btn ${{tp === 'ath' ? 'active' : ''}}" onclick="setNhBucket(null, 'ath')">👑 역사적 신고가만</button>
            </div>
            <button class="nh-toggle-pill ${{currentNhStrongOnly ? 'active' : ''}}" onclick="toggleNhStrongOnly()" title="당일 고가 대비 -1% 이내 상승 마감 종목만 보기">💪 고가마감만</button>
            <select class="select-box" style="font-weight:700; font-size:12px;" onchange="setNhDate(this.value)" title="일별 아카이브 날짜 선택">
              ${{dateOptsHtml}}
            </select>
          </div>
          <div class="nh-topbar-right">
            <input type="text" id="nhSearchInput" class="search-input" style="width:170px;" placeholder="🔍 종목 · 섹터 검색..." value="${{escapeHtml(currentNhQuery)}}" oninput="setNhQuery(this.value)" />
          </div>
        </div>
      `;

      const mobJumpHtml = `
        <div class="nh-mob-jump">
          <button onclick="document.getElementById('nhPanel_us')?.scrollIntoView({{behavior:'smooth',block:'start'}})">🇺🇸 미국 (${{tp === 'ath' ? (usSnap.athCount || 0) : (usSnap.high52Count || 0)}})</button>
          <button onclick="document.getElementById('nhPanel_jp')?.scrollIntoView({{behavior:'smooth',block:'start'}})">🇯🇵 일본 (${{tp === 'ath' ? (jpSnap.athCount || 0) : (jpSnap.high52Count || 0)}})</button>
        </div>
      `;

      _nhHoverMap = {{}};
      hideNhHover();
      const q = (currentNhQuery || '').trim().toLowerCase();
      const usPanelHtml = _nhBuildMarketPanel('us', usSnap, tp, q);
      const jpPanelHtml = _nhBuildMarketPanel('jp', jpSnap, tp, q);

      wrap.innerHTML = `${{topBarHtml}}${{mobJumpHtml}}<div class="nh-dual-grid">${{usPanelHtml}}${{jpPanelHtml}}</div>`;
    }}

    function renderUsMarketView() {{
      const wrap = document.getElementById('usMarketBodyWrap');
      if (!wrap) return;
      const ud = US_DATA || {{ indices: [], sectorEtfs: [], sectorFlows: [], stocks: [], summary: {{}}, morning: {{}} }};
      if (currentUsTab === 'MORNING') {{
        renderUsMorningView(ud, wrap);
        return;
      }}
      if (currentUsTab === 'THEMEMAP') {{
        renderUsThemeMapView(ud, wrap);
        return;
      }}
      if (currentUsTab === 'NEWHIGH') {{
        renderUsNewHighView(wrap);
        return;
      }}
      const stocks = ud.stocks || [];
      const sum = ud.summary || {{}};
      const tabTitle = currentUsTab === 'SURGE'
        ? '미국 거래량 급증 · 기관 매집 시그널'
        : (currentUsTab === 'SECTOR' ? '미국 섹터 ETF · 자금 쏠림 분석' : '미국 거래대금 · 모멘텀 TOP');

      document.getElementById('pageTitle').textContent = `🇺🇸 ${{tabTitle}}`;
      document.getElementById('pageSubtitle').textContent = `Nasdaq · Yahoo Finance 통합 · 미국 시총 상위 대형주 거래대금($B) · 20일 평균 대비 거래량 배수(RVOL) · 12개 섹터 자금 흐름`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 미국 거래일: ${{ud.tradeDate || '-'}}</span>
        <span class="meta-pill">🕒 업데이트: ${{ud.updatedAt || '-'}}</span>
        <span class="meta-pill up clickable" onclick="setUsTab('SURGE')">🔥 매집 시그널 ${{sum.accumCount || 0}}종목</span>
        <span class="meta-pill down clickable" onclick="setUsTab('SURGE')">⚠️ 대량 매도 ${{sum.distCount || 0}}종목</span>
        <span class="meta-pill">⚡ RVOL 1.5배↑ ${{sum.surgeCount || 0}}종목</span>
      `;

      if (!stocks.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🇺🇸 미국 시장 데이터가 아직 수집되지 않았습니다</h3><p><code>python us_market.py</code> 실행 시 미국 전체 상장주 거래대금·RVOL·섹터 자금 흐름이 자동 반영됩니다.</p></div>`;
        return;
      }}

      // 1) 4대 지수/반도체 ETF KPI 카드
      const idxHtml = `
        <div class="us-idx-grid">
          ${{(ud.indices || []).map(x => `
            <div class="us-idx-card">
              <div class="us-idx-top">
                <span><a href="https://www.tradingview.com/symbols/${{x.symbol}}/" target="_blank" style="color:#0f172a; text-decoration:none;">${{x.symbol}}</a> · ${{escapeHtml(x.label)}}</span>
                <span style="font-size:10.5px; color:#64748b; font-weight:700;">RVOL ${{x.rvol ? x.rvol.toFixed(2) + 'x' : '-'}}</span>
              </div>
              <div class="us-idx-price">
                <span>$${{x.price ? x.price.toFixed(2) : '-'}}</span>
                <span class="${{_usPctCls(x.chg1d)}}" style="font-size:14px;">${{_usFmtPct(x.chg1d)}}</span>
              </div>
              <div class="us-idx-sub">
                <span>5일 <b class="${{_usPctCls(x.chg5d)}}">${{_usFmtPct(x.chg5d)}}</b></span>
                <span>1개월 <b class="${{_usPctCls(x.chg1m)}}">${{_usFmtPct(x.chg1m)}}</b></span>
                <span>대금 $${{x.dollarVolB ? x.dollarVolB.toFixed(1) : '-'}}B</span>
              </div>
            </div>
          `).join('')}}
        </div>
      `;

      // 2) 12개 섹터 ETF 히트맵
      const pField = currentUsEtfPeriod === '5D' ? 'chg5d' : (currentUsEtfPeriod === '1M' ? 'chg1m' : 'chg1d');
      const pLbl = currentUsEtfPeriod === '5D' ? '5일' : (currentUsEtfPeriod === '1M' ? '1개월' : '1일');
      const sortedEtfs = [...(ud.sectorEtfs || [])].sort((a, b) => (Number(b[pField]) || -999) - (Number(a[pField]) || -999));
      const etfCardHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">🧭 미국 12개 섹터 · 반도체 ETF 히트맵 (${{pLbl}} 등락률 · 클릭 시 해당 섹터 필터)</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">${{currentUsSector ? `선택 섹터: ${{escapeHtml(currentUsSector)}} (다시 클릭하면 해제)` : '전체 섹터 표시 중'}}</div>
          </div>
          <div class="us-etf-grid">
            ${{sortedEtfs.map(e => {{
              const v = e[pField];
              const cls = (v === null || v === undefined) ? 'flat'
                : (v >= 1.5 ? 'up2' : (v > 0.1 ? 'up1' : (v <= -1.5 ? 'dn2' : (v < -0.1 ? 'dn1' : 'flat'))));
              const etfFilterKey = (e.symbol === 'SMH') ? 'SEMICON' : e.sector;
              const isAct = (currentUsSector && currentUsSector === etfFilterKey) ? 'active' : '';
              return `<div class="us-etf-tile ${{cls}} ${{isAct}}" onclick="setUsSector('${{etfFilterKey}}', true)" title="${{e.symbol}} (${{e.label}}) · 1일 ${{_usFmtPct(e.chg1d)}} / 5일 ${{_usFmtPct(e.chg5d)}} / 1개월 ${{_usFmtPct(e.chg1m)}} · RVOL ${{e.rvol || '-'}}x">
                <div style="display:flex; justify-content:space-between; font-size:11px; font-weight:800;">
                  <span>${{e.symbol}}</span>
                  <span style="opacity:0.85;">${{escapeHtml(e.label)}}</span>
                </div>
                <div style="font-size:15px; font-weight:900;">${{_usFmtPct(v)}}</div>
                <div style="font-size:10px; opacity:0.8; font-weight:700;">RVOL ${{e.rvol ? e.rvol.toFixed(2) + 'x' : '-'}} · $${{e.dollarVolB ? e.dollarVolB.toFixed(1) : '-'}}B</div>
              </div>`;
            }}).join('')}}
          </div>
        </div>
      `;

      // 3) 섹터별 자금 쏠림 (상승 거래대금 vs 하락 거래대금)
      const secFlows = ud.sectorFlows || [];
      const maxTotVol = Math.max(1, ...secFlows.map(s => s.totalVolB || 0));
      const secFlowHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">💰 미국 전체 중대형주(시총 $2B↑) 섹터별 자금 쏠림 (상승 거래대금 vs 하락 거래대금)</div>
            <div style="font-size:11px; color:#64748b; font-weight:700;">빨강: 상승 종목 거래대금 · 파랑: 하락 종목 거래대금 · 단위: 십억 달러($B)</div>
          </div>
          <div>
            ${{secFlows.map(sf => {{
              const tot = Math.max(0.01, sf.totalVolB || 0);
              const upW = (sf.upVolB / maxTotVol * 100).toFixed(1);
              const dnW = (sf.downVolB / maxTotVol * 100).toFixed(1);
              const netCls = sf.netFlowB >= 0 ? 'pct-up' : 'pct-down';
              const leadTxt = (sf.leaders || []).slice(0, 3).map(l => `${{l.symbol}}($${{l.volB.toFixed(1)}}B, ${{_usFmtPct(l.chg1d)}})`).join(' · ');
              return `<div class="us-flow-row" style="cursor:pointer;" onclick="setUsSector('${{sf.sector}}')">
                <div style="font-weight:800; color:#0f172a;">${{escapeHtml(sf.sectorKo)}} <span style="font-size:10px; color:#94a3b8;">(${{sf.count}})</span></div>
                <div style="display:flex; flex-direction:column; gap:2px;">
                  <div class="us-flow-bar-track">
                    <div style="width:${{upW}}%; background:#ef4444; height:100%;" title="상승 거래대금 $${{sf.upVolB.toFixed(2)}}B"></div>
                    <div style="width:${{dnW}}%; background:#3b82f6; height:100%;" title="하락 거래대금 $${{sf.downVolB.toFixed(2)}}B"></div>
                  </div>
                  <div style="font-size:10.5px; color:#64748b;">${{leadTxt}}</div>
                </div>
                <div style="text-align:right; font-weight:800;" class="${{netCls}}">
                  순 ${{sf.netFlowB >= 0 ? '+' : ''}}$${{sf.netFlowB.toFixed(1)}}B
                  <div style="font-size:10px; color:#64748b; font-weight:600;">상승비율 ${{sf.upRatio.toFixed(0)}}%</div>
                </div>
              </div>`;
            }}).join('')}}
          </div>
        </div>
      `;

      // 4) 핵심 종목 테이블
      const q = (document.getElementById('usSearchInput') ? document.getElementById('usSearchInput').value : '').trim().toLowerCase();
      const sortBy = document.getElementById('usSortSelect') ? document.getElementById('usSortSelect').value : 'dollarVol';
      let list = stocks.filter(s => {{
        if (currentUsSector === 'SEMICON') {{
          if (!String(s.industry || '').toLowerCase().includes('semiconductor')) return false;
        }} else if (currentUsSector && s.sector !== currentUsSector) {{
          return false;
        }}
        if (currentUsTab === 'SURGE') {{
          if (!s.signal && (s.rvol || 0) < 1.35) return false;
        }}
        if (q) {{
          const hay = `${{s.symbol}} ${{s.name}} ${{s.sectorKo}} ${{s.industry}}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }}
        return true;
      }});
      const nv = (v, def = -9999) => (v !== null && v !== undefined && !isNaN(Number(v))) ? Number(v) : def;
      list.sort((a, b) => {{
        if (sortBy === 'rvol') return nv(b.rvol) - nv(a.rvol);
        if (sortBy === 'chg1d') return nv(b.chg1d) - nv(a.chg1d);
        if (sortBy === 'chg5d') return nv(b.chg5d) - nv(a.chg5d);
        if (sortBy === 'chg1m') return nv(b.chg1m) - nv(a.chg1m);
        if (sortBy === 'turnover') return nv(b.turnoverPct) - nv(a.turnoverPct);
        return nv(b.dollarVolB) - nv(a.dollarVolB);
      }});
      if (currentUsTab === 'VOLUME' && !q && !currentUsSector) list = list.slice(0, 60);

      const tblRows = list.map((s, idx) => {{
        const sigHtml = s.signal === 'ACCUM'
          ? `<span class="us-sig-badge accum">🔥 강한 매집</span>`
          : (s.signal === 'DIST' ? `<span class="us-sig-badge dist">⚠️ 대량 매도</span>`
          : (s.signal === 'SURGE' ? `<span class="us-sig-badge surge">⚡ 거래량 급증</span>` : '<span style="color:#cbd5e1;">-</span>'));
        const rvolHtml = (s.rvol !== null && s.rvol !== undefined)
          ? (s.rvol >= 1.5 ? `<span class="us-rvol-hi">${{s.rvol.toFixed(2)}}x</span>` : `${{s.rvol.toFixed(2)}}x`)
          : '-';
        return `<tr class="${{s.signal === 'ACCUM' ? 'pe-row-r1' : ''}}">
          <td class="ctr" style="color:#64748b; font-weight:800;">${{idx + 1}}</td>
          <td class="lft">
            <a href="https://www.tradingview.com/symbols/${{s.symbol}}/" target="_blank" style="font-weight:900; color:#1d4ed8; text-decoration:none; margin-right:5px;" title="TradingView 차트 열기">${{s.symbol}}</a>
            <a href="https://finance.yahoo.com/quote/${{s.symbol}}/" target="_blank" style="color:#0f172a; font-weight:700; text-decoration:none;" title="Yahoo Finance 열기">${{escapeHtml(s.name)}}</a>
          </td>
          <td class="lft" style="font-size:11px; color:#475569;">${{escapeHtml(s.sectorKo || s.sector)}}</td>
          <td style="font-weight:800;">$${{s.price ? s.price.toFixed(2) : '-'}}</td>
          <td class="${{_usPctCls(s.chg1d)}}" style="font-weight:800;">${{_usFmtPct(s.chg1d)}}</td>
          <td class="${{_usPctCls(s.chg5d)}}">${{_usFmtPct(s.chg5d)}}</td>
          <td class="${{_usPctCls(s.chg1m)}}">${{_usFmtPct(s.chg1m)}}</td>
          <td style="font-weight:800; color:#0f172a;">$${{s.dollarVolB ? s.dollarVolB.toFixed(2) : '-'}}B</td>
          <td>${{rvolHtml}}</td>
          <td style="color:#475569;">$${{s.mcapB ? Math.round(s.mcapB).toLocaleString('ko-KR') : '-'}}B <span style="font-size:10px; color:#94a3b8;">(${{s.turnoverPct ? s.turnoverPct.toFixed(1) + '%' : '-'}})</span></td>
          <td class="ctr">${{sigHtml}}</td>
        </tr>`;
      }}).join('');

      const tableCardHtml = `
        <div class="pe-top50-card" id="usStockTableCard" style="border-top-color:#2563eb;">
          <div class="pe-top50-head" style="background:linear-gradient(135deg,#eff6ff,#f8fafc); border-bottom-color:#bfdbfe;">
            <div class="pe-top50-title" style="color:#1e3a8a;">
              <span>🇺🇸 ${{currentUsTab === 'SURGE' ? '거래량 급증 · 기관 매집/이탈 시그널' : '미국 핵심 대형주 거래대금 · 모멘텀'}} (${{list.length}}종목)</span>
              <span style="font-size:11px; color:#64748b; font-weight:600;">티커 클릭 → TradingView · 종목명 클릭 → Yahoo Finance</span>
            </div>
          </div>
          <div class="pe-tbl-wrap">
            <table class="pe-tbl">
              <thead>
                <tr>
                  <th class="ctr" style="width:36px;">#</th>
                  <th class="lft">티커 · 종목명</th>
                  <th class="lft">섹터</th>
                  <th>현재가</th>
                  <th>일간</th>
                  <th>5일(주간)</th>
                  <th>1개월</th>
                  <th>거래대금</th>
                  <th title="당일 거래량 ÷ 직전 20영업일 평균 거래량 (1.5배 이상 급증)">거래량 배수</th>
                  <th>시총 (회전율)</th>
                  <th class="ctr">수급 시그널</th>
                </tr>
              </thead>
              <tbody>${{tblRows || '<tr><td colspan="11" class="ctr" style="padding:24px; color:#94a3b8;">조건에 맞는 미국 종목이 없습니다.</td></tr>'}}</tbody>
            </table>
          </div>
        </div>
      `;

      if (currentUsTab === 'SECTOR') {{
        wrap.innerHTML = idxHtml + etfCardHtml + secFlowHtml + tableCardHtml;
      }} else {{
        wrap.innerHTML = idxHtml + etfCardHtml + tableCardHtml + secFlowHtml;
      }}
    }}

    // ================= 국내 시장 브리핑 · 테마맵 · 투자자 매매동향 · 전체 시장(KRX) & NXT · 국내 섹터 강도 보드 =================
    let currentKrTab = 'THEMEMAP'; // 'THEMEMAP' | 'BRIEFING' | 'INVESTOR'
    let currentKrInvMarket = 'KOSPI'; // 'KOSPI' | 'KOSDAQ' | 'FUT' | 'ALL'
    let currentKrInvVenue = 'COMBINED'; // 'COMBINED' | 'KRX' | 'NXT'
    let currentKrInvPreset = 'MAIN3'; // 'MAIN3' | 'INST' | 'ALL'
    let currentKrInvLines = {{ ind: true, frg: true, inst: true, fin: false, trust: false, priv: false, pension: false }};
    let currentKrInvFullDay = true; // true: 08:00~20:00 전체축, false: 현재 진행 구간 확대
    let currentKrInvShowIdx = true; // 코스피/코스닥 지수 추이 오버레이

    function selectDefaultHomeByTime() {{
      const kstH = new Date(Date.now() + 9 * 3600 * 1000).getUTCHours();
      if (kstH >= 9) selectKrMarketView('THEMEMAP');
      else selectUsMarketView('MORNING');
    }}
    let currentKrMarketMode = (KR_DATA && KR_DATA.defaultMode) ? KR_DATA.defaultMode : 'KRX'; // 'KRX' | 'NXT'
    let currentKrSnapIdx = -1; // -1 = 최신 스냅샷, 0..N-1 = 특정 시간대 스냅샷 선택
    let currentKrSsFilter = 'ALL'; // 'ALL' | 'UP' | 'DN'
    let currentKrSsSort = 'ABS'; // 'ABS' | 'DESC' | 'ASC' | 'DELTA' | 'VAL' | 'NAME'
    let currentKrSsQuery = '';
    let currentKrTmSizeBy = 'ABS'; // 'ABS' (등락폭 크기) | 'VAL' (거래대금 크기)
    let currentKrTmFilter = 'ALL'; // 'ALL' | 'UP' | 'DN'
    let currentKrTmSelectedId = ''; // 테마맵 선택된 테마 ID
    let currentKrTmStockSort = 'CHG'; // 'CHG' (오늘 강한 순) | 'MCAP' (시총 큰 순) | 'VAL' (거래대금 큰 순)
    let currentKrMmMarket = 'KOSPI200'; // 'KOSPI200' | 'KOSDAQ150' | 'ALL'
    let currentKrMmSizeBy = 'MCAP'; // 'MCAP' (시가총액 비중) | 'VAL' (거래대금 비중)
    let currentKrMmSector = ''; // '' = 전체 업종, 특정 업종명 = 해당 업종 확대
    let currentKrNqMode = 'PREV'; // 'PREV' (전일 종가 대비 %) | 'OPEN09' (09:00 개장 기준 0%) | 'OPEN08' (세션 출발 기준 0%)
    let currentKrNqSpan = 'DAY20'; // 'DAY20' (국내장 08~20시 기본) | 'FULL23' (23시간 전체 08~익07 / EDT 07~익06) | 'ZOOM' (진행구간 확대)
    let currentKrNqDualAxis = true; // true: 왼쪽 나스닥선물 / 오른쪽 코스피 이중축, false: 단일축
    let currentKrNqLines = {{ nq: true, nqEtf: true, kp: true, kq: false, es: false }};

    function updateKrControlButtons() {{
      const bB = document.getElementById('btnKrTabBriefing');
      const bT = document.getElementById('btnKrTabThemeMap');
      const bM = document.getElementById('btnKrTabMarketMap');
      const bI = document.getElementById('btnKrTabInvestor');
      const bN = document.getElementById('btnKrTabNqKospi');
      if (bB) bB.classList.toggle('active', currentKrTab === 'BRIEFING');
      if (bT) bT.classList.toggle('active', currentKrTab === 'THEMEMAP');
      if (bM) bM.classList.toggle('active', currentKrTab === 'MARKETMAP');
      if (bI) bI.classList.toggle('active', currentKrTab === 'INVESTOR');
      if (bN) bN.classList.toggle('active', currentKrTab === 'NQKOSPI');
      const mK = document.getElementById('btnKrModeKrx');
      const mN = document.getElementById('btnKrModeNxt');
      if (mK) mK.classList.toggle('active', currentKrMarketMode !== 'NXT');
      if (mN) mN.classList.toggle('active', currentKrMarketMode === 'NXT');
      if (mK && mK.parentElement) {{
        mK.parentElement.style.display = (currentKrTab === 'INVESTOR' || currentKrTab === 'NQKOSPI') ? 'none' : '';
      }}
    }}

    function setKrNqMode(m) {{ currentKrNqMode = m || 'PREV'; renderKrMarketView(); pushNavHistory(); }}
    function setKrNqSpan(sp) {{ currentKrNqSpan = sp || 'FULL23'; renderKrMarketView(); }}
    function setKrNqDualAxis(flag) {{ currentKrNqDualAxis = !!flag; renderKrMarketView(); }}
    function toggleKrNqLine(k) {{
      if (!Object.prototype.hasOwnProperty.call(currentKrNqLines, k)) return;
      currentKrNqLines[k] = !currentKrNqLines[k];
      renderKrMarketView();
    }}

    function setKrMmMarket(m) {{ currentKrMmMarket = m || 'KOSPI200'; currentKrMmSector = ''; renderKrMarketView(); pushNavHistory(); }}
    function setKrMmSizeBy(s) {{ currentKrMmSizeBy = s || 'MCAP'; renderKrMarketView(); pushNavHistory(); }}
    function setKrMmSector(sec, toggle = false) {{
      const s = sec || '';
      currentKrMmSector = (toggle && currentKrMmSector === s) ? '' : s;
      renderKrMarketView();
      pushNavHistory();
    }}

    function setKrInvMarket(m) {{ currentKrInvMarket = m || 'KOSPI'; renderKrMarketView(); pushNavHistory(); }}
    function setKrInvVenue(v) {{ currentKrInvVenue = v || 'COMBINED'; renderKrMarketView(); pushNavHistory(); }}
    function setKrInvFullDay(flag) {{ currentKrInvFullDay = !!flag; renderKrMarketView(); }}
    function toggleKrInvShowIdx() {{ currentKrInvShowIdx = !currentKrInvShowIdx; renderKrMarketView(); }}
    function setKrInvPreset(p) {{
      currentKrInvPreset = p || 'MAIN3';
      if (p === 'MAIN3') {{
        currentKrInvLines = {{ ind: true, frg: true, inst: true, fin: false, trust: false, priv: false, pension: false }};
      }} else if (p === 'INST') {{
        currentKrInvLines = {{ ind: false, frg: false, inst: true, fin: true, trust: true, priv: true, pension: true }};
      }} else {{
        currentKrInvLines = {{ ind: true, frg: true, inst: true, fin: true, trust: true, priv: true, pension: true }};
      }}
      renderKrMarketView();
      pushNavHistory();
    }}
    function toggleKrInvLine(key) {{
      if (!Object.prototype.hasOwnProperty.call(currentKrInvLines, key)) return;
      currentKrInvLines[key] = !currentKrInvLines[key];
      currentKrInvPreset = 'CUSTOM';
      renderKrMarketView();
    }}

    function selectKrMarketView(tab = null) {{
      closeMobileNav();
      currentViewMode = 'KR';
      if (tab) currentKrTab = tab;
      setScreenerVisibility(false);
      updateKrControlButtons();
      renderSidebar();
      renderKrMarketView();
      pushNavHistory();
    }}

    function setKrTab(tab) {{
      currentKrTab = tab || 'BRIEFING';
      updateKrControlButtons();
      renderKrMarketView();
      pushNavHistory();
    }}

    function setKrMarketMode(m) {{
      currentKrMarketMode = m || 'KRX';
      updateKrControlButtons();
      renderKrMarketView();
    }}
    function setKrSnapIdx(idx) {{
      currentKrSnapIdx = idx;
      renderKrSectorStrengthBoard();
    }}
    function setKrSsFilter(f) {{ currentKrSsFilter = f || 'ALL'; renderKrSectorStrengthBoard(); }}
    function setKrSsSort(s) {{ currentKrSsSort = s || 'ABS'; renderKrSectorStrengthBoard(); }}
    function setKrSsQuery(q) {{ currentKrSsQuery = q || ''; renderKrSectorStrengthBoard(); }}
    function setKrTmSizeBy(s) {{ currentKrTmSizeBy = s || 'ABS'; renderKrMarketView(); }}
    function setKrTmFilter(f) {{ currentKrTmFilter = f || 'ALL'; renderKrMarketView(); }}
    function setKrTmStockSort(s) {{ currentKrTmStockSort = s || 'CHG'; renderKrThemeMapBottom(); }}
    function selectKrTmTheme(id) {{
      if (typeof hideFloatingTips === 'function') hideFloatingTips();
      currentKrTmSelectedId = id || '';
      renderKrThemeMapBubbles();
      renderKrThemeMapBottom();
    }}

    function _krBubbleColors(v) {{
      const n = Number(v) || 0;
      if (n >= 8.0) return {{ fill: '#b91c1c', stroke: '#991b1b', text: '#ffffff' }};
      if (n >= 5.0) return {{ fill: '#dc2626', stroke: '#b91c1c', text: '#ffffff' }};
      if (n >= 2.5) return {{ fill: '#ef4444', stroke: '#dc2626', text: '#ffffff' }};
      if (n >= 1.0) return {{ fill: '#f87171', stroke: '#ef4444', text: '#ffffff' }};
      if (n > 0) return {{ fill: '#fca5a5', stroke: '#f87171', text: '#7f1d1d' }};
      if (n === 0) return {{ fill: '#cbd5e1', stroke: '#94a3b8', text: '#334155' }};
      if (n > -1.0) return {{ fill: '#93c5fd', stroke: '#60a5fa', text: '#1e3a8a' }};
      if (n > -2.5) return {{ fill: '#60a5fa', stroke: '#3b82f6', text: '#ffffff' }};
      if (n > -5.0) return {{ fill: '#2563eb', stroke: '#1d4ed8', text: '#ffffff' }};
      return {{ fill: '#1d4ed8', stroke: '#1e3a8a', text: '#ffffff' }};
    }}

    function _packKrThemeBubbles(items) {{
      // 반지름 큰 순 정렬 후 겹침 없는 원형 클러스터 패킹 (D3 circle-pack 스타일)
      const pad = 4;
      const placed = [];
      const sorted = [...items].sort((a, b) => b.r - a.r);

      const collides = (x, y, r) => {{
        for (let i = 0; i < placed.length; i++) {{
          const p = placed[i];
          const dx = x - p.x, dy = y - p.y;
          const minD = r + p.r + pad - 0.4;
          if (dx * dx + dy * dy < minD * minD) return true;
        }}
        return false;
      }};

      for (let k = 0; k < sorted.length; k++) {{
        const cur = {{ ...sorted[k], x: 0, y: 0 }};
        if (k === 0) {{
          cur.x = 0; cur.y = 0;
        }} else if (k === 1) {{
          cur.x = placed[0].r + cur.r + pad; cur.y = 0;
        }} else {{
          let best = null, bestD2 = Infinity;
          // 기존 두 원에 동시 접하는 후보점 탐색
          for (let i = 0; i < placed.length; i++) {{
            const a = placed[i];
            const ra = a.r + cur.r + pad;
            for (let j = i + 1; j < placed.length; j++) {{
              const b = placed[j];
              const rb = b.r + cur.r + pad;
              const dx = b.x - a.x, dy = b.y - a.y;
              const d = Math.hypot(dx, dy);
              if (d < 1e-6 || d > ra + rb || d < Math.abs(ra - rb)) continue;
              const ex = dx / d, ey = dy / d;
              const lx = (ra * ra - rb * rb + d * d) / (2 * d);
              const hSq = ra * ra - lx * lx;
              const h = hSq > 0 ? Math.sqrt(hSq) : 0;
              const px = a.x + lx * ex, py = a.y + lx * ey;
              const cands = [
                [px - h * ey, py + h * ex],
                [px + h * ey, py - h * ex],
              ];
              for (const [cx, cy] of cands) {{
                const d2 = cx * cx + cy * cy;
                if (d2 < bestD2 && !collides(cx, cy, cur.r)) {{
                  bestD2 = d2;
                  best = [cx, cy];
                }}
              }}
            }}
          }}
          // 보조 방사형 탐색
          if (!best) {{
            for (let i = 0; i < placed.length; i++) {{
              const a = placed[i];
              const ra = a.r + cur.r + pad;
              for (let ang = 0; ang < 16; ang++) {{
                const th = (ang / 16) * Math.PI * 2;
                const cx = a.x + ra * Math.cos(th);
                const cy = a.y + ra * Math.sin(th);
                const d2 = cx * cx + cy * cy;
                if (d2 < bestD2 && !collides(cx, cy, cur.r)) {{
                  bestD2 = d2;
                  best = [cx, cy];
                }}
              }}
            }}
          }}
          if (best) {{ cur.x = best[0]; cur.y = best[1]; }}
        }}
        placed.push(cur);
      }}
      return placed;
    }}

    function renderKrThemeMapBubbles() {{
      const box = document.getElementById('krmBubbleSvgBox');
      if (!box) return;
      const kd = KR_DATA || {{}};
      const all = (kd.sectorStrength || []).filter(x => x.id !== 'kr_top10');
      const isNxt = (currentKrMarketMode === 'NXT');
      const getVal = (x) => Number(isNxt ? x.avgNxtChg : x.avgKrxChg) || 0;
      const getAmt = (x) => Number(isNxt ? x.nxtValEok : x.krxValEok) || 0;

      let list = all.filter(x => {{
        const v = getVal(x);
        if (currentKrTmFilter === 'UP' && v <= 0) return false;
        if (currentKrTmFilter === 'DN' && v >= 0) return false;
        return true;
      }});
      if (!list.length) {{
        box.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">해당 조건의 테마가 없습니다.</div>`;
        return;
      }}

      // 기본 선택 테마 보장 (가장 등락폭이 큰 테마 자동 선택)
      if (!currentKrTmSelectedId || !list.some(x => x.id === currentKrTmSelectedId)) {{
        const top = [...list].sort((a, b) => Math.abs(getVal(b)) - Math.abs(getVal(a)))[0];
        if (top) currentKrTmSelectedId = top.id;
      }}

      const metrics = list.map(x => currentKrTmSizeBy === 'VAL' ? Math.sqrt(Math.max(1, getAmt(x))) : Math.abs(getVal(x)));
      const minM = Math.min(...metrics), maxM = Math.max(...metrics);
      const span = Math.max(0.001, maxM - minM);

      const rawNodes = list.map((x, idx) => {{
        const norm = (metrics[idx] - minM) / span;
        const r = 21 + Math.pow(norm, 0.72) * 35; // 21px ~ 56px
        return {{
          id: x.id,
          name: x.name,
          icon: x.icon || '',
          val: getVal(x),
          amt: getAmt(x),
          count: x.count,
          r,
          item: x,
        }};
      }});

      const packed = _packKrThemeBubbles(rawNodes);
      let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
      packed.forEach(p => {{
        minX = Math.min(minX, p.x - p.r);
        maxX = Math.max(maxX, p.x + p.r);
        minY = Math.min(minY, p.y - p.r);
        maxY = Math.max(maxY, p.y + p.r);
      }});
      const margin = 14;
      const vbX = (minX - margin).toFixed(1);
      const vbY = (minY - margin).toFixed(1);
      const vbW = Math.max(200, (maxX - minX + margin * 2)).toFixed(1);
      const vbH = Math.max(200, (maxY - minY + margin * 2)).toFixed(1);

      const bubblesSvg = packed.map(p => {{
        const col = _krBubbleColors(p.val);
        const isSel = (p.id === currentKrTmSelectedId);
        const pctTxt = `${{p.val > 0 ? '+' : ''}}${{p.val.toFixed(1)}}%`;
        const cleanName = p.name.replace(/\\s*·\\s*/g, '·');
        let nameLines = [];
        let fontSz = p.r >= 46 ? 12.2 : (p.r >= 36 ? 10.6 : (p.r >= 28 ? 9.2 : 7.8));
        const pctSz = p.r >= 46 ? 12.8 : (p.r >= 36 ? 11.2 : (p.r >= 28 ? 9.6 : 8.2));
        const maxChars = p.r >= 46 ? 7 : (p.r >= 36 ? 6 : (p.r >= 28 ? 5 : 4));
        if (cleanName.length <= maxChars) {{
          nameLines = [cleanName];
        }} else if (p.r >= 33 && cleanName.includes('·')) {{
          const parts = cleanName.split('·');
          const l1 = parts[0].slice(0, maxChars + 1);
          const l2 = parts.slice(1).join('·');
          nameLines = [l1, l2.length > maxChars + 1 ? l2.slice(0, maxChars) + '…' : l2];
        }} else {{
          nameLines = [cleanName.slice(0, maxChars) + '…'];
        }}

        const topStocks = (p.item.stocks || []).slice(0, 3).map(s => `${{s.name}}(${{_usFmtPct(isNxt ? s.effNxtChg : s.krxChg)}})`).join(', ');
        const tip = `[${{p.name}}] ${{isNxt ? 'NXT' : '정규장'}} ${{_usFmtPct(p.val)}}\\n• KRX ${{_usFmtPct(p.item.avgKrxChg)}} / NXT ${{_usFmtPct(p.item.avgNxtChg)}}\\n• 대금: ${{_krFmtEok(p.amt)}}\\n• 대표주: ${{topStocks}}\\n(클릭 시 오른쪽 60일 일간 차트 표시)`;

        const textHtml = nameLines.length === 2
          ? `<text x="${{p.x.toFixed(1)}}" y="${{(p.y - fontSz * 0.65).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[0])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + fontSz * 0.45).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[1])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + fontSz * 1.55).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{pctSz}}" font-weight="800" opacity="0.95">${{pctTxt}}</text>`
          : `<text x="${{p.x.toFixed(1)}}" y="${{(p.y - 2).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{fontSz}}" font-weight="900">${{escapeHtml(nameLines[0])}}</text>
             <text x="${{p.x.toFixed(1)}}" y="${{(p.y + pctSz + 1.5).toFixed(1)}}" text-anchor="middle" fill="${{col.text}}" font-size="${{pctSz}}" font-weight="800" opacity="0.95">${{pctTxt}}</text>`;

        const selRing = isSel
          ? `<circle cx="${{p.x.toFixed(1)}}" cy="${{p.y.toFixed(1)}}" r="${{(p.r + 3.2).toFixed(1)}}" fill="none" stroke="#0f172a" stroke-width="2.8" stroke-dasharray="5 3"/>`
          : '';

        return `<g class="krm-bubble-g" onclick="selectKrTmTheme('${{p.id}}')" data-tip="${{escapeHtml(tip)}}">
          ${{selRing}}
          <circle class="krm-b-main" cx="${{p.x.toFixed(1)}}" cy="${{p.y.toFixed(1)}}" r="${{p.r.toFixed(1)}}" fill="${{col.fill}}" stroke="${{isSel ? '#ffffff' : col.stroke}}" stroke-width="${{isSel ? '2.5' : '1.2'}}"/>
          ${{textHtml}}
        </g>`;
      }}).join('');

      box.innerHTML = `<svg viewBox="${{vbX}} ${{vbY}} ${{vbW}} ${{vbH}}" preserveAspectRatio="xMidYMid meet">${{bubblesSvg}}</svg>`;
      bindTooltips();
    }}

    const KRM_LINE_COLORS = ['#dc2626', '#2563eb', '#16a34a', '#d97706', '#7c3aed', '#0891b2'];

    function drawKrThemeIntradayChart(container, stocks, isNxt) {{
      if (!container) return;
      const kd = KR_DATA || {{}};
      const dates = kd.daily60Dates || [];
      const curves = kd.daily60Curves || {{}};
      const n = dates.length;
      if (n < 2) {{
        container.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">60일 일간 추이 데이터가 없습니다.</div>`;
        return;
      }}

      const series = stocks.slice(0, 6).map((s, si) => {{
        const raw = curves[s.code];
        const vals = raw ? raw.slice(0, n) : new Array(n).fill(null);
        return {{
          code: s.code,
          name: s.name,
          color: KRM_LINE_COLORS[si % KRM_LINE_COLORS.length],
          vals,
          chg: isNxt ? (s.effNxtChg ?? s.krxChg) : s.krxChg,
        }};
      }});

      const allVals = series.flatMap(s => s.vals.filter(v => v !== null && v !== undefined));
      if (!allVals.length) {{
        container.innerHTML = `<div style="padding:36px; text-align:center; color:#94a3b8; font-size:13px;">선택한 테마 종목의 60일 일간 데이터가 없습니다.</div>`;
        return;
      }}

      let yMin = Math.min(0, ...allVals);
      let yMax = Math.max(0, ...allVals);
      const yPad = Math.max(5, (yMax - yMin) * 0.12);
      yMin -= yPad;
      yMax += yPad;

      const W = 620, H = 248;
      const padL = 50, padR = 14, padT = 16, padB = 28;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const xOf = (i) => padL + (i / (n - 1)) * plotW;
      const yOf = (v) => padT + (1 - (v - yMin) / (yMax - yMin)) * plotH;

      let gridHtml = '';
      for (let g = 0; g <= 4; g++) {{
        const f = g / 4;
        const y = padT + f * plotH;
        const v = yMax - f * (yMax - yMin);
        gridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{W - padR}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        gridHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" fill="#64748b" font-weight="600">${{v > 0 ? '+' : ''}}${{Math.round(v)}}%</text>`;
      }}
      const y0 = yOf(0);
      gridHtml += `<line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{W - padR}}" y2="${{y0.toFixed(1)}}" stroke="#64748b" stroke-width="1.3" stroke-dasharray="4 3"/>`;

      const tickIdxs = [0, Math.floor((n - 1) * 0.25), Math.floor((n - 1) * 0.5), Math.floor((n - 1) * 0.75), n - 1];
      const uniqTicks = Array.from(new Set(tickIdxs));
      const xLblHtml = uniqTicks.map((ti, idx) => {{
        const mmdd = (dates[ti] || '').slice(5).replace('-', '/');
        const isLast = (idx === uniqTicks.length - 1);
        return `<text x="${{xOf(ti).toFixed(1)}}" y="${{H - 9}}" text-anchor="middle" font-size="10.5" fill="${{isLast ? '#0f172a' : '#64748b'}}" font-weight="${{isLast ? '700' : '600'}}">${{mmdd}}</text>`;
      }}).join('');

      const pathsHtml = series.map((s, si) => {{
        let d = '', started = false;
        s.vals.forEach((v, i) => {{
          if (v === null || v === undefined) {{ started = false; return; }}
          d += `${{started ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yOf(v).toFixed(1)}} `;
          started = true;
        }});
        return d ? `<path id="krmIntraPath_${{si}}" d="${{d}}" fill="none" stroke="${{s.color}}" stroke-width="2.1" stroke-linejoin="round" opacity="0.92"/>` : '';
      }}).join('');

      const dotsHtml = series.map((s, si) =>
        `<circle id="krmIntraDot_${{si}}" cx="0" cy="0" r="4" fill="${{s.color}}" stroke="#fff" stroke-width="1.8" style="display:none;"/>`
      ).join('');

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="xMidYMid meet">
          ${{gridHtml}}
          ${{pathsHtml}}
          ${{xLblHtml}}
          <line id="krmIntraCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          ${{dotsHtml}}
          <rect id="krmIntraHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>
      `;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#krmIntraHit');
      const cross = container.querySelector('#krmIntraCross');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        let idx = Math.round(((e.clientX - rect.left) / rect.width * W - padL) / plotW * (n - 1));
        idx = Math.max(0, Math.min(n - 1, idx));
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        const rowsAt = [];
        series.forEach((s, si) => {{
          const dot = container.querySelector(`#krmIntraDot_${{si}}`);
          const v = s.vals[idx];
          if (v !== null && v !== undefined) {{
            if (dot) {{ dot.setAttribute('cx', cx); dot.setAttribute('cy', yOf(v)); dot.style.display = ''; }}
            rowsAt.push({{ name: s.name, v }});
          }} else if (dot) {{
            dot.style.display = 'none';
          }}
        }});
        rowsAt.sort((a, b) => b.v - a.v);
        const lines = [`[${{dates[idx]}}] 60일 누적등락률`].concat(
          rowsAt.map(r => `• ${{r.name}}: ${{r.v > 0 ? '+' : ''}}${{r.v.toFixed(1)}}%`)
        );
        tipBox.textContent = lines.join('\\n');
        tipBox.style.display = 'block';
        positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none';
        series.forEach((_s, si) => {{
          const dot = container.querySelector(`#krmIntraDot_${{si}}`);
          if (dot) dot.style.display = 'none';
        }});
        tipBox.style.display = 'none';
      }};
    }}

    function highlightKrIntraLine(activeSi) {{
      for (let i = 0; i < 6; i++) {{
        const p = document.getElementById(`krmIntraPath_${{i}}`);
        if (!p) continue;
        if (activeSi < 0) {{
          p.setAttribute('stroke-width', '2.1');
          p.setAttribute('opacity', '0.92');
        }} else if (i === activeSi) {{
          p.setAttribute('stroke-width', '3.6');
          p.setAttribute('opacity', '1');
        }} else {{
          p.setAttribute('stroke-width', '1.4');
          p.setAttribute('opacity', '0.25');
        }}
      }}
    }}

    function renderKrThemeMapBottom() {{
      const host = document.getElementById('krmThemeIntradayCard');
      if (!host) return;
      const kd = KR_DATA || {{}};
      const all = kd.sectorStrength || [];
      const item = all.find(x => x.id === currentKrTmSelectedId) || all[0];
      if (!item) return;

      const isNxt = (currentKrMarketMode === 'NXT');
      const avgChg = isNxt ? item.avgNxtChg : item.avgKrxChg;
      const flowMcaps = (FLOW_DATA && FLOW_DATA.marketCaps) ? FLOW_DATA.marketCaps : {{}};
      const getKrMcap = (s) => Number(s.mcapEok ?? flowMcaps[s.code] ?? 0) || 0;
      const fmtKrMcap = (eok) => {{
        if (!eok || eok <= 0) return '';
        if (eok >= 10000) return `${{(eok / 10000).toFixed(eok >= 100000 ? 0 : 1)}}조`;
        return `${{Math.round(eok).toLocaleString('ko-KR')}}억`;
      }};
      const sortedStocks = [...(item.stocks || [])].sort((a, b) => {{
        if (currentKrTmStockSort === 'MCAP') {{
          const ma = getKrMcap(a), mb = getKrMcap(b);
          if (mb !== ma) return mb - ma;
          return (Number(isNxt ? b.nxtValEok : b.krxValEok) || 0) - (Number(isNxt ? a.nxtValEok : a.krxValEok) || 0);
        }}
        if (currentKrTmStockSort === 'VAL') {{
          const va = Number(isNxt ? a.nxtValEok : a.krxValEok) || 0;
          const vb = Number(isNxt ? b.nxtValEok : b.krxValEok) || 0;
          return vb - va;
        }}
        const ca = isNxt ? (a.effNxtChg ?? -999) : (a.krxChg ?? -999);
        const cb = isNxt ? (b.effNxtChg ?? -999) : (b.krxChg ?? -999);
        return cb - ca;
      }});
      const chartStocks = sortedStocks.slice(0, 6);

      const d60Map = kd.daily60Curves || {{}};
      const d60Dates = kd.daily60Dates || [];
      const d60Range = d60Dates.length >= 2
        ? `${{d60Dates[0].slice(5).replace('-', '/')}} ~ ${{d60Dates[d60Dates.length - 1].slice(5).replace('-', '/')}}`
        : '';

      const legHtml = sortedStocks.map((s, si) => {{
        const inChart = si < 6;
        const col = KRM_LINE_COLORS[si % KRM_LINE_COLORS.length];
        const chg = isNxt ? (s.effNxtChg ?? s.krxChg) : s.krxChg;
        const price = (isNxt && s.nxtPrice) ? s.nxtPrice : s.krxPrice;
        const cArr = d60Map[s.code];
        const ret60 = (cArr && cArr.length) ? cArr[cArr.length - 1] : null;
        const ret60Html = (ret60 !== null && ret60 !== undefined)
          ? `<span class="${{_usPctCls(ret60)}}" style="font-size:11px; font-weight:800; opacity:0.9;">(${{ret60 > 0 ? '+' : ''}}${{Math.round(ret60)}}%)</span>`
          : '';
        const markerHtml = inChart
          ? `<span class="krm-leg-swatch" style="background:${{col}};"></span>`
          : `<span class="krm-leg-rank">${{si + 1}}</span>`;
        const hoverAttr = inChart
          ? `onmouseenter="highlightKrIntraLine(${{si}})" onmouseleave="highlightKrIntraLine(-1)"`
          : '';
        const mcStr = fmtKrMcap(getKrMcap(s));
        return `<a class="krm-leg-item" href="https://stock.naver.com/domestic/stock/${{s.code}}/price" target="_blank" rel="noopener noreferrer" data-live-code="${{s.code}}" data-live-name="${{escapeHtml(s.name)}}" ${{hoverAttr}}>
          <div class="krm-leg-top">
            <span style="display:flex; align-items:center; gap:7px; min-width:0;">
              ${{markerHtml}}
              <b style="color:#0f172a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${{escapeHtml(s.name)}}</b>
              <span style="font-size:10.5px; color:#94a3b8; font-weight:600;">${{s.code}}</span>
              ${{mcStr ? `<span style="font-size:10px; color:#64748b; font-weight:700; flex-shrink:0;">${{mcStr}}</span>` : ''}}
            </span>
            <span style="display:flex; align-items:center; gap:7px; flex-shrink:0; font-variant-numeric:tabular-nums;">
              <span class="${{_usPctCls(chg)}}" style="font-size:12px; font-weight:800; color:#334155;">${{price ? Number(price).toLocaleString('ko-KR') + '원' : '-'}}</span>
              <b class="${{_usPctCls(chg)}}" style="min-width:54px; text-align:right;">${{_usFmtPct(chg)}}</b>
              ${{ret60Html}}
            </span>
          </div>
          ${{s.desc ? `<div class="krm-leg-desc">${{escapeHtml(s.desc)}}</div>` : ''}}
        </a>`;
      }}).join('');

      host.innerHTML = `
        <div class="krm-tm-head">
          <div style="display:flex; align-items:center; gap:7px; flex-wrap:wrap;">
            <span style="font-size:15px; font-weight:900; color:#0f172a;">${{item.icon || ''}} ${{escapeHtml(item.name)}}</span>
            <span class="usm-pop-chg ${{avgChg > 0 ? 'up' : (avgChg < 0 ? 'dn' : 'flat')}}">${{isNxt ? 'NXT' : '정규장'}} ${{_usFmtPct(avgChg)}}</span>
            <span style="font-size:11px; color:#64748b; font-weight:700;">60일 누적등락률 ${{d60Range ? '(' + d60Range + ')' : ''}}</span>
          </div>
          <div style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentKrTmStockSort === 'CHG' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setKrTmStockSort('CHG')">강한 순</button>
              <button class="flow-mode-btn ${{currentKrTmStockSort === 'MCAP' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setKrTmStockSort('MCAP')">시총 순</button>
              <button class="flow-mode-btn ${{currentKrTmStockSort === 'VAL' ? 'active' : ''}}" style="padding:3px 8px; font-size:11px;" onclick="setKrTmStockSort('VAL')">대금 순</button>
            </div>
            <button class="usm-link-btn" onclick="openKrThemeModal('${{item.id}}')">뉴스·상세 ↗</button>
          </div>
        </div>
        <div class="krm-intra-grid">
          <div class="krm-intra-svg-wrap" id="krmThemeIntradaySvg"></div>
          <div>
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:5px; font-size:11.5px; font-weight:800; color:#334155;">
              <span>🇰🇷 선택 테마 관련주 (${{sortedStocks.length}}종목 · 상위 6종목 차트 · ( ) 60일 수익률)</span>
              <span style="font-size:10.5px; color:#64748b; font-weight:600;">호버→선 강조·실시간주가</span>
            </div>
            <div class="krm-leg-list">${{legHtml}}</div>
          </div>
        </div>
      `;

      drawKrThemeIntradayChart(document.getElementById('krmThemeIntradaySvg'), chartStocks, isNxt);
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    function _buildKrIdxSparkSvg(x, uid) {{
      const pts = (x && Array.isArray(x.spark)) ? x.spark : [];
      if (pts.length < 2) return '';
      const vals = pts.map(p => Number(p[1])).filter(v => !Number.isNaN(v));
      if (vals.length < 2) return '';
      const isFx = x.code === 'USDKRW';
      const prevC = (x.prevClose !== null && x.prevClose !== undefined && !Number.isNaN(Number(x.prevClose)))
        ? Number(x.prevClose)
        : vals[0];
      const c = Number(x.chgPct || 0);
      const strokeCol = c > 0 ? '#dc2626' : (c < 0 ? '#2563eb' : '#64748b');
      const fillTop = c > 0 ? 'rgba(220,38,38,0.22)' : (c < 0 ? 'rgba(37,99,235,0.22)' : 'rgba(100,116,139,0.16)');
      const fillBot = c > 0 ? 'rgba(220,38,38,0.01)' : (c < 0 ? 'rgba(37,99,235,0.01)' : 'rgba(100,116,139,0.01)');

      const W = 152, H = 48, padX = 3, padY = 4;
      const plotW = W - padX * 2;
      const plotH = H - padY * 2;
      let vMin = Math.min(...vals, prevC);
      let vMax = Math.max(...vals, prevC);
      const span = Math.max(vMax - vMin, Math.abs(prevC) * 0.0012 || 0.5);
      vMin -= span * 0.08;
      vMax += span * 0.08;
      const xAt = (i) => padX + (i / Math.max(1, pts.length - 1)) * plotW;
      const yAt = (v) => padY + ((vMax - v) / Math.max(1e-6, vMax - vMin)) * plotH;

      const coords = pts.map((p, i) => [xAt(i), yAt(Number(p[1]))]);
      const lineD = coords.map((pt, i) => `${{i === 0 ? 'M' : 'L'}}${{pt[0].toFixed(1)}},${{pt[1].toFixed(1)}}`).join(' ');
      const lastPt = coords[coords.length - 1];
      const baseY = H - padY;
      const areaD = `${{lineD}} L${{lastPt[0].toFixed(1)}},${{baseY.toFixed(1)}} L${{coords[0][0].toFixed(1)}},${{baseY.toFixed(1)}} Z`;
      const prevY = yAt(prevC);
      const gradId = `krSpkG_${{uid}}`;

      const hiVal = (x.dayHigh !== null && x.dayHigh !== undefined) ? Number(x.dayHigh) : Math.max(...vals);
      const loVal = (x.dayLow !== null && x.dayLow !== undefined) ? Number(x.dayLow) : Math.min(...vals);
      const fmtHL = (v) => Number(v).toLocaleString('ko-KR', {{ minimumFractionDigits: isFx ? 1 : 2, maximumFractionDigits: isFx ? 1 : 2 }});
      const tStart = pts[0][0] || '';
      const tEnd = pts[pts.length - 1][0] || '';
      const tipTxt = `${{x.label}} 오늘 흐름 (${{tStart}}~${{tEnd}}) · 전일종가 ${{fmtHL(prevC)}} · 고 ${{fmtHL(hiVal)}} / 저 ${{fmtHL(loVal)}}`;

      return `
        <div class="kr-idx-spark-box" title="${{escapeHtml(tipTxt)}}">
          <svg class="kr-idx-spark-svg" viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="none" aria-label="${{escapeHtml(x.label)}} 장중 흐름">
            <defs>
              <linearGradient id="${{gradId}}" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stop-color="${{fillTop}}"/>
                <stop offset="100%" stop-color="${{fillBot}}"/>
              </linearGradient>
            </defs>
            <line x1="${{padX}}" y1="${{prevY.toFixed(1)}}" x2="${{(W - padX).toFixed(1)}}" y2="${{prevY.toFixed(1)}}" stroke="#94a3b8" stroke-width="1" stroke-dasharray="3 2.5" opacity="0.85"/>
            <path d="${{areaD}}" fill="url(#${{gradId}})"/>
            <path d="${{lineD}}" fill="none" stroke="${{strokeCol}}" stroke-width="1.85" stroke-linecap="round" stroke-linejoin="round"/>
            <circle cx="${{lastPt[0].toFixed(1)}}" cy="${{lastPt[1].toFixed(1)}}" r="2.8" fill="${{strokeCol}}" stroke="#ffffff" stroke-width="1.3"/>
          </svg>
          <div class="kr-idx-spark-hl">
            <span><b style="color:#dc2626;">고</b> ${{fmtHL(hiVal)}}</span>
            <span><b style="color:#2563eb;">저</b> ${{fmtHL(loVal)}}</span>
          </div>
        </div>
      `;
    }}

    function _buildKrIdxStripHtml(kd, pcOnly = false) {{
      const idxs = (kd && kd.indices) ? kd.indices : [];
      if (!idxs.length) return '';
      return `
        <div class="us-idx-grid${{pcOnly ? ' kr-idx-pc-only' : ''}}">
          ${{idxs.map((x, idxNum) => {{
            const c = x.chgPct;
            const dirCls = (c > 0) ? 'up' : ((c < 0) ? 'dn' : '');
            const isFx = x.code === 'USDKRW';
            const pTxt = x.price !== null && x.price !== undefined
              ? (isFx ? `${{Number(x.price).toLocaleString('ko-KR', {{ minimumFractionDigits: 1, maximumFractionDigits: 1 }})}}원` : Number(x.price).toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}))
              : '-';
            const absTxt = x.absChg !== null && x.absChg !== undefined
              ? `${{Number(x.absChg) > 0 ? '+' : ''}}${{Number(x.absChg).toLocaleString('ko-KR', {{ minimumFractionDigits: isFx ? 1 : 2, maximumFractionDigits: isFx ? 1 : 2 }})}}`
              : '';
            const sparkHtml = _buildKrIdxSparkSvg(x, `${{x.code || idxNum}}_${{idxNum}}`);
            return `<a class="usm-idx-card ${{dirCls}}" href="${{escapeHtml(x.url)}}" target="_blank" rel="noopener noreferrer">
              <div class="usm-idx-name">
                <span>${{escapeHtml(x.label)}}</span>
                <span style="font-size:10.5px; color:#64748b; font-weight:700;">${{escapeHtml(x.desc || '')}}</span>
              </div>
              <div class="kr-idx-body">
                <div class="kr-idx-left">
                  <div class="usm-idx-val">${{pTxt}}</div>
                  <div class="usm-idx-chg ${{_usPctCls(c)}}">
                    <span>${{_usFmtPct(c)}}</span>
                    <span style="font-size:11.5px; opacity:0.85;">${{absTxt}}</span>
                  </div>
                  <div class="usm-idx-meta"><span>${{escapeHtml(x.tradedAt || '')}}</span></div>
                </div>
                ${{sparkHtml}}
              </div>
            </a>`;
          }}).join('')}}
        </div>
      `;
    }}

    function renderKrThemeMapView(kd, wrap) {{
      const isNxt = (currentKrMarketMode === 'NXT');
      const all = (kd.sectorStrength || []).filter(x => x.id !== 'kr_top10');
      const upCnt = all.filter(x => (Number(isNxt ? x.avgNxtChg : x.avgKrxChg) || 0) > 0).length;
      const dnCnt = all.filter(x => (Number(isNxt ? x.avgNxtChg : x.avgKrxChg) || 0) < 0).length;

      document.getElementById('pageTitle').textContent = '🫧 국내 테마맵 · 60일 추이';
      document.getElementById('pageSubtitle').textContent = '등락폭(또는 거래대금)에 비례하는 원형 테마 버블맵 · 버블 클릭 시 오른쪽에 관련 종목 60일 누적등락률 일간 차트 표시';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 기준일: ${{kd.tradeDate || '-'}}</span>
        <span class="meta-pill" style="background:#fffbeb; color:#b45309; border-color:#fcd34d;">${{isNxt ? '⚡ NXT 시간외 기준' : '🏛️ KRX 정규장 기준'}}</span>
        <span class="meta-pill">🫧 ${{all.length}}개 테마 (상승 ${{upCnt}} / 하락 ${{dnCnt}})</span>
        <span class="meta-pill">🕒 업데이트: ${{kd.updatedAt || '-'}}</span>
      `;

      if (!all.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🫧 국내 테마맵 데이터가 없습니다</h3><p><code>python kr_market.py</code> 실행 시 테마맵과 일중 추이가 자동 반영됩니다.</p></div>`;
        return;
      }}

      const bubbleCardHtml = `
        <div class="usm-card">
          <div class="krm-tm-head">
            <div style="font-size:13px; font-weight:900; color:#0f172a;">
              🫧 국내 주요 테마 버블맵 <span style="font-size:11.5px; color:#64748b; font-weight:600;">· 많이 오르거나 내린 테마일수록 큰 원 · 클릭 시 오른쪽 60일 추이 표시</span>
            </div>
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              <div class="flow-mode-group">
                <button class="flow-mode-btn ${{currentKrTmSizeBy === 'ABS' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setKrTmSizeBy('ABS')">등락폭 크기</button>
                <button class="flow-mode-btn ${{currentKrTmSizeBy === 'VAL' ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setKrTmSizeBy('VAL')">거래대금 크기</button>
              </div>
              <button class="usm-ss-pill ${{currentKrTmFilter === 'ALL' ? 'active-all' : ''}}" onclick="setKrTmFilter('ALL')">전체 ${{all.length}}</button>
              <button class="usm-ss-pill up ${{currentKrTmFilter === 'UP' ? 'active-up' : ''}}" onclick="setKrTmFilter('UP')">▲ 상승 ${{upCnt}}</button>
              <button class="usm-ss-pill dn ${{currentKrTmFilter === 'DN' ? 'active-dn' : ''}}" onclick="setKrTmFilter('DN')">▼ 하락 ${{dnCnt}}</button>
            </div>
          </div>
          <div class="krm-bubble-wrap" id="krmBubbleSvgBox"></div>
        </div>
      `;

      const bottomCardHtml = `<div class="usm-card" id="krmThemeIntradayCard"></div>`;
      wrap.innerHTML = _buildKrIdxStripHtml(kd, true) + `<div class="krm-tm-split">${{bubbleCardHtml}}${{bottomCardHtml}}</div>`;
      renderKrThemeMapBubbles();
      renderKrThemeMapBottom();
    }}

    function _krFmtEok(v) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      if (n >= 10000) return `${{(n / 10000).toFixed(2)}}조`;
      if (n >= 100) return `${{Math.round(n).toLocaleString('ko-KR')}}억`;
      return `${{n.toFixed(1)}}억`;
    }}

    function openKrThemeModal(themeId) {{
      const list = (KR_DATA && KR_DATA.sectorStrength) || [];
      const item = list.find(x => x.id === themeId);
      if (!item) return;
      const modal = document.getElementById('usThemeModal');
      const titleEl = document.getElementById('usThemeModalTitle');
      const bodyEl = document.getElementById('usThemeModalBody');
      if (!modal || !titleEl || !bodyEl) return;

      const isNxt = (currentKrMarketMode === 'NXT');
      const mainAvg = isNxt ? item.avgNxtChg : item.avgKrxChg;
      const subAvg = isNxt ? item.avgKrxChg : item.avgNxtChg;
      const mainCls = mainAvg > 0 ? 'up' : (mainAvg < 0 ? 'dn' : 'flat');
      const dVal = isNxt ? item.deltaNxtChg : item.deltaKrxChg;
      const dBadge = (dVal !== null && dVal !== undefined)
        ? `<span style="font-size:11.5px; font-weight:800; padding:2px 7px; border-radius:6px; background:${{dVal >= 0 ? '#fef2f2' : '#eff6ff'}}; color:${{dVal >= 0 ? '#dc2626' : '#2563eb'}};">직전대비 ${{dVal >= 0 ? '▲+' : '▼'}}${{Math.abs(dVal).toFixed(2)}}%p</span>`
        : '';

      titleEl.innerHTML = `
        <span>${{item.icon || '📊'}} ${{escapeHtml(item.name)}}</span>
        <span class="usm-pop-chg ${{mainCls}}">${{isNxt ? 'NXT' : 'KRX'}} ${{_usFmtPct(mainAvg)}}</span>
        <span style="font-size:12px; color:#64748b; font-weight:700;">${{isNxt ? 'KRX' : 'NXT'}} <b class="${{_usPctCls(subAvg)}}">${{_usFmtPct(subAvg)}}</b></span>
        ${{dBadge}}
      `;

      const sortedStocks = [...(item.stocks || [])].sort((a, b) => {{
        const va = isNxt ? (a.effNxtChg ?? -999) : (a.krxChg ?? -999);
        const vb = isNxt ? (b.effNxtChg ?? -999) : (b.krxChg ?? -999);
        return vb - va;
      }});

      const rowsHtml = sortedStocks.map((s, idx) => {{
        const mainChg = (isNxt && s.nxtChg !== null && s.nxtChg !== undefined) ? s.nxtChg : s.krxChg;
        const mainPrice = (isNxt && s.nxtPrice) ? s.nxtPrice : s.krxPrice;
        const chgCls = (mainChg > 0) ? 'up' : ((mainChg < 0) ? 'dn' : 'flat');
        const naverUrl = `https://stock.naver.com/domestic/stock/${{s.code}}/price`;
        const krNewsUrl = `https://news.google.com/search?q=${{encodeURIComponent(s.name + ' 주가')}}&hl=ko&gl=KR&ceid=KR:ko`;
        return `
          <div class="usm-pop-stock">
            <div class="usm-pop-top">
              <div class="usm-pop-name-wrap">
                <span style="font-size:11px; color:#94a3b8; font-weight:900;">${{idx + 1}}</span>
                <a class="usm-pop-sym" href="${{naverUrl}}" target="_blank" rel="noopener noreferrer" data-live-code="${{s.code}}" data-live-name="${{escapeHtml(s.name)}}">${{escapeHtml(s.name)}}</a>
                <span class="usm-pop-eng">${{s.code}} · ${{escapeHtml(s.market || 'KOSPI')}}</span>
                ${{s.hasNxt ? `<span style="font-size:10px; font-weight:800; background:#fef3c7; color:#b45309; padding:1px 5px; border-radius:4px;">NXT</span>` : ''}}
              </div>
              <div class="usm-pop-metrics">
                <span style="font-size:13px; font-weight:800; color:#0f172a;">${{mainPrice ? Number(mainPrice).toLocaleString('ko-KR') + '원' : '-'}}</span>
                <span class="usm-pop-chg ${{chgCls}}">${{_usFmtPct(mainChg)}}</span>
              </div>
            </div>
            <div style="display:flex; gap:10px; font-size:11px; color:#64748b; font-weight:700; flex-wrap:wrap;">
              <span>🏛️ KRX 정규 <b class="${{_usPctCls(s.krxChg)}}">${{_usFmtPct(s.krxChg)}}</b>${{s.krxValEok ? ` (${{_krFmtEok(s.krxValEok)}})` : ''}}</span>
              <span>⚡ NXT <b class="${{_usPctCls(s.nxtChg)}}">${{s.hasNxt ? _usFmtPct(s.nxtChg) : '미거래'}}</b>${{s.nxtValEok ? ` (${{_krFmtEok(s.nxtValEok)}})` : ''}}</span>
            </div>
            ${{s.desc ? `<div class="usm-pop-desc">📌 ${{escapeHtml(s.desc)}}</div>` : ''}}
            <div class="usm-pop-actions">
              <a class="usm-pop-act" href="${{naverUrl}}" target="_blank" rel="noopener noreferrer" data-live-code="${{s.code}}" data-live-name="${{escapeHtml(s.name)}}">📊 네이버 증권 ↗</a>
              <a class="usm-pop-act" href="${{krNewsUrl}}" target="_blank" rel="noopener noreferrer">📰 최신 뉴스 ↗</a>
            </div>
          </div>
        `;
      }}).join('');

      const tNews = item.news || [];
      const themeNewsHtml = tNews.length ? `
        <div style="margin-top:14px;">
          <div style="font-size:12.5px; font-weight:900; color:#0f172a; margin-bottom:7px;">📰 [${{escapeHtml(item.name)}}] 최근 주요 뉴스</div>
          <div class="usm-news-list">
            ${{tNews.map(n => `
              <a class="usm-news-item" style="padding:8px 10px;" href="${{escapeHtml(n.link)}}" target="_blank" rel="noopener noreferrer">
                <div style="min-width:0; flex:1;">
                  <div class="usm-news-title" style="font-size:12.5px;">${{escapeHtml(n.title)}}</div>
                  <div class="usm-news-meta">
                    <span class="usm-press-badge">${{escapeHtml(n.press)}}</span>
                    <span>${{escapeHtml(n.pubKst || '')}}</span>
                  </div>
                </div>
                <span style="color:#94a3b8; font-size:13px; font-weight:800; flex-shrink:0;">↗</span>
              </a>
            `).join('')}}
          </div>
        </div>
      ` : '';

      bodyEl.innerHTML = `
        <div style="font-size:12.5px; font-weight:900; color:#0f172a; margin-bottom:8px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:4px;">
          <span>🇰🇷 국내 테마 구성 종목 (${{sortedStocks.length}}종목 · 종목명 호버 시 네이버 실시간 주가)</span>
          <span style="font-size:11px; color:#64748b; font-weight:600;">${{isNxt ? 'NXT 상승률순' : 'KRX 전체 상승률순'}}</span>
        </div>
        <div class="usm-mini-list" style="gap:8px;">${{rowsHtml}}</div>
        ${{themeNewsHtml}}
      `;
      modal.classList.add('open');
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    function renderKrSectorStrengthBoard() {{
      const host = document.getElementById('krmSectorStrengthBody');
      if (!host) return;
      const all = (KR_DATA && KR_DATA.sectorStrength) || [];
      if (!all.length) {{
        host.innerHTML = `<div style="padding:18px; text-align:center; color:#94a3b8; font-size:13px;">국내 섹터 강도 데이터가 없습니다.</div>`;
        return;
      }}
      const snaps = (KR_DATA && KR_DATA.intradaySnapshots) || [];
      const activeIdx = (currentKrSnapIdx >= 0 && currentKrSnapIdx < snaps.length) ? currentKrSnapIdx : (snaps.length - 1);
      const isViewingPast = (snaps.length > 0 && activeIdx >= 0 && activeIdx < snaps.length - 1);
      const activeSnap = activeIdx >= 0 ? snaps[activeIdx] : null;
      const prevSnap = activeIdx >= 1 ? snaps[activeIdx - 1] : null;
      const isNxt = (currentKrMarketMode === 'NXT');

      const getVal = (x) => {{
        if (isViewingPast && activeSnap) {{
          const m = isNxt ? (activeSnap.sectorsNxt || activeSnap.sectors || {{}}) : (activeSnap.sectorsKrx || activeSnap.sectors || {{}});
          if (m[x.id] !== undefined && m[x.id] !== null) return Number(m[x.id]);
        }}
        return Number(isNxt ? x.avgNxtChg : x.avgKrxChg) || 0;
      }};
      const getDelta = (x) => {{
        if (!prevSnap) return null;
        const curV = getVal(x);
        const pm = isNxt ? (prevSnap.sectorsNxt || prevSnap.sectors || {{}}) : (prevSnap.sectorsKrx || prevSnap.sectors || {{}});
        const prevV = pm[x.id];
        if (prevV === undefined || prevV === null) return null;
        return Number((curV - Number(prevV)).toFixed(2));
      }};

      const upAll = all.filter(x => getVal(x) > 0).length;
      const dnAll = all.filter(x => getVal(x) < 0).length;

      const q = (currentKrSsQuery || '').trim().toLowerCase();
      let list = all.filter(x => {{
        const v = getVal(x);
        if (currentKrSsFilter === 'UP' && v <= 0) return false;
        if (currentKrSsFilter === 'DN' && v >= 0) return false;
        if (q) {{
          const hay = `${{x.name}} ${{(x.stocks || []).map(s => s.name + ' ' + s.code).join(' ')}}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }}
        return true;
      }});

      list.sort((a, b) => {{
        const va = getVal(a), vb = getVal(b);
        if (currentKrSsSort === 'DESC') return vb - va;
        if (currentKrSsSort === 'ASC') return va - vb;
        if (currentKrSsSort === 'DELTA') return (getDelta(b) ?? -999) - (getDelta(a) ?? -999);
        if (currentKrSsSort === 'VAL') return (Number(isNxt ? b.nxtValEok : b.krxValEok) || 0) - (Number(isNxt ? a.nxtValEok : a.krxValEok) || 0);
        if (currentKrSsSort === 'NAME') return String(a.name).localeCompare(String(b.name), 'ko');
        return Math.abs(vb) - Math.abs(va);
      }});

      // 시간대 스냅샷 선택 타임라인 바
      const snapBarHtml = snaps.length ? `
        <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap; margin-bottom:10px; padding:7px 10px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:9px;">
          <span style="font-size:11.5px; font-weight:900; color:#334155;">🕒 시간대별 스냅샷:</span>
          ${{snaps.map((sp, i) => {{
            const isAct = (i === activeIdx);
            const isLast = (i === snaps.length - 1);
            return `<button class="usm-ss-pill ${{isAct ? 'active-all' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setKrSnapIdx(${{isLast ? -1 : i}})">${{escapeHtml(sp.label)}}${{isLast ? ' · 최신' : ''}}</button>`;
          }}).join('')}}
          ${{prevSnap ? `<span style="font-size:11px; color:#64748b; font-weight:700; margin-left:auto;">각 셀 하단 ▲/▼ = <b>${{escapeHtml(prevSnap.label)}}</b> 대비 변화</span>` : `<span style="font-size:11px; color:#64748b; font-weight:600; margin-left:auto;">다음 업데이트부터 직전 시간대 대비 ▲/▼ 변화 표시</span>`}}
        </div>
      ` : '';

      const toolbarHtml = `
        <div class="usm-ss-toolbar">
          <div class="usm-ss-filters">
            <button class="usm-ss-pill ${{currentKrSsFilter === 'ALL' ? 'active-all' : ''}}" onclick="setKrSsFilter('ALL')">전체 ${{all.length}}</button>
            <button class="usm-ss-pill up ${{currentKrSsFilter === 'UP' ? 'active-up' : ''}}" onclick="setKrSsFilter('UP')">▲ 상승 ${{upAll}}</button>
            <button class="usm-ss-pill dn ${{currentKrSsFilter === 'DN' ? 'active-dn' : ''}}" onclick="setKrSsFilter('DN')">▼ 하락 ${{dnAll}}</button>
            <div class="flow-mode-group" style="margin-left:2px;">
              <button class="flow-mode-btn ${{!isNxt ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setKrMarketMode('KRX')">🏛️ 전체 시장(KRX)</button>
              <button class="flow-mode-btn ${{isNxt ? 'active' : ''}}" style="padding:3px 9px; font-size:11.5px;" onclick="setKrMarketMode('NXT')">⚡ NXT</button>
            </div>
          </div>
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
            <input type="text" class="search-input" style="width:155px; padding:4px 9px; font-size:12px;" placeholder="🔍 테마·종목명 검색" value="${{escapeHtml(currentKrSsQuery)}}" oninput="setKrSsQuery(this.value)" />
            <select class="select-box" style="padding:4px 8px; font-size:12px; font-weight:700;" onchange="setKrSsSort(this.value)">
              <option value="ABS" ${{currentKrSsSort === 'ABS' ? 'selected' : ''}}>등락폭 큰 순</option>
              <option value="DESC" ${{currentKrSsSort === 'DESC' ? 'selected' : ''}}>상승률 높은 순</option>
              <option value="ASC" ${{currentKrSsSort === 'ASC' ? 'selected' : ''}}>하락률 큰 순</option>
              ${{prevSnap ? `<option value="DELTA" ${{currentKrSsSort === 'DELTA' ? 'selected' : ''}}>직전 대비 급강세순</option>` : ''}}
              <option value="VAL" ${{currentKrSsSort === 'VAL' ? 'selected' : ''}}>거래대금 큰 순</option>
              <option value="NAME" ${{currentKrSsSort === 'NAME' ? 'selected' : ''}}>가나다 순</option>
            </select>
          </div>
        </div>
      `;

      const gridHtml = list.length ? `
        <div class="usm-ss-grid">
          ${{list.map(x => {{
            const v = getVal(x);
            const dv = getDelta(x);
            const lvl = _usSsLevelClass(v);
            const valEok = isNxt ? x.nxtValEok : x.krxValEok;
            const deltaHtml = (dv !== null && Math.abs(dv) >= 0.05)
              ? `<span style="display:inline-block; margin-left:4px; padding:0 4px; border-radius:4px; font-size:9.5px; font-weight:900; background:rgba(255,255,255,0.85); color:${{dv > 0 ? '#dc2626' : '#2563eb'}};">${{dv > 0 ? '▲+' : '▼'}}${{Math.abs(dv).toFixed(1)}}</span>`
              : '';
            const valSub = valEok ? ` · ${{_krFmtEok(valEok)}}` : '';
            return `<div class="usm-ss-tile ${{lvl}}" onclick="openKrThemeModal('${{x.id}}')" title="${{escapeHtml(x.name)}} · KRX ${{_usFmtPct(x.avgKrxChg)}} / NXT ${{_usFmtPct(x.avgNxtChg)}}${{dv !== null ? ` · 직전대비 ${{dv >= 0 ? '+' : ''}}${{dv.toFixed(2)}}%p` : ''}}">
              <div class="usm-ss-tname"><span>${{x.icon || '📊'}}</span><span>${{escapeHtml(x.name)}}</span></div>
              <div class="usm-ss-tpct">${{_usFmtPct(v)}}${{deltaHtml}}</div>
              <div class="usm-ss-tcnt">${{x.count}}종목${{valSub}} ›</div>
            </div>`;
          }}).join('')}}
        </div>
      ` : `<div style="padding:22px; text-align:center; color:#94a3b8; font-size:13px;">검색 조건에 맞는 국내 테마가 없습니다.</div>`;

      host.innerHTML = snapBarHtml + toolbarHtml + gridHtml;
    }}

    // ================= 당일(08:00~20:00) 투자자 매매동향 차트 & HTS 요약표 =================
    const KR_INV_META = [
      {{ key: 'frg', label: '외국인', color: '#dc2626', width: 2.6 }},
      {{ key: 'inst', label: '기관계', color: '#2563eb', width: 2.6 }},
      {{ key: 'ind', label: '개인', color: '#16a34a', width: 2.4 }},
      {{ key: 'fin', label: '금융투자', color: '#d97706', width: 1.9 }},
      {{ key: 'trust', label: '투신', color: '#7c3aed', width: 1.9 }},
      {{ key: 'pension', label: '연기금등', color: '#0d9488', width: 1.9 }},
      {{ key: 'priv', label: '사모', color: '#db2777', width: 1.8 }},
    ];

    function _krInvFmtEok(v, signed = true) {{
      if (v === null || v === undefined || Number.isNaN(Number(v))) return '-';
      const n = Math.round(Number(v));
      if (n === 0) return '0';
      return (signed && n > 0 ? '+' : '') + n.toLocaleString('ko-KR');
    }}
    function _krInvCls(v) {{
      const n = Number(v) || 0;
      return n > 0 ? 'krinv-pos' : (n < 0 ? 'krinv-neg' : 'krinv-zer');
    }}
    function _hmToMinutes(hm) {{
      if (!hm || hm.length < 5) return 480;
      const h = parseInt(hm.slice(0, 2), 10) || 0;
      const m = parseInt(hm.slice(3, 5), 10) || 0;
      return h * 60 + m;
    }}

    function _buildKrInvChartSvg(chartId, marketKey, venueKey, ser, heightPx = 330) {{
      const times = (ser && ser.t) ? ser.t : [];
      if (!times.length) {{
        return `<div style="padding:36px 14px; text-align:center; color:#94a3b8; font-size:13px;">해당 시장·거래소의 당일 시계열 데이터가 아직 없습니다.</div>`;
      }}
      const activeMeta = KR_INV_META.filter(m => currentKrInvLines[m.key]);
      const useMeta = activeMeta.length ? activeMeta : KR_INV_META.slice(0, 3);

      const isMob = (window.innerWidth <= 640);
      const W = isMob ? 640 : 1200;
      const H = isMob ? Math.min(heightPx, 270) : heightPx;
      const padL = 62;
      const padR = (currentKrInvShowIdx && ser.idx && ser.idx.some(v => v !== null)) ? 56 : 20;
      const padT = 22;
      const padB = 26;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;

      // X축 범위: 08:00(480분) ~ 20:00(1200분) 전체축 또는 진행구간 확대
      const mins = times.map(_hmToMinutes);
      let minM = 480;
      let maxM = 1200;
      if (!currentKrInvFullDay) {{
        minM = Math.min(...mins);
        maxM = Math.max(...mins);
        if (maxM <= minM) maxM = minM + 10;
      }} else if (venueKey === 'KRX' && marketKey !== 'FUT') {{
        minM = 480;
        maxM = 1200;
      }}
      const xOfMin = (m) => padL + ((m - minM) / Math.max(1, maxM - minM)) * plotW;

      // Y축 범위 (0억 항상 포함)
      let yMin = 0, yMax = 0;
      useMeta.forEach(meta => {{
        const arr = ser[meta.key] || [];
        for (let i = 0; i < arr.length; i++) {{
          const v = Number(arr[i]);
          if (!Number.isNaN(v)) {{
            if (v < yMin) yMin = v;
            if (v > yMax) yMax = v;
          }}
        }}
      }});
      const rawSpan = Math.max(10, yMax - yMin);
      const padY = rawSpan * 0.12;
      yMin -= padY;
      yMax += padY;
      if (yMin === yMax) {{ yMin -= 10; yMax += 10; }}
      const yOfVal = (v) => padT + ((yMax - v) / (yMax - yMin)) * plotH;

      // 지수 오버레이 (우측 Y축)
      const idxArr = (currentKrInvShowIdx && Array.isArray(ser.idx)) ? ser.idx : null;
      const idxVals = idxArr ? idxArr.filter(v => v !== null && v !== undefined && !Number.isNaN(Number(v))).map(Number) : [];
      const hasIdx = idxVals.length >= 2;
      let iMin = 0, iMax = 1;
      if (hasIdx) {{
        iMin = Math.min(...idxVals);
        iMax = Math.max(...idxVals);
        const iPad = Math.max(0.5, (iMax - iMin) * 0.14);
        iMin -= iPad;
        iMax += iPad;
      }}
      const yOfIdx = (v) => padT + ((iMax - v) / Math.max(0.001, iMax - iMin)) * plotH;

      // 세션 음영 밴드 (08:00~09:00 NXT 프리 / 09:00~15:30 KRX 정규장 / 15:30~20:00 NXT 애프터)
      const clampX = (m) => Math.max(padL, Math.min(padL + plotW, xOfMin(m)));
      const x08 = clampX(480), x09 = clampX(540), x1530 = clampX(930), x20 = clampX(1200);
      let bandsHtml = '';
      if (x09 > x08) {{
        bandsHtml += `<rect x="${{x08.toFixed(1)}}" y="${{padT}}" width="${{(x09 - x08).toFixed(1)}}" height="${{plotH}}" fill="#fffbeb" opacity="0.85"/>`;
        if (x09 - x08 >= 36) {{
          bandsHtml += `<text x="${{((x08 + x09) / 2).toFixed(1)}}" y="${{padT - 8}}" text-anchor="middle" font-size="10" font-weight="700" fill="#b45309">NXT 프리</text>`;
        }}
      }}
      if (x1530 > x09) {{
        bandsHtml += `<rect x="${{x09.toFixed(1)}}" y="${{padT}}" width="${{(x1530 - x09).toFixed(1)}}" height="${{plotH}}" fill="#ffffff"/>`;
        if (x1530 - x09 >= 60) {{
          bandsHtml += `<text x="${{((x09 + x1530) / 2).toFixed(1)}}" y="${{padT - 8}}" text-anchor="middle" font-size="10" font-weight="700" fill="#334155">KRX 정규장 (09:00~15:30)</text>`;
        }}
      }}
      if (x20 > x1530) {{
        bandsHtml += `<rect x="${{x1530.toFixed(1)}}" y="${{padT}}" width="${{(x20 - x1530).toFixed(1)}}" height="${{plotH}}" fill="#eef2ff" opacity="0.72"/>`;
        if (x20 - x1530 >= 50) {{
          bandsHtml += `<text x="${{((x1530 + x20) / 2).toFixed(1)}}" y="${{padT - 8}}" text-anchor="middle" font-size="10" font-weight="700" fill="#4338ca">NXT 애프터 (15:30~20:00)</text>`;
        }}
      }}
      // 세션 경계 점선
      if (x09 > padL && x09 < padL + plotW) {{
        bandsHtml += `<line x1="${{x09.toFixed(1)}}" y1="${{padT}}" x2="${{x09.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="#f59e0b" stroke-width="1" stroke-dasharray="3 3" opacity="0.7"/>`;
      }}
      if (x1530 > padL && x1530 < padL + plotW) {{
        bandsHtml += `<line x1="${{x1530.toFixed(1)}}" y1="${{padT}}" x2="${{x1530.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="#6366f1" stroke-width="1" stroke-dasharray="3 3" opacity="0.7"/>`;
      }}

      // 가로 눈금 + 0억 기준선
      let yGridHtml = '';
      const ticks = 5;
      for (let i = 0; i <= ticks; i++) {{
        const val = yMin + (yMax - yMin) * (i / ticks);
        const y = yOfVal(val);
        yGridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        const lbl = Math.abs(val) >= 1000 ? `${{(val / 1000).toFixed(1)}}천` : `${{Math.round(val)}}`;
        yGridHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" fill="#64748b">${{lbl}}억</text>`;
      }}
      const yZero = yOfVal(0);
      if (yZero >= padT && yZero <= padT + plotH) {{
        yGridHtml += `<line x1="${{padL}}" y1="${{yZero.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{yZero.toFixed(1)}}" stroke="#475569" stroke-width="1.3" stroke-dasharray="4 3"/>`;
      }}

      // X축 시간 눈금
      let xTickHtml = '';
      const tickMins = currentKrInvFullDay
        ? [480, 540, 600, 660, 720, 780, 840, 900, 930, 1020, 1080, 1140, 1200]
        : [minM, Math.round(minM + (maxM - minM) * 0.25), Math.round(minM + (maxM - minM) * 0.5), Math.round(minM + (maxM - minM) * 0.75), maxM];
      tickMins.forEach(m => {{
        if (m < minM || m > maxM) return;
        const x = xOfMin(m);
        const hh = String(Math.floor(m / 60)).padStart(2, '0');
        const mm = String(m % 60).padStart(2, '0');
        xTickHtml += `<line x1="${{x.toFixed(1)}}" y1="${{(padT + plotH).toFixed(1)}}" x2="${{x.toFixed(1)}}" y2="${{(padT + plotH + 4).toFixed(1)}}" stroke="#94a3b8" stroke-width="1"/>`;
        xTickHtml += `<text x="${{x.toFixed(1)}}" y="${{(padT + plotH + 17).toFixed(1)}}" text-anchor="middle" font-size="10.5" fill="#475569">${{hh}}:${{mm}}</text>`;
      }});

      // 지수 곡선 (우측 축, 점선)
      let idxPathHtml = '';
      if (hasIdx) {{
        let dStr = '';
        for (let i = 0; i < times.length; i++) {{
          const iv = idxArr[i];
          if (iv === null || iv === undefined || Number.isNaN(Number(iv))) continue;
          const x = xOfMin(mins[i]);
          const y = yOfIdx(Number(iv));
          dStr += (dStr ? ' L ' : 'M ') + `${{x.toFixed(1)}} ${{y.toFixed(1)}}`;
        }}
        if (dStr) {{
          idxPathHtml += `<path d="${{dStr}}" fill="none" stroke="#64748b" stroke-width="1.5" stroke-dasharray="4 3" opacity="0.78"/>`;
        }}
        // 우측 지수 눈금 (최고/중간/최저) + 지수 라벨
        idxPathHtml += `<text x="${{(padL + plotW + 6).toFixed(1)}}" y="${{(padT - 8).toFixed(1)}}" text-anchor="start" font-size="9.5" font-weight="700" fill="#64748b">지수(점선)</text>`;
        [iMax, (iMax + iMin) / 2, iMin].forEach(iv => {{
          const y = yOfIdx(iv);
          idxPathHtml += `<text x="${{(padL + plotW + 6).toFixed(1)}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10" fill="#64748b">${{iv.toFixed(0)}}</text>`;
        }});
      }}

      // 투자자별 라인 + 끝점 원 + 차트 내부 동색 라벨(겹침 자동 방지)
      let linesHtml = '';
      const lastX = xOfMin(mins[mins.length - 1]);
      const endLabels = [];
      useMeta.forEach(meta => {{
        const arr = ser[meta.key] || [];
        let dStr = '';
        for (let i = 0; i < times.length; i++) {{
          const v = Number(arr[i] ?? 0);
          const x = xOfMin(mins[i]);
          const y = yOfVal(v);
          dStr += (i === 0 ? 'M ' : ' L ') + `${{x.toFixed(1)}} ${{y.toFixed(1)}}`;
        }}
        const lastV = Number(arr[arr.length - 1] ?? 0);
        const lastY = yOfVal(lastV);
        linesHtml += `<path d="${{dStr}}" fill="none" stroke="${{meta.color}}" stroke-width="${{meta.width}}" stroke-linejoin="round" stroke-linecap="round"/>`;
        linesHtml += `<circle cx="${{lastX.toFixed(1)}}" cy="${{lastY.toFixed(1)}}" r="3.4" fill="${{meta.color}}" stroke="#ffffff" stroke-width="1.2"/>`;
        endLabels.push({{
          label: meta.label,
          valTxt: `${{_krInvFmtEok(lastV)}}억`,
          color: meta.color,
          rawY: lastY,
          y: lastY,
        }});
      }});

      // 끝점 라벨 수직 겹침 방지 (2-pass 상하 분산)
      const minGap = isMob ? 14 : 15.5;
      const topLim = padT + 9;
      const botLim = padT + plotH - 6;
      endLabels.sort((a, b) => a.rawY - b.rawY);
      for (let i = 0; i < endLabels.length; i++) {{
        if (i === 0) {{
          endLabels[i].y = Math.max(topLim, Math.min(botLim, endLabels[i].rawY));
        }} else {{
          endLabels[i].y = Math.max(endLabels[i].rawY, endLabels[i - 1].y + minGap);
        }}
      }}
      for (let i = endLabels.length - 1; i >= 0; i--) {{
        if (i === endLabels.length - 1) {{
          endLabels[i].y = Math.min(botLim, endLabels[i].y);
        }} else {{
          endLabels[i].y = Math.min(endLabels[i].y, endLabels[i + 1].y - minGap);
        }}
        if (endLabels[i].y < topLim) endLabels[i].y = topLim;
      }}

      // 라벨 위치: 우측 여유 공간이 충분하면 점 오른쪽, 끝(19~20시·확대모드)이면 점 왼쪽에 배치
      const placeLeft = (lastX + (isMob ? 86 : 112) > padL + plotW);
      const lblX = placeLeft ? (lastX - 8) : (lastX + 9);
      const anchor = placeLeft ? 'end' : 'start';
      const lblFs = isMob ? 10 : 11.5;
      let labelsHtml = '';
      endLabels.forEach(lb => {{
        const leaderX1 = placeLeft ? (lastX - 4) : (lastX + 4);
        const leaderX2 = placeLeft ? (lblX + 2) : (lblX - 2);
        if (Math.abs(lb.y - lb.rawY) >= 2.5) {{
          labelsHtml += `<line x1="${{leaderX1.toFixed(1)}}" y1="${{lb.rawY.toFixed(1)}}" x2="${{leaderX2.toFixed(1)}}" y2="${{lb.y.toFixed(1)}}" stroke="${{lb.color}}" stroke-width="1" stroke-opacity="0.55"/>`;
        }}
        const txt = isMob ? lb.label : `${{lb.label}} ${{lb.valTxt}}`;
        labelsHtml += `<text x="${{lblX.toFixed(1)}}" y="${{(lb.y + 3.8).toFixed(1)}}" text-anchor="${{anchor}}" font-size="${{lblFs}}" font-weight="800" fill="${{lb.color}}" paint-order="stroke" stroke="#ffffff" stroke-width="3.6" stroke-linejoin="round" style="pointer-events:none;">${{txt}}</text>`;
      }});
      linesHtml += labelsHtml;

      // 현재 최신 시각 수직 가이드선
      const nowLineHtml = (currentKrInvFullDay && lastX < padL + plotW - 4)
        ? `<line x1="${{lastX.toFixed(1)}}" y1="${{padT}}" x2="${{lastX.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="#0f172a" stroke-width="1" stroke-dasharray="2 3" opacity="0.35"/>`
        : '';

      // 호버 크로스헤어 레이어 (JS 마우스/터치 이벤트로 제어)
      const hoverLayer = `
        <line id="${{chartId}}_vline" x1="0" y1="${{padT}}" x2="0" y2="${{(padT + plotH).toFixed(1)}}" stroke="#0f172a" stroke-width="1.2" stroke-dasharray="3 2" style="display:none; pointer-events:none;"/>
        <g id="${{chartId}}_dots" style="display:none; pointer-events:none;"></g>
        <rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"
          onmousemove="_onKrInvChartHover(event, '${{chartId}}')"
          ontouchmove="_onKrInvChartHover(event, '${{chartId}}')"
          onmouseleave="_onKrInvChartLeave('${{chartId}}')"/>
      `;

      // 차트 메타데이터 저장 (호버 인터랙션용)
      window._krInvChartMeta = window._krInvChartMeta || {{}};
      window._krInvChartMeta[chartId] = {{
        W, H, padL, padR, padT, padB, plotW, plotH, minM, maxM, yMin, yMax,
        times, mins, ser, useMeta, hasIdx, iMin, iMax, marketKey,
      }};

      return `
        <svg id="${{chartId}}_svg" viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block; user-select:none; touch-action:pan-y;">
          ${{bandsHtml}}
          <rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="none" stroke="#cbd5e1" stroke-width="1"/>
          ${{yGridHtml}}
          ${{xTickHtml}}
          ${{idxPathHtml}}
          ${{nowLineHtml}}
          ${{linesHtml}}
          ${{hoverLayer}}
        </svg>
      `;
    }}

    function _renderKrInvHoverBarHtml(meta, idx) {{
      const tm = meta.times[idx] || '-';
      const m = meta.mins[idx] || 480;
      const sessTag = m < 540
        ? '<span style="background:#fef3c7;color:#92400e;padding:1px 6px;border-radius:4px;font-weight:800;">NXT 프리</span>'
        : (m <= 930
          ? '<span style="background:#e0f2fe;color:#075985;padding:1px 6px;border-radius:4px;font-weight:800;">KRX 정규장</span>'
          : '<span style="background:#e0e7ff;color:#3730a3;padding:1px 6px;border-radius:4px;font-weight:800;">NXT 애프터</span>');
      let idxHtml = '';
      if (meta.hasIdx && meta.ser.idx && meta.ser.idx[idx] !== null && meta.ser.idx[idx] !== undefined) {{
        const iv = Number(meta.ser.idx[idx]);
        const lc = Number(meta.ser.lastClose || 0);
        const pct = lc > 0 ? ((iv / lc - 1) * 100) : null;
        const pctTxt = pct !== null ? ` (${{pct >= 0 ? '+' : ''}}${{pct.toFixed(2)}}%)` : '';
        idxHtml = `<span style="color:#475569; font-weight:700;">지수 ${{iv.toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}${{pctTxt}}</span>`;
      }}
      const itemsHtml = KR_INV_META.filter(x => currentKrInvLines[x.key] || x.key === 'frg' || x.key === 'inst' || x.key === 'ind').map(x => {{
        const v = Number((meta.ser[x.key] || [])[idx] ?? 0);
        return `<span style="display:inline-flex;align-items:center;gap:4px;"><span style="width:8px;height:8px;border-radius:50%;background:${{x.color}};display:inline-block;"></span><b style="color:#334155;">${{x.label}}</b> <span class="${{_krInvCls(v)}}" style="font-weight:800;">${{_krInvFmtEok(v)}}억</span></span>`;
      }}).join('');
      return `<span style="font-weight:800; color:#0f172a;">🕒 ${{tm}}</span>${{sessTag}}${{idxHtml}}${{itemsHtml}}`;
    }}

    function _onKrInvChartHover(ev, chartId) {{
      const meta = (window._krInvChartMeta || {{}})[chartId];
      const svg = document.getElementById(chartId + '_svg');
      if (!meta || !svg || !meta.times.length) return;
      const clientX = (ev.touches && ev.touches[0]) ? ev.touches[0].clientX : ev.clientX;
      const rect = svg.getBoundingClientRect();
      if (!rect.width) return;
      const svgX = ((clientX - rect.left) / rect.width) * meta.W;
      const ratio = Math.max(0, Math.min(1, (svgX - meta.padL) / Math.max(1, meta.plotW)));
      const targetMin = meta.minM + ratio * (meta.maxM - meta.minM);
      // 가장 가까운 데이터 포인트 탐색
      let bestIdx = 0, bestDiff = Infinity;
      for (let i = 0; i < meta.mins.length; i++) {{
        const diff = Math.abs(meta.mins[i] - targetMin);
        if (diff < bestDiff) {{ bestDiff = diff; bestIdx = i; }}
      }}
      const x = meta.padL + ((meta.mins[bestIdx] - meta.minM) / Math.max(1, meta.maxM - meta.minM)) * meta.plotW;
      const vline = document.getElementById(chartId + '_vline');
      if (vline) {{
        vline.setAttribute('x1', x.toFixed(1));
        vline.setAttribute('x2', x.toFixed(1));
        vline.style.display = '';
      }}
      const dotsG = document.getElementById(chartId + '_dots');
      if (dotsG) {{
        dotsG.innerHTML = meta.useMeta.map(m => {{
          const v = Number((meta.ser[m.key] || [])[bestIdx] ?? 0);
          const y = meta.padT + ((meta.yMax - v) / Math.max(0.001, meta.yMax - meta.yMin)) * meta.plotH;
          return `<circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="4.5" fill="${{m.color}}" stroke="#ffffff" stroke-width="1.6"/>`;
        }}).join('');
        dotsG.style.display = '';
      }}
      const bar = document.getElementById(chartId + '_bar');
      if (bar) bar.innerHTML = _renderKrInvHoverBarHtml(meta, bestIdx);
    }}

    function _onKrInvChartLeave(chartId) {{
      const meta = (window._krInvChartMeta || {{}})[chartId];
      const vline = document.getElementById(chartId + '_vline');
      const dotsG = document.getElementById(chartId + '_dots');
      if (vline) vline.style.display = 'none';
      if (dotsG) dotsG.style.display = 'none';
      const bar = document.getElementById(chartId + '_bar');
      if (bar && meta && meta.times.length) {{
        bar.innerHTML = _renderKrInvHoverBarHtml(meta, meta.times.length - 1);
      }}
    }}

    function renderKrInvestorFlowView(kd, wrap) {{
      const inv = kd.intradayInvestor || {{}};
      const sumAll = inv.summary || {{}};
      const serAll = inv.series || {{}};

      document.getElementById('pageTitle').textContent = '📈 당일 투자자별 매매동향 (08:00 ~ 20:00)';
      document.getElementById('pageSubtitle').textContent = '아침 08:00 NXT 프리마켓 → 09:00~15:30 KRX 정규장 → 20:00 NXT 애프터마켓까지 코스피·코스닥·코스피200 선물 투자자 수급 실시간 추이 (단위: 억원)';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 기준일: ${{escapeHtml(inv.bizdate || kd.tradeDate || '-')}}</span>
        <span class="meta-pill" style="background:#eff6ff; color:#1d4ed8; border-color:#bfdbfe;">🕒 최신 수급: ${{escapeHtml(inv.latestTime || '-')}} KST</span>
        ${{inv.futLatestTime ? `<span class="meta-pill">📊 선물 기준: ${{escapeHtml(inv.futLatestTime)}}</span>` : ''}}
        <span class="meta-pill">🔄 2분(08~15:30)·5분 자동 갱신 · 무깜박 반영</span>
      `;

      if (!inv.summary || !inv.series) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>📈 당일 투자자 매매동향 데이터가 아직 수집되지 않았습니다</h3><p><code>python kr_market.py</code> 실행 시 08:00~20:00 코스피·코스닥·선물 투자자별 시계열이 자동 반영됩니다.</p></div>`;
        return;
      }}

      const venue = (currentKrInvVenue === 'NXT' && currentKrInvMarket === 'FUT') ? 'COMBINED' : currentKrInvVenue;
      const vSum = sumAll[venue] || sumAll.COMBINED || {{}};
      const vSer = serAll[venue] || serAll.COMBINED || {{}};
      const kpSum = vSum.KOSPI || {{}};
      const kqSum = vSum.KOSDAQ || {{}};
      const futSum = (sumAll.COMBINED || {{}}).FUT || {{}};
      const futQty = (sumAll.COMBINED || {{}}).FUT_QTY || {{}};
      const venueLabel = venue === 'COMBINED' ? '통합 (KRX+NXT · 08~20시)' : (venue === 'KRX' ? 'KRX 정규장 (09:00~15:30)' : 'NXT 대체거래소 (08:00~20:00)');

      // 1) 상단 컨트롤 툴바
      const toolbarHtml = `
        <div class="krinv-toolbar">
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:8px;">
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrInvMarket === 'KOSPI' ? 'active' : ''}}" onclick="setKrInvMarket('KOSPI')">코스피</button>
              <button class="krinv-btn ${{currentKrInvMarket === 'KOSDAQ' ? 'active' : ''}}" onclick="setKrInvMarket('KOSDAQ')">코스닥</button>
              <button class="krinv-btn ${{currentKrInvMarket === 'FUT' ? 'active' : ''}}" onclick="setKrInvMarket('FUT')">코스피200 선물</button>
              <button class="krinv-btn ${{currentKrInvMarket === 'ALL' ? 'active' : ''}}" onclick="setKrInvMarket('ALL')">3대 시장 한눈에</button>
            </div>
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrInvVenue === 'COMBINED' ? 'active' : ''}}" onclick="setKrInvVenue('COMBINED')">🔗 통합 (KRX+NXT)</button>
              <button class="krinv-btn ${{currentKrInvVenue === 'KRX' ? 'active' : ''}}" onclick="setKrInvVenue('KRX')">🏛️ KRX 정규장</button>
              <button class="krinv-btn ${{currentKrInvVenue === 'NXT' ? 'active' : ''}}" onclick="setKrInvVenue('NXT')">⚡ NXT 전용</button>
            </div>
          </div>
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:8px;">
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrInvFullDay ? 'active' : ''}}" onclick="setKrInvFullDay(true)">08~20시 전체축</button>
              <button class="krinv-btn ${{!currentKrInvFullDay ? 'active' : ''}}" onclick="setKrInvFullDay(false)">진행구간 확대</button>
            </div>
            <button class="krinv-chip ${{currentKrInvShowIdx ? '' : 'off'}}" onclick="toggleKrInvShowIdx()" style="padding:5px 10px;">
              📈 지수 오버레이
            </button>
          </div>
        </div>
      `;

      // 2) 키움 HTS 스타일 당일 투자자매매동향 요약 매트릭스 + 기관 세부 막대 차트
      const rowsSpec = [
        {{ key: 'ind', label: '개인', cls: 'row-ind' }},
        {{ key: 'frg', label: '외국인', cls: 'row-frg' }},
        {{ key: 'inst', label: '기관계', cls: 'row-inst' }},
        {{ key: 'fin', label: '금융투자', cls: 'row-sub' }},
        {{ key: 'trust', label: '투신', cls: 'row-sub' }},
        {{ key: 'priv', label: '사모펀드', cls: 'row-sub' }},
        {{ key: 'pension', label: '연기금등', cls: 'row-sub' }},
        {{ key: 'ins', label: '보험', cls: 'row-sub' }},
        {{ key: 'bank', label: '은행', cls: 'row-sub' }},
        {{ key: 'etcCorp', label: '기타법인', cls: 'row-sub' }},
      ];
      const htsRowsHtml = rowsSpec.map(r => {{
        const kv = kpSum[r.key];
        const qv = kqSum[r.key];
        const fv = futSum[r.key];
        const fq = futQty[r.key];
        return `
          <tr class="${{r.cls}}">
            <td class="lbl">${{r.label}}</td>
            <td class="${{_krInvCls(kv)}}">${{_krInvFmtEok(kv)}}</td>
            <td class="${{_krInvCls(qv)}}">${{_krInvFmtEok(qv)}}</td>
            <td class="${{_krInvCls(fv)}}">${{_krInvFmtEok(fv)}}</td>
            <td class="${{_krInvCls(fq)}}">${{fq !== undefined && fq !== null ? _krInvFmtEok(fq) : '-'}}</td>
          </tr>
        `;
      }}).join('');

      const activeMktForBars = (currentKrInvMarket === 'KOSDAQ') ? 'KOSDAQ' : (currentKrInvMarket === 'FUT' ? 'FUT' : 'KOSPI');
      const barSrc = activeMktForBars === 'FUT' ? futSum : (vSum[activeMktForBars] || kpSum);
      const barTitle = activeMktForBars === 'KOSDAQ' ? '코스닥' : (activeMktForBars === 'FUT' ? '선물' : '코스피');
      const barItems = [
        {{ label: '외국인', val: Number(barSrc.frg || 0) }},
        {{ label: '기관계', val: Number(barSrc.inst || 0) }},
        {{ label: '개인', val: Number(barSrc.ind || 0) }},
        {{ label: '금융투자', val: Number(barSrc.fin || 0) }},
        {{ label: '투신', val: Number(barSrc.trust || 0) }},
        {{ label: '사모펀드', val: Number(barSrc.priv || 0) }},
        {{ label: '연기금등', val: Number(barSrc.pension || 0) }},
        {{ label: '보험', val: Number(barSrc.ins || 0) }},
        {{ label: '기타법인', val: Number(barSrc.etcCorp || 0) }},
      ];
      const maxAbsBar = Math.max(10, ...barItems.map(x => Math.abs(x.val)));
      const barsHtml = barItems.map(it => {{
        const pct = Math.min(48, (Math.abs(it.val) / maxAbsBar) * 48);
        const isPos = it.val >= 0;
        const leftPct = isPos ? 50 : (50 - pct);
        const bg = isPos ? '#ef4444' : '#3b82f6';
        return `
          <div class="krinv-bar-row">
            <span style="font-weight:700; color:#334155;">${{it.label}}</span>
            <div class="krinv-bar-track">
              <div class="krinv-bar-zero"></div>
              <div class="krinv-bar-fill" style="left:${{leftPct.toFixed(1)}}%; width:${{Math.max(1.2, pct).toFixed(1)}}%; background:${{bg}};"></div>
            </div>
            <span class="${{_krInvCls(it.val)}}" style="text-align:right; font-weight:800;">${{_krInvFmtEok(it.val)}}억</span>
          </div>
        `;
      }}).join('');

      const topGridHtml = `
        <div class="krinv-top-grid">
          <div class="krinv-card">
            <div class="krinv-card-head">
              <div class="krinv-card-title">📋 투자자매매동향 <span style="font-size:12px; font-weight:700; color:#475569;">(${{venueLabel}})</span></div>
              <div class="krinv-sub-note">금액(억원) · 선물(억원/계약) · ${{escapeHtml(inv.latestTime || '-')}} 기준</div>
            </div>
            <div class="flow-tbl-scroll">
              <table class="krinv-hts-tbl">
                <thead>
                  <tr>
                    <th rowspan="2" style="width:94px;">투자자</th>
                    <th>코스피</th>
                    <th>코스닥</th>
                    <th colspan="2">코스피200 선물</th>
                  </tr>
                  <tr>
                    <th>순매수(억)</th>
                    <th>순매수(억)</th>
                    <th>순매수(억)</th>
                    <th>계약수</th>
                  </tr>
                </thead>
                <tbody>${{htsRowsHtml}}</tbody>
              </table>
            </div>
          </div>
          <div class="krinv-card">
            <div class="krinv-card-head">
              <div class="krinv-card-title">📊 ${{barTitle}} 주체별 순매수 강도</div>
              <div class="krinv-sub-note">단위: 억원 · 빨강 순매수 / 파랑 순매도</div>
            </div>
            <div class="krinv-bar-list">${{barsHtml}}</div>
          </div>
        </div>
      `;

      // 3) 투자자 선 토글 + 프리셋 바
      const curSerForChips = (currentKrInvMarket === 'FUT')
        ? ((serAll.COMBINED || {{}}).FUT || {{}})
        : (vSer[currentKrInvMarket === 'ALL' ? 'KOSPI' : currentKrInvMarket] || {{}});
      const legChipsHtml = `
        <div class="krinv-leg-bar">
          <div class="krinv-btn-group" style="margin-right:4px;">
            <button class="krinv-btn ${{currentKrInvPreset === 'MAIN3' ? 'active' : ''}}" onclick="setKrInvPreset('MAIN3')">주요 3주체</button>
            <button class="krinv-btn ${{currentKrInvPreset === 'INST' ? 'active' : ''}}" onclick="setKrInvPreset('INST')">기관 세부</button>
            <button class="krinv-btn ${{currentKrInvPreset === 'ALL' ? 'active' : ''}}" onclick="setKrInvPreset('ALL')">전체 선</button>
          </div>
          ${{KR_INV_META.map(m => {{
            const on = !!currentKrInvLines[m.key];
            const arr = (curSerForChips && curSerForChips[m.key]) || [];
            const lastV = arr.length ? arr[arr.length - 1] : null;
            return `
              <button class="krinv-chip ${{on ? '' : 'off'}}" onclick="toggleKrInvLine('${{m.key}}')">
                <span class="krinv-dot" style="background:${{m.color}};"></span>
                <span>${{m.label}}</span>
                ${{lastV !== null ? `<span class="${{_krInvCls(lastV)}}">${{_krInvFmtEok(lastV)}}억</span>` : ''}}
              </button>
            `;
          }}).join('')}}
        </div>
      `;

      // 4) 메인 시계열 차트 (단일 시장 또는 3대 시장 멀티뷰)
      const renderChartCard = (mktCode, titleText, subText, serObj, hPx) => {{
        const cid = `krInvChart_${{mktCode}}`;
        const svgHtml = _buildKrInvChartSvg(cid, mktCode, venue, serObj, hPx);
        const meta = (window._krInvChartMeta || {{}})[cid];
        const initBar = (meta && meta.times.length)
          ? _renderKrInvHoverBarHtml(meta, meta.times.length - 1)
          : '<span style="color:#94a3b8;">차트 위에 마우스를 올리면 분 단위 투자자별 순매수를 확인할 수 있습니다.</span>';
        return `
          <div class="krinv-card">
            <div class="krinv-card-head" style="margin-bottom:6px;">
              <div class="krinv-card-title">${{titleText}}</div>
              <div class="krinv-sub-note">${{subText}}</div>
            </div>
            <div class="krinv-hover-bar" id="${{cid}}_bar">${{initBar}}</div>
            <div class="krinv-chart-wrap">${{svgHtml}}</div>
          </div>
        `;
      }};

      let chartsHtml = '';
      if (currentKrInvMarket === 'ALL') {{
        chartsHtml = `
          <div class="krinv-card" style="margin-bottom:10px;">${{legChipsHtml}}</div>
          <div class="krinv-multi-grid">
            ${{renderChartCard('KOSPI', '📈 코스피 당일 투자자 추이 (08:00~20:00)', `${{venueLabel}} · 단위: 억원`, vSer.KOSPI, 225)}}
            ${{renderChartCard('KOSDAQ', '📈 코스닥 당일 투자자 추이 (08:00~20:00)', `${{venueLabel}} · 단위: 억원`, vSer.KOSDAQ, 225)}}
            ${{renderChartCard('FUT', '📊 코스피200 선물 당일 투자자 추이 (08:45~15:45)', 'KRX 파생시장 · 단위: 억원', (serAll.COMBINED || {{}}).FUT, 215)}}
          </div>
        `;
      }} else if (currentKrInvMarket === 'FUT') {{
        chartsHtml = `
          <div class="krinv-card">
            ${{legChipsHtml}}
            <div class="krinv-card-head" style="margin-bottom:5px;">
              <div class="krinv-card-title">📊 코스피200 선물 당일 투자자 매매동향 추이</div>
              <div class="krinv-sub-note">KRX 파생시장 (08:45~15:45) · 단위: 억원 · 차트 위 마우스/터치로 분별 조회</div>
            </div>
            <div class="krinv-hover-bar" id="krInvChart_FUT_bar"></div>
            <div class="krinv-chart-wrap">${{_buildKrInvChartSvg('krInvChart_FUT', 'FUT', 'KRX', (serAll.COMBINED || {{}}).FUT, 285)}}</div>
          </div>
        `;
      }} else {{
        const mLabel = currentKrInvMarket === 'KOSDAQ' ? '코스닥' : '코스피';
        const cid = `krInvChart_${{currentKrInvMarket}}`;
        const svgHtml = _buildKrInvChartSvg(cid, currentKrInvMarket, venue, vSer[currentKrInvMarket], 285);
        chartsHtml = `
          <div class="krinv-card">
            ${{legChipsHtml}}
            <div class="krinv-card-head" style="margin-bottom:5px;">
              <div class="krinv-card-title">📈 ${{mLabel}} 당일 투자자 매매동향 추이 (08:00 ~ 20:00)</div>
              <div class="krinv-sub-note">${{venueLabel}} · 단위: 억원 · 차트 위 마우스/터치로 분별 조회</div>
            </div>
            <div class="krinv-hover-bar" id="${{cid}}_bar"></div>
            <div class="krinv-chart-wrap">${{svgHtml}}</div>
          </div>
        `;
      }}

      wrap.innerHTML = _buildKrIdxStripHtml(kd, true) + toolbarHtml + chartsHtml + '<div style="height:12px;"></div>' + topGridHtml;

      // 단일 차트 초기 호버 바 채우기
      if (currentKrInvMarket !== 'ALL') {{
        const cid = `krInvChart_${{currentKrInvMarket}}`;
        const meta = (window._krInvChartMeta || {{}})[cid];
        const bar = document.getElementById(cid + '_bar');
        if (bar && meta && meta.times.length) {{
          bar.innerHTML = _renderKrInvHoverBarHtml(meta, meta.times.length - 1);
        }}
      }}
    }}

    // ================= 한국 마켓맵 (코스피200 · 코스닥150 업종별 시총 Squarified 트리맵) =================
    function _krMmHeatColor(pct) {{
      const n = Number(pct) || 0;
      if (n >= 4.0) return '#b91c1c';
      if (n >= 2.0) return '#dc2626';
      if (n >= 0.7) return '#ef4444';
      if (n > 0) return '#f87171';
      if (n === 0) return '#64748b';
      if (n > -0.7) return '#60a5fa';
      if (n > -2.0) return '#3b82f6';
      if (n > -4.0) return '#2563eb';
      return '#1d4ed8';
    }}

    // Bruls-Huizing-van Wijk Squarified Treemap 배치 알고리즘 (순수 JS, 0 외부 의존성)
    function _squarifyLayout(items, x, y, w, h) {{
      if (!items.length || w <= 0 || h <= 0) return [];
      const sorted = items
        .map(it => ({{ ...it, _v: Math.max(0.0001, Number(it._val) || 0) }}))
        .sort((a, b) => b._v - a._v);
      const total = sorted.reduce((acc, it) => acc + it._v, 0);
      if (total <= 0) return [];
      const areaScale = (w * h) / total;
      const areas = sorted.map(it => ({{ ...it, _a: it._v * areaScale }}));

      const results = [];
      let rx = x, ry = y, rw = w, rh = h;
      let idx = 0;

      const worstRatio = (row, side) => {{
        if (!row.length || side <= 0) return Infinity;
        let sum = 0, mx = 0, mn = Infinity;
        for (let i = 0; i < row.length; i++) {{
          const a = row[i]._a;
          sum += a;
          if (a > mx) mx = a;
          if (a < mn) mn = a;
        }}
        if (sum <= 0 || mn <= 0) return Infinity;
        const s2 = side * side;
        const sum2 = sum * sum;
        return Math.max((s2 * mx) / sum2, sum2 / (s2 * mn));
      }};

      const commitRow = (row) => {{
        let sum = 0;
        for (let i = 0; i < row.length; i++) sum += row[i]._a;
        if (rw >= rh) {{
          // 세로 스트립(왼쪽에 쌓고 rx 이동)
          const stripW = rh > 0 ? (sum / rh) : 0;
          let cy = ry;
          for (let i = 0; i < row.length; i++) {{
            const bh = stripW > 0 ? (row[i]._a / stripW) : 0;
            results.push({{ item: row[i], x: rx, y: cy, w: stripW, h: bh }});
            cy += bh;
          }}
          rx += stripW;
          rw = Math.max(0, rw - stripW);
        }} else {{
          // 가로 스트립(위쪽에 쌓고 ry 이동)
          const stripH = rw > 0 ? (sum / rw) : 0;
          let cx = rx;
          for (let i = 0; i < row.length; i++) {{
            const bw = stripH > 0 ? (row[i]._a / stripH) : 0;
            results.push({{ item: row[i], x: cx, y: ry, w: bw, h: stripH }});
            cx += bw;
          }}
          ry += stripH;
          rh = Math.max(0, rh - stripH);
        }}
      }};

      while (idx < areas.length) {{
        const side = Math.min(rw, rh);
        if (side <= 0.1) break;
        const row = [areas[idx++]];
        let bestW = worstRatio(row, side);
        while (idx < areas.length) {{
          row.push(areas[idx]);
          const nextW = worstRatio(row, side);
          if (nextW <= bestW) {{
            bestW = nextW;
            idx++;
          }} else {{
            row.pop();
            break;
          }}
        }}
        commitRow(row);
      }}
      return results;
    }}

    let _krMmResizeTimer = null;
    function _getKrMmActiveList(kd) {{
      const mm = (kd && kd.marketMap) ? kd.marketMap : {{}};
      const kp = mm.KOSPI200 || [];
      const kq = mm.KOSDAQ150 || [];
      if (currentKrMmMarket === 'KOSDAQ150') return kq;
      if (currentKrMmMarket === 'ALL') return [...kp, ...kq];
      return kp;
    }}

    function drawKrMarketMapCanvas() {{
      const host = document.getElementById('krmmCanvas');
      if (!host) return;
      const kd = KR_DATA || {{}};
      const rawList = _getKrMmActiveList(kd);
      if (!rawList.length) {{
        host.innerHTML = `<div style="padding:48px 16px; text-align:center; color:#94a3b8; font-size:13px;">마켓맵 데이터가 아직 수집되지 않았습니다.</div>`;
        return;
      }}
      const W = host.clientWidth || 1000;
      const H = host.clientHeight || 560;
      const isNxt = (currentKrMarketMode === 'NXT');
      const isMob = (window.innerWidth <= 640);
      const secHeadH = isMob ? 17 : 19;

      const getChg = (s) => (isNxt && s.nr !== null && s.nr !== undefined) ? Number(s.nr) : Number(s.r || 0);
      const getPrice = (s) => (isNxt && s.np) ? Number(s.np) : Number(s.p || 0);
      const getWeight = (s) => {{
        if (currentKrMmSizeBy === 'VAL') {{
          const v = isNxt ? (Number(s.nv) || Number(s.v) || 0) : (Number(s.v) || 0);
          return Math.max(0.5, v);
        }}
        return Math.max(1, Number(s.m) || 1);
      }};

      // 업종별 그룹핑
      const bySec = {{}};
      rawList.forEach(s => {{
        const sec = s.s || '기타';
        if (currentKrMmSector && sec !== currentKrMmSector) return;
        if (!bySec[sec]) bySec[sec] = {{ sec, stocks: [], totalW: 0, wChgSum: 0 }};
        const w = getWeight(s);
        const chg = getChg(s);
        bySec[sec].stocks.push({{ ...s, _val: w, _chg: chg, _price: getPrice(s) }});
        bySec[sec].totalW += w;
        bySec[sec].wChgSum += w * chg;
      }});

      const secNodes = Object.values(bySec).map(g => ({{
        ...g,
        _val: g.totalW,
        avgChg: g.totalW > 0 ? (g.wChgSum / g.totalW) : 0,
      }}));

      const secBoxes = _squarifyLayout(secNodes, 0, 0, W, H);
      const fmtMcap = (eok) => eok >= 10000 ? `${{(eok / 10000).toFixed(1)}}조` : `${{Math.round(eok).toLocaleString('ko-KR')}}억`;

      let html = '';
      for (let i = 0; i < secBoxes.length; i++) {{
        const sb = secBoxes[i];
        const g = sb.item;
        if (sb.w < 4 || sb.h < 4) continue;
        const showHead = (sb.w >= 34 && sb.h >= secHeadH + 10);
        const innerTop = showHead ? secHeadH : 0;
        const innerH = Math.max(0, sb.h - innerTop);
        const innerW = Math.max(0, sb.w - 3);
        const stockBoxes = _squarifyLayout(g.stocks, 0, 0, innerW, Math.max(0, innerH - 3));

        const secAvgTxt = `${{g.avgChg > 0 ? '+' : ''}}${{g.avgChg.toFixed(1)}}%`;
        const secAvgCol = g.avgChg > 0 ? '#fca5a5' : (g.avgChg < 0 ? '#93c5fd' : '#cbd5e1');
        const headHtml = showHead
          ? `<div class="krmm-sec-head" onclick="setKrMmSector('${{escapeHtml(g.sec).replace(/'/g, "\\\\'")}}', true)" title="${{escapeHtml(g.sec)}} (${{g.stocks.length}}종목 · 시총가중 ${{secAvgTxt}}) — 클릭 시 업종 확대/복귀">
               <span class="krmm-sec-name">${{escapeHtml(g.sec)}}</span>
               ${{sb.w >= 105 ? `<span style="color:${{secAvgCol}}; font-size:10px; font-weight:800; flex-shrink:0;">${{secAvgTxt}}</span>` : ''}}
             </div>`
          : '';

        let tilesHtml = '';
        for (let j = 0; j < stockBoxes.length; j++) {{
          const tb = stockBoxes[j];
          const s = tb.item;
          if (tb.w < 2 || tb.h < 2) continue;
          const bg = _krMmHeatColor(s._chg);
          const pctTxt = `${{s._chg > 0 ? '+' : ''}}${{s._chg.toFixed(2)}}%`;
          const showName = (tb.w >= 30 && tb.h >= 16);
          const showPct = (tb.w >= 36 && tb.h >= 29);
          const showPrice = (tb.w >= 115 && tb.h >= 78 && s._price > 0);
          const nLen = Math.max(2, String(s.n || '').length);
          const nameFs = Math.max(8.5, Math.min(20, (tb.w * 0.82) / nLen, tb.h * (showPct ? 0.28 : 0.45)));
          const pctFs = Math.max(8, Math.min(16, nameFs * 0.85, tb.w / 5.4));
          const priceFs = Math.max(9.5, Math.min(12.5, pctFs * 0.85));

          const tipStr = `[${{g.sec}}] ${{s.n}} (${{s.c}}) · ${{s._price ? s._price.toLocaleString('ko-KR') + '원' : '-'}} (${{pctTxt}}) · 시총 ${{fmtMcap(s.m)}}`;
          tilesHtml += `<a class="krmm-tile" href="https://stock.naver.com/domestic/stock/${{s.c}}/price" target="_blank" rel="noopener noreferrer"
            data-live-code="${{s.c}}" data-live-name="${{escapeHtml(s.n)}}" title="${{escapeHtml(tipStr)}}"
            style="left:${{tb.x.toFixed(1)}}px; top:${{(innerTop + tb.y).toFixed(1)}}px; width:${{tb.w.toFixed(1)}}px; height:${{tb.h.toFixed(1)}}px; background:${{bg}};">
            ${{showName ? `<span class="krmm-t-name" style="font-size:${{nameFs.toFixed(1)}}px;">${{escapeHtml(s.n)}}</span>` : ''}}
            ${{showPct ? `<span class="krmm-t-pct" style="font-size:${{pctFs.toFixed(1)}}px;">${{pctTxt}}</span>` : ''}}
            ${{showPrice ? `<span class="krmm-t-price" style="font-size:${{priceFs.toFixed(1)}}px;">${{s._price.toLocaleString('ko-KR')}}원</span>` : ''}}
          </a>`;
        }}

        html += `<div class="krmm-sec-box" style="left:${{sb.x.toFixed(1)}}px; top:${{sb.y.toFixed(1)}}px; width:${{sb.w.toFixed(1)}}px; height:${{sb.h.toFixed(1)}}px;">
          ${{headHtml}}${{tilesHtml}}
        </div>`;
      }}

      host.innerHTML = html;
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    window.addEventListener('resize', () => {{
      if (currentViewMode === 'KR' && currentKrTab === 'MARKETMAP') {{
        clearTimeout(_krMmResizeTimer);
        _krMmResizeTimer = setTimeout(drawKrMarketMapCanvas, 120);
      }}
    }});

    function renderKrMarketMapView(kd, wrap) {{
      const mm = kd.marketMap || {{}};
      const kpCnt = (mm.KOSPI200 || []).length;
      const kqCnt = (mm.KOSDAQ150 || []).length;
      const isNxt = (currentKrMarketMode === 'NXT');
      const list = _getKrMmActiveList(kd);
      const getChg = (s) => (isNxt && s.nr !== null && s.nr !== undefined) ? Number(s.nr) : Number(s.r || 0);
      const upCnt = list.filter(s => getChg(s) > 0).length;
      const flatCnt = list.filter(s => getChg(s) === 0).length;
      const dnCnt = list.filter(s => getChg(s) < 0).length;

      const mktName = currentKrMmMarket === 'KOSDAQ150' ? '코스닥 150' : (currentKrMmMarket === 'ALL' ? '코스피200 + 코스닥150' : '코스피 200');
      document.getElementById('pageTitle').textContent = `🗺️ 한국 마켓맵 · ${{mktName}}`;
      document.getElementById('pageSubtitle').textContent = 'WICS 업종별 시가총액·거래대금 비중 히트맵 · 업종 제목 클릭 시 해당 업종 확대 · 종목 호버 시 실시간 주가/차트';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 기준일: ${{kd.tradeDate || '-'}}</span>
        <span class="meta-pill" style="background:#fef2f2; color:#dc2626; border-color:#fecaca;">▲ 상승 ${{upCnt}}</span>
        <span class="meta-pill">━ 보합 ${{flatCnt}}</span>
        <span class="meta-pill" style="background:#eff6ff; color:#2563eb; border-color:#bfdbfe;">▼ 하락 ${{dnCnt}}</span>
        <span class="meta-pill">🕒 ${{kd.updatedAt || '-'}} · 2분(장중)/5분 자동 갱신</span>
      `;

      if (!kpCnt && !kqCnt) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🗺️ 한국 마켓맵 데이터가 아직 수집되지 않았습니다</h3><p><code>python kr_market.py</code> 실행 시 코스피 200 · 코스닥 150 업종별 마켓맵이 자동 반영됩니다.</p></div>`;
        return;
      }}

      const secList = [...new Set(list.map(s => s.s || '기타'))].sort();
      const secOpts = [`<option value="">전체 업종 (${{secList.length}}개)</option>`]
        .concat(secList.map(sec => `<option value="${{escapeHtml(sec)}}" ${{currentKrMmSector === sec ? 'selected' : ''}}>${{escapeHtml(sec)}}</option>`))
        .join('');

      const toolbarHtml = `
        <div class="krinv-toolbar" style="margin-bottom:8px;">
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:7px;">
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrMmMarket === 'KOSPI200' ? 'active' : ''}}" onclick="setKrMmMarket('KOSPI200')">코스피 200 (${{kpCnt}})</button>
              <button class="krinv-btn ${{currentKrMmMarket === 'KOSDAQ150' ? 'active' : ''}}" onclick="setKrMmMarket('KOSDAQ150')">코스닥 150 (${{kqCnt}})</button>
              <button class="krinv-btn ${{currentKrMmMarket === 'ALL' ? 'active' : ''}}" onclick="setKrMmMarket('ALL')">통합 (${{kpCnt + kqCnt}})</button>
            </div>
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrMmSizeBy === 'MCAP' ? 'active' : ''}}" onclick="setKrMmSizeBy('MCAP')">시가총액 크기</button>
              <button class="krinv-btn ${{currentKrMmSizeBy === 'VAL' ? 'active' : ''}}" onclick="setKrMmSizeBy('VAL')">거래대금 크기</button>
            </div>
            <select class="select-box" style="height:30px; font-size:12px; font-weight:700;" onchange="setKrMmSector(this.value)">${{secOpts}}</select>
            ${{currentKrMmSector ? `<button class="usm-link-btn" onclick="setKrMmSector('')">← 전체 업종 보기</button>` : ''}}
          </div>
          <div class="krmm-legend">
            <span>-4%↓</span>
            <span class="krmm-leg-sw" style="background:#1d4ed8;"></span>
            <span class="krmm-leg-sw" style="background:#2563eb;"></span>
            <span class="krmm-leg-sw" style="background:#3b82f6;"></span>
            <span class="krmm-leg-sw" style="background:#60a5fa;"></span>
            <span class="krmm-leg-sw" style="background:#64748b;"></span>
            <span class="krmm-leg-sw" style="background:#f87171;"></span>
            <span class="krmm-leg-sw" style="background:#ef4444;"></span>
            <span class="krmm-leg-sw" style="background:#dc2626;"></span>
            <span class="krmm-leg-sw" style="background:#b91c1c;"></span>
            <span>+4%↑</span>
          </div>
        </div>
      `;

      wrap.innerHTML = `
        ${{_buildKrIdxStripHtml(kd, true)}}
        ${{toolbarHtml}}
        <div class="krmm-card">
          <div class="krmm-canvas" id="krmmCanvas"></div>
        </div>
      `;
      drawKrMarketMapCanvas();
    }}

    // ================= 나스닥 100 선물 vs 코스피 23시간 전체(DST 자동) + 전날 연속성 오버레이 =================
    const KR_NQ_META = [
      {{ key: 'nq', pField: 'nqP', mField: 'nq', axis: 'L', label: '나스닥100 선물 (10분지연)', short: '나스닥선물', color: '#7c3aed', width: 2.6, dash: '' }},
      {{ key: 'nqEtf', pField: 'nqEtfP', mField: 'nqEtf', axis: 'L', label: '나스닥(H) 실시간', short: '나스닥(H)', color: '#f59e0b', width: 2.2, dash: '4 2' }},
      {{ key: 'kp', pField: 'kpP', mField: 'kospi', axis: 'R', label: '코스피', short: '코스피', color: '#dc2626', width: 2.6, dash: '' }},
      {{ key: 'kq', pField: 'kqP', mField: 'kosdaq', axis: 'R', label: '코스닥', short: '코스닥', color: '#2563eb', width: 2.0, dash: '' }},
      {{ key: 'es', pField: 'esP', mField: 'es', axis: 'L', label: 'S&P500 선물', short: 'S&P선물', color: '#0d9488', width: 1.8, dash: '5 3' }},
    ];

    function _krNqKeyToMin(k) {{
      const s = String(k || '').trim();
      const isNext = s.startsWith('+');
      const raw = isNext ? s.slice(1) : s;
      const parts = raw.split(':');
      if (parts.length < 2) return 480;
      return (isNext ? 1440 : 0) + (parseInt(parts[0], 10) || 0) * 60 + (parseInt(parts[1], 10) || 0);
    }}

    function _krNqFmtKey(k) {{
      const s = String(k || '').trim();
      if (!s) return '-';
      return s.startsWith('+') ? `익${{s.slice(1)}}` : s;
    }}

    function _krNqFmtMin(m) {{
      const isNext = m >= 1440;
      const mmTot = isNext ? (m - 1440) : m;
      const hh = String(Math.floor(mmTot / 60)).padStart(2, '0');
      const mm = String(mmTot % 60).padStart(2, '0');
      return isNext ? `익${{hh}}:${{mm}}` : `${{hh}}:${{mm}}`;
    }}

    function _krNqBaseOf(metaObj, mode) {{
      if (!metaObj) return null;
      if (mode === 'OPEN09') return metaObj.base09 || metaObj.base08 || metaObj.prevClose || null;
      if (mode === 'OPEN08') return metaObj.base08 || metaObj.prevClose || null;
      return metaObj.prevClose || metaObj.base08 || null;
    }}

    function _krNqCalcPctSeries(priceArr, baseVal) {{
      if (!Array.isArray(priceArr) || !baseVal || baseVal <= 0) return (priceArr || []).map(() => null);
      return priceArr.map(p => (p === null || p === undefined || Number.isNaN(Number(p))) ? null : ((Number(p) / baseVal - 1) * 100));
    }}

    function _krNqBuildPctMap(sess, mode) {{
      const pctMap = {{}};
      const nq = sess.nq || {{}};
      const nqEtf = sess.nqEtf || {{}};
      const nqBase = _krNqBaseOf(nq, mode);
      const nqOffset09 = (nq.base09 && nqBase && nqBase > 0 && mode !== 'OPEN09')
        ? ((Number(nq.base09) / Number(nqBase) - 1) * 100)
        : 0;
      const etfBase09 = nqEtf.base09 || nqEtf.base08 || nqEtf.prevClose || null;
      KR_NQ_META.forEach(meta => {{
        if (meta.key === 'nqEtf') {{
          const rawArr = _krNqCalcPctSeries(sess[meta.pField], etfBase09);
          pctMap[meta.key] = rawArr.map(v => (v === null || v === undefined || Number.isNaN(v)) ? null : (nqOffset09 + v));
        }} else {{
          const baseVal = _krNqBaseOf(sess[meta.mField], mode);
          pctMap[meta.key] = _krNqCalcPctSeries(sess[meta.pField], baseVal);
        }}
      }});
      return pctMap;
    }}

    function _krNqPearson(a, b) {{
      const xs = [], ys = [];
      for (let i = 0; i < Math.min(a.length, b.length); i++) {{
        if (a[i] !== null && b[i] !== null && !Number.isNaN(a[i]) && !Number.isNaN(b[i])) {{
          xs.push(a[i]); ys.push(b[i]);
        }}
      }}
      if (xs.length < 5) return null;
      const n = xs.length;
      const mx = xs.reduce((s, v) => s + v, 0) / n;
      const my = ys.reduce((s, v) => s + v, 0) / n;
      let num = 0, dx = 0, dy = 0;
      for (let i = 0; i < n; i++) {{
        const vx = xs[i] - mx, vy = ys[i] - my;
        num += vx * vy; dx += vx * vx; dy += vy * vy;
      }}
      const den = Math.sqrt(dx * dy);
      return den > 1e-9 ? (num / den) : null;
    }}

    function _renderKrNqHoverBarHtml(ctx, idx) {{
      const tm = _krNqFmtKey(ctx.times[idx] || '-');
      const m = ctx.mins[idx] || ctx.startMin || 480;
      const usOpen = ctx.usOpenMin || 1410;
      const usClose = ctx.usCloseMin || 1800;
      const sessTag = m < 540
        ? '<span style="background:#fef3c7;color:#92400e;padding:1px 6px;border-radius:4px;font-weight:800;">NXT 프리</span>'
        : (m <= 930
          ? '<span style="background:#e0f2fe;color:#075985;padding:1px 6px;border-radius:4px;font-weight:800;">KRX 정규장</span>'
          : (m <= 1200
            ? '<span style="background:#e0e7ff;color:#3730a3;padding:1px 6px;border-radius:4px;font-weight:800;">NXT 애프터</span>'
            : (m < usOpen
              ? '<span style="background:#f1f5f9;color:#475569;padding:1px 6px;border-radius:4px;font-weight:800;">🇺🇸 미장 프리</span>'
              : (m <= usClose
                ? '<span style="background:#dbeafe;color:#1d4ed8;padding:1px 6px;border-radius:4px;font-weight:800;">🇺🇸 미장 정규장</span>'
                : '<span style="background:#ede9fe;color:#6d28d9;padding:1px 6px;border-radius:4px;font-weight:800;">🇺🇸 미장 애프터</span>'))));
      const itemsHtml = ctx.useMeta.map(meta => {{
        let p = (ctx.nk[meta.pField] || [])[idx];
        let pct = (ctx.pctMap[meta.key] || [])[idx];
        let lagNote = '';
        if ((p === null || p === undefined || pct === null || pct === undefined) && idx === ctx.lastVisibleIdx) {{
          const arrP = ctx.nk[meta.pField] || [];
          const arrR = ctx.pctMap[meta.key] || [];
          for (let j = Math.min(idx, arrP.length - 1); j >= 0; j--) {{
            if (arrP[j] !== null && arrP[j] !== undefined && arrR[j] !== null && arrR[j] !== undefined) {{
              p = arrP[j]; pct = arrR[j];
              lagNote = ` <span style="font-size:10px;color:#94a3b8;">(${{_krNqFmtKey(ctx.times[j])}})</span>`;
              break;
            }}
          }}
        }}
        if (p === null || p === undefined || pct === null || pct === undefined) {{
          return `<span style="display:inline-flex;align-items:center;gap:4px;opacity:0.45;"><span style="width:8px;height:8px;border-radius:50%;background:${{meta.color}};display:inline-block;"></span><b>${{meta.short}}</b> <span>-</span></span>`;
        }}
        const pStr = (meta.key === 'nqEtf')
          ? `${{Math.round(Number(p)).toLocaleString('ko-KR')}}원`
          : Number(p).toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
        const pctStr = `${{pct >= 0 ? '+' : ''}}${{pct.toFixed(2)}}%`;
        return `<span style="display:inline-flex;align-items:center;gap:4px;"><span style="width:8px;height:8px;border-radius:50%;background:${{meta.color}};display:inline-block;"></span><b style="color:#334155;">${{meta.short}}</b> <span style="color:#475569;font-weight:700;">${{pStr}}</span> <span class="${{_usPctCls(pct)}}" style="font-weight:800;">(${{pctStr}})</span>${{lagNote}}</span>`;
      }}).join('');

      const nqV = (ctx.pctMap.nq || [])[idx];
      const nqEtfV = (ctx.pctMap.nqEtf || [])[idx];
      const kpV = (ctx.pctMap.kp || [])[idx];
      let spHtml = '';
      const useNqV = (nqV !== null && nqV !== undefined) ? nqV : nqEtfV;
      const useNqName = (nqV !== null && nqV !== undefined) ? '코스피−나스닥' : '코스피−나스닥(H)';
      if (useNqV !== null && useNqV !== undefined && kpV !== null && kpV !== undefined) {{
        const sp = kpV - useNqV;
        spHtml = `<span style="margin-left:auto; font-weight:800; color:#334155;">${{useNqName}} <span class="${{_usPctCls(sp)}}">${{sp >= 0 ? '+' : ''}}${{sp.toFixed(2)}}%p</span></span>`;
      }}
      return `<span style="font-weight:800; color:#0f172a;">🕒 ${{tm}}</span>${{sessTag}}${{itemsHtml}}${{spHtml}}`;
    }}

    function _onKrNqChartHover(ev, chartId) {{
      const ctx = (window._krNqChartCtxMap || {{}})[chartId];
      const svg = document.getElementById(`krNqChart_svg_${{chartId}}`);
      if (!ctx || !svg || !ctx.times.length) return;
      const clientX = (ev.touches && ev.touches[0]) ? ev.touches[0].clientX : ev.clientX;
      const rect = svg.getBoundingClientRect();
      if (!rect.width) return;
      const svgX = ((clientX - rect.left) / rect.width) * ctx.W;
      const ratio = Math.max(0, Math.min(1, (svgX - ctx.padL) / Math.max(1, ctx.plotW)));
      const targetMin = ctx.minM + ratio * (ctx.maxM - ctx.minM);
      let bestIdx = 0, bestDiff = Infinity;
      for (let i = 0; i < ctx.mins.length; i++) {{
        if (ctx.mins[i] < ctx.minM || ctx.mins[i] > ctx.maxM) continue;
        const diff = Math.abs(ctx.mins[i] - targetMin);
        if (diff < bestDiff) {{ bestDiff = diff; bestIdx = i; }}
      }}
      const x = ctx.padL + ((ctx.mins[bestIdx] - ctx.minM) / Math.max(1, ctx.maxM - ctx.minM)) * ctx.plotW;
      const vl = document.getElementById(`krNqChart_vline_${{chartId}}`);
      if (vl) {{ vl.setAttribute('x1', x.toFixed(1)); vl.setAttribute('x2', x.toFixed(1)); vl.style.display = ''; }}
      const dg = document.getElementById(`krNqChart_dots_${{chartId}}`);
      if (dg) {{
        dg.innerHTML = ctx.useMeta.map(meta => {{
          const v = (ctx.pctMap[meta.key] || [])[bestIdx];
          if (v === null || v === undefined || Number.isNaN(v)) return '';
          const yMinA = (ctx.dualAxis && meta.axis === 'R') ? ctx.yMinR : ctx.yMinL;
          const yMaxA = (ctx.dualAxis && meta.axis === 'R') ? ctx.yMaxR : ctx.yMaxL;
          const y = ctx.padT + ((yMaxA - v) / Math.max(0.001, yMaxA - yMinA)) * ctx.plotH;
          return `<circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="4.5" fill="${{meta.color}}" stroke="#ffffff" stroke-width="1.6"/>`;
        }}).join('');
        dg.style.display = '';
      }}
      const bar = document.getElementById(`krNqChart_bar_${{chartId}}`);
      if (bar) bar.innerHTML = _renderKrNqHoverBarHtml(ctx, bestIdx);
    }}

    function _onKrNqChartLeave(chartId) {{
      const ctx = (window._krNqChartCtxMap || {{}})[chartId];
      const vl = document.getElementById(`krNqChart_vline_${{chartId}}`);
      const dg = document.getElementById(`krNqChart_dots_${{chartId}}`);
      if (vl) vl.style.display = 'none';
      if (dg) dg.style.display = 'none';
      const bar = document.getElementById(`krNqChart_bar_${{chartId}}`);
      if (bar && ctx && ctx.times.length) {{
        bar.innerHTML = _renderKrNqHoverBarHtml(ctx, ctx.lastVisibleIdx);
      }}
    }}

    function _buildKrNqSessionCardHtml(sess, chartId, isPrev, useMeta, modeTitle) {{
      const times = sess.t || [];
      if (!times.length) return '';
      const pctMap = _krNqBuildPctMap(sess, currentKrNqMode);
      const mins = times.map(_krNqKeyToMin);
      const isDst = Boolean(sess.isDst);
      const startMin = sess.startMin || (isDst ? 420 : 480);
      const endMin = sess.endMin || (startMin + 1380);
      const usOpenMin = sess.usOpenMin || (isDst ? 1350 : 1410);
      const usCloseMin = sess.usCloseMin || (isDst ? 1740 : 1800);

      let minM = startMin, maxM = endMin;
      if (currentKrNqSpan === 'DAY20') {{
        minM = startMin;
        maxM = 1200; // 20:00
      }} else if (currentKrNqSpan === 'ZOOM' && !isPrev) {{
        minM = Math.min(...mins);
        maxM = Math.max(...mins);
        if (maxM <= minM) maxM = minM + 10;
      }}

      let lastVisibleIdx = times.length - 1;
      for (let i = times.length - 1; i >= 0; i--) {{
        if (mins[i] <= maxM) {{ lastVisibleIdx = i; break; }}
      }}

      const isMob = (window.innerWidth <= 640);
      const W = isMob ? 640 : 1200;
      const H = isMob ? 255 : 268;
      const padL = isMob ? 50 : 60;
      const padR = currentKrNqDualAxis ? (isMob ? 50 : 60) : 24;
      const padT = 24;
      const padB = 26;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const xOfMin = (m) => padL + ((m - minM) / Math.max(1, maxM - minM)) * plotW;

      const computeRange = (metas, minSpan = 0.25) => {{
        let mn = Infinity, mx = -Infinity;
        metas.forEach(meta => {{
          const arr = pctMap[meta.key] || [];
          for (let i = 0; i < arr.length; i++) {{
            if (mins[i] < minM || mins[i] > maxM) continue;
            const v = arr[i];
            if (v !== null && v !== undefined && !Number.isNaN(v)) {{
              if (v < mn) mn = v;
              if (v > mx) mx = v;
            }}
          }}
        }});
        if (!Number.isFinite(mn) || !Number.isFinite(mx)) return [-0.5, 0.5];
        const sp = Math.max(minSpan, mx - mn);
        const pad = sp * 0.14;
        return [mn - pad, mx + pad];
      }};

      const leftMetas = currentKrNqDualAxis ? useMeta.filter(m => m.axis === 'L') : useMeta;
      const rightMetas = currentKrNqDualAxis ? useMeta.filter(m => m.axis === 'R') : useMeta;
      const [yMinL, yMaxL] = computeRange(leftMetas.length ? leftMetas : useMeta, 0.2);
      const [yMinR, yMaxR] = currentKrNqDualAxis
        ? computeRange(rightMetas.length ? rightMetas : useMeta, 0.3)
        : [yMinL, yMaxL];

      const yOfMeta = (meta, v) => {{
        const mn = (currentKrNqDualAxis && meta.axis === 'R') ? yMinR : yMinL;
        const mx = (currentKrNqDualAxis && meta.axis === 'R') ? yMaxR : yMaxL;
        return padT + ((mx - v) / Math.max(0.001, mx - mn)) * plotH;
      }};
      const yOfL = (v) => padT + ((yMaxL - v) / Math.max(0.001, yMaxL - yMinL)) * plotH;
      const yOfR = (v) => padT + ((yMaxR - v) / Math.max(0.001, yMaxR - yMinR)) * plotH;

      // 5개 세션 밴드 (NXT 프리 · KRX 정규장 · NXT 애프터 · 미장 프리 · 🇺🇸 미장 정규장 · 애프터)
      const clampX = (m) => Math.max(padL, Math.min(padL + plotW, xOfMin(m)));
      const xSt = clampX(startMin), x09 = clampX(540), x1530 = clampX(930), x20 = clampX(1200);
      const xUsO = clampX(usOpenMin), xUsC = clampX(usCloseMin), xEnd = clampX(endMin);
      let bandsHtml = '';
      const addBand = (xa, xb, fill, op, label, fg, minW) => {{
        if (xb <= xa) return;
        bandsHtml += `<rect x="${{xa.toFixed(1)}}" y="${{padT}}" width="${{(xb - xa).toFixed(1)}}" height="${{plotH}}" fill="${{fill}}" opacity="${{op}}"/>`;
        if (label && (xb - xa) >= minW) {{
          bandsHtml += `<text x="${{((xa + xb) / 2).toFixed(1)}}" y="${{padT - 8}}" text-anchor="middle" font-size="${{isMob ? 8.8 : 9.8}}" font-weight="700" fill="${{fg}}">${{label}}</text>`;
        }}
      }};
      addBand(xSt, x09, '#fffbeb', '0.88', isMob ? 'NXT프리' : 'NXT 프리', '#b45309', 36);
      addBand(x09, x1530, '#ffffff', '1', isMob ? 'KRX 정규장' : '🇰🇷 KRX 정규장 (09:00~15:30)', '#334155', 56);
      addBand(x1530, x20, '#eef2ff', '0.72', isMob ? 'NXT애프터' : 'NXT 애프터', '#4338ca', 44);
      addBand(x20, xUsO, '#f8fafc', '0.95', isMob ? '미장프리' : '🇺🇸 미장 프리', '#64748b', 44);
      addBand(xUsO, xUsC, '#eff6ff', '0.88', isMob ? '🇺🇸 미장 정규' : `🇺🇸 미장 정규장 (${{_krNqFmtMin(usOpenMin)}}~${{_krNqFmtMin(usCloseMin)}})`, '#1d4ed8', 64);
      addBand(xUsC, xEnd, '#f5f3ff', '0.72', '', '#6d28d9', 999);

      [
        {{ x: x09, c: '#f59e0b' }},
        {{ x: x1530, c: '#6366f1' }},
        {{ x: x20, c: '#94a3b8' }},
        {{ x: xUsO, c: '#2563eb' }},
        {{ x: xUsC, c: '#7c3aed' }},
      ].forEach(dl => {{
        if (dl.x > padL + 1 && dl.x < padL + plotW - 1) {{
          bandsHtml += `<line x1="${{dl.x.toFixed(1)}}" y1="${{padT}}" x2="${{dl.x.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="${{dl.c}}" stroke-width="1" stroke-dasharray="3 3" opacity="0.65"/>`;
        }}
      }});

      // 가로 눈금 + 좌/우 이중축
      let yGridHtml = '';
      const fmtAxisPct = (val, span) => `${{val >= 0 ? '+' : ''}}${{val.toFixed(span < 1.2 ? 2 : 1)}}%`;
      const spanL = yMaxL - yMinL;
      const spanR = yMaxR - yMinR;
      if (currentKrNqDualAxis) {{
        yGridHtml += `<text x="${{(padL - 6).toFixed(1)}}" y="${{(padT - 8).toFixed(1)}}" text-anchor="end" font-size="9.5" font-weight="800" fill="#7c3aed">나스닥선물</text>`;
        yGridHtml += `<text x="${{(padL + plotW + 6).toFixed(1)}}" y="${{(padT - 8).toFixed(1)}}" text-anchor="start" font-size="9.5" font-weight="800" fill="#dc2626">코스피</text>`;
      }}
      for (let i = 0; i <= 5; i++) {{
        const frac = i / 5;
        const valL = yMinL + spanL * frac;
        const y = yOfL(valL);
        yGridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        yGridHtml += `<text x="${{(padL - 7).toFixed(1)}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.2" font-weight="700" fill="${{currentKrNqDualAxis ? '#7c3aed' : '#64748b'}}">${{fmtAxisPct(valL, spanL)}}</text>`;
        if (currentKrNqDualAxis) {{
          const valR = yMinR + spanR * frac;
          yGridHtml += `<text x="${{(padL + plotW + 7).toFixed(1)}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10.2" font-weight="700" fill="#dc2626">${{fmtAxisPct(valR, spanR)}}</text>`;
        }}
      }}
      if (!currentKrNqDualAxis) {{
        const yZero = yOfL(0);
        if (yZero >= padT && yZero <= padT + plotH) {{
          yGridHtml += `<line x1="${{padL}}" y1="${{yZero.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{yZero.toFixed(1)}}" stroke="#475569" stroke-width="1.35" stroke-dasharray="4 3"/>`;
        }}
      }} else {{
        const yZeroL = yOfL(0);
        if (yZeroL >= padT && yZeroL <= padT + plotH) {{
          yGridHtml += `<line x1="${{padL}}" y1="${{yZeroL.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{yZeroL.toFixed(1)}}" stroke="#7c3aed" stroke-width="1" stroke-dasharray="3 3" opacity="0.45"/>`;
        }}
        const yZeroR = yOfR(0);
        if (yZeroR >= padT && yZeroR <= padT + plotH) {{
          yGridHtml += `<line x1="${{padL}}" y1="${{yZeroR.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{yZeroR.toFixed(1)}}" stroke="#dc2626" stroke-width="1" stroke-dasharray="3 3" opacity="0.45"/>`;
        }}
      }}

      // X축 눈금 (23시간 DST 자동 / 08~20시 / 진행구간 확대)
      let xTickHtml = '';
      let tickMins;
      if (currentKrNqSpan === 'ZOOM' && !isPrev) {{
        tickMins = [minM, Math.round(minM + (maxM - minM) * 0.25), Math.round(minM + (maxM - minM) * 0.5), Math.round(minM + (maxM - minM) * 0.75), maxM];
      }} else if (currentKrNqSpan === 'DAY20') {{
        tickMins = isDst
          ? [420, 540, 660, 780, 930, 1080, 1200]
          : [480, 540, 660, 780, 930, 1080, 1200];
      }} else {{
        tickMins = isDst
          ? (isMob ? [420, 540, 930, 1200, 1350, 1560, 1740, 1800] : [420, 540, 720, 930, 1080, 1200, 1350, 1500, 1620, 1740, 1800])
          : (isMob ? [480, 540, 930, 1200, 1410, 1620, 1800, 1860] : [480, 540, 720, 930, 1080, 1200, 1410, 1560, 1680, 1800, 1860]);
      }}
      let lastTickX = -999;
      tickMins.forEach(m => {{
        if (m < minM || m > maxM) return;
        const x = xOfMin(m);
        if (x - lastTickX < (isMob ? 36 : 40)) return;
        lastTickX = x;
        xTickHtml += `<line x1="${{x.toFixed(1)}}" y1="${{(padT + plotH).toFixed(1)}}" x2="${{x.toFixed(1)}}" y2="${{(padT + plotH + 4).toFixed(1)}}" stroke="#94a3b8" stroke-width="1"/>`;
        xTickHtml += `<text x="${{x.toFixed(1)}}" y="${{(padT + plotH + 17).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 9.5 : 10.2}}" font-weight="${{(m === 540 || m === 930 || m === usOpenMin) ? '800' : '600'}}" fill="${{m >= 1440 ? '#1d4ed8' : '#475569'}}">${{_krNqFmtMin(m)}}</text>`;
      }});

      // 곡선 + 끝점 동색 라벨(겹침 방지)
      let linesHtml = '';
      const endLabels = [];
      useMeta.forEach(meta => {{
        const arr = pctMap[meta.key] || [];
        let dStr = '';
        let lastIdx = -1;
        for (let i = 0; i < times.length; i++) {{
          if (mins[i] < minM || mins[i] > maxM) continue;
          const v = arr[i];
          if (v === null || v === undefined || Number.isNaN(v)) continue;
          const x = xOfMin(mins[i]);
          const y = yOfMeta(meta, v);
          dStr += (dStr ? ' L ' : 'M ') + `${{x.toFixed(1)}} ${{y.toFixed(1)}}`;
          lastIdx = i;
        }}
        if (!dStr || lastIdx < 0) return;
        const lx = xOfMin(mins[lastIdx]);
        const lv = arr[lastIdx];
        const ly = yOfMeta(meta, lv);
        const dashAttr = meta.dash ? `stroke-dasharray="${{meta.dash}}"` : '';
        linesHtml += `<path d="${{dStr}}" fill="none" stroke="${{meta.color}}" stroke-width="${{meta.width}}" ${{dashAttr}} stroke-linejoin="round" stroke-linecap="round"/>`;
        linesHtml += `<circle cx="${{lx.toFixed(1)}}" cy="${{ly.toFixed(1)}}" r="3.5" fill="${{meta.color}}" stroke="#ffffff" stroke-width="1.3"/>`;
        endLabels.push({{
          short: meta.short,
          valTxt: `${{lv >= 0 ? '+' : ''}}${{lv.toFixed(2)}}%`,
          color: meta.color,
          x: lx,
          rawY: ly,
          y: ly,
        }});
      }});

      const minGap = isMob ? 14 : 16;
      const topLim = padT + 9, botLim = padT + plotH - 6;
      endLabels.sort((a, b) => a.rawY - b.rawY);
      for (let i = 0; i < endLabels.length; i++) {{
        endLabels[i].y = (i === 0) ? Math.max(topLim, Math.min(botLim, endLabels[i].rawY)) : Math.max(endLabels[i].rawY, endLabels[i - 1].y + minGap);
      }}
      for (let i = endLabels.length - 1; i >= 0; i--) {{
        endLabels[i].y = (i === endLabels.length - 1) ? Math.min(botLim, endLabels[i].y) : Math.min(endLabels[i].y, endLabels[i + 1].y - minGap);
        if (endLabels[i].y < topLim) endLabels[i].y = topLim;
      }}
      endLabels.forEach(lb => {{
        const placeLeft = (lb.x + (isMob ? 82 : 118) > padL + plotW);
        const tx = placeLeft ? (lb.x - 8) : (lb.x + 9);
        const anc = placeLeft ? 'end' : 'start';
        if (Math.abs(lb.y - lb.rawY) >= 2.5) {{
          linesHtml += `<line x1="${{(placeLeft ? lb.x - 4 : lb.x + 4).toFixed(1)}}" y1="${{lb.rawY.toFixed(1)}}" x2="${{(placeLeft ? tx + 2 : tx - 2).toFixed(1)}}" y2="${{lb.y.toFixed(1)}}" stroke="${{lb.color}}" stroke-width="1" stroke-opacity="0.55"/>`;
        }}
        const txt = isMob ? lb.short : `${{lb.short}} ${{lb.valTxt}}`;
        linesHtml += `<text x="${{tx.toFixed(1)}}" y="${{(lb.y + 3.8).toFixed(1)}}" text-anchor="${{anc}}" font-size="${{isMob ? 9.8 : 11.2}}" font-weight="800" fill="${{lb.color}}" paint-order="stroke" stroke="#ffffff" stroke-width="3.6" stroke-linejoin="round" style="pointer-events:none;">${{txt}}</text>`;
      }});

      const svgHtml = `
        <svg id="krNqChart_svg_${{chartId}}" viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block; user-select:none; touch-action:pan-y;">
          ${{bandsHtml}}
          <rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="none" stroke="#cbd5e1" stroke-width="1"/>
          ${{yGridHtml}}
          ${{xTickHtml}}
          ${{linesHtml}}
          <line id="krNqChart_vline_${{chartId}}" x1="0" y1="${{padT}}" x2="0" y2="${{(padT + plotH).toFixed(1)}}" stroke="#0f172a" stroke-width="1.2" stroke-dasharray="3 2" style="display:none; pointer-events:none;"/>
          <g id="krNqChart_dots_${{chartId}}" style="display:none; pointer-events:none;"></g>
          <rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"
            onmousemove="_onKrNqChartHover(event, '${{chartId}}')"
            ontouchmove="_onKrNqChartHover(event, '${{chartId}}')"
            onmouseleave="_onKrNqChartLeave('${{chartId}}')"/>
        </svg>
      `;

      window._krNqChartCtxMap = window._krNqChartCtxMap || {{}};
      const ctx = {{
        W, H, padL, padR, padT, padB, plotW, plotH,
        minM, maxM, startMin, usOpenMin, usCloseMin,
        yMinL, yMaxL, yMinR, yMaxR,
        dualAxis: currentKrNqDualAxis, times, mins, lastVisibleIdx,
        nk: sess, pctMap, useMeta,
      }};
      window._krNqChartCtxMap[chartId] = ctx;

      const sNq = sess.nq || {{}};
      const sKp = sess.kospi || {{}};
      const fmtChg = (v) => (v !== null && v !== undefined) ? `${{v >= 0 ? '+' : ''}}${{Number(v).toFixed(2)}}%` : '-';
      const spanLbl = (currentKrNqSpan === 'DAY20')
        ? (isDst ? '07:00 ~ 20:00 · 서머타임' : '08:00 ~ 20:00')
        : (sess.sessionLabel || '08:00 ~ 익일 07:00');
      const cardTitle = isPrev
        ? `🕰️ 전날 세션 · ${{escapeHtml(sess.tradeDate || '-')}} (${{escapeHtml(spanLbl)}}) · 연속성 비교`
        : `🌐 오늘 세션 · ${{escapeHtml(sess.tradeDate || '-')}} (${{escapeHtml(spanLbl)}})`;
      const cardSub = isPrev
        ? (currentKrNqSpan === 'DAY20'
            ? `전날 코스피 <b class="${{_usPctCls(sKp.chgPct)}}">${{fmtChg(sKp.chgPct)}}</b>(15:30) · 전날 밤 나스닥선물 최종 마감 <b class="${{_usPctCls(sNq.chgPct)}}">${{fmtChg(sNq.chgPct)}}</b>(${{_krNqFmtKey(sNq.latestTime)}}) · <b>23시간</b> 선택 시 밤새 연속 흐름 확인`
            : `전날 코스피 <b class="${{_usPctCls(sKp.chgPct)}}">${{fmtChg(sKp.chgPct)}}</b>(15:30) → 전날 밤 나스닥선물 마감 <b class="${{_usPctCls(sNq.chgPct)}}">${{fmtChg(sNq.chgPct)}}</b>(${{_krNqFmtKey(sNq.latestTime)}}) · 오른쪽 끝이 위 오늘 차트 왼쪽과 이어집니다`)
        : `${{modeTitle}} · 나스닥선물(CME 10분지연) + 주황점선 KODEX 나스닥100(H) 09:00~15:30 실시간 보완`;

      return `
        <div class="krinv-card" style="${{isPrev ? 'border-top:3px solid #64748b;' : 'border-top:3px solid #7c3aed;'}}">
          <div class="krinv-card-head" style="margin-bottom:5px;">
            <div class="krinv-card-title">${{cardTitle}}</div>
            <div class="krinv-sub-note">${{cardSub}}</div>
          </div>
          <div class="krinv-hover-bar" id="krNqChart_bar_${{chartId}}">${{_renderKrNqHoverBarHtml(ctx, lastVisibleIdx)}}</div>
          <div class="krinv-chart-wrap">${{svgHtml}}</div>
        </div>
      `;
    }}

    function renderKrNqKospiView(kd, wrap) {{
      const nk = kd.nasdaqKospi || {{}};
      const times = nk.t || [];
      const nq = nk.nq || {{}};
      const nqEtf = nk.nqEtf || {{}};
      const kp = nk.kospi || {{}};
      const kq = nk.kosdaq || {{}};
      const es = nk.es || {{}};
      const isDst = Boolean(nk.isDst);
      const sessRangeTxt = isDst ? '07:00 ~ 익일 06:00 · 서머타임' : '08:00 ~ 익일 07:00 · 표준시';
      const startHmTxt = isDst ? '07:00' : '08:00';

      const activeRangeTxt = (currentKrNqSpan === 'DAY20')
        ? (isDst ? '07:00 ~ 20:00 · 서머타임' : '08:00 ~ 20:00')
        : sessRangeTxt;
      document.getElementById('pageTitle').textContent = `🌐 나스닥 100 선물 · 코스피 동조화 (${{activeRangeTxt}})`;
      document.getElementById('pageSubtitle').textContent = currentKrNqSpan === 'DAY20'
        ? `국내장(${{activeRangeTxt}}) 중심으로 나스닥 100 선물·KODEX 나스닥100(H)·코스피를 겹쳐 비교하며, 23시간 버튼으로 밤새 전체 세션(${{sessRangeTxt}})을 확장할 수 있습니다`
        : `나스닥 100 선물 전체 세션(${{sessRangeTxt}})과 국내 환헤지 나스닥100(H) 실시간 흐름 위에 코스피를 겹치고, 아래 전날 차트와 연속성을 비교합니다`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 오늘: ${{escapeHtml(nk.tradeDate || kd.tradeDate || '-')}}${{nk.prevSession && nk.prevSession.tradeDate ? ` (전날: ${{escapeHtml(nk.prevSession.tradeDate)}})` : ''}}</span>
        <span class="meta-pill" style="background:#f5f3ff; color:#6d28d9; border-color:#ddd6fe;">🟣 나스닥선물(10분지연) ${{escapeHtml(_krNqFmtKey(nq.latestTime))}}</span>
        <span class="meta-pill" style="background:#fffbeb; color:#b45309; border-color:#fde68a;">🟠 나스닥(H) 실시간 ${{escapeHtml(_krNqFmtKey(nqEtf.latestTime || '09:00~'))}}</span>
        <span class="meta-pill" style="background:#fef2f2; color:#dc2626; border-color:#fecaca;">🔴 코스피 ${{escapeHtml(_krNqFmtKey(kp.latestTime))}}</span>
        <span class="meta-pill">🔄 2분(08~15:30)·5분 자동 갱신</span>
      `;

      if (!times.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🌐 나스닥 100 선물 · 코스피 장중 데이터가 아직 수집되지 않았습니다</h3><p><code>python kr_market.py</code> 실행 시 23시간 전체 시계열과 전날 세션이 자동 반영됩니다.</p></div>`;
        return;
      }}

      const pctMap = _krNqBuildPctMap(nk, currentKrNqMode);
      const activeMeta = KR_NQ_META.filter(m => currentKrNqLines[m.key]);
      const useMeta = activeMeta.length ? activeMeta : [KR_NQ_META[0], KR_NQ_META[2]];

      const lastNonNull = (arr) => {{
        for (let i = arr.length - 1; i >= 0; i--) {{
          if (arr[i] !== null && arr[i] !== undefined && !Number.isNaN(arr[i])) return arr[i];
        }}
        return null;
      }};
      const lastNqPct = lastNonNull(pctMap.nq);
      const lastKpPct = lastNonNull(pctMap.kp);
      const spread = (lastKpPct !== null && lastNqPct !== null) ? (lastKpPct - lastNqPct) : null;
      const corr = _krNqPearson(pctMap.nq, pctMap.kp);
      const corrDesc = corr === null ? '장중 데이터 누적 중' : (corr >= 0.6 ? '강한 양의 동조화' : (corr >= 0.25 ? '완만한 동조화' : (corr <= -0.35 ? '역행(디커플링)' : '독자 흐름')));

      const fmtP = (v) => (v !== null && v !== undefined) ? Number(v).toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}) : '-';
      const fmtChg = (v) => (v !== null && v !== undefined) ? `${{v >= 0 ? '+' : ''}}${{Number(v).toFixed(2)}}%` : '-';
      const modeTitle = currentKrNqMode === 'OPEN09' ? '09:00 개장 기준' : (currentKrNqMode === 'OPEN08' ? `${{startHmTxt}} 출발 기준` : '전일 종가 대비');

      const etfBase09 = nqEtf.base09 || nqEtf.base08 || nqEtf.prevClose || null;
      const nqFrom08 = (nq.price && nq.base08) ? ((nq.price / nq.base08 - 1) * 100) : null;
      const etfFrom09 = (nqEtf.price && etfBase09) ? ((nqEtf.price / etfBase09 - 1) * 100) : null;
      const kpFrom09 = (kp.price && kp.base09) ? ((kp.price / kp.base09 - 1) * 100) : null;
      const kqFrom09 = (kq.price && kq.base09) ? ((kq.price / kq.base09 - 1) * 100) : null;

      const kpiHtml = `
        <div class="krnq-kpi-grid">
          <div class="krnq-kpi" style="border-top:3px solid #7c3aed;">
            <div class="krnq-kpi-top">
              <span>🟣 나스닥 100 선물 (NQ=F) <span style="font-size:10px; background:#f3e8ff; color:#6d28d9; padding:1px 5px; border-radius:4px; font-weight:700;">CME 10분지연</span></span>
              <span style="font-size:10.5px; color:#64748b;">${{escapeHtml(_krNqFmtKey(nq.latestTime))}}</span>
            </div>
            <div class="krnq-kpi-val">
              <span class="krnq-kpi-price">${{fmtP(nq.price)}}</span>
              <span class="krnq-kpi-chg ${{_usPctCls(nq.chgPct)}}">${{fmtChg(nq.chgPct)}}</span>
            </div>
            <div class="krnq-kpi-sub">
              ${{startHmTxt}} 대비 <b class="${{_usPctCls(nqFrom08)}}">${{fmtChg(nqFrom08)}}</b> · 전일 ${{fmtP(nq.prevClose)}}
              ${{nqEtf.price ? `<div style="margin-top:3px; padding-top:3px; border-top:1px dashed #e2e8f0; color:#b45309; font-weight:700;">🟠 실시간 보완 · 나스닥(H) ${{Math.round(nqEtf.price).toLocaleString('ko-KR')}}원 <span class="${{_usPctCls(etfFrom09)}}">(09시比 ${{fmtChg(etfFrom09)}})</span> <span style="font-size:10px; color:#64748b; font-weight:600;">· ${{escapeHtml(_krNqFmtKey(nqEtf.latestTime))}}</span></div>` : ''}}
            </div>
          </div>
          <div class="krnq-kpi" style="border-top:3px solid #dc2626;">
            <div class="krnq-kpi-top"><span>🔴 코스피 (KOSPI)</span><span style="font-size:10.5px; color:#64748b;">${{escapeHtml(_krNqFmtKey(kp.latestTime || '09:00~'))}}</span></div>
            <div class="krnq-kpi-val">
              <span class="krnq-kpi-price">${{fmtP(kp.price)}}</span>
              <span class="krnq-kpi-chg ${{_usPctCls(kp.chgPct)}}">${{fmtChg(kp.chgPct)}}</span>
            </div>
            <div class="krnq-kpi-sub">09:00 시초 대비 <b class="${{_usPctCls(kpFrom09)}}">${{fmtChg(kpFrom09)}}</b> · 전일 ${{fmtP(kp.prevClose)}}</div>
          </div>
          <div class="krnq-kpi" style="border-top:3px solid #2563eb;">
            <div class="krnq-kpi-top"><span>🔵 코스닥 (KOSDAQ)</span><span style="font-size:10.5px; color:#64748b;">${{escapeHtml(_krNqFmtKey(kq.latestTime || '09:00~'))}}</span></div>
            <div class="krnq-kpi-val">
              <span class="krnq-kpi-price">${{fmtP(kq.price)}}</span>
              <span class="krnq-kpi-chg ${{_usPctCls(kq.chgPct)}}">${{fmtChg(kq.chgPct)}}</span>
            </div>
            <div class="krnq-kpi-sub">09:00 시초 대비 <b class="${{_usPctCls(kqFrom09)}}">${{fmtChg(kqFrom09)}}</b> · 전일 ${{fmtP(kq.prevClose)}}</div>
          </div>
          <div class="krnq-kpi" style="border-top:3px solid #0f172a;">
            <div class="krnq-kpi-top"><span>⚖️ 코스피 − 나스닥선물 괴리</span><span style="font-size:10.5px; color:#64748b;">${{modeTitle}}</span></div>
            <div class="krnq-kpi-val">
              <span class="krnq-kpi-price ${{_usPctCls(spread)}}">${{spread !== null ? `${{spread >= 0 ? '+' : ''}}${{spread.toFixed(2)}}%p` : '-'}}</span>
            </div>
            <div class="krnq-kpi-sub">장중 상관계수 ${{corr !== null ? `<b>r=${{corr >= 0 ? '+' : ''}}${{corr.toFixed(2)}}</b> (${{corrDesc}})` : corrDesc}}</div>
          </div>
        </div>
      `;

      const fullBtnTxt = isDst ? '23시간 (07~익06시)' : '23시간 (08~익07시)';
      const dayBtnTxt = isDst ? '국내장 (07~20시)' : '국내장 (08~20시)';
      const toolbarHtml = `
        <div class="krinv-toolbar">
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:7px;">
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrNqMode === 'PREV' ? 'active' : ''}}" onclick="setKrNqMode('PREV')">전일 종가 대비 (%)</button>
              <button class="krinv-btn ${{currentKrNqMode === 'OPEN09' ? 'active' : ''}}" onclick="setKrNqMode('OPEN09')">09:00 개장 기준</button>
              <button class="krinv-btn ${{currentKrNqMode === 'OPEN08' ? 'active' : ''}}" onclick="setKrNqMode('OPEN08')">${{startHmTxt}} 출발 기준</button>
            </div>
            <div style="display:flex; flex-wrap:wrap; align-items:center; gap:5px;">
              ${{KR_NQ_META.map(m => {{
                const on = !!currentKrNqLines[m.key];
                const lv = lastNonNull(pctMap[m.key]);
                return `<button class="krinv-chip ${{on ? '' : 'off'}}" onclick="toggleKrNqLine('${{m.key}}')">
                  <span class="krinv-dot" style="background:${{m.color}};"></span>
                  <span>${{m.label}}</span>
                  ${{lv !== null ? `<span class="${{_usPctCls(lv)}}">${{fmtChg(lv)}}</span>` : ''}}
                </button>`;
              }}).join('')}}
            </div>
          </div>
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:6px;">
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrNqDualAxis ? 'active' : ''}}" onclick="setKrNqDualAxis(true)">이중축</button>
              <button class="krinv-btn ${{!currentKrNqDualAxis ? 'active' : ''}}" onclick="setKrNqDualAxis(false)">단일축</button>
            </div>
            <div class="krinv-btn-group">
              <button class="krinv-btn ${{currentKrNqSpan === 'DAY20' ? 'active' : ''}}" onclick="setKrNqSpan('DAY20')">${{dayBtnTxt}}</button>
              <button class="krinv-btn ${{currentKrNqSpan === 'FULL23' ? 'active' : ''}}" onclick="setKrNqSpan('FULL23')">${{fullBtnTxt}}</button>
              <button class="krinv-btn ${{currentKrNqSpan === 'ZOOM' ? 'active' : ''}}" onclick="setKrNqSpan('ZOOM')">진행구간 확대</button>
            </div>
          </div>
        </div>
      `;

      window._krNqChartCtxMap = {{}};
      const todayCardHtml = _buildKrNqSessionCardHtml(nk, 'today', false, useMeta, modeTitle);
      const prevCardHtml = (nk.prevSession && Array.isArray(nk.prevSession.t) && nk.prevSession.t.length)
        ? _buildKrNqSessionCardHtml(nk.prevSession, 'prev', true, useMeta, modeTitle)
        : '';

      wrap.innerHTML = `
        ${{kpiHtml}}
        ${{toolbarHtml}}
        ${{todayCardHtml}}
        ${{prevCardHtml}}
      `;
    }}

    function renderKrMarketView() {{
      const wrap = document.getElementById('krMarketBodyWrap');
      if (!wrap) return;
      const kd = KR_DATA || {{ indices: [], bullets: [], krxTopVal: [], krxTopUp: [], nxtTopVal: [], nxtTopUp: [], krxThemeFlow: [], nxtThemeFlow: [], intradaySnapshots: [], intradayInvestor: {{}}, nasdaqKospi: {{}}, marketMap: {{}}, sectorStrength: [], news: [] }};
      updateKrControlButtons();
      if (currentKrTab === 'THEMEMAP') {{
        renderKrThemeMapView(kd, wrap);
        return;
      }}
      if (currentKrTab === 'MARKETMAP') {{
        renderKrMarketMapView(kd, wrap);
        return;
      }}
      if (currentKrTab === 'INVESTOR') {{
        renderKrInvestorFlowView(kd, wrap);
        return;
      }}
      if (currentKrTab === 'NQKOSPI') {{
        renderKrNqKospiView(kd, wrap);
        return;
      }}
      const isNxt = (currentKrMarketMode === 'NXT');
      const idxs = kd.indices || [];
      const bullets = kd.bullets || [];
      const topValList = ((isNxt ? kd.nxtTopVal : kd.krxTopVal) || kd.nxtTopVal || []).slice(0, 15);
      const topUpList = ((isNxt ? kd.nxtTopUp : kd.krxTopUp) || kd.nxtTopUp || []).slice(0, 15);
      const themeFlow = (isNxt ? kd.nxtThemeFlow : kd.krxThemeFlow) || kd.nxtThemeFlow || [];
      const snaps = kd.intradaySnapshots || [];
      const news = kd.news || [];

      document.getElementById('pageTitle').textContent = '🇰🇷 국내 전체 시장 · NXT · 섹터 강도';
      document.getElementById('pageSubtitle').textContent = '국내 전체 시장(KRX) & NXT 프리마켓(08:02~08:51 10분 단위) 자금 집중 종목 + 시간대별 변화 추적 (장중 10:03 / 12:03 / 14:03 / 15:40 / 20:05)';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 기준일: ${{kd.tradeDate || '-'}}</span>
        <span class="meta-pill" style="background:#fffbeb; color:#b45309; border-color:#fcd34d;">${{escapeHtml(kd.sessionLabel || '국내 시장')}}</span>
        <span class="meta-pill">🏛️ KRX ${{_krFmtEok(kd.totalKrxValEok || 0)}} · ⚡ NXT ${{_krFmtEok(kd.totalNxtValEok || 0)}}</span>
        <span class="meta-pill">🕒 스냅샷 ${{snaps.length}}회 · ${{kd.updatedAt || '-'}}</span>
      `;

      if (!idxs.length && !(kd.sectorStrength || []).length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🇰🇷 국내 시장 데이터가 아직 수집되지 않았습니다</h3><p><code>python kr_market.py</code> 실행 시 국내 전체 시장·NXT 집중 매수 및 42개 섹터 강도 보드가 자동 반영됩니다.</p></div>`;
        return;
      }}

      // 1) 국내 시장 히어로 브리핑 카드 + 전체시장/NXT 메인 전환 버튼
      const tagClsMap = {{ '국내 지수': '', '거래대금 TOP': 'mac', 'NXT 자금집중': 'mac', '전체 급등주': 'kr', 'NXT 급등주': 'kr', '주도 섹터': 'sec' }};
      const heroHtml = `
        <div class="usm-hero">
          <div class="usm-hero-head" style="background:linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #065f46 100%);">
            <div class="usm-hero-title">🇰🇷 ${{escapeHtml(kd.tradeDate || '')}} 국내 증시 · ${{isNxt ? 'NXT(프리/애프터)' : '전체 시장(KRX)'}} 브리핑</div>
            <div class="usm-hero-pills">
              <span class="usm-pill ${{!isNxt ? 'kr-pos' : 'neu'}}" style="cursor:pointer;" onclick="setKrMarketMode('KRX')">🏛️ 전체 시장 (KRX)</span>
              <span class="usm-pill ${{isNxt ? 'kr-pos' : 'neu'}}" style="cursor:pointer;" onclick="setKrMarketMode('NXT')">⚡ NXT (08:30 프리/애프터)</span>
              <span class="usm-pill neu" style="cursor:pointer;" onclick="const el=document.getElementById('krmSectorStrengthCard'); if(el) el.scrollIntoView({{behavior:'smooth', block:'start'}});">🧱 섹터 강도 ↓</span>
            </div>
          </div>
          <div class="usm-bullets">
            ${{bullets.map(b => `
              <div class="usm-bullet">
                <span class="usm-btag ${{tagClsMap[b.tag] || ''}}">${{escapeHtml(b.tag || '요약')}}</span>
                <span>${{escapeHtml(b.text || '')}}</span>
              </div>
            `).join('')}}
          </div>
        </div>
      `;

      // 2) 국내 4대 주요 지표 카드
      const idxHtml = _buildKrIdxStripHtml(kd);

      // 3) 시간대별 변화 추적 보드 (업데이트 시각마다 섹터·지수 변화 누적 표시)
      let timelineHtml = '';
      if (snaps.length >= 2) {{
        const latestSp = snaps[snaps.length - 1];
        const prevSp = snaps[snaps.length - 2];
        const secList = kd.sectorStrength || [];
        const withDelta = secList.map(s => {{
          const mCur = isNxt ? (latestSp.sectorsNxt || latestSp.sectors || {{}}) : (latestSp.sectorsKrx || latestSp.sectors || {{}});
          const mPrv = isNxt ? (prevSp.sectorsNxt || prevSp.sectors || {{}}) : (prevSp.sectorsKrx || prevSp.sectors || {{}});
          const cv = mCur[s.id], pv = mPrv[s.id];
          const dl = (cv !== undefined && pv !== undefined) ? Number((Number(cv) - Number(pv)).toFixed(2)) : null;
          return {{ ...s, _cur: cv, _prv: pv, _dl: dl }};
        }}).filter(s => s._dl !== null);
        const topAccel = [...withDelta].sort((a, b) => b._dl - a._dl).slice(0, 5);
        const topFade = [...withDelta].sort((a, b) => a._dl - b._dl).slice(0, 5);
        const topMoveTable = [...withDelta].sort((a, b) => Math.abs(b._dl) - Math.abs(a._dl)).slice(0, 10);

        timelineHtml = `
          <div class="usm-card" id="krmTimelineCard">
            <div class="usm-sec-title">
              <span>🕒 시간대별 섹터 변화 추적 (${{escapeHtml(prevSp.label)}} → ${{escapeHtml(latestSp.label)}})</span>
              <span style="font-size:11px; color:#64748b; font-weight:600;">오늘 총 ${{snaps.length}}회 스냅샷 비교 · 클릭 시 섹터 상세</span>
            </div>
            <div class="usm-two-col" style="margin-bottom:12px;">
              <div>
                <div style="font-size:11.5px; font-weight:900; color:#dc2626; margin-bottom:5px;">🔥 직전 대비 모멘텀 가속 TOP 5</div>
                <div class="usm-mini-list">
                  ${{topAccel.map(s => `
                    <div class="usm-mini-row" style="cursor:pointer;" onclick="openKrThemeModal('${{s.id}}')">
                      <span style="font-weight:800; color:#0f172a;">${{s.icon || ''}} ${{escapeHtml(s.name)}}</span>
                      <span style="display:flex; gap:8px; align-items:center; font-variant-numeric:tabular-nums;">
                        <span style="font-size:11px; color:#64748b;">${{_usFmtPct(s._prv)}} → ${{_usFmtPct(s._cur)}}</span>
                        <b class="pct-up" style="min-width:56px; text-align:right;">▲+${{s._dl.toFixed(2)}}%p</b>
                      </span>
                    </div>
                  `).join('')}}
                </div>
              </div>
              <div>
                <div style="font-size:11.5px; font-weight:900; color:#2563eb; margin-bottom:5px;">❄️ 직전 대비 약세 전환 / 숨고르기 TOP 5</div>
                <div class="usm-mini-list">
                  ${{topFade.map(s => `
                    <div class="usm-mini-row" style="cursor:pointer;" onclick="openKrThemeModal('${{s.id}}')">
                      <span style="font-weight:800; color:#0f172a;">${{s.icon || ''}} ${{escapeHtml(s.name)}}</span>
                      <span style="display:flex; gap:8px; align-items:center; font-variant-numeric:tabular-nums;">
                        <span style="font-size:11px; color:#64748b;">${{_usFmtPct(s._prv)}} → ${{_usFmtPct(s._cur)}}</span>
                        <b class="${{s._dl < 0 ? 'pct-down' : 'pct-up'}}" style="min-width:56px; text-align:right;">${{s._dl < 0 ? '▼' : '▲+'}}${{Math.abs(s._dl).toFixed(2)}}%p</b>
                      </span>
                    </div>
                  `).join('')}}
                </div>
              </div>
            </div>
            <div style="overflow-x:auto;">
              <table class="pe-tbl" style="font-size:11.5px;">
                <thead>
                  <tr>
                    <th class="lft">변동 큰 주요 섹터</th>
                    ${{snaps.map(sp => `<th class="ctr">${{escapeHtml(sp.time)}}<div style="font-size:9.5px; font-weight:600; color:#64748b;">${{sp.kospiChg !== null && sp.kospiChg !== undefined ? 'KP ' + _usFmtPct(sp.kospiChg) : sp.mode}}</div></th>`).join('')}}
                    <th class="ctr">직전 대비</th>
                  </tr>
                </thead>
                <tbody>
                  ${{topMoveTable.map(s => `
                    <tr style="cursor:pointer;" onclick="openKrThemeModal('${{s.id}}')">
                      <td class="lft" style="font-weight:800; color:#0f172a;">${{s.icon || ''}} ${{escapeHtml(s.name)}}</td>
                      ${{snaps.map(sp => {{
                        const sm = isNxt ? (sp.sectorsNxt || sp.sectors || {{}}) : (sp.sectorsKrx || sp.sectors || {{}});
                        const v = sm[s.id];
                        return `<td class="ctr ${{_usPctCls(v)}}" style="font-weight:700;">${{_usFmtPct(v)}}</td>`;
                      }}).join('')}}
                      <td class="ctr ${{s._dl > 0 ? 'pct-up' : (s._dl < 0 ? 'pct-down' : '')}}" style="font-weight:900;">${{s._dl > 0 ? '▲+' : (s._dl < 0 ? '▼' : '')}}${{Math.abs(s._dl).toFixed(2)}}%p</td>
                    </tr>
                  `).join('')}}
                </tbody>
              </table>
            </div>
          </div>
        `;
      }} else if (snaps.length === 1) {{
        const sp0 = snaps[0];
        timelineHtml = `
          <div class="usm-card" id="krmTimelineCard" style="background:linear-gradient(135deg,#f8fafc,#f0f9ff); border-color:#bae6fd;">
            <div style="display:flex; align-items:center; justify-content:space-between; gap:8px; flex-wrap:wrap; font-size:12.5px;">
              <div>
                <b style="color:#0369a1;">🕒 시간대별 변화 추적 활성화됨</b>
                <span style="color:#334155; margin-left:6px;">현재 기준 스냅샷: <b>${{escapeHtml(sp0.label)}}</b> (코스피 ${{_usFmtPct(sp0.kospiChg)}} · 코스닥 ${{_usFmtPct(sp0.kosdaqChg)}})</span>
              </div>
              <span style="font-size:11.5px; color:#475569; font-weight:600;">평일 08:02~08:51(10분 단위 NXT) → 10:03 → 12:03 → 14:03 → 15:40 → 20:05 업데이트마다 직전 대비 변화(▲/▼%p)가 자동 누적 비교됩니다.</span>
            </div>
          </div>
        `;
      }}

      // 4) 거래대금 TOP 15 & 상승률 급등 TOP 15 (전체 시장 KRX 또는 NXT 전환)
      const renderRows = (arr) => arr.map((s, idx) => {{
        const chg = isNxt ? s.nxtChg : s.krxChg;
        const val = isNxt ? s.nxtValEok : s.krxValEok;
        return `<a class="usm-mini-row" href="https://stock.naver.com/domestic/stock/${{s.code}}/price" target="_blank" rel="noopener noreferrer" data-live-code="${{s.code}}" data-live-name="${{escapeHtml(s.name)}}">
          <span style="display:flex; align-items:center; gap:6px; min-width:0; flex:1;">
            <span style="font-size:11px; font-weight:900; color:#64748b; width:18px; flex-shrink:0;">${{idx + 1}}</span>
            <b style="color:#0f172a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${{escapeHtml(s.name)}}</b>
            ${{s.theme ? `<span style="font-size:10px; font-weight:700; color:#1d4ed8; background:#eff6ff; border:1px solid #dbeafe; padding:1px 5px; border-radius:4px; white-space:nowrap;">${{escapeHtml(s.theme)}}</span>` : ''}}
          </span>
          <span style="display:flex; align-items:center; gap:8px; flex-shrink:0; font-variant-numeric:tabular-nums;">
            <span style="font-size:11.5px; font-weight:800; color:#b45309; background:#fffbeb; padding:1px 6px; border-radius:5px;">${{_krFmtEok(val)}}</span>
            <b class="${{_usPctCls(chg)}}" style="min-width:56px; text-align:right; font-size:12.5px;">${{_usFmtPct(chg)}}</b>
          </span>
        </a>`;
      }}).join('');

      const boardModeTitle = isNxt ? '⚡ NXT(넥스트레이드)' : '🏛️ 국내 전체 시장(KRX)';
      const topBoardHtml = `
        <div class="usm-two-col" id="krmNxtBoard">
          <div class="usm-card">
            <div class="usm-sec-title">
              <span>💰 ${{boardModeTitle}} 거래대금 TOP 15</span>
              <span style="font-size:11px; color:#64748b; font-weight:600;">호버→실시간주가 · 클릭→네이버</span>
            </div>
            <div class="usm-mini-list">${{renderRows(topValList) || '<div style="padding:18px; text-align:center; color:#94a3b8;">거래 데이터가 없습니다.</div>'}}</div>
          </div>
          <div class="usm-card">
            <div class="usm-sec-title">
              <span>🚀 ${{boardModeTitle}} 상승률 급등 TOP 15</span>
              <span style="font-size:11px; color:#64748b; font-weight:600;">거래대금 필터 적용 강세주</span>
            </div>
            <div class="usm-mini-list">${{renderRows(topUpList) || '<div style="padding:18px; text-align:center; color:#94a3b8;">급등 데이터가 없습니다.</div>'}}</div>
          </div>
        </div>
      `;

      // 5) 자금 집중 국내 테마 TOP 8 바 차트
      const maxThemeVal = Math.max(1, ...themeFlow.map(t => Number(t.valEok ?? t.nxtValEok) || 0));
      const themeBarHtml = themeFlow.length ? `
        <div class="usm-card">
          <div class="usm-sec-title">
            <span>🔥 ${{boardModeTitle}} 거래대금 집중 국내 테마 TOP ${{themeFlow.length}}</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">클릭 시 테마 구성종목 팝업 · 단위: 억원</span>
          </div>
          <div>
            ${{themeFlow.map(tf => {{
              const vEok = Number(tf.valEok ?? tf.nxtValEok) || 0;
              const avgC = tf.avgChg ?? tf.avgNxtChg ?? 0;
              const w = Math.max(4, (vEok / maxThemeVal * 100)).toFixed(1);
              const barCol = avgC >= 0 ? '#ef4444' : '#3b82f6';
              const leads = (tf.leaders || []).map(l => `${{l.name}}(${{_usFmtPct(l.chg ?? l.nxtChg)}}, ${{_krFmtEok(l.valEok ?? l.nxtValEok)}})`).join(' · ');
              return `<div class="us-flow-row" style="cursor:pointer;" onclick="openKrThemeModal('${{tf.id}}')">
                <div style="font-weight:800; color:#0f172a;">${{tf.icon || ''}} ${{escapeHtml(tf.name)}}</div>
                <div style="display:flex; flex-direction:column; gap:2px;">
                  <div class="us-flow-bar-track">
                    <div style="width:${{w}}%; background:${{barCol}}; height:100%;"></div>
                  </div>
                  <div style="font-size:10.5px; color:#64748b;">${{escapeHtml(leads)}}</div>
                </div>
                <div style="text-align:right; font-weight:800;">
                  <div style="color:#0f172a;">${{_krFmtEok(vEok)}}</div>
                  <div class="${{_usPctCls(avgC)}}" style="font-size:11px;">평균 ${{_usFmtPct(avgC)}}</div>
                </div>
              </div>`;
            }}).join('')}}
          </div>
        </div>
      ` : '';

      // 6) KR SECTOR STRENGTH · 국내 42개 섹터 강도 보드
      const krSsHtml = `
        <div class="usm-card" id="krmSectorStrengthCard">
          <div class="usm-sec-title" style="margin-bottom:10px;">
            <span><span class="usm-ss-badge" style="background:#dcfce7; color:#166534;">KR SECTOR STRENGTH</span>국내 섹터 강도 보드 <span style="font-size:11.5px; color:#64748b; font-weight:600;">전체 ${{(kd.sectorStrength || []).length}}개 · 셀 클릭 시 구성 종목 & 뉴스 팝업</span></span>
          </div>
          <div id="krmSectorStrengthBody"></div>
        </div>
      `;

      // 7) 국내 증시 특징주 · NXT 주요 뉴스
      const newsHtml = `
        <div class="usm-card">
          <div class="usm-sec-title">
            <span>📰 국내 증시 특징주 · NXT 주요 뉴스</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">Google 뉴스 자동 수집</span>
          </div>
          <div class="usm-news-list">
            ${{news.length ? news.map((n, idx) => `
              <a class="usm-news-item" href="${{escapeHtml(n.link)}}" target="_blank" rel="noopener noreferrer">
                <div style="min-width:0; flex:1;">
                  <div class="usm-news-title"><span style="color:#059669; font-weight:900; margin-right:6px;">${{idx + 1}}.</span>${{escapeHtml(n.title)}}</div>
                  <div class="usm-news-meta">
                    <span class="usm-press-badge">${{escapeHtml(n.press)}}</span>
                    <span>${{escapeHtml(n.pubKst || '')}}</span>
                  </div>
                </div>
                <span style="color:#94a3b8; font-size:14px; font-weight:800; flex-shrink:0;">↗</span>
              </a>
            `).join('') : '<div style="padding:18px; text-align:center; color:#94a3b8; font-size:13px;">수집된 뉴스가 없습니다.</div>'}}
          </div>
        </div>
      `;

      wrap.innerHTML = heroHtml + idxHtml + timelineHtml + krSsHtml + topBoardHtml + themeBarHtml + newsHtml;
      renderKrSectorStrengthBoard();
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    let currentSemiconRange = 60; // 최근 60개월(5년), 0=전체
    let currentSemiconOverlay = 'SAMSUNG'; // 'SAMSUNG' | 'HYNIX' | 'BOTH' | 'NONE'
    let currentSp500EraScale = 'PCT'; // 'PCT' (누적 수익률 %) | 'IDX' (기점=100 지수)
    let currentSp500EraLines = {{ ns: true, cg: true, kp: true }};
    let currentTfRadarIdx = 0;
    let currentTfSpotIdx = 0;
    let currentTfCat = 'ALL';

    let currentReMode = 'YOY'; // 'YOY' | 'IDX'
    let currentReRegion = 'seoul'; // 'seoul' | 'gangnam' | 'nat'
    let currentReRange = 'ALL'; // 'ALL' (1995~) | '2008' | '2015'
    let currentReShowKrRate = true;
    let currentReSubTab = 'JEONSE'; // 'JEONSE' | 'REAL'
    let currentReKospiMode = 'BASE100'; // 'BASE100' | 'DUAL' | 'YOY'

    let currentUmId = 'cpi_yoy';
    let currentUmRange = '3Y'; // '1Y' | '3Y' | '10Y' | 'MAX'

    let currentKbRegA = 'seoul';
    let currentKbRegB = 'gg_south';
    let currentKbKind = 'sale'; // 'sale' | 'jeonse'
    let currentKbMode = 'BASE100'; // 'BASE100' | 'IDX' | 'YOY'
    let currentKbRange = '10Y'; // '3Y' | '5Y' | '10Y' | '20Y' | 'ALL'
    let currentKbRankSort = 'yoy1y';

    function selectKbCompareView(regA = null, regB = null) {{
      closeMobileNav();
      currentViewMode = 'KB_COMPARE';
      if (regA) currentKbRegA = regA;
      if (regB) currentKbRegB = regB;
      setScreenerVisibility(false);
      renderSidebar();
      renderKbCompareView();
      pushNavHistory();
    }}
    function setKbRegA(id) {{ currentKbRegA = id || 'seoul'; renderKbCompareView(); }}
    function setKbRegB(id) {{ currentKbRegB = id || 'gg_south'; renderKbCompareView(); }}
    function swapKbRegions() {{ const t = currentKbRegA; currentKbRegA = currentKbRegB; currentKbRegB = t; renderKbCompareView(); }}
    function setKbKind(k) {{ currentKbKind = (k === 'jeonse') ? 'jeonse' : 'sale'; renderKbCompareView(); }}
    function setKbMode(m) {{ currentKbMode = (m === 'IDX' || m === 'YOY') ? m : 'BASE100'; renderKbCompareView(); }}
    function setKbRange(rg) {{ currentKbRange = rg || '10Y'; renderKbCompareView(); }}
    function setKbRankSort(s) {{ currentKbRankSort = s || 'yoy1y'; renderKbCompareView(); }}

    function _kbBuildPairRows(yms, regA, regB, kind, rangeKey) {{
      const arrA = (regA && regA[kind]) || [];
      const arrB = (regB && regB[kind]) || [];
      const n = yms.length;
      const rows = [];
      for (let i = 0; i < n; i++) {{
        const va = arrA[i], vb = arrB[i];
        if (va === null || va === undefined || vb === null || vb === undefined) continue;
        const pa = i >= 12 ? arrA[i - 12] : null;
        const pb = i >= 12 ? arrB[i - 12] : null;
        const yoyA = (pa && pa > 0) ? ((va / pa - 1) * 100) : null;
        const yoyB = (pb && pb > 0) ? ((vb / pb - 1) * 100) : null;
        rows.push({{ ym: yms[i], va, vb, yoyA, yoyB }});
      }}
      if (!rows.length) return [];
      const monthsMap = {{ '3Y': 36, '5Y': 60, '10Y': 120, '20Y': 240, 'ALL': 9999 }};
      const lim = monthsMap[rangeKey] || 120;
      if (lim < 9000 && rows.length > lim) {{
        return rows.slice(-lim);
      }}
      return rows;
    }}

    function _drawKbCompareMainChart(container, rows, regA, regB) {{
      if (!container || !rows.length) {{
        if (container) container.innerHTML = `<div style="padding:28px; text-align:center; color:#64748b;">비교 가능한 공통 기간 데이터가 없습니다.</div>`;
        return;
      }}
      const W = 1040, H = 340;
      const padL = 54, padR = 54, padT = 24, padB = 34;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const mode = currentKbMode || 'BASE100';
      const baseA = rows[0].va || 1;
      const baseB = rows[0].vb || 1;
      const valsA = rows.map(r => mode === 'BASE100' ? (r.va / baseA * 100) : (mode === 'YOY' ? r.yoyA : r.va));
      const valsB = rows.map(r => mode === 'BASE100' ? (r.vb / baseB * 100) : (mode === 'YOY' ? r.yoyB : r.vb));
      const allV = [...valsA, ...valsB].filter(v => v !== null && v !== undefined && !isNaN(v));
      let mn = allV.length ? Math.min(...allV) : 0;
      let mx = allV.length ? Math.max(...allV) : 120;
      const span = Math.max(4, mx - mn);
      mn = mn - span * 0.08;
      mx = mx + span * 0.08;
      const yOf = (v) => padT + (1 - (v - mn) / Math.max(1e-6, mx - mn)) * plotH;

      const bp = (arr) => {{
        let d = '', op = false;
        for (let i = 0; i < n; i++) {{
          const v = arr[i];
          if (v === null || v === undefined || isNaN(v)) {{ op = false; continue; }}
          d += `${{op ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yOf(v).toFixed(1)}}`; op = true;
        }}
        return d;
      }};

      let gHtml = '';
      for (let t = 0; t <= 4; t++) {{
        const y = padT + plotH * t / 4;
        const v = mx - (mx - mn) * t / 4;
        gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        const lTxt = mode === 'YOY' ? `${{v > 0 ? '+' : ''}}${{v.toFixed(0)}}%` : v.toFixed(0);
        const rTxt = mode === 'BASE100' ? `${{(v - 100) > 0 ? '+' : ''}}${{(v - 100).toFixed(0)}}%` : lTxt;
        gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" font-weight="700" fill="#475569">${{lTxt}}</text>`;
        gHtml += `<text x="${{padL + plotW + 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10.5" font-weight="700" fill="#64748b">${{rTxt}}</text>`;
      }}
      let refHtml = '';
      const refVal = mode === 'BASE100' ? 100 : (mode === 'YOY' ? 0 : null);
      if (refVal !== null && mn < refVal && mx > refVal) {{
        const ry = yOf(refVal);
        refHtml = `<line x1="${{padL}}" y1="${{ry.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{ry.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.2" stroke-dasharray="4 3"/>`;
      }}

      let xHtml = '';
      const tickCnt = Math.min(n, 9);
      const step = Math.max(1, Math.floor((n - 1) / Math.max(1, tickCnt - 1)));
      const seen = new Set();
      for (let i = 0; i < n; i += step) {{
        const lbl = n <= 40 ? rows[i].ym : rows[i].ym.slice(0, 4);
        if (!seen.has(lbl)) {{
          seen.add(lbl);
          xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 18}}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#475569">${{lbl}}</text>`;
        }}
      }}

      const kindLbl = currentKbKind === 'jeonse' ? '전세지수' : '매매지수';
      const modeLbl = mode === 'BASE100' ? `시작월(${{rows[0].ym}})=100 누적` : (mode === 'YOY' ? '전년동월비(YoY %)' : `KB ${{kindLbl}}`);
      container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
        ${{gHtml}}${{refHtml}}
        <path d="${{bp(valsB)}}" fill="none" stroke="#2563eb" stroke-width="2.5"/>
        <path d="${{bp(valsA)}}" fill="none" stroke="#dc2626" stroke-width="2.6"/>
        ${{xHtml}}
        <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="#dc2626">■ ${{escapeHtml(regA.label)}}</text>
        <text x="${{padL + 165}}" y="14" font-size="10.5" font-weight="800" fill="#2563eb">■ ${{escapeHtml(regB.label)}}</text>
        <text x="${{padL + plotW}}" y="14" text-anchor="end" font-size="10.5" font-weight="700" fill="#64748b">${{escapeHtml(modeLbl)}}</text>
        <line id="kbCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
        <circle id="kbDotA" cx="0" cy="0" r="4.8" fill="#dc2626" stroke="#fff" stroke-width="2" style="display:none;"/>
        <circle id="kbDotB" cx="0" cy="0" r="4.8" fill="#2563eb" stroke="#fff" stroke-width="2" style="display:none;"/>
        <rect id="kbHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
      </svg>`;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#kbHit');
      const cross = container.querySelector('#kbCross');
      const dotA = container.querySelector('#kbDotA');
      const dotB = container.querySelector('#kbDotB');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
        const r = rows[idx];
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (valsA[idx] !== null && valsA[idx] !== undefined) {{
          dotA.setAttribute('cx', cx); dotA.setAttribute('cy', yOf(valsA[idx])); dotA.style.display = '';
        }} else dotA.style.display = 'none';
        if (valsB[idx] !== null && valsB[idx] !== undefined) {{
          dotB.setAttribute('cx', cx); dotB.setAttribute('cy', yOf(valsB[idx])); dotB.style.display = '';
        }} else dotB.style.display = 'none';
        const cumA = (r.va / baseA - 1) * 100;
        const cumB = (r.vb / baseB - 1) * 100;
        const gap = cumB - cumA;
        const ls = [
          `[${{r.ym}}] KB ${{kindLbl}} 비교`,
          `• ${{regA.label}}: ${{r.va.toFixed(1)}} (기간누적 ${{cumA >= 0 ? '+' : ''}}${{cumA.toFixed(1)}}% · YoY ${{r.yoyA !== null ? (r.yoyA >= 0 ? '+' : '') + r.yoyA.toFixed(1) + '%' : '-'}})`,
          `• ${{regB.label}}: ${{r.vb.toFixed(1)}} (기간누적 ${{cumB >= 0 ? '+' : ''}}${{cumB.toFixed(1)}}% · YoY ${{r.yoyB !== null ? (r.yoyB >= 0 ? '+' : '') + r.yoyB.toFixed(1) + '%' : '-'}})`,
          `• 누적 격차 (${{regB.label}} - ${{regA.label}}): ${{gap >= 0 ? '+' : ''}}${{gap.toFixed(1)}}%p`,
        ];
        tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none'; dotA.style.display = 'none'; dotB.style.display = 'none';
        tipBox.style.display = 'none';
      }};
    }}

    function _drawKbRatioChart(container, rows, regA, regB) {{
      if (!container || rows.length < 2) return;
      const W = 1040, H = 210;
      const padL = 54, padR = 24, padT = 22, padB = 28;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const baseRatio = (rows[0].vb / rows[0].va) || 1;
      const ratios = rows.map(r => (r.vb / r.va) / baseRatio * 100);
      const avg = ratios.reduce((a, b) => a + b, 0) / ratios.length;
      let mn = Math.min(...ratios, 100, avg);
      let mx = Math.max(...ratios, 100, avg);
      const span = Math.max(4, mx - mn);
      mn -= span * 0.12; mx += span * 0.12;
      const yOf = (v) => padT + (1 - (v - mn) / Math.max(1e-6, mx - mn)) * plotH;

      let dLine = '', pts = [];
      for (let i = 0; i < n; i++) {{
        const x = xOf(i), y = yOf(ratios[i]);
        dLine += `${{i === 0 ? 'M' : 'L'}}${{x.toFixed(1)}},${{y.toFixed(1)}}`;
        pts.push([x, y]);
      }}
      const y100 = yOf(100);
      const yAvg = yOf(avg);
      const dArea = `M${{pts[0][0].toFixed(1)}},${{y100.toFixed(1)}} ` + pts.map(p => `L${{p[0].toFixed(1)}},${{p[1].toFixed(1)}}`).join(' ') + ` L${{pts[pts.length - 1][0].toFixed(1)}},${{y100.toFixed(1)}} Z`;

      let gHtml = '';
      for (let t = 0; t <= 3; t++) {{
        const y = padT + plotH * t / 3;
        const v = mx - (mx - mn) * t / 3;
        gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10" font-weight="700" fill="#475569">${{v.toFixed(0)}}</text>`;
      }}
      let xHtml = '';
      const step = Math.max(1, Math.floor((n - 1) / 8));
      const seen = new Set();
      for (let i = 0; i < n; i += step) {{
        const lbl = n <= 40 ? rows[i].ym : rows[i].ym.slice(0, 4);
        if (!seen.has(lbl)) {{
          seen.add(lbl);
          xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 16}}" text-anchor="middle" font-size="10" font-weight="700" fill="#475569">${{lbl}}</text>`;
        }}
      }}
      container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
        ${{gHtml}}
        <line x1="${{padL}}" y1="${{y100.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y100.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.2" stroke-dasharray="4 3"/>
        <line x1="${{padL}}" y1="${{yAvg.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{yAvg.toFixed(1)}}" stroke="#d97706" stroke-width="1.1" stroke-dasharray="3 3"/>
        <path d="${{dArea}}" fill="rgba(15,118,110,0.12)"/>
        <path d="${{dLine}}" fill="none" stroke="#0f766e" stroke-width="2.2"/>
        ${{xHtml}}
        <text x="${{padL}}" y="13" font-size="10.5" font-weight="800" fill="#0f766e">상대강도 (${{escapeHtml(regB.label)}} ÷ ${{escapeHtml(regA.label)}}, 시작월=100 · 100↑: ${{escapeHtml(regB.label)}} 우위)</text>
        <text x="${{padL + plotW}}" y="13" text-anchor="end" font-size="10" font-weight="800" fill="#b45309">기간평균 ${{avg.toFixed(1)}} · 현재 ${{ratios[n - 1].toFixed(1)}}</text>
        <line id="kbRatCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
        <rect id="kbRatHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
      </svg>`;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#kbRatHit');
      const cross = container.querySelector('#kbRatCross');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
        const rv = ratios[idx];
        cross.setAttribute('x1', xOf(idx)); cross.setAttribute('x2', xOf(idx)); cross.style.display = '';
        const diffAvg = rv - avg;
        const ls = [
          `[${{rows[idx].ym}}] 상대강도 (${{regB.label}} ÷ ${{regA.label}})`,
          `• 상대지수: ${{rv.toFixed(1)}} (시작월=100 기준 ${{rv >= 100 ? '+' : ''}}${{(rv - 100).toFixed(1)}}%)`,
          `• 기간평균(${{avg.toFixed(1)}}) 대비: ${{diffAvg >= 0 ? '+' : ''}}${{diffAvg.toFixed(1)}}pt`,
        ];
        tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
      }};
      hit.onmouseleave = () => {{ cross.style.display = 'none'; tipBox.style.display = 'none'; }};
    }}

    function renderKbCompareView() {{
      const wrap = document.getElementById('kbCompareBodyWrap');
      if (!wrap) return;
      const kd = KB_REG_DATA || {{ yms: [], regions: [] }};
      const regs = kd.regions || [];
      const yms = kd.yms || [];
      const regA = regs.find(r => r.id === currentKbRegA) || regs[0] || null;
      const regB = regs.find(r => r.id === currentKbRegB) || regs[6] || regs[1] || null;
      if (regA) currentKbRegA = regA.id;
      if (regB) currentKbRegB = regB.id;

      document.getElementById('pageTitle').textContent = '🏘️ KB 아파트 매매·전세지수 지역 비교';
      document.getElementById('pageSubtitle').textContent = 'KB부동산 공식 월간 주택가격동향 · 서울 · 수도권 · 경기남부 18개 핵심 지역 중 2개 지역을 자유롭게 선택해 누적 수익률·키맞추기 상대강도 비교';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 최신월: ${{kd.latestYm || '-'}} (KB 기준 ${{kd.kbUpdateDate || '-'}})</span>
        <span class="meta-pill">🗺️ 선택 가능 ${{regs.length}}개 지역</span>
        <span class="meta-pill">🕒 업데이트: ${{kd.updatedAt || '-'}}</span>
      `;

      if (!regs.length || !regA || !regB) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🏘️ KB 지역별 아파트 지수 데이터가 아직 수집되지 않았습니다</h3><p><code>python kb_realestate_regions.py</code> 실행 시 서울·경기남부 18개 지역 데이터가 자동 생성됩니다.</p></div>`;
        return;
      }}

      const _buildOpts = (selId) => {{
        const grpOrder = ['서울·수도권', '경기남부'];
        return grpOrder.map(g => {{
          const items = regs.filter(r => r.group === g);
          return `<optgroup label="${{escapeHtml(g)}}">${{items.map(r => `<option value="${{r.id}}" ${{r.id === selId ? 'selected' : ''}}>${{escapeHtml(r.label)}} (${{r.firstYm ? r.firstYm.slice(0, 4) + '~' : ''}})</option>`).join('')}}</optgroup>`;
        }}).join('');
      }};

      const rows = _kbBuildPairRows(yms, regA, regB, currentKbKind, currentKbRange);
      const kindLbl = currentKbKind === 'jeonse' ? '전세' : '매매';

      const selBarHtml = `
        <div class="kb-sel-bar">
          <div class="kb-sel-pair">
            <div class="kb-sel-box a">
              <span class="kb-sel-dot" style="background:#dc2626;"></span>
              <select onchange="setKbRegA(this.value)" title="비교 지역 A 선택">${{_buildOpts(regA.id)}}</select>
            </div>
            <button class="kb-swap-btn" onclick="swapKbRegions()" title="지역 A ↔ B 바꾸기">⇄</button>
            <div class="kb-sel-box b">
              <span class="kb-sel-dot" style="background:#2563eb;"></span>
              <select onchange="setKbRegB(this.value)" title="비교 지역 B 선택">${{_buildOpts(regB.id)}}</select>
            </div>
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentKbKind === 'sale' ? 'active' : ''}}" onclick="setKbKind('sale')">🏢 매매</button>
              <button class="flow-mode-btn ${{currentKbKind === 'jeonse' ? 'active' : ''}}" onclick="setKbKind('jeonse')">🔑 전세</button>
            </div>
          </div>
          <div class="kb-sel-pair">
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentKbMode === 'BASE100' ? 'active' : ''}}" onclick="setKbMode('BASE100')">시작월=100</button>
              <button class="flow-mode-btn ${{currentKbMode === 'IDX' ? 'active' : ''}}" onclick="setKbMode('IDX')">원지수</button>
              <button class="flow-mode-btn ${{currentKbMode === 'YOY' ? 'active' : ''}}" onclick="setKbMode('YOY')">YoY(%)</button>
            </div>
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentKbRange === '3Y' ? 'active' : ''}}" onclick="setKbRange('3Y')">3년</button>
              <button class="flow-mode-btn ${{currentKbRange === '5Y' ? 'active' : ''}}" onclick="setKbRange('5Y')">5년</button>
              <button class="flow-mode-btn ${{currentKbRange === '10Y' ? 'active' : ''}}" onclick="setKbRange('10Y')">10년</button>
              <button class="flow-mode-btn ${{currentKbRange === '20Y' ? 'active' : ''}}" onclick="setKbRange('20Y')">20년</button>
              <button class="flow-mode-btn ${{currentKbRange === 'ALL' ? 'active' : ''}}" onclick="setKbRange('ALL')">전체</button>
            </div>
          </div>
        </div>
      `;

      const cumA = rows.length >= 2 ? ((rows[rows.length - 1].va / rows[0].va - 1) * 100) : null;
      const cumB = rows.length >= 2 ? ((rows[rows.length - 1].vb / rows[0].vb - 1) * 100) : null;
      const gapCum = (cumA !== null && cumB !== null) ? (cumB - cumA) : null;
      const pSpanTxt = rows.length ? `${{rows[0].ym}} ~ ${{rows[rows.length - 1].ym}}` : '-';
      const _fmtP = (v) => (v === null || v === undefined) ? '-' : `${{v > 0 ? '+' : ''}}${{v.toFixed(1)}}%`;

      const kpiHtml = `
        <div class="kb-kpi-grid">
          <div class="kb-kpi-card a">
            <div class="re-kpi-lbl"><span style="color:#dc2626;">🔴 ${{escapeHtml(regA.label)}} (${{kindLbl}})</span><span class="re-kpi-dt">${{escapeHtml(regA.lastYm || '-')}}</span></div>
            <div class="re-kpi-val">${{currentKbKind === 'jeonse' ? (regA.latestJeonse ?? '-') : (regA.latestSale ?? '-')}} <span style="font-size:13px;" class="${{_usPctCls(cumA)}}">(${{_fmtP(cumA)}})</span></div>
            <div class="re-kpi-sub">1년 <b class="${{_usPctCls(currentKbKind === 'jeonse' ? regA.jeonseYoy1y : regA.yoy1y)}}">${{_fmtP(currentKbKind === 'jeonse' ? regA.jeonseYoy1y : regA.yoy1y)}}</b> · 3년 <b>${{_fmtP(regA.chg3y)}}</b> · 고점比 <b>${{_fmtP(regA.fromPeakPct)}}</b></div>
          </div>
          <div class="kb-kpi-card b">
            <div class="re-kpi-lbl"><span style="color:#2563eb;">🔵 ${{escapeHtml(regB.label)}} (${{kindLbl}})</span><span class="re-kpi-dt">${{escapeHtml(regB.lastYm || '-')}}</span></div>
            <div class="re-kpi-val">${{currentKbKind === 'jeonse' ? (regB.latestJeonse ?? '-') : (regB.latestSale ?? '-')}} <span style="font-size:13px;" class="${{_usPctCls(cumB)}}">(${{_fmtP(cumB)}})</span></div>
            <div class="re-kpi-sub">1년 <b class="${{_usPctCls(currentKbKind === 'jeonse' ? regB.jeonseYoy1y : regB.yoy1y)}}">${{_fmtP(currentKbKind === 'jeonse' ? regB.jeonseYoy1y : regB.yoy1y)}}</b> · 3년 <b>${{_fmtP(regB.chg3y)}}</b> · 고점比 <b>${{_fmtP(regB.fromPeakPct)}}</b></div>
          </div>
          <div class="kb-kpi-card diff">
            <div class="re-kpi-lbl"><span>⚖️ 기간 누적 격차 (B - A)</span><span class="re-kpi-dt">${{escapeHtml(pSpanTxt)}}</span></div>
            <div class="re-kpi-val" style="color:${{gapCum !== null && gapCum >= 0 ? '#2563eb' : '#dc2626'}};">${{gapCum !== null ? `${{gapCum >= 0 ? '+' : ''}}${{gapCum.toFixed(1)}}%p` : '-'}}</div>
            <div class="re-kpi-sub">${{gapCum !== null ? (gapCum >= 0 ? `${{escapeHtml(regB.label)}}이(가) ${{escapeHtml(regA.label)}} 대비 우위` : `${{escapeHtml(regA.label)}}이(가) ${{escapeHtml(regB.label)}} 대비 우위`) : '-'}}</div>
          </div>
        </div>
      `;

      const mainChartHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">📈 ${{escapeHtml(regA.label)}} vs ${{escapeHtml(regB.label)}} — KB 아파트 ${{kindLbl}}지수 (${{escapeHtml(pSpanTxt)}})</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">공통 데이터 시작일 기준 자동 정렬 · 마우스 오버 시 월별 격차 표시</div>
          </div>
          <div id="kbCmpMainChartBox"></div>
        </div>
      `;

      const ratioChartHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">⚖️ 키맞추기 상대강도 (${{escapeHtml(regB.label)}} ÷ ${{escapeHtml(regA.label)}})</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">선이 아래로 내려갈수록 ${{escapeHtml(regB.label)}} 상대 저평가(키맞추기 여력)</div>
          </div>
          <div id="kbCmpRatioChartBox"></div>
        </div>
      `;

      const sortedRegs = [...regs].sort((a, b) => (Number(b[currentKbRankSort]) || -999) - (Number(a[currentKbRankSort]) || -999));
      const rankRowsHtml = sortedRegs.map((r, i) => {{
        const cls = r.id === regA.id ? 'is-a' : (r.id === regB.id ? 'is-b' : '');
        const tag = r.id === regA.id ? `<span class="nh-badge" style="background:#fee2e2; color:#b91c1c;">지역A</span>`
          : (r.id === regB.id ? `<span class="nh-badge" style="background:#dbeafe; color:#1d4ed8;">지역B</span>` : '');
        return `<tr class="${{cls}}" onclick="setKbRegB('${{r.id}}')" title="클릭 시 지역 B로 즉시 비교">
          <td class="left" style="color:#94a3b8; font-weight:700;">${{i + 1}}</td>
          <td class="left" style="font-weight:800;">${{escapeHtml(r.label)}} ${{tag}}</td>
          <td class="left kb-hide-mob" style="color:#64748b; font-size:11px;">${{escapeHtml(r.group)}}</td>
          <td style="font-weight:800;">${{r.latestSale !== null ? r.latestSale.toFixed(1) : '-'}}</td>
          <td class="${{_usPctCls(r.yoy1y)}}" style="font-weight:900;">${{_fmtP(r.yoy1y)}}</td>
          <td class="${{_usPctCls(r.chg3y)}}" style="font-weight:700;">${{_fmtP(r.chg3y)}}</td>
          <td class="kb-hide-mob ${{_usPctCls(r.chg5y)}}">${{_fmtP(r.chg5y)}}</td>
          <td class="kb-hide-mob ${{_usPctCls(r.chg10y)}}">${{_fmtP(r.chg10y)}}</td>
          <td style="font-weight:700; color:${{(r.fromPeakPct || 0) === 0 ? '#dc2626' : '#475569'}};">${{r.fromPeakPct === 0 ? '최고점' : _fmtP(r.fromPeakPct)}}</td>
          <td class="kb-hide-mob ${{_usPctCls(r.jeonseYoy1y)}}">${{_fmtP(r.jeonseYoy1y)}}</td>
        </tr>`;
      }}).join('');

      const rankCardHtml = `
        <div class="semi-chart-card">
          <div class="re-ctrl-bar">
            <div class="semi-chart-title">🏆 서울 · 경기남부 18개 지역 KB 매매지수 한눈에 비교 (행 클릭 시 🔵 지역 B로 즉시 비교)</div>
            <select class="select-box" style="font-weight:700; font-size:12px;" onchange="setKbRankSort(this.value)">
              <option value="yoy1y" ${{currentKbRankSort === 'yoy1y' ? 'selected' : ''}}>정렬: 1년(YoY) 상승률순</option>
              <option value="chg3y" ${{currentKbRankSort === 'chg3y' ? 'selected' : ''}}>정렬: 3년 누적순</option>
              <option value="chg5y" ${{currentKbRankSort === 'chg5y' ? 'selected' : ''}}>정렬: 5년 누적순</option>
              <option value="chg10y" ${{currentKbRankSort === 'chg10y' ? 'selected' : ''}}>정렬: 10년 누적순</option>
              <option value="fromPeakPct" ${{currentKbRankSort === 'fromPeakPct' ? 'selected' : ''}}>정렬: 고점 대비 위치순</option>
              <option value="jeonseYoy1y" ${{currentKbRankSort === 'jeonseYoy1y' ? 'selected' : ''}}>정렬: 전세 1년 상승률순</option>
            </select>
          </div>
          <div style="overflow-x:auto;">
            <table class="kb-rank-tbl">
              <thead>
                <tr>
                  <th class="left" style="width:28px;">#</th>
                  <th class="left">지역명</th>
                  <th class="left kb-hide-mob">권역</th>
                  <th>매매지수</th>
                  <th>1년(YoY)</th>
                  <th>3년</th>
                  <th class="kb-hide-mob">5년</th>
                  <th class="kb-hide-mob">10년</th>
                  <th>20년~고점比</th>
                  <th class="kb-hide-mob">전세 1년</th>
                </tr>
              </thead>
              <tbody>${{rankRowsHtml}}</tbody>
            </table>
          </div>
        </div>
      `;

      wrap.innerHTML = selBarHtml + kpiHtml + mainChartHtml + ratioChartHtml + rankCardHtml;
      _drawKbCompareMainChart(document.getElementById('kbCmpMainChartBox'), rows, regA, regB);
      _drawKbRatioChart(document.getElementById('kbCmpRatioChartBox'), rows, regA, regB);
    }}

    function selectUsMacroView(indId = null) {{
      closeMobileNav();
      currentViewMode = 'US_MACRO';
      if (indId) currentUmId = indId;
      setScreenerVisibility(false);
      renderSidebar();
      renderUsMacroView();
      pushNavHistory();
    }}
    function setUmIndicator(id) {{ currentUmId = id || 'cpi_yoy'; renderUsMacroView(); }}
    function setUmRange(rg) {{ currentUmRange = rg || '3Y'; renderUsMacroView(); }}

    function _umFmtVal(v, ind) {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      const dec = Number(ind.decimals ?? 1);
      const u = ind.unit || '';
      const txt = n.toLocaleString('en-US', {{ minimumFractionDigits: dec, maximumFractionDigits: dec }});
      return u === 'K' ? `${{txt}}K` : (u === 'pt' ? `${{txt}}` : `${{txt}}${{u}}`);
    }}

    function _umFmtSurp(diff, ind) {{
      if (diff === null || diff === undefined || isNaN(Number(diff))) return '-';
      const n = Number(diff);
      if (Math.abs(n) < 1e-6) return '부합 (0)';
      const dec = Number(ind.decimals ?? 1);
      const u = ind.unit || '';
      const sign = n > 0 ? '+' : '';
      return `${{sign}}${{n.toFixed(dec)}}${{u === '%' ? '%p' : u}}`;
    }}

    function _drawUsMacroChart(container, ind) {{
      if (!container || !ind) return;
      const full = ind.series || [];
      if (!full.length) {{
        container.innerHTML = `<div style="padding:28px; text-align:center; color:#64748b;">시계열 데이터가 없습니다.</div>`;
        return;
      }}
      const lastYm = full[full.length - 1].ym || '2026-12';
      const ly = Number(lastYm.slice(0, 4)), lm = Number(lastYm.slice(5, 7));
      const cutMonths = currentUmRange === '1Y' ? 12 : (currentUmRange === '3Y' ? 36 : (currentUmRange === '10Y' ? 120 : 9999));
      let rows = full;
      if (cutMonths < 9000) {{
        const totEnd = ly * 12 + (lm - 1);
        const totCut = totEnd - cutMonths;
        const cy = Math.floor(totCut / 12), cm = (totCut % 12) + 1;
        const cutYm = `${{String(cy).padStart(4, '0')}}-${{String(cm).padStart(2, '0')}}`;
        rows = full.filter(p => p.ym >= cutYm);
        if (rows.length < 3) rows = full.slice(-Math.min(full.length, 6));
      }}

      const W = 1040, H = 320;
      const padL = 56, padR = 24, padT = 24, padB = 34;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const vals = rows.flatMap(r => [r.v, r.fc]).filter(v => v !== null && v !== undefined && !isNaN(v));
      if (ind.refLine !== null && ind.refLine !== undefined) vals.push(ind.refLine);
      let mn = vals.length ? Math.min(...vals) : 0;
      let mx = vals.length ? Math.max(...vals) : 10;
      const span = Math.max(0.5, mx - mn);
      mn = mn - span * 0.1;
      mx = mx + span * 0.1;
      const yOf = (v) => padT + (1 - (v - mn) / Math.max(1e-6, mx - mn)) * plotH;

      let dLine = '', open = false, pts = [];
      for (let i = 0; i < n; i++) {{
        const v = rows[i].v;
        if (v === null || v === undefined || isNaN(v)) {{ open = false; continue; }}
        const x = xOf(i), y = yOf(v);
        dLine += `${{open ? 'L' : 'M'}}${{x.toFixed(1)}},${{y.toFixed(1)}}`;
        pts.push([x, y]);
        open = true;
      }}
      const col = ind.color || '#2563eb';
      const baseLineY = (ind.refLine !== null && ind.refLine !== undefined && ind.refLine >= mn && ind.refLine <= mx)
        ? yOf(ind.refLine) : (padT + plotH);
      let dArea = '';
      if (pts.length >= 2) {{
        dArea = `M${{pts[0][0].toFixed(1)}},${{baseLineY.toFixed(1)}} ` + pts.map(p => `L${{p[0].toFixed(1)}},${{p[1].toFixed(1)}}`).join(' ') + ` L${{pts[pts.length - 1][0].toFixed(1)}},${{baseLineY.toFixed(1)}} Z`;
      }}

      let gHtml = '';
      for (let t = 0; t <= 4; t++) {{
        const y = padT + plotH * t / 4;
        const v = mx - (mx - mn) * t / 4;
        gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        const lbl = ind.unit === 'K' ? `${{Math.round(v)}}K` : (ind.unit === 'pt' ? v.toFixed(1) : `${{v.toFixed(1)}}${{ind.unit}}`);
        gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" font-weight="700" fill="#475569">${{lbl}}</text>`;
      }}

      let refHtml = '';
      if (ind.refLine !== null && ind.refLine !== undefined && ind.refLine >= mn && ind.refLine <= mx) {{
        const ry = yOf(ind.refLine);
        refHtml = `<line x1="${{padL}}" y1="${{ry.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{ry.toFixed(1)}}" stroke="#64748b" stroke-width="1.2" stroke-dasharray="5 3"/>
          <text x="${{padL + plotW - 4}}" y="${{(ry - 5).toFixed(1)}}" text-anchor="end" font-size="10" font-weight="800" fill="#475569">${{escapeHtml(ind.refLabel || String(ind.refLine))}}</text>`;
      }}

      // X축 눈금
      let xHtml = '';
      const tickCnt = Math.min(n, currentUmRange === '1Y' ? 12 : 9);
      const step = Math.max(1, Math.floor((n - 1) / Math.max(1, tickCnt - 1)));
      const seenX = new Set();
      for (let i = 0; i < n; i += step) {{
        const lbl = currentUmRange === '1Y' ? rows[i].ym.slice(2) : (currentUmRange === '3Y' ? rows[i].ym : rows[i].ym.slice(0, 4));
        if (!seenX.has(lbl)) {{
          seenX.add(lbl);
          xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 18}}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#475569">${{lbl}}</text>`;
        }}
      }}

      // 1년/3년 뷰에서는 실제치 점 + 시장 예상치(주황 링) 함께 오버레이
      let dotsHtml = '';
      if (currentUmRange === '1Y' || currentUmRange === '3Y') {{
        rows.forEach((r, i) => {{
          const cx = xOf(i);
          if (r.fc !== null && r.fc !== undefined) {{
            dotsHtml += `<circle cx="${{cx.toFixed(1)}}" cy="${{yOf(r.fc).toFixed(1)}}" r="4" fill="#fff" stroke="#f59e0b" stroke-width="2"/>`;
          }}
          if (r.v !== null && r.v !== undefined) {{
            dotsHtml += `<circle cx="${{cx.toFixed(1)}}" cy="${{yOf(r.v).toFixed(1)}}" r="${{currentUmRange === '1Y' ? 3.8 : 2.6}}" fill="${{col}}" stroke="#fff" stroke-width="1.2"/>`;
          }}
        }});
      }}

      container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
        ${{gHtml}}${{refHtml}}
        ${{dArea ? `<path d="${{dArea}}" fill="${{col}}" opacity="0.10"/>` : ''}}
        <path d="${{dLine}}" fill="none" stroke="${{col}}" stroke-width="2.5"/>
        ${{dotsHtml}}${{xHtml}}
        <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="${{col}}">● 실제 발표치 (${{rows[0].ym}} ~ ${{rows[n - 1].ym}})</text>
        ${{(currentUmRange === '1Y' || currentUmRange === '3Y') ? `<text x="${{padL + 225}}" y="14" font-size="10.5" font-weight="800" fill="#d97706">○ 시장 예상치 (컨센서스)</text>` : ''}}
        <line id="umCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
        <circle id="umDot" cx="0" cy="0" r="5" fill="${{col}}" stroke="#fff" stroke-width="2" style="display:none;"/>
        <rect id="umHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
      </svg>`;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#umHit');
      const cross = container.querySelector('#umCross');
      const dot = container.querySelector('#umDot');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
        const r = rows[idx];
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (r.v !== null && r.v !== undefined) {{
          dot.setAttribute('cx', cx); dot.setAttribute('cy', yOf(r.v)); dot.style.display = '';
        }} else dot.style.display = 'none';
        const ls = [
          `[${{r.ym}}] ${{ind.nameKo}}`,
          `• 실제 발표치: ${{_umFmtVal(r.v, ind)}}`,
        ];
        if (r.fc !== null && r.fc !== undefined) {{
          const diff = Number(r.v) - Number(r.fc);
          ls.push(`• 시장 예상치: ${{_umFmtVal(r.fc, ind)}} (차이 ${{_umFmtSurp(diff, ind)}})`);
        }}
        tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
      }};
      hit.onmouseleave = () => {{ cross.style.display = 'none'; dot.style.display = 'none'; tipBox.style.display = 'none'; }};
    }}

    function renderUsMacroView() {{
      const wrap = document.getElementById('usMacroBodyWrap');
      if (!wrap) return;
      const md = US_MACRO_DATA || {{ indicators: [], recentFeed: [], upcomingFeed: [] }};
      const inds = md.indicators || [];
      const active = inds.find(x => x.id === currentUmId) || inds[0] || null;
      if (active) currentUmId = active.id;

      document.getElementById('pageTitle').textContent = '🇺🇸 미국 핵심 거시지표 (예상 vs 실제 · 장기 추이)';
      document.getElementById('pageSubtitle').textContent = 'CPI · 근원CPI · 근원PCE · PPI · 임금상승률(YoY) · 실업률 · ISM PMI · 소매판매 · GDP · 연준 기준금리 — 예상치 대비 실제 결과 & 최대 50년 차트';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🇺🇸 핵심 선별 ${{inds.length}}대 지표</span>
        <span class="meta-pill">⏰ 예정 일정 ${{(md.upcomingFeed || []).length}}건</span>
        <span class="meta-pill">🕒 업데이트: ${{md.updatedAt || '-'}}</span>
      `;

      if (!inds.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🇺🇸 미국 거시지표 데이터가 아직 수집되지 않았습니다</h3><p><code>python us_macro_indicators.py</code> 실행 시 예상치·실제치·50년 차트가 자동 생성됩니다.</p></div>`;
        return;
      }}

      // 1) 10대 지표 카드 그리드 (클릭 시 아래 차트·이력 즉시 전환)
      const cardsHtml = `
        <div class="um-grid">
          ${{inds.map(ind => {{
            const lt = ind.latest || {{}};
            const nx = ind.nextRelease || null;
            const isAct = active && active.id === ind.id;
            const stype = lt.surpriseType || 'NONE';
            const sShort = stype === 'INLINE' ? '부합'
              : (stype === 'HOT' ? '상회(부담)' : (stype === 'COOL' ? '하회(우호)'
              : (stype === 'BEAT' ? '상회(호조)' : (stype === 'MISS' ? '하회(둔화)' : '-'))));
            const nextBadge = nx && nx.dDay !== null && nx.dDay !== undefined
              ? `<span class="um-dday">다음 D-${{nx.dDay}}</span>`
              : `<span style="color:#94a3b8;">발표 ${{lt.date ? lt.date.slice(5) : '-'}}</span>`;
            return `<div class="um-card ${{isAct ? 'active' : ''}}" onclick="setUmIndicator('${{ind.id}}')">
              <div class="um-card-top">
                <span>${{escapeHtml(ind.shortKo)}}</span>
                <span class="um-cat-pill ${{escapeHtml(ind.category)}}">${{escapeHtml(ind.category)}}</span>
              </div>
              <div class="um-val-row">
                <span class="um-val" style="color:${{ind.color}};">${{_umFmtVal(lt.actual, ind)}}</span>
                <span class="um-surp ${{stype}}">${{sShort}}</span>
              </div>
              <div class="um-sub">예상 <b>${{_umFmtVal(lt.forecast, ind)}}</b> · 이전 ${{_umFmtVal(lt.previous, ind)}}</div>
              <div class="um-foot">
                <span>${{escapeHtml(lt.period || (lt.date || '-'))}}</span>
                ${{nextBadge}}
              </div>
            </div>`;
          }}).join('')}}
        </div>
      `;

      // 2) 선택 지표 메인 차트 (1년 / 3년 / 10년 / 최대)
      const ltAct = active.latest || {{}};
      const nxAct = active.nextRelease || null;
      const chartCardHtml = `
        <div class="semi-chart-card">
          <div class="re-ctrl-bar">
            <div>
              <div class="semi-chart-title" style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
                <span>📊 ${{escapeHtml(active.nameKo)}}</span>
                <span class="um-surp ${{ltAct.surpriseType || 'NONE'}}">최근 실제 ${{_umFmtVal(ltAct.actual, active)}} vs 예상 ${{_umFmtVal(ltAct.forecast, active)}} (${{escapeHtml(ltAct.surpriseLabel || '발표')}})</span>
                ${{nxAct ? `<span class="um-dday" style="font-size:11px; padding:2px 7px;">⏰ 다음 발표 ${{escapeHtml(nxAct.dateKst)}} KST (D-${{nxAct.dDay}})${{nxAct.forecast !== null && nxAct.forecast !== undefined ? ` · 예상 ${{_umFmtVal(nxAct.forecast, active)}}` : ''}}</span>` : ''}}
              </div>
              <div style="font-size:11.5px; color:#64748b; margin-top:3px;">${{escapeHtml(active.desc)}}</div>
            </div>
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentUmRange === '1Y' ? 'active' : ''}}" onclick="setUmRange('1Y')">1년</button>
              <button class="flow-mode-btn ${{currentUmRange === '3Y' ? 'active' : ''}}" onclick="setUmRange('3Y')">3년</button>
              <button class="flow-mode-btn ${{currentUmRange === '10Y' ? 'active' : ''}}" onclick="setUmRange('10Y')">10년</button>
              <button class="flow-mode-btn ${{currentUmRange === 'MAX' ? 'active' : ''}}" onclick="setUmRange('MAX')">최대 (${{active.historyStart ? active.historyStart.slice(0, 4) + '~' : '전체'}})</button>
            </div>
          </div>
          <div id="umMainChartBox"></div>
        </div>
      `;

      // 3) 하단 좌: 선택 지표 최근 12회 발표 이력 (예상 vs 실제)
      const relRowsHtml = (active.recentReleases || []).map(r => `
        <tr>
          <td class="left" style="color:#475569; font-weight:700;">${{escapeHtml(r.date || '-')}}</td>
          <td class="left" style="color:#64748b;">${{escapeHtml(r.period || r.ym || '-')}}</td>
          <td style="font-weight:900; color:${{active.color}};">${{_umFmtVal(r.actual, active)}}</td>
          <td style="font-weight:700; color:#334155;">${{_umFmtVal(r.forecast, active)}}</td>
          <td style="color:#64748b;">${{_umFmtVal(r.previous, active)}}</td>
          <td><span class="um-surp ${{r.surpriseType || 'NONE'}}">${{_umFmtSurp(r.surprise, active)}}</span></td>
        </tr>
      `).join('');

      const leftCardHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">📋 ${{escapeHtml(active.shortKo)}} 최근 발표 이력 (예상 vs 실제)</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">최신 12회 · KST 발표일</div>
          </div>
          <div style="overflow-x:auto;">
            <table class="um-rel-tbl">
              <thead>
                <tr>
                  <th class="left">발표일</th>
                  <th class="left">기준월</th>
                  <th>실제치</th>
                  <th>예상치</th>
                  <th>이전치</th>
                  <th>서프라이즈</th>
                </tr>
              </thead>
              <tbody>${{relRowsHtml || '<tr><td colspan="6" class="left" style="padding:16px; color:#64748b;">발표 이력이 없습니다.</td></tr>'}}</tbody>
            </table>
          </div>
        </div>
      `;

      // 4) 하단 우: 다가오는 주요 일정 + 최근 발표 종합 피드
      const upHtml = (md.upcomingFeed || []).slice(0, 7).map(u => `
        <div class="um-feed-row" onclick="setUmIndicator('${{u.indicatorId}}')">
          <div style="min-width:0;">
            <div style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
              <span class="um-dday">D-${{u.dDay}}</span>
              <span style="font-weight:800; color:#0f172a;">${{escapeHtml(u.shortKo)}}</span>
              <span style="font-size:10.5px; color:#64748b;">${{escapeHtml(u.period || '')}}</span>
            </div>
            <div style="font-size:10.5px; color:#64748b; margin-top:2px;">⏰ ${{escapeHtml(u.dateKst)}} KST</div>
          </div>
          <div style="text-align:right; flex-shrink:0; font-variant-numeric:tabular-nums;">
            <div style="font-weight:800; color:#1d4ed8;">예상 ${{_umFmtVal(u.forecast, u)}}</div>
            <div style="font-size:10.5px; color:#64748b;">이전 ${{_umFmtVal(u.previous, u)}}</div>
          </div>
        </div>
      `).join('');

      const recHtml = (md.recentFeed || []).slice(0, 8).map(r => `
        <div class="um-feed-row" onclick="setUmIndicator('${{r.indicatorId}}')">
          <div style="min-width:0;">
            <div style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
              <span class="um-cat-pill ${{escapeHtml(r.category)}}">${{escapeHtml(r.category)}}</span>
              <span style="font-weight:800; color:#0f172a;">${{escapeHtml(r.shortKo)}}</span>
              <span style="font-size:10.5px; color:#64748b;">${{escapeHtml(r.date ? r.date.slice(5) : '')}}</span>
            </div>
            <div style="font-size:10.5px; color:#64748b; margin-top:2px;">예상 ${{_umFmtVal(r.forecast, r)}} · 이전 ${{_umFmtVal(r.previous, r)}}</div>
          </div>
          <div style="text-align:right; flex-shrink:0;">
            <div style="font-weight:900; color:#0f172a;">실제 ${{_umFmtVal(r.actual, r)}}</div>
            <span class="um-surp ${{r.surpriseType || 'NONE'}}">${{escapeHtml(r.surpriseLabel || '-')}}</span>
          </div>
        </div>
      `).join('');

      const rightCardHtml = `
        <div style="display:flex; flex-direction:column; gap:12px;">
          <div class="semi-chart-card">
            <div class="semi-chart-head">
              <div class="semi-chart-title">⏰ 다가오는 미국 핵심 지표 발표 일정</div>
              <div style="font-size:10.5px; color:#64748b; font-weight:600;">한국시간(KST) · 클릭 시 차트</div>
            </div>
            <div>${{upHtml || '<div style="padding:14px; color:#64748b; font-size:12px;">예정된 일정이 없습니다.</div>'}}</div>
          </div>
          <div class="semi-chart-card">
            <div class="semi-chart-head">
              <div class="semi-chart-title">📢 최근 발표 결과 요약 (예상 vs 실제)</div>
              <div style="font-size:10.5px; color:#64748b; font-weight:600;">최신 발표순</div>
            </div>
            <div>${{recHtml}}</div>
          </div>
        </div>
      `;

      wrap.innerHTML = cardsHtml + chartCardHtml + `<div class="um-bottom-split">${{leftCardHtml}}${{rightCardHtml}}</div>`;
      _drawUsMacroChart(document.getElementById('umMainChartBox'), active);
    }}

    function selectRealEstateView() {{
      closeMobileNav();
      currentViewMode = 'REALESTATE';
      setScreenerVisibility(false);
      renderSidebar();
      renderRealEstateView();
      pushNavHistory();
    }}
    function setReMode(m) {{ currentReMode = (m === 'IDX') ? 'IDX' : 'YOY'; renderRealEstateView(); }}
    function setReRegion(r) {{ currentReRegion = r || 'seoul'; renderRealEstateView(); }}
    function setReRange(rg) {{ currentReRange = rg || 'ALL'; renderRealEstateView(); }}
    function toggleReKrRate() {{ currentReShowKrRate = !currentReShowKrRate; renderRealEstateView(); }}
    function setReSubTab(t) {{ currentReSubTab = (t === 'REAL') ? 'REAL' : 'JEONSE'; renderRealEstateView(); }}
    function setReKospiMode(m) {{ currentReKospiMode = (m === 'DUAL' || m === 'YOY') ? m : 'BASE100'; renderRealEstateView(); }}

    function _drawReMainChart(container, rows, regimes) {{
      if (!container || !rows.length) return;
      const W = 1040, H = 370;
      const padL = 52, padR = 56, padT = 26, padB = 34;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const isYoY = (currentReMode === 'YOY');
      const regMap = {{
        seoul: {{ saleKey: 'seoulSale', yoyKey: 'seoulSaleYoY', label: 'KB 서울 아파트' }},
        gangnam: {{ saleKey: 'gangnamSale', yoyKey: 'gangnamSaleYoY', label: 'KB 강남 11개구 아파트' }},
        nat: {{ saleKey: 'natSale', yoyKey: 'natSaleYoY', label: 'KB 전국 아파트' }},
      }};
      const rCfg = regMap[currentReRegion] || regMap.seoul;
      const rField = isYoY ? rCfg.yoyKey : rCfg.saleKey;

      const usVals = rows.map(r => r.usRate).filter(v => v !== null && v !== undefined);
      const maxUs = usVals.length ? Math.max(...usVals) : 6.5;
      const lMin = 0;
      const lMax = Math.max(7.5, Math.ceil(maxUs + 1.0));
      const yL = (v) => padT + (1 - (Math.max(lMin, Math.min(lMax, v)) - lMin) / (lMax - lMin)) * plotH;

      const rVals = rows.map(r => r[rField]).filter(v => v !== null && v !== undefined);
      let rMin = rVals.length ? Math.min(...rVals) : (isYoY ? -20 : 20);
      let rMax = rVals.length ? Math.max(...rVals) : (isYoY ? 35 : 120);
      if (isYoY) {{
        rMin = Math.min(-10, Math.floor((rMin - 3) / 5) * 5);
        rMax = Math.max(15, Math.ceil((rMax + 3) / 5) * 5);
      }} else {{
        const pad = Math.max(5, (rMax - rMin) * 0.08);
        rMin = Math.max(0, Math.floor((rMin - pad) / 5) * 5);
        rMax = Math.ceil((rMax + pad) / 5) * 5;
      }}
      const yR = (v) => padT + (1 - (v - rMin) / Math.max(1e-6, rMax - rMin)) * plotH;

      const buildPath = (getter, yFn) => {{
        let d = '', open = false;
        for (let i = 0; i < n; i++) {{
          const v = getter(rows[i]);
          if (v === null || v === undefined || isNaN(v)) {{ open = false; continue; }}
          d += `${{open ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yFn(v).toFixed(1)}}`;
          open = true;
        }}
        return d;
      }};

      const ymIdx = {{}};
      rows.forEach((r, i) => {{ ymIdx[r.ym] = i; }});
      const findNearestIdx = (ym, isEnd) => {{
        if (ymIdx[ym] !== undefined) return ymIdx[ym];
        for (let i = 0; i < n; i++) {{
          if (rows[i].ym >= ym) return i;
        }}
        return isEnd ? n - 1 : 0;
      }};
      let bandsHtml = '';
      (regimes || []).forEach(reg => {{
        if (reg.end < rows[0].ym || reg.start > rows[n - 1].ym) return;
        const i0 = findNearestIdx(reg.start, false);
        const i1 = findNearestIdx(reg.end, true);
        if (i1 <= i0) return;
        const bx = xOf(i0), bw = xOf(i1) - bx;
        bandsHtml += `<rect x="${{bx.toFixed(1)}}" y="${{padT}}" width="${{bw.toFixed(1)}}" height="${{plotH}}" fill="${{reg.color || 'rgba(148,163,184,0.08)'}}"/>`;
        if (bw > 56) {{
          bandsHtml += `<text x="${{(bx + bw / 2).toFixed(1)}}" y="${{padT + 12}}" text-anchor="middle" font-size="10" font-weight="800" fill="#64748b">${{escapeHtml(reg.short || '')}}</text>`;
        }}
      }});

      let nsMarkerHtml = '';
      const nsIdx = ymIdx['1995-08'];
      if (nsIdx !== undefined) {{
        const nx = xOf(nsIdx);
        nsMarkerHtml = `<line x1="${{nx.toFixed(1)}}" y1="${{padT}}" x2="${{nx.toFixed(1)}}" y2="${{padT + plotH}}" stroke="#7c3aed" stroke-width="1.3" stroke-dasharray="4 3"/>
          <text x="${{(nx + 4).toFixed(1)}}" y="${{padT + plotH - 6}}" font-size="10" font-weight="800" fill="#7c3aed">넷스케이프 상장(95.08)</text>`;
      }}

      let imfNoteHtml = '';
      const imfIdx = ymIdx['1998-01'];
      if (currentReShowKrRate && imfIdx !== undefined) {{
        const ix = xOf(imfIdx);
        imfNoteHtml = `<text x="${{(ix + 4).toFixed(1)}}" y="${{padT + 24}}" font-size="9.5" font-weight="800" fill="#059669">▲ IMF 콜금리 최고 25.3%</text>`;
      }}

      let gridHtml = '';
      for (let t = 0; t <= 4; t++) {{
        const y = padT + (plotH * t / 4);
        const lv = lMax - (lMax - lMin) * (t / 4);
        const rv = rMax - (rMax - rMin) * (t / 4);
        gridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        gridHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" font-weight="700" fill="#1d4ed8">${{lv.toFixed(1)}}%</text>`;
        gridHtml += `<text x="${{padL + plotW + 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10.5" font-weight="700" fill="#dc2626">${{isYoY ? (rv > 0 ? '+' : '') + rv.toFixed(0) + '%' : rv.toFixed(0)}}</text>`;
      }}
      if (isYoY && rMin < 0 && rMax > 0) {{
        const y0 = yR(0);
        gridHtml += `<line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y0.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.2" stroke-dasharray="4 3"/>`;
      }}

      let xLblHtml = '';
      const stepYears = n > 240 ? 3 : (n > 120 ? 2 : 1);
      for (let i = 0; i < n; i++) {{
        const ym = rows[i].ym;
        if (ym.endsWith('-01') && (Number(ym.slice(0, 4)) % stepYears === 0)) {{
          const cx = xOf(i);
          xLblHtml += `<text x="${{cx.toFixed(1)}}" y="${{padT + plotH + 18}}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#475569">${{ym.slice(0, 4)}}</text>`;
        }}
      }}

      let areaHtml = '';
      if (isYoY && rMin < 0 && rMax > 0) {{
        const y0 = yR(0);
        let pts = [];
        for (let i = 0; i < n; i++) {{
          const v = rows[i][rField];
          if (v !== null && v !== undefined) pts.push([xOf(i), yR(v)]);
        }}
        if (pts.length >= 2) {{
          const pStr = `M${{pts[0][0].toFixed(1)}},${{y0.toFixed(1)}} ` + pts.map(p => `L${{p[0].toFixed(1)}},${{p[1].toFixed(1)}}`).join(' ') + ` L${{pts[pts.length - 1][0].toFixed(1)}},${{y0.toFixed(1)}} Z`;
          areaHtml = `<path d="${{pStr}}" fill="rgba(220,38,38,0.09)"/>`;
        }}
      }}

      const pathUs = buildPath(r => r.usRate, yL);
      const pathKr = currentReShowKrRate ? buildPath(r => r.krRate, yL) : '';
      const pathRe = buildPath(r => r[rField], yR);

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
          ${{bandsHtml}}
          ${{gridHtml}}
          ${{nsMarkerHtml}}
          ${{imfNoteHtml}}
          ${{areaHtml}}
          ${{pathKr ? `<path d="${{pathKr}}" fill="none" stroke="#059669" stroke-width="1.8" stroke-dasharray="4 2.5" opacity="0.9"/>` : ''}}
          <path d="${{pathUs}}" fill="none" stroke="#1d4ed8" stroke-width="2.4"/>
          <path d="${{pathRe}}" fill="none" stroke="#dc2626" stroke-width="2.4"/>
          ${{xLblHtml}}
          <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="#1d4ed8">좌축: 기준금리 (%)</text>
          <text x="${{padL + plotW}}" y="14" text-anchor="end" font-size="10.5" font-weight="800" fill="#dc2626">우축: ${{escapeHtml(rCfg.label)}} (${{isYoY ? 'YoY %' : '지수'}})</text>
          <line id="reMainCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          <circle id="reDotUs" cx="0" cy="0" r="4.5" fill="#1d4ed8" stroke="#fff" stroke-width="2" style="display:none;"/>
          <circle id="reDotKr" cx="0" cy="0" r="4" fill="#059669" stroke="#fff" stroke-width="1.8" style="display:none;"/>
          <circle id="reDotRe" cx="0" cy="0" r="4.5" fill="#dc2626" stroke="#fff" stroke-width="2" style="display:none;"/>
          <rect id="reMainHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>
      `;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#reMainHit');
      const cross = container.querySelector('#reMainCross');
      const dotUs = container.querySelector('#reDotUs');
      const dotKr = container.querySelector('#reDotKr');
      const dotRe = container.querySelector('#reDotRe');
      const tipBox = document.getElementById('tooltipBox');

      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        let idx = Math.round((relX - padL) / plotW * (n - 1));
        idx = Math.max(0, Math.min(n - 1, idx));
        const r = rows[idx];
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (r.usRate !== null && r.usRate !== undefined) {{
          dotUs.setAttribute('cx', cx); dotUs.setAttribute('cy', yL(r.usRate)); dotUs.style.display = '';
        }} else dotUs.style.display = 'none';
        if (currentReShowKrRate && r.krRate !== null && r.krRate !== undefined) {{
          dotKr.setAttribute('cx', cx); dotKr.setAttribute('cy', yL(r.krRate)); dotKr.style.display = '';
        }} else dotKr.style.display = 'none';
        if (r[rField] !== null && r[rField] !== undefined) {{
          dotRe.setAttribute('cx', cx); dotRe.setAttribute('cy', yR(r[rField])); dotRe.style.display = '';
        }} else dotRe.style.display = 'none';

        const regHit = (regimes || []).find(rg => r.ym >= rg.start && r.ym <= rg.end);
        const lines = [`[${{r.ym}}]${{regHit ? ` ${{regHit.label}}` : ''}}`];
        if (r.usRate !== null && r.usRate !== undefined) lines.push(`• 미국 기준금리(Fed): ${{r.usRate.toFixed(2)}}%`);
        if (r.krRate !== null && r.krRate !== undefined) {{
          const kt = r.krRateType === 'call' ? '콜금리' : '기준금리';
          const sp = (r.spread !== null && r.spread !== undefined) ? ` (한·미차 ${{r.spread > 0 ? '+' : ''}}${{r.spread.toFixed(2)}}%p)` : '';
          lines.push(`• 한국 ${{kt}}: ${{r.krRate.toFixed(2)}}%${{sp}}`);
        }}
        const sv = r[rCfg.saleKey], sy = r[rCfg.yoyKey];
        if (sv !== null && sv !== undefined) {{
          lines.push(`• ${{rCfg.label}} 매매: ${{sv.toFixed(1)}} (YoY ${{sy !== null && sy !== undefined ? (sy > 0 ? '+' : '') + sy.toFixed(2) + '%' : '-'}})`);
        }}
        if (r.seoulJeonse !== null && r.seoulJeonse !== undefined) {{
          const jy = r.seoulJeonseYoY;
          lines.push(`• KB 서울 전세: ${{r.seoulJeonse.toFixed(1)}} (YoY ${{jy !== null && jy !== undefined ? (jy > 0 ? '+' : '') + jy.toFixed(2) + '%' : '-'}})`);
        }}
        if (r.bisReal !== null && r.bisReal !== undefined) {{
          lines.push(`• BIS 실질 주택지수: ${{r.bisReal.toFixed(1)}}`);
        }}
        tipBox.textContent = lines.join('\\n');
        tipBox.style.display = 'block';
        positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none'; dotUs.style.display = 'none';
        dotKr.style.display = 'none'; dotRe.style.display = 'none';
        tipBox.style.display = 'none';
      }};
    }}

    function _drawReKospiChart(container, rows, regimes) {{
      if (!container || !rows.length) return;
      const W = 1040, H = 310;
      const padL = 54, padR = 58, padT = 24, padB = 32;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const regMap = {{
        seoul: {{ saleKey: 'seoulSale', yoyKey: 'seoulSaleYoY', label: 'KB 서울 아파트' }},
        gangnam: {{ saleKey: 'gangnamSale', yoyKey: 'gangnamSaleYoY', label: 'KB 강남 11개구' }},
        nat: {{ saleKey: 'natSale', yoyKey: 'natSaleYoY', label: 'KB 전국 아파트' }},
      }};
      const rCfg = regMap[currentReRegion] || regMap.seoul;
      const mode = currentReKospiMode || 'BASE100';

      // 시작점 기준값 (BASE100 용)
      const firstReRow = rows.find(r => r[rCfg.saleKey] !== null && r[rCfg.saleKey] !== undefined && r[rCfg.saleKey] > 0);
      const firstKpRow = rows.find(r => r.kospi !== null && r.kospi !== undefined && r.kospi > 0);
      const baseRe = firstReRow ? firstReRow[rCfg.saleKey] : 1;
      const baseKp = firstKpRow ? firstKpRow.kospi : 1;

      const reVals = rows.map(r => {{
        if (mode === 'YOY') return r[rCfg.yoyKey];
        const v = r[rCfg.saleKey];
        if (v === null || v === undefined) return null;
        return mode === 'BASE100' ? (v / baseRe * 100) : v;
      }});
      const kpVals = rows.map(r => {{
        if (mode === 'YOY') return r.kospiYoY;
        const v = r.kospi;
        if (v === null || v === undefined) return null;
        return mode === 'BASE100' ? (v / baseKp * 100) : v;
      }});

      let yRe, yKp, lMin, lMax, rMin, rMax;
      if (mode === 'BASE100') {{
        const allV = [...reVals, ...kpVals].filter(v => v !== null && v !== undefined);
        lMin = Math.max(0, Math.floor((Math.min(...allV) - 10) / 20) * 20);
        lMax = Math.ceil((Math.max(...allV) + 15) / 50) * 50;
        rMin = lMin; rMax = lMax;
        yRe = (v) => padT + (1 - (v - lMin) / Math.max(1e-6, lMax - lMin)) * plotH;
        yKp = yRe;
      }} else {{
        const rv = reVals.filter(v => v !== null && v !== undefined);
        const kv = kpVals.filter(v => v !== null && v !== undefined);
        lMin = rv.length ? Math.min(...rv) : 0;
        lMax = rv.length ? Math.max(...rv) : 100;
        rMin = kv.length ? Math.min(...kv) : 0;
        rMax = kv.length ? Math.max(...kv) : 3000;
        if (mode === 'YOY') {{
          lMin = Math.min(-15, Math.floor((lMin - 3) / 5) * 5);
          lMax = Math.max(20, Math.ceil((lMax + 3) / 5) * 5);
          rMin = Math.min(-40, Math.floor((rMin - 5) / 10) * 10);
          rMax = Math.max(40, Math.ceil((rMax + 5) / 10) * 10);
        }} else {{
          lMin = Math.max(0, Math.floor((lMin - 5) / 5) * 5);
          lMax = Math.ceil((lMax + 5) / 5) * 5;
          rMin = Math.max(0, Math.floor((rMin - 100) / 200) * 200);
          rMax = Math.ceil((rMax + 200) / 500) * 500;
        }}
        yRe = (v) => padT + (1 - (v - lMin) / Math.max(1e-6, lMax - lMin)) * plotH;
        yKp = (v) => padT + (1 - (v - rMin) / Math.max(1e-6, rMax - rMin)) * plotH;
      }}

      const bp = (arr, yFn) => {{
        let d = '', op = false;
        for (let i = 0; i < n; i++) {{
          const v = arr[i];
          if (v === null || v === undefined || isNaN(v)) {{ op = false; continue; }}
          d += `${{op ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yFn(v).toFixed(1)}}`; op = true;
        }}
        return d;
      }};

      const ymIdx = {{}};
      rows.forEach((r, i) => {{ ymIdx[r.ym] = i; }});
      const findNear = (ym, isEnd) => {{
        if (ymIdx[ym] !== undefined) return ymIdx[ym];
        for (let i = 0; i < n; i++) {{ if (rows[i].ym >= ym) return i; }}
        return isEnd ? n - 1 : 0;
      }};
      let bandsHtml = '';
      (regimes || []).forEach(reg => {{
        if (reg.end < rows[0].ym || reg.start > rows[n - 1].ym) return;
        const i0 = findNear(reg.start, false), i1 = findNear(reg.end, true);
        if (i1 <= i0) return;
        const bx = xOf(i0), bw = xOf(i1) - bx;
        bandsHtml += `<rect x="${{bx.toFixed(1)}}" y="${{padT}}" width="${{bw.toFixed(1)}}" height="${{plotH}}" fill="${{reg.color || 'rgba(148,163,184,0.08)'}}"/>`;
      }});

      let refHtml = '';
      if (mode === 'BASE100' && lMin < 100 && lMax > 100) {{
        const y100 = yRe(100);
        refHtml = `<line x1="${{padL}}" y1="${{y100.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y100.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.1" stroke-dasharray="4 3"/>`;
      }} else if (mode === 'YOY' && lMin < 0 && lMax > 0) {{
        const y0 = yRe(0);
        refHtml = `<line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y0.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.1" stroke-dasharray="4 3"/>`;
      }}

      let gHtml = '';
      for (let t = 0; t <= 4; t++) {{
        const y = padT + plotH * t / 4;
        const lv = lMax - (lMax - lMin) * t / 4;
        const rv = rMax - (rMax - rMin) * t / 4;
        gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        const lTxt = mode === 'YOY' ? `${{lv > 0 ? '+' : ''}}${{lv.toFixed(0)}}%` : (mode === 'BASE100' ? `${{lv.toFixed(0)}}` : `${{lv.toFixed(0)}}`);
        const rTxt = mode === 'YOY' ? `${{rv > 0 ? '+' : ''}}${{rv.toFixed(0)}}%` : (mode === 'BASE100' ? `${{(rv / 100).toFixed(1)}}배` : `${{Math.round(rv).toLocaleString('ko-KR')}}`);
        gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10.5" font-weight="700" fill="#dc2626">${{lTxt}}</text>`;
        gHtml += `<text x="${{padL + plotW + 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10.5" font-weight="700" fill="#2563eb">${{rTxt}}</text>`;
      }}

      let xHtml = '';
      const stepY = n > 240 ? 3 : (n > 120 ? 2 : 1);
      for (let i = 0; i < n; i++) {{
        const ym = rows[i].ym;
        if (ym.endsWith('-01') && (Number(ym.slice(0, 4)) % stepY === 0)) {{
          xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 17}}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#475569">${{ym.slice(0, 4)}}</text>`;
        }}
      }}

      const lAxisTitle = mode === 'BASE100'
        ? `좌축: 시작월(${{rows[0].ym}})=100 기준`
        : `좌축: ${{rCfg.label}} (${{mode === 'YOY' ? 'YoY %' : '매매지수'}})`;
      const rAxisTitle = mode === 'BASE100'
        ? '우축: 시작월 대비 배수'
        : `우축: 코스피 (${{mode === 'YOY' ? 'YoY %' : '포인트'}})`;

      container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
        ${{bandsHtml}}${{gHtml}}${{refHtml}}
        <path d="${{bp(kpVals, yKp)}}" fill="none" stroke="#2563eb" stroke-width="2.1"/>
        <path d="${{bp(reVals, yRe)}}" fill="none" stroke="#dc2626" stroke-width="2.5"/>
        ${{xHtml}}
        <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="#dc2626">${{escapeHtml(lAxisTitle)}}</text>
        <text x="${{padL + plotW}}" y="14" text-anchor="end" font-size="10.5" font-weight="800" fill="#2563eb">${{escapeHtml(rAxisTitle)}}</text>
        <line id="reKpCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
        <circle id="reKpDotRe" cx="0" cy="0" r="4.5" fill="#dc2626" stroke="#fff" stroke-width="2" style="display:none;"/>
        <circle id="reKpDotKp" cx="0" cy="0" r="4.5" fill="#2563eb" stroke="#fff" stroke-width="2" style="display:none;"/>
        <rect id="reKpHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
      </svg>`;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#reKpHit');
      const cross = container.querySelector('#reKpCross');
      const dotRe = container.querySelector('#reKpDotRe');
      const dotKp = container.querySelector('#reKpDotKp');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
        const r = rows[idx];
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (reVals[idx] !== null && reVals[idx] !== undefined) {{
          dotRe.setAttribute('cx', cx); dotRe.setAttribute('cy', yRe(reVals[idx])); dotRe.style.display = '';
        }} else dotRe.style.display = 'none';
        if (kpVals[idx] !== null && kpVals[idx] !== undefined) {{
          dotKp.setAttribute('cx', cx); dotKp.setAttribute('cy', yKp(kpVals[idx])); dotKp.style.display = '';
        }} else dotKp.style.display = 'none';

        const reMult = (r[rCfg.saleKey] && baseRe) ? (r[rCfg.saleKey] / baseRe).toFixed(2) + '배' : '-';
        const kpMult = (r.kospi && baseKp) ? (r.kospi / baseKp).toFixed(2) + '배' : '-';
        const ls = [
          `[${{r.ym}}] ${{rCfg.label}} vs 코스피`,
          `• ${{rCfg.label}}: ${{r[rCfg.saleKey] !== null ? r[rCfg.saleKey].toFixed(1) : '-'}} (YoY ${{r[rCfg.yoyKey] !== null ? (r[rCfg.yoyKey] > 0 ? '+' : '') + r[rCfg.yoyKey].toFixed(1) + '%' : '-'}} · 시작比 ${{reMult}})`,
          `• 코스피(KOSPI): ${{r.kospi !== null ? r.kospi.toLocaleString('ko-KR', {{maximumFractionDigits: 1}}) + 'pt' : '-'}} (YoY ${{r.kospiYoY !== null ? (r.kospiYoY > 0 ? '+' : '') + r.kospiYoY.toFixed(1) + '%' : '-'}} · 시작比 ${{kpMult}})`,
          r.usRate !== null && r.usRate !== undefined ? `• 미국 기준금리: ${{r.usRate.toFixed(2)}}%` : '',
        ].filter(Boolean);
        tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none'; dotRe.style.display = 'none'; dotKp.style.display = 'none';
        tipBox.style.display = 'none';
      }};
    }}

    function _drawReSubChart(container, rows, summary) {{
      if (!container || !rows.length) return;
      const W = 1040, H = 265;
      const padL = 52, padR = 54, padT = 24, padB = 30;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      const isReal = (currentReSubTab === 'REAL');
      const isYoY = (currentReMode === 'YOY');

      if (!isReal) {{
        const k1 = isYoY ? 'seoulSaleYoY' : 'seoulSale';
        const k2 = isYoY ? 'seoulJeonseYoY' : 'seoulJeonse';
        const vals = rows.flatMap(r => [r[k1], r[k2]]).filter(v => v !== null && v !== undefined);
        let mn = vals.length ? Math.min(...vals) : -15;
        let mx = vals.length ? Math.max(...vals) : 35;
        if (isYoY) {{
          mn = Math.min(-10, Math.floor((mn - 3) / 5) * 5);
          mx = Math.max(15, Math.ceil((mx + 3) / 5) * 5);
        }} else {{
          mn = Math.max(0, Math.floor((mn - 5) / 5) * 5);
          mx = Math.ceil((mx + 5) / 5) * 5;
        }}
        const yFn = (v) => padT + (1 - (v - mn) / Math.max(1e-6, mx - mn)) * plotH;
        const bp = (k) => {{
          let d = '', op = false;
          for (let i = 0; i < n; i++) {{
            const v = rows[i][k];
            if (v === null || v === undefined) {{ op = false; continue; }}
            d += `${{op ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yFn(v).toFixed(1)}}`; op = true;
          }}
          return d;
        }};
        let gHtml = '';
        for (let t = 0; t <= 4; t++) {{
          const y = padT + plotH * t / 4;
          const v = mx - (mx - mn) * t / 4;
          gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
          gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10" font-weight="700" fill="#475569">${{isYoY ? (v > 0 ? '+' : '') + v.toFixed(0) + '%' : v.toFixed(0)}}</text>`;
        }}
        if (isYoY && mn < 0 && mx > 0) {{
          const y0 = yFn(0);
          gHtml += `<line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y0.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.1" stroke-dasharray="4 3"/>`;
        }}
        let xHtml = '';
        const stepY = n > 240 ? 3 : (n > 120 ? 2 : 1);
        for (let i = 0; i < n; i++) {{
          const ym = rows[i].ym;
          if (ym.endsWith('-01') && (Number(ym.slice(0, 4)) % stepY === 0)) {{
            xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 17}}" text-anchor="middle" font-size="10" font-weight="700" fill="#475569">${{ym.slice(0, 4)}}</text>`;
          }}
        }}
        container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
          ${{gHtml}}
          <path d="${{bp(k1)}}" fill="none" stroke="#dc2626" stroke-width="2.2"/>
          <path d="${{bp(k2)}}" fill="none" stroke="#7c3aed" stroke-width="2.2"/>
          ${{xHtml}}
          <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="#dc2626">■ 서울 매매 (${{isYoY ? 'YoY %' : '지수'}})</text>
          <text x="${{padL + 135}}" y="14" font-size="10.5" font-weight="800" fill="#7c3aed">■ 서울 전세 (${{isYoY ? 'YoY %' : '지수'}})</text>
          <line id="reSubCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          <rect id="reSubHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>`;
        const svg = container.querySelector('svg');
        const hit = container.querySelector('#reSubHit');
        const cross = container.querySelector('#reSubCross');
        const tipBox = document.getElementById('tooltipBox');
        hit.onmousemove = (e) => {{
          const rect = svg.getBoundingClientRect();
          const relX = (e.clientX - rect.left) / rect.width * W;
          const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
          const r = rows[idx];
          cross.setAttribute('x1', xOf(idx)); cross.setAttribute('x2', xOf(idx)); cross.style.display = '';
          const ls = [
            `[${{r.ym}}] 서울 매매 vs 전세`,
            `• 서울 매매: ${{r.seoulSale !== null ? r.seoulSale.toFixed(1) : '-'}} (YoY ${{r.seoulSaleYoY !== null ? (r.seoulSaleYoY > 0 ? '+' : '') + r.seoulSaleYoY.toFixed(2) + '%' : '-'}})`,
            `• 서울 전세: ${{r.seoulJeonse !== null ? r.seoulJeonse.toFixed(1) : '-'}} (YoY ${{r.seoulJeonseYoY !== null ? (r.seoulJeonseYoY > 0 ? '+' : '') + r.seoulJeonseYoY.toFixed(2) + '%' : '-'}})`,
          ];
          tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
        }};
        hit.onmouseleave = () => {{ cross.style.display = 'none'; tipBox.style.display = 'none'; }};
      }} else {{
        const qRows = rows.filter(r => r.bisReal !== null && r.bisReal !== undefined);
        if (!qRows.length) {{
          container.innerHTML = `<div style="padding:24px; text-align:center; color:#64748b;">BIS 실질 주택가격지수 데이터가 없습니다.</div>`;
          return;
        }}
        const rVals = qRows.map(r => r.bisReal);
        const rMin = Math.floor((Math.min(...rVals) - 5) / 5) * 5;
        const rMax = Math.ceil((Math.max(...rVals) + 5) / 5) * 5;
        const yR = (v) => padT + (1 - (v - rMin) / Math.max(1e-6, rMax - rMin)) * plotH;
        const lMax = 7.5;
        const yL = (v) => padT + (1 - (Math.max(0, Math.min(lMax, v)) / lMax)) * plotH;

        let dUs = '', opUs = false;
        for (let i = 0; i < n; i++) {{
          const v = rows[i].usRate;
          if (v === null || v === undefined) {{ opUs = false; continue; }}
          dUs += `${{opUs ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yL(v).toFixed(1)}}`; opUs = true;
        }}
        let dReal = '', opR = false;
        const idxMap = {{}};
        rows.forEach((r, i) => {{ idxMap[r.ym] = i; }});
        qRows.forEach(r => {{
          const i = idxMap[r.ym];
          if (i === undefined) return;
          dReal += `${{opR ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yR(r.bisReal).toFixed(1)}}`; opR = true;
        }});
        let gHtml = '';
        for (let t = 0; t <= 4; t++) {{
          const y = padT + plotH * t / 4;
          const lv = lMax * (1 - t / 4);
          const rv = rMax - (rMax - rMin) * t / 4;
          gHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
          gHtml += `<text x="${{padL - 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10" font-weight="700" fill="#1d4ed8">${{lv.toFixed(1)}}%</text>`;
          gHtml += `<text x="${{padL + plotW + 7}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="start" font-size="10" font-weight="700" fill="#0f766e">${{rv.toFixed(0)}}</text>`;
        }}
        let peakLine = '';
        if (summary && summary.bisRealPeakVal) {{
          const py = yR(summary.bisRealPeakVal);
          peakLine = `<line x1="${{padL}}" y1="${{py.toFixed(1)}}" x2="${{padL + plotW}}" y2="${{py.toFixed(1)}}" stroke="#d97706" stroke-width="1.1" stroke-dasharray="4 3"/>
            <text x="${{padL + 6}}" y="${{(py - 4).toFixed(1)}}" font-size="9.5" font-weight="800" fill="#b45309">실질 최고점 ${{summary.bisRealPeakVal.toFixed(1)}} (${{summary.bisRealPeakYm}})</text>`;
        }}
        let xHtml = '';
        const stepY = n > 240 ? 3 : (n > 120 ? 2 : 1);
        for (let i = 0; i < n; i++) {{
          const ym = rows[i].ym;
          if (ym.endsWith('-01') && (Number(ym.slice(0, 4)) % stepY === 0)) {{
            xHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{padT + plotH + 17}}" text-anchor="middle" font-size="10" font-weight="700" fill="#475569">${{ym.slice(0, 4)}}</text>`;
          }}
        }}
        container.innerHTML = `<svg viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block;">
          ${{gHtml}}${{peakLine}}
          <path d="${{dUs}}" fill="none" stroke="#1d4ed8" stroke-width="1.9" opacity="0.85"/>
          <path d="${{dReal}}" fill="none" stroke="#0f766e" stroke-width="2.6"/>
          ${{xHtml}}
          <text x="${{padL}}" y="14" font-size="10.5" font-weight="800" fill="#1d4ed8">좌축: 미국 기준금리 (%)</text>
          <text x="${{padL + plotW}}" y="14" text-anchor="end" font-size="10.5" font-weight="800" fill="#0f766e">우축: BIS 실질 주택가격지수 (물가 제거)</text>
          <line id="reRealCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          <rect id="reRealHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>`;
        const svg = container.querySelector('svg');
        const hit = container.querySelector('#reRealHit');
        const cross = container.querySelector('#reRealCross');
        const tipBox = document.getElementById('tooltipBox');
        hit.onmousemove = (e) => {{
          const rect = svg.getBoundingClientRect();
          const relX = (e.clientX - rect.left) / rect.width * W;
          const idx = Math.max(0, Math.min(n - 1, Math.round((relX - padL) / plotW * (n - 1))));
          const r = rows[idx];
          let nearestReal = r.bisReal;
          let nearYm = r.ym;
          if (nearestReal === null || nearestReal === undefined) {{
            for (let k = idx; k >= 0; k--) {{
              if (rows[k].bisReal !== null && rows[k].bisReal !== undefined) {{ nearestReal = rows[k].bisReal; nearYm = rows[k].ym; break; }}
            }}
          }}
          cross.setAttribute('x1', xOf(idx)); cross.setAttribute('x2', xOf(idx)); cross.style.display = '';
          const ls = [
            `[${{r.ym}}] BIS 실질 주택지수 vs 미국 금리`,
            `• 미국 기준금리: ${{r.usRate !== null ? r.usRate.toFixed(2) + '%' : '-'}}`,
            `• BIS 실질 주택지수(${{nearYm}}): ${{nearestReal !== null && nearestReal !== undefined ? nearestReal.toFixed(1) : '-'}}`,
            `• 명목 KB 서울 매매: ${{r.seoulSale !== null ? r.seoulSale.toFixed(1) : '-'}}`,
          ];
          tipBox.textContent = ls.join('\\n'); tipBox.style.display = 'block'; positionTip(e);
        }};
        hit.onmouseleave = () => {{ cross.style.display = 'none'; tipBox.style.display = 'none'; }};
      }}
    }}

    function renderRealEstateView() {{
      const wrap = document.getElementById('realEstateBodyWrap');
      if (!wrap) return;
      const rd = REALESTATE_DATA || {{ summary: {{}}, regimes: [], series: [] }};
      const s = rd.summary || {{}};
      const allSeries = rd.series || [];
      const regimes = rd.regimes || [];

      document.getElementById('pageTitle').textContent = '🏠 미국 기준금리 · 한국 부동산 (1995 넷스케이프~현재)';
      document.getElementById('pageSubtitle').textContent = 'BIS 중앙은행 정책금리(미 Fed · 한 BOK) × KB부동산 서울/강남/전국 아파트(1995~현재) × BIS 실질 주택가격지수(물가 제거)';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 기간: ${{rd.startYm || '1995-01'}} ~ ${{rd.latestYm || '-'}} (${{allSeries.length}}개월)</span>
        <span class="meta-pill">🇺🇸 미 금리 ${{s.usRate !== null && s.usRate !== undefined ? s.usRate.toFixed(2) + '%' : '-'}}</span>
        <span class="meta-pill">🇰🇷 한 금리 ${{s.krRate !== null && s.krRate !== undefined ? s.krRate.toFixed(2) + '%' : '-'}}</span>
        <span class="meta-pill ${{Number(s.seoulSaleYoY) > 0 ? 'up' : 'down'}}">🏢 서울 매매 YoY ${{s.seoulSaleYoY !== null && s.seoulSaleYoY !== undefined ? (s.seoulSaleYoY > 0 ? '+' : '') + s.seoulSaleYoY.toFixed(1) + '%' : '-'}}</span>
      `;

      if (!allSeries.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>🏠 미국 금리 · 한국 부동산 데이터가 아직 수집되지 않았습니다</h3><p><code>python macro_realestate.py</code> 실행 시 1995년 이후 30년+ 장기 비교 데이터가 자동 생성됩니다.</p></div>`;
        return;
      }}

      const cutYm = currentReRange === '2008' ? '2008-01' : (currentReRange === '2015' ? '2015-01' : '1995-01');
      const rows = allSeries.filter(p => p.ym >= cutYm);

      const spTxt = (s.spread !== null && s.spread !== undefined)
        ? `한·미 금리차 ${{s.spread > 0 ? '+' : ''}}${{s.spread.toFixed(2)}}%p`
        : '';
      const kpiHtml = `
        <div class="re-kpi-grid">
          <div class="re-kpi-card">
            <div class="re-kpi-lbl"><span>🇺🇸 미국 기준금리 (Fed)</span><span class="re-kpi-dt">${{escapeHtml(s.usRateYm || '-')}}</span></div>
            <div class="re-kpi-val" style="color:#1d4ed8;">${{s.usRate !== null && s.usRate !== undefined ? s.usRate.toFixed(2) + '%' : '-'}}</div>
            <div class="re-kpi-sub">🇰🇷 한국 ${{s.krRate !== null && s.krRate !== undefined ? s.krRate.toFixed(2) + '%' : '-'}} · ${{spTxt}}</div>
          </div>
          <div class="re-kpi-card">
            <div class="re-kpi-lbl"><span>🏢 KB 서울 아파트 매매</span><span class="re-kpi-dt">${{escapeHtml(s.seoulSaleYm || '-')}}</span></div>
            <div class="re-kpi-val" style="color:#dc2626;">${{s.seoulSale !== null && s.seoulSale !== undefined ? s.seoulSale.toFixed(1) : '-'}} <span style="font-size:13px;" class="${{_usPctCls(s.seoulSaleYoY)}}">(${{s.seoulSaleYoY > 0 ? '+' : ''}}${{s.seoulSaleYoY !== null ? s.seoulSaleYoY.toFixed(1) + '%' : '-'}})</span></div>
            <div class="re-kpi-sub">전년동월비(YoY) · 2020년 이후 ${{s.seoulFromPeakPct === 0 ? '최고점 경신' : `고점比 ${{s.seoulFromPeakPct}}%`}}</div>
          </div>
          <div class="re-kpi-card">
            <div class="re-kpi-lbl"><span>🔑 KB 서울 아파트 전세</span><span class="re-kpi-dt">${{escapeHtml(s.seoulJeonseYm || '-')}}</span></div>
            <div class="re-kpi-val" style="color:#7c3aed;">${{s.seoulJeonse !== null && s.seoulJeonse !== undefined ? s.seoulJeonse.toFixed(1) : '-'}} <span style="font-size:13px;" class="${{_usPctCls(s.seoulJeonseYoY)}}">(${{s.seoulJeonseYoY > 0 ? '+' : ''}}${{s.seoulJeonseYoY !== null ? s.seoulJeonseYoY.toFixed(1) + '%' : '-'}})</span></div>
            <div class="re-kpi-sub">실거주 수요·하방 지지선 지표 (YoY)</div>
          </div>
          <div class="re-kpi-card">
            <div class="re-kpi-lbl"><span>⚖️ BIS 한국 실질 주택지수</span><span class="re-kpi-dt">${{escapeHtml(s.bisRealYm || '-')}}</span></div>
            <div class="re-kpi-val" style="color:#0f766e;">${{s.bisReal !== null && s.bisReal !== undefined ? s.bisReal.toFixed(1) : '-'}}</div>
            <div class="re-kpi-sub">물가 제거 실질 기준 · ${{s.bisRealPeakYm || '2021'}} 고점比 <b>${{s.bisRealFromPeakPct !== null ? s.bisRealFromPeakPct.toFixed(1) + '%' : '-'}}</b></div>
          </div>
        </div>
      `;

      const mainCardHtml = `
        <div class="semi-chart-card">
          <div class="re-ctrl-bar">
            <div class="semi-chart-title">📈 미국 기준금리(Fed) · 한국 기준금리(BOK) vs 한국 아파트 (1995 넷스케이프 상장 이후)</div>
            <div class="re-ctrl-grp">
              <div class="flow-mode-group">
                <button class="flow-mode-btn ${{currentReMode === 'YOY' ? 'active' : ''}}" onclick="setReMode('YOY')">YoY 상승률 (%)</button>
                <button class="flow-mode-btn ${{currentReMode === 'IDX' ? 'active' : ''}}" onclick="setReMode('IDX')">지수 추이</button>
              </div>
              <select class="select-box" style="font-weight:700; font-size:12px;" onchange="setReRegion(this.value)">
                <option value="seoul" ${{currentReRegion === 'seoul' ? 'selected' : ''}}>KB 서울 아파트</option>
                <option value="gangnam" ${{currentReRegion === 'gangnam' ? 'selected' : ''}}>KB 강남 11개구</option>
                <option value="nat" ${{currentReRegion === 'nat' ? 'selected' : ''}}>KB 전국 아파트</option>
              </select>
              <div class="flow-mode-group">
                <button class="flow-mode-btn ${{currentReRange === 'ALL' ? 'active' : ''}}" onclick="setReRange('ALL')">전체(95~)</button>
                <button class="flow-mode-btn ${{currentReRange === '2008' ? 'active' : ''}}" onclick="setReRange('2008')">08~</button>
                <button class="flow-mode-btn ${{currentReRange === '2015' ? 'active' : ''}}" onclick="setReRange('2015')">15~</button>
              </div>
              <button class="nh-toggle-pill ${{currentReShowKrRate ? 'active' : ''}}" onclick="toggleReKrRate()">🇰🇷 한국금리</button>
            </div>
          </div>
          <div class="re-legend">
            <span class="re-leg-item"><span class="re-leg-dot" style="background:#1d4ed8;"></span>미국 기준금리 (Fed)</span>
            ${{currentReShowKrRate ? `<span class="re-leg-item"><span class="re-leg-dot" style="background:#059669;"></span>한국 기준금리 (95~98 콜금리)</span>` : ''}}
            <span class="re-leg-item"><span class="re-leg-dot" style="background:#dc2626;"></span>KB 아파트 매매 (${{currentReMode === 'YOY' ? '전년동월비 %' : '매매지수'}})</span>
            <span style="font-size:11px; color:#64748b; margin-left:auto;">※ 차트 위에 마우스를 올리면 월별 금리·금리차·서울 매매/전세 수치 확인</span>
          </div>
          <div id="reMainChartBox"></div>
        </div>
      `;

      // 기간 누적 배수 계산 (KB 선택지역 vs 코스피)
      const _reFieldMap = {{ seoul: 'seoulSale', gangnam: 'gangnamSale', nat: 'natSale' }};
      const _reLblMap = {{ seoul: 'KB 서울 아파트', gangnam: 'KB 강남 11개구', nat: 'KB 전국 아파트' }};
      const _rkField = _reFieldMap[currentReRegion] || 'seoulSale';
      const _rkLbl = _reLblMap[currentReRegion] || 'KB 서울 아파트';
      const _r0 = rows.find(p => p[_rkField] > 0), _r1 = [...rows].reverse().find(p => p[_rkField] > 0);
      const _k0 = rows.find(p => p.kospi > 0), _k1 = [...rows].reverse().find(p => p.kospi > 0);
      const _reMulTxt = (_r0 && _r1) ? `${{(_r1[_rkField] / _r0[_rkField]).toFixed(2)}}배` : '-';
      const _kpMulTxt = (_k0 && _k1) ? `${{(_k1.kospi / _k0.kospi).toFixed(2)}}배` : '-';

      const kospiCardHtml = `
        <div class="semi-chart-card">
          <div class="re-ctrl-bar">
            <div class="semi-chart-title">🏢 ${{_rkLbl}} vs 🇰🇷 코스피(KOSPI) 장기 비교 (${{rows[0].ym}} ~ ${{rows[rows.length - 1].ym}})</div>
            <div class="re-ctrl-grp">
              <div class="flow-mode-group">
                <button class="flow-mode-btn ${{currentReKospiMode === 'BASE100' ? 'active' : ''}}" onclick="setReKospiMode('BASE100')">시작월=100 누적</button>
                <button class="flow-mode-btn ${{currentReKospiMode === 'DUAL' ? 'active' : ''}}" onclick="setReKospiMode('DUAL')">지수·종가(듀얼축)</button>
                <button class="flow-mode-btn ${{currentReKospiMode === 'YOY' ? 'active' : ''}}" onclick="setReKospiMode('YOY')">YoY 상승률(%)</button>
              </div>
            </div>
          </div>
          <div class="re-legend">
            <span class="re-leg-item"><span class="re-leg-dot" style="background:#dc2626;"></span>${{_rkLbl}} <b style="color:#dc2626;">(${{_reMulTxt}})</b></span>
            <span class="re-leg-item"><span class="re-leg-dot" style="background:#2563eb;"></span>코스피(KOSPI) <b style="color:#2563eb;">(${{_kpMulTxt}})</b></span>
            <span style="font-size:11px; color:#64748b; margin-left:auto;">※ 시작월(${{rows[0].ym}}) 대비 누적 배수 · 최신 코스피 ${{s.kospi ? s.kospi.toLocaleString('ko-KR', {{maximumFractionDigits: 1}}) + 'pt' : '-'}}</span>
          </div>
          <div id="reKospiChartBox"></div>
        </div>
      `;

      const subCardHtml = `
        <div class="semi-chart-card">
          <div class="re-ctrl-bar">
            <div class="semi-chart-title">${{currentReSubTab === 'REAL' ? '⚖️ BIS 한국 실질 주택가격지수 (인플레 제거) vs 미국 기준금리' : '🔑 KB 서울 아파트 매매 vs 전세 추이 (바닥 지지·과열 비교)'}}</div>
            <div class="flow-mode-group">
              <button class="flow-mode-btn ${{currentReSubTab === 'JEONSE' ? 'active' : ''}}" onclick="setReSubTab('JEONSE')">🔑 서울 매매 vs 전세</button>
              <button class="flow-mode-btn ${{currentReSubTab === 'REAL' ? 'active' : ''}}" onclick="setReSubTab('REAL')">⚖️ BIS 실질 주택지수 (물가제거)</button>
            </div>
          </div>
          <div id="reSubChartBox"></div>
        </div>
      `;

      const _fmtReNoteHtml = (txt) => {{
        const lines = String(txt || '').split('\\n').map(s => s.trim()).filter(Boolean);
        return `<div class="re-note-list">${{lines.map(ln => {{
          const ci = ln.indexOf(':');
          if (ci > 0 && ci < 28) {{
            return `<div class="re-note-line"><b>${{escapeHtml(ln.slice(0, ci + 1))}}</b>${{escapeHtml(ln.slice(ci + 1))}}</div>`;
          }}
          return `<div class="re-note-line">${{escapeHtml(ln)}}</div>`;
        }}).join('')}}</div>`;
      }};

      const regimeRowsHtml = regimes.map(rg => `
        <tr>
          <td class="re-nowrap" style="font-weight:800; color:#334155; font-size:11.5px;">${{escapeHtml(rg.start)}}<br/>~ ${{escapeHtml(rg.end)}}</td>
          <td style="font-weight:900; color:#0f172a; min-width:105px;">${{escapeHtml(rg.label)}}</td>
          <td class="re-nowrap" style="color:#1d4ed8; font-weight:700;">${{rg.usStart !== null ? rg.usStart.toFixed(2) : '-'}}% → ${{rg.usEnd !== null ? rg.usEnd.toFixed(2) : '-'}}%<div style="font-size:10.5px; color:#64748b;">(${{rg.usMin}}~${{rg.usMax}}%)</div></td>
          <td class="re-nowrap" style="color:#059669; font-weight:700;">${{rg.krMin !== null ? rg.krMin.toFixed(2) : '-'}}~${{rg.krMax !== null ? rg.krMax.toFixed(2) : '-'}}%</td>
          <td class="re-nowrap" style="font-weight:900;"><span class="${{_usPctCls(rg.seoulCumPct)}}">${{rg.seoulCumPct !== null ? (rg.seoulCumPct > 0 ? '+' : '') + rg.seoulCumPct.toFixed(1) + '%' : '-'}}</span><div style="font-size:10.5px; color:#64748b; font-weight:600;">YoY ${{rg.seoulMinYoY > 0 ? '+' : ''}}${{rg.seoulMinYoY}}~${{rg.seoulMaxYoY > 0 ? '+' : ''}}${{rg.seoulMaxYoY}}%</div></td>
          <td style="width:100%;">${{_fmtReNoteHtml(rg.note)}}</td>
        </tr>
      `).join('');

      const regimeMobHtml = regimes.map(rg => `
        <div class="re-mob-reg-card">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; flex-wrap:wrap;">
            <span style="font-weight:900; color:#0f172a; font-size:13px;">${{escapeHtml(rg.label)}}</span>
            <span style="font-size:11px; font-weight:700; color:#64748b;">${{escapeHtml(rg.start)}} ~ ${{escapeHtml(rg.end)}}</span>
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:8px; font-size:11.5px; font-weight:700; background:#f8fafc; padding:6px 8px; border-radius:7px;">
            <span style="color:#1d4ed8;">미 ${{rg.usStart}}%→${{rg.usEnd}}%</span>
            <span style="color:#059669;">한 ${{rg.krMin}}~${{rg.krMax}}%</span>
            <span class="${{_usPctCls(rg.seoulCumPct)}}">서울 ${{rg.seoulCumPct > 0 ? '+' : ''}}${{rg.seoulCumPct}}%</span>
          </div>
          ${{_fmtReNoteHtml(rg.note)}}
        </div>
      `).join('');

      const regimeCardHtml = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">🧭 넷스케이프 상장(1995.08) 이후 6대 미국 금리 × 서울 아파트 사이클 정리</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">출처: BIS 정책금리 · KB부동산 월간 주택가격동향 · BIS 실질 주택가격지수</div>
          </div>
          <div class="re-regime-wrap">
            <table class="re-regime-tbl">
              <thead>
                <tr>
                  <th>기간</th>
                  <th>국면</th>
                  <th>미국 기준금리</th>
                  <th>한국 금리</th>
                  <th>서울 누적</th>
                  <th>핵심 특징</th>
                </tr>
              </thead>
              <tbody>${{regimeRowsHtml}}</tbody>
            </table>
          </div>
          <div class="re-mob-regimes">${{regimeMobHtml}}</div>
          <div class="re-takeaway-box">
            <div class="re-takeaway-title">💡 차트에서 읽는 금리 × 서울 부동산 3대 핵심 원리 (왜 2005~06년엔 오르고, 2022~23년엔 꺾였나?)</div>
            <div class="re-takeaway-grid">
              <div class="re-takeaway-card"><b>① 금리 방향보다 '인상 속도·실질금리'</b><br/>2005~06년은 15개월간 +1.25%p 완만 인상(명목성장률 대비 저금리)이라 집값 기대수익률이 금리를 압도. 반면 2022~23년은 1년 만에 +3%p↑ 초고속 인상으로 즉각 충격.</div>
              <div class="re-takeaway-card"><b>② 은행 대출(DTI/DSR)과 유동성(M2)</b><br/>2005~06년은 DTI 부재 + 주담대 경쟁 + 엔캐리·수출 호황 유동성이 집값을 밀어 올렸고, 2007년 DTI 전면 확대·2022년 DSR 규제가 맞물릴 때 비로소 상승세가 꺾임.</div>
              <div class="re-takeaway-card"><b>③ 전세가격이 바닥과 추세를 결정</b><br/>2005~06년(전세 YoY +11.5%)·2014~15년(전세가율 70%↑)·2024년 이후 모두 전세 상승이 매매 하방을 지지하고 실수요를 매매로 전환시킨 핵심 동력.</div>
            </div>
          </div>
        </div>
      `;

      wrap.innerHTML = kpiHtml + mainCardHtml + kospiCardHtml + subCardHtml + regimeCardHtml;
      _drawReMainChart(document.getElementById('reMainChartBox'), rows, regimes);
      _drawReKospiChart(document.getElementById('reKospiChartBox'), rows, regimes);
      _drawReSubChart(document.getElementById('reSubChartBox'), rows, s);
    }}

    function selectTrendforceView() {{
      closeMobileNav();
      currentViewMode = 'TRENDFORCE';
      _markTfUpdateSeen();
      setScreenerVisibility(false);
      renderSidebar();
      renderTrendforceView();
      pushNavHistory();
    }}

    function setTfRadarIdx(idx) {{
      currentTfRadarIdx = Math.max(0, Number(idx) || 0);
      if (currentViewMode === 'TRENDFORCE') renderTrendforceView();
    }}

    function setTfSpotIdx(idx) {{
      currentTfSpotIdx = Math.max(0, Number(idx) || 0);
      if (currentViewMode === 'TRENDFORCE') renderTrendforceView();
    }}

    function setTfCat(cat) {{
      currentTfCat = cat || 'ALL';
      if (currentViewMode === 'TRENDFORCE') renderTrendforceView();
    }}

    function selectSp500EraView() {{
      closeMobileNav();
      currentViewMode = 'ERA';
      setScreenerVisibility(false);
      renderSidebar();
      renderSp500EraView();
      pushNavHistory();
    }}

    function setSp500EraScale(sc) {{
      currentSp500EraScale = (sc === 'IDX') ? 'IDX' : 'PCT';
      if (currentViewMode === 'ERA') renderSp500EraView();
    }}

    function toggleSp500EraLine(k) {{
      if (!Object.prototype.hasOwnProperty.call(currentSp500EraLines, k)) return;
      currentSp500EraLines[k] = !currentSp500EraLines[k];
      if (!currentSp500EraLines.ns && !currentSp500EraLines.cg && !currentSp500EraLines.kp) {{
        currentSp500EraLines[k] = true;
        return;
      }}
      if (currentViewMode === 'ERA') renderSp500EraView();
    }}

    function selectSemiconView() {{
      closeMobileNav();
      currentViewMode = 'SEMICON';
      setScreenerVisibility(false);
      updateSemiconButtons();
      renderSidebar();
      renderSemiconView();
      pushNavHistory();
    }}

    function setSemiconRange(months) {{
      currentSemiconRange = months;
      updateSemiconButtons();
      renderSemiconView();
      pushNavHistory();
    }}

    function setSemiconOverlay(ov) {{
      currentSemiconOverlay = ov;
      updateSemiconButtons();
      renderSemiconView();
      pushNavHistory();
    }}

    function updateSemiconButtons() {{
      const rMap = {{ btnSemiR3: 36, btnSemiR5: 60, btnSemiR10: 120, btnSemiRAll: 0 }};
      Object.keys(rMap).forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.classList.toggle('active', currentSemiconRange === rMap[id]);
      }});
      const oMap = {{ btnSemiOvSam: 'SAMSUNG', btnSemiOvHyn: 'HYNIX', btnSemiOvBoth: 'BOTH', btnSemiOvNone: 'NONE' }};
      Object.keys(oMap).forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.classList.toggle('active', currentSemiconOverlay === oMap[id]);
      }});
    }}

    function _semiPhaseCls(ph) {{
      if (ph === '회복기') return 'recover';
      if (ph === '확장기') return 'expand';
      if (ph && ph.includes('둔화')) return 'slowdown';
      return 'contract';
    }}

    function _semiFmtSigned(v, suffix = '%') {{
      if (v === null || v === undefined || isNaN(Number(v))) return '-';
      const n = Number(v);
      return `${{n > 0 ? '+' : ''}}${{n.toFixed(1)}}${{suffix}}`;
    }}

    function renderSemiconView() {{
      const wrap = document.getElementById('semiconBodyWrap');
      if (!wrap) return;
      const sd = SEMICON_DATA || {{ series: [], hasKosisData: false, source: {{}} }};
      const allSeries = Array.isArray(sd.series) ? sd.series : [];
      const hasKosis = Boolean(sd.hasKosisData);
      const src = sd.source || {{}};

      document.getElementById('pageTitle').textContent = '반도체 재고순환지표 · 삼전·하이닉스';
      document.getElementById('pageSubtitle').textContent = hasKosis
        ? `통계청(KOSIS) ${{src.tblNm || '광업제조업동향조사'}} · 반도체 출하증가율(YoY) − 재고증가율(YoY) · 삼성전자/SK하이닉스 주가 비교`
        : '통계청(KOSIS) 반도체 출하·재고 지수 연동 대기 · 삼성전자·SK하이닉스 월봉 주가 비교';

      const kosisRows = allSeries.filter(r => r.cycle !== null && r.cycle !== undefined);
      const actualRows = kosisRows.filter(r => !r.isForecast);
      const forecastRows = kosisRows.filter(r => Boolean(r.isForecast));
      const latestK = actualRows.length ? actualRows[actualRows.length - 1] : (kosisRows.length ? kosisRows[kosisRows.length - 1] : null);
      const prevK = actualRows.length >= 2 ? actualRows[actualRows.length - 2] : null;
      const latestFc = forecastRows.length ? forecastRows[forecastRows.length - 1] : null;
      const priceRows = allSeries.filter(r => r.samsung || r.hynix);
      const latestP = priceRows.length ? priceRows[priceRows.length - 1] : (allSeries.length ? allSeries[allSeries.length - 1] : null);

      const fcRangeTxt = forecastRows.length
        ? `${{forecastRows[0].ym}} ~ ${{forecastRows[forecastRows.length - 1].ym}}`
        : '';

      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🏛️ 통계청 KOSIS (${{src.tblId || 'DT_1F02001'}})</span>
        <span class="meta-pill">📅 확정 최신월: ${{sd.latestMonth || '연동 대기'}}</span>
        ${{fcRangeTxt ? `<span class="meta-pill" style="background:#fffbeb; color:#b45309; border-color:#fcd34d;">🔮 예측치(10년 월평균): ${{fcRangeTxt}}</span>` : ''}}
        <span class="meta-pill">🕒 업데이트: ${{sd.updatedAt || '-'}}</span>
        ${{latestK && latestK.phase ? `<span class="semi-phase-badge ${{_semiPhaseCls(latestK.phase)}}">확정 국면: ${{escapeHtml(latestK.phase)}}</span>` : ''}}
      `;

      const sliceByRange = (arr) => (currentSemiconRange > 0 && arr.length > currentSemiconRange) ? arr.slice(arr.length - currentSemiconRange) : arr;
      const activeRows = hasKosis ? sliceByRange(kosisRows) : sliceByRange(allSeries.filter(r => r.samsung || r.hynix));

      let setupHtml = '';
      if (!hasKosis) {{
        setupHtml = `
          <div class="flow-empty-guide" style="margin:0; max-width:none; border-color:#86efac; background:#f0fdf4;">
            <h3 style="color:#166534;">🏛️ 통계청(KOSIS) 반도체 재고순환 데이터 연동 안내 (1회 설정 · 무료)</h3>
            <p style="margin:0 0 8px;">삼성전자·SK하이닉스 월봉 주가는 이미 수집되어 있으며, 통계청 공식 Open API 키만 등록하면 <b>2015년~최신 반도체 출하·재고·생산 지수 및 재고순환지표·4사분면 시계</b>가 자동으로 그려집니다.</p>
            <ol style="margin:0; padding-left:20px;">
              <li><a href="https://kosis.kr/openapi/" target="_blank" style="color:#15803d; font-weight:800;">KOSIS 공유서비스 Open API (kosis.kr/openapi)</a> 무료 회원가입 → 인증키 즉시 발급 (고정 IP 불필요)</li>
              <li>폴더의 <code>.env</code> 파일에 <code>KOSIS_API_KEY=발급받은_인증키</code> 한 줄 추가 (GitHub 자동 갱신 원할 시 GitHub Secrets에도 동일 등록)</li>
              <li><code>반도체재고순환_업데이트.bat</code> 또는 <code>python kosis_semicon.py</code> 실행 → 자동 수집 및 웹 반영 완료!</li>
            </ol>
            <p style="margin:8px 0 0; font-size:12px; color:#475569;">※ API 키 없이 KOSIS 웹에서 직접 내려받은 엑셀/CSV를 쓰려면: <code>python kosis_semicon.py --import 파일.xlsx</code></p>
          </div>
        `;
      }}

      // KPI 4종 카드
      const cycDelta = (latestK && prevK && latestK.cycle !== null && prevK.cycle !== null)
        ? (latestK.cycle - prevK.cycle) : null;
      const kpiHtml = `
        <div class="semi-kpi-grid">
          <div class="semi-kpi-card">
            <div class="semi-kpi-label">
              <span>🔄 재고순환지표 (출하YoY − 재고YoY)</span>
              ${{latestK && latestK.phase ? `<span class="semi-phase-badge ${{_semiPhaseCls(latestK.phase)}}">${{escapeHtml(latestK.phase)}}</span>` : ''}}
            </div>
            <div class="semi-kpi-val ${{latestK ? (latestK.cycle >= 0 ? 'up' : 'down') : ''}}">${{latestK ? _semiFmtSigned(latestK.cycle, '%p') : '연동 대기'}}</div>
            <div class="semi-kpi-sub">${{latestK ? `${{latestK.ym}} 확정${{cycDelta !== null ? ` · 전월비 ${{cycDelta >= 0 ? '▲' : '▼'}}${{Math.abs(cycDelta).toFixed(1)}}%p` : ''}}${{latestFc ? ` · ${{latestFc.ym}}(E) ${{_semiFmtSigned(latestFc.cycle, '%p')}}` : ''}}` : 'KOSIS 키 등록 시 자동 산출'}}</div>
          </div>
          <div class="semi-kpi-card">
            <div class="semi-kpi-label"><span>📦 반도체 출하증가율 (YoY)</span></div>
            <div class="semi-kpi-val ${{latestK && latestK.shipYoY !== null ? (latestK.shipYoY >= 0 ? 'up' : 'down') : ''}}">${{latestK ? _semiFmtSigned(latestK.shipYoY, '%') : '-'}}</div>
            <div class="semi-kpi-sub">${{latestK && latestK.shipIdx !== null ? `출하지수(2020=100): ${{latestK.shipIdx.toFixed(1)}}` : '광업제조업동향조사 원지수'}}</div>
          </div>
          <div class="semi-kpi-card">
            <div class="semi-kpi-label"><span>🏭 반도체 재고증가율 (YoY)</span></div>
            <div class="semi-kpi-val ${{latestK && latestK.invYoY !== null ? (latestK.invYoY >= 0 ? 'down' : 'up') : ''}}">${{latestK ? _semiFmtSigned(latestK.invYoY, '%') : '-'}}</div>
            <div class="semi-kpi-sub">${{latestK && latestK.invIdx !== null ? `재고지수: ${{latestK.invIdx.toFixed(1)}} · 재고율 ${{latestK.invRatio !== null ? latestK.invRatio.toFixed(1) + '%' : '-'}}` : '재고 감소(−)는 업황 개선 신호'}}</div>
          </div>
          <div class="semi-kpi-card">
            <div class="semi-kpi-label"><span>💹 삼전 · SK하이닉스 월말 종가</span><span>${{latestP ? latestP.ym : ''}}</span></div>
            <div style="display:flex; flex-direction:column; gap:2px; margin-top:2px;">
              <div style="font-size:13px; font-weight:800; color:#1d4ed8;">
                <a href="https://finance.naver.com/item/main.naver?code=005930" target="_blank" data-live-code="005930" style="color:#1d4ed8; text-decoration:none;">삼성전자</a>:
                ${{latestP && latestP.samsung ? latestP.samsung.toLocaleString('ko-KR') + '원' : '-'}}
              </div>
              <div style="font-size:13px; font-weight:800; color:#7c3aed;">
                <a href="https://finance.naver.com/item/main.naver?code=000660" target="_blank" data-live-code="000660" style="color:#7c3aed; text-decoration:none;">SK하이닉스</a>:
                ${{latestP && latestP.hynix ? latestP.hynix.toLocaleString('ko-KR') + '원' : '-'}}
              </div>
            </div>
          </div>
        </div>
      `;

      const ovLegend = currentSemiconOverlay === 'SAMSUNG'
        ? `<span><span class="semi-leg-dot" style="background:#2563eb;"></span>삼성전자 (우축, 원)</span>`
        : currentSemiconOverlay === 'HYNIX'
        ? `<span><span class="semi-leg-dot" style="background:#7c3aed;"></span>SK하이닉스 (우축, 원)</span>`
        : currentSemiconOverlay === 'BOTH'
        ? `<span><span class="semi-leg-dot" style="background:#2563eb;"></span>삼성전자 (시작=100)</span><span><span class="semi-leg-dot" style="background:#7c3aed;"></span>SK하이닉스 (시작=100)</span>`
        : '';

      const heroTitle = hasKosis
        ? '📈 반도체 재고순환지표 (출하YoY − 재고YoY) vs 주가 추이'
        : '📈 삼성전자 · SK하이닉스 월봉 주가 추이 (통계청 재고순환 오버레이 대기)';

      const heroCard = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">${{heroTitle}}</div>
            <div class="semi-legend">
              ${{hasKosis ? `<span><span class="semi-leg-dot" style="background:#0f766e;"></span>재고순환 확정치 (좌축, %p)</span>` : ''}}
              ${{forecastRows.length ? `<span><span class="semi-leg-dot" style="background:#d97706;"></span>예측치 (10년 월평균, 점선)</span>` : ''}}
              ${{ovLegend}}
              <span style="color:#94a3b8; font-weight:600;">· 그래프에 마우스를 올리면 월별 상세 수치 표시</span>
            </div>
          </div>
          <div class="semi-svg-wrap" id="semiHeroChartBox"></div>
        </div>
      `;

      const splitCards = hasKosis ? `
        <div class="semi-split-grid">
          <div class="semi-chart-card">
            <div class="semi-chart-head">
              <div class="semi-chart-title">📊 반도체 출하증가율 vs 재고증가율 (YoY, %)</div>
              <div class="semi-legend">
                <span><span class="semi-leg-dot" style="background:#dc2626;"></span>출하YoY</span>
                <span><span class="semi-leg-dot" style="background:#2563eb;"></span>재고YoY</span>
                ${{forecastRows.length ? `<span style="color:#b45309; font-weight:800;">⋯ 점선: 예측치</span>` : ''}}
              </div>
            </div>
            <div class="semi-svg-wrap" id="semiShipInvChartBox"></div>
          </div>
          <div class="semi-chart-card">
            <div class="semi-chart-head">
              <div class="semi-chart-title">🧭 재고순환 시계 (최근 24개월 + 예측치 궤적)</div>
              <div class="semi-legend">
                <span>X: 재고YoY · Y: 출하YoY${{forecastRows.length ? ' · 주황 점선: 예측치' : ''}}</span>
              </div>
            </div>
            <div class="semi-svg-wrap" id="semiClockChartBox"></div>
          </div>
        </div>
      ` : '';

      const tblRows = [...activeRows].reverse().slice(0, 60).map(r => {{
        const isFc = Boolean(r.isForecast);
        const pBadge = r.phase ? `<span class="semi-phase-badge ${{_semiPhaseCls(r.phase)}}">${{escapeHtml(r.phase)}}</span>` : '-';
        const cCls = (r.cycle !== null && r.cycle !== undefined) ? (r.cycle >= 0 ? 'pct-up' : 'pct-down') : '';
        const sCls = (r.shipYoY !== null && r.shipYoY !== undefined) ? (r.shipYoY >= 0 ? 'pct-up' : 'pct-down') : '';
        const iCls = (r.invYoY !== null && r.invYoY !== undefined) ? (r.invYoY >= 0 ? 'pct-down' : 'pct-up') : '';
        const ymHtml = isFc
          ? `${{r.ym}} <span style="display:inline-block; margin-left:3px; padding:1px 5px; border-radius:4px; background:#fef3c7; color:#b45309; border:1px solid #fcd34d; font-size:10px; font-weight:800;">예측치</span>`
          : r.ym;
        return `<tr style="${{isFc ? 'background:#fffbeb;' : ''}}">
          <td class="ctr" style="font-weight:800; color:${{isFc ? '#b45309' : '#334155'}};">${{ymHtml}}</td>
          <td class="ctr">${{pBadge}}</td>
          <td class="${{cCls}}" style="font-weight:800;">${{_semiFmtSigned(r.cycle, '%p')}}</td>
          <td class="${{sCls}}">${{_semiFmtSigned(r.shipYoY, '%')}}</td>
          <td class="${{iCls}}">${{_semiFmtSigned(r.invYoY, '%')}}</td>
          <td>${{r.shipIdx !== null && r.shipIdx !== undefined ? r.shipIdx.toFixed(1) : '-'}}</td>
          <td>${{r.invIdx !== null && r.invIdx !== undefined ? r.invIdx.toFixed(1) : '-'}}</td>
          <td>${{r.invRatio !== null && r.invRatio !== undefined ? r.invRatio.toFixed(1) + '%' : '-'}}</td>
          <td style="color:#1d4ed8;">${{r.samsung ? r.samsung.toLocaleString('ko-KR') : '-'}}</td>
          <td style="color:#7c3aed;">${{r.hynix ? r.hynix.toLocaleString('ko-KR') : '-'}}</td>
        </tr>`;
      }}).join('');

      const tableCard = `
        <div class="semi-chart-card">
          <div class="semi-chart-head">
            <div class="semi-chart-title">📋 월별 반도체 출하·재고·재고순환 원본 데이터 (최근 ${{Math.min(activeRows.length, 60)}}개월)</div>
            <div style="font-size:11px; color:#64748b; font-weight:600;">기준년 2020=100 · 재고순환지표 = 출하YoY − 재고YoY · 재고율 = 재고지수 ÷ 출하지수 × 100</div>
          </div>
          <div class="semi-tbl-wrap">
            <table class="semi-tbl">
              <thead>
                <tr>
                  <th class="ctr">년월</th>
                  <th class="ctr">국면</th>
                  <th>재고순환지표</th>
                  <th>출하YoY</th>
                  <th>재고YoY</th>
                  <th>출하지수</th>
                  <th>재고지수</th>
                  <th>재고율</th>
                  <th>삼성전자(원)</th>
                  <th>SK하이닉스(원)</th>
                </tr>
              </thead>
              <tbody>${{tblRows || '<tr><td colspan="10" class="ctr" style="padding:18px; color:#94a3b8;">표시할 데이터가 없습니다.</td></tr>'}}</tbody>
            </table>
          </div>
        </div>
      `;

      wrap.innerHTML = setupHtml + kpiHtml + heroCard + splitCards + tableCard;

      if (activeRows.length >= 2) {{
        drawSemiHeroChart(document.getElementById('semiHeroChartBox'), activeRows, hasKosis, currentSemiconOverlay);
        if (hasKosis) {{
          drawSemiShipInvChart(document.getElementById('semiShipInvChartBox'), activeRows);
          drawSemiClockChart(document.getElementById('semiClockChartBox'), kosisRows.slice(-24));
        }}
      }}
      bindLiveQuotes();
      bindWatchlistStars();
      bindFlowReportBadges();
    }}

    function drawSemiHeroChart(container, rows, hasKosis, overlayMode) {{
      if (!container || !rows.length) return;
      const W = 960, H = 310;
      const padL = 56, padR = 68, padT = 18, padB = 34;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);

      // 좌축: 재고순환지표 (없으면 삼성전자 기준)
      const cycVals = rows.map(r => r.cycle).filter(v => v !== null && v !== undefined);
      let lMin = hasKosis && cycVals.length ? Math.min(0, ...cycVals) : 0;
      let lMax = hasKosis && cycVals.length ? Math.max(0, ...cycVals) : 100;
      const lPad = Math.max(8, (lMax - lMin) * 0.12);
      lMin -= lPad; lMax += lPad;
      const yL = (v) => padT + (1 - (v - lMin) / (lMax - lMin)) * plotH;
      const yZero = yL(0);

      // 우축: 주가 오버레이
      const effOv = (!hasKosis && overlayMode === 'NONE') ? 'BOTH' : overlayMode;
      const firstSam = (rows.find(r => r.samsung) || {{}}).samsung || 1;
      const firstHyn = (rows.find(r => r.hynix) || {{}}).hynix || 1;
      let rSeries = [];
      if (effOv === 'SAMSUNG') {{
        rSeries = [{{ key: 'samsung', label: '삼성전자', color: '#2563eb', vals: rows.map(r => r.samsung || null), isIdx: false }}];
      }} else if (effOv === 'HYNIX') {{
        rSeries = [{{ key: 'hynix', label: 'SK하이닉스', color: '#7c3aed', vals: rows.map(r => r.hynix || null), isIdx: false }}];
      }} else if (effOv === 'BOTH') {{
        rSeries = [
          {{ key: 'samsung', label: '삼성전자', color: '#2563eb', vals: rows.map(r => r.samsung ? (r.samsung / firstSam * 100) : null), isIdx: true }},
          {{ key: 'hynix', label: 'SK하이닉스', color: '#7c3aed', vals: rows.map(r => r.hynix ? (r.hynix / firstHyn * 100) : null), isIdx: true }},
        ];
      }}
      const allR = rSeries.flatMap(s => s.vals.filter(v => v !== null));
      let rMin = allR.length ? Math.min(...allR) : 0;
      let rMax = allR.length ? Math.max(...allR) : 100;
      const rPad = Math.max(1, (rMax - rMin) * 0.1);
      rMin = Math.max(0, rMin - rPad); rMax += rPad;
      const yR = (v) => padT + (1 - (v - rMin) / (rMax - rMin)) * plotH;

      // Grid & Labels
      let gridHtml = '';
      for (let g = 0; g <= 4; g++) {{
        const frac = g / 4;
        const y = padT + frac * plotH;
        gridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{W - padR}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        if (hasKosis) {{
          const lv = lMax - frac * (lMax - lMin);
          gridHtml += `<text x="${{padL - 8}}" y="${{(y + 4).toFixed(1)}}" text-anchor="end" font-size="10.5" fill="#475569" font-weight="600">${{lv.toFixed(0)}}%p</text>`;
        }}
        if (allR.length) {{
          const rv = rMax - frac * (rMax - rMin);
          const rLbl = rSeries[0].isIdx ? rv.toFixed(0) : (rv >= 10000 ? `${{(rv / 10000).toFixed(1)}}만` : Math.round(rv).toLocaleString('ko-KR'));
          gridHtml += `<text x="${{W - padR + 8}}" y="${{(y + 4).toFixed(1)}}" text-anchor="start" font-size="10.5" fill="#64748b" font-weight="600">${{rLbl}}</text>`;
        }}
      }}
      if (hasKosis) {{
        gridHtml += `<line x1="${{padL}}" y1="${{yZero.toFixed(1)}}" x2="${{W - padR}}" y2="${{yZero.toFixed(1)}}" stroke="#64748b" stroke-width="1.3" stroke-dasharray="4 3"/>`;
      }}

      // X-axis labels
      const xStep = Math.max(1, Math.ceil(n / 10));
      let xLblHtml = '';
      for (let i = 0; i < n; i += xStep) {{
        const isFcLbl = Boolean(rows[i].isForecast);
        xLblHtml += `<text x="${{xOf(i).toFixed(1)}}" y="${{H - 10}}" text-anchor="middle" font-size="10.5" fill="${{isFcLbl ? '#b45309' : '#64748b'}}" font-weight="${{isFcLbl ? '800' : '600'}}">${{rows[i].ym}}${{isFcLbl ? '(E)' : ''}}</text>`;
      }}
      if ((n - 1) % xStep !== 0) {{
        const lastFc = Boolean(rows[n - 1].isForecast);
        xLblHtml += `<text x="${{xOf(n - 1).toFixed(1)}}" y="${{H - 10}}" text-anchor="middle" font-size="10.5" fill="${{lastFc ? '#b45309' : '#0f172a'}}" font-weight="800">${{rows[n - 1].ym}}${{lastFc ? '(E)' : ''}}</text>`;
      }}

      // Forecast zone background + Cycle path (actual solid + forecast dashed)
      let fcBandHtml = '';
      let cycleHtml = '';
      const firstFcIdx = rows.findIndex(r => Boolean(r.isForecast));
      if (hasKosis && firstFcIdx > 0) {{
        const bx0 = xOf(firstFcIdx - 1);
        const bx1 = xOf(n - 1);
        const bw = Math.max(8, bx1 - bx0);
        const midX = bx0 + bw / 2;
        fcBandHtml = `
          <rect x="${{bx0.toFixed(1)}}" y="${{padT}}" width="${{bw.toFixed(1)}}" height="${{plotH}}" fill="rgba(245, 158, 11, 0.10)"/>
          <line x1="${{bx0.toFixed(1)}}" y1="${{padT}}" x2="${{bx0.toFixed(1)}}" y2="${{padT + plotH}}" stroke="#d97706" stroke-width="1.2" stroke-dasharray="4 3"/>
          <text x="${{Math.min(W - padR - 4, midX).toFixed(1)}}" y="${{padT + 13}}" text-anchor="middle" font-size="10" font-weight="800" fill="#b45309">예측치</text>
        `;
      }}
      if (hasKosis) {{
        const actualPts = [];
        const fcPts = [];
        let lastActualPt = null;
        rows.forEach((r, i) => {{
          if (r.cycle === null || r.cycle === undefined) return;
          const pt = [xOf(i), yL(r.cycle), r];
          if (r.isForecast) {{
            if (!fcPts.length && lastActualPt) fcPts.push(lastActualPt);
            fcPts.push(pt);
          }} else {{
            actualPts.push(pt);
            lastActualPt = pt;
          }}
        }});
        if (actualPts.length >= 2) {{
          const lineD = actualPts.map((p, idx) => `${{idx === 0 ? 'M' : 'L'}}${{p[0].toFixed(1)}},${{p[1].toFixed(1)}}`).join(' ');
          const areaD = `${{lineD}} L${{actualPts[actualPts.length - 1][0].toFixed(1)}},${{yZero.toFixed(1)}} L${{actualPts[0][0].toFixed(1)}},${{yZero.toFixed(1)}} Z`;
          cycleHtml += `
            <defs>
              <clipPath id="semiPosClip"><rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{Math.max(0, yZero - padT).toFixed(1)}}"/></clipPath>
              <clipPath id="semiNegClip"><rect x="${{padL}}" y="${{yZero.toFixed(1)}}" width="${{plotW}}" height="${{Math.max(0, padT + plotH - yZero).toFixed(1)}}"/></clipPath>
            </defs>
            <path d="${{areaD}}" fill="rgba(16, 185, 129, 0.16)" clip-path="url(#semiPosClip)"/>
            <path d="${{areaD}}" fill="rgba(37, 99, 235, 0.13)" clip-path="url(#semiNegClip)"/>
            <path d="${{lineD}}" fill="none" stroke="#0f766e" stroke-width="2.5" stroke-linejoin="round"/>
          `;
        }}
        if (fcPts.length >= 2) {{
          const fcD = fcPts.map((p, idx) => `${{idx === 0 ? 'M' : 'L'}}${{p[0].toFixed(1)}},${{p[1].toFixed(1)}}`).join(' ');
          const fcDots = fcPts.filter(p => p[2].isForecast).map(p =>
            `<circle cx="${{p[0].toFixed(1)}}" cy="${{p[1].toFixed(1)}}" r="4" fill="#fff" stroke="#d97706" stroke-width="2.2"/>`
          ).join('');
          cycleHtml += `
            <path d="${{fcD}}" fill="none" stroke="#d97706" stroke-width="2.5" stroke-dasharray="6 4" stroke-linejoin="round"/>
            ${{fcDots}}
          `;
        }}
      }}

      // Stock overlay paths
      let priceHtml = '';
      rSeries.forEach(s => {{
        let dStr = '';
        let started = false;
        s.vals.forEach((v, i) => {{
          if (v === null || v === undefined) {{ started = false; return; }}
          dStr += `${{started ? 'L' : 'M'}}${{xOf(i).toFixed(1)}},${{yR(v).toFixed(1)}} `;
          started = true;
        }});
        if (dStr) {{
          priceHtml += `<path d="${{dStr}}" fill="none" stroke="${{s.color}}" stroke-width="2.1" stroke-linejoin="round" opacity="0.9"/>`;
        }}
      }});

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="xMidYMid meet">
          ${{fcBandHtml}}
          ${{gridHtml}}
          ${{cycleHtml}}
          ${{priceHtml}}
          ${{xLblHtml}}
          <line id="semiHeroCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          <circle id="semiHeroDotL" cx="0" cy="0" r="4.5" fill="#0f766e" stroke="#fff" stroke-width="2" style="display:none;"/>
          <circle id="semiHeroDotR0" cx="0" cy="0" r="4" fill="#2563eb" stroke="#fff" stroke-width="1.8" style="display:none;"/>
          <circle id="semiHeroDotR1" cx="0" cy="0" r="4" fill="#7c3aed" stroke="#fff" stroke-width="1.8" style="display:none;"/>
          <rect id="semiHeroHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>
      `;

      const svg = container.querySelector('svg');
      const hit = container.querySelector('#semiHeroHit');
      const cross = container.querySelector('#semiHeroCross');
      const dotL = container.querySelector('#semiHeroDotL');
      const dotR0 = container.querySelector('#semiHeroDotR0');
      const dotR1 = container.querySelector('#semiHeroDotR1');
      const tipBox = document.getElementById('tooltipBox');

      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width * W;
        let idx = Math.round((relX - padL) / plotW * (n - 1));
        idx = Math.max(0, Math.min(n - 1, idx));
        const r = rows[idx];
        const cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (hasKosis && r.cycle !== null && r.cycle !== undefined) {{
          dotL.setAttribute('cx', cx); dotL.setAttribute('cy', yL(r.cycle));
          dotL.setAttribute('fill', r.isForecast ? '#d97706' : '#0f766e');
          dotL.style.display = '';
        }} else dotL.style.display = 'none';
        [dotR0, dotR1].forEach((dot, si) => {{
          if (rSeries[si] && rSeries[si].vals[idx] !== null) {{
            dot.setAttribute('cx', cx); dot.setAttribute('cy', yR(rSeries[si].vals[idx]));
            dot.setAttribute('fill', rSeries[si].color); dot.style.display = '';
          }} else dot.style.display = 'none';
        }});
        const fcMark = r.isForecast ? ' · 예측치(10년 평균)' : '';
        const lines = [`[${{r.ym}}${{fcMark}}] ${{r.phase ? `국면: ${{r.phase}}` : '월별 데이터'}}`];
        if (hasKosis) {{
          lines.push(`• 재고순환지표: ${{_semiFmtSigned(r.cycle, '%p')}}${{r.isForecast ? ' (예측)' : ''}}`);
          lines.push(`• 출하 YoY: ${{_semiFmtSigned(r.shipYoY, '%')}} / 재고 YoY: ${{_semiFmtSigned(r.invYoY, '%')}}`);
          if (r.invRatio !== null && r.invRatio !== undefined) lines.push(`• 재고율(재고/출하): ${{r.invRatio.toFixed(1)}}%`);
        }}
        if (r.samsung) lines.push(`• 삼성전자 종가: ${{r.samsung.toLocaleString('ko-KR')}}원`);
        if (r.hynix) lines.push(`• SK하이닉스 종가: ${{r.hynix.toLocaleString('ko-KR')}}원`);
        if (r.isForecast) lines.push('※ 최근 10년 동월 전월비 평균으로 산출된 예측치');
        tipBox.textContent = lines.join('\\n');
        tipBox.style.display = 'block';
        positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none'; dotL.style.display = 'none';
        dotR0.style.display = 'none'; dotR1.style.display = 'none';
        tipBox.style.display = 'none';
      }};
    }}

    function drawSemiShipInvChart(container, rows) {{
      if (!container || !rows.length) return;
      const W = 540, H = 260;
      const padL = 48, padR = 16, padT = 16, padB = 32;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xOf = (i) => padL + (n <= 1 ? plotW / 2 : (i / (n - 1)) * plotW);
      const vals = rows.flatMap(r => [r.shipYoY, r.invYoY]).filter(v => v !== null && v !== undefined);
      let yMin = Math.min(0, ...vals), yMax = Math.max(0, ...vals);
      const pad = Math.max(6, (yMax - yMin) * 0.12);
      yMin -= pad; yMax += pad;
      const yOf = (v) => padT + (1 - (v - yMin) / (yMax - yMin)) * plotH;

      let grid = '';
      for (let g = 0; g <= 4; g++) {{
        const f = g / 4, y = padT + f * plotH, v = yMax - f * (yMax - yMin);
        grid += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{W - padR}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        grid += `<text x="${{padL - 6}}" y="${{(y + 3.5).toFixed(1)}}" text-anchor="end" font-size="10" fill="#64748b" font-weight="600">${{v.toFixed(0)}}%</text>`;
      }}
      grid += `<line x1="${{padL}}" y1="${{yOf(0).toFixed(1)}}" x2="${{W - padR}}" y2="${{yOf(0).toFixed(1)}}" stroke="#64748b" stroke-width="1.2" stroke-dasharray="4 3"/>`;

      const mkSplitPaths = (field) => {{
        let dAct = '', stA = false, dFc = '', lastActPt = null;
        const fcDots = [];
        rows.forEach((r, i) => {{
          const v = r[field];
          if (v === null || v === undefined) {{ stA = false; return; }}
          const pt = [xOf(i), yOf(v)];
          if (r.isForecast) {{
            if (!dFc && lastActPt) dFc = `M${{lastActPt[0].toFixed(1)}},${{lastActPt[1].toFixed(1)}} `;
            dFc += `${{dFc ? 'L' : 'M'}}${{pt[0].toFixed(1)}},${{pt[1].toFixed(1)}} `;
            fcDots.push(pt);
          }} else {{
            dAct += `${{stA ? 'L' : 'M'}}${{pt[0].toFixed(1)}},${{pt[1].toFixed(1)}} `;
            stA = true;
            lastActPt = pt;
          }}
        }});
        return {{ dAct, dFc, fcDots }};
      }};
      const shipP = mkSplitPaths('shipYoY');
      const invP = mkSplitPaths('invYoY');
      const firstFcSi = rows.findIndex(r => Boolean(r.isForecast));
      let siFcBand = '';
      if (firstFcSi > 0) {{
        const bx0 = xOf(firstFcSi - 1), bx1 = xOf(n - 1), bw = Math.max(6, bx1 - bx0);
        siFcBand = `
          <rect x="${{bx0.toFixed(1)}}" y="${{padT}}" width="${{bw.toFixed(1)}}" height="${{plotH}}" fill="rgba(245,158,11,0.10)"/>
          <line x1="${{bx0.toFixed(1)}}" y1="${{padT}}" x2="${{bx0.toFixed(1)}}" y2="${{padT + plotH}}" stroke="#d97706" stroke-width="1" stroke-dasharray="3 3"/>
          <text x="${{(bx0 + bw / 2).toFixed(1)}}" y="${{padT + 11}}" text-anchor="middle" font-size="9.5" font-weight="800" fill="#b45309">예측치</text>
        `;
      }}
      const xStep = Math.max(1, Math.ceil(n / 6));
      let xLbl = '';
      for (let i = 0; i < n; i += xStep) {{
        const isF = Boolean(rows[i].isForecast);
        xLbl += `<text x="${{xOf(i).toFixed(1)}}" y="${{H - 9}}" text-anchor="middle" font-size="10" fill="${{isF ? '#b45309' : '#64748b'}}" font-weight="${{isF ? '800' : '600'}}">${{rows[i].ym}}${{isF ? '(E)' : ''}}</text>`;
      }}

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="xMidYMid meet">
          ${{siFcBand}}
          ${{grid}}
          <path d="${{shipP.dAct}}" fill="none" stroke="#dc2626" stroke-width="2.2" stroke-linejoin="round"/>
          ${{shipP.dFc ? `<path d="${{shipP.dFc}}" fill="none" stroke="#dc2626" stroke-width="2.2" stroke-dasharray="5 3" stroke-linejoin="round"/>` : ''}}
          ${{shipP.fcDots.map(p => `<circle cx="${{p[0].toFixed(1)}}" cy="${{p[1].toFixed(1)}}" r="3.2" fill="#fff" stroke="#dc2626" stroke-width="1.8"/>`).join('')}}
          <path d="${{invP.dAct}}" fill="none" stroke="#2563eb" stroke-width="2.2" stroke-linejoin="round"/>
          ${{invP.dFc ? `<path d="${{invP.dFc}}" fill="none" stroke="#2563eb" stroke-width="2.2" stroke-dasharray="5 3" stroke-linejoin="round"/>` : ''}}
          ${{invP.fcDots.map(p => `<circle cx="${{p[0].toFixed(1)}}" cy="${{p[1].toFixed(1)}}" r="3.2" fill="#fff" stroke="#2563eb" stroke-width="1.8"/>`).join('')}}
          ${{xLbl}}
          <line id="siCross" x1="0" y1="${{padT}}" x2="0" y2="${{padT + plotH}}" stroke="#334155" stroke-width="1" stroke-dasharray="3 3" style="display:none;"/>
          <circle id="siDotS" cx="0" cy="0" r="4" fill="#dc2626" stroke="#fff" stroke-width="1.8" style="display:none;"/>
          <circle id="siDotI" cx="0" cy="0" r="4" fill="#2563eb" stroke="#fff" stroke-width="1.8" style="display:none;"/>
          <rect id="siHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
        </svg>
      `;
      const svg = container.querySelector('svg');
      const hit = container.querySelector('#siHit');
      const cross = container.querySelector('#siCross');
      const dotS = container.querySelector('#siDotS');
      const dotI = container.querySelector('#siDotI');
      const tipBox = document.getElementById('tooltipBox');
      hit.onmousemove = (e) => {{
        const rect = svg.getBoundingClientRect();
        let idx = Math.round(((e.clientX - rect.left) / rect.width * W - padL) / plotW * (n - 1));
        idx = Math.max(0, Math.min(n - 1, idx));
        const r = rows[idx], cx = xOf(idx);
        cross.setAttribute('x1', cx); cross.setAttribute('x2', cx); cross.style.display = '';
        if (r.shipYoY !== null) {{ dotS.setAttribute('cx', cx); dotS.setAttribute('cy', yOf(r.shipYoY)); dotS.style.display = ''; }} else dotS.style.display = 'none';
        if (r.invYoY !== null) {{ dotI.setAttribute('cx', cx); dotI.setAttribute('cy', yOf(r.invYoY)); dotI.style.display = ''; }} else dotI.style.display = 'none';
        const fcTag = r.isForecast ? ' · 예측치(10년 평균)' : '';
        tipBox.textContent = `[${{r.ym}}${{fcTag}}] ${{r.phase || ''}}\\n• 출하증가율(YoY): ${{_semiFmtSigned(r.shipYoY, '%')}}\\n• 재고증가율(YoY): ${{_semiFmtSigned(r.invYoY, '%')}}\\n• 재고순환지표: ${{_semiFmtSigned(r.cycle, '%p')}}`;
        tipBox.style.display = 'block';
        positionTip(e);
      }};
      hit.onmouseleave = () => {{
        cross.style.display = 'none'; dotS.style.display = 'none'; dotI.style.display = 'none'; tipBox.style.display = 'none';
      }};
    }}

    function drawSemiClockChart(container, rows) {{
      if (!container || !rows.length) return;
      const pts = rows.filter(r => r.shipYoY !== null && r.invYoY !== null);
      if (!pts.length) return;
      const W = 420, H = 260;
      const padL = 44, padR = 18, padT = 16, padB = 30;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const xs = pts.map(p => p.invYoY), ys = pts.map(p => p.shipYoY);
      const maxAbsX = Math.max(20, ...xs.map(Math.abs)) * 1.15;
      const maxAbsY = Math.max(20, ...ys.map(Math.abs)) * 1.15;
      const xOf = (v) => padL + ((v + maxAbsX) / (2 * maxAbsX)) * plotW;
      const yOf = (v) => padT + (1 - (v + maxAbsY) / (2 * maxAbsY)) * plotH;
      const x0 = xOf(0), y0 = yOf(0);

      const actPts = pts.filter(p => !p.isForecast);
      const fcPtsClk = pts.filter(p => Boolean(p.isForecast));
      const lastActIdx = actPts.length - 1;
      const polyAct = actPts.map((p, i) => `${{i === 0 ? 'M' : 'L'}}${{xOf(p.invYoY).toFixed(1)}},${{yOf(p.shipYoY).toFixed(1)}}`).join(' ');
      const fcChain = (actPts.length && fcPtsClk.length) ? [actPts[lastActIdx], ...fcPtsClk] : fcPtsClk;
      const polyFc = fcChain.length >= 2
        ? fcChain.map((p, i) => `${{i === 0 ? 'M' : 'L'}}${{xOf(p.invYoY).toFixed(1)}},${{yOf(p.shipYoY).toFixed(1)}}`).join(' ')
        : '';

      const dotsHtml = pts.map((p, i) => {{
        const isFc = Boolean(p.isForecast);
        const isLastAct = (!isFc && actPts.length && p.ym === actPts[lastActIdx].ym);
        const isLastAll = (i === pts.length - 1);
        const cx = xOf(p.invYoY), cy = yOf(p.shipYoY);
        const op = isFc ? '1' : (0.3 + 0.7 * (i / Math.max(1, pts.length - 1))).toFixed(2);
        const r = isLastAct ? 5.8 : (isFc ? 4.8 : (i >= pts.length - 7 ? 3.8 : 3));
        const fill = isFc ? '#fff' : (isLastAct ? '#dc2626' : '#0f766e');
        const stroke = isFc ? '#d97706' : '#fff';
        const sw = isFc ? '2.2' : '1.2';
        const fcMark = isFc ? ' · 예측치(10년 평균)' : '';
        const tip = `[${{p.ym}}${{fcMark}}] ${{p.phase || ''}}\\n• 출하YoY: ${{_semiFmtSigned(p.shipYoY, '%')}}\\n• 재고YoY: ${{_semiFmtSigned(p.invYoY, '%')}}\\n• 재고순환지표: ${{_semiFmtSigned(p.cycle, '%p')}}`;
        const halo = isLastAct
          ? `<circle cx="${{cx.toFixed(1)}}" cy="${{cy.toFixed(1)}}" r="10" fill="rgba(220,38,38,0.18)"/>`
          : (isLastAll && isFc ? `<circle cx="${{cx.toFixed(1)}}" cy="${{cy.toFixed(1)}}" r="9.5" fill="rgba(245,158,11,0.22)"/>` : '');
        const lbl = (isLastAct || isFc || i === 0 || i % 6 === 0)
          ? `<text x="${{(cx + 7).toFixed(1)}}" y="${{(cy - 5).toFixed(1)}}" font-size="${{(isLastAct || isLastAll) ? '10' : '8.8'}}" font-weight="${{(isLastAct || isFc) ? '800' : '600'}}" fill="${{isFc ? '#b45309' : (isLastAct ? '#b91c1c' : '#475569')}}">${{p.ym.slice(2)}}${{isFc ? '(E)' : ''}}</text>`
          : '';
        return `${{halo}}<circle cx="${{cx.toFixed(1)}}" cy="${{cy.toFixed(1)}}" r="${{r}}" fill="${{fill}}" fill-opacity="${{op}}" stroke="${{stroke}}" stroke-width="${{sw}}" data-tip="${{escapeHtml(tip)}}" style="cursor:pointer;"/>${{lbl}}`;
      }}).join('');

      container.innerHTML = `
        <svg viewBox="0 0 ${{W}} ${{H}}" preserveAspectRatio="xMidYMid meet">
          <rect x="${{padL}}" y="${{padT}}" width="${{(x0 - padL).toFixed(1)}}" height="${{(y0 - padT).toFixed(1)}}" fill="rgba(22,163,74,0.06)"/>
          <rect x="${{x0.toFixed(1)}}" y="${{padT}}" width="${{(W - padR - x0).toFixed(1)}}" height="${{(y0 - padT).toFixed(1)}}" fill="rgba(239,68,68,0.05)"/>
          <rect x="${{x0.toFixed(1)}}" y="${{y0.toFixed(1)}}" width="${{(W - padR - x0).toFixed(1)}}" height="${{(padT + plotH - y0).toFixed(1)}}" fill="rgba(249,115,22,0.06)"/>
          <rect x="${{padL}}" y="${{y0.toFixed(1)}}" width="${{(x0 - padL).toFixed(1)}}" height="${{(padT + plotH - y0).toFixed(1)}}" fill="rgba(37,99,235,0.06)"/>
          <line x1="${{padL}}" y1="${{y0.toFixed(1)}}" x2="${{W - padR}}" y2="${{y0.toFixed(1)}}" stroke="#94a3b8" stroke-width="1.2"/>
          <line x1="${{x0.toFixed(1)}}" y1="${{padT}}" x2="${{x0.toFixed(1)}}" y2="${{padT + plotH}}" stroke="#94a3b8" stroke-width="1.2"/>
          <line x1="${{padL}}" y1="${{padT + plotH}}" x2="${{W - padR}}" y2="${{padT}}" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="4 3"/>
          <text x="${{padL + 6}}" y="${{padT + 13}}" font-size="9.5" font-weight="800" fill="#15803d">① 회복기 (출하↑ 재고↓)</text>
          <text x="${{W - padR - 6}}" y="${{padT + 13}}" text-anchor="end" font-size="9.5" font-weight="800" fill="#b91c1c">② 확장기 (출하↑ 재고↑)</text>
          <text x="${{W - padR - 6}}" y="${{padT + plotH - 6}}" text-anchor="end" font-size="9.5" font-weight="800" fill="#c2410c">③ 둔화·후퇴 (출하↓ 재고↑)</text>
          <text x="${{padL + 6}}" y="${{padT + plotH - 6}}" font-size="9.5" font-weight="800" fill="#1d4ed8">④ 수축기 (출하↓ 재고↓)</text>
          ${{polyAct ? `<path d="${{polyAct}}" fill="none" stroke="#0f766e" stroke-width="1.8" stroke-opacity="0.65" stroke-linejoin="round"/>` : ''}}
          ${{polyFc ? `<path d="${{polyFc}}" fill="none" stroke="#d97706" stroke-width="2" stroke-dasharray="4 3" stroke-linejoin="round"/>` : ''}}
          ${{dotsHtml}}
          <text x="${{(padL + plotW / 2).toFixed(1)}}" y="${{H - 7}}" text-anchor="middle" font-size="10" fill="#475569" font-weight="700">← 재고 감소 | 재고증가율 (YoY, %) | 재고 증가 →</text>
        </svg>
      `;
      bindTooltips();
    }}

    function _eraFindNearest(pts, targetDay) {{
      if (!Array.isArray(pts) || !pts.length) return null;
      let best = pts[0], bestDiff = Math.abs(pts[0][0] - targetDay);
      for (let i = 1; i < pts.length; i++) {{
        const d = Math.abs(pts[i][0] - targetDay);
        if (d < bestDiff) {{ bestDiff = d; best = pts[i]; }}
      }}
      return best;
    }}

    function _eraDayToYM(day) {{
      const d = Math.max(0, Math.round(Number(day) || 0));
      if (d === 0) return '기점 (D+0일)';
      const yrs = Math.floor(d / 365.25);
      const mos = Math.floor((d - yrs * 365.25) / 30.4375);
      const ymStr = yrs > 0 ? `+${{yrs}}년 ${{mos}}개월` : `+${{mos}}개월`;
      return `${{ymStr}} (D+${{d.toLocaleString('ko-KR')}}일)`;
    }}

    function _eraAddDays(isoDate, days) {{
      if (!isoDate) return '-';
      const dt = new Date(`${{isoDate}}T00:00:00Z`);
      if (Number.isNaN(dt.getTime())) return '-';
      dt.setUTCDate(dt.getUTCDate() + Math.round(days));
      return dt.toISOString().slice(0, 10);
    }}

    function _eraVal(price, basePrice, scale) {{
      if (!price || !basePrice) return null;
      return scale === 'IDX' ? (price / basePrice) * 100 : (price / basePrice - 1) * 100;
    }}

    function _eraFmtVal(v, scale) {{
      if (v === null || v === undefined || Number.isNaN(Number(v))) return '-';
      const n = Number(v);
      return scale === 'IDX' ? n.toFixed(1) : `${{n >= 0 ? '+' : ''}}${{n.toFixed(1)}}%`;
    }}

    function renderSp500EraView() {{
      const wrap = document.getElementById('sp500EraBodyWrap');
      if (!wrap) return;
      const sd = SEMICON_DATA || {{}};
      const era = sd.sp500EraCompare || {{}};
      const ns = era.netscape || null;
      const cg = era.chatgpt || null;
      const kp = era.kospi || null;

      document.getElementById('pageTitle').textContent = '📈 닷컴 vs AI · 8년 사이클 비교 (S&P 500 · 코스피)';
      document.getElementById('pageSubtitle').textContent = '넷스케이프 상장일(1995-08-09)과 챗GPT 출시일(2022-11-30)을 기점(0년)으로 S&P 500과 코스피의 8년 궤적을 1:1 중첩 비교합니다';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill" style="background:#eff6ff; color:#1d4ed8; border-color:#bfdbfe;">🔵 넷스케이프 S&amp;P500 (1995-08-09 ~ 2003-08)</span>
        <span class="meta-pill" style="background:#fef2f2; color:#b91c1c; border-color:#fecaca;">🔴 AI S&amp;P500 (${{cg && cg.last ? `2022-11-30 ~ ${{cg.last.date}}` : '2022-11-30 ~ 현재'}})</span>
        ${{kp && kp.last ? `<span class="meta-pill" style="background:#f0fdf4; color:#15803d; border-color:#bbf7d0;">🟢 AI 코스피 (2022-11-30 ~ ${{kp.last.date}})</span>` : ''}}
        <span class="meta-pill">🕒 업데이트: ${{escapeHtml(era.updatedAt || sd.updatedAt || '-')}} · 1일 1회(20시 장마감 후)</span>
      `;

      wrap.innerHTML = buildSp500EraCardHtml(era);
      if (ns && cg) {{
        drawSp500EraChart(document.getElementById('sp500EraChartBox'), era);
      }}
    }}

    function buildSp500EraCardHtml(era) {{
      if (!era || !era.netscape || !era.chatgpt) {{
        return `
          <div class="semi-chart-card" id="sp500EraCard">
            <div class="semi-chart-head">
              <div class="semi-chart-title">📈 넷스케이프 상장(1995) vs 챗GPT 출시(2022) · S&amp;P 500 · 코스피 8년 비교</div>
            </div>
            <div style="padding:24px; text-align:center; color:#64748b; font-size:12.5px;">
              S&amp;P 500 · 코스피 8년 비교 데이터를 수집 대기 중입니다. (<code>python kosis_semicon.py --prices-only</code> 실행 시 자동 반영)
            </div>
          </div>
        `;
      }}

      const ns = era.netscape;
      const cg = era.chatgpt;
      const kp = era.kospi || null;
      const sc = currentSp500EraScale;
      const curDay = Math.max(cg.last ? cg.last.day : 0, kp && kp.last ? kp.last.day : 0);
      const curYrs = (curDay / 365.25).toFixed(1);
      const nsSamePt = _eraFindNearest(ns.pts, curDay);
      const nsSamePct = nsSamePt ? ((nsSamePt[2] / ns.basePrice - 1) * 100) : null;
      const cgCurPct = cg.last ? cg.last.pct : null;
      const kpCurPct = (kp && kp.last) ? kp.last.pct : null;
      const cgSpread = (cgCurPct !== null && nsSamePct !== null) ? (cgCurPct - nsSamePct) : null;
      const kpSpread = (kpCurPct !== null && nsSamePct !== null) ? (kpCurPct - nsSamePct) : null;

      const nsPeak = ns.peak || {{}};
      const nsTrough = ns.troughAfterPeak || {{}};
      const cgPeak = cg.peak || {{}};
      const kpPeak = (kp && kp.peak) ? kp.peak : {{}};
      const horizonDays = era.horizonDays || 2922;
      const progPct = Math.min(100, (curDay / horizonDays) * 100);

      const daysToNsPeak = (nsPeak.day !== undefined && nsPeak.day !== null) ? (nsPeak.day - curDay) : null;
      let peakGuideVal = '-';
      let peakGuideSub = '';
      if (daysToNsPeak !== null) {{
        const projDate = _eraAddDays(cg.anchorDate, nsPeak.day);
        if (daysToNsPeak > 0) {{
          const remMo = Math.max(1, Math.round(daysToNsPeak / 30.4375));
          peakGuideVal = `약 ${{remMo}}개월 남음`;
          peakGuideSub = `닷컴 고점(+${{(nsPeak.day / 365.25).toFixed(1)}}년) 대입 시 ≈ ${{projDate.slice(0, 7)}} · 8년 중 ${{progPct.toFixed(0)}}% 진행`;
        }} else {{
          const pastMo = Math.round(Math.abs(daysToNsPeak) / 30.4375);
          peakGuideVal = `고점 시점 +${{pastMo}}개월 경과`;
          peakGuideSub = `닷컴 고점(+${{(nsPeak.day / 365.25).toFixed(1)}}년) 통과 (${{projDate.slice(0, 7)}}) · 8년 중 ${{progPct.toFixed(0)}}%`;
        }}
      }}

      const fmtIdx = (v) => (v !== null && v !== undefined) ? Number(v).toLocaleString('ko-KR', {{ minimumFractionDigits: 1, maximumFractionDigits: 1 }}) : '-';
      const fmtPct = (v) => (v !== null && v !== undefined) ? `${{v >= 0 ? '+' : ''}}${{Number(v).toFixed(1)}}%` : '-';
      const fmtPp = (v) => (v !== null && v !== undefined) ? `${{v >= 0 ? '+' : ''}}${{Number(v).toFixed(1)}}%p` : '-';

      const chips = [
        {{ key: 'ns', label: '넷스케이프 S&P500', color: '#2563eb', val: nsSamePct }},
        {{ key: 'cg', label: 'AI S&P500', color: '#dc2626', val: cgCurPct }},
      ];
      if (kp && kp.pts && kp.pts.length) {{
        chips.push({{ key: 'kp', label: 'AI 코스피', color: '#16a34a', val: kpCurPct }});
      }}

      return `
        <div class="era-kpi-grid">
          <div class="era-kpi" style="background:#fff; border-top:3px solid #2563eb;">
            <div class="era-kpi-top">
              <span style="color:#1d4ed8;">🔵 넷스케이프 S&amp;P500 (+${{curYrs}}년)</span>
              <span style="color:#64748b; font-weight:700;">${{nsSamePt ? nsSamePt[1] : '-'}}</span>
            </div>
            <div class="era-kpi-val">
              <span class="${{_usPctCls(nsSamePct)}}">${{fmtPct(nsSamePct)}}</span>
              <span style="font-size:12px; color:#475569; font-weight:700;">(${{nsSamePt ? fmtIdx(nsSamePt[2]) : '-'}})</span>
            </div>
            <div class="era-kpi-sub">8년 고점 <b>${{fmtPct(nsPeak.pct)}}</b> (${{nsPeak.date ? nsPeak.date.slice(0, 7) : '-'}}) · 이후 저점 ${{fmtPct(nsTrough.pct)}}</div>
          </div>

          <div class="era-kpi" style="background:#fff; border-top:3px solid #dc2626;">
            <div class="era-kpi-top">
              <span style="color:#b91c1c;">🔴 AI S&amp;P500 (현재)</span>
              <span style="color:#64748b; font-weight:700;">${{cg.last ? cg.last.date : '-'}}</span>
            </div>
            <div class="era-kpi-val">
              <span class="${{_usPctCls(cgCurPct)}}">${{fmtPct(cgCurPct)}}</span>
              <span style="font-size:12px; color:#475569; font-weight:700;">(${{cg.last ? fmtIdx(cg.last.price) : '-'}})</span>
            </div>
            <div class="era-kpi-sub">최고점 <b>${{fmtPct(cgPeak.pct)}}</b> (${{cgPeak.date ? cgPeak.date.slice(0, 7) : '-'}}) · 넷스케이프比 <b class="${{_usPctCls(cgSpread)}}">${{fmtPp(cgSpread)}}</b></div>
          </div>

          <div class="era-kpi" style="background:#fff; border-top:3px solid #16a34a;">
            <div class="era-kpi-top">
              <span style="color:#15803d;">🟢 AI 코스피 (현재)</span>
              <span style="color:#64748b; font-weight:700;">${{kp && kp.last ? kp.last.date : '-'}}</span>
            </div>
            <div class="era-kpi-val">
              <span class="${{_usPctCls(kpCurPct)}}">${{fmtPct(kpCurPct)}}</span>
              <span style="font-size:12px; color:#475569; font-weight:700;">(${{kp && kp.last ? fmtIdx(kp.last.price) : '-'}})</span>
            </div>
            <div class="era-kpi-sub">최고점 <b>${{fmtPct(kpPeak.pct)}}</b> (${{kpPeak.date ? kpPeak.date.slice(0, 7) : '-'}}) · 넷스케이프比 <b class="${{_usPctCls(kpSpread)}}">${{fmtPp(kpSpread)}}</b></div>
          </div>

          <div class="era-kpi" style="background:#fff; border-top:3px solid #d97706;">
            <div class="era-kpi-top">
              <span style="color:#b45309;">🔭 닷컴 고점 시점 대입</span>
              <span style="color:#64748b; font-weight:700;">참고 지표</span>
            </div>
            <div class="era-kpi-val" style="font-size:16px; color:#92400e;">${{peakGuideVal}}</div>
            <div class="era-kpi-sub">${{peakGuideSub}}</div>
          </div>
        </div>

        <div class="semi-chart-card" id="sp500EraCard" style="border-top:3px solid #2563eb;">
          <div class="semi-chart-head">
            <div class="semi-chart-title">
              <span>📈 넷스케이프(1995) vs AI(2022) · S&amp;P 500 · 코스피 8년 중첩 추이</span>
            </div>
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <div style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
                ${{chips.map(c => `
                  <button type="button" class="krinv-chip ${{currentSp500EraLines[c.key] ? '' : 'off'}}" onclick="toggleSp500EraLine('${{c.key}}')">
                    <span class="krinv-dot" style="background:${{c.color}};"></span>
                    <span>${{c.label}}</span>
                    <span class="${{_usPctCls(c.val)}}">${{fmtPct(c.val)}}</span>
                  </button>
                `).join('')}}
              </div>
              <div class="era-mode-group">
                <button type="button" class="era-mode-btn ${{sc === 'PCT' ? 'active' : ''}}" onclick="setSp500EraScale('PCT')">누적 수익률 (%)</button>
                <button type="button" class="era-mode-btn ${{sc === 'IDX' ? 'active' : ''}}" onclick="setSp500EraScale('IDX')">기점=100 지수</button>
              </div>
            </div>
          </div>

          <div class="era-hover-bar" id="sp500EraHoverBar"></div>
          <div class="semi-svg-wrap" id="sp500EraChartBox"></div>
          <div class="era-ev-strip" id="sp500EraEvStrip"></div>
          <div style="font-size:11px; color:#64748b; display:flex; justify-content:space-between; flex-wrap:wrap; gap:6px;">
            <span>※ 기점 종가 기준 1:1 중첩 비교 — 넷스케이프 IPO 1995-08-09 (S&amp;P500 ${{fmtIdx(ns.basePrice)}}) · 챗GPT 출시 2022-11-30 (S&amp;P500 ${{fmtIdx(cg.basePrice)}}${{kp ? ` · 코스피 ${{fmtIdx(kp.basePrice)}}` : ''}})</span>
            <span>차트 위 작은 점(변곡점) 또는 아래 칩에 마우스를 올리면 하락·반등 이슈가 표시됩니다</span>
          </div>
        </div>
      `;
    }}

    function _renderSp500EraBar(ctx, targetDay) {{
      const bar = document.getElementById('sp500EraHoverBar');
      if (!bar || !ctx) return;
      const sc = ctx.scale;
      const fmtP = (v) => Number(v).toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});

      const parts = [`<span style="font-weight:800; color:#0f172a;">🕒 ${{_eraDayToYM(targetDay)}}</span>`];
      let nsPct = null, cgPct = null, kpPct = null;

      if (ctx.showNs && ctx.nsPts.length) {{
        const pt = _eraFindNearest(ctx.nsPts, targetDay);
        if (pt) {{
          nsPct = (pt[2] / ctx.nsBase - 1) * 100;
          const v = _eraVal(pt[2], ctx.nsBase, sc);
          parts.push(`<span style="display:inline-flex;align-items:center;gap:4px;"><span class="semi-leg-dot" style="background:#2563eb;margin-right:0;"></span><b style="color:#1d4ed8;">넷스케이프 S&amp;P</b> <span style="color:#64748b;">(${{pt[1]}})</span> <b>${{fmtP(pt[2])}}</b> <span class="${{_usPctCls(nsPct)}}" style="font-weight:800;">(${{_eraFmtVal(v, sc)}})</span></span>`);
        }}
      }}
      const projDate = _eraAddDays(ctx.cgAnchor, targetDay);
      if (ctx.showCg && ctx.cgPts.length) {{
        if (targetDay <= ctx.cgLastDay + 20) {{
          const pt = _eraFindNearest(ctx.cgPts, targetDay);
          if (pt) {{
            cgPct = (pt[2] / ctx.cgBase - 1) * 100;
            const v = _eraVal(pt[2], ctx.cgBase, sc);
            parts.push(`<span style="display:inline-flex;align-items:center;gap:4px;"><span class="semi-leg-dot" style="background:#dc2626;margin-right:0;"></span><b style="color:#b91c1c;">AI S&amp;P</b> <span style="color:#64748b;">(${{pt[1]}})</span> <b>${{fmtP(pt[2])}}</b> <span class="${{_usPctCls(cgPct)}}" style="font-weight:800;">(${{_eraFmtVal(v, sc)}})</span></span>`);
          }}
        }} else {{
          parts.push(`<span style="display:inline-flex;align-items:center;gap:4px; color:#94a3b8;"><span class="semi-leg-dot" style="background:#dc2626;opacity:0.4;margin-right:0;"></span><b>AI 구간</b> <span>미래 (대응일 ${{projDate}})</span></span>`);
        }}
      }}
      if (ctx.showKp && ctx.kpPts.length && targetDay <= ctx.kpLastDay + 20) {{
        const pt = _eraFindNearest(ctx.kpPts, targetDay);
        if (pt) {{
          kpPct = (pt[2] / ctx.kpBase - 1) * 100;
          const v = _eraVal(pt[2], ctx.kpBase, sc);
          parts.push(`<span style="display:inline-flex;align-items:center;gap:4px;"><span class="semi-leg-dot" style="background:#16a34a;margin-right:0;"></span><b style="color:#15803d;">AI 코스피</b> <span style="color:#64748b;">(${{pt[1]}})</span> <b>${{fmtP(pt[2])}}</b> <span class="${{_usPctCls(kpPct)}}" style="font-weight:800;">(${{_eraFmtVal(v, sc)}})</span></span>`);
        }}
      }}
      if (nsPct !== null && cgPct !== null) {{
        const diff = cgPct - nsPct;
        parts.push(`<span style="margin-left:auto; font-weight:800; color:#334155;">S&amp;P 격차 <span class="${{_usPctCls(diff)}}">${{diff >= 0 ? '+' : ''}}${{diff.toFixed(1)}}%p</span></span>`);
      }}
      bar.innerHTML = parts.join('');
    }}

    function drawSp500EraChart(container, era) {{
      if (!container || !era || !era.netscape || !era.chatgpt) return;
      const ns = era.netscape;
      const cg = era.chatgpt;
      const kp = era.kospi || null;
      const nsPts = Array.isArray(ns.pts) ? ns.pts : [];
      const cgPts = Array.isArray(cg.pts) ? cg.pts : [];
      const kpPts = (kp && Array.isArray(kp.pts)) ? kp.pts : [];
      if (nsPts.length < 2 || cgPts.length < 2) return;

      const showNs = !!currentSp500EraLines.ns;
      const showCg = !!currentSp500EraLines.cg;
      const showKp = !!(currentSp500EraLines.kp && kp && kpPts.length >= 2);

      const sc = currentSp500EraScale;
      const isMob = (window.innerWidth <= 640);
      const W = isMob ? 640 : 1140;
      const H = isMob ? 320 : 420;
      const padL = isMob ? 48 : 60;
      const padR = isMob ? 22 : 124;
      const padT = 28;
      const padB = 44;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const maxDays = era.horizonDays || 2922;

      const nsVals = nsPts.map(p => _eraVal(p[2], ns.basePrice, sc));
      const cgVals = cgPts.map(p => _eraVal(p[2], cg.basePrice, sc));
      const kpVals = kpPts.map(p => _eraVal(p[2], kp.basePrice, sc));

      let allV = [];
      if (showNs) allV = allV.concat(nsVals);
      if (showCg) allV = allV.concat(cgVals);
      if (showKp) allV = allV.concat(kpVals);
      allV = allV.filter(v => v !== null && !Number.isNaN(v));
      const baseLineV = (sc === 'IDX') ? 100 : 0;
      let yMin = Math.min(baseLineV, ...allV);
      let yMax = Math.max(baseLineV, ...allV);
      const vSpan = Math.max(20, yMax - yMin);
      yMin = Math.floor((yMin - vSpan * 0.08) / 10) * 10;
      yMax = Math.ceil((yMax + vSpan * 0.12) / 10) * 10;

      const xOfDay = (d) => padL + (Math.max(0, Math.min(maxDays, d)) / maxDays) * plotW;
      const yOfV = (v) => padT + ((yMax - v) / Math.max(1, yMax - yMin)) * plotH;
      const yBase = yOfV(baseLineV);

      let gridHtml = '';
      for (let i = 0; i <= 5; i++) {{
        const frac = i / 5;
        const val = yMax - frac * (yMax - yMin);
        const y = padT + frac * plotH;
        gridHtml += `<line x1="${{padL}}" y1="${{y.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{y.toFixed(1)}}" stroke="#e2e8f0" stroke-width="1"/>`;
        const lbl = sc === 'IDX' ? val.toFixed(0) : `${{val > 0 ? '+' : ''}}${{val.toFixed(0)}}%`;
        gridHtml += `<text x="${{(padL - 8).toFixed(1)}}" y="${{(y + 3.8).toFixed(1)}}" text-anchor="end" font-size="10.8" font-weight="700" fill="#64748b">${{lbl}}</text>`;
      }}
      gridHtml += `<line x1="${{padL}}" y1="${{yBase.toFixed(1)}}" x2="${{(padL + plotW).toFixed(1)}}" y2="${{yBase.toFixed(1)}}" stroke="#475569" stroke-width="1.35" stroke-dasharray="4 3"/>`;

      let xTickHtml = '';
      for (let yr = 0; yr <= 8; yr++) {{
        const d = Math.round(yr * 365.25);
        const x = xOfDay(d);
        if (yr > 0 && yr < 8) {{
          xTickHtml += `<line x1="${{x.toFixed(1)}}" y1="${{padT}}" x2="${{x.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="#f1f5f9" stroke-width="1"/>`;
        }}
        xTickHtml += `<line x1="${{x.toFixed(1)}}" y1="${{(padT + plotH).toFixed(1)}}" x2="${{x.toFixed(1)}}" y2="${{(padT + plotH + 4).toFixed(1)}}" stroke="#94a3b8" stroke-width="1"/>`;
        const mainLbl = yr === 0 ? '기점(0년)' : `+${{yr}}년`;
        const subLbl = `'${{String((1995 + yr) % 100).padStart(2, '0')}} / '${{String((2022 + yr) % 100).padStart(2, '0')}}`;
        xTickHtml += `<text x="${{x.toFixed(1)}}" y="${{(padT + plotH + 17).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 9.5 : 10.8}}" font-weight="800" fill="#334155">${{mainLbl}}</text>`;
        xTickHtml += `<text x="${{x.toFixed(1)}}" y="${{(padT + plotH + 31).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 8.5 : 9.8}}" font-weight="600" fill="#94a3b8">${{subLbl}}</text>`;
      }}

      const nsPath = nsPts.map((p, i) => `${{i === 0 ? 'M' : 'L'}}${{xOfDay(p[0]).toFixed(1)}},${{yOfV(nsVals[i]).toFixed(1)}}`).join(' ');
      const nsArea = `${{nsPath}} L${{xOfDay(nsPts[nsPts.length - 1][0]).toFixed(1)}},${{yBase.toFixed(1)}} L${{xOfDay(nsPts[0][0]).toFixed(1)}},${{yBase.toFixed(1)}} Z`;
      const cgPath = cgPts.map((p, i) => `${{i === 0 ? 'M' : 'L'}}${{xOfDay(p[0]).toFixed(1)}},${{yOfV(cgVals[i]).toFixed(1)}}`).join(' ');
      const kpPath = kpPts.length ? kpPts.map((p, i) => `${{i === 0 ? 'M' : 'L'}}${{xOfDay(p[0]).toFixed(1)}},${{yOfV(kpVals[i]).toFixed(1)}}`).join(' ') : '';

      const cgLastPt = cgPts[cgPts.length - 1];
      const cgLastV = cgVals[cgVals.length - 1];
      const kpLastPt = kpPts.length ? kpPts[kpPts.length - 1] : null;
      const kpLastV = kpVals.length ? kpVals[kpVals.length - 1] : null;
      const nowDay = Math.max(cgLastPt[0], kpLastPt ? kpLastPt[0] : 0);
      const cxNow = xOfDay(nowDay);

      let pathsHtml = '';
      if (showNs) {{
        pathsHtml += `<path d="${{nsArea}}" fill="rgba(37,99,235,0.06)"/>`;
        pathsHtml += `<path d="${{nsPath}}" fill="none" stroke="#2563eb" stroke-width="2.3" stroke-linejoin="round" stroke-linecap="round"/>`;
      }}
      if (showKp && kpPath) {{
        pathsHtml += `<path d="${{kpPath}}" fill="none" stroke="#16a34a" stroke-width="2.6" stroke-linejoin="round" stroke-linecap="round"/>`;
      }}
      if (showCg) {{
        pathsHtml += `<path d="${{cgPath}}" fill="none" stroke="#dc2626" stroke-width="2.9" stroke-linejoin="round" stroke-linecap="round"/>`;
      }}

      let markersHtml = `
        <line x1="${{cxNow.toFixed(1)}}" y1="${{padT}}" x2="${{cxNow.toFixed(1)}}" y2="${{(padT + plotH).toFixed(1)}}" stroke="#64748b" stroke-width="1.2" stroke-dasharray="4 3" opacity="0.55"/>
        <text x="${{cxNow.toFixed(1)}}" y="${{(padT - 9).toFixed(1)}}" text-anchor="middle" font-size="10.2" font-weight="800" fill="#334155">▼ 현재 (+${{(nowDay / 365.25).toFixed(1)}}년)</text>
      `;

      // 주요 변곡점 마커 & 닷컴 고점까지 하락·반등 이슈 포인트
      const DOTCOM_ERA_EVENTS = [
        {{
          num: '1', kind: 'dip', day: 341, short: "'96.07 금리·IT실적",
          title: '① 1996 여름 금리 우려 · IT 실적 쇼크',
          dd: '고점比 -6.8%', recover: '약 2개월 만에 신고가',
          downLabel: '📉 하락 원인',
          down: '美 고용 과열로 연준(Fed) 금리인상 우려가 커진 데다 모토로라·HP 등 주요 기술주 실적 부진이 겹치며 기술주 중심 급락.',
          upLabel: '📈 반등 계기',
          up: '연준이 금리를 동결(5.25%)하고 물가 안정이 확인되자 IT 실적 회복과 함께 2개월 만에 전고점을 돌파.',
        }},
        {{
          num: '2', kind: 'dip', day: 615, short: "'97.04 연준 인상",
          title: '② 연준 깜짝 금리인상 & 비이성적 과열 경계',
          dd: '고점比 -7.2%', recover: '약 3주 만에 급반등',
          downLabel: '📉 하락 원인',
          down: "그린스펀 의장의 '비이성적 과열' 경고 이후 연준이 2년 만에 기준금리를 +25bp 인상(5.25→5.50%)하며 긴축 공포 확산.",
          upLabel: '📈 반등 계기',
          up: '추가 인상이 없다는 안도감과 저물가·고성장(골디락스) 지표가 확인되며 불과 3주 만에 신고가 랠리 재개.',
        }},
        {{
          num: '3', kind: 'dip', day: 814, short: "'97.10 아시아 외환위기",
          title: '③ 아시아 외환위기(IMF) · 홍콩 미니 크래시',
          dd: '고점比 -5.4% (일중 -10%)', recover: '약 1개월 만에 회복',
          downLabel: '📉 하락 원인',
          down: '태국·한국 등 아시아 외환위기와 홍콩 증시 폭락 여파로 1997년 10월 27일 뉴욕증시 서킷브레이커가 발동되며 급락.',
          upLabel: '📈 반등 계기',
          up: '신흥국에서 빠져나온 글로벌 자금이 안전자산이자 성장처인 미국 증시·기술주로 역유입되며 1개월 만에 전고점 돌파.',
        }},
        {{
          num: '4', kind: 'dip', day: 1156, short: "'98.10 러시아·LTCM",
          title: '④ 러시아 디폴트 & LTCM 헤지펀드 파산 위기',
          dd: '고점比 -18.3% (최대 조정)', recover: '1.5개월 만에 V자 반등',
          downLabel: '📉 하락 원인',
          down: '러시아 채무불이행(모라토리엄)과 초대형 헤지펀드 LTCM 파산 위기로 글로벌 신용경색·금융시스템 붕괴 공포 확산.',
          upLabel: '📈 반등 계기',
          up: '연준이 LTCM 구제금융을 중재하고 3연속 긴급 금리인하(5.50→4.75%)로 유동성을 풀자 V자 급반등 → 닷컴 최종 가속 구간 돌입!',
        }},
        {{
          num: '5', kind: 'dip', day: 1512, short: "'99.09 금리인상·Y2K",
          title: '⑤ 연준 금리인상 재개 & Y2K 불확실성 조정',
          dd: '고점比 -9.0%', recover: '약 1.5개월 만에 돌파',
          downLabel: '📉 하락 원인',
          down: '경기 과열 억제를 위해 연준이 다시 금리인상(6·8월 연속)에 나서고 밀레니엄 버그(Y2K) 경계감까지 겹치며 3개월 조정.',
          upLabel: '📈 반등 계기',
          up: '연준이 Y2K 대비 대규모 단기 유동성을 공급하고 닷컴·통신·반도체 IPO 열풍이 폭발하며 연말 초강세 랠리.',
        }},
        {{
          num: '6', kind: 'dip', day: 1658, short: "'00.02 긴축·순환매",
          title: '⑥ 연준 추가 긴축 & 구경제·신경제 순환매 흔들기',
          dd: '고점比 -8.0%', recover: '1개월 만에 최종 고점',
          downLabel: '📉 하락 원인',
          down: '연준의 연속 금리인상(5.75%)과 유가·인플레 부담으로 전통주(구경제)가 급락하며 S&P 500 전체가 8% 출렁임.',
          upLabel: '📈 반등 계기',
          up: 'Y2K 우려 해소 이후 나스닥·기술주 막판 쏠림 매수세가 정점에 달하며 1개월 만에 역사적 최고점(1,527.46) 도달.',
        }},
        {{
          num: '★', kind: 'peak', day: 1689, short: "'00.03 닷컴 최종 고점",
          title: '★ 닷컴 버블 최종 고점 (S&P 500 1,527.46)',
          dd: '기점比 +172.9%', recover: '하락 추세 전환점',
          downLabel: '💥 고점·붕괴 원인',
          down: '연준 최종 금리 6.50%까지 6연속 인상 + 마이크로소프트 반독점 판결 + 적자 닷컴 기업 현금 고갈이 맞물리며 버블 붕괴 시작.',
          upLabel: '🧭 이후 전개',
          up: '2000년 9월 쌍봉(1,520) 반등 이후 경기침체·실적 붕괴가 본격화되며 2년 반 동안 장기 하락 국면 진입.',
        }},
        {{
          num: '7', kind: 'post', day: 2234, short: "'01.09 9·11 테러",
          title: '⑦ 9·11 테러 충격 & 연준 공격적 금리인하',
          dd: '고점比 -35.5%', recover: '단기 기술적 반등 후 재하락',
          downLabel: '📉 하락 원인',
          down: '닷컴 경기침체 진행 중 9·11 테러로 뉴욕증시 4거래일 휴장, 재개장 직후 패닉 셀링 발생.',
          upLabel: '📈 반등 계기',
          up: '연준의 초저금리 인하(1.75%)와 긴급 유동성 공급으로 연말까지 +20% 기술적 반등에 성공했으나 실적 부진으로 2002년 재하락.',
        }},
        {{
          num: '8', kind: 'post', day: 2618, short: "'02.10 최종 저점",
          title: '⑧ 닷컴 최종 바닥 (엔론·월드컴 회계부정 정점)',
          dd: '고점比 -49.1%', recover: '장기 강세장 바닥 확인',
          downLabel: '📉 하락 원인',
          down: '엔론·월드컴 대규모 회계부정 파산과 이라크전 긴장이 겹치며 투자심리가 극단적 공포에 도달(776.76).',
          upLabel: '📈 반등 계기',
          up: '사베인스-옥슬리 회계개혁법·저금리(1%)·기업 이익 턴어라운드·이라크전 불확실성 해소로 2003년부터 본격 대세 반등.',
        }},
      ];

      const evNodes = [];
      let evSvgHtml = '';
      if (showNs) {{
        DOTCOM_ERA_EVENTS.forEach((evObj, idx) => {{
          const pt = _eraFindNearest(nsPts, evObj.day);
          if (!pt) return;
          const ex = xOfDay(pt[0]);
          const ey = yOfV(_eraVal(pt[2], ns.basePrice, sc));
          const pctFromBase = ((pt[2] / ns.basePrice - 1) * 100);
          evNodes.push({{ ...evObj, idx, pt, x: ex, y: ey, pctFromBase }});
          const fill = evObj.kind === 'peak' ? '#2563eb' : (evObj.kind === 'post' ? '#64748b' : '#f59e0b');
          const rVis = isMob ? 3.5 : (evObj.kind === 'peak' ? 4.8 : 4.0);
          evSvgHtml += `
            <g class="era-ev-marker" data-ev-idx="${{idx}}" style="cursor:pointer;">
              <circle class="era-ev-ring" cx="${{ex.toFixed(1)}}" cy="${{ey.toFixed(1)}}" r="${{(rVis + 5.5).toFixed(1)}}" fill="${{fill}}" opacity="0" style="transition:opacity 0.14s;"/>
              <circle cx="${{ex.toFixed(1)}}" cy="${{ey.toFixed(1)}}" r="${{rVis.toFixed(1)}}" fill="${{fill}}" stroke="#ffffff" stroke-width="1.4"/>
              <circle cx="${{ex.toFixed(1)}}" cy="${{ey.toFixed(1)}}" r="14" fill="transparent"/>
            </g>
          `;
        }});
      }}

      if (showNs && ns.peak) {{
        const px = xOfDay(ns.peak.day);
        const py = yOfV(_eraVal(ns.peak.price, ns.basePrice, sc));
        const pTxt = `닷컴 고점 ${{_eraFmtVal(_eraVal(ns.peak.price, ns.basePrice, sc), sc)}} ('${{ns.peak.date.slice(2, 7)}})`;
        markersHtml += `
          <text x="${{px.toFixed(1)}}" y="${{Math.max(padT + 12, py - 10).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 9.5 : 10.5}}" font-weight="800" fill="#1d4ed8" paint-order="stroke" stroke="#ffffff" stroke-width="3.6" stroke-linejoin="round">${{pTxt}}</text>
        `;
      }}
      if (showNs && ns.troughAfterPeak) {{
        const tx = xOfDay(ns.troughAfterPeak.day);
        const ty = yOfV(_eraVal(ns.troughAfterPeak.price, ns.basePrice, sc));
        const tTxt = `닷컴 저점 ${{_eraFmtVal(_eraVal(ns.troughAfterPeak.price, ns.basePrice, sc), sc)}} ('${{ns.troughAfterPeak.date.slice(2, 7)}})`;
        markersHtml += `
          <text x="${{tx.toFixed(1)}}" y="${{Math.min(padT + plotH - 5, ty + 15).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 9 : 10}}" font-weight="700" fill="#475569" paint-order="stroke" stroke="#ffffff" stroke-width="3.6" stroke-linejoin="round">${{tTxt}}</text>
        `;
      }}
      if (showKp && kp && kp.peak) {{
        const kpx = xOfDay(kp.peak.day);
        const kpy = yOfV(_eraVal(kp.peak.price, kp.basePrice, sc));
        const kpTxt = `코스피 고점 ${{_eraFmtVal(_eraVal(kp.peak.price, kp.basePrice, sc), sc)}} ('${{kp.peak.date.slice(2, 7)}})`;
        markersHtml += `
          <circle cx="${{kpx.toFixed(1)}}" cy="${{kpy.toFixed(1)}}" r="4.2" fill="#16a34a" stroke="#ffffff" stroke-width="1.6"/>
          <text x="${{kpx.toFixed(1)}}" y="${{Math.max(padT + 12, kpy - 9).toFixed(1)}}" text-anchor="middle" font-size="${{isMob ? 9.5 : 10.5}}" font-weight="800" fill="#15803d" paint-order="stroke" stroke="#ffffff" stroke-width="3.6" stroke-linejoin="round">${{kpTxt}}</text>
        `;
      }}

      // 현재 시점 끝점 라벨 (AI S&P500 · AI 코스피 겹침 방지)
      const nowLabels = [];
      if (showCg) {{
        const x = xOfDay(cgLastPt[0]), y = yOfV(cgLastV);
        markersHtml += `<circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="8" fill="rgba(220,38,38,0.16)"/><circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="4.4" fill="#dc2626" stroke="#ffffff" stroke-width="1.7"/>`;
        nowLabels.push({{ x, rawY: y, y, color: '#dc2626', txt: isMob ? `AI S&P ${{_eraFmtVal(cgLastV, sc)}}` : `AI S&P ${{_eraFmtVal(cgLastV, sc)}}` }});
      }}
      if (showKp && kpLastPt) {{
        const x = xOfDay(kpLastPt[0]), y = yOfV(kpLastV);
        markersHtml += `<circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="8" fill="rgba(22,163,74,0.16)"/><circle cx="${{x.toFixed(1)}}" cy="${{y.toFixed(1)}}" r="4.4" fill="#16a34a" stroke="#ffffff" stroke-width="1.7"/>`;
        nowLabels.push({{ x, rawY: y, y, color: '#15803d', txt: isMob ? `AI 코스피 ${{_eraFmtVal(kpLastV, sc)}}` : `AI 코스피 ${{_eraFmtVal(kpLastV, sc)}}` }});
      }}
      nowLabels.sort((a, b) => a.rawY - b.rawY);
      const minGap = isMob ? 15 : 18;
      for (let i = 1; i < nowLabels.length; i++) {{
        if (nowLabels[i].y < nowLabels[i - 1].y + minGap) nowLabels[i].y = nowLabels[i - 1].y + minGap;
      }}
      nowLabels.forEach(lb => {{
        const tx = lb.x + 10;
        if (Math.abs(lb.y - lb.rawY) >= 2.5) {{
          markersHtml += `<line x1="${{(lb.x + 4).toFixed(1)}}" y1="${{lb.rawY.toFixed(1)}}" x2="${{(tx - 2).toFixed(1)}}" y2="${{lb.y.toFixed(1)}}" stroke="${{lb.color}}" stroke-width="1" opacity="0.55"/>`;
        }}
        markersHtml += `<text x="${{tx.toFixed(1)}}" y="${{(lb.y + 4).toFixed(1)}}" text-anchor="start" font-size="${{isMob ? 10 : 11.5}}" font-weight="900" fill="${{lb.color}}" paint-order="stroke" stroke="#ffffff" stroke-width="3.8" stroke-linejoin="round">${{lb.txt}}</text>`;
      }});

      if (showNs) {{
        const nsLastPt = nsPts[nsPts.length - 1];
        const nsLastV = nsVals[nsVals.length - 1];
        const nxEnd = xOfDay(nsLastPt[0]);
        const nyEnd = yOfV(nsLastV);
        markersHtml += `<circle cx="${{nxEnd.toFixed(1)}}" cy="${{nyEnd.toFixed(1)}}" r="3.8" fill="#2563eb" stroke="#ffffff" stroke-width="1.5"/>`;
        if (!isMob) {{
          markersHtml += `<text x="${{(nxEnd + 7).toFixed(1)}}" y="${{(nyEnd + 3.8).toFixed(1)}}" text-anchor="start" font-size="10.8" font-weight="800" fill="#1d4ed8">넷스케이프 ${{_eraFmtVal(nsLastV, sc)}}</text>`;
        }}
      }}

      container.innerHTML = `
        <svg id="sp500EraSvg" viewBox="0 0 ${{W}} ${{H}}" style="width:100%; height:auto; display:block; user-select:none; touch-action:pan-y;">
          ${{gridHtml}}
          ${{xTickHtml}}
          <rect x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="none" stroke="#cbd5e1" stroke-width="1"/>
          ${{pathsHtml}}
          ${{markersHtml}}
          <line id="sp500EraCross" x1="0" y1="${{padT}}" x2="0" y2="${{(padT + plotH).toFixed(1)}}" stroke="#0f172a" stroke-width="1.2" stroke-dasharray="3 2" style="display:none; pointer-events:none;"/>
          <circle id="sp500EraDotNs" cx="0" cy="0" r="4.6" fill="#2563eb" stroke="#ffffff" stroke-width="1.7" style="display:none; pointer-events:none;"/>
          <circle id="sp500EraDotCg" cx="0" cy="0" r="4.8" fill="#dc2626" stroke="#ffffff" stroke-width="1.7" style="display:none; pointer-events:none;"/>
          <circle id="sp500EraDotKp" cx="0" cy="0" r="4.8" fill="#16a34a" stroke="#ffffff" stroke-width="1.7" style="display:none; pointer-events:none;"/>
          <rect id="sp500EraHit" x="${{padL}}" y="${{padT}}" width="${{plotW}}" height="${{plotH}}" fill="transparent" style="cursor:crosshair;"/>
          ${{evSvgHtml}}
        </svg>
      `;

      const ctx = {{
        scale: sc, showNs, showCg, showKp,
        nsPts, cgPts, kpPts,
        nsBase: ns.basePrice, cgBase: cg.basePrice, kpBase: kp ? kp.basePrice : null,
        cgAnchor: cg.anchorDate,
        cgLastDay: cgLastPt[0], kpLastDay: kpLastPt ? kpLastPt[0] : 0,
        maxDays, W, H, padL, plotW, xOfDay, yOfV,
      }};
      _renderSp500EraBar(ctx, nowDay);

      // 플로팅 변곡점 상세 툴팁 준비
      let evTip = document.getElementById('sp500EraEventTip');
      if (!evTip) {{
        evTip = document.createElement('div');
        evTip.id = 'sp500EraEventTip';
        evTip.className = 'era-ev-tip';
        document.body.appendChild(evTip);
      }}

      const svg = container.querySelector('#sp500EraSvg');
      const hit = container.querySelector('#sp500EraHit');
      const cross = container.querySelector('#sp500EraCross');
      const dotNs = container.querySelector('#sp500EraDotNs');
      const dotCg = container.querySelector('#sp500EraDotCg');
      const dotKp = container.querySelector('#sp500EraDotKp');
      const evStrip = document.getElementById('sp500EraEvStrip');

      const setHighlightEv = (activeIdx) => {{
        svg.querySelectorAll('.era-ev-marker').forEach(g => {{
          const isAct = (Number(g.getAttribute('data-ev-idx')) === activeIdx);
          const ring = g.querySelector('.era-ev-ring');
          if (ring) ring.setAttribute('opacity', isAct ? '0.28' : '0');
        }});
        if (evStrip) {{
          evStrip.querySelectorAll('.era-ev-pill').forEach(btn => {{
            btn.classList.toggle('active', Number(btn.getAttribute('data-ev-idx')) === activeIdx);
          }});
        }}
      }};

      const showEvTip = (evNode, clientX, clientY) => {{
        if (!evNode) return;
        const ddBg = evNode.kind === 'peak' ? '#dbeafe' : (evNode.kind === 'post' ? '#e2e8f0' : '#fef3c7');
        const ddFg = evNode.kind === 'peak' ? '#1d4ed8' : (evNode.kind === 'post' ? '#334155' : '#b45309');
        const prStr = Number(evNode.pt[2]).toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
        const pctStr = `${{evNode.pctFromBase >= 0 ? '+' : ''}}${{evNode.pctFromBase.toFixed(1)}}%`;
        evTip.innerHTML = `
          <div class="era-ev-tip-head">
            <span class="era-ev-tip-title">${{escapeHtml(evNode.title)}}</span>
            <span class="era-ev-tip-dd" style="background:${{ddBg}}; color:${{ddFg}};">${{escapeHtml(evNode.dd)}}</span>
          </div>
          <div class="era-ev-tip-meta">📅 ${{evNode.pt[1]}} (${{_eraDayToYM(evNode.pt[0])}}) · S&amp;P 500 ${{prStr}} (기점比 ${{pctStr}}) · ${{escapeHtml(evNode.recover)}}</div>
          <div class="era-ev-tip-row"><b style="color:#dc2626;">${{evNode.downLabel}}:</b>${{escapeHtml(evNode.down)}}</div>
          <div class="era-ev-tip-row"><b style="color:#15803d;">${{evNode.upLabel}}:</b>${{escapeHtml(evNode.up)}}</div>
        `;
        evTip.style.display = 'block';
        const tw = evTip.offsetWidth || 330;
        const th = evTip.offsetHeight || 165;
        let left = clientX + 16;
        if (left + tw > window.innerWidth - 12) left = clientX - tw - 16;
        left = Math.max(12, Math.min(window.innerWidth - tw - 12, left));
        let top = clientY - th - 14;
        if (top < 12) top = clientY + 18;
        top = Math.max(12, Math.min(window.innerHeight - th - 12, top));
        evTip.style.left = `${{Math.round(left)}}px`;
        evTip.style.top = `${{Math.round(top)}}px`;
        setHighlightEv(evNode.idx);
      }};

      const hideEvTip = () => {{
        evTip.style.display = 'none';
        setHighlightEv(-1);
      }};

      const syncDayVisual = (targetDay) => {{
        const cx = xOfDay(targetDay);
        cross.setAttribute('x1', cx.toFixed(1));
        cross.setAttribute('x2', cx.toFixed(1));
        cross.style.display = '';

        if (showNs) {{
          const pt = _eraFindNearest(nsPts, targetDay);
          if (pt) {{
            dotNs.setAttribute('cx', xOfDay(pt[0]).toFixed(1));
            dotNs.setAttribute('cy', yOfV(_eraVal(pt[2], ns.basePrice, sc)).toFixed(1));
            dotNs.style.display = '';
          }} else dotNs.style.display = 'none';
        }} else dotNs.style.display = 'none';

        if (showCg && targetDay <= cgLastPt[0] + 20) {{
          const pt = _eraFindNearest(cgPts, targetDay);
          if (pt) {{
            dotCg.setAttribute('cx', xOfDay(pt[0]).toFixed(1));
            dotCg.setAttribute('cy', yOfV(_eraVal(pt[2], cg.basePrice, sc)).toFixed(1));
            dotCg.style.display = '';
          }} else dotCg.style.display = 'none';
        }} else dotCg.style.display = 'none';

        if (showKp && kpLastPt && targetDay <= kpLastPt[0] + 20) {{
          const pt = _eraFindNearest(kpPts, targetDay);
          if (pt) {{
            dotKp.setAttribute('cx', xOfDay(pt[0]).toFixed(1));
            dotKp.setAttribute('cy', yOfV(_eraVal(pt[2], kp.basePrice, sc)).toFixed(1));
            dotKp.style.display = '';
          }} else dotKp.style.display = 'none';
        }} else dotKp.style.display = 'none';

        _renderSp500EraBar(ctx, targetDay);
      }};

      const resetCrosshair = () => {{
        cross.style.display = 'none';
        dotNs.style.display = 'none';
        dotCg.style.display = 'none';
        dotKp.style.display = 'none';
        _renderSp500EraBar(ctx, nowDay);
      }};

      // 마커 직접 호버/터치 바인딩
      svg.querySelectorAll('.era-ev-marker').forEach(g => {{
        const idx = Number(g.getAttribute('data-ev-idx'));
        const evNode = evNodes.find(n => n.idx === idx);
        if (!evNode) return;
        const onEvHover = (e) => {{
          const cx = (e.touches && e.touches[0]) ? e.touches[0].clientX : e.clientX;
          const cy = (e.touches && e.touches[0]) ? e.touches[0].clientY : e.clientY;
          syncDayVisual(evNode.pt[0]);
          showEvTip(evNode, cx, cy);
        }};
        g.onmouseenter = onEvHover;
        g.onmousemove = onEvHover;
        g.ontouchstart = (e) => {{ e.stopPropagation(); onEvHover(e); }};
        g.onmouseleave = () => {{ hideEvTip(); }};
      }});

      // 하단 변곡점 칩 스트립 렌더링 & 차트 연동
      if (evStrip) {{
        if (!showNs || !evNodes.length) {{
          evStrip.style.display = 'none';
        }} else {{
          evStrip.style.display = 'flex';
          evStrip.innerHTML = `<span class="era-ev-strip-title">📍 닷컴 변곡점 이슈:</span>` + evNodes.map(n => {{
            const cls = n.kind === 'peak' ? 'peak' : (n.kind === 'post' ? 'post' : '');
            const numMark = n.kind === 'peak' ? '★' : ['①','②','③','④','⑤','⑥','⑦','⑧'][Number(n.num) - 1] || n.num;
            return `<button type="button" class="era-ev-pill ${{cls}}" data-ev-idx="${{n.idx}}">${{numMark}} ${{escapeHtml(n.short)}}</button>`;
          }}).join('');

          evStrip.querySelectorAll('.era-ev-pill').forEach(btn => {{
            const idx = Number(btn.getAttribute('data-ev-idx'));
            const evNode = evNodes.find(n => n.idx === idx);
            if (!evNode) return;
            const showAtNode = () => {{
              const sRect = svg.getBoundingClientRect();
              const screenX = sRect.left + (evNode.x / W) * sRect.width;
              const screenY = sRect.top + (evNode.y / H) * sRect.height;
              syncDayVisual(evNode.pt[0]);
              showEvTip(evNode, screenX, screenY);
            }};
            btn.onmouseenter = showAtNode;
            btn.onclick = showAtNode;
            btn.onmouseleave = () => {{ hideEvTip(); resetCrosshair(); }};
          }});
        }}
      }}

      const onMove = (ev) => {{
        const clientX = (ev.touches && ev.touches[0]) ? ev.touches[0].clientX : ev.clientX;
        const clientY = (ev.touches && ev.touches[0]) ? ev.touches[0].clientY : ev.clientY;
        const rect = svg.getBoundingClientRect();
        if (!rect.width) return;
        const svgX = ((clientX - rect.left) / rect.width) * W;
        const svgY = ((clientY - rect.top) / rect.height) * H;
        const ratio = Math.max(0, Math.min(1, (svgX - padL) / Math.max(1, plotW)));
        const targetDay = Math.round(ratio * maxDays);
        syncDayVisual(targetDay);

        // 차트 위를 지나갈 때도 변곡점 근처(반경 24px)면 자동으로 이슈 툴팁 표시
        let nearEv = null, nearDist = 24;
        for (let i = 0; i < evNodes.length; i++) {{
          const d = Math.hypot(svgX - evNodes[i].x, svgY - evNodes[i].y);
          if (d < nearDist) {{ nearDist = d; nearEv = evNodes[i]; }}
        }}
        if (nearEv) showEvTip(nearEv, clientX, clientY);
        else hideEvTip();
      }};
      hit.onmousemove = onMove;
      hit.ontouchmove = onMove;
      hit.onmouseleave = () => {{
        hideEvTip();
        resetCrosshair();
      }};
    }}

    function renderTrendforceView() {{
      const wrap = document.getElementById('trendforceBodyWrap');
      if (!wrap) return;
      const tf = TRENDFORCE_DATA || {{}};
      const sp = tf.spotPrices || {{}};
      const dramList = sp.dram || [];
      const nandList = sp.nand || [];
      const radarList = tf.weeklyRadar || [];
      const weeklyList = tf.weeklySpotReports || [];
      const resList = tf.researchReports || [];

      document.getElementById('pageTitle').textContent = '📊 트렌드포스(TrendForce) Weekly Radar · 주간 무료 리포트';
      document.getElementById('pageSubtitle').textContent = '매주 월요일 Weekly Radar (7대 부품 리드타임·30초 요약) + 매주 수요일 DRAM·NAND 현물 시황 + 공식 반도체 리서치 한국어 정리';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 최신 리포트: ${{escapeHtml(tf.latestDate || '-')}}</span>
        <span class="meta-pill" style="background:#eef2ff; color:#4338ca; border-color:#c7d2fe;">🛰️ Weekly Radar ${{radarList.length}}호</span>
        <span class="meta-pill">📝 주간 현물 시황 ${{weeklyList.length}}주</span>
        <span class="meta-pill">🔬 반도체 리서치 ${{resList.length}}건</span>
        <span class="meta-pill">🕒 수집: ${{escapeHtml(tf.updatedAt || '-')}}</span>
      `;

      if (!radarList.length && !dramList.length && !weeklyList.length && !resList.length) {{
        wrap.innerHTML = `<div class="flow-empty-guide"><h3>📊 트렌드포스 주간 리포트 데이터가 아직 수집되지 않았습니다</h3><p><code>python trendforce_weekly.py</code> 실행 시 Weekly Radar·DRAM/NAND 현물가·주간 무료 리포트 한국어 요약이 자동 반영됩니다.</p></div>`;
        return;
      }}

      // 0) TrendForce Weekly Radar (매주 월요일 Substack 무료 요약 + 7대 부품 리드타임 표)
      let radarHtml = '';
      if (radarList.length) {{
        const rIdx = Math.min(currentTfRadarIdx, radarList.length - 1);
        const curR = radarList[rIdx];
        const hasImg = Boolean(curR.tableImageUrl);
        radarHtml = `
          <div class="tf-card" style="margin-bottom:12px; border-top:3px solid #16a34a;">
            <div class="tf-card-head">
              <div class="tf-card-title">🛰️ TrendForce Weekly Radar · AI·반도체 7대 핵심 부품 수급 &amp; 30초 요약 (매주 월요일)</div>
              <a class="tf-link" href="${{escapeHtml(curR.url)}}" target="_blank">Substack 원문 보기 ↗</a>
            </div>
            <div class="tf-week-strip">
              ${{radarList.map((rd, i) => `
                <button type="button" class="tf-pill ${{i === rIdx ? 'active' : ''}}" onclick="setTfRadarIdx(${{i}})">
                  🛰️ ${{escapeHtml(rd.issue || '')}} · ${{escapeHtml((rd.date || '').slice(5))}}${{i === 0 ? ' (최신)' : ''}}${{rd.tableImageUrl ? ' 📊' : ''}}
                </button>
              `).join('')}}
            </div>
            <div class="${{hasImg ? 'tf-radar-split' : ''}}">
              <div>
                <div style="font-size:15.5px; font-weight:900; color:#0f172a; line-height:1.45;">${{escapeHtml(curR.titleKo || curR.titleEn)}}</div>
                <div style="font-size:11.5px; color:#64748b; margin-top:2px;">${{escapeHtml(curR.titleEn || '')}}</div>
                ${{curR.subtitleKo ? `<div class="tf-summary-box" style="margin-top:9px; margin-bottom:0; border-left-color:#16a34a;"><b>💡 핵심 배경:</b> ${{escapeHtml(curR.subtitleKo)}}</div>` : ''}}
                <div style="margin-top:11px; font-size:12.5px; font-weight:800; color:#0f172a;">⚡ 이번 주 30초 핵심 요약 (This Week in 30 Seconds)</div>
                <ul class="tf-radar-bullets">
                  ${{(curR.bulletsKo || []).map(b => `<li>${{escapeHtml(b)}}</li>`).join('')}}
                </ul>
              </div>
              ${{hasImg ? `
                <div class="tf-radar-img-box">
                  <div style="font-size:11.5px; font-weight:800; color:#334155; margin-bottom:6px; display:flex; justify-content:space-between; align-items:center;">
                    <span>📋 7대 부품 리드타임·수급 현황표 (CPU·GPU·DRAM·eSSD·HDD·ABF·MLCC)</span>
                    <a class="tf-link" href="${{escapeHtml(curR.tableImageUrl)}}" target="_blank" style="font-size:10.5px;">크게 보기 ↗</a>
                  </div>
                  <a href="${{escapeHtml(curR.tableImageUrl)}}" target="_blank">
                    <img src="${{escapeHtml(curR.tableImageUrl)}}" alt="TrendForce Weekly Radar Lead Time Table" loading="lazy" />
                  </a>
                  <div class="tf-radar-legend">
                    <span><span style="color:#991b1b;">■</span> Very Tight 심각 부족</span>
                    <span><span style="color:#dc2626;">■</span> Tight 공급 빠듯</span>
                    <span><span style="color:#d97706;">■</span> Tightening 악화</span>
                    <span><span style="color:#15803d;">■</span> Balanced 균형</span>
                    <span><span style="color:#0369a1;">■</span> Easing 완화</span>
                  </div>
                </div>
              ` : ''}}
            </div>
          </div>
        `;
      }}

      const fmtSpotChg = (v, raw) => {{
        if (v === null || v === undefined || Number.isNaN(Number(v))) return escapeHtml(raw || '-');
        const n = Number(v);
        const cls = n > 0 ? 'pct-up' : (n < 0 ? 'pct-down' : '');
        const arrow = n > 0 ? '▲ +' : (n < 0 ? '▼ ' : '— ');
        return `<span class="${{cls}}" style="font-weight:800;">${{arrow}}${{n.toFixed(2)}}%</span>`;
      }};
      const fmtSpotPrice = (v) => (v !== null && v !== undefined && !Number.isNaN(Number(v)))
        ? `$${{Number(v).toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 3 }})}}`
        : '-';

      const buildSpotTable = (rows) => rows.length ? `
        <table class="tf-spot-tbl">
          <thead>
            <tr>
              <th>품목</th>
              <th class="num">평균가</th>
              <th class="num">저가~고가</th>
              <th class="num">변동률</th>
            </tr>
          </thead>
          <tbody>
            ${{rows.map(r => `
              <tr>
                <td>${{escapeHtml(r.item)}}</td>
                <td class="num" style="font-weight:800; color:#0f172a;">${{fmtSpotPrice(r.avg)}}</td>
                <td class="num" style="color:#64748b; font-size:11px;">${{fmtSpotPrice(r.low)}} ~ ${{fmtSpotPrice(r.high)}}</td>
                <td class="num">${{fmtSpotChg(r.chgPct, r.chgText)}}</td>
              </tr>
            `).join('')}}
          </tbody>
        </table>
      ` : '<div style="color:#64748b; font-size:12px;">현물가 데이터가 없습니다.</div>';

      // 1) DRAM / NAND 현물가 스냅샷
      const spotHtml = `
        <div class="tf-grid-2">
          <div class="tf-card" style="border-top:3px solid #7c3aed;">
            <div class="tf-card-head">
              <div class="tf-card-title">🟣 DRAM 현물가 스냅샷</div>
              <div class="tf-card-sub">${{escapeHtml(sp.dramUpdatedAt || '')}} · <a class="tf-link" href="https://www.trendforce.com/price/dram/dram_spot" target="_blank">원문 ↗</a></div>
            </div>
            ${{buildSpotTable(dramList)}}
          </div>
          <div class="tf-card" style="border-top:3px solid #ea580c;">
            <div class="tf-card-head">
              <div class="tf-card-title">🟠 NAND Flash 웨이퍼·칩 현물가</div>
              <div class="tf-card-sub">${{escapeHtml(sp.nandUpdatedAt || '')}} · <a class="tf-link" href="https://www.trendforce.com/price/flash/flash_spot" target="_blank">원문 ↗</a></div>
            </div>
            ${{buildSpotTable(nandList)}}
          </div>
        </div>
      `;

      // 2) 매주 무료 Memory Spot Price Update
      let weeklyHtml = '';
      if (weeklyList.length) {{
        const safeIdx = Math.min(currentTfSpotIdx, weeklyList.length - 1);
        const cur = weeklyList[safeIdx];
        const dirBadge = cur.direction === 'UP'
          ? '<span style="background:#fef2f2; color:#dc2626; border:1px solid #fecaca; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:800;">▲ 강세·상승</span>'
          : (cur.direction === 'DOWN'
            ? '<span style="background:#eff6ff; color:#2563eb; border:1px solid #bfdbfe; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:800;">▼ 약세·하락</span>'
            : '<span style="background:#f1f5f9; color:#475569; border:1px solid #cbd5e1; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:800;">━ 혼조·보합</span>');

        weeklyHtml = `
          <div class="tf-card" style="margin-bottom:12px; border-top:3px solid #4f46e5;">
            <div class="tf-card-head">
              <div class="tf-card-title">🗞️ 주간 메모리 현물 시황 무료 리포트 (매주 수요일 발행) ${{dirBadge}}</div>
              <a class="tf-link" href="${{escapeHtml(cur.url)}}" target="_blank">TrendForce 원문 보기 ↗</a>
            </div>
            <div class="tf-week-strip">
              ${{weeklyList.map((w, i) => `
                <button type="button" class="tf-pill ${{i === safeIdx ? 'active' : ''}}" onclick="setTfSpotIdx(${{i}})">
                  📅 ${{escapeHtml(w.date)}}${{i === 0 ? ' (최신)' : ''}}
                </button>
              `).join('')}}
            </div>
            <div style="margin-bottom:8px;">
              <div style="font-size:15px; font-weight:900; color:#0f172a; line-height:1.45;">${{escapeHtml(cur.titleKo || cur.titleEn)}}</div>
              <div style="font-size:11.5px; color:#64748b; margin-top:2px;">${{escapeHtml(cur.titleEn || '')}}</div>
            </div>
            ${{cur.summaryKo ? `<div class="tf-summary-box"><b>📌 이번 주 핵심 요약:</b> ${{escapeHtml(cur.summaryKo)}}</div>` : ''}}
            <div class="tf-grid-2" style="margin-bottom:0;">
              <div class="tf-sub-box" style="border-left:3px solid #7c3aed;">
                <h4 style="color:#6d28d9;">🟣 DRAM 현물 시장 동향</h4>
                <div>${{escapeHtml(cur.dramKo || '해당 주차 DRAM 상세 내용이 없습니다.')}}</div>
              </div>
              <div class="tf-sub-box" style="border-left:3px solid #ea580c;">
                <h4 style="color:#c2410c;">🟠 NAND Flash 현물 시장 동향</h4>
                <div>${{escapeHtml(cur.nandKo || '해당 주차 NAND 상세 내용이 없습니다.')}}</div>
              </div>
            </div>
          </div>
        `;
      }}

      // 3) TrendForce Press Center 공식 반도체 리서치 요약
      const cats = ['ALL', ...Array.from(new Set(resList.map(r => r.category).filter(Boolean)))];
      const filteredRes = currentTfCat === 'ALL' ? resList : resList.filter(r => r.category === currentTfCat);
      const researchHtml = `
        <div class="tf-card" style="border-top:3px solid #0284c7;">
          <div class="tf-card-head">
            <div class="tf-card-title">🔬 TrendForce 공식 반도체 리서치 요약 (Press Center 무료 공개)</div>
            <a class="tf-link" href="https://www.trendforce.com/presscenter/news/Semiconductors" target="_blank">전체 목록 보기 ↗</a>
          </div>
          <div class="tf-week-strip">
            ${{cats.map(c => {{
              const cnt = c === 'ALL' ? resList.length : resList.filter(r => r.category === c).length;
              return `<button type="button" class="tf-pill ${{currentTfCat === c ? 'active' : ''}}" onclick="setTfCat('${{escapeHtml(c)}}')">${{c === 'ALL' ? '전체' : escapeHtml(c)}} (${{cnt}})</button>`;
            }}).join('')}}
          </div>
          <div class="tf-res-list">
            ${{filteredRes.map(r => `
              <div class="tf-res-card">
                <div class="tf-res-meta">
                  <span style="color:#64748b;">📅 ${{escapeHtml(r.date || '-')}}</span>
                  <span class="tf-cat-badge">${{escapeHtml(r.category || '반도체')}}</span>
                  ${{(r.companies || []).map(co => `<span class="tf-comp-badge">${{escapeHtml(co)}}</span>`).join('')}}
                  <a class="tf-link" style="margin-left:auto;" href="${{escapeHtml(r.url)}}" target="_blank">원문 ↗</a>
                </div>
                <div class="tf-res-title">${{escapeHtml(r.titleKo || r.titleEn)}}</div>
                <div class="tf-res-title-en">${{escapeHtml(r.titleEn || '')}}</div>
                <ul class="tf-res-bullets">
                  ${{(r.bulletsKo || []).slice(0, 3).map(b => `<li>${{escapeHtml(b)}}</li>`).join('')}}
                </ul>
              </div>
            `).join('')}}
          </div>
        </div>
      `;

      wrap.innerHTML = radarHtml + spotHtml + weeklyHtml + researchHtml;
    }}

    let currentFlowMode = 'DAILY';
    let currentFlowSubTab = 'ALL'; // 'ALL' | 'PRIVATE_TOP50'
    let currentPrivateWindow = 1; // 1 | 3 | 5 (영업일 누적)
    let currentPrivateRankFilter = 'ALL'; // 'ALL' | 'R1' | 'R3'
    let currentPrivateSort = 'mcapPct'; // 'mcapPct' | 'rank' | 'amt' | 'chgPct' | 'streak'
    let _privateAnnualCacheMap = {{}};
    let currentFlowKeyByMode = {{ DAILY: '', WEEKLY: '' }};
    let currentFlowKey = '';
    let currentFlowMarket = '';

    function setFlowMarket(mkt) {{
      currentFlowMarket = mkt || '';
      const bAll = document.getElementById('btnFlowMktAll');
      const bKP = document.getElementById('btnFlowMktKP');
      const bKQ = document.getElementById('btnFlowMktKQ');
      if (bAll) bAll.classList.toggle('active', currentFlowMarket === '');
      if (bKP) bKP.classList.toggle('active', currentFlowMarket === 'KOSPI');
      if (bKQ) bKQ.classList.toggle('active', currentFlowMarket === 'KOSDAQ');
      renderFlowView();
      pushNavHistory();
    }}

    function getFlowKeys(mode) {{
      if (!FLOW_DATA) return [];
      return mode === 'WEEKLY' ? (FLOW_DATA.weeks || []) : (FLOW_DATA.dates || []);
    }}

    function initFlowControls() {{
      const dKeys = getFlowKeys('DAILY');
      const wKeys = getFlowKeys('WEEKLY');
      // 웹페이지를 처음 열었을 때는 일간/주간 모두 가장 최근일로 초기화
      currentFlowKeyByMode.DAILY = dKeys.length ? dKeys[0] : '';
      currentFlowKeyByMode.WEEKLY = wKeys.length ? wKeys[0] : '';
      currentFlowKey = currentFlowKeyByMode[currentFlowMode] || '';
      refreshFlowPeriodSelect();
    }}

    function refreshFlowPeriodSelect() {{
      const keys = getFlowKeys(currentFlowMode);
      const sels = [document.getElementById('flowPeriodSelect'), document.getElementById('homePeriodSelect')].filter(Boolean);
      if (!sels.length) return;
      if (!keys.length) {{
        sels.forEach(s => {{ s.innerHTML = `<option value="">데이터 없음</option>`; }});
        currentFlowKey = '';
        currentFlowKeyByMode[currentFlowMode] = '';
        updateFlowPeriodNavButtons();
        return;
      }}
      let savedKey = currentFlowKeyByMode[currentFlowMode] || '';
      if (!savedKey || !keys.includes(savedKey)) {{
        savedKey = keys[0];
      }}
      currentFlowKey = savedKey;
      currentFlowKeyByMode[currentFlowMode] = savedKey;
      const bucket = currentFlowMode === 'WEEKLY' ? (FLOW_DATA.byWeek || {{}}) : (FLOW_DATA.byDate || {{}});
      const optsHtml = keys.map((k, idx) => {{
        const snap = bucket[k] || {{}};
        let label = k;
        if (currentFlowMode === 'WEEKLY') {{
          label = snap.weekLabel || `${{snap.startDate || k}} ~ ${{snap.endDate || ''}}`;
        }} else {{
          label = `${{k}}${{idx === 0 ? ' · 최신' : ''}}`;
        }}
        return `<option value="${{k}}">${{escapeHtml(label)}}</option>`;
      }}).join('');
      sels.forEach(s => {{
        s.innerHTML = optsHtml;
        s.value = currentFlowKey;
      }});
      updateFlowPeriodNavButtons();
    }}

    function updateFlowPeriodNavButtons() {{
      const keys = getFlowKeys(currentFlowMode);
      const idx = keys.indexOf(currentFlowKey);
      const prevDis = (idx < 0 || idx >= keys.length - 1);
      const nextDis = (idx <= 0);
      ['btnPrevFlowPeriod', 'btnPrevHomePeriod'].forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.disabled = prevDis;
      }});
      ['btnNextFlowPeriod', 'btnNextHomePeriod'].forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.disabled = nextDis;
      }});
    }}

    function stepFlowPeriod(delta) {{
      const keys = getFlowKeys(currentFlowMode);
      const idx = keys.indexOf(currentFlowKey);
      const nextIdx = idx + delta;
      if (nextIdx >= 0 && nextIdx < keys.length) {{
        currentFlowKey = keys[nextIdx];
        currentFlowKeyByMode[currentFlowMode] = currentFlowKey;
        const fs = document.getElementById('flowPeriodSelect');
        const hs = document.getElementById('homePeriodSelect');
        if (fs) fs.value = currentFlowKey;
        if (hs) hs.value = currentFlowKey;
        updateFlowPeriodNavButtons();
        if (currentViewMode === 'HOME') renderHomeView();
        else renderFlowView();
        pushNavHistory();
      }}
    }}

    function stepHomePeriod(delta) {{ stepFlowPeriod(delta); }}

    function onHomePeriodChange() {{
      const hs = document.getElementById('homePeriodSelect');
      currentFlowKey = hs ? (hs.value || '') : '';
      currentFlowKeyByMode[currentFlowMode] = currentFlowKey;
      const fs = document.getElementById('flowPeriodSelect');
      if (fs) fs.value = currentFlowKey;
      updateFlowPeriodNavButtons();
      renderHomeView();
      pushNavHistory();
    }}

    function openFlowMarketDetail(mkt) {{
      withSingleHistory(() => {{
        selectFlowView(currentFlowMode);
        setFlowMarket(mkt);
      }});
    }}

    function selectHomeView(mode = null) {{
      closeMobileNav();
      currentViewMode = 'HOME';
      if (mode === 'DAILY' || mode === 'WEEKLY') {{
        currentFlowMode = mode;
      }}
      setScreenerVisibility(false);
      const bd = document.getElementById('btnHomeDaily');
      const bw = document.getElementById('btnHomeWeekly');
      if (bd) bd.classList.toggle('active', currentFlowMode === 'DAILY');
      if (bw) bw.classList.toggle('active', currentFlowMode === 'WEEKLY');
      refreshFlowPeriodSelect();
      renderSidebar();
      renderHomeView();
      pushNavHistory();
    }}

    function renderHomeView() {{
      const splitBox = document.getElementById('homeMarketSplit');
      const sectorPanel = document.getElementById('homeSectorPanel');
      const top15Box = document.getElementById('homeTop15Grid');
      const bucket = currentFlowMode === 'WEEKLY' ? ((FLOW_DATA && FLOW_DATA.byWeek) || {{}}) : ((FLOW_DATA && FLOW_DATA.byDate) || {{}});
      const snap = currentFlowKey ? bucket[currentFlowKey] : null;
      const periodTxt = snap
        ? (currentFlowMode === 'WEEKLY' ? (snap.weekLabel || `${{snap.startDate}} ~ ${{snap.endDate}}`) : `${{snap.startDate}} 기준`)
        : '수급 데이터 대기중';

      document.getElementById('pageTitle').textContent = `수급 브리핑 · KOSPI / KOSDAQ 분리 해석`;
      document.getElementById('pageSubtitle').textContent = `키움 REST API (외국인·연기금·사모펀드 · 시총 3천억↑ · ETF 제외) · ${{periodTxt}}`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🧠 ${{currentFlowMode === 'WEEKLY' ? '주간 브리핑' : '일간 브리핑'}}</span>
        <span class="meta-pill">📅 ${{periodTxt}}</span>
        <span class="meta-pill">🕒 업데이트: ${{(FLOW_DATA && FLOW_DATA.updatedAt) || '-'}}</span>
        <span class="meta-pill clickable" style="background:#eff6ff; color:#1d4ed8; border-color:#bfdbfe;" onclick="selectFlowView(currentFlowMode)">🏦 수급 상세표 보기 →</span>
      `;

      if (!snap || !snap.investors) {{
        splitBox.innerHTML = `<div class="flow-empty-guide" style="grid-column:1/-1;"><h3>🏦 키움 수급 데이터가 아직 없습니다</h3><p>키움 수급 수집 후 이 메인 화면에 코스피·코스닥 분리 수급 해석과 양 시장 주요 15종목 섹터 자금 흐름이 자동으로 표시됩니다.</p></div>`;
        sectorPanel.innerHTML = '';
        top15Box.innerHTML = '';
        return;
      }}

      const mcapMap = (FLOW_DATA && FLOW_DATA.marketCaps) ? FLOW_DATA.marketCaps : {{}};
      const MIN_FLOW_MCAP = 3000;
      const unit = currentFlowMode === 'DAILY' ? '일' : '주';
      const allKeys = getFlowKeys(currentFlowMode);
      const curIdx = allKeys.indexOf(currentFlowKey);
      const invMeta = [
        {{ key: 'foreign', label: '외국인', short: '외인' }},
        {{ key: 'pension', label: '연기금', short: '연기금' }},
        {{ key: 'private', label: '사모펀드', short: '사모' }},
      ];
      const fmtEok = (v) => `${{v > 0 ? '+' : ''}}${{Math.round(v).toLocaleString('ko-KR')}}억`;
      const jumpAttr = (cd) => `data-live-code="${{cd}}" onclick="window.open('https://finance.naver.com/item/main.naver?code=${{cd}}','_blank')"`;
      const getMcapPct = (cd, amt) => {{
        const mc = Number(mcapMap[cd]);
        return (mc && mc > 0) ? ((Number(amt) || 0) / mc * 100.0) : null;
      }};
      const getStreak = (invKey, isBuy, code) => {{
        const sideKey = isBuy ? 'buy' : 'sell';
        let st = 0;
        if (curIdx >= 0) {{
          for (let i = curIdx; i < allKeys.length; i++) {{
            const s = bucket[allKeys[i]];
            const arr = (s && s.investors && s.investors[invKey]) ? (s.investors[invKey][sideKey] || []) : [];
            if (arr.some(x => x.code === code)) st += 1;
            else break;
          }}
        }}
        return Math.max(1, st);
      }};

      // 시장별 독립 분석 함수 (KOSPI / KOSDAQ 시총 규모 차이를 반영해 완전히 분리 분석)
      const analyzeMarket = (mkt) => {{
        const buyByCode = {{}};
        const sellByCode = {{}};
        const netByInv = {{}};
        const streakBuys = [];

        invMeta.forEach(im => {{
          const invObj = snap.investors[im.key] || {{}};
          const bRows = (invObj.buy || []).filter(r => r.market === mkt && Number(mcapMap[r.code]) > MIN_FLOW_MCAP);
          const sRows = (invObj.sell || []).filter(r => r.market === mkt && Number(mcapMap[r.code]) > MIN_FLOW_MCAP);
          const bSum = bRows.reduce((a, r) => a + (Number(r.netAmt) || 0), 0);
          const sSum = sRows.reduce((a, r) => a + (Number(r.netAmt) || 0), 0);
          netByInv[im.key] = {{ buy: bSum, sell: sSum, net: bSum + sSum }};

          bRows.forEach(r => {{
            const amt = Number(r.netAmt) || 0;
            if (!buyByCode[r.code]) {{
              buyByCode[r.code] = {{ code: r.code, name: r.name, market: mkt, sector: getStockSector(r.code), who: [], total: 0, maxStreak: 1, chgPct: r.chgPct }};
            }}
            if (buyByCode[r.code].chgPct === null || buyByCode[r.code].chgPct === undefined) {{
              buyByCode[r.code].chgPct = r.chgPct;
            }}
            buyByCode[r.code].who.push(im.short);
            buyByCode[r.code].total += amt;
            const st = getStreak(im.key, true, r.code);
            if (st > buyByCode[r.code].maxStreak) buyByCode[r.code].maxStreak = st;
            if (st >= 2) streakBuys.push({{ code: r.code, name: r.name, who: im.short, streak: st, amt }});
          }});

          sRows.forEach(r => {{
            const amt = Number(r.netAmt) || 0;
            if (!sellByCode[r.code]) {{
              sellByCode[r.code] = {{ code: r.code, name: r.name, market: mkt, sector: getStockSector(r.code), who: [], total: 0, maxStreak: 1 }};
            }}
            sellByCode[r.code].who.push(im.short);
            sellByCode[r.code].total += amt;
            const st = getStreak(im.key, false, r.code);
            if (st > sellByCode[r.code].maxStreak) sellByCode[r.code].maxStreak = st;
          }});
        }});

        const top15 = Object.values(buyByCode).sort((a, b) => b.total - a.total).slice(0, 15);
        const coBuys = Object.values(buyByCode).filter(x => x.who.length >= 2).sort((a, b) => (b.who.length - a.who.length) || (b.total - a.total));
        const topSells = Object.values(sellByCode).sort((a, b) => a.total - b.total).slice(0, 3);

        streakBuys.sort((a, b) => (b.streak - a.streak) || (b.amt - a.amt));
        const uniqStreaks = [];
        const seenSt = new Set();
        for (const x of streakBuys) {{
          if (seenSt.has(x.code)) continue;
          seenSt.add(x.code);
          uniqStreaks.push(x);
          if (uniqStreaks.length >= 3) break;
        }}

        const fundMatches = Object.values(buyByCode).map(x => {{
          const info = STOCK_LOOKUP[x.code];
          const oh = OP_HIST_STOCKS[x.code];
          const tags = [];
          if (info && info.passed) tags.push('★통과');
          if (oh && oh.lv >= 1) tags.push('분기OP▲');
          else if (info && info.hasEstUp) tags.push('이익▲');
          return tags.length ? {{ ...x, tags }} : null;
        }}).filter(Boolean).sort((a, b) => (b.who.length - a.who.length) || (b.total - a.total)).slice(0, 3);

        const nf = netByInv.foreign.net, np = netByInv.pension.net, npr = netByInv.private.net;
        const posCnt = [nf > 0, np > 0, npr > 0].filter(Boolean).length;
        const mktNote = mkt === 'KOSPI' ? '대형주 중심' : '중소형·성장주 중심';
        let badge = '⚖️ 주체 차별화', bCls = 'mix', lead = '';
        if (posCnt === 3) {{
          badge = '🔥 3주체 동반 매수'; bCls = 'bull';
          lead = `${{mkt}}(${{mktNote}})에서 외국인·연기금·사모펀드 모두 매수 우위입니다. 3주체 자금이 동시에 유입되는 강한 수급 국면으로 주도 섹터 추세 연장 가능성이 높습니다.`;
        }} else if (nf > 0 && np > 0) {{
          badge = '📈 외인·연기금 동반 유입'; bCls = 'bull';
          lead = `${{mkt}}에서 외국인(${{fmtEok(nf)}})과 연기금(${{fmtEok(np)}})이 함께 순매수 중입니다. 중기 펀더멘털 중심의 안정적 상승 흐름이 유리합니다.`;
        }} else if (nf < 0 && (np > 0 || npr > 0)) {{
          const whoD = [np > 0 ? '연기금' : '', npr > 0 ? '사모펀드' : ''].filter(Boolean).join('·');
          badge = '⚖️ 외인 매도 vs 기관 방어'; bCls = 'mix';
          lead = `${{mkt}}에서 외국인(${{fmtEok(nf)}}) 차익실현 물량을 ${{whoD}}이 받아내는 손바뀜 구간입니다. 기관 매집이 집중된 종목 중심의 선별 접근이 유리합니다.`;
        }} else if (nf > 0 && np <= 0 && npr <= 0) {{
          badge = '🌍 외국인 단독 주도'; bCls = 'mix';
          lead = `${{mkt}}에서 국내 기관은 차익실현 중이나 외국인(${{fmtEok(nf)}})이 단독으로 자금을 밀어 올리고 있습니다. 외인 집중 매수주 중심의 단기 탄력이 돋보입니다.`;
        }} else if (posCnt === 0) {{
          badge = '❄️ 3주체 동반 매도'; bCls = 'bear';
          lead = `${{mkt}}에서 3주체 모두 매도 우위입니다. 위험 회피·차익실현 구간이므로 연속 매집이나 실적 교집합 종목만 보수적으로 접근하는 편이 안전합니다.`;
        }} else {{
          badge = '⚖️ 종목별 차별화'; bCls = 'mix';
          lead = `${{mkt}}(${{mktNote}})에서 3주체 방향이 엇갈리는 종목 장세입니다. 동시 매수와 연속 매집이 확인되는 핵심주 중심으로 압축 대응이 유효합니다.`;
        }}

        return {{ mkt, netByInv, top15, coBuys, uniqStreaks, fundMatches, topSells, badge, bCls, lead }};
      }};

      const kp = analyzeMarket('KOSPI');
      const kq = analyzeMarket('KOSDAQ');

      // 1) 코스피 vs 코스닥 분리 수급 해석 카드 렌더링
      const renderMarketCard = (a) => {{
        const isKQ = a.mkt === 'KOSDAQ';
        const icon = isKQ ? '🚀' : '📊';
        const subLbl = isKQ ? '중소형·성장주 시장' : '대형주 시장';
        const pillHtml = invMeta.map(im => {{
          const v = a.netByInv[im.key].net;
          return `<span class="home-net-pill ${{v >= 0 ? 'up' : 'down'}}">${{im.label}} ${{fmtEok(v)}}</span>`;
        }}).join('');

        const coTxt = a.coBuys.length
          ? a.coBuys.slice(0, 3).map(x => `<span class="flow-ins-link" ${{jumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#dc2626;">${{fmtEok(x.total)}}</b>(${{x.who.join('+')}})`).join(', ')
          : (a.top15.slice(0, 3).map(x => `<span class="flow-ins-link" ${{jumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#dc2626;">${{fmtEok(x.total)}}</b>`).join(', ') || '없음');

        const stTxt = a.uniqStreaks.length
          ? a.uniqStreaks.map(x => `<span class="flow-ins-link" ${{jumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#b91c1c;">${{x.who}} ${{x.streak}}${{unit}}연속</b>(${{fmtEok(x.amt)}})`).join(', ')
          : `2${{unit}} 이상 연속 매집 종목 없음`;

        const fnTxt = a.fundMatches.length
          ? a.fundMatches.map(x => `<span class="flow-ins-link" ${{jumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <span style="color:#15803d; font-weight:700;">[${{x.tags.join('·')}}]</span> ${{fmtEok(x.total)}}`).join(', ')
          : '스크리너 통과·상향 직접 일치 종목 없음';

        const slTxt = a.topSells.length
          ? a.topSells.map(x => `<span class="flow-ins-link" ${{jumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#1d4ed8;">${{fmtEok(x.total)}}</b>(${{x.who.join('+')}}${{x.maxStreak >= 2 ? ` · ${{x.maxStreak}}${{unit}}연속` : ''}})`).join(', ')
          : '특이 매도 없음';

        return `<div class="home-mkt-card ${{isKQ ? 'kq' : ''}}">
          <div class="home-mkt-head">
            <div class="home-mkt-title">${{icon}} ${{a.mkt}} 수급 해석 <span style="font-size:11px; color:#64748b; font-weight:600;">(${{subLbl}})</span></div>
            <span class="flow-regime-badge ${{a.bCls}}">${{a.badge}}</span>
          </div>
          <div class="home-net-strip">${{pillHtml}}</div>
          <div class="home-mkt-lead">${{a.lead}}</div>
          <div class="home-mkt-bullets">
            <div><b style="color:#9a3412;">🏆 금액·동시매수:</b> ${{coTxt}}</div>
            <div><b style="color:#b91c1c;">🔥 연속 매집:</b> ${{stTxt}}</div>
            <div><b style="color:#15803d;">💎 실적+수급 일치:</b> ${{fnTxt}}</div>
            <div><b style="color:#1e40af;">⚠️ 매도 경계:</b> ${{slTxt}}</div>
          </div>
          <div class="home-mkt-foot">
            <button class="rep-btn scr" onclick="openFlowMarketDetail('${{a.mkt}}')">${{a.mkt}} 수급 상세표 보기 →</button>
          </div>
        </div>`;
      }};
      splitBox.innerHTML = renderMarketCard(kp) + renderMarketCard(kq);

      // 2) 양 시장 주요 15종목(KOSPI 15 + KOSDAQ 15 = 30종목) 같은 선상 섹터 자금 흐름 해석
      const secAgg = {{}};
      const addTop15 = (list, mkt) => {{
        list.forEach(item => {{
          const sec = item.sector || '기타';
          if (!secAgg[sec]) secAgg[sec] = {{ sector: sec, kpCnt: 0, kqCnt: 0, kpAmt: 0, kqAmt: 0, totalCnt: 0, totalAmt: 0, items: [] }};
          if (mkt === 'KOSPI') {{ secAgg[sec].kpCnt += 1; secAgg[sec].kpAmt += item.total; }}
          else {{ secAgg[sec].kqCnt += 1; secAgg[sec].kqAmt += item.total; }}
          secAgg[sec].totalCnt += 1;
          secAgg[sec].totalAmt += item.total;
          secAgg[sec].items.push(item);
        }});
      }};
      addTop15(kp.top15, 'KOSPI');
      addTop15(kq.top15, 'KOSDAQ');

      const secList = Object.values(secAgg).sort((a, b) => (b.totalCnt - a.totalCnt) || ((b.kpCnt > 0 && b.kqCnt > 0 ? 1 : 0) - (a.kpCnt > 0 && a.kqCnt > 0 ? 1 : 0)) || (b.totalAmt - a.totalAmt));
      const bothMarketSecs = secList.filter(s => s.sector !== '기타' && s.kpCnt > 0 && s.kqCnt > 0);
      const kpOnlySecs = secList.filter(s => s.sector !== '기타' && s.kpCnt >= 2 && s.kqCnt === 0);
      const kqOnlySecs = secList.filter(s => s.sector !== '기타' && s.kqCnt >= 2 && s.kpCnt === 0);

      let secStoryParts = [];
      if (bothMarketSecs.length) {{
        const bNames = bothMarketSecs.slice(0, 3).map(s => `<b>${{escapeHtml(s.sector)}}</b>(총 ${{s.totalCnt}}종목: 코스피 ${{s.kpCnt}}·코스닥 ${{s.kqCnt}})`).join(', ');
        secStoryParts.push(`📌 <b>양 시장 동반 자금 집중 섹터:</b> ${{bNames}} — 대형주와 중소형 성장주에 동시에 기관 자금이 몰리며 시장 전체의 핵심 주도 섹터로 부각되고 있습니다.`);
      }} else if (secList.length) {{
        const topS = secList[0];
        secStoryParts.push(`📌 <b>최다 유입 섹터:</b> <b>${{escapeHtml(topS.sector)}}</b>(${{topS.totalCnt}}종목, ${{fmtEok(topS.totalAmt)}}) 중심으로 자금이 모였습니다.`);
      }}
      const diffParts = [];
      if (kpOnlySecs.length) diffParts.push(`코스피는 <b>${{kpOnlySecs.slice(0, 2).map(s => escapeHtml(s.sector)).join('·')}}</b>`);
      if (kqOnlySecs.length) diffParts.push(`코스닥은 <b>${{kqOnlySecs.slice(0, 2).map(s => escapeHtml(s.sector)).join('·')}}</b>`);
      if (diffParts.length) {{
        secStoryParts.push(`🧭 <b>시장별 차별화:</b> ${{diffParts.join(', ')}} 쪽으로 각 시장 특화 자금이 유입되었습니다.`);
      }}

      const maxCnt = Math.max(1, ...secList.map(s => s.totalCnt));
      const barsHtml = secList.slice(0, 8).map(s => {{
        const kpW = (s.kpCnt / maxCnt * 100).toFixed(1);
        const kqW = (s.kqCnt / maxCnt * 100).toFixed(1);
        const isBoth = (s.kpCnt > 0 && s.kqCnt > 0 && s.sector !== '기타');
        const stockLinks = s.items.slice(0, 6).map(it => {{
          const mkTag = it.market === 'KOSPI' ? '<span style="color:#1d4ed8; font-weight:800;">P</span>' : '<span style="color:#047857; font-weight:800;">Q</span>';
          return `<span class="flow-ins-link" ${{jumpAttr(it.code)}}>${{escapeHtml(it.name)}}</span>(${{mkTag}} ${{Math.round(it.total).toLocaleString('ko-KR')}}억)`;
        }}).join(' · ');
        return `<div class="home-sec-row">
          <div class="home-sec-name">
            <span>${{escapeHtml(s.sector)}}</span>
            ${{isBoth ? '<span class="home-both-badge">양시장 동반</span>' : ''}}
          </div>
          <div class="home-sec-bar-wrap">
            <div class="home-sec-track" title="코스피 ${{s.kpCnt}}종목 / 코스닥 ${{s.kqCnt}}종목">
              <div class="home-sec-fill-kp" style="width:${{kpW}}%"></div>
              <div class="home-sec-fill-kq" style="width:${{kqW}}%"></div>
            </div>
            <div class="home-sec-stocks">${{stockLinks}}</div>
          </div>
          <div class="home-sec-stat">
            <div>${{s.totalCnt}}종목 <span style="font-size:10.5px; color:#64748b; font-weight:600;">(P${{s.kpCnt}}·Q${{s.kqCnt}})</span></div>
            <div style="font-size:11px; color:#b91c1c;">${{fmtEok(s.totalAmt)}}</div>
          </div>
        </div>`;
      }}).join('');

      sectorPanel.innerHTML = `
        <div class="home-sec-card">
          <div class="home-sec-head">
            <div class="home-sec-title">🧭 양 시장 주요 15종목 동등 비교 (KOSPI 15 + KOSDAQ 15 = 총 ${{kp.top15.length + kq.top15.length}}종목) · 섹터 자금 쏠림 해석</div>
              <span style="display:inline-block; width:9px; height:9px; border-radius:2px; background:#10b981; margin:0 3px 0 8px;"></span>KOSDAQ
            </span>
          </div>
          <div class="home-sec-summary">${{secStoryParts.join('<br/>')}}</div>
          <div class="home-sec-bars">${{barsHtml}}</div>
        </div>
      `;

      // 3) 좌: KOSPI 주요 15종목 | 우: KOSDAQ 주요 15종목 나란히 비교표
      const chgColLbl = currentFlowMode === 'WEEKLY' ? '주간등락' : '일간등락';
      const renderTop15Card = (a) => {{
        const isKQ = a.mkt === 'KOSDAQ';
        const rowsHtml = a.top15.map((r, idx) => {{
          const mp = getMcapPct(r.code, r.total);
          const mpStr = (mp !== null) ? `${{mp > 0 ? '+' : ''}}${{mp.toFixed(2)}}%` : '-';
          const mpCls = (mp !== null && Math.abs(mp) >= 1.0) ? 'flow-mcap-hi-up' : 'flow-amt-up';
          const hasChg = (r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct)));
          const chgNum = hasChg ? Number(r.chgPct) : null;
          const chgStr = hasChg ? `${{chgNum > 0 ? '+' : ''}}${{chgNum.toFixed(1)}}%` : '-';
          const chgCls = hasChg ? (chgNum > 0 ? 'pct-up' : (chgNum < 0 ? 'pct-down' : '')) : '';
          const info = STOCK_LOOKUP[r.code];
          const passStar = (info && info.passed) ? `<span style="color:#15803d; font-weight:800; margin-left:2px;">★</span>` : '';
          const coTag = r.who.length >= 2 ? `<span class="flow-co-tag">${{r.who.join('+')}}</span>` : `<span style="font-size:10.5px; color:#64748b; margin-left:3px;">${{r.who[0]}}</span>`;
          const stTag = r.maxStreak >= 2 ? `<span class="flow-streak-mid buy" style="margin-left:3px;">${{r.maxStreak}}${{unit}}</span>` : '';
          return `<tr>
            <td>${{idx + 1}}</td>
            <td><span class="flow-ins-link" ${{jumpAttr(r.code)}}>${{escapeHtml(r.name)}}</span>${{passStar}}${{stTag}}</td>
            <td style="text-align:left; color:#475569; font-weight:600; font-size:11px;">${{escapeHtml(r.sector)}}</td>
            <td class="flow-amt-up">${{fmtEok(r.total)}}</td>
            <td><span class="${{mpCls}}">${{mpStr}}</span></td>
            <td class="${{chgCls}}" style="font-weight:${{hasChg && Math.abs(chgNum) >= 5 ? '800' : '600'}};">${{chgStr}}</td>
            <td style="text-align:center;">${{coTag}}</td>
          </tr>`;
        }}).join('');
        return `<div class="flow-card">
          <div class="flow-card-head" style="border-top:3px solid ${{isKQ ? 'var(--kosdaq)' : 'var(--kospi)'}};">
            <div class="flow-card-title">${{isKQ ? '🚀' : '📊'}} ${{a.mkt}} 3주체 합산 순매수 주요 15종목</div>
            <span style="font-size:11px; color:#64748b; font-weight:700;">시총 3천억↑ · ETF 제외</span>
          </div>
          <div class="flow-tbl-scroll">
          <table class="flow-mini-tbl">
            <thead><tr><th>#</th><th>종목명</th><th style="text-align:left;">섹터</th><th>합산(억)</th><th>시총대비</th><th>${{chgColLbl}}</th><th style="text-align:center;">매수주체</th></tr></thead>
            <tbody>${{rowsHtml || '<tr><td colspan="7" style="text-align:center; padding:16px; color:#94a3b8;">데이터 없음</td></tr>'}}</tbody>
          </table>
          </div>
        </div>`;
      }};
      top15Box.innerHTML = renderTop15Card(kp) + renderTop15Card(kq);
      bindTooltips();
    }}

    function onFlowPeriodChange() {{
      currentFlowKey = document.getElementById('flowPeriodSelect').value || '';
      currentFlowKeyByMode[currentFlowMode] = currentFlowKey;
      const hs = document.getElementById('homePeriodSelect');
      if (hs) hs.value = currentFlowKey;
      updateFlowPeriodNavButtons();
      renderFlowView();
      pushNavHistory();
    }}

    function selectFlowView(mode = 'DAILY', subTab = 'ALL') {{
      closeMobileNav();
      currentViewMode = 'FLOW';
      currentFlowMode = (mode === 'WEEKLY') ? 'WEEKLY' : 'DAILY';
      currentFlowSubTab = (currentFlowMode === 'DAILY' && subTab === 'PRIVATE_TOP50') ? 'PRIVATE_TOP50' : 'ALL';
      setScreenerVisibility(false);
      const bDaily = document.getElementById('btnFlowDaily');
      const bPe50 = document.getElementById('btnFlowPrivateTop50');
      const bWeekly = document.getElementById('btnFlowWeekly');
      if (bDaily) bDaily.classList.toggle('active', currentFlowMode === 'DAILY' && currentFlowSubTab !== 'PRIVATE_TOP50');
      if (bPe50) bPe50.classList.toggle('active', currentFlowMode === 'DAILY' && currentFlowSubTab === 'PRIVATE_TOP50');
      if (bWeekly) bWeekly.classList.toggle('active', currentFlowMode === 'WEEKLY');
      const sideSel = document.getElementById('flowSideSelect');
      const sortSel = document.getElementById('flowSortSelect');
      const isPe = (currentFlowSubTab === 'PRIVATE_TOP50');
      if (sideSel) sideSel.style.display = isPe ? 'none' : '';
      if (sortSel) sortSel.style.display = isPe ? 'none' : '';
      refreshFlowPeriodSelect();
      renderSidebar();
      renderFlowView();
      pushNavHistory();
    }}

    function setPrivateWindow(n) {{
      currentPrivateWindow = [1, 3, 5].includes(Number(n)) ? Number(n) : 1;
      renderFlowView();
      pushNavHistory();
    }}

    function setPrivateRankFilter(f) {{
      currentPrivateRankFilter = f || 'ALL';
      renderFlowView();
    }}

    function setPrivateSort(s) {{
      currentPrivateSort = s || 'mcapPct';
      renderFlowView();
    }}

    function getPrivateAnnualHistory(winN = 1) {{
      const dates = (FLOW_DATA && FLOW_DATA.dates) ? FLOW_DATA.dates : [];
      const cacheKey = `${{dates.length}}_${{winN}}`;
      if (_privateAnnualCacheMap[cacheKey]) {{
        return _privateAnnualCacheMap[cacheKey];
      }}
      const byDate = (FLOW_DATA && FLOW_DATA.byDate) ? FLOW_DATA.byDate : {{}};
      const mcapMap = (FLOW_DATA && FLOW_DATA.marketCaps) ? FLOW_DATA.marketCaps : {{}};
      const hist = {{}};

      if (winN <= 1) {{
        dates.forEach((dt, idx) => {{
          const snap = byDate[dt];
          const buys = (snap && snap.investors && snap.investors.private && snap.investors.private.buy) ? snap.investors.private.buy : [];
          buys.forEach(r => {{
            const cd = r.code;
            const amt = Number(r.netAmt) || 0;
            if (!cd || amt <= 0) return;
            const mc = Number(mcapMap[cd]) || 0;
            const pct = mc > 0 ? (amt / mc * 100.0) : null;
            if (!hist[cd]) hist[cd] = [];
            hist[cd].push({{ date: dt, startDate: dt, idx, amt: Math.round(amt * 10) / 10, pct }});
          }});
        }});
        Object.keys(hist).forEach(cd => {{
          hist[cd].sort((a, b) => (b.amt - a.amt) || String(b.date).localeCompare(String(a.date)));
        }});
      }} else {{
        // 종목별 일자 인덱스 -> 사모 순매수(+)/순매도(-) 맵 구성
        const byCodeIdx = {{}};
        dates.forEach((dt, idx) => {{
          const snap = byDate[dt];
          const pObj = (snap && snap.investors && snap.investors.private) ? snap.investors.private : null;
          if (!pObj) return;
          (pObj.buy || []).forEach(r => {{
            const cd = r.code; const a = Number(r.netAmt) || 0;
            if (!cd || a === 0) return;
            if (!byCodeIdx[cd]) byCodeIdx[cd] = {{}};
            byCodeIdx[cd][idx] = (byCodeIdx[cd][idx] || 0) + a;
          }});
          (pObj.sell || []).forEach(r => {{
            const cd = r.code; const a = Number(r.netAmt) || 0;
            if (!cd || a === 0) return;
            if (!byCodeIdx[cd]) byCodeIdx[cd] = {{}};
            byCodeIdx[cd][idx] = (byCodeIdx[cd][idx] || 0) + a;
          }});
        }});

        const maxEndIdx = dates.length - winN;
        Object.keys(byCodeIdx).forEach(cd => {{
          const dayMap = byCodeIdx[cd];
          const activeIdxs = Object.keys(dayMap).map(Number);
          const candSet = new Set();
          activeIdxs.forEach(di => {{
            for (let off = 0; off < winN; off++) {{
              const ei = di - off;
              if (ei >= 0 && ei <= maxEndIdx) candSet.add(ei);
            }}
          }});
          const mc = Number(mcapMap[cd]) || 0;
          const wins = [];
          candSet.forEach(ei => {{
            let sum = 0;
            for (let k = 0; k < winN; k++) {{
              sum += (dayMap[ei + k] || 0);
            }}
            sum = Math.round(sum * 10) / 10;
            if (sum > 0) {{
              wins.push({{
                date: dates[ei],
                startDate: dates[ei + winN - 1],
                idx: ei,
                amt: sum,
                pct: mc > 0 ? (sum / mc * 100.0) : null,
              }});
            }}
          }});
          wins.sort((a, b) => (b.amt - a.amt) || String(b.date).localeCompare(String(a.date)));
          if (wins.length) hist[cd] = wins;
        }});
      }}

      _privateAnnualCacheMap[cacheKey] = hist;
      return hist;
    }}

    function computeDistinctAnnualRank(allWins, targetDate, targetIdx, winN) {{
      if (!allWins || !allWins.length) return {{ rank: 1, total: 1, topList: [] }};
      if (winN <= 1) {{
        const rkIdx = allWins.findIndex(h => h.date === targetDate);
        return {{
          rank: rkIdx >= 0 ? (rkIdx + 1) : 1,
          total: Math.max(1, allWins.length),
          topList: allWins.slice(0, 5),
        }};
      }}
      // N일 누적 구간 겹침 중복 제거(비최대 억제): 같은 매집 파동이 N번 중복 카운트되지 않도록 정밀 순위 산출
      const curWin = allWins.find(h => h.date === targetDate);
      const distinct = [];
      for (const w of allWins) {{
        // 조회 중인 현재 구간과 겹치는 다른 구간은 비교 대상에서 제외
        if (w.date !== targetDate && targetIdx >= 0 && Math.abs(w.idx - targetIdx) < winN) continue;
        if (distinct.some(k => Math.abs(k.idx - w.idx) < winN)) continue;
        distinct.push(w);
      }}
      if (curWin && !distinct.some(k => k.date === targetDate)) {{
        distinct.push(curWin);
      }}
      distinct.sort((a, b) => (b.amt - a.amt) || String(b.date).localeCompare(String(a.date)));
      const rkIdx = distinct.findIndex(h => h.date === targetDate);
      return {{
        rank: rkIdx >= 0 ? (rkIdx + 1) : 1,
        total: Math.max(1, distinct.length),
        topList: distinct.slice(0, 5),
      }};
    }}

    function renderPrivateTop50View(snap, periodTxt) {{
      const insightBox = document.getElementById('flowInsightBox');
      const overlapBox = document.getElementById('flowOverlapBox');
      const grid = document.getElementById('flowGrid');
      const mcapMap = (FLOW_DATA && FLOW_DATA.marketCaps) ? FLOW_DATA.marketCaps : {{}};
      const allDates = (FLOW_DATA && FLOW_DATA.dates) ? FLOW_DATA.dates : [];
      const curIdx = allDates.indexOf(currentFlowKey);
      const q = (document.getElementById('flowSearchInput').value || '').trim().toLowerCase();
      const mktF = currentFlowMarket;
      const winN = [1, 3, 5].includes(currentPrivateWindow) ? currentPrivateWindow : 1;
      const winDates = (curIdx >= 0) ? allDates.slice(curIdx, curIdx + winN) : (currentFlowKey ? [currentFlowKey] : []);
      const effWinN = Math.max(1, winDates.length);
      const winRangeTxt = effWinN > 1
        ? `${{winDates[winDates.length - 1]}} ~ ${{winDates[0]}} (${{effWinN}}영업일 누적)`
        : `${{winDates[0] || periodTxt}} 기준 (1일간)`;

      const mktTitleTag = mktF ? ` · ${{mktF}}` : ' · KOSPI+KOSDAQ';
      document.getElementById('pageTitle').textContent = `사모 시총대비 수급 (${{winN}}일간)` + mktTitleTag;
      document.getElementById('pageSubtitle').textContent = `키움 REST API · 사모펀드 ${{winN}}영업일 누적 순매수 · 시총 2,000억 이상 · 시총대비 %순 TOP 50 · 최근 1년(${{allDates.length}}영업일) 순위 · ${{winRangeTxt}}`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">💼 사모펀드 단독 · ${{winN}}일간 누적 · 시총 2,000억↑</span>
        <span class="meta-pill">📅 ${{winRangeTxt}}</span>
        <span class="meta-pill">📊 1년 비교 모수: ${{allDates.length}}영업일${{(FLOW_DATA && FLOW_DATA.hasFullArchive) ? ' (전체 로딩중...)' : ''}}</span>
        <span class="meta-pill">🕒 업데이트: ${{(snap && snap.updatedAt) || (FLOW_DATA && FLOW_DATA.updatedAt) || '-'}}</span>
      `;

      if (insightBox) insightBox.innerHTML = '';
      if (overlapBox) overlapBox.innerHTML = '';
      grid.style.display = 'block';

      const annHist = getPrivateAnnualHistory(effWinN);

      // 선택 구간(winDates) 내 사모펀드 누적 순매수 + 외인/연기금 동시매수 집계
      const aggMap = {{}};
      const fNetMap = {{}};
      const pNetMap = {{}};
      winDates.forEach((dt, wi) => {{
        const s = FLOW_DATA.byDate[dt];
        if (!s || !s.investors) return;
        const pObj = s.investors.private || {{}};
        (pObj.buy || []).forEach(r => {{
          const cd = r.code; const a = Number(r.netAmt) || 0;
          if (!cd) return;
          if (!aggMap[cd]) {{
            aggMap[cd] = {{ code: cd, name: r.name, market: r.market, amt: 0, buyDays: 0, chgList: [], latestChg: null }};
          }}
          aggMap[cd].amt += a;
          if (a > 0) aggMap[cd].buyDays += 1;
          if (r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct))) {{
            if (wi === 0 && aggMap[cd].latestChg === null) aggMap[cd].latestChg = Number(r.chgPct);
            aggMap[cd].chgList.push({{ wi, v: Number(r.chgPct) }});
          }}
        }});
        (pObj.sell || []).forEach(r => {{
          const cd = r.code; const a = Number(r.netAmt) || 0;
          if (!cd) return;
          if (!aggMap[cd]) {{
            aggMap[cd] = {{ code: cd, name: r.name, market: r.market, amt: 0, buyDays: 0, chgList: [], latestChg: null }};
          }}
          aggMap[cd].amt += a;
          if (r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct))) {{
            if (wi === 0 && aggMap[cd].latestChg === null) aggMap[cd].latestChg = Number(r.chgPct);
            aggMap[cd].chgList.push({{ wi, v: Number(r.chgPct) }});
          }}
        }});
        const fObj = s.investors.foreign || {{}};
        [...(fObj.buy || []), ...(fObj.sell || [])].forEach(r => {{
          if (r.code) {{
            fNetMap[r.code] = (fNetMap[r.code] || 0) + (Number(r.netAmt) || 0);
            if (aggMap[r.code] && r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct))) {{
              if (wi === 0 && aggMap[r.code].latestChg === null) aggMap[r.code].latestChg = Number(r.chgPct);
              aggMap[r.code].chgList.push({{ wi, v: Number(r.chgPct) }});
            }}
          }}
        }});
        const penObj = s.investors.pension || {{}};
        [...(penObj.buy || []), ...(penObj.sell || [])].forEach(r => {{
          if (r.code) {{
            pNetMap[r.code] = (pNetMap[r.code] || 0) + (Number(r.netAmt) || 0);
            if (aggMap[r.code] && r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct))) {{
              if (wi === 0 && aggMap[r.code].latestChg === null) aggMap[r.code].latestChg = Number(r.chgPct);
              aggMap[r.code].chgList.push({{ wi, v: Number(r.chgPct) }});
            }}
          }}
        }});
      }});

      // 실제 일별 종가(FLOW_DATA.closeDates / dailyCloses) 기반 정확한 구간 누적등락률 계산
      const closeDates = (FLOW_DATA && Array.isArray(FLOW_DATA.closeDates)) ? FLOW_DATA.closeDates : [];
      const dailyCloses = (FLOW_DATA && FLOW_DATA.dailyCloses) ? FLOW_DATA.dailyCloses : {{}};
      const calcExactWindowReturn = (cd, wDates) => {{
        if (!cd || !wDates || !wDates.length || !closeDates.length) return null;
        const arr = dailyCloses[cd];
        if (!Array.isArray(arr) || !arr.length) return null;
        const endD = wDates[0];
        const startD = wDates[wDates.length - 1];
        let endClose = null;
        let baseClose = null;
        for (let i = 0; i < closeDates.length; i++) {{
          const d = closeDates[i];
          const v = arr[i];
          if (v === null || v === undefined || !(v > 0)) continue;
          if (endClose === null && d <= endD && d >= startD) {{
            endClose = Number(v);
          }}
          if (d < startD) {{
            baseClose = Number(v);
            break;
          }}
        }}
        if (endClose !== null && baseClose !== null && baseClose > 0) {{
          return Math.round(((endClose - baseClose) / baseClose) * 10000) / 100;
        }}
        return null;
      }};

      const calcStreak = (cd) => {{
        let st = 0;
        if (curIdx >= 0) {{
          for (let i = curIdx; i < allDates.length; i++) {{
            const s = FLOW_DATA.byDate[allDates[i]];
            const arr = (s && s.investors && s.investors.private) ? (s.investors.private.buy || []) : [];
            if (arr.some(x => x.code === cd)) st += 1;
            else break;
          }}
        }}
        return st;
      }};

      let rows = Object.values(aggMap).map(r => {{
        const mc = Number(mcapMap[r.code]) || 0;
        const amt = Math.round(r.amt * 10) / 10;
        if (mc < 2000 || amt <= 0) return null;
        if (mktF && r.market !== mktF) return null;
        if (q && !(String(r.name || '').toLowerCase().includes(q) || String(r.code || '').includes(q))) return null;
        const mcapPct = amt / mc * 100.0;
        const rkObj = computeDistinctAnnualRank(annHist[r.code] || [], currentFlowKey, curIdx, effWinN);
        const co = [];
        if ((fNetMap[r.code] || 0) > 0) co.push('외인');
        if ((pNetMap[r.code] || 0) > 0) co.push('연기금');

        // 등락률: 실제 일별 종가(기준 직전영업일 종가 -> 구간 종료일 종가) 우선 계산, 과거 미보관일만 등장일 복리 보조
        let dispChg = calcExactWindowReturn(r.code, winDates);
        if (dispChg === null) {{
          if (effWinN === 1) {{
            dispChg = r.latestChg;
          }} else if (r.chgList.length > 0) {{
            const byWi = {{}};
            r.chgList.forEach(x => {{ if (byWi[x.wi] === undefined) byWi[x.wi] = x.v; }});
            const mult = Object.values(byWi).reduce((acc, v) => acc * (1 + v / 100.0), 1.0);
            dispChg = Math.round((mult - 1.0) * 10000) / 100;
          }}
        }}

        return {{
          ...r,
          mcap: mc,
          amt,
          mcapPct,
          chgPct: dispChg,
          annualRank: rkObj.rank,
          annualTotal: rkObj.total,
          topList: rkObj.topList,
          streak: calcStreak(r.code),
          co,
          sector: getStockSector(r.code),
        }};
      }}).filter(Boolean);

      // 먼저 시총대비 %순 상위 50개 선별
      rows.sort((a, b) => (b.mcapPct - a.mcapPct) || (b.amt - a.amt));
      const top50All = rows.slice(0, 50);

      const r1Cnt = top50All.filter(x => x.annualRank === 1).length;
      const r3Cnt = top50All.filter(x => x.annualRank <= 3).length;
      const sumAmt = top50All.reduce((acc, x) => acc + x.amt, 0);

      let disp = top50All;
      if (currentPrivateRankFilter === 'R1') disp = top50All.filter(x => x.annualRank === 1);
      else if (currentPrivateRankFilter === 'R3') disp = top50All.filter(x => x.annualRank <= 3);

      disp = [...disp];
      if (currentPrivateSort === 'rank') {{
        disp.sort((a, b) => (a.annualRank - b.annualRank) || (b.mcapPct - a.mcapPct));
      }} else if (currentPrivateSort === 'amt') {{
        disp.sort((a, b) => (b.amt - a.amt) || (b.mcapPct - a.mcapPct));
      }} else if (currentPrivateSort === 'chgPct') {{
        const cv = (x) => (x.chgPct !== null && x.chgPct !== undefined && !isNaN(Number(x.chgPct))) ? Number(x.chgPct) : -999;
        disp.sort((a, b) => (cv(b) - cv(a)) || (b.mcapPct - a.mcapPct));
      }} else if (currentPrivateSort === 'streak') {{
        disp.sort((a, b) => (b.buyDays - a.buyDays) || (b.streak - a.streak) || (b.mcapPct - a.mcapPct));
      }} else {{
        disp.sort((a, b) => (b.mcapPct - a.mcapPct) || (b.amt - a.amt));
      }}

      const pctHiThresh = effWinN >= 5 ? 0.80 : (effWinN >= 3 ? 0.50 : 0.30);
      const rowsHtml = disp.map((r, idx) => {{
        const info = STOCK_LOOKUP[r.code];
        const passStar = (info && info.passed) ? `<span style="color:#15803d; font-weight:800; margin-left:3px;" title="스크리너 메인 통과">★</span>` : '';
        const estUp = (info && info.hasEstUp) ? `<span style="color:#dc2626; font-weight:800; font-size:10px; margin-left:2px;" title="예상이익 상향">▲</span>` : '';
        const mktTag = `<span class="flow-mkt-tag ${{r.market === 'KOSDAQ' ? 'kq' : 'kp'}}">${{r.market === 'KOSDAQ' ? 'KQ' : 'KP'}}</span>`;
        const pctHtml = r.mcapPct >= pctHiThresh
          ? `<span class="pe-mcap-pct-hi">+${{r.mcapPct.toFixed(2)}}%</span>`
          : `<span style="color:#dc2626; font-weight:800;">+${{r.mcapPct.toFixed(2)}}%</span>`;

        let rkCls = 'rn', rkLbl = `연간 ${{r.annualRank}}위`;
        if (r.annualRank === 1) {{ rkCls = 'r1'; rkLbl = '🏆 연간 1위 (최대)'; }}
        else if (r.annualRank <= 3) {{ rkCls = 'r3'; rkLbl = `🔥 연간 ${{r.annualRank}}위`; }}
        else if (r.annualRank <= 5) {{ rkCls = 'r5'; rkLbl = `연간 ${{r.annualRank}}위`; }}

        const top5Lines = r.topList.map((h, hi) => {{
          const mark = h.date === currentFlowKey ? (effWinN > 1 ? ' ◀ 조회구간' : ' ◀ 조회일') : '';
          const dtStr = (effWinN > 1 && h.startDate && h.startDate !== h.date) ? `${{h.startDate}}~${{h.date.slice(5)}}` : h.date;
          const pTxt = (h.pct !== null && !isNaN(h.pct)) ? ` (시총 +${{h.pct.toFixed(2)}}%)` : '';
          return `${{hi + 1}}위. ${{dtStr}}: +${{h.amt.toFixed(1)}}억${{pTxt}}${{mark}}`;
        }});
        const tipTxt = `[${{r.name}}] 최근 1년(${{allDates.length}}영업일) 사모펀드 ${{effWinN}}일간 누적 순매수 TOP5 (총 ${{r.annualTotal}}구간)\\n${{top5Lines.join('\\n')}}`;

        const hasChg = r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct));
        const chgNum = hasChg ? Number(r.chgPct) : null;
        const chgCls = hasChg ? (chgNum > 0 ? 'pct-up' : (chgNum < 0 ? 'pct-down' : '')) : '';
        const chgTxt = hasChg ? `${{chgNum > 0 ? '+' : ''}}${{chgNum.toFixed(2)}}%` : '-';
        let stHtml = '';
        if (effWinN === 1) {{
          stHtml = r.streak >= 2
            ? `<span class="flow-streak-mid buy">${{r.streak}}일 연속</span>`
            : `<span style="color:#64748b;">1일</span>`;
        }} else {{
          const dTag = r.buyDays >= effWinN
            ? `<span class="flow-streak-mid buy">${{r.buyDays}}/${{effWinN}}일 매수</span>`
            : `<span style="color:#334155; font-weight:700;">${{r.buyDays}}/${{effWinN}}일</span>`;
          const sTag = r.streak >= 2 ? ` <span style="font-size:10px; color:#dc2626; font-weight:700;">(${{r.streak}}연속)</span>` : '';
          stHtml = dTag + sTag;
        }}
        const coHtml = r.co.length
          ? `<span class="flow-co-tag">+${{r.co.join('+')}}</span>`
          : `<span style="color:#cbd5e1;">-</span>`;

        return `<tr class="${{r.annualRank === 1 ? 'pe-row-r1' : ''}}">
          <td class="ctr" style="color:#64748b; font-weight:800;">${{idx + 1}}</td>
          <td class="lft">
            <a class="rep-sheet-link" data-live-code="${{r.code}}" href="https://finance.naver.com/item/main.naver?code=${{r.code}}" target="_blank" style="text-decoration:none;">${{escapeHtml(r.name)}}</a>${{mktTag}}${{passStar}}${{estUp}}
          </td>
          <td class="lft" style="color:#475569; font-size:11.5px;">${{escapeHtml(r.sector || '-')}}</td>
          <td>${{pctHtml}}</td>
          <td class="flow-amt-up">+${{r.amt.toFixed(1)}}억</td>
          <td style="color:#475569;">${{Math.round(r.mcap).toLocaleString('ko-KR')}}억</td>
          <td class="ctr">
            <span class="pe-rank-badge ${{rkCls}}" data-tip="${{escapeHtml(tipTxt)}}">${{rkLbl}}</span>
            <span style="font-size:10.5px; color:#94a3b8; margin-left:3px;">/${{r.annualTotal}}${{effWinN > 1 ? '구간' : '회'}}</span>
          </td>
          <td class="ctr">${{stHtml}}</td>
          <td class="${{chgCls}}" style="font-weight:${{hasChg && Math.abs(chgNum) >= 5 ? '800' : '600'}};">${{chgTxt}}</td>
          <td class="ctr">${{coHtml}}</td>
        </tr>`;
      }}).join('');

      grid.innerHTML = `
        <div class="pe-top50-card">
          <div class="pe-top50-head">
            <div class="pe-top50-title">
              <span>💼 사모펀드 ${{winN}}일간 누적 순매수 · 시총대비 % TOP 50</span>
              <div class="flow-mode-group" style="margin-left:4px;">
                <button class="flow-mode-btn ${{winN === 1 ? 'active' : ''}}" onclick="setPrivateWindow(1)">1일간</button>
                <button class="flow-mode-btn ${{winN === 3 ? 'active' : ''}}" onclick="setPrivateWindow(3)">3일간</button>
                <button class="flow-mode-btn ${{winN === 5 ? 'active' : ''}}" onclick="setPrivateWindow(5)">5일간</button>
              </div>
              <span style="font-size:11.5px; color:#64748b; font-weight:700;">${{winRangeTxt}} · 시총 2,000억↑ · ${{top50All.length}}종목 · 합계 +${{Math.round(sumAmt).toLocaleString('ko-KR')}}억</span>
            </div>
            <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
              <div class="pe-filter-pills">
                <button class="pe-pill-btn ${{currentPrivateRankFilter === 'ALL' ? 'active' : ''}}" onclick="setPrivateRankFilter('ALL')">전체 (${{top50All.length}})</button>
                <button class="pe-pill-btn ${{currentPrivateRankFilter === 'R1' ? 'active' : ''}}" onclick="setPrivateRankFilter('R1')">🏆 연간 1위 (${{r1Cnt}})</button>
                <button class="pe-pill-btn ${{currentPrivateRankFilter === 'R3' ? 'active' : ''}}" onclick="setPrivateRankFilter('R3')">🔥 연간 TOP3 (${{r3Cnt}})</button>
                <button class="pe-pill-btn" style="background:#fffbeb; color:#b45309; border-color:#fcd34d;" onclick="addCurrentViewToWatchlist(true)" title="현재 표시된 종목을 영웅문 관심종목 바구니에 한 번에 담기">⭐ 영웅문 담기</button>
              </div>
              <select class="select-box" style="font-weight:700; font-size:11.5px;" onchange="setPrivateSort(this.value)">
                <option value="mcapPct" ${{currentPrivateSort === 'mcapPct' ? 'selected' : ''}}>정렬: 시총대비 %순</option>
                <option value="rank" ${{currentPrivateSort === 'rank' ? 'selected' : ''}}>정렬: 연간 순위순 (1위 우선)</option>
                <option value="amt" ${{currentPrivateSort === 'amt' ? 'selected' : ''}}>정렬: 순매수 금액순</option>
                <option value="chgPct" ${{currentPrivateSort === 'chgPct' ? 'selected' : ''}}>정렬: 등락률순</option>
                <option value="streak" ${{currentPrivateSort === 'streak' ? 'selected' : ''}}>정렬: ${{effWinN > 1 ? '매수일수·연속순' : '연속 등장순'}}</option>
              </select>
            </div>
          </div>
          <div class="pe-tbl-wrap">
            <table class="pe-tbl">
              <thead>
                <tr>
                  <th class="ctr" style="width:40px;">#</th>
                  <th class="lft">종목명</th>
                  <th class="lft">섹터</th>
                  <th>시총대비 (%)</th>
                  <th>사모 ${{winN}}일 순매수</th>
                  <th>시가총액</th>
                  <th class="ctr" title="최근 1년(${{allDates.length}}영업일) 중 해당 종목에 사모펀드가 ${{winN}}일간 누적 순매수한 구간들 가운데 몇 번째로 많이 샀는지">연간 ${{winN}}일 순위</th>
                  <th class="ctr">${{effWinN > 1 ? '매수일수' : '연속 등장'}}</th>
                  <th>${{effWinN > 1 ? '누적 등락' : '일간 등락률'}}</th>
                  <th class="ctr">${{effWinN > 1 ? '동기간 동시매수' : '당일 동시매수'}}</th>
                </tr>
              </thead>
              <tbody>${{rowsHtml || '<tr><td colspan="10" class="ctr" style="padding:24px; color:#94a3b8;">조건에 맞는 사모펀드 순매수 종목(시총 2,000억 이상)이 없습니다.</td></tr>'}}</tbody>
            </table>
          </div>
        </div>
      `;
      bindTooltips();
    }}

    function renderFlowView() {{
      const insightBox = document.getElementById('flowInsightBox');
      const overlapBox = document.getElementById('flowOverlapBox');
      const grid = document.getElementById('flowGrid');
      const bucket = currentFlowMode === 'WEEKLY' ? ((FLOW_DATA && FLOW_DATA.byWeek) || {{}}) : ((FLOW_DATA && FLOW_DATA.byDate) || {{}});
      const snap = currentFlowKey ? bucket[currentFlowKey] : null;

      const modeTitle = currentFlowMode === 'WEEKLY' ? '주간 수급 동향 (최근 1년)' : '일간 수급 동향 (최근 1년)';
      const mktTitleTag = currentFlowMarket ? ` · ${{currentFlowMarket}}` : ' · KOSPI+KOSDAQ';
      document.getElementById('pageTitle').textContent = modeTitle + mktTitleTag;
      const periodTxt = snap
        ? (currentFlowMode === 'WEEKLY' ? (snap.weekLabel || `${{snap.startDate}} ~ ${{snap.endDate}}`) : `${{snap.startDate}} 기준`)
        : '초기 설정 대기중';
      document.getElementById('pageSubtitle').textContent = `키움 REST API · 외국인 · 연기금 · 사모펀드 순매수/순매도 · ${{periodTxt}}`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🏦 ${{periodTxt}}</span>
        <span class="meta-pill">🕒 수급 업데이트: ${{(snap && snap.updatedAt) || (FLOW_DATA && FLOW_DATA.updatedAt) || '-'}}</span>
        <span class="meta-pill">📅 일간 ${{(FLOW_DATA && FLOW_DATA.dates) ? FLOW_DATA.dates.length : 0}}일 · 주간 ${{(FLOW_DATA && FLOW_DATA.weeks) ? FLOW_DATA.weeks.length : 0}}주 보관</span>
      `;

      if (!snap || !snap.investors) {{
        if (insightBox) insightBox.innerHTML = '';
        overlapBox.innerHTML = '';
        grid.style.display = 'block';
        grid.innerHTML = `
          <div class="flow-empty-guide">
            <h3>🏦 키움 REST API 수급 자동 업데이트 설정 안내</h3>
            <p style="margin:0 0 10px;">아직 수집된 수급 데이터가 없습니다. 내 PC에서 아래 3단계만 한 번 설정하면 매일 오후 <b>16:20</b>에 외국인·연기금·사모펀드 일간 수급과 매주 금요일 <b>1주간 집계</b>가 이 웹페이지에 자동 반영됩니다.</p>
            <ol style="margin:0; padding-left:20px;">
              <li><code>python kiwoom_flow.py --myip</code> 로 현재 PC 공인 IP를 확인해 <a href="https://openapi.kiwoom.com" target="_blank" style="color:#2563eb; font-weight:700;">키움 REST API 포털</a>에 등록</li>
              <li>폴더의 <code>.env.example</code> 을 복사해 <code>.env</code> 로 저장 후 <code>KIWOOM_APPKEY</code> / <code>KIWOOM_SECRETKEY</code> 입력</li>
              <li><code>키움수급_수동실행.bat</code> 으로 첫 수집 확인 후, <code>수급_자동실행_등록.bat</code> 을 실행해 월~금 16:20 자동 실행 등록</li>
            </ol>
          </div>
        `;
        return;
      }}

      if (currentFlowMode === 'DAILY' && currentFlowSubTab === 'PRIVATE_TOP50') {{
        renderPrivateTop50View(snap, periodTxt);
        return;
      }}

      grid.style.display = 'grid';
      const q = (document.getElementById('flowSearchInput').value || '').trim().toLowerCase();
      const mktF = currentFlowMarket;
      const sideF = document.getElementById('flowSideSelect').value || 'BOTH';
      const sortF = document.getElementById('flowSortSelect') ? document.getElementById('flowSortSelect').value : 'amt';
      const mcapMap = (FLOW_DATA && FLOW_DATA.marketCaps) ? FLOW_DATA.marketCaps : {{}};
      const getMcapPct = (code, amt) => {{
        const mc = Number(mcapMap[code]);
        if (!mc || mc <= 0) return null;
        return (Number(amt) || 0) / mc * 100.0;
      }};

      const invMeta = [
        {{ key: 'foreign', label: '🌍 외국인', short: '외인' }},
        {{ key: 'pension', label: '🏛️ 연기금', short: '연기금' }},
        {{ key: 'private', label: '💼 사모펀드', short: '사모' }},
      ];

      // 시가총액 3,000억원 이하 종목 제외
      const MIN_FLOW_MCAP = 3000;
      const filterRows = (arr) => (arr || []).filter(r => {{
        const mc = Number(mcapMap[r.code]);
        if (!mc || mc <= MIN_FLOW_MCAP) return false;
        if (mktF && r.market !== mktF) return false;
        if (q && !(String(r.name || '').toLowerCase().includes(q) || String(r.code || '').includes(q))) return false;
        return true;
      }});

      // 선택 날짜/주 기준으로 각 주체별 연속 등장 일수(주수) 및 기간 누적 등장 횟수 계산
      const allFlowKeys = getFlowKeys(currentFlowMode);
      const curFlowIdx = allFlowKeys.indexOf(currentFlowKey);
      const presenceCache = {{}};
      const getPresenceStats = (invKey, isBuy, code) => {{
        const sideKey = isBuy ? 'buy' : 'sell';
        const cKey = `${{invKey}}_${{sideKey}}_${{code}}`;
        if (presenceCache[cKey]) return presenceCache[cKey];
        let streak = 0;
        let broken = false;
        const hits = [];
        if (curFlowIdx >= 0) {{
          for (let i = curFlowIdx; i < allFlowKeys.length; i++) {{
            const k = allFlowKeys[i];
            const s = bucket[k];
            const listArr = (s && s.investors && s.investors[invKey]) ? (s.investors[invKey][sideKey] || []) : [];
            const found = listArr.find(x => x.code === code);
            if (found) {{
              hits.push({{ k, amt: Number(found.netAmt) || 0, label: (currentFlowMode === 'WEEKLY' && s.weekLabel) ? s.weekLabel : k }});
              if (!broken) streak += 1;
            }} else {{
              broken = true;
            }}
          }}
        }}
        const res = {{ streak: Math.max(1, streak), total: Math.max(1, hits.length), hits }};
        presenceCache[cKey] = res;
        return res;
      }};

      // 2개 이상 주체 동시 순매수 / 동시 순매도 종목 탐지
      const buyMap = {{}}, sellMap = {{}};
      invMeta.forEach(im => {{
        const invObj = snap.investors[im.key] || {{}};
        filterRows(invObj.buy).slice(0, 20).forEach(r => {{
          if (!buyMap[r.code]) buyMap[r.code] = {{ code: r.code, name: r.name, market: r.market, who: [], total: 0 }};
          buyMap[r.code].who.push(im.short);
          buyMap[r.code].total += (Number(r.netAmt) || 0);
        }});
        filterRows(invObj.sell).slice(0, 20).forEach(r => {{
          if (!sellMap[r.code]) sellMap[r.code] = {{ code: r.code, name: r.name, market: r.market, who: [], total: 0 }};
          sellMap[r.code].who.push(im.short);
          sellMap[r.code].total += (Number(r.netAmt) || 0);
        }});
      }});
      const coBuys = Object.values(buyMap).filter(x => x.who.length >= 2).sort((a, b) => (b.who.length - a.who.length) || (b.total - a.total));
      const coSells = Object.values(sellMap).filter(x => x.who.length >= 2).sort((a, b) => (b.who.length - a.who.length) || (a.total - b.total));

      // 상단 수급 종합 해석 (금액 · 주체 성격 · 연속매수 · 실적 연계)
      if (insightBox) {{
        const unit = currentFlowMode === 'DAILY' ? '일' : '주';
        const mktLbl = mktF || 'KOSPI+KOSDAQ';
        const fmtEok = (v) => `${{v > 0 ? '+' : ''}}${{Math.round(v).toLocaleString('ko-KR')}}억`;
        const stockJumpAttr = (cd) => `data-live-code="${{cd}}" onclick="window.open('https://finance.naver.com/item/main.naver?code=${{cd}}','_blank')"`;

        // 1) 3주체별 순유입/순유출 계산 (상위 매수합 - 상위 매도합)
        const netByInv = {{}};
        const buyByInv = {{}};
        const sellByInv = {{}};
        invMeta.forEach(im => {{
          const invObj = snap.investors[im.key] || {{}};
          const bRows = filterRows(invObj.buy);
          const sRows = filterRows(invObj.sell);
          const bSum = bRows.reduce((acc, r) => acc + (Number(r.netAmt) || 0), 0);
          const sSum = sRows.reduce((acc, r) => acc + (Number(r.netAmt) || 0), 0);
          buyByInv[im.key] = bRows;
          sellByInv[im.key] = sRows;
          netByInv[im.key] = {{ buy: bSum, sell: sSum, net: bSum + sSum }};
        }});

        const nf = netByInv.foreign.net, np = netByInv.pension.net, npr = netByInv.private.net;
        const posCnt = [nf > 0, np > 0, npr > 0].filter(Boolean).length;
        let regimeBadge = '혼조 · 종목 장세';
        let regimeCls = 'mix';
        let regimeDesc = '';
        if (posCnt === 3) {{
          regimeBadge = '🔥 3주체 동반 매수 우위';
          regimeCls = 'bull';
          regimeDesc = `외국인(${{fmtEok(nf)}}), 연기금(${{fmtEok(np)}}), 사모펀드(${{fmtEok(npr)}})가 모두 매수 우위입니다. 글로벌 자금·장기 기관·단기 모멘텀 자금이 한 방향으로 쏠리는 강한 매수 국면으로, 주도주 추세 지속 가능성이 높습니다.`;
        }} else if (nf > 0 && np > 0) {{
          regimeBadge = '📈 외국인·연기금 동반 유입';
          regimeCls = 'bull';
          regimeDesc = `대형 자금인 외국인(${{fmtEok(nf)}})과 중장기 펀더멘털 중심의 연기금(${{fmtEok(np)}})이 함께 매수 우위를 보입니다(사모펀드 ${{fmtEok(npr)}}). 변동성이 적은 추세적 상승에 유리한 조합입니다.`;
        }} else if (nf < 0 && (np > 0 || npr > 0)) {{
          const defWho = [np > 0 ? `연기금(${{fmtEok(np)}})` : '', npr > 0 ? `사모펀드(${{fmtEok(npr)}})` : ''].filter(Boolean).join('·');
          regimeBadge = '⚖️ 외인 매도 vs 국내 기관 방어';
          regimeCls = 'mix';
          regimeDesc = `외국인(${{fmtEok(nf)}})이 대형주 차익실현·비중축소에 나서는 가운데 ${{defWho}}이 저가 매집으로 받아내는 손바뀜 구간입니다. 지수 추격보다 기관 매집이 집중된 개별 종목 선별이 유효합니다.`;
        }} else if (nf > 0 && np <= 0 && npr <= 0) {{
          regimeBadge = '🌍 외국인 단독 주도';
          regimeCls = 'mix';
          regimeDesc = `연기금(${{fmtEok(np)}})·사모펀드(${{fmtEok(npr)}})는 차익실현 중이나 외국인(${{fmtEok(nf)}})이 단독으로 자금을 밀어 올리는 구간입니다. 외국인 순매수 금액 최상위 종목 중심의 탄력 장세가 나타날 수 있습니다.`;
        }} else if (posCnt === 0) {{
          regimeBadge = '❄️ 3주체 동반 매도 우위';
          regimeCls = 'bear';
          regimeDesc = `외국인(${{fmtEok(nf)}}), 연기금(${{fmtEok(np)}}), 사모펀드(${{fmtEok(npr)}}) 모두 매도 우위입니다. 전반적인 위험 회피·차익실현 구간이므로 연속 순매수가 확인되는 소수 방어·주도주만 선별 접근하는 것이 안전합니다.`;
        }} else {{
          regimeBadge = '⚖️ 주체별 차별화 장세';
          regimeCls = 'mix';
          regimeDesc = `외국인(${{fmtEok(nf)}}), 연기금(${{fmtEok(np)}}), 사모펀드(${{fmtEok(npr)}})의 자금 방향이 엇갈리는 종목 장세입니다. 금액이 집중되면서 2개 이상 주체가 겹치는 종목에 주목할 시점입니다.`;
        }}

        // 2) 금액 + 동시매수 핵심 의미 분석
        const topCoBuy = coBuys.slice(0, 3);
        let coBuyHtml = '';
        if (topCoBuy.length) {{
          const lead = topCoBuy[0];
          const hasF = lead.who.includes('외인'), hasP = lead.who.includes('연기금'), hasPr = lead.who.includes('사모');
          let pairMeaning = '복수 기관이 동시에 자금을 집중해 수급 신뢰도가 높습니다.';
          if (hasF && hasP && hasPr) pairMeaning = '외국인·연기금·사모펀드 3주체 전원 동시 매수로 가장 강력한 수급 합의(컨센서스) 신호입니다.';
          else if (hasF && hasP) pairMeaning = '글로벌 자금(외국인)과 장기 기관(연기금)이 동시에 담아 중기 추세적 상승 신뢰도가 높습니다.';
          else if (hasF && hasPr) pairMeaning = '외국인 대형 자금과 단기 알파 성향의 사모펀드가 동시에 붙어 단기 주가 탄력이 강하게 나타나는 패턴입니다.';
          else if (hasP && hasPr) pairMeaning = '연기금(가치·중장기)과 사모펀드(모멘텀)가 함께 매집해 국내 기관 주도의 반등 기대감이 큽니다.';
          const itemsTxt = topCoBuy.map(x => `<span class="flow-ins-link" ${{stockJumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#dc2626;">${{fmtEok(x.total)}}</b>(${{x.who.join('+')}})`).join(', ');
          coBuyHtml = `${{itemsTxt}} — ${{pairMeaning}}`;
        }} else {{
          const allTopBuy = Object.values(buyMap).sort((a, b) => b.total - a.total).slice(0, 3);
          const itemsTxt = allTopBuy.map(x => `<span class="flow-ins-link" ${{stockJumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#dc2626;">${{fmtEok(x.total)}}</b>(${{x.who[0]}})`).join(', ');
          coBuyHtml = allTopBuy.length ? `${{itemsTxt}} 중심의 개별 주체 매수가 두드러집니다.` : '현재 조건에서 순매수 집중 종목이 없습니다.';
        }}

        // 3) 연속 매수 진행형 분석 (2일/2주 이상 연속 + 금액 가중)
        const streakBuyList = [];
        const streakSeen = new Set();
        invMeta.forEach(im => {{
          (buyByInv[im.key] || []).forEach(r => {{
            const st = getPresenceStats(im.key, true, r.code);
            if (st.streak >= 2) {{
              const k = `${{r.code}}_${{im.key}}`;
              if (!streakSeen.has(k)) {{
                streakSeen.add(k);
                streakBuyList.push({{ code: r.code, name: r.name, who: im.short, streak: st.streak, total: st.total, amt: Number(r.netAmt) || 0 }});
              }}
            }}
          }});
        }});
        streakBuyList.sort((a, b) => (b.streak - a.streak) || (b.amt - a.amt));
        const topStreakItems = [];
        const usedCodes = new Set();
        for (const item of streakBuyList) {{
          if (usedCodes.has(item.code)) continue;
          usedCodes.add(item.code);
          topStreakItems.push(item);
          if (topStreakItems.length >= 4) break;
        }}
        let streakHtml = '';
        if (topStreakItems.length) {{
          const sTxt = topStreakItems.map(x => `<span class="flow-ins-link" ${{stockJumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#b91c1c;">${{x.who}} ${{x.streak}}${{unit}}연속</b>(${{fmtEok(x.amt)}})`).join(', ');
          streakHtml = `${{sTxt}} — 단발성 수급이 아니라 <b>연속 매집이 이어지는 구간</b>으로, 기관이 목표 비중을 채우는 동안 하방 경직성과 추세 연장력이 강해지는 특징이 있습니다.`;
        }} else {{
          streakHtml = `현재 조건에서는 2${{unit}} 이상 연속 순매수 종목이 적어 단기 순환매 성격이 강합니다.`;
        }}

        // 4) 실적 스크리너 교집합 (수급 + 실적 상향/통과 동시 충족)
        const fundMatches = Object.values(buyMap).map(x => {{
          const info = STOCK_LOOKUP[x.code];
          const oh = OP_HIST_STOCKS[x.code];
          const tags = [];
          if (info && info.passed) tags.push('★통과');
          if (oh && oh.lv >= 1) tags.push(`분기OP상향`);
          else if (info && info.hasEstUp) tags.push('예상이익▲');
          return tags.length ? {{ ...x, tags }} : null;
        }}).filter(Boolean).sort((a, b) => (b.who.length - a.who.length) || (b.total - a.total));
        let fundHtml = '';
        if (fundMatches.length) {{
          const fTxt = fundMatches.slice(0, 4).map(x => `<span class="flow-ins-link" ${{stockJumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <span style="color:#15803d; font-weight:700;">[${{x.tags.join('·')}}]</span> ${{fmtEok(x.total)}}`).join(', ');
          fundHtml = `${{fTxt}} — <b>실적 개선(스크리너 통과·예상이익 상향)과 기관 순매수가 동시에 겹친</b> 최우선 관심 종목군입니다.`;
        }} else {{
          fundHtml = `상위 순매수 종목 중 스크리너 통과·예상이익 상향과 직접 겹치는 종목이 적어, 수급·테마 중심 흐름이 우세합니다.`;
        }}

        // 5) 대규모 / 연속 순매도 경계
        const topSellAmt = Object.values(sellMap).sort((a, b) => a.total - b.total).slice(0, 3);
        let sellHtml = '';
        if (topSellAmt.length) {{
          const slTxt = topSellAmt.map(x => {{
            let maxSt = 1;
            invMeta.forEach(im => {{
              if (x.who.includes(im.short)) {{
                const st = getPresenceStats(im.key, false, x.code);
                if (st.streak > maxSt) maxSt = st.streak;
              }}
            }});
            const stTag = maxSt >= 2 ? ` · ${{maxSt}}${{unit}}연속` : '';
            return `<span class="flow-ins-link" ${{stockJumpAttr(x.code)}}>${{escapeHtml(x.name)}}</span> <b style="color:#1d4ed8;">${{fmtEok(x.total)}}</b>(${{x.who.join('+')}}${{stTag}})`;
          }}).join(', ');
          sellHtml = `${{slTxt}} — 대규모 이탈 또는 연속 매도가 출회 중입니다. 단기 반등 시에도 매물 압력이 클 수 있어 수급 순매수 전환을 확인한 뒤 접근하는 편이 유리합니다.`;
        }} else {{
          sellHtml = `특이할 만한 대규모 집중 순매도 종목은 나타나지 않았습니다.`;
        }}

        insightBox.innerHTML = `
          <div class="flow-insight-box">
            <div class="flow-insight-head">
              <div class="flow-insight-title">🧠 ${{mktLbl}} 수급 종합 해석 · ${{periodTxt}}</div>
              <span class="flow-regime-badge ${{regimeCls}}">${{regimeBadge}}</span>
            </div>
            <div class="flow-insight-lead">${{regimeDesc}}</div>
            <div class="flow-insight-grid">
              <div class="flow-insight-item">
                <div class="flow-insight-item-hd" style="color:#9a3412;">🏆 금액·동시매수 핵심 주도</div>
                <div>${{coBuyHtml}}</div>
              </div>
              <div class="flow-insight-item">
                <div class="flow-insight-item-hd" style="color:#b91c1c;">🔥 연속 매집 진행형 (추세 신호)</div>
                <div>${{streakHtml}}</div>
              </div>
              <div class="flow-insight-item">
                <div class="flow-insight-item-hd" style="color:#15803d;">💎 실적 + 수급 동시 일치</div>
                <div>${{fundHtml}}</div>
              </div>
              <div class="flow-insight-item">
                <div class="flow-insight-item-hd" style="color:#1e40af;">⚠️ 대규모·연속 매도 경계</div>
                <div>${{sellHtml}}</div>
              </div>
            </div>
          </div>
        `;
      }}

      let ovHtml = '';
      if (coBuys.length || coSells.length) {{
        ovHtml += `<div class="flow-overlap-box">`;
        if (coBuys.length && sideF !== 'SELL') {{
          ovHtml += `<div class="flow-overlap-title">🔥 공동 순매수 핵심 종목 (2~3개 주체 동시 매수 · ${{coBuys.length}}종목)</div><div class="flow-overlap-chips">` +
            coBuys.slice(0, 14).map(x => {{
              const act = `data-live-code="${{x.code}}" onclick="window.open('https://finance.naver.com/item/main.naver?code=${{x.code}}','_blank')"`;
              const mp = getMcapPct(x.code, x.total);
              const mpTxt = (mp !== null) ? ` <span style="font-size:10.5px; color:#b91c1c;">(시총 ${{mp > 0 ? '+' : ''}}${{mp.toFixed(2)}}%)</span>` : '';
              return `<span class="flow-ov-chip" ${{act}}>${{escapeHtml(x.name)}} <span style="color:#dc2626;">+${{Math.round(x.total).toLocaleString('ko-KR')}}억</span>${{mpTxt}} <span style="font-size:10.5px; color:#9a3412;">(${{x.who.join('+')}})</span></span>`;
            }}).join('') + `</div>`;
        }}
        if (coSells.length && sideF !== 'BUY') {{
          ovHtml += `<div class="flow-overlap-title" style="color:#1e40af; margin-top:4px;">❄️ 공동 순매도 주의 종목 (2~3개 주체 동시 매도 · ${{coSells.length}}종목)</div><div class="flow-overlap-chips">` +
            coSells.slice(0, 10).map(x => {{
              const act = `data-live-code="${{x.code}}" onclick="window.open('https://finance.naver.com/item/main.naver?code=${{x.code}}','_blank')"`;
              const mp = getMcapPct(x.code, x.total);
              const mpTxt = (mp !== null) ? ` <span style="font-size:10.5px; color:#1d4ed8;">(시총 ${{mp.toFixed(2)}}%)</span>` : '';
              return `<span class="flow-ov-chip sell" ${{act}}>${{escapeHtml(x.name)}} <span style="color:#2563eb;">${{Math.round(x.total).toLocaleString('ko-KR')}}억</span>${{mpTxt}} <span style="font-size:10.5px;">(${{x.who.join('+')}})</span></span>`;
            }}).join('') + `</div>`;
        }}
        ovHtml += `</div>`;
      }}
      overlapBox.innerHTML = ovHtml;

      const buildTable = (invKey, invLabel, rows, isBuy) => {{
        const sorted = [...rows];
        if (sortF === 'mcapPct') {{
          sorted.sort((a, b) => {{
            const pa = getMcapPct(a.code, a.netAmt);
            const pb = getMcapPct(b.code, b.netAmt);
            const va = (pa !== null) ? Math.abs(pa) : -1;
            const vb = (pb !== null) ? Math.abs(pb) : -1;
            if (vb !== va) return vb - va;
            return Math.abs(Number(b.netAmt) || 0) - Math.abs(Number(a.netAmt) || 0);
          }});
        }} else if (sortF === 'chgPct') {{
          sorted.sort((a, b) => {{
            const ca = (a.chgPct !== null && a.chgPct !== undefined) ? Number(a.chgPct) : -9999;
            const cb = (b.chgPct !== null && b.chgPct !== undefined) ? Number(b.chgPct) : -9999;
            if (cb !== ca) return cb - ca;
            return Math.abs(Number(b.netAmt) || 0) - Math.abs(Number(a.netAmt) || 0);
          }});
        }} else if (sortF === 'streak') {{
          sorted.sort((a, b) => {{
            const sa = getPresenceStats(invKey, isBuy, a.code);
            const sb = getPresenceStats(invKey, isBuy, b.code);
            if (sb.streak !== sa.streak) return sb.streak - sa.streak;
            if (sb.total !== sa.total) return sb.total - sa.total;
            return Math.abs(Number(b.netAmt) || 0) - Math.abs(Number(a.netAmt) || 0);
          }});
        }}
        const limit = (sideF === 'BOTH') ? 15 : 30;
        const list = sorted.slice(0, limit);
        if (!list.length) {{
          return `<div style="padding:14px; text-align:center; color:#94a3b8; font-size:12px;">해당 조건 데이터 없음</div>`;
        }}
        const coSet = isBuy ? buyMap : sellMap;
        const unit = currentFlowMode === 'DAILY' ? '일' : '주';
        const periodHead = currentFlowMode === 'DAILY' ? '등장일수' : '등장주수';
        const chgHead = currentFlowMode === 'DAILY' ? '일간등락' : '주간등락';
        const sideLbl = isBuy ? '순매수' : '순매도';
        return `<div class="flow-tbl-scroll"><table class="flow-mini-tbl"><thead><tr><th>#</th><th>종목명</th><th>순매매(억)</th><th>시총대비</th><th>${{chgHead}}</th><th>시총(억)</th><th>${{periodHead}}</th></tr></thead><tbody>` +
          list.map((r, idx) => {{
            const amt = Number(r.netAmt) || 0;
            const amtStr = `${{amt > 0 ? '+' : ''}}${{amt.toLocaleString('ko-KR', {{ maximumFractionDigits: 1 }})}}`;
            const mc = Number(mcapMap[r.code]);
            const mp = getMcapPct(r.code, amt);
            let mpCell = '<span style="color:#cbd5e1;">-</span>';
            let mpTip = '';
            if (mp !== null) {{
              const mpStr = `${{mp > 0 ? '+' : ''}}${{mp.toFixed(2)}}%`;
              const absMp = Math.abs(mp);
              const hiCls = absMp >= 1.0 ? (isBuy ? 'flow-mcap-hi-up' : 'flow-mcap-hi-down') : (isBuy ? 'flow-amt-up' : 'flow-amt-down');
              mpCell = `<span class="${{hiCls}}">${{mpStr}}</span>`;
              mpTip = `data-tip="${{escapeHtml(`${{r.name}} 시가총액: ${{Math.round(mc).toLocaleString('ko-KR')}}억\\n순매매: ${{amtStr}}억 (시총 대비 ${{mpStr}})`)}}"`;
            }}
            const hasChg = (r.chgPct !== null && r.chgPct !== undefined && !isNaN(Number(r.chgPct)));
            const chgNum = hasChg ? Number(r.chgPct) : null;
            const chgStr = hasChg ? `${{chgNum > 0 ? '+' : ''}}${{chgNum.toFixed(1)}}%` : '-';
            const chgCls = hasChg ? (chgNum > 0 ? 'pct-up' : (chgNum < 0 ? 'pct-down' : '')) : '';
            const mcStr = (mc && mc > 0) ? Math.round(mc).toLocaleString('ko-KR') : '-';
            const st = getPresenceStats(invKey, isBuy, r.code);
            let stCell = `<span style="color:#94a3b8;">1${{unit}}</span>`;
            if (st.streak >= 3) {{
              stCell = `<span class="flow-streak-hi ${{isBuy ? 'buy' : 'sell'}}">${{st.streak}}${{unit}}째</span>` + (st.total > st.streak ? `<span style="color:#94a3b8; font-size:10px;"> (${{st.total}})</span>` : '');
            }} else if (st.streak === 2) {{
              stCell = `<span class="flow-streak-mid ${{isBuy ? 'buy' : 'sell'}}">${{st.streak}}${{unit}}째</span>` + (st.total > st.streak ? `<span style="color:#94a3b8; font-size:10px;"> (${{st.total}})</span>` : '');
            }} else if (st.total >= 2) {{
              stCell = `<span style="color:#475569; font-weight:700;">1${{unit}}</span><span style="color:#94a3b8; font-size:10px;"> (총${{st.total}})</span>`;
            }}
            const histLines = st.hits.slice(0, 10).map(h => `• ${{h.label}}: ${{h.amt > 0 ? '+' : ''}}${{h.amt.toLocaleString('ko-KR', {{ maximumFractionDigits: 1 }})}}억`).join('\\n');
            const stTip = `data-tip="${{escapeHtml(`[${{r.name}} · ${{invLabel}} ${{sideLbl}} 등장 이력]\\n• 연속 ${{st.streak}}${{unit}}째 / 보관기간 총 ${{st.total}}${{unit}} 등장\\n────────────────────\\n${{histLines}}`)}}"`;
            const mTag = `<span class="flow-mkt-tag ${{r.market === 'KOSPI' ? 'kp' : 'kq'}}">${{r.market === 'KOSPI' ? 'P' : 'Q'}}</span>`;
            const coInfo = coSet[r.code];
            const coTag = (coInfo && coInfo.who.length >= 2) ? `<span class="flow-co-tag">${{coInfo.who.length}}주체</span>` : '';
            const info = STOCK_LOOKUP[r.code];
            const scrBtn = info ? `<a class="ext-link" style="background:#dbeafe; color:#1d4ed8; cursor:pointer;" onclick="jumpToStockInScreener('${{r.code}}','${{info.market}}')" title="스크리너 표에서 보기">표</a>` : '';
            const passTag = (info && info.passed) ? `<span style="color:#15803d; font-size:10px; font-weight:800; margin-left:2px;">★</span>` : '';
            const links = `<a class="ext-link naver" href="https://finance.naver.com/item/main.naver?code=${{r.code}}" target="_blank" title="네이버 금융">N</a><a class="ext-link fng" href="https://wcomp.fnguide.com/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd=${{r.code}}" target="_blank" title="에프엔가이드">Fn</a>${{scrBtn}}`;
            return `<tr>
              <td>${{idx + 1}}</td>
              <td><a class="flow-ins-link" data-live-code="${{r.code}}" href="https://finance.naver.com/item/main.naver?code=${{r.code}}" target="_blank">${{escapeHtml(r.name)}}</a>${{passTag}}${{mTag}}${{coTag}} ${{links}}</td>
              <td class="${{isBuy ? 'flow-amt-up' : 'flow-amt-down'}}">${{amtStr}}</td>
              <td ${{mpTip}}>${{mpCell}}</td>
              <td class="${{chgCls}}" style="font-weight:${{hasChg && Math.abs(chgNum) >= 5 ? '800' : '600'}};">${{chgStr}}</td>
              <td style="color:#475569;">${{mcStr}}</td>
              <td ${{stTip}}>${{stCell}}</td>
            </tr>`;
          }}).join('') + `</tbody></table></div>`;
      }};

      grid.innerHTML = invMeta.map(im => {{
        const invObj = snap.investors[im.key] || {{}};
        const buyRows = filterRows(invObj.buy);
        const sellRows = filterRows(invObj.sell);
        const buySum = buyRows.reduce((s, r) => s + (Number(r.netAmt) || 0), 0);
        const sellSum = sellRows.reduce((s, r) => s + (Number(r.netAmt) || 0), 0);
        return `<div class="flow-card">
          <div class="flow-card-head">
            <div class="flow-card-title">${{im.label}}</div>
            <span style="font-size:11px; color:#64748b; font-weight:700;">매수 ${{buyRows.length}} · 매도 ${{sellRows.length}}</span>
          </div>
          ${{sideF !== 'SELL' ? `<div class="flow-subhead buy"><span>▲ 순매수 TOP</span><span>합계 +${{Math.round(buySum).toLocaleString('ko-KR')}}억</span></div>${{buildTable(im.key, im.short, buyRows, true)}}` : ''}}
          ${{sideF !== 'BUY' ? `<div class="flow-subhead sell"><span>▼ 순매도 TOP</span><span>합계 ${{Math.round(sellSum).toLocaleString('ko-KR')}}억</span></div>${{buildTable(im.key, im.short, sellRows, false)}}` : ''}}
        </div>`;
      }}).join('');
      bindTooltips();
    }}

    function updateReportsHeaderAndBadges() {{
      const reps = getActiveReportsList();
      const dateLabel = currentReportDate === 'ALL'
        ? `전체 보관기간 (최근 ${{REPORT_DATES.length}}일)`
        : `${{currentReportDate || REPORTS_DATA.date || '-'}} 기준`;
      document.getElementById('pageTitle').textContent = currentReportViewMode === 'SHEET'
        ? '기업 리포트 장표 (한눈에 보기)'
        : '기업 리포트 상세 요약';
      document.getElementById('pageSubtitle').textContent = `한경 · 네이버 증권 통합 · ${{dateLabel}} · 목표가상향 → 예상이익상향 → 괴리율순`;

      const upCnt = reps.filter(r => r.target_change === '상향').length;
      const newCnt = reps.filter(r => r.target_change === '신규').length;
      const downCnt = reps.filter(r => r.target_change === '하향').length;
      const repUpd = (REPORTS_DATA && REPORTS_DATA.updatedAt) ? REPORTS_DATA.updatedAt : '-';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 ${{dateLabel}}</span>
        <span class="meta-pill">🕒 업데이트: ${{repUpd}}</span>
        <span class="meta-pill">📄 총 ${{reps.length}}건</span>
        <span class="meta-pill up clickable" onclick="selectReportsView('', '상향')">▲ 목표가 상향 ${{upCnt}}건</span>
        <span class="meta-pill clickable" style="background:#ede9fe; color:#6d28d9; border-color:#c4b5fd;" onclick="selectReportsView('', '신규')">★ 신규 ${{newCnt}}건</span>
        <span class="meta-pill down clickable" onclick="selectReportsView('', '하향')">▼ 목표가 하향 ${{downCnt}}건</span>
      `;
    }}

    // ================= 산업 리포트 (한경 + 네이버 통합 · 중요도순) =================
    function populateIndDateSelect() {{
      const sel = document.getElementById('indDateSelect');
      if (!sel) return;
      if (!IND_DATES.length) {{
        sel.innerHTML = '<option value="">수집된 산업 리포트 없음</option>';
        return;
      }}
      sel.innerHTML = IND_DATES.map((dt, idx) => {{
        const cnt = (IND_BY_DATE[dt] || []).length;
        const suffix = idx === 0 ? ' · 최신' : '';
        return `<option value="${{dt}}" ${{dt === currentIndDate ? 'selected' : ''}}>📅 ${{dt}} (${{cnt}}건)${{suffix}}</option>`;
      }}).join('');
      updateIndDateNavButtons();
    }}

    function updateIndDateNavButtons() {{
      const idx = IND_DATES.indexOf(currentIndDate);
      const bPrev = document.getElementById('btnPrevIndDate');
      const bNext = document.getElementById('btnNextIndDate');
      if (bPrev) bPrev.disabled = (idx < 0 || idx >= IND_DATES.length - 1);
      if (bNext) bNext.disabled = (idx <= 0);
    }}

    function stepIndDate(delta) {{
      const idx = IND_DATES.indexOf(currentIndDate);
      if (idx < 0) return;
      const nxt = idx + delta;
      if (nxt < 0 || nxt >= IND_DATES.length) return;
      currentIndDate = IND_DATES[nxt];
      const sel = document.getElementById('indDateSelect');
      if (sel) sel.value = currentIndDate;
      updateIndDateNavButtons();
      refreshIndSectorSelect();
      renderSidebar();
      renderIndustryReportsView();
      pushNavHistory();
    }}

    function onIndDateChange() {{
      const sel = document.getElementById('indDateSelect');
      if (sel && sel.value) currentIndDate = sel.value;
      updateIndDateNavButtons();
      refreshIndSectorSelect();
      renderSidebar();
      renderIndustryReportsView();
      pushNavHistory();
    }}

    function refreshIndSectorSelect() {{
      const sel = document.getElementById('indSectorSelect');
      if (!sel) return;
      const prev = sel.value;
      const list = IND_BY_DATE[currentIndDate] || [];
      const counts = {{}};
      list.forEach(r => {{
        const s = r.sector || '기타 산업';
        counts[s] = (counts[s] || 0) + 1;
      }});
      const secs = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);
      sel.innerHTML = `<option value="">전체 산업 (${{secs.length}})</option>` +
        secs.map(s => `<option value="${{escapeHtml(s)}}">${{escapeHtml(s)}} (${{counts[s]}})</option>`).join('');
      if (prev && counts[prev]) sel.value = prev;
    }}

    function setIndGradeFilter(g) {{
      currentIndGrade = g || 'ALL';
      ['btnIndGrAll', 'btnIndGrCore', 'btnIndGrNotable'].forEach(id => {{
        const b = document.getElementById(id);
        if (!b) return;
        const on = (id === 'btnIndGrAll' && currentIndGrade === 'ALL')
          || (id === 'btnIndGrCore' && currentIndGrade === 'CORE')
          || (id === 'btnIndGrNotable' && currentIndGrade === 'TOP');
        b.classList.toggle('active', on);
      }});
      renderIndustryReportsView();
    }}

    function toggleIndHideRoutine() {{
      currentIndHideRoutine = !currentIndHideRoutine;
      const b = document.getElementById('btnIndHideRoutine');
      if (b) b.classList.toggle('active', currentIndHideRoutine);
      renderIndustryReportsView();
    }}

    function toggleIndOnlyTopPick(forceVal = null) {{
      currentIndOnlyTopPick = (forceVal === null) ? !currentIndOnlyTopPick : !!forceVal;
      const b = document.getElementById('btnIndOnlyTopPick');
      if (b) b.classList.toggle('active', currentIndOnlyTopPick);
      renderIndustryReportsView();
    }}

    function filterIndByStockQuery(stockName) {{
      const inp = document.getElementById('indSearchInput');
      if (!inp) return;
      inp.value = (inp.value.trim() === stockName) ? '' : stockName;
      renderIndustryReportsView();
    }}

    function filterIndBySector(sec) {{
      const sel = document.getElementById('indSectorSelect');
      if (!sel) return;
      sel.value = (sel.value === sec) ? '' : (sec || '');
      renderIndustryReportsView();
    }}

    function scrollToIndCard(domId) {{
      const el = document.getElementById(domId);
      if (!el) return;
      el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
      el.style.boxShadow = '0 0 0 3px rgba(37, 99, 235, 0.35)';
      setTimeout(() => {{ el.style.boxShadow = ''; }}, 1400);
    }}

    function selectIndustryReportsView(dateStr = null) {{
      closeMobileNav();
      currentViewMode = 'IND_REPORTS';
      if (dateStr && IND_BY_DATE[dateStr]) currentIndDate = dateStr;
      else if (!currentIndDate && IND_DATES.length) currentIndDate = IND_DATES[0];
      setScreenerVisibility(false);
      populateIndDateSelect();
      refreshIndSectorSelect();
      renderSidebar();
      renderIndustryReportsView();
      pushNavHistory();
    }}

    function renderIndustryReportsView() {{
      const allDay = IND_BY_DATE[currentIndDate] || [];
      const coreCnt = allDay.filter(r => r.importanceGrade === 'CORE').length;
      const notableCnt = allDay.filter(r => r.importanceGrade === 'NOTABLE').length;
      const tpRepCnt = allDay.filter(r => (r.topPicks || []).length > 0).length;
      const bothCnt = allDay.filter(r => r.bothSources || r.source === '한경+네이버').length;
      const hkCnt = allDay.filter(r => String(r.source || '').includes('한경')).length;
      const nvCnt = allDay.filter(r => String(r.source || '').includes('네이버')).length;
      const updAt = (INDUSTRY_REPORTS_DATA && INDUSTRY_REPORTS_DATA.updatedAt) ? INDUSTRY_REPORTS_DATA.updatedAt : '-';

      document.getElementById('pageTitle').textContent = '🏭 산업 리포트 (중요도순 · Top Pick 정리)';
      document.getElementById('pageSubtitle').textContent = `한경 컨센서스 · 네이버 금융 통합 수집 · 리포트 내 Top Pick·최선호주 국내기업 자동 추출 · 매일 2회(09:15 · 16:03) 자동 업데이트`;
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">📅 ${{currentIndDate || '-'}} 기준</span>
        <span class="meta-pill">🕒 업데이트: ${{updAt}}</span>
        <span class="meta-pill up clickable" onclick="setIndGradeFilter('CORE')">🔥 핵심 ${{coreCnt}}건</span>
        <span class="meta-pill clickable" style="background:#fef3c7; color:#b45309; border-color:#fcd34d;" onclick="toggleIndOnlyTopPick()">🎯 탑픽 제시 ${{tpRepCnt}}건</span>
        <span class="meta-pill clickable" style="background:#dbeafe; color:#1d4ed8; border-color:#93c5fd;" onclick="setIndGradeFilter('TOP')">⭐ 주목 ${{notableCnt}}건</span>
        <span class="meta-pill">🌐 한경 ${{hkCnt}} · 💚 네이버 ${{nvCnt}}${{bothCnt ? ` (동시 ${{bothCnt}})` : ''}}</span>
      `;

      const q = (document.getElementById('indSearchInput')?.value || '').trim().toLowerCase();
      const secF = document.getElementById('indSectorSelect')?.value || '';
      const srcF = document.getElementById('indSourceSelect')?.value || '';
      const sortBy = document.getElementById('indSortSelect')?.value || 'importance';

      const _indMatchText = (r) => `${{r.title || ''}} ${{r.sector || ''}} ${{r.broker || ''}} ${{r.analyst || ''}} ${{(r.summary || []).join(' ')}} ${{r.topPickNote || ''}} ${{(r.topPicks || []).map(p => p.name).join(' ')}} ${{(r.mentionedStocks || []).map(s => s.name).join(' ')}}`.toLowerCase();

      let items = allDay.slice();
      if (q) {{
        // 검색어가 있으면 현재 날짜 우선, 없으면 전체 보관 기간 검색
        const inDay = items.filter(r => _indMatchText(r).includes(q));
        if (inDay.length > 0) {{
          items = inDay;
        }} else {{
          const across = [];
          IND_DATES.forEach(dt => {{
            (IND_BY_DATE[dt] || []).forEach(r => {{
              if (_indMatchText(r).includes(q)) {{
                across.push(r);
              }}
            }});
          }});
          items = across;
        }}
      }}
      if (secF) items = items.filter(r => (r.sector || '기타 산업') === secF);
      if (srcF === 'BOTH') items = items.filter(r => r.bothSources || r.source === '한경+네이버');
      else if (srcF === 'HK') items = items.filter(r => String(r.source || '').includes('한경'));
      else if (srcF === 'NV') items = items.filter(r => String(r.source || '').includes('네이버'));
      if (currentIndGrade === 'CORE') items = items.filter(r => r.importanceGrade === 'CORE');
      else if (currentIndGrade === 'TOP') items = items.filter(r => r.importanceGrade === 'CORE' || r.importanceGrade === 'NOTABLE');
      if (currentIndOnlyTopPick) items = items.filter(r => (r.topPicks || []).length > 0);
      if (currentIndHideRoutine) items = items.filter(r => !r.isRoutine);

      if (sortBy === 'pages') {{
        items.sort((a, b) => (b.pageCount || 0) - (a.pageCount || 0) || (b.importanceScore || 0) - (a.importanceScore || 0));
      }} else if (sortBy === 'reads') {{
        items.sort((a, b) => (b.readCount || 0) - (a.readCount || 0) || (b.importanceScore || 0) - (a.importanceScore || 0));
      }} else if (sortBy === 'sector') {{
        items.sort((a, b) => String(a.sector || '').localeCompare(String(b.sector || ''), 'ko') || (b.importanceScore || 0) - (a.importanceScore || 0));
      }} else {{
        items.sort((a, b) => (b.importanceScore || 0) - (a.importanceScore || 0) || (b.pageCount || 0) - (a.pageCount || 0));
      }}

      const cntLbl = document.getElementById('indCountLabel');
      if (cntLbl) cntLbl.textContent = `표시: ${{items.length}} / ${{allDay.length}}건`;

      // 상단 핵심 산업 브리핑 TOP 요약 박스 + 오늘의 Top Pick 국내기업 종합
      const topBox = document.getElementById('indTopBriefing');
      if (topBox) {{
        if (!allDay.length) {{
          topBox.innerHTML = '';
        }} else {{
          const secMap = {{}};
          const tpAgg = {{}};
          allDay.forEach(r => {{
            (r.topPicks || []).forEach(p => {{
              if (!p || !p.code) return;
              if (!tpAgg[p.code]) tpAgg[p.code] = {{ name: p.name, code: p.code, cnt: 0, role: p.role || 'Top Pick' }};
              tpAgg[p.code].cnt += 1;
            }});
            if (r.isRoutine) return;
            const s = r.sector || '기타 산업';
            secMap[s] = (secMap[s] || 0) + 1;
          }});
          const topSecs = Object.entries(secMap).sort((a, b) => b[1] - a[1]).slice(0, 6);
          const secChips = topSecs.map(([s, c]) => `<button type="button" class="ind-focus-chip" onclick="filterIndBySector('${{escapeHtml(s)}}')">${{escapeHtml(s)}} · ${{c}}건${{secF === s ? ' ✓' : ''}}</button>`).join('');
          const topPicksDay = Object.values(tpAgg).sort((a, b) => b.cnt - a.cnt).slice(0, 14);
          const tpDayChips = topPicksDay.map(p =>
            `<button type="button" class="ind-top-tp-chip" data-live-code="${{p.code}}" data-live-name="${{escapeHtml(p.name)}}" onclick="filterIndByStockQuery('${{escapeHtml(p.name)}}')" title="클릭하면 ${{escapeHtml(p.name)}} 추천 산업 리포트만 모아보기">${{escapeHtml(p.name)}}${{p.cnt > 1 ? ` ×${{p.cnt}}` : ''}}</button>`
          ).join('');
          const top3 = allDay.slice(0, 3);
          const top3Html = top3.map((r, i) => {{
            const firstLine = ((r.summary && r.summary[0]) || r.title || '').slice(0, 68);
            const t3Picks = (r.topPicks || []).slice(0, 3).map(p => p.name).join(' · ');
            return `<div class="ind-top3-item" onclick="scrollToIndCard('ind-card-idx-${{i}}')">
              <div style="display:flex; align-items:center; justify-content:space-between; gap:6px; margin-bottom:4px; font-size:11px; color:#bfdbfe; font-weight:800;">
                <span>🏆 핵심 TOP ${{i + 1}} · ${{escapeHtml(r.sector || '산업')}}</span>
                <span style="color:#fde68a;">${{r.importanceScore || 0}}점${{r.pageCount ? ` · ${{r.pageCount}}p` : ''}}</span>
              </div>
              <div style="font-size:12.8px; font-weight:900; color:#fff; line-height:1.35; margin-bottom:3px; word-break:keep-all;">${{escapeHtml(r.title || '-')}}</div>
              ${{t3Picks ? `<div style="font-size:11px; color:#fde047; font-weight:800; margin-bottom:2px;">🎯 Top Pick: ${{escapeHtml(t3Picks)}}</div>` : ''}}
              <div style="font-size:11px; color:#cbd5e1; line-height:1.35;">${{escapeHtml(r.broker || '')}} · ${{escapeHtml(firstLine)}}${{firstLine.length >= 68 ? '...' : ''}}</div>
            </div>`;
          }}).join('');
          topBox.innerHTML = `<div class="ind-top-card">
            <div class="ind-top-head">
              <div class="ind-top-title">🏆 ${{currentIndDate}} 핵심 산업 리포트 브리핑 (중요도 · Top Pick 우선 정리)</div>
              <span style="font-size:11.5px; color:#bfdbfe; font-weight:700;">매일 2회(09:15 · 16:03) 한경+네이버 자동 수집·요약</span>
            </div>
            ${{secChips ? `<div class="ind-focus-strip"><span style="font-size:11.5px; color:#cbd5e1; font-weight:800; align-self:center; margin-right:2px;">오늘 집중 산업:</span>${{secChips}}</div>` : ''}}
            ${{tpDayChips ? `<div class="ind-focus-strip" style="margin-top:4px;"><span style="font-size:11.5px; color:#fde047; font-weight:800; align-self:center; margin-right:2px;">🎯 오늘 Top Pick 국내기업:</span>${{tpDayChips}}</div>` : ''}}
            <div class="ind-top3-list">${{top3Html}}</div>
          </div>`;
        }}
      }}

      const listBox = document.getElementById('indReportsList');
      if (!listBox) return;
      if (!items.length) {{
        listBox.innerHTML = `<div class="usm-card" style="text-align:center; padding:36px 16px; color:#64748b; font-size:13.5px;">조건에 맞는 산업 리포트가 없습니다. 필터를 초기화하거나 다른 날짜를 선택해 주세요.</div>`;
        return;
      }}

      listBox.innerHTML = items.map((r, idx) => {{
        const gr = r.importanceGrade || 'NORMAL';
        const cardCls = gr === 'CORE' ? 'grade-core' : (gr === 'NOTABLE' ? 'grade-notable' : (r.isRoutine ? 'grade-routine' : ''));
        const grBadge = gr === 'CORE'
          ? `<span class="ind-grade-badge core">🔥 핵심 ${{r.importanceScore || 0}}점</span>`
          : (gr === 'NOTABLE'
            ? `<span class="ind-grade-badge notable">⭐ 주목 ${{r.importanceScore || 0}}점</span>`
            : `<span class="ind-grade-badge normal">${{r.isRoutine ? '정기체크' : '일반'}} ${{r.importanceScore || 0}}점</span>`);
        const src = String(r.source || '한경');
        const srcCls = (r.bothSources || src === '한경+네이버') ? 'both' : (src.includes('네이버') ? 'nv' : 'hk');
        const srcTxt = (r.bothSources || src === '한경+네이버') ? '★ 한경+네이버' : (src.includes('네이버') ? '💚 네이버' : '🌐 한경');
        const pageBadge = (r.pageCount && r.pageCount > 0)
          ? `<span style="background:#f1f5f9; color:#334155; font-weight:800; font-size:11px; padding:2px 7px; border-radius:6px;">📄 ${{r.pageCount}}p</span>`
          : '';
        const reasonsHtml = (r.importanceReasons || []).map(rs => `<span class="ind-reason-pill">${{escapeHtml(rs)}}</span>`).join('');
        const bullets = (r.summary && r.summary.length) ? r.summary : [r.title || '요약 없음'];
        const bulletsHtml = bullets.map(b => `<li>${{escapeHtml(b)}}</li>`).join('');

        // Top Pick / 추천 국내기업 전용 하이라이트 박스
        const topPicks = r.topPicks || [];
        let topPickBoxHtml = '';
        if (topPicks.length > 0) {{
          const tpChipsHtml = topPicks.map(p => {{
            const info = (typeof STOCK_LOOKUP !== 'undefined') ? STOCK_LOOKUP[p.code] : null;
            const scrMini = info
              ? `<button type="button" class="rep-scr-mini" style="margin-left:2px;" onclick="jumpToStockInScreener('${{p.code}}', '${{info.market}}')" title="${{info.market}} 스크리너 표에서 보기">표</button>`
              : '';
            return `<span style="display:inline-flex; align-items:center;"><a class="ind-tp-chip" href="https://stock.naver.com/domestic/stock/${{p.code}}/price" target="_blank" data-live-code="${{p.code}}" data-live-name="${{escapeHtml(p.name)}}">${{escapeHtml(p.name)}} <span class="ind-tp-role">${{escapeHtml(p.role || 'Top Pick')}}</span></a>${{scrMini}}</span>`;
          }}).join('');
          const rawNote = String(r.topPickNote || '').trim();
          const showNote = rawNote && !/^Top\\s*Picks?\\s*및\\s*관심종목\\s*\\*CP/i.test(rawNote);
          topPickBoxHtml = `<div class="ind-tp-box">
            <div class="ind-tp-head">
              <span class="ind-tp-label">🎯 제시 국내기업 (Top Pick · 추천주):</span>
              ${{tpChipsHtml}}
            </div>
            ${{showNote ? `<div class="ind-tp-note">“${{escapeHtml(rawNote)}}”</div>` : ''}}
          </div>`;
        }}

        const stocksHtml = (r.mentionedStocks || []).map(s =>
          `<a class="ind-stock-chip" href="https://stock.naver.com/domestic/stock/${{s.code}}/price" target="_blank" data-live-code="${{s.code}}" data-live-name="${{escapeHtml(s.name)}}">${{escapeHtml(s.name)}} ↗</a>`
        ).join('');
        const pdfBtn = r.pdf_url
          ? `<a class="rep-btn" href="${{r.pdf_url}}" target="_blank" style="background:#fef2f2; color:#b91c1c; border-color:#fecaca;">📄 PDF 원문</a>`
          : '';
        const nvBtn = r.naver_url
          ? `<a class="rep-btn" href="${{r.naver_url}}" target="_blank" style="background:#f0fdf4; color:#166534; border-color:#bbf7d0;">💚 네이버 원문</a>`
          : '';
        const readTxt = (r.readCount && r.readCount > 0) ? `<span>👀 조회 ${{Number(r.readCount).toLocaleString('ko-KR')}}</span>` : '';
        const analystTxt = r.analyst ? `<span>✍️ ${{escapeHtml(r.analyst)}}</span>` : '';
        const origIdx = allDay.indexOf(r);
        const domId = origIdx >= 0 ? `ind-card-idx-${{origIdx}}` : `ind-card-f-${{idx}}`;

        return `<article class="ind-rep-card ${{cardCls}}" id="${{domId}}">
          <div class="ind-rep-meta">
            <span class="ind-rank-num">#${{idx + 1}}</span>
            ${{grBadge}}
            <span class="ind-sector-pill" onclick="filterIndBySector('${{escapeHtml(r.sector || '기타 산업')}}')">🏭 ${{escapeHtml(r.sector || '기타 산업')}}</span>
            ${{pageBadge}}
            <span class="ind-src-pill ${{srcCls}}">${{srcTxt}}</span>
            ${{reasonsHtml}}
          </div>
          <div class="ind-rep-title">${{escapeHtml(r.title || '-')}}</div>
          <div class="ind-rep-sub">
            <span>🏢 ${{escapeHtml(r.broker || '-')}}</span>
            ${{analystTxt}}
            <span>📅 ${{escapeHtml(r.date || currentIndDate)}}</span>
            ${{readTxt}}
          </div>
          <ul class="ind-rep-bullets">${{bulletsHtml}}</ul>
          ${{topPickBoxHtml}}
          <div class="ind-rep-foot">
            <div class="ind-stocks-row">
              ${{stocksHtml ? `<span style="font-size:11px; color:#64748b; font-weight:700;">함께 언급된 종목:</span>${{stocksHtml}}` : (topPicks.length ? '<span style="font-size:11px; color:#b91c1c; font-weight:700;">🎯 상단 Top Pick 국내기업 참고</span>' : '<span style="font-size:11px; color:#94a3b8;">산업 전반 분석 리포트</span>')}}
            </div>
            <div class="ind-actions-row">
              ${{pdfBtn}}
              ${{nvBtn}}
            </div>
          </div>
        </article>`;
      }}).join('');
      bindTooltips();
      if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
    }}

    function selectReportsView(focusCode = '', filterChange = null, viewMode = null) {{
      closeMobileNav();
      currentViewMode = 'REPORTS';
      highlightReportCode = focusCode || '';
      if (viewMode === 'SHEET' || viewMode === 'CARDS') {{
        currentReportViewMode = viewMode;
      }} else if (focusCode) {{
        currentReportViewMode = 'CARDS';
      }}
      const bSheet = document.getElementById('btnRepViewSheet');
      const bCards = document.getElementById('btnRepViewCards');
      if (bSheet) bSheet.classList.toggle('active', currentReportViewMode === 'SHEET');
      if (bCards) bCards.classList.toggle('active', currentReportViewMode === 'CARDS');
      setScreenerVisibility(false);

      if (focusCode) {{
        const fc6 = String(focusCode).trim().padStart(6, '0');
        const matched = REPORTS_BY_CODE[fc6] || REPORTS_BY_CODE[focusCode];
        if (matched && matched.length > 0) {{
          const targetDt = matched[0]._bucketDate || matched[0].date || '';
          if (targetDt && REPORTS_BY_DATE[targetDt]) {{
            currentReportDate = targetDt;
            const dateSel = document.getElementById('repDateSelect');
            if (dateSel) dateSel.value = currentReportDate;
            refreshReportBrokers();
            updateReportDateNavButtons();
          }}
        }}
        document.getElementById('repSearchInput').value = '';
        document.getElementById('repBrokerSelect').value = '';
        document.getElementById('repChangeSelect').value = '';
      }} else if (filterChange !== null) {{
        document.getElementById('repChangeSelect').value = filterChange;
      }}
      updateReportsHeaderAndBadges();
      renderSidebar();
      renderReportsGrid();
      if (focusCode) {{
        const targetEl = document.querySelector(`[data-stock-code="${{focusCode}}"]`);
        if (targetEl) targetEl.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
      }}
      pushNavHistory();
    }}

    function jumpToStockInScreener(code, market) {{
      withSingleHistory(() => {{
        selectMarket(market);
        currentSheetIdx = 0;
        renderSheetTabs();
        document.getElementById('searchInput').value = code;
        document.getElementById('sectorSelect').value = '';
        document.getElementById('toneSelect').value = '';
        currentPage = 1;
        renderTable();
      }});
    }}

    function computeReportRankMeta(r) {{
      const info = STOCK_LOOKUP[r.stock_code] || null;
      const tpNum = parseFloat(String(r.target_price || '').replace(/,/g, ''));
      const hasTp = !isNaN(tpNum) && tpNum > 0;
      const curPrice = (info && info.price) ? info.price : (r.current_price || null);
      let gap = null;
      if (hasTp && curPrice && curPrice > 0) {{
        gap = ((tpNum - curPrice) / curPrice * 100);
      }} else if (r.upside_pct !== null && r.upside_pct !== undefined && !isNaN(Number(r.upside_pct))) {{
        gap = Number(r.upside_pct);
      }}
      const tpChgPct = (r.target_change_pct !== null && r.target_change_pct !== undefined && !isNaN(Number(r.target_change_pct)))
        ? Number(r.target_change_pct)
        : null;
      return {{
        info,
        tpNum,
        hasTp,
        curPrice,
        gap,
        tpChgPct,
        isTargetUp: r.target_change === '상향' ? 1 : 0,
        isEstUp: (info && info.hasEstUp) ? 1 : 0,
      }};
    }}

    let currentReportViewMode = 'SHEET'; // 'SHEET' | 'CARDS'
    const REPORT_COUNTS_3M = (REPORTS_DATA && REPORTS_DATA.reportCounts3m) ? REPORTS_DATA.reportCounts3m : {{}};
    const REPORT_HIST_3M = (REPORTS_DATA && REPORTS_DATA.reportHistory3m) ? REPORTS_DATA.reportHistory3m : {{}};

    function getReportCount3m(code) {{
      const cd = String(code || '').trim().padStart(6, '0');
      if (!cd) return 0;
      if (REPORT_COUNTS_3M[cd] !== undefined && REPORT_COUNTS_3M[cd] !== null) return Number(REPORT_COUNTS_3M[cd]) || 0;
      return (REPORTS_BY_CODE[cd] || []).length;
    }}

    function buildReport3mTooltip(code, name, cnt3m) {{
      const cd = String(code || '').trim().padStart(6, '0');
      const hist = REPORT_HIST_3M[cd];
      const titleLine = `[${{name || cd}} · 최근 3개월(90일) 발간 내역 · 총 ${{cnt3m}}회]`;
      if (Array.isArray(hist) && hist.length > 0) {{
        const maxShow = 22;
        const lines = hist.slice(0, maxShow).map(x => {{
          const dt = x[0] || '';
          const brk = x[1] || '-';
          let ttl = x[2] || '';
          if (ttl.length > 34) ttl = ttl.slice(0, 33) + '…';
          return `• ${{dt}} | ${{brk}}${{ttl ? ' — ' + ttl : ''}}`;
        }});
        if (hist.length > maxShow) lines.push(`… 외 ${{hist.length - maxShow}}건`);
        return `${{titleLine}}\\n${{lines.join('\\n')}}`;
      }}
      const localReps = REPORTS_BY_CODE[cd] || [];
      if (localReps.length > 0) {{
        const lines = localReps.slice(0, 12).map(r => `• ${{r.date || ''}} | ${{r.broker || '-'}} — ${{r.title || ''}}`);
        return `${{titleLine}}\\n${{lines.join('\\n')}}`;
      }}
      return titleLine;
    }}

    function getWeeklyCombinedFlowMap(refDate) {{
      const empty = {{ wkKey: '', weekRange: '', weekLabel: '', map: {{}} }};
      if (!FLOW_DATA || !Array.isArray(FLOW_DATA.weeks) || !FLOW_DATA.weeks.length || !FLOW_DATA.byWeek) return empty;
      const weeks = FLOW_DATA.weeks;
      let wkKey = weeks[0];
      if (refDate && refDate !== 'ALL' && /^\\d{{4}}-\\d{{2}}-\\d{{2}}$/.test(refDate)) {{
        const found = weeks.find(w => w <= refDate);
        if (found) wkKey = found;
      }}
      const snap = FLOW_DATA.byWeek[wkKey];
      if (!snap || !snap.investors) return empty;

      const sDt = snap.startDate || wkKey;
      const eDt = snap.endDate || wkKey;
      const fmtMD = (s) => (s && s.length >= 10) ? `${{s.slice(5, 7)}}/${{s.slice(8, 10)}}` : s;
      const weekRange = (sDt && eDt && sDt !== eDt) ? `${{fmtMD(sDt)}}~${{fmtMD(eDt)}}` : fmtMD(wkKey);
      const weekLabel = snap.weekLabel || `${{sDt}} ~ ${{eDt}}`;
      const mcapMap = FLOW_DATA.marketCaps || {{}};
      const invDefs = [
        {{ key: 'foreign', tag: '외', full: '외국인' }},
        {{ key: 'pension', tag: '연', full: '연기금' }},
        {{ key: 'private', tag: '사', full: '사모펀드' }},
      ];
      const byCode = {{}};
      invDefs.forEach(def => {{
        const invObj = snap.investors[def.key] || {{}};
        ['buy', 'sell'].forEach(side => {{
          (invObj[side] || []).forEach(it => {{
            const cd = String(it.code || '').trim().padStart(6, '0');
            if (!cd) return;
            let amt = Number(it.netAmt) || 0;
            if (side === 'sell' && amt > 0) amt = -amt;
            else if (side === 'buy' && amt < 0) amt = Math.abs(amt);
            if (!byCode[cd]) {{
              byCode[cd] = {{ total: 0, parts: {{ foreign: 0, pension: 0, private: 0 }}, has: {{ foreign: false, pension: false, private: false }} }};
            }}
            byCode[cd].parts[def.key] += amt;
            byCode[cd].has[def.key] = true;
            byCode[cd].total += amt;
          }});
        }});
      }});
      Object.keys(byCode).forEach(cd => {{
        const mc = Number(mcapMap[cd]);
        byCode[cd].mcapPct = (mc && mc > 0) ? (byCode[cd].total / mc * 100.0) : null;
      }});
      return {{ wkKey, weekRange, weekLabel, map: byCode }};
    }}

    function setReportViewMode(mode) {{
      currentReportViewMode = (mode === 'CARDS') ? 'CARDS' : 'SHEET';
      const b2 = document.getElementById('btnRepViewSheet');
      const b3 = document.getElementById('btnRepViewCards');
      if (b2) b2.classList.toggle('active', currentReportViewMode === 'SHEET');
      if (b3) b3.classList.toggle('active', currentReportViewMode === 'CARDS');
      updateReportsHeaderAndBadges();
      renderSidebar();
      renderReportsGrid();
      pushNavHistory();
    }}

    function scrollToReportCard(cardId) {{
      if (currentReportViewMode !== 'CARDS') {{
        setReportViewMode('CARDS');
      }}
      const el = document.getElementById(cardId);
      if (el) {{
        el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
        el.classList.add('highlight');
        setTimeout(() => el.classList.remove('highlight'), 2200);
      }}
    }}

    function renderReportsGrid() {{
      const q = document.getElementById('repSearchInput').value.trim().toLowerCase();
      const brokerF = document.getElementById('repBrokerSelect').value;
      const chgF = document.getElementById('repChangeSelect').value;
      const sortMode = document.getElementById('repSortSelect') ? document.getElementById('repSortSelect').value : 'priority';
      const isGlobalSearch = q.length > 0 && currentReportDate !== 'ALL';
      const reps = isGlobalSearch ? getAllStoredReportsList() : getActiveReportsList();
      const wkFlowCtx = getWeeklyCombinedFlowMap(isGlobalSearch ? '' : currentReportDate);

      let items = reps.map((r, origIdx) => {{
        const cd6 = String(r.stock_code || '').trim().padStart(6, '0');
        return {{
          r,
          origIdx,
          meta: computeReportRankMeta(r),
          cnt3m: getReportCount3m(r.stock_code),
          wkFlow: wkFlowCtx.map[cd6] || null,
        }};
      }}).filter(({{ r }}) => {{
        if (brokerF && r.broker !== brokerF) return false;
        if (chgF && r.target_change !== chgF) return false;
        if (q) {{
          const hay = [r.stock_name, r.stock_code, r.broker, r.analyst, r.title, r.date, ...(r.summary || [])].join(' ').toLowerCase();
          if (!hay.includes(q)) return false;
        }}
        return true;
      }});

      const gapVal = (m) => (m.gap !== null && !isNaN(m.gap)) ? m.gap : -999999;
      const raiseVal = (m) => (m.tpChgPct !== null && !isNaN(m.tpChgPct)) ? m.tpChgPct : -999999;
      if (sortMode === 'priority') {{
        // 1순위: 목표가 상향 (그 중에서도 상향율이 높은 기업 우선!)
        // 2순위: 예상이익 상향
        // 3순위: 괴리율 큰 순서 (동률 시 최신 날짜 우선)
        items.sort((a, b) => {{
          if (b.meta.isTargetUp !== a.meta.isTargetUp) return b.meta.isTargetUp - a.meta.isTargetUp;
          if (a.meta.isTargetUp === 1 && b.meta.isTargetUp === 1) {{
            const dr = raiseVal(b.meta) - raiseVal(a.meta);
            if (dr !== 0) return dr;
          }}
          if (b.meta.isEstUp !== a.meta.isEstUp) return b.meta.isEstUp - a.meta.isEstUp;
          const dg = gapVal(b.meta) - gapVal(a.meta);
          if (dg !== 0) return dg;
          const dd = String(b.r.date || '').localeCompare(String(a.r.date || ''));
          if (dd !== 0) return dd;
          return a.origIdx - b.origIdx;
        }});
      }} else if (sortMode === 'wkFlow') {{
        items.sort((a, b) => {{
          const ha = a.wkFlow ? 1 : 0;
          const hb = b.wkFlow ? 1 : 0;
          if (hb !== ha) return hb - ha;
          if (ha && hb && b.wkFlow.total !== a.wkFlow.total) return b.wkFlow.total - a.wkFlow.total;
          return gapVal(b.meta) - gapVal(a.meta);
        }});
      }} else if (sortMode === 'cnt3m') {{
        items.sort((a, b) => {{
          if (b.cnt3m !== a.cnt3m) return b.cnt3m - a.cnt3m;
          return gapVal(b.meta) - gapVal(a.meta);
        }});
      }} else if (sortMode === 'gap') {{
        items.sort((a, b) => {{
          const dg = gapVal(b.meta) - gapVal(a.meta);
          return dg !== 0 ? dg : (a.origIdx - b.origIdx);
        }});
      }} else if (sortMode === 'estUp') {{
        items.sort((a, b) => {{
          if (b.meta.isEstUp !== a.meta.isEstUp) return b.meta.isEstUp - a.meta.isEstUp;
          const dg = gapVal(b.meta) - gapVal(a.meta);
          return dg !== 0 ? dg : (a.origIdx - b.origIdx);
        }});
      }}

      const countEl = document.getElementById('repCountLabel');
      if (isGlobalSearch) {{
        countEl.innerHTML = `<span style="color:#1d4ed8;">전체 보관기간(${{REPORT_DATES.length}}일) 검색: ${{items.length}}건</span>`;
      }} else {{
        countEl.textContent = `표시: ${{items.length}} / ${{reps.length}}건`;
      }}
      const sheetBox = document.getElementById('reportsSummarySheet');
      const grid = document.getElementById('reportsGrid');
      if (!items.length) {{
        if (sheetBox) sheetBox.innerHTML = '';
        grid.style.display = 'grid';
        grid.innerHTML = `<div style="grid-column:1/-1; text-align:center; padding:40px; color:#64748b; background:#fff; border-radius:10px; border:1px solid #e2e8f0;">조건에 맞는 기업 리포트가 없습니다.</div>`;
        return;
      }}

      // 1장의 장표 (한눈에 보기 요약 테이블)
      if (sheetBox) {{
        if (currentReportViewMode === 'CARDS') {{
          sheetBox.innerHTML = '';
        }} else {{
          const upN = items.filter(x => x.r.target_change === '상향').length;
          const newN = items.filter(x => x.r.target_change === '신규').length;
          const dnN = items.filter(x => x.r.target_change === '하향').length;
          const flowBuyCodes = new Set(items.filter(x => x.wkFlow && x.wkFlow.total > 0).map(x => x.r.stock_code));
          const flowSellCodes = new Set(items.filter(x => x.wkFlow && x.wkFlow.total < 0).map(x => x.r.stock_code));
          const dateTag = isGlobalSearch
            ? `전체 검색 결과`
            : (currentReportDate === 'ALL' ? `최근 ${{REPORT_DATES.length}}일 전체` : `${{currentReportDate || REPORTS_DATA.date || '-'}} 발간`);
          const fmtEokInt = (v) => `${{v > 0 ? '+' : ''}}${{Math.round(v).toLocaleString('ko-KR')}}억`;
          const sheetRows = items.map(({{ r, meta, cnt3m, wkFlow }}, idx) => {{
            const {{ info, tpNum, hasTp, gap }} = meta;
            const chg = r.target_change || '유지';
            const tpPct = meta.tpChgPct;
            const prevTp = (r.prev_target_price && !isNaN(Number(r.prev_target_price))) ? Math.round(Number(r.prev_target_price)) : null;
            const curTp = hasTp ? Math.round(tpNum) : null;
            let tpHtml = '<span style="color:#94a3b8;">미제시</span>';
            if (chg === '상향') {{
              const pctStr = tpPct !== null ? ` (+${{Math.abs(tpPct).toFixed(1)}}%)` : '';
              if (prevTp && curTp) {{
                tpHtml = `<span class="rep-tp-old">${{prevTp.toLocaleString('ko-KR')}}</span><span class="rep-tp-up">→ ${{curTp.toLocaleString('ko-KR')}}원${{pctStr}}</span>`;
              }} else if (curTp) {{
                tpHtml = `<span class="rep-tp-up">▲ ${{curTp.toLocaleString('ko-KR')}}원${{pctStr || ' (상향)'}}</span>`;
              }} else {{
                tpHtml = `<span class="rep-tp-up">▲ 목표가 상향</span>`;
              }}
            }} else if (chg === '하향') {{
              const pctStr = tpPct !== null ? ` (-${{Math.abs(tpPct).toFixed(1)}}%)` : '';
              if (prevTp && curTp) {{
                tpHtml = `<span class="rep-tp-old">${{prevTp.toLocaleString('ko-KR')}}</span><span class="rep-tp-down">→ ${{curTp.toLocaleString('ko-KR')}}원${{pctStr}}</span>`;
              }} else if (curTp) {{
                tpHtml = `<span class="rep-tp-down">▼ ${{curTp.toLocaleString('ko-KR')}}원${{pctStr || ' (하향)'}}</span>`;
              }} else {{
                tpHtml = `<span class="rep-tp-down">▼ 목표가 하향</span>`;
              }}
            }} else if (chg === '신규') {{
              tpHtml = curTp ? `<span class="rep-tp-new">★ ${{curTp.toLocaleString('ko-KR')}}원 (신규)</span>` : `<span class="rep-tp-new">★ 신규편입</span>`;
            }} else if (curTp) {{
              tpHtml = `<span style="font-weight:700; color:#334155;">${{curTp.toLocaleString('ko-KR')}}원</span> <span style="font-size:10.5px; color:#94a3b8;">(${{escapeHtml(chg)}})</span>`;
            }}
            const gapHtml = (gap !== null && !isNaN(gap))
              ? `<span class="${{gap >= 0 ? 'pct-up' : 'pct-down'}}" style="font-weight:800;">${{gap >= 0 ? '+' : ''}}${{gap.toFixed(1)}}%</span>`
              : '<span style="color:#cbd5e1;">-</span>';
            let flowHtml = '<span style="color:#cbd5e1;" title="주간 외국인·연기금·사모펀드 순매수/순매도 상위 25권 외">-</span>';
            if (wkFlow) {{
              const isBuy = wkFlow.total >= 0;
              const sumCls = isBuy ? 'buy' : 'sell';
              const mcapTxt = (wkFlow.mcapPct !== null && !isNaN(wkFlow.mcapPct))
                ? `<span class="rep-flow-mcap">(${{wkFlow.mcapPct >= 0 ? '+' : ''}}${{wkFlow.mcapPct.toFixed(2)}}%)</span>`
                : '';
              const pTags = [];
              const tipParts = [];
              [
                {{ key: 'foreign', tag: '외', full: '외국인' }},
                {{ key: 'pension', tag: '연', full: '연기금' }},
                {{ key: 'private', tag: '사', full: '사모펀드' }},
              ].forEach(def => {{
                if (wkFlow.has[def.key]) {{
                  const v = wkFlow.parts[def.key];
                  const cls = v >= 0 ? 'buy' : 'sell';
                  const vInt = Math.round(v);
                  pTags.push(`<span class="rep-flow-p ${{cls}}">${{def.tag}}${{vInt > 0 ? '+' : ''}}${{vInt.toLocaleString('ko-KR')}}</span>`);
                  tipParts.push(`${{def.full}} ${{fmtEokInt(v)}}`);
                }}
              }});
              const tipMcap = (wkFlow.mcapPct !== null && !isNaN(wkFlow.mcapPct))
                ? ` · 시총대비 ${{wkFlow.mcapPct >= 0 ? '+' : ''}}${{wkFlow.mcapPct.toFixed(2)}}%`
                : '';
              const tipTxt = `[주간 3주체 합산 · ${{wkFlowCtx.weekLabel}}] 합계 ${{fmtEokInt(wkFlow.total)}} (${{tipParts.join(' / ')}})${{tipMcap}}`;
              flowHtml = `<div class="rep-flow-cell" title="${{escapeHtml(tipTxt)}}">
                <div class="rep-flow-sum ${{sumCls}}">${{fmtEokInt(wkFlow.total)}}${{mcapTxt}}</div>
                <div class="rep-flow-parts">${{pTags.join('')}}</div>
              </div>`;
            }}
            const c3Cls = cnt3m >= 10 ? 'hi' : (cnt3m >= 5 ? 'mid' : 'low');
            const c3Txt = cnt3m > 0 ? `${{cnt3m >= 10 ? '🔥 ' : ''}}${{cnt3m}}회` : '-';
            const cardDomId = `rep-card-item-${{idx}}`;
            const miniTags = [];
            if (info && info.passed) miniTags.push('<span style="color:#15803d; font-weight:800; font-size:10.5px;">★</span>');
            if (info && info.hasEstUp) miniTags.push('<span style="color:#dc2626; font-weight:800; font-size:10px;">▲</span>');
            if (r.after18) miniTags.push('<span style="background:#ede9fe; color:#6d28d9; font-size:9.5px; font-weight:700; padding:0 4px; border-radius:3px; margin-left:3px;">18시↑</span>');
            const srcTag = r.source === '네이버'
              ? '<span style="background:#dcfce7; color:#15803d; font-size:9.5px; font-weight:800; padding:0 4px; border-radius:3px; margin-left:4px;">N</span>'
              : '<span style="background:#fef3c7; color:#92400e; font-size:9.5px; font-weight:800; padding:0 4px; border-radius:3px; margin-left:4px;">한</span>';
            const pdfMini = r.pdf_url ? ` <a href="${{r.pdf_url}}" target="_blank" style="font-size:10.5px; color:#b91c1c; font-weight:700; text-decoration:none; margin-left:4px;" title="원문 PDF 열기">[PDF]</a>` : '';
            const scrMiniBtn = info
              ? `<button type="button" class="rep-scr-mini" onclick="jumpToStockInScreener('${{r.stock_code}}', '${{info.market}}')" title="${{info.market}} 스크리너에서 이 종목 바로 보기">📊 표</button>`
              : '';
            return `<tr class="${{chg === '상향' ? 'row-up' : ''}}">
              <td class="ctr" style="color:#94a3b8; font-weight:700; width:34px;">${{idx + 1}}</td>
              <td style="white-space:nowrap;">
                <a class="rep-sheet-link" data-live-code="${{r.stock_code}}" href="https://finance.naver.com/item/main.naver?code=${{r.stock_code}}" target="_blank" style="text-decoration:none;">${{escapeHtml(r.stock_name || '-')}}</a>
                ${{miniTags.join('')}}
                <span style="font-size:10.5px; color:#94a3b8; margin-left:2px;">${{escapeHtml(r.stock_code || '')}}</span>${{scrMiniBtn}}
              </td>
              <td>
                <span class="rep-sheet-link" style="font-weight:600;" onclick="scrollToReportCard('${{cardDomId}}')" title="클릭하면 리포트 상세 요약으로 이동">${{escapeHtml(r.title || '-')}}</span>${{pdfMini}}
              </td>
              <td style="white-space:nowrap; color:#334155; font-weight:600;">${{escapeHtml(r.broker || '-')}}${{srcTag}}</td>
              <td class="num">${{tpHtml}}</td>
              <td class="num">${{gapHtml}}</td>
              <td class="num">${{flowHtml}}</td>
              <td class="ctr"><span class="rep-3m-badge ${{c3Cls}}" style="cursor:help;" data-tip="${{escapeHtml(buildReport3mTooltip(r.stock_code, r.stock_name, cnt3m))}}">${{c3Txt}}</span></td>
            </tr>`;
          }}).join('');
          const repUpdTxt = (REPORTS_DATA && REPORTS_DATA.updatedAt) ? ` · 🕒 ${{REPORTS_DATA.updatedAt}} 업데이트` : '';
          const wkRangeBadge = wkFlowCtx.weekRange
            ? `<span style="color:#0f766e;" title="주간 외국인·연기금·사모펀드 합산 수급 기준 기간: ${{escapeHtml(wkFlowCtx.weekLabel)}}">🏦 주간3주체(${{wkFlowCtx.weekRange}}) 순매수 ${{flowBuyCodes.size}} · 순매도 ${{flowSellCodes.size}}종목</span>`
            : '';
          const wkColHead = wkFlowCtx.weekRange
            ? `주간 3주체 수급 <span style="font-size:10px; color:#64748b; font-weight:600;">(${{wkFlowCtx.weekRange}})</span>`
            : '주간 3주체 수급';
          sheetBox.innerHTML = `
            <div class="rep-sheet-card">
              <div class="rep-sheet-head">
                <div class="rep-sheet-title">📋 오늘의 리포트 한눈에 보기 (장표 · ${{dateTag}} · 총 ${{items.length}}건${{repUpdTxt}})</div>
                <div style="display:flex; gap:8px; flex-wrap:wrap; font-size:11.5px; font-weight:700; color:#475569;">
                  <span style="color:#dc2626;">▲ 목표가 상향 ${{upN}}건</span>
                  <span style="color:#6d28d9;">★ 신규 ${{newN}}건</span>
                  <span style="color:#2563eb;">▼ 하향 ${{dnN}}건</span>
                  ${{wkRangeBadge}}
                  <span style="color:#64748b;">· 제목 클릭 시 상세 카드로 이동</span>
                </div>
              </div>
              <div class="rep-sheet-wrap">
                <table class="rep-sheet-tbl">
                  <thead>
                    <tr>
                      <th class="ctr">#</th>
                      <th>종목명</th>
                      <th>리포트 제목</th>
                      <th>증권사</th>
                      <th class="num">목표가 변동 (이전 → 변경)</th>
                      <th class="num">괴리율</th>
                      <th class="num" title="키움 REST API 주간 외국인·연기금·사모펀드 합산 순매수/순매도(억) 및 주체별 내역">${{wkColHead}}</th>
                      <th class="ctr">최근 3개월 발간</th>
                    </tr>
                  </thead>
                  <tbody>${{sheetRows}}</tbody>
                </table>
              </div>
            </div>
          `;
        }}
      }}

      if (currentReportViewMode === 'SHEET') {{
        grid.style.display = 'none';
        grid.innerHTML = '';
        bindTooltips();
        if (typeof bindLiveQuotes === 'function') bindLiveQuotes();
        return;
      }}
      grid.style.display = 'grid';

      grid.innerHTML = items.map(({{ r, meta, cnt3m }}, idx) => {{
        const {{ info, tpNum, hasTp, curPrice, gap }} = meta;
        let upsideHtml = '';
        if (gap !== null && !isNaN(gap)) {{
          const gapCls = gap >= 0 ? 'pos' : 'neg';
          const priceTxt = curPrice ? `현재가 ${{Math.round(curPrice).toLocaleString('ko-KR')}}원 · ` : '';
          upsideHtml = `<div style="font-size:11.5px; color:#475569;">${{priceTxt}}괴리율 <span class="${{gapCls}}" style="font-size:12.5px;">${{gap >= 0 ? '+' : ''}}${{gap.toFixed(1)}}%</span></div>`;
        }} else if (curPrice) {{
          upsideHtml = `<div style="font-size:11px; color:#64748b;">현재가 ${{Math.round(curPrice).toLocaleString('ko-KR')}}원</div>`;
        }}

        const scrBadges = [];
        if (isGlobalSearch || currentReportDate === 'ALL') {{
          scrBadges.push(`<span class="rep-pill" style="background:#eff6ff; color:#1d4ed8; border:1px solid #bfdbfe;">📅 ${{escapeHtml(r.date || '')}}</span>`);
        }}
        if (info) {{
          scrBadges.push(`<span class="rep-pill" style="background:#f1f5f9; color:#334155;">${{info.market}}</span>`);
          if (info.hasEstUp) scrBadges.push(`<span class="rep-pill scr-up">▲예상이익상향</span>`);
          if (info.passed) scrBadges.push(`<span class="rep-pill scr-pass">★통과</span>`);
          if (info.seqGrowth) scrBadges.push(`<span class="rep-pill scr-seq">◆연속성장</span>`);
        }}

        const chg = r.target_change || '유지';
        const tpPct = meta.tpChgPct;
        let chgText = chg === '상향' ? '▲ 목표가상향' : (chg === '하향' ? '▼ 목표가하향' : (chg === '신규' ? '★ 신규' : chg));
        if (chg === '상향' && tpPct !== null) {{
          chgText = `▲ 목표가 +${{Math.abs(tpPct).toFixed(1)}}%`;
        }} else if (chg === '하향' && tpPct !== null) {{
          chgText = `▼ 목표가 -${{Math.abs(tpPct).toFixed(1)}}%`;
        }}
        const prevTpTip = (r.prev_target_price && hasTp)
          ? `data-tip="직전 목표가 ${{Math.round(r.prev_target_price).toLocaleString('ko-KR')}}원 → ${{Math.round(tpNum).toLocaleString('ko-KR')}}원${{tpPct !== null ? ' (' + (tpPct >= 0 ? '+' : '') + tpPct.toFixed(1) + '%)' : ''}}"`
          : '';
        const hlCls = (highlightReportCode && highlightReportCode === r.stock_code) ? 'highlight' : '';
        const summaryLis = (r.summary || []).map(s => `<li>${{escapeHtml(s)}}</li>`).join('');
        const naverUrl = `https://finance.naver.com/item/main.naver?code=${{r.stock_code}}`;
        const fnUrl = `https://wcomp.fnguide.com/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd=${{r.stock_code}}`;

        return `<div class="rep-card ${{hlCls}}" id="rep-card-item-${{idx}}" data-stock-code="${{r.stock_code}}">
          <div class="rep-card-head">
            <div class="rep-stock-title">
              <a class="rep-stock-name" data-live-code="${{r.stock_code}}" href="${{naverUrl}}" target="_blank" style="text-decoration:none; color:inherit;" onmouseover="this.style.color='#2563eb';this.style.textDecoration='underline'" onmouseout="this.style.color='inherit';this.style.textDecoration='none'">${{escapeHtml(r.stock_name || '기업명')}}</a>
              <span class="rep-code">(${{escapeHtml(r.stock_code || '-')}})</span>
              <span class="rep-pill chg-${{chg}}" ${{prevTpTip}}>${{chgText}}</span>
              ${{cnt3m > 0 ? `<span class="rep-3m-badge ${{cnt3m >= 10 ? 'hi' : (cnt3m >= 5 ? 'mid' : 'low')}}" style="cursor:help;" data-tip="${{escapeHtml(buildReport3mTooltip(r.stock_code, r.stock_name, cnt3m))}}">📚 3개월 ${{cnt3m}}회</span>` : ''}}
              ${{scrBadges.join('')}}
            </div>
            <div class="rep-target-box">
              <div class="rep-target-price">${{(r.prev_target_price && hasTp && (chg === '상향' || chg === '하향')) ? `<span class="rep-tp-old">${{Math.round(Number(r.prev_target_price)).toLocaleString('ko-KR')}}</span>→ ` : ''}}${{hasTp ? '목표가 ' + Math.round(tpNum).toLocaleString('ko-KR') + '원' : '목표가 미제시'}} <span style="font-size:11.5px; color:#475569;">(${{escapeHtml(r.opinion || '-')}})</span></div>
              ${{upsideHtml}}
            </div>
          </div>
          <div class="rep-headline">${{escapeHtml(r.title || '')}}</div>
          <div class="rep-meta-row">
            <span>🏢 <strong>${{escapeHtml(r.broker || '-')}}</strong></span>
            ${{r.analyst ? `<span>✍️ ${{escapeHtml(r.analyst)}}</span>` : ''}}
            <span>📅 ${{escapeHtml(r.date || '-')}}</span>
            ${{r.after18 ? `<span style="padding:1px 6px; border-radius:4px; font-weight:700; font-size:10.5px; background:#ede9fe; color:#6d28d9;" title="원문 작성일: ${{escapeHtml(r.orig_date || '')}} (18시 이후 등록 → 다음 영업일 편입)">🌙 전일 18시↑</span>` : ''}}
            <span style="margin-left:auto; padding:1px 6px; border-radius:4px; font-weight:800; font-size:10.5px; ${{r.source === '네이버' ? 'background:#dcfce7; color:#15803d;' : 'background:#fef3c7; color:#92400e;'}}">${{r.source === '네이버' ? '네이버' : '한경'}}</span>
          </div>
          <ul class="rep-summary-list">${{summaryLis}}</ul>
          <div class="rep-card-foot">
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
              ${{r.pdf_url ? `<a class="rep-btn pdf" href="${{r.pdf_url}}" target="_blank">📄 원문 PDF 보기</a>` : ''}}
              ${{r.naver_url ? `<a class="rep-btn" href="${{r.naver_url}}" target="_blank">💚 네이버 원문</a>` : ''}}
              <a class="rep-btn" href="${{naverUrl}}" target="_blank">네이버 금융</a>
              <a class="rep-btn" href="${{fnUrl}}" target="_blank">에프앤가이드</a>
            </div>
            ${{info ? `<button class="rep-btn scr" onclick="jumpToStockInScreener('${{r.stock_code}}', '${{info.market}}')">📊 ${{info.market}} 표에서 보기</button>` : ''}}
          </div>
        </div>`;
      }}).join('');
      bindTooltips();
    }}

    function selectMarket(mkt) {{
      currentViewMode = 'SCREENER';
      currentMarket = mkt;
      sortColIdx = -1;
      currentPage = 1;
      setScreenerVisibility(true);
      const d = DB[currentMarket];
      const activeCmpDate = d.activeCompareDate || d.baselineDate || '';
      const cmpTag = currentCompareMode === 'PREV'
        ? `어제(${{activeCmpDate}})`
        : `${{activeCmpDate || '11/18'}} 기준`;

      document.getElementById('pageTitle').textContent = `${{currentMarket}} 상위 200`;
      document.getElementById('pageSubtitle').textContent = '영업이익 성장 · 수익성 · 예상이익 변동 스크리너';
      renderTopDateChip();
      updateCompareModeUI();

      const basePill = activeCmpDate ? `<span class="meta-pill" style="background:#f1f5f9; color:#334155;">📌 비교기준: ${{cmpTag}}</span>` : '';
      document.getElementById('metaBadges').innerHTML = `
        <span class="meta-pill">🕒 업데이트: ${{d.updatedAt}}</span>
        ${{basePill}}
        <span class="meta-pill up clickable" onclick="selectSheetByName('7_예상이익상향')" title="${{cmpTag}} 대비 예상이익 상향 기업 탭으로 바로 이동">▲ 예상이익 상향 ${{d.upCount}}셀</span>
        <span class="meta-pill down clickable" onclick="selectSheetByName('8_예상이익하향')" title="${{cmpTag}} 대비 예상이익 하향 기업 탭으로 바로 이동">▼ 예상이익 하향 ${{d.downCount}}셀</span>
      `;

      if (currentSheetIdx >= d.sheets.length) currentSheetIdx = 0;
      renderSidebar();
      renderSheetTabs();
      populateSectorFilter();
      renderTable();
      pushNavHistory();
    }}

    function updateCompareModeUI() {{
      const d = DB[currentMarket] || DB[marketKeys[0]];
      const bBase = document.getElementById('btnCmpBase');
      const bPrev = document.getElementById('btnCmpPrev');
      const baseDt = (d && d.baseCompare && d.baseCompare.date) ? d.baseCompare.date : '2026-11-18';
      const prevDt = (d && d.prevCompare && d.prevCompare.date) ? d.prevCompare.date : '';
      if (bBase) {{
        bBase.classList.toggle('active', currentCompareMode === 'BASE');
        bBase.textContent = `📌 ${{baseDt.slice(5).replace('-', '/')}} 기준`;
      }}
      if (bPrev) {{
        bPrev.classList.toggle('active', currentCompareMode === 'PREV');
        bPrev.textContent = prevDt ? `🕒 어제(${{prevDt.slice(5).replace('-', '/')}}) 기준` : `🕒 어제 기준`;
        bPrev.disabled = !prevDt;
      }}
      const leg = document.getElementById('cellLegendLabel');
      if (leg) {{
        const curLbl = currentCompareMode === 'PREV'
          ? (prevDt ? `어제 ${{(prevDt.slice(5).replace('-', '/'))}} 기준` : '어제 기준')
          : `${{baseDt.slice(5).replace('-', '/')}} 기준`;
        leg.textContent = `셀 변동(${{curLbl}}):`;
      }}
      const ts = document.getElementById('toneSelect');
      if (ts) {{
        const shortLbl = currentCompareMode === 'PREV'
          ? (prevDt ? `어제 ${{prevDt.slice(5).replace('-', '/')}} 기준` : '어제 기준')
          : `${{baseDt.slice(5).replace('-', '/')}} 기준`;
        const optMap = {{
          up: `▲ 예상이익 상향 전체 (${{shortLbl}})`,
          up5: `▲ 예상이익 +5% 이상 상향 (${{shortLbl}})`,
          up10: `▲▲ 예상이익 +10% 이상 대폭 상향 (${{shortLbl}})`,
          down: `▼ 예상이익 하향 전체 (${{shortLbl}})`,
          down5: `▼ 예상이익 -5% 이하 하향 (${{shortLbl}})`,
          down10: `▼▼ 예상이익 -10% 이하 대폭 하향 (${{shortLbl}})`,
        }};
        Array.from(ts.options).forEach(op => {{
          if (optMap[op.value]) op.textContent = optMap[op.value];
        }});
      }}
    }}

    function applyScreenerCompareAll(mode) {{
      marketKeys.forEach(mkt => {{
        const d = DB[mkt];
        if (!d) return;
        const cmpObj = (mode === 'PREV' && d.prevCompare && d.prevCompare.estimates && Object.keys(d.prevCompare.estimates).length > 0)
          ? d.prevCompare
          : d.baseCompare;
        if (!cmpObj || !cmpObj.estimates) return;
        const estMap = cmpObj.estimates;
        const cmpDate = cmpObj.date || '';
        const modeTag = (mode === 'PREV') ? `${{cmpDate}} 어제 기준` : `${{cmpDate}} 기준`;
        d.activeCompareDate = cmpDate;

        const cols = d.columns.map(c => c.name);
        const codeIdx = cols.indexOf('종목코드');
        const estIdxs = cols.map((c, i) => ((c.startsWith('OP_') || c.startsWith('연간OP_')) && c.endsWith('(E)')) ? i : -1).filter(i => i >= 0);

        let allUpCells = 0, allDownCells = 0;
        const allSheet = d.sheets.find(s => s.name === '1_전체') || d.sheets[0];

        d.sheets.forEach(s => {{
          if (s.name === '7_예상이익상향' || s.name === '8_예상이익하향') return;
          let sUp = 0, sDown = 0;
          s.rows.forEach(r => {{
            const cd = codeIdx >= 0 ? String(r.v[codeIdx] || '').trim() : '';
            const oldCols = cd ? estMap[cd] : null;
            const newTones = {{}};
            const newNotes = {{}};
            // 비-예상이익 셀에 기존 메모가 있다면 보존
            if (r.n) {{
              Object.keys(r.n).forEach(k => {{
                if (!estIdxs.includes(Number(k))) newNotes[k] = r.n[k];
              }});
            }}
            estIdxs.forEach(ci => {{
              const colName = cols[ci];
              const oldV = oldCols ? oldCols[colName] : undefined;
              const rawNew = r.v[ci];
              const newV = (rawNew !== null && rawNew !== undefined && rawNew !== '' && !isNaN(Number(rawNew))) ? Number(rawNew) : null;
              if (oldV === undefined || oldV === null || newV === null) return;
              const oldR = Math.round(Number(oldV) * 100) / 100;
              const newR = Math.round(newV * 100) / 100;
              if (newR !== oldR) {{
                const diff = newR - oldR;
                const pct = oldR !== 0 ? (diff / Math.abs(oldR) * 100.0) : null;
                const absP = pct !== null ? Math.abs(pct) : 0;
                const tier = absP >= 10.0 ? 3 : (absP >= 5.0 ? 2 : 1);
                const dir = newR > oldR ? 'up' : 'down';
                newTones[String(ci)] = `${{dir}}${{tier}}`;
                const pctStr = pct !== null ? ` (${{pct >= 0 ? '+' : ''}}${{pct.toFixed(2)}}%)` : '';
                const head = dir === 'up' ? '[예상이익 상향 ▲]' : '[예상이익 하향 ▼]';
                newNotes[String(ci)] = `${{head}}\\n  (비교: ${{modeTag}})\\n• 기준(${{cmpDate}}): ${{oldR.toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}\\n• 현재: ${{newR.toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}\\n• 증감: ${{diff >= 0 ? '+' : ''}}${{diff.toLocaleString('ko-KR', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }})}}${{pctStr}}`;
                if (dir === 'up') sUp += 1;
                else sDown += 1;
              }}
            }});
            r.t = Object.keys(newTones).length ? newTones : null;
            r.n = Object.keys(newNotes).length ? newNotes : null;
            if (s === allSheet && cd && STOCK_LOOKUP[cd]) {{
              STOCK_LOOKUP[cd].hasEstUp = r.t ? Object.values(r.t).some(v => String(v).startsWith('up')) : false;
            }}
          }});
          if (s === allSheet) {{
            allUpCells = sUp;
            allDownCells = sDown;
          }}
        }});

        d.upCount = allUpCells;
        d.downCount = allDownCells;

        if (allSheet) {{
          const upRows = allSheet.rows.filter(r => r.t && Object.values(r.t).some(v => String(v).startsWith('up')));
          upRows.sort((a, b) => Object.values(b.t || {{}}).filter(v => String(v).startsWith('up')).length - Object.values(a.t || {{}}).filter(v => String(v).startsWith('up')).length);
          const downRows = allSheet.rows.filter(r => r.t && Object.values(r.t).some(v => String(v).startsWith('down')));
          downRows.sort((a, b) => Object.values(b.t || {{}}).filter(v => String(v).startsWith('down')).length - Object.values(a.t || {{}}).filter(v => String(v).startsWith('down')).length);

          const s7 = d.sheets.find(s => s.name === '7_예상이익상향');
          if (s7) {{ s7.rows = upRows; s7.count = upRows.length; }}
          const s8 = d.sheets.find(s => s.name === '8_예상이익하향');
          if (s8) {{ s8.rows = downRows; s8.count = downRows.length; }}
        }}
      }});
      updateCompareModeUI();
    }}

    function setScreenerCompareMode(mode) {{
      const next = (mode === 'PREV') ? 'PREV' : 'BASE';
      currentCompareMode = next;
      applyScreenerCompareAll(currentCompareMode);
      if (currentViewMode === 'SCREENER') {{
        const d = DB[currentMarket];
        const activeCmpDate = d.activeCompareDate || d.baselineDate || '';
        const cmpTag = currentCompareMode === 'PREV' ? `어제(${{activeCmpDate}})` : `${{activeCmpDate || '11/18'}} 기준`;
        const basePill = activeCmpDate ? `<span class="meta-pill" style="background:#f1f5f9; color:#334155;">📌 비교기준: ${{cmpTag}}</span>` : '';
        document.getElementById('metaBadges').innerHTML = `
          <span class="meta-pill">🕒 업데이트: ${{d.updatedAt}}</span>
          ${{basePill}}
          <span class="meta-pill up clickable" onclick="selectSheetByName('7_예상이익상향')" title="${{cmpTag}} 대비 예상이익 상향 기업 탭으로 바로 이동">▲ 예상이익 상향 ${{d.upCount}}셀</span>
          <span class="meta-pill down clickable" onclick="selectSheetByName('8_예상이익하향')" title="${{cmpTag}} 대비 예상이익 하향 기업 탭으로 바로 이동">▼ 예상이익 하향 ${{d.downCount}}셀</span>
        `;
        renderSidebar();
        renderSheetTabs();
        currentPage = 1;
        renderTable();
      }}
      pushNavHistory();
    }}

    function selectSheetByName(targetName) {{
      const d = DB[currentMarket];
      const idx = d.sheets.findIndex(s => s.name === targetName);
      if (idx >= 0) selectSheet(idx);
    }}

    function renderSheetTabs() {{
      const d = DB[currentMarket];
      const box = document.getElementById('sheetTabs');
      box.innerHTML = d.sheets.map((s, idx) => {{
        const active = idx === currentSheetIdx ? 'active' : '';
        const extraCls = s.name === '7_예상이익상향' ? 'tab-up' : (s.name === '8_예상이익하향' ? 'tab-down' : '');
        const label = SHEET_LABELS[s.name] || s.name;
        return `<button class="sheet-btn ${{extraCls}} ${{active}}" onclick="selectSheet(${{idx}})">
          <span>${{label}}</span>
          <span class="sheet-count">${{s.count}}</span>
        </button>`;
      }}).join('');
    }}

    function selectSheet(idx) {{
      currentSheetIdx = idx;
      sortColIdx = -1;
      currentPage = 1;
      renderSidebar();
      renderSheetTabs();
      populateSectorFilter();
      renderTable();
      pushNavHistory();
    }}

    function populateSectorFilter() {{
      const d = DB[currentMarket];
      const sheet = d.sheets[currentSheetIdx];
      const cols = d.columns.map(c => c.name);
      const s1Idx = cols.indexOf('섹터1');
      const s2Idx = cols.indexOf('섹터2');
      const sectors = new Set();

      sheet.rows.forEach(r => {{
        if (s1Idx >= 0 && r.v[s1Idx]) sectors.add('섹터1:' + r.v[s1Idx]);
        if (s2Idx >= 0 && r.v[s2Idx]) sectors.add('섹터2:' + r.v[s2Idx]);
      }});

      const sel = document.getElementById('sectorSelect');
      const prev = sel.value;
      const sorted = Array.from(sectors).sort();
      sel.innerHTML = `<option value="">전체 섹터 (${{sorted.length}})</option>` +
        sorted.map(s => `<option value="${{s}}">${{s.replace(':', ' · ')}}</option>`).join('');
      if (sorted.includes(prev)) sel.value = prev;
    }}

    function toggleGroup(g) {{
      openGroups[g] = !openGroups[g];
      updateGroupButtons();
      renderTable();
    }}

    function toggleAllGroups() {{
      const anyClosed = !openGroups.A || !openGroups.B || !openGroups.E || !openGroups.C || !openGroups.D;
      openGroups.A = anyClosed;
      openGroups.B = anyClosed;
      openGroups.E = anyClosed;
      openGroups.C = anyClosed;
      openGroups.D = anyClosed;
      updateGroupButtons();
      renderTable();
    }}

    function updateGroupButtons() {{
      const labels = {{ A: '분기OP 상세', B: '분기YoY 상세', E: '가속폭 상세', C: '분기이익률 상세', D: '연간 상세' }};
      ['A', 'B', 'E', 'C', 'D'].forEach(g => {{
        const btn = document.getElementById('btnGrp' + g);
        const isOpen = openGroups[g];
        btn.classList.toggle('open', isOpen);
        btn.textContent = (isOpen ? '➖ ' : '➕ ') + labels[g];
      }});
      const allOpen = openGroups.A && openGroups.B && openGroups.E && openGroups.C && openGroups.D;
      const btnAll = document.getElementById('btnGrpAll');
      btnAll.classList.toggle('open', allOpen);
      btnAll.textContent = allOpen ? '📁 상세 전체 접기' : '📂 상세 전체 펼치기';
    }}

    function toggleFreeze() {{
      freezeOn = !freezeOn;
      const wrap = document.getElementById('tableWrap');
      const btn = document.getElementById('btnFreeze');
      wrap.classList.toggle('freeze-on', freezeOn);
      btn.classList.toggle('open', freezeOn);
      btn.textContent = freezeOn ? '📌 좌측 틀고정 ON' : '📌 좌측 틀고정 OFF';
    }}

    function onHeaderClick(colIdx) {{
      if (sortColIdx === colIdx) {{
        sortAsc = !sortAsc;
      }} else {{
        sortColIdx = colIdx;
        sortAsc = false;
      }}
      currentPage = 1;
      renderTable();
    }}

    const SHORT_HEADERS = {{
      "종목코드": "코드",
      "종목명": "종목명",
      "섹터1": "섹터1",
      "섹터2": "섹터2",
      "현재가": "현재가",
      "오늘등락율(%)": "등락\\n(%)",
      "52주최고가": "52주\\n최고가",
      "52주최고가대비하락률(%)": "고점대비\\n하락(%)",
      "52주최고가대비30%이상하락": "30%↓",
      "통과": "통과",
      "E3반등": "E3\\n반등",
      "통과+E3반등": "통과+\\nE3",
      "연속이익성장(연간+분기)": "연속\\n성장",
      "연속성장구간": "성장\\n구간",
      "성장조건": "성장\\n조건",
      "E3반등사유": "E3\\n사유",
      "분기OP_연속성장": "분기OP\\n연속",
      "OP성장률_최종대비E0(%)": "OP성장\\n(%)",
      "가속폭_E1-기준(%p)": "가속폭\\nE1-E0",
      "가속폭_E2-기준(%p)": "가속폭\\nE2-E0",
      "가속폭_E3-E2(%p)": "가속폭\\nE3-E2",
      "분기마진_기준<E1<E2": "분기\\n마진↑",
      "연간OP_성장률(%)": "연간OP\\n성장(%)",
      "연간OP_차년>당해": "연간OP\\n증가",
      "연간마진_개선폭(%p)": "연간마진\\n(%p)",
      "연간마진_차년>당해": "연간\\n마진↑"
    }};

    function getShortHeader(name) {{
      if (SHORT_HEADERS[name]) return SHORT_HEADERS[name];
      let s = name
        .replace(/^OP_20/, 'OP\\n')
        .replace(/^YoY_20/, 'YoY\\n')
        .replace(/^분기영업이익률_20/, '분기마진\\n')
        .replace(/^연간OP_20/, '연간OP\\n')
        .replace(/^연간영업이익률_20/, '연간마진\\n')
        .replace(/\\(기준,%\\)/g, '(기준)')
        .replace(/\\(E,%\\)/g, '(E)');
      return s;
    }}

    function formatCell(colName, val, rowVals, colIdx) {{
      if (val === null || val === undefined || val === '') return '<span class="badge-false">-</span>';
      if (typeof val === 'boolean') {{
        return val ? '<span class="badge-true">✔</span>' : '<span class="badge-false">-</span>';
      }}
      if (colName === '종목명') {{
        const code = rowVals[0] || '';
        const naverUrl = `https://finance.naver.com/item/main.naver?code=${{code}}`;
        const fnUrl = `https://wcomp.fnguide.com/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd=${{code}}`;
        const reps = REPORTS_BY_CODE[code] || [];
        let repBtn = '';
        if (reps.length > 0) {{
          const r0 = reps[0];
          const repTip = `[오늘의 기업 리포트 · ${{r0.broker}}]\\n${{r0.title}}\\n• 목표가: ${{r0.target_price}}원 (${{r0.target_change || r0.opinion}})\\n(클릭 시 리포트 요약 보기)`;
          repBtn = `<span class="rep-badge-link" onclick="selectReportsView('${{code}}')" data-tip="${{escapeHtml(repTip)}}">📄</span>`;
        }}
        const oh = OP_HIST_STOCKS[code];
        const titleAttr = (oh && oh.m) ? '' : `title="${{escapeHtml(String(val))}}"`;
        return `<strong ${{titleAttr}}>${{escapeHtml(String(val))}}</strong>
          <a class="ext-link" href="${{naverUrl}}" target="_blank" title="네이버 금융 열기">N</a>
          <a class="ext-link" href="${{fnUrl}}" target="_blank" title="에프앤가이드 열기">Fn</a>${{repBtn}}`;
      }}
      if (colName === '섹터1' || colName === '섹터2') {{
        const s = escapeHtml(String(val));
        return `<span title="${{s}}">${{s}}</span>`;
      }}
      if (colName === '연속성장구간') {{
        const s = String(val);
        if (s.includes('E3미집계')) return `<span title="${{escapeHtml(s)}}">E0~E2</span>`;
        return escapeHtml(s);
      }}
      if (typeof val === 'number') {{
        if (colName === '현재가' || colName === '52주최고가') {{
          return Math.round(val).toLocaleString('ko-KR');
        }}
        if (colName === '오늘등락율(%)') {{
          const cls = val > 0 ? 'pos' : (val < 0 ? 'neg' : '');
          const sign = val > 0 ? '+' : '';
          return `<span class="${{cls}}">${{sign}}${{val.toFixed(2)}}%</span>`;
        }}
        return val.toLocaleString('ko-KR', {{ minimumFractionDigits: 0, maximumFractionDigits: 2 }});
      }}
      return escapeHtml(String(val));
    }}

    function escapeHtml(s) {{
      return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }}

    function getAutoRevealColSet(sheet) {{
      const s = new Set();
      if (sheet && (sheet.name === '7_예상이익상향' || sheet.name === '8_예상이익하향')) {{
        const wantPrefix = sheet.name === '7_예상이익상향' ? 'up' : 'down';
        sheet.rows.forEach(r => {{
          if (!r.t) return;
          Object.entries(r.t).forEach(([colIdxStr, toneVal]) => {{
            if (String(toneVal).startsWith(wantPrefix)) s.add(parseInt(colIdxStr, 10));
          }});
        }});
      }}
      return s;
    }}

    function renderTable() {{
      const d = DB[currentMarket];
      const cols = d.columns;
      const sheet = d.sheets[currentSheetIdx];
      const autoRevealCols = getAutoRevealColSet(sheet);
      const thead = document.getElementById('tableHead');

      let trHtml = '<tr>';
      cols.forEach((c, idx) => {{
        if (c.group && !openGroups[c.group] && !autoRevealCols.has(idx)) return;
        const classes = [];
        if (idx <= 3) classes.push(`sticky-col-${{idx}}`);
        if (c.borderL) classes.push('b-left');
        if (c.borderR) classes.push('b-right');
        const sortIcon = (sortColIdx === idx) ? (sortAsc ? ' ▲' : ' ▼') : '';
        const shortLabel = getShortHeader(c.name);
        const fullTip = c.comment
          ? `[${{c.name}}]\\n${{c.comment}}`
          : (shortLabel.replace(/\\n/g, '') !== c.name ? `[${{c.name}}]` : '');
        if (fullTip) classes.push('has-tip');
        const commentAttr = fullTip ? `data-tip="${{escapeHtml(fullTip)}}"` : '';
        trHtml += `<th class="${{classes.join(' ')}}" onclick="onHeaderClick(${{idx}})" ${{commentAttr}}>${{escapeHtml(shortLabel)}}${{sortIcon}}</th>`;
      }});
      trHtml += '</tr>';
      thead.innerHTML = trHtml;

      renderTableBody();
      bindTooltips();
    }}

    function renderTableBody() {{
      const d = DB[currentMarket];
      const cols = d.columns;
      const sheet = d.sheets[currentSheetIdx];
      const tbody = document.getElementById('tableBody');

      const q = document.getElementById('searchInput').value.trim().toLowerCase();
      const secFilter = document.getElementById('sectorSelect').value;
      const toneFilter = document.getElementById('toneSelect').value;

      const s1Idx = cols.findIndex(c => c.name === '섹터1');
      const s2Idx = cols.findIndex(c => c.name === '섹터2');

      let filtered = sheet.rows.filter(r => {{
        if (q) {{
          const code = String(r.v[0] || '').toLowerCase();
          const name = String(r.v[1] || '').toLowerCase();
          const s1 = s1Idx >= 0 ? String(r.v[s1Idx] || '').toLowerCase() : '';
          const s2 = s2Idx >= 0 ? String(r.v[s2Idx] || '').toLowerCase() : '';
          if (!code.includes(q) && !name.includes(q) && !s1.includes(q) && !s2.includes(q)) return false;
        }}
        if (secFilter) {{
          const [secType, secVal] = secFilter.split(':');
          if (secType === '섹터1' && String(r.v[s1Idx] || '') !== secVal) return false;
          if (secType === '섹터2' && String(r.v[s2Idx] || '') !== secVal) return false;
        }}
        if (toneFilter) {{
          if (toneFilter.startsWith('qopd')) {{
            const cd = String(r.v[0] || '');
            const oh = OP_HIST_STOCKS[cd];
            const minLv = parseInt(toneFilter.replace('qopd', ''), 10) || 1;
            if (!oh || oh.lv > -minLv) return false;
          }} else if (toneFilter.startsWith('qop')) {{
            const cd = String(r.v[0] || '');
            const oh = OP_HIST_STOCKS[cd];
            const minLv = parseInt(toneFilter.replace('qop', ''), 10) || 1;
            if (!oh || oh.lv < minLv) return false;
          }} else {{
            if (!r.t) return false;
            const tones = Object.values(r.t);
            if (toneFilter === 'up' && !tones.some(t => t.startsWith('up'))) return false;
            if (toneFilter === 'up5' && !tones.some(t => t === 'up2' || t === 'up3')) return false;
            if (toneFilter === 'up10' && !tones.some(t => t === 'up3')) return false;
            if (toneFilter === 'down' && !tones.some(t => t.startsWith('down'))) return false;
            if (toneFilter === 'down5' && !tones.some(t => t === 'down2' || t === 'down3')) return false;
            if (toneFilter === 'down10' && !tones.some(t => t === 'down3')) return false;
          }}
        }}
        return true;
      }});

      if (sortColIdx >= 0) {{
        filtered = filtered.slice().sort((a, b) => {{
          const va = a.v[sortColIdx];
          const vb = b.v[sortColIdx];
          if (va === null || va === undefined) return 1;
          if (vb === null || vb === undefined) return -1;
          if (typeof va === 'number' && typeof vb === 'number') {{
            return sortAsc ? (va - vb) : (vb - va);
          }}
          return sortAsc
            ? String(va).localeCompare(String(vb), 'ko')
            : String(vb).localeCompare(String(va), 'ko');
        }});
      }}

      document.getElementById('rowCountLabel').textContent = `표시 종목: ${{filtered.length}} / ${{sheet.count}}개`;
      lastScreenerFilteredStocks = filtered.map(r => ({{ code: String(r.v[0] || '').trim().padStart(6, '0'), name: String(r.v[1] || '').trim() }})).filter(x => /^\\d{{6}}$/.test(x.code));

      let pageRows = filtered;
      const pageNavGroup = document.getElementById('pageNavGroup');
      const scrollTopGroup = document.getElementById('scrollTopGroup');
      if (pageSize > 0) {{
        totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
        if (currentPage > totalPages) currentPage = totalPages;
        const startIdx = (currentPage - 1) * pageSize;
        const endIdx = Math.min(filtered.length, startIdx + pageSize);
        pageRows = filtered.slice(startIdx, endIdx);
        document.getElementById('pageRangeInfo').textContent =
          filtered.length > 0 ? `총 ${{filtered.length}}개 중 ${{startIdx + 1}} ~ ${{endIdx}}번 표시` : '표시할 종목 없음';
        pageNavGroup.style.display = 'flex';
        scrollTopGroup.style.display = 'none';
      }} else {{
        totalPages = 1;
        currentPage = 1;
        document.getElementById('pageRangeInfo').textContent =
          `총 ${{filtered.length}}개 종목 · 세로 스크롤바/마우스 휠로 전체 확인`;
        pageNavGroup.style.display = 'none';
        scrollTopGroup.style.display = 'flex';
      }}

      document.getElementById('pageNumInfo').textContent = `${{currentPage}} / ${{totalPages}} 페이지`;
      document.getElementById('btnFirstPage').disabled = (currentPage <= 1);
      document.getElementById('btnPrevPage').disabled = (currentPage <= 1);
      document.getElementById('btnNextPage').disabled = (currentPage >= totalPages);
      document.getElementById('btnLastPage').disabled = (currentPage >= totalPages);

      const autoRevealCols = getAutoRevealColSet(sheet);
      const rowsHtml = pageRows.map(r => {{
        let cells = '<tr>';
        cols.forEach((c, idx) => {{
          if (c.group && !openGroups[c.group] && !autoRevealCols.has(idx)) return;
          const val = r.v[idx];
          const classes = [];
          if (idx <= 3) classes.push(`sticky-col-${{idx}}`);
          if (c.borderL) classes.push('b-left');
          if (c.borderR) classes.push('b-right');

          if (typeof val === 'number') classes.push('num');
          else if (typeof val === 'boolean' || idx === 0) classes.push('center');

          const tone = r.t ? r.t[String(idx)] : null;
          if (tone) classes.push(`tone-${{tone}}`);

          let note = r.n ? r.n[String(idx)] : null;
          if (c.name === '종목명') {{
            const cd = String(r.v[0] || '').trim().padStart(6, '0');
            const oh = OP_HIST_STOCKS[cd];
            if (oh) {{
              if (oh.lv >= 1) classes.push(`name-up${{oh.lv}}`);
              else if (oh.lv <= -1) classes.push(`name-down${{Math.abs(oh.lv)}}`);
              if (oh.m) note = oh.m;
            }}
          }}
          const tipAttr = note ? `data-tip="${{escapeHtml(note)}}"` : '';
          const arrow = tone ? (tone.startsWith('up') ? ' ▲' : ' ▼') : '';
          let wlStarHtml = '';
          if (c.name === '종목명') {{
            const cd6 = String(r.v[0] || '').trim().padStart(6, '0');
            const nmTxt = String(val || '').trim();
            if (/^\\d{{6}}$/.test(cd6)) {{
              const isOn = isInWatchlist(cd6);
              wlStarHtml = `<button type="button" class="wl-star-btn ${{isOn ? 'on' : ''}}" data-wl-code="${{cd6}}" data-wl-name="${{escapeHtml(nmTxt)}}" onclick="event.stopPropagation(); toggleWatchlistStock('${{cd6}}', '${{escapeHtml(nmTxt).replace(/'/g, '')}}')" title="영웅문 관심종목 담기/해제">${{isOn ? '★' : '☆'}}</button>`;
            }}
          }}

          cells += `<td class="${{classes.join(' ')}}" ${{tipAttr}}>${{wlStarHtml}}${{formatCell(c.name, val, r.v, idx)}}${{arrow}}</td>`;
        }});
        cells += '</tr>';
        return cells;
      }}).join('');

      tbody.innerHTML = rowsHtml || `<tr><td colspan="30" style="text-align:center; padding:30px; color:#64748b;">조건에 맞는 종목이 없습니다.</td></tr>`;
      bindTooltips();
    }}

    const LIVE_QUOTE_CACHE = {{}};
    let liveQuoteTimer = null;
    let activeLiveCode = '';
    let liveJsonpSeq = 0;

    function fetchNaverLiveQuote(code) {{
      const cd = String(code || '').trim().padStart(6, '0');
      const cached = LIVE_QUOTE_CACHE[cd];
      if (cached && (Date.now() - cached.ts) < 20000) {{
        return Promise.resolve(cached.data);
      }}
      return new Promise((resolve) => {{
        const cbName = '__nvLiveCb_' + (++liveJsonpSeq);
        let done = false;
        const scr = document.createElement('script');
        const finish = (val) => {{
          if (done) return;
          done = true;
          try {{ delete window[cbName]; }} catch (e) {{ window[cbName] = undefined; }}
          if (scr.parentNode) scr.parentNode.removeChild(scr);
          if (val) LIVE_QUOTE_CACHE[cd] = {{ ts: Date.now(), data: val }};
          resolve(val);
        }};
        window[cbName] = (res) => {{
          try {{
            const d = res && res.result && res.result.areas && res.result.areas[0] && res.result.areas[0].datas && res.result.areas[0].datas[0];
            if (d && d.nv !== undefined) {{
              const rf = String(d.rf || '3');
              const isDown = (rf === '4' || rf === '5');
              const isUp = (rf === '1' || rf === '2');
              const sign = isDown ? -1 : (isUp ? 1 : 0);
              const rawNxt = d.nxtOverMarketPriceInfo || null;
              let nxt = null;
              if (rawNxt && rawNxt.overPrice) {{
                const pNum = (v) => Number(String(v || '').replace(/,/g, '').replace(/[^0-9.\\-]/g, '')) || 0;
                const nRf = String((rawNxt.compareToPreviousPrice && rawNxt.compareToPreviousPrice.code) || '3');
                const nDown = (nRf === '4' || nRf === '5');
                const nUp = (nRf === '1' || nRf === '2');
                const nSign = nDown ? -1 : (nUp ? 1 : 0);
                const nNv = pNum(rawNxt.overPrice);
                if (nNv > 0) {{
                  nxt = {{
                    nv: nNv,
                    cv: nSign * Math.abs(pNum(rawNxt.compareToPreviousClosePrice)),
                    cr: nSign * Math.abs(pNum(rawNxt.fluctuationsRatio)),
                    ov: pNum(rawNxt.openPrice),
                    hv: pNum(rawNxt.highPrice),
                    lv: pNum(rawNxt.lowPrice),
                    rf: nRf,
                    status: String(rawNxt.overMarketStatus || ''),
                    session: String(rawNxt.tradingSessionType || ''),
                    valTxt: String(rawNxt.accumulatedTradingValue || ''),
                  }};
                }}
              }}
              finish({{
                cd,
                nm: d.nm || '',
                nv: Number(d.nv) || 0,
                cv: sign * Math.abs(Number(d.cv) || 0),
                cr: sign * Math.abs(Number(d.cr) || 0),
                ov: Number(d.ov) || 0,
                hv: Number(d.hv) || 0,
                lv: Number(d.lv) || 0,
                ms: d.ms || '',
                rf,
                nxt,
              }});
              return;
            }}
          }} catch (e) {{}}
          finish(null);
        }};
        scr.onerror = () => finish(null);
        scr.src = `https://polling.finance.naver.com/api/realtime?query=SERVICE_ITEM:${{cd}}&_callback=${{cbName}}`;
        document.head.appendChild(scr);
        setTimeout(() => finish(null), 4500);
      }});
    }}

    function positionLiveQuote(e) {{
      const box = document.getElementById('liveQuoteBox');
      if (!box) return;
      let x = e.clientX + 16;
      let y = e.clientY + 14;
      if (x + 260 > window.innerWidth) x = Math.max(10, e.clientX - 264);
      if (y + 220 > window.innerHeight) y = Math.max(10, e.clientY - 224);
      box.style.left = x + 'px';
      box.style.top = y + 'px';
    }}

    function _isKstNxtOnlyClock() {{
      const kst = new Date(Date.now() + 9 * 3600 * 1000);
      const day = kst.getUTCDay(); // 1~5 평일
      if (day === 0 || day === 6) return false;
      const mins = kst.getUTCHours() * 60 + kst.getUTCMinutes();
      return (mins >= 8 * 60 && mins < 9 * 60) || (mins >= 15 * 60 + 30 && mins <= 20 * 60);
    }}

    function renderLiveQuoteBox(cd, fallbackName, q) {{
      const box = document.getElementById('liveQuoteBox');
      if (!box || activeLiveCode !== cd) return;
      if (!q) {{
        const info = STOCK_LOOKUP[cd];
        if (info && info.price) {{
          const rt = Number(info.rate);
          const cls = !isNaN(rt) ? (rt > 0 ? 'lq-up' : (rt < 0 ? 'lq-down' : 'lq-flat')) : 'lq-flat';
          const rtStr = !isNaN(rt) ? `${{rt > 0 ? '+' : ''}}${{rt.toFixed(2)}}%` : '';
          box.innerHTML = `
            <div class="lq-head"><span class="lq-name">${{escapeHtml(fallbackName || cd)}} (${{cd}})</span><span class="lq-stat closed">저장시세</span></div>
            <div class="lq-price-row"><span class="lq-price ${{cls}}">${{Math.round(info.price).toLocaleString('ko-KR')}}원</span><span class="lq-chg ${{cls}}">${{rtStr}}</span></div>
            <img class="lq-chart" src="https://ssl.pstatic.net/imgfinance/chart/item/area/day/${{cd}}.png" alt="일봉차트" />
            <div class="lq-foot">클릭 시 네이버 금융 열기</div>
          `;
        }} else {{
          box.innerHTML = `<div class="lq-head"><span class="lq-name">${{escapeHtml(fallbackName || cd)}} (${{cd}})</span></div><div style="font-size:11.5px; color:#64748b;">실시간 시세를 불러오지 못했습니다.</div><div class="lq-foot">클릭 시 네이버 금융 열기</div>`;
        }}
        return;
      }}
      const isKrxOpen = (q.ms === 'OPEN');
      const hasNxt = !!(q.nxt && q.nxt.nv > 0);
      const isNxtOpen = !!(hasNxt && q.nxt.status === 'OPEN');
      const isNxtOnlySessionTag = !!(hasNxt && (q.nxt.session === 'PRE_MARKET' || q.nxt.session === 'AFTER_MARKET'));
      // NXT 단독 운영 시간(프리마켓 08:00~08:59 · 애프터마켓 15:30~20:00, KRX 정규장 미개장 & NXT 시세 존재)에는 NXT 시세 + NXT 적용 네이버 차트 표시
      const useNxtMode = hasNxt && !isKrxOpen && (isNxtOpen || (isNxtOnlySessionTag && _isKstNxtOnlyClock()) || _isKstNxtOnlyClock());
      const chartTs = Math.floor(Date.now() / 60000);

      if (useNxtMode) {{
        const n = q.nxt;
        const cls = n.cr > 0 ? 'lq-up' : (n.cr < 0 ? 'lq-down' : 'lq-flat');
        const imgTone = n.cr > 0 ? 'up' : (n.cr < 0 ? 'down' : '');
        const arrow = n.rf === '1' ? '▲▲' : (n.rf === '2' ? '▲' : (n.rf === '4' ? '▼▼' : (n.rf === '5' ? '▼' : '-')));
        const cvStr = `${{arrow}} ${{Math.abs(n.cv).toLocaleString('ko-KR')}}`;
        const crStr = `(${{n.cr > 0 ? '+' : ''}}${{n.cr.toFixed(2)}}%)`;
        const isPre = (n.session === 'PRE_MARKET') || (n.session !== 'AFTER_MARKET' && new Date(Date.now() + 9 * 3600 * 1000).getUTCHours() < 12);
        const stCls = isPre ? 'nxt-pre' : 'nxt-after';
        const stTxt = isPre
          ? (isNxtOpen ? '⚡ NXT 프리 실시간' : '⚡ NXT 프리 마감')
          : (isNxtOpen ? '🌙 NXT 애프터 실시간' : '🌙 NXT 애프터 마감');
        const krxRef = q.nv ? `KRX ${{q.nv.toLocaleString('ko-KR')}}원` : '';
        const valRef = n.valTxt ? `대금 ${{escapeHtml(n.valTxt)}}` : '';
        const footTxt = [valRef, krxRef, '클릭→네이버'].filter(Boolean).join(' · ');
        const nxtChartUrl = `https://financial-vn.pstatic.net/chart/mobile/mini/nxt/${{cd}}_transparent.png?t=${{chartTs}}`;
        const krxFallbackUrl = `https://ssl.pstatic.net/imgfinance/chart/item/area/day/${{cd}}.png?t=${{chartTs}}`;
        box.innerHTML = `
          <div class="lq-head"><span class="lq-name">${{escapeHtml(q.nm || fallbackName || cd)}} <span style="font-size:10.5px; color:#94a3b8; font-weight:600;">${{cd}}</span></span><span class="lq-stat ${{stCls}}">${{stTxt}}</span></div>
          <div class="lq-price-row">
            <span class="lq-price ${{cls}}">${{n.nv.toLocaleString('ko-KR')}}원</span>
            <span class="lq-chg ${{cls}}">${{cvStr}} ${{crStr}}</span>
          </div>
          <div class="lq-ohl">
            <span>시 ${{n.ov ? n.ov.toLocaleString('ko-KR') : '-'}}</span>
            <span style="color:#dc2626;">고 ${{n.hv ? n.hv.toLocaleString('ko-KR') : '-'}}</span>
            <span style="color:#2563eb;">저 ${{n.lv ? n.lv.toLocaleString('ko-KR') : '-'}}</span>
          </div>
          <div class="lq-nxt-chart-wrap">
            <div class="lq-nxt-chart-hd">
              <span>⚡ 네이버 NXT 일중 차트</span>
              <span style="color:#64748b; font-weight:700;">08:00~20:00</span>
            </div>
            <div class="lq-nxt-chart-img-box">
              <img class="lq-nxt-chart-img ${{imgTone}}" src="${{nxtChartUrl}}" alt="네이버 NXT 차트" onerror="this.onerror=null; this.className='lq-chart'; this.parentElement.style.height='auto'; this.src='${{krxFallbackUrl}}';" />
            </div>
            <div class="lq-nxt-axis"><span>08:00</span><span>12:00</span><span>16:00</span><span>20:00</span></div>
          </div>
          <div class="lq-foot">${{footTxt}}</div>
        `;
        return;
      }}

      const cls = q.cr > 0 ? 'lq-up' : (q.cr < 0 ? 'lq-down' : 'lq-flat');
      const arrow = q.rf === '1' ? '▲▲' : (q.rf === '2' ? '▲' : (q.rf === '4' ? '▼▼' : (q.rf === '5' ? '▼' : '-')));
      const cvStr = `${{arrow}} ${{Math.abs(q.cv).toLocaleString('ko-KR')}}`;
      const crStr = `(${{q.cr > 0 ? '+' : ''}}${{q.cr.toFixed(2)}}%)`;
      const stBadge = `<span class="lq-stat ${{isKrxOpen ? '' : 'closed'}}">${{isKrxOpen ? '● 장중 실시간' : '장마감'}}</span>`;
      box.innerHTML = `
        <div class="lq-head"><span class="lq-name">${{escapeHtml(q.nm || fallbackName || cd)}} <span style="font-size:10.5px; color:#94a3b8; font-weight:600;">${{cd}}</span></span>${{stBadge}}</div>
        <div class="lq-price-row">
          <span class="lq-price ${{cls}}">${{q.nv.toLocaleString('ko-KR')}}원</span>
          <span class="lq-chg ${{cls}}">${{cvStr}} ${{crStr}}</span>
        </div>
        <div class="lq-ohl">
          <span>시 ${{q.ov ? q.ov.toLocaleString('ko-KR') : '-'}}</span>
          <span style="color:#dc2626;">고 ${{q.hv ? q.hv.toLocaleString('ko-KR') : '-'}}</span>
          <span style="color:#2563eb;">저 ${{q.lv ? q.lv.toLocaleString('ko-KR') : '-'}}</span>
        </div>
        <img class="lq-chart" src="https://ssl.pstatic.net/imgfinance/chart/item/area/day/${{cd}}.png?t=${{chartTs}}" alt="실시간 차트" />
        <div class="lq-foot">네이버 금융 실시간 · 클릭 시 새 탭 열기</div>
      `;
    }}

    let _lastTouchTs = 0;
    function isTouchHoverSuppressed() {{
      try {{
        if (window.matchMedia && window.matchMedia('(hover: none), (pointer: coarse)').matches) return true;
      }} catch (e) {{}}
      return (Date.now() - _lastTouchTs) < 850;
    }}
    function hideFloatingTips() {{
      clearTimeout(liveQuoteTimer);
      activeLiveCode = '';
      const tipBox = document.getElementById('tooltipBox');
      if (tipBox) tipBox.style.display = 'none';
      const lqBox = document.getElementById('liveQuoteBox');
      if (lqBox) lqBox.style.display = 'none';
      const eraTip = document.getElementById('sp500EraEventTip');
      if (eraTip) eraTip.style.display = 'none';
      ['usmD60Cross', 'krmIntraCross'].forEach(cid => {{
        const c = document.getElementById(cid);
        if (c) c.style.display = 'none';
      }});
    }}
    if (!window._floatingTipDismissBound) {{
      window._floatingTipDismissBound = true;
      document.addEventListener('touchstart', () => {{
        _lastTouchTs = Date.now();
        hideFloatingTips();
      }}, {{ passive: true, capture: true }});
      document.addEventListener('pointerdown', (e) => {{
        if (e.pointerType === 'touch') {{
          _lastTouchTs = Date.now();
          hideFloatingTips();
          return;
        }}
        if (!e.target || !e.target.closest || !e.target.closest('[data-tip],[data-live-code]')) {{
          hideFloatingTips();
        }}
      }}, {{ passive: true, capture: true }});
      window.addEventListener('scroll', hideFloatingTips, {{ passive: true, capture: true }});
      window.addEventListener('hashchange', hideFloatingTips);
      window.addEventListener('popstate', hideFloatingTips);
    }}

    function bindLiveQuotes() {{
      const box = document.getElementById('liveQuoteBox');
      if (!box) return;
      document.querySelectorAll('[data-live-code]').forEach(el => {{
        if (el._lqBound) return;
        el._lqBound = true;
        el.addEventListener('mouseenter', (e) => {{
          if (isTouchHoverSuppressed()) return;
          const cd = String(el.getAttribute('data-live-code') || '').trim();
          if (!cd) return;
          activeLiveCode = cd;
          const nm = (el.getAttribute('data-live-name') || '').trim() || (el.textContent || '').trim().split(' ')[0];
          clearTimeout(liveQuoteTimer);
          const cached = LIVE_QUOTE_CACHE[cd.padStart(6, '0')];
          if (cached && (Date.now() - cached.ts) < 20000) {{
            box.style.display = 'block';
            positionLiveQuote(e);
            renderLiveQuoteBox(cd.padStart(6, '0'), nm, cached.data);
          }} else {{
            liveQuoteTimer = setTimeout(() => {{
              if (activeLiveCode !== cd) return;
              box.innerHTML = `<div class="lq-head"><span class="lq-name">${{escapeHtml(nm || cd)}} (${{cd}})</span><span class="lq-stat closed">조회중...</span></div><div style="font-size:11.5px; color:#64748b; padding:6px 0;">네이버 금융 실시간 시세 불러오는 중...</div>`;
              box.style.display = 'block';
              positionLiveQuote(e);
              fetchNaverLiveQuote(cd).then(q => renderLiveQuoteBox(cd.padStart(6, '0'), nm, q));
            }}, 110);
          }}
        }});
        el.addEventListener('mousemove', (e) => {{
          if (box.style.display === 'block') positionLiveQuote(e);
        }});
        el.addEventListener('mouseleave', () => {{
          clearTimeout(liveQuoteTimer);
          activeLiveCode = '';
          box.style.display = 'none';
        }});
      }});
    }}

    function bindTooltips() {{
      const tipBox = document.getElementById('tooltipBox');
      document.querySelectorAll('[data-tip]').forEach(el => {{
        el.onmouseenter = (e) => {{
          if (isTouchHoverSuppressed()) return;
          const txt = el.getAttribute('data-tip');
          if (!txt) return;
          tipBox.textContent = txt;
          tipBox.style.display = 'block';
          positionTip(e);
        }};
        el.onmousemove = (e) => {{
          if (tipBox.style.display === 'block') positionTip(e);
        }};
        el.onmouseleave = () => {{ tipBox.style.display = 'none'; }};
      }});
      bindLiveQuotes();
      bindWatchlistStars();
      bindFlowReportBadges();
    }}

    function bindFlowReportBadges() {{
      const roots = [document.getElementById('flowView'), document.getElementById('homeView')].filter(Boolean);
      const tipBox = document.getElementById('tooltipBox');
      roots.forEach(root => {{
        root.querySelectorAll('[data-live-code]').forEach(el => {{
          if (el._repRBound || el.classList.contains('rep-btn')) return;
          el._repRBound = true;
          const cd = String(el.getAttribute('data-live-code') || '').trim().padStart(6, '0');
          const reps = REPORTS_BY_CODE[cd];
          if (!reps || !reps.length) return;
          const latest = reps[0];
          const hasUp = reps.some(x => x.target_change === '상향');
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'flow-rep-r-btn' + (hasUp ? ' up' : '');
          btn.textContent = 'R';
          const preview = reps.slice(0, 3).map(r => {{
            const dt = r._bucketDate || r.date || '';
            const chg = r.target_change ? ` [${{r.target_change}}]` : '';
            return `• ${{dt}} ${{r.broker || ''}}${{chg}}: ${{r.title || ''}}`;
          }}).join('\\n');
          const tip = `[리포트 ${{reps.length}}건 · 클릭 시 리포트 페이지로 이동]\\n${{preview}}`;
          btn.setAttribute('data-tip', tip);
          btn.onclick = (e) => {{
            e.preventDefault();
            e.stopPropagation();
            if (tipBox) tipBox.style.display = 'none';
            selectReportsView(cd);
          }};
          btn.onmouseenter = (e) => {{
            if (!tipBox || isTouchHoverSuppressed()) return;
            tipBox.textContent = tip;
            tipBox.style.display = 'block';
            positionTip(e);
          }};
          btn.onmousemove = (e) => positionTip(e);
          btn.onmouseleave = () => {{ if (tipBox) tipBox.style.display = 'none'; }};
          el.parentNode.insertBefore(btn, el.nextSibling);
        }});
      }});
    }}

    // ================= 영웅문4 관심종목 장바구니 & 내보내기 =================
    const WL_STORAGE_KEY = 'stock_screener_hero_watchlist_v1';
    let lastScreenerFilteredStocks = [];
    let wlToastTimer = null;

    function loadWatchlist() {{
      try {{
        const raw = localStorage.getItem(WL_STORAGE_KEY);
        const arr = raw ? JSON.parse(raw) : [];
        if (Array.isArray(arr)) {{
          return arr.filter(x => x && /^\\d{{6}}$/.test(String(x.code || ''))).map(x => ({{
            code: String(x.code).padStart(6, '0'),
            name: String(x.name || x.code),
          }}));
        }}
      }} catch (e) {{}}
      return [];
    }}

    let WATCHLIST = loadWatchlist();

    function saveWatchlist() {{
      try {{ localStorage.setItem(WL_STORAGE_KEY, JSON.stringify(WATCHLIST)); }} catch (e) {{}}
      updateWatchlistUI();
    }}

    function isInWatchlist(code) {{
      const cd = String(code || '').trim().padStart(6, '0');
      return WATCHLIST.some(x => x.code === cd);
    }}

    function showWlToast(msg) {{
      const t = document.getElementById('wlToast');
      if (!t) return;
      t.textContent = msg;
      t.classList.add('show');
      clearTimeout(wlToastTimer);
      wlToastTimer = setTimeout(() => t.classList.remove('show'), 2100);
    }}

    function toggleWatchlistStock(code, name) {{
      const cd = String(code || '').trim().padStart(6, '0');
      if (!/^\\d{{6}}$/.test(cd)) return;
      const idx = WATCHLIST.findIndex(x => x.code === cd);
      if (idx >= 0) {{
        const rem = WATCHLIST[idx];
        WATCHLIST.splice(idx, 1);
        saveWatchlist();
        showWlToast(`☆ ${{rem.name}} 관심종목에서 제거 (총 ${{WATCHLIST.length}}종목)`);
      }} else {{
        const resolvedName = (name && name !== cd)
          ? name
          : ((STOCK_LOOKUP[cd] && STOCK_LOOKUP[cd].name) ? STOCK_LOOKUP[cd].name : cd);
        WATCHLIST.push({{ code: cd, name: resolvedName }});
        saveWatchlist();
        showWlToast(`★ ${{resolvedName}} 영웅문 바구니에 추가 (총 ${{WATCHLIST.length}}종목)`);
      }}
    }}

    function removeWatchlistStock(code) {{
      const cd = String(code || '').trim().padStart(6, '0');
      WATCHLIST = WATCHLIST.filter(x => x.code !== cd);
      saveWatchlist();
    }}

    function clearWatchlist() {{
      if (!WATCHLIST.length) return;
      WATCHLIST = [];
      saveWatchlist();
      showWlToast('관심종목 바구니를 비웠습니다.');
    }}

    function updateWatchlistUI() {{
      const cnt = WATCHLIST.length;
      const topCnt = document.getElementById('wlTopCnt');
      const topBtn = document.getElementById('wlTopBtn');
      const modalCnt = document.getElementById('wlModalCnt');
      if (topCnt) topCnt.textContent = cnt;
      if (topBtn) topBtn.classList.toggle('has-items', cnt > 0);
      if (modalCnt) modalCnt.textContent = cnt;

      document.querySelectorAll('.wl-star-btn[data-wl-code]').forEach(btn => {{
        const cd = btn.getAttribute('data-wl-code');
        const on = isInWatchlist(cd);
        btn.classList.toggle('on', on);
        btn.textContent = on ? '★' : '☆';
      }});

      const chipBox = document.getElementById('wlChipList');
      if (chipBox) {{
        if (!cnt) {{
          chipBox.innerHTML = `<div style="width:100%; text-align:center; color:#94a3b8; font-size:12px; padding:12px 0;">아직 담은 종목이 없습니다. 종목명 앞의 <b>☆</b>을 누르거나 위 <b>[현재 화면 종목 모두 담기]</b>를 눌러주세요.</div>`;
        }} else {{
          chipBox.innerHTML = WATCHLIST.map(x => `
            <span class="wl-chip">
              <span>${{escapeHtml(x.name)}}</span>
              <span class="wl-chip-cd">${{x.code}}</span>
              <button type="button" class="wl-chip-x" onclick="removeWatchlistStock('${{x.code}}')" title="제거">✕</button>
            </span>
          `).join('');
        }}
      }}
      ['btnWlXls', 'btnWlTxt', 'btnWlCopy'].forEach(id => {{
        const b = document.getElementById(id);
        if (b) b.disabled = (cnt === 0);
      }});
    }}

    function bindWatchlistStars() {{
      document.querySelectorAll('[data-live-code]').forEach(el => {{
        if (el.closest('.wl-modal') || el.classList.contains('rep-btn')) return;
        if (el._wlStarBound) return;
        el._wlStarBound = true;
        const cd = String(el.getAttribute('data-live-code') || '').trim().padStart(6, '0');
        if (!/^\\d{{6}}$/.test(cd)) return;
        const nm = (el.textContent || '').trim().replace(/[★▲▼]+/g, '').trim() || cd;
        const btn = document.createElement('button');
        btn.type = 'button';
        const on = isInWatchlist(cd);
        btn.className = 'wl-star-btn' + (on ? ' on' : '');
        btn.setAttribute('data-wl-code', cd);
        btn.setAttribute('data-wl-name', nm);
        btn.title = '영웅문 관심종목 담기/해제';
        btn.textContent = on ? '★' : '☆';
        btn.onclick = (e) => {{
          e.preventDefault();
          e.stopPropagation();
          toggleWatchlistStock(cd, nm);
        }};
        el.parentNode.insertBefore(btn, el);
      }});
    }}

    function openWatchlistModal() {{
      updateWatchlistUI();
      const m = document.getElementById('watchlistModal');
      if (m) m.classList.add('open');
    }}

    function closeWatchlistModal() {{
      const m = document.getElementById('watchlistModal');
      if (m) m.classList.remove('open');
    }}

    function addCurrentViewToWatchlist(openAfter = false) {{
      let cands = [];
      if (currentViewMode === 'SCREENER') {{
        cands = lastScreenerFilteredStocks || [];
      }} else {{
        const rootId = currentViewMode === 'HOME' ? 'homeView'
          : (currentViewMode === 'FLOW' ? 'flowView'
          : (currentViewMode === 'REPORTS' ? 'reportsView' : 'semiconView'));
        const root = document.getElementById(rootId);
        if (root) {{
          root.querySelectorAll('[data-live-code]').forEach(el => {{
            if (el.classList.contains('rep-btn')) return;
            const cd = String(el.getAttribute('data-live-code') || '').trim().padStart(6, '0');
            if (!/^\\d{{6}}$/.test(cd)) return;
            const nm = (el.textContent || '').trim().replace(/[★▲▼]+/g, '').trim() || cd;
            cands.push({{ code: cd, name: nm }});
          }});
        }}
      }}
      let added = 0;
      const seen = new Set(WATCHLIST.map(x => x.code));
      cands.forEach(c => {{
        if (!seen.has(c.code)) {{
          seen.add(c.code);
          WATCHLIST.push({{ code: c.code, name: c.name || c.code }});
          added += 1;
        }}
      }});
      saveWatchlist();
      showWlToast(added > 0 ? `★ 현재 화면 ${{added}}종목 추가 완료 (총 ${{WATCHLIST.length}}종목)` : `현재 화면 종목이 이미 모두 담겨 있습니다 (총 ${{WATCHLIST.length}}종목)`);
      if (openAfter) openWatchlistModal();
    }}

    function _todayStampYmd() {{
      const d = new Date();
      return `${{d.getFullYear()}}${{String(d.getMonth() + 1).padStart(2, '0')}}${{String(d.getDate()).padStart(2, '0')}}`;
    }}

    function _triggerBlobDownload(blob, filename) {{
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {{
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      }}, 250);
    }}

    function downloadHeroXls() {{
      if (!WATCHLIST.length) return;
      // Excel 97-2003 호환 순수 바이너리 BIFF2 (.xls): A열에 6자리 종목코드를 TEXT(LABEL) 셀로 저장하여 앞자리 '0' 보존
      const chunks = [];
      const pushU16 = (arr, v) => {{ arr.push(v & 0xFF, (v >> 8) & 0xFF); }};
      // BOF record (opcode 0x0009, len 4, ver 0x0002, worksheet 0x0010)
      const bof = [];
      pushU16(bof, 0x0009); pushU16(bof, 4); pushU16(bof, 0x0002); pushU16(bof, 0x0010);
      chunks.push(new Uint8Array(bof));
      WATCHLIST.forEach((item, rIdx) => {{
        const cd = String(item.code).padStart(6, '0');
        const rec = [];
        // LABEL record (opcode 0x0004): row(2) + col(2) + rgbAttr(3) + cch(1) + ASCII bytes
        pushU16(rec, 0x0004);
        pushU16(rec, 8 + cd.length);
        pushU16(rec, rIdx);
        pushU16(rec, 0);
        rec.push(0, 0, 0, cd.length);
        for (let i = 0; i < cd.length; i++) rec.push(cd.charCodeAt(i) & 0x7F);
        chunks.push(new Uint8Array(rec));
      }});
      // EOF record (opcode 0x000A, len 0)
      const eof = [];
      pushU16(eof, 0x000A); pushU16(eof, 0);
      chunks.push(new Uint8Array(eof));

      const blob = new Blob(chunks, {{ type: 'application/vnd.ms-excel' }});
      _triggerBlobDownload(blob, `영웅문_관심종목_${{_todayStampYmd()}}_${{WATCHLIST.length}}종목.xls`);
      showWlToast(`📥 영웅문 엑셀(.xls) ${{WATCHLIST.length}}종목 다운로드 완료`);
    }}

    function downloadHeroTxt() {{
      if (!WATCHLIST.length) return;
      // 순수 ASCII 6자리 종목코드 줄바꿈 (ANSI / EUC-KR / UTF-8 100% 동일 호환)
      const content = WATCHLIST.map(x => String(x.code).padStart(6, '0')).join('\\r\\n') + '\\r\\n';
      const blob = new Blob([content], {{ type: 'text/plain;charset=ascii' }});
      _triggerBlobDownload(blob, `영웅문_관심종목_${{_todayStampYmd()}}_${{WATCHLIST.length}}종목.txt`);
      showWlToast(`📄 영웅문 텍스트(.txt) ${{WATCHLIST.length}}종목 다운로드 완료`);
    }}

    function copyHeroCodes() {{
      if (!WATCHLIST.length) return;
      const txt = WATCHLIST.map(x => String(x.code).padStart(6, '0')).join('\\n');
      if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(txt).then(() => {{
          showWlToast(`📋 종목코드 ${{WATCHLIST.length}}개 클립보드에 복사 완료`);
        }}).catch(() => {{
          prompt('아래 종목코드를 복사하세요 (Ctrl+C):', txt);
        }});
      }} else {{
        prompt('아래 종목코드를 복사하세요 (Ctrl+C):', txt);
      }}
    }}

    function positionTip(e) {{
      const tipBox = document.getElementById('tooltipBox');
      const tipW = Math.max(260, tipBox.offsetWidth || 360);
      const tipH = Math.max(80, tipBox.offsetHeight || 180);
      let x = e.clientX + 14;
      let y = e.clientY + 14;
      if (x + tipW > window.innerWidth - 8) x = Math.max(8, e.clientX - tipW - 12);
      if (y + tipH > window.innerHeight - 8) y = Math.max(8, window.innerHeight - tipH - 10);
      tipBox.style.left = x + 'px';
      tipBox.style.top = y + 'px';
    }}

    window.addEventListener('DOMContentLoaded', initApp);
  </script>
</body>
</html>
"""

    out_html = os.path.join(here, "index.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html_content)

    print(f" ★ 웹페이지 생성 완료: {out_html}")
    print(f"{'='*80}")
    return out_html


def auto_push_to_github(here, commit_msg=None):
    """
    로컬 PC에서 실행 완료 후 변경된 웹페이지(index.html), 소스, 최신 엑셀 파일을
    GitHub 저장소(origin/main)에 자동으로 커밋 & 푸시합니다.
    (GitHub Actions 환경에서는 워크플로우가 직접 푸시하므로 자동 건너뜁니다.)
    """
    if os.environ.get("GITHUB_ACTIONS") == "true":
        return True

    git_dir = os.path.join(here, ".git")
    if not os.path.isdir(git_dir):
        print("[GitHub 자동 업로드] .git 폴더가 없어 업로드를 건너뜁니다.")
        return False

    print(f"\n{'='*80}")
    print(" ▶ GitHub 자동 업로드(git push) 시작...")

    def run_git(args):
        return subprocess.run(
            ["git", "-C", here] + args,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )

    try:
        upload_targets = [
            "kospi200_yoy.py",
            "kiwoom_flow.py",
            "kosis_semicon.py",
            "macro_realestate.py",
            "us_macro_indicators.py",
            "kb_realestate_regions.py",
            "us_market.py",
            "global_newhighs.py",
            "kr_market.py",
            "industry_reports.py",
            "telegram_notify.py",
            "index.html",
            "version.json",
            "hankyung_reports.json",
            "industry_reports.json",
            "op_estimate_history.json",
            "op_baseline.json",
            "investor_flow.json",
            "semicon_cycle.json",
            "macro_realestate.json",
            "us_macro_indicators.json",
            "kb_realestate_regions.json",
            "us_market.json",
            "global_newhighs.json",
            "kr_market.json",
            "favicon.svg",
            "favicon.png",
            "favicon.ico",
            "requirements.txt",
            "kospi_top200_latest.xlsx",
            "kosdaq_top200_latest.xlsx",
            ".gitignore",
            ".env.example",
            os.path.join(".github", "workflows", "main.yml"),
        ]
        existing_targets = [f for f in upload_targets if os.path.exists(os.path.join(here, f))]
        if existing_targets:
            r_add = run_git(["add"] + existing_targets)
            if r_add.returncode != 0:
                print(f"  [경고] git add 실패: {r_add.stderr.strip()}")
                return False

        r_diff = run_git(["diff", "--staged", "--quiet"])
        if r_diff.returncode != 0:
            msg = commit_msg or f"Update stock screener ({datetime.now().strftime('%Y-%m-%d %H:%M')})"
            r_commit = run_git(["commit", "-m", msg])
            if r_commit.returncode != 0:
                print(f"  [경고] git commit 실패: {r_commit.stderr.strip()}")
                return False
            print(f"  - 변경사항 커밋 완료: {msg}")
        else:
            print("  - 새로 커밋할 변경사항이 없습니다. 원격 동기화만 확인합니다.")

        # GitHub Actions가 먼저 업데이트한 커밋이 있어도 충돌 없이 최신 로컬 결과 우선 반영
        r_fetch = run_git(["fetch", "origin", "main"])
        if r_fetch.returncode == 0:
            r_rev = run_git(["rev-list", "--count", "HEAD..origin/main"])
            behind = int((r_rev.stdout or "0").strip() or "0")
            if behind > 0:
                print(f"  - 원격(GitHub)의 최신 변경사항 {behind}건과 자동 병합 중...")
                r_rb = run_git(["rebase", "-X", "theirs", "origin/main"])
                if r_rb.returncode != 0:
                    run_git(["rebase", "--abort"])
                    print(f"  [경고] 자동 병합 실패: {r_rb.stderr.strip()}")
                    return False

        r_push = subprocess.run(["git", "-C", here, "push", "origin", "main"])
        if r_push.returncode == 0:
            print(" ★ GitHub 자동 업로드 완료! (약 1분 뒤 웹페이지에 자동 반영됩니다)")
            print("   👉 https://rotaerc.github.io/Stock-Screener/")
            print(f"{'='*80}")
            return True
        else:
            print("  [경고] GitHub 업로드(push) 실패: GitHub 로그인이 필요하거나 네트워크 오류가 발생했습니다.")
            print(f"{'='*80}")
            return False
    except Exception as e:
        print(f"  [경고] GitHub 자동 업로드 중 오류: {e}")
        print(f"{'='*80}")
        return False


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    raw_args = sys.argv[1:]
    skip_push = any(a.lower() == "--no-push" for a in raw_args)
    screener_only = any(a.lower() in ("--screener", "screener", "--screener-only", "--no-reports") for a in raw_args)
    args = [
        a for a in raw_args
        if a.lower() not in ("--no-push", "--screener", "screener", "--screener-only", "--no-reports")
    ]

    # GitHub 업로드만 즉시 실행 (예: python kospi200_yoy.py --push)
    if args and args[0].lower() in ("--push", "push"):
        auto_push_to_github(here)
        return

    # 오늘자(또는 최근 N일) 한경 기업 리포트 수집·정리 후 웹페이지 최신화 + GitHub 업로드
    # 예: python kospi200_yoy.py --reports  또는  python kospi200_yoy.py --reports 7
    if args and args[0].lower() in ("--reports", "reports", "--report", "--reports-backfill"):
        lb_days = int(args[1]) if (len(args) > 1 and args[1].isdigit()) else 0
        fetch_hankyung_reports(here, lookback_days=lb_days)
        build_web_dashboard(here)
        if not skip_push:
            auto_push_to_github(here)
            try:
                import telegram_notify
                telegram_notify.notify_update("reports", here)
            except Exception:
                pass
        return

    # 기존 최신 엑셀(.xlsx) 파일만으로 웹페이지(index.html) 즉시 생성 + GitHub 자동 업로드
    if args and args[0].lower() in ("--html", "html", "--web", "web"):
        build_web_dashboard(here)
        if not skip_push:
            auto_push_to_github(here)
        return

    sess = make_session()

    # 단일 종목 빠른 테스트 지원 (예: python kospi200_yoy.py 000660)
    if args and args[0].isdigit():
        code = args[0].zfill(6)
        q = _fetch_snp_q(code, sess)
        a = _fetch(code, sess, "Y")
        price_info = get_price_info_from_snapshot(code, sess)
        rec, R, (Y1, Y2) = build_record(code, code, q, a, price_info)
        print(f"[{code}] 섹터1: {rec.get('섹터1')} | 섹터2: {rec.get('섹터2')}")
        print(f"[{code}] 인식된 분기: {[p[0] + ('E' if p[1] else '') for p in q['periods']]}")
        print(f"  적용 역할: E0(기준)={R['base']} | E1={R['E1']} | E2={R['E2']} | E3={R['E3']}")
        if R.get("announced_e1"):
            ym_a = R["announced_e1"]
            print(f"  ★실적시즌 동기화: OP_{ym_a}={rec.get(f'OP_{ym_a}')} -> OP_{ym_a}(E)={rec.get(f'OP_{ym_a}(E)')}")
        print(f"  연간OP({Y1}->{Y2}): {rec.get(f'연간OP_{Y1}(E)')} -> {rec.get(f'연간OP_{Y2}(E)')} (성장: {rec.get('연간OP_차년>당해')})")
        print(f"  연간마진개선: {rec.get('연간마진_차년>당해')} | 분기OP연속성장: {rec.get('분기OP_연속성장')} ({rec.get('연속성장구간')})")
        print(f"  최종 판정: 메인통과={'★통과' if rec.get('통과') else '미통과'} | 연속이익성장(연간+분기)={'◆통과' if rec.get('연속이익성장(연간+분기)') else '미통과'}")
        return

    # 명령줄 인자로 특정 시장만 지정 가능 (예: python kospi200_yoy.py KOSPI), 미지정 시 KOSPI + KOSDAQ 모두 실행
    if args and args[0].upper() in ("KOSPI", "KOSDAQ"):
        target_markets = [args[0].upper()]
    else:
        target_markets = MARKETS

    saved_files = []
    for market in target_markets:
        saved_path = run_market(market, sess, here)
        saved_files.append((market, saved_path))

    print(f"\n{'='*80}")
    print(" ★ 모든 시장 통합 엑셀(.xlsx) 생성 완료 요약")
    for mkt, path in saved_files:
        print(f"  - [{mkt}] {os.path.basename(path)}")
    print(f"{'='*80}")

    # 크롤링 및 엑셀 생성 완료 후 (--screener 단독 실행이 아니면) 오늘자 기업 리포트 수집 + 웹페이지(index.html) 최신화 + GitHub 자동 업로드
    if not screener_only:
        fetch_hankyung_reports(here)
    build_web_dashboard(here)
    if not skip_push:
        auto_push_to_github(here)
        try:
            import telegram_notify
            telegram_notify.notify_update("screener" if screener_only else "all", here)
        except Exception:
            pass


if __name__ == "__main__":
    main()