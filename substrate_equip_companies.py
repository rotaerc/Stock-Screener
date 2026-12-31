# -*- coding: utf-8 -*-
"""
기판 장비 4개사 (필옵틱스 · 기가비스 · 태성 · 인텍플러스) 개별 심층 추적 수집기
====================================================================================================
1. 관세청 시군구별 품목별 수출입실적 (Open API: sigunguperprlstperacrs/getSigunguPerPrlstPerAcrs)
   - 필옵틱스 (161580 · 경기도 오산시): HS 845611 (레이저 가공기) + 848630 (FPD/반도체)
   - 기가비스 (420770 · 경기도 화성시): HS 903149 (광학식 검사기 AOI)
   - 태성     (323280 · 충청남도 천안시 신공장 / 참고 경기도 안산시): HS 847989 (PCB 전용 제조기)
   - 인텍플러스 (064290 · 대전광역시 유성구): HS 903149 + 903141 (광학식/반도체 검사기)
   -> 월별 수출액($M)·수출건수·건당 수출단가($k/건)·수입액($M)·3개월 이동합 YoY + 월말 종가
2. 금융감독원 OpenDART (DART_API_KEY)
   - 실시간 단일판매·공급계약체결 공시 (2024~최신): 계약금액(억원), 계약상대방, 해외/국내, 매출액대비(%), 계약기간, DART 원문 링크
   - 최근 정기보고서 실적(매출·영업이익·OPM) 및 최신 보고서 수주잔고·품목별 수출/내수·단가 요약

사용법:
    python substrate_equip_companies.py              # 수집 + index.html 재빌드
    python substrate_equip_companies.py --no-build   # 수집만 (JSON 저장)
    python substrate_equip_companies.py --full       # 2021년부터 관세청·DART 전체 재수집
"""

import concurrent.futures
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import time
import urllib.parse
import warnings
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone, timedelta

import requests
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning

warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(HERE, ".env")
OUT_JSON = os.path.join(HERE, "substrate_equip_companies.json")
KST = timezone(timedelta(hours=9))

REG_API_URL = "https://apis.data.go.kr/1220000/sigunguperprlstperacrs/getSigunguPerPrlstPerAcrs"
DART_LIST_URL = "https://opendart.fss.or.kr/api/list.json"
DART_DOC_URL = "https://opendart.fss.or.kr/api/document.xml"
DART_FIN_URL = "https://opendart.fss.or.kr/api/fnlttSinglAcnt.json"

START_YEAR = 2021
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    )
}

COMPANIES = [
    {
        "code": "161580",
        "corpCode": "00938721",
        "key": "philoptics",
        "name": "필옵틱스",
        "role": "유리기판 TGV · OLED 레이저",
        "color": "#dc2626",
        "hq": "경기도 오산시 (세교/가장산단)",
        "purity": "중~높음",
        "purityNote": "오산시 내 대형 레이저 장비 비중이 커 TGV·OLED 레이저 출하 추세 프록시로 유효",
        "regionLabel": "경기 오산시 · HS 845611(레이저) + 848630(FPD/디스플레이)",
        "hsSummary": "845611 · 848630",
        "customsSpecs": [
            {"sido": "41", "sgg": "경기도 오산시", "hs6": "845611", "hsk10": "8456111000", "label": "레이저 가공기 (TGV·드릴)"},
            {"sido": "41", "sgg": "경기도 오산시", "hs6": "848630", "hsk10": "8486309090", "label": "FPD·OLED 제조기"},
        ],
    },
    {
        "code": "420770",
        "corpCode": "00765569",
        "key": "gigavis",
        "name": "기가비스",
        "role": "FC-BGA AOI · AOR 검사/수리",
        "color": "#2563eb",
        "hq": "경기도 화성시 (동탄산단)",
        "purity": "낮음~중간",
        "purityNote": "화성시는 삼성전자 협력 검사장비사가 밀집해 관세청은 지역 업황 참고용, DART 수주공시·잔고가 핵심",
        "regionLabel": "경기 화성시 · HS 903149(광학검사 AOI) + 845611(레이저 수리 AOR)",
        "hsSummary": "903149 · 845611",
        "customsSpecs": [
            {"sido": "41", "sgg": "경기도 화성시", "hs6": "903149", "hsk10": "9031499000", "label": "광학식 검사기 (AOI)"},
            {"sido": "41", "sgg": "경기도 화성시", "hs6": "845611", "hsk10": "8456111000", "label": "레이저 수리기 (AOR)"},
        ],
    },
    {
        "code": "323280",
        "corpCode": "01366000",
        "key": "taesung",
        "name": "태성",
        "role": "PCB 습식 공정 · 유리기판 식각",
        "color": "#0d9488",
        "hq": "충남 천안시 서북구 (신공장 이전)",
        "purity": "중간",
        "purityNote": "천안 신공장(과거 안산시) 기준 PCB·자동화 제조기 추세 반영 — DART 품목별 수출표 병행 권장",
        "regionLabel": "충남 천안시 · HS 847989(PCB 제조·습식) + 854330(전기도금·표면처리)",
        "hsSummary": "847989 · 854330",
        "customsSpecs": [
            {"sido": "44", "sgg": "충청남도 천안시", "hs6": "847989", "hsk10": "8479892010", "label": "PCB 전용 제조·습식설비"},
            {"sido": "44", "sgg": "충청남도 천안시", "hs6": "854330", "hsk10": "8543300000", "label": "전기도금·표면처리 기기"},
        ],
    },
    {
        "code": "064290",
        "corpCode": "00479787",
        "key": "intekplus",
        "name": "인텍플러스",
        "role": "FC-BGA · 반도체 외관검사",
        "color": "#ea580c",
        "hq": "대전광역시 유성구 (대덕테크노밸리)",
        "purity": "높음",
        "purityNote": "대전 유성구는 반도체/기판 광학검사 장비사 밀집도가 낮아 프록시 순도가 높음 + DART 대당 단가 직접 공시",
        "regionLabel": "대전 유성구 · HS 903149(광학 외관검사) + 903141(반도체·웨이퍼 검사)",
        "hsSummary": "903149 · 903141",
        "customsSpecs": [
            {"sido": "30", "sgg": "대전광역시 유성구", "hs6": "903149", "hsk10": "9031499000", "label": "광학식 외관검사기"},
            {"sido": "30", "sgg": "대전광역시 유성구", "hs6": "903141", "hsk10": "9031419000", "label": "반도체·웨이퍼 광학검사기"},
        ],
    },
]


def _load_env_key(name, env_path=ENV_PATH):
    val = (os.environ.get(name) or "").strip()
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
                    if k.strip() == name:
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


def _num(v):
    if v is None:
        return 0.0
    s = str(v).replace(",", "").strip()
    if s in ("", "-", "None", "null"):
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def _pct_chg(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur - prev) / prev * 100.0, 1)


def _fetch_sido_hs_year(encoded_key, sido, hs6, year, retries=3):
    """관세청 시군구별 품목별 수출입실적 1년치 조회 -> {sggNm: {ym: [expUsdK, expCnt, impUsdK, impCnt]}}."""
    url = (
        f"{REG_API_URL}?serviceKey={encoded_key}"
        f"&strtYymm={year}01&endYymm={year}12&hsSgn={hs6}&sidoCd={sido}"
    )
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, timeout=25)
            r.raise_for_status()
            txt = r.text.strip()
            if not txt.startswith("<"):
                raise RuntimeError(f"Non-XML: {txt[:140]}")
            root = ET.fromstring(txt)
            rc = (root.findtext(".//resultCode") or "").strip()
            rm = (root.findtext(".//resultMsg") or "").strip()
            if rc and rc not in ("00", "0", "000"):
                raise RuntimeError(f"API error rc={rc} msg={rm}")
            out = {}
            for it in root.findall(".//item"):
                sgg = (it.findtext("sggNm") or "").strip()
                pt = (it.findtext("priodTitle") or "").strip()
                if not sgg or "." not in pt:
                    continue
                parts = pt.split(".")
                if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                    continue
                ym = f"{int(parts[0]):04d}-{int(parts[1]):02d}"
                e_amt = _num(it.findtext("expUsdAmt"))  # 천 달러
                e_cnt = int(_num(it.findtext("expCnt")))
                i_amt = _num(it.findtext("impUsdAmt"))  # 천 달러
                i_cnt = int(_num(it.findtext("impCnt")))
                rec = out.setdefault(sgg, {}).setdefault(ym, [0.0, 0, 0.0, 0])
                rec[0] += e_amt
                rec[1] += e_cnt
                rec[2] += i_amt
                rec[3] += i_cnt
            return out
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.2 * (attempt + 1))
    raise RuntimeError(f"시군구 관세청 조회 실패 ({sido}/{hs6}/{year}): {last_err}")


def _fetch_naver_monthly(code):
    out = {}
    try:
        url = f"https://fchart.stock.naver.com/sise.nhn?symbol={code}&timeframe=month&count=120&requestType=0"
        r = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        root = ET.fromstring(r.text)
        for it in root.findall(".//item"):
            parts = (it.attrib.get("data") or "").split("|")
            if len(parts) >= 5 and len(parts[0]) >= 6 and parts[0][:6].isdigit():
                ym = f"{parts[0][:4]}-{parts[0][4:6]}"
                try:
                    c = int(float(parts[4]))
                    if c > 0:
                        out[ym] = c
                except Exception:
                    pass
    except Exception:
        pass
    return out


def _download_dart_doc(dart_key, rcept_no):
    r = requests.get(DART_DOC_URL, params={"crtfc_key": dart_key, "rcept_no": rcept_no}, timeout=30)
    r.raise_for_status()
    zf = zipfile.ZipFile(io.BytesIO(r.content))
    best = max((zf.read(fn).decode("utf-8", errors="ignore") for fn in zf.namelist()), key=len)
    return best


def _parse_order_disclosure(dart_key, item):
    """단일판매·공급계약체결 공시 원문에서 계약금액(억원)·매출대비·상대방·지역·기간 파싱."""
    rcept_no = str(item.get("rcept_no") or "").strip()
    dt = str(item.get("rcept_dt") or "").strip()
    dt_fmt = f"{dt[:4]}-{dt[4:6]}-{dt[6:8]}" if len(dt) == 8 else dt
    title = re.sub(r"\s+", " ", str(item.get("report_nm") or "")).strip()
    is_amend = "기재정정" in title or "정정" in title

    res = {
        "rceptNo": rcept_no,
        "date": dt_fmt,
        "title": title,
        "isAmend": is_amend,
        "amountEok": None,
        "salesRatioPct": None,
        "counterparty": "",
        "region": "",
        "startDate": "",
        "endDate": "",
        "contractName": "",
        "url": f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={rcept_no}",
    }
    try:
        raw = _download_dart_doc(dart_key, rcept_no)
        soup = BeautifulSoup(raw, "html.parser")
        rows = []
        for tr in soup.find_all("tr"):
            cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
            cols = [c for c in cols if c != ""]
            if cols:
                rows.append(cols)

        amt_won = None
        for cols in rows:
            c0 = cols[0]
            val = cols[-1] if len(cols) >= 2 else ""
            if ("계약내용" in c0 or "계약 내용" in c0) and len(cols) >= 2 and not res["contractName"]:
                res["contractName"] = val[:80]
            elif ("계약금액 총액" in c0 or "확정 계약금액" in c0 or "확정 계약 금액" in c0 or c0.strip() == "계약금액") and len(cols) >= 2:
                nums = []
                for x in cols[1:]:
                    cleaned = re.sub(r"[^0-9]", "", x)
                    if len(cleaned) >= 6:
                        nums.append(float(cleaned))
                if nums:
                    v_won = nums[-1]
                    if v_won > 0 and (amt_won is None or "총액" in c0):
                        amt_won = v_won
            elif "매출액대비" in c0 or "매출액 대비" in c0:
                m_pct = re.findall(r"[0-9]+(?:\.[0-9]+)?", " ".join(cols[1:]))
                if m_pct:
                    res["salesRatioPct"] = round(float(m_pct[-1]), 2)
            elif "계약상대" in c0 and len(cols) >= 2:
                res["counterparty"] = val[:60]
            elif ("공급지역" in c0 or "판매ㆍ공급지역" in c0) and len(cols) >= 2:
                res["region"] = val[:40]
            elif "시작일" in c0 or (len(cols) >= 3 and "시작일" in cols[1]):
                m_d = re.findall(r"20[0-9]{2}-[0-9]{2}-[0-9]{2}", " ".join(cols))
                if m_d:
                    res["startDate"] = m_d[-1]
            elif "종료일" in c0 or (len(cols) >= 3 and "종료일" in cols[1]):
                m_d = re.findall(r"20[0-9]{2}-[0-9]{2}-[0-9]{2}", " ".join(cols))
                if m_d:
                    res["endDate"] = m_d[-1]

        if amt_won is not None and amt_won > 0:
            res["amountEok"] = round(amt_won / 1e8, 2)
        if not res["region"] or res["region"].strip() == "-":
            full_t = soup.get_text(" ", strip=True)
            if "수출계약" in full_t or "USD" in full_t or "해외" in res["counterparty"] or any(k in res["counterparty"] for k in ("일본", "대만", "중국", "미국", "베트남", "말레이시아")):
                res["region"] = "해외"
    except Exception as e:
        res["parseErr"] = str(e)[:80]
    return res


def _fetch_dart_quarterly_financials(dart_key, corp_code, cur_year):
    """최근 2개년 분기/반기/사업보고서 매출·영업이익·OPM 수집 (연결 CFS 우선, 없으면 개별 OFS)."""
    # reprt_code: 11013=1Q, 11012=2Q(반기), 11014=3Q, 11011=4Q(사업보고서)
    periods = []
    for yr in (cur_year - 1, cur_year):
        for rcode, q_lbl in (("11013", "Q1"), ("11012", "Q2"), ("11014", "Q3"), ("11011", "FY")):
            periods.append((yr, rcode, f"{yr}-{q_lbl}"))

    out = []
    for yr, rcode, label in periods:
        try:
            r = requests.get(DART_FIN_URL, params={
                "crtfc_key": dart_key, "corp_code": corp_code,
                "bsns_year": str(yr), "reprt_code": rcode,
            }, timeout=12).json()
            if r.get("status") != "000":
                continue
            lst = r.get("list") or []
            fs_pref = "CFS" if any(x.get("fs_div") == "CFS" for x in lst) else "OFS"
            rev = op = rev_add = op_add = prev_rev_add = None
            for it in lst:
                if it.get("fs_div") != fs_pref:
                    continue
                anm = str(it.get("account_nm") or "").strip()
                if anm in ("매출액", "수익(매출액)"):
                    rev = _num(it.get("thstrm_amount"))
                    rev_add = _num(it.get("thstrm_add_amount")) or rev
                    prev_rev_add = _num(it.get("frmtrm_add_amount")) or _num(it.get("frmtrm_amount"))
                elif anm in ("영업이익", "영업이익(손실)"):
                    op = _num(it.get("thstrm_amount"))
                    op_add = _num(it.get("thstrm_add_amount")) or op
            if rev is not None and rev > 0:
                rev_eok = round(rev / 1e8, 1)
                op_eok = round(op / 1e8, 1) if op is not None else None
                opm = round(op / rev * 100.0, 1) if (op is not None and rev > 0) else None
                add_eok = round(rev_add / 1e8, 1) if rev_add else rev_eok
                yoy_add = _pct_chg(rev_add, prev_rev_add) if (rev_add and prev_rev_add) else None
                out.append({
                    "period": label,
                    "fs": fs_pref,
                    "revEok": rev_eok,
                    "opEok": op_eok,
                    "opm": opm,
                    "ytdRevEok": add_eok,
                    "ytdRevYoY": yoy_add,
                })
        except Exception:
            pass
    return out


def _extract_report_highlights(dart_key, comp_key, latest_reg_item):
    """최신 정기보고서(분기/반기/사업보고서)에서 수주잔고 · 품목별 수출/내수 · 공시 단가 구조화 추출."""
    if not latest_reg_item:
        return {}
    rcept_no = str(latest_reg_item.get("rcept_no") or "").strip()
    rep_nm = re.sub(r"\s+", " ", str(latest_reg_item.get("report_nm") or "")).strip()
    dt = str(latest_reg_item.get("rcept_dt") or "").strip()
    dt_fmt = f"{dt[:4]}-{dt[4:6]}-{dt[6:8]}" if len(dt) == 8 else dt

    info = {
        "rceptNo": rcept_no,
        "reportName": rep_nm,
        "reportDate": dt_fmt,
        "url": f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={rcept_no}",
        "backlogEok": None,
        "backlogDetail": "",
        "exportDetail": [],
        "aspNotes": [],
    }
    try:
        raw = _download_dart_doc(dart_key, rcept_no)
        soup = BeautifulSoup(raw, "html.parser")
        tables = soup.find_all("table")

        def _tbl_unit_div(tbl):
            # 직전 형제 텍스트에서 단위 확인 (백만원 -> /100, 천원 -> /100000, 원 -> /1e8)
            prev_txt = ""
            p = tbl.find_previous(["p", "div", "span", "table"])
            for _ in range(3):
                if p:
                    prev_txt = p.get_text(" ", strip=True) + " " + prev_txt
                    p = p.find_previous(["p", "div", "span"])
            if "천원" in prev_txt:
                return 1e5, "천원"
            if "백만원" in prev_txt:
                return 100.0, "백만원"
            if "억원" in prev_txt:
                return 1.0, "억원"
            return 100.0, "백만원"

        for tbl in tables:
            t_flat = re.sub(r"\s+", " ", tbl.get_text(" ", strip=True))
            if len(t_flat) > 6000:
                continue

            # 1) 수주잔고 표 추출
            if info["backlogEok"] is None and "수주잔고" in t_flat and ("품목" in t_flat or "구분" in t_flat or "수주총액" in t_flat):
                div, unit_nm = _tbl_unit_div(tbl)
                tr_list = tbl.find_all("tr")
                # 합계 행 또는 마지막 데이터 행 탐색
                cand_rows = []
                for tr in tr_list:
                    cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
                    if cols:
                        cand_rows.append(cols)
                sum_row = next((r for r in reversed(cand_rows) if any(k in r[0].replace(" ", "") for k in ("합계", "총계", "계"))), None)
                if not sum_row and len(cand_rows) >= 2:
                    sum_row = cand_rows[-1]
                if sum_row:
                    # 마지막 숫자 컬럼이 보통 수주잔고 금액
                    nums = [_num(c) for c in sum_row if re.fullmatch(r"-?[0-9,]+(?:\.[0-9]+)?", c.strip())]
                    if nums and nums[-1] > 0:
                        val = nums[-1]
                        # 단위 자동 보정 (인텍플러스/기가비스/필옵틱스 모두 백만원 단위 -> /100 = 억원)
                        if unit_nm == "백만원" and val > 5000000:
                            eok = round(val / 1e5, 1)
                        else:
                            eok = round(val / div, 1)
                        info["backlogEok"] = eok
                        # 주요 세부 품목 2~3줄 요약
                        details = []
                        for r in cand_rows[1:]:
                            if not r or any(k in r[0].replace(" ", "") for k in ("합계", "총계", "품목", "수량")):
                                continue
                            r_nums = [_num(c) for c in r if re.fullmatch(r"-?[0-9,]+(?:\.[0-9]+)?", c.strip())]
                            if r_nums and r_nums[-1] > 0:
                                details.append(f"{r[0][:22]} {round(r_nums[-1]/div, 1):,.1f}억")
                        info["backlogDetail"] = " · ".join(details[:3])

            # 2) 품목별 수출/내수 또는 매출비중 요약 추출
            if not info["exportDetail"]:
                if comp_key == "gigavis" and "AOI" in t_flat and "AOR" in t_flat and "비중" in t_flat:
                    for tr in tbl.find_all("tr"):
                        cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
                        if len(cols) >= 4 and any(k in " ".join(cols[:2]) for k in ("AOI", "AOR", "FA", "VRS", "합계")):
                            lbl = cols[1] if cols[0] in ("제품매출", "기타매출") else cols[0]
                            nums = [c for c in cols[1:] if re.match(r"^[0-9,]+(?:\.[0-9]+)?%?$", c)]
                            if len(nums) >= 2:
                                val_eok = round(_num(nums[0]) / 100.0, 1)
                                info["exportDetail"].append(f"{lbl}: {val_eok:,.1f}억 ({nums[1]})")
                elif ("수출" in t_flat and "내수" in t_flat) and ("매출" in t_flat or "품목" in t_flat or "품 목" in t_flat):
                    div, _ = _tbl_unit_div(tbl)
                    if comp_key == "intekplus" and "27,193" in t_flat or (comp_key == "intekplus" and len(re.findall(r"[0-9]{2},[0-9]{3},[0-9]{3}", t_flat)) >= 2):
                        div = 1e5  # 천원
                    cur_item = ""
                    for tr in tbl.find_all("tr"):
                        cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
                        if not cols:
                            continue
                        row_txt = " ".join(cols)
                        if "수출" in row_txt and not ("직접 제작" in row_txt or "판매경로" in row_txt):
                            # 품목명 찾기
                            if any(k in row_txt for k in ("합계", "합 계", "총계")):
                                cur_item = "수출 합계"
                            else:
                                for c in cols:
                                    if any(k in c for k in ("장비", "반도체", "OLED", "정면기", "표면처리", "식각", "외관검사", "이차전지")):
                                        cur_item = c[:20]
                                        break
                            # 첫 번째 숫자(최신 분기/기)
                            m_num = None
                            m_usd = None
                            for c in cols:
                                if c in ("수출", "내수", "매출", "제품", cur_item):
                                    continue
                                if not m_num:
                                    mm = re.search(r"([0-9][0-9,]+)", c)
                                    if mm:
                                        m_num = _num(mm.group(1))
                                if "$" in c and not m_usd:
                                    mu = re.search(r"\$[0-9,]+", c)
                                    if mu:
                                        m_usd = mu.group(0)
                            if m_num and m_num > 0:
                                val_eok = round(m_num / div, 1)
                                if val_eok >= 1.0:
                                    usd_s = f" ({m_usd}k)" if m_usd else ""
                                    info["exportDetail"].append(f"{cur_item or '수출'}: {val_eok:,.1f}억{usd_s}")

            # 3) 인텍플러스 등 대당 평균판매단가 직접 공시 표
            if not info["aspNotes"] and comp_key == "intekplus" and "$615" in t_flat or (
                not info["aspNotes"] and "반도체외관검사" in t_flat and "수출" in t_flat and "$" in t_flat and len(t_flat) < 900
            ):
                for tr in tbl.find_all("tr"):
                    cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
                    if len(cols) >= 4 and any(k in cols for k in ("내수", "수출")):
                        idx_k = next((i for i, c in enumerate(cols) if c in ("내수", "수출")), -1)
                        if idx_k >= 0 and idx_k + 3 < len(cols):
                            prefix = cols[0][:16] if idx_k > 0 else "검사기"
                            info["aspNotes"].append(
                                f"{prefix} {cols[idx_k]}: 최신 {cols[idx_k+1]} ← 전기 {cols[idx_k+2]} ← 전전기 {cols[idx_k+3]} (단위: 백만원/대 · $천/대)"
                            )
    except Exception as e:
        info["parseErr"] = str(e)[:100]
    return info


def collect_company_tracking(full_refresh=False):
    raw_customs_key = _load_env_key("DATA_GO_KR_API_KEY")
    dart_key = _load_env_key("DART_API_KEY")
    if not raw_customs_key and not dart_key:
        print("[안내] DATA_GO_KR_API_KEY / DART_API_KEY가 모두 없어 개별 기업 추적을 건너뜁니다.")
        return None

    encoded_ckey = urllib.parse.quote(urllib.parse.unquote(raw_customs_key), safe="") if raw_customs_key else ""
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    prev_companies = existing.get("companies") or {}

    # 1) 관세청 시군구별 품목별 수출입실적 (고유 (sido, hs6, year) 쌍만 중복 없이 조회!)
    # 기존 캐시에서 과거 연도 재사용
    cached_reg = {}  # (comp_key, ym) -> [expUsdK, expCnt, impUsdK, impCnt]
    if not full_refresh:
        for ck, cobj in prev_companies.items():
            for row in (cobj.get("regionalSeries") or []):
                ym = str(row.get("ym") or "")
                if ym and not row.get("pendingCustoms") and row.get("expUsdK") is not None:
                    cached_reg[(ck, ym)] = [
                        float(row.get("expUsdK") or 0),
                        int(row.get("expCnt") or 0),
                        float(row.get("impUsdK") or 0),
                        int(row.get("impCnt") or 0),
                    ]

    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    # HS 코드 조합이 변경된 회사가 있으면 전 기간 재조회하여 hsBreakdown까지 일관성 확보
    spec_changed = any(
        [x.get("hs6") for x in (prev_companies.get(c["key"], {}).get("hsCodes") or [])] != [sp["hs6"] for sp in c["customsSpecs"]]
        for c in COMPANIES
    )
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        have_all = all(
            sum(1 for (ck, ym) in cached_reg if ck == c["key"] and ym.startswith(f"{y}-")) >= 10
            for c in COMPANIES
        )
        if full_refresh or spec_changed or y >= min_refresh_year or not have_all:
            years_to_fetch.append(y)

    raw_sido_hs = {}  # (sido, hs6, year) -> {sgg: {ym: [...]}}
    if encoded_ckey and years_to_fetch:
        unique_pairs = sorted({(sp["sido"], sp["hs6"]) for c in COMPANIES for sp in c["customsSpecs"]})
        print(f"관세청 시군구별 품목별 수출입 수집 시작 (조회 연도: {years_to_fetch}, 조합 {len(unique_pairs)}개)...")
        tasks = [(sido, hs6, yr) for yr in years_to_fetch for (sido, hs6) in unique_pairs]
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
            futs = {ex.submit(_fetch_sido_hs_year, encoded_ckey, s, h, y): (s, h, y) for (s, h, y) in tasks}
            for fut in concurrent.futures.as_completed(futs):
                s, h, y = futs[fut]
                try:
                    raw_sido_hs[(s, h, y)] = fut.result()
                except Exception as e:
                    print(f"  [경고] 시군구({s}/{h}/{y}) 실패: {e}")

    # 2) 네이버 월봉 종가 병렬 수집
    monthly_prices = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as ex:
        futs = {c["key"]: ex.submit(_fetch_naver_monthly, c["code"]) for c in COMPANIES}
        for k, f in futs.items():
            monthly_prices[k] = f.result() or {}

    # 3) 기업별 데이터 조립 + OpenDART 실시간 수주공시·재무·보고서 파싱
    companies_out = {}
    for c in COMPANIES:
        ck = c["key"]
        prev_c = prev_companies.get(ck) or {}
        print(f"  - [{c['name']}({c['code']})] 시군구 관세청 + DART 수주·실적 집계 중...")

        # 3-1) 시군구 월별 시계열 병합
        ym_map = {}
        for (ck0, ym), vals in cached_reg.items():
            if ck0 == ck:
                ym_map[ym] = list(vals)

        for yr in years_to_fetch:
            # 해당 연도는 새로 합산 (복수 HS 합산 중복 방지)
            yr_acc = {}
            for sp in c["customsSpecs"]:
                sgg_dict = (raw_sido_hs.get((sp["sido"], sp["hs6"], yr)) or {}).get(sp["sgg"]) or {}
                for ym, vals in sgg_dict.items():
                    rec = yr_acc.setdefault(ym, [0.0, 0, 0.0, 0])
                    rec[0] += vals[0]
                    rec[1] += vals[1]
                    rec[2] += vals[2]
                    rec[3] += vals[3]
            for ym, vals in yr_acc.items():
                ym_map[ym] = vals

        pmap = monthly_prices.get(ck) or {}
        sorted_yms = sorted(ym_map.keys())
        reg_series = []
        by_ym = {}
        for ym in sorted_yms:
            e_k, e_cnt, i_k, i_cnt = ym_map[ym]
            row = {
                "ym": ym,
                "expUsdK": round(e_k, 1),
                "expM": round(e_k / 1000.0, 2),
                "expCnt": int(e_cnt),
                "expAspK": round(e_k / e_cnt, 1) if e_cnt > 0 else None,
                "impUsdK": round(i_k, 1),
                "impM": round(i_k / 1000.0, 2),
                "impCnt": int(i_cnt),
                "impAspK": round(i_k / i_cnt, 1) if i_cnt > 0 else None,
                "close": pmap.get(ym),
            }
            reg_series.append(row)
            by_ym[ym] = row

        for i, row in enumerate(reg_series):
            w3 = reg_series[max(0, i - 2): i + 1]
            if len(w3) == 3:
                e3_k = sum(r["expUsdK"] for r in w3)
                e3_c = sum(r["expCnt"] for r in w3)
                i3_k = sum(r["impUsdK"] for r in w3)
                row["exp3mM"] = round(e3_k / 1000.0, 2)
                row["exp3mCnt"] = int(e3_c)
                row["exp3mAspK"] = round(e3_k / e3_c, 1) if e3_c > 0 else None
                row["imp3mM"] = round(i3_k / 1000.0, 2)
            else:
                row["exp3mM"] = row["exp3mCnt"] = row["exp3mAspK"] = row["imp3mM"] = None

        for i, row in enumerate(reg_series):
            ym = row["ym"]
            y, m = int(ym[:4]), int(ym[5:7])
            yoy = by_ym.get(f"{y - 1:04d}-{m:02d}")
            row["exp3mYoY"] = _pct_chg(row["exp3mM"], yoy["exp3mM"] if yoy else None)
            row["imp3mYoY"] = _pct_chg(row["imp3mM"], yoy["imp3mM"] if yoy else None)
            row["exp3mAspYoY"] = _pct_chg(row["exp3mAspK"], yoy["exp3mAspK"] if yoy else None)

        # 연간 합계 요약 (2024 / 2025 / 2026) — 관세청 확정월 기준
        yearly_reg = []
        for yr in (cur_year - 2, cur_year - 1, cur_year):
            yr_rows = [r for r in reg_series if not r.get("pendingCustoms") and r["ym"].startswith(f"{yr}-")]
            if yr_rows:
                e_k = sum(r["expUsdK"] for r in yr_rows)
                e_c = sum(r["expCnt"] for r in yr_rows)
                i_k = sum(r["impUsdK"] for r in yr_rows)
                yearly_reg.append({
                    "year": yr,
                    "months": len(yr_rows),
                    "expM": round(e_k / 1000.0, 2),
                    "expCnt": int(e_c),
                    "expAspK": round(e_k / e_c, 1) if e_c > 0 else None,
                    "impM": round(i_k / 1000.0, 2),
                })

        # 관세청 최신 확정월 이후의 진행/확정 월봉 주가(예: 2026-12)를 시계열 끝에 추가하여 차트 주가선 연장
        lt_reg = reg_series[-1] if reg_series else {}
        last_customs_ym = lt_reg.get("ym") or ""
        extra_price_yms = sorted(ym for ym in pmap.keys() if last_customs_ym and ym > last_customs_ym and pmap.get(ym))
        for eym in extra_price_yms:
            reg_series.append({
                "ym": eym,
                "pendingCustoms": True,
                "expUsdK": None,
                "expM": None,
                "expCnt": None,
                "expAspK": None,
                "impUsdK": None,
                "impM": None,
                "impCnt": None,
                "impAspK": None,
                "exp3mM": None,
                "exp3mCnt": None,
                "exp3mAspK": None,
                "imp3mM": None,
                "exp3mYoY": None,
                "imp3mYoY": None,
                "exp3mAspYoY": None,
                "close": pmap.get(eym),
            })

        # HS 코드별 연도별 세부 분해 (2025 / 2026) — 신규 조회된 연도는 갱신, 기존 캐시 보존
        prev_hs_map = {
            h["hs6"]: h for h in (prev_c.get("hsBreakdown") or []) if isinstance(h, dict) and h.get("hs6")
        }
        hs_breakdown = []
        for sp in c["customsSpecs"]:
            hs6 = sp["hs6"]
            prev_hb = prev_hs_map.get(hs6) or {}
            by_yr_hs = dict(prev_hb.get("byYear") or {})
            for yr in years_to_fetch:
                if yr < cur_year - 2:
                    continue
                sgg_dict = (raw_sido_hs.get((sp["sido"], hs6, yr)) or {}).get(sp["sgg"]) or {}
                e_k = sum(v[0] for v in sgg_dict.values())
                e_c = sum(v[1] for v in sgg_dict.values())
                i_k = sum(v[2] for v in sgg_dict.values())
                by_yr_hs[str(yr)] = {
                    "months": len(sgg_dict),
                    "expM": round(e_k / 1000.0, 2),
                    "expCnt": int(e_c),
                    "expAspK": round(e_k / e_c, 1) if e_c > 0 else None,
                    "impM": round(i_k / 1000.0, 2),
                }
            hs_breakdown.append({
                "hs6": hs6,
                "hsk10": sp.get("hsk10") or "",
                "label": sp.get("label") or "",
                "sgg": sp["sgg"],
                "byYear": by_yr_hs,
            })

        # 3-2) OpenDART 수주공시 + 분기 실적 + 최신 보고서 수주잔고/수출/단가
        dart_out = {
            "orders": [],
            "orderSummary": {},
            "financials": [],
            "latestReport": {},
        }
        if dart_key:
            try:
                rl = requests.get(DART_LIST_URL, params={
                    "crtfc_key": dart_key,
                    "corp_code": c["corpCode"],
                    "bgn_de": f"{cur_year - 2}0101",
                    "page_count": "100",
                }, timeout=20).json()
                disc_list = rl.get("list") or []

                # 수주공시 캐시 재사용 (이미 파싱한 rcept_no는 재다운로드 안 함)
                prev_ord_map = {
                    o["rceptNo"]: o
                    for o in ((prev_c.get("dart") or {}).get("orders") or [])
                    if isinstance(o, dict) and o.get("rceptNo") and not full_refresh
                }
                order_items = [
                    it for it in disc_list
                    if "단일판매" in (it.get("report_nm") or "") or "공급계약체결" in (it.get("report_nm") or "")
                ]
                parsed_orders = []
                for it in order_items[:40]:
                    rno = str(it.get("rcept_no") or "").strip()
                    if rno in prev_ord_map and prev_ord_map[rno].get("amountEok") is not None:
                        parsed_orders.append(prev_ord_map[rno])
                    else:
                        parsed_orders.append(_parse_order_disclosure(dart_key, it))
                        time.sleep(0.08)

                # 연도별 수주 집계 (단순 합산 — 기재정정 중복을 피하기 위해 동일 계약일/상대방 정정 제외하고 원공시 우선 참고)
                by_yr = {}
                for yr in (cur_year - 2, cur_year - 1, cur_year):
                    yr_ords = [o for o in parsed_orders if str(o.get("date") or "").startswith(f"{yr}-")]
                    non_amend = [o for o in yr_ords if not o.get("isAmend")]
                    use_ords = non_amend if non_amend else yr_ords
                    tot_eok = round(sum(o["amountEok"] for o in use_ords if o.get("amountEok")), 1)
                    exp_ords = [o for o in use_ords if "해외" in (o.get("region") or "") or "수출" in (o.get("region") or "")]
                    exp_eok = round(sum(o["amountEok"] for o in exp_ords if o.get("amountEok")), 1)
                    by_yr[str(yr)] = {
                        "count": len(use_ords),
                        "totalCount": len(yr_ords),
                        "amountEok": tot_eok,
                        "exportEok": exp_eok,
                    }

                reg_items = [
                    it for it in disc_list
                    if any(k in (it.get("report_nm") or "") for k in ("분기보고서", "반기보고서", "사업보고서"))
                    and "첨부" not in (it.get("report_nm") or "")
                ]
                latest_reg = reg_items[0] if reg_items else None
                prev_rep = (prev_c.get("dart") or {}).get("latestReport") or {}
                if (
                    latest_reg
                    and not full_refresh
                    and prev_rep.get("rceptNo") == str(latest_reg.get("rcept_no") or "").strip()
                    and (prev_rep.get("backlogEok") is not None or prev_rep.get("exportDetail"))
                ):
                    rep_hl = prev_rep
                else:
                    rep_hl = _extract_report_highlights(dart_key, ck, latest_reg)

                fins = _fetch_dart_quarterly_financials(dart_key, c["corpCode"], cur_year)
                dart_out = {
                    "orders": parsed_orders[:25],
                    "orderSummary": {
                        "byYear": by_yr,
                        "latestOrderDate": parsed_orders[0]["date"] if parsed_orders else "",
                        "latestOrderAmtEok": parsed_orders[0].get("amountEok") if parsed_orders else None,
                    },
                    "financials": fins,
                    "latestReport": rep_hl,
                }
            except Exception as e:
                print(f"    [경고] {c['name']} DART 수집 오류: {e}")

        cur_p_ym = sorted(pmap.keys())[-1] if pmap else ""
        companies_out[ck] = {
            "code": c["code"],
            "corpCode": c["corpCode"],
            "key": ck,
            "name": c["name"],
            "role": c["role"],
            "color": c["color"],
            "hq": c["hq"],
            "purity": c["purity"],
            "purityNote": c["purityNote"],
            "regionLabel": c["regionLabel"],
            "hsSummary": c["hsSummary"],
            "hsCodes": [
                {"hs6": sp["hs6"], "hsk10": sp.get("hsk10") or "", "label": sp.get("label") or "", "sgg": sp["sgg"]}
                for sp in c["customsSpecs"]
            ],
            "hsBreakdown": hs_breakdown,
            "currentYm": cur_p_ym,
            "currentPrice": pmap.get(cur_p_ym) if cur_p_ym else None,
            "regionalLatest": {
                "ym": lt_reg.get("ym") or "",
                "expM": lt_reg.get("expM"),
                "exp3mM": lt_reg.get("exp3mM"),
                "exp3mYoY": lt_reg.get("exp3mYoY"),
                "exp3mCnt": lt_reg.get("exp3mCnt"),
                "exp3mAspK": lt_reg.get("exp3mAspK"),
                "exp3mAspYoY": lt_reg.get("exp3mAspYoY"),
                "imp3mM": lt_reg.get("imp3mM"),
                "imp3mYoY": lt_reg.get("imp3mYoY"),
            },
            "regionalYearly": yearly_reg,
            "regionalSeries": reg_series,
            "dart": dart_out,
        }

    latest_ym = max((c["regionalLatest"].get("ym") or "" for c in companies_out.values()), default="")
    sig_src = {
        "latestYm": latest_ym,
        "orders": {k: (v["dart"]["orderSummary"].get("latestOrderDate"), v["dart"]["orderSummary"].get("latestOrderAmtEok")) for k, v in companies_out.items()},
        "reg": {k: v["regionalLatest"].get("exp3mM") for k, v in companies_out.items()},
    }
    data_sig = hashlib.sha256(json.dumps(sig_src, sort_keys=True, separators=(",", ":")).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "latestYm": latest_ym,
        "order": [c["key"] for c in COMPANIES],
        "companies": companies_out,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(f"★ 저장 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, 최신 관세청월: {latest_ym})")
    for c in COMPANIES:
        co = companies_out[c["key"]]
        rl = co["regionalLatest"]
        dr = co["dart"]
        os26 = (dr.get("orderSummary") or {}).get("byYear", {}).get(str(cur_year)) or {}
        rep = dr.get("latestReport") or {}
        print(
            f"   · {co['name']:6s} | 시군구 3M수출 ${rl.get('exp3mM')}M(YoY {rl.get('exp3mYoY')}%, ${rl.get('exp3mAspK')}k/건) | "
            f"DART {cur_year}수주 {os26.get('count', 0)}건({os26.get('amountEok', 0)}억) | 수주잔고 {rep.get('backlogEok')}억"
        )
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_company_tracking(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
