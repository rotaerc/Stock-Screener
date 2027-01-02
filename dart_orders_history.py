# -*- coding: utf-8 -*-
"""
업종별 OpenDART 대형 수주공시 (단일판매·공급계약체결) 2020년~최신 장기 시계열 수집기
====================================================================================================
- 2020-01-01 ~ 최신까지 6대 수주 핵심 섹터(전력기기·조선·선박엔진·방산·바이오CDMO·2차전지)의
  OpenDART '단일판매·공급계약체결' 원공시를 전수 수집·파싱하여 분기별/연도별 수주 추이 생성.
- rceptNo(접수번호) 영구 캐시를 사용하여 최초 1회 수집 이후에는 신규 공시만 증분 수집(수 초 소요).
- 조선 업종 합산 시 중간지주(HD한국조선해양)와 자회사(HD현대중공업) 중복 합산 방지 처리(개별 조회 가능).

사용법:
    python dart_orders_history.py              # 증분 수집 + index.html 재빌드
    python dart_orders_history.py --no-build   # 수집만 (JSON 저장)
    python dart_orders_history.py --full       # 2020년부터 전체 재파싱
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
import warnings
import zipfile
from datetime import datetime, timezone, timedelta

import requests
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning

warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(HERE, ".env")
OUT_JSON = os.path.join(HERE, "dart_orders_history.json")
KST = timezone(timedelta(hours=9))

DART_LIST_URL = "https://opendart.fss.or.kr/api/list.json"
DART_DOC_URL = "https://opendart.fss.or.kr/api/document.xml"
START_DATE = "20200101"
START_YEAR = 2020

# 업종별 수주 추적 대상 기업 정의
# excludeFromTotal=True 인 종목은 업종 합산 막대에서 중복 방지 제외 (개별 선택 시 조회 가능)
SECTOR_ORDER_SPECS = [
    {
        "key": "power",
        "sectorKey": "power",
        "subKey": "",
        "icon": "⚡",
        "name": "전력기기·전선",
        "short": "전력기기",
        "color": "#ea580c",
        "note": "변압기·초고압케이블 대형 수주공시 합산 (단일판매·공급계약 원공시 기준)",
        "stocks": [
            {"code": "267260", "corpCode": "01205851", "key": "hdelec",  "name": "HD현대일렉트릭", "color": "#ea580c"},
            {"code": "298040", "corpCode": "01316245", "key": "hyosung", "name": "효성중공업",     "color": "#dc2626"},
            {"code": "010120", "corpCode": "00105855", "key": "lselec",  "name": "LS ELECTRIC",    "color": "#2563eb"},
            {"code": "001440", "corpCode": "00113207", "key": "taihan",  "name": "대한전선",       "color": "#0d9488"},
            {"code": "000500", "corpCode": "00104768", "key": "gaon",    "name": "가온전선",       "color": "#7c3aed"},
        ],
    },
    {
        "key": "shipbuilding_yard",
        "sectorKey": "shipbuilding",
        "subKey": "yard",
        "icon": "🚢",
        "name": "조선 (대형선)",
        "short": "조선",
        "color": "#0369a1",
        "note": "중복 합산 방지를 위해 업종 합산은 HD한국조선해양(그룹 통합)·한화오션·삼성중공업 기준 (HD현대중공업은 개별 선택 조회)",
        "stocks": [
            {"code": "009540", "corpCode": "00164830", "key": "hdksoe",      "name": "HD한국조선해양", "color": "#0369a1"},
            {"code": "042660", "corpCode": "00111704", "key": "hanwhaocean", "name": "한화오션",       "color": "#ea580c"},
            {"code": "010140", "corpCode": "00126478", "key": "shi",         "name": "삼성중공업",     "color": "#0d9488"},
            {"code": "329180", "corpCode": "01390344", "key": "hdhhi",       "name": "HD현대중공업",   "color": "#2563eb", "excludeFromTotal": True},
        ],
    },
    {
        "key": "shipbuilding_engine",
        "sectorKey": "shipbuilding",
        "subKey": "engine",
        "icon": "⚙️",
        "name": "선박엔진",
        "short": "선박엔진",
        "color": "#7c3aed",
        "note": "선박용 저속 추진엔진 전업 2사(HD현대마린엔진·한화엔진) 수주공시 합산",
        "stocks": [
            {"code": "071970", "corpCode": "00406046", "key": "hdmarineeng", "name": "HD현대마린엔진", "color": "#dc2626"},
            {"code": "082740", "corpCode": "00361008", "key": "hanwhaeng",   "name": "한화엔진",       "color": "#7c3aed"},
        ],
    },
    {
        "key": "defense",
        "sectorKey": "defense",
        "subKey": "",
        "icon": "🛡️",
        "name": "방산 (K-방산)",
        "short": "방산",
        "color": "#15803d",
        "note": "국내 5대 방산주(한화에어로·현대로템·LIG넥스원·KAI·풍산) 대형 수주공시 합산",
        "stocks": [
            {"code": "012450", "corpCode": "00126566", "key": "hanwhaaero", "name": "한화에어로스페이스", "color": "#15803d"},
            {"code": "064350", "corpCode": "00302926", "key": "rotem",      "name": "현대로템",           "color": "#0d9488"},
            {"code": "079550", "corpCode": "00503668", "key": "lignex1",    "name": "LIG넥스원",          "color": "#2563eb"},
            {"code": "047810", "corpCode": "00309503", "key": "kai",        "name": "한국항공우주",       "color": "#7c3aed"},
            {"code": "103140", "corpCode": "00684714", "key": "poongsan",   "name": "풍산",               "color": "#b45309"},
        ],
    },
    {
        "key": "bio",
        "sectorKey": "bio",
        "subKey": "",
        "icon": "🧬",
        "name": "바이오·CDMO",
        "short": "바이오",
        "color": "#7c3aed",
        "note": "삼성바이오로직스(CDMO)·셀트리온·SK바이오팜·유한양행 대형 공급·위탁생산(CMO) 수주공시 합산",
        "stocks": [
            {"code": "207940", "corpCode": "00877059", "key": "sambalogics", "name": "삼성바이오로직스", "color": "#7c3aed"},
            {"code": "068270", "corpCode": "00413046", "key": "celltrion",   "name": "셀트리온",         "color": "#2563eb"},
            {"code": "326030", "corpCode": "00858364", "key": "skbiopharm",  "name": "SK바이오팜",       "color": "#0d9488"},
            {"code": "000100", "corpCode": "00145109", "key": "yuhan",       "name": "유한양행",         "color": "#ea580c"},
        ],
    },
    {
        "key": "battery",
        "sectorKey": "battery",
        "subKey": "",
        "icon": "🔋",
        "name": "2차전지 (셀·양극재·음극재)",
        "short": "2차전지",
        "color": "#0284c7",
        "note": "배터리셀·양극재·음극재 주요 6사 중장기 공급계약 수주공시 합산 (셀/양극재/음극재 하위 탭에서도 연동 표시)",
        "stocks": [
            {"code": "373220", "corpCode": "01515323", "key": "lges",     "name": "LG에너지솔루션", "color": "#dc2626"},
            {"code": "006400", "corpCode": "00126362", "key": "sdi",      "name": "삼성SDI",        "color": "#0d9488"},
            {"code": "247540", "corpCode": "01154605", "key": "ecoprobm", "name": "에코프로비엠",   "color": "#0284c7"},
            {"code": "003670", "corpCode": "00155276", "key": "poscofm",  "name": "포스코퓨처엠",   "color": "#2563eb"},
            {"code": "066970", "corpCode": "00382199", "key": "lnf",      "name": "엘앤에프",       "color": "#7c3aed"},
            {"code": "005070", "corpCode": "00136244", "key": "cosmoam",  "name": "코스모신소재",   "color": "#059669"},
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


def _fetch_corp_order_list(dart_key, corp_code, bgn_de=START_DATE):
    """단일 기업의 2020년~최신 '단일판매·공급계약체결' 공시 목록 전수 조회 (원공시 + 정정 구분)."""
    out = []
    for pg in range(1, 15):
        try:
            js = requests.get(DART_LIST_URL, params={
                "crtfc_key": dart_key,
                "corp_code": corp_code,
                "bgn_de": bgn_de,
                "pblntf_ty": "I",
                "page_no": str(pg),
                "page_count": "100",
            }, timeout=20).json()
        except Exception:
            break
        if js.get("status") not in ("000", None):
            break
        lst = js.get("list") or []
        for it in lst:
            rn = re.sub(r"\s+", " ", str(it.get("report_nm") or "")).strip()
            if "단일판매" not in rn and "공급계약체결" not in rn:
                continue
            if "해지" in rn or "철회" in rn:
                continue
            out.append(it)
        if pg >= int(js.get("total_page") or 1):
            break
    return out


def _parse_single_order_doc(dart_key, stock_key, stock_name, item, retries=2):
    """OpenDART document.xml에서 계약금액(억원)·매출대비·계약명·상대방·납기 파싱."""
    rcept_no = str(item.get("rcept_no") or "").strip()
    dt = str(item.get("rcept_dt") or "").strip()
    dt_fmt = f"{dt[:4]}-{dt[4:6]}-{dt[6:8]}" if len(dt) == 8 else dt
    title = re.sub(r"\s+", " ", str(item.get("report_nm") or "")).strip()
    is_amend = "정정" in title

    res = {
        "rceptNo": rcept_no,
        "stockKey": stock_key,
        "stockName": stock_name,
        "date": dt_fmt,
        "title": title,
        "isAmend": is_amend,
        "contractName": "",
        "amountEok": None,
        "salesRatioPct": None,
        "counterparty": "",
        "region": "",
        "endDate": "",
        "url": f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={rcept_no}",
    }

    for attempt in range(retries):
        try:
            r = requests.get(DART_DOC_URL, params={"crtfc_key": dart_key, "rcept_no": rcept_no}, timeout=25)
            r.raise_for_status()
            if not r.content or r.content[:2] != b"PK":
                if attempt + 1 < retries:
                    time.sleep(0.6)
                    continue
                return res
            zf = zipfile.ZipFile(io.BytesIO(r.content))
            raw_bytes = max((zf.read(fn) for fn in zf.namelist()), key=len)
            try:
                raw = raw_bytes.decode("utf-8")
            except UnicodeDecodeError:
                raw = raw_bytes.decode("cp949", errors="ignore")
            soup = BeautifulSoup(raw, "html.parser")

            amt_won = None
            amt_priority = 0  # 높을수록 신뢰 (총액/확정/계약금액(원))
            for tr in soup.find_all("tr"):
                cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
                cols = [c for c in cols if c != ""]
                if not cols:
                    continue
                c0 = cols[0]
                c_head = " ".join(cols[:2])
                val = cols[-1] if len(cols) >= 2 else ""

                if ("계약내용" in c0 or "계약 내용" in c0 or "체결계약명" in c_head or "계약명" in c0) and len(cols) >= 2 and not res["contractName"]:
                    if val not in ("-", "해당없음", "계약내용"):
                        res["contractName"] = val[:80]
                elif (
                    "계약금액" in c_head
                    and "조건부" not in c_head
                    and "최근" not in c_head
                    and "매출" not in c_head
                    and "비율" not in c_head
                    and "변동" not in c_head
                    and "정정전" not in c_head
                ) and len(cols) >= 2:
                    # 단위 확인
                    unit_mult = 1.0
                    if "백만원" in c_head:
                        unit_mult = 1e6
                    elif "천원" in c_head:
                        unit_mult = 1e3
                    elif "억원" in c_head:
                        unit_mult = 1e8

                    min_digits = 2 if unit_mult >= 1e6 else 6
                    nums = []
                    for x in cols[1:]:
                        if "%" in x or "USD" in x or "$" in x:
                            continue
                        cleaned = re.sub(r"[^0-9]", "", x)
                        if len(cleaned) >= min_digits:
                            nums.append(float(cleaned) * unit_mult)
                    if nums:
                        cand = nums[-1]
                        prio = 3 if ("총액" in c_head or "계약금액(원)" in c_head) else (2 if "확정" in c_head else 1)
                        if cand > 0 and (amt_won is None or prio > amt_priority):
                            amt_won = cand
                            amt_priority = prio
                elif ("매출액대비" in c_head or "매출액 대비" in c_head) and res["salesRatioPct"] is None:
                    mp = re.findall(r"[0-9]+(?:\.[0-9]+)?", " ".join(cols[1:]))
                    if mp:
                        v_p = float(mp[-1])
                        if 0 < v_p < 5000:
                            res["salesRatioPct"] = round(v_p, 1)
                elif "계약상대" in c_head and len(cols) >= 2 and not res["counterparty"]:
                    if val not in ("-", "계약상대", "계약상대방"):
                        res["counterparty"] = val[:55]
                elif ("공급지역" in c_head or "판매ㆍ공급지역" in c_head) and len(cols) >= 2 and not res["region"]:
                    if val not in ("-", "판매ㆍ공급지역"):
                        res["region"] = val[:35]
                elif ("종료일" in c_head) and not res["endDate"]:
                    md = re.findall(r"20[0-9]{2}-[0-9]{2}-[0-9]{2}", " ".join(cols))
                    if md:
                        res["endDate"] = md[-1]

            if amt_won and amt_won > 0:
                res["amountEok"] = round(amt_won / 1e8, 1)
            return res
        except Exception:
            if attempt + 1 < retries:
                time.sleep(0.5)
    return res


def _ym_to_q(dt_str):
    if not dt_str or len(dt_str) < 7:
        return ""
    yr = dt_str[:4]
    mo = int(dt_str[5:7])
    q = (mo - 1) // 3 + 1
    return f"{yr}-Q{q}"


def _all_quarters(start_yr, end_yr, end_q):
    qs = []
    for y in range(start_yr, end_yr + 1):
        max_q = end_q if y == end_yr else 4
        for q in range(1, max_q + 1):
            qs.append(f"{y}-Q{q}")
    return qs


def collect_dart_orders_history(full_refresh=False):
    dart_key = _load_env_key("DART_API_KEY")
    if not dart_key:
        print("[안내] DART_API_KEY가 없어 OpenDART 장기 수주 수집을 건너뜁니다.")
        return None

    now_kst = datetime.now(KST)
    cur_year = now_kst.year
    # 1월 초에는 아직 당해 1분기 수주가 적을 수 있으므로 현재 분기까지 포함
    cur_q = (now_kst.month - 1) // 3 + 1

    existing = _read_json(OUT_JSON)
    # rceptNo 영구 캐시 로드
    doc_cache = {}
    if not full_refresh and isinstance(existing.get("_docCache"), dict):
        doc_cache = {
            k: v for k, v in existing["_docCache"].items()
            if isinstance(v, dict) and v.get("rceptNo")
        }

    # 1) 모든 고유 기업의 2020~최신 공시 목록 병렬 조회
    unique_corps = {}
    for spec in SECTOR_ORDER_SPECS:
        for st in spec["stocks"]:
            unique_corps[st["corpCode"]] = (st["key"], st["name"])

    print(f"OpenDART 2020~{cur_year} 대형 수주공시 목록 조회 시작 ({len(unique_corps)}개 기업)...")
    corp_lists = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
        futs = {cc: ex.submit(_fetch_corp_order_list, dart_key, cc, START_DATE) for cc in unique_corps}
        for cc, f in futs.items():
            corp_lists[cc] = f.result() or []

    # 2) 캐시에 없는 원공시(및 최근 1년 정정공시)만 병렬 다운로드·파싱
    to_parse = []
    seen_rno = set()
    recent_cut = f"{cur_year - 1}0101"
    for cc, items in corp_lists.items():
        st_key, st_name = unique_corps[cc]
        for it in items:
            rno = str(it.get("rcept_no") or "").strip()
            if not rno or rno in seen_rno:
                continue
            seen_rno.add(rno)
            rn = str(it.get("report_nm") or "")
            is_amend = "정정" in rn
            dt_raw = str(it.get("rcept_dt") or "")
            # 과거 연도 기재정정은 중복 합산 대상이 아니므로 최근 1년치만 상세 파싱, 원공시는 2020년부터 전수 파싱!
            if is_amend and dt_raw < recent_cut:
                continue
            if rno in doc_cache and (doc_cache[rno].get("amountEok") is not None or doc_cache[rno].get("_encV2")):
                continue
            to_parse.append((st_key, st_name, it))

    print(f"  - 전체 원공시/최근공시 대상 {len(seen_rno)}건 중 신규 파싱 대상 {len(to_parse)}건 (캐시 적중 {len(doc_cache)}건)")
    if to_parse:
        done = 0
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
            futs = [ex.submit(_parse_single_order_doc, dart_key, sk, sn, it) for (sk, sn, it) in to_parse]
            for f in concurrent.futures.as_completed(futs):
                done += 1
                rec = f.result()
                if rec and rec.get("rceptNo"):
                    rec["_parsed"] = True
                    rec["_encV2"] = True
                    doc_cache[rec["rceptNo"]] = rec
                if done % 150 == 0 or done == len(to_parse):
                    print(f"    ... 파싱 진행 {done}/{len(to_parse)}건")

    # 3) 업종별 분기/연도별 시계열 및 최근 공시 리스트 조립
    # 데이터가 실제 존재하는 마지막 분기 결정 (예: 2027-01-02에 2027-Q1 공시가 없으면 2026-Q4까지 깔끔하게)
    all_valid_dates = [
        v.get("date") or ""
        for v in doc_cache.values()
        if not v.get("isAmend") and v.get("amountEok")
    ]
    max_dt = max(all_valid_dates) if all_valid_dates else f"{cur_year - 1}-12-31"
    end_yr = int(max_dt[:4]) if len(max_dt) >= 4 else cur_year - 1
    end_q = (int(max_dt[5:7]) - 1) // 3 + 1 if len(max_dt) >= 7 else 4
    quarters = _all_quarters(START_YEAR, end_yr, end_q)
    years = [str(y) for y in range(START_YEAR, end_yr + 1)]

    sectors_out = {}
    overview_rows = []

    for spec in SECTOR_ORDER_SPECS:
        skey = spec["key"]
        st_defs = spec["stocks"]
        excl_keys = {s["key"] for s in st_defs if s.get("excludeFromTotal")}

        # 해당 업종 소속 원공시 + 최근 공시 수집
        sec_orig = []
        sec_all_recent = []
        for st in st_defs:
            cc = st["corpCode"]
            for it in (corp_lists.get(cc) or []):
                rno = str(it.get("rcept_no") or "").strip()
                rec = doc_cache.get(rno)
                if not rec:
                    continue
                row = {
                    "rceptNo": rec["rceptNo"],
                    "stockKey": st["key"],
                    "stockName": st["name"],
                    "date": rec.get("date") or "",
                    "title": rec.get("title") or "",
                    "isAmend": bool(rec.get("isAmend")),
                    "contractName": rec.get("contractName") or "",
                    "amountEok": rec.get("amountEok"),
                    "salesRatioPct": rec.get("salesRatioPct"),
                    "counterparty": rec.get("counterparty") or "",
                    "region": rec.get("region") or "",
                    "endDate": rec.get("endDate") or "",
                    "url": rec.get("url") or "",
                    "excludeFromTotal": st["key"] in excl_keys,
                }
                if not row["isAmend"] and row["amountEok"]:
                    sec_orig.append(row)
                sec_all_recent.append(row)

        sec_all_recent.sort(key=lambda x: (x["date"], x["rceptNo"]), reverse=True)

        # 분기별 집계 (전체 합산 + 기업별 분해 + 4분기 이동합 TTM + 최다/최대 계약)
        q_map = {q: {"q": q, "totalEok": 0.0, "count": 0, "byStock": {s["key"]: 0.0 for s in st_defs}, "cntByStock": {s["key"]: 0 for s in st_defs}, "topOrder": None} for q in quarters}
        y_map = {y: {"year": y, "totalEok": 0.0, "count": 0, "byStock": {s["key"]: 0.0 for s in st_defs}, "cntByStock": {s["key"]: 0 for s in st_defs}} for y in years}

        for o in sec_orig:
            q = _ym_to_q(o["date"])
            yr = o["date"][:4]
            amt = float(o["amountEok"] or 0.0)
            sk0 = o["stockKey"]
            if q in q_map:
                q_map[q]["byStock"][sk0] = round(q_map[q]["byStock"][sk0] + amt, 1)
                q_map[q]["cntByStock"][sk0] += 1
                if not o["excludeFromTotal"]:
                    q_map[q]["totalEok"] = round(q_map[q]["totalEok"] + amt, 1)
                    q_map[q]["count"] += 1
                    top0 = q_map[q]["topOrder"]
                    if top0 is None or amt > top0["amountEok"]:
                        q_map[q]["topOrder"] = {
                            "stockName": o["stockName"],
                            "amountEok": amt,
                            "contractName": (o["contractName"] or o["title"])[:42],
                        }
            if yr in y_map:
                y_map[yr]["byStock"][sk0] = round(y_map[yr]["byStock"][sk0] + amt, 1)
                y_map[yr]["cntByStock"][sk0] += 1
                if not o["excludeFromTotal"]:
                    y_map[yr]["totalEok"] = round(y_map[yr]["totalEok"] + amt, 1)
                    y_map[yr]["count"] += 1

        q_series = [q_map[q] for q in quarters]
        for i, qr in enumerate(q_series):
            w4 = q_series[max(0, i - 3): i + 1]
            qr["ttmEok"] = round(sum(x["totalEok"] for x in w4), 1) if len(w4) == 4 else None
            # 기업별 4분기 이동합
            qr["ttmByStock"] = {}
            if len(w4) == 4:
                for s in st_defs:
                    sk0 = s["key"]
                    qr["ttmByStock"][sk0] = round(sum(x["byStock"].get(sk0, 0.0) for x in w4), 1)
            prev_q = q_series[i - 4] if i >= 4 else None
            if prev_q and prev_q["totalEok"] > 0:
                qr["yoyPct"] = round((qr["totalEok"] - prev_q["totalEok"]) / prev_q["totalEok"] * 100.0, 1)
            else:
                qr["yoyPct"] = None

        y_series = [y_map[y] for y in years]
        for i, yr_row in enumerate(y_series):
            prev_y = y_series[i - 1] if i > 0 else None
            if prev_y and prev_y["totalEok"] > 0:
                yr_row["yoyPct"] = round((yr_row["totalEok"] - prev_y["totalEok"]) / prev_y["totalEok"] * 100.0, 1)
            else:
                yr_row["yoyPct"] = None

        # 요약 KPI
        latest_yr = y_series[-1] if y_series else {}
        prev_yr = y_series[-2] if len(y_series) >= 2 else {}
        cum_eok = round(sum(y["totalEok"] for y in y_series), 1)
        cum_cnt = sum(y["count"] for y in y_series)
        peak_yr = max(y_series, key=lambda x: x["totalEok"]) if y_series else {}

        sectors_out[skey] = {
            "key": skey,
            "sectorKey": spec["sectorKey"],
            "subKey": spec["subKey"],
            "icon": spec["icon"],
            "name": spec["name"],
            "short": spec["short"],
            "color": spec["color"],
            "note": spec["note"],
            "stocks": [
                {
                    "code": s["code"], "key": s["key"], "name": s["name"],
                    "color": s["color"], "excludeFromTotal": bool(s.get("excludeFromTotal")),
                }
                for s in st_defs
            ],
            "summary": {
                "latestYear": latest_yr.get("year") or "",
                "latestYearEok": latest_yr.get("totalEok"),
                "latestYearCount": latest_yr.get("count"),
                "latestYearYoY": latest_yr.get("yoyPct"),
                "prevYear": prev_yr.get("year") or "",
                "prevYearEok": prev_yr.get("totalEok"),
                "peakYear": peak_yr.get("year") or "",
                "peakYearEok": peak_yr.get("totalEok"),
                "cumEok": cum_eok,
                "cumCount": cum_cnt,
            },
            "yearly": y_series,
            "quarterly": q_series,
            "recentOrders": sec_all_recent[:45],
        }

        overview_rows.append({
            "key": skey,
            "sectorKey": spec["sectorKey"],
            "subKey": spec["subKey"],
            "icon": spec["icon"],
            "name": spec["name"],
            "short": spec["short"],
            "color": spec["color"],
            "byYear": {y["year"]: y["totalEok"] for y in y_series},
            "latestYear": latest_yr.get("year") or "",
            "latestYearEok": latest_yr.get("totalEok"),
            "latestYearYoY": latest_yr.get("yoyPct"),
            "cumEok": cum_eok,
            "cumCount": cum_cnt,
        })

    sig_payload = [(r["key"], r["latestYear"], r["latestYearEok"], r["cumCount"]) for r in overview_rows]
    data_sig = hashlib.sha256(json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "startYear": START_YEAR,
        "endYear": end_yr,
        "years": years,
        "quarters": quarters,
        "order": [s["key"] for s in SECTOR_ORDER_SPECS],
        "overview": overview_rows,
        "sectors": sectors_out,
        "_docCache": doc_cache,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(f"★ 저장 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, 2020~{end_yr}, 캐시 {len(doc_cache)}건)")
    for r in overview_rows:
        yrs_txt = " / ".join(f"{y[2:]}:{r['byYear'].get(y, 0)/10000:.1f}조" for y in years[-4:])
        print(f"   · {r['icon']} {r['short']:8s} | 누적 {r['cumCount']:3d}건 · {r['cumEok']/10000:.2f}조 | 최근({yrs_txt})")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_dart_orders_history(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
