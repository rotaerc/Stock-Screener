# -*- coding: utf-8 -*-
"""
한경 컨센서스 + 네이버 금융(증권) 산업 리포트 통합 수집 · PDF/본문 핵심 요약 · 중요도 자동 랭킹 모듈
- 출처 1: 한경 컨센서스 산업분석 (https://consensus.hankyung.com/analysis/list?skinType=industry)
- 출처 2: 네이버 금융 산업분석 (https://m.stock.naver.com/api/research/industry)
- 매일 2회(09:15 · 16:03 KST) 자동 업데이트 → industry_reports.json (최근 30일 보관)
"""

import os
import re
import io
import sys
import json
import time
import html as html_lib
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

HK_INDUSTRY_URL = "https://consensus.hankyung.com/analysis/list?skinType=industry"
NV_INDUSTRY_LIST_API = "https://m.stock.naver.com/api/research/industry"
NV_INDUSTRY_DETAIL_API = "https://m.stock.naver.com/api/research/industry/{rid}"

# 표준 산업 카테고리 매핑 (키워드 우선순위 순)
SECTOR_RULES = [
    ("반도체·AI", ["반도체", "hbm", "메모리", "파운드리", "소부장", "dram", "낸드", "nand", "ai칩", "ai 서버", "ai서버", "gpu", "cxl", "유리기판", "기판", "웨이퍼", "노광", "장비", "전자부품", "it하드웨어", "전기전자", "디스플레이", "oled"]),
    ("전력·원전·에너지", ["전력", "변압기", "전선", "원전", "원자력", "smr", "신재생", "태양광", "풍력", "수소", "에너지", "유틸리티", "가스", "발전", "그리드", "데이터센터 냉각", "전력인프라"]),
    ("2차전지·ESS", ["2차전지", "이차전지", "배터리", "전고체", "ess", "양극재", "음극재", "전해질", "리튬", "분리막", "충전"]),
    ("바이오·제약", ["바이오", "제약", "헬스케어", "신약", "adc", "비만", "항암", "의료기기", "미용의료", "cdmo", "임상", "fda", "건기식"]),
    ("방산·우주항공", ["방산", "방위", "우주", "항공우주", "위성", "드론", "uam", "무기", "미사일"]),
    ("조선·해운", ["조선", "선박", "해양", "해운", "컨테이너", "운임", "lng선", "엔진", "조선기자재"]),
    ("로봇·기계", ["로봇", "휴머노이드", "기계", "자동화", "스마트팩토리", "건설기계", "공작기계", "산업재", "중공업"]),
    ("자동차·모빌리티", ["자동차", "전장", "자율주행", "전기차", "ev", "타이어", "모빌리티", "완성차", "차부품"]),
    ("인터넷·SW·게임", ["인터넷", "소프트웨어", "플랫폼", "게임", "클라우드", "보안", "핀테크", "가상자산", "비트코인", "스테이블코인", "ai 에이전트", "saas"]),
    ("통신·네트워크", ["통신", "네트워크", "광통신", "5g", "6g", "통신장비", "광트랜시버"]),
    ("금융·은행·보험", ["금융", "은행", "증권", "보험", "카드", "지주", "밸류업", "자본비율", "금리", "리츠"]),
    ("철강·화학·소재", ["철강", "비철", "구리", "알루미늄", "화학", "정유", "석유화학", "소재", "금속", "귀금속", "시멘트"]),
    ("건설·부동산", ["건설", "부동산", "주택", "인프라", "건축", "플랜트"]),
    ("유통·소비재·화장품", ["유통", "백화점", "편의점", "마트", "음식료", "식품", "화장품", "뷰티", "의류", "섬유", "소비재", "면세", "호텔", "리테일"]),
    ("엔터·미디어·운송", ["엔터", "미디어", "콘텐츠", "광고", "여행", "항공운송", "항공", "카지노", "레저", "물류", "택배", "운송"]),
    ("거시·ESG·전략", ["esg", "거시", "매크로", "전략", "시황", "관세", "정책", "환율", "원자재", "경제"]),
]

# 주도 핵심 산업 가산점
CORE_SECTOR_BONUS = {
    "반도체·AI": 10,
    "전력·원전·에너지": 9,
    "바이오·제약": 8,
    "방산·우주항공": 8,
    "조선·해운": 8,
    "2차전지·ESS": 7,
    "로봇·기계": 7,
    "자동차·모빌리티": 6,
    "통신·네트워크": 6,
    "금융·은행·보험": 5,
    "인터넷·SW·게임": 5,
}

# 심층/핵심 리포트 가산 키워드
DEEP_REPORT_PATTERNS = [
    (r"(?:연간\s*전망|202[6-9]\s*전망|하반기\s*전망|상반기\s*전망|분기\s*전망|산업\s*전망|업황\s*전망)", 18, "전망·특집"),
    (r"(?:in[\-\s]?depth|deep\s*dive|심층|특집|스페셜|special|테마\s*분석|산업\s*개시|initiation|커버리지\s*개시)", 18, "심층분석"),
    (r"(?:긴급\s*점검|이슈\s*분석|이슈\s*점검|이슈\s*코멘트|핵심\s*점검|업황\s*점검|산업\s*브리프)", 10, "이슈점검"),
    (r"(?:top\s*pick|최선호|비중확대|overweight|매수\s*추천|수혜주|주도주)", 10, "최선호·비중확대"),
    (r"(?:슈퍼사이클|턴어라운드|공급\s*부족|쇼티지|품귀|판가\s*상승|가격\s*상승|수주\s*급증|역대\s*최대|구조적\s*성장|증설|capa|재평가|밸류업)", 10, "업황모멘텀"),
    (r"(?:규제\s*도입|정책\s*수혜|법안|관세|트럼프|중국\s*부양|금리\s*인하|실적\s*서프라이즈|어닝|실적\s*상향)", 7, "정책·실적"),
]

# 단순 반복형(데일리/위클리/스냅샷) 감점 키워드
ROUTINE_PATTERNS = [
    (r"(?:\bdaily\b|데일리|일간\s*동향|일간\s*브리프|모닝\s*브리프|morning)", -22, "데일리"),
    (r"(?:\bweekly\b|위클리|주간\s*동향|주간\s*브리프|주간\s*체크|주간\s*점검|주간\s*시황)", -16, "위클리"),
    (r"(?:snapshot|스냅샷|데이터\s*체크|data\s*check|뉴스\s*브리핑|뉴스\s*클리핑|esg\s*snapshot|컨센서스\s*변화)", -15, "정기체크"),
    (r"(?:\bmonthly\b|먼슬리|월간\s*동향|월간\s*데이터)", -8, "월간체크"),
]


def _norm_broker(b):
    s = re.sub(r"\s+", "", str(b or "")).lower()
    s = re.sub(r"(투자증권|금융투자|증권|리서치|센터)$", "", s)
    return s


def _norm_title(t):
    # 앞쪽 [대괄호] 태그 제거 후 정규화하여 한경/네이버 제목 비교 정확도 향상
    s = re.sub(r"^\s*\[[^\]]{1,24}\]\s*", "", str(t or ""))
    return re.sub(r"[^0-9a-zA-Z가-힣]", "", s).lower()


def _is_same_industry_report(nb1, nt1, nb2, nt2, raw1="", raw2=""):
    if not (nb1 and nb2 and nb1 == nb2):
        return False
    if not (nt1 and nt2):
        return False
    if nt1 == nt2:
        return True
    if min(len(nt1), len(nt2)) >= 6 and (nt1 in nt2 or nt2 in nt1):
        return True
    # 대괄호 순서가 뒤바뀐 동일 리포트 감지 (예: "[IBKS Daily] 인터넷/게임" vs "[인터넷/게임] IBKS Daily")
    if raw1 and raw2:
        t1 = set(re.findall(r"[가-힣a-z0-9]{2,}", str(raw1).lower()))
        t2 = set(re.findall(r"[가-힣a-z0-9]{2,}", str(raw2).lower()))
        if len(t1) >= 2 and len(t2) >= 2:
            inter = len(t1 & t2)
            union = len(t1 | t2)
            if union > 0 and (inter / union) >= 0.72:
                return True
    return False


def _classify_sector(title, naver_category="", summary_text=""):
    """네이버 공식 카테고리 + 제목 대괄호/본문 키워드로 표준 산업 분류를 결정합니다."""
    raw_cat = str(naver_category or "").strip()
    t_low = str(title or "").lower()
    c_low = raw_cat.lower()
    head_low = (c_low + " " + t_low + " " + str(summary_text or "")[:300].lower())

    # 1) 네이버 카테고리 + 제목 우선 매칭
    for sec, kws in SECTOR_RULES:
        for kw in kws:
            if kw in c_low or kw in t_low:
                return sec
    # 2) 본문 앞부분 보조 매칭
    for sec, kws in SECTOR_RULES:
        for kw in kws:
            if kw in head_low:
                return sec
    if raw_cat:
        return raw_cat
    return "기타 산업"


def _summarize_pdf_text(text, title=""):
    """산업 리포트 PDF 1~3페이지 텍스트에서 핵심 요약 불릿 3~4개를 추출합니다."""
    if not text:
        return [title] if title else ["PDF 원문 텍스트를 추출하지 못했습니다. 원문 PDF를 확인해 주세요."]

    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]

    skip_tokens = (
        "Compliance notice", "compliance", "당보고서공표일", "본 조사분석자료", "본 자료는",
        "무단 복제", "투자판단의 최종 책임", "법적 책임소재", "자료:", "자료 :", "출처:",
        "Source:", "http://", "https://", "www.", "@", "Tel.", "FAX", "TEL",
        "Stock Indicator", "STOCK DATA", "COMPANY DATA", "K-IFRS", "Industry Report",
        "Sector Comment", "Equity Research", "Research Center",
    )

    bullets = []
    cur_buf = ""
    for ln in lines[:120]:
        if any(k.lower() in ln.lower() for k in skip_tokens):
            if cur_buf:
                bullets.append(cur_buf.strip())
                cur_buf = ""
            continue
        if re.match(r"^[■•●◆▶▷▪▫\-–\*]\s*", ln) or re.match(r"^\d+[\.\)]\s+[가-힣A-Za-z]", ln):
            if cur_buf:
                bullets.append(cur_buf.strip())
            cur_buf = re.sub(r"^(?:[■•●◆▶▷▪▫\-–\*]|\d+[\.\)])\s*", "", ln)
        elif cur_buf:
            if len(cur_buf) < 230 and not re.match(r"^[\d\.,\-\+\s%/\(\)]+$", ln):
                cur_buf += " " + ln
            else:
                bullets.append(cur_buf.strip())
                cur_buf = ""
    if cur_buf:
        bullets.append(cur_buf.strip())

    clean = []
    seen_norm = set()
    for b in bullets:
        b = re.sub(r"\s+", " ", b).strip()
        if len(b) < 22 or re.match(r"^[\d\s\.,%\-\+/]+$", b):
            continue
        if any(k.lower() in b.lower() for k in skip_tokens[:10]):
            continue
        nk = re.sub(r"\s+", "", b[:30])
        if nk in seen_norm:
            continue
        seen_norm.add(nk)
        if len(b) > 220:
            b = b[:217].rstrip() + "..."
        clean.append(b)
        if len(clean) >= 4:
            break

    if len(clean) >= 2:
        return clean

    # 불릿이 적은 문단형 리포트 보완 추출
    good_lines = [
        ln for ln in lines[:80]
        if len(ln) >= 14
        and not re.match(r"^[\d\s\.,%\-\+/\(\)]+$", ln)
        and not any(k.lower() in ln.lower() for k in skip_tokens)
    ]
    joined = " ".join(good_lines)
    sents = re.split(r"(?<=[다요함임음]\.)\s+", joined)
    for s in sents:
        s = re.sub(r"\s+", " ", s).strip()
        if len(s) < 24:
            continue
        nk = re.sub(r"\s+", "", s[:30])
        if nk in seen_norm:
            continue
        seen_norm.add(nk)
        if len(s) > 220:
            s = s[:217].rstrip() + "..."
        clean.append(s)
        if len(clean) >= 4:
            break

    return clean if clean else ([title] if title else ["핵심 요약 추출 불가 — 원문 PDF를 참고하세요."])


def _summarize_naver_html(raw_html, title=""):
    """네이버 산업 리서치 상세 본문 HTML에서 깔끔한 요약 3~4줄을 추출합니다."""
    if not raw_html:
        return []
    txt = re.sub(r"(?i)<br\s*/?>", "\n", raw_html)
    txt = re.sub(r"(?i)</(p|div|li|h[1-6]|tr)>", "\n", txt)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = html_lib.unescape(txt)
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in txt.splitlines()]
    lines = [ln for ln in lines if len(ln) >= 12 and not re.match(r"^[\d\s\.,%\-\+/]+$", ln)]

    out = []
    seen = set()
    for ln in lines:
        ln = re.sub(r"^[■•●◆▶\-–\*]+\s*", "", ln).strip()
        if len(ln) < 14:
            continue
        if any(skip in ln for skip in ("Compliance", "본 조사분석자료", "무단 복제", "법적 책임소재")):
            continue
        nk = re.sub(r"\s+", "", ln[:28])
        if nk in seen:
            continue
        seen.add(nk)
        if len(ln) > 220:
            ln = ln[:217].rstrip() + "..."
        out.append(ln)
        if len(out) >= 4:
            break
    return out


BROKER_NOISE_PAT = re.compile(
    r"(?:현대차|삼성|한화투자|키움|신한투자|대신|하나|유진투자|유안타|KB|NH투자|한국투자|미래에셋|메리츠|교보|iM|SK|LS|DB금융|DS투자|BNK투자|IBK투자|다올투자|상상인|한양|부국|케이프투자|흥국|이베스트투자|하이투자|현대차|신영|유화|리딩투자|카카오페이|토스)\s*(?:증권|투자증권|금융투자|리서치)",
    re.I,
)

# 애널리스트 리포트에서 자주 쓰이는 국내 기업 약칭 → 정식 종목명 매핑
KR_STOCK_ALIASES = {
    "삼전": "삼성전자",
    "하이닉스": "SK하이닉스",
    "삼바": "삼성바이오로직스",
    "현차": "현대차",
    "현대자동차": "현대차",
    "기아차": "기아",
    "기아자동차": "기아",
    "LG엔솔": "LG에너지솔루션",
    "LG에너지": "LG에너지솔루션",
    "한화에어로": "한화에어로스페이스",
    "두산에너": "두산에너빌리티",
    "HD현중": "HD현대중공업",
    "HD현대일렉": "HD현대일렉트릭",
    "효성중공": "효성중공업",
    "LS일렉트릭": "LS ELECTRIC",
    "LS일렉": "LS ELECTRIC",
    "포스코홀딩스": "POSCO홀딩스",
    "네이버": "NAVER",
    "에코프로BM": "에코프로비엠",
    "LIG넥스원": "LIG디펜스앤에어로스페이스",
    "LIG D&A": "LIG디펜스앤에어로스페이스",
    "LIG디펜스": "LIG디펜스앤에어로스페이스",
    "아모레": "아모레퍼시픽",
    "한미약": "한미약품",
    "셀트리온제약": "셀트리온제약",
    "레인보우로보": "레인보우로보틱스",
    "에이비엘": "에이비엘바이오",
    "알테오젠": "알테오젠",
    "리가켐": "리가켐바이오",
    "파마리서치": "파마리서치",
    "클래시스": "클래시스",
    "에이피알": "에이피알",
    "루닛": "루닛",
    "뷰노": "뷰노",
    "삼양식품": "삼양식품",
    "대한항공": "대한항공",
    "삼성중공": "삼성중공업",
    "한화오션": "한화오션",
    "현대로템": "현대로템",
    "한국항공우주": "한국항공우주",
    "KAI": "한국항공우주",
}

TOP_PICK_PATTERNS = [
    (r"(?:top\s*[-·]?\s*pick(?:s)?|탑\s*픽|톱\s*픽)", "Top Pick", 10),
    (r"(?:최선호\s*(?:종목|주|기업)?)", "최선호주", 9),
    (r"(?:차선호\s*(?:종목|주|기업)?)", "차선호주", 8),
    (r"(?:선호\s*(?:종목|주|기업))", "선호주", 7),
    (r"(?:추천\s*(?:종목|주|기업)|매수\s*추천)", "추천주", 6),
    (r"(?:관심\s*(?:종목|주|기업)|유망\s*(?:종목|주|기업)|주목할\s*(?:종목|기업|회사))", "관심종목", 5),
    (r"(?:(?:핵심|최대|대표|직접)\s*수혜\s*(?:주|종목|기업)?|수혜\s*종목|수혜주)", "수혜주", 4),
]


def _load_kr_stock_dict(here):
    """국내 주요 상장사 종목명 <-> 6자리 코드 사전을 프로젝트 전체 데이터에서 로드합니다."""
    name_to_code = {}
    code_to_name = {}

    def _add(nm, cd):
        nm = str(nm or "").strip()
        cd = str(cd or "").strip().zfill(6)
        if not nm or not re.match(r"^\d{6}$", cd):
            return
        # 우선주/스팩/ETF 제외
        if nm.endswith(("우", "우B", "우C")) or any(w in nm.upper() for w in ("ETF", "ETN", "스팩", "SPAC")):
            return
        name_to_code.setdefault(nm, cd)
        code_to_name.setdefault(cd, nm)

    # 1) kr_market.json (marketMap 350종목 + sectorStrength 520종목 + TOP 리스트)
    kr_p = os.path.join(here, "kr_market.json")
    if os.path.isfile(kr_p):
        try:
            with open(kr_p, "r", encoding="utf-8") as f:
                kd = json.load(f)
            mm = kd.get("marketMap") or {}
            for key in ("KOSPI200", "KOSDAQ150"):
                for s in (mm.get(key) or []):
                    _add(s.get("n"), s.get("c"))
            for th in (kd.get("sectorStrength") or []):
                for s in (th.get("stocks") or []):
                    _add(s.get("name"), s.get("code"))
            for key in ("krxTopVal", "krxTopUp", "nxtTopVal", "nxtTopUp"):
                for s in (kd.get(key) or []):
                    _add(s.get("name"), s.get("code"))
        except Exception:
            pass

    # 2) hankyung_reports.json
    hk_p = os.path.join(here, "hankyung_reports.json")
    if os.path.isfile(hk_p):
        try:
            with open(hk_p, "r", encoding="utf-8") as f:
                hd = json.load(f)
            for lst in (hd.get("byDate") or {}).values():
                if not isinstance(lst, list):
                    continue
                for r in lst:
                    _add(r.get("stock_name"), r.get("stock_code"))
        except Exception:
            pass

    # 3) investor_flow.json (외국인/연기금/사모 수급 등장 종목)
    fl_p = os.path.join(here, "investor_flow.json")
    if os.path.isfile(fl_p):
        try:
            with open(fl_p, "r", encoding="utf-8") as f:
                fd = json.load(f)
            for sec_k in ("byDate", "byWeek"):
                for snap in (fd.get(sec_k) or {}).values():
                    for iv in (snap.get("investors") or {}).values():
                        for r in (iv.get("buy") or []) + (iv.get("sell") or []):
                            _add(r.get("name"), r.get("code"))
        except Exception:
            pass

    # 일반 단어·증권사명과 겹쳐 오탐이 잦은 짧은 종목명 제외
    ambiguous = {
        "대상", "세방", "웅진", "영원", "한화", "대한", "현대", "삼성", "한국", "미래",
        "신한", "우리", "하나", "동원", "제일", "중앙", "유니", "비츠", "다날", "선진",
        "대성", "유진", "대신", "키움", "교보", "신영", "부국", "한양", "다올", "동양",
        "금호", "태광", "동국", "성광", "삼천", "코오", "삼영", "국도", "경동", "동아",
        "일진", "대우", "성신", "한일", "조선", "대한", "동화", "한성", "상신", "세아",
        "SK", "LG", "GS", "LS", "CJ", "DL", "HL", "DB", "KT", "KB", "NH",
    }
    # 2글자라도 고유명사성이 높은 핵심 상장사만 명시 허용
    safe_2char = {
        "기아", "농심", "한샘", "삼현", "두산", "효성", "풍산", "루닛", "뷰노", "씨젠",
        "심텍", "태성", "우진", "테스", "티씨", "원익", "비에이치", "S-Oil", "HMM", "KCC", "F&F", "ISC", "BGF", "HPSP",
    }

    clean_n2c = {}
    for nm, cd in name_to_code.items():
        if nm in ambiguous:
            continue
        if len(nm) >= 3 or nm in safe_2char:
            clean_n2c[nm] = cd

    alias_to_canon = {}
    for al, canon in KR_STOCK_ALIASES.items():
        if canon in name_to_code:
            alias_to_canon[al] = (canon, name_to_code[canon])
        elif al in ("LIG넥스원", "LIG D&A", "LIG디펜스"):
            # 코드 079550 직접 매핑
            alias_to_canon[al] = (code_to_name.get("079550", "LIG디펜스앤에어로스페이스"), "079550")
    return clean_n2c, code_to_name, alias_to_canon


def _clean_text_for_stock_match(text, broker=""):
    """증권사 발행명·면책문구 등 오탐 소스가 되는 텍스트를 제거합니다."""
    if not text:
        return ""
    s = BROKER_NOISE_PAT.sub(" ", text)
    if broker:
        nb = str(broker).strip()
        if nb:
            s = s.replace(nb, " ")
    return s


def _match_stocks_in_snippet(snippet, name_to_code, code_to_name, alias_to_canon, limit=6):
    """문장/구간 안에서 국내 상장 종목을 정밀 추출합니다 (6자리 코드 + 정식명 + 약칭)."""
    if not snippet:
        return []
    found = []
    seen_cd = set()

    # 1) 6자리 종목코드 우선 추출 (예: 삼성전자(005930), 000660.KS)
    for m in re.finditer(r"(?<!\d)(\d{6})(?!\d)", snippet):
        cd = m.group(1)
        if cd in code_to_name and cd not in seen_cd:
            found.append({"name": code_to_name[cd], "code": cd, "_pos": m.start()})
            seen_cd.add(cd)

    # 2) 정식 종목명 매칭 (긴 이름 우선 + 매칭 구간 마스킹으로 '두산에너빌리티→두산', '에이치브이엠→브이엠' 중복 오탐 원천 방지)
    work_snip = snippet
    for nm, cd in sorted(name_to_code.items(), key=lambda x: -len(x[0])):
        if cd in seen_cd:
            continue
        pos = work_snip.find(nm)
        if pos < 0:
            continue
        # 영문 약자(예: KAI, ISC, HMM)는 영문 단어 경계 확인
        if re.fullmatch(r"[A-Za-z0-9&\-]+", nm):
            m = re.search(rf"(?<![A-Za-z0-9]){re.escape(nm)}(?![A-Za-z0-9])", work_snip)
            if not m:
                continue
            pos = m.start()
        else:
            # 바로 뒤에 '증권'/'투자'/'금융'이 붙으면 증권사 오탐 방지
            after = work_snip[pos + len(nm): pos + len(nm) + 3]
            if after.startswith(("증권", "투자증", "금융투")):
                continue
        found.append({"name": nm, "code": cd, "_pos": pos})
        seen_cd.add(cd)
        work_snip = work_snip[:pos] + (" " * len(nm)) + work_snip[pos + len(nm):]

    # 3) 애널리스트 약칭 매칭
    for al, (canon, cd) in sorted(alias_to_canon.items(), key=lambda x: -len(x[0])):
        if cd in seen_cd:
            continue
        if re.fullmatch(r"[A-Za-z0-9&\s]+", al):
            m = re.search(rf"(?<![A-Za-z0-9]){re.escape(al)}(?![A-Za-z0-9])", work_snip, re.I)
            if not m:
                continue
            pos = m.start()
        else:
            pos = work_snip.find(al)
            if pos < 0:
                continue
        found.append({"name": canon, "code": cd, "_pos": pos})
        seen_cd.add(cd)
        work_snip = work_snip[:pos] + (" " * len(al)) + work_snip[pos + len(al):]

    found.sort(key=lambda x: x["_pos"])
    return [{"name": x["name"], "code": x["code"]} for x in found[:limit]]


def _extract_top_picks(full_text, title, name_to_code, code_to_name, alias_to_canon, broker="", page_count=0):
    """
    산업 리포트 원문(PDF 최대 14p + 네이버 본문 + 제목)에서
    Top Pick / 탑픽 / 최선호주 / 선호주 / 추천주 / 관심종목 / 수혜주 등
    명시적으로 제시된 국내 기업과 1줄 추천 근거를 추출합니다.
    """
    raw_all = f"{title or ''}\n{full_text or ''}"
    if not raw_all.strip():
        return [], ""

    cleaned = _clean_text_for_stock_match(raw_all, broker=broker)
    # 줄바꿈 유지 버전 + 공백 정규화
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in cleaned.splitlines()]
    lines = [ln for ln in lines if ln]
    joined = "\n".join(lines)

    picks_by_code = {}  # code -> {name, code, role, prio, pos}
    best_note = ""
    best_note_prio = -1

    skip_note_words = ("Compliance", "본 조사분석자료", "무단 복제", "투자판단의 최종", "법적 책임")

    # Pass 1: Top Pick / 탑픽 / 최선호주 / 선호주 / 추천주 / 관심종목 / 수혜주 키워드 주변 스캔
    for pat, role_label, prio in TOP_PICK_PATTERNS:
        for m in re.finditer(pat, joined, re.I):
            start_i = max(0, m.start() - 75)
            end_i = min(len(joined), m.end() + 230)
            window = joined[start_i:end_i]
            # 면책 문구 이후 잘라내기
            for sk in skip_note_words:
                sp = window.find(sk)
                if sp >= 0:
                    window = window[:sp]
            matched = _match_stocks_in_snippet(window, name_to_code, code_to_name, alias_to_canon, limit=6)
            if not matched:
                continue

            for st in matched:
                cd = st["code"]
                prev = picks_by_code.get(cd)
                if prev is None or prio > prev["prio"]:
                    picks_by_code[cd] = {
                        "name": st["name"],
                        "code": cd,
                        "role": role_label,
                        "prio": prio,
                        "pos": m.start(),
                    }

            # 가장 우선순위 높은 Top Pick 문장(1줄 근거) 추출
            if prio > best_note_prio:
                # 매칭 위치가 포함된 문장/줄 블록 추출
                line_start = joined.rfind("\n", 0, m.start()) + 1
                line_end = joined.find("\n", m.end())
                if line_end < 0:
                    line_end = len(joined)
                cand_line = joined[line_start:line_end].strip()
                # 한 줄이 너무 짧으면 다음 줄 1개 이어붙이기
                if len(cand_line) < 42 and line_end + 1 < len(joined):
                    next_end = joined.find("\n", line_end + 1)
                    if next_end < 0:
                        next_end = len(joined)
                    nxt = joined[line_end + 1:next_end].strip()
                    if nxt and not any(sk in nxt for sk in skip_note_words):
                        cand_line = f"{cand_line} {nxt}".strip()
                cand_line = re.sub(r"^[■•●◆▶▷▪▫\-–\*\d\.\)]+\s*", "", cand_line)
                cand_line = re.sub(r"\s+", " ", cand_line).strip()
                if len(cand_line) >= 14 and not any(sk in cand_line for sk in skip_note_words):
                    if len(cand_line) > 175:
                        cand_line = cand_line[:172].rstrip() + "..."
                    best_note = cand_line
                    best_note_prio = prio

    # Pass 2: 심층/전망 리포트의 커버리지·목표주가 추천 표 보완 (예: '삼성전자 (005930) Buy / 매수')
    if len(picks_by_code) < 2 and (page_count >= 6 or len(joined) >= 1800):
        for m in re.finditer(r"(?<!\d)(\d{6})(?!\d)", joined):
            cd = m.group(1)
            if cd not in code_to_name or cd in picks_by_code:
                continue
            ctx = joined[max(0, m.start() - 60): min(len(joined), m.end() + 90)]
            if re.search(r"(?:\bBuy\b|매수|목표주가|목표가|적정주가|Outperform|Overweight)", ctx, re.I):
                picks_by_code[cd] = {
                    "name": code_to_name[cd],
                    "code": cd,
                    "role": "추천주",
                    "prio": 3,
                    "pos": m.start(),
                }
                if len(picks_by_code) >= 6:
                    break

    ordered = sorted(picks_by_code.values(), key=lambda x: (-x["prio"], x["pos"]))[:6]
    top_picks = [{"name": x["name"], "code": x["code"], "role": x["role"]} for x in ordered]
    return top_picks, best_note


def _extract_mentioned_stocks(text, name_to_code, code_to_name=None, alias_to_canon=None, broker="", exclude_codes=None):
    """제목+본문 텍스트에서 언급된 국내 주요 상장 종목 최대 5개를 추출합니다 (탑픽 중복 제외)."""
    if not text or not name_to_code:
        return []
    cleaned = _clean_text_for_stock_match(text, broker=broker)
    matched = _match_stocks_in_snippet(
        cleaned,
        name_to_code,
        code_to_name or {},
        alias_to_canon or {},
        limit=12,
    )
    excl = set(exclude_codes or [])
    out = [s for s in matched if s["code"] not in excl]
    return out[:5]


def _score_and_rank_day(day_items):
    """
    하루치 산업 리포트 리스트에 중요도 점수(0~100), 등급(CORE/NOTABLE/NORMAL),
    사유 배지(importanceReasons)를 부여하고 중요도 내림차순으로 정렬합니다.
    """
    if not day_items:
        return []

    # 1) 같은 날 산업별 집중도 계산 (단순 데일리/위클리 제외하고 집계)
    sector_counts = {}
    for r in day_items:
        sec = r.get("sector") or "기타 산업"
        t_low = str(r.get("title") or "").lower()
        is_routine_only = bool(re.search(r"(?:\bdaily\b|데일리|weekly|위클리|snapshot|스냅샷)", t_low))
        if not is_routine_only:
            sector_counts[sec] = sector_counts.get(sec, 0) + 1

    for r in day_items:
        score = 48
        reasons = []
        title = str(r.get("title") or "")
        summary_str = " ".join(r.get("summary") or [])
        full_text = f"{title} {summary_str}"
        t_low = title.lower()
        f_low = full_text.lower()

        # A) 심층 / 전망 / 모멘텀 키워드 가산
        for pat, pts, label in DEEP_REPORT_PATTERNS:
            if re.search(pat, t_low, re.I):
                score += pts
                if label not in reasons:
                    reasons.append(label)
            elif pts <= 10 and re.search(pat, f_low, re.I):
                score += max(3, pts // 2)
                if label not in reasons:
                    reasons.append(label)

        # B) 단순 데일리/위클리/스냅샷 감점
        is_routine = False
        for pat, pen, label in ROUTINE_PATTERNS:
            if re.search(pat, t_low, re.I):
                score += pen
                is_routine = True
                break

        # C) PDF 분량 (심층도 지표)
        pages = int(r.get("pageCount") or 0)
        if pages >= 40:
            score += 20
            reasons.append(f"심층 {pages}p")
        elif pages >= 20:
            score += 14
            reasons.append(f"심층 {pages}p")
        elif pages >= 10:
            score += 8
            reasons.append(f"{pages}p")
        elif 1 <= pages <= 3 and is_routine:
            score -= 5

        # D) 출처 교차검증 (한경 + 네이버 동시 등재)
        if r.get("bothSources") or r.get("source") == "한경+네이버":
            score += 8
            reasons.append("한경+네이버")

        # E) 네이버 조회수 (시장 관심도)
        rc = int(r.get("readCount") or 0)
        if rc >= 1500:
            score += 8
            reasons.append(f"조회 {rc:,}")
        elif rc >= 800:
            score += 5
        elif rc >= 400:
            score += 2

        # F) 주도 핵심 산업 가중치
        sec = r.get("sector") or "기타 산업"
        sec_bonus = CORE_SECTOR_BONUS.get(sec, 0)
        if not is_routine:
            score += sec_bonus
        else:
            score += sec_bonus // 3

        # G) 오늘 동일 산업 리포트 집중도 (클러스터 이슈)
        sc = sector_counts.get(sec, 0)
        if not is_routine and sc >= 3 and sec != "기타 산업":
            score += min(10, 4 + sc)
            reasons.append(f"오늘 {sc}건 집중")

        # H) 요약 내용 충실도 (수치·종목·Top Pick 포함)
        if len(r.get("summary") or []) >= 3:
            score += 3
        if re.search(r"\d+(?:\.\d+)?\s*(?:%|조원|억원|GW|MW|달러|\$)", summary_str):
            score += 3
        if len(r.get("mentionedStocks") or []) >= 2:
            score += 3
        tp_cnt = len(r.get("topPicks") or [])
        if tp_cnt >= 1:
            score += 4
            reasons.insert(0, f"🎯 탑픽 {tp_cnt}")

        score = max(10, min(99, int(round(score))))
        if score >= 74:
            grade = "CORE"
        elif score >= 58:
            grade = "NOTABLE"
        else:
            grade = "NORMAL"

        r["importanceScore"] = score
        r["importanceGrade"] = grade
        r["importanceReasons"] = reasons[:3]
        r["isRoutine"] = is_routine

    day_items.sort(
        key=lambda x: (
            -(x.get("importanceScore") or 0),
            -(1 if x.get("bothSources") else 0),
            -(x.get("pageCount") or 0),
            -(x.get("readCount") or 0),
            x.get("broker") or "",
        )
    )
    return day_items


def _parse_hk_industry_page(url, hdr):
    r = requests.get(url, headers=hdr, timeout=20)
    r.raise_for_status()
    p_html = r.content.decode("utf-8", errors="replace")
    trs = re.findall(r"<tr[^>]*>(.*?)</tr>", p_html, re.S)
    items = []
    for tr in trs[1:]:
        tds = re.findall(r"<td[^>]*>(.*?)</td>", tr, re.S)
        if len(tds) < 5:
            continue

        def cln(s):
            return html_lib.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", s))).strip()

        dt = cln(tds[0])
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", dt):
            continue

        # 첫 번째 downpdf 링크에서 정확한 report_idx와 깨끗한 제목 추출
        m_a = re.search(r'<a[^>]*href="([^"]*downpdf\?report_idx=(\d+))"[^>]*>(.*?)</a>', tds[1], re.S)
        if m_a:
            idx = m_a.group(2)
            title = cln(m_a.group(3))
        else:
            m_idx = re.search(r"downpdf\?report_idx=(\d+)", tr)
            idx = m_idx.group(1) if m_idx else ""
            # 중복 팝업 div 제거 후 제목 추출
            td_clean = re.sub(r"<div[^>]*class=\"[^\"]*pop[^\"]*\"[^>]*>.*?</div>", "", tds[1], flags=re.S | re.I)
            title = cln(td_clean)

        if not title:
            continue

        # 한경 산업분석 테이블 컬럼: [0]작성일 [1]제목 [2]적정가격(-) [3]작성자 [4]제공출처 [5]첨부
        analyst = cln(tds[3]) if len(tds) > 3 else ""
        broker = cln(tds[4]) if len(tds) > 4 else ""
        if broker in ("", "-") and len(tds) > 5:
            broker = cln(tds[5])

        items.append({
            "date": dt,
            "title": title,
            "analyst": analyst,
            "broker": broker,
            "report_idx": idx,
            "pdf_url": f"https://consensus.hankyung.com/analysis/downpdf?report_idx={idx}" if idx else "",
            "source": "한경",
        })
    return items


def _fetch_pdf_summary_and_pages(pdf_url, referer, title, hdr):
    """메모리(BytesIO)에서 PDF 앞부분(요약 1~4p / 탑픽 탐색 최대 14p)을 읽어 (summary_list, page_count, scan_text) 반환"""
    if not pdf_url or PdfReader is None:
        return [], 0, ""
    try:
        req_hdr = {**hdr}
        if referer:
            req_hdr["Referer"] = referer
        rp = requests.get(pdf_url, headers=req_hdr, timeout=22)
        if rp.status_code == 200 and rp.content.startswith(b"%PDF"):
            reader = PdfReader(io.BytesIO(rp.content))
            n_pages = len(reader.pages)
            max_scan = min(n_pages, 14 if n_pages >= 15 else 8)
            page_texts = []
            for p in reader.pages[:max_scan]:
                try:
                    page_texts.append(p.extract_text() or "")
                except Exception:
                    page_texts.append("")
            head_txt = "\n".join(page_texts[:4])
            scan_txt = "\n".join(page_texts)
            summary = _summarize_pdf_text(head_txt, title)
            return summary, n_pages, scan_txt
    except Exception:
        pass
    return [], 0, ""


def fetch_industry_reports(here, lookback_days=0, refresh_dates=None):
    """
    한경 컨센서스 + 네이버 금융 산업 리포트를 통합 수집·요약·중요도 랭킹하여
    industry_reports.json 에 최근 30일 이력(byDate)으로 저장합니다.
    """
    json_path = os.path.join(here, "industry_reports.json")
    by_date = {}
    existing_by_idx = {}

    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                old = json.load(f)
            if isinstance(old.get("byDate"), dict):
                for dt_k, lst in old["byDate"].items():
                    if isinstance(lst, list):
                        by_date[dt_k] = lst
                        for r in lst:
                            if r.get("report_idx"):
                                existing_by_idx[str(r["report_idx"])] = r
        except Exception:
            pass

    # 최초 수집 시 최근 5일 치를 함께 가져와 바로 풍성한 산업 리포트 화면 구성
    if lookback_days <= 0 and not by_date:
        lookback_days = 5

    now_kst = datetime.now()
    today_str = now_kst.strftime("%Y-%m-%d")
    if lookback_days > 0:
        start_str = (now_kst - timedelta(days=lookback_days)).strftime("%Y-%m-%d")
    else:
        # 직전 영업일 ~ 금일 (주말·공휴일 고려해 3일 전부터 조회)
        start_str = (now_kst - timedelta(days=3)).strftime("%Y-%m-%d")

    hdr = {"User-Agent": UA}
    name_to_code, code_to_name, alias_to_canon = _load_kr_stock_dict(here)
    refresh_set = set(refresh_dates or [])

    print(f"\n{'='*80}")
    print(f" ▶ 한경 컨센서스 + 네이버 금융 산업 리포트 통합 수집 ({start_str} ~ {today_str} · 국내종목사전 {len(name_to_code)}개)")
    print(f"{'='*80}")

    # ------------------------------------------------------------------
    # [1/3] 한경 컨센서스 산업 리포트 목록 수집
    # ------------------------------------------------------------------
    hk_raw = []
    try:
        seen_hk = set()
        for pg in range(1, 5):
            url_pg = f"{HK_INDUSTRY_URL}&sdate={start_str}&edate={today_str}&pagenum=80&now_page={pg}"
            pg_items = _parse_hk_industry_page(url_pg, hdr)
            if not pg_items:
                break
            added = 0
            for it in pg_items:
                k = it.get("report_idx") or f"{it['date']}_{it['broker']}_{it['title']}"
                if k not in seen_hk and start_str <= it["date"] <= today_str:
                    seen_hk.add(k)
                    hk_raw.append(it)
                    added += 1
            if len(pg_items) < 80 or added == 0:
                break
        if not hk_raw:
            latest_hk = _parse_hk_industry_page(f"{HK_INDUSTRY_URL}&pagenum=40&now_page=1", hdr)
            if latest_hk:
                latest_dt = latest_hk[0]["date"]
                hk_raw = [it for it in latest_hk if it["date"] == latest_dt]
        print(f"  [한경] 산업 리포트 목록 {len(hk_raw)}건 수집")
    except Exception as e_hk:
        print(f"  [경고] 한경 산업 리포트 일시 장애({e_hk}) → 네이버 수집 계속 진행")

    # 한경 PDF 병렬 요약 (신규 항목 + 강제 재추출 대상 날짜)
    hk_to_fetch = []
    hk_processed = []
    for it in hk_raw:
        idx = str(it.get("report_idx") or "")
        cached = existing_by_idx.get(idx)
        force_re = (it.get("date") in refresh_set) or (cached is not None and "topPicks" not in cached and it.get("date") == today_str)
        if cached and cached.get("summary") and len(cached.get("summary")) >= 1 and not force_re:
            hk_processed.append(cached)
        else:
            hk_to_fetch.append(it)

    if hk_to_fetch:
        print(f"  [한경] PDF 핵심 요약 · Top Pick 국내기업 추출 중 ({len(hk_to_fetch)}건 병렬 처리)...")

        def _work_hk(item):
            summary, n_pages, scan_txt = _fetch_pdf_summary_and_pages(
                item.get("pdf_url"), HK_INDUSTRY_URL, item.get("title", ""), hdr
            )
            if not summary:
                summary = [item.get("title", "")]
            full_for_extract = f"{item.get('title', '')}\n{' '.join(summary)}\n{scan_txt}"
            sec = _classify_sector(item.get("title", ""), "", scan_txt[:2500] or " ".join(summary))
            top_picks, top_pick_note = _extract_top_picks(
                scan_txt or " ".join(summary),
                item.get("title", ""),
                name_to_code,
                code_to_name,
                alias_to_canon,
                broker=item.get("broker", ""),
                page_count=n_pages,
            )
            item["sector"] = sec
            item["summary"] = summary
            item["pageCount"] = n_pages
            item["topPicks"] = top_picks
            item["topPickNote"] = top_pick_note
            item["mentionedStocks"] = _extract_mentioned_stocks(
                full_for_extract[:5000],
                name_to_code,
                code_to_name,
                alias_to_canon,
                broker=item.get("broker", ""),
                exclude_codes=[p["code"] for p in top_picks],
            )
            item["source"] = "한경"
            item["bothSources"] = False
            return item

        with ThreadPoolExecutor(max_workers=6) as ex:
            futs = [ex.submit(_work_hk, it) for it in hk_to_fetch]
            for fut in as_completed(futs):
                try:
                    res_item = fut.result()
                    hk_processed.append(res_item)
                    if res_item.get("report_idx"):
                        existing_by_idx[str(res_item["report_idx"])] = res_item
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # [2/3] 네이버 금융 산업 리포트 목록 + 상세 수집
    # ------------------------------------------------------------------
    nv_raw = []
    try:
        nv_hdr = {**hdr, "Referer": "https://stock.naver.com/research/industry"}
        for pg in range(1, 6):
            r_nv = requests.get(f"{NV_INDUSTRY_LIST_API}?page={pg}&pageSize=50", headers=nv_hdr, timeout=15)
            if r_nv.status_code != 200:
                break
            arr = r_nv.json()
            if not isinstance(arr, list) or not arr:
                break
            oldest = ""
            for item in arr:
                wdt = str(item.get("writeDate") or "").strip()
                if not re.match(r"^\d{4}-\d{2}-\d{2}$", wdt):
                    continue
                oldest = wdt
                if start_str <= wdt <= today_str:
                    nv_raw.append(item)
            if oldest and oldest < start_str:
                break
            time.sleep(0.08)
        print(f"  [네이버] 산업 리포트 목록 {len(nv_raw)}건 수집")
    except Exception as e_nv:
        print(f"  [경고] 네이버 산업 리포트 일시 장애({e_nv})")

    nv_to_fetch = []
    nv_processed = []
    for item in nv_raw:
        rid = str(item.get("researchId") or "").strip()
        if not rid:
            continue
        nv_idx = f"nv_ind_{rid}"
        cached = existing_by_idx.get(nv_idx)
        rc_cnt = int(re.sub(r"[^\d]", "", str(item.get("readCount") or "0")) or 0)
        wdt = str(item.get("writeDate") or "").strip()
        force_re = (wdt in refresh_set) or (cached is not None and "topPicks" not in cached and wdt == today_str)
        if cached and cached.get("summary") and not force_re:
            cached["readCount"] = max(int(cached.get("readCount") or 0), rc_cnt)
            nv_processed.append(cached)
        else:
            nv_to_fetch.append(item)

    if nv_to_fetch:
        print(f"  [네이버] 상세/PDF 요약 · Top Pick 국내기업 추출 중 ({len(nv_to_fetch)}건 병렬 처리)...")
        nv_hdr = {**hdr, "Referer": "https://stock.naver.com/research/industry"}

        def _work_nv(nv):
            rid = str(nv.get("researchId") or "").strip()
            dt = str(nv.get("writeDate") or "").strip()
            title = str(nv.get("title") or "").strip()
            broker = str(nv.get("brokerName") or "").strip()
            cat = str(nv.get("category") or "").strip()
            rc_cnt = int(re.sub(r"[^\d]", "", str(nv.get("readCount") or "0")) or 0)
            rc_obj = {}
            try:
                rd = requests.get(NV_INDUSTRY_DETAIL_API.format(rid=rid), headers=nv_hdr, timeout=15)
                if rd.status_code == 200:
                    rc_obj = (rd.json() or {}).get("researchContent") or {}
            except Exception:
                rc_obj = {}

            attach_url = str(rc_obj.get("attachUrl") or "").strip()
            raw_html = str(rc_obj.get("content") or "")
            plain_html = html_lib.unescape(re.sub(r"<[^>]+>", "\n", re.sub(r"(?i)<br\s*/?>", "\n", raw_html)))
            summary = _summarize_naver_html(raw_html, title)
            n_pages = 0
            scan_txt = ""
            # 요약 보완 또는 Top Pick 추출용 PDF 조회
            if attach_url.lower().endswith(".pdf") and (
                len(summary) < 2
                or not re.search(r"(?:daily|weekly|데일리|위클리)", title, re.I)
            ):
                pdf_sum, n_pages, scan_txt = _fetch_pdf_summary_and_pages(attach_url, "https://stock.naver.com/research/industry", title, hdr)
                if len(summary) < 2 and pdf_sum:
                    summary = pdf_sum
            if not summary:
                summary = [title]

            combined_txt = f"{plain_html}\n{scan_txt}".strip()
            sec = _classify_sector(title, cat, (scan_txt[:2500] or plain_html[:1500] or " ".join(summary)))
            top_picks, top_pick_note = _extract_top_picks(
                combined_txt or " ".join(summary),
                title,
                name_to_code,
                code_to_name,
                alias_to_canon,
                broker=broker,
                page_count=n_pages,
            )
            obj = {
                "date": dt,
                "title": title,
                "sector": sec,
                "naverCategory": cat,
                "analyst": "",
                "broker": broker,
                "report_idx": f"nv_ind_{rid}",
                "pdf_url": attach_url,
                "naver_url": f"https://stock.naver.com/research/industry/{rid}",
                "readCount": rc_cnt,
                "pageCount": n_pages,
                "summary": summary,
                "topPicks": top_picks,
                "topPickNote": top_pick_note,
                "mentionedStocks": _extract_mentioned_stocks(
                    f"{title}\n{' '.join(summary)}\n{combined_txt[:4000]}",
                    name_to_code,
                    code_to_name,
                    alias_to_canon,
                    broker=broker,
                    exclude_codes=[p["code"] for p in top_picks],
                ),
                "source": "네이버",
                "bothSources": False,
            }
            return obj

        with ThreadPoolExecutor(max_workers=6) as ex:
            futs = [ex.submit(_work_nv, it) for it in nv_to_fetch]
            for fut in as_completed(futs):
                try:
                    res_item = fut.result()
                    nv_processed.append(res_item)
                    existing_by_idx[str(res_item["report_idx"])] = res_item
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # [3/3] 날짜별 통합 병합(한경+네이버 교차검증 중복 통합) & 중요도 랭킹
    # ------------------------------------------------------------------
    all_new_by_dt = {}
    for item in hk_processed + nv_processed:
        dt = str(item.get("date") or "").strip()
        if re.match(r"^\d{4}-\d{2}-\d{2}$", dt):
            all_new_by_dt.setdefault(dt, []).append(item)

    touched_dates = sorted(set(by_date.keys()) | set(all_new_by_dt.keys()), reverse=True)
    # 최근 30일만 유지
    cutoff_30 = (now_kst - timedelta(days=30)).strftime("%Y-%m-%d")

    merged_by_date = {}
    for dt_k in touched_dates:
        if dt_k < cutoff_30 and len(merged_by_date) >= 15:
            continue
        # 강제 재추출 날짜는 새 추출 결과를 우선 배치 (기존 구형 캐시 덮어쓰기)
        if dt_k in refresh_set and all_new_by_dt.get(dt_k):
            pool = list(all_new_by_dt.get(dt_k, [])) + list(by_date.get(dt_k, []))
        else:
            pool = list(by_date.get(dt_k, [])) + list(all_new_by_dt.get(dt_k, []))
        deduped = []
        for cand in pool:
            if not isinstance(cand, dict) or not cand.get("title"):
                continue
            nb = _norm_broker(cand.get("broker"))
            nt = _norm_title(cand.get("title"))
            c_idx = str(cand.get("report_idx") or "")

            matched = None
            for ex in deduped:
                if c_idx and str(ex.get("report_idx") or "") == c_idx:
                    matched = ex
                    break
                if _is_same_industry_report(nb, nt, _norm_broker(ex.get("broker")), _norm_title(ex.get("title")), cand.get("title"), ex.get("title")):
                    matched = ex
                    break

            if matched is None:
                # 얕은 복사로 안전하게 저장
                deduped.append(dict(cand))
            else:
                # 한경 + 네이버 동일 리포트 통합 → 더 풍부한 메타/요약 결합!
                src_a = str(matched.get("source") or "")
                src_b = str(cand.get("source") or "")
                if (src_a != src_b and src_a and src_b) or "한경+네이버" in (src_a, src_b):
                    matched["source"] = "한경+네이버"
                    matched["bothSources"] = True
                if not matched.get("naver_url") and cand.get("naver_url"):
                    matched["naver_url"] = cand["naver_url"]
                if not matched.get("pdf_url") and cand.get("pdf_url"):
                    matched["pdf_url"] = cand["pdf_url"]
                if not matched.get("analyst") and cand.get("analyst"):
                    matched["analyst"] = cand["analyst"]
                if not matched.get("naverCategory") and cand.get("naverCategory"):
                    matched["naverCategory"] = cand["naverCategory"]
                    matched["sector"] = _classify_sector(matched.get("title", ""), matched["naverCategory"], " ".join(matched.get("summary") or []))
                matched["readCount"] = max(int(matched.get("readCount") or 0), int(cand.get("readCount") or 0))
                matched["pageCount"] = max(int(matched.get("pageCount") or 0), int(cand.get("pageCount") or 0))
                # 더 긴 요약 우선 채택
                sum_a = matched.get("summary") or []
                sum_b = cand.get("summary") or []
                if len(" ".join(sum_b)) > len(" ".join(sum_a)) + 30:
                    matched["summary"] = sum_b
                # Top Pick 국내기업 합치기 (중복 제거, 상위 역할 우선)
                tp_map = {}
                for p in (matched.get("topPicks") or []) + (cand.get("topPicks") or []):
                    if isinstance(p, dict) and p.get("code") and p["code"] not in tp_map:
                        tp_map[p["code"]] = p
                matched["topPicks"] = list(tp_map.values())[:6]
                if (not matched.get("topPickNote")) and cand.get("topPickNote"):
                    matched["topPickNote"] = cand["topPickNote"]
                # 언급 종목 합치기 (Top Pick 중복 제외)
                tp_codes = set(tp_map.keys())
                ms_map = {
                    s["code"]: s for s in (matched.get("mentionedStocks") or [])
                    if isinstance(s, dict) and s.get("code") and s["code"] not in tp_codes
                }
                for s in (cand.get("mentionedStocks") or []):
                    if isinstance(s, dict) and s.get("code") and s["code"] not in ms_map and s["code"] not in tp_codes:
                        ms_map[s["code"]] = s
                matched["mentionedStocks"] = list(ms_map.values())[:5]

        if deduped:
            ranked = _score_and_rank_day(deduped)
            merged_by_date[dt_k] = ranked

    dates_desc = sorted(merged_by_date.keys(), reverse=True)[:30]
    final_by_date = {d: merged_by_date[d] for d in dates_desc}
    latest_date = dates_desc[0] if dates_desc else ""
    latest_list = final_by_date.get(latest_date, [])

    # 최신일 핵심 통계 출력
    core_n = sum(1 for r in latest_list if r.get("importanceGrade") == "CORE")
    notable_n = sum(1 for r in latest_list if r.get("importanceGrade") == "NOTABLE")
    hk_n = sum(1 for r in latest_list if "한경" in str(r.get("source") or ""))
    nv_n = sum(1 for r in latest_list if "네이버" in str(r.get("source") or ""))
    both_n = sum(1 for r in latest_list if r.get("bothSources"))

    out_obj = {
        "latestDate": latest_date,
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M"),
        "retentionDays": 30,
        "scheduleInfo": "매일 2회 자동 업데이트 (09:15 · 16:03 KST)",
        "sources": {
            "hankyung": HK_INDUSTRY_URL,
            "naver": "https://stock.naver.com/research/industry",
        },
        "dates": dates_desc,
        "byDate": final_by_date,
    }

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(out_obj, f, ensure_ascii=False, indent=2)

    print(
        f" ★ 저장 완료: industry_reports.json (최신일: {latest_date} · 총 {len(latest_list)}건 "
        f"[🔥핵심 {core_n} / ⭐주목 {notable_n}] · 한경 {hk_n} · 네이버 {nv_n} · 동시등재 {both_n} · 보관 {len(dates_desc)}일)"
    )
    if latest_list:
        print("  - [중요도 TOP 5]")
        for i, r in enumerate(latest_list[:5], 1):
            print(
                f"    {i}. [{r['importanceScore']}점·{r['importanceGrade']}] ({r['sector']}) "
                f"{r['title'][:42]} | {r['broker']} | {r['source']} | {r.get('pageCount',0)}p | {r.get('importanceReasons')}"
            )
    return out_obj


if __name__ == "__main__":
    here_dir = os.path.dirname(os.path.abspath(__file__))
    no_push = "--no-push" in sys.argv
    lb = 0
    refresh_dates = []
    for arg in sys.argv[1:]:
        if arg.startswith("--days="):
            try:
                lb = int(arg.split("=", 1)[1])
            except ValueError:
                pass
        elif arg == "--refresh-today":
            refresh_dates.append(datetime.now().strftime("%Y-%m-%d"))
        elif arg.startswith("--refresh-date="):
            refresh_dates.append(arg.split("=", 1)[1].strip())
    fetch_industry_reports(here_dir, lookback_days=lb, refresh_dates=refresh_dates)
    if "--build" in sys.argv or not no_push:
        try:
            import kospi200_yoy as k
            k.build_web_dashboard(here_dir)
        except Exception as e:
            print(f"[경고] index.html 빌드 실패: {e}")
