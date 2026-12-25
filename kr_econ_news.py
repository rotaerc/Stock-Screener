# -*- coding: utf-8 -*-
"""
국내 · 해외 주요 경제 뉴스 & 중요 속보 감지기
===========================================================================
- 국내 주요 경제·증시·금리·반도체·부동산 뉴스 + 해외 주요 경제·연준·관세·유가·빅테크 뉴스 수집
- 토큰·2-gram 의미 유사도 기반 중복 기사 제거 (비슷한 기사는 대표 1건만 유지)
- 매일 06:30 KST 아침 모닝 경제 브리핑 갱신 + 장중/저녁(07:00~23:30) 중요 속보 실시간 감지
  * 중요 속보 조건: 최근 90분 이내 발행 + 주요 언론사 + 핵심 시장충격 키워드 점수 기준 충족 + 기발송 속보와 비중복
- 결과 저장: kr_econ_news.json (지연 로딩)

사용법:
  python kr_econ_news.py                    # 전체 경제뉴스 수집 -> kr_econ_news.json 저장
  python kr_econ_news.py --breaking-only    # 중요 속보만 체크 (신규 속보 있을 때만 저장 + BREAKING_NEW=1 출력)
  python kr_econ_news.py --build            # 수집 후 index.html 갱신
"""

import json
import os
import re
import sys
import time
import urllib.parse
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta
from email.utils import parsedate_to_datetime

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON_PATH = os.path.join(HERE, "kr_econ_news.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

_STOPWORDS = {
    "뉴스", "속보", "긴급", "단독", "종합", "오늘", "최근", "이번", "올해", "내년",
    "한국", "국내", "미국", "해외", "글로벌", "세계", "시장", "경제", "증시",
    "금융", "투자", "전망", "우려", "기대", "영향", "분석", "발표", "예상",
    "기록", "돌파", "유지", "확대", "축소", "상승", "하락", "강세", "약세",
    "반등", "급등", "급락", "마감", "개장", "장중", "브리핑", "모닝", "데일리",
}

_TRUSTED_PRESS = (
    "연합", "한국경제", "매일경제", "서울경제", "이데일리", "머니투데이",
    "파이낸셜", "아시아경제", "헤럴드경제", "조선비즈", "조선일보", "중앙일보",
    "동아일보", "한겨레", "경향신문", "블룸버그", "로이터", "뉴시스", "뉴스1",
    "KBS", "SBS", "MBC", "YTN", "JTBC", "비즈워치", "디지털타임스", "전자신문",
    "국민일보", "세계일보", "문화일보", "한국일보", "이투데이", "아주경제", "조세일보",
)

# 비경제·잡음 기사 강력 필터
_NOISE_KW = (
    "애인", "사귀자", "연애", "결혼정보", "크리스마스", "요즘것들", "경찰 수사",
    "관세냥이", "세무냥이", "관세청", "세관신고", "해킹", "정보 유출", "개인정보",
    "유치권", "명도", "경매 역대급", "칼럼]", "갤러리 개관", "견본주택", "모델하우스",
    "사회적경제원", "박람회 용역", "연예", "아이돌", "드라마", "예능", "축구", "야구",
    "살인", "폭행", "성범죄", "마약", "화재", "교통사고", "날씨", "기상청", "로또",
    "탄핵 반대", "탄핵 찬성", "집회", "시위", "우수상", "최우수상", "표창", "시·군", "추진실적 평가", "인터랙티브 그래프",
)

# 경제·금융·산업 핵심 키워드 (최소 1개 이상 포함 필수)
_ECON_CORE_KW = (
    "경제", "증시", "코스피", "코스닥", "나스닥", "S&P", "다우", "뉴욕증시", "월가",
    "금리", "연준", "FOMC", "파월", "한국은행", "한은", "금통위", "국채", "채권",
    "물가", "CPI", "PCE", "PPI", "인플레", "고용", "실업률", "GDP", "성장률", "신용등급", "피치", "무디스",
    "환율", "원달러", "원화", "달러", "엔화", "유로", "유가", "WTI", "브렌트", "OPEC", "금값", "구리", "원자재",
    "관세", "수출", "수입", "무역", "경상수지", "외환보유", "수출통제", "수출규제", "제재",
    "반도체", "HBM", "AI", "삼성전자", "SK하이닉스", "엔비디아", "TSMC", "현대차", "배터리", "방산", "조선", "바이오",
    "실적", "영업이익", "순익", "매출", "배당", "밸류업", "외국인", "기관", "개인투자", "IPO", "상장", "M&A", "인수",
    "부동산", "아파트", "집값", "전세", "매매수급", "주담대", "가계부채", "DSR", "추경", "예산", "세제", "재정", "경기",
)

# 해외 경제 기사 판별 키워드 (해외 칼럼은 최소 1개 이상 포함 필수)
_GLOBAL_SCOPE_KW = (
    "미국", "美", "연준", "Fed", "FOMC", "파월", "월가", "뉴욕", "나스닥", "S&P", "다우",
    "달러", "엔화", "유로", "위안화", "중국", "中", "일본", "日", "일본은행", "BOJ",
    "유럽", "EU", "ECB", "영국", "독일", "캐나다", "인도", "대만", "중동", "이란", "러시아",
    "국제유가", "WTI", "브렌트", "OPEC", "글로벌", "해외", "세계", "트럼프", "백악관",
    "엔비디아", "TSMC", "애플", "테슬라", "마이크로소프트", "구글", "아마존", "메타", "오픈AI", "브로드컴", "빅테크",
)

# 카테고리 분류 규칙
_CAT_RULES = [
    ("🏦 금리·거시",   ("기준금리", "금리", "연준", "FOMC", "파월", "한국은행", "한은", "금통위", "CPI", "PCE", "PPI", "물가", "인플레", "고용", "실업률", "GDP", "성장률", "신용", "국채", "채권", "경기침체")),
    ("🌐 관세·지정학", ("관세", "수출통제", "수출규제", "무역", "제재", "트럼프", "중국", "일본", "유럽", "전쟁", "중동", "이란", "호르무즈", "지정학", "정상회담")),
    ("🧩 반도체·AI",   ("반도체", "HBM", "엔비디아", "삼성전자", "SK하이닉스", "TSMC", "AI", "인공지능", "빅테크", "오픈AI", "데이터센터", "파운드리")),
    ("🛢️ 환율·원자재", ("환율", "원달러", "원화", "달러", "엔화", "국제유가", "유가", "WTI", "브렌트", "석유", "금값", "구리", "원자재", "희토류", "OPEC")),
    ("🏠 부동산·정책", ("부동산", "아파트", "집값", "전세", "매매수급", "주담대", "DSR", "가계부채", "세제", "추경", "예산", "재정")),
    ("📈 증시·산업",   ("코스피", "코스닥", "뉴욕증시", "나스닥", "S&P", "다우", "월가", "외국인", "기관", "실적", "수주", "배당", "밸류업", "IPO", "상장", "자동차", "현대차", "방산", "조선", "배터리")),
]

# 중요 속보 키워드 가중치 (실제 금융시장·거시경제에 즉각 충격을 주는 키워드만 엄선)
_BREAKING_PREFIX_KW = ("[속보]", "[긴급]", "[1보]", "긴급", "전격", "서킷브레이커", "사이드카")
_BREAKING_SHOCK_KW = (
    ("금리 인상", 8), ("금리 인하", 8), ("금리 동결", 7), ("기준금리", 6), ("깜짝 인하", 9), ("깜짝 인상", 9),
    ("FOMC", 7), ("연준", 5), ("파월", 6), ("한국은행", 5), ("금통위", 7),
    ("관세 부과", 8), ("관세 인상", 8), ("상호관세", 8), ("보복관세", 9), ("트럼프 관세", 8), ("관세 유예", 8), ("관세 철회", 8),
    ("수출통제", 8), ("수출규제", 8), ("무역전쟁", 8),
    ("CPI", 7), ("PCE", 7), ("고용쇼크", 9), ("비농업", 6), ("GDP", 6), ("경기침체", 7),
    ("서킷브레이커", 11), ("사이드카", 10), ("코스피 급락", 8), ("코스피 폭락", 9), ("나스닥 급락", 8), ("나스닥 폭락", 9),
    ("환율 1500", 9), ("환율 급등", 8), ("환율 급락", 8), ("원달러 급등", 8), ("달러 급등", 7),
    ("유가 급등", 8), ("유가 폭등", 9), ("유가 급락", 7), ("OPEC", 6), ("호르무즈", 9),
    ("공습", 7), ("전면전", 8), ("휴전 합의", 8), ("종전 합의", 8), ("계엄", 10), ("셧다운", 8), ("디폴트", 9),
    ("어닝쇼크", 8), ("어닝서프라이즈", 8), ("대규모 수주", 7),
)

_DOMESTIC_QUERIES = [
    "(코스피 OR 코스닥 OR 한국경제 OR 한국은행) (전망 OR 상승 OR 하락 OR 금리 OR 실적) when:1d",
    "(한국은행 OR 기준금리 OR 원달러 환율 OR 한국 수출 OR 무역수지 OR 경상수지) when:1d",
    "(삼성전자 OR SK하이닉스 OR 현대차 OR 반도체 수출 OR 조선 OR 방산 OR 배터리) 경제 when:1d",
    "(서울 아파트 OR 가계부채 OR 한국 성장률 OR 국고채 OR 추경 OR 소비자물가) 경제 when:1d",
    "(대한상의 OR 기업 실적 OR 배당 OR 밸류업 OR 공모주 OR IPO OR 전력기기) 경제 when:1d",
]

_GLOBAL_QUERIES = [
    "(미국 경제 OR 연준 OR FOMC OR 미국 국채금리 OR 미국 CPI OR PCE) when:1d",
    "(국제유가 OR WTI OR 트럼프 관세 OR 수출통제 OR 달러인덱스 OR 금값) when:1d",
    "(뉴욕증시 OR 월가 OR S&P500 OR 나스닥 OR 엔비디아 OR TSMC OR 빅테크) when:1d",
    "(중국 경제 OR 일본은행 OR BOJ OR 엔화 OR 유럽중앙은행 OR ECB OR 중동 유가) when:1d",
    "(애플 OR 테슬라 OR 오픈AI OR 구글 OR 브로드컴 OR 구리 OR 희토류) 경제 when:1d",
]

_BREAKING_QUERIES = [
    "속보 (기준금리 OR FOMC OR 금통위 OR CPI OR PCE OR 코스피 OR 환율 OR 국제유가) when:1d",
    "긴급 (연준 OR 한국은행 OR 상호관세 OR 수출규제 OR 서킷브레이커 OR 사이드카) when:1d",
]

# 동의어·표기 변형 정규화 (중복 기사 판별 정확도 향상)
_NORM_REPL = [
    ("뉴욕 증시", "뉴욕증시"),
    ("원/달러", "원달러"),
    ("원·달러", "원달러"),
    ("원-달러", "원달러"),
    ("산타 랠리", "산타랠리"),
    ("금리 인상", "금리인상"),
    ("금리 인하", "금리인하"),
    ("금리 동결", "금리동결"),
    ("연속 인상", "금리인상"),
    ("추가 인상", "금리인상"),
    ("두 차례 더 올릴", "금리인상"),
    ("국채 금리", "국채금리"),
    ("수출통제 현대화법", "수출통제"),
    ("수출통제법", "수출통제"),
    ("수출규제", "수출통제"),
    ("관세 휴전", "무역휴전"),
    ("미·중", "미국 중국"),
    ("미중", "미국 중국"),
    ("대중", "중국"),
    ("對中", "중국"),
    ("전망치", "전망"),
    ("예상치", "전망"),
    ("증권가", "증권사"),
    ("삼전닉스", "삼성전자 SK하이닉스"),
    ("반도체주", "반도체"),
    ("9천", "9000"),
    ("5천", "5000"),
    ("1만", "10000"),
    ("오천피", "코스피 5000"),
    ("美", "미국 "),
    ("中", "중국 "),
    ("日", "일본 "),
    ("韓", "한국 "),
]

# 동일 이슈/스토리 버킷 (같은 버킷에 속하는 기사는 대표 1건만 노출)
_STORY_BUCKETS = [
    ("kospi_outlook",    ("코스피", "코스닥"), ("전망", "9000", "5500", "5000", "10000", "증권사", "성적표", "낙제점", "목표")),
    ("kospi_session",    ("코스피", "코스닥"), ("출발", "마감", "소폭", "강세", "약세", "반쪽", "외국인 매도", "동반 상승", "급등", "급락")),
    ("us_mkt_session",   ("뉴욕증시", "다우", "나스닥", "s&p"), ("산타랠리", "마감", "상승", "하락", "랠리", "강세", "약세", "돌파")),
    ("us_mkt_outlook",   ("월가", "s&p500", "미국 증시", "뉴욕증시"), ("전망", "양극화", "격차", "목표", "내년")),
    ("us_china_truce",   ("미국", "중국", "무역휴전"), ("무역휴전", "휴전")),
    ("trump_export",     ("수출통제",), ("트럼프", "미국", "중국", "반도체", "서명", "거부권", "변수")),
    ("trump_tariff",     ("트럼프",), ("관세", "보복관세", "상호관세")),
    ("us_rate_hike",     ("연준", "미국", "월가", "fomc", "파월", "pce", "cpi"), ("금리인상", "근원 물가")),
    ("us_rate_cut",      ("연준", "미국", "월가", "fomc", "파월"), ("금리인하", "인하", "동결")),
    ("fx_usdkrw",        ("환율", "원달러", "원화"), ("달러", "1200", "1300", "1400", "1500", "강세", "약세", "역v자")),
    ("nvidia_ai",        ("엔비디아",), ("ai", "gpu", "투자", "외상", "실적", "칩", "경고")),
    ("ai_bubble_capex",  ("ai", "인공지능", "빅테크"), ("거품", "과소평가", "자금 조달", "투자", "수익성")),
    ("oil_mideast",      ("유가", "wti", "브렌트", "석유", "opec"), ("이란", "중동", "전쟁", "급등", "급락", "호르무즈", "혼조", "최고가")),
    ("kr_bok_rate",      ("한국은행", "한은", "금통위"), ("기준금리", "금리인하", "금리인상", "금리동결", "금리")),
    ("kr_realestate",    ("부동산", "아파트", "집값", "전세"), ("서울", "매매수급", "대출", "규제", "분양", "청약")),
    ("kr_ipo",           ("ipo", "공모주", "공모가", "새내기주"), ("시장", "반토막", "상장", "흥행", "악몽", "얼어붙", "2027")),
    ("kr_export_trade",  ("수출", "무역수지", "경상수지"), ("1조", "사상", "역대", "증가", "감소", "성장")),
    ("kr_bond_fiscal",   ("국고채", "외평채", "재경부", "기재부"), ("발행", "추경", "예산", "재정")),
    ("boj_yen",          ("일본은행", "boj", "엔화"), ("금리", "인상", "동결", "엔저", "엔고", "환율")),
    ("china_econ",       ("중국",), ("경기", "부양", "수출", "물가", "성장률", "부동산", "원자재")),
    ("spx_buyback",      ("자사주",), ("매입", "소각", "s&p")),
    ("div_tax_health",   ("배당", "이자"), ("건보료", "2000만원", "세금", "폭탄", "낭패")),
]

_DOMESTIC_ANCHOR_KW = (
    "한국", "국내", "코스피", "코스닥", "원화", "원달러", "원/달러", "한은", "한국은행", "금통위",
    "삼성전자", "sk하이닉스", "삼전닉스", "현대차", "기아", "lg", "네이버", "카카오", "포스코",
    "서울", "강남", "아파트", "국고채", "재경부", "기재부", "금융위", "금감원", "대한상의", "새내기주", "공모주", "ipo", "국내", "배당", "증권사", "외국인", "개인투자",
)


def _normalize_text(title):
    t = _clean_title(title)
    for src, dst in _NORM_REPL:
        t = t.replace(src, dst)
    return re.sub(r"\s+", " ", t).strip()


def _story_buckets(title):
    tl = _normalize_text(title).lower()
    hits = set()
    for b_id, group_a, group_b in _STORY_BUCKETS:
        if any(a in tl for a in group_a) and any(b in tl for b in group_b):
            hits.add(b_id)
    return hits


def _clean_title(title):
    t = str(title or "")
    t = re.sub(r"\[[^\]]{1,28}\]", " ", t)
    t = re.sub(r"\([^\)]{1,18}\)", " ", t)
    t = re.sub(r"[‘’“”'\"`…⋯·•—–\-_,.:;!?%↑↓▲▼<>]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def _tokens(title):
    cleaned = _normalize_text(title)
    raw = re.findall(r"[가-힣]{2,}|[A-Za-z0-9]{2,}", cleaned)
    out = set()
    for w in raw:
        wl = w.lower()
        for suf in ("에서", "으로", "까지", "부터", "에도", "에는", "은", "는", "이", "가", "을", "를", "에", "의", "도", "로", "와", "과"):
            if len(wl) >= 3 and wl.endswith(suf):
                wl = wl[:-len(suf)]
                break
        if len(wl) >= 2 and wl not in _STOPWORDS:
            out.add(wl)
    return out


def _bigrams(title):
    s = re.sub(r"[^0-9A-Za-z가-힣]", "", _normalize_text(title)).lower()
    if len(s) < 2:
        return set()
    return {s[i:i+2] for i in range(len(s) - 1)}


def _classify_cat(title):
    tl = str(title or "").lower()
    for label, kws in _CAT_RULES:
        if any(k.lower() in tl for k in kws):
            return label
    return "📰 주요경제"


def _is_noise(title, press=""):
    t = str(title or "")
    p = str(press or "")
    if not t or len(t) < 10:
        return True
    if "http://" in p or "https://" in p or ".com" in p or ".co.kr" in p:
        return True
    tl = t.lower()
    if any(k.lower() in tl for k in _NOISE_KW):
        return True
    if not any(k.lower() in tl for k in _ECON_CORE_KW):
        return True
    return False


def _is_similar(a, b):
    # 1) 동일 스토리 버킷 매칭 (예: '코스피 내년 전망' 기사 여러 건 -> 1건만 유지)
    ba = a.get("_bkt")
    bb = b.get("_bkt")
    if ba and bb and (ba & bb):
        return True
    # 2) 정규화 앞부분 동일
    na = re.sub(r"[^0-9A-Za-z가-힣]", "", _normalize_text(a["title"]))[:14]
    nb = re.sub(r"[^0-9A-Za-z가-힣]", "", _normalize_text(b["title"]))[:14]
    if na and na == nb:
        return True
    # 3) 핵심 토큰 중복 (부분 접두 일치 포함)
    ta, tb = a["_tok"], b["_tok"]
    if ta and tb:
        inter = len(ta & tb)
        if inter >= 2 and (inter / max(1, min(len(ta), len(tb))) >= 0.32 or inter / max(1, len(ta | tb)) >= 0.20):
            return True
        if inter >= 3:
            return True
    # 4) 문자 2-gram 유사도
    ga, gb = a["_bg"], b["_bg"]
    if ga and gb:
        if len(ga & gb) / max(1, len(ga | gb)) >= 0.22:
            return True
    return False


def _score_breaking(item, now_ts):
    """중요 속보 점수 계산 (11점 이상 + 최근 95분 이내 + 신뢰 언론사 + 비잡음 => 중요 속보로 판정)."""
    t = item.get("title") or ""
    press = item.get("press") or ""
    pub_ts = int(item.get("pubTs") or 0)
    if pub_ts <= 0 or (now_ts - pub_ts) > 95 * 60:
        return 0
    if _is_noise(t, press):
        return 0
    if not any(p in press for p in _TRUSTED_PRESS):
        return 0
    score = 0
    if any(k in t for k in _BREAKING_PREFIX_KW):
        score += 5
    tl = t.lower()
    hit_cnt = 0
    for kw, w in _BREAKING_SHOCK_KW:
        if kw.lower() in tl:
            score += w
            hit_cnt += 1
    if hit_cnt == 0:
        return 0
    return score


def _fetch_google_rss(query, max_items=18):
    items = []
    try:
        url = (
            "https://news.google.com/rss/search?"
            f"q={urllib.parse.quote(query)}&hl=ko&gl=KR&ceid=KR:ko"
        )
        r = requests.get(url, headers={"User-Agent": UA}, timeout=12)
        if r.status_code != 200:
            return items
        root = ET.fromstring(r.text)
        for it in root.findall("./channel/item")[:max_items]:
            raw_title = (it.findtext("title") or "").strip()
            link = (it.findtext("link") or "").strip()
            pub_raw = (it.findtext("pubDate") or "").strip()
            src_el = it.find("source")
            press = (src_el.text or "").strip() if src_el is not None else ""
            title = raw_title
            if " - " in raw_title:
                tp, pp = raw_title.rsplit(" - ", 1)
                if tp.strip():
                    title = tp.strip()
                if not press and pp.strip():
                    press = pp.strip()
            if not title or not link:
                continue
            pub_ts = 0
            pub_kst = ""
            if pub_raw:
                try:
                    dt = parsedate_to_datetime(pub_raw).astimezone(KST)
                    pub_ts = int(dt.timestamp())
                    pub_kst = dt.strftime("%m/%d %H:%M")
                except Exception:
                    pass
            items.append({
                "title": title,
                "press": press or "뉴스",
                "link": link,
                "pubKst": pub_kst,
                "pubTs": pub_ts,
            })
    except Exception:
        pass
    return items


def _dedupe_and_rank(raw_items, limit=12, max_age_hours=36, existing_seen=None, scope="domestic"):
    now_ts = int(time.time())
    cutoff = now_ts - max_age_hours * 3600
    fresh = [x for x in raw_items if x.get("pubTs", 0) >= cutoff]
    pool = fresh if len(fresh) >= 6 else raw_items

    enriched = []
    seen_links = set()
    for x in pool:
        lk = x.get("link") or ""
        if lk in seen_links:
            continue
        seen_links.add(lk)
        if _is_noise(x.get("title"), x.get("press")):
            continue
        tl = (x.get("title") or "").lower()
        if scope == "global":
            if not any(k.lower() in tl for k in _GLOBAL_SCOPE_KW):
                continue
        elif scope == "domestic":
            # 순수 해외 전용 기사(트럼프·미중 등)는 국내 칼럼에서 제외 (해외 칼럼으로 분리)
            has_dom = any(k in tl for k in _DOMESTIC_ANCHOR_KW)
            has_glb_only = any(k in tl for k in ("트럼프", "미·중", "미중", "연준", "fomc", "뉴욕증시", "월가", "글로벌", "이란", "중동", "미국", "중국"))
            if has_glb_only and not has_dom:
                continue
        e = dict(x)
        e["_tok"] = _tokens(e["title"])
        e["_bg"] = _bigrams(e["title"])
        e["_bkt"] = _story_buckets(e["title"])
        e["cat"] = _classify_cat(e["title"])
        is_trusted = any(p in (e.get("press") or "") for p in _TRUSTED_PRESS)
        q = 20 if is_trusted else 0
        if "[속보]" not in e["title"]:
            q += 4
        if 18 <= len(e["title"]) <= 64:
            q += 5
        e["_q"] = q
        e["breakingScore"] = _score_breaking(e, now_ts)
        enriched.append(e)

    # 신뢰 언론사 우선 + 최신성(6시간 버킷) + 품질순 정렬
    enriched.sort(key=lambda x: (1 if x["_q"] >= 20 else 0, x.get("pubTs", 0) // 21600, x["_q"], x.get("pubTs", 0)), reverse=True)

    selected = []
    compare_pool = list(existing_seen or [])
    for cand in enriched:
        if len(selected) >= limit:
            break
        if any(_is_similar(cand, prev) for prev in selected):
            continue
        if any(_is_similar(cand, prev) for prev in compare_pool):
            continue
        selected.append(cand)

    selected.sort(key=lambda x: x.get("pubTs", 0), reverse=True)
    return selected


def _serialize(items):
    return [
        {
            "title": x["title"],
            "press": x["press"],
            "link": x["link"],
            "pubKst": x["pubKst"],
            "pubTs": x.get("pubTs", 0),
            "cat": x.get("cat") or _classify_cat(x["title"]),
            "isBreaking": bool(x.get("breakingScore", 0) >= 11),
        }
        for x in items
    ]


def collect_econ_news(here=HERE, breaking_only=False):
    out_path = os.path.join(here, "kr_econ_news.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as f:
                prev_data = json.load(f) or {}
        except Exception:
            prev_data = {}

    now_dt = datetime.now(KST)
    now_ts = int(time.time())

    # 1) 속보 쿼리 수집 (항상 수행)
    raw_brk = []
    raw_dom = []
    raw_glb = []
    with ThreadPoolExecutor(max_workers=10) as ex:
        f_brk = [ex.submit(_fetch_google_rss, q, 15) for q in _BREAKING_QUERIES]
        f_dom = [] if breaking_only else [ex.submit(_fetch_google_rss, q, 18) for q in _DOMESTIC_QUERIES]
        f_glb = [] if breaking_only else [ex.submit(_fetch_google_rss, q, 18) for q in _GLOBAL_QUERIES]
        for f in as_completed(f_brk):
            raw_brk.extend(f.result())
        for f in as_completed(f_dom):
            raw_dom.extend(f.result())
        for f in as_completed(f_glb):
            raw_glb.extend(f.result())

    # 중요 속보 필터링 (점수 >= 11, 최근 95분 이내, 신뢰 언론사, 중복 제거)
    all_for_brk = raw_brk + raw_dom + raw_glb
    brk_cands = []
    for x in all_for_brk:
        sc = _score_breaking(x, now_ts)
        if sc >= 11:
            e = dict(x)
            e["_tok"] = _tokens(e["title"])
            e["_bg"] = _bigrams(e["title"])
            e["_bkt"] = _story_buckets(e["title"])
            e["cat"] = _classify_cat(e["title"])
            e["breakingScore"] = sc
            brk_cands.append(e)
    brk_cands.sort(key=lambda x: (x["breakingScore"], x.get("pubTs", 0)), reverse=True)

    # 기존에 이미 저장/발송된 속보 목록 (최근 24시간 보관 + 잡음 재필터)
    prev_breaking = [
        b for b in (prev_data.get("breaking") or [])
        if isinstance(b, dict)
        and (now_ts - int(b.get("pubTs") or 0)) <= 24 * 3600
        and not _is_noise(b.get("title"), b.get("press"))
    ]
    prev_brk_enriched = [
        {**b, "_tok": _tokens(b.get("title") or ""), "_bg": _bigrams(b.get("title") or ""), "_bkt": _story_buckets(b.get("title") or "")}
        for b in prev_breaking
    ]

    new_breaking = []
    for cand in brk_cands:
        if any(_is_similar(cand, p) for p in prev_brk_enriched):
            continue
        if any(_is_similar(cand, p) for p in new_breaking):
            continue
        new_breaking.append(cand)
        if len(new_breaking) >= 3:
            break

    merged_breaking = _serialize(new_breaking) + prev_breaking
    merged_breaking = merged_breaking[:8]

    if breaking_only:
        if not new_breaking:
            print("  [속보체크] 새로운 중요 경제 속보 없음")
            print("BREAKING_NEW=0")
            return False, []
        # 기존 국내/해외 뉴스 보존 + 새 속보만 최상단에 추가
        payload = dict(prev_data)
        payload["updatedAt"] = now_dt.strftime("%Y-%m-%d %H:%M KST")
        payload["breakingUpdatedAt"] = now_dt.strftime("%Y-%m-%d %H:%M")
        payload["breaking"] = merged_breaking
        payload["latestNewBreaking"] = _serialize(new_breaking)
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
        print(f"  [🚨 중요 속보 감지] 신규 {len(new_breaking)}건 저장 완료!")
        for nb in new_breaking:
            print(f"    • [{nb['press']}] {nb['title']} (점수 {nb['breakingScore']})")
        print("BREAKING_NEW=1")
        return True, _serialize(new_breaking)

    # 전체 경제뉴스 수집 (국내 12건 + 해외 12건, 상호 중복 제거)
    dom_sel = _dedupe_and_rank(raw_dom, limit=12, max_age_hours=36, scope="domestic")
    glb_sel = _dedupe_and_rank(raw_glb, limit=12, max_age_hours=36, existing_seen=dom_sel, scope="global")

    payload = {
        "updatedAt": now_dt.strftime("%Y-%m-%d %H:%M KST"),
        "morningUpdatedAt": now_dt.strftime("%Y-%m-%d %H:%M"),
        "breakingUpdatedAt": now_dt.strftime("%Y-%m-%d %H:%M") if new_breaking else (prev_data.get("breakingUpdatedAt") or ""),
        "domestic": _serialize(dom_sel),
        "global": _serialize(glb_sel),
        "breaking": merged_breaking,
        "latestNewBreaking": _serialize(new_breaking),
    }
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] 주요 경제뉴스 저장 완료: kr_econ_news.json ({os.path.getsize(out_path):,} bytes) | "
        f"국내 {len(payload['domestic'])}건 · 해외 {len(payload['global'])}건 · 속보 {len(payload['breaking'])}건 (신규속보 {len(new_breaking)}건)"
    )
    print("BREAKING_NEW=1" if new_breaking else "BREAKING_NEW=0")
    return True, _serialize(new_breaking)


def main():
    args = {a.lower() for a in sys.argv[1:]}
    breaking_only = "--breaking-only" in args
    changed, _ = collect_econ_news(HERE, breaking_only=breaking_only)
    if changed and "--build" in args:
        sys.path.insert(0, HERE)
        import kospi200_yoy as ky
        ky.build_web_dashboard(HERE)


if __name__ == "__main__":
    main()
