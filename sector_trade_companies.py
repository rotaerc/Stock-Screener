# -*- coding: utf-8 -*-
"""
업종별 수출입 사이클 (9대 섹터 · 41개 대표기업) 관세청 시군구별 수출입·3M 단가 수집기
====================================================================================================
관세청 시군구별 품목별 수출입실적 (Open API: sigunguperprlstperacrs/getSigunguPerPrlstPerAcrs) +
네이버 월봉 종가 (관세청 미발표 최신월 주가 선행 연장) 결합:
- 9대 핵심 수출 섹터: 전력기기·전선, 화장품, K-푸드, 2차전지, 바이오·CDMO, 미용의료기기, 조선·엔진, 방산, 자동차·타이어
- 기업별 실제 주요 생산공장/수출통관 시군구 × 핵심 HS Code(6자리) 매핑
- 월별 수출액($M)·수입액($M)·수출건수·건당 수출단가($k/건)·3개월 이동합(3M)·YoY·연도별 요약·HS/공장별 세부 분해 산출

사용법:
    python sector_trade_companies.py              # 수집 + index.html 재빌드
    python sector_trade_companies.py --no-build   # 수집만 (JSON 저장)
    python sector_trade_companies.py --full       # 2021년부터 전 기간 재수집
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
OUT_JSON = os.path.join(HERE, "sector_trade_companies.json")
KST = timezone(timedelta(hours=9))

REG_API_URL = "https://apis.data.go.kr/1220000/sigunguperprlstperacrs/getSigunguPerPrlstPerAcrs"
START_YEAR = 2021

# 9개 섹터 × 41개 주요 기업 — 실제 관세청 시군구 API 검증 완료 매핑
SECTOR_COMPANIES = {
    "power": [
        {
            "code": "267260", "key": "hdelec", "name": "HD현대일렉트릭",
            "role": "초고압 변압기 1위", "color": "#ea580c",
            "hq": "경기 성남시 (분당 GRC 본사 통관)", "purity": "높음",
            "purityNote": "성남시 내 초고압 변압기(850423) 수출의 대부분이 HD현대일렉트릭 물량으로 프록시 순도가 높음",
            "hsSummary": "850423",
            "regionLabel": "경기 성남시 · HS 850423 (초고압 대용량 변압기)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 성남시", "hs6": "850423", "hsk10": "8504230000", "label": "초고압 변압기 (성남 본사)"},
            ],
        },
        {
            "code": "298040", "key": "hyosung", "name": "효성중공업",
            "role": "초고압 변압기·차단기", "color": "#dc2626",
            "hq": "경남 창원시 (창원공장)", "purity": "매우 높음",
            "purityNote": "경남 창원시 초고압 변압기(850423) 수출은 효성중공업 창원공장 단독 수준",
            "hsSummary": "850423",
            "regionLabel": "경남 창원시 · HS 850423 (초고압 대용량 변압기)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "850423", "hsk10": "8504230000", "label": "초고압 변압기 (창원공장)"},
            ],
        },
        {
            "code": "010120", "key": "lselec", "name": "LS ELECTRIC",
            "role": "배전반·초고압 변압기", "color": "#2563eb",
            "hq": "경기 안양시 (LS타워 본사 통관)", "purity": "높음",
            "purityNote": "안양시 초고압 변압기(850423) 통관 실적으로 LS ELECTRIC 북미·글로벌 변압기 출하 추세 반영",
            "hsSummary": "850423",
            "regionLabel": "경기 안양시 · HS 850423 (초고압 변압기)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 안양시", "hs6": "850423", "hsk10": "8504230000", "label": "초고압 변압기 (안양 본사)"},
            ],
        },
        {
            "code": "001440", "key": "taihan", "name": "대한전선",
            "role": "초고압 전력케이블", "color": "#0d9488",
            "hq": "경기 안양시 (본사 · 당진공장)", "purity": "중간",
            "purityNote": "안양시 초고압 케이블(854460·854449)은 대한전선·LS전선 본사 물량이 합산된 국내 초고압 전선 프록시",
            "hsSummary": "854460 · 854449",
            "regionLabel": "경기 안양시 · HS 854460(초고압케이블) + 854449(전력선)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 안양시", "hs6": "854460", "hsk10": "8544601000", "label": "초고압 전력케이블 (1kV 초과)"},
                {"sido": "41", "sgg": "경기도 안양시", "hs6": "854449", "hsk10": "8544490000", "label": "전력·절연전선 (1kV 이하)"},
            ],
        },
        {
            "code": "000500", "key": "gaon", "name": "가온전선",
            "role": "배전·초고압 전력케이블", "color": "#7c3aed",
            "hq": "경기 군포시 (본사·군포공장)", "purity": "높음",
            "purityNote": "군포시 전력케이블(854460·854449) 수출은 가온전선 본사·군포공장 중심 — 북미 배전케이블·태양광 케이블 출하 추세 직결",
            "hsSummary": "854460 · 854449",
            "regionLabel": "경기 군포시 · HS 854460(초고압·배전케이블) + 854449(전력·절연전선)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 군포시", "hs6": "854460", "hsk10": "8544601000", "label": "초고압·배전 전력케이블 (군포)"},
                {"sido": "41", "sgg": "경기도 군포시", "hs6": "854449", "hsk10": "8544490000", "label": "배전·절연전선 (군포)"},
            ],
        },
    ],
    "cosmetics": [
        {
            "code": "278470", "key": "apr", "name": "에이피알",
            "role": "뷰티디바이스·메디큐브", "color": "#db2777",
            "hq": "서울 송파구 (잠실 본사)", "purity": "중~높음",
            "purityNote": "송파구 화장품(330499) + 미용디바이스(854370) 수출 합산으로 메디큐브·에이지알 성장세 직결",
            "hsSummary": "330499 · 854370",
            "regionLabel": "서울 송파구 · HS 330499(기초화장품) + 854370(뷰티디바이스)",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 송파구", "hs6": "330499", "hsk10": "3304991000", "label": "기초화장품·메디큐브"},
                {"sido": "11", "sgg": "서울특별시 송파구", "hs6": "854370", "hsk10": "8543702020", "label": "뷰티디바이스 (에이지알)"},
            ],
        },
        {
            "code": "257720", "key": "silicon2", "name": "실리콘투",
            "role": "K-뷰티 글로벌 유통", "color": "#7c3aed",
            "hq": "경기 성남시 (분당 판교 본사)", "purity": "중간",
            "purityNote": "성남시 기초화장품(330499) 수출 내 실리콘투 스타일코리안 유통 물량 비중이 매우 높음",
            "hsSummary": "330499",
            "regionLabel": "경기 성남시 · HS 330499 (기초화장품 글로벌 유통)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 성남시", "hs6": "330499", "hsk10": "3304991000", "label": "기초화장품 유통 수출 (성남)"},
            ],
        },
        {
            "code": "192820", "key": "cosmax", "name": "코스맥스",
            "role": "글로벌 1위 ODM", "color": "#2563eb",
            "hq": "경기 화성시 (향남 공장)", "purity": "높음",
            "purityNote": "화성시 향남 화장품 클러스터 기초(330499)·색조(330410) 수출 — 코스맥스 핵심 생산거점",
            "hsSummary": "330499 · 330410",
            "regionLabel": "경기 화성시 · HS 330499(기초) + 330410(색조 립)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "330499", "hsk10": "3304991000", "label": "기초화장품 ODM (화성)"},
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "330410", "hsk10": "3304101000", "label": "색조·립 메이크업 (화성)"},
            ],
        },
        {
            "code": "161890", "key": "kolmar", "name": "한국콜마",
            "role": "선케어·기초 ODM", "color": "#0d9488",
            "hq": "세종특별자치시 (전의 공장·본사)", "purity": "매우 높음",
            "purityNote": "세종시 기초화장품(330499) 수출은 사실상 한국콜마 단독 수준으로 순도가 매우 높음",
            "hsSummary": "330499",
            "regionLabel": "세종특별자치시 · HS 330499 (선케어·기초 ODM)",
            "customsSpecs": [
                {"sido": "36", "sgg": "세종특별자치시", "hs6": "330499", "hsk10": "3304991000", "label": "선케어·기초화장품 (세종)"},
            ],
        },
        {
            "code": "090430", "key": "amore", "name": "아모레퍼시픽",
            "role": "북미·유럽 브랜드", "color": "#0284c7",
            "hq": "경기 오산시 (오산 뷰티파크 공장)", "purity": "매우 높음",
            "purityNote": "오산 뷰티파크 공장 기초화장품(330499) 직수출 — 아모레퍼시픽 핵심 글로벌 출하 기지",
            "hsSummary": "330499",
            "regionLabel": "경기 오산시 · HS 330499 (아모레 뷰티파크 공장)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 오산시", "hs6": "330499", "hsk10": "3304991000", "label": "기초화장품 (오산 뷰티파크)"},
            ],
        },
    ],
    "kfood": [
        {
            "code": "003230", "key": "samyang", "name": "삼양식품",
            "role": "불닭볶음면 글로벌 수출", "color": "#dc2626",
            "hq": "경남 밀양시 · 강원 원주시 (수출 전용공장)", "purity": "매우 높음",
            "purityNote": "밀양 1·2공장 + 원주공장 라면(190230) 수출 합산 — 사실상 100% 삼양식품 불닭볶음면 직수출",
            "hsSummary": "190230",
            "regionLabel": "경남 밀양시 + 강원 원주시 · HS 190230 (라면)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 밀양시", "hs6": "190230", "hsk10": "1902301010", "label": "밀양 수출전용공장 (라면)"},
                {"sido": "51", "sgg": "강원특별자치도 원주시", "hs6": "190230", "hsk10": "1902301010", "label": "원주공장 (라면)"},
            ],
        },
        {
            "code": "004370", "key": "nongshim", "name": "농심",
            "role": "신라면·글로벌 면류", "color": "#ea580c",
            "hq": "부산 사상구 · 경북 구미시 (녹산/부산·구미공장)", "purity": "매우 높음",
            "purityNote": "부산 사상구(수출 거점) + 구미공장 라면(190230) 수출 합산 — 농심 라면 수출 핵심 지표",
            "hsSummary": "190230",
            "regionLabel": "부산 사상구 + 경북 구미시 · HS 190230 (라면)",
            "customsSpecs": [
                {"sido": "26", "sgg": "부산광역시 사상구", "hs6": "190230", "hsk10": "1902301010", "label": "부산공장 (라면 수출)"},
                {"sido": "47", "sgg": "경상북도 구미시", "hs6": "190230", "hsk10": "1902301010", "label": "구미공장 (라면 수출)"},
            ],
        },
        {
            "code": "097950", "key": "cjcheil", "name": "CJ제일제당",
            "role": "비비고·K-푸드 가공", "color": "#2563eb",
            "hq": "서울 중구 (본사 통관)", "purity": "중~높음",
            "purityNote": "서울 중구 소스·조미료(210390) + 만두/면류(190220) 수출 — CJ제일제당 본사 통관 추세 반영",
            "hsSummary": "210390 · 190220",
            "regionLabel": "서울 중구 · HS 210390(소스·조미료) + 190220(만두·파스타)",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 중구", "hs6": "210390", "hsk10": "2103909090", "label": "소스·조미료 (서울 중구)"},
                {"sido": "11", "sgg": "서울특별시 중구", "hs6": "190220", "hsk10": "1902200000", "label": "속채운 만두·비비고 (중구)"},
            ],
        },
        {
            "code": "271560", "key": "orion", "name": "오리온",
            "role": "글로벌 제과·식품", "color": "#0d9488",
            "hq": "충북 청주시 (청주공장) · 서울 용산구 (본사)", "purity": "높음",
            "purityNote": "청주공장 + 용산 본사 제과·베이커리(190590) 수출 합산 — 오리온 한국법인 수출 추세 반영",
            "hsSummary": "190590",
            "regionLabel": "충북 청주시 + 서울 용산구 · HS 190590 (제과·스낵)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 청주시", "hs6": "190590", "hsk10": "1905901090", "label": "제과·스낵 (청주공장)"},
                {"sido": "11", "sgg": "서울특별시 용산구", "hs6": "190590", "hsk10": "1905901090", "label": "제과·스낵 (용산 본사)"},
            ],
        },
    ],
    "battery": [
        {
            "code": "373220", "key": "lges", "name": "LG에너지솔루션",
            "role": "EV·ESS 배터리셀", "color": "#dc2626",
            "hq": "충북 청주시 (오창 플랜트) · 서울 영등포구 (본사)", "purity": "높음",
            "purityNote": "오창 에너지플랜트 + 여의도 본사 리튬이온 배터리(850760) 수출·수입 합산",
            "hsSummary": "850760",
            "regionLabel": "충북 청주시 + 서울 영등포구 · HS 850760 (리튬이온 배터리)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 청주시", "hs6": "850760", "hsk10": "8507600000", "label": "오창 에너지플랜트 (배터리셀)"},
                {"sido": "11", "sgg": "서울특별시 영등포구", "hs6": "850760", "hsk10": "8507600000", "label": "여의도 본사 통관 (배터리셀)"},
            ],
        },
        {
            "code": "006400", "key": "sdi", "name": "삼성SDI",
            "role": "각형·원통형 배터리", "color": "#0d9488",
            "hq": "울산 울주군 (울산공장) · 충남 천안시 (천안공장)", "purity": "매우 높음",
            "purityNote": "울산 울주군(각형·ESS) + 천안시(원통형·소형) 리튬이온 배터리(850760) — 사실상 삼성SDI 단독",
            "hsSummary": "850760",
            "regionLabel": "울산 울주군 + 충남 천안시 · HS 850760 (리튬이온 배터리)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 울주군", "hs6": "850760", "hsk10": "8507600000", "label": "울산공장 (각형·ESS 배터리)"},
                {"sido": "44", "sgg": "충청남도 천안시", "hs6": "850760", "hsk10": "8507600000", "label": "천안공장 (원통형 배터리)"},
            ],
        },
    ],
    "battery_cell": [
        {
            "code": "373220", "key": "lges", "name": "LG에너지솔루션",
            "role": "EV·ESS 배터리셀 1위", "color": "#dc2626",
            "hq": "충북 청주시 (오창 플랜트) · 서울 영등포구 (본사)", "purity": "높음",
            "purityNote": "오창 에너지플랜트 + 여의도 본사 리튬이온 배터리(850760) 수출·수입 합산",
            "hsSummary": "850760",
            "regionLabel": "충북 청주시 + 서울 영등포구 · HS 850760 (리튬이온 배터리셀)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 청주시", "hs6": "850760", "hsk10": "8507600000", "label": "오창 에너지플랜트 (배터리셀)"},
                {"sido": "11", "sgg": "서울특별시 영등포구", "hs6": "850760", "hsk10": "8507600000", "label": "여의도 본사 통관 (배터리셀)"},
            ],
        },
        {
            "code": "006400", "key": "sdi", "name": "삼성SDI",
            "role": "각형·원통형·ESS 배터리", "color": "#0d9488",
            "hq": "울산 울주군 (울산공장) · 충남 천안시 (천안공장)", "purity": "매우 높음",
            "purityNote": "울산 울주군(각형·ESS) + 천안시(원통형·소형) 리튬이온 배터리(850760) — 사실상 삼성SDI 단독",
            "hsSummary": "850760",
            "regionLabel": "울산 울주군 + 충남 천안시 · HS 850760 (리튬이온 배터리셀)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 울주군", "hs6": "850760", "hsk10": "8507600000", "label": "울산공장 (각형·ESS 배터리)"},
                {"sido": "44", "sgg": "충청남도 천안시", "hs6": "850760", "hsk10": "8507600000", "label": "천안공장 (원통형 배터리)"},
            ],
        },
        {
            "code": "096770", "key": "skinno", "name": "SK이노베이션",
            "role": "SK온 EV 배터리셀", "color": "#ea580c",
            "hq": "서울 종로구 (SK온 본사) · 충남 서산시 (서산공장)", "purity": "중~높음",
            "purityNote": "종로구(SK온 본사 통관, 해외공장 셀 수입·수출 포함) + 서산공장 리튬이온 배터리(850760)",
            "hsSummary": "850760",
            "regionLabel": "서울 종로구 + 충남 서산시 · HS 850760 (SK온 배터리셀)",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 종로구", "hs6": "850760", "hsk10": "8507600000", "label": "SK온 본사 통관 (종로)"},
                {"sido": "44", "sgg": "충청남도 서산시", "hs6": "850760", "hsk10": "8507600000", "label": "SK온 서산공장 (배터리셀)"},
            ],
        },
    ],
    "battery_cathode": [
        {
            "code": "247540", "key": "ecoprobm", "name": "에코프로비엠",
            "role": "하이니켈 NCM·NCA 양극재", "color": "#0284c7",
            "hq": "충북 청주시 (오창 본사) · 경북 포항시 (포항캠퍼스)", "purity": "중~높음",
            "purityNote": "청주 오창은 에코프로 단독 거점이며, 포항은 에코프로·포스코퓨처엠 양극재(284190) 합산 반영",
            "hsSummary": "284190",
            "regionLabel": "충북 청주시 + 경북 포항시 · HS 284190 (NCM·NCA 양극재)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 청주시", "hs6": "284190", "hsk10": "2841909020", "label": "오창 본사·공장 (양극재)"},
                {"sido": "47", "sgg": "경상북도 포항시", "hs6": "284190", "hsk10": "2841909020", "label": "포항캠퍼스 (양극재)"},
            ],
        },
        {
            "code": "003670", "key": "poscofm", "name": "포스코퓨처엠",
            "role": "하이니켈 NCM 양극재", "color": "#2563eb",
            "hq": "경북 포항시 (포항 양극재 공장)", "purity": "중~높음",
            "purityNote": "포항시 양극재(284190) 수출·수입 (에코프로 포항캠퍼스와 클러스터 공유)",
            "hsSummary": "284190",
            "regionLabel": "경북 포항시 · HS 284190 (NCM·NCA 양극재)",
            "customsSpecs": [
                {"sido": "47", "sgg": "경상북도 포항시", "hs6": "284190", "hsk10": "2841909020", "label": "양극재 (포항)"},
            ],
        },
        {
            "code": "066970", "key": "lnf", "name": "엘앤에프",
            "role": "NCMA 양극재", "color": "#7c3aed",
            "hq": "대구 달서구 (성서·구지 공장)", "purity": "매우 높음",
            "purityNote": "대구 달서구 양극재(284190) 수출·수입은 사실상 100% 엘앤에프 단독 물량",
            "hsSummary": "284190",
            "regionLabel": "대구 달서구 · HS 284190 (NCMA 양극재)",
            "customsSpecs": [
                {"sido": "27", "sgg": "대구광역시 달서구", "hs6": "284190", "hsk10": "2841909020", "label": "NCMA 양극재 (대구 달서구)"},
            ],
        },
        {
            "code": "005070", "key": "cosmoam", "name": "코스모신소재",
            "role": "NCM 양극활물질", "color": "#0d9488",
            "hq": "충북 충주시 (충주 본사·공장)", "purity": "매우 높음",
            "purityNote": "충북 충주시 양극재(284190) 수출은 사실상 100% 코스모신소재 단독 물량",
            "hsSummary": "284190",
            "regionLabel": "충북 충주시 · HS 284190 (NCM 양극활물질)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 충주시", "hs6": "284190", "hsk10": "2841909020", "label": "NCM 양극재 (충주공장)"},
            ],
        },
    ],
    "battery_anode": [
        {
            "code": "003670", "key": "poscofm", "name": "포스코퓨처엠",
            "role": "인조·천연흑연 음극재", "color": "#2563eb",
            "hq": "경북 포항시 (인조흑연 음극재 공장)", "purity": "매우 높음",
            "purityNote": "포항시 인조흑연(380110) + 기타 흑연(380190) 수출은 국내 유일 흑연 음극재 양산사인 포스코퓨처엠 단독 수준",
            "hsSummary": "380110 · 380190",
            "regionLabel": "경북 포항시 · HS 380110(인조흑연 음극재) + 380190(기타 흑연)",
            "customsSpecs": [
                {"sido": "47", "sgg": "경상북도 포항시", "hs6": "380110", "hsk10": "3801101000", "label": "인조흑연 음극재 (포항)"},
                {"sido": "47", "sgg": "경상북도 포항시", "hs6": "380190", "hsk10": "3801900000", "label": "천연·기타 흑연 음극재 (포항)"},
            ],
        },
        {
            "code": "078600", "key": "daejoo", "name": "대주전자재료",
            "role": "실리콘 음극재 (SiOx)", "color": "#7c3aed",
            "hq": "경기 시흥시 (시화공단 본사·공장)", "purity": "중간",
            "purityNote": "시흥시 이산화규소(281122)·특수화학조제품(382499) 수출 — 실리콘 음극재(SiOx) 및 전자재료 출하 프록시",
            "hsSummary": "382499 · 281122",
            "regionLabel": "경기 시흥시 · HS 382499(실리콘산화물·전자소재) + 281122(이산화규소)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 시흥시", "hs6": "382499", "hsk10": "3824999090", "label": "실리콘 음극재·전자소재 (시흥)"},
                {"sido": "41", "sgg": "경기도 시흥시", "hs6": "281122", "hsk10": "2811220000", "label": "이산화규소·SiOx 원료 (시흥)"},
            ],
        },
        {
            "code": "121600", "key": "nano", "name": "나노신소재",
            "role": "음극·양극 CNT 도전재", "color": "#0d9488",
            "hq": "세종특별자치시 (세종 본사·공장)", "purity": "높음",
            "purityNote": "세종시 탄소나노튜브·카본(280300) 수출 — 실리콘 음극재 필수 첨가제인 SWCNT 도전재 출하 프록시",
            "hsSummary": "280300",
            "regionLabel": "세종특별자치시 · HS 280300 (CNT 탄소나노튜브 도전재)",
            "customsSpecs": [
                {"sido": "36", "sgg": "세종특별자치시", "hs6": "280300", "hsk10": "2803009000", "label": "CNT 도전재·탄소소재 (세종)"},
            ],
        },
    ],
    "bio": [
        {
            "code": "207940", "key": "sambalogics", "name": "삼성바이오로직스",
            "role": "글로벌 항체 CDMO", "color": "#7c3aed",
            "hq": "인천 연수구 (송도 바이오캠퍼스)", "purity": "중~높음",
            "purityNote": "송도(인천 연수구) 항체의약품(300215)은 국내 항체 수출의 95%+ 차지 (삼바·셀트리온 클러스터)",
            "hsSummary": "300215",
            "regionLabel": "인천 연수구 (송도) · HS 300215 (항체의약품·CDMO)",
            "customsSpecs": [
                {"sido": "28", "sgg": "인천광역시 연수구", "hs6": "300215", "hsk10": "3002150000", "label": "항체의약품·CDMO (송도)"},
            ],
        },
        {
            "code": "068270", "key": "celltrion", "name": "셀트리온",
            "role": "항체 바이오시밀러", "color": "#2563eb",
            "hq": "인천 연수구 (송도 캠퍼스)", "purity": "중~높음",
            "purityNote": "송도(인천 연수구) 항체시밀러(300215) + 완제의약품(300490) 합산 (삼바와 송도 클러스터 공유)",
            "hsSummary": "300215 · 300490",
            "regionLabel": "인천 연수구 (송도) · HS 300215(항체) + 300490(완제의약품)",
            "customsSpecs": [
                {"sido": "28", "sgg": "인천광역시 연수구", "hs6": "300215", "hsk10": "3002150000", "label": "항체 바이오시밀러 (송도)"},
                {"sido": "28", "sgg": "인천광역시 연수구", "hs6": "300490", "hsk10": "3004909900", "label": "완제의약품 (송도)"},
            ],
        },
        {
            "code": "326030", "key": "skbiopharm", "name": "SK바이오팜",
            "role": "신약(엑스코프리)", "color": "#0d9488",
            "hq": "경기 성남시 (판교 본사)", "purity": "중~높음",
            "purityNote": "성남시 완제의약품(300490) + 원료API(293399) 수출 — SK바이오팜 세노바메이트 수출 추세 반영",
            "hsSummary": "300490 · 293399",
            "regionLabel": "경기 성남시 · HS 300490(완제의약품) + 293399(신약 원료API)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 성남시", "hs6": "300490", "hsk10": "3004909900", "label": "완제의약품 (성남 판교)"},
                {"sido": "41", "sgg": "경기도 성남시", "hs6": "293399", "hsk10": "2933999000", "label": "원료의약품 API (성남)"},
            ],
        },
        {
            "code": "000100", "key": "yuhan", "name": "유한양행",
            "role": "폐암신약·API 수출", "color": "#ea580c",
            "hq": "충북 청주시 (오창공장) · 경기 화성시 (유한화학)", "purity": "중간",
            "purityNote": "오창공장 완제의약품(300490) + 유한화학 화성공장 원료API(293399) 합산",
            "hsSummary": "300490 · 293399",
            "regionLabel": "충북 청주시 + 경기 화성시 · HS 300490(완제) + 293399(API)",
            "customsSpecs": [
                {"sido": "43", "sgg": "충청북도 청주시", "hs6": "300490", "hsk10": "3004909900", "label": "완제의약품 (오창공장)"},
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "293399", "hsk10": "2933999000", "label": "원료의약품 API (유한화학 화성)"},
            ],
        },
    ],
    "aesthetic": [
        {
            "code": "214150", "key": "classys", "name": "클래시스",
            "role": "HIFU·RF 미용의료기기", "color": "#e11d48",
            "hq": "서울 강남구 (역삼 본사·문정)", "purity": "중~높음",
            "purityNote": "강남구 미용·전기기기(854370) 수출 — 슈링크·볼뉴머 등 국내 대표 미용기기 수출 추세 직결",
            "hsSummary": "854370",
            "regionLabel": "서울 강남구 · HS 854370 (HIFU·RF 미용의료기기)",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 강남구", "hs6": "854370", "hsk10": "8543702020", "label": "미용의료기기 (서울 강남구)"},
            ],
        },
        {
            "code": "214450", "key": "pharmaresearch", "name": "파마리서치",
            "role": "리쥬란·스킨부스터", "color": "#7c3aed",
            "hq": "강원 강릉시 (강릉 본사·공장)", "purity": "매우 높음",
            "purityNote": "강릉시 화장품·스킨부스터(330499) + 의약품(300490) 수출 — 사실상 파마리서치 강릉공장 단독",
            "hsSummary": "330499 · 300490",
            "regionLabel": "강원 강릉시 · HS 330499(리쥬란·코스메틱) + 300490(의약품)",
            "customsSpecs": [
                {"sido": "51", "sgg": "강원특별자치도 강릉시", "hs6": "330499", "hsk10": "3304991000", "label": "리쥬란·스킨부스터 (강릉)"},
                {"sido": "51", "sgg": "강원특별자치도 강릉시", "hs6": "300490", "hsk10": "3004909900", "label": "의약품·콘쥬란 (강릉)"},
            ],
        },
        {
            "code": "145020", "key": "hugel", "name": "휴젤",
            "role": "보툴리눔 톡신·필러", "color": "#2563eb",
            "hq": "강원 춘천시 (거두공장·본사)", "purity": "매우 높음",
            "purityNote": "춘천시 보툴리눔 톡신(300249) + 필러·코스메틱(330499) — 사실상 휴젤 춘천공장 단독 프록시",
            "hsSummary": "300249 · 330499",
            "regionLabel": "강원 춘천시 · HS 300249(보툴리눔 톡신) + 330499(필러·뷰티)",
            "customsSpecs": [
                {"sido": "51", "sgg": "강원특별자치도 춘천시", "hs6": "300249", "hsk10": "3002491000", "label": "보툴리눔 톡신 (춘천 거두공장)"},
                {"sido": "51", "sgg": "강원특별자치도 춘천시", "hs6": "330499", "hsk10": "3304991000", "label": "필러·더마코스메틱 (춘천)"},
            ],
        },
        {
            "code": "145720", "key": "dentium", "name": "덴티움",
            "role": "치과용 임플란트", "color": "#0d9488",
            "hq": "경기 수원시 (광교 본사·공장)", "purity": "매우 높음",
            "purityNote": "수원시 치과용 임플란트(902129) 수출은 사실상 덴티움 단독 (참고: 강서구는 오스템임플란트)",
            "hsSummary": "902129",
            "regionLabel": "경기 수원시 · HS 902129 (치과용 임플란트)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 수원시", "hs6": "902129", "hsk10": "9021290000", "label": "치과용 임플란트 (수원 광교)"},
            ],
        },
        {
            "code": "069620", "key": "daewoong", "name": "대웅제약",
            "role": "나보타(북미 톡신)", "color": "#ea580c",
            "hq": "경기 화성시 (향남 나보타 공장)", "purity": "높음",
            "purityNote": "화성시 향남 보툴리눔 톡신(300249) 수출 — 대웅제약 나보타 북미·글로벌 직수출 핵심 지표",
            "hsSummary": "300249",
            "regionLabel": "경기 화성시 · HS 300249 (보툴리눔 톡신 · 나보타)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "300249", "hsk10": "3002491000", "label": "보툴리눔 톡신 나보타 (화성 향남)"},
            ],
        },
    ],
    "shipbuilding_yard": [
        {
            "code": "009540", "key": "hdksoe", "name": "HD한국조선해양",
            "role": "조선 중간지주 (울산+영암)", "color": "#0369a1",
            "hq": "울산 동구 (현대중공업) · 전남 영암군 (현대삼호)", "purity": "매우 높음",
            "purityNote": "울산 동구 + 전남 영암군 LNG·유조선(890120) · 컨테이너선(890190) 인도 합산 — HD현대 조선그룹 전체 인도 직결",
            "hsSummary": "890120 · 890190",
            "regionLabel": "울산 동구 + 전남 영암군 · HS 890120(LNG·유조선) + 890190(컨테이너·화물선)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 동구", "hs6": "890120", "hsk10": "8901200000", "label": "울산 조선소 LNG·유조선"},
                {"sido": "31", "sgg": "울산광역시 동구", "hs6": "890190", "hsk10": "8901902000", "label": "울산 조선소 컨테이너·화물선"},
                {"sido": "46", "sgg": "전라남도 영암군", "hs6": "890120", "hsk10": "8901200000", "label": "영암 현대삼호 LNG·유조선"},
                {"sido": "46", "sgg": "전라남도 영암군", "hs6": "890190", "hsk10": "8901902000", "label": "영암 현대삼호 컨테이너·화물선"},
            ],
        },
        {
            "code": "329180", "key": "hdhhi", "name": "HD현대중공업",
            "role": "LNG선·특수선·컨테이너선", "color": "#2563eb",
            "hq": "울산 동구 (울산 조선소)", "purity": "매우 높음",
            "purityNote": "울산 동구 LNG·유조선(890120) + 컨테이너·화물선(890190) — 사실상 100% HD현대중공업 선박 인도",
            "hsSummary": "890120 · 890190",
            "regionLabel": "울산 동구 · HS 890120(LNG·유조선) + 890190(컨테이너·화물선)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 동구", "hs6": "890120", "hsk10": "8901200000", "label": "LNG·유조선 (울산 동구)"},
                {"sido": "31", "sgg": "울산광역시 동구", "hs6": "890190", "hsk10": "8901902000", "label": "컨테이너·화물선 (울산 동구)"},
            ],
        },
        {
            "code": "042660", "key": "hanwhaocean", "name": "한화오션",
            "role": "LNG선·잠수함·함정", "color": "#ea580c",
            "hq": "경남 거제시 (옥포조선소)", "purity": "중~높음",
            "purityNote": "거제시 LNG·유조선(890120) + 컨테이너·화물선(890190) — 한화오션·삼성중공업 거제 클러스터 합산",
            "hsSummary": "890120 · 890190",
            "regionLabel": "경남 거제시 · HS 890120(LNG·유조선) + 890190(컨테이너·화물선)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 거제시", "hs6": "890120", "hsk10": "8901200000", "label": "LNG·유조선 (거제시 합산)"},
                {"sido": "48", "sgg": "경상남도 거제시", "hs6": "890190", "hsk10": "8901902000", "label": "컨테이너·화물선 (거제시 합산)"},
            ],
        },
        {
            "code": "010140", "key": "shi", "name": "삼성중공업",
            "role": "FLNG·LNG선", "color": "#0d9488",
            "hq": "경남 거제시 (거제조선소)", "purity": "중~높음",
            "purityNote": "거제시 선박 인도(890120·890190)는 삼성중공업·한화오션 합산 — 하단 DART 수주공시와 병행 권장",
            "hsSummary": "890120 · 890190",
            "regionLabel": "경남 거제시 · HS 890120(LNG·유조선) + 890190(컨테이너·화물선)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 거제시", "hs6": "890120", "hsk10": "8901200000", "label": "LNG·유조선 (거제시 합산)"},
                {"sido": "48", "sgg": "경상남도 거제시", "hs6": "890190", "hsk10": "8901902000", "label": "컨테이너·화물선 (거제시 합산)"},
            ],
        },
    ],
    "shipbuilding_engine": [
        {
            "code": "071970", "key": "hdmarineeng", "name": "HD현대마린엔진",
            "role": "선박용 저속엔진·부품", "color": "#dc2626",
            "hq": "경남 창원시 성산구 (창원 엔진공장)", "purity": "중~높음",
            "purityNote": "창원시 선박용 추진엔진(840810) 수출은 HD현대마린엔진·한화엔진 창원 클러스터 합산 — 하단 OpenDART 엔진 수주공시 병행 필수",
            "hsSummary": "840810",
            "regionLabel": "경남 창원시 · HS 840810 (선박용 저속 추진엔진)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "840810", "hsk10": "8408102000", "label": "선박용 추진엔진 (창원 클러스터)"},
            ],
        },
        {
            "code": "082740", "key": "hanwhaeng", "name": "한화엔진",
            "role": "선박용 저속엔진", "color": "#7c3aed",
            "hq": "경남 창원시 (창원 엔진공장)", "purity": "중~높음",
            "purityNote": "창원시 선박용 추진엔진(840810) 수출 — 한화엔진·HD현대마린엔진 창원 클러스터 합산 · 건당 단가 상승 추세 직결",
            "hsSummary": "840810",
            "regionLabel": "경남 창원시 · HS 840810 (선박용 저속 추진엔진)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "840810", "hsk10": "8408102000", "label": "선박용 추진엔진 (창원 클러스터)"},
            ],
        },
        {
            "code": "329180", "key": "hdhhi", "name": "HD현대중공업",
            "role": "엔진기계사업부 글로벌 1위", "color": "#2563eb",
            "hq": "울산 동구 (울산 엔진기계공장)", "purity": "매우 높음",
            "purityNote": "울산 동구 선박용 추진엔진(840810) 수출은 사실상 100% HD현대중공업 엔진기계사업부 단독 물량",
            "hsSummary": "840810",
            "regionLabel": "울산 동구 · HS 840810 (선박용 추진엔진 · 글로벌 1위)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 동구", "hs6": "840810", "hsk10": "8408102000", "label": "선박용 추진엔진 (울산 동구 단독)"},
            ],
        },
    ],
    "defense": [
        {
            "code": "012450", "key": "hanwhaaero", "name": "한화에어로스페이스",
            "role": "K9 자주포·천무·항공엔진", "color": "#15803d",
            "hq": "경남 창원시 (창원 사업장)", "purity": "매우 높음",
            "purityNote": "창원시 K9 자주포(930110) + 천무 로켓발사기(930120) + 항공엔진부품(880730) — 사실상 단독 프록시",
            "hsSummary": "930110 · 930120 · 880730",
            "regionLabel": "경남 창원시 · HS 930110(K9 자주포) + 930120(천무) + 880730(항공엔진)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "930110", "hsk10": "9301101000", "label": "K9 자주포·화포 (창원)"},
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "930120", "hsk10": "9301200000", "label": "천무 다연장로켓 (창원)"},
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "880730", "hsk10": "8807301000", "label": "항공기·엔진 부분품 (창원)"},
            ],
        },
        {
            "code": "064350", "key": "rotem", "name": "현대로템",
            "role": "K2 전차·장갑차", "color": "#0d9488",
            "hq": "경남 창원시 (창원공장)", "purity": "매우 높음",
            "purityNote": "창원시 전차·장갑차(871000) 수출·수입(변속기 등)은 사실상 100% 현대로템 K2 전차 인도 물량",
            "hsSummary": "871000",
            "regionLabel": "경남 창원시 · HS 871000 (K2 전차·장갑차)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 창원시", "hs6": "871000", "hsk10": "8710001000", "label": "K2 전차·장갑차 (창원)"},
            ],
        },
        {
            "code": "079550", "key": "lignex1", "name": "LIG넥스원",
            "role": "천궁-II·유도무기", "color": "#2563eb",
            "hq": "경기 용인시 (용인하우스 본사)", "purity": "매우 높음",
            "purityNote": "용인시 유도무기·미사일(930690) 수출은 사실상 100% LIG넥스원 천궁-II·유도무기 인도 물량",
            "hsSummary": "930690",
            "regionLabel": "경기 용인시 · HS 930690 (천궁-II · 유도무기)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 용인시", "hs6": "930690", "hsk10": "9306900000", "label": "천궁-II·유도무기 (용인)"},
            ],
        },
        {
            "code": "047810", "key": "kai", "name": "한국항공우주",
            "role": "FA-50·KF-21·기체부품", "color": "#7c3aed",
            "hq": "경남 사천시 (사천 본사·공장)", "purity": "매우 높음",
            "purityNote": "사천시 항공기 기체·부분품(880730) 수출·수입은 사실상 100% 한국항공우주(KAI) 단독",
            "hsSummary": "880730",
            "regionLabel": "경남 사천시 · HS 880730 (FA-50·기체 부분품)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 사천시", "hs6": "880730", "hsk10": "8807301000", "label": "항공기 기체·부분품 (사천)"},
            ],
        },
        {
            "code": "103140", "key": "poongsan", "name": "풍산",
            "role": "155mm 포탄·탄약", "color": "#b45309",
            "hq": "부산 해운대구 (부산사업장) · 경북 경주시 (안강사업장)", "purity": "매우 높음",
            "purityNote": "부산 반여 + 경주 안강 탄약(930630·930621) 수출 합산 — 사실상 100% 풍산 대구경·소구경 탄약",
            "hsSummary": "930630 · 930621",
            "regionLabel": "부산 해운대구 + 경북 경주시 · HS 930630(포탄·탄약) + 930621",
            "customsSpecs": [
                {"sido": "26", "sgg": "부산광역시 해운대구", "hs6": "930630", "hsk10": "9306300000", "label": "탄약·포탄 (부산사업장)"},
                {"sido": "47", "sgg": "경상북도 경주시", "hs6": "930630", "hsk10": "9306300000", "label": "대구경 포탄 (안강사업장)"},
                {"sido": "47", "sgg": "경상북도 경주시", "hs6": "930621", "hsk10": "9306210000", "label": "소구경 탄약 (안강사업장)"},
            ],
        },
    ],
    "auto_car": [
        {
            "code": "005380", "key": "hyundai", "name": "현대차",
            "role": "HEV·EV 글로벌 완성차", "color": "#1e3a8a",
            "hq": "울산 북구 (울산 1~5공장)", "purity": "매우 높음",
            "purityNote": "울산 북구 하이브리드(870340) + 전기차(870380) 수출 — 사실상 100% 현대차 울산공장 직수출",
            "hsSummary": "870340 · 870380",
            "regionLabel": "울산 북구 · HS 870340(하이브리드 HEV) + 870380(전기차 BEV)",
            "customsSpecs": [
                {"sido": "31", "sgg": "울산광역시 북구", "hs6": "870340", "hsk10": "8703401000", "label": "하이브리드 승용차 HEV (울산)"},
                {"sido": "31", "sgg": "울산광역시 북구", "hs6": "870380", "hsk10": "8703801000", "label": "순수 전기차 BEV (울산)"},
            ],
        },
        {
            "code": "000270", "key": "kia", "name": "기아",
            "role": "고수익 RV·HEV 완성차", "color": "#dc2626",
            "hq": "경기 화성·광명 · 광주 서구 (오토랜드)", "purity": "매우 높음",
            "purityNote": "오토랜드 화성·광명·광주 3대 공장 하이브리드(870340) + 전기차(870380) 수출 합산 — 기아 단독",
            "hsSummary": "870340 · 870380",
            "regionLabel": "경기 화성·광명 + 광주 서구 · HS 870340(HEV) + 870380(EV)",
            "customsSpecs": [
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "870340", "hsk10": "8703401000", "label": "오토랜드 화성 (HEV)"},
                {"sido": "41", "sgg": "경기도 화성시", "hs6": "870380", "hsk10": "8703801000", "label": "오토랜드 화성 (EV)"},
                {"sido": "41", "sgg": "경기도 광명시", "hs6": "870340", "hsk10": "8703401000", "label": "오토랜드 광명 (HEV)"},
                {"sido": "41", "sgg": "경기도 광명시", "hs6": "870380", "hsk10": "8703801000", "label": "오토랜드 광명 (EV)"},
                {"sido": "29", "sgg": "광주광역시 서구", "hs6": "870340", "hsk10": "8703401000", "label": "오토랜드 광주 (HEV)"},
                {"sido": "29", "sgg": "광주광역시 서구", "hs6": "870380", "hsk10": "8703801000", "label": "오토랜드 광주 (EV)"},
            ],
        },
        {
            "code": "012330", "key": "mobis", "name": "현대모비스",
            "role": "전동화·모듈 부품", "color": "#2563eb",
            "hq": "서울 강남구 (본사) · 충북 진천군 (전장) · 울산 북구", "purity": "높음",
            "purityNote": "강남 본사 + 진천 전장공장 + 울산 모듈 자동차부품(870899) 수출·수입 합산",
            "hsSummary": "870899",
            "regionLabel": "서울 강남구 + 충북 진천군 + 울산 북구 · HS 870899",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 강남구", "hs6": "870899", "hsk10": "8708999000", "label": "전동화·모듈 부품 (강남 본사)"},
                {"sido": "43", "sgg": "충청북도 진천군", "hs6": "870899", "hsk10": "8708999000", "label": "전장 부품 (진천공장)"},
                {"sido": "31", "sgg": "울산광역시 북구", "hs6": "870899", "hsk10": "8708999000", "label": "모듈·핵심부품 (울산)"},
            ],
        },
    ],
    "auto_tire": [
        {
            "code": "161390", "key": "hankook", "name": "한국타이어앤테크놀로지",
            "role": "글로벌 고인치·EV 타이어", "color": "#ea580c",
            "hq": "서울 강남구 (수출통관) · 경기 성남시 (판교 본사)", "purity": "매우 높음",
            "purityNote": "강남구 승용(401110)·상용(401120) 타이어 수출 — 사실상 100% 한국타이어 글로벌 직수출 물량",
            "hsSummary": "401110 · 401120",
            "regionLabel": "서울 강남구 + 경기 성남시 · HS 401110(승용 PCR) + 401120(상용 TBR)",
            "customsSpecs": [
                {"sido": "11", "sgg": "서울특별시 강남구", "hs6": "401110", "hsk10": "4011101000", "label": "승용차 타이어 PCR (강남 통관)"},
                {"sido": "11", "sgg": "서울특별시 강남구", "hs6": "401120", "hsk10": "4011200000", "label": "버스·화물차 타이어 TBR (강남)"},
                {"sido": "41", "sgg": "경기도 성남시", "hs6": "401110", "hsk10": "4011101000", "label": "승용차 타이어 PCR (판교 본사)"},
            ],
        },
        {
            "code": "073240", "key": "kumho", "name": "금호타이어",
            "role": "북미·유럽 RE/OE 타이어", "color": "#dc2626",
            "hq": "광주 광산구 (광주공장·본사)", "purity": "매우 높음",
            "purityNote": "광주 광산구 승용(401110)·상용(401120) 타이어 수출은 사실상 100% 금호타이어 단독 물량",
            "hsSummary": "401110 · 401120",
            "regionLabel": "광주 광산구 · HS 401110(승용 PCR) + 401120(상용 TBR)",
            "customsSpecs": [
                {"sido": "29", "sgg": "광주광역시 광산구", "hs6": "401110", "hsk10": "4011101000", "label": "승용차 타이어 PCR (광주 광산구)"},
                {"sido": "29", "sgg": "광주광역시 광산구", "hs6": "401120", "hsk10": "4011200000", "label": "버스·화물차 타이어 TBR (광주)"},
            ],
        },
        {
            "code": "002350", "key": "nexen", "name": "넥센타이어",
            "role": "유럽·북미 고인치 타이어", "color": "#7c3aed",
            "hq": "경남 양산시 (양산 본사·공장)", "purity": "매우 높음",
            "purityNote": "경남 양산시 승용(401110)·상용(401120) 타이어 수출은 사실상 100% 넥센타이어 단독 물량",
            "hsSummary": "401110 · 401120",
            "regionLabel": "경남 양산시 · HS 401110(승용 PCR) + 401120(상용 TBR)",
            "customsSpecs": [
                {"sido": "48", "sgg": "경상남도 양산시", "hs6": "401110", "hsk10": "4011101000", "label": "승용차 타이어 PCR (경남 양산시)"},
                {"sido": "48", "sgg": "경상남도 양산시", "hs6": "401120", "hsk10": "4011200000", "label": "버스·화물차 타이어 TBR (양산)"},
            ],
        },
    ],
}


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
    """관세청 시군구별 품목별 수출입실적 1년치 -> {sggNm: {ym: [expUsdK, expCnt, impUsdK, impCnt]}}."""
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


def collect_sector_trade_companies(full_refresh=False):
    raw_key = _load_env_key("DATA_GO_KR_API_KEY")
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 없어 업종별 주요 기업 시군구 수출입 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    # spec_cache: "sido|sgg|hs6" -> {ym: [expUsdK, expCnt, impUsdK, impCnt]}
    spec_cache = {}
    if not full_refresh and isinstance(existing.get("_specCache"), dict):
        spec_cache = {k: dict(v) for k, v in existing["_specCache"].items() if isinstance(v, dict)}

    # 전체 고유 spec 및 (sido, hs6) 조합 추출
    all_specs = []
    for sec_key, clist in SECTOR_COMPANIES.items():
        for c in clist:
            for sp in c["customsSpecs"]:
                all_specs.append((sp["sido"], sp["sgg"], sp["hs6"]))
    unique_specs = sorted(set(all_specs))

    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        have_enough = all(
            sum(1 for ym in (spec_cache.get(f"{s}|{sgg}|{h}") or {}) if ym.startswith(f"{y}-")) >= 6
            for (s, sgg, h) in unique_specs[:12]  # 대표 spec 캐시 존재 확인
        )
        # 캐시에 없는 신규 spec이 하나라도 있으면 해당 연도도 조회
        any_missing = any(
            not any(ym.startswith(f"{y}-") for ym in (spec_cache.get(f"{s}|{sgg}|{h}") or {}))
            for (s, sgg, h) in unique_specs
        )
        if full_refresh or y >= min_refresh_year or not have_enough or (any_missing and not spec_cache):
            years_to_fetch.append(y)

    # 개별 (sido, hs6, year) 단위 누락분도 보완 (신규 종목 추가 시 전체 재조회 없이 누락 쌍만 조회)
    tasks_set = set()
    for (s, sgg, h) in unique_specs:
        skey = f"{s}|{sgg}|{h}"
        ym_dict = spec_cache.get(skey) or {}
        for y in range(START_YEAR, cur_year + 1):
            if y in years_to_fetch:
                tasks_set.add((s, h, y))
            elif not ym_dict:
                tasks_set.add((s, h, y))
    tasks = sorted(tasks_set)

    if tasks:
        print(f"관세청 9대 섹터 주요 기업 시군구별 수출입 수집 시작 (조회 작업 {len(tasks)}건)...")
        raw_res = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=10) as ex:
            futs = {ex.submit(_fetch_sido_hs_year, encoded_key, s, h, y): (s, h, y) for (s, h, y) in tasks}
            done_cnt = 0
            for fut in concurrent.futures.as_completed(futs):
                s, h, y = futs[fut]
                done_cnt += 1
                try:
                    raw_res[(s, h, y)] = fut.result()
                except Exception as e:
                    print(f"  [경고] 시군구({s}/{h}/{y}) 실패: {e}")
        print(f"  - 관세청 시군구 API {done_cnt}건 조회 완료")

        # spec_cache 갱신 (조회된 연도의 해당 spec 데이터만 정확히 반영)
        for (s, sgg, h) in unique_specs:
            skey = f"{s}|{sgg}|{h}"
            dst = spec_cache.setdefault(skey, {})
            for y in range(START_YEAR, cur_year + 1):
                if (s, h, y) not in raw_res:
                    continue
                # 기존 해당 연도 데이터 초기화 후 갱신
                for old_ym in [k for k in list(dst.keys()) if k.startswith(f"{y}-")]:
                    del dst[old_ym]
                sgg_data = (raw_res.get((s, h, y)) or {}).get(sgg) or {}
                for ym, vals in sgg_data.items():
                    dst[ym] = [round(vals[0], 1), int(vals[1]), round(vals[2], 1), int(vals[3])]

    # 41개 기업 네이버 월봉 종가 병렬 수집
    all_codes = sorted({c["code"] for clist in SECTOR_COMPANIES.values() for c in clist})
    print(f"  - 9대 섹터 대표기업 {len(all_codes)}종목 네이버 월봉 주가 병렬 수집 중...")
    price_maps = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=12) as ex:
        futs = {cd: ex.submit(_fetch_naver_monthly, cd) for cd in all_codes}
        for cd, f in futs.items():
            price_maps[cd] = f.result() or {}

    # 섹터별·기업별 시계열 및 요약 조립
    sectors_out = {}
    latest_yms = []
    total_companies = 0

    for sec_key, clist in SECTOR_COMPANIES.items():
        sec_order = []
        sec_comps = {}

        for c in clist:
            ck = c["key"]
            sec_order.append(ck)
            total_companies += 1

            ym_map = {}
            for sp in c["customsSpecs"]:
                skey = f"{sp['sido']}|{sp['sgg']}|{sp['hs6']}"
                for ym, vals in (spec_cache.get(skey) or {}).items():
                    rec = ym_map.setdefault(ym, [0.0, 0, 0.0, 0])
                    rec[0] += vals[0]
                    rec[1] += vals[1]
                    rec[2] += vals[2]
                    rec[3] += vals[3]

            pmap = price_maps.get(c["code"]) or {}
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
                    i3_c = sum(r["impCnt"] for r in w3)
                    row["exp3mM"] = round(e3_k / 1000.0, 2)
                    row["exp3mCnt"] = int(e3_c)
                    row["exp3mAspK"] = round(e3_k / e3_c, 1) if e3_c > 0 else None
                    row["imp3mM"] = round(i3_k / 1000.0, 2)
                    row["imp3mCnt"] = int(i3_c)
                else:
                    row["exp3mM"] = row["exp3mCnt"] = row["exp3mAspK"] = row["imp3mM"] = row["imp3mCnt"] = None

            for row in reg_series:
                ym = row["ym"]
                y, m = int(ym[:4]), int(ym[5:7])
                yoy = by_ym.get(f"{y - 1:04d}-{m:02d}")
                row["exp3mYoY"] = _pct_chg(row["exp3mM"], yoy["exp3mM"] if yoy else None)
                row["imp3mYoY"] = _pct_chg(row["imp3mM"], yoy["imp3mM"] if yoy else None)
                row["exp3mAspYoY"] = _pct_chg(row["exp3mAspK"], yoy["exp3mAspK"] if yoy else None)

            # 관세청 확정월 기준 연도별 합계 (최근 확정 데이터가 있는 최대 3개년)
            avail_years = sorted({int(r["ym"][:4]) for r in reg_series})
            target_years = avail_years[-3:] if len(avail_years) >= 3 else avail_years
            yearly_reg = []
            for yr in target_years:
                yr_rows = [r for r in reg_series if r["ym"].startswith(f"{yr}-")]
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

            lt_reg = reg_series[-1] if reg_series else {}
            last_customs_ym = lt_reg.get("ym") or ""
            if last_customs_ym:
                latest_yms.append(last_customs_ym)

            # 관세청 미발표 최신 진행월(예: 2026-12) 월봉 주가 선행 연장
            extra_price_yms = sorted(ym for ym in pmap.keys() if last_customs_ym and ym > last_customs_ym and pmap.get(ym))
            for eym in extra_price_yms:
                reg_series.append({
                    "ym": eym,
                    "pendingCustoms": True,
                    "expUsdK": None, "expM": None, "expCnt": None, "expAspK": None,
                    "impUsdK": None, "impM": None, "impCnt": None, "impAspK": None,
                    "exp3mM": None, "exp3mCnt": None, "exp3mAspK": None, "imp3mM": None, "imp3mCnt": None,
                    "exp3mYoY": None, "imp3mYoY": None, "exp3mAspYoY": None,
                    "close": pmap.get(eym),
                })

            # HS × 공장(시군구)별 세부 연도 분해
            hs_breakdown = []
            for sp in c["customsSpecs"]:
                skey = f"{sp['sido']}|{sp['sgg']}|{sp['hs6']}"
                s_ym_map = spec_cache.get(skey) or {}
                by_yr_hs = {}
                for yr in target_years:
                    yr_vals = [v for ym, v in s_ym_map.items() if ym.startswith(f"{yr}-")]
                    if yr_vals:
                        e_k = sum(v[0] for v in yr_vals)
                        e_c = sum(v[1] for v in yr_vals)
                        i_k = sum(v[2] for v in yr_vals)
                        by_yr_hs[str(yr)] = {
                            "months": len(yr_vals),
                            "expM": round(e_k / 1000.0, 2),
                            "expCnt": int(e_c),
                            "expAspK": round(e_k / e_c, 1) if e_c > 0 else None,
                            "impM": round(i_k / 1000.0, 2),
                        }
                hs_breakdown.append({
                    "hs6": sp["hs6"],
                    "hsk10": sp.get("hsk10") or "",
                    "label": sp.get("label") or "",
                    "sgg": sp["sgg"],
                    "byYear": by_yr_hs,
                })

            latest_price_ym = sorted(pmap.keys())[-1] if pmap else ""
            latest_price = pmap.get(latest_price_ym) if latest_price_ym else None

            sec_comps[ck] = {
                "code": c["code"],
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
                "regionalYears": target_years,
                "regionalLatest": {
                    "ym": last_customs_ym,
                    "expM": lt_reg.get("expM"),
                    "impM": lt_reg.get("impM"),
                    "exp3mM": lt_reg.get("exp3mM"),
                    "exp3mYoY": lt_reg.get("exp3mYoY"),
                    "exp3mAspK": lt_reg.get("exp3mAspK"),
                    "exp3mAspYoY": lt_reg.get("exp3mAspYoY"),
                    "imp3mM": lt_reg.get("imp3mM"),
                    "imp3mYoY": lt_reg.get("imp3mYoY"),
                    "close": lt_reg.get("close"),
                    "latestPrice": latest_price,
                    "latestPriceYm": latest_price_ym,
                },
                "regionalYearly": yearly_reg,
                "regionalSeries": reg_series,
            }

        sectors_out[sec_key] = {
            "order": sec_order,
            "companies": sec_comps,
        }

    latest_ym = max(latest_yms) if latest_yms else ""
    sig_payload = [
        (sk, ck, c["regionalLatest"].get("ym"), c["regionalLatest"].get("exp3mM"), c["regionalLatest"].get("exp3mAspK"))
        for sk, sobj in sectors_out.items()
        for ck, c in sobj["companies"].items()
    ]
    data_sig = hashlib.sha256(json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "latestYm": latest_ym,
        "companyCount": total_companies,
        "sectors": sectors_out,
        "_specCache": spec_cache,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(f"★ 저장 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, {len(sectors_out)}섹터 · {total_companies}개사, 최신월: {latest_ym})")
    for sk, sobj in sectors_out.items():
        top_txt = " | ".join(
            f"{sobj['companies'][ck]['name']} 3M수출 ${sobj['companies'][ck]['regionalLatest'].get('exp3mM')}M({sobj['companies'][ck]['regionalLatest'].get('exp3mYoY')}%) 단가 ${sobj['companies'][ck]['regionalLatest'].get('exp3mAspK')}k"
            for ck in sobj["order"][:2]
        )
        print(f"   · [{sk:12s}] {top_txt}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_sector_trade_companies(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
