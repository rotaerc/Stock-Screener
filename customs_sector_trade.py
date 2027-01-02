# -*- coding: utf-8 -*-
"""
국내 9대 핵심 수출 섹터 관세청 수출입·단가·P×Q 사이클 + 반도체 전공정 장비·소재 수입 수집기
====================================================================================================
1. 반도체 매크로 사이클 보강 (semiconCapex):
   - HS 848620 (반도체 전공정 장비: 노광·식각·증착) 수입/수출 -> 국내 팹 CapEx 증설 선행지표
   - HS 3818001000 (실리콘 웨이퍼) · HS 3707901010 (반도체용 포토레지스트) 수입 -> 팹 가동률 선행지표
2. 9대 핵심 수출 주도 섹터 (2020-01 ~ 최신월, 바이오 vs 미용의료기기 분리):
   - power       (⚡ 전력기기·전선): 초고압변압기(850423) · 초고압케이블(854460) + DART 수주공시
   - cosmetics   (💄 화장품·K-뷰티): 기초스킨케어(330499) · 색조 립/아이(330410·330420)
   - kfood       (🍜 K-푸드·라면):   라면(190230) · 소스/조미료(210390)
   - battery     (🔋 2차전지·양극재): 양극재 NCM(284190) · 리튬이온 배터리셀(850760)
   - bio         (🧬 바이오·CDMO):   항체의약품/면역물품(300215) · 완제의약품(300490)
   - aesthetic   (✨ 미용의료기기):   미용기기(8543702020) · 보툴리눔 톡신(3002491000) · 치과임플란트(902129)
   - shipbuilding(🚢 조선·선박엔진):  LNG/유조선(890120, 3M/12M) · 선박엔진(840810) + DART 수주공시
   - defense     (🛡️ 방산·K-방산):   전차(871000)·자주포/로켓(9301)·유도무기(930690) · 항공부품(8807301000) + DART 수주공시
   - auto        (🚗 자동차·타이어):  하이브리드(870340) vs 전기차(870380) 비중 · 타이어(401110)
3. 관세청 미발표 최신 진행월(예: 2026-12) 네이버 월봉 주가 선행 연장 + 종목 밸류에이션·OP리비전 결합.

사용법:
    python customs_sector_trade.py              # 수집 + index.html 재빌드
    python customs_sector_trade.py --no-build   # 수집만 (JSON 저장)
    python customs_sector_trade.py --full       # 2020년부터 관세청 전 기간 재수집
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
OUT_JSON = os.path.join(HERE, "customs_sector_trade.json")
KST = timezone(timedelta(hours=9))

API_URL = "https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList"
DART_LIST_URL = "https://opendart.fss.or.kr/api/list.json"
DART_DOC_URL = "https://opendart.fss.or.kr/api/document.xml"
START_YEAR = 2020

# 고유하게 조회할 관세청 Itemtrade HS prefix 목록
# (item_filter가 None이면 prefix 하위 전체 합산, 문자열 리스트면 해당 10자리 코드만 합산)
HS_ITEMS = {
    # 반도체 장비·소재 수입 (매크로 사이클 보강)
    "semi_eq":      {"prefix": "848620", "codes": None, "label": "반도체 전공정 장비(노광·식각·증착)"},
    "semi_wafer":   {"prefix": "381800", "codes": ["3818001000", "3818002090"], "label": "실리콘 웨이퍼"},
    "semi_pr":      {"prefix": "370790", "codes": ["3707901010"], "label": "반도체용 포토레지스트"},
    # 1. 전력기기
    "pwr_xfmr":     {"prefix": "850423", "codes": None, "label": "초고압 대용량 변압기"},
    "pwr_cable":    {"prefix": "854460", "codes": None, "label": "초고압 전력케이블·전선"},
    # 2. 화장품
    "cos_skin":     {"prefix": "330499", "codes": None, "label": "기초화장품·스킨케어"},
    "cos_lip":      {"prefix": "330410", "codes": None, "label": "립 메이크업"},
    "cos_eye":      {"prefix": "330420", "codes": None, "label": "아이 메이크업"},
    # 3. K-푸드
    "food_ramen":   {"prefix": "190230", "codes": None, "label": "라면(면류)"},
    "food_sauce":   {"prefix": "210390", "codes": None, "label": "소스·혼합조미료"},
    # 4. 2차전지 (배터리셀 · 양극재 · 음극재 분리)
    "bat_cathode":   {"prefix": "284190", "codes": None, "label": "양극재(NCM·NCA 산화금속염)"},
    "bat_cell":      {"prefix": "850760", "codes": None, "label": "리튬이온 배터리 셀(EV·ESS)"},
    "bat_cell_part": {"prefix": "850790", "codes": None, "label": "배터리 부분품·분리막"},
    "bat_anode_bat": {"prefix": "380110", "codes": ["3801101000"], "label": "이차전지용 인조흑연 음극재"},
    "bat_anode_etc": {"prefix": "380190", "codes": None, "label": "기타·천연흑연 음극재"},
    # 5. 바이오·CDMO
    "bio_mab":      {"prefix": "300215", "codes": None, "label": "항체의약품·면역물품(CDMO/시밀러)"},
    "bio_drug":     {"prefix": "300490", "codes": None, "label": "완제의약품(기타)"},
    # 6. 미용의료기기·에스테틱
    "aes_dev":      {"prefix": "854370", "codes": ["8543702020"], "label": "미용기기(RF·HIFU·홈뷰티)"},
    "aes_toxin":    {"prefix": "300249", "codes": ["3002491000"], "label": "보툴리눔 톡신·독소"},
    "aes_implant":  {"prefix": "902129", "codes": None, "label": "치과용 임플란트"},
    # 7. 조선·선박엔진 (조선 vs 선박엔진 분리)
    "ship_lng":     {"prefix": "890120", "codes": None, "label": "LNG·유조선"},
    "ship_cargo":   {"prefix": "890190", "codes": None, "label": "컨테이너선·화물선"},
    "ship_eng":     {"prefix": "840810", "codes": None, "label": "선박용 추진엔진"},
    # 8. 방산
    "def_tank":     {"prefix": "871000", "codes": None, "label": "전차·장갑차(K2 등)"},
    "def_arty":     {"prefix": "9301",   "codes": ["9301101000", "9301200000"], "label": "자주포(K9)·로켓발사기(천무)"},
    "def_ammo":     {"prefix": "930690", "codes": None, "label": "탄약·유도무기"},
    "def_aero":     {"prefix": "8807",   "codes": ["8807301000"], "label": "항공기 부분품"},
    # 9. 자동차·타이어 (완성차 vs 타이어 분리)
    "auto_hev":      {"prefix": "870340", "codes": None, "label": "하이브리드 승용차(HEV)"},
    "auto_ev":       {"prefix": "870380", "codes": ["8703801000"], "label": "순수 전기차(BEV)"},
    "auto_tire":     {"prefix": "401110", "codes": None, "label": "승용차 타이어(PCR)"},
    "auto_tire_tbr": {"prefix": "401120", "codes": None, "label": "버스·화물차 타이어(TBR)"},
}

SECTORS = [
    {
        "key": "power",
        "icon": "⚡",
        "name": "전력기기·전선",
        "short": "전력기기",
        "color": "#ea580c",
        "useSmooth3m": False,
        "hasDartOrders": True,
        "desc": "북미 노후전력망·AI 데이터센터 변압기 슈퍼사이클 — 초고압변압기(850423) kg당 단가와 수출액이 실적과 직결",
        "primaryKeys": ["pwr_xfmr"],
        "primaryLabel": "초고압 변압기 (850423)",
        "secondaryKeys": ["pwr_cable"],
        "secondaryLabel": "초고압 전력케이블 (854460)",
        "hsNote": "850423(초고압변압기) · 854460(전력케이블)",
        "stocks": [
            {"code": "267260", "corpCode": "01205851", "key": "hdelec", "name": "HD현대일렉트릭", "role": "초고압 변압기 1위", "hs": "850423", "color": "#ea580c"},
            {"code": "298040", "corpCode": "01316245", "key": "hyosung", "name": "효성중공업", "role": "초고압 변압기·차단기", "hs": "850423", "color": "#dc2626"},
            {"code": "010120", "corpCode": "00105855", "key": "lselec", "name": "LS ELECTRIC", "role": "배전반·변압기", "hs": "850423", "color": "#2563eb"},
            {"code": "001440", "corpCode": "00113207", "key": "taihan", "name": "대한전선", "role": "초고압 전력케이블", "hs": "854460", "color": "#0d9488"},
            {"code": "000500", "corpCode": "00104768", "key": "gaon", "name": "가온전선", "role": "배전·초고압 전력케이블", "hs": "854460 · 854449", "color": "#7c3aed"},
        ],
    },
    {
        "key": "cosmetics",
        "icon": "💄",
        "name": "화장품 (K-뷰티)",
        "short": "화장품",
        "color": "#db2777",
        "useSmooth3m": False,
        "hasDartOrders": False,
        "desc": "미국·유럽·일본 인디 K-뷰티 침투 사이클 — 기초스킨케어(330499)와 색조(330410·20) 수출 물량·단가가 실적 최선행",
        "primaryKeys": ["cos_skin"],
        "primaryLabel": "기초스킨케어 (330499)",
        "secondaryKeys": ["cos_lip", "cos_eye"],
        "secondaryLabel": "색조 립·아이 (330410·20)",
        "hsNote": "330499(기초스킨케어) · 330410/20(색조)",
        "stocks": [
            {"code": "278470", "key": "apr", "name": "에이피알", "role": "뷰티디바이스·메디큐브", "hs": "330499 · 8543702020", "color": "#db2777"},
            {"code": "257720", "key": "silicon2", "name": "실리콘투", "role": "K-뷰티 글로벌 유통", "hs": "330499", "color": "#7c3aed"},
            {"code": "192820", "key": "cosmax", "name": "코스맥스", "role": "글로벌 1위 ODM", "hs": "330499 · 330410", "color": "#2563eb"},
            {"code": "161890", "key": "kolmar", "name": "한국콜마", "role": "선케어·기초 ODM", "hs": "330499", "color": "#0d9488"},
            {"code": "090430", "key": "amore", "name": "아모레퍼시픽", "role": "북미·유럽 브랜드", "hs": "330499", "color": "#0284c7"},
        ],
    },
    {
        "key": "kfood",
        "icon": "🍜",
        "name": "K-푸드 (라면·식품)",
        "short": "K-푸드",
        "color": "#dc2626",
        "useSmooth3m": False,
        "hasDartOrders": False,
        "desc": "국내 증시 관세청 적중률 1위 — 라면 수출(190230) 금액과 kg당 프리미엄 단가가 삼양식품·농심 주가를 직결",
        "primaryKeys": ["food_ramen"],
        "primaryLabel": "라면·면류 (190230)",
        "secondaryKeys": ["food_sauce"],
        "secondaryLabel": "소스·조미료 (210390)",
        "hsNote": "190230(라면) · 210390(소스·조미료)",
        "stocks": [
            {"code": "003230", "key": "samyang", "name": "삼양식품", "role": "불닭볶음면 글로벌 수출", "hs": "1902301010", "color": "#dc2626"},
            {"code": "004370", "key": "nongshim", "name": "농심", "role": "신라면·글로벌 면류", "hs": "1902301010", "color": "#ea580c"},
            {"code": "097950", "key": "cjcheil", "name": "CJ제일제당", "role": "비비고·K-푸드 가공", "hs": "190230 · 210390", "color": "#2563eb"},
            {"code": "271560", "key": "orion", "name": "오리온", "role": "글로벌 제과·식품", "hs": "190230", "color": "#0d9488"},
        ],
    },
    {
        "key": "battery",
        "icon": "🔋",
        "name": "2차전지 (셀·양극재·음극재)",
        "short": "2차전지",
        "color": "#0284c7",
        "useSmooth3m": False,
        "hasDartOrders": False,
        "desc": "배터리셀(850760) · 양극재(284190) · 음극재(380110·380190) 밸류체인별 수출액·단가·P×Q 분리 추적",
        "primaryKeys": ["bat_cathode"],
        "primaryLabel": "양극재 NCM·NCA (284190)",
        "secondaryKeys": ["bat_cell"],
        "secondaryLabel": "리튬이온 배터리셀 (850760)",
        "hsNote": "850760(셀) · 284190(양극재) · 380110/90(음극재)",
        "stocks": [
            {"code": "373220", "key": "lges", "name": "LG에너지솔루션", "role": "EV·ESS 배터리셀", "hs": "850760", "color": "#dc2626"},
            {"code": "006400", "key": "sdi", "name": "삼성SDI", "role": "각형·원통형 배터리", "hs": "850760", "color": "#0d9488"},
            {"code": "247540", "key": "ecoprobm", "name": "에코프로비엠", "role": "하이니켈 NCM 양극재", "hs": "284190", "color": "#0284c7"},
            {"code": "003670", "key": "poscofm", "name": "포스코퓨처엠", "role": "양극재·인조흑연 음극재", "hs": "284190 · 380110", "color": "#2563eb"},
            {"code": "066970", "key": "lnf", "name": "엘앤에프", "role": "NCMA 양극재", "hs": "284190", "color": "#7c3aed"},
        ],
        "subSectors": [
            {
                "key": "cell",
                "icon": "🔋",
                "name": "2차전지 · 배터리셀",
                "short": "2차전지(셀)",
                "color": "#dc2626",
                "useSmooth3m": False,
                "desc": "완성 리튬이온 배터리셀(850760 · EV/ESS/소형) 및 부분품(850790) 수출액·단가·P×Q 추적",
                "primaryKeys": ["bat_cell"],
                "primaryLabel": "리튬이온 배터리셀 (850760)",
                "secondaryKeys": ["bat_cell_part"],
                "secondaryLabel": "배터리 부분품·분리막 (850790)",
                "hsNote": "850760(배터리셀) · 850790(부분품)",
                "stocks": [
                    {"code": "373220", "key": "lges", "name": "LG에너지솔루션", "role": "EV·ESS 배터리셀 1위", "hs": "850760", "color": "#dc2626"},
                    {"code": "006400", "key": "sdi", "name": "삼성SDI", "role": "각형·원통형·ESS 배터리", "hs": "850760", "color": "#0d9488"},
                    {"code": "096770", "key": "skinno", "name": "SK이노베이션", "role": "SK온 EV 배터리셀", "hs": "850760", "color": "#ea580c"},
                ],
            },
            {
                "key": "cathode",
                "icon": "⚗️",
                "name": "양극재 (NCM · NCA)",
                "short": "양극재",
                "color": "#0284c7",
                "useSmooth3m": False,
                "desc": "양극재(284190 · NCM/NCA) 순수 분리 — kg당 수출단가(=리튬·메탈 판가) × 수출물량(Q) 바닥 선행 포착",
                "primaryKeys": ["bat_cathode"],
                "primaryLabel": "양극재 NCM·NCA (284190)",
                "secondaryKeys": [],
                "secondaryLabel": "",
                "hsNote": "284190(양극재 NCM·NCA)",
                "stocks": [
                    {"code": "247540", "key": "ecoprobm", "name": "에코프로비엠", "role": "하이니켈 NCM·NCA 양극재", "hs": "284190", "color": "#0284c7"},
                    {"code": "003670", "key": "poscofm", "name": "포스코퓨처엠", "role": "하이니켈 NCM 양극재", "hs": "284190", "color": "#2563eb"},
                    {"code": "066970", "key": "lnf", "name": "엘앤에프", "role": "NCMA 양극재", "hs": "284190", "color": "#7c3aed"},
                    {"code": "005070", "key": "cosmoam", "name": "코스모신소재", "role": "NCM 양극활물질", "hs": "284190", "color": "#0d9488"},
                ],
            },
            {
                "key": "anode",
                "icon": "⬛",
                "name": "음극재 (인조·천연흑연 · 실리콘)",
                "short": "음극재",
                "color": "#334155",
                "useSmooth3m": False,
                "desc": "이차전지 제조용 인조흑연 음극재(3801101000) + 기타·천연흑연(380190) 수출·단가·실리콘/CNT 소재주 추적",
                "primaryKeys": ["bat_anode_bat"],
                "primaryLabel": "이차전지용 인조흑연 음극재 (3801101000)",
                "secondaryKeys": ["bat_anode_etc"],
                "secondaryLabel": "기타·천연흑연 음극재 (380190)",
                "hsNote": "3801101000(인조흑연 음극재) · 380190(기타 흑연)",
                "stocks": [
                    {"code": "003670", "key": "poscofm", "name": "포스코퓨처엠", "role": "인조·천연흑연 음극재", "hs": "380110 · 380190", "color": "#2563eb"},
                    {"code": "078600", "key": "daejoo", "name": "대주전자재료", "role": "실리콘 음극재(SiOx)", "hs": "382499 · 281122", "color": "#7c3aed"},
                    {"code": "121600", "key": "nano", "name": "나노신소재", "role": "음극·양극 CNT 도전재", "hs": "280300", "color": "#0d9488"},
                ],
            },
        ],
    },
    {
        "key": "bio",
        "icon": "🧬",
        "name": "바이오·CDMO",
        "short": "바이오",
        "color": "#7c3aed",
        "useSmooth3m": True,
        "hasDartOrders": False,
        "desc": "항체의약품·바이오시밀러·CDMO 순수 분리 — 면역물품(300215) 3개월 이동합 수출액·단가가 삼바·셀트리온 실적 동행",
        "primaryKeys": ["bio_mab"],
        "primaryLabel": "항체의약품·CDMO (300215)",
        "secondaryKeys": ["bio_drug"],
        "secondaryLabel": "완제의약품 (300490)",
        "hsNote": "300215(항체의약품·시밀러) · 300490(완제의약품)",
        "stocks": [
            {"code": "207940", "key": "sambalogics", "name": "삼성바이오로직스", "role": "글로벌 항체 CDMO", "hs": "300215", "color": "#7c3aed"},
            {"code": "068270", "key": "celltrion", "name": "셀트리온", "role": "항체 바이오시밀러", "hs": "300215", "color": "#2563eb"},
            {"code": "326030", "key": "skbiopharm", "name": "SK바이오팜", "role": "신약(엑스코프리)", "hs": "300490", "color": "#0d9488"},
            {"code": "000100", "key": "yuhan", "name": "유한양행", "role": "폐암신약·API 수출", "hs": "300490", "color": "#ea580c"},
        ],
    },
    {
        "key": "aesthetic",
        "icon": "✨",
        "name": "미용의료기기·에스테틱",
        "short": "미용의료기기",
        "color": "#e11d48",
        "useSmooth3m": False,
        "hasDartOrders": False,
        "desc": "바이오와 별도 분리 — 미용기기(8543702020) + 보툴리눔 톡신(3002491000) + 치과임플란트(902129) 3대 고마진 에스테틱 수출 추적",
        "primaryKeys": ["aes_dev", "aes_toxin"],
        "primaryLabel": "미용기기+톡신 (8543702020·3002491000)",
        "secondaryKeys": ["aes_implant"],
        "secondaryLabel": "치과 임플란트 (902129)",
        "hsNote": "8543702020(미용기기) · 3002491000(톡신) · 902129(임플란트)",
        "stocks": [
            {"code": "214150", "key": "classys", "name": "클래시스", "role": "HIFU·RF 미용의료기기", "hs": "8543702020", "color": "#e11d48"},
            {"code": "214450", "key": "pharmaresearch", "name": "파마리서치", "role": "리쥬란·스킨부스터", "hs": "330499 · 901890", "color": "#7c3aed"},
            {"code": "145020", "key": "hugel", "name": "휴젤", "role": "보툴리눔 톡신·필러", "hs": "3002491000", "color": "#2563eb"},
            {"code": "145720", "key": "dentium", "name": "덴티움", "role": "치과용 임플란트", "hs": "9021290000", "color": "#0d9488"},
            {"code": "069620", "key": "daewoong", "name": "대웅제약", "role": "나보타(북미 톡신)", "hs": "3002491000", "color": "#ea580c"},
        ],
    },
    {
        "key": "shipbuilding",
        "icon": "🚢",
        "name": "조선·선박엔진",
        "short": "조선",
        "color": "#0369a1",
        "useSmooth3m": True,
        "hasDartOrders": True,
        "desc": "조선(LNG·유조선 890120 · 컨테이너/화물선 890190)과 선박엔진(840810)을 분리 추적 + OpenDART 실시간 수주공시 결합",
        "primaryKeys": ["ship_lng"],
        "primaryLabel": "LNG·유조선 (890120 · 3M)",
        "secondaryKeys": ["ship_eng"],
        "secondaryLabel": "선박용 추진엔진 (840810)",
        "hsNote": "890120/90(선박) · 840810(선박엔진)",
        "stocks": [
            {"code": "009540", "corpCode": "00164830", "key": "hdksoe", "name": "HD한국조선해양", "role": "조선 중간지주", "hs": "890120 · 890190", "color": "#0369a1"},
            {"code": "329180", "corpCode": "01390344", "key": "hdhhi", "name": "HD현대중공업", "role": "LNG선·특수선·엔진", "hs": "890120 · 840810", "color": "#2563eb"},
            {"code": "042660", "corpCode": "00111704", "key": "hanwhaocean", "name": "한화오션", "role": "LNG선·잠수함·함정", "hs": "890120 · 890190", "color": "#ea580c"},
            {"code": "010140", "corpCode": "00126478", "key": "shi", "name": "삼성중공업", "role": "FLNG·LNG선", "hs": "890120 · 890190", "color": "#0d9488"},
            {"code": "071970", "corpCode": "00406046", "key": "hdmarineeng", "name": "HD현대마린엔진", "role": "선박용 저속엔진·부품", "hs": "840810", "color": "#dc2626"},
            {"code": "082740", "corpCode": "00361008", "key": "hanwhaeng", "name": "한화엔진", "role": "선박용 저속엔진", "hs": "840810", "color": "#7c3aed"},
        ],
        "subSectors": [
            {
                "key": "yard",
                "icon": "🚢",
                "name": "조선 (LNG·유조선·컨테이너선)",
                "short": "조선",
                "color": "#0369a1",
                "useSmooth3m": True,
                "hasDartOrders": True,
                "desc": "LNG·유조선(890120) + 컨테이너·화물선(890190) 3M/12M 이동합 인도액·단가 + 대형 조선 4사 OpenDART 수주공시 결합",
                "primaryKeys": ["ship_lng"],
                "primaryLabel": "LNG·유조선 (890120 · 3M)",
                "secondaryKeys": ["ship_cargo"],
                "secondaryLabel": "컨테이너·화물선 (890190)",
                "hsNote": "890120(LNG·유조선) · 890190(컨테이너·화물선)",
                "stocks": [
                    {"code": "009540", "corpCode": "00164830", "key": "hdksoe", "name": "HD한국조선해양", "role": "조선 중간지주", "hs": "890120 · 890190", "color": "#0369a1"},
                    {"code": "329180", "corpCode": "01390344", "key": "hdhhi", "name": "HD현대중공업", "role": "LNG선·특수선", "hs": "890120 · 890190", "color": "#2563eb"},
                    {"code": "042660", "corpCode": "00111704", "key": "hanwhaocean", "name": "한화오션", "role": "LNG선·잠수함·함정", "hs": "890120 · 890190", "color": "#ea580c"},
                    {"code": "010140", "corpCode": "00126478", "key": "shi", "name": "삼성중공업", "role": "FLNG·LNG선", "hs": "890120 · 890190", "color": "#0d9488"},
                ],
            },
            {
                "key": "engine",
                "icon": "⚙️",
                "name": "선박엔진 (저속 추진엔진)",
                "short": "엔진",
                "color": "#7c3aed",
                "useSmooth3m": True,
                "hasDartOrders": True,
                "desc": "선박용 추진엔진(840810) 순수 수출액·kg당 단가(이중연료 DF 엔진 ASP 상승) + HD현대마린엔진·한화엔진 OpenDART 수주공시",
                "primaryKeys": ["ship_eng"],
                "primaryLabel": "선박용 추진엔진 (840810 · 3M)",
                "secondaryKeys": [],
                "secondaryLabel": "",
                "hsNote": "840810(선박용 추진엔진)",
                "stocks": [
                    {"code": "071970", "corpCode": "00406046", "key": "hdmarineeng", "name": "HD현대마린엔진", "role": "선박용 저속엔진·부품", "hs": "840810", "color": "#dc2626"},
                    {"code": "082740", "corpCode": "00361008", "key": "hanwhaeng", "name": "한화엔진", "role": "선박용 저속엔진", "hs": "840810", "color": "#7c3aed"},
                    {"code": "329180", "corpCode": "01390344", "key": "hdhhi", "name": "HD현대중공업", "role": "엔진기계사업부 글로벌 1위", "hs": "840810", "color": "#2563eb"},
                ],
            },
        ],
    },
    {
        "key": "defense",
        "icon": "🛡️",
        "name": "방산 (K-방산)",
        "short": "방산",
        "color": "#15803d",
        "useSmooth3m": True,
        "hasDartOrders": True,
        "desc": "전차(871000)·K9 자주포/천무(9301)·유도무기(930690) 3M/12M 누적 수출 + 항공부품(8807) + OpenDART 방산 수주공시 결합",
        "primaryKeys": ["def_tank", "def_arty", "def_ammo"],
        "primaryLabel": "전차·자주포·유도무기 (8710·9301·9306)",
        "secondaryKeys": ["def_aero"],
        "secondaryLabel": "항공기 부분품 (8807301000)",
        "hsNote": "871000(전차) · 9301(자주포/천무) · 930690(유도무기) · 8807(항공부품)",
        "stocks": [
            {"code": "012450", "corpCode": "00126566", "key": "hanwhaaero", "name": "한화에어로스페이스", "role": "K9 자주포·천무·항공엔진", "hs": "9301 · 8807", "color": "#15803d"},
            {"code": "064350", "corpCode": "00302926", "key": "rotem", "name": "현대로템", "role": "K2 전차·장갑차", "hs": "871000", "color": "#0d9488"},
            {"code": "079550", "corpCode": "00503668", "key": "lignex1", "name": "LIG넥스원", "role": "천궁-II·유도무기", "hs": "930690", "color": "#2563eb"},
            {"code": "047810", "corpCode": "00309503", "key": "kai", "name": "한국항공우주", "role": "FA-50·KF-21·기체부품", "hs": "8807301000", "color": "#7c3aed"},
            {"code": "103140", "corpCode": "00684714", "key": "poongsan", "name": "풍산", "role": "155mm 포탄·탄약", "hs": "930690", "color": "#b45309"},
        ],
    },
    {
        "key": "auto",
        "icon": "🚗",
        "name": "자동차·타이어",
        "short": "자동차",
        "color": "#334155",
        "useSmooth3m": False,
        "hasDartOrders": False,
        "desc": "완성차·부품(HEV 870340 vs EV 870380)과 타이어(승용 PCR 401110 · 상용 TBR 401120)를 분리 추적",
        "primaryKeys": ["auto_hev"],
        "primaryLabel": "하이브리드 승용차 (870340)",
        "secondaryKeys": ["auto_ev"],
        "secondaryLabel": "순수 전기차 BEV (870380)",
        "extraKeys": ["auto_tire"],
        "hsNote": "870340(HEV) · 870380(EV) · 401110/20(타이어)",
        "stocks": [
            {"code": "005380", "key": "hyundai", "name": "현대차", "role": "HEV·EV 글로벌 완성차", "hs": "870340 · 870380", "color": "#1e3a8a"},
            {"code": "000270", "key": "kia", "name": "기아", "role": "고수익 RV·HEV 완성차", "hs": "870340 · 870380", "color": "#dc2626"},
            {"code": "012330", "key": "mobis", "name": "현대모비스", "role": "전동화·모듈 부품", "hs": "870340 · 8708", "color": "#2563eb"},
            {"code": "161390", "key": "hankook", "name": "한국타이어", "role": "고인치·EV 타이어", "hs": "401110 · 401120", "color": "#ea580c"},
        ],
        "subSectors": [
            {
                "key": "car",
                "icon": "🚗",
                "name": "자동차 (완성차·부품)",
                "short": "자동차",
                "color": "#1e3a8a",
                "useSmooth3m": False,
                "desc": "하이브리드(870340) vs 전기차(870380) 믹스 전환과 kg당 수출단가(ASP) 상승 추세 추적",
                "primaryKeys": ["auto_hev"],
                "primaryLabel": "하이브리드 승용차 HEV (870340)",
                "secondaryKeys": ["auto_ev"],
                "secondaryLabel": "순수 전기차 BEV (870380)",
                "hsNote": "870340(하이브리드) · 870380(전기차)",
                "stocks": [
                    {"code": "005380", "key": "hyundai", "name": "현대차", "role": "HEV·EV 글로벌 완성차", "hs": "870340 · 870380", "color": "#1e3a8a"},
                    {"code": "000270", "key": "kia", "name": "기아", "role": "고수익 RV·HEV 완성차", "hs": "870340 · 870380", "color": "#dc2626"},
                    {"code": "012330", "key": "mobis", "name": "현대모비스", "role": "전동화·모듈 부품", "hs": "870899 · 870829", "color": "#2563eb"},
                ],
            },
            {
                "key": "tire",
                "icon": "🛞",
                "name": "타이어 (승용 PCR · 상용 TBR)",
                "short": "타이어",
                "color": "#ea580c",
                "useSmooth3m": False,
                "desc": "승용차 고인치·EV 타이어(401110) + 버스·트럭 상용 타이어(401120) 수출액·단가(ASP) 및 국내 타이어 3사 시군구 추적",
                "primaryKeys": ["auto_tire"],
                "primaryLabel": "승용차 타이어 PCR (401110)",
                "secondaryKeys": ["auto_tire_tbr"],
                "secondaryLabel": "버스·화물차 타이어 TBR (401120)",
                "hsNote": "401110(승용차 타이어) · 401120(트럭·버스 타이어)",
                "stocks": [
                    {"code": "161390", "key": "hankook", "name": "한국타이어앤테크놀로지", "role": "글로벌 고인치·EV 타이어", "hs": "401110 · 401120", "color": "#ea580c"},
                    {"code": "073240", "key": "kumho", "name": "금호타이어", "role": "북미·유럽 RE/OE 타이어", "hs": "401110 · 401120", "color": "#dc2626"},
                    {"code": "002350", "key": "nexen", "name": "넥센타이어", "role": "유럽·북미 고인치 타이어", "hs": "401110 · 401120", "color": "#7c3aed"},
                ],
            },
        ],
    },
]

SEMICON_CAPEX_STOCKS = [
    {"code": "000660", "key": "hynix", "name": "SK하이닉스", "color": "#7c3aed"},
    {"code": "005930", "key": "samsung", "name": "삼성전자", "color": "#2563eb"},
    {"code": "042700", "key": "hanmi", "name": "한미반도체", "color": "#dc2626"},
    {"code": "403870", "key": "hpsp", "name": "HPSP", "color": "#0d9488"},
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


def _pct_chg(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur - prev) / prev * 100.0, 1)


def _pq_phase(q_yoy, p_yoy):
    if q_yoy is None or p_yoy is None:
        return {"code": "unknown", "label": "데이터 산출", "tone": "neutral", "desc": ""}
    if q_yoy > 0 and p_yoy <= 0:
        return {"code": "recover", "label": "🟢 바닥 선행 (Q↑·P↓)", "tone": "recover", "desc": "단가 바닥 속 물량(Q) 먼저 반등 — 주가 선행 강세 구간"}
    if q_yoy > 0 and p_yoy > 0:
        return {"code": "expand", "label": "🔥 슈퍼사이클 (Q↑·P↑)", "tone": "up", "desc": "수출 물량(Q)과 kg당 단가(P) 동반 상승 — 실적 폭발 국면"}
    if q_yoy <= 0 and p_yoy > 0:
        return {"code": "slowdown", "label": "⚠️ 고점 경계 (Q↓·P↑)", "tone": "warn", "desc": "단가는 높게 유지되나 물량 둔화 — 피크아웃 경계 구간"}
    return {"code": "contract", "label": "🔵 침체·조정 (Q↓·P↓)", "tone": "down", "desc": "물량·단가 동반 위축 구간"}


def _fetch_itemtrade_year(encoded_key, hs_prefix, year, retries=3):
    """관세청 품목별 수출입실적 1년치 -> {ym: {hs10: [expUsd, expWgt, impUsd, impWgt]}}."""
    url = f"{API_URL}?serviceKey={encoded_key}&strtYymm={year}01&endYymm={year}12&hsSgn={hs_prefix}"
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, timeout=25)
            r.raise_for_status()
            txt = r.text.strip()
            if not txt.startswith("<"):
                raise RuntimeError(f"Non-XML: {txt[:140]}")
            root = ET.fromstring(txt)
            rc = (root.findtext(".//resultCode") or root.findtext(".//returnReasonCode") or "").strip()
            rm = (root.findtext(".//resultMsg") or root.findtext(".//errMsg") or "").strip()
            if rc and rc not in ("00", "0", "000"):
                raise RuntimeError(f"API error rc={rc} msg={rm}")
            out = {}
            for it in root.findall(".//item"):
                yr_raw = (it.findtext("year") or "").strip()
                if not yr_raw or yr_raw == "총계" or "." not in yr_raw:
                    continue
                parts = yr_raw.split(".")
                if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                    continue
                ym = f"{int(parts[0]):04d}-{int(parts[1]):02d}"
                hs10 = (it.findtext("hsCode") or "").strip()
                try:
                    ed = float(it.findtext("expDlr") or 0)
                    ew = float(it.findtext("expWgt") or 0)
                    imd = float(it.findtext("impDlr") or 0)
                    imw = float(it.findtext("impWgt") or 0)
                except Exception:
                    continue
                slot = out.setdefault(ym, {}).setdefault(hs10, [0.0, 0.0, 0.0, 0.0])
                slot[0] += ed
                slot[1] += ew
                slot[2] += imd
                slot[3] += imw
            return out
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.2 * (attempt + 1))
    raise RuntimeError(f"관세청 {hs_prefix}/{year} 조회 실패: {last_err}")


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


def _parse_dart_order(dart_key, stock_name, item):
    rcept_no = str(item.get("rcept_no") or "").strip()
    dt = str(item.get("rcept_dt") or "").strip()
    dt_fmt = f"{dt[:4]}-{dt[4:6]}-{dt[6:8]}" if len(dt) == 8 else dt
    title = re.sub(r"\s+", " ", str(item.get("report_nm") or "")).strip()
    is_amend = "정정" in title
    res = {
        "stockName": stock_name,
        "rceptNo": rcept_no,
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
    try:
        r = requests.get(DART_DOC_URL, params={"crtfc_key": dart_key, "rcept_no": rcept_no}, timeout=25)
        r.raise_for_status()
        zf = zipfile.ZipFile(io.BytesIO(r.content))
        raw = max((zf.read(fn).decode("utf-8", errors="ignore") for fn in zf.namelist()), key=len)
        soup = BeautifulSoup(raw, "html.parser")
        amt_won = None
        for tr in soup.find_all("tr"):
            cols = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)) for td in tr.find_all(["td", "th"])]
            cols = [c for c in cols if c != ""]
            if not cols:
                continue
            c0 = cols[0]
            c_head = " ".join(cols[:2])
            val = cols[-1] if len(cols) >= 2 else ""
            if ("계약내용" in c0 or "계약 내용" in c0 or "체결계약명" in c0 or "체결계약명" in c_head) and len(cols) >= 2 and not res["contractName"]:
                res["contractName"] = val[:75]
            elif ("계약금액" in c_head and "조건부" not in c_head and "최근" not in c_head) and len(cols) >= 2:
                nums = [float(re.sub(r"[^0-9]", "", x)) for x in cols[1:] if len(re.sub(r"[^0-9]", "", x)) >= 7]
                if nums and (amt_won is None or "총액" in c_head or "계약금액(원)" in c_head):
                    amt_won = nums[-1]
            elif "매출액대비" in c0 or "매출액 대비" in c0:
                mp = re.findall(r"[0-9]+(?:\.[0-9]+)?", " ".join(cols[1:]))
                if mp:
                    res["salesRatioPct"] = round(float(mp[-1]), 1)
            elif "계약상대" in c0 and len(cols) >= 2:
                res["counterparty"] = val[:50]
            elif ("공급지역" in c0 or "판매ㆍ공급지역" in c0) and len(cols) >= 2:
                res["region"] = val[:30]
            elif "종료일" in c0 or (len(cols) >= 3 and "종료일" in cols[1]):
                md = re.findall(r"20[0-9]{2}-[0-9]{2}-[0-9]{2}", " ".join(cols))
                if md:
                    res["endDate"] = md[-1]
        if amt_won and amt_won > 0:
            res["amountEok"] = round(amt_won / 1e8, 1)
    except Exception:
        pass
    return res


def _collect_sector_dart_orders(dart_key, sec_def, prev_orders, cur_year, full_refresh=False):
    if not dart_key or not sec_def.get("hasDartOrders"):
        return {"orders": [], "byYear": {}}
    prev_map = {
        o["rceptNo"]: o for o in (prev_orders or [])
        if isinstance(o, dict) and o.get("rceptNo") and o.get("amountEok") is not None and not full_refresh
    }
    all_orders = []
    for st in sec_def["stocks"]:
        cc = st.get("corpCode")
        if not cc:
            continue
        try:
            rl = requests.get(DART_LIST_URL, params={
                "crtfc_key": dart_key,
                "corp_code": cc,
                "bgn_de": f"{cur_year - 1}0101",
                "page_count": "60",
            }, timeout=15).json()
            items = [
                it for it in (rl.get("list") or [])
                if "단일판매" in (it.get("report_nm") or "") or "공급계약체결" in (it.get("report_nm") or "")
            ]
            # 원공시 우선 최신 12건씩 파싱 (기재정정은 중복 합산 방지용 표시)
            for it in items[:12]:
                rno = str(it.get("rcept_no") or "").strip()
                if rno in prev_map:
                    all_orders.append(prev_map[rno])
                else:
                    all_orders.append(_parse_dart_order(dart_key, st["name"], it))
                    time.sleep(0.06)
        except Exception:
            pass

    all_orders.sort(key=lambda x: (x.get("date") or "", x.get("rceptNo") or ""), reverse=True)
    by_yr = {}
    for yr in (cur_year - 1, cur_year):
        yr_ords = [o for o in all_orders if str(o.get("date") or "").startswith(f"{yr}-") and not o.get("isAmend")]
        by_yr[str(yr)] = {
            "count": len(yr_ords),
            "amountEok": round(sum(o["amountEok"] for o in yr_ords if o.get("amountEok")), 1),
        }
    return {"orders": all_orders[:24], "byYear": by_yr}


def _agg_item_ym(item_cache, keys, ym):
    ed = ew = imd = imw = 0.0
    for k in keys:
        vals = (item_cache.get(k) or {}).get(ym)
        if vals:
            ed += vals[0]
            ew += vals[1]
            imd += vals[2]
            imw += vals[3]
    return ed, ew, imd, imw


def collect_sector_trade(full_refresh=False):
    raw_key = _load_env_key("DATA_GO_KR_API_KEY")
    dart_key = _load_env_key("DART_API_KEY")
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 없어 업종별 수출입 사이클 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    item_cache = {}
    if not full_refresh and isinstance(existing.get("_itemCache"), dict):
        item_cache = {k: dict(v) for k, v in existing["_itemCache"].items() if isinstance(v, dict)}

    # 조회 대상 연도 결정 (1~3월에는 전년+올해, 4~12월에는 올해만 증분 조회)
    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        # 핵심 품목(pwr_xfmr, cos_skin, food_ramen, semi_eq, bat_anode_bat, bat_cell_part) 캐시 완성도 확인
        have_core = all(
            sum(1 for ym in (item_cache.get(ik) or {}) if ym.startswith(f"{y}-")) >= 10
            for ik in ("pwr_xfmr", "cos_skin", "food_ramen", "semi_eq", "bat_cathode", "bat_cell_part", "bat_anode_bat", "bat_anode_etc", "ship_cargo", "auto_hev", "auto_tire_tbr")
        )
        if full_refresh or y >= min_refresh_year or not have_core:
            years_to_fetch.append(y)

    # 고유 HS prefix별로 병렬 조회
    unique_prefixes = sorted({v["prefix"] for v in HS_ITEMS.values()})
    if years_to_fetch:
        print(f"관세청 9대 섹터 + 반도체장비·소재 수집 시작 (연도: {years_to_fetch}, HS prefix {len(unique_prefixes)}종)...")
        tasks = [(pfx, yr) for yr in years_to_fetch for pfx in unique_prefixes]
        raw_pfx = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(_fetch_itemtrade_year, encoded_key, p, y): (p, y) for (p, y) in tasks}
            done_cnt = 0
            for fut in concurrent.futures.as_completed(futs):
                p, y = futs[fut]
                done_cnt += 1
                try:
                    raw_pfx[(p, y)] = fut.result()
                except Exception as e:
                    print(f"  [경고] HS {p}/{y} 조회 실패: {e}")
        print(f"  - 관세청 API {done_cnt}건 조회 완료")

        # item_cache 갱신
        for ik, spec in HS_ITEMS.items():
            pfx = spec["prefix"]
            filt = set(spec["codes"]) if spec.get("codes") else None
            dst = item_cache.setdefault(ik, {})
            for yr in years_to_fetch:
                ym_dict = raw_pfx.get((pfx, yr)) or {}
                for ym, hs_map in ym_dict.items():
                    ed = ew = imd = imw = 0.0
                    for hs10, vals in hs_map.items():
                        if filt is not None and hs10 not in filt:
                            continue
                        ed += vals[0]; ew += vals[1]; imd += vals[2]; imw += vals[3]
                    if (ed + imd) > 0:
                        dst[ym] = [round(ed, 1), round(ew, 1), round(imd, 1), round(imw, 1)]

    # 국내 대표주 월봉 종가 병렬 수집
    all_stock_codes = {}
    for st in SEMICON_CAPEX_STOCKS:
        all_stock_codes[st["code"]] = st["key"]
    for sec in SECTORS:
        for st in sec["stocks"]:
            all_stock_codes[st["code"]] = st["key"]
        for sub in (sec.get("subSectors") or []):
            for st in sub["stocks"]:
                all_stock_codes[st["code"]] = st["key"]

    print(f"  - 대표주 {len(all_stock_codes)}종목 네이버 월봉 주가 병렬 수집 중...")
    price_maps = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=12) as ex:
        futs = {code: ex.submit(_fetch_naver_monthly, code) for code in all_stock_codes}
        for code, fut in futs.items():
            price_maps[code] = fut.result() or {}

    # 밸류에이션 & OP 리비전 로드
    val_stocks = (_read_json(os.path.join(HERE, "kr_stock_valuations.json")).get("stocks") or {})
    op_raw = _read_json(os.path.join(HERE, "op_estimate_history.json"))
    op_stocks = op_raw.get("stocks") or {}
    op_quarter = op_raw.get("quarter") or ""

    # ------------------------------------------------------------------
    # 1) 반도체 매크로 사이클 보강: 전공정 장비·웨이퍼·포토레지스트 수입/수출
    # ------------------------------------------------------------------
    semi_yms = sorted(set((item_cache.get("semi_eq") or {}).keys()) | set((item_cache.get("semi_wafer") or {}).keys()))
    semi_series = []
    semi_by_ym = {}
    for ym in semi_yms:
        eq_ed, eq_ew, eq_id, eq_iw = _agg_item_ym(item_cache, ["semi_eq"], ym)
        wf_ed, wf_ew, wf_id, wf_iw = _agg_item_ym(item_cache, ["semi_wafer"], ym)
        pr_ed, pr_ew, pr_id, pr_iw = _agg_item_ym(item_cache, ["semi_pr"], ym)
        row = {
            "ym": ym,
            "eqImpB": round(eq_id / 1e9, 3),
            "eqExpB": round(eq_ed / 1e9, 3),
            "wfImpM": round(wf_id / 1e6, 1),
            "prImpM": round(pr_id / 1e6, 1),
            "matImpM": round((wf_id + pr_id) / 1e6, 1),
            "hynix": price_maps.get("000660", {}).get(ym),
            "samsung": price_maps.get("005930", {}).get(ym),
            "hanmi": price_maps.get("042700", {}).get(ym),
            "hpsp": price_maps.get("403870", {}).get(ym),
        }
        semi_series.append(row)
        semi_by_ym[ym] = row

    for i, r in enumerate(semi_series):
        w3 = semi_series[max(0, i - 2): i + 1]
        if len(w3) == 3:
            r["eqImp3mB"] = round(sum(x["eqImpB"] for x in w3), 3)
            r["matImp3mM"] = round(sum(x["matImpM"] for x in w3), 1)
        else:
            r["eqImp3mB"] = r["matImp3mM"] = None
    for r in semi_series:
        y, m = int(r["ym"][:4]), int(r["ym"][5:7])
        yoy = semi_by_ym.get(f"{y - 1:04d}-{m:02d}")
        r["eqImpYoY"] = _pct_chg(r["eqImpB"], yoy["eqImpB"] if yoy else None)
        r["eqImp3mYoY"] = _pct_chg(r["eqImp3mB"], yoy["eqImp3mB"] if yoy else None)
        r["matImp3mYoY"] = _pct_chg(r["matImp3mM"], yoy["matImp3mM"] if yoy else None)

    semi_latest = semi_series[-1] if semi_series else {}
    last_semi_ym = semi_latest.get("ym") or ""
    extra_semi_yms = sorted({ym for st in SEMICON_CAPEX_STOCKS for ym in (price_maps.get(st["code"]) or {}) if last_semi_ym and ym > last_semi_ym})
    for eym in extra_semi_yms:
        semi_series.append({
            "ym": eym, "pendingCustoms": True,
            "eqImpB": None, "eqExpB": None, "wfImpM": None, "prImpM": None, "matImpM": None,
            "eqImp3mB": None, "matImp3mM": None, "eqImpYoY": None, "eqImp3mYoY": None, "matImp3mYoY": None,
            "hynix": price_maps.get("000660", {}).get(eym),
            "samsung": price_maps.get("005930", {}).get(eym),
            "hanmi": price_maps.get("042700", {}).get(eym),
            "hpsp": price_maps.get("403870", {}).get(eym),
        })

    semicon_capex = {
        "latestYm": last_semi_ym,
        "summary": {
            "latestYm": last_semi_ym,
            "eqImpB": semi_latest.get("eqImpB"),
            "eqExpB": semi_latest.get("eqExpB"),
            "eqImp3mB": semi_latest.get("eqImp3mB"),
            "eqImp3mYoY": semi_latest.get("eqImp3mYoY"),
            "wfImpM": semi_latest.get("wfImpM"),
            "prImpM": semi_latest.get("prImpM"),
            "matImp3mM": semi_latest.get("matImp3mM"),
            "matImp3mYoY": semi_latest.get("matImp3mYoY"),
        },
        "series": semi_series,
    }

    # ------------------------------------------------------------------
    # 2) 9대 핵심 수출 주도 섹터 데이터 조립 (하위 밸류체인 subSectors 지원)
    # ------------------------------------------------------------------
    prev_sectors = existing.get("sectors") or {}
    sectors_out = {}
    overview_rows = []

    def _build_one_sector(sec_def, prev_orders_list=None):
        sk0 = sec_def["key"]
        p_keys = sec_def["primaryKeys"]
        s_keys = sec_def.get("secondaryKeys") or []
        e_keys = sec_def.get("extraKeys") or []

        yms = sorted(set().union(*((item_cache.get(k) or {}).keys() for k in p_keys)))
        series = []
        by_ym = {}
        for ym in yms:
            p_ed, p_ew, p_id, p_iw = _agg_item_ym(item_cache, p_keys, ym)
            s_ed, s_ew, s_id, s_iw = _agg_item_ym(item_cache, s_keys, ym) if s_keys else (0.0, 0.0, 0.0, 0.0)
            e_ed, e_ew, e_id, e_iw = _agg_item_ym(item_cache, e_keys, ym) if e_keys else (0.0, 0.0, 0.0, 0.0)
            tot_ed = p_ed + s_ed
            tot_id = p_id + s_id

            row = {
                "ym": ym,
                "pExpM": round(p_ed / 1e6, 2),
                "pImpM": round(p_id / 1e6, 2),
                "pWgt": int(round(p_ew)),
                "pAsp": round(p_ed / p_ew, 2) if p_ew > 0 else None,
                "sExpM": round(s_ed / 1e6, 2),
                "sImpM": round(s_id / 1e6, 2),
                "sWgt": int(round(s_ew)),
                "sAsp": round(s_ed / s_ew, 2) if s_ew > 0 else None,
                "totExpM": round(tot_ed / 1e6, 2),
                "totImpM": round(tot_id / 1e6, 2),
            }
            if sk0 in ("auto", "car"):
                row["hevSharePct"] = round(p_ed / tot_ed * 100.0, 1) if tot_ed > 0 else None
                if e_keys:
                    row["tireExpM"] = round(e_ed / 1e6, 2)
            elif sk0 == "aesthetic":
                d_ed, d_ew, _, _ = _agg_item_ym(item_cache, ["aes_dev"], ym)
                t_ed, t_ew, _, _ = _agg_item_ym(item_cache, ["aes_toxin"], ym)
                row["devExpM"] = round(d_ed / 1e6, 2)
                row["toxinExpM"] = round(t_ed / 1e6, 2)

            for st in sec_def["stocks"]:
                row[st["key"]] = price_maps.get(st["code"], {}).get(ym)
            series.append(row)
            by_ym[ym] = row

        for i, r in enumerate(series):
            w3 = series[max(0, i - 2): i + 1]
            if len(w3) == 3:
                p3_u = sum(x["pExpM"] * 1e6 for x in w3)
                p3_w = sum(x["pWgt"] for x in w3)
                r["p3mM"] = round(sum(x["pExpM"] for x in w3), 2)
                r["s3mM"] = round(sum(x["sExpM"] for x in w3), 2)
                r["tot3mM"] = round(sum(x["totExpM"] for x in w3), 2)
                r["totImp3mM"] = round(sum(x["totImpM"] for x in w3), 2)
                r["p3mWgt"] = int(round(p3_w))
                r["p3mAsp"] = round(p3_u / p3_w, 2) if p3_w > 0 else None
            else:
                r["p3mM"] = r["s3mM"] = r["tot3mM"] = r["totImp3mM"] = r["p3mWgt"] = r["p3mAsp"] = None

            w12 = series[max(0, i - 11): i + 1]
            if len(w12) == 12:
                r["tot12mM"] = round(sum(x["totExpM"] for x in w12), 1)
                r["p12mM"] = round(sum(x["pExpM"] for x in w12), 1)
            else:
                r["tot12mM"] = r["p12mM"] = None

        for i, r in enumerate(series):
            y, m = int(r["ym"][:4]), int(r["ym"][5:7])
            prev_r = series[i - 1] if i > 0 else None
            yoy_r = by_ym.get(f"{y - 1:04d}-{m:02d}")
            r["pMoM"] = _pct_chg(r["pExpM"], prev_r["pExpM"] if prev_r else None)
            r["pYoY"] = _pct_chg(r["pExpM"], yoy_r["pExpM"] if yoy_r else None)
            r["sYoY"] = _pct_chg(r["sExpM"], yoy_r["sExpM"] if yoy_r else None)
            r["totYoY"] = _pct_chg(r["totExpM"], yoy_r["totExpM"] if yoy_r else None)
            r["p3mYoY"] = _pct_chg(r["p3mM"], yoy_r["p3mM"] if yoy_r else None)
            r["tot3mYoY"] = _pct_chg(r["tot3mM"], yoy_r["tot3mM"] if yoy_r else None)
            r["tot12mYoY"] = _pct_chg(r["tot12mM"], yoy_r["tot12mM"] if yoy_r else None)
            r["pAspYoY"] = _pct_chg(r["pAsp"], yoy_r["pAsp"] if yoy_r else None)
            r["pWgtYoY"] = _pct_chg(r["pWgt"], yoy_r["pWgt"] if yoy_r else None)
            r["p3mAspYoY"] = _pct_chg(r["p3mAsp"], yoy_r["p3mAsp"] if yoy_r else None)
            r["p3mWgtYoY"] = _pct_chg(r["p3mWgt"], yoy_r["p3mWgt"] if yoy_r else None)
            r["sAspYoY"] = _pct_chg(r["sAsp"], yoy_r["sAsp"] if yoy_r else None)

        lt = series[-1] if series else {}
        last_ym = lt.get("ym") or ""

        use_q = lt.get("p3mWgtYoY") if lt.get("p3mWgtYoY") is not None else lt.get("pWgtYoY")
        use_p = lt.get("p3mAspYoY") if lt.get("p3mAspYoY") is not None else lt.get("pAspYoY")
        phase = _pq_phase(use_q, use_p)

        extra_yms = sorted({ym for st in sec_def["stocks"] for ym in (price_maps.get(st["code"]) or {}) if last_ym and ym > last_ym})
        for eym in extra_yms:
            er = {
                "ym": eym, "pendingCustoms": True,
                "pExpM": None, "pImpM": None, "pWgt": None, "pAsp": None,
                "sExpM": None, "sImpM": None, "sWgt": None, "sAsp": None,
                "totExpM": None, "totImpM": None, "p3mM": None, "s3mM": None, "tot3mM": None,
                "p3mAsp": None, "p3mWgt": None, "tot12mM": None,
                "pYoY": None, "totYoY": None, "p3mYoY": None, "tot3mYoY": None,
                "pAspYoY": None, "pWgtYoY": None, "p3mAspYoY": None, "p3mWgtYoY": None,
            }
            for st in sec_def["stocks"]:
                er[st["key"]] = price_maps.get(st["code"], {}).get(eym)
            series.append(er)

        stocks_info = []
        for st in sec_def["stocks"]:
            cd = st["code"]
            ve = val_stocks.get(cd) or {}
            oe = op_stocks.get(cd) or {}
            pm = price_maps.get(cd) or {}
            c_ym = sorted(pm.keys())[-1] if pm else ""
            price = ve.get("p") or (pm.get(c_ym) if c_ym else None)
            tp = ve.get("tp")
            upside = round((tp / price - 1) * 100.0, 1) if (price and tp and price > 0) else None
            stocks_info.append({
                "code": cd,
                "key": st["key"],
                "name": st["name"],
                "role": st["role"],
                "hs": st["hs"],
                "color": st["color"],
                "price": price,
                "targetPrice": tp,
                "upsidePct": upside,
                "f12Per": ve.get("f12"),
                "pbr": ve.get("pbr"),
                "opPct": oe.get("totalPct"),
                "upCount": int(oe.get("upCount") or 0),
                "downCount": int(oe.get("downCount") or 0),
            })

        dart_orders = _collect_sector_dart_orders(dart_key, sec_def, prev_orders_list or [], cur_year, full_refresh=full_refresh)

        sm = {
            "latestYm": last_ym,
            "pExpM": lt.get("pExpM"),
            "sExpM": lt.get("sExpM"),
            "totExpM": lt.get("totExpM"),
            "totImpM": lt.get("totImpM"),
            "p3mM": lt.get("p3mM"),
            "s3mM": lt.get("s3mM"),
            "tot3mM": lt.get("tot3mM"),
            "tot12mM": lt.get("tot12mM"),
            "pAsp": lt.get("pAsp"),
            "p3mAsp": lt.get("p3mAsp"),
            "sAsp": lt.get("sAsp"),
            "pYoY": lt.get("pYoY"),
            "totYoY": lt.get("totYoY"),
            "p3mYoY": lt.get("p3mYoY"),
            "tot3mYoY": lt.get("tot3mYoY"),
            "tot12mYoY": lt.get("tot12mYoY"),
            "p3mAspYoY": lt.get("p3mAspYoY"),
            "p3mWgtYoY": lt.get("p3mWgtYoY"),
            "hevSharePct": lt.get("hevSharePct"),
            "phase": phase,
        }

        return {
            "key": sk0,
            "icon": sec_def["icon"],
            "name": sec_def["name"],
            "short": sec_def["short"],
            "color": sec_def["color"],
            "useSmooth3m": bool(sec_def.get("useSmooth3m")),
            "desc": sec_def["desc"],
            "primaryLabel": sec_def["primaryLabel"],
            "secondaryLabel": sec_def.get("secondaryLabel") or "",
            "hsNote": sec_def["hsNote"],
            "opQuarter": op_quarter,
            "summary": sm,
            "stocks": stocks_info,
            "dartOrders": dart_orders,
            "series": series,
        }

    for sec in SECTORS:
        sk = sec["key"]
        prev_orders = ((prev_sectors.get(sk) or {}).get("dartOrders") or {}).get("orders") or []
        sec_obj = _build_one_sector(sec, prev_orders_list=prev_orders)
        if sec.get("subSectors"):
            prev_subs = (prev_sectors.get(sk) or {}).get("subSectors") or {}
            sec_obj["subOrder"] = [sub["key"] for sub in sec["subSectors"]]
            sec_obj["subSectors"] = {
                sub["key"]: _build_one_sector(
                    sub,
                    prev_orders_list=(((prev_subs.get(sub["key"]) or {}).get("dartOrders") or {}).get("orders") or prev_orders),
                )
                for sub in sec["subSectors"]
            }
        sectors_out[sk] = sec_obj
        sm = sec_obj["summary"]
        last_ym = sm["latestYm"]
        phase = sm["phase"]
        stocks_info = sec_obj["stocks"]
        dart_orders = sec_obj["dartOrders"]

        overview_rows.append({
            "key": sk,
            "icon": sec["icon"],
            "name": sec["name"],
            "short": sec["short"],
            "color": sec["color"],
            "hsNote": sec["hsNote"],
            "latestYm": last_ym,
            "tot3mM": sm["tot3mM"],
            "tot3mYoY": sm["tot3mYoY"],
            "tot12mM": sm["tot12mM"],
            "p3mAsp": sm["p3mAsp"],
            "p3mAspYoY": sm["p3mAspYoY"],
            "p3mWgtYoY": sm["p3mWgtYoY"],
            "phase": phase,
            "topStock": stocks_info[0]["name"] if stocks_info else "",
            "dart26Eok": (dart_orders.get("byYear") or {}).get(str(cur_year), {}).get("amountEok") if sec.get("hasDartOrders") else None,
        })

    latest_ym = max((r["latestYm"] for r in overview_rows if r.get("latestYm")), default="")
    sig_payload = {
        "latestYm": latest_ym,
        "semi": semicon_capex["summary"].get("eqImp3mB"),
        "ov": [(r["key"], r["tot3mM"], r["p3mAsp"]) for r in overview_rows],
    }
    data_sig = hashlib.sha256(json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "latestYm": latest_ym,
        "order": [s["key"] for s in SECTORS],
        "semiconCapex": semicon_capex,
        "overview": overview_rows,
        "sectors": sectors_out,
        "_itemCache": item_cache,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(f"★ 저장 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, 최신월: {latest_ym})")
    sc = semicon_capex["summary"]
    print(f"   · [반도체 CapEx] 전공정장비 3M수입 ${sc.get('eqImp3mB')}B(YoY {sc.get('eqImp3mYoY')}%) · 소재(웨이퍼+PR) 3M수입 ${sc.get('matImp3mM')}M(YoY {sc.get('matImp3mYoY')}%)")
    for r in overview_rows:
        print(
            f"   · {r['icon']} {r['short']:8s} | 3M수출 ${r['tot3mM']}M(YoY {r['tot3mYoY']}%) | "
            f"단가 ${r['p3mAsp']}/kg(P {r['p3mAspYoY']}% · Q {r['p3mWgtYoY']}%) | {r['phase']['label']}"
        )
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_sector_trade(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
