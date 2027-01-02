# -*- coding: utf-8 -*-
"""
증시 캘린더 (2027년 1월 · 2월 · 3월 + 실시간 미국 매크로 자동 연동) 생성기
====================================================================================================
- 키움 리서치 캘린더(Kiwoom Research Calendar) 레이아웃 기반:
  · 상단 3열 요약: 주간 고정 경제지표 / 해당 월 주요 일정 / 익월 주요 일정 미리보기
  · 일요일 열: 주차별 핵심 테마 요약 (1주~5주)
  · 월~금 열: 날짜별 경제지표(중요지표 강조) + 컬러 태그(회의·실적·행사·증시·휴장·정치·공개)
  · 토요일 열: 주간 심층 코멘트(월간 전망 · FOMC · 한은 금통위 · BOJ · 빅이벤트 해설)
- us_macro_indicators.json (upcomingFeed / recentFeed / fedWatch) 실시간 자동 병합:
  · 미국 주요 경제지표의 최신 예상치(Forecast)·이전치(Prev)·발표치(Actual)를 해당 날짜에 자동 연동
- market_calendar_custom.json (선택 파일)이 존재하면 추가 확정 일정 자동 병합

사용법:
    python market_calendar.py              # JSON 생성 + index.html 재빌드
    python market_calendar.py --no-build   # JSON만 생성
"""

import calendar
import hashlib
import json
import os
import subprocess
import sys
from datetime import datetime, timezone, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON = os.path.join(HERE, "market_calendar.json")
CUSTOM_JSON = os.path.join(HERE, "market_calendar_custom.json")
US_MACRO_JSON = os.path.join(HERE, "us_macro_indicators.json")
KST = timezone(timedelta(hours=9))

# 매주 고정 미국·국내 주간 경제지표 (상단 좌측 박스)
WEEKLY_FIXED = [
    {"dow": "화", "text": "ADP 주간 고용변화(ADP)", "imp": True},
    {"dow": "수", "text": "미 주간 원유재고(API·미국석유협회)", "imp": False},
    {"dow": "수", "text": "미 주간 모기지 신청건수(MBA)", "imp": True},
    {"dow": "목", "text": "미 주간 원유재고(EIA·에너지정보청)", "imp": False},
    {"dow": "목", "text": "미 신규 실업수당 청구건수", "imp": True},
    {"dow": "목", "text": "미 연준 대차대조표 보고(FED)", "imp": False},
    {"dow": "목", "text": "KB 주택시장동향(KB국민은행)", "imp": False},
    {"dow": "금", "text": "주간 원유 시추장비 수(베이커휴즈)", "imp": False},
    {"dow": "금", "text": "CFTC 투기적 순포지션(CFTC)", "imp": False},
]


def _day(title="", items=None, tags=None, important=False):
    return {
        "title": title,
        "important": important,
        "items": items or [],
        "tags": tags or [],
    }


def _it(text, imp=False, country=""):
    return {"text": text, "imp": imp, "country": country}


def _tag(kind, text):
    # kind: '회의' | '실적' | '행사' | '증시' | '휴장' | '정치' | '공개'
    return {"kind": kind, "text": text}


# ----------------------------------------------------------------------
# 2027년 1월 · 2월 · 3월 확정 일정 마스터 데이터
# ----------------------------------------------------------------------
MONTHS_DATA = {
    "2027-01": {
        "ym": "2027-01",
        "year": 2027,
        "month": 1,
        "title": "2027년 1월 증시 캘린더",
        "sourceNote": "키움 리서치 캘린더(한지영) · 공식 중앙은행/통계청/BLS 일정 반영",
        "majorEvents": [
            {"day": 1,  "text": "국내·미국 증시 휴장 (신정)", "imp": True},
            {"day": 6,  "text": "CES 2027 (미국 라스베이거스, ~9일)", "imp": False},
            {"day": 11, "text": "JP모건 헬스케어 콘퍼런스 (~14일)", "imp": False},
            {"day": 14, "text": "한국은행 금융통화위원회", "imp": True},
            {"day": 18, "text": "다보스포럼 (~22일)", "imp": False},
            {"day": 18, "text": "미국 증시 휴장 (마틴 루터 킹 데이)", "imp": False},
            {"day": 22, "text": "BOJ 금리결정·경제전망 공개", "imp": True},
            {"day": 28, "text": "미국 1월 FOMC 결과 발표 (오전 4시)", "imp": True},
            {"day": 28, "text": "미국 4분기 GDP(속보)·12월 PCE", "imp": True},
        ],
        "nextMonthLabel": "2월 주요 일정",
        "nextMonthPreview": [
            {"dateLabel": "4일",  "text": "ECB·BOE 통화정책회의", "imp": False},
            {"dateLabel": "8일",  "text": "설 연휴, 국내증시 휴장 (~9일)", "imp": True},
            {"dateLabel": "10일", "text": "MSCI 2월 분기 리뷰 결과 발표", "imp": False},
            {"dateLabel": "11일", "text": "미국 1월 CPI, 국내 옵션 만기", "imp": True},
            {"dateLabel": "15일", "text": "미국 증시 휴장 (대통령의 날)", "imp": False},
            {"dateLabel": "18일", "text": "미국 1월 FOMC 의사록 공개", "imp": True},
            {"dateLabel": "24일", "text": "엔비디아(NVIDIA) 4분기 실적 (새벽)", "imp": True},
            {"dateLabel": "25일", "text": "한국은행 금통위 · 미 4Q GDP(잠정)·1월 PCE", "imp": True},
            {"dateLabel": "26일", "text": "MSCI 정기변경 반영", "imp": False},
        ],
        "weeklySummaries": [
            {
                "week": "1주", "title": "한국 수출입",
                "bullets": [
                    {"head": "① 한국 수출입", "sub": "11월 수출 YoY +100.2%, 수입 +42.4%"},
                    {"head": "② 신정 휴장", "sub": "1일 한국·미국·일본·중국 증시 휴장"},
                ],
            },
            {
                "week": "2주", "title": "미국 고용보고서",
                "bullets": [
                    {"head": "① JOLTS", "sub": "10월 구인건수 약 774만 건"},
                    {"head": "② 미국 고용보고서", "sub": "11월 비농업 고용 -0.6만 명, 실업률 4.0%"},
                    {"head": "③ 미국 수출입", "sub": "10월 수출 MoM +2.8%, 수입 +5.8%"},
                    {"head": "④ CES 2027", "sub": "6~9일 미국 라스베이거스"},
                ],
            },
            {
                "week": "3주", "title": "미국 소비자물가지수",
                "bullets": [
                    {"head": "① 미국 소비자물가지수", "sub": "11월 YoY +3.7%, 근원 +2.9%"},
                    {"head": "② 미국 생산자물가지수", "sub": "11월 MoM -0.1%, YoY +5.7%"},
                    {"head": "③ 미국 소매판매", "sub": "11월 MoM 0.0%"},
                    {"head": "④ 한국 실업률", "sub": "11월 계절조정 2.6%"},
                ],
            },
            {
                "week": "4주", "title": "한국 생산자물가지수",
                "bullets": [
                    {"head": "① 한국 생산자물가지수", "sub": "11월 MoM -0.4%, YoY +6.6%"},
                    {"head": "② 스페이스X 실적", "sub": "4분기 실적"},
                    {"head": "③ 한국 20일까지 수출", "sub": "12월 1~20일 YoY +83.5%"},
                    {"head": "④ 미국 휴장", "sub": "18일 마틴 루터 킹 데이"},
                ],
            },
            {
                "week": "5주", "title": "미국 PCE 물가지수",
                "bullets": [
                    {"head": "① 미국 PCE 물가지수", "sub": "11월 YoY +3.8%, 근원 +3.4%"},
                    {"head": "② 미국 4분기 GDP", "sub": "3분기 확정치 QoQ 연율 +4.3%"},
                    {"head": "③ 빅테크·반도체 실적", "sub": "MS·메타·테슬라·SK하이닉스 등"},
                ],
            },
        ],
        "satComments": {
            "2": {
                "title": "1월 전망",
                "body": "2027년 1월을 비롯한 1분기 중 FOMC 회의와 주요 기업들의 실적 시즌을 치르는 과정에서 단기 경계심이 유입되며 국내 증시의 변동성이 확대될 전망. 다만 이후 연준의 통화정책 불확실성 해소와 AI 산업을 둘러싼 시장의 불안 완화에 힘입어, 저평가된 밸류에이션의 정상화 흐름이 본격 진행될 것으로 예상.",
            },
            "9": {
                "title": "연준 베이지북",
                "body": "한국시간 14일 새벽 공개 예정. 직전 11월 보고서에서는 연준 12개 관할 지역 중 8곳이 소폭~완만한 성장, 4곳이 보합을 보고. 임금·복리후생비 상승세가 직전보다 빨라졌고, 기업들은 비용과 판매가격이 계속 오를 것으로 예상. 12월 금리 인상 이후 연말 소비와 고용, 기업의 비용 전가 흐름을 통해 1월 추가 인상 가능성을 가늠할 전망.",
            },
            "16": {
                "title": "한국은행 금융통화위원회",
                "body": "14일 개최 예정. 한은은 11월 기준금리를 3.25%로 인상했으며, 위원 2명은 동결을 주장. 6개월 후 조건부 기준금리 전망의 중간값은 3.50%였고, 결정문은 '추가 인상의 시기 및 속도'에서 '추가 인상의 시기 등'으로 문구를 조정. 11월 취업자 증가폭이 전년동월비 9만 4,000명으로 둔화된 가운데, 증권가에서는 1월 동결 후 2월 인상 가능성에 무게. 신현송 총재 기자간담회에서 추가 인상 시점에 대한 신호에 주목.",
            },
            "23": {
                "title": "BOJ 통화정책회의",
                "body": "21~22일 개최되며, 22일 금리 결정과 함께 경제·물가 전망에 대한 BOJ의 견해 공개 예정. BOJ는 12월 정책금리를 1.50%로 인상(7대 2)하며 '26년 6월과 9월에 이어 세 번째 인상을 단행. 달러/엔 환율이 160엔대 초반에 머무는 가운데, BOJ가 엔화 약세를 물가 전망에 얼마나 반영하는지와 우에다 총재가 다음 인상 시점에 어떤 신호를 주는지에 주목.",
            },
            "30": {
                "title": "미국 FOMC",
                "body": "1월 FOMC 결과는 한국시간 28일 오전 4시 발표 예정. 연준은 12월 만장일치로 기준금리를 4.00~4.25%로 인상했으며, 점도표상 27년 말 금리 중간값은 4.625%로 25bp씩 두 차례 추가 인상에 해당. 11월 근원 PCE 물가 상승률이 전년동월비 3.4%로 약 3년 만의 최고치를 기록한 가운데, 연속 인상 여부와 워시 의장이 예고한 연준 소통 방식 개편의 구체화 여부에 주목.",
            },
        },
        "days": {
            "1": _day("한국 수출입", [
                _it("한국 12월 무역수지", False, "KR"),
                _it("한국 12월 수출/입 YoY", True, "KR"),
            ], [
                _tag("정치", "미국 제 120대 연방의회 출범(3일)"),
                _tag("휴장", "한국, 미국, 일본, 중국 (신년휴장)"),
            ], important=True),
            "4": _day("미국 S&P 제조업 PMI", [
                _it("한국 12월 S&P 제조업 PMI", False, "KR"),
                _it("미국 12월 S&P 제조업 PMI", False, "US"),
                _it("중국 12월 레이팅독 제조업 PMI", False, "CN"),
            ], [
                _tag("행사", "CES 2027 미디어데이 (~5일)"),
                _tag("증시", "국내 증시 첫 거래일 (오전 10시 개장)"),
            ]),
            "5": _day("", [
                _it("미국 11월 건설지출 MoM", False, "US"),
            ], [
                _tag("행사", "삼성전자 더 퍼스트룩 2027"),
            ]),
            "6": _day("ADP 고용변화, JOLTS", [
                _it("한국 12월 외환보유액", False, "KR"),
                _it("미국 11월 JOLTS", True, "US"),
                _it("미국 12월 ADP 고용변화", True, "US"),
                _it("미국 12월 ISM 제조업 PMI", True, "US"),
                _it("미국 12월 S&P 서비스업/종합 PMI", False, "US"),
                _it("중국 12월 레이팅독 서비스업/종합 PMI", False, "CN"),
            ], [
                _tag("행사", "LG전자 월드 프리미어"),
                _tag("행사", "CES 2027 (~9일)"),
            ], important=True),
            "7": _day("미국 수출입", [
                _it("미국 11월 무역수지", False, "US"),
                _it("미국 11월 수출/입 MoM", True, "US"),
                _it("EU 11월 생산자물가지수 YoY", False, "EU"),
            ]),
            "8": _day("미국 고용보고서", [
                _it("한국 11월 BOP 경상수지", False, "KR"),
                _it("미국 12월 ISM 서비스업 PMI", True, "US"),
                _it("미국 12월 고용보고서 (비농업고용·실업률·임금상승률)", True, "US"),
                _it("미국 1월 (잠정)미시간 소비자신뢰·기대인플레이션(9일)", False, "US"),
                _it("중국 12월 생산자·소비자물가지수 YoY(9일)", False, "CN"),
            ], [
                _tag("실적", "삼성전자 4분기 잠정 실적"),
            ], important=True),
            "11": _day("한국 수출(~10일)", [
                _it("한국 1월 ~10일까지 수출 YoY", True, "KR"),
                _it("한국 1월 ~10일까지 수입 YoY", False, "KR"),
                _it("EU 1월 센틱스 투자자기대지수", False, "EU"),
            ], [
                _tag("실적", "LG전자 4분기 잠정 실적"),
                _tag("행사", "JP모건 헬스케어 컨퍼런스 (~14일)"),
                _tag("휴장", "일본 (성인의 날)"),
            ]),
            "12": _day("", [
                _it("미국 12월 NFIB 중소기업 낙관지수", False, "US"),
            ], [
                _tag("행사", "세계 미래에너지서밋 (~14일)"),
            ]),
            "13": _day("미국 소비자물가지수", [
                _it("한국 12월 수출·수입물가지수 YoY", False, "KR"),
                _it("한국 12월 실업률", True, "KR"),
                _it("미국 12월 소비자물가지수 YoY", True, "US"),
                _it("미국 12월 근원 소비자물가지수 YoY", True, "US"),
                _it("미국 12월 기존주택매매 MoM", False, "US"),
            ], important=True),
            "14": _day("한은 금통위", [
                _it("미국 12월 생산자물가지수 YoY", True, "US"),
                _it("중국 12월 수출/입 YoY · 무역수지", False, "CN"),
                _it("일본 12월 생산자물가지수 YoY", False, "JP"),
            ], [
                _tag("실적", "TSMC, 모건 스탠리, JP모건, 웰스파고, 시티그룹"),
                _tag("회의", "한국은행 금융통화위원회"),
                _tag("공개", "연준 베이지북"),
                _tag("증시", "한국 옵션 만기일"),
            ], important=True),
            "15": _day("미국 소매판매", [
                _it("미국 12월 소매판매 MoM", True, "US"),
                _it("미국 12월 산업생산 MoM", True, "US"),
                _it("미국 12월 수입·수출물가지수 YoY", False, "US"),
            ], [
                _tag("증시", "미국 옵션 만기일"),
                _tag("실적", "유나이티드 헬스그룹, 뱅크오브아메리카"),
            ], important=True),
            "18": _day("미국 휴장", [
                _it("중국 12월 소매판매·산업생산 YoY · 4분기 GDP YoY", False, "CN"),
                _it("일본 11월 산업생산 YoY", False, "JP"),
            ], [
                _tag("행사", "미국 스테이블코인 규제법 시행"),
                _tag("행사", "세계 경제 포럼·다보스포럼 (~22일)"),
                _tag("휴장", "미국 (마틴루터킹 주니어 추모일)"),
            ]),
            "19": _day("스페이스X 실적", [
                _it("EU 12월(확정) 소비자물가지수 YoY", False, "EU"),
                _it("미국 1월 NAHB 주택시장지수", False, "US"),
            ], [
                _tag("실적", "스페이스X, 골드만삭스"),
            ]),
            "20": _day("한국 생산자물가지수", [
                _it("한국 12월 생산자물가지수 YoY", True, "KR"),
            ], [
                _tag("회의", "중국 1월 1년·5년 LPR 금리결정"),
            ]),
            "21": _day("한국 수출(~20일)", [
                _it("한국 4분기 GDP QoQ · 연간 GDP YoY", True, "KR"),
                _it("한국 1월 ~20일까지 수출/입 YoY", True, "KR"),
            ], [
                _tag("실적", "찰스 슈왑"),
            ]),
            "22": _day("BOJ 금리결정", [
                _it("미국 1월 (잠정)S&P 제조업/서비스업/종합 PMI", False, "US"),
                _it("미국 1월 (최종)미시간 소비자신뢰·기대인플레이션(23일)", False, "US"),
                _it("일본 12월 전국 소비자물가지수 YoY", False, "JP"),
            ], [
                _tag("회의", "BOJ 금리결정 · 경제전망 공개"),
                _tag("실적", "넷플릭스"),
            ], important=True),
            "25": _day("", [
                _it("한국 1월 소비자심리지수", False, "KR"),
                _it("미국 11월 FHFA 주택가격지수 MoM", False, "US"),
            ]),
            "26": _day("", [
                _it("미국 12월 내구재 주문 MoM", False, "US"),
                _it("미국 1월 리치몬드 연준 제조업지수", False, "US"),
                _it("미국 1월 컨퍼런스보드 소비자기대지수", False, "US"),
            ]),
            "27": _day("마이크로소프트 등 실적", [], [
                _tag("실적", "마이크로소프트, 메타, 테슬라"),
                _tag("실적", "ASML, IBM, 램 리서치"),
                _tag("실적", "삼성전기, 현대모비스, LG디스플레이"),
            ], important=True),
            "28": _day("미국 PCE 물가지수", [
                _it("미국 4분기 (속보)GDP QoQ", True, "US"),
                _it("미국 12월 PCE 물가지수 YoY", True, "US"),
                _it("미국 12월 PCE 근원물가지수 YoY", True, "US"),
            ], [
                _tag("회의", "FOMC 금리 결정 (오전 4시)"),
                _tag("실적", "삼성전자 4분기 확정 실적"),
                _tag("실적", "SK하이닉스, 현대차, 인텔"),
            ], important=True),
            "29": _day("", [
                _it("미국 1월 캔자스시티 제조업활동 · 시카고 PMI", False, "US"),
                _it("일본 1월 도쿄 CPI YoY", False, "JP"),
                _it("EU 4분기 GDP QoQ", False, "EU"),
            ], [
                _tag("실적", "LG전자(확정), LG에너지솔루션, POSCO홀딩스"),
            ]),
        },
    },

    "2027-02": {
        "ym": "2027-02",
        "year": 2027,
        "month": 2,
        "title": "2027년 2월 증시 캘린더",
        "sourceNote": "연준(Fed)·한국은행·ECB·BOE·BLS·BEA·MSCI 공식 2027년 확정 일정 기반",
        "majorEvents": [
            {"day": 4,  "text": "ECB·BOE 통화정책회의 금리 결정", "imp": True},
            {"day": 5,  "text": "미국 1월 고용보고서 · 중국 춘절 휴장 시작(~13일)", "imp": True},
            {"day": 8,  "text": "설 연휴 국내증시 휴장 (~9일 대체공휴일)", "imp": True},
            {"day": 10, "text": "MSCI 2월 분기 리뷰 결과 발표", "imp": False},
            {"day": 11, "text": "미국 1월 CPI · 국내 옵션 만기일", "imp": True},
            {"day": 15, "text": "미국 증시 휴장 (대통령의 날)", "imp": False},
            {"day": 18, "text": "미국 1월 FOMC 의사록 공개 (오전 4시)", "imp": True},
            {"day": 24, "text": "엔비디아(NVIDIA) FY27 4분기 실적 (새벽)", "imp": True},
            {"day": 25, "text": "한국은행 금통위 · 미국 4Q GDP(잠정)·1월 PCE", "imp": True},
            {"day": 26, "text": "MSCI 2월 정기변경 장마감 리밸런싱", "imp": False},
        ],
        "nextMonthLabel": "3월 주요 일정",
        "nextMonthPreview": [
            {"dateLabel": "1일",  "text": "삼일절 국내 휴장 · MWC 2027 개막 (~4일)", "imp": True},
            {"dateLabel": "4일",  "text": "중국 양회 개막 (정협 4일 · 전인대 5일)", "imp": True},
            {"dateLabel": "5일",  "text": "미국 2월 고용보고서", "imp": True},
            {"dateLabel": "10일", "text": "미국 2월 소비자물가지수(CPI)", "imp": True},
            {"dateLabel": "11일", "text": "한국 선물·옵션 동시 만기일 (네 마녀의 날)", "imp": True},
            {"dateLabel": "14일", "text": "미국 서머타임 개시 (밤 10:30 개장)", "imp": False},
            {"dateLabel": "15일", "text": "NVIDIA GTC 2027 개막 (~18일, 산호세)", "imp": True},
            {"dateLabel": "18일", "text": "FOMC(점도표)·BOJ·ECB·BOE 4대 중앙은행 슈퍼데이", "imp": True},
            {"dateLabel": "26일", "text": "미국·유럽 증시 휴장 (성금요일)", "imp": False},
            {"dateLabel": "31일", "text": "미국 4Q GDP(확정)·2월 PCE 물가지수", "imp": True},
        ],
        "weeklySummaries": [
            {
                "week": "1주", "title": "미국 고용 · ECB/BOE",
                "bullets": [
                    {"head": "① 한국 1월 수출입", "sub": "1일 산업부 1월 수출입 잠정치 발표"},
                    {"head": "② ECB·BOE 금리결정", "sub": "4일 유로존·영국 통화정책회의"},
                    {"head": "③ 미국 1월 고용보고서", "sub": "5일 비농업고용·실업률·임금 + 연간 벤치마크 수정"},
                    {"head": "④ 빅테크 4Q 실적", "sub": "알파벳·아마존·AMD 등 실적 이어짐"},
                ],
            },
            {
                "week": "2주", "title": "설 연휴 · 미국 CPI",
                "bullets": [
                    {"head": "① 설 연휴 휴장", "sub": "8~9일 국내증시 휴장 (설날 7일 일요일 → 9일 대체휴일)"},
                    {"head": "② MSCI 2월 리뷰", "sub": "10일 분기 리뷰 편출입 결과 발표"},
                    {"head": "③ 미국 1월 CPI·PPI", "sub": "11일 CPI, 12일 PPI 연초 가격인상 효과 점검"},
                    {"head": "④ 한국 옵션 만기", "sub": "11일 2월물 옵션 만기일"},
                ],
            },
            {
                "week": "3주", "title": "1월 FOMC 의사록",
                "bullets": [
                    {"head": "① 미국 증시 휴장", "sub": "15일 대통령의 날 (Presidents' Day)"},
                    {"head": "② 1월 FOMC 의사록", "sub": "18일 새벽 연준 위원 매파/비둘기 스탠스 확인"},
                    {"head": "③ 관세청 1월 확정", "sub": "15~16일경 반도체·기판·9대 섹터 확정 수출단가 공개"},
                    {"head": "④ 미국 옵션 만기", "sub": "19일 미국 월간 옵션 만기일"},
                ],
            },
            {
                "week": "4주", "title": "한은 금통위 · 엔비디아",
                "bullets": [
                    {"head": "① 엔비디아 실적", "sub": "24일 새벽 FY27 4분기 실적·차세대 AI GPU 가이던스"},
                    {"head": "② 한국은행 금통위", "sub": "25일 기준금리 결정 + 2027년 수정 경제전망"},
                    {"head": "③ 미국 1월 PCE·GDP", "sub": "25일 4분기 GDP(잠정)·1월 근원 PCE 동시 발표"},
                    {"head": "④ MSCI 리밸런싱", "sub": "26일 장마감 패시브 자금 유출입 반영"},
                ],
            },
        ],
        "satComments": {
            "6": {
                "title": "2월 전망 & ECB·BOE",
                "body": "2월 첫 주에는 4일 ECB·BOE 통화정책회의와 5일 미국 1월 고용보고서가 핵심 분수령. 특히 1월 고용보고서에는 연례 벤치마크 수정이 반영되어 변동성이 커질 수 있음. 5일부터 중국 춘절 장기 연휴(~13일), 8~9일 한국 설 연휴로 아시아 증시 거래 공백이 발생하므로 연휴 전 포지션 관리가 중요.",
            },
            "13": {
                "title": "미국 1월 CPI & MSCI 리뷰",
                "body": "연휴 직후인 10일 MSCI 2월 분기 리뷰 결과 발표와 11일 미국 1월 소비자물가지수(CPI)·국내 옵션 만기가 겹치며 수급 변동성 확대 구간. 1월 CPI는 기업들의 연초 가격 인상(January effect)과 가중치 개편이 반영되는 첫 지표로, 3월 FOMC 점도표 방향성을 가늠할 핵심 변수.",
            },
            "20": {
                "title": "1월 FOMC 의사록 점검",
                "body": "18일 새벽 공개되는 1월 FOMC 의사록에서는 추가 금리 인상 속도 및 최종금리 수준에 대한 위원 간 이견 여부와 연준 소통 개편 논의가 핵심 체크포인트. 15일 전후 공개되는 관세청 1월 확정치(메모리·기판·전력기기·화장품 수출단가)와 미국 1월 소매판매로 1분기 실적 모멘텀 점검.",
            },
            "27": {
                "title": "한국은행 금통위 & 엔비디아 실적",
                "body": "2월 마지막 주는 24일 새벽 엔비디아 FY27 4분기 실적과 25일 한국은행 금통위(수정 경제전망 포함)·미국 1월 PCE 물가가 집중된 슈퍼 위크. 엔비디아의 AI 인프라 CapEx·차세대 플랫폼 수요 가이던스가 국내 반도체·기판·전력기기 밸류체인 전반의 방향을 좌우하며, 26일 MSCI 리밸런싱 수급까지 주시 필요.",
            },
        },
        "days": {
            "1": _day("한국 1월 수출입 · ISM 제조업", [
                _it("한국 1월 무역수지 · 수출/입 YoY", True, "KR"),
                _it("한국·미국·중국 1월 제조업 PMI", False, "US"),
                _it("미국 1월 ISM 제조업 PMI", True, "US"),
            ], important=True),
            "2": _day("한국 CPI · 미 JOLTS", [
                _it("한국 1월 소비자물가지수(CPI) YoY", True, "KR"),
                _it("미국 12월 JOLTS 구인건수", True, "US"),
            ], [
                _tag("회의", "호주 중앙은행(RBA) 금리 결정"),
            ]),
            "3": _day("ADP 고용 · ISM 서비스업", [
                _it("한국 1월 외환보유액", False, "KR"),
                _it("미국 1월 ADP 고용변화", True, "US"),
                _it("미국 1월 ISM 서비스업 PMI", True, "US"),
                _it("EU 1월 (속보)소비자물가지수 YoY", False, "EU"),
            ], [
                _tag("실적", "알파벳(구글), AMD, 퀄컴 (예정)"),
            ]),
            "4": _day("ECB · BOE 금리결정", [
                _it("미국 12월 공장주문 MoM", False, "US"),
            ], [
                _tag("회의", "ECB 통화정책회의 금리 결정"),
                _tag("회의", "영국 BOE 통화정책회의 금리 결정"),
                _tag("실적", "아마존(Amazon) 4분기 실적 (예정)"),
            ], important=True),
            "5": _day("미국 1월 고용보고서", [
                _it("미국 1월 고용보고서 (비농업고용·실업률·임금상승률)", True, "US"),
                _it("한국 12월 BOP 경상수지", False, "KR"),
                _it("미국 2월 (잠정)미시간 소비자신뢰·기대인플레이션", False, "US"),
            ], [
                _tag("휴장", "중국 춘절 연휴 휴장 시작 (~2/13)"),
            ], important=True),
            "8": _day("설 연휴 휴장", [], [
                _tag("휴장", "한국 증시 휴장 (설 연휴)"),
                _tag("휴장", "중국 증시 휴장 (춘절)"),
            ], important=True),
            "9": _day("설 대체공휴일 휴장", [
                _it("미국 1월 NFIB 중소기업 낙관지수", False, "US"),
            ], [
                _tag("휴장", "한국 증시 휴장 (설날 대체공휴일)"),
                _tag("휴장", "중국 증시 휴장 (춘절)"),
            ], important=True),
            "10": _day("MSCI 2월 리뷰 · 중국 CPI", [
                _it("한국 1월 실업률", True, "KR"),
                _it("중국 1월 소비자·생산자물가지수 YoY", False, "CN"),
            ], [
                _tag("증시", "MSCI 2월 분기 리뷰 결과 발표"),
                _tag("실적", "TSMC 1월 월매출 발표"),
                _tag("휴장", "중국 증시 휴장 (춘절)"),
            ], important=True),
            "11": _day("미국 1월 CPI · 국내 옵션만기", [
                _it("미국 1월 소비자물가지수(CPI) YoY", True, "US"),
                _it("미국 1월 근원 소비자물가지수 YoY", True, "US"),
                _it("한국 2월 1~10일 수출/입 YoY", True, "KR"),
            ], [
                _tag("증시", "한국 옵션 만기일"),
                _tag("휴장", "일본 (건국기념일) · 중국 (춘절)"),
            ], important=True),
            "12": _day("미국 1월 PPI", [
                _it("미국 1월 생산자물가지수(PPI) YoY", True, "US"),
                _it("한국 1월 수출·수입물가지수 YoY", False, "KR"),
                _it("EU 4분기 GDP(잠정) QoQ", False, "EU"),
            ], [
                _tag("휴장", "중국 증시 휴장 (춘절 ~13일)"),
            ], important=True),
            "15": _day("미국 휴장 (대통령의 날)", [
                _it("일본 4분기 GDP(속보) QoQ", False, "JP"),
                _it("한국 1월 관세청 품목별 확정 수출입 (전후 공개)", True, "KR"),
            ], [
                _tag("휴장", "미국 증시 휴장 (대통령의 날)"),
            ]),
            "16": _day("미국 1월 소매판매", [
                _it("미국 1월 소매판매 MoM", True, "US"),
                _it("미국 1월 산업생산 MoM", True, "US"),
                _it("미국 2월 뉴욕 엠파이어스테이트 제조업지수", False, "US"),
            ], important=True),
            "17": _day("", [
                _it("미국 1월 주택착공·건축허가", False, "US"),
                _it("미국 1월 수입·수출물가지수 YoY", False, "US"),
            ]),
            "18": _day("1월 FOMC 의사록 공개", [
                _it("한국 1월 생산자물가지수(PPI) YoY", True, "KR"),
                _it("미국 1월 기존주택매매 · 필라델피아 연준 지수", False, "US"),
            ], [
                _tag("공개", "미국 1월 FOMC 의사록 공개 (오전 4시)"),
            ], important=True),
            "19": _day("미국 옵션만기 · 일본 CPI", [
                _it("일본 1월 전국 소비자물가지수 YoY", True, "JP"),
                _it("미국 2월 (잠정)S&P 제조업/서비스업 PMI", False, "US"),
                _it("미국 2월 (최종)미시간 소비자신뢰지수", False, "US"),
            ], [
                _tag("증시", "미국 옵션 만기일"),
            ]),
            "22": _day("중국 LPR · 한국 20일 수출", [
                _it("한국 2월 1~20일 수출/입 YoY", True, "KR"),
            ], [
                _tag("회의", "중국 2월 1년·5년 LPR 금리 결정"),
            ]),
            "23": _day("미 소비자기대지수", [
                _it("미국 2월 컨퍼런스보드 소비자기대지수", True, "US"),
                _it("미국 12월 케이스실러 주택가격지수", False, "US"),
            ], [
                _tag("휴장", "일본 증시 휴장 (천황탄생일)"),
            ]),
            "24": _day("엔비디아 4Q 실적", [
                _it("한국 2월 소비자심리지수", False, "KR"),
                _it("미국 1월 내구재 주문 MoM", False, "US"),
            ], [
                _tag("실적", "엔비디아(NVIDIA) FY27 4분기 실적 (한국 새벽)"),
            ], important=True),
            "25": _day("한은 금통위 · 미국 1월 PCE", [
                _it("미국 4분기 (잠정)GDP QoQ", True, "US"),
                _it("미국 1월 PCE 물가지수 · 근원 PCE YoY", True, "US"),
                _it("한국 1월 산업활동동향(통계청 반도체 재고순환)", True, "KR"),
            ], [
                _tag("회의", "한국은행 금융통화위원회 · 수정 경제전망"),
            ], important=True),
            "26": _day("MSCI 정기변경 반영", [
                _it("일본 2월 도쿄 CPI YoY", False, "JP"),
                _it("미국 2월 시카고 PMI", False, "US"),
            ], [
                _tag("증시", "MSCI 2월 정기변경 장마감 리밸런싱"),
            ], important=True),
        },
    },

    "2027-03": {
        "ym": "2027-03",
        "year": 2027,
        "month": 3,
        "title": "2027년 3월 증시 캘린더",
        "sourceNote": "연준(Fed)·BOJ·ECB·BOE·BLS·BEA·MWC·NVIDIA GTC 공식 2027년 확정 일정 기반",
        "majorEvents": [
            {"day": 1,  "text": "삼일절 국내 휴장 · MWC 2027 개막 (~4일)", "imp": True},
            {"day": 4,  "text": "중국 양회(전국정협 4일 · 전인대 5일) 개막", "imp": True},
            {"day": 5,  "text": "미국 2월 고용보고서", "imp": True},
            {"day": 10, "text": "미국 2월 소비자물가지수(CPI)", "imp": True},
            {"day": 11, "text": "한국 선물·옵션 동시 만기일 (네 마녀의 날)", "imp": True},
            {"day": 14, "text": "미국 서머타임 개시 (한국시간 밤 10:30 개장)", "imp": False},
            {"day": 15, "text": "NVIDIA GTC 2027 개막 (~18일, 미국 산호세)", "imp": True},
            {"day": 18, "text": "FOMC(점도표)·BOJ·ECB·BOE 4대 중앙은행 슈퍼데이", "imp": True},
            {"day": 19, "text": "미국 선물·옵션 동시 만기일 (네 마녀의 날)", "imp": True},
            {"day": 26, "text": "미국·유럽 증시 휴장 (성금요일 · Good Friday)", "imp": False},
            {"day": 31, "text": "미국 4Q GDP(확정)·2월 PCE 물가지수", "imp": True},
        ],
        "nextMonthLabel": "4월 주요 일정",
        "nextMonthPreview": [
            {"dateLabel": "1일",  "text": "한국 3월 수출입 잠정치 · 미 ISM 제조업 PMI", "imp": True},
            {"dateLabel": "2일",  "text": "미국 3월 고용보고서", "imp": True},
            {"dateLabel": "7일",  "text": "삼성전자 1분기 잠정 실적 (전후)", "imp": True},
            {"dateLabel": "9일",  "text": "한국은행 금융통화위원회 금리 결정", "imp": True},
            {"dateLabel": "14일", "text": "미국 3월 소비자물가지수(CPI)", "imp": True},
            {"dateLabel": "28일", "text": "BOJ 금리결정(전망) · 4월 FOMC 결과 (29일 새벽)", "imp": True},
            {"dateLabel": "29일", "text": "ECB·BOE 통화정책회의 금리 결정", "imp": True},
        ],
        "weeklySummaries": [
            {
                "week": "1주", "title": "MWC · 양회 · 미 고용",
                "bullets": [
                    {"head": "① 삼일절 & MWC 2027", "sub": "1일 국내 휴장 · 바르셀로나 MWC 2027 (~4일)"},
                    {"head": "② 중국 양회 개막", "sub": "4일 정협 · 5일 전인대(2027년 성장률·부양책 목표)"},
                    {"head": "③ 미국 2월 고용보고서", "sub": "5일 3월 FOMC 직전 마지막 고용 지표"},
                    {"head": "④ 연준 베이지북", "sub": "4일 새벽 경기·물가 지역보고서 공개"},
                ],
            },
            {
                "week": "2주", "title": "미국 CPI · 네 마녀의 날",
                "bullets": [
                    {"head": "① 미국 2월 CPI·PPI", "sub": "10일 CPI · 12일 PPI — FOMC 직전 최종 물가 점검"},
                    {"head": "② 한국 동시 만기일", "sub": "11일 코스피200 선물·옵션 동시 만기"},
                    {"head": "③ TSMC 2월 매출", "sub": "10일 AI 반도체 월간 수요 바로미터"},
                    {"head": "④ 미국 서머타임", "sub": "14일(일)부터 미국장 개장 1시간 앞당겨짐"},
                ],
            },
            {
                "week": "3주", "title": "GTC · 4대 중앙은행 슈퍼데이",
                "bullets": [
                    {"head": "① NVIDIA GTC 2027", "sub": "15~18일 산호세 — AI·로보틱스·차세대 GPU 로드맵"},
                    {"head": "② 3월 FOMC (점도표)", "sub": "18일 오전 3시 금리 결정 & SEP 점도표 수정 공개"},
                    {"head": "③ BOJ·ECB·BOE 동시 결정", "sub": "18일 일본·유럽·영국 중앙은행 연쇄 금리 결정"},
                    {"head": "④ 미국 동시 만기일", "sub": "19일 미국 선물·옵션 동시 만기(네 마녀의 날)"},
                ],
            },
            {
                "week": "4주", "title": "주총 시즌 · 성금요일 휴장",
                "bullets": [
                    {"head": "① 중국 3월 LPR", "sub": "22일 중국 사실상 기준금리 결정"},
                    {"head": "② 국내 정기 주총 집중", "sub": "삼성전자·SK하이닉스·현대차 등 주주환원·배당 확정"},
                    {"head": "③ 미국·유럽 휴장", "sub": "26일 성금요일(Good Friday) 글로벌 휴장"},
                    {"head": "④ 한국 20일 수출", "sub": "22일 3월 1~20일 수출입 잠정치"},
                ],
            },
            {
                "week": "5주", "title": "미국 PCE · 1분기 결산",
                "bullets": [
                    {"head": "① 미국 2월 PCE·GDP", "sub": "31일 4분기 GDP(확정)·2월 근원 PCE 동시 발표"},
                    {"head": "② 한국 산업활동동향", "sub": "31일 통계청 2월 반도체 출하·재고 확정치"},
                    {"head": "③ 중국 3월 PMI", "sub": "31일 국가통계국 제조업·비제조업 PMI"},
                ],
            },
        ],
        "satComments": {
            "6": {
                "title": "3월 전망 & 중국 양회·MWC",
                "body": "3월은 연중 최대 매크로·테크 이벤트가 몰린 분기 전환점. 1~4일 MWC 2027(통신·AI 디바이스)과 4~5일 중국 양회(전인대 2027 성장률 목표 및 내수·테크 부양 강도)로 문을 연 뒤, 5일 미국 2월 고용보고서가 3월 FOMC 점도표의 1차 분수령 역할.",
            },
            "13": {
                "title": "미국 2월 CPI & 네 마녀의 날",
                "body": "10일 미국 2월 CPI와 12일 PPI는 18일 FOMC 점도표(SEP) 직전의 마지막 물가 성적표. 11일 한국 선물·옵션 동시 만기일(네 마녀의 날)과 맞물려 기관·외국인 차익거래 수급 변동성에 유의. 14일(일)부터 미국 서머타임이 적용되어 15일부터 미국 정규장은 밤 10시 30분 개장.",
            },
            "20": {
                "title": "3월 FOMC 점도표 & NVIDIA GTC",
                "body": "1분기 최대 하이라이트 주간. 15~18일 NVIDIA GTC 2027에서 공개되는 차세대 AI 칩·에이전틱 AI·피지컬 AI 로드맵이 반도체·기판·전력기기 주가를 자극하고, 18일 하루 동안 미국 FOMC(점도표 포함)·일본 BOJ·유럽 ECB·영국 BOE 4대 중앙은행이 연쇄 금리 결정을 발표해 글로벌 채권·환율 변동성 정점.",
            },
            "27": {
                "title": "주총 시즌 & 1분기 마감(PCE)",
                "body": "4주차는 국내 주요 상장사 정기 주주총회(밸류업·배당·자사주 소각) 집중 주간이며, 26일 미국·유럽 증시는 성금요일(Good Friday) 휴장. 31일 미국 2월 근원 PCE 물가지수와 4분기 GDP 확정치, 한국 통계청 2월 반도체 출하·재고 확정치 발표로 1분기를 마무리하며 4월 1분기 실적 시즌으로 전환.",
            },
        },
        "days": {
            "1": _day("삼일절 휴장 · MWC 2027", [
                _it("한국 2월 무역수지 · 수출/입 YoY", True, "KR"),
                _it("미국 2월 ISM 제조업 PMI", True, "US"),
                _it("중국 2월 제조업 PMI", False, "CN"),
            ], [
                _tag("휴장", "한국 증시 휴장 (삼일절)"),
                _tag("행사", "MWC 2027 바르셀로나 (~4일)"),
            ], important=True),
            "2": _day("EU 2월 CPI", [
                _it("EU 2월 (속보)소비자물가지수 YoY", False, "EU"),
                _it("한국 2월 S&P 제조업 PMI", False, "KR"),
            ]),
            "3": _day("ADP 고용 · ISM 서비스업", [
                _it("미국 2월 ADP 고용변화", True, "US"),
                _it("미국 2월 ISM 서비스업 PMI", True, "US"),
                _it("한국 2월 외환보유액", False, "KR"),
            ]),
            "4": _day("중국 양회 개막 · 베이지북", [
                _it("한국 2월 소비자물가지수(CPI) YoY", True, "KR"),
                _it("한국 4분기 GDP(잠정) QoQ", False, "KR"),
            ], [
                _tag("정치", "중국 양회(전국정협) 개막"),
                _tag("공개", "연준 베이지북 공개 (새벽)"),
            ], important=True),
            "5": _day("미국 2월 고용보고서 · 전인대", [
                _it("미국 2월 고용보고서 (비농업고용·실업률·임금상승률)", True, "US"),
                _it("한국 1월 BOP 경상수지", False, "KR"),
            ], [
                _tag("정치", "중국 전인대 개막 (2027 성장률·재정 목표 발표)"),
            ], important=True),
            "8": _day("중국 1~2월 수출입", [
                _it("중국 1~2월 합산 수출/입 YoY · 무역수지", True, "CN"),
                _it("일본 4분기 GDP(확정) QoQ", False, "JP"),
            ]),
            "9": _day("미국 JOLTS", [
                _it("미국 1월 JOLTS 구인건수", True, "US"),
                _it("미국 2월 NFIB 중소기업 낙관지수", False, "US"),
            ]),
            "10": _day("미국 2월 CPI · TSMC 매출", [
                _it("미국 2월 소비자물가지수(CPI) YoY", True, "US"),
                _it("미국 2월 근원 소비자물가지수 YoY", True, "US"),
                _it("중국 2월 소비자·생산자물가지수 YoY", False, "CN"),
                _it("한국 2월 실업률", False, "KR"),
            ], [
                _tag("실적", "TSMC 2월 월매출 발표"),
            ], important=True),
            "11": _day("한국 네 마녀의 날", [
                _it("한국 3월 1~10일 수출/입 YoY", True, "KR"),
                _it("한국 2월 수출·수입물가지수 YoY", False, "KR"),
            ], [
                _tag("증시", "한국 선물·옵션 동시 만기일 (네 마녀의 날)"),
            ], important=True),
            "12": _day("미국 2월 PPI", [
                _it("미국 2월 생산자물가지수(PPI) YoY", True, "US"),
                _it("미국 3월 (잠정)미시간 소비자신뢰·기대인플레이션", False, "US"),
            ], important=True),
            "15": _day("NVIDIA GTC 2027 개막", [
                _it("중국 1~2월 소매판매·산업생산·고정자산투자", True, "CN"),
                _it("미국 2월 소매판매 MoM", True, "US"),
                _it("한국 2월 관세청 품목별 확정 수출입 공개", True, "KR"),
            ], [
                _tag("행사", "NVIDIA GTC 2027 개막 (~18일, 미국 산호세)"),
                _tag("증시", "미국 서머타임 첫 거래일 (밤 10:30 개장)"),
            ], important=True),
            "16": _day("미국 산업생산 · FOMC 1일차", [
                _it("미국 2월 산업생산 MoM · 주택착공", False, "US"),
                _it("미국 2월 수입·수출물가지수 YoY", False, "US"),
            ], [
                _tag("행사", "NVIDIA GTC 젠슨 황 키노트 (예정)"),
            ]),
            "17": _day("FOMC 2일차 · BOJ 1일차", [
                _it("EU 2월(확정) 소비자물가지수 YoY", False, "EU"),
                _it("미국 2월 기존주택매매", False, "US"),
            ], [
                _tag("회의", "FOMC·BOJ·ECB 통화정책회의 진행"),
            ]),
            "18": _day("4대 중앙은행 슈퍼데이", [], [
                _tag("회의", "미국 3월 FOMC 금리 결정 & 점도표(SEP) (오전 3시)"),
                _tag("회의", "일본 BOJ 통화정책회의 금리 결정"),
                _tag("회의", "유럽 ECB · 영국 BOE 금리 결정"),
            ], important=True),
            "19": _day("미국 네 마녀의 날 · 일본 CPI", [
                _it("일본 2월 전국 소비자물가지수 YoY", True, "JP"),
            ], [
                _tag("증시", "미국 선물·옵션 동시 만기일 (네 마녀의 날)"),
            ], important=True),
            "22": _day("중국 LPR · 한국 20일 수출", [
                _it("한국 3월 1~20일 수출/입 YoY", True, "KR"),
                _it("한국 2월 생산자물가지수(PPI) YoY", True, "KR"),
            ], [
                _tag("회의", "중국 3월 1년·5년 LPR 금리 결정"),
                _tag("휴장", "일본 증시 휴장 (춘분의 날 대체휴일)"),
            ]),
            "23": _day("국내 정기 주총 집중주간", [
                _it("미국 3월 리치몬드 연준 제조업지수", False, "US"),
            ], [
                _tag("증시", "국내 주요 대기업 정기 주주총회 집중 주간"),
            ]),
            "24": _day("미·유로존 잠정 PMI", [
                _it("미국 3월 (잠정)S&P 제조업/서비스업 PMI", True, "US"),
                _it("EU 3월 (잠정)제조업/서비스업 PMI", False, "EU"),
            ]),
            "25": _day("미국 내구재주문", [
                _it("한국 3월 소비자심리지수", False, "KR"),
                _it("미국 2월 내구재 주문 MoM", True, "US"),
            ]),
            "26": _day("미국·유럽 성금요일 휴장", [
                _it("일본 3월 도쿄 CPI YoY", False, "JP"),
                _it("미국 3월 (최종)미시간 소비자신뢰지수", False, "US"),
            ], [
                _tag("휴장", "미국·유럽 증시 휴장 (성금요일 · Good Friday)"),
            ], important=True),
            "29": _day("", [
                _it("미국 3월 댈러스 연준 제조업지수", False, "US"),
            ]),
            "30": _day("미 소비자기대지수", [
                _it("미국 3월 컨퍼런스보드 소비자기대지수", True, "US"),
                _it("미국 1월 FHFA·케이스실러 주택가격지수", False, "US"),
            ]),
            "31": _day("미국 2월 PCE · 4Q GDP 확정", [
                _it("미국 4분기 (확정)GDP QoQ", True, "US"),
                _it("미국 2월 PCE 물가지수 · 근원 PCE YoY", True, "US"),
                _it("한국 2월 산업활동동향 (통계청 반도체 출하·재고)", True, "KR"),
                _it("중국 3월 국가통계국 제조업·비제조업 PMI", True, "CN"),
            ], [
                _tag("증시", "1분기 말 결산 · 윈도드레싱"),
            ], important=True),
        },
    },
}


def _read_json(path):
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _build_month_weeks(year, month):
    """일요일(6) 시작 주별 날짜 배열 생성. 마지막 주가 일요일 하루만 남으면(예: 1/31, 2/28) 직전 일요일 칸에 병합(키움 캘린더 방식)."""
    cal = calendar.Calendar(firstweekday=6)  # Sunday first
    wks = cal.monthdayscalendar(year, month)
    extra_sun = None
    if len(wks) >= 2 and wks[-1][0] > 0 and all(x == 0 for x in wks[-1][1:]):
        extra_sun = wks[-1][0]
        wks = wks[:-1]
    return wks, extra_sun


def _merge_live_us_macro(months_out):
    """us_macro_indicators.json의 upcomingFeed·recentFeed·fedWatch를 캘린더에 자동 연동."""
    um = _read_json(US_MACRO_JSON)
    fed_watch = um.get("fedWatch") or {}
    live_by_date = {}

    for feed_key, is_actual in (("recentFeed", True), ("upcomingFeed", False)):
        for ev in (um.get(feed_key) or []):
            dt = str(ev.get("date") or "").strip()
            if len(dt) != 10 or dt[:7] not in months_out:
                continue
            unit = str(ev.get("unit") or "")
            dec = int(ev.get("decimals") if ev.get("decimals") is not None else 1)

            def _fv(v):
                if v is None:
                    return None
                try:
                    return f"{float(v):.{dec}f}{unit}"
                except Exception:
                    return str(v)

            rec = {
                "id": ev.get("indicatorId") or "",
                "label": ev.get("shortKo") or ev.get("title") or "",
                "timeKst": str(ev.get("dateKst") or "")[11:16],
                "actual": _fv(ev.get("actual")),
                "forecast": _fv(ev.get("forecast")),
                "previous": _fv(ev.get("previous")),
                "isActual": is_actual and ev.get("actual") is not None,
            }
            live_by_date.setdefault(dt, []).append(rec)

    for dt, recs in live_by_date.items():
        ym = dt[:7]
        day_str = str(int(dt[8:10]))
        m_obj = months_out.get(ym)
        if not m_obj:
            continue
        d_obj = m_obj["days"].setdefault(day_str, _day())
        # 중복 id 제거
        seen = set()
        dedup = []
        for r in recs:
            k = (r["id"], r["label"])
            if k in seen:
                continue
            seen.add(k)
            dedup.append(r)
        d_obj["liveMacro"] = dedup

    fw_summary = None
    if fed_watch and fed_watch.get("nextMeeting"):
        nm = fed_watch["nextMeeting"]
        fw_summary = {
            "targetBand": fed_watch.get("targetBand") or "",
            "nextDate": nm.get("date") or "",
            "impliedRate": nm.get("impliedRate"),
            "hikePct": nm.get("stepHikePct"),
            "holdPct": nm.get("stepHoldPct"),
            "cutPct": nm.get("stepCutPct"),
            "updatedAt": fed_watch.get("updatedAt") or "",
        }
    return fw_summary


def _merge_custom_overrides(months_out):
    """선택적 market_calendar_custom.json 파일이 있으면 추가 일정 자동 병합."""
    custom = _read_json(CUSTOM_JSON)
    if not custom:
        return 0
    added = 0
    for ev in (custom.get("events") or []):
        dt = str(ev.get("date") or "").strip()
        if len(dt) != 10 or dt[:7] not in months_out:
            continue
        ym = dt[:7]
        day_str = str(int(dt[8:10]))
        d_obj = months_out[ym]["days"].setdefault(day_str, _day())
        kind = str(ev.get("kind") or "").strip()
        text = str(ev.get("text") or "").strip()
        if not text:
            continue
        if kind in ("회의", "실적", "행사", "증시", "휴장", "정치", "공개"):
            d_obj.setdefault("tags", []).append(_tag(kind, text))
        else:
            d_obj.setdefault("items", []).append(_it(text, bool(ev.get("imp")), str(ev.get("country") or "")))
        if ev.get("imp"):
            d_obj["important"] = True
        added += 1
    return added


def build_market_calendar():
    now_kst = datetime.now(KST)
    months_out = {}

    for ym, raw in MONTHS_DATA.items():
        m_copy = json.loads(json.dumps(raw, ensure_ascii=False))
        wks, extra_sun = _build_month_weeks(raw["year"], raw["month"])
        m_copy["weeks"] = wks
        if extra_sun:
            m_copy["extraLastSun"] = extra_sun
        months_out[ym] = m_copy

    fw_summary = _merge_live_us_macro(months_out)
    custom_cnt = _merge_custom_overrides(months_out)

    # 오늘 기준 가장 가까운 주요 이벤트 5개 (상단 D-Day 티커용)
    today_str = now_kst.strftime("%Y-%m-%d")
    upcoming_major = []
    for ym in sorted(months_out.keys()):
        m_obj = months_out[ym]
        for me in m_obj.get("majorEvents") or []:
            dt = f"{ym}-{int(me['day']):02d}"
            if dt >= today_str:
                d_diff = (datetime.strptime(dt, "%Y-%m-%d").date() - now_kst.date()).days
                upcoming_major.append({
                    "date": dt,
                    "ym": ym,
                    "day": int(me["day"]),
                    "dDay": d_diff,
                    "text": me["text"],
                    "imp": bool(me.get("imp")),
                })
    upcoming_major.sort(key=lambda x: (x["date"], not x["imp"]))

    sig_payload = {
        "order": sorted(months_out.keys()),
        "today": today_str,
        "fw": fw_summary,
        "customCnt": custom_cnt,
        "counts": {ym: len(m["days"]) for ym, m in months_out.items()},
    }
    data_sig = hashlib.sha256(
        json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")
    ).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "today": today_str,
        "dataSig": data_sig,
        "order": sorted(months_out.keys()),
        "weeklyFixed": WEEKLY_FIXED,
        "fedWatch": fw_summary,
        "upcomingMajor": upcoming_major[:8],
        "months": months_out,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(f"★ 증시 캘린더 생성 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, {len(months_out)}개월: {', '.join(out['order'])})")
    if upcoming_major:
        top3 = " | ".join(f"D-{u['dDay']} {u['date'][5:]} {u['text']}" for u in upcoming_major[:3])
        print(f"   · 임박 주요 일정: {top3}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    res = build_market_calendar()
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
