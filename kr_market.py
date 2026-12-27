# -*- coding: utf-8 -*-
"""
국내 시장 브리핑 · NXT(넥스트레이드) 프리/애프터마켓 집중 매수 · 45개 국내 섹터 강도 보드 수집기
=================================================================================================
- 네이버 증권 공식 API (별도 API 키·고정 IP 불필요 -> 로컬 PC 및 GitHub Actions에서 08:30 KST 자동 실행 가능)
- 코스피/코스닥 시총 상위 ~800종목 + 45개 국내 핵심 테마 구성 종목을 50종목씩 배치 폴링하여
  KRX 정규장 및 NXT(넥스트레이드 프리마켓 08:00~08:50 / 애프터마켓 15:30~20:00) 실시간 체결가·등락률·거래대금 수집
- 결과 저장: kr_market.json -> index.html 웹 대시보드 자동 반영 + GitHub 자동 업로드 + 텔레그램 알림

사용법:
  python kr_market.py             # 수집 -> kr_market.json -> index.html -> GitHub 업로드 + 텔레그램 알림
  python kr_market.py --no-push   # 웹페이지 생성까지만 수행 (GitHub 업로드/알림 생략)
"""

import json
import os
import re
import sys
import urllib.parse
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta
from email.utils import parsedate_to_datetime

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
KR_JSON_PATH = os.path.join(HERE, "kr_market.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
NAVER_HDR = {"User-Agent": UA, "Referer": "https://stock.naver.com/"}

# 국내 주요 지수 4종
KR_INDICES = [
    ("KOSPI", "코스피", "유가증권시장", "https://stock.naver.com/domestic/index/KOSPI/price"),
    ("KOSDAQ", "코스닥", "기술·성장주 시장", "https://stock.naver.com/domestic/index/KOSDAQ/price"),
    ("KPI200", "코스피 200", "국내 대표 대형주 200", "https://stock.naver.com/domestic/index/KPI200/price"),
]

# 45개 국내 핵심 테마·섹터 강도 보드 (미국 섹터 강도 보드와 동일 UX)
# (id, 테마명, 아이콘, Google뉴스검색어, [(종목코드, 종목명, 1줄 핵심설명), ...])
KR_THEME_BASKETS = [
    ("kr_semi_big", "반도체 대형·HBM", "🧩", "삼성전자 SK하이닉스 HBM 반도체 주가", [
        ("005930", "삼성전자", "글로벌 메모리(DRAM·낸드)·HBM·파운드리 대표 대장주"),
        ("000660", "SK하이닉스", "엔비디아 HBM 핵심 독주 · AI 메모리 글로벌 선도"),
        ("042700", "한미반도체", "HBM 필수 후공정 TC본더 글로벌 1위 장비사"),
        ("402340", "SK스퀘어", "SK하이닉스 최대주주(약 20%) · 반도체 지주 대장"),
        ("000990", "DB하이텍", "국내 대표 8인치 시스템반도체 파운드리 전문"),
        ("058470", "리노공업", "AI·모바일 반도체 테스트 소켓(리노핀) 글로벌 1위"),
    ]),
    ("kr_semi_equip", "반도체 전공정 장비", "🛠️", "주성엔지니어링 원익IPS 유진테크 HPSP 반도체장비", [
        ("403870", "HPSP", "첨단 미세공정 필수 고압수소어닐링(HPA) 장비 독점"),
        ("036930", "주성엔지니어링", "ALD(원자층증착) 반도체·디스플레이 핵심 장비사"),
        ("240810", "원익IPS", "삼성전자 핵심 증착(PECVD·ALD)·식각 전공정 장비"),
        ("084370", "유진테크", "메모리 반도체용 저압화학기상증착(LPCVD) 전문"),
        ("039030", "이오테크닉스", "반도체 레이저 어닐링·마커·그루빙 장비 선도"),
        ("095610", "테스", "반도체 낸드·D램 증착(PECVD)·건식식각 장비"),
    ]),
    ("kr_semi_osat", "반도체 후공정·소부장", "🔬", "하나마이크론 ISC 두산테스나 솔브레인 반도체 소부장", [
        ("095340", "ISC", "AI 서버·HBM용 실리콘 러버 테스트 소켓 글로벌 선도"),
        ("067310", "하나마이크론", "국내 대표 반도체 패키징·테스트(OSAT) 외주 전문"),
        ("131970", "두산테스나", "국내 1위 시스템반도체(CIS·AP) 웨이퍼 테스트 전문"),
        ("036830", "솔브레인", "반도체 식각액(불산)·CMP 슬러리 핵심 공정 소재"),
        ("357780", "솔브레인홀딩스", "반도체 소재·2차전지 전해액 지주사"),
    ]),
    ("kr_semi_substrate", "반도체 기판", "📟", "삼성전기 이수페타시스 대덕전자 심텍 코리아써키트 반도체기판 FC-BGA", [
        ("009150", "삼성전기", "AI 서버·빅테크용 FC-BGA 반도체 패키지기판 및 MLCC 글로벌 선도"),
        ("007660", "이수페타시스", "글로벌 빅테크 AI 가속기용 초다층 MLB·반도체 기판 핵심"),
        ("353200", "대덕전자", "AI·전장용 FC-BGA 및 메모리 패키지기판(BGA) 국내 대표"),
        ("222800", "심텍", "메모리 모듈 PCB·패키지기판(GDDR·SOCAMM) 글로벌 선도"),
        ("007810", "코리아써키트", "반도체 패키지기판(FC-BGA·BGA) 및 통신·HDI 기판 제조"),
        ("356860", "티엘비", "CXL·DDR5·기업용 SSD 메모리 모듈 PCB 전문 강자"),
    ]),
    ("kr_glass_sub", "유리 기판", "🪟", "SKC 필옵틱스 와이씨켐 유리기판 주가", [
        ("011790", "SKC", "자회사 앱솔릭스 세계 최초 AI용 반도체 유리기판 상용화"),
        ("161580", "필옵틱스", "유리기판 핵심 TGV(유리관통전극) 레이저 장비 선도"),
        ("112290", "와이씨켐", "반도체 유리기판 전용 포토레지스트·현상액 소재 개발"),
        ("204270", "제이앤티씨", "커버글라스 기술 기반 반도체 유리기판(TGV) 사업 확장"),
        ("078150", "HB테크놀러지", "반도체 유리기판 외관 검사·리페어 장비 공급"),
    ]),
    ("kr_optical", "광통신·AI 네트워크", "🔦", "오이솔루션 대한광통신 쏠리드 광통신 주가", [
        ("138080", "오이솔루션", "AI 데이터센터·5G용 초고속 광트랜시버 국내 대표"),
        ("010170", "대한광통신", "광섬유·광케이블 일괄생산 · AI 데이터센터 광케이블 수혜"),
        ("050890", "쏠리드", "북미·유럽 중계기(DAS)·오픈랜 통신장비 수출 강자"),
        ("032500", "케이엠더블유", "5G 기지국 안테나·필터(MMR) 통신장비 전문"),
        ("218410", "RFHIC", "질화갈륨(GaN) 전력증폭기 · 방산 레이더·통신 핵심"),
    ]),
    ("kr_power_grid", "전력기기·변압기", "🏗️", "HD현대일렉트릭 효성중공업 LS일렉트릭 산일전기", [
        ("267260", "HD현대일렉트릭", "북미 초고압 변압기·AI 데이터센터 전력망 대장주"),
        ("298040", "효성중공업", "초고압 변압기·차단기 북미·유럽 수주 급증 수혜"),
        ("010120", "LS ELECTRIC", "배전반·초고압 변압기·미국 빅테크 데이터센터 배전"),
        ("062040", "산일전기", "특수변압기·신재생·북미 전력망용 변압기 고수익 강자"),
        ("001440", "대한전선", "초고압 전력케이블·해저케이블 글로벌 전력망 수주"),
        ("103590", "일진전기", "초고압 변압기·전력케이블 동시 보유 종합 중전기"),
    ]),
    ("kr_nuclear", "원자력·SMR", "☢️", "두산에너빌리티 한전기술 우리기술 원전 SMR", [
        ("034020", "두산에너빌리티", "원전 주기기·미국 뉴스케일/X에너지 SMR 핵심 제작사"),
        ("052690", "한전기술", "국내 원전 종합설계·원자로계통설계 독점 공기업"),
        ("000720", "현대건설", "대형 원전·미국 홀텍 SMR 시공 글로벌 원전 건설 대장"),
        ("051600", "한전KPS", "원자력·화력 발전설비 정비 전문 공기업"),
        ("032820", "우리기술", "원전 핵심 제어계측시스템(MMIS) 국산화 공급"),
        ("105840", "우진", "원자력 발전소용 핵심 계측기(ICI 등) 독점 공급"),
    ]),
    ("kr_defense", "방산·K-방산", "🛡️", "한화에어로스페이스 현대로템 LIG 방산 주가", [
        ("012450", "한화에어로스페이스", "K9 자주포·천무·항공엔진·우주발사체 K-방산 대장주"),
        ("064350", "현대로템", "K2 전차 폴란드·중동 대규모 수출 및 철도차량"),
        ("079550", "LIG디펜스앤에어로스페이스", "천궁-II 지대공 유도무기·정밀타격 방산 핵심"),
        ("047810", "한국항공우주", "KF-21 전투기·FA-50 경공격기·우주위성 국내 유일 완제기"),
        ("272210", "한화시스템", "AESA 레이더·방산전자·저궤도 위성통신(원웹) 핵심"),
        ("103140", "풍산", "대구경 탄약 수출 급증 및 구리(신동) 사업 병행"),
    ]),
    ("kr_ship", "조선·해양·LNG선", "🚢", "HD한국조선해양 한화오션 삼성중공업 조선주", [
        ("009540", "HD한국조선해양", "글로벌 1위 조선 지주사 · LNG선·친환경선 수주 선도"),
        ("329180", "HD현대중공업", "초대형 LNG선·특수선(함정)·선박엔진 글로벌 1위"),
        ("042660", "한화오션", "LNG선·미 해군 함정 MRO·잠수함·해양플랜트 강자"),
        ("010140", "삼성중공업", "FLNG(부유식 액화천연가스 설비) 글로벌 독보적 경쟁력"),
        ("443060", "HD현대마린솔루션", "친환경 선박 개조·AM(애프터마켓) 고마진 조선 서비스 1위"),
        ("082740", "한화엔진", "선박용 저속 디젤·이중연료(DF) 친환경 추진엔진 전문"),
    ]),
    ("kr_battery", "2차전지 셀·소재", "🔋", "LG에너지솔루션 삼성SDI 에코프로비엠 2차전지", [
        ("373220", "LG에너지솔루션", "글로벌 전기차·북미 ESS 배터리 국내 시총 1위 셀 제조"),
        ("006400", "삼성SDI", "각형 프리미엄 배터리·ESS·전고체(ASB) 배터리 선도"),
        ("247540", "에코프로비엠", "하이니켈 양극재 글로벌 선도 · 코스닥 2차전지 대장"),
        ("003670", "포스코퓨처엠", "국내 유일 양극재·음극재(인조흑연) 동시 생산 소재사"),
        ("066970", "엘앤에프", "테슬라향 하이니켈 NCMA 양극재 핵심 공급사"),
        ("086520", "에코프로", "에코프로비엠·머티리얼즈 보유 2차전지 수직계열 지주"),
    ]),
    ("kr_solid_bat", "전고체·차세대 배터리", "⚡", "이수스페셜티케미컬 레이크머티리얼즈 전고체 배터리", [
        ("006400", "삼성SDI", "2027년 양산 목표 황화물계 전고체 배터리 국내 최선두"),
        ("457190", "이수스페셜티케미컬", "황화물계 전고체 핵심 원료 황화리튬(Li2S) 국내 선도"),
        ("281740", "레이크머티리얼즈", "반도체 전구체 및 전고체 배터리용 황화리튬 소재 확장"),
        ("278280", "천보", "차세대 2차전지 특수 전해질(LiFSI 등) 소재 전문"),
        ("348370", "엔켐", "북미 현지 공장 보유 글로벌 2차전지 전해액 핵심"),
    ]),
    ("kr_ess", "ESS·전력저장장치", "🔌", "서진시스템 한중엔시에스 LG에너지솔루션 ESS", [
        ("373220", "LG에너지솔루션", "북미 AI 데이터센터·전력망용 LFP ESS 배터리 대량 수주"),
        ("178320", "서진시스템", "글로벌 1위 플루언스향 ESS 함체·인클로저 핵심 공급"),
        ("107640", "한중엔시에스", "삼성SDI향 수냉식 ESS 냉각모듈(Chiller·HVAC) 공급"),
        ("006400", "삼성SDI", "삼성 배터리 박스(SBB) 북미 유틸리티 ESS 고속 성장"),
        ("010120", "LS ELECTRIC", "ESS 전력변환장치(PCS) 및 배전 통합 솔루션"),
    ]),
    ("kr_robot", "로봇·휴머노이드", "🤖", "레인보우로보틱스 두산로보틱스 로보티즈 로봇주", [
        ("277810", "레인보우로보틱스", "삼성전자 자회사 · 휴머노이드·협동로봇 국내 대장주"),
        ("454910", "두산로보틱스", "글로벌 상위권 협동로봇 라인업 및 북미 자동화 확장"),
        ("108490", "로보티즈", "로봇 핵심 관절 액추에이터(다이나믹셀)·자율주행 로봇"),
        ("058610", "에스피지", "로봇용 정밀감속기(SH/SR) 국산화 선도 핵심 부품사"),
        ("090710", "휴림로봇", "산업용 직교·스카라 로봇 및 스마트팩토리 자동화"),
        ("348340", "뉴로메카", "협동로봇·자율이동로봇(AMR)·F&B 자동화 전문"),
    ]),
    ("kr_auto", "자동차·전장·자율주행", "🚗", "현대차 기아 현대모비스 현대오토에버 주가", [
        ("005380", "현대차", "글로벌 Top3 완성차 · 하이브리드·보스턴다이내믹스 로봇"),
        ("000270", "기아", "글로벌 고수익 완성차 · RV·HEV·EV 라인업 강점"),
        ("012330", "현대모비스", "현대차그룹 핵심 전동화·자율주행 모듈 및 A/S 부품"),
        ("307950", "현대오토에버", "현대차그룹 차량용 SW(모빌진)·자율주행 정밀지도·SDV"),
        ("204320", "HL만도", "자율주행 조향(SbW)·제동(EMB) 핵심 전장 부품사"),
        ("005850", "에스엘", "글로벌 완성차용 LED 헤드램프·전동화 부품 강자"),
    ]),
    ("kr_space_drone", "우주항공·드론", "🚀", "쎄트렉아이 AP위성 한화시스템 우주항공 주가", [
        ("012450", "한화에어로스페이스", "누리호 체계종합기업 · 한국판 스페이스X 주도"),
        ("047810", "한국항공우주", "차세대 중형위성·군 정찰위성·발사체 체계 개발"),
        ("099320", "쎄트렉아이", "초고해상도 지구관측 인공위성 본체·탑재체 수출 강자"),
        ("211270", "AP위성", "위성통신 단말기·다누리 달 탐사 탑재컴퓨터 개발"),
        ("010820", "퍼스텍", "방산 유도무기·드론·무인기 핵심 부품 공급"),
    ]),
    ("kr_bio_big", "대형 바이오·CDMO", "💊", "삼성바이오로직스 셀트리온 알테오젠 바이오", [
        ("207940", "삼성바이오로직스", "글로벌 1위 바이오의약품 위탁생산(CDMO) 압도적 수주"),
        ("068270", "셀트리온", "짐펜트라 미국 직판·자가면역/항암 바이오시밀러 선도"),
        ("196170", "알테오젠", "정맥주사→피하주사(SC) 제형변경 플랫폼(ALT-B4) 글로벌 독주"),
        ("000100", "유한양행", "국산 최초 FDA 승인 항암신약 렉라자(레이저티닙) 로열티"),
        ("326030", "SK바이오팜", "뇌전증 신약 엑스코프리 미국 직판 고성장·방사성의약품"),
    ]),
    ("kr_bio_new", "신약·ADC·바이오텍", "🧬", "리가켐바이오 에이비엘바이오 HLB 올릭스", [
        ("141080", "리가켐바이오", "국내 대표 ADC(항체약물접합체) 플랫폼·글로벌 기술수출"),
        ("298380", "에이비엘바이오", "이중항체·뇌혈관장벽(BBB) 셔틀 플랫폼(그랩바디-B)"),
        ("028300", "HLB", "간암 1차 치료제 리보세라닙 글로벌 허가 추진"),
        ("226950", "올릭스", "RNA 간섭(siRNA) 기반 비만·탈모·황반변성 신약 개발"),
        ("009420", "한올바이오파마", "자가면역질환 FcRn 항체 신약(바토클리맙·IMVT-1402)"),
    ]),
    ("kr_obesity", "비만치료제·미용의료", "💉", "한미약품 펩트론 디앤디파마텍 에이피알", [
        ("128940", "한미약품", "한국인 맞춤 GLP-1 비만신약 에페글레나타이드 임상 선도"),
        ("087010", "펩트론", "장기지속형 주사제(스마트데포) 비만약 플랫폼 기술"),
        ("347850", "디앤디파마텍", "경구용 GLP-1 비만치료제 미국 기술이전(멧세라)"),
        ("278470", "에이피알", "메디큐브 뷰티 디바이스 글로벌 폭발 성장 K-뷰티 대장"),
        ("214150", "클래시스", "슈링크·볼뉴머 피부미용 의료기기 글로벌 고마진 성장"),
        ("145020", "휴젤", "보툴리눔 톡신(보툴렉스) 미국·중국·유럽 글로벌 허가"),
    ]),
    ("kr_ai_sw", "AI 플랫폼·소프트웨어", "💻", "NAVER 카카오 솔트룩스 이스트소프트 AI", [
        ("035420", "NAVER", "검색·커머스·하이퍼클로바X AI·클라우드 국내 플랫폼 대장"),
        ("035720", "카카오", "카카오톡 기반 AI 에이전트(카나나)·페이·모빌리티"),
        ("304100", "솔트룩스", "국내 대표 생성형 AI(루시아)·기업용 LLM 구축"),
        ("047560", "이스트소프트", "AI 휴먼·알툴즈·페르소 AI 글로벌 SaaS 확장"),
        ("402030", "코난테크놀로지", "국방·공공 AI LLM 및 빅데이터 분석 소프트웨어"),
        ("030520", "한컴", "한컴오피스 기반 AI 문서작성(한컴어시스턴트) 사업"),
    ]),
    ("kr_quantum", "양자암호·보안", "⚛️", "엑스게이트 케이씨에스 우리로 양자컴퓨팅", [
        ("356680", "엑스게이트", "SK텔레콤 협력 양자난수생성기(QRNG) 탑재 양자VPN 선도"),
        ("115500", "케이씨에스", "SKT와 양자암호 원칩(Q-HSM) 공동개발 보안칩 전문"),
        ("046970", "우리로", "양자암호통신 핵심 단일광자검출기(SPAD) 원천기술 보유"),
        ("056360", "코위버", "양자암호화 적용 광전송장비(ROADM·POTN) 공급"),
        ("053800", "안랩", "국내 1위 사이버보안 소프트웨어·클라우드 보안 관제"),
    ]),
    ("kr_solar_wind", "태양광·풍력·신재생", "☀️", "한화솔루션 씨에스윈드 OCI홀딩스 신재생", [
        ("009830", "한화솔루션", "미국 조지아 태양광 통합생산단지(솔라허브) IRA 최대 수혜"),
        ("010060", "OCI홀딩스", "말레이시아 비중국 태양광용 폴리실리콘 글로벌 핵심"),
        ("112610", "씨에스윈드", "글로벌 1위 풍력 타워 및 해상풍력 하부구조물(블라트)"),
        ("100090", "SK오션플랜트", "아시아 선도 해상풍력 하부구조물(재킷)·특수선 건조"),
        ("322000", "HD현대에너지솔루션", "고효율 태양광 모듈·인버터·솔루션 공급"),
    ]),
    ("kr_hydrogen", "수소·연료전지", "💧", "두산퓨얼셀 비나텍 범한퓨얼셀 수소", [
        ("336260", "두산퓨얼셀", "국내 1위 발전용 인산형·고체산화물 연료전지(SOFC)"),
        ("126340", "비나텍", "수소연료전지 핵심 부품(MEA·지지체) 및 슈퍼커패시터"),
        ("382900", "범한퓨얼셀", "잠수함용 수소연료전지 독점 및 건물용·수소충전소"),
        ("271940", "일진하이솔루스", "현대차 넥쏘 수소저장탱크(Type4) 독점 공급"),
    ]),
    ("kr_cooling", "데이터센터 냉각·열관리", "❄️", "워트 GST 유니셈 LG전자 액침냉각", [
        ("396470", "워트", "반도체 초정밀 온습도 제어장비(THC) 및 냉각 솔루션"),
        ("083450", "GST", "반도체 칠러(온도조절)·스크러버 및 데이터센터 액침냉각 개발"),
        ("036200", "유니셈", "반도체용 칠러·스크러버 장비 핵심 공급사"),
        ("066570", "LG전자", "북미 AI 데이터센터 초대형 냉동기(칠러)·HVAC 급성장"),
    ]),
    ("kr_bank", "은행·금융지주", "🏦", "KB금융 신한지주 하나금융지주 밸류업 은행", [
        ("105560", "KB금융", "국내 리딩 금융지주 · 주주환원(밸류업) 배당/자사주 선도"),
        ("055550", "신한지주", "균형 잡힌 은행·비은행 포트폴리오 및 분기배당·자사주"),
        ("086790", "하나금융지주", "외환·기업금융 강점 및 높은 배당수익률 대표 금융주"),
        ("316140", "우리금융지주", "기업금융 명가 · 보험사 인수로 비은행 시너지 확대"),
        ("138040", "메리츠금융지주", "압도적 ROE·자사주 매입소각 국내 밸류업 교과서"),
    ]),
    ("kr_sec_ins", "증권·보험", "📈", "키움증권 미래에셋증권 삼성화재 삼성생명", [
        ("039490", "키움증권", "국내 리테일 브로커리지(개인 점유율) 1위 · 해외주식 강자"),
        ("006800", "미래에셋증권", "국내 최대 자기자본 · 글로벌 IB·인도/미국 해외법인 확장"),
        ("071050", "한국금융지주", "한국투자증권 보유 · IB·운용 압도적 수익성"),
        ("000810", "삼성화재", "국내 손해보험 압도적 1위 · K-ICS 최고 자본비율"),
        ("032830", "삼성생명", "국내 생명보험 1위 · 삼성전자 지분 보유 금융 대장"),
    ]),
    ("kr_steel_metal", "철강·비철금속·구리", "⛏️", "POSCO홀딩스 고려아연 풍산 대원전선", [
        ("005490", "POSCO홀딩스", "국내 최대 철강사 및 아르헨티나 리튬·2차전지 소재"),
        ("010130", "고려아연", "글로벌 1위 아연·은·전략광물(안티모니·인듐) 제련사"),
        ("004020", "현대제철", "현대차그룹 일관제철소 · 미국 전기로 제철소 투자"),
        ("006340", "대원전선", "전력·통신·자동차용 전선 제조 · 구리가격/전력망 민감"),
        ("000500", "가온전선", "LS그룹 전력·배전 케이블 핵심 계열사"),
        ("006260", "LS", "LS전선(해저케이블)·LS MnM(구리제련)·LS일렉트릭 지주"),
    ]),
    ("kr_rare_earth", "희토류·핵심광물", "🪨", "유니온머티리얼 유니온 노바텍 희토류 핵심광물 주가", [
        ("047400", "유니온머티리얼", "희토류 대체 페라이트 마그네트 국내 대표 희토류 대장주"),
        ("000910", "유니온", "유니온머티리얼 모회사 · 희토류·특수시멘트 핵심 관련주"),
        ("285490", "노바텍", "희토류 영구자석(네오디뮴) 응용 차폐자석·전장 부품 전문"),
        ("011230", "삼화전자", "페라이트 코어·희토류 대체 자성소재 제조 전문"),
        ("075970", "동국알앤에스", "호주 ASM과 희토류·고순도 전략금속 공급망 협력"),
        ("081150", "티플랙스", "희소금속(티타늄·니켈·텅스텐) 및 특수강 소재 전문"),
        ("047050", "포스코인터내셔널", "탈중국 희토류 영구자석·구동모터코어 글로벌 공급망 구축"),
        ("010130", "고려아연", "안티모니·인듐·게르마늄 등 전략 핵심광물 글로벌 제련 1위"),
        ("229640", "LS에코에너지", "베트남 희토류 산화물·영구자석 밸류체인 및 초고압 전력케이블"),
        ("127120", "제이에스링크", "탈중국 희토류 영구자석(네오디뮴) 생산·공급망 신사업 추진"),
    ]),
    ("kr_oil_chem", "정유·석유화학", "🛢️", "S-Oil SK이노베이션 LG화학 정유주", [
        ("010950", "S-Oil", "아람코 대주주 · 정제마진·샤힌 프로젝트 석유화학 확장"),
        ("096770", "SK이노베이션", "SK에너지(정유)·SK E&S(LNG·전력)·SK온(배터리) 통합"),
        ("078930", "GS", "GS칼텍스(정유)·GS EPS(발전)·GS리테일 에너지 지주"),
        ("051910", "LG화학", "LG에너지솔루션 모회사 · 양극재·생명과학·석유화학"),
    ]),
    ("kr_const_mach", "건설·건설기계", "🏗️", "현대건설 두산밥캣 HD건설기계 DL이앤씨", [
        ("000720", "현대건설", "원전·해외 플랜트·국내 주택 대표 종합건설사"),
        ("241560", "두산밥캣", "북미 소형 건설장비(스کید로더) 점유율 1위 · 미국 인프라 수혜"),
        ("267270", "HD건설기계", "HD현대건설기계·인프라코어 통합 글로벌 중장비 시너지"),
        ("375500", "DL이앤씨", "재무건전성 최상위 건설사 · 플랜트·SMR 협력"),
        ("006360", "GS건설", "자이 브랜드 주택 및 수처리·모듈러 신사업"),
    ]),
    ("kr_elec_comp", "전자부품·IT하드웨어", "📱", "삼성전기 LG이노텍 삼성전자 전자부품", [
        ("009150", "삼성전기", "AI 서버·전장용 초고용량 MLCC 및 FC-BGA 기판 핵심"),
        ("011070", "LG이노텍", "애플 아이폰 카메라모듈(폴디드줌) 글로벌 1위 공급사"),
        ("034220", "LG디스플레이", "대형 OLED·애플향 중소형 OLED 실적 턴어라운드"),
        ("009155", "삼성전기우", "삼성전기 우선주 (배당 + MLCC·유리기판 모멘텀)"),
    ]),
    ("kr_cosmetic", "화장품·K-뷰티", "💄", "아모레퍼시픽 코스맥스 실리콘투 한국콜마", [
        ("090430", "아모레퍼시픽", "코스알엑스(COSRX) 인수·북미/유럽 중심 K-뷰티 대표"),
        ("192820", "코스맥스", "글로벌 1위 화장품 ODM · 인디브랜드 수출 폭발 수혜"),
        ("257720", "실리콘투", "미국·유럽 글로벌 K-뷰티 역직구 유통 플랫폼 대장"),
        ("161890", "한국콜마", "선케어·기초화장품 글로벌 최상위권 ODM 제조사"),
        ("051900", "LG생활건강", "더후·화장품·생활용품·코카콜라음료 종합 소비재"),
    ]),
    ("kr_food", "K-푸드·음식료", "🍜", "삼양식품 농심 CJ제일제당 오리온", [
        ("003230", "삼양식품", "불닭볶음면 글로벌 신드롬 · 밀양 신공장 증설 K-푸드 대장"),
        ("004370", "농심", "신라면·짜파게티 미국·유럽 글로벌 라면 수출 성장"),
        ("097950", "CJ제일제당", "비비고 만두 글로벌 1위 · 바이오·식품 종합 대기업"),
        ("271560", "오리온", "중국·베트남·러시아 해외 제과 고수익 성장"),
        ("005180", "빙그레", "메로나·바나나맛우유 북미·글로벌 아이스크림 수출"),
    ]),
    ("kr_ent", "엔터·K-팝·미디어", "🎤", "하이브 에스엠 JYP YG 스튜디오드래곤", [
        ("352820", "하이브", "BTS·세븐틴·위버스 플랫폼 글로벌 K-팝 1위 엔터"),
        ("041510", "에스엠", "에스파·라이즈·NCT 등 IP 및 카카오 시너지"),
        ("035900", "JYP Ent.", "스트레이키즈·트와이스 북미·일본 투어 고수익"),
        ("122870", "와이지엔터테인먼트", "블랙핑크·베이비몬스터 글로벌 투어 모멘텀"),
        ("253450", "스튜디오드래곤", "글로벌 OTT(넷플릭스·디즈니+)향 K-드라마 제작 1위"),
    ]),
    ("kr_game", "게임", "🎮", "크래프톤 시프트업 엔씨소프트 넷마블", [
        ("259960", "크래프톤", "배틀그라운드(PUBG) 글로벌 흥행·인조이 신작 게임 대장"),
        ("462870", "시프트업", "승리의 여신: 니케·스텔라 블레이드 글로벌 고마진 흥행"),
        ("251270", "넷마블", "나 혼자만 레벨업 등 글로벌 IP 신작 턴어라운드"),
        ("036570", "엔씨소프트", "리니지 IP 및 글로벌 신작 라인업 구조조정 반등"),
        ("263750", "펄어비스", "검은사막 글로벌 서비스 및 대작 '붉은사막' 모멘텀"),
    ]),
    ("kr_air_travel", "항공·여행·카지노", "✈️", "대한항공 파라다이스 롯데관광개발 하나투어", [
        ("003490", "대한항공", "아시아나 합병 글로벌 메가 캐리어 · 여객·화물 1위"),
        ("034230", "파라다이스", "외국인 전용 카지노·영종도 복합리조트 1위"),
        ("032350", "롯데관광개발", "제주 드림타워 외국인 카지노·호텔 매출 급성장"),
        ("114090", "GKL", "서울·부산 세븐럭 외국인 전용 카지노 공기업"),
        ("039130", "하나투어", "국내 1위 여행사 · 아웃바운드 패키지 고마진 전환"),
    ]),
    ("kr_shipping", "해운·물류", "📦", "HMM 팬오션 현대글로비스 대한해운", [
        ("011200", "HMM", "국내 최대 컨테이너 국적선사 · 해상운임(SCFI) 직결"),
        ("086280", "현대글로비스", "현대차·기아 완성차 해상운송(PCTC)·물류 고배당 성장"),
        ("028670", "팬오션", "국내 최대 벌크선사(BDI 민감) 및 LNG선 장기계약 확대"),
        ("000120", "CJ대한통운", "국내 택배 1위 · 이커머스(알리·신세계) 풀필먼트 수혜"),
    ]),
    ("kr_telecom", "통신·배당 방어주", "📶", "SK텔레콤 KT LG유플러스 통신주", [
        ("017670", "SK텔레콤", "국내 무선 1위 · AI 데이터센터(AIDC)·고배당 대표주"),
        ("030200", "KT", "마이크로소프트 AI 클라우드 협력 · 부동산·고배당 밸류업"),
        ("032640", "LG유플러스", "유무선 통신·AI 콜센터(익시)·안정적 배당 수익률"),
    ]),
    ("kr_retail", "유통·편의점·백화점", "🛒", "이마트 BGF리테일 신세계 현대백화점", [
        ("139480", "이마트", "국내 1위 대형마트·트레이더스·스타벅스코리아 보유"),
        ("282330", "BGF리테일", "CU 편의점 1위 · 해외 진출 및 안정적 현금창출"),
        ("004170", "신세계", "강남·명품 중심 백화점·면세점·신세계인터내셔날"),
        ("069960", "현대백화점", "더현대서울 흥행 · 지누스·면세점 종합 유통"),
        ("007070", "GS리테일", "GS25 편의점·GS더프레시 슈퍼마켓·홈쇼핑"),
    ]),
    ("kr_crypto", "가상자산·비트코인 관련", "₿", "우리기술투자 한화투자증권 위지트 비트코인", [
        ("041190", "우리기술투자", "두나무(업비트) 지분 약 7.2% 보유 국내 대표 가상자산주"),
        ("003530", "한화투자증권", "두나무(업비트) 지분 약 5.9% 보유 증권사"),
        ("036090", "위지트", "빗썸코리아 관계사 티사이언티픽 대주주"),
        ("094480", "갤럭시아머니트리", "전자결제·STO(토큰증권)·블록체인 신사업"),
    ]),
    ("kr_fintech", "핀테크·간편결제", "💳", "카카오페이 NHN KCP 다날 결제", [
        ("377300", "카카오페이", "카카오톡 기반 국내 대표 간편결제·증권·보험 핀테크"),
        ("060250", "NHN KCP", "국내 온라인 전자결제(PG) 점유율 1위 · 해외가맹점 강점"),
        ("035600", "KG이니시스", "국내 대표 온라인 PG 결제사 및 자회사 시너지"),
        ("064260", "다날", "휴대폰 결제 선도 및 스테이블코인·글로벌 결제 확장"),
    ]),
    ("kr_holdco", "대기업 지주사·밸류업", "🏛️", "삼성물산 SK 한화 두산 지주사", [
        ("028260", "삼성물산", "삼성그룹 실질 지주 · 건설·상사·삼성바이오 지분 보유"),
        ("034730", "SK", "SK하이닉스·SK이노베이션·SKT 보유 SK그룹 지주"),
        ("000880", "한화", "한화에어로·한화오션·한화솔루션 핵심 방산/조선 지주"),
        ("000150", "두산", "엔비디아향 동박적층판(CCL) 전자BG 폭풍성장 + 두산에너빌"),
        ("003550", "LG", "LG전자·LG화학·LG CNS 보유 안정적 현금·배당 지주"),
    ]),
    ("kr_util", "전력·가스 유틸리티", "💡", "한국전력 한국가스공사 지역난방공사", [
        ("015760", "한국전력", "국내 독점 전력공급 공기업 · 전기요금·연료비 안정 수혜"),
        ("036460", "한국가스공사", "국내 LNG 도입·배관망 독점 · 미수금 회수 및 배당"),
        ("071320", "지역난방공사", "집단에너지 열·전기 공급 · 요금 정상화 및 고배당"),
    ]),
    ("kr_top10", "코스피 시총 TOP10", "👑", "코스피 시가총액 상위 대형주", [
        ("005930", "삼성전자", "코스피 시총 1위 · 글로벌 반도체·모바일·가전"),
        ("000660", "SK하이닉스", "코스피 시총 2위 · 글로벌 AI HBM 메모리 선도"),
        ("373220", "LG에너지솔루션", "글로벌 2차전지·ESS 배터리 대표주"),
        ("207940", "삼성바이오로직스", "글로벌 1위 바이오 CDMO 대표주"),
        ("005380", "현대차", "글로벌 Top3 완성차·로보틱스 대표주"),
        ("000270", "기아", "글로벌 고수익 완성차·RV 대표주"),
        ("005935", "삼성전자우", "삼성전자 우선주 · 높은 배당수익률"),
        ("068270", "셀트리온", "글로벌 바이오시밀러·신약 대표주"),
        ("105560", "KB금융", "국내 리딩 금융지주 · 밸류업 대표주"),
        ("012450", "한화에어로스페이스", "K-방산·우주항공 시총 대장주"),
    ]),
]

# 네이버 증권 공식 테마 ID 매핑 (m.stock.naver.com/api/stocks/theme/{no})
# 기존 큐레이션 핵심 종목을 최우선 유지하면서, 네이버 공식 테마 구성 종목·설명을 자동 확장 (테마당 최대 18종목)
NAVER_THEME_IDS = {
    "kr_semi_big": [536, 155],          # HBM + 반도체 대표주
    "kr_semi_equip": [12],              # 반도체 장비
    "kr_semi_osat": [14],               # 반도체 재료/부품 · 후공정
    "kr_semi_substrate": [608, 287],    # 반도체 기판(FC-BGA/PCB/MLB 등) + PCB(FPCB 등)
    "kr_glass_sub": [557],              # 유리 기판
    "kr_optical": [586, 92],            # 광통신 + 통신장비
    "kr_power_grid": [123, 178],        # 전력설비 + 전선
    "kr_nuclear": [205],                # 원자력발전
    "kr_defense": [144],                # 방위산업
    "kr_ship": [30, 94],                # 조선 + 조선기자재
    "kr_battery": [64, 446],            # 2차전지 + 2차전지 소재/부품
    "kr_solid_bat": [472],              # 2차전지(전고체)
    "kr_ess": [329],                    # 전력저장장치(ESS)
    "kr_robot": [587, 505],             # 피지컬 AI/휴머노이드 + 로봇
    "kr_auto": [159, 362],              # 자동차 대표주 + 자율주행차
    "kr_space_drone": [200, 349],       # 우주항공산업 + 드론
    "kr_bio_big": [241, 172],           # 바이오시밀러 + 제약업체
    "kr_bio_new": [389, 376],           # 면역항암제 + 유전자 치료제
    "kr_obesity": [540, 513],           # 비만치료제 + 미용기기
    "kr_ai_sw": [529, 276],             # AI 챗봇 + 클라우드 컴퓨팅
    "kr_quantum": [426, 55],            # 양자암호/양자컴퓨팅 + 보안주(정보)
    "kr_solar_wind": [191, 188],        # 태양광에너지 + 풍력에너지
    "kr_hydrogen": [559, 386],          # 고체산화물 연료전지(SOFC) + 수소에너지
    "kr_cooling": [560, 619],           # 냉각시스템(액침냉각) + 데이터센터
    "kr_bank": [165],                   # 은행
    "kr_sec_ins": [151, 164, 283],      # 증권 + 손해보험 + 생명보험
    "kr_steel_metal": [62, 171],        # 철강 주요종목 + 비철금속
    "kr_oil_chem": [185, 180],          # 정유 + 석유화학
    "kr_const_mach": [154, 378],        # 건설 대표주 + 건설기계
    "kr_elec_comp": [405, 41, 9],       # MLCC + 카메라모듈 + OLED
    "kr_cosmetic": [110],               # 화장품
    "kr_food": [113],                   # 음식료업종
    "kr_ent": [128, 127],               # 엔터테인먼트 + 영상콘텐츠
    "kr_game": [42],                    # 게임
    "kr_air_travel": [166, 47, 147],    # 항공/LCC + 카지노 + 여행
    "kr_shipping": [36, 141],           # 해운 + 종합 물류
    "kr_telecom": [126, 373],           # 통신 + 5G
    "kr_retail": [136, 318, 384],       # 소매유통 + 백화점 + 편의점
    "kr_crypto": [331, 482],            # 가상화폐 + 두나무
    "kr_fintech": [342, 272],           # 핀테크 + 전자결제
    "kr_holdco": [111],                 # 지주사
    "kr_util": [176, 381],              # 도시가스 + LNG
}


def _clean_naver_theme_desc(raw_desc):
    s = re.sub(r"\s+", " ", str(raw_desc or "")).strip()
    if not s:
        return ""
    if len(s) > 84:
        s = s[:81].rstrip() + "..."
    return s


def _fetch_one_naver_theme(theme_no, page_size=30):
    try:
        r = requests.get(
            f"https://m.stock.naver.com/api/stocks/theme/{theme_no}?page=1&pageSize={page_size}",
            headers=NAVER_HDR,
            timeout=9,
        )
        if r.status_code != 200 or not r.text.strip():
            return theme_no, [], {}
        j = r.json()
        stocks = j.get("stocks") or []
        info_map = j.get("themeItemInfoMap") or {}
        return theme_no, stocks, info_map
    except Exception:
        return theme_no, [], {}


def expand_kr_theme_baskets(max_per_theme=18):
    """
    기존 KR_THEME_BASKETS(핵심 종목)에 네이버 증권 공식 테마 구성 종목·1줄 설명을
    자동 병합하여 테마당 최대 max_per_theme 종목으로 확장합니다.
    """
    unique_nos = sorted({no for nos in NAVER_THEME_IDS.values() for no in nos})
    nv_cache = {}
    with ThreadPoolExecutor(max_workers=12) as ex:
        futs = [ex.submit(_fetch_one_naver_theme, no, 30) for no in unique_nos]
        for fut in as_completed(futs):
            try:
                no, sts, imap = fut.result()
                nv_cache[no] = (sts, imap)
            except Exception:
                pass

    expanded = []
    for tid, tname, ticon, nq, base_members in KR_THEME_BASKETS:
        members = list(base_members)
        seen = {cd for cd, _nm, _desc in members}
        nos = NAVER_THEME_IDS.get(tid) or []
        if nos and len(members) < max_per_theme:
            candidates = []
            cand_seen = set(seen)
            for no in nos:
                sts, imap = nv_cache.get(no, ([], {}))
                for s in sts:
                    cd = str(s.get("itemCode") or "").strip().zfill(6)
                    nm = str(s.get("stockName") or "").strip()
                    if not cd or cd in cand_seen or not _is_clean_kr_stock(nm, cd):
                        continue
                    # 거래정지 종목 제외
                    if str(s.get("tradableStatus") or "").lower() not in ("", "tradable"):
                        continue
                    mcap = _num(s.get("marketValueRaw")) or (_num(s.get("marketValue")) or 0) * 1e8
                    tval = _num(s.get("accumulatedTradingValueRaw")) or (_num(s.get("accumulatedTradingValue")) or 0) * 1e6
                    desc = _clean_naver_theme_desc(imap.get(cd) or "")
                    cand_seen.add(cd)
                    # 거래대금 + 시총 가중 점수로 유동성·대표성 높은 종목 우선 편입
                    rank_score = (tval or 0.0) * 12.0 + (mcap or 0.0)
                    candidates.append((rank_score, cd, nm, desc))
            candidates.sort(key=lambda x: x[0], reverse=True)
            for _sc, cd, nm, desc in candidates[: max(0, max_per_theme - len(members))]:
                members.append((cd, nm, desc))
                seen.add(cd)
        expanded.append((tid, tname, ticon, nq, members))
    return expanded


def _num(x):
    if x is None:
        return None
    s = str(x).replace(",", "").replace("%", "").replace("+", "").strip()
    if s in ("", "-", "N/A", "null", "None", "nan", "NaN"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _is_clean_kr_stock(name, code):
    if not code or not re.fullmatch(r"\d{6}", str(code)):
        return False
    nm = str(name or "").strip()
    if not nm:
        return False
    bad_prefixes = (
        "KODEX", "TIGER", "KBSTAR", "RISE", "ACE", "SOL", "HANARO", "ARIRANG",
        "PLUS", "KOSEF", "TIMEFOLIO", "WOORI", "WON", "KIWOOM", "BNK", "1Q",
        "KoAct", "히어로즈", "파워", "마이티", "FOCUS", "KINDEX", "TREX", "SMART",
    )
    up = nm.upper()
    if any(up.startswith(p.upper() + " ") or up.startswith(p.upper()) for p in bad_prefixes):
        return False
    if any(w in up for w in ("ETN", "스팩", "SPAC", "리츠", "REIT", "인버스", "레버리지", "선물")):
        return False
    return True


def _downsample_spark(points, max_pts=56):
    """(HH:MM, price) 리스트를 max_pts 이하로 압축하되 첫점·고가·저가·마지막점은 반드시 보존."""
    if not points:
        return []
    if len(points) <= max_pts:
        return [[t, round(p, 2)] for t, p in points]
    n = len(points)
    hi_i = max(range(n), key=lambda i: points[i][1])
    lo_i = min(range(n), key=lambda i: points[i][1])
    keep = {0, n - 1, hi_i, lo_i}
    step = (n - 1) / float(max(2, max_pts - 3))
    for k in range(max_pts - 2):
        idx = int(round(k * step))
        if 0 <= idx < n:
            keep.add(idx)
    return [[points[i][0], round(points[i][1], 2)] for i in sorted(keep)]


def _fetch_kr_index_spark(code):
    """네이버 증권 분봉 API에서 오늘 하루 장중 흐름([HH:MM, price]) 수집."""
    try:
        if code == "USDKRW":
            r = requests.get(
                "https://m.stock.naver.com/front-api/chart/pricesByPeriod",
                params={
                    "reutersCode": "FX_USDKRW",
                    "category": "exchange",
                    "chartInfoType": "marketindex",
                    "scriptChartType": "day",
                },
                headers=NAVER_HDR,
                timeout=8,
            )
            if r.status_code != 200:
                return None
            res = (r.json() or {}).get("result") or {}
            infos = res.get("priceInfos") or []
            pts = []
            for row in infos:
                p = _num(row.get("currentPrice"))
                ldt = str(row.get("localDateTime") or "")
                if p is not None and len(ldt) >= 12:
                    pts.append((f"{ldt[8:10]}:{ldt[10:12]}", float(p)))
            prev_c = _num(res.get("lastClosePrice"))
            return {"spark": _downsample_spark(pts, 56), "prevClose": round(prev_c, 2) if prev_c else None}

        r = requests.get(f"https://m.stock.naver.com/api/chart/domestic/index/{code}/minute", headers=NAVER_HDR, timeout=8)
        if r.status_code != 200:
            return None
        rows = r.json()
        if not isinstance(rows, list) or not rows:
            return None
        pts = []
        for row in rows:
            p = _num(row.get("currentPrice"))
            ldt = str(row.get("localDateTime") or "")
            if p is not None and len(ldt) >= 12:
                pts.append((f"{ldt[8:10]}:{ldt[10:12]}", float(p)))
        return {"spark": _downsample_spark(pts, 56), "prevClose": None}
    except Exception:
        return None


def fetch_kr_indices():
    """네이버 증권 API에서 코스피·코스닥·코스피200 지수 및 원/달러 환율(+ 오늘 하루 장중 흐름) 병렬 수집"""
    def _fetch_basic_index(item):
        code, label, desc, url = item
        try:
            r = requests.get(f"https://m.stock.naver.com/api/index/{code}/basic", headers=NAVER_HDR, timeout=8)
            if r.status_code != 200:
                return None
            j = r.json()
            price = _num(j.get("closePrice"))
            chg_pct = _num(j.get("fluctuationsRatio"))
            abs_chg = _num(j.get("compareToPreviousClosePrice"))
            cmp_code = str(((j.get("compareToPreviousPrice") or {}).get("code")) or "")
            if cmp_code in ("4", "5") and abs_chg is not None and abs_chg > 0:
                abs_chg = -abs_chg
            if cmp_code in ("4", "5") and chg_pct is not None and chg_pct > 0:
                chg_pct = -chg_pct
            prev_close = round(price - abs_chg, 2) if (price is not None and abs_chg is not None) else None
            return {
                "code": code,
                "label": label,
                "desc": desc,
                "url": url,
                "price": price,
                "prevClose": prev_close,
                "absChg": abs_chg,
                "chgPct": chg_pct,
                "tradedAt": str(j.get("localTradedAt") or "")[:16].replace("T", " "),
                "status": str(j.get("marketStatus") or ""),
            }
        except Exception:
            return None

    def _fetch_basic_fx():
        try:
            r = requests.get(
                "https://m.stock.naver.com/front-api/marketIndex/productDetail",
                params={"category": "exchange", "reutersCode": "FX_USDKRW"},
                headers=NAVER_HDR,
                timeout=8,
            )
            if r.status_code != 200:
                return None
            res = (r.json() or {}).get("result") or {}
            price = _num(res.get("calcPrice") or res.get("closePrice"))
            chg_pct = _num(res.get("fluctuationsRatio"))
            abs_chg = _num(res.get("fluctuations"))
            ft = str(((res.get("fluctuationsType") or {}).get("code")) or "")
            if ft in ("4", "5") and abs_chg is not None and abs_chg > 0:
                abs_chg = -abs_chg
            if ft in ("4", "5") and chg_pct is not None and chg_pct > 0:
                chg_pct = -chg_pct
            if not price:
                return None
            prev_close = round(price - abs_chg, 2) if abs_chg is not None else None
            return {
                "code": "USDKRW",
                "label": "원/달러 환율",
                "desc": "하나은행 고시환율",
                "url": "https://stock.naver.com/marketindex/exchange/FX_USDKRW",
                "price": price,
                "prevClose": prev_close,
                "absChg": abs_chg,
                "chgPct": chg_pct,
                "tradedAt": str(res.get("localTradedAt") or "")[:16].replace("T", " "),
                "status": "FX",
            }
        except Exception:
            return None

    basic_map = {}
    spark_map = {}
    with ThreadPoolExecutor(max_workers=8) as ex:
        f_basics = {item[0]: ex.submit(_fetch_basic_index, item) for item in KR_INDICES}
        f_basics["USDKRW"] = ex.submit(_fetch_basic_fx)
        f_sparks = {cd: ex.submit(_fetch_kr_index_spark, cd) for cd in [x[0] for x in KR_INDICES] + ["USDKRW"]}
        for cd, fut in f_basics.items():
            try:
                res = fut.result()
                if res:
                    basic_map[cd] = res
            except Exception:
                pass
        for cd, fut in f_sparks.items():
            try:
                sp = fut.result()
                if sp:
                    spark_map[cd] = sp
            except Exception:
                pass

    out = []
    for cd in [x[0] for x in KR_INDICES] + ["USDKRW"]:
        ent = basic_map.get(cd)
        if not ent:
            continue
        sp = spark_map.get(cd) or {}
        pts = sp.get("spark") or []
        if sp.get("prevClose") is not None and ent.get("prevClose") is None:
            ent["prevClose"] = sp["prevClose"]
        if pts:
            vals = [p[1] for p in pts]
            ent["dayHigh"] = round(max(vals), 2)
            ent["dayLow"] = round(min(vals), 2)
            ent["spark"] = pts
        out.append(ent)
    return out


def fetch_kr_top_universe(pages_per_market=4):
    """코스피·코스닥 시가총액 상위 ~800개 보통주 코드·종목명·시총 목록 수집"""
    uni = {}
    tasks = []
    for mkt in ("KOSPI", "KOSDAQ"):
        for pg in range(1, pages_per_market + 1):
            tasks.append((mkt, pg))

    def _fetch_page(mkt, pg):
        try:
            r = requests.get(
                f"https://m.stock.naver.com/api/stocks/marketValue/{mkt}",
                params={"page": pg, "pageSize": 100},
                headers=NAVER_HDR,
                timeout=10,
            )
            if r.status_code != 200:
                return []
            rows = (r.json() or {}).get("stocks") or []
            parsed = []
            for s in rows:
                cd = str(s.get("itemCode") or "").strip()
                nm = str(s.get("stockName") or "").strip()
                if not _is_clean_kr_stock(nm, cd):
                    continue
                mcap_eok = round((_num(s.get("marketValueRaw")) or 0) / 1e8, 1)
                parsed.append({"code": cd, "name": nm, "market": mkt, "mcapEok": mcap_eok})
            return parsed
        except Exception:
            return []

    with ThreadPoolExecutor(max_workers=8) as ex:
        futs = [ex.submit(_fetch_page, m, p) for m, p in tasks]
        for fut in as_completed(futs):
            for it in fut.result():
                uni.setdefault(it["code"], it)
    return uni


def fetch_realtime_batch(codes):
    """네이버 실시간 배치 폴링 API(50종목씩)로 KRX 정규장 + NXT(프리/애프터마켓) 체결가·등락률·거래대금 일괄 수집"""
    chunks = [codes[i:i + 50] for i in range(0, len(codes), 50)]
    results = {}

    def _poll_chunk(chunk):
        try:
            r = requests.get(
                f"https://polling.finance.naver.com/api/realtime/domestic/stock/{','.join(chunk)}",
                headers=NAVER_HDR,
                timeout=12,
            )
            if r.status_code != 200:
                return []
            return (r.json() or {}).get("datas") or []
        except Exception:
            return []

    with ThreadPoolExecutor(max_workers=12) as ex:
        futs = [ex.submit(_poll_chunk, ch) for ch in chunks]
        for fut in as_completed(futs):
            for d in fut.result():
                cd = str(d.get("itemCode") or "").strip()
                if not cd:
                    continue
                krx_price = _num(d.get("closePrice"))
                krx_chg = _num(d.get("fluctuationsRatio"))
                krx_cmp = str(((d.get("compareToPreviousPrice") or {}).get("code")) or "")
                if krx_cmp in ("4", "5") and krx_chg is not None and krx_chg > 0:
                    krx_chg = -krx_chg
                # 정규장 거래대금 (억)
                krx_val_str = str(d.get("accumulatedTradingValue") or "")
                krx_vol = int(_num(d.get("accumulatedTradingVolume")) or 0)
                krx_val_eok = None
                if krx_price and krx_vol:
                    krx_val_eok = round((krx_price * krx_vol) / 1e8, 1)

                # NXT (넥스트레이드 프리/애프터마켓) 정보
                ov = d.get("overMarketPriceInfo") or {}
                has_nxt = bool(ov and ov.get("overPrice"))
                nxt_price = _num(ov.get("overPrice")) if has_nxt else None
                nxt_chg = _num(ov.get("fluctuationsRatio")) if has_nxt else None
                nxt_cmp = str(((ov.get("compareToPreviousPrice") or {}).get("code")) or "")
                if nxt_cmp in ("4", "5") and nxt_chg is not None and nxt_chg > 0:
                    nxt_chg = -nxt_chg
                nxt_val_raw = _num(ov.get("accumulatedTradingValueRaw")) if has_nxt else None
                nxt_vol_raw = _num(ov.get("accumulatedTradingVolumeRaw")) if has_nxt else None
                nxt_val_eok = round(nxt_val_raw / 1e8, 1) if nxt_val_raw is not None else (
                    round((nxt_price * nxt_vol_raw) / 1e8, 1) if (nxt_price and nxt_vol_raw) else None
                )
                nxt_session = str(ov.get("tradingSessionType") or "") if has_nxt else ""
                nxt_status = str(ov.get("overMarketStatus") or "") if has_nxt else ""
                nxt_time = str(ov.get("localTradedAt") or "")[:16].replace("T", " ") if has_nxt else ""

                ex_name = str(((d.get("stockExchangeType") or {}).get("name")) or "")
                mcap_raw = _num(d.get("marketValueFullRaw"))
                mcap_eok = round(mcap_raw / 1e8, 1) if (mcap_raw is not None and mcap_raw > 0) else None
                results[cd] = {
                    "code": cd,
                    "name": str(d.get("stockName") or "").strip(),
                    "market": "KOSDAQ" if "KOSDAQ" in ex_name.upper() else "KOSPI",
                    "mcapEok": mcap_eok,
                    "krxPrice": int(round(krx_price)) if krx_price is not None else None,
                    "krxChg": round(krx_chg, 2) if krx_chg is not None else None,
                    "krxVol": krx_vol,
                    "krxValEok": krx_val_eok,
                    "krxValTxt": krx_val_str,
                    "krxStatus": str(d.get("marketStatus") or ""),
                    "krxTime": str(d.get("localTradedAt") or "")[:16].replace("T", " "),
                    "hasNxt": has_nxt,
                    "nxtPrice": int(round(nxt_price)) if nxt_price is not None else None,
                    "nxtChg": round(nxt_chg, 2) if nxt_chg is not None else None,
                    "nxtValEok": nxt_val_eok,
                    "nxtValTxt": str(ov.get("accumulatedTradingValue") or "") if has_nxt else "",
                    "nxtVol": int(round(nxt_vol_raw)) if nxt_vol_raw is not None else 0,
                    "nxtSession": nxt_session,
                    "nxtStatus": nxt_status,
                    "nxtTime": nxt_time,
                }
    return results


def fetch_kr_daily60_curves(codes, rt_map, num_days=60):
    """네이버 증권 일봉 API(/day)로 국내 테마 구성 종목들의 최근 60영업일 누적등락률(%) 추이 병렬 수집"""
    now_dt = datetime.now(KST)
    start_str = (now_dt - timedelta(days=110)).strftime("%Y%m%d0000")
    end_str = now_dt.strftime("%Y%m%d2359")
    raw_by_code = {}

    def _fetch_one(cd):
        try:
            r = requests.get(
                f"https://api.stock.naver.com/chart/domestic/item/{cd}/day",
                params={"startDateTime": start_str, "endDateTime": end_str},
                headers=NAVER_HDR,
                timeout=8,
            )
            if r.status_code != 200:
                return cd, None
            arr = r.json()
            if not isinstance(arr, list) or not arr:
                return cd, None
            return cd, arr
        except Exception:
            return cd, None

    with ThreadPoolExecutor(max_workers=24) as ex:
        futs = [ex.submit(_fetch_one, cd) for cd in codes]
        for fut in as_completed(futs):
            cd, arr = fut.result()
            if arr:
                raw_by_code[cd] = arr

    date_set = set()
    price_maps = {}
    for cd, arr in raw_by_code.items():
        pm = {}
        for b in arr:
            ld = str(b.get("localDate") or "").strip()
            cp = _num(b.get("closePrice"))
            if len(ld) == 8 and cp is not None and cp > 0:
                d_fmt = f"{ld[:4]}-{ld[4:6]}-{ld[6:8]}"
                pm[d_fmt] = cp
                date_set.add(d_fmt)
        # 장중 실시간 가격 최신화 반영
        rt = rt_map.get(cd) or {}
        rt_dt = str(rt.get("krxTime") or "")[:10]
        rt_p = rt.get("krxPrice")
        if len(rt_dt) == 10 and rt_p and rt_p > 0:
            pm[rt_dt] = float(rt_p)
            date_set.add(rt_dt)
        if pm:
            price_maps[cd] = pm

    all_dates = sorted(date_set)
    if not all_dates:
        return [], {}
    dates = all_dates[-num_days:]

    curves = {}
    for cd, pm in price_maps.items():
        base_p = None
        for d in dates:
            if d in pm:
                base_p = pm[d]
                break
        if not base_p or base_p <= 0:
            continue
        arr_pct = []
        last_seen = None
        for d in dates:
            if d in pm:
                last_seen = round((pm[d] - base_p) / base_p * 100.0, 1)
                arr_pct.append(last_seen)
            else:
                arr_pct.append(last_seen)
        curves[cd] = arr_pct

    return dates, curves


def _parse_investor_row(net_amounts, is_fut=False):
    """네이버 투자자별 매매동향 netAmounts 배열을 억원(선물은 억원+계약수) 딕셔너리로 변환"""
    amts = {str(a.get("investorGubun") or ""): a for a in (net_amounts or [])}

    def _val(code):
        a = amts.get(code)
        if not a:
            return 0.0
        try:
            if is_fut:
                return round((int(a.get("buyPrice") or 0) - int(a.get("sellPrice") or 0)) / 100.0, 1)
            return round(int(a.get("diffValue") or 0) / 1e8, 1)
        except Exception:
            return 0.0

    def _qty(code):
        a = amts.get(code)
        if not a:
            return 0
        try:
            return int(a.get("diffValue") or 0)
        except Exception:
            return 0

    fin = _val("1000")
    ins = _val("2000")
    trust = _val("3000")
    priv = _val("3100")
    bank = _val("4000")
    etc_fin = _val("5000")
    pension = _val("6000")
    etc_corp = _val("7100")
    ind = _val("8000")
    frg = _val("9000")
    inst = round(fin + ins + trust + priv + bank + etc_fin + pension, 1)

    rec = {
        "ind": ind,
        "frg": frg,
        "inst": inst,
        "fin": fin,
        "trust": trust,
        "priv": priv,
        "pension": pension,
        "ins": ins,
        "bank": bank,
        "etcFin": etc_fin,
        "etcCorp": etc_corp,
    }
    if is_fut:
        q_fin = _qty("1000")
        q_ins = _qty("2000")
        q_trust = _qty("3000")
        q_priv = _qty("3100")
        q_bank = _qty("4000")
        q_etc_fin = _qty("5000")
        q_pension = _qty("6000")
        rec["_qty"] = {
            "ind": _qty("8000"),
            "frg": _qty("9000"),
            "inst": q_fin + q_ins + q_trust + q_priv + q_bank + q_etc_fin + q_pension,
            "fin": q_fin,
            "trust": q_trust,
            "priv": q_priv,
            "pension": q_pension,
            "ins": q_ins,
            "bank": q_bank,
            "etcFin": q_etc_fin,
            "etcCorp": _qty("7100"),
        }
    return rec


def _fetch_naver_investor_time_series(trade_type, market_type, bizdate):
    """네이버 증권 시간별 투자자 매매동향 전체 페이지 수집 (08:00~20:00)"""
    hdr = {
        "User-Agent": UA,
        "Referer": "https://stock.naver.com/market/stock/kr/trend/trader",
    }
    rows_by_hm = {}
    actual_bizdate = bizdate
    is_fut = (market_type == "FUT")
    for page_idx in range(12):
        url = (
            "https://stock.naver.com/api/domestic/market/trend/time"
            f"?tradeType={trade_type}&marketType={market_type}"
            f"&bizdate={bizdate}&startIdx={page_idx}&pageSize=100"
        )
        try:
            r = requests.get(url, headers=hdr, timeout=9)
            if r.status_code != 200:
                break
            d = r.json()
        except Exception:
            break
        content = d.get("content") or []
        if not content:
            break
        for row in content:
            bd = str(row.get("bizdate") or "").strip()
            if len(bd) == 8 and bd.isdigit():
                actual_bizdate = bd
            tm = str(row.get("time") or "").strip()
            if len(tm) < 4:
                continue
            hm = f"{tm[:2]}:{tm[2:4]}"
            if hm < "08:00" or hm > "20:05":
                continue
            if hm not in rows_by_hm:
                rows_by_hm[hm] = _parse_investor_row(row.get("netAmounts"), is_fut=is_fut)
        if d.get("last"):
            break
    return actual_bizdate, rows_by_hm


def _fetch_naver_index_intraday(code):
    """네이버 증권 코스피/코스닥 당일 1분봉 지수 추이 수집"""
    url = f"https://api.stock.naver.com/chart/domestic/index/{code}?periodType=day"
    def _num(v):
        try:
            return float(str(v).replace(",", "")) if v is not None and str(v).strip() != "" else None
        except Exception:
            return None
    try:
        r = requests.get(url, headers=NAVER_HDR, timeout=9)
        if r.status_code != 200:
            return None, {}
        d = r.json()
        last_close = _num(d.get("lastClosePrice"))
        pts = {}
        for p in (d.get("priceInfos") or []):
            ldt = str(p.get("localDateTime") or "")
            if len(ldt) >= 12:
                hm = f"{ldt[8:10]}:{ldt[10:12]}"
                cp = _num(p.get("currentPrice"))
                if cp is not None:
                    pts[hm] = round(cp, 2)
        return last_close, pts
    except Exception:
        return None, {}


def _downsample_hm_keys(sorted_hms, step_min=2):
    """시각 키를 step_min 간격으로 균일 샘플링 (시작·종료·세션 경계 시각은 항상 유지)"""
    if len(sorted_hms) <= 120:
        return list(sorted_hms)
    out = []
    last_m = -999
    for i, hm in enumerate(sorted_hms):
        try:
            m = int(hm[:2]) * 60 + int(hm[3:5])
        except Exception:
            continue
        is_edge = (i == 0 or i == len(sorted_hms) - 1 or hm in ("08:00", "08:50", "09:00", "09:01", "15:20", "15:30", "20:00"))
        if is_edge or (m - last_m >= step_min):
            out.append(hm)
            last_m = m
    return out


def _pack_investor_series(hm_map, idx_map=None, last_close=None):
    """시각별 투자자 딕셔너리를 차트용 컴팩트 배열 구조로 패킹"""
    series_keys = ("ind", "frg", "inst", "fin", "trust", "priv", "pension")
    sorted_hms = sorted(hm_map.keys())
    sampled = _downsample_hm_keys(sorted_hms, step_min=2)
    packed = {"t": sampled}
    for k in series_keys:
        packed[k] = [hm_map[hm].get(k, 0.0) for hm in sampled]
    if idx_map is not None:
        idx_arr = []
        last_idx = None
        idx_sorted = sorted(idx_map.keys())
        p_ptr = 0
        for hm in sampled:
            while p_ptr < len(idx_sorted) and idx_sorted[p_ptr] <= hm:
                last_idx = idx_map[idx_sorted[p_ptr]]
                p_ptr += 1
            idx_arr.append(last_idx)
        packed["idx"] = idx_arr
        packed["lastClose"] = last_close
    return packed


def fetch_intraday_investor_flow(trade_date=None):
    """당일(08:00~20:00) KRX·NXT 통합 및 분리 투자자별 매매동향(코스피·코스닥·코스피200선물) 시계열 수집"""
    bizdate = re.sub(r"[^0-9]", "", str(trade_date or ""))
    if len(bizdate) != 8:
        bizdate = datetime.now(KST).strftime("%Y%m%d")

    tasks = {
        "KRX_KOSPI": lambda: _fetch_naver_investor_time_series("KRX", "KOSPI", bizdate),
        "NXT_KOSPI": lambda: _fetch_naver_investor_time_series("NXT", "KOSPI", bizdate),
        "KRX_KOSDAQ": lambda: _fetch_naver_investor_time_series("KRX", "KOSDAQ", bizdate),
        "NXT_KOSDAQ": lambda: _fetch_naver_investor_time_series("NXT", "KOSDAQ", bizdate),
        "KRX_FUT": lambda: _fetch_naver_investor_time_series("KRX", "FUT", bizdate),
        "IDX_KOSPI": lambda: _fetch_naver_index_intraday("KOSPI"),
        "IDX_KOSDAQ": lambda: _fetch_naver_index_intraday("KOSDAQ"),
    }
    res = {}
    with ThreadPoolExecutor(max_workers=7) as ex:
        futs = {ex.submit(fn): key for key, fn in tasks.items()}
        for f in as_completed(futs):
            key = futs[f]
            try:
                res[key] = f.result()
            except Exception:
                res[key] = (bizdate, {}) if not key.startswith("IDX_") else (None, {})

    actual_bd = bizdate
    for k in ("KRX_KOSPI", "NXT_KOSPI", "KRX_KOSDAQ", "NXT_KOSDAQ"):
        bd_k = res.get(k, (bizdate, {}))[0]
        if bd_k and len(bd_k) == 8:
            actual_bd = bd_k
            break

    krx_kp = res.get("KRX_KOSPI", (actual_bd, {}))[1]
    nxt_kp = res.get("NXT_KOSPI", (actual_bd, {}))[1]
    krx_kq = res.get("KRX_KOSDAQ", (actual_bd, {}))[1]
    nxt_kq = res.get("NXT_KOSDAQ", (actual_bd, {}))[1]
    krx_fut = res.get("KRX_FUT", (actual_bd, {}))[1]
    kp_lc, kp_idx = res.get("IDX_KOSPI", (None, {}))
    kq_lc, kq_idx = res.get("IDX_KOSDAQ", (None, {}))

    all_fields = ("ind", "frg", "inst", "fin", "trust", "priv", "pension", "ins", "bank", "etcFin", "etcCorp")

    def _combine_krx_nxt(krx_m, nxt_m):
        union_hms = sorted(set(krx_m.keys()) | set(nxt_m.keys()))
        comb = {}
        last_k = {f: 0.0 for f in all_fields}
        last_n = {f: 0.0 for f in all_fields}
        for hm in union_hms:
            if hm in krx_m:
                last_k = krx_m[hm]
            if hm in nxt_m:
                last_n = nxt_m[hm]
            comb[hm] = {f: round(last_k.get(f, 0.0) + last_n.get(f, 0.0), 1) for f in all_fields}
        return comb

    comb_kp = _combine_krx_nxt(krx_kp, nxt_kp)
    comb_kq = _combine_krx_nxt(krx_kq, nxt_kq)

    def _latest(m):
        if not m:
            return None
        hm = max(m.keys())
        return {k: v for k, v in m[hm].items() if k != "_qty"}

    def _latest_qty(m):
        if not m:
            return None
        hm = max(m.keys())
        return m[hm].get("_qty")

    all_times = list(comb_kp.keys()) + list(comb_kq.keys())
    latest_time = max(all_times) if all_times else ""
    fut_latest_time = max(krx_fut.keys()) if krx_fut else ""

    bd_fmt = f"{actual_bd[:4]}-{actual_bd[4:6]}-{actual_bd[6:8]}" if len(actual_bd) == 8 else str(trade_date or "")

    return {
        "bizdate": bd_fmt,
        "latestTime": latest_time,
        "futLatestTime": fut_latest_time,
        "summary": {
            "COMBINED": {
                "KOSPI": _latest(comb_kp),
                "KOSDAQ": _latest(comb_kq),
                "FUT": _latest(krx_fut),
                "FUT_QTY": _latest_qty(krx_fut),
            },
            "KRX": {
                "KOSPI": _latest(krx_kp),
                "KOSDAQ": _latest(krx_kq),
                "FUT": _latest(krx_fut),
                "FUT_QTY": _latest_qty(krx_fut),
            },
            "NXT": {
                "KOSPI": _latest(nxt_kp),
                "KOSDAQ": _latest(nxt_kq),
            },
        },
        "series": {
            "COMBINED": {
                "KOSPI": _pack_investor_series(comb_kp, kp_idx, kp_lc),
                "KOSDAQ": _pack_investor_series(comb_kq, kq_idx, kq_lc),
                "FUT": _pack_investor_series(krx_fut),
            },
            "KRX": {
                "KOSPI": _pack_investor_series(krx_kp, kp_idx, kp_lc),
                "KOSDAQ": _pack_investor_series(krx_kq, kq_idx, kq_lc),
                "FUT": _pack_investor_series(krx_fut),
            },
            "NXT": {
                "KOSPI": _pack_investor_series(nxt_kp, kp_idx, kp_lc),
                "KOSDAQ": _pack_investor_series(nxt_kq, kq_idx, kq_lc),
            },
        },
    }


def _is_ny_dst_for_date(date_str):
    """주어진 YYYY-MM-DD 기준 뉴욕 서머타임(EDT) 여부를 반환합니다 (EDT=07~익06시, EST=08~익07시)."""
    try:
        dt_base = datetime.strptime(str(date_str)[:10], "%Y-%m-%d")
    except Exception:
        dt_base = datetime.now(KST).replace(tzinfo=None)
    try:
        from zoneinfo import ZoneInfo
        dt_ny = datetime(dt_base.year, dt_base.month, dt_base.day, 12, 0, tzinfo=ZoneInfo("America/New_York"))
        return bool(dt_ny.dst() and dt_ny.dst().total_seconds() > 0)
    except Exception:
        y = dt_base.year
        mar1 = datetime(y, 3, 1)
        dst_start = mar1 + timedelta(days=(6 - mar1.weekday()) % 7 + 7)
        nov1 = datetime(y, 11, 1)
        dst_end = nov1 + timedelta(days=(6 - nov1.weekday()) % 7)
        return dst_start <= dt_base < dst_end


def _session_key_to_min(key):
    """세션 시각 키('08:00' 또는 익일 '+00:30')를 시작일 00:00 기준 분(int)으로 변환합니다."""
    s = str(key or "").strip()
    is_next = s.startswith("+")
    if is_next:
        s = s[1:]
    try:
        hh, mm = s.split(":")[:2]
        return (1440 if is_next else 0) + int(hh) * 60 + int(mm)
    except Exception:
        return 0


def _downsample_session_keys(keys, step_min=5, keep_mins=()):
    """세션 시각 키 목록을 정렬하고 step_min 간격으로 다운샘플링합니다 (핵심 경계 시각 보존)."""
    ordered = sorted(set(keys), key=_session_key_to_min)
    if len(ordered) <= 2:
        return ordered
    keep_set = set(keep_mins)
    out = [ordered[0]]
    last_m = _session_key_to_min(ordered[0])
    for i in range(1, len(ordered) - 1):
        k = ordered[i]
        m = _session_key_to_min(k)
        if (m - last_m) >= step_min or (m in keep_set):
            out.append(k)
            last_m = m
    if out[-1] != ordered[-1]:
        out.append(ordered[-1])
    return out


def _fetch_yahoo_future_sessions_kst(symbol):
    """Yahoo Finance에서 미국 선물(NQ=F, ES=F) 최근 5일 전체 23시간 세션(DST 자동 반영) 수집"""
    sessions = {}
    meta_prev = None
    # 5d 5m으로 전날 포함 23시간 전체 수집 후, 2d 2m으로 최근 구간 정밀 보강
    for rng, itv in (("5d", "5m"), ("2d", "2m")):
        try:
            url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?interval={itv}&range={rng}"
            r = requests.get(url, headers={"User-Agent": UA}, timeout=11)
            if r.status_code != 200:
                continue
            res_list = ((r.json() or {}).get("chart") or {}).get("result") or []
            if not res_list:
                continue
            j = res_list[0]
            meta = j.get("meta") or {}
            pc = _num(meta.get("previousClose")) or _num(meta.get("chartPreviousClose"))
            if pc:
                meta_prev = pc
            ts_list = j.get("timestamp") or []
            closes = (((j.get("indicators") or {}).get("quote") or [{}])[0].get("close")) or []

            for t, c in zip(ts_list, closes):
                if c is None:
                    continue
                dt = datetime.fromtimestamp(t, KST)
                d_str = dt.strftime("%Y-%m-%d")
                start_h = 7 if _is_ny_dst_for_date(d_str) else 8
                if dt.hour >= start_h:
                    sess_d = d_str
                    key = dt.strftime("%H:%M")
                else:
                    prev_d = (dt.date() - timedelta(days=1)).strftime("%Y-%m-%d")
                    prev_end_h = 6 if _is_ny_dst_for_date(prev_d) else 7
                    if dt.hour > prev_end_h or (dt.hour == prev_end_h and dt.minute > 5):
                        continue
                    sess_d = prev_d
                    key = "+" + dt.strftime("%H:%M")
                sessions.setdefault(sess_d, {})[key] = round(float(c), 2)
        except Exception:
            continue
    return meta_prev, sessions


def _fetch_yahoo_kr_history_5m(symbol):
    """Yahoo Finance에서 한국 지수/ETF(^KS11, ^KQ11, 449190.KS) 최근 5일 5분봉 수집 (전날 그래프 보완용)"""
    by_date = {}
    try:
        url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?interval=5m&range=5d"
        r = requests.get(url, headers={"User-Agent": UA}, timeout=11)
        if r.status_code != 200:
            return by_date
        res_list = ((r.json() or {}).get("chart") or {}).get("result") or []
        if not res_list:
            return by_date
        j = res_list[0]
        ts_list = j.get("timestamp") or []
        closes = (((j.get("indicators") or {}).get("quote") or [{}])[0].get("close")) or []
        for t, c in zip(ts_list, closes):
            if c is None:
                continue
            dt = datetime.fromtimestamp(t, KST)
            hm = dt.strftime("%H:%M")
            if "09:00" <= hm <= "15:35":
                by_date.setdefault(dt.strftime("%Y-%m-%d"), {})[hm] = round(float(c), 2)
    except Exception:
        pass
    return by_date


def _fetch_naver_item_intraday(code):
    """네이버 증권 개별 종목/ETF 당일 1분봉 추이 수집 (실시간 0분 지연, 09:00~15:30)"""
    url = f"https://api.stock.naver.com/chart/domestic/item/{code}?periodType=day"
    try:
        r = requests.get(url, headers=NAVER_HDR, timeout=9)
        if r.status_code != 200:
            return None, {}
        d = r.json()
        last_close = _num(d.get("lastClosePrice"))
        pts = {}
        for p in (d.get("priceInfos") or []):
            ldt = str(p.get("localDateTime") or "")
            if len(ldt) >= 12:
                hm = f"{ldt[8:10]}:{ldt[10:12]}"
                cp = _num(p.get("currentPrice"))
                if cp is not None:
                    pts[hm] = round(cp, 2)
        return last_close, pts
    except Exception:
        return None, {}


def _pack_nq_kospi_session(sess_date, nq_prev, nq_pts, etf_prev, etf_pts, es_prev, es_pts, kp_prev, kp_pts, kq_prev, kq_pts, step_min=5):
    """단일 거래일(23시간 CME 세션 + KRX 정규장) 시계열을 통합 그리드로 패키징합니다."""
    is_dst = _is_ny_dst_for_date(sess_date)
    start_min = 420 if is_dst else 480          # 07:00 (EDT) / 08:00 (EST)
    end_min = start_min + 1380                  # 익06:00 (EDT) / 익07:00 (EST)
    us_open_min = 1350 if is_dst else 1410      # 22:30 (EDT) / 23:30 (EST)
    us_close_min = 1740 if is_dst else 1800     # 익05:00 (EDT) / 익06:00 (EST)
    session_label = "07:00 ~ 익일 06:00 (서머타임 EDT)" if is_dst else "08:00 ~ 익일 07:00 (표준시 EST)"

    raw_keys = set(nq_pts.keys()) | set(etf_pts.keys()) | set(kp_pts.keys()) | set(kq_pts.keys()) | set(es_pts.keys())
    valid_keys = [k for k in raw_keys if start_min <= _session_key_to_min(k) <= end_min]
    keep_marks = (start_min, 540, 930, 1200, us_open_min, us_close_min, end_min)
    sampled = _downsample_session_keys(valid_keys, step_min=step_min, keep_mins=keep_marks)

    def _align_series(pts_map, stop_after_last=True):
        if not pts_map or not sampled:
            return [None] * len(sampled)
        ordered = sorted(pts_map.keys(), key=_session_key_to_min)
        first_m = _session_key_to_min(ordered[0])
        last_m = _session_key_to_min(ordered[-1])
        arr = []
        last_v = None
        ptr = 0
        for k in sampled:
            km = _session_key_to_min(k)
            if km < first_m:
                arr.append(None)
                continue
            if stop_after_last and km > last_m:
                arr.append(None)
                continue
            while ptr < len(ordered) and _session_key_to_min(ordered[ptr]) <= km:
                last_v = pts_map[ordered[ptr]]
                ptr += 1
            arr.append(last_v)
        return arr

    def _meta_box(prev_c, pts_map):
        if not pts_map:
            return {"price": None, "prevClose": round(float(prev_c), 2) if prev_c else None, "chgPct": None, "base08": None, "base09": None, "latestTime": ""}
        ordered = sorted(pts_map.keys(), key=_session_key_to_min)
        latest_k = ordered[-1]
        latest_p = pts_map[latest_k]
        chg_pct = round((latest_p / prev_c - 1.0) * 100.0, 2) if (prev_c and prev_c > 0) else None
        b08 = pts_map[ordered[0]]
        k09 = [k for k in ordered if _session_key_to_min(k) >= 540]
        b09 = pts_map[k09[0]] if k09 else b08
        return {
            "price": latest_p,
            "prevClose": round(float(prev_c), 2) if prev_c else None,
            "chgPct": chg_pct,
            "base08": b08,
            "base09": b09,
            "latestTime": latest_k,
        }

    etf_meta = _meta_box(etf_prev, etf_pts)
    etf_meta["code"] = "449190"
    etf_meta["name"] = "KODEX 미국나스닥100(H)"

    return {
        "tradeDate": sess_date,
        "isDst": is_dst,
        "startMin": start_min,
        "endMin": end_min,
        "usOpenMin": us_open_min,
        "usCloseMin": us_close_min,
        "sessionLabel": session_label,
        "latestTime": sampled[-1] if sampled else "",
        "nq": _meta_box(nq_prev, nq_pts),
        "nqEtf": etf_meta,
        "es": _meta_box(es_prev, es_pts),
        "kospi": _meta_box(kp_prev, kp_pts),
        "kosdaq": _meta_box(kq_prev, kq_pts),
        "t": sampled,
        "nqP": _align_series(nq_pts, stop_after_last=True),
        "nqEtfP": _align_series(etf_pts, stop_after_last=True),
        "esP": _align_series(es_pts, stop_after_last=True),
        "kpP": _align_series(kp_pts, stop_after_last=True),
        "kqP": _align_series(kq_pts, stop_after_last=True),
    }


def fetch_nasdaq_kospi_intraday(trade_date=None):
    """당일 + 전날 전체 23시간 CME 세션(표준시 08~익07시 / 서머타임 07~익06시) 나스닥100 선물 · 나스닥(H) 실시간 · S&P선물 · 코스피 · 코스닥 결합"""
    td = str(trade_date or datetime.now(KST).strftime("%Y-%m-%d"))
    tasks = {
        "NQ": lambda: _fetch_yahoo_future_sessions_kst("NQ=F"),
        "ES": lambda: _fetch_yahoo_future_sessions_kst("ES=F"),
        "NQ_ETF": lambda: _fetch_naver_item_intraday("449190"),
        "KP": lambda: _fetch_naver_index_intraday("KOSPI"),
        "KQ": lambda: _fetch_naver_index_intraday("KOSDAQ"),
        "YH_KP": lambda: _fetch_yahoo_kr_history_5m("^KS11"),
        "YH_KQ": lambda: _fetch_yahoo_kr_history_5m("^KQ11"),
        "YH_ETF": lambda: _fetch_yahoo_kr_history_5m("449190.KS"),
    }
    res = {}
    with ThreadPoolExecutor(max_workers=8) as ex:
        futs = {ex.submit(fn): k for k, fn in tasks.items()}
        for f in as_completed(futs):
            k = futs[f]
            try:
                res[k] = f.result()
            except Exception:
                res[k] = {} if k.startswith("YH_") else (None, {})

    nq_meta_prev, nq_sessions = res.get("NQ", (None, {}))
    es_meta_prev, es_sessions = res.get("ES", (None, {}))
    etf_prev, etf_pts = res.get("NQ_ETF", (None, {}))
    kp_prev, kp_pts = res.get("KP", (None, {}))
    kq_prev, kq_pts = res.get("KQ", (None, {}))
    yh_kp = res.get("YH_KP") or {}
    yh_kq = res.get("YH_KQ") or {}
    yh_etf = res.get("YH_ETF") or {}

    # 당일/전날 CME 세션 날짜 결정 (09시 이후 국내장 분봉이 시작됐거나 NQ 오늘 봉이 도착하면 즉시 오늘 세션으로 전환)
    nq_dates = sorted(d for d, m in nq_sessions.items() if m)
    has_today_nq = bool(td in nq_sessions and nq_sessions[td])
    has_today_kr = bool(kp_pts or kq_pts) and (datetime.now(KST).hour >= 9)
    cur_d = td if (has_today_nq or has_today_kr) else (nq_dates[-1] if nq_dates else td)
    prev_candidates = [d for d in nq_dates if d < cur_d]
    prev_d = prev_candidates[-1] if prev_candidates else None

    def _session_prev_close(sess_map, target_d, fallback_prev=None):
        earlier = sorted(d for d in sess_map.keys() if d < target_d and sess_map[d])
        if earlier:
            prev_m = sess_map[earlier[-1]]
            last_k = max(prev_m.keys(), key=_session_key_to_min)
            return prev_m[last_k]
        return fallback_prev

    def _hist_kr_series(yh_map, target_d, official_close=None):
        pts = dict(yh_map.get(target_d) or {})
        if official_close and pts:
            pts["15:30"] = round(float(official_close), 2)
        earlier_d = sorted(d for d in yh_map.keys() if d < target_d and yh_map[d])
        prev_c = None
        if earlier_d:
            em = yh_map[earlier_d[-1]]
            prev_c = em[max(em.keys())]
        return prev_c, pts

    cur_nq_pts = nq_sessions.get(cur_d) or {}
    cur_es_pts = es_sessions.get(cur_d) or {}
    cur_nq_prev = _session_prev_close(nq_sessions, cur_d, nq_meta_prev)
    cur_es_prev = _session_prev_close(es_sessions, cur_d, es_meta_prev)

    # 08:00~08:11(Yahoo 10분 지연으로 오늘 NQ 첫 봉 대기 중) 어제 세션을 표시할 때도 어제 코스피·코스닥 선이 비지 않도록 보완
    if cur_d == td:
        cur_kp_prev, cur_kp_pts = kp_prev, kp_pts
        cur_kq_prev, cur_kq_pts = kq_prev, kq_pts
        cur_etf_prev, cur_etf_pts = etf_prev, etf_pts
    else:
        cur_kp_prev, cur_kp_pts = _hist_kr_series(yh_kp, cur_d, kp_prev)
        cur_kq_prev, cur_kq_pts = _hist_kr_series(yh_kq, cur_d, kq_prev)
        cur_etf_prev, cur_etf_pts = _hist_kr_series(yh_etf, cur_d, etf_prev)

    today_packed = _pack_nq_kospi_session(
        cur_d,
        cur_nq_prev, cur_nq_pts,
        cur_etf_prev, cur_etf_pts,
        cur_es_prev, cur_es_pts,
        cur_kp_prev, cur_kp_pts,
        cur_kq_prev, cur_kq_pts,
        step_min=4,
    )

    # 전날 전체 23시간 세션(전날 08:00/07:00 ~ 오늘 새벽 07:00/06:00) 조립
    prev_packed = None
    if prev_d:
        p_nq_pts = nq_sessions.get(prev_d) or {}
        p_es_pts = es_sessions.get(prev_d) or {}
        p_nq_prev = _session_prev_close(nq_sessions, prev_d, None)
        p_es_prev = _session_prev_close(es_sessions, prev_d, None)

        p_kp_prev, p_kp_pts = _hist_kr_series(yh_kp, prev_d, kp_prev if cur_d == td else cur_kp_prev)
        p_kq_prev, p_kq_pts = _hist_kr_series(yh_kq, prev_d, kq_prev if cur_d == td else cur_kq_prev)
        p_etf_prev, p_etf_pts = _hist_kr_series(yh_etf, prev_d, etf_prev if cur_d == td else cur_etf_prev)

        prev_packed = _pack_nq_kospi_session(
            prev_d,
            p_nq_prev, p_nq_pts,
            p_etf_prev, p_etf_pts,
            p_es_prev, p_es_pts,
            p_kp_prev, p_kp_pts,
            p_kq_prev, p_kq_pts,
            step_min=5,
        )

    today_packed["prevSession"] = prev_packed
    return today_packed


def load_or_fetch_kr_sector_map(here, max_age_days=7):
    """네이버 공식 WICS 업종(79개) → 종목코드 매핑을 로드하거나 주 1회 자동 갱신합니다."""
    cache_path = os.path.join(here, "kr_sector_map.json")
    now_ts = int(datetime.now(KST).timestamp())
    if os.path.isfile(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                cached = json.load(f)
            if isinstance(cached, dict) and cached.get("map") and (now_ts - int(cached.get("ts") or 0)) < max_age_days * 86400:
                return cached["map"]
        except Exception:
            pass

    sector_map = {}
    try:
        r = requests.get("https://m.stock.naver.com/api/stocks/industry?page=1&pageSize=100", headers=NAVER_HDR, timeout=10)
        groups = (r.json() or {}).get("groups") or [] if r.status_code == 200 else []
    except Exception:
        groups = []

    def _norm_sec(nm):
        s = str(nm or "").strip()
        if s in ("제약", "생물공학"):
            return "제약·바이오"
        return s or "기타"

    def _fetch_one(g):
        no = g.get("no")
        sec = _norm_sec(g.get("name"))
        rows = []
        for pg in range(1, 4):
            try:
                resp = requests.get(
                    f"https://m.stock.naver.com/api/stocks/industry/{no}?page={pg}&pageSize=100",
                    headers=NAVER_HDR,
                    timeout=9,
                )
                if resp.status_code != 200:
                    break
                stks = (resp.json() or {}).get("stocks") or []
                for s in stks:
                    cd = str(s.get("itemCode") or "").strip().zfill(6)
                    if cd:
                        rows.append((cd, sec))
                if len(stks) < 100:
                    break
            except Exception:
                break
        return rows

    if groups:
        with ThreadPoolExecutor(max_workers=14) as ex:
            for res in ex.map(_fetch_one, groups):
                for cd, sec in res:
                    sector_map[cd] = sec

    if sector_map:
        try:
            with open(cache_path, "w", encoding="utf-8") as f:
                json.dump({"ts": now_ts, "updatedAt": datetime.now(KST).strftime("%Y-%m-%d"), "map": sector_map}, f, ensure_ascii=False, separators=(",", ":"))
        except Exception:
            pass
    elif os.path.isfile(cache_path):
        try:
            return (json.load(open(cache_path, "r", encoding="utf-8")) or {}).get("map") or {}
        except Exception:
            pass
    return sector_map


def _fetch_kr_weekly_perf_map(here=HERE):
    """TradingView Korea Scanner API에서 국내 상장사 주간(5거래일, Perf.W) 등락률을 0.5초 만에 일괄 조회."""
    perf_map = {}
    try:
        r = requests.post(
            "https://scanner.tradingview.com/korea/scan",
            headers={
                "User-Agent": UA,
                "Origin": "https://www.tradingview.com",
                "Referer": "https://www.tradingview.com/",
            },
            json={
                "columns": ["name", "Perf.W"],
                "filter": [{"left": "type", "operation": "equal", "right": "stock"}],
                "sort": {"sortBy": "market_cap_basic", "sortOrder": "desc"},
                "range": [0, 1800],
            },
            timeout=10,
        )
        if r.status_code == 200:
            for row in ((r.json() or {}).get("data") or []):
                d = row.get("d") or []
                if len(d) >= 2 and d[0] and d[1] is not None:
                    cd = str(d[0]).strip().zfill(6)
                    perf_map[cd] = round(float(d[1]), 2)
    except Exception:
        pass
    # API 일시 오류 시 직전 kr_market.json의 주간 등락률 폴백 유지
    if not perf_map:
        try:
            prev_p = os.path.join(here, "kr_market.json")
            if os.path.isfile(prev_p):
                pm = (json.load(open(prev_p, "r", encoding="utf-8")) or {}).get("marketMap") or {}
                for arr in pm.values():
                    if isinstance(arr, list):
                        for it in arr:
                            if isinstance(it, dict) and it.get("c") and it.get("w") is not None:
                                perf_map[str(it["c"]).zfill(6)] = round(float(it["w"]), 2)
        except Exception:
            pass
    return perf_map


def build_kr_market_map(uni, rt_map, sector_map):
    """코스피 200 · 코스닥 150 한국 마켓맵(업종별 시총 트리맵 · 일간 1D + 주간 5D) 데이터 생성"""
    weekly_map = _fetch_kr_weekly_perf_map(HERE)
    out = {"KOSPI200": [], "KOSDAQ150": []}
    for mkt, key, limit in (("KOSPI", "KOSPI200", 200), ("KOSDAQ", "KOSDAQ150", 150)):
        cands = [u for u in uni.values() if u.get("market") == mkt]
        # 실시간 시총이 있으면 반영해 정렬
        enriched = []
        for u in cands:
            cd = u["code"]
            rt = rt_map.get(cd) or {}
            mcap = rt.get("mcapEok") or u.get("mcapEok") or 0
            if not mcap or mcap <= 0:
                continue
            krx_p = rt.get("krxPrice")
            krx_chg = rt.get("krxChg")
            if krx_p is None and krx_chg is None:
                continue
            nxt_chg = rt.get("nxtChg") if rt.get("hasNxt") else None
            nxt_p = rt.get("nxtPrice") if rt.get("hasNxt") else None
            krx_v = rt.get("krxValEok") or 0
            nxt_v = rt.get("nxtValEok") or 0
            sec = sector_map.get(cd) or "기타"
            w_chg = weekly_map.get(cd)
            enriched.append({
                "c": cd,
                "n": rt.get("name") or u.get("name") or cd,
                "s": sec,
                "m": round(float(mcap), 1),
                "p": int(round(krx_p)) if krx_p else 0,
                "r": round(float(krx_chg or 0.0), 2),
                "w": w_chg if w_chg is not None else round(float(krx_chg or 0.0), 2),
                "np": int(round(nxt_p)) if nxt_p else None,
                "nr": round(float(nxt_chg), 2) if nxt_chg is not None else None,
                "v": round(float(krx_v), 1),
                "nv": round(float(nxt_v), 1),
            })
        enriched.sort(key=lambda x: x["m"], reverse=True)
        out[key] = enriched[:limit]
    return out


def fetch_google_kr_news(query, limit=3, days=3):
    """Google News KR RSS에서 국내 시장/테마 최신 뉴스 수집"""
    try:
        url = (
            "https://news.google.com/rss/search?"
            f"q={urllib.parse.quote(f'{query} when:{days}d')}&hl=ko&gl=KR&ceid=KR:ko"
        )
        r = requests.get(url, headers={"User-Agent": UA}, timeout=9)
        if r.status_code != 200:
            return []
        root = ET.fromstring(r.text)
        items = []
        seen = set()
        for it in root.findall("./channel/item"):
            raw_title = (it.findtext("title") or "").strip()
            link = (it.findtext("link") or "").strip()
            pub_raw = (it.findtext("pubDate") or "").strip()
            source_el = it.find("source")
            press = (source_el.text or "").strip() if source_el is not None else ""
            title = raw_title
            if " - " in raw_title:
                t_part, p_part = raw_title.rsplit(" - ", 1)
                if t_part.strip():
                    title = t_part.strip()
                if not press and p_part.strip():
                    press = p_part.strip()
            if not title or not link:
                continue
            norm = re.sub(r"[^0-9A-Za-z가-힣]", "", title)[:16]
            if not norm or norm in seen:
                continue
            seen.add(norm)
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
        items.sort(key=lambda x: x["pubTs"], reverse=True)
        return [
            {"title": x["title"], "press": x["press"], "link": x["link"], "pubKst": x["pubKst"]}
            for x in items[:limit]
        ]
    except Exception:
        return []


def collect_kr_market(here=HERE):
    print("=" * 80)
    print(" ▶ 국내 시장 브리핑 · NXT(넥스트레이드) 집중 매수 · 국내 섹터 강도 수집 시작")
    print("=" * 80)

    print("[1/4] 코스피/코스닥 지수 · 환율 · 시총 상위 ~800종목 및 네이버 공식 테마 종목 확장 스캔 중...")
    indices = fetch_kr_indices()
    uni = fetch_kr_top_universe(pages_per_market=4)
    active_baskets = expand_kr_theme_baskets(max_per_theme=18)

    theme_codes = {
        cd for _tid, _tnm, _ico, _nq, members in active_baskets
        for cd, _nm, _desc in members
    }
    all_codes = sorted(set(uni.keys()) | theme_codes)
    print(f"  - 지수 {len(indices)}개 · 실시간 폴링 대상 {len(all_codes)}종목 (유니버스 {len(uni)} + 테마 {len(theme_codes)}종목)")

    print("[2/4] 네이버 실시간 배치 폴링 (KRX 정규장 + NXT 프리/애프터마켓) 실행 중...")
    rt_map = fetch_realtime_batch(all_codes)
    nxt_stocks = [v for v in rt_map.values() if v.get("hasNxt") and (v.get("nxtValEok") or 0) > 0]
    print(f"  - 실시간 시세 수신: {len(rt_map)}/{len(all_codes)}종목 · NXT 거래 종목: {len(nxt_stocks)}종목")

    # 현재 세션 판별:
    # - 08:00~08:55 프리마켓(PRE_MARKET) 시간대에만 NXT를 기본으로, 그 외 전체 시간대는 전체 시장(KRX 정규장) 기본!
    now_kst_check = datetime.now(KST)
    sam = rt_map.get("005930") or (nxt_stocks[0] if nxt_stocks else {})
    any_pre = any(x.get("nxtSession") == "PRE_MARKET" for x in nxt_stocks)
    nxt_session = "PRE_MARKET" if any_pre else (sam.get("nxtSession") or "")
    nxt_status = sam.get("nxtStatus") or ""
    nxt_time = sam.get("nxtTime") or ""
    krx_status = sam.get("krxStatus") or ""
    krx_time = sam.get("krxTime") or ""
    is_morning_nxt_window = (now_kst_check.weekday() < 5 and now_kst_check.hour == 8 and now_kst_check.minute <= 55)

    if nxt_session == "PRE_MARKET" or is_morning_nxt_window:
        session_label = "🌅 NXT 프리마켓 실시간 (08:00~08:50 · 10분 갱신)" if (nxt_status == "OPEN" or now_kst_check.minute < 50) else "🌅 NXT 프리마켓 마감"
        default_mode = "NXT"
    elif krx_status == "OPEN":
        session_label = "🏛️ KRX 전체 시장 장중 실시간"
        default_mode = "KRX"
    elif nxt_session == "AFTER_MARKET" and nxt_status == "OPEN":
        session_label = "🌙 KRX 마감 · NXT 애프터마켓 진행 중"
        default_mode = "KRX"
    else:
        session_label = "🏛️ 국내 전체 시장 마감 (KRX + NXT)"
        default_mode = "KRX"

    # 코드 -> 소속 테마명 매핑 (거래대금/급등 TOP 리스트에 테마 태그 표시용)
    code_to_theme = {}
    for _tid, tname, _ico, _nq, members in active_baskets:
        if _tid == "kr_top10":
            continue
        for cd, _nm, _desc in members:
            code_to_theme.setdefault(cd, tname)

    def _stock_row(v):
        kv = v.get("krxValEok") or 0.0
        nv = v.get("nxtValEok") or 0.0
        return {
            "code": v["code"],
            "name": v["name"],
            "market": v["market"],
            "theme": code_to_theme.get(v["code"], ""),
            "nxtPrice": v["nxtPrice"],
            "nxtChg": v["nxtChg"],
            "nxtValEok": v["nxtValEok"],
            "nxtValTxt": v["nxtValTxt"],
            "nxtVol": v["nxtVol"],
            "krxPrice": v["krxPrice"],
            "krxChg": v["krxChg"],
            "krxValEok": v["krxValEok"],
            "totalValEok": round(kv + nv, 1),
            "mcapEok": (uni.get(v["code"]) or {}).get("mcapEok"),
        }

    # 1) NXT 거래대금 TOP 25 & NXT 급등 TOP 25
    nxt_by_val = sorted(nxt_stocks, key=lambda x: x.get("nxtValEok") or 0, reverse=True)
    nxt_top_val = [_stock_row(x) for x in nxt_by_val[:25]]

    min_nxt_val = 1.0 if nxt_session == "PRE_MARKET" else 10.0
    nxt_surge_pool = [
        x for x in nxt_stocks
        if (x.get("nxtValEok") or 0) >= min_nxt_val and x.get("nxtChg") is not None
    ]
    if len(nxt_surge_pool) < 15:
        nxt_surge_pool = [x for x in nxt_stocks if x.get("nxtChg") is not None]
    nxt_surge_pool.sort(key=lambda x: x.get("nxtChg") or -999, reverse=True)
    nxt_top_up = [_stock_row(x) for x in nxt_surge_pool[:25]]

    # 2) 전체 시장 (KRX 정규장) 거래대금 TOP 25 & 급등 TOP 25
    all_krx_stocks = [v for v in rt_map.values() if v.get("krxPrice") is not None]
    krx_by_val = sorted(
        [v for v in all_krx_stocks if (v.get("krxValEok") or 0) > 0],
        key=lambda x: x.get("krxValEok") or 0,
        reverse=True,
    )
    krx_top_val = [_stock_row(x) for x in krx_by_val[:25]]

    krx_surge_pool = [
        v for v in all_krx_stocks
        if (v.get("krxValEok") or 0) >= 50.0 and v.get("krxChg") is not None
    ]
    if len(krx_surge_pool) < 15:
        krx_surge_pool = [v for v in all_krx_stocks if v.get("krxChg") is not None]
    krx_surge_pool.sort(key=lambda x: x.get("krxChg") or -999, reverse=True)
    krx_top_up = [_stock_row(x) for x in krx_surge_pool[:25]]

    # 60일 일간 차트 대상 선정: 테마별 시총 상위 6종목 + 등락률 상위 8종목 + 거래대금 상위 6종목 (차트 TOP6 보장 & 속도 최적화)
    d60_target_codes = set()
    for _tid, _tnm, _ico, _nq, members in active_baskets:
        m_cds = [cd for cd, _nm, _desc in members]
        by_mcap = sorted(
            m_cds,
            key=lambda c: ((rt_map.get(c) or {}).get("mcapEok") or (uni.get(c) or {}).get("mcapEok") or 0),
            reverse=True,
        )
        by_chg = sorted(
            m_cds,
            key=lambda c: ((rt_map.get(c) or {}).get("nxtChg") if default_mode == "NXT" else (rt_map.get(c) or {}).get("krxChg")) or -999,
            reverse=True,
        )
        by_val = sorted(
            m_cds,
            key=lambda c: ((rt_map.get(c) or {}).get("nxtValEok") if default_mode == "NXT" else (rt_map.get(c) or {}).get("krxValEok")) or 0,
            reverse=True,
        )
        d60_target_codes.update(by_mcap[:6])
        d60_target_codes.update(by_chg[:8])
        d60_target_codes.update(by_val[:6])

    print(f"[3/4] 국내 {len(active_baskets)}개 테마 뉴스 + 핵심 구성종목 {len(d60_target_codes)}개 60일 일간 누적등락률 병렬 수집 중...")
    theme_news_map = {}
    market_news = []
    daily60_dates, daily60_curves = [], {}
    with ThreadPoolExecutor(max_workers=16) as ex:
        fut_mkt = ex.submit(fetch_google_kr_news, "코스피 코스닥 특징주 OR 넥스트레이드 프리마켓", 10, 2)
        fut_d60 = ex.submit(fetch_kr_daily60_curves, sorted(d60_target_codes), rt_map, 60)
        futs_tn = {
            ex.submit(fetch_google_kr_news, nq, 3, 5): tid
            for tid, _tnm, _ico, nq, _mems in active_baskets
        }
        for fut in as_completed(futs_tn):
            tid = futs_tn[fut]
            try:
                theme_news_map[tid] = fut.result() or []
            except Exception:
                theme_news_map[tid] = []
        try:
            market_news = fut_mkt.result() or []
        except Exception:
            market_news = []
        try:
            daily60_dates, daily60_curves = fut_d60.result()
        except Exception:
            daily60_dates, daily60_curves = [], {}
    print(
        f"  - 테마 뉴스: {sum(1 for v in theme_news_map.values() if v)}/{len(active_baskets)}개 · "
        f"시장 뉴스: {len(market_news)}건 · 60일 일간 추이: {len(daily60_curves)}/{len(d60_target_codes)}종목 "
        f"({daily60_dates[0] if daily60_dates else '-'} ~ {daily60_dates[-1] if daily60_dates else '-'}, {len(daily60_dates)}거래일)"
    )

    # 국내 섹터 강도 보드 집계 (NXT 기준 + KRX 정규장 기준 + 테마별 NXT 합산 거래대금)
    sector_strength = []
    for tid, tname, ticon, _nq, members in active_baskets:
        rows = []
        for cd, nm, desc in members:
            v = rt_map.get(cd) or {}
            krx_c = v.get("krxChg")
            nxt_c = v.get("nxtChg") if v.get("hasNxt") else None
            eff_nxt_c = nxt_c if nxt_c is not None else krx_c
            rows.append({
                "code": cd,
                "name": v.get("name") or nm,
                "market": v.get("market") or "KOSPI",
                "mcapEok": v.get("mcapEok") or (uni.get(cd) or {}).get("mcapEok"),
                "desc": desc,
                "krxPrice": v.get("krxPrice"),
                "krxChg": krx_c,
                "krxValEok": v.get("krxValEok"),
                "hasNxt": bool(v.get("hasNxt")),
                "nxtPrice": v.get("nxtPrice"),
                "nxtChg": nxt_c,
                "effNxtChg": eff_nxt_c,
                "nxtValEok": v.get("nxtValEok") or 0.0,
            })
        krx_vals = [r["krxChg"] for r in rows if r["krxChg"] is not None]
        nxt_vals = [r["effNxtChg"] for r in rows if r["effNxtChg"] is not None]
        nxt_only_vals = [r["nxtChg"] for r in rows if r["nxtChg"] is not None]
        avg_krx = round(sum(krx_vals) / len(krx_vals), 2) if krx_vals else 0.0
        avg_nxt = round(sum(nxt_vals) / len(nxt_vals), 2) if nxt_vals else avg_krx
        tot_nxt_val_eok = round(sum(r["nxtValEok"] or 0.0 for r in rows), 1)
        tot_krx_val_eok = round(sum(r["krxValEok"] or 0.0 for r in rows), 1)

        rows.sort(key=lambda x: (x["effNxtChg"] if default_mode == "NXT" else x["krxChg"]) or -999, reverse=True)
        sector_strength.append({
            "id": tid,
            "name": tname,
            "icon": ticon,
            "avgKrxChg": avg_krx,
            "avgNxtChg": avg_nxt,
            "nxtCovered": len(nxt_only_vals),
            "count": len(rows),
            "upKrxCount": sum(1 for v in krx_vals if v > 0),
            "dnKrxCount": sum(1 for v in krx_vals if v < 0),
            "upNxtCount": sum(1 for v in nxt_vals if v > 0),
            "dnNxtCount": sum(1 for v in nxt_vals if v < 0),
            "nxtValEok": tot_nxt_val_eok,
            "krxValEok": tot_krx_val_eok,
            "news": theme_news_map.get(tid) or [],
            "stocks": rows,
        })

    # 거래대금이 가장 많이 몰린 테마 TOP 8 (NXT 기준 / KRX 전체 기준 각각 저장)
    nxt_theme_flow = sorted(
        [s for s in sector_strength if s["id"] != "kr_top10" and s["nxtValEok"] > 0],
        key=lambda x: x["nxtValEok"],
        reverse=True,
    )[:8]
    krx_theme_flow = sorted(
        [s for s in sector_strength if s["id"] != "kr_top10" and s["krxValEok"] > 0],
        key=lambda x: x["krxValEok"],
        reverse=True,
    )[:8]

    # 시간대별 변화 추적 스냅샷 누적 (같은 거래일 내 08:30 -> 10:03 -> 12:03 -> 14:03 -> 15:40 -> 20:05 자동 비교)
    now_kst_dt = datetime.now(KST)
    now_hhmm = now_kst_dt.strftime("%H:%M")
    trade_date = (nxt_time or krx_time or now_kst_dt.strftime("%Y-%m-%d"))[:10]

    prev_snapshots = []
    if os.path.isfile(os.path.join(here, "kr_market.json")):
        try:
            with open(os.path.join(here, "kr_market.json"), "r", encoding="utf-8") as f:
                old_kr = json.load(f)
            if old_kr.get("tradeDate") == trade_date:
                prev_snapshots = [
                    sp for sp in (old_kr.get("intradaySnapshots") or [])
                    if isinstance(sp, dict) and sp.get("sectors")
                ]
        except Exception:
            prev_snapshots = []

    idx_map = {x["code"]: x for x in indices}
    kp = idx_map.get("KOSPI") or {}
    kq = idx_map.get("KOSDAQ") or {}
    fx = idx_map.get("USDKRW") or {}

    if default_mode == "NXT":
        slot_tag = "NXT 프리"
    elif krx_status == "OPEN":
        slot_tag = "장중"
    elif nxt_session == "AFTER_MARKET" and nxt_status == "OPEN":
        slot_tag = "애프터"
    else:
        slot_tag = "마감"

    cur_snap = {
        "time": now_hhmm,
        "label": f"{now_hhmm} ({slot_tag})",
        "mode": default_mode,
        "kospi": kp.get("price"),
        "kospiChg": kp.get("chgPct"),
        "kosdaq": kq.get("price"),
        "kosdaqChg": kq.get("chgPct"),
        "sectors": {
            s["id"]: (s["avgNxtChg"] if default_mode == "NXT" else s["avgKrxChg"])
            for s in sector_strength
        },
        "sectorsNxt": {s["id"]: s["avgNxtChg"] for s in sector_strength},
        "sectorsKrx": {s["id"]: s["avgKrxChg"] for s in sector_strength},
    }

    # 고정 시간대 슬롯(장전 2슬롯 + 정규장 매시 + 정규마감 + 애프터 3슬롯)으로 누적 —
    # 2분/5분 잦은 업데이트에도 직전 시간대 스냅샷을 덮어쓰지 않고 온전히 보존!
    def _hm_to_min(hm):
        try:
            h, m = str(hm or "").split(":")
            return int(h) * 60 + int(m)
        except Exception:
            return -999

    def _snap_slot_id(hm):
        mm = _hm_to_min(hm)
        if mm < 0:
            return "other"
        if mm < 8 * 60 + 30:
            return "pre_0820"
        if mm < 9 * 60:
            return "pre_0850"
        if mm < 10 * 60:
            return "krx_09"
        if mm < 11 * 60:
            return "krx_10"
        if mm < 12 * 60:
            return "krx_11"
        if mm < 13 * 60:
            return "krx_12"
        if mm < 14 * 60:
            return "krx_13"
        if mm < 15 * 60:
            return "krx_14"
        if mm < 15 * 60 + 30:
            return "krx_15"
        if mm < 16 * 60:
            return "krx_close"
        if mm < 18 * 60:
            return "aft_16"
        if mm < 20 * 60:
            return "aft_18"
        return "aft_20"

    cur_slot = _snap_slot_id(now_hhmm)
    cur_snap["slot"] = cur_slot
    cur_snap["isPre"] = cur_slot.startswith("pre_")

    snapshots = []
    seen_slots = {}
    for sp in prev_snapshots:
        sl = sp.get("slot") or _snap_slot_id(sp.get("time", ""))
        sp_copy = dict(sp)
        sp_copy["slot"] = sl
        sp_copy["isPre"] = bool(sp.get("isPre") or sl.startswith("pre_") or sp.get("mode") == "NXT")
        seen_slots[sl] = sp_copy
    seen_slots[cur_slot] = cur_snap
    snapshots = sorted(seen_slots.values(), key=lambda x: _hm_to_min(x.get("time", "")))[-16:]

    # 기준 스냅샷(장전 완료 후에는 '장전 마지막 스냅샷' 기본, 장전 중에는 직전 스냅샷) 대비 섹터 변화(deltaChg) 계산
    pre_snaps = [sp for sp in snapshots[:-1] if sp.get("isPre")]
    if (not cur_snap["isPre"]) and pre_snaps:
        prev_snap = pre_snaps[-1]
    else:
        prev_snap = snapshots[-2] if len(snapshots) >= 2 else None
    prev_snap_label = prev_snap.get("label") if prev_snap else ""
    for s in sector_strength:
        cur_v = s["avgNxtChg"] if default_mode == "NXT" else s["avgKrxChg"]
        if prev_snap:
            is_prev_pre = bool(prev_snap.get("isPre") or prev_snap.get("mode") == "NXT")
            pv_nxt = (prev_snap.get("sectorsNxt") or prev_snap.get("sectors") or {}).get(s["id"])
            pv_krx = (
                (prev_snap.get("sectorsNxt") or prev_snap.get("sectors") or {}).get(s["id"])
                if is_prev_pre
                else (prev_snap.get("sectorsKrx") or prev_snap.get("sectors") or {}).get(s["id"])
            )
            pv = pv_nxt if default_mode == "NXT" else pv_krx
            s["deltaChg"] = round(cur_v - pv, 2) if (cur_v is not None and pv is not None) else None
            s["deltaNxtChg"] = round(s["avgNxtChg"] - pv_nxt, 2) if pv_nxt is not None else None
            s["deltaKrxChg"] = round(s["avgKrxChg"] - pv_krx, 2) if pv_krx is not None else None
        else:
            s["deltaChg"] = None
            s["deltaNxtChg"] = None
            s["deltaKrxChg"] = None

    # 자동 한국어 4줄 브리핑 생성
    def _fp(v):
        return f"{v:+.2f}%" if v is not None else "-"

    bullets = []
    bullets.append({
        "tag": "국내 지수",
        "text": (
            f"코스피 {kp.get('price', 0):,.2f}({_fp(kp.get('chgPct'))}) · "
            f"코스닥 {kq.get('price', 0):,.2f}({_fp(kq.get('chgPct'))})"
            + (f" · 원/달러 환율 {fx['price']:,.1f}원({_fp(fx.get('chgPct'))})" if fx.get("price") else "")
            + f" 기준입니다. ({session_label})"
        ),
    })
    if default_mode == "NXT" and nxt_top_val:
        top5_txt = ", ".join(
            f"{x['name']}({_fp(x['nxtChg'])}, {int(round(x['nxtValEok'])):,}억)"
            for x in nxt_top_val[:5]
        )
        bullets.append({
            "tag": "NXT 자금집중",
            "text": f"NXT 프리마켓 거래대금 상위 중심주는 {top5_txt} 순으로 매수가 집중되었습니다.",
        })
    elif krx_top_val:
        top5_txt = ", ".join(
            f"{x['name']}({_fp(x['krxChg'])}, {int(round(x['krxValEok'])):,}억)"
            for x in krx_top_val[:5]
        )
        bullets.append({
            "tag": "거래대금 TOP",
            "text": f"국내 전체 시장 거래대금 상위 주도주는 {top5_txt} 순입니다.",
        })

    if default_mode == "NXT" and nxt_top_up:
        up5_txt = ", ".join(
            f"{x['name']}({_fp(x['nxtChg'])}" + (f" · {x['theme']}" if x.get("theme") else "") + ")"
            for x in nxt_top_up[:5]
        )
        bullets.append({
            "tag": "NXT 급등주",
            "text": f"NXT 프리마켓 강세 급등 상위 종목은 {up5_txt} 등입니다.",
        })
    elif krx_top_up:
        up5_txt = ", ".join(
            f"{x['name']}({_fp(x['krxChg'])}" + (f" · {x['theme']}" if x.get("theme") else "") + ")"
            for x in krx_top_up[:5]
        )
        bullets.append({
            "tag": "전체 급등주",
            "text": f"국내 전체 시장 강세 급등 상위 종목은 {up5_txt} 등입니다.",
        })

    sort_fld = "avgNxtChg" if default_mode == "NXT" else "avgKrxChg"
    sorted_ss = sorted(sector_strength, key=lambda x: x[sort_fld], reverse=True)
    top_ss = ", ".join(f"{x['name']}({_fp(x[sort_fld])})" for x in sorted_ss[:4])
    bot_ss = ", ".join(f"{x['name']}({_fp(x[sort_fld])})" for x in sorted_ss[-2:])
    delta_note = ""
    if prev_snap:
        movers = [s for s in sector_strength if s.get("deltaChg") is not None]
        movers.sort(key=lambda x: x["deltaChg"], reverse=True)
        if movers and abs(movers[0]["deltaChg"]) >= 0.1:
            delta_note = f" [{prev_snap_label} 대비 모멘텀 가속: {movers[0]['name']}({movers[0]['deltaChg']:+.2f}%p)]"
    bullets.append({
        "tag": "주도 섹터",
        "text": f"강세 상위 섹터는 {top_ss} / 상대 약세는 {bot_ss} 흐름입니다.{delta_note}",
    })

    total_nxt_val_eok = round(sum(x.get("nxtValEok") or 0 for x in nxt_stocks), 1)
    total_krx_val_eok = round(sum(x.get("krxValEok") or 0 for x in all_krx_stocks), 1)

    print("[3.5/4] 당일(08:00~20:00) 투자자별 매매동향 + 코스피200/코스닥150 마켓맵 생성 중...")
    try:
        sector_map = load_or_fetch_kr_sector_map(here)
        market_map = build_kr_market_map(uni, rt_map, sector_map)
        print(
            f"  - 한국 마켓맵 생성 완료: 코스피200 {len(market_map.get('KOSPI200') or [])}종목 · "
            f"코스닥150 {len(market_map.get('KOSDAQ150') or [])}종목 (WICS 업종 {len(set(sector_map.values()))}개)"
        )
    except Exception as _me:
        print(f"  [경고] 마켓맵 생성 오류(무시하고 계속): {_me}")
        market_map = {"KOSPI200": [], "KOSDAQ150": []}

    try:
        intraday_investor = fetch_intraday_investor_flow(trade_date)
        _kp_pts = len((((intraday_investor.get("series") or {}).get("COMBINED") or {}).get("KOSPI") or {}).get("t") or [])
        print(
            f"  - 투자자 동향 수집 완료: 기준일 {intraday_investor.get('bizdate')} "
            f"(최신 {intraday_investor.get('latestTime') or '-'}, 시계열 {_kp_pts}포인트)"
        )
    except Exception as _ie:
        print(f"  [경고] 투자자 동향 수집 오류(무시하고 계속): {_ie}")
        intraday_investor = {}

    try:
        nasdaq_kospi = fetch_nasdaq_kospi_intraday(trade_date)
        print(
            f"  - 나스닥100선물·코스피 추이 완료: 시계열 {len(nasdaq_kospi.get('t') or [])}포인트 "
            f"(NQ {(nasdaq_kospi.get('nq') or {}).get('latestTime') or '-'} / KOSPI {(nasdaq_kospi.get('kospi') or {}).get('latestTime') or '-'})"
        )
    except Exception as _ne:
        print(f"  [경고] 나스닥선물·코스피 수집 오류(무시하고 계속): {_ne}")
        nasdaq_kospi = {}

    payload = {
        "updatedAt": now_kst_dt.strftime("%Y-%m-%d %H:%M"),
        "tradeDate": trade_date,
        "sessionLabel": session_label,
        "defaultMode": default_mode,
        "nxtSession": nxt_session,
        "nxtStatus": nxt_status,
        "nxtTime": nxt_time,
        "krxStatus": krx_status,
        "krxTime": krx_time,
        "universeCount": len(rt_map),
        "nxtActiveCount": len(nxt_stocks),
        "totalNxtValEok": total_nxt_val_eok,
        "totalKrxValEok": total_krx_val_eok,
        "prevSnapLabel": prev_snap_label,
        "intradaySnapshots": snapshots,
        "intradayInvestor": intraday_investor,
        "nasdaqKospi": nasdaq_kospi,
        "marketMap": market_map,
        "daily60Dates": daily60_dates,
        "daily60Curves": daily60_curves,
        "indices": indices,
        "bullets": bullets,
        "krxTopVal": krx_top_val,
        "krxTopUp": krx_top_up,
        "nxtTopVal": nxt_top_val,
        "nxtTopUp": nxt_top_up,
        "krxThemeFlow": [
            {
                "id": x["id"],
                "name": x["name"],
                "icon": x["icon"],
                "valEok": x["krxValEok"],
                "avgChg": x["avgKrxChg"],
                "leaders": [
                    {"name": s["name"], "code": s["code"], "chg": s["krxChg"], "valEok": s["krxValEok"]}
                    for s in sorted(x["stocks"], key=lambda r: r.get("krxValEok") or 0, reverse=True)[:3]
                ],
            }
            for x in krx_theme_flow
        ],
        "nxtThemeFlow": [
            {
                "id": x["id"],
                "name": x["name"],
                "icon": x["icon"],
                "valEok": x["nxtValEok"],
                "avgChg": x["avgNxtChg"],
                "leaders": [
                    {"name": s["name"], "code": s["code"], "chg": s["effNxtChg"], "valEok": s["nxtValEok"]}
                    for s in sorted(x["stocks"], key=lambda r: r.get("nxtValEok") or 0, reverse=True)[:3]
                ],
            }
            for x in nxt_theme_flow
        ],
        "sectorStrength": sorted(sector_strength, key=lambda x: abs(x[sort_fld]), reverse=True),
        "news": market_news,
    }

    with open(os.path.join(here, "kr_market.json"), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    print(
        f"[4/4] 저장 완료: kr_market.json (기준일 {trade_date} · {session_label} · "
        f"NXT {len(nxt_stocks)}종목 / 총 {total_nxt_val_eok:,.0f}억 · 국내 {len(sector_strength)}테마)"
    )
    print("  - NXT 거래대금 TOP 5:", [(x["name"], f"{x['nxtChg']:+.2f}%", f"{x['nxtValEok']:,.0f}억") for x in nxt_top_val[:5]])
    try:
        import kr_adr
        kr_adr.collect_kr_adr(here=here)
    except Exception as e:
        print(f"  [경고] 코스피/코스닥 ADR 수집 실패(계속 진행): {e}")
    try:
        import kr_newhighs
        kr_newhighs.collect_kr_newhighs(here=here)
    except Exception as e:
        print(f"  [경고] 국내 52주·역사적 신고가 수집 실패(계속 진행): {e}")
    try:
        import kr_semco_ibiden
        kr_semco_ibiden.collect_semco_ibiden(here=here)
    except Exception as e:
        print(f"  [경고] 삼성전기·이비덴 비교 수집 실패(계속 진행): {e}")
    return payload


def main():
    skip_push = any(a.lower() == "--no-push" for a in sys.argv[1:])
    collect_kr_market(HERE)

    sys.path.insert(0, HERE)
    import kospi200_yoy as screener

    screener.build_web_dashboard(HERE)
    if not skip_push:
        screener.auto_push_to_github(
            HERE,
            commit_msg=f"Auto-update KR market & NXT ({datetime.now(KST).strftime('%Y-%m-%d %H:%M')})",
        )
        try:
            import telegram_notify
            telegram_notify.notify_update("kr", HERE)
        except Exception:
            pass


if __name__ == "__main__":
    main()
