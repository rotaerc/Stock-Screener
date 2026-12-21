# -*- coding: utf-8 -*-
"""
KB부동산 월간 아파트 매매·전세가격지수 — 서울 · 수도권 · 경기남부 18개 지역 자동 수집기
======================================================================================
- 출처: KB부동산 공식 월간 주택가격동향 API (data-api.kbland.kr, 무료·인증키 불필요)
- 대상 18개 지역:
  [서울·수도권] 전국, 서울 전체, 강남 11개구, 강북 14개구, 수도권 전체, 경기도 전체
  [경기남부]    경기남부 핵심 평균(8개시), 성남 분당구, 과천시, 용인시 전체, 용인 수지구,
                수원시 전체, 수원 영통구, 화성시, 안양 동안구(평촌), 광명시, 하남시, 평택시
- 매매지수(01) 및 전세지수(02) + 최신 1년/3년/5년/10년 누적변동률 자동 산출

사용법:
  python kb_realestate_regions.py             # 수집 -> kb_realestate_regions.json 저장 -> index.html 갱신
  python kb_realestate_regions.py --no-build  # JSON 저장만 수행
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
KB_REG_JSON_PATH = os.path.join(HERE, "kb_realestate_regions.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
KB_HDR = {
    "User-Agent": UA,
    "Origin": "https://data.kbland.kr",
    "Referer": "https://data.kbland.kr/",
}

START_YM = "1995-01"

# (id, label, group, source_scope, kb_code)
REGION_SPECS = [
    ("seoul",      "서울 전체",            "서울·수도권", "top", "1100000000"),
    ("gangnam",    "서울 강남 11개구",     "서울·수도권", "top", "1B0000"),
    ("gangbuk",    "서울 강북 14개구",     "서울·수도권", "top", "1A0000"),
    ("metro",      "수도권 전체",          "서울·수도권", "top", "1T0000"),
    ("gyeonggi",   "경기도 전체",          "서울·수도권", "top", "4100000000"),
    ("national",   "전국 전체",            "서울·수도권", "top", "0000000000"),
    ("gg_south",   "경기남부 핵심 평균",   "경기남부",    "syn", "SYN_GG_SOUTH"),
    ("bundang",    "성남시 분당구",        "경기남부",    "gg",  "4113500000"),
    ("gwacheon",   "과천시",               "경기남부",    "gg",  "4129000000"),
    ("yongin",     "용인시 전체",          "경기남부",    "gg",  "4146000000"),
    ("suji",       "용인시 수지구",        "경기남부",    "gg",  "4146500000"),
    ("suwon",      "수원시 전체",          "경기남부",    "gg",  "4111000000"),
    ("yeongtong",  "수원시 영통구",        "경기남부",    "gg",  "4111700000"),
    ("hwaseong",   "화성시",               "경기남부",    "gg",  "4159000000"),
    ("dongtan",    "화성시 동탄구",        "경기남부",    "gg",  "4159700000"),
    ("dongan",     "안양시 동안구(평촌)",  "경기남부",    "gg",  "4117300000"),
    ("gwangmyeong","광명시",               "경기남부",    "gg",  "4121000000"),
    ("hanam",      "하남시",               "경기남부",    "gg",  "4145000000"),
    ("pyeongtaek", "평택시",               "경기남부",    "gg",  "4122000000"),
]

# 경기남부 핵심 평균 구성 (8개 핵심 시: 성남·과천·용인·수원·화성·안양·광명·하남, 모두 2003.06~현재 연속)
GG_SOUTH_MEMBER_CODES = [
    "4113000000",  # 성남시
    "4129000000",  # 과천시
    "4146000000",  # 용인시
    "4111000000",  # 수원시
    "4159000000",  # 화성시
    "4117000000",  # 안양시
    "4121000000",  # 광명시
    "4145000000",  # 하남시
]


def _fetch_kb_scope(trade_code, region_code=""):
    """KB부동산 월간 아파트 가격지수 조회 (trade_code: '01'=매매, '02'=전세)."""
    url = (
        "https://data-api.kbland.kr/bfmstat/weekMnthlyHuseTrnd/priceIndex"
        f"?매매전세코드={trade_code}&매물종별구분=01&월간주간구분코드=01&지역코드={region_code}&기간=50"
    )
    r = requests.get(url, headers=KB_HDR, timeout=18)
    r.raise_for_status()
    body = (r.json().get("dataBody") or {}).get("data") or {}
    upd = str(body.get("업데이트일자") or "")
    raw_dates = body.get("날짜리스트") or []
    yms = [f"{str(d)[:4]}-{str(d)[4:6]}" for d in raw_dates if len(str(d)) >= 6]

    out = {}
    for row in body.get("데이터리스트") or []:
        rc = str(row.get("지역코드") or "")
        vals = row.get("dataList") or []
        series_map = {}
        for ym, v in zip(yms, vals):
            if v is not None:
                try:
                    series_map[ym] = round(float(v), 2)
                except Exception:
                    continue
        if series_map:
            out[rc] = series_map
    return upd, out


def _pct_change(val_map, ym_now, months_back):
    cur = val_map.get(ym_now)
    if cur is None or cur <= 0:
        return None
    y, m = int(ym_now[:4]), int(ym_now[5:7])
    tot = y * 12 + (m - 1) - months_back
    py, pm = tot // 12, (tot % 12) + 1
    prev = val_map.get(f"{py:04d}-{pm:02d}")
    if prev is None or prev <= 0:
        return None
    return round((cur / prev - 1.0) * 100.0, 2)


def _build_synthetic_gg_south(gg_map):
    """8개 경기남부 핵심 시(성남·과천·용인·수원·화성·안양·광명·하남) 모두 값이 있는 월의 단순평균 산출."""
    common_yms = None
    for code in GG_SOUTH_MEMBER_CODES:
        s = set((gg_map.get(code) or {}).keys())
        common_yms = s if common_yms is None else (common_yms & s)
    if not common_yms:
        return {}
    out = {}
    for ym in sorted(common_yms):
        vals = [gg_map[c][ym] for c in GG_SOUTH_MEMBER_CODES]
        out[ym] = round(sum(vals) / len(vals), 2)
    return out


def collect_kb_regions(here=HERE):
    print(f"▶ KB부동산 {len(REGION_SPECS)}개 지역 월간 아파트 매매·전세지수 수집 시작...")
    upd_s_top, sale_top = _fetch_kb_scope("01", "")
    _, sale_gg = _fetch_kb_scope("01", "4100000000")
    _, jeon_top = _fetch_kb_scope("02", "")
    _, jeon_gg = _fetch_kb_scope("02", "4100000000")

    sale_syn = _build_synthetic_gg_south(sale_gg)
    jeon_syn = _build_synthetic_gg_south(jeon_gg)

    # 전체 공통 월 리스트 (1995-01 ~ 최신)
    all_yms = sorted(ym for ym in (sale_top.get("1100000000") or {}).keys() if ym >= START_YM)
    latest_ym = all_yms[-1] if all_yms else ""

    regions_out = []
    for rid, label, grp, scope, code in REGION_SPECS:
        if scope == "top":
            s_map = sale_top.get(code) or {}
            j_map = jeon_top.get(code) or {}
        elif scope == "gg":
            s_map = sale_gg.get(code) or {}
            j_map = jeon_gg.get(code) or {}
        else:
            s_map = sale_syn
            j_map = jeon_syn

        # 1995-01 이후 배열로 압축 저장 (null 허용하여 모든 지역이 동일 yms 인덱스 공유 -> 초경량!)
        s_arr = [s_map.get(ym) for ym in all_yms]
        j_arr = [j_map.get(ym) for ym in all_yms]
        valid_yms = [ym for ym in all_yms if s_map.get(ym) is not None]
        first_ym = valid_yms[0] if valid_yms else ""
        last_ym = valid_yms[-1] if valid_yms else ""
        last_sale = s_map.get(last_ym)
        last_jeon = j_map.get(last_ym)

        # 2020년 이후 최고점 대비
        recent_vals = [s_map[ym] for ym in valid_yms if ym >= "2020-01"]
        peak_val = max(recent_vals) if recent_vals else None
        from_peak = round((last_sale / peak_val - 1.0) * 100.0, 2) if (last_sale and peak_val) else None

        regions_out.append({
            "id": rid,
            "label": label,
            "group": grp,
            "firstYm": first_ym,
            "lastYm": last_ym,
            "latestSale": last_sale,
            "latestJeonse": last_jeon,
            "yoy1y": _pct_change(s_map, last_ym, 12),
            "chg3y": _pct_change(s_map, last_ym, 36),
            "chg5y": _pct_change(s_map, last_ym, 60),
            "chg10y": _pct_change(s_map, last_ym, 120),
            "jeonseYoy1y": _pct_change(j_map, last_ym, 12),
            "fromPeakPct": from_peak,
            "sale": s_arr,
            "jeonse": j_arr,
        })
        _y1 = regions_out[-1]["yoy1y"]
        _c3 = regions_out[-1]["chg3y"]
        _fp = from_peak
        print(
            f"  [OK] {label:14s} | {first_ym}~{last_ym} | 매매={last_sale} "
            f"(1년 {f'{_y1:+.1f}%' if _y1 is not None else '-'} · 3년 {f'{_c3:+.1f}%' if _c3 is not None else '-'} · 고점比 {f'{_fp:+.1f}%' if _fp is not None else '-'})"
        )

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "kbUpdateDate": upd_s_top,
        "startYm": all_yms[0] if all_yms else START_YM,
        "latestYm": latest_ym,
        "yms": all_yms,
        "regions": regions_out,
    }

    out_path = os.path.join(here, "kb_realestate_regions.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes, {len(regions_out)}개 지역)")
    return payload


def main():
    args = set(sys.argv[1:])
    collect_kb_regions(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
