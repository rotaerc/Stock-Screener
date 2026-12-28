# -*- coding: utf-8 -*-
"""
관세청 메모리 수출액·수출단가 (HBM 포함 계약 ASP 프록시) 수집기
===========================================================================
- 출처: 공공데이터포털 관세청_품목별 수출입실적(GW) Open API
  (https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList)
- HS 10단위 품목 매핑 (hsSgn=854232 연도별 1회 호출로 전체 하위 품목 수집):
    * 8542321010 (디램): DRAM 수출액($B) · 수출단가($천/kg = 수출금액÷중량)
    * 8542321030 (플래시 메모리): NAND 수출액($B) · 수출단가($천/kg)
    * 8542323000 (복합구조칩 집적회로): MCP 보조 참고치
- 증분 캐싱: 확정된 과거 연도(2018~전전년)는 customs_memory_export.json 캐시 재사용,
  매일 실행 시 최근 1~2개 연도만 조회(API 1~2회, 1초 이내)하여 매월 15일경 확정치 공개 즉시 반영.
- 환경변수 / .env: DATA_GO_KR_API_KEY
- 사용법:
    python customs_memory_export.py              # 수집 + index.html 재빌드
    python customs_memory_export.py --no-build   # 수집만 (JSON 저장)
    python customs_memory_export.py --full       # 2018년부터 전 기간 재수집
"""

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
OUT_JSON = os.path.join(HERE, "customs_memory_export.json")
KST = timezone(timedelta(hours=9))

API_URL = "https://apis.data.go.kr/1220000/Itemtrade/getItemtradeList"
HS_PARENT = "854232"
HS_DRAM = "8542321010"
HS_NAND = "8542321030"
HS_MCP = "8542323000"
START_YEAR = 2018


def _load_api_key(env_path=ENV_PATH):
    val = (os.environ.get("DATA_GO_KR_API_KEY") or "").strip()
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
                    if k.strip() == "DATA_GO_KR_API_KEY":
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return ""


def _read_existing():
    if not os.path.isfile(OUT_JSON):
        return {}
    try:
        with open(OUT_JSON, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _pct_chg(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur - prev) / prev * 100.0, 1)


def _next_release_hint(latest_ym):
    if not latest_ym or "-" not in latest_ym:
        return "매월 15일경 전월 확정치 공개"
    try:
        y, m = int(latest_ym[:4]), int(latest_ym[5:7])
        # next data month = latest + 1 month; release date = next data month + 1 month 15th
        nm_y, nm_m = (y + 1, 1) if m == 12 else (y, m + 1)
        rel_y, rel_m = (nm_y + 1, 1) if nm_m == 12 else (nm_y, nm_m + 1)
        return f"{rel_y}-{rel_m:02d}-15경 ({nm_y}-{nm_m:02d} 확정치)"
    except Exception:
        return "매월 15일경 전월 확정치 공개"


def _fetch_hynix_monthly():
    """네이버 금융 월봉 차트에서 SK하이닉스(000660) 월말 종가(수정주가) 수집 (실패 시 semicon_cycle.json 폴백)."""
    out = {}
    try:
        url = "https://fchart.stock.naver.com/sise.nhn?symbol=000660&timeframe=month&count=150&requestType=0"
        r = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        root = ET.fromstring(r.text)
        for it in root.findall(".//item"):
            parts = (it.attrib.get("data") or "").split("|")
            if len(parts) >= 5 and len(parts[0]) >= 6 and parts[0][:6].isdigit():
                ym = f"{parts[0][:4]}-{parts[0][4:6]}"
                try:
                    close = int(float(parts[4]))
                    if close > 0:
                        out[ym] = close
                except Exception:
                    pass
    except Exception as e:
        print(f"  [경고] 네이버 SK하이닉스 월봉 조회 실패({e}) — semicon_cycle.json 폴백 시도")

    if not out:
        sc_path = os.path.join(HERE, "semicon_cycle.json")
        if os.path.isfile(sc_path):
            try:
                with open(sc_path, "r", encoding="utf-8") as f:
                    sd = json.load(f) or {}
                for row in (sd.get("series") or []):
                    ym = str(row.get("ym") or "")
                    hv = row.get("hynix")
                    if ym and hv:
                        out[ym] = int(round(float(hv)))
            except Exception:
                pass
    return out


def _fetch_year(encoded_key, year, retries=3):
    strt = f"{year}01"
    end = f"{year}12"
    url = (
        f"{API_URL}?serviceKey={encoded_key}"
        f"&strtYymm={strt}&endYymm={end}&hsSgn={HS_PARENT}"
    )
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, timeout=25)
            r.raise_for_status()
            txt = r.text.strip()
            if not txt.startswith("<"):
                raise RuntimeError(f"Non-XML response: {txt[:160]}")
            root = ET.fromstring(txt)
            rc = (root.findtext(".//resultCode") or root.findtext(".//returnReasonCode") or "").strip()
            rm = (root.findtext(".//resultMsg") or root.findtext(".//errMsg") or "").strip()
            if rc and rc not in ("00", "0", "000"):
                raise RuntimeError(f"API error rc={rc} msg={rm}")
            items = root.findall(".//item")
            by_ym = {}
            for it in items:
                yr_raw = (it.findtext("year") or "").strip()
                if not yr_raw or yr_raw == "총계" or "." not in yr_raw:
                    continue
                parts = yr_raw.split(".")
                if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
                    continue
                ym = f"{int(parts[0]):04d}-{int(parts[1]):02d}"
                hs = (it.findtext("hsCode") or "").strip()
                kor = (it.findtext("statKor") or "").strip()
                try:
                    exp_dlr = float(it.findtext("expDlr") or 0)
                    exp_wgt = float(it.findtext("expWgt") or 0)
                except Exception:
                    continue

                slot = None
                if hs == HS_DRAM or (not hs and kor == "디램"):
                    slot = "dram"
                elif hs == HS_NAND or (not hs and kor == "플래시 메모리"):
                    slot = "nand"
                elif hs == HS_MCP or (not hs and kor == "복합구조칩 집적회로"):
                    slot = "mcp"
                if not slot:
                    continue

                rec = by_ym.setdefault(ym, {
                    "ym": ym,
                    "dramUsd": 0.0, "dramWgt": 0.0,
                    "nandUsd": 0.0, "nandWgt": 0.0,
                    "mcpUsd": 0.0, "mcpWgt": 0.0,
                })
                rec[f"{slot}Usd"] += exp_dlr
                rec[f"{slot}Wgt"] += exp_wgt
            return by_ym
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"{year}년 관세청 조회 실패: {last_err}")


def collect_customs_memory(full_refresh=False):
    raw_key = _load_api_key()
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 설정되지 않아 관세청 메모리 수출 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_existing()
    prev_sig = str(existing.get("dataSig") or "")
    prev_latest_ym = str(existing.get("latestYm") or "")
    prev_change_at = str(existing.get("lastDataChangeAt") or "")

    # 기존 캐시 로드 (완전 확정된 과거 연도는 재사용)
    month_map = {}
    if not full_refresh:
        for row in (existing.get("series") or []):
            if not isinstance(row, dict) or not row.get("ym"):
                continue
            ym = str(row["ym"])
            if row.get("dramUsd") is not None and row.get("nandUsd") is not None:
                month_map[ym] = {
                    "ym": ym,
                    "dramUsd": float(row.get("dramUsd") or 0),
                    "dramWgt": float(row.get("dramWgt") or 0),
                    "nandUsd": float(row.get("nandUsd") or 0),
                    "nandWgt": float(row.get("nandWgt") or 0),
                    "mcpUsd": float(row.get("mcpUsd") or 0),
                    "mcpWgt": float(row.get("mcpWgt") or 0),
                }

    # 조회 대상 연도 결정: 올해는 항상 조회, 1~3월에는 작년(전년 12월 확정·수정치)도 조회
    min_refresh_year = cur_year - 1 if now_kst.month <= 3 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        cached_cnt = sum(1 for k in month_map if k.startswith(f"{y}-"))
        if full_refresh or y >= min_refresh_year or cached_cnt < 12:
            years_to_fetch.append(y)

    print(f"관세청 메모리 수출·단가 수집 시작 (조회 연도: {years_to_fetch})...")
    for y in years_to_fetch:
        ym_data = _fetch_year(encoded_key, y)
        # 해당 연도 응답으로 갱신 (최신 미발표 월 제외, 실제 수치 있는 월만)
        for ym, rec in ym_data.items():
            if rec["dramUsd"] > 0 or rec["nandUsd"] > 0:
                month_map[ym] = rec
        print(f"  - {y}년: {len(ym_data)}개월 수집 완료")
        if len(years_to_fetch) > 1:
            time.sleep(0.15)

    if not month_map:
        raise RuntimeError("수집된 월별 관세청 메모리 수출 데이터가 없습니다.")

    # SK하이닉스(000660) 월말 종가 수집
    hynix_map = _fetch_hynix_monthly()
    hynix_cur_ym = sorted(hynix_map.keys())[-1] if hynix_map else ""
    hynix_cur_price = hynix_map.get(hynix_cur_ym) if hynix_cur_ym else None

    # 정렬 및 파생 지표 계산
    sorted_yms = sorted(month_map.keys())
    series = []
    by_ym_out = {}
    for ym in sorted_yms:
        rec = month_map[ym]
        dram_usd = rec["dramUsd"]
        dram_wgt = rec["dramWgt"]
        nand_usd = rec["nandUsd"]
        nand_wgt = rec["nandWgt"]
        mcp_usd = rec["mcpUsd"]
        mcp_wgt = rec["mcpWgt"]

        dram_b = round(dram_usd / 1e9, 3)
        nand_b = round(nand_usd / 1e9, 3)
        total_b = round((dram_usd + nand_usd) / 1e9, 3)
        mcp_b = round(mcp_usd / 1e9, 3)

        dram_asp = round((dram_usd / dram_wgt) / 1000.0, 2) if dram_wgt > 0 else None
        nand_asp = round((nand_usd / nand_wgt) / 1000.0, 2) if nand_wgt > 0 else None
        mcp_asp = round((mcp_usd / mcp_wgt) / 1000.0, 2) if mcp_wgt > 0 else None

        row = {
            "ym": ym,
            "dramB": dram_b,
            "nandB": nand_b,
            "totalB": total_b,
            "dramAsp": dram_asp,
            "nandAsp": nand_asp,
            "mcpB": mcp_b,
            "mcpAsp": mcp_asp,
            "hynix": hynix_map.get(ym),
            "dramUsd": int(round(dram_usd)),
            "dramWgt": int(round(dram_wgt)),
            "nandUsd": int(round(nand_usd)),
            "nandWgt": int(round(nand_wgt)),
            "mcpUsd": int(round(mcp_usd)),
            "mcpWgt": int(round(mcp_wgt)),
        }
        series.append(row)
        by_ym_out[ym] = row

    # MoM / YoY 계산
    for i, row in enumerate(series):
        ym = row["ym"]
        y, m = int(ym[:4]), int(ym[5:7])
        prev_row = series[i - 1] if i > 0 else None
        yoy_row = by_ym_out.get(f"{y - 1:04d}-{m:02d}")

        row["totalMoM"] = _pct_chg(row["totalB"], prev_row["totalB"] if prev_row else None)
        row["dramMoM"] = _pct_chg(row["dramB"], prev_row["dramB"] if prev_row else None)
        row["nandMoM"] = _pct_chg(row["nandB"], prev_row["nandB"] if prev_row else None)
        row["dramAspMoM"] = _pct_chg(row["dramAsp"], prev_row["dramAsp"] if prev_row else None)
        row["nandAspMoM"] = _pct_chg(row["nandAsp"], prev_row["nandAsp"] if prev_row else None)
        row["hynixMoM"] = _pct_chg(row["hynix"], prev_row["hynix"] if prev_row else None)

        row["totalYoY"] = _pct_chg(row["totalB"], yoy_row["totalB"] if yoy_row else None)
        row["dramYoY"] = _pct_chg(row["dramB"], yoy_row["dramB"] if yoy_row else None)
        row["nandYoY"] = _pct_chg(row["nandB"], yoy_row["nandB"] if yoy_row else None)
        row["dramAspYoY"] = _pct_chg(row["dramAsp"], yoy_row["dramAsp"] if yoy_row else None)
        row["nandAspYoY"] = _pct_chg(row["nandAsp"], yoy_row["nandAsp"] if yoy_row else None)
        row["dramWgtYoY"] = _pct_chg(row["dramWgt"], yoy_row["dramWgt"] if yoy_row else None)
        row["nandWgtYoY"] = _pct_chg(row["nandWgt"], yoy_row["nandWgt"] if yoy_row else None)
        row["hynixYoY"] = _pct_chg(row["hynix"], yoy_row["hynix"] if yoy_row else None)
        prev3_row = series[i - 3] if i >= 3 else None
        row["dramAsp3m"] = _pct_chg(row["dramAsp"], prev3_row["dramAsp"] if prev3_row else None)
        row["nandAsp3m"] = _pct_chg(row["nandAsp"], prev3_row["nandAsp"] if prev3_row else None)

    latest = series[-1]
    prev_m = series[-2] if len(series) >= 2 else None
    dram_asp_peak = max((r for r in series if r["dramAsp"] is not None), key=lambda r: r["dramAsp"])
    nand_asp_peak = max((r for r in series if r["nandAsp"] is not None), key=lambda r: r["nandAsp"])
    total_b_peak = max(series, key=lambda r: r["totalB"])

    sig_payload = {
        "latestYm": latest["ym"],
        "count": len(series),
        "tail": [
            [r["ym"], r["dramB"], r["nandB"], r["dramAsp"], r["nandAsp"]]
            for r in series[-3:]
        ],
    }
    data_sig = hashlib.sha256(
        json.dumps(sig_payload, sort_keys=True, separators=(",", ":")).encode("utf-8")
    ).hexdigest()[:16]

    now_str = now_kst.strftime("%Y-%m-%d %H:%M KST")
    changed = (data_sig != prev_sig)
    new_month = bool(prev_latest_ym and latest["ym"] > prev_latest_ym)
    last_change_at = now_str if (changed or not prev_change_at) else prev_change_at

    out = {
        "updatedAt": now_str,
        "lastDataChangeAt": last_change_at,
        "dataSig": data_sig,
        "latestYm": latest["ym"],
        "startYm": series[0]["ym"],
        "monthCount": len(series),
        "source": "관세청 품목별 수출입실적(GW) · data.go.kr",
        "hsMapping": {
            "dram": {"code": HS_DRAM, "label": "디램 (DRAM · HBM 포함)"},
            "nand": {"code": HS_NAND, "label": "플래시 메모리 (NAND)"},
            "mcp": {"code": HS_MCP, "label": "복합구조칩 집적회로 (MCP 참고)"},
        },
        "summary": {
            "latestYm": latest["ym"],
            "prevYm": prev_m["ym"] if prev_m else "",
            "dramB": latest["dramB"],
            "nandB": latest["nandB"],
            "totalB": latest["totalB"],
            "mcpB": latest["mcpB"],
            "dramAsp": latest["dramAsp"],
            "nandAsp": latest["nandAsp"],
            "mcpAsp": latest["mcpAsp"],
            "dramMoM": latest["dramMoM"],
            "nandMoM": latest["nandMoM"],
            "totalMoM": latest["totalMoM"],
            "dramYoY": latest["dramYoY"],
            "nandYoY": latest["nandYoY"],
            "totalYoY": latest["totalYoY"],
            "dramAspMoM": latest["dramAspMoM"],
            "nandAspMoM": latest["nandAspMoM"],
            "dramAspYoY": latest["dramAspYoY"],
            "nandAspYoY": latest["nandAspYoY"],
            "dramWgtYoY": latest["dramWgtYoY"],
            "nandWgtYoY": latest["nandWgtYoY"],
            "dramAsp3m": latest["dramAsp3m"],
            "nandAsp3m": latest["nandAsp3m"],
            "dramAspPeak": {"ym": dram_asp_peak["ym"], "val": dram_asp_peak["dramAsp"]},
            "nandAspPeak": {"ym": nand_asp_peak["ym"], "val": nand_asp_peak["nandAsp"]},
            "totalBPeak": {"ym": total_b_peak["ym"], "val": total_b_peak["totalB"]},
            "hynix": latest.get("hynix"),
            "hynixMoM": latest.get("hynixMoM"),
            "hynixYoY": latest.get("hynixYoY"),
            "hynixCurrentYm": hynix_cur_ym,
            "hynixCurrentPrice": hynix_cur_price,
            "nextReleaseHint": _next_release_hint(latest["ym"]),
        },
        "series": series,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    print(
        f"★ 저장 완료: {OUT_JSON} ({series[0]['ym']} ~ {latest['ym']}, {len(series)}개월)\n"
        f"   최신({latest['ym']}): 총 ${latest['totalB']:.2f}B "
        f"(DRAM ${latest['dramB']:.2f}B / NAND ${latest['nandB']:.2f}B, YoY {latest['totalYoY']}%)\n"
        f"   단가({latest['ym']}): DRAM ${latest['dramAsp']:.2f}k/kg (MoM {latest['dramAspMoM']}%) · "
        f"NAND ${latest['nandAsp']:.2f}k/kg (MoM {latest['nandAspMoM']}%)"
    )
    print(f"CUSTOMS_MEM_CHANGED={'1' if changed else '0'}")
    print(f"CUSTOMS_MEM_NEW_MONTH={'1' if new_month else '0'}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_customs_memory(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
