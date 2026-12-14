# -*- coding: utf-8 -*-
"""
국내 주요 종목 밸류에이션 수집기 (시가총액 · 현재 PER · 12F PER · 목표가)
==========================================================================
- 대상: KOSPI 200 / KOSDAQ 200 스크리너 전 종목 + 국내 브리핑/수급 주요 종목
- 소스:
  1) 네이버 증권 Integration API (m.stock.naver.com/api/stock/{code}/integration)
     -> 시가총액(marketValue), 현재 PER(최근 4분기 TTM), 추정 PER(fallback), 컨센서스 목표주가(priceTargetMean)
  2) FnGuide Snapshot (wcomp.fnguide.com/CompanyInfo/Snapshot?cmp_cd={code})
     -> 12개월 선행 PER (PER(Fwd.12M) = 12F PER)
- 출력: kr_stock_valuations.json
"""

import concurrent.futures
import json
import os
import re
import sys
import time
from datetime import datetime, timedelta, timezone

import openpyxl
import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_PATH = os.path.join(HERE, "kr_stock_valuations.json")
KST = timezone(timedelta(hours=9))
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)


def _parse_float(raw):
    if raw is None:
        return None
    s = str(raw).strip()
    if not s or s.upper() in ("N/A", "NAN", "NONE", "-"):
        return None
    s = re.sub(r"[^0-9.\-+]", "", s.replace(",", ""))
    if not s or s in ("-", "+", "."):
        return None
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def _parse_int(raw):
    v = _parse_float(raw)
    return int(round(v)) if v is not None else None


def _collect_target_codes():
    """KOSPI 200 + KOSDAQ 200 우선 수집 후 국내 브리핑/수급 주요 종목 추가."""
    screener_codes = []
    seen = set()

    for xlsx in ("kospi_top200_latest.xlsx", "kosdaq_top200_latest.xlsx"):
        p = os.path.join(HERE, xlsx)
        if not os.path.isfile(p):
            continue
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            ws = wb[wb.sheetnames[0]]
            hdr = [str(x or "").strip() for x in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
            cd_i = hdr.index("종목코드") if "종목코드" in hdr else 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[cd_i] is None:
                    continue
                cd = str(row[cd_i]).strip().split(".")[0].zfill(6)
                if len(cd) == 6 and cd.isdigit() and cd not in seen:
                    seen.add(cd)
                    screener_codes.append(cd)
            wb.close()
        except Exception as e:
            print(f"  [경고] {xlsx} 종목코드 로드 오류: {e}")

    extra_codes = []
    # 국내 브리핑/테마맵/리포트 주요 종목도 보강 (최대 120개 추가)
    kr_p = os.path.join(HERE, "kr_market.json")
    if os.path.isfile(kr_p):
        try:
            with open(kr_p, "r", encoding="utf-8") as f:
                kd = json.load(f) or {}
            cand_lists = [
                kd.get("nxtTop") or [],
                kd.get("topValue") or [],
                kd.get("topRise") or [],
            ]
            for sec in (kd.get("sectorStrength") or []):
                for st in (sec.get("topStocks") or []):
                    cand_lists.append([st])
            for lst in cand_lists:
                for it in lst:
                    if not isinstance(it, dict):
                        continue
                    cd = str(it.get("code") or it.get("c") or "").strip().zfill(6)
                    if len(cd) == 6 and cd.isdigit() and cd not in seen:
                        seen.add(cd)
                        extra_codes.append(cd)
                        if len(extra_codes) >= 120:
                            break
                if len(extra_codes) >= 120:
                    break
        except Exception:
            pass

    return screener_codes, extra_codes


def _fetch_one(code, fetch_fnguide=True):
    """단일 종목의 시총·현재 PER·12F PER·목표가 수집."""
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA, "Accept-Language": "ko-KR,ko;q=0.9"})
    out = {}

    # 1) Naver Stock Integration API
    try:
        r = sess.get(
            f"https://m.stock.naver.com/api/stock/{code}/integration",
            headers={"Accept": "application/json", "Referer": f"https://m.stock.naver.com/domestic/stock/{code}/total"},
            timeout=10,
        )
        if r.status_code == 200:
            d = r.json() or {}
            infos = {str(x.get("code") or ""): x for x in (d.get("totalInfos") or []) if isinstance(x, dict)}

            mv = infos.get("marketValue") or {}
            mc_str = str(mv.get("value") or "").strip()
            if mc_str and mc_str not in ("-", "N/A"):
                out["mc"] = mc_str

            per_obj = infos.get("per") or {}
            per_v = _parse_float(per_obj.get("value"))
            if per_v is not None:
                out["per"] = per_v
                p_desc = str(per_obj.get("valueDesc") or "").strip().rstrip(".")
                if p_desc:
                    out["perDt"] = p_desc

            cns_per_obj = infos.get("cnsPer") or {}
            cns_per_v = _parse_float(cns_per_obj.get("value"))
            if cns_per_v is not None:
                out["cnsPer"] = cns_per_v

            pbr_obj = infos.get("pbr") or {}
            pbr_v = _parse_float(pbr_obj.get("value"))
            if pbr_v is not None:
                out["pbr"] = pbr_v

            lp_v = _parse_int((infos.get("lastClosePrice") or {}).get("value"))
            if lp_v and lp_v > 0:
                out["p"] = lp_v

            cons = d.get("consensusInfo") or {}
            tp_v = _parse_int(cons.get("priceTargetMean"))
            if tp_v and tp_v > 0:
                out["tp"] = tp_v
            recomm = str(cons.get("recommMean") or "").strip()
            if recomm and recomm not in ("-", "0", "0.00"):
                out["rec"] = recomm
    except Exception:
        pass

    # 2) FnGuide Snapshot -> PER(Fwd.12M) (진짜 12개월 선행 12F PER)
    if fetch_fnguide:
        try:
            rf = sess.get(
                f"https://wcomp.fnguide.com/CompanyInfo/Snapshot?c_id=AA&menu_type=01&cmp_cd={code}",
                headers={"Accept": "text/html"},
                timeout=12,
            )
            if rf.status_code == 200:
                h = rf.text
                idx = h.find("corp_group2")
                if idx >= 0:
                    seg = re.sub(r"<[^>]+>", " ", h[idx : idx + 2800])
                    seg = re.sub(r"\s+", " ", seg)
                    matches = re.findall(r"PER\(Fwd\.12M\)\s*([0-9,\.\-]+|N/A)", seg)
                    for m_val in matches:
                        f12 = _parse_float(m_val)
                        if f12 is not None:
                            out["f12"] = f12
                            out["f12Src"] = "fn"
                            break
        except Exception:
            pass

    # FnGuide 12F PER 미제공 시 Naver 추정PER(cnsPer) 폴백
    if "f12" not in out and "cnsPer" in out:
        out["f12"] = out["cnsPer"]
        out["f12Src"] = "nv"

    # 불필요한 중복 키 정리 (cnsPer는 f12와 다를 때만 유지하지 않고 컴팩트하게 유지)
    out.pop("cnsPer", None)
    return code, out


def update_valuations(workers=12):
    t0 = time.time()
    screener_codes, extra_codes = _collect_target_codes()
    all_tasks = [(cd, True) for cd in screener_codes] + [(cd, False) for cd in extra_codes]
    print(f"[밸류에이션] 대상 {len(all_tasks)}종목 수집 시작 (스크리너 {len(screener_codes)} + 추가 {len(extra_codes)})...")

    prev_stocks = {}
    if os.path.isfile(OUT_PATH):
        try:
            with open(OUT_PATH, "r", encoding="utf-8") as f:
                prev_stocks = (json.load(f) or {}).get("stocks") or {}
        except Exception:
            prev_stocks = {}

    stocks = dict(prev_stocks)
    ok_cnt = 0
    f12_cnt = 0
    tp_cnt = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(_fetch_one, cd, use_fn) for cd, use_fn in all_tasks]
        for fut in concurrent.futures.as_completed(futs):
            try:
                cd, ent = fut.result()
                if ent:
                    # 이전 값이 있고 이번에 일시 실패로 빠진 항목이 있으면 기존 값 유지
                    merged = dict(prev_stocks.get(cd) or {})
                    merged.update(ent)
                    stocks[cd] = merged
                    ok_cnt += 1
                    if merged.get("f12") is not None:
                        f12_cnt += 1
                    if merged.get("tp") is not None:
                        tp_cnt += 1
            except Exception:
                pass

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
        "count": len(stocks),
        "screenerCount": len(screener_codes),
        "stocks": {k: stocks[k] for k in sorted(stocks.keys())},
    }
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    elapsed = time.time() - t0
    print(
        f"[밸류에이션] 저장 완료: {OUT_PATH} ({len(stocks)}종목 · "
        f"수집성공 {ok_cnt}/{len(all_tasks)}, 12F PER {f12_cnt}종목, 목표가 {tp_cnt}종목, {elapsed:.1f}초)"
    )
    return payload


if __name__ == "__main__":
    no_build = "--no-build" in sys.argv
    no_push = "--no-push" in sys.argv
    update_valuations()
    if not no_build:
        try:
            import kospi200_yoy
            kospi200_yoy.build_web_dashboard(HERE)
            if not no_push:
                kospi200_yoy.push_to_github(HERE, f"Update KR stock valuations ({datetime.now(KST).strftime('%Y-%m-%d %H:%M')})")
        except Exception as e:
            print(f"[경고] 대시보드 빌드/푸시 오류: {e}")
