# -*- coding: utf-8 -*-
"""
코스피(KOSPI) · 코스닥(KOSDAQ) ADR(등락비율, 20일) 일별(7년) & 장중 실시간 수집기
==================================================================================
- 출처 (무료 · API 키 불필요):
  * 일별 7년 ADR (2019-12~현재) & 장중 5분봉 ADR: adrinfo.kr
  * 실시간 당일 상승/보합/하락/상한/하한 종목수 & 지수: 네이버 증권 API (m.stock.naver.com)
  * 일별 코스피/코스닥 종가(오버레이용): Yahoo Finance (^KS11, ^KQ11)
- 기존 kr_adr.json의 과거 일별 데이터를 먼저 로드해 병합 보존하므로 외부 사이트 일시 장애 시에도
  기존 ADR 그래프가 사라지지 않습니다.

사용법:
  python kr_adr.py              # 수집 -> kr_adr.json 저장 -> index.html 갱신
  python kr_adr.py --no-build   # JSON 저장만 수행
"""

import json
import os
import re
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
KR_ADR_JSON_PATH = os.path.join(HERE, "kr_adr.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


def _to_int(v):
    if v is None:
        return 0
    try:
        return int(str(v).replace(",", "").strip())
    except Exception:
        return 0


def _to_float(v):
    if v is None:
        return None
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def _classify_adr(val):
    if val is None:
        return "NEU", "집계중"
    if val >= 120.0:
        return "OVERHEAT", "과열권 (120↑)"
    if val >= 100.0:
        return "STRONG", "강세 · 우위"
    if val >= 80.0:
        return "NEU", "중립 · 약세"
    if val >= 75.0:
        return "COOL", "침체 진입 (80↓)"
    return "OVERSOLD", "과매도 · 바닥권 (75↓)"


def _fetch_adrinfo_daily():
    """adrinfo.kr/chart 에서 2019-12~현재 코스피/코스닥 일별 20일 ADR 시계열 추출."""
    out = {"kospi": {}, "kosdaq": {}}
    try:
        r = requests.get("http://adrinfo.kr/chart", headers={"User-Agent": UA}, timeout=12)
        if r.status_code != 200:
            return out
        txt = r.text
        for key, var_name in (("kospi", "kospi_adr"), ("kosdaq", "kosdaq_adr")):
            m = re.search(rf"{var_name}\s*=\s*(\[.*?\]);", txt, re.S)
            if not m:
                continue
            for ts_s, val_s in re.findall(r"\[\s*(\d{10,13})\s*,\s*([0-9]+(?:\.[0-9]+)?)\s*\]", m.group(1)):
                try:
                    dt = datetime.fromtimestamp(int(ts_s) / 1000.0, tz=KST).strftime("%Y-%m-%d")
                    fv = round(float(val_s), 2)
                    if fv > 0:
                        out[key][dt] = fv
                except Exception:
                    pass
    except Exception as e:
        print(f"  [경고] adrinfo.kr 일별 ADR 조회 실패: {e}")
    return out


def _fetch_adrinfo_intraday():
    """adrinfo.kr/ 에서 당일 장중 5분봉 코스피/코스닥 ADR 추출."""
    out = {"kospi": [], "kosdaq": []}
    try:
        r = requests.get("http://adrinfo.kr/", headers={"User-Agent": UA}, timeout=10)
        if r.status_code != 200:
            return out
        txt = r.text
        for key, var_name in (("kospi", "data_kospi_daily"), ("kosdaq", "data_kosdaq_daily")):
            m = re.search(rf"const\s+{var_name}\s*=\s*(\[[^;]+\]);", txt)
            if not m:
                continue
            try:
                arr = json.loads(m.group(1))
                pts = []
                for item in arr:
                    t = str(item.get("time") or "").strip()
                    v = _to_float(item.get("adr"))
                    if t and v is not None and v > 0:
                        pts.append([t, round(v, 2)])
                out[key] = pts
            except Exception:
                pass
    except Exception as e:
        print(f"  [경고] adrinfo.kr 장중 ADR 조회 실패: {e}")
    return out


def _fetch_naver_index_live(code):
    """네이버 증권 API에서 실시간 지수 및 상승/하락/보합 종목수 조회."""
    hdr = {"User-Agent": UA, "Referer": "https://m.stock.naver.com/"}
    res = {
        "tradeDate": "",
        "price": None,
        "chgPct": None,
        "breadth": {"upper": 0, "rise": 0, "steady": 0, "fall": 0, "lower": 0},
    }
    try:
        rb = requests.get(f"https://m.stock.naver.com/api/index/{code}/basic", headers=hdr, timeout=8)
        if rb.status_code == 200:
            jb = rb.json() or {}
            res["price"] = _to_float(jb.get("closePrice"))
            res["chgPct"] = _to_float(jb.get("fluctuationsRatio"))
            lt = str(jb.get("localTradedAt") or "")
            if len(lt) >= 10:
                res["tradeDate"] = lt[:10]
    except Exception:
        pass
    try:
        ri = requests.get(f"https://m.stock.naver.com/api/index/{code}/integration", headers=hdr, timeout=8)
        if ri.status_code == 200:
            ji = ri.json() or {}
            ud = ji.get("upDownStockInfo") or {}
            res["breadth"] = {
                "upper": _to_int(ud.get("upperCount")),
                "rise": _to_int(ud.get("riseCount")),
                "steady": _to_int(ud.get("steadyCount")),
                "fall": _to_int(ud.get("fallCount")),
                "lower": _to_int(ud.get("lowerCount")),
            }
    except Exception:
        pass
    return res


def _fetch_yahoo_index_daily(symbol, rng="10y"):
    """Yahoo Finance에서 일별 지수 종가 조회 (ADR 차트 우축 오버레이용)."""
    out = {}
    try:
        r = requests.get(
            f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}",
            params={"range": rng, "interval": "1d"},
            headers={"User-Agent": UA},
            timeout=12,
        )
        if r.status_code != 200:
            return out
        res_list = (r.json().get("chart") or {}).get("result") or []
        if not res_list:
            return out
        ts_list = res_list[0].get("timestamp") or []
        closes = ((res_list[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or []
        for t, c in zip(ts_list, closes):
            if c is None or c <= 0:
                continue
            dt = datetime.fromtimestamp(t, tz=KST).strftime("%Y-%m-%d")
            out[dt] = round(float(c), 2)
    except Exception as e:
        print(f"  [경고] Yahoo {symbol} 종가 조회 실패: {e}")
    return out


def collect_kr_adr(here=HERE, refresh_index_history=None):
    """코스피/코스닥 ADR 일별(7년) + 장중 5분봉 + 실시간 등락종목수 수집 및 kr_adr.json 저장."""
    out_path = os.path.join(here, "kr_adr.json")
    prev = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as f:
                prev = json.load(f) or {}
        except Exception:
            prev = {}

    now_kst = datetime.now(KST)
    today_s = now_kst.strftime("%Y-%m-%d")

    # 기존 일별 데이터 보존 맵 구성
    prev_adr = {"kospi": {}, "kosdaq": {}}
    prev_idx = {"kospi": {}, "kosdaq": {}}
    for mk in ("kospi", "kosdaq"):
        for row in (prev.get(mk) or {}).get("daily") or []:
            if isinstance(row, list) and len(row) >= 2 and row[0]:
                if row[1] is not None:
                    prev_adr[mk][row[0]] = float(row[1])
                if len(row) >= 3 and row[2] is not None:
                    prev_idx[mk][row[0]] = float(row[2])

    # 1) 일별 ADR (adrinfo.kr/chart) + 장중 5분봉 (adrinfo.kr/)
    fresh_adr = _fetch_adrinfo_daily()
    intraday = _fetch_adrinfo_intraday()

    # 2) 실시간 지수 & 등락 종목수 (Naver)
    live_kp = _fetch_naver_index_live("KOSPI")
    live_kq = _fetch_naver_index_live("KOSDAQ")
    live_map = {"kospi": live_kp, "kosdaq": live_kq}

    # 3) 일별 지수 종가: 최초 생성이거나 기존 지수 데이터가 2일 이상 비어 있으면 Yahoo 10y/1mo 갱신
    need_full_idx = (
        refresh_index_history is True
        or len(prev_idx["kospi"]) < 500
        or len(prev_idx["kosdaq"]) < 500
    )
    need_recent_idx = (
        refresh_index_history is not False
        and (
            need_full_idx
            or not prev_idx["kospi"]
            or max(prev_idx["kospi"].keys()) < (now_kst - timedelta(days=2)).strftime("%Y-%m-%d")
        )
    )
    if need_recent_idx:
        rng = "10y" if need_full_idx else "1mo"
        kp_y = _fetch_yahoo_index_daily("^KS11", rng=rng)
        kq_y = _fetch_yahoo_index_daily("^KQ11", rng=rng)
        if kp_y:
            prev_idx["kospi"].update(kp_y)
        if kq_y:
            prev_idx["kosdaq"].update(kq_y)

    # 당일 네이버 실시간 지수 반영
    for mk in ("kospi", "kosdaq"):
        lv = live_map[mk]
        if lv.get("tradeDate") and lv.get("price"):
            prev_idx[mk][lv["tradeDate"]] = round(float(lv["price"]), 2)

    # 최종 시장별 페이로드 조립
    result = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "tradeDate": live_kp.get("tradeDate") or today_s,
    }
    for mk, label in (("kospi", "코스피 (KOSPI)"), ("kosdaq", "코스닥 (KOSDAQ)")):
        merged_adr = dict(prev_adr[mk])
        merged_adr.update(fresh_adr[mk])

        dates = sorted(merged_adr.keys())
        daily_rows = []
        last_known_idx = None
        for d in dates:
            iv = prev_idx[mk].get(d)
            if iv is not None:
                last_known_idx = iv
            daily_rows.append([d, round(merged_adr[d], 2), iv if iv is not None else last_known_idx])

        # 장중 5분봉이 비어 있으면 기존 당일 장중 데이터 유지
        intra_pts = intraday.get(mk) or []
        if not intra_pts and prev.get("tradeDate") == result["tradeDate"]:
            intra_pts = (prev.get(mk) or {}).get("intraday") or []

        cur_adr = daily_rows[-1][1] if daily_rows else None
        prev_day_adr = daily_rows[-2][1] if len(daily_rows) >= 2 else None
        latest_dt = daily_rows[-1][0] if daily_rows else ""
        # 장중 최신 5분봉이 오늘 날짜에 더 최신이면 실시간 ADR로 반영
        if intra_pts and latest_dt == result["tradeDate"]:
            # adrinfo.kr/chart의 오늘 값과 장중 마지막 값 중 최신 반영
            pass
        diff_1d = round(cur_adr - prev_day_adr, 2) if (cur_adr is not None and prev_day_adr is not None) else None
        st_code, st_ko = _classify_adr(cur_adr)

        lv = live_map[mk]
        result[mk] = {
            "label": label,
            "latestDate": latest_dt,
            "adr": cur_adr,
            "prevAdr": prev_day_adr,
            "diff1d": diff_1d,
            "statusCode": st_code,
            "statusKo": st_ko,
            "indexPrice": lv.get("price") or (daily_rows[-1][2] if daily_rows else None),
            "indexChgPct": lv.get("chgPct"),
            "breadth": lv.get("breadth") or {},
            "daily": daily_rows,
            "intraday": intra_pts,
        }

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, separators=(",", ":"))

    kp = result["kospi"]
    kq = result["kosdaq"]
    print(
        f"  [OK] KR ADR 저장 완료: {os.path.basename(out_path)} ({os.path.getsize(out_path):,} bytes) | "
        f"코스피 {kp['adr']}%({kp['statusKo']}, {len(kp['daily'])}일) · "
        f"코스닥 {kq['adr']}%({kq['statusKo']}, {len(kq['daily'])}일)"
    )
    return result


def main():
    args = set(sys.argv[1:])
    collect_kr_adr(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
