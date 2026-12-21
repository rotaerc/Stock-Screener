# -*- coding: utf-8 -*-
"""
WTI 원유(CL=F) · 미국 ULSD 디젤(HO=F) · 미국 항공유(EIA USGC Jet Fuel) 크랙 스프레드 & 3-2-1 정제마진 수집기
=============================================================================================================
- 출처 (무료 · API 키 불필요):
  * WTI 원유 선물 (Yahoo Finance CL=F, $/bbl)
  * NY Harbor ULSD 디젤 선물 (Yahoo Finance HO=F, $/gal -> ×42 = $/bbl)
  * RBOB 가솔린 선물 (Yahoo Finance RB=F, $/gal -> ×42 = $/bbl)
  * U.S. Gulf Coast Kerosene-Type Jet Fuel 현물 (미국 에너지정보청 EIA 공식, $/gal -> ×42 = $/bbl)
- 산출 지표:
  * 디젤 크랙 스프레드   = (HO × 42) - WTI ($/bbl)
  * 항공유 크랙 스프레드 = (Jet × 42) - WTI ($/bbl)
  * 가솔린 크랙 스프레드 = (RB × 42) - WTI ($/bbl)
  * 3-2-1 정제마진      = (2 × RB × 42 + 1 × HO × 42) / 3 - WTI ($/bbl)
- 2종 시계열 동시 저장:
  * daily (최근 5년 일봉 -> 3개월/1년/3년/5년 정밀 차트)
  * monthly (2000.09~현재 월봉 -> 최대 26년 장기 사이클 차트)

사용법:
  python energy_spread.py              # 수집 -> energy_spread.json 저장 -> index.html 갱신
  python energy_spread.py --no-build   # JSON 저장만 수행
"""

import json
import os
import re
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ENERGY_JSON_PATH = os.path.join(HERE, "energy_spread.json")
KST = timezone(timedelta(hours=9))
GAL_PER_BBL = 42.0

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)


def _fetch_yahoo_series(symbol, rng, interval):
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range={rng}&interval={interval}"
    r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
    r.raise_for_status()
    res = (r.json().get("chart") or {}).get("result") or []
    if not res:
        return {}
    ts_list = res[0].get("timestamp") or []
    closes = ((res[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or []
    out = {}
    for t, c in zip(ts_list, closes):
        if c is None or c <= 0:
            continue
        dt = datetime.fromtimestamp(t, tz=timezone.utc)
        key = dt.strftime("%Y-%m") if interval == "1mo" else dt.strftime("%Y-%m-%d")
        out[key] = float(c)
    return out


def _fetch_tv_jet_series():
    """1순위: TradingView 공식 FRED:DJFUELUSGULF (EIA USGC 항공유 일별/월별, $/gal)."""
    jet_d, jet_m = {}, {}
    try:
        import us_market as um
        d_bars = um._fetch_tv_extended_bars("FRED:DJFUELUSGULF", "D", 1500)
        for b in d_bars or []:
            if len(b) >= 5 and b[4] is not None and float(b[4]) > 0:
                dt = datetime.fromtimestamp(float(b[0]), tz=timezone.utc)
                jet_d[dt.strftime("%Y-%m-%d")] = float(b[4])
        m_bars = um._fetch_tv_extended_bars("FRED:DJFUELUSGULF", "1M", 360)
        for b in m_bars or []:
            if len(b) >= 5 and b[4] is not None and float(b[4]) > 0:
                dt = datetime.fromtimestamp(float(b[0]), tz=timezone.utc)
                jet_m[dt.strftime("%Y-%m")] = float(b[4])
    except Exception as e:
        print(f"  [경고] TradingView FRED:DJFUELUSGULF 조회 실패: {e}")
    return jet_d, jet_m


def _fetch_fred_jet_series():
    """2순위: St. Louis Fed(FRED) 공식 DJFUELUSGULF 테이블 파싱 (1990~현재 일별 + 월평균 산출)."""
    jet_d, jet_m = {}, {}
    url = "https://fred.stlouisfed.org/data/DJFUELUSGULF.txt"
    try:
        r = requests.get(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"},
            timeout=20,
        )
        if r.status_code != 200:
            return jet_d, jet_m
        txt = r.text
        for d_str, v_str in re.findall(
            r"<th[^>]*>\s*(\d{4}-\d{2}-\d{2})\s*</th>\s*<td[^>]*>\s*([0-9]+\.[0-9]+)\s*</td>",
            txt,
        ):
            fv = float(v_str)
            if fv > 0:
                jet_d[d_str] = fv
        for d_str, v_str in re.findall(r"#(\d{4}-\d{2}-\d{2})\|([0-9]+\.[0-9]+)", txt):
            fv = float(v_str)
            if fv > 0:
                jet_d[d_str] = fv
        if jet_d:
            by_ym = {}
            for k, v in jet_d.items():
                by_ym.setdefault(k[:7], []).append(v)
            for ym, vals in by_ym.items():
                jet_m[ym] = sum(vals) / len(vals)
    except Exception as e:
        print(f"  [경고] FRED DJFUELUSGULF 조회 실패: {e}")
    return jet_d, jet_m


def _fetch_eia_jet_daily():
    """3순위: 미국 EIA 공식 US Gulf Coast Kerosene-Type Jet Fuel 일별 현물가 ($/gal)."""
    url = "https://www.eia.gov/dnav/pet/hist/LeafHandler.ashx?n=PET&s=EER_EPJK_PF4_RGC_DPG&f=D"
    out = {}
    try:
        from bs4 import BeautifulSoup
        r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
        if r.status_code != 200:
            return out
        soup = BeautifulSoup(r.text, "html.parser")
        for tr in soup.find_all("tr"):
            tds = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
            if len(tds) != 6:
                continue
            m = re.match(r"^(\d{4})\s+([A-Za-z]{3})-\s*(\d+)", tds[0])
            if not m:
                continue
            try:
                dt0 = datetime.strptime(f"{m.group(1)}-{m.group(2)}-{int(m.group(3)):02d}", "%Y-%b-%d")
            except Exception:
                continue
            for off, raw in enumerate(tds[1:]):
                if raw and raw not in ("NA", "-", ""):
                    try:
                        fv = float(raw.replace(",", ""))
                        if fv > 0:
                            out[(dt0 + timedelta(days=off)).strftime("%Y-%m-%d")] = fv
                    except Exception:
                        pass
    except Exception as e:
        print(f"  [경고] EIA 일별 항공유 조회 실패: {e}")
    return out


def _fetch_eia_jet_monthly():
    """3순위: 미국 EIA 공식 US Gulf Coast Kerosene-Type Jet Fuel 월별 평균 현물가 ($/gal)."""
    url = "https://www.eia.gov/dnav/pet/hist/LeafHandler.ashx?n=PET&s=EER_EPJK_PF4_RGC_DPG&f=M"
    out = {}
    try:
        from bs4 import BeautifulSoup
        r = requests.get(url, headers={"User-Agent": UA}, timeout=15)
        if r.status_code != 200:
            return out
        soup = BeautifulSoup(r.text, "html.parser")
        for tr in soup.find_all("tr"):
            tds = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
            if len(tds) != 13 or not re.match(r"^\d{4}$", tds[0]):
                continue
            y = int(tds[0])
            for mi, raw in enumerate(tds[1:], 1):
                if raw and raw not in ("NA", "-", ""):
                    try:
                        fv = float(raw.replace(",", ""))
                        if fv > 0:
                            out[f"{y}-{mi:02d}"] = fv
                    except Exception:
                        pass
    except Exception as e:
        print(f"  [경고] EIA 월별 항공유 조회 실패: {e}")
    return out


def _fetch_jet_fuel_all(prev_jet_d=None, prev_jet_m=None):
    """3중 백업(TradingView FRED -> FRED 직접 -> EIA HTML) + 직전 저장 데이터 보존 병합."""
    merged_d = dict(prev_jet_d or {})
    merged_m = dict(prev_jet_m or {})

    # 1순위: TradingView FRED:DJFUELUSGULF (초고속·403 없음)
    tv_d, tv_m = _fetch_tv_jet_series()
    if tv_d:
        merged_d.update(tv_d)
        print(f"  - 항공유(TradingView FRED:DJFUELUSGULF): 일봉 {len(tv_d)}일 (최신 {max(tv_d.keys())}) · 월봉 {len(tv_m)}개월")
    if tv_m:
        merged_m.update(tv_m)

    # 2순위: TradingView가 부족하면 FRED 공식 데이터 테이블 폴백
    if not tv_d or len(merged_m) < 100:
        fr_d, fr_m = _fetch_fred_jet_series()
        if fr_d:
            merged_d.update(fr_d)
            print(f"  - 항공유(FRED 직접 폴백): 일봉 {len(fr_d)}일 (최신 {max(fr_d.keys())})")
        if fr_m:
            merged_m.update(fr_m)

    # 3순위: EIA 직접 페이지 (앞선 두 소스가 모두 비어 있을 때만 시도)
    if not merged_d:
        eia_d = _fetch_eia_jet_daily()
        if eia_d:
            merged_d.update(eia_d)
    if not merged_m:
        eia_m = _fetch_eia_jet_monthly()
        if eia_m:
            merged_m.update(eia_m)

    # 일별 데이터가 충분한 최근 월은 일별 평균으로 월봉 정밀 보강
    if merged_d:
        by_ym = {}
        for k, v in merged_d.items():
            by_ym.setdefault(k[:7], []).append(v)
        latest_ym = max(merged_d.keys())[:7]
        for ym, vals in by_ym.items():
            if len(vals) >= 5 or ym == latest_ym:
                merged_m[ym] = sum(vals) / len(vals)

    return merged_d, merged_m


def _build_joined_rows(wti_map, ho_map, rb_map, jet_map=None):
    jet_map = jet_map or {}
    common_keys = sorted(set(wti_map.keys()) & set(ho_map.keys()))
    rows = []
    for k in common_keys:
        wti = wti_map[k]
        ho_gal = ho_map[k]
        diesel_bbl = ho_gal * GAL_PER_BBL
        diesel_crack = diesel_bbl - wti
        rb_gal = rb_map.get(k)
        gas_bbl = (rb_gal * GAL_PER_BBL) if rb_gal else None
        gas_crack = (gas_bbl - wti) if gas_bbl is not None else None
        crack_321 = ((2.0 * gas_bbl + diesel_bbl) / 3.0 - wti) if gas_bbl is not None else None

        jet_gal = jet_map.get(k)
        jet_bbl = (jet_gal * GAL_PER_BBL) if jet_gal else None
        jet_crack = (jet_bbl - wti) if jet_bbl is not None else None

        rows.append({
            "d": k,
            "wti": round(wti, 2),
            "hoGal": round(ho_gal, 4),
            "diesel": round(diesel_bbl, 2),
            "dCrack": round(diesel_crack, 2),
            "jetGal": round(jet_gal, 4) if jet_gal is not None else None,
            "jet": round(jet_bbl, 2) if jet_bbl is not None else None,
            "jCrack": round(jet_crack, 2) if jet_crack is not None else None,
            "gCrack": round(gas_crack, 2) if gas_crack is not None else None,
            "c321": round(crack_321, 2) if crack_321 is not None else None,
        })
    return rows


def _pct(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur / prev - 1.0) * 100.0, 2)


def _classify_spread(val, avg_val):
    if val is None:
        return "NEU", "집계중"
    if val >= 40.0:
        return "HOT", "초강세 · 인플레 경고"
    if val >= 28.0:
        return "STRONG", "강세 · 정제마진 호조"
    if val >= 15.0:
        return "NORMAL", "정상 범위"
    return "WEAK", "위축 · 경기 둔화 신호"


def collect_energy_spread(here=HERE):
    print("▶ WTI 원유(CL=F) · ULSD 디젤(HO=F) · 항공유(EIA Jet Fuel) · 가솔린(RB=F) 스프레드 수집 시작...")
    out_path = os.path.join(here, "energy_spread.json")
    prev_data = {}
    if os.path.isfile(out_path):
        try:
            with open(out_path, "r", encoding="utf-8") as pf:
                prev_data = json.load(pf) or {}
        except Exception:
            prev_data = {}

    prev_jet_d = {
        r["d"]: float(r["jetGal"])
        for r in (prev_data.get("daily") or [])
        if isinstance(r, dict) and r.get("d") and r.get("jetGal") is not None
    }
    prev_jet_m = {
        r["d"]: float(r["jetGal"])
        for r in (prev_data.get("monthly") or [])
        if isinstance(r, dict) and r.get("d") and r.get("jetGal") is not None
    }

    wti_d = _fetch_yahoo_series("CL=F", "5y", "1d")
    ho_d = _fetch_yahoo_series("HO=F", "5y", "1d")
    rb_d = _fetch_yahoo_series("RB=F", "5y", "1d")

    wti_m = _fetch_yahoo_series("CL=F", "max", "1mo")
    ho_m = _fetch_yahoo_series("HO=F", "max", "1mo")
    rb_m = _fetch_yahoo_series("RB=F", "max", "1mo")

    jet_d, jet_m = _fetch_jet_fuel_all(prev_jet_d, prev_jet_m)

    daily = _build_joined_rows(wti_d, ho_d, rb_d, jet_d)
    monthly = _build_joined_rows(wti_m, ho_m, rb_m, jet_m)

    # 최신 일봉의 월이 monthly 마지막과 다르면 보강 (최신 항공유 값도 함께 보존)
    jet_rows_d = [r for r in daily if r.get("jCrack") is not None]
    lt_jet = jet_rows_d[-1] if jet_rows_d else {}
    prev_jet_1d = jet_rows_d[-2] if len(jet_rows_d) >= 2 else {}
    prev_jet_1m = jet_rows_d[-22] if len(jet_rows_d) >= 22 else {}

    if daily and monthly:
        last_d = dict(daily[-1])
        if last_d.get("jCrack") is None and lt_jet and lt_jet["d"][:7] == last_d["d"][:7]:
            last_d["jetGal"] = lt_jet["jetGal"]
            last_d["jet"] = lt_jet["jet"]
            last_d["jCrack"] = lt_jet["jCrack"]
        last_ym = last_d["d"][:7]
        if monthly[-1]["d"] == last_ym:
            monthly[-1] = {**last_d, "d": last_ym}
        elif last_ym > monthly[-1]["d"]:
            monthly.append({**last_d, "d": last_ym})

    lt = daily[-1] if daily else (monthly[-1] if monthly else {})
    prev_1d = daily[-2] if len(daily) >= 2 else {}
    prev_1m = daily[-22] if len(daily) >= 22 else {}
    prev_1y = daily[-252] if len(daily) >= 252 else {}

    all_cracks = [r["dCrack"] for r in monthly if r.get("dCrack") is not None]
    avg_crack_all = round(sum(all_cracks) / len(all_cracks), 2) if all_cracks else 22.0
    cracks_5y = [r["dCrack"] for r in daily if r.get("dCrack") is not None]
    avg_crack_5y = round(sum(cracks_5y) / len(cracks_5y), 2) if cracks_5y else avg_crack_all

    all_jet_cracks = [r["jCrack"] for r in monthly if r.get("jCrack") is not None]
    avg_jet_crack_all = round(sum(all_jet_cracks) / len(all_jet_cracks), 2) if all_jet_cracks else 19.0

    st_code, st_label = _classify_spread(lt.get("dCrack"), avg_crack_all)
    jet_st_code, jet_st_label = _classify_spread(lt_jet.get("jCrack"), avg_jet_crack_all)

    summary = {
        "latestDate": lt.get("d") or "",
        "wti": lt.get("wti"),
        "wtiChg1d": _pct(lt.get("wti"), prev_1d.get("wti")),
        "wtiChg1m": _pct(lt.get("wti"), prev_1m.get("wti")),
        "wtiChg1y": _pct(lt.get("wti"), prev_1y.get("wti")),
        "hoGal": lt.get("hoGal"),
        "diesel": lt.get("diesel"),
        "dieselChg1d": _pct(lt.get("diesel"), prev_1d.get("diesel")),
        "dieselChg1m": _pct(lt.get("diesel"), prev_1m.get("diesel")),
        "dCrack": lt.get("dCrack"),
        "dCrackDiff1d": round(lt["dCrack"] - prev_1d["dCrack"], 2) if (lt.get("dCrack") is not None and prev_1d.get("dCrack") is not None) else None,
        "dCrackDiff1m": round(lt["dCrack"] - prev_1m["dCrack"], 2) if (lt.get("dCrack") is not None and prev_1m.get("dCrack") is not None) else None,
        "jetDate": lt_jet.get("d") or "",
        "jetGal": lt_jet.get("jetGal"),
        "jet": lt_jet.get("jet"),
        "jetChg1m": _pct(lt_jet.get("jet"), prev_jet_1m.get("jet")),
        "jCrack": lt_jet.get("jCrack"),
        "jCrackDiff1d": round(lt_jet["jCrack"] - prev_jet_1d["jCrack"], 2) if (lt_jet.get("jCrack") is not None and prev_jet_1d.get("jCrack") is not None) else None,
        "jCrackDiff1m": round(lt_jet["jCrack"] - prev_jet_1m["jCrack"], 2) if (lt_jet.get("jCrack") is not None and prev_jet_1m.get("jCrack") is not None) else None,
        "avgJetCrackAll": avg_jet_crack_all,
        "jetStatusCode": jet_st_code,
        "jetStatusLabel": jet_st_label,
        "gCrack": lt.get("gCrack"),
        "c321": lt.get("c321"),
        "avgCrackAll": avg_crack_all,
        "avgCrack5y": avg_crack_5y,
        "statusCode": st_code,
        "statusLabel": st_label,
        "startYm": monthly[0]["d"] if monthly else "",
    }

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "summary": summary,
        "daily": daily,
        "monthly": monthly,
    }

    # 실제 가격·거래일 변경 감지용 시그니처 (주말/휴장 동일 수치 재실행 시 NEW 오탐 방지)
    now_kst = datetime.now(KST)
    data_sig = f"{summary.get('latestDate') or ''}|{summary.get('wti')}|{summary.get('diesel')}|{summary.get('dCrack')}|{summary.get('jetDate') or ''}|{summary.get('jCrack')}"
    prev_sig = str(prev_data.get("dataSig") or "")
    if prev_sig and prev_sig == data_sig:
        last_changed_at = prev_data.get("lastChangedAt") or now_kst.strftime("%Y-%m-%d %H:%M")
    else:
        last_changed_at = now_kst.strftime("%Y-%m-%d %H:%M") if prev_data else (summary.get("latestDate") or now_kst.strftime("%Y-%m-%d %H:%M"))

    payload["dataSig"] = data_sig
    payload["lastChangedAt"] = last_changed_at

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(
        f"  [OK] WTI=${summary['wti']} / 디젤=${summary['diesel']}/bbl (스프레드 ${summary['dCrack']:+.2f}) / "
        f"항공유=${summary['jet']}/bbl (스프레드 ${summary['jCrack'] if summary['jCrack'] is not None else 0:+.2f}, 기준 {summary['jetDate']}) / 3-2-1=${summary['c321']}"
    )
    print(f"[저장 완료] {out_path} ({os.path.getsize(out_path):,} bytes · 일봉 {len(daily)}일 · 월봉 {len(monthly)}개월 · 변경시각: {last_changed_at})")
    return payload


def main():
    args = set(sys.argv[1:])
    collect_energy_spread(HERE)
    if "--no-build" not in args:
        try:
            import kospi200_yoy as ky
            ky.build_web_dashboard(HERE)
            print("[OK] index.html 갱신 완료")
        except Exception as e:
            print(f"[경고] index.html 갱신 실패: {e}")


if __name__ == "__main__":
    main()
