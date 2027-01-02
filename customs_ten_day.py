# -*- coding: utf-8 -*-
"""
관세청 10일 단위(10일 · 20일 · 말일) 수출·수입 10대 품목 잠정치 수집기
====================================================================================================
- 관세청 Open API (data.go.kr):
  · 수출 주요품목별 10일 단위 잠정치: prlstMmUtPrviExpAcrs/getPrlstMmUtPrviExpAcrs
  · 수입 주요품목별 10일 단위 잠정치: prlstMmUtPrviImpAcrs/getPrlstMmUtPrviImpAcrs
- 매월 11일(1~10일), 21일(1~20일), 익월 1일(1~말일) 자동 업데이트
- 조업일수(평일 기준, 대한민국 법정공휴일 제외) 기반 일평균 전월비·일평균 YoY 산출
- 2022-01 ~ 최신 월별 시계열 저장 (품목 클릭 시 장기 추이 그래프 표시용)

사용법:
    python customs_ten_day.py              # 수집 + index.html 재빌드
    python customs_ten_day.py --no-build   # 수집만 (JSON 저장)
    python customs_ten_day.py --full       # 2022년부터 전체 재수집
"""

import calendar
import concurrent.futures
import hashlib
import json
import os
import subprocess
import sys
import time
import urllib.parse
import xml.etree.ElementTree as ET
from datetime import date, datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(HERE, ".env")
OUT_JSON = os.path.join(HERE, "customs_ten_day.json")
KST = timezone(timedelta(hours=9))

EXP_API_URL = "https://apis.data.go.kr/1220000/prlstMmUtPrviExpAcrs/getPrlstMmUtPrviExpAcrs"
IMP_API_URL = "https://apis.data.go.kr/1220000/prlstMmUtPrviImpAcrs/getPrlstMmUtPrviImpAcrs"
START_YEAR = 2022

# 관세청 10일 잠정치 공식 품목 코드 매핑 (itemUsdAmt01 ~ itemUsdAmt10)
EXP_ITEMS = [
    ("01", "semicon",   "반도체",       "#2563eb"),
    ("02", "steel",     "철강제품",     "#475569"),
    ("03", "auto",      "승용차",       "#1e3a8a"),
    ("04", "petro",     "석유제품",     "#ea580c"),
    ("05", "wireless",  "무선통신기기", "#0284c7"),
    ("06", "ship",      "선박",         "#0369a1"),
    ("07", "autopart",  "자동차부품",   "#0d9488"),
    ("08", "computer",  "컴퓨터주변기기","#7c3aed"),
    ("09", "precision", "정밀기기",     "#6d28d9"),
    ("10", "appliance", "가전제품",     "#db2777"),
]

IMP_ITEMS = [
    ("01", "semicon",   "반도체",           "#7c3aed"),
    ("02", "crude",     "원유",             "#b45309"),
    ("03", "machinery", "기계류",           "#475569"),
    ("04", "gas",       "가스",             "#0284c7"),
    ("05", "semieq",    "반도체제조용장비", "#dc2626"),
    ("06", "precision", "정밀기기",         "#6d28d9"),
    ("07", "petro",     "석유제품",         "#ea580c"),
    ("08", "wireless",  "무선통신기기",     "#2563eb"),
    ("09", "auto",      "승용차",           "#1e3a8a"),
    ("10", "coal",      "석탄",             "#334155"),
]

# 대한민국 주요 법정공휴일 (평일 조업일수 보정용: 2021~2027)
KR_HOLIDAYS = {
    # 2021
    "2021-01-01", "2021-02-11", "2021-02-12", "2021-03-01", "2021-05-05", "2021-05-19",
    "2021-08-16", "2021-09-20", "2021-09-21", "2021-09-22", "2021-10-04", "2021-10-11",
    # 2022
    "2022-01-31", "2022-02-01", "2022-02-02", "2022-03-01", "2022-03-09", "2022-05-05",
    "2022-06-01", "2022-06-06", "2022-08-15", "2022-09-09", "2022-09-12", "2022-10-03", "2022-10-10",
    # 2023
    "2023-01-23", "2023-01-24", "2023-03-01", "2023-05-05", "2023-05-29", "2023-06-06",
    "2023-08-15", "2023-09-28", "2023-09-29", "2023-10-02", "2023-10-03", "2023-10-09", "2023-12-25",
    # 2024
    "2024-01-01", "2024-02-09", "2024-02-12", "2024-03-01", "2024-04-10", "2024-05-06",
    "2024-05-15", "2024-06-06", "2024-08-15", "2024-09-16", "2024-09-17", "2024-09-18",
    "2024-10-01", "2024-10-03", "2024-10-09", "2024-12-25",
    # 2025
    "2025-01-01", "2025-01-27", "2025-01-28", "2025-01-29", "2025-01-30", "2025-03-03",
    "2025-05-05", "2025-05-06", "2025-06-03", "2025-06-06", "2025-08-15",
    "2025-10-03", "2025-10-06", "2025-10-07", "2025-10-08", "2025-10-09", "2025-12-25",
    # 2026
    "2026-01-01", "2026-02-16", "2026-02-17", "2026-02-18", "2026-03-02", "2026-05-05",
    "2026-05-25", "2026-06-03", "2026-08-17", "2026-09-24", "2026-09-25",
    "2026-10-05", "2026-10-09", "2026-12-25",
    # 2027
    "2027-01-01", "2027-02-08", "2027-02-09", "2027-03-01", "2027-05-05", "2027-05-13",
    "2027-08-16", "2027-09-14", "2027-09-15", "2027-09-16", "2027-10-04", "2027-10-11", "2027-12-27",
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


def _workdays(year, month, end_day):
    """해당 월 1일 ~ end_day까지 평일(월~금, 공휴일 제외) 조업일수 계산."""
    last_d = calendar.monthrange(year, month)[1]
    ed = min(int(end_day), last_d)
    cnt = 0
    for d in range(1, ed + 1):
        dt = date(year, month, d)
        if dt.weekday() < 5 and dt.strftime("%Y-%m-%d") not in KR_HOLIDAYS:
            cnt += 1
    return max(1, cnt)


def _pct(cur, prev):
    if cur is None or prev is None or prev <= 0:
        return None
    return round((cur - prev) / prev * 100.0, 1)


def _fetch_year(encoded_key, api_url, year, retries=3):
    """1년치 10일 잠정치 조회 -> {ym: {stage: {'00': amtK, '01': amtK, ...}}}."""
    url = f"{api_url}?serviceKey={encoded_key}&strtYymm={year}01&endYymm={year}12"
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
                pm = (it.findtext("priodMon") or "").strip()
                pd = (it.findtext("priodDt") or "").strip()
                if len(pm) != 6 or not pm.isdigit() or not pd:
                    continue
                ym = f"{pm[:4]}-{pm[4:6]}"
                if pd == "01~10":
                    stg = "d10"
                elif pd == "01~20":
                    stg = "d20"
                elif pd.startswith("01~"):
                    stg = "end"
                else:
                    continue
                vals = {}
                for i in range(11):
                    k = f"{i:02d}"
                    vals[k] = round(_num(it.findtext(f"itemUsdAmt{k}")), 1)  # 천 달러
                if vals["00"] > 0:
                    out.setdefault(ym, {})[stg] = vals
            return out
        except Exception as e:
            last_err = e
            if attempt + 1 < retries:
                time.sleep(1.0 * (attempt + 1))
    raise RuntimeError(f"관세청 10일 잠정치 조회 실패 ({year}): {last_err}")


def _prev_ym(ym):
    y, m = int(ym[:4]), int(ym[5:7])
    if m == 1:
        return f"{y - 1:04d}-12"
    return f"{y:04d}-{m - 1:02d}"


def _yoy_ym(ym):
    return f"{int(ym[:4]) - 1:04d}-{ym[5:7]}"


def _build_side_snapshot(ym, raw_map, item_defs):
    """특정 월(ym)의 수출 또는 수입 10대 품목 10일·20일·말일 요약표 생성."""
    cur_m = raw_map.get(ym) or {}
    if not cur_m:
        return None
    y, m = int(ym[:4]), int(ym[5:7])
    last_d = calendar.monthrange(y, m)[1]
    prev_m_key = _prev_ym(ym)
    yoy_m_key = _yoy_ym(ym)
    prev_m = raw_map.get(prev_m_key) or {}
    yoy_m = raw_map.get(yoy_m_key) or {}

    py, pm = int(prev_m_key[:4]), int(prev_m_key[5:7])
    yy, ym_i = int(yoy_m_key[:4]), int(yoy_m_key[5:7])
    yoy_last_d = calendar.monthrange(yy, ym_i)[1]

    wd_cur = {"d10": _workdays(y, m, 10), "d20": _workdays(y, m, 20), "end": _workdays(y, m, last_d)}
    wd_prev = {"d10": _workdays(py, pm, 10), "d20": _workdays(py, pm, 20), "end": _workdays(py, pm, calendar.monthrange(py, pm)[1])}
    wd_yoy = {"d10": _workdays(yy, ym_i, 10), "d20": _workdays(yy, ym_i, 20), "end": _workdays(yy, ym_i, yoy_last_d)}

    latest_stage = "end" if "end" in cur_m else ("d20" if "d20" in cur_m else "d10")
    stage_label = {"d10": "1~10일", "d20": "1~20일", "end": f"1~{last_d}일(말일)"}[latest_stage]

    def _calc_code(code_str, key, name, color):
        v10 = (cur_m.get("d10") or {}).get(code_str)
        v20 = (cur_m.get("d20") or {}).get(code_str)
        vend = (cur_m.get("end") or {}).get(code_str)

        p10 = (prev_m.get("d10") or {}).get(code_str)
        p20 = (prev_m.get("d20") or {}).get(code_str)
        pend = (prev_m.get("end") or {}).get(code_str)

        # 전월비 일평균 (%)
        d10_dmom = _pct(v10 / wd_cur["d10"], p10 / wd_prev["d10"]) if (v10 and p10) else None
        d20_dmom = _pct(v20 / wd_cur["d20"], p20 / wd_prev["d20"]) if (v20 and p20) else None
        end_dmom = _pct(vend / wd_cur["end"], pend / wd_prev["end"]) if (vend and pend) else None

        # 최신 旬 기준 YoY 및 일평균 YoY
        cur_lt = (cur_m.get(latest_stage) or {}).get(code_str)
        yoy_lt = (yoy_m.get(latest_stage) or {}).get(code_str)
        yoy_pct = _pct(cur_lt, yoy_lt) if (cur_lt and yoy_lt) else None
        daily_yoy = _pct(cur_lt / wd_cur[latest_stage], yoy_lt / wd_yoy[latest_stage]) if (cur_lt and yoy_lt) else None

        return {
            "code": code_str,
            "key": key,
            "name": name,
            "color": color,
            "d10B": round(v10 / 1e6, 2) if v10 is not None else None,
            "d20B": round(v20 / 1e6, 2) if v20 is not None else None,
            "endB": round(vend / 1e6, 2) if vend is not None else None,
            "latestB": round(cur_lt / 1e6, 2) if cur_lt is not None else None,
            "d10DailyMoM": d10_dmom,
            "d20DailyMoM": d20_dmom,
            "endDailyMoM": end_dmom,
            "yoyPct": yoy_pct,
            "dailyYoYPct": daily_yoy,
        }

    total_row = _calc_code("00", "total", "총계", "#0f172a")
    items = [_calc_code(cd, k, nm, clr) for (cd, k, nm, clr) in item_defs]
    items.sort(key=lambda x: (x["latestB"] or 0.0), reverse=True)

    return {
        "ym": ym,
        "latestStage": latest_stage,
        "stageLabel": stage_label,
        "workdays": wd_cur,
        "total": total_row,
        "items": items,
    }


def collect_customs_ten_day(full_refresh=False):
    raw_key = _load_env_key("DATA_GO_KR_API_KEY")
    if not raw_key:
        print("[안내] DATA_GO_KR_API_KEY가 없어 관세청 10일 잠정치 수집을 건너뜁니다.")
        return None

    encoded_key = urllib.parse.quote(urllib.parse.unquote(raw_key), safe="")
    now_kst = datetime.now(KST)
    cur_year = now_kst.year

    existing = _read_json(OUT_JSON)
    exp_raw = {} if full_refresh else dict(existing.get("_expRaw") or {})
    imp_raw = {} if full_refresh else dict(existing.get("_impRaw") or {})

    min_refresh_year = cur_year - 1 if now_kst.month <= 2 else cur_year
    years_to_fetch = []
    for y in range(START_YEAR, cur_year + 1):
        have_e = sum(1 for ym in exp_raw if ym.startswith(f"{y}-") and "end" in (exp_raw[ym] or {})) >= 12
        have_i = sum(1 for ym in imp_raw if ym.startswith(f"{y}-") and "end" in (imp_raw[ym] or {})) >= 12
        if full_refresh or y >= min_refresh_year or not (have_e and have_i):
            years_to_fetch.append(y)

    if years_to_fetch:
        print(f"관세청 10일 단위 잠정치(수출·수입 10대 품목) 수집 시작 (연도: {years_to_fetch})...")
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
            f_exp = {y: ex.submit(_fetch_year, encoded_key, EXP_API_URL, y) for y in years_to_fetch}
            f_imp = {y: ex.submit(_fetch_year, encoded_key, IMP_API_URL, y) for y in years_to_fetch}
            for y, f in f_exp.items():
                try:
                    exp_raw.update(f.result())
                except Exception as e:
                    print(f"  [경고] 수출 10일({y}) 실패: {e}")
            for y, f in f_imp.items():
                try:
                    imp_raw.update(f.result())
                except Exception as e:
                    print(f"  [경고] 수입 10일({y}) 실패: {e}")

    all_yms = sorted(set(exp_raw.keys()) | set(imp_raw.keys()))
    if not all_yms:
        print("[경고] 수집된 10일 잠정치 데이터가 없습니다.")
        return None

    latest_ym = all_yms[-1]
    # 최근 18개월 스냅샷 저장 (드롭다운으로 과거 월도 10일/20일/말일 표 조회 가능)
    snap_yms = all_yms[-18:]
    snapshots = {}
    for ym in snap_yms:
        es = _build_side_snapshot(ym, exp_raw, EXP_ITEMS)
        ims = _build_side_snapshot(ym, imp_raw, IMP_ITEMS)
        if es or ims:
            tb = None
            if es and ims and es["total"]["latestB"] is not None and ims["total"]["latestB"] is not None:
                tb = round(es["total"]["latestB"] - ims["total"]["latestB"], 2)
            snapshots[ym] = {
                "ym": ym,
                "stageLabel": (es or ims)["stageLabel"],
                "latestStage": (es or ims)["latestStage"],
                "tradeBalanceB": tb,
                "export": es,
                "import": ims,
            }

    # 전체 월별 추이 시계열 (품목 클릭 시 장기 차트 렌더링용: 2022-01 ~ 최신)
    def _build_series(raw_map, item_defs):
        series = []
        for ym in all_yms:
            cm = raw_map.get(ym) or {}
            if not cm:
                continue
            stg = "end" if "end" in cm else ("d20" if "d20" in cm else "d10")
            ym_yoy = raw_map.get(_yoy_ym(ym)) or {}
            row = {"ym": ym, "stage": stg}
            for cd, k, _, _ in [("00", "total", "총계", "#0f172a")] + list(item_defs):
                v = (cm.get(stg) or {}).get(cd)
                v_y = (ym_yoy.get(stg) or {}).get(cd)
                v10 = (cm.get("d10") or {}).get(cd)
                v20 = (cm.get("d20") or {}).get(cd)
                vend = (cm.get("end") or {}).get(cd)
                row[k] = round(v / 1e6, 2) if v is not None else None
                row[f"{k}_yoy"] = _pct(v, v_y) if (v and v_y) else None
                row[f"{k}_10"] = round(v10 / 1e6, 2) if v10 is not None else None
                row[f"{k}_20"] = round(v20 / 1e6, 2) if v20 is not None else None
                row[f"{k}_end"] = round(vend / 1e6, 2) if vend is not None else None
            series.append(row)
        return series

    exp_series = _build_series(exp_raw, EXP_ITEMS)
    imp_series = _build_series(imp_raw, IMP_ITEMS)

    lt_snap = snapshots.get(latest_ym) or {}
    sig_payload = [
        latest_ym,
        lt_snap.get("latestStage"),
        (lt_snap.get("export") or {}).get("total", {}).get("latestB"),
        (lt_snap.get("import") or {}).get("total", {}).get("latestB"),
    ]
    data_sig = hashlib.sha256(json.dumps(sig_payload, separators=(",", ":")).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "latestYm": latest_ym,
        "latestStage": lt_snap.get("latestStage") or "",
        "stageLabel": lt_snap.get("stageLabel") or "",
        "snapshotMonths": list(reversed(snap_yms)),
        "expItemsMeta": [{"key": "total", "name": "총 수출액", "color": "#1d4ed8"}] + [{"key": k, "name": nm, "color": clr} for (_, k, nm, clr) in EXP_ITEMS],
        "impItemsMeta": [{"key": "total", "name": "총 수입액", "color": "#7c3aed"}] + [{"key": k, "name": nm, "color": clr} for (_, k, nm, clr) in IMP_ITEMS],
        "snapshots": snapshots,
        "expSeries": exp_series,
        "impSeries": imp_series,
        "_expRaw": exp_raw,
        "_impRaw": imp_raw,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))

    et = (lt_snap.get("export") or {}).get("total") or {}
    it = (lt_snap.get("import") or {}).get("total") or {}
    print(f"★ 저장 완료: {OUT_JSON} ({os.path.getsize(OUT_JSON):,} bytes, {all_yms[0]}~{latest_ym} [{lt_snap.get('stageLabel')}])")
    print(f"   · 총수출 ${et.get('latestB')}B (YoY {et.get('yoyPct')}%) | 총수입 ${it.get('latestB')}B (YoY {it.get('yoyPct')}%) | 무역수지 ${lt_snap.get('tradeBalanceB')}B")
    top3_e = " | ".join(f"{x['name']} ${x['latestB']}B(YoY {x['yoyPct']}%)" for x in ((lt_snap.get("export") or {}).get("items") or [])[:3])
    print(f"   · 수출 TOP3: {top3_e}")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    full_refresh = "--full" in args
    res = collect_customs_ten_day(full_refresh=full_refresh)
    if res is not None and not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
