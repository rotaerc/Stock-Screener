# -*- coding: utf-8 -*-
"""
반도체 주가 시차 0일 실시간 선행 보드 수집기 (semicon_leading.py)
===========================================================================
관세청 확정 수출·단가(+45일 발표 시차)의 한계를 보완하기 위해
실시간(시차 0~7일) 4대 선행 시그널을 매일 수집하여 semicon_leading.json 저장:
  1. SK하이닉스(000660) · 삼성전자(005930) 외국인 20일 누적 순매수 · 지분율 추이 (네이버 API)
  2. 글로벌 메모리·장비 선행주 (Micron MU · SOX · 장비3사 ASML/LRCX/AMAT · TSMC) vs 하이닉스/삼전 1년 일봉
  3. 트렌드포스 주간 DRAM·NAND 현물가(Spot) 스냅샷 누적 히스토리 & 주간 현물 리포트 방향성
  4. SK하이닉스·삼성전자 12F 영업이익 추정치 리비전(op_estimate_history) & 밸류에이션(kr_stock_valuations)

사용법:
  python semicon_leading.py              # 수집 + index.html 재빌드
  python semicon_leading.py --no-build   # 수집만 (JSON 저장)
"""

import concurrent.futures
import hashlib
import json
import os
import subprocess
import sys
from datetime import datetime, timezone, timedelta

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_JSON = os.path.join(HERE, "semicon_leading.json")
KST = timezone(timedelta(hours=9))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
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


def _parse_num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("%", "").replace("+", "").strip()
    try:
        return float(s)
    except Exception:
        return 0.0


def _fetch_naver_trend(code, name, pages=4, page_size=60):
    """네이버 모바일 API에서 일별 종가·외국인/기관 순매수·외국인 보유비중 수집 (bizdate 커서 페이지네이션, 약 240영업일)."""
    raw_rows = {}
    cursor_bd = ""
    for pg in range(1, pages + 1):
        url = (
            f"https://m.stock.naver.com/api/stock/{code}/trend?pageSize={page_size}&bizdate={cursor_bd}"
            if cursor_bd
            else f"https://m.stock.naver.com/api/stock/{code}/trend?pageSize={page_size}&page=1"
        )
        try:
            r = requests.get(url, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                break
            arr = r.json()
            if not isinstance(arr, list) or not arr:
                break
            oldest_bd = ""
            for it in arr:
                bd = str(it.get("bizdate") or "").strip()
                if len(bd) != 8 or not bd.isdigit():
                    continue
                oldest_bd = bd
                d_str = f"{bd[:4]}-{bd[4:6]}-{bd[6:8]}"
                close = _parse_num(it.get("closePrice"))
                frg_q = _parse_num(it.get("foreignerPureBuyQuant"))
                inst_q = _parse_num(it.get("organPureBuyQuant"))
                hold_pct = _parse_num(it.get("foreignerHoldRatio"))
                # 추정 순매수 금액 (억원) = 순매수 주수 × 당일 종가 ÷ 1억
                frg_amt = round(frg_q * close / 1e8, 1) if close > 0 else 0.0
                inst_amt = round(inst_q * close / 1e8, 1) if close > 0 else 0.0
                raw_rows[d_str] = {
                    "d": d_str,
                    "close": int(round(close)),
                    "frgAmt": frg_amt,
                    "instAmt": inst_amt,
                    "holdPct": round(hold_pct, 2),
                }
            if not oldest_bd or oldest_bd == cursor_bd:
                break
            cursor_bd = oldest_bd
        except Exception as e:
            print(f"  [경고] {name}({code}) 네이버 수급 page={pg} 조회 오류: {e}")
            break

    dates = sorted(raw_rows.keys())
    daily = []
    for i, d_str in enumerate(dates):
        rec = dict(raw_rows[d_str])
        w20 = dates[max(0, i - 19): i + 1]
        w5 = dates[max(0, i - 4): i + 1]
        rec["frg20d"] = round(sum(raw_rows[k]["frgAmt"] for k in w20), 1)
        rec["inst20d"] = round(sum(raw_rows[k]["instAmt"] for k in w20), 1)
        rec["frg5d"] = round(sum(raw_rows[k]["frgAmt"] for k in w5), 1)
        daily.append(rec)

    # 최근 180영업일만 보관 (JSON 경량화)
    daily = daily[-180:]
    summary = {}
    if daily:
        lt = daily[-1]
        prev20 = daily[-21] if len(daily) >= 21 else daily[0]
        prev5 = daily[-6] if len(daily) >= 6 else daily[0]
        frg20 = lt["frg20d"]
        frg5 = lt["frg5d"]
        hold_diff = round(lt["holdPct"] - prev20["holdPct"], 2)
        if frg20 > 3000 and frg5 > 0:
            sig, tone = "🔥 외국인 강력 매집", "up"
        elif frg20 > 0 and frg5 > 0:
            sig, tone = "🟢 외국인 순매수 유입", "up"
        elif frg20 <= 0 and frg5 > 1000:
            sig, tone = "🟢 단기 매수 전환 조짐", "recover"
        elif frg20 < -3000 and frg5 < 0:
            sig, tone = "🔴 외국인 강한 이탈 지속", "down"
        elif frg20 < 0:
            sig, tone = "⚠️ 외국인 20일 순매도 우위", "warn"
        else:
            sig, tone = "🟡 수급 중립·관망", "neutral"

        summary = {
            "code": code,
            "name": name,
            "latestDate": lt["d"],
            "close": lt["close"],
            "ret20d": round((lt["close"] / prev20["close"] - 1) * 100, 1) if prev20["close"] > 0 else None,
            "ret5d": round((lt["close"] / prev5["close"] - 1) * 100, 1) if prev5["close"] > 0 else None,
            "frg1d": lt["frgAmt"],
            "frg5d": frg5,
            "frg20d": frg20,
            "inst20d": lt["inst20d"],
            "holdPct": lt["holdPct"],
            "holdPct20dDiff": hold_diff,
            "signal": sig,
            "tone": tone,
        }
    return {"code": code, "name": name, "summary": summary, "daily": daily}


def _fetch_yf_daily(symbol):
    """Yahoo Finance v8 차트 API에서 1년 일봉 종가({YYYY-MM-DD: close}) 수집."""
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range=1y&interval=1d"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code != 200:
            return {}
        res = ((r.json().get("chart") or {}).get("result") or [None])[0]
        if not res:
            return {}
        ts_list = res.get("timestamp") or []
        closes = (((res.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
        out = {}
        is_kr = symbol.endswith(".KS") or symbol.endswith(".KQ")
        tz = KST if is_kr else timezone(timedelta(hours=-5))
        for t, c in zip(ts_list, closes):
            if c is None:
                continue
            dt = datetime.fromtimestamp(int(t), tz=tz).strftime("%Y-%m-%d")
            out[dt] = round(float(c), 2)
        return out
    except Exception as e:
        print(f"  [경고] Yahoo {symbol} 조회 실패: {e}")
        return {}


def _build_global_peers():
    syms = {
        "HYNIX": "000660.KS",
        "SAMSUNG": "005930.KS",
        "MU": "MU",
        "SOX": "^SOX",
        "ASML": "ASML",
        "LRCX": "LRCX",
        "AMAT": "AMAT",
        "TSM": "TSM",
    }
    raw = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
        futs = {k: ex.submit(_fetch_yf_daily, s) for k, s in syms.items()}
        for k, f in futs.items():
            raw[k] = f.result() or {}

    all_dates = sorted(set().union(*(d.keys() for d in raw.values() if d)))
    if not all_dates:
        return {"dates": [], "series": {}, "cards": [], "leadSignal": "데이터 대기", "leadTone": "neutral"}

    # Forward-fill holidays across US/KR calendars so daily lines align cleanly
    filled = {}
    for k in syms:
        dmap = raw.get(k) or {}
        arr = []
        last_v = None
        for dt in all_dates:
            if dt in dmap:
                last_v = dmap[dt]
            arr.append(last_v)
        filled[k] = arr

    # Keep only dates after all primary series have started
    start_idx = 0
    for i in range(len(all_dates)):
        if all(filled[k][i] is not None for k in ("HYNIX", "MU", "SOX", "ASML", "LRCX", "AMAT", "TSM")):
            start_idx = i
            break
    dates = all_dates[start_idx:]
    for k in list(filled.keys()):
        filled[k] = filled[k][start_idx:]

    # Build Equal-Weight Semiconductor Equipment Index (ASML + LRCX + AMAT, base=100 at start)
    eq_series = []
    b_asml = filled["ASML"][0] or 1.0
    b_lrcx = filled["LRCX"][0] or 1.0
    b_amat = filled["AMAT"][0] or 1.0
    for i in range(len(dates)):
        v = (
            (filled["ASML"][i] / b_asml)
            + (filled["LRCX"][i] / b_lrcx)
            + (filled["AMAT"][i] / b_amat)
        ) / 3.0 * 100.0
        eq_series.append(round(v, 2))
    filled["EQUIP"] = eq_series

    def _ret(arr, lookback):
        if len(arr) <= lookback or not arr[-1] or not arr[-1 - lookback]:
            return None
        return round((arr[-1] / arr[-1 - lookback] - 1) * 100.0, 1)

    hyn_20 = _ret(filled["HYNIX"], 20)
    card_defs = [
        ("HYNIX", "SK하이닉스", "000660", "원", "#7c3aed"),
        ("MU", "마이크론 (MU)", "MU", "$", "#2563eb"),
        ("EQUIP", "장비 3사 (ASML·LRCX·AMAT)", "EQUIP", "pt", "#0d9488"),
        ("TSM", "TSMC (ADR)", "TSM", "$", "#ea580c"),
        ("SOX", "필라델피아 반도체", "^SOX", "pt", "#475569"),
        ("SAMSUNG", "삼성전자", "005930", "원", "#0284c7"),
    ]
    cards = []
    for k, label, ticker, unit, color in card_defs:
        arr = filled.get(k) or []
        r5 = _ret(arr, 5)
        r20 = _ret(arr, 20)
        r60 = _ret(arr, 60)
        spread = round(r20 - hyn_20, 1) if (k != "HYNIX" and r20 is not None and hyn_20 is not None) else None
        cards.append({
            "key": k,
            "label": label,
            "ticker": ticker,
            "unit": unit,
            "color": color,
            "latest": arr[-1] if arr else None,
            "ret5d": r5,
            "ret20d": r20,
            "ret60d": r60,
            "vsHynix20d": spread,
        })

    # Composite global lead signal (MU + EQUIP + TSM 20D avg vs Hynix)
    lead_20s = [c["ret20d"] for c in cards if c["key"] in ("MU", "EQUIP", "TSM") and c["ret20d"] is not None]
    lead_avg20 = round(sum(lead_20s) / len(lead_20s), 1) if lead_20s else None
    lead_spread = round(lead_avg20 - hyn_20, 1) if (lead_avg20 is not None and hyn_20 is not None) else None

    if lead_avg20 is None:
        lead_sig, lead_tone = "데이터 대기", "neutral"
    elif lead_avg20 >= 5 and (lead_spread is not None and lead_spread >= 5):
        lead_sig, lead_tone = f"🟢 글로벌 선행주 강세 우위 (20일 {lead_avg20:+.1f}% · 하이닉스 대비 {lead_spread:+.1f}%p)", "up"
    elif lead_avg20 >= 3:
        lead_sig, lead_tone = f"🔥 글로벌 반도체 동반 강세 (선행 3축 20일 {lead_avg20:+.1f}%)", "up"
    elif lead_avg20 <= -5:
        lead_sig, lead_tone = f"🔴 글로벌 선행주 동반 약세 (선행 3축 20일 {lead_avg20:+.1f}% · 하방 경계)", "down"
    elif lead_avg20 < 0 and (lead_spread is not None and lead_spread <= -5):
        lead_sig, lead_tone = f"⚠️ 글로벌 선행주 먼저 둔화 ({lead_avg20:+.1f}% · 하이닉스 대비 {lead_spread:+.1f}%p)", "warn"
    else:
        lead_sig, lead_tone = f"🟡 글로벌 선행주 혼조·횡보 (선행 3축 20일 {lead_avg20:+.1f}%)", "neutral"

    # Trim output series to key display lines (save space)
    keep_keys = ("HYNIX", "SAMSUNG", "MU", "EQUIP", "TSM", "SOX")
    return {
        "latestDate": dates[-1] if dates else "",
        "dates": dates,
        "series": {k: filled[k] for k in keep_keys},
        "cards": cards,
        "leadAvg20d": lead_avg20,
        "leadSpread20d": lead_spread,
        "leadSignal": lead_sig,
        "leadTone": lead_tone,
    }


def _build_spot_section(existing):
    tf = _read_json(os.path.join(HERE, "trendforce_weekly.json"))
    sp = tf.get("spotPrices") or {}
    dram_items = sp.get("dram") or []
    nand_items = sp.get("nand") or []
    weekly_reports = tf.get("weeklySpotReports") or []

    # Representative items
    ddr5 = next((x for x in dram_items if "DDR5" in str(x.get("item", "")) and "eTT" not in str(x.get("item", ""))), dram_items[0] if dram_items else None)
    ddr4 = next((x for x in dram_items if "DDR4 16Gb" in str(x.get("item", "")) and "eTT" not in str(x.get("item", ""))), None)
    if not ddr4:
        ddr4 = next((x for x in dram_items if "DDR4" in str(x.get("item", ""))), None)
    nand_rep = next((x for x in nand_items if "512Gb" in str(x.get("item", ""))), nand_items[0] if nand_items else None)

    # Maintain persistent rolling archive of TrendForce spot snapshots
    prev_hist = ((existing.get("spot") or {}).get("history") or [])
    hist_map = {}
    for row in prev_hist:
        if isinstance(row, dict) and row.get("d"):
            hist_map[str(row["d"])] = row

    snap_date = str(sp.get("dramUpdatedAt") or tf.get("latestDate") or "")[:10]
    if snap_date and len(snap_date) == 10 and (ddr5 or ddr4 or nand_rep):
        hist_map[snap_date] = {
            "d": snap_date,
            "ddr5Avg": round(float(ddr5["avg"]), 3) if ddr5 and ddr5.get("avg") is not None else None,
            "ddr5Chg": round(float(ddr5["chgPct"]), 2) if ddr5 and ddr5.get("chgPct") is not None else None,
            "ddr4Avg": round(float(ddr4["avg"]), 3) if ddr4 and ddr4.get("avg") is not None else None,
            "ddr4Chg": round(float(ddr4["chgPct"]), 2) if ddr4 and ddr4.get("chgPct") is not None else None,
            "nandAvg": round(float(nand_rep["avg"]), 3) if nand_rep and nand_rep.get("avg") is not None else None,
            "nandChg": round(float(nand_rep["chgPct"]), 2) if nand_rep and nand_rep.get("chgPct") is not None else None,
        }
    history = [hist_map[k] for k in sorted(hist_map.keys())][-120:]

    # Determine overall spot momentum signal from latest weekly report + live spot table
    w0 = weekly_reports[0] if weekly_reports else {}
    w_dir = str(w0.get("direction") or "")
    ddr5_chg = ddr5.get("chgPct") if ddr5 else None
    if "하락" in w_dir or "약세" in w_dir or (ddr5_chg is not None and ddr5_chg <= -0.5):
        sp_sig, sp_tone = "🔴 현물가 약세·조정 (계약가 선행 하방 압력)", "down"
    elif "상승" in w_dir or "강세" in w_dir or (ddr5_chg is not None and ddr5_chg >= 0.5):
        sp_sig, sp_tone = "🔥 현물가 강세 (계약가 추가 상향 선행)", "up"
    else:
        sp_sig, sp_tone = "🟡 현물가 혼조·보합", "neutral"

    return {
        "dramUpdatedAt": sp.get("dramUpdatedAt") or "",
        "nandUpdatedAt": sp.get("nandUpdatedAt") or "",
        "ddr5": ddr5,
        "ddr4": ddr4,
        "nand": nand_rep,
        "dramItems": dram_items[:6],
        "nandItems": nand_items[:4],
        "history": history,
        "weeklyReports": [
            {
                "date": r.get("date") or "",
                "titleKo": r.get("titleKo") or r.get("titleEn") or "",
                "dramKo": r.get("dramKo") or "",
                "nandKo": r.get("nandKo") or "",
                "direction": r.get("direction") or "",
                "url": r.get("url") or "",
            }
            for r in weekly_reports[:6]
        ],
        "signal": sp_sig,
        "tone": sp_tone,
    }


def _build_consensus_section():
    op = _read_json(os.path.join(HERE, "op_estimate_history.json"))
    val = _read_json(os.path.join(HERE, "kr_stock_valuations.json"))
    op_stocks = op.get("stocks") or {}
    val_stocks = val.get("stocks") or {}

    out = {"quarter": op.get("quarter") or "", "items": []}
    for code, name in (("000660", "SK하이닉스"), ("005930", "삼성전자")):
        oe = op_stocks.get(code) or {}
        ve = val_stocks.get(code) or {}
        hist = oe.get("history") or []
        total_pct = oe.get("totalPct")
        if total_pct is None and len(hist) >= 2 and hist[0].get("v") and hist[-1].get("v"):
            try:
                total_pct = round((float(hist[-1]["v"]) / float(hist[0]["v"]) - 1) * 100.0, 2)
            except Exception:
                total_pct = None
        up_cnt = int(oe.get("upCount") or 0)
        dn_cnt = int(oe.get("downCount") or 0)
        if (total_pct is not None and total_pct >= 1.0) or up_cnt >= dn_cnt + 2:
            rev_sig, rev_tone = "🟢 추정치 상향 추세", "up"
        elif (total_pct is not None and total_pct <= -1.0) or dn_cnt >= up_cnt + 2:
            rev_sig, rev_tone = "🔴 추정치 하향 전환", "down"
        else:
            rev_sig, rev_tone = "🟡 추정치 횡보·정체 (모멘텀 둔화)", "warn"

        p = ve.get("p")
        tp = ve.get("tp")
        upside = round((tp / p - 1) * 100.0, 1) if (p and tp and p > 0) else None
        out["items"].append({
            "code": code,
            "name": name,
            "mc": ve.get("mc") or "",
            "price": p,
            "targetPrice": tp,
            "upsidePct": upside,
            "per": ve.get("per"),
            "f12Per": ve.get("f12"),
            "pbr": ve.get("pbr"),
            "totalPct": total_pct,
            "upCount": up_cnt,
            "downCount": dn_cnt,
            "memo": oe.get("memo") or "",
            "history": [{"d": str(h.get("d") or "")[:10], "v": round(float(h.get("v") or 0), 1)} for h in hist[-20:]],
            "signal": rev_sig,
            "tone": rev_tone,
        })
    return out


def collect_semicon_leading():
    now_kst = datetime.now(KST)
    existing = _read_json(OUT_JSON)
    print("반도체 시차 0일 실시간 선행 보드 수집 시작...")

    hyn_sup = _fetch_naver_trend("000660", "SK하이닉스")
    sam_sup = _fetch_naver_trend("005930", "삼성전자")
    print(
        f"  - [외국인 수급] 하이닉스 20일 누적 {hyn_sup['summary'].get('frg20d')}억 ({hyn_sup['summary'].get('signal')}) · "
        f"삼성전자 20일 누적 {sam_sup['summary'].get('frg20d')}억 ({sam_sup['summary'].get('signal')})"
    )

    peers = _build_global_peers()
    print(
        f"  - [글로벌 선행주] {len(peers.get('dates') or [])}영업일 ({peers.get('latestDate')}) · {peers.get('leadSignal')}"
    )

    spot = _build_spot_section(existing)
    print(
        f"  - [현물가 Spot] 누적 스냅샷 {len(spot.get('history') or [])}일 · 주간 리포트 {len(spot.get('weeklyReports') or [])}건 · {spot.get('signal')}"
    )

    consensus = _build_consensus_section()
    hyn_con = consensus["items"][0] if consensus["items"] else {}
    print(
        f"  - [이익 리비전] 하이닉스 {hyn_con.get('totalPct')}% ({hyn_con.get('signal')}) · 12F PER {hyn_con.get('f12Per')}x · PBR {hyn_con.get('pbr')}x"
    )

    # 4대 시차 0일 선행 시그널 종합 판정 (SK하이닉스 기준)
    pillars = [
        {"name": "외국인 20일 수급", "signal": hyn_sup["summary"].get("signal") or "-", "tone": hyn_sup["summary"].get("tone") or "neutral"},
        {"name": "글로벌 선행주 (MU·장비·TSM)", "signal": peers.get("leadSignal") or "-", "tone": peers.get("leadTone") or "neutral"},
        {"name": "주간 DRAM·NAND 현물가", "signal": spot.get("signal") or "-", "tone": spot.get("tone") or "neutral"},
        {"name": "12F 이익 추정치 리비전", "signal": hyn_con.get("signal") or "-", "tone": hyn_con.get("tone") or "neutral"},
    ]
    bull_cnt = sum(1 for p in pillars if p["tone"] in ("up", "recover"))
    bear_cnt = sum(1 for p in pillars if p["tone"] in ("down", "warn"))
    if bull_cnt >= 3:
        ov_label, ov_tone = f"🔥 강세 우위 ({bull_cnt}/4 긍정)", "up"
    elif bear_cnt >= 3:
        ov_label, ov_tone = f"🔴 경계·조정 우위 ({bear_cnt}/4 경계)", "down"
    elif bear_cnt > bull_cnt:
        ov_label, ov_tone = f"⚠️ 신중·관망 (경계 {bear_cnt} · 긍정 {bull_cnt})", "warn"
    elif bull_cnt > bear_cnt:
        ov_label, ov_tone = f"🟢 완만한 개선 (긍정 {bull_cnt} · 경계 {bear_cnt})", "up"
    else:
        ov_label, ov_tone = f"🟡 혼조·방향성 탐색 (긍정 {bull_cnt} · 경계 {bear_cnt})", "neutral"

    sig_src = {
        "hynDate": hyn_sup["summary"].get("latestDate"),
        "hynFrg20": hyn_sup["summary"].get("frg20d"),
        "peerDate": peers.get("latestDate"),
        "leadAvg": peers.get("leadAvg20d"),
        "spotDate": spot.get("dramUpdatedAt"),
    }
    data_sig = hashlib.sha256(json.dumps(sig_src, sort_keys=True).encode("utf-8")).hexdigest()[:16]

    out = {
        "updatedAt": now_kst.strftime("%Y-%m-%d %H:%M KST"),
        "dataSig": data_sig,
        "overall": {"label": ov_label, "tone": ov_tone, "bullCount": bull_cnt, "bearCount": bear_cnt, "pillars": pillars},
        "supply": {"000660": hyn_sup, "005930": sam_sup},
        "globalPeers": peers,
        "spot": spot,
        "consensus": consensus,
    }

    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"★ 저장 완료: {OUT_JSON} (종합 판정: {ov_label})")
    return out


def main():
    args = [a.strip().lower() for a in sys.argv[1:]]
    no_build = "--no-build" in args
    collect_semicon_leading()
    if not no_build:
        subprocess.run(
            [sys.executable, os.path.join(HERE, "kospi200_yoy.py"), "--html", "--no-push"],
            cwd=HERE,
            check=False,
        )


if __name__ == "__main__":
    main()
