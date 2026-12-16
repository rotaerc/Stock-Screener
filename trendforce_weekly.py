# -*- coding: utf-8 -*-
"""
트렌드포스(TrendForce) 주간 무료 반도체·메모리 리포트 & 현물가 자동 수집·한국어 요약기
=================================================================================
- [1] DRAM / NAND Flash 공식 현물가 스냅샷 (trendforce.com/price/dram/dram_spot, flash_spot)
- [2] 매주 발행되는 무료 'Memory Spot Price Update' (DRAM / NAND 현물 주간 시황 요약, 최근 6주)
- [3] TrendForce Press Center 반도체 공식 리서치 요약 리포트 (DRAM·NAND·eSSD·HBM·AI·파운드리, 최근 10건)
- 수집된 원문을 한국어로 자동 번역·요약하여 trendforce_weekly.json에 저장 (URL 캐시로 중복 번역 방지)

사용법:
  python trendforce_weekly.py              # 수집 -> trendforce_weekly.json 저장 -> index.html 갱신
  python trendforce_weekly.py --no-push    # 웹페이지 생성까지만 수행
  python trendforce_weekly.py --no-build   # JSON 수집/저장만 수행
  python trendforce_weekly.py --force      # 기존 번역 캐시 무시하고 전체 재번역
"""

import json
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta
from email.utils import parsedate_to_datetime

import requests
try:
    from bs4 import BeautifulSoup
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "beautifulsoup4"])
    from bs4 import BeautifulSoup

HERE = os.path.dirname(os.path.abspath(__file__))
TF_JSON_PATH = os.path.join(HERE, "trendforce_weekly.json")
KST = timezone(timedelta(hours=9))

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
HDR = {
    "User-Agent": UA,
    "Accept-Language": "en-US,en;q=0.9,ko;q=0.8",
}


def _clean_text(s):
    if not s:
        return ""
    s = re.sub(r"\s+", " ", str(s)).strip()
    return s


def _parse_float(s):
    if s is None:
        return None
    m = re.search(r"[-+]?\d+(?:,\d+)*(?:\.\d+)?", str(s))
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", ""))
    except ValueError:
        return None


def _parse_chg_pct(s):
    if not s:
        return None
    txt = str(s)
    val = _parse_float(txt)
    if val is None:
        return None
    if "▼" in txt and val > 0:
        val = -val
    return round(val, 2)


def _postprocess_ko(txt):
    if not txt:
        return ""
    s = _clean_text(txt)
    # 반도체 고유명사 표기 다듬기
    repls = [
        (r"\bSK\s*하이닉스\b", "SK하이닉스"),
        (r"\bSK\s*hynix\b", "SK하이닉스"),
        (r"\bTrendForce\b", "트렌드포스"),
        (r"\bDRAMeXchange\b", "D램익스체인지"),
        (r"전분기\s*대비", "전분기 대비"),
        (r"\s+([.,%])", r"\1"),
    ]
    for pat, rep in repls:
        s = re.sub(pat, rep, s, flags=re.IGNORECASE)
    return s.strip()


def _split_for_translate(text, max_len=850):
    text = _clean_text(text)
    if len(text) <= max_len:
        return [text] if text else []
    sents = re.split(r"(?<=[.!?])\s+", text)
    chunks = []
    cur = ""
    for s in sents:
        if not s:
            continue
        if len(cur) + len(s) + 1 <= max_len:
            cur = f"{cur} {s}".strip()
        else:
            if cur:
                chunks.append(cur)
            cur = s[:max_len]
    if cur:
        chunks.append(cur)
    return chunks


def translate_en_to_ko(text):
    """무료 공개 번역 API로 영문 반도체 리포트 문단을 자연스러운 한국어로 번역합니다."""
    text = _clean_text(text)
    if not text:
        return ""
    chunks = _split_for_translate(text, max_len=850)
    out_parts = []
    for ch in chunks:
        translated = ""
        # 1순위: Google Chrome Extension Dictionary Translate
        try:
            r = requests.get(
                "https://clients5.google.com/translate_a/t",
                params={"client": "dict-chrome-ex", "sl": "en", "tl": "ko", "q": ch},
                headers={"User-Agent": UA},
                timeout=12,
            )
            if r.status_code == 200:
                data = r.json()
                if isinstance(data, list) and data:
                    if isinstance(data[0], str):
                        translated = data[0]
                    elif isinstance(data[0], list):
                        translated = "".join(str(x[0]) for x in data[0] if x and x[0])
        except Exception:
            translated = ""

        # 2순위 백업: MyMemory Free Translation API (500자 이하 단위)
        if not translated:
            sub_chunks = _split_for_translate(ch, max_len=440)
            sub_out = []
            for sc in sub_chunks:
                try:
                    r2 = requests.get(
                        "https://api.mymemory.translated.net/get",
                        params={"q": sc, "langpair": "en|ko"},
                        headers={"User-Agent": UA},
                        timeout=12,
                    )
                    if r2.status_code == 200:
                        t2 = ((r2.json() or {}).get("responseData") or {}).get("translatedText") or ""
                        if t2 and "MYMEMORY WARNING" not in t2.upper():
                            sub_out.append(t2)
                        else:
                            sub_out.append(sc)
                    else:
                        sub_out.append(sc)
                except Exception:
                    sub_out.append(sc)
                time.sleep(0.15)
            translated = " ".join(sub_out)

        out_parts.append(_postprocess_ko(translated or ch))
        time.sleep(0.12)
    return " ".join(out_parts).strip()


def _detect_category_and_companies(title_en, body_en):
    blob = f"{title_en} {body_en}".lower()
    if any(k in blob for k in ("enterprise ssd", "nand", "flash", "qlc", "tlc", "ssd")):
        if "dram" in blob and ("nand" in blob or "flash" in blob):
            cat = "메모리 전반"
        else:
            cat = "NAND·SSD"
    elif any(k in blob for k in ("hbm", "dram", "ddr5", "ddr4", "lpddr")):
        cat = "DRAM·HBM"
    elif any(k in blob for k in ("foundry", "tsmc", "wafer", "packaging", "cowos", "euv", "lithography")):
        cat = "파운드리·패키징"
    elif any(k in blob for k in ("ai server", "data center", "gpu", "nvidia", "export control", "csp")):
        cat = "AI·데이터센터"
    elif any(k in blob for k in ("mlcc", "passive", "capacitor", "panel", "display")):
        cat = "부품·소재"
    else:
        cat = "반도체"

    comp_rules = [
        ("삼성전자", ("samsung",)),
        ("SK하이닉스", ("sk hynix", "solidigm", "hynix")),
        ("마이크론", ("micron",)),
        ("TSMC", ("tsmc",)),
        ("엔비디아", ("nvidia",)),
        ("키옥시아", ("kioxia",)),
        ("샌디스크", ("sandisk", "western digital")),
    ]
    companies = [ko for ko, kws in comp_rules if any(kw in blob for kw in kws)]
    return cat, companies[:5]


def _detect_direction(text_en):
    low = (text_en or "").lower()
    up_hits = sum(low.count(w) for w in ("rise", "rose", "grew", "surge", "gain", "hike", "increase", "rebound", "up "))
    dn_hits = sum(low.count(w) for w in ("fall", "fell", "decline", "drop", "dip", "sink", "down ", "weak", "cut", "uncertaint"))
    if up_hits > dn_hits + 1:
        return "UP"
    if dn_hits > up_hits + 1:
        return "DOWN"
    return "MIXED"


def fetch_spot_prices():
    """TrendForce 공식 DRAM / NAND 현물 가격 테이블 수집."""
    out = {
        "dramUpdatedAt": "",
        "nandUpdatedAt": "",
        "dram": [],
        "nand": [],
    }
    # 1) DRAM Spot
    try:
        r = requests.get("https://www.trendforce.com/price/dram/dram_spot", headers=HDR, timeout=15)
        if r.status_code == 200:
            m_upd = re.search(r"Last\s*Update\s*([0-9\-:\s]+(?:\(GMT\+8\))?)", r.text, re.I)
            if m_upd:
                out["dramUpdatedAt"] = _clean_text(m_upd.group(1))
            soup = BeautifulSoup(r.text, "html.parser")
            tables = soup.find_all("table")
            if tables:
                for tr in tables[0].find_all("tr")[1:]:
                    cols = [_clean_text(td.get_text(" ", strip=True)) for td in tr.find_all(["th", "td"])]
                    if len(cols) >= 7 and cols[0]:
                        out["dram"].append({
                            "item": cols[0],
                            "high": _parse_float(cols[1]),
                            "low": _parse_float(cols[2]),
                            "avg": _parse_float(cols[5]),
                            "chgPct": _parse_chg_pct(cols[6]),
                            "chgText": cols[6],
                        })
    except Exception as e:
        print(f"  [경고] DRAM 현물가 조회 실패: {e}")

    # 2) NAND Flash Spot (Table 2: TLC Wafer 주간 현물가 + Table 0: MLC/SLC 핵심)
    try:
        r = requests.get("https://www.trendforce.com/price/flash/flash_spot", headers=HDR, timeout=15)
        if r.status_code == 200:
            m_upd = re.search(r"Last\s*Update\s*([0-9\-:\s]+(?:\(GMT\+8\))?)", r.text, re.I)
            if m_upd:
                out["nandUpdatedAt"] = _clean_text(m_upd.group(1))
            soup = BeautifulSoup(r.text, "html.parser")
            tables = soup.find_all("table")
            # Table 2: TLC Wafer (512Gb / 256Gb / 128Gb TLC)
            for tb in tables:
                rows = [
                    [_clean_text(td.get_text(" ", strip=True)) for td in tr.find_all(["th", "td"])]
                    for tr in tb.find_all("tr")
                ]
                if not rows or len(rows[0]) < 7:
                    continue
                hdr0 = " ".join(rows[0]).lower()
                if "weekly high" in hdr0:
                    for cols in rows[1:]:
                        if len(cols) >= 7 and "tlc" in cols[0].lower():
                            out["nand"].append({
                                "item": f"{cols[0]} Wafer",
                                "high": _parse_float(cols[1]),
                                "low": _parse_float(cols[2]),
                                "avg": _parse_float(cols[5]),
                                "chgPct": _parse_chg_pct(cols[6]),
                                "chgText": cols[6],
                            })
                    break
            # Table 0에서 MLC 64Gb / 32Gb / SLC 2Gb 추가
            if tables:
                for tr in tables[0].find_all("tr")[1:]:
                    cols = [_clean_text(td.get_text(" ", strip=True)) for td in tr.find_all(["th", "td"])]
                    if len(cols) >= 7 and any(k in cols[0].upper() for k in ("MLC 64GB", "MLC 32GB", "SLC 2GB")):
                        out["nand"].append({
                            "item": cols[0],
                            "high": _parse_float(cols[1]),
                            "low": _parse_float(cols[2]),
                            "avg": _parse_float(cols[5]),
                            "chgPct": _parse_chg_pct(cols[6]),
                            "chgText": cols[6],
                        })
    except Exception as e:
        print(f"  [경고] NAND 현물가 조회 실패: {e}")

    return out


def _fetch_spot_article(url):
    try:
        r = requests.get(url, headers=HDR, timeout=15)
        if r.status_code != 200:
            return None
        soup = BeautifulSoup(r.text, "html.parser")
        art = soup.find(class_="presscenter") or soup.find("article")
        if not art:
            return None
        h1 = art.find("h1") or soup.find("h1")
        title_en = _clean_text(h1.get_text(" ", strip=True)) if h1 else ""
        title_en = re.sub(r"^\[Insights\]\s*", "", title_en, flags=re.I).strip()

        m_dt = re.search(r"/news/(\d{4})/(\d{2})/(\d{2})/", url)
        date_str = f"{m_dt.group(1)}-{m_dt.group(2)}-{m_dt.group(3)}" if m_dt else ""

        # 섹션별(개요 / DRAM / NAND) 문단 분리
        summary_en = []
        dram_en = []
        nand_en = []
        cur_sec = "summary"
        for el in art.find_all(["h2", "h3", "p"]):
            txt = _clean_text(el.get_text(" ", strip=True))
            if not txt:
                continue
            low = txt.lower()
            if any(bad in low for bad in ("operates independently", "read more", "photo credit", "for more information")):
                continue
            if el.name in ("h2", "h3") or (len(txt) < 40 and ("dram" in low or "nand" in low)):
                if "nand" in low or "flash" in low:
                    cur_sec = "nand"
                elif "dram" in low:
                    cur_sec = "dram"
                continue
            if len(txt) < 25:
                continue
            if cur_sec == "summary":
                summary_en.append(txt)
            elif cur_sec == "dram":
                dram_en.append(txt)
            elif cur_sec == "nand":
                nand_en.append(txt)

        sum_txt = " ".join(summary_en[:2]).strip()
        dram_txt = " ".join(dram_en[:2]).strip()
        nand_txt = " ".join(nand_en[:2]).strip()
        if not (sum_txt or dram_txt or nand_txt):
            return None

        return {
            "date": date_str,
            "url": url,
            "titleEn": title_en,
            "summaryEn": sum_txt,
            "dramEn": dram_txt,
            "nandEn": nand_txt,
            "direction": _detect_direction(f"{title_en} {sum_txt}"),
        }
    except Exception:
        return None


def fetch_weekly_spot_reports(cache_by_url, max_items=6, force=False):
    """매주 무료 발행되는 TrendForce 'Memory Spot Price Update' 리포트 수집 및 한국어 요약."""
    urls = []
    try:
        r = requests.get(
            "https://www.trendforce.com/news/",
            params={"s": "Memory Spot Price Update"},
            headers=HDR,
            timeout=15,
        )
        if r.status_code == 200:
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.find_all("a", href=True):
                href = a["href"].strip()
                if "memory-spot-price-update" in href.lower() and href.startswith("http"):
                    if href not in urls:
                        urls.append(href)
    except Exception as e:
        print(f"  [경고] 주간 현물가 리포트 목록 조회 실패: {e}")

    urls = urls[:max_items]
    results = []
    to_fetch = []
    for u in urls:
        cached = None if force else cache_by_url.get(u)
        if cached and cached.get("titleKo") and (cached.get("dramKo") or cached.get("summaryKo")):
            results.append(cached)
        else:
            to_fetch.append(u)

    fetched_map = {}
    if to_fetch:
        with ThreadPoolExecutor(max_workers=4) as ex:
            futs = {ex.submit(_fetch_spot_article, u): u for u in to_fetch}
            for fut in as_completed(futs):
                u = futs[fut]
                item = fut.result()
                if item:
                    fetched_map[u] = item

    for u in to_fetch:
        item = fetched_map.get(u)
        if not item:
            continue
        item["titleKo"] = translate_en_to_ko(item["titleEn"])
        item["summaryKo"] = translate_en_to_ko(item["summaryEn"]) if item["summaryEn"] else ""
        item["dramKo"] = translate_en_to_ko(item["dramEn"]) if item["dramEn"] else ""
        item["nandKo"] = translate_en_to_ko(item["nandEn"]) if item["nandEn"] else ""
        # 요약문 정리 (영문 원문 필드는 가볍게 유지)
        results.append({
            "date": item["date"],
            "url": item["url"],
            "titleEn": item["titleEn"],
            "titleKo": item["titleKo"],
            "summaryKo": item["summaryKo"],
            "dramKo": item["dramKo"],
            "nandKo": item["nandKo"],
            "direction": item["direction"],
        })

    results.sort(key=lambda x: x.get("date") or "", reverse=True)
    return results[:max_items]


def _fetch_press_article(url):
    try:
        r = requests.get(url, headers=HDR, timeout=15)
        if r.status_code != 200:
            return None
        soup = BeautifulSoup(r.text, "html.parser")
        og_t = soup.find("meta", property="og:title")
        title_en = _clean_text(og_t["content"]) if (og_t and og_t.get("content")) else ""
        art = soup.find(class_="presscenter") or soup.find("article")
        if not art:
            return None
        if not title_en:
            h = art.find(["h1", "h2"])
            title_en = _clean_text(h.get_text(" ", strip=True)) if h else ""
        title_en = re.sub(r",?\s*Says\s+TrendForce\s*$", "", title_en, flags=re.I).strip()

        m_dt = re.search(r"/presscenter/news/(\d{4})(\d{2})(\d{2})-\d+\.html", url)
        date_str = f"{m_dt.group(1)}-{m_dt.group(2)}-{m_dt.group(3)}" if m_dt else ""

        paras = []
        for p in art.find_all("p"):
            txt = _clean_text(p.get_text(" ", strip=True))
            if len(txt) < 55:
                continue
            low = txt.lower()
            if any(bad in low for bad in ("for more information", "about trendforce", "media contact", "operates independently", "cookie")):
                continue
            if txt not in paras:
                paras.append(txt)
        if not paras:
            return None

        # 핵심 3~4개 문단(결론·전망·주요 기업 실적) 추출
        key_paras = paras[:3]
        if len(paras) >= 4:
            # 삼성/SK하이닉스 언급 문단이 4번째 이후에 있으면 1개 추가
            for p in paras[3:7]:
                if any(k in p.lower() for k in ("samsung", "sk hynix", "micron", "tsmc")):
                    key_paras.append(p)
                    break

        body_en = " ".join(key_paras)
        cat, companies = _detect_category_and_companies(title_en, body_en)
        return {
            "date": date_str,
            "url": url,
            "titleEn": title_en,
            "category": cat,
            "companies": companies,
            "direction": _detect_direction(f"{title_en} {paras[0]}"),
            "keyParasEn": key_paras,
        }
    except Exception:
        return None


def fetch_press_research_reports(cache_by_url, max_items=10, force=False):
    """TrendForce 공식 Press Center 반도체 리서치 무료 요약 리포트 수집 및 한국어 번역."""
    urls = []
    for pg in (1, 2):
        try:
            r = requests.get(
                "https://www.trendforce.com/presscenter/news/Semiconductors",
                params={"page": pg},
                headers=HDR,
                timeout=15,
            )
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.find_all("a", href=re.compile(r"/presscenter/news/\d{8}-\d+\.html")):
                href = a["href"].strip()
                full = href if href.startswith("http") else f"https://www.trendforce.com{href}"
                if full not in urls:
                    urls.append(full)
        except Exception as e:
            print(f"  [경고] PressCenter 페이지 {pg} 조회 실패: {e}")

    urls = urls[:max_items]
    results = []
    to_fetch = []
    for u in urls:
        cached = None if force else cache_by_url.get(u)
        if cached and cached.get("titleKo") and cached.get("bulletsKo"):
            results.append(cached)
        else:
            to_fetch.append(u)

    fetched_map = {}
    if to_fetch:
        with ThreadPoolExecutor(max_workers=5) as ex:
            futs = {ex.submit(_fetch_press_article, u): u for u in to_fetch}
            for fut in as_completed(futs):
                u = futs[fut]
                item = fut.result()
                if item:
                    fetched_map[u] = item

    for u in to_fetch:
        item = fetched_map.get(u)
        if not item:
            continue
        title_ko = translate_en_to_ko(item["titleEn"])
        bullets_ko = []
        for para in item["keyParasEn"]:
            ko = translate_en_to_ko(para)
            if ko:
                bullets_ko.append(ko)
        results.append({
            "date": item["date"],
            "url": item["url"],
            "titleEn": item["titleEn"],
            "titleKo": title_ko,
            "category": item["category"],
            "companies": item["companies"],
            "direction": item["direction"],
            "summaryKo": bullets_ko[0] if bullets_ko else "",
            "bulletsKo": bullets_ko,
        })

    results.sort(key=lambda x: x.get("date") or "", reverse=True)
    return results[:max_items]


def fetch_weekly_radar(cache_by_url, max_items=8, force=False):
    """TrendForce Substack(insights.trendforce.com) 공개 RSS에서 매주 월요일 발행되는
    'Weekly Radar' 무료 요약(This Week in 30 Seconds + 7대 부품 리드타임 표 이미지) 수집 및 한국어 번역.
    """
    results = []
    try:
        r = requests.get("https://insights.trendforce.com/feed", headers=HDR, timeout=15)
        if r.status_code != 200:
            return []
        root = ET.fromstring(r.text.encode("utf-8"))
        ns = {"content": "http://purl.org/rss/1.0/modules/content/"}

        raw_items = []
        for it in root.findall(".//item"):
            title_en = _clean_text(it.findtext("title") or "")
            if "weekly radar" not in title_en.lower():
                continue
            url = _clean_text(it.findtext("link") or "")
            if not url:
                continue
            pub_raw = _clean_text(it.findtext("pubDate") or "")
            date_str = ""
            if pub_raw:
                try:
                    date_str = parsedate_to_datetime(pub_raw).astimezone(KST).strftime("%Y-%m-%d")
                except Exception:
                    date_str = pub_raw[:10]
            subtitle_en = _clean_text(it.findtext("description") or "")
            enc = it.find("content:encoded", ns)
            html = enc.text if (enc is not None and enc.text) else ""
            soup = BeautifulSoup(html, "html.parser") if html else None

            bullets_en = []
            img_url = ""
            if soup:
                for li in soup.find_all("li"):
                    bt = _clean_text(li.get_text(" ", strip=True))
                    if len(bt) > 20 and bt not in bullets_en:
                        bullets_en.append(bt)
                for img in soup.find_all("img"):
                    src = (img.get("src") or "").strip()
                    if src and src.startswith("http"):
                        img_url = src
                        break

            m_num = re.search(r"Weekly\s+Radar\s+(\d+)", title_en, re.I)
            issue_label = f"#{m_num.group(1)}" if m_num else "Radar"
            raw_items.append({
                "issue": issue_label,
                "date": date_str,
                "url": url,
                "titleEn": title_en,
                "subtitleEn": subtitle_en,
                "bulletsEn": bullets_en[:5],
                "tableImageUrl": img_url,
            })
            if len(raw_items) >= max_items:
                break

        for item in raw_items:
            cached = None if force else cache_by_url.get(item["url"])
            if cached and cached.get("titleKo") and cached.get("bulletsKo"):
                # 이미지 URL이 새로 생겼으면 업데이트
                if item["tableImageUrl"] and not cached.get("tableImageUrl"):
                    cached["tableImageUrl"] = item["tableImageUrl"]
                results.append(cached)
                continue
            title_ko = translate_en_to_ko(item["titleEn"])
            subtitle_ko = translate_en_to_ko(item["subtitleEn"]) if item["subtitleEn"] else ""
            bullets_ko = [translate_en_to_ko(b) for b in item["bulletsEn"]]
            bullets_ko = [b for b in bullets_ko if b]
            results.append({
                "issue": item["issue"],
                "date": item["date"],
                "url": item["url"],
                "titleEn": item["titleEn"],
                "titleKo": title_ko,
                "subtitleEn": item["subtitleEn"],
                "subtitleKo": subtitle_ko,
                "bulletsKo": bullets_ko,
                "tableImageUrl": item["tableImageUrl"],
            })
    except Exception as e:
        print(f"  [경고] Weekly Radar RSS 조회 실패: {e}")

    results.sort(key=lambda x: x.get("date") or "", reverse=True)
    return results[:max_items]


def run_trendforce_weekly(no_build=False, force=False):
    print("=" * 80)
    print(" ▶ 트렌드포스(TrendForce) 주간 무료 반도체 리포트 & Weekly Radar 수집 시작")
    print("=" * 80)

    # 기존 번역 캐시 로드 (이미 번역된 URL은 재호출하지 않아 빠르고 안정적)
    prev = {}
    if os.path.isfile(TF_JSON_PATH):
        try:
            with open(TF_JSON_PATH, "r", encoding="utf-8") as f:
                prev = json.load(f) or {}
        except Exception:
            prev = {}

    radar_cache = {x["url"]: x for x in (prev.get("weeklyRadar") or []) if isinstance(x, dict) and x.get("url")}
    spot_cache = {x["url"]: x for x in (prev.get("weeklySpotReports") or []) if isinstance(x, dict) and x.get("url")}
    press_cache = {x["url"]: x for x in (prev.get("researchReports") or []) if isinstance(x, dict) and x.get("url")}

    print("[1/4] TrendForce Weekly Radar (Substack 30초 요약 · 7대 부품 리드타임 표) 수집·번역 중...")
    weekly_radar = fetch_weekly_radar(radar_cache, max_items=8, force=force)
    print(f"  - Weekly Radar {len(weekly_radar)}호 완료 (최신: {weekly_radar[0]['issue'] + ' ' + weekly_radar[0]['date'] if weekly_radar else '-'})")

    print("[2/4] DRAM · NAND 공식 현물가 스냅샷 조회 중...")
    spot_prices = fetch_spot_prices()
    print(f"  - DRAM {len(spot_prices['dram'])}종 ({spot_prices['dramUpdatedAt'] or '-'}) / NAND {len(spot_prices['nand'])}종 ({spot_prices['nandUpdatedAt'] or '-'})")

    print("[3/4] 매주 무료 'Memory Spot Price Update' 리포트 수집·번역 중 (최근 6주)...")
    weekly_spots = fetch_weekly_spot_reports(spot_cache, max_items=6, force=force)
    print(f"  - 주간 메모리 현물 리포트 {len(weekly_spots)}주 완료 (최신: {weekly_spots[0]['date'] if weekly_spots else '-'})")

    print("[4/4] TrendForce 공식 Press Center 반도체 리서치 요약 수집·번역 중 (최근 10건)...")
    research_reps = fetch_press_research_reports(press_cache, max_items=10, force=force)
    print(f"  - 반도체 리서치 리포트 {len(research_reps)}건 완료 (최신: {research_reps[0]['date'] if research_reps else '-'})")

    # 수집 실패 시 기존 정상 데이터 보존
    if not weekly_radar and prev.get("weeklyRadar"):
        weekly_radar = prev["weeklyRadar"]
    if not spot_prices["dram"] and (prev.get("spotPrices") or {}).get("dram"):
        spot_prices["dram"] = prev["spotPrices"]["dram"]
        spot_prices["dramUpdatedAt"] = prev["spotPrices"].get("dramUpdatedAt", "")
    if not spot_prices["nand"] and (prev.get("spotPrices") or {}).get("nand"):
        spot_prices["nand"] = prev["spotPrices"]["nand"]
        spot_prices["nandUpdatedAt"] = prev["spotPrices"].get("nandUpdatedAt", "")
    if not weekly_spots and prev.get("weeklySpotReports"):
        weekly_spots = prev["weeklySpotReports"]
    if not research_reps and prev.get("researchReports"):
        research_reps = prev["researchReports"]

    latest_date = max(
        [x.get("date") or "" for x in (weekly_radar + weekly_spots + research_reps)] or [""]
    )
    now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M")

    payload = {
        "updatedAt": now_kst,
        "latestDate": latest_date,
        "source": "TrendForce (Weekly Radar, Press Center & Weekly Memory Spot Price Update)",
        "weeklyRadar": weekly_radar,
        "spotPrices": spot_prices,
        "weeklySpotReports": weekly_spots,
        "researchReports": research_reps,
    }

    with open(TF_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f" ★ 저장 완료: {TF_JSON_PATH} (최신 리포트: {latest_date or '-'})")

    if not no_build:
        try:
            import kospi200_yoy
            kospi200_yoy.build_web_dashboard(HERE)
        except Exception as e:
            print(f"  [경고] index.html 갱신 실패: {e}")

    return payload


if __name__ == "__main__":
    no_build = "--no-build" in sys.argv
    force = "--force" in sys.argv
    run_trendforce_weekly(no_build=no_build, force=force)
