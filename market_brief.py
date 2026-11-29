"""
Daily Market & Macro Intelligence — Hybrid Quantitative + Gemini AI Pipeline
Runs every day (weekdays + weekends) to deliver:
  1. output/Morning_Brief.html         -> 3-minute executive briefing for daily reading
  2. output/Market_Intelligence_Log.xlsx -> Persistent Excel analytics & source quality tracker

Architecture (4 Layers):
  Layer 1 [Deterministic]: Live market prices (Yahoo Finance) + Official Brazil Macro (BCB SGS API)
  Layer 2 [Deterministic]: Multi-source RSS collection + Clickbait filter + Jaccard deduplication
  Layer 3 [Gemini AI]:     Structured JSON triage (Category, Impact 1-5, Tier, Sentiment, Rationale)
                           with strict anti-hallucination URL/title re-binding & verified math only
  Layer 4 [Outputs]:       Editorial HTML Brief + Formula-Driven Excel Historical Tracker
"""

import datetime
import html
import json
import os
import re
import shutil
import smtplib
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
ENV_PATH = os.path.join(BASE_DIR, ".env")
DATA_DIR = os.path.join(BASE_DIR, "data")
HISTORY_PATH = os.path.join(DATA_DIR, "history.json")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
ARCHIVE_DIR = os.path.join(OUTPUT_DIR, "archive")
DOCS_DIR = os.path.join(BASE_DIR, "docs")  # Published automatically via GitHub Pages!

HTML_LATEST = os.path.join(OUTPUT_DIR, "Morning_Brief.html")
DOCS_INDEX = os.path.join(DOCS_DIR, "index.html")
EXCEL_LOG = os.path.join(OUTPUT_DIR, "Market_Intelligence_Log.xlsx")
DOCS_EXCEL = os.path.join(DOCS_DIR, "Market_Intelligence_Log.xlsx")

BRT_TZ = datetime.timezone(datetime.timedelta(hours=-3))  # America/Sao_Paulo (UTC-3)
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"

# Excel Palette
NAVY = "1B365D"
DARK_SLATE = "2C3E50"
ACCENT_BLUE = "2B6CB0"
LIGHT_BLUE = "EBF4FF"
SOFT_GRAY = "F7FAFC"
BORDER_GRAY = "CBD5E0"
WHITE = "FFFFFF"
GREEN_BG = "DCFCE7"
GREEN_TXT = "166534"
RED_BG = "FEE2E2"
RED_TXT = "991B1B"
AMBER_BG = "FEF3C7"
AMBER_TXT = "92400E"
MUTED_TXT = "4A5568"
FONT_FAMILY = "Calibri"

thin_side = Side(border_style="thin", color=BORDER_GRAY)
med_navy = Side(border_style="medium", color=NAVY)
thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
bottom_navy = Border(bottom=med_navy)


def load_dotenv():
    if not os.path.exists(ENV_PATH):
        return
    with open(ENV_PATH, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k and v:
                os.environ[k] = v


def load_json(path: str, default):
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return default


def save_json(path: str, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def detect_session_mode(now: datetime.datetime) -> tuple:
    """Automatically adapts mode for weekends vs. morning/EOD runs."""
    if now.weekday() >= 5:  # Saturday (5) or Sunday (6)
        return ("Weekend Wrap & Week Ahead", "Non-business day: displaying Friday market close + weekend macro/global news")
    if now.hour < 11:
        return ("Morning Pre-Market Brief", "Pre-open brief: prior close + overnight global markets before B3/NYSE open")
    if now.hour < 17:
        return ("Intraday Market Pulse", "Live mid-session snapshot + breaking high-impact headlines")
    return ("End-of-Day Market Wrap", "Post-close summary of Brazil & US markets + key macro drivers")


# =============================================================================
# LAYER 1: DETERMINISTIC QUANTITATIVE MARKET & MACRO DATA (ZERO AI MATH)
# =============================================================================
def fetch_awesomeapi_usdbrl(anomaly_thr: float) -> dict | None:
    """Primary USD/BRL source: AwesomeAPI daily Brazil FX closes (avoids Yahoo FX UTC bar lag)."""
    url = "https://economia.awesomeapi.com.br/json/daily/USD-BRL/7"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            rows = json.loads(resp.read().decode("utf-8"))
        if not rows:
            return None

        # AwesomeAPI returns newest first; deduplicate by BRT date keeping latest per day
        by_day = {}
        for r in rows:
            dt = datetime.datetime.fromtimestamp(int(r["timestamp"]), BRT_TZ)
            day_key = dt.strftime("%Y-%m-%d")
            if day_key not in by_day:
                by_day[day_key] = (dt, float(r["bid"]))

        ordered = [by_day[k] for k in sorted(by_day.keys())]
        last_dt, last_close = ordered[-1]
        prev_close = ordered[-2][1] if len(ordered) >= 2 else last_close
        five_d_close = ordered[-6][1] if len(ordered) >= 6 else ordered[0][1]

        chg_1d = ((last_close - prev_close) / prev_close * 100.0) if prev_close else 0.0
        chg_5d = ((last_close - five_d_close) / five_d_close * 100.0) if five_d_close else 0.0
        flag = "HIGH MOVE" if abs(chg_1d) >= anomaly_thr else "Normal"

        series_5d = [
            {"label": dt.strftime("%d/%m"), "val": round(val, 4)}
            for dt, val in ordered[-5:]
        ]

        return {
            "symbol": "USDBRL=X",
            "name": "USD / BRL",
            "unit": "R$",
            "category": "FX",
            "last": round(last_close, 2),
            "chg_1d_pct": round(chg_1d, 2),
            "chg_5d_pct": round(chg_5d, 2),
            "flag": flag,
            "as_of": last_dt.strftime("%Y-%m-%d"),
            "series_5d": series_5d,
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] AwesomeAPI USD/BRL failed ({e}) -> falling back to Yahoo Finance.")
        return None


def fetch_yahoo_ticker(symbol: str, name: str, unit: str, category: str, anomaly_thr: float) -> dict:
    if symbol == "USDBRL=X":
        aw = fetch_awesomeapi_usdbrl(anomaly_thr)
        if aw is not None:
            return aw

    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?range=15d&interval=1d"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        res = data["chart"]["result"][0]
        meta = res.get("meta", {})
        timestamps = res.get("timestamp", [])
        closes_raw = res["indicators"]["quote"][0].get("close", [])
        pairs = [(ts, c) for ts, c in zip(timestamps, closes_raw) if c is not None]
        if not pairs:
            raise ValueError("No closing prices returned")

        # Freshness check: if regularMarketPrice is from a newer trading day than the last daily bar, append it!
        reg_price = meta.get("regularMarketPrice")
        reg_ts = meta.get("regularMarketTime")
        if reg_price is not None and reg_ts is not None:
            last_bar_date = datetime.datetime.fromtimestamp(pairs[-1][0], BRT_TZ).date()
            reg_date = datetime.datetime.fromtimestamp(reg_ts, BRT_TZ).date()
            if reg_date > last_bar_date:
                pairs.append((reg_ts, float(reg_price)))
            elif reg_date == last_bar_date:
                pairs[-1] = (reg_ts, float(reg_price))

        last_ts, last_close = pairs[-1]
        prev_close = pairs[-2][1] if len(pairs) >= 2 else last_close
        five_d_close = pairs[-6][1] if len(pairs) >= 6 else pairs[0][1]

        chg_1d = ((last_close - prev_close) / prev_close * 100.0) if prev_close else 0.0
        chg_5d = ((last_close - five_d_close) / five_d_close * 100.0) if five_d_close else 0.0
        as_of = datetime.datetime.fromtimestamp(last_ts, BRT_TZ).strftime("%Y-%m-%d")
        flag = "HIGH MOVE" if abs(chg_1d) >= anomaly_thr else "Normal"

        series_5d = [
            {"label": datetime.datetime.fromtimestamp(ts, BRT_TZ).strftime("%d/%m"), "val": round(val, 2)}
            for ts, val in pairs[-5:]
        ]

        return {
            "symbol": symbol,
            "name": name,
            "unit": unit,
            "category": category,
            "last": round(last_close, 2),
            "chg_1d_pct": round(chg_1d, 2),
            "chg_5d_pct": round(chg_5d, 2),
            "flag": flag,
            "as_of": as_of,
            "series_5d": series_5d,
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] Yahoo Finance fetch failed for {symbol}: {e}")
        return {
            "symbol": symbol,
            "name": name,
            "unit": unit,
            "category": category,
            "last": None,
            "chg_1d_pct": 0.0,
            "chg_5d_pct": 0.0,
            "flag": "Unavailable",
            "as_of": "-",
            "series_5d": [],
            "status": "ERR",
        }


def fetch_bcb_series(code: int, name: str, unit: str) -> dict:
    url = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{code}/dados/ultimos/2?formato=json"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            rows = json.loads(resp.read().decode("utf-8"))
        latest = rows[-1]
        prev = rows[-2] if len(rows) >= 2 else latest
        val = float(latest["valor"].replace(",", "."))
        prev_val = float(prev["valor"].replace(",", "."))
        diff_pp = round(val - prev_val, 2)
        return {
            "symbol": f"BCB-{code}",
            "name": name,
            "unit": unit,
            "category": "Brazil Macro (BCB)",
            "last": round(val, 2),
            "chg_1d_pct": diff_pp,
            "chg_5d_pct": diff_pp,
            "flag": "Policy Shift" if abs(diff_pp) >= 0.25 else "Normal",
            "as_of": latest["data"],
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] BCB API failed for {name}: {e}")
        return {
            "symbol": f"BCB-{code}",
            "name": name,
            "unit": unit,
            "category": "Brazil Macro (BCB)",
            "last": None,
            "chg_1d_pct": 0.0,
            "chg_5d_pct": 0.0,
            "flag": "Unavailable",
            "as_of": "-",
            "status": "ERR",
        }


def collect_market_data(cfg: dict) -> list:
    print("[1/4] Fetching quantitative market & macro indicators...")
    thr = cfg.get("anomaly_threshold_pct", 1.5)
    metrics = []
    for t in cfg["yahoo_tickers"]:
        m = fetch_yahoo_ticker(t["symbol"], t["name"], t["unit"], t["category"], thr)
        metrics.append(m)
        if m["last"] is not None:
            print(f"      - {m['name']}: {m['last']} ({m['chg_1d_pct']:+.2f}% 1D) [{m['flag']}]")
    for b in cfg["bcb_series"]:
        m = fetch_bcb_series(b["code"], b["name"], b["unit"])
        metrics.append(m)
        if m["last"] is not None:
            print(f"      - {m['name']}: {m['last']}% (as of {m['as_of']})")
    return metrics


# =============================================================================
# LAYER 2: MULTI-SOURCE RSS INGESTION + DETERMINISTIC DEDUPLICATION
# =============================================================================
def strip_html(text: str) -> str:
    clean = re.sub(r"<[^>]+>", " ", text or "")
    clean = html.unescape(clean)
    return re.sub(r"\s+", " ", clean).strip()


def tokenize_title(title: str) -> set:
    nfkd = unicodedata.normalize("NFKD", title.lower())
    ascii_t = "".join(c for c in nfkd if not unicodedata.combining(c))
    words = re.findall(r"[a-z0-9]{3,}", ascii_t)
    stopwords = {
        "the", "and", "for", "with", "that", "from", "this", "are", "was", "will", "has", "have",
        "para", "com", "que", "dos", "das", "por", "uma", "sobre", "como", "mais", "apos", "entre",
        "says", "after", "amid", "into", "over", "new", "year", "market", "markets", "mercado",
    }
    return {w for w in words if w not in stopwords}


def jaccard_similarity(set_a: set, set_b: set) -> float:
    if not set_a or not set_b:
        return 0.0
    inter = len(set_a & set_b)
    union = len(set_a | set_b)
    return inter / union if union else 0.0


def extract_rss_image(item: ET.Element) -> str:
    """Extract thumbnail/cover image URL from RSS media tags, enclosures, or embedded HTML."""
    raw_xml = ET.tostring(item, encoding="unicode")
    # 1. Standard media:content / media:thumbnail / enclosure / img src
    matches = re.findall(
        r'(?:url|src)=["\'](https?://[^"\']+\.(?:jpg|jpeg|png|webp)[^"\']*)["\']',
        raw_xml,
        flags=re.IGNORECASE,
    )
    for url in matches:
        low = url.lower()
        if any(skip in low for skip in ("pixel", "avatar", "logo", "icon", "1x1", "gravatar")):
            continue
        return html.unescape(url)
    # 2. Check enclosure / media:content even without explicit file extension (e.g. CDN URLs)
    for elem in item.iter():
        tag = elem.tag.lower()
        if tag.endswith(("content", "thumbnail", "enclosure")):
            u = (elem.attrib.get("url") or "").strip()
            t = (elem.attrib.get("type") or "").lower()
            if u.startswith("http") and ("image" in t or "img" in u.lower() or "glbimg" in u.lower() or "codexcdn" in u.lower()):
                return html.unescape(u)
    return ""


def fetch_og_image(url: str) -> str:
    """Fast 3s lookup of og:image for High-Impact stories whose RSS feed omitted thumbnails (e.g. CNBC)."""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=3.5) as resp:
            chunk = resp.read(45000).decode("utf-8", errors="ignore")
        for pat in (
            r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\'](https?://[^"\']+)["\']',
            r'<meta[^>]+content=["\'](https?://[^"\']+)["\'][^>]+property=["\']og:image["\']',
            r'<meta[^>]+name=["\']twitter:image["\'][^>]+content=["\'](https?://[^"\']+)["\']',
        ):
            m = re.search(pat, chunk, flags=re.IGNORECASE)
            if m:
                return html.unescape(m.group(1).strip())
    except Exception:
        pass
    return ""


def collect_and_dedup_news(cfg: dict) -> tuple:
    print("[2/4] Fetching live RSS feeds & running deterministic deduplication...")
    raw_articles = []
    max_per_feed = cfg.get("max_items_per_feed", 25)
    for feed in cfg["rss_feeds"]:
        try:
            req = urllib.request.Request(feed["url"], headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=12) as resp:
                root = ET.fromstring(resp.read())
            items = root.findall(".//item")[:max_per_feed]
            count = 0
            for item in items:
                title = strip_html(item.findtext("title") or "")
                link = (item.findtext("link") or "").strip()
                desc = strip_html(item.findtext("description") or "")[:240]
                pub = (item.findtext("pubDate") or "").strip()
                img_url = extract_rss_image(item)
                if title and link:
                    raw_articles.append(
                        {
                            "source": feed["name"],
                            "region": feed["region"],
                            "title": title,
                            "snippet": desc,
                            "url": link,
                            "image_url": img_url,
                            "published": pub,
                        }
                    )
                    count += 1
            print(f"      - {feed['name']}: {count} raw headlines")
        except Exception as e:
            print(f"      - [WARN] {feed['name']} failed: {e}")

    raw_count = len(raw_articles)
    blocklist = [b.lower() for b in cfg.get("clickbait_blocklist", [])]

    # Step 2A: Clickbait / Sponsored filter
    clean_articles = []
    clickbait_removed = 0
    for art in raw_articles:
        combined = f"{art['title']} {art['snippet']}".lower()
        if any(b in combined for b in blocklist):
            clickbait_removed += 1
            continue
        clean_articles.append(art)

    # Step 2B: Near-duplicate removal via Jaccard similarity on title tokens
    sim_thr = cfg.get("dedup_similarity_threshold", 0.55)
    deduped = []
    seen_tokens = []
    seen_urls = set()
    dups_removed = 0

    for art in clean_articles:
        if art["url"] in seen_urls:
            dups_removed += 1
            continue
        toks = tokenize_title(art["title"])
        is_dup = any(jaccard_similarity(toks, prev_t) >= sim_thr for prev_t in seen_tokens)
        if is_dup:
            dups_removed += 1
            continue
        seen_urls.add(art["url"])
        seen_tokens.append(toks)
        art["id"] = len(deduped) + 1
        deduped.append(art)

    # Balance sources when capping for LLM prompt (round-robin across sources)
    max_n = cfg.get("max_articles_to_triage", 45)
    if len(deduped) > max_n:
        by_src = defaultdict(list)
        for a in deduped:
            by_src[a["source"]].append(a)
        balanced = []
        idx = 0
        src_names = list(by_src.keys())
        while len(balanced) < max_n:
            added_any = False
            for s in src_names:
                if idx < len(by_src[s]) and len(balanced) < max_n:
                    balanced.append(by_src[s][idx])
                    added_any = True
            if not added_any:
                break
            idx += 1
        deduped = balanced
        for i, a in enumerate(deduped, start=1):
            a["id"] = i

    funnel = {
        "raw_count": raw_count,
        "clickbait_removed": clickbait_removed,
        "dups_removed": dups_removed,
        "after_dedup": len(deduped),
    }
    print(f"      Funnel: {raw_count} raw -> {clickbait_removed} clickbait dropped -> {dups_removed} duplicates merged -> {len(deduped)} unique for AI triage")
    return deduped, funnel


# =============================================================================
# LAYER 3: STRUCTURED GEMINI AI TRIAGE & SYNTHESIS (ANTI-HALLUCINATION)
# =============================================================================
def offline_fallback_triage(articles: list, market_data: list, mode_name: str) -> dict:
    """Transparent deterministic fallback when GEMINI_API_KEY is not yet configured."""
    high_kw = [
        "fed", "selic", "ipca", "inflation", "inflacao", "juros", "rates", "central bank", "banco central",
        "dollar", "dolar", "oil", "petroleo", "brent", "tariff", "tarifa", "gdp", "pib", "earnings",
        "lucro", "balanco", "guidance", "price", "preco", "margin", "margem", "recession", "treasury",
        "payroll", "cpi", "copom", "fiscal", "ibovespa", "s&p 500", "nasdaq", "opec", "imposto",
    ]
    cat_rules = [
        ("Inflation & Pricing", ["inflation", "inflacao", "ipca", "cpi", "price", "preco", "tariff", "tarifa", "margin", "margem", "consumer", "consumo", "retail", "varejo"]),
        ("Macro & Rates", ["fed", "selic", "juros", "rates", "copom", "central bank", "banco central", "gdp", "pib", "fiscal", "treasury", "payroll", "economy", "economia"]),
        ("FX & Commodities", ["dollar", "dolar", "fx", "cambio", "oil", "petroleo", "brent", "gold", "ouro", "commodity", "opec", "iron", "minerio"]),
        ("Equities & Earnings", ["earnings", "balanco", "lucro", "stock", "acoes", "ibovespa", "ipo", "dividend", "dividendo", "guidance", "revenue", "receita"]),
    ]

    classified = []
    for a in articles:
        norm = unicodedata.normalize("NFKD", f"{a['title']} {a['snippet']}".lower())
        norm = "".join(c for c in norm if not unicodedata.combining(c))

        cat = "Global Markets"
        for c_name, kws in cat_rules:
            if any(k in norm for k in kws):
                cat = c_name
                break

        hits = sum(1 for k in high_kw if k in norm)
        if hits >= 2:
            score, tier = 5 if hits >= 3 else 4, "High Impact"
        elif hits == 1:
            score, tier = 3, "Monitor"
        else:
            score, tier = 1, "Noise"

        neg_w = ["fall", "drop", "queda", "cai", "risco", "risk", "crash", "deficit", "cut", "recession", "loss", "prejuizo", "alta da inflacao"]
        pos_w = ["rise", "rally", "sobe", "alta", "gain", "growth", "crescimento", "beat", "record", "recorde", "lucro"]
        neg_hits = sum(1 for w in neg_w if w in norm)
        pos_hits = sum(1 for w in pos_w if w in norm)
        sent = "Bearish" if neg_hits > pos_hits else ("Bullish" if pos_hits > neg_hits else "Neutral")

        classified.append(
            {
                "id": a["id"],
                "category": cat,
                "impact_score": score,
                "tier": tier,
                "sentiment": sent,
                "why_it_matters": f"Matched {hits} macro/market signal indicator(s) under {cat} (offline fallback mode; add GEMINI_API_KEY in .env for full AI synthesis).",
            }
        )

    # Build verified-number executive summary
    m_map = {m["symbol"]: m for m in market_data if m["last"] is not None}
    usd = m_map.get("USDBRL=X")
    ibov = m_map.get("^BVSP")
    sp = m_map.get("^GSPC")
    brent = m_map.get("BZ=F")
    selic = m_map.get("BCB-432")

    parts = [f"Session Mode: {mode_name}."]
    if usd and ibov:
        parts.append(f"Brazil benchmarks closed with USD/BRL at R$ {usd['last']:.2f} ({usd['chg_1d_pct']:+.2f}% 1D) and Ibovespa at {ibov['last']:,.0f} pts ({ibov['chg_1d_pct']:+.2f}% 1D).")
    if sp and brent:
        parts.append(f"Globally, S&P 500 stood at {sp['last']:,.2f} ({sp['chg_1d_pct']:+.2f}% 1D) while Brent crude traded at US$ {brent['last']:.2f} ({brent['chg_1d_pct']:+.2f}% 1D).")

    pricing_lens = "Pricing & Cost Lens: "
    if usd and brent and selic:
        pricing_lens += (
            f"With USD/BRL at R$ {usd['last']:.2f}, Brent at US$ {brent['last']:.2f}, and Selic at {selic['last']:.2f}%, "
            "monitor FX pass-through on imported inputs, freight/energy cost pressure, and consumer financing sensitivity."
        )
    else:
        pricing_lens += "Track FX, energy, and interest rate shifts closely to anticipate cost pass-through and demand elasticity."

    return {
        "ai_engine": "Offline Fallback (Add GEMINI_API_KEY in .env)",
        "executive_brief": " ".join(parts),
        "pricing_cost_lens": pricing_lens,
        "articles": classified,
    }


def discover_latest_gemini_models(api_key: str, preferred: str = "auto") -> list:
    """
    Dynamically queries Gemini's ListModels API so the pipeline NEVER breaks
    when Google deprecates an older model version.
    Ranks newest available Flash models (supporting generateContent) first.
    """
    candidates = []
    if preferred and preferred.lower() != "auto":
        candidates.append(preferred)

    list_url = f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}&pageSize=100"
    try:
        req = urllib.request.Request(list_url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        excluded_tokens = (
            "embedding", "imagen", "veo", "aqa", "tts", "audio", "live",
            "robotics", "computer-use", "vision", "learnlm", "gemma", "bis", "deep-research"
        )
        scored = []
        for m in data.get("models", []):
            methods = m.get("supportedGenerationMethods", [])
            if "generateContent" not in methods:
                continue
            raw_name = m.get("name", "")
            model_id = raw_name.replace("models/", "").strip()
            low = model_id.lower()
            if not low.startswith("gemini-"):
                continue
            if any(tok in low for tok in excluded_tokens):
                continue

            # Parse version number (e.g. gemini-3.1-flash -> (3, 1), gemini-2.5-flash -> (2, 5))
            ver_match = re.search(r"gemini-(\d+)(?:\.(\d+))?", low)
            major = int(ver_match.group(1)) if ver_match else 0
            minor = int(ver_match.group(2)) if (ver_match and ver_match.group(2)) else 0

            # Priority: flash-latest / flash > flash-lite > pro; stable > preview/exp
            is_latest_alias = 1 if "flash-latest" in low else 0
            is_flash = 2 if ("flash" in low and "lite" not in low) else (1 if "flash-lite" in low else 0)
            is_stable = 1 if not any(t in low for t in ("preview", "exp", "experimental", "001")) else 0
            # Penalize date-pinned snapshots slightly vs floating alias of same version
            is_floating = 1 if not re.search(r"-\d{2}-\d{2}|-\d{4}", low) else 0

            rank = (is_latest_alias, is_flash, major, minor, is_stable, is_floating)
            scored.append((rank, model_id))

        scored.sort(key=lambda x: x[0], reverse=True)
        for _, mid in scored:
            if mid not in candidates:
                candidates.append(mid)
    except Exception as e:
        print(f"      [WARN] Could not query ListModels API ({e}); using floating fallback aliases.")

    # Safe floating fallback aliases if ListModels call fails
    for fb in ("gemini-flash-latest", "gemini-2.5-flash", "gemini-2.0-flash"):
        if fb not in candidates:
            candidates.append(fb)

    return candidates[:5]


def run_gemini_triage(articles: list, market_data: list, cfg: dict, mode_name: str) -> dict:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        print("[3/4] GEMINI_API_KEY not found in .env -> running transparent Offline Fallback scorer.")
        return offline_fallback_triage(articles, market_data, mode_name)

    preferred = cfg.get("gemini_model", "auto")
    candidate_models = discover_latest_gemini_models(api_key, preferred)
    print(f"[3/4] Auto-discovered latest Gemini candidates: {', '.join(candidate_models[:3])}")

    verified_snapshot = [
        {
            "name": m["name"],
            "last": m["last"],
            "unit": m["unit"],
            "chg_1d_pct": m["chg_1d_pct"],
            "chg_5d_pct": m["chg_5d_pct"],
            "flag": m["flag"],
            "as_of": m["as_of"],
        }
        for m in market_data
        if m["last"] is not None
    ]

    compact_articles = [
        {"id": a["id"], "source": a["source"], "region": a["region"], "title": a["title"], "snippet": a["snippet"][:160]}
        for a in articles
    ]

    prompt = (
        "You are a senior financial markets & pricing macro analyst preparing an insightful 5-10 minute executive market briefing in English.\n"
        f"Current session mode: {mode_name}.\n\n"
        "CRITICAL ANTI-HALLUCINATION RULES:\n"
        "1. NEVER invent, alter, or recalculate market numbers. Use ONLY the verified quantitative snapshot below.\n"
        "2. Classify EVERY article id provided into EXACTLY ONE category from:\n"
        f"   {json.dumps(cfg['controlled_categories'])}\n"
        "3. Signal vs. Noise rubric: select the top 8-12 most relevant, market-moving stories across Brazil and Global markets as tier='High Impact' (impact_score 4 or 5). Mark secondary relevant stories as 'Monitor' (score 3) and clickbait/minor fluff as 'Noise' (score 1-2).\n\n"
        "Return ONLY valid JSON with this exact schema:\n"
        "{\n"
        '  "executive_brief": "4-5 crisp sentences summarizing today\'s Brazil and Global market setup using ONLY verified numbers + top macro themes.",\n'
        '  "pricing_cost_lens": "2-3 sharp sentences connecting today\'s FX, oil, inflation, or interest-rate moves to business costs, margins, and consumer pricing power.",\n'
        '  "articles": [\n'
        '    {"id": 1, "category": "...", "impact_score": 1-5, "tier": "High Impact|Monitor|Noise", "sentiment": "Bullish|Bearish|Neutral", "why_it_matters": "For High Impact: 2-3 clear sentences in English explaining what happened and why it matters for markets/macro/pricing. For Monitor/Noise: 1 concise sentence."}\n'
        "  ]\n"
        "}\n\n"
        f"Verified Quantitative Snapshot:\n{json.dumps(verified_snapshot, ensure_ascii=False)}\n\n"
        f"Deduplicated Headlines to Triage:\n{json.dumps(compact_articles, ensure_ascii=False)}"
    )

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }
    payload_bytes = json.dumps(payload).encode("utf-8")

    last_error = None
    for model in candidate_models:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
        try:
            print(f"      Trying Gemini model: {model} ...")
            req = urllib.request.Request(
                url,
                data=payload_bytes,
                headers={"Content-Type": "application/json"},
            )
            with urllib.request.urlopen(req, timeout=60) as resp:
                raw = json.loads(resp.read().decode("utf-8"))
            text = raw["candidates"][0]["content"]["parts"][0]["text"]
            text = re.sub(r"^```json\s*|\s*```$", "", text.strip(), flags=re.IGNORECASE)
            parsed = json.loads(text)
            parsed["ai_engine"] = f"Gemini ({model})"
            print(f"      Gemini structured triage succeeded using {model}!")
            return parsed
        except Exception as e:
            last_error = e
            print(f"      [WARN] Model '{model}' failed ({e}) -> trying next latest candidate...")

    print(f"      [WARN] All Gemini candidates failed ({last_error}) -> falling back gracefully to Offline Scorer.")
    return offline_fallback_triage(articles, market_data, mode_name)


def merge_triage_results(articles: list, triage: dict, valid_categories: list) -> list:
    """Re-bind AI classifications back to verified Python articles (prevents hallucinated URLs/titles)."""
    by_id = {int(item["id"]): item for item in triage.get("articles", []) if "id" in item}
    valid_cat_set = set(valid_categories)
    merged = []

    for a in articles:
        ai = by_id.get(a["id"], {})
        cat = ai.get("category", "Global Markets")
        if cat not in valid_cat_set:
            cat = "Global Markets"
        tier = ai.get("tier", "Noise")
        if tier not in ("High Impact", "Monitor", "Noise"):
            tier = "Noise"
        score = ai.get("impact_score", 2)
        try:
            score = max(1, min(5, int(score)))
        except (ValueError, TypeError):
            score = 2
        sent = ai.get("sentiment", "Neutral")
        if sent not in ("Bullish", "Bearish", "Neutral"):
            sent = "Neutral"

        merged.append(
            {
                "id": a["id"],
                "source": a["source"],
                "region": a["region"],
                "title": a["title"],
                "url": a["url"],
                "image_url": a.get("image_url", ""),
                "published": a["published"],
                "category": cat,
                "impact_score": score,
                "tier": tier,
                "sentiment": sent,
                "why_it_matters": ai.get("why_it_matters", "Routine market headline."),
            }
        )

    merged.sort(key=lambda x: (-x["impact_score"], x["tier"] != "High Impact", x["source"]))

    # Enrich High-Impact stories missing an RSS thumbnail with fast og:image lookup
    for art in merged:
        if art["tier"] == "High Impact" and not art["image_url"]:
            art["image_url"] = fetch_og_image(art["url"])

    return merged


# =============================================================================
# LAYER 4A: EXECUTIVE HTML BRIEFING (GOOGLE-STYLE 5D CHARTS + EDITORIAL PHOTOS)
# =============================================================================
def render_sparkline_svg(series_5d: list, chg_5d_pct: float, grad_id: str) -> str:
    """Renders a Google Finance-style 5-day SVG area chart with dashed baseline & tooltips."""
    if not series_5d or len(series_5d) < 2:
        return ""

    vals = [p["val"] for p in series_5d]
    vmin, vmax = min(vals), max(vals)
    span = (vmax - vmin) if (vmax - vmin) > 0 else 1.0

    w, h = 220, 62
    pad_x, pad_top, pad_bot = 6, 8, 8
    plot_w = w - 2 * pad_x
    plot_h = h - pad_top - pad_bot

    is_up = chg_5d_pct >= 0
    stroke = "#16a34a" if is_up else "#dc2626"
    fill_top = "#22c55e" if is_up else "#ef4444"

    coords = []
    n = len(series_5d)
    for idx, p in enumerate(series_5d):
        x = pad_x + (idx / (n - 1)) * plot_w
        y = pad_top + (1.0 - (p["val"] - vmin) / span) * plot_h
        coords.append((round(x, 1), round(y, 1), p["label"], p["val"]))

    line_pts = " ".join(f"{x},{y}" for x, y, _, _ in coords)
    area_pts = f"{coords[0][0]},{h - pad_bot} " + line_pts + f" {coords[-1][0]},{h - pad_bot}"
    base_y = coords[0][1]
    end_x, end_y = coords[-1][0], coords[-1][1]

    dots_svg = []
    for i, (x, y, lbl, val) in enumerate(coords):
        r = 3.4 if i == n - 1 else 2.2
        op = "1" if i == n - 1 else "0.75"
        dots_svg.append(
            f'<circle cx="{x}" cy="{y}" r="{r}" fill="{stroke}" opacity="{op}">'
            f'<title>{lbl}: {val:,.2f}</title></circle>'
        )

    first_lbl, last_lbl = series_5d[0]["label"], series_5d[-1]["label"]
    return f"""
    <div class="spark-wrap">
      <svg viewBox="0 0 {w} {h}" class="spark-svg" preserveAspectRatio="none" aria-label="5-day price trend">
        <defs>
          <linearGradient id="{grad_id}" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stop-color="{fill_top}" stop-opacity="0.28"/>
            <stop offset="100%" stop-color="{fill_top}" stop-opacity="0.02"/>
          </linearGradient>
        </defs>
        <line x1="{pad_x}" y1="{base_y}" x2="{w - pad_x}" y2="{base_y}" stroke="#94a3b8" stroke-width="1" stroke-dasharray="3,3" opacity="0.65"/>
        <polygon points="{area_pts}" fill="url(#{grad_id})"/>
        <polyline points="{line_pts}" fill="none" stroke="{stroke}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>
        {''.join(dots_svg)}
        <circle cx="{end_x}" cy="{end_y}" r="6" fill="{stroke}" opacity="0.18"/>
      </svg>
      <div class="spark-axis"><span>{first_lbl}</span><span>5D Trend ({chg_5d_pct:+.2f}%)</span><span>{last_lbl}</span></div>
    </div>
    """


def build_html_brief(run_record: dict, market_data: list, articles: list, mode_desc: str):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    os.makedirs(DOCS_DIR, exist_ok=True)

    high_impact = [a for a in articles if a["tier"] == "High Impact"]
    monitor = [a for a in articles if a["tier"] == "Monitor"][:12]

    # Source quality stats for this run
    src_stats = defaultdict(lambda: {"total": 0, "high": 0, "noise": 0})
    for a in articles:
        src_stats[a["source"]]["total"] += 1
        if a["tier"] == "High Impact":
            src_stats[a["source"]]["high"] += 1
        elif a["tier"] == "Noise":
            src_stats[a["source"]]["noise"] += 1

    kpi_html = []
    for idx_m, m in enumerate(market_data):
        if m["last"] is None:
            continue
        chg = m["chg_1d_pct"]
        if m["symbol"].startswith("BCB-"):
            val_str = f"{m['last']:.2f}%"
            sub_str = f"Official BCB &bull; {m['as_of']} ({m['unit']})"
            chg_cls = "neutral"
            chart_html = f'<div class="macro-tag">Banco Central do Brasil (Official SGS)</div>'
        else:
            val_str = f"{m['unit']} {m['last']:,.2f}" if m["unit"] in ("R$", "US$") else f"{m['last']:,.0f}"
            arrow = "▲" if chg > 0 else ("▼" if chg < 0 else "•")
            sub_str = f"{arrow} {chg:+.2f}% 1D &nbsp;&bull;&nbsp; Close {m['as_of']}"
            chg_cls = "pos" if chg > 0 else ("neg" if chg < 0 else "neutral")
            chart_html = render_sparkline_svg(m.get("series_5d", []), m.get("chg_5d_pct", 0.0), f"grad_{idx_m}")

        anom_badge = '<span class="badge-anom">HIGH MOVE</span>' if m["flag"] == "HIGH MOVE" else ""
        kpi_html.append(
            f"""
            <div class="kpi-card">
              <div class="kpi-top"><span class="kpi-name">{html.escape(m['name'])}</span>{anom_badge}</div>
              <div class="kpi-val">{val_str}</div>
              <div class="kpi-sub {chg_cls}">{sub_str}</div>
              {chart_html}
            </div>
            """
        )

    def render_story(a):
        sent_cls = a["sentiment"].lower()
        img_url = a.get("image_url", "").strip()
        if img_url:
            thumb_html = (
                f'<a class="story-thumb-link" href="{html.escape(a["url"])}" target="_blank" rel="noopener">'
                f'<img class="story-thumb" src="{html.escape(img_url)}" alt="{html.escape(a["source"])}" loading="lazy" '
                f'onerror="this.parentElement.innerHTML=\'<div class=thumb-fallback>{html.escape(a["source"])}</div>\';">'
                f'</a>'
            )
        else:
            thumb_html = (
                f'<a class="story-thumb-link" href="{html.escape(a["url"])}" target="_blank" rel="noopener">'
                f'<div class="thumb-fallback">{html.escape(a["source"])}</div>'
                f'</a>'
            )

        return f"""
        <div class="story-card">
          {thumb_html}
          <div class="story-body">
            <div class="story-meta">
              <span class="pill-cat">{html.escape(a['category'])}</span>
              <span class="pill-src">{html.escape(a['source'])}</span>
              <span class="pill-sent {sent_cls}">{html.escape(a['sentiment'])}</span>
              <span class="pill-score">Impact {a['impact_score']}/5</span>
            </div>
            <a class="story-title" href="{html.escape(a['url'])}" target="_blank" rel="noopener">{html.escape(a['title'])}</a>
            <p class="story-why">{html.escape(a['why_it_matters'])}</p>
            <div class="story-actions">
              <a class="read-btn" href="{html.escape(a['url'])}" target="_blank" rel="noopener">Read full article on {html.escape(a['source'])} &#8599;</a>
            </div>
          </div>
        </div>
        """

    high_html = "\n".join(render_story(a) for a in high_impact) or "<p class='muted'>No high-impact alerts detected in this cycle.</p>"
    mon_html = "\n".join(
        f"<li><span class='pill-cat sm'>{html.escape(a['category'])}</span> "
        f"<a href='{html.escape(a['url'])}' target='_blank' rel='noopener'>{html.escape(a['title'])}</a> "
        f"<a class='mini-link' href='{html.escape(a['url'])}' target='_blank' rel='noopener'>[{html.escape(a['source'])} &#8599;]</a></li>"
        for a in monitor
    )

    src_rows = []
    for s, st in sorted(src_stats.items(), key=lambda x: -(x[1]["high"] / max(x[1]["total"], 1))):
        sig_rate = st["high"] / max(st["total"], 1) * 100
        src_rows.append(
            f"<tr><td><strong>{html.escape(s)}</strong></td><td>{st['total']}</td>"
            f"<td>{st['high']}</td><td>{st['noise']}</td><td><strong>{sig_rate:.1f}%</strong></td></tr>"
        )

    page = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Market Brief">
<meta name="theme-color" content="#0f2540">
<title>Market & Macro Intelligence — {run_record['run_date']}</title>
<style>
  :root {{
    --navy: #0f2540; --blue: #2563eb; --bg: #f4f6f9; --card: #ffffff;
    --text: #1e293b; --muted: #64748b; --border: #e2e8f0;
    --green: #15803d; --green-bg: #dcfce7; --red: #b91c1c; --red-bg: #fee2e2;
    --amber: #b45309; --amber-bg: #fef3c7;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); line-height: 1.5; }}
  .container {{ max-width: 1080px; margin: 24px auto; padding: 0 20px 48px; }}
  .header {{ background: linear-gradient(135deg, #0f2540, #1e3a5f); color: #fff; padding: 26px 30px; border-radius: 14px; box-shadow: 0 6px 20px rgba(15,37,64,0.15); }}
  .header-top {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }}
  .header h1 {{ margin: 0; font-size: 22px; letter-spacing: -0.3px; }}
  .mode-pill {{ background: rgba(255,255,255,0.15); border: 1px solid rgba(255,255,255,0.28); padding: 5px 12px; border-radius: 999px; font-size: 12px; font-weight: 600; }}
  .header-sub {{ margin: 8px 0 0; font-size: 13px; color: #cbd5e1; }}
  .funnel-bar {{ display: flex; gap: 14px; flex-wrap: wrap; margin-top: 16px; padding-top: 14px; border-top: 1px solid rgba(255,255,255,0.15); font-size: 12.5px; color: #e2e8f0; }}
  .funnel-chip {{ background: rgba(255,255,255,0.1); padding: 4px 10px; border-radius: 6px; }}
  .funnel-chip strong {{ color: #7dd3fc; }}

  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(205px, 1fr)); gap: 14px; margin: 18px 0; }}
  .kpi-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px 16px; box-shadow: 0 2px 6px rgba(15,37,64,0.05); display: flex; flex-direction: column; }}
  .kpi-top {{ display: flex; justify-content: space-between; align-items: center; gap: 6px; }}
  .kpi-name {{ font-size: 11.5px; font-weight: 700; text-transform: uppercase; color: var(--muted); letter-spacing: 0.4px; }}
  .kpi-val {{ font-size: 22px; font-weight: 700; color: var(--navy); margin: 4px 0 2px; }}
  .kpi-sub {{ font-size: 11.5px; font-weight: 600; margin-bottom: 6px; }}
  .pos {{ color: var(--green); }} .neg {{ color: var(--red); }} .neutral {{ color: var(--muted); }}
  .badge-anom {{ background: var(--red-bg); color: var(--red); font-size: 9.5px; font-weight: 800; padding: 2px 6px; border-radius: 4px; }}
  .spark-wrap {{ margin-top: auto; padding-top: 4px; }}
  .spark-svg {{ width: 100%; height: 58px; display: block; overflow: visible; }}
  .spark-axis {{ display: flex; justify-content: space-between; font-size: 10px; color: var(--muted); margin-top: 2px; font-weight: 600; }}
  .macro-tag {{ margin-top: auto; padding: 8px 10px; background: #f8fafc; border-radius: 8px; font-size: 11px; color: var(--muted); font-weight: 600; text-align: center; }}

  .brief-grid {{ display: grid; grid-template-columns: 1.45fr 1fr; gap: 16px; margin-bottom: 22px; }}
  @media (max-width: 780px) {{ .brief-grid {{ grid-template-columns: 1fr; }} }}
  .panel {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }}
  .panel h2 {{ margin: 0 0 10px; font-size: 15px; color: var(--navy); text-transform: uppercase; letter-spacing: 0.4px; }}
  .pricing-panel {{ background: #f0fdf4; border-color: #bbf7d0; }}
  .pricing-panel h2 {{ color: #166534; }}

  .section-title {{ font-size: 16px; font-weight: 700; color: var(--navy); margin: 24px 0 12px; display: flex; align-items: center; gap: 8px; }}
  .story-card {{ background: var(--card); border: 1px solid var(--border); border-left: 4px solid var(--navy); border-radius: 12px; padding: 14px; margin-bottom: 14px; display: flex; gap: 16px; align-items: stretch; box-shadow: 0 2px 6px rgba(15,37,64,0.04); }}
  .story-thumb-link {{ flex: 0 0 210px; display: block; border-radius: 8px; overflow: hidden; background: #0f2540; text-decoration: none; }}
  .story-thumb {{ width: 100%; height: 100%; min-height: 132px; max-height: 165px; object-fit: cover; display: block; }}
  .thumb-fallback {{ width: 100%; height: 100%; min-height: 132px; background: linear-gradient(135deg, #0f2540, #2563eb); color: #fff; font-weight: 700; font-size: 13px; display: flex; align-items: center; justify-content: center; text-align: center; padding: 12px; }}
  .story-body {{ flex: 1; min-width: 0; display: flex; flex-direction: column; }}
  @media (max-width: 680px) {{
    .story-card {{ flex-direction: column; padding: 12px; gap: 12px; }}
    .story-thumb-link {{ flex: none; width: 100%; }}
    .story-thumb, .thumb-fallback {{ height: 180px; max-height: 180px; }}
  }}
  .story-meta {{ display: flex; gap: 8px; flex-wrap: wrap; align-items: center; margin-bottom: 6px; font-size: 11px; }}
  .pill-cat {{ background: #eff6ff; color: #1d4ed8; font-weight: 700; padding: 2px 8px; border-radius: 999px; }}
  .pill-cat.sm {{ font-size: 10.5px; padding: 1px 6px; }}
  .pill-src {{ background: #f1f5f9; color: #475569; font-weight: 600; padding: 2px 8px; border-radius: 999px; }}
  .pill-score {{ margin-left: auto; background: #0f2540; color: #fff; font-weight: 700; padding: 2px 8px; border-radius: 999px; }}
  .pill-sent {{ font-weight: 700; padding: 2px 8px; border-radius: 999px; }}
  .pill-sent.bullish {{ background: var(--green-bg); color: var(--green); }}
  .pill-sent.bearish {{ background: var(--red-bg); color: var(--red); }}
  .pill-sent.neutral {{ background: #f1f5f9; color: #475569; }}
  .story-title {{ display: block; font-size: 16px; font-weight: 700; color: var(--navy); text-decoration: none; margin-bottom: 6px; }}
  .story-title:hover {{ color: var(--blue); text-decoration: underline; }}
  .story-why {{ margin: 0 0 12px; font-size: 14px; color: #334155; }}
  .story-actions {{ display: flex; align-items: center; justify-content: flex-start; }}
  .read-btn {{ display: inline-block; background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; font-size: 12.5px; font-weight: 700; padding: 6px 12px; border-radius: 8px; text-decoration: none; transition: background 0.15s; }}
  .read-btn:hover {{ background: #dbeafe; }}
  .mini-link {{ color: var(--blue); font-size: 11.5px; font-weight: 600; text-decoration: none; margin-left: 4px; }}
  .mini-link:hover {{ text-decoration: underline; }}

  .bottom-grid {{ display: grid; grid-template-columns: 1.3fr 1fr; gap: 16px; margin-top: 22px; }}
  @media (max-width: 780px) {{ .bottom-grid {{ grid-template-columns: 1fr; }} }}
  ul.monitor-list {{ margin: 0; padding-left: 18px; font-size: 13px; }}
  ul.monitor-list li {{ margin-bottom: 8px; }}
  ul.monitor-list a {{ color: var(--navy); text-decoration: none; font-weight: 600; }}
  ul.monitor-list a:hover {{ text-decoration: underline; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  th, td {{ padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; }}
  th {{ background: #f8fafc; color: var(--muted); font-weight: 700; text-transform: uppercase; font-size: 11px; }}
  .muted {{ color: var(--muted); font-size: 12px; }}
  .footer {{ text-align: center; margin-top: 28px; font-size: 12px; color: var(--muted); }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div class="header-top">
      <h1>Daily Market &amp; Macro Intelligence</h1>
      <span class="mode-pill">{html.escape(run_record['mode'])} &bull; {run_record['run_timestamp']}</span>
    </div>
    <p class="header-sub">{html.escape(mode_desc)} &nbsp;|&nbsp; Engine: <strong>{html.escape(run_record['ai_engine'])}</strong></p>
    <div class="funnel-bar">
      <div class="funnel-chip">Raw Headlines: <strong>{run_record['raw_articles']}</strong></div>
      <div class="funnel-chip">After Dedup &amp; Filter: <strong>{run_record['after_dedup']}</strong></div>
      <div class="funnel-chip">High-Impact Signals: <strong>{run_record['high_impact']}</strong></div>
      <div class="funnel-chip">Noise Reduction: <strong>{run_record['noise_reduction_pct']:.1f}%</strong></div>
    </div>
  </div>

  <div class="kpi-grid">
    {''.join(kpi_html)}
  </div>

  <div class="brief-grid">
    <div class="panel">
      <h2>Executive Market Takeaway (Verified Data Only)</h2>
      <p style="margin:0; font-size:14px;">{html.escape(run_record['executive_brief'])}</p>
    </div>
    <div class="panel pricing-panel">
      <h2>Pricing &amp; Cost Lens</h2>
      <p style="margin:0; font-size:14px;">{html.escape(run_record['pricing_cost_lens'])}</p>
    </div>
  </div>

  <div class="section-title">Top High-Impact Stories ({len(high_impact)})</div>
  {high_html}

  <div class="bottom-grid">
    <div class="panel">
      <h2>Secondary Watchlist (Monitor Tier)</h2>
      <ul class="monitor-list">{mon_html or '<li class="muted">No secondary monitor items.</li>'}</ul>
    </div>
    <div class="panel">
      <h2>Source Signal-to-Noise Quality</h2>
      <table>
        <thead><tr><th>Source</th><th>Triaged</th><th>High</th><th>Noise</th><th>Signal %</th></tr></thead>
        <tbody>{''.join(src_rows)}</tbody>
      </table>
    </div>
  </div>

  <div class="footer">
    Deterministic Quant Layer (Yahoo Finance + Banco Central SGS) + 7 Deduplicated RSS Feeds + Structured Gemini AI Triage &bull; Zero AI Math<br>
    <a href="Market_Intelligence_Log.xlsx" style="color:#2563eb; font-weight:600; text-decoration:none;">Download Persistent Excel Analytics Tracker (.xlsx)</a>
  </div>
</div>
</body>
</html>
"""
    with open(HTML_LATEST, "w", encoding="utf-8") as f:
        f.write(page)
    with open(DOCS_INDEX, "w", encoding="utf-8") as f:
        f.write(page)
    arch_file = os.path.join(ARCHIVE_DIR, f"Brief_{run_record['run_date']}.html")
    with open(arch_file, "w", encoding="utf-8") as f:
        f.write(page)


# =============================================================================
# LAYER 4B: PERSISTENT EXCEL ANALYTICAL TRACKER (100% DYNAMIC FORMULAS)
# =============================================================================
def style_hdr(ws, row, c1, c2, bg=NAVY, height=26):
    fill = PatternFill("solid", fgColor=bg)
    font = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = thin_border


def build_excel_tracker(history: dict, latest_market: list, cfg: dict):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb = openpyxl.Workbook()

    ws_dash = wb.active
    ws_dash.title = "1_Analytics_Dashboard"
    ws_runs = wb.create_sheet("2_Daily_Run_Log")
    ws_audit = wb.create_sheet("3_Article_Audit_Log")
    ws_mkt = wb.create_sheet("4_Market_Snapshot")

    ws_dash.sheet_properties.tabColor = NAVY
    ws_runs.sheet_properties.tabColor = ACCENT_BLUE
    ws_audit.sheet_properties.tabColor = "166534"
    ws_mkt.sheet_properties.tabColor = MUTED_TXT

    runs = history.get("runs", [])
    all_articles = history.get("articles", [])

    # -------------------------------------------------------------------------
    # TAB 2: 2_Daily_Run_Log
    # -------------------------------------------------------------------------
    run_headers = [
        "Run Date", "Session Mode", "USD/BRL", "Ibovespa", "S&P 500", "Brent (US$)", "Selic (%)",
        "Raw Headlines", "After Dedup", "High Impact", "Noise Reduction %", "AI Engine",
    ]
    for c, h in enumerate(run_headers, start=1):
        ws_runs.cell(1, c, h)
    style_hdr(ws_runs, 1, 1, len(run_headers), bg=NAVY, height=28)

    for idx, r in enumerate(runs, start=2):
        ws_runs.cell(idx, 1, r["run_date"])
        ws_runs.cell(idx, 2, r["mode"])
        ws_runs.cell(idx, 3, r.get("usd_brl")).number_format = '"R$ "#,##0.00'
        ws_runs.cell(idx, 4, r.get("ibov")).number_format = "#,##0"
        ws_runs.cell(idx, 5, r.get("sp500")).number_format = "#,##0.00"
        ws_runs.cell(idx, 6, r.get("brent")).number_format = '"US$ "#,##0.00'
        ws_runs.cell(idx, 7, (r.get("selic") / 100.0) if r.get("selic") is not None else None).number_format = "0.00%"
        ws_runs.cell(idx, 8, r["raw_articles"]).number_format = "#,##0"
        ws_runs.cell(idx, 9, r["after_dedup"]).number_format = "#,##0"
        ws_runs.cell(idx, 10, r["high_impact"]).number_format = "#,##0"
        ws_runs.cell(idx, 11, f"=IFERROR(1-(J{idx}/H{idx}),0)").number_format = "0.0%"
        ws_runs.cell(idx, 12, r["ai_engine"])
        for c in range(1, 13):
            ws_runs.cell(idx, c).font = Font(name=FONT_FAMILY, size=10)
            ws_runs.cell(idx, c).border = thin_border
            if c in (1, 8, 9, 10, 11):
                ws_runs.cell(idx, c).alignment = Alignment(horizontal="center")

    last_run_row = max(len(runs) + 1, 2)
    ws_runs.freeze_panes = "A2"
    ws_runs.auto_filter.ref = f"A1:L{last_run_row}"
    for i, w in enumerate([13, 25, 12, 13, 12, 13, 11, 14, 13, 13, 17, 26], start=1):
        ws_runs.column_dimensions[get_column_letter(i)].width = w

    # -------------------------------------------------------------------------
    # TAB 3: 3_Article_Audit_Log
    # -------------------------------------------------------------------------
    aud_headers = [
        "Run Date", "Source", "Region", "Category", "Impact Score", "Tier", "Sentiment", "Headline", "Why It Matters", "Verified URL"
    ]
    for c, h in enumerate(aud_headers, start=1):
        ws_audit.cell(1, c, h)
    style_hdr(ws_audit, 1, 1, len(aud_headers), bg="166534", height=28)

    for idx, a in enumerate(all_articles, start=2):
        ws_audit.cell(idx, 1, a["run_date"])
        ws_audit.cell(idx, 2, a["source"])
        ws_audit.cell(idx, 3, a["region"])
        ws_audit.cell(idx, 4, a["category"])
        ws_audit.cell(idx, 5, a["impact_score"])
        ws_audit.cell(idx, 6, a["tier"])
        ws_audit.cell(idx, 7, a["sentiment"])
        ws_audit.cell(idx, 8, a["title"])
        ws_audit.cell(idx, 9, a["why_it_matters"])
        ws_audit.cell(idx, 10, a["url"])
        for c in range(1, 11):
            ws_audit.cell(idx, c).font = Font(name=FONT_FAMILY, size=9)
            ws_audit.cell(idx, c).border = thin_border
            if c in (1, 3, 5, 6, 7):
                ws_audit.cell(idx, c).alignment = Alignment(horizontal="center")

    last_aud_row = max(len(all_articles) + 1, 2)
    ws_audit.conditional_formatting.add(
        f"F2:F{last_aud_row}",
        CellIsRule(operator="equal", formula=['"High Impact"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(color=GREEN_TXT, bold=True)),
    )
    ws_audit.conditional_formatting.add(
        f"F2:F{last_aud_row}",
        CellIsRule(operator="equal", formula=['"Monitor"'], fill=PatternFill("solid", fgColor=AMBER_BG), font=Font(color=AMBER_TXT, bold=True)),
    )
    ws_audit.freeze_panes = "A2"
    ws_audit.auto_filter.ref = f"A1:J{last_aud_row}"
    for i, w in enumerate([12, 18, 10, 21, 12, 13, 11, 48, 48, 36], start=1):
        ws_audit.column_dimensions[get_column_letter(i)].width = w

    # -------------------------------------------------------------------------
    # TAB 4: 4_Market_Snapshot
    # -------------------------------------------------------------------------
    mkt_headers = ["Symbol", "Indicator", "Category", "Last Value", "Unit", "1D Change (%)", "5D Change (%)", "Volatility Flag", "As-of Date"]
    for c, h in enumerate(mkt_headers, start=1):
        ws_mkt.cell(1, c, h)
    style_hdr(ws_mkt, 1, 1, len(mkt_headers), bg=DARK_SLATE, height=28)

    for idx, m in enumerate(latest_market, start=2):
        ws_mkt.cell(idx, 1, m["symbol"])
        ws_mkt.cell(idx, 2, m["name"]).font = Font(name=FONT_FAMILY, size=10, bold=True)
        ws_mkt.cell(idx, 3, m["category"])
        ws_mkt.cell(idx, 4, m["last"]).number_format = "#,##0.00"
        ws_mkt.cell(idx, 5, m["unit"])
        ws_mkt.cell(idx, 6, m["chg_1d_pct"] / 100.0).number_format = "+0.00%;-0.00%;0.00%"
        ws_mkt.cell(idx, 7, m["chg_5d_pct"] / 100.0).number_format = "+0.00%;-0.00%;0.00%"
        ws_mkt.cell(idx, 8, m["flag"])
        ws_mkt.cell(idx, 9, m["as_of"])
        for c in range(1, 10):
            if c != 2:
                ws_mkt.cell(idx, c).font = Font(name=FONT_FAMILY, size=10)
            ws_mkt.cell(idx, c).border = thin_border
            if c in (1, 5, 8, 9):
                ws_mkt.cell(idx, c).alignment = Alignment(horizontal="center")

    ws_mkt.conditional_formatting.add(
        "H2:H20",
        CellIsRule(operator="equal", formula=['"HIGH MOVE"'], fill=PatternFill("solid", fgColor=RED_BG), font=Font(color=RED_TXT, bold=True)),
    )
    for i, w in enumerate([13, 22, 18, 14, 10, 15, 15, 16, 14], start=1):
        ws_mkt.column_dimensions[get_column_letter(i)].width = w

    # -------------------------------------------------------------------------
    # TAB 1: 1_Analytics_Dashboard (100% Formula-Driven)
    # -------------------------------------------------------------------------
    ws_dash.views.sheetView[0].showGridLines = False

    ws_dash.merge_cells("B2:I2")
    ws_dash["B2"] = "MARKET & MACRO INTELLIGENCE — ANALYTICS & SOURCE QUALITY TRACKER"
    ws_dash["B2"].font = Font(name=FONT_FAMILY, size=15, bold=True, color=WHITE)
    ws_dash["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 34

    ws_dash.merge_cells("B3:I3")
    ws_dash["B3"] = "Signal-vs-Noise Funnel Performance | RSS Source Quality Ranking | Automated Daily Schedule (Weekdays + Weekends)"
    ws_dash["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=DARK_SLATE)
    ws_dash["B3"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws_dash["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 22

    # KPI Cards (Rows 5-6)
    kpis = [
        ("B", "C", "TOTAL DAILY RUNS", f"=COUNTA('2_Daily_Run_Log'!$A$2:$A${last_run_row})", "#,##0", NAVY),
        ("D", "E", "AVG NOISE REDUCTION", f"=IFERROR(AVERAGE('2_Daily_Run_Log'!$K$2:$K${last_run_row}),0)", "0.0%", "166534"),
        ("F", "G", "TOTAL RAW HEADLINES", f"=SUM('2_Daily_Run_Log'!$H$2:$H${last_run_row})", "#,##0", ACCENT_BLUE),
        ("H", "I", "AVG HIGH-IMPACT / DAY", f"=IFERROR(AVERAGE('2_Daily_Run_Log'!$J$2:$J${last_run_row}),0)", "0.0", DARK_SLATE),
    ]
    ws_dash.row_dimensions[5].height = 20
    ws_dash.row_dimensions[6].height = 30
    for c1, c2, lbl, fml, fmt, color in kpis:
        ws_dash.merge_cells(f"{c1}5:{c2}5")
        ws_dash.merge_cells(f"{c1}6:{c2}6")
        ws_dash[f"{c1}5"] = lbl
        ws_dash[f"{c1}5"].font = Font(name=FONT_FAMILY, size=9, bold=True, color=WHITE)
        ws_dash[f"{c1}5"].fill = PatternFill("solid", fgColor=color)
        ws_dash[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")

        ws_dash[f"{c1}6"] = fml
        ws_dash[f"{c1}6"].font = Font(name=FONT_FAMILY, size=15, bold=True, color=color)
        ws_dash[f"{c1}6"].fill = PatternFill("solid", fgColor=SOFT_GRAY)
        ws_dash[f"{c1}6"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"{c1}6"].number_format = fmt
        for r in (5, 6):
            ws_dash[f"{c1}{r}"].border = thin_border
            ws_dash[f"{c2}{r}"].border = thin_border

    # Section 1: Source Quality Ranking Table (Rows 9-16)
    ws_dash.merge_cells("B9:I9")
    ws_dash["B9"] = "1. NEWS SOURCE QUALITY RANKING (WHICH PORTAL DELIVERS REAL SIGNAL VS. NOISE?)"
    ws_dash["B9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_dash["B9"].border = bottom_navy
    ws_dash.row_dimensions[9].height = 24

    src_headers = ["RSS Source", "Region", "Triaged Articles", "High Impact", "Monitor", "Noise", "Signal Rate (%)", "Avg Impact Score"]
    for idx, h in enumerate(src_headers, start=2):
        ws_dash.cell(10, idx, h)
    style_hdr(ws_dash, 10, 2, 9, bg=NAVY, height=24)

    for i, feed in enumerate(cfg["rss_feeds"]):
        r = 11 + i
        ws_dash.row_dimensions[r].height = 21
        ws_dash.cell(r, 2, feed["name"]).font = Font(name=FONT_FAMILY, size=10, bold=True)
        ws_dash.cell(r, 3, feed["region"]).alignment = Alignment(horizontal="center")
        ws_dash.cell(r, 4, f"=COUNTIF('3_Article_Audit_Log'!$B$2:$B${last_aud_row},B{r})").number_format = "#,##0"
        ws_dash.cell(r, 5, f'=COUNTIFS(\'3_Article_Audit_Log\'!$B$2:$B${last_aud_row},B{r},\'3_Article_Audit_Log\'!$F$2:$F${last_aud_row},"High Impact")').number_format = "#,##0"
        ws_dash.cell(r, 6, f'=COUNTIFS(\'3_Article_Audit_Log\'!$B$2:$B${last_aud_row},B{r},\'3_Article_Audit_Log\'!$F$2:$F${last_aud_row},"Monitor")').number_format = "#,##0"
        ws_dash.cell(r, 7, f'=COUNTIFS(\'3_Article_Audit_Log\'!$B$2:$B${last_aud_row},B{r},\'3_Article_Audit_Log\'!$F$2:$F${last_aud_row},"Noise")').number_format = "#,##0"
        ws_dash.cell(r, 8, f"=IFERROR(E{r}/D{r},0)").number_format = "0.0%"
        ws_dash.cell(r, 9, f"=IFERROR(SUMIF('3_Article_Audit_Log'!$B$2:$B${last_aud_row},B{r},'3_Article_Audit_Log'!$E$2:$E${last_aud_row})/D{r},0)").number_format = "0.00"
        for c in range(2, 10):
            if c != 2:
                ws_dash.cell(r, c).font = Font(name=FONT_FAMILY, size=10)
                ws_dash.cell(r, c).alignment = Alignment(horizontal="center")
            ws_dash.cell(r, c).border = thin_border
            if i % 2 == 1:
                ws_dash.cell(r, c).fill = PatternFill("solid", fgColor=SOFT_GRAY)

    # Totals row for sources (Row 16)
    sr_tot = 11 + len(cfg["rss_feeds"])
    ws_dash.row_dimensions[sr_tot].height = 23
    ws_dash.cell(sr_tot, 2, "TOTAL / PORTFOLIO AVG")
    ws_dash.cell(sr_tot, 3, "All")
    ws_dash.cell(sr_tot, 4, f"=SUM(D11:D{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 5, f"=SUM(E11:E{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 6, f"=SUM(F11:F{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 7, f"=SUM(G11:G{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 8, f"=IFERROR(E{sr_tot}/D{sr_tot},0)").number_format = "0.0%"
    ws_dash.cell(sr_tot, 9, f"=IFERROR(AVERAGE('3_Article_Audit_Log'!$E$2:$E${last_aud_row}),0)").number_format = "0.00"
    for c in range(2, 10):
        cell = ws_dash.cell(sr_tot, c)
        cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.border = thin_border
        if c > 2:
            cell.alignment = Alignment(horizontal="center")

    # Section 2: Category Distribution Table (Dynamic rows after Source Table!)
    sec2_title_row = sr_tot + 3
    sec2_hdr_row = sec2_title_row + 1
    sec2_start_row = sec2_hdr_row + 1
    sec2_end_row = sec2_start_row + len(cfg["controlled_categories"]) - 1

    ws_dash.merge_cells(f"B{sec2_title_row}:I{sec2_title_row}")
    ws_dash[f"B{sec2_title_row}"] = "2. COVERAGE BY MACRO & PRICING CATEGORY (CUMULATIVE AUDIT LOG)"
    ws_dash[f"B{sec2_title_row}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_dash[f"B{sec2_title_row}"].border = bottom_navy
    ws_dash.row_dimensions[sec2_title_row].height = 24

    cat_headers = ["Category", "Total Triaged", "High Impact", "Bullish", "Bearish", "Neutral", "Share of Signal (%)", "Avg Impact"]
    for idx, h in enumerate(cat_headers, start=2):
        ws_dash.cell(sec2_hdr_row, idx, h)
    style_hdr(ws_dash, sec2_hdr_row, 2, 9, bg=DARK_SLATE, height=24)

    for i, cat in enumerate(cfg["controlled_categories"]):
        r = sec2_start_row + i
        ws_dash.row_dimensions[r].height = 21
        ws_dash.cell(r, 2, cat).font = Font(name=FONT_FAMILY, size=10, bold=True)
        ws_dash.cell(r, 3, f"=COUNTIF('3_Article_Audit_Log'!$D$2:$D${last_aud_row},B{r})").number_format = "#,##0"
        ws_dash.cell(r, 4, f'=COUNTIFS(\'3_Article_Audit_Log\'!$D$2:$D${last_aud_row},B{r},\'3_Article_Audit_Log\'!$F$2:$F${last_aud_row},"High Impact")').number_format = "#,##0"
        ws_dash.cell(r, 5, f'=COUNTIFS(\'3_Article_Audit_Log\'!$D$2:$D${last_aud_row},B{r},\'3_Article_Audit_Log\'!$G$2:$G${last_aud_row},"Bullish")').number_format = "#,##0"
        ws_dash.cell(r, 6, f'=COUNTIFS(\'3_Article_Audit_Log\'!$D$2:$D${last_aud_row},B{r},\'3_Article_Audit_Log\'!$G$2:$G${last_aud_row},"Bearish")').number_format = "#,##0"
        ws_dash.cell(r, 7, f'=COUNTIFS(\'3_Article_Audit_Log\'!$D$2:$D${last_aud_row},B{r},\'3_Article_Audit_Log\'!$G$2:$G${last_aud_row},"Neutral")').number_format = "#,##0"
        ws_dash.cell(r, 8, f"=IFERROR(D{r}/SUM($D${sec2_start_row}:$D${sec2_end_row}),0)").number_format = "0.0%"
        ws_dash.cell(r, 9, f"=IFERROR(SUMIF('3_Article_Audit_Log'!$D$2:$D${last_aud_row},B{r},'3_Article_Audit_Log'!$E$2:$E${last_aud_row})/C{r},0)").number_format = "0.00"
        for c in range(2, 10):
            if c != 2:
                ws_dash.cell(r, c).font = Font(name=FONT_FAMILY, size=10)
                ws_dash.cell(r, c).alignment = Alignment(horizontal="center")
            ws_dash.cell(r, c).border = thin_border
            if i % 2 == 1:
                ws_dash.cell(r, c).fill = PatternFill("solid", fgColor=SOFT_GRAY)

    chart_row = sec2_end_row + 3

    # Native Excel Chart 1: Source Signal vs Noise
    ch1 = BarChart()
    ch1.type = "col"
    ch1.grouping = "stacked"
    ch1.title = "Source Quality: High Impact vs. Monitor vs. Noise"
    ch1.y_axis.title = "Articles"
    ch1.style = 10
    d1 = Reference(ws_dash, min_col=5, max_col=7, min_row=10, max_row=sr_tot - 1)
    c1 = Reference(ws_dash, min_col=2, min_row=11, max_row=sr_tot - 1)
    ch1.add_data(d1, titles_from_data=True)
    ch1.set_categories(c1)
    ch1.width = 16.0
    ch1.height = 9.0
    ch1.legend.position = "t"
    ws_dash.add_chart(ch1, f"B{chart_row}")

    # Native Excel Chart 2: High-Impact Signals by Category
    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.title = "Articles & High-Impact Signals by Category"
    ch2.y_axis.title = "Articles"
    ch2.style = 11
    d2 = Reference(ws_dash, min_col=3, max_col=4, min_row=sec2_hdr_row, max_row=sec2_end_row)
    c2 = Reference(ws_dash, min_col=2, min_row=sec2_start_row, max_row=sec2_end_row)
    ch2.add_data(d2, titles_from_data=True)
    ch2.set_categories(c2)
    ch2.width = 16.0
    ch2.height = 9.0
    ch2.legend.position = "t"
    ws_dash.add_chart(ch2, f"F{chart_row}")

    for i, w in enumerate([3, 22, 14, 15, 13, 12, 12, 16, 15], start=1):
        ws_dash.column_dimensions[get_column_letter(i)].width = w

    wb.save(EXCEL_LOG)
    os.makedirs(DOCS_DIR, exist_ok=True)
    shutil.copy2(EXCEL_LOG, DOCS_EXCEL)


def send_optional_email(run_record: dict):
    """Optional Gmail SMTP notification so you also get a daily email link on your phone."""
    gmail_user = os.environ.get("GMAIL_USER", "").strip()
    gmail_pass = os.environ.get("GMAIL_APP_PASSWORD", "").strip()
    email_to = os.environ.get("EMAIL_TO", "").strip() or gmail_user
    pages_url = os.environ.get("PAGES_URL", "").strip()

    if not gmail_user or not gmail_pass:
        return

    try:
        with open(HTML_LATEST, "r", encoding="utf-8") as f:
            html_body = f.read()
        if pages_url:
            banner = (
                f'<div style="background:#0f2540;padding:12px;text-align:center;">'
                f'<a href="{pages_url}" style="color:#7dd3fc;font-weight:bold;font-family:sans-serif;text-decoration:none;">'
                f'Open Interactive Mobile Brief &rarr;</a></div>'
            )
            html_body = html_body.replace("<body>", f"<body>{banner}", 1)

        msg = MIMEMultipart("alternative")
        msg["Subject"] = f"Market Brief ({run_record['run_date']}) — {run_record['high_impact']} High-Impact Alerts"
        msg["From"] = gmail_user
        msg["To"] = email_to
        msg.attach(MIMEText(html_body, "html", "utf-8"))

        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as server:
            server.login(gmail_user, gmail_pass)
            server.sendmail(gmail_user, [email_to], msg.as_string())
        print(f"      [EMAIL] Daily HTML brief sent to {email_to}!")
    except Exception as e:
        print(f"      [WARN] Email notification skipped: {e}")


def main():
    load_dotenv()
    cfg = load_json(CONFIG_PATH, {})
    now = datetime.datetime.now(BRT_TZ)
    run_date = now.strftime("%Y-%m-%d")
    mode_name, mode_desc = detect_session_mode(now)

    print("============================================================")
    print(f" Daily Market & Macro Intelligence | {run_date} ({mode_name})")
    print("============================================================")

    market_data = collect_market_data(cfg)
    dedup_articles, funnel = collect_and_dedup_news(cfg)
    triage = run_gemini_triage(dedup_articles, market_data, cfg, mode_name)
    classified_articles = merge_triage_results(dedup_articles, triage, cfg["controlled_categories"])

    high_n = sum(1 for a in classified_articles if a["tier"] == "High Impact")
    noise_red = (1.0 - (high_n / funnel["raw_count"])) * 100.0 if funnel["raw_count"] else 0.0

    m_lookup = {m["symbol"]: m["last"] for m in market_data}
    run_record = {
        "run_date": run_date,
        "run_timestamp": now.strftime("%Y-%m-%d %H:%M BRT"),
        "mode": mode_name,
        "ai_engine": triage.get("ai_engine", "Unknown"),
        "usd_brl": m_lookup.get("USDBRL=X"),
        "ibov": m_lookup.get("^BVSP"),
        "sp500": m_lookup.get("^GSPC"),
        "brent": m_lookup.get("BZ=F"),
        "selic": m_lookup.get("BCB-432"),
        "raw_articles": funnel["raw_count"],
        "after_dedup": funnel["after_dedup"],
        "high_impact": high_n,
        "noise_reduction_pct": round(noise_red, 1),
        "executive_brief": triage.get("executive_brief", ""),
        "pricing_cost_lens": triage.get("pricing_cost_lens", ""),
    }

    # Update persistent history (replace same-day entry so re-running same day stays clean)
    history = load_json(HISTORY_PATH, {"runs": [], "articles": []})
    history["runs"] = [r for r in history["runs"] if r["run_date"] != run_date]
    history["runs"].append(run_record)
    history["articles"] = [a for a in history["articles"] if a["run_date"] != run_date]
    for a in classified_articles:
        entry = dict(a)
        entry["run_date"] = run_date
        history["articles"].append(entry)
    save_json(HISTORY_PATH, history)

    print("[4/4] Generating Executive HTML Brief, GitHub Pages Site & Excel Tracker...")
    build_html_brief(run_record, market_data, classified_articles, mode_desc)
    build_excel_tracker(history, market_data, cfg)
    send_optional_email(run_record)

    print("\n=== DONE ===")
    print(f"  Funnel: {funnel['raw_count']} raw -> {funnel['after_dedup']} deduped -> {high_n} High Impact ({noise_red:.1f}% noise filtered)")
    print(f"  HTML Brief:    {HTML_LATEST}")
    print(f"  Mobile Web:    {DOCS_INDEX}")
    print(f"  Excel Tracker: {EXCEL_LOG}")


if __name__ == "__main__":
    main()
