"""
Briefing Diário de Mercado & Macro (PT-BR) — Pipeline Híbrido Multi-Provedor ($0/mês)
Roda todos os dias (úteis e fins de semana) gerando:
  1. output/Morning_Brief.html & docs/index.html -> Briefing mobile em português com gráficos 5D e fotos
  2. output/Market_Intelligence_Log.xlsx         -> Planilha analítica histórica e ranking de fontes

Cascata de IA (R$ 0/mês — máxima disponibilidade):
  1º Google Gemini (descoberta automática + fallback entre modelos ativos)
  2º GitHub Models (openai/gpt-4.1-mini -> openai/gpt-4o-mini via GITHUB_TOKEN)
  3º Groq Free Tier (llama-3.3-70b-versatile via GROQ_API_KEY, opcional)
  4º Fallback determinístico offline (apenas se todos os provedores falharem)
"""

import datetime
import html
import json
import os
import re
import shutil
import smtplib
import time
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
DOCS_DIR = os.path.join(BASE_DIR, "docs")

HTML_LATEST = os.path.join(OUTPUT_DIR, "Morning_Brief.html")
DOCS_INDEX = os.path.join(DOCS_DIR, "index.html")
EXCEL_LOG = os.path.join(OUTPUT_DIR, "Market_Intelligence_Log.xlsx")
DOCS_EXCEL = os.path.join(DOCS_DIR, "Market_Intelligence_Log.xlsx")

BRT_TZ = datetime.timezone(datetime.timedelta(hours=-3))
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"

# Paleta Executiva Excel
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
            if k and v and k not in os.environ:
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
    if now.weekday() >= 5:
        return ("Resumo de Fim de Semana", "Dia não útil: fechamento de sexta-feira + principais notícias do fim de semana")
    if now.hour < 11:
        return ("Briefing Pré-Mercado", "Fechamento anterior + abertura e destaques macro antes do pregão")
    if now.hour < 17:
        return ("Pulso Intradiário", "Panorama em tempo real durante o pregão + notícias de alto impacto")
    return ("Fechamento do Dia", "Resumo pós-fechamento da B3, Wall Street e drivers macro do dia")


# =============================================================================
# CAMADA 1: DADOS QUANTITATIVOS REAIS (1 ANO + MÍN/MÁX 52 SEMANAS — ZERO IA)
# =============================================================================
def fetch_awesomeapi_fx(pair: str, symbol: str, name: str, unit: str, category: str, anomaly_thr: float) -> dict | None:
    url = f"https://economia.awesomeapi.com.br/json/daily/{pair}/365"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            rows = json.loads(resp.read().decode("utf-8"))
        if not rows:
            return None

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
        flag = "OSCILAÇÃO FORTE" if abs(chg_1d) >= anomaly_thr else "Normal"

        all_vals = [v for _, v in ordered]
        low_52w = round(min(all_vals), 2)
        high_52w = round(max(all_vals), 2)
        series_1y = [[dt.strftime("%d/%m/%y"), round(val, 4)] for dt, val in ordered]

        return {
            "symbol": symbol,
            "name": name,
            "unit": unit,
            "category": category,
            "last": round(last_close, 2),
            "chg_1d_pct": round(chg_1d, 2),
            "chg_5d_pct": round(chg_5d, 2),
            "low_52w": low_52w,
            "high_52w": high_52w,
            "flag": flag,
            "as_of": last_dt.strftime("%d/%m/%Y"),
            "series_1y": series_1y,
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] AwesomeAPI {pair} falhou ({e}) -> usando Yahoo Finance.")
        return None


def fetch_yahoo_ticker(t_cfg: dict, anomaly_thr: float) -> dict:
    symbol = t_cfg["symbol"]
    name = t_cfg["name"]
    unit = t_cfg["unit"]
    category = t_cfg["category"]
    awesome_pair = t_cfg.get("awesome_pair")

    if awesome_pair:
        aw = fetch_awesomeapi_fx(awesome_pair, symbol, name, unit, category, anomaly_thr)
        if aw is not None:
            return aw

    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?range=1y&interval=1d"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        res = data["chart"]["result"][0]
        meta = res.get("meta", {})
        timestamps = res.get("timestamp", [])
        closes_raw = res["indicators"]["quote"][0].get("close", [])
        pairs = [(ts, c) for ts, c in zip(timestamps, closes_raw) if c is not None]
        if not pairs:
            raise ValueError("Sem fechamentos retornados")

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
        as_of = datetime.datetime.fromtimestamp(last_ts, BRT_TZ).strftime("%d/%m/%Y")
        flag = "OSCILAÇÃO FORTE" if abs(chg_1d) >= anomaly_thr else "Normal"

        all_vals = [v for _, v in pairs]
        low_52w = round(float(meta.get("fiftyTwoWeekLow") or min(all_vals)), 2)
        high_52w = round(float(meta.get("fiftyTwoWeekHigh") or max(all_vals)), 2)
        series_1y = [
            [datetime.datetime.fromtimestamp(ts, BRT_TZ).strftime("%d/%m/%y"), round(val, 2)]
            for ts, val in pairs
        ]

        return {
            "symbol": symbol,
            "name": name,
            "unit": unit,
            "category": category,
            "last": round(last_close, 2),
            "chg_1d_pct": round(chg_1d, 2),
            "chg_5d_pct": round(chg_5d, 2),
            "low_52w": low_52w,
            "high_52w": high_52w,
            "flag": flag,
            "as_of": as_of,
            "series_1y": series_1y,
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] Yahoo Finance falhou para {symbol}: {e}")
        return {
            "symbol": symbol,
            "name": name,
            "unit": unit,
            "category": category,
            "last": None,
            "chg_1d_pct": 0.0,
            "chg_5d_pct": 0.0,
            "low_52w": None,
            "high_52w": None,
            "flag": "Indisponível",
            "as_of": "-",
            "series_1y": [],
            "status": "ERR",
        }


def fetch_bcb_series(b_cfg: dict) -> dict:
    code, name, unit = b_cfg["code"], b_cfg["name"], b_cfg["unit"]
    category = b_cfg.get("category", "Cripto & Macro Brasil")
    url = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{code}/dados/ultimos/3?formato=json"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            rows = json.loads(resp.read().decode("utf-8"))
        latest = rows[-1]
        prev = rows[-2] if len(rows) >= 2 else latest
        vals = [float(r["valor"].replace(",", ".")) for r in rows]
        val = vals[-1]
        prev_val = vals[-2] if len(vals) >= 2 else val
        diff_pp = round(val - prev_val, 2)
        return {
            "symbol": f"BCB-{code}",
            "name": name,
            "unit": unit,
            "category": category,
            "last": round(val, 2),
            "chg_1d_pct": diff_pp,
            "chg_5d_pct": diff_pp,
            "low_52w": round(min(vals), 2),
            "high_52w": round(max(vals), 2),
            "flag": "Mudança de Taxa" if abs(diff_pp) >= 0.25 else "Normal",
            "as_of": latest["data"],
            "series_1y": [],
            "status": "OK",
        }
    except Exception as e:
        print(f"  [WARN] API do BCB falhou para {name}: {e}")
        return {
            "symbol": f"BCB-{code}",
            "name": name,
            "unit": unit,
            "category": category,
            "last": None,
            "chg_1d_pct": 0.0,
            "chg_5d_pct": 0.0,
            "low_52w": None,
            "high_52w": None,
            "flag": "Indisponível",
            "as_of": "-",
            "series_1y": [],
            "status": "ERR",
        }


def collect_market_data(cfg: dict) -> list:
    print("[1/4] Buscando cotações (1 ano + mín/máx 52 sem) via AwesomeAPI, Yahoo e BCB...")
    thr = cfg.get("anomaly_threshold_pct", 1.5)
    metrics = []
    for t in cfg["yahoo_tickers"]:
        m = fetch_yahoo_ticker(t, thr)
        metrics.append(m)
        if m["last"] is not None:
            print(f"      - {m['name']:24s}: {m['last']:>9.2f} ({m['chg_1d_pct']:+.2f}% 1D) | 52s: {m['low_52w']} – {m['high_52w']}")
    for b in cfg["bcb_series"]:
        m = fetch_bcb_series(b)
        metrics.append(m)
        if m["last"] is not None:
            print(f"      - {m['name']:24s}: {m['last']:>8.2f}% (ref. {m['as_of']})")
    return metrics


# =============================================================================
# CAMADA 2: COLETA RSS (PORTAIS BRASILEIROS) + FILTRO CLICKBAIT + DEDUPLICAÇÃO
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
        "para", "com", "que", "dos", "das", "por", "uma", "sobre", "como", "mais", "apos", "entre",
        "diz", "veja", "saiba", "mercado", "mercados", "brasil", "hoje", "nesta", "neste", "pelo", "pela",
    }
    return {w for w in words if w not in stopwords}


def jaccard_similarity(set_a: set, set_b: set) -> float:
    if not set_a or not set_b:
        return 0.0
    inter = len(set_a & set_b)
    union = len(set_a | set_b)
    return inter / union if union else 0.0


def extract_rss_image(item: ET.Element) -> str:
    raw_xml = ET.tostring(item, encoding="unicode")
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
    for elem in item.iter():
        tag = elem.tag.lower()
        if tag.endswith(("content", "thumbnail", "enclosure")):
            u = (elem.attrib.get("url") or "").strip()
            t = (elem.attrib.get("type") or "").lower()
            if u.startswith("http") and ("image" in t or "img" in u.lower() or "glbimg" in u.lower() or "codexcdn" in u.lower()):
                return html.unescape(u)
    return ""


def fetch_og_image(url: str) -> str:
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
    print("[2/4] Coletando feeds RSS brasileiros e removendo ruído/duplicatas...")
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
                desc = strip_html(item.findtext("description") or "")[:360]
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
            print(f"      - {feed['name']}: {count} manchetes")
        except Exception as e:
            print(f"      - [WARN] {feed['name']} falhou: {e}")

    raw_count = len(raw_articles)
    blocklist = [b.lower() for b in cfg.get("clickbait_blocklist", [])]

    clean_articles = []
    clickbait_removed = 0
    for art in raw_articles:
        combined = f"{art['title']} {art['snippet']}".lower()
        if any(b in combined for b in blocklist):
            clickbait_removed += 1
            continue
        clean_articles.append(art)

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
        if any(jaccard_similarity(toks, prev_t) >= sim_thr for prev_t in seen_tokens):
            dups_removed += 1
            continue
        seen_urls.add(art["url"])
        seen_tokens.append(toks)
        art["id"] = len(deduped) + 1
        deduped.append(art)

    max_n = cfg.get("max_articles_to_triage", 56)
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
    print(f"      Funil: {raw_count} brutas -> {clickbait_removed} clickbait -> {dups_removed} duplicadas -> {len(deduped)} únicas para IA")
    return deduped, funnel


# =============================================================================
# CAMADA 3: TRIAGEM MULTI-PROVEDOR DE IA ($0/MÊS — GEMINI -> GITHUB MODELS -> GROQ)
# =============================================================================
def build_triage_prompt_ptbr(articles: list, market_data: list, cfg: dict, mode_name: str) -> str:
    verified_snapshot = [
        {
            "indicador": m["name"],
            "valor": m["last"],
            "unidade": m["unit"],
            "var_1d_pct": m["chg_1d_pct"],
            "var_5d_pct": m["chg_5d_pct"],
            "alerta": m["flag"],
            "data_ref": m["as_of"],
        }
        for m in market_data
        if m["last"] is not None
    ]

    compact_articles = [
        {
            "id": a["id"],
            "fonte": a["source"],
            "titulo": a["title"],
            "trecho": a["snippet"][:240],
        }
        for a in articles
    ]

    return (
        "Você é um analista sênior de mercado financeiro e macroeconomia preparando um briefing executivo diário em PORTUGUÊS DO BRASIL (5 a 10 minutos de leitura).\n"
        f"Modo da sessão atual: {mode_name}.\n\n"
        "REGRAS RÍGIDAS DE PRECISÃO E ANTI-ALUCINAÇÃO:\n"
        "1. NUNCA invente, altere ou recalcule números de mercado. Use APENAS os valores verificados da tabela quantitativa abaixo.\n"
        "2. Baseie cada análise estritamente no título e trecho fornecidos (não invente fatos fora do texto).\n"
        "3. Classifique TODOS os ids fornecidos em EXATAMENTE UMA categoria de:\n"
        f"   {json.dumps(cfg['controlled_categories'], ensure_ascii=False)}\n"
        "4. Critério de Sinal vs. Ruído: selecione apenas as 8 a 12 notícias realmente mais relevantes para o mercado financeiro e economia como tier='Alto Impacto' (impact_score 4 ou 5). Marque notícias secundárias relevantes como 'Monitorar' (score 3) e matérias triviais/fofoca/entretenimento como 'Ruído' (score 1 ou 2).\n\n"
        "Retorne APENAS JSON válido seguindo exatamente este schema (TUDO EM PORTUGUÊS):\n"
        "{\n"
        '  "executive_brief": "4 a 5 frases objetivas e bem fundamentadas resumindo o cenário de Brasil e mercados globais hoje, usando APENAS os números verificados + principais temas das notícias.",\n'
        '  "macro_radar": "2 a 3 frases conectando os movimentos de dólar, juros (Selic), inflação (IPCA), petróleo e fiscal aos impactos práticos em ativos financeiros e economia real.",\n'
        '  "articles": [\n'
        '    {"id": 1, "category": "...", "impact_score": 1-5, "tier": "Alto Impacto|Monitorar|Ruído", "sentiment": "Positivo|Negativo|Neutro", "why_it_matters": "Para Alto Impacto: 2 a 3 frases claras e bem fundamentadas em português explicando o que aconteceu e por que importa para investidores/mercado. Para Monitorar/Ruído: 1 frase curta."}\n'
        "  ]\n"
        "}\n\n"
        f"Dados Quantitativos Verificados:\n{json.dumps(verified_snapshot, ensure_ascii=False)}\n\n"
        f"Manchetes e Trechos para Triagem:\n{json.dumps(compact_articles, ensure_ascii=False)}"
    )


def discover_latest_gemini_models(api_key: str, preferred: str = "auto") -> list:
    """Descobre modelos ativos do Gemini priorizando os mais rápidos e estáveis (excluindo 2.5 descontinuados)."""
    candidates = []
    if preferred and preferred.lower() != "auto":
        candidates.append(preferred)

    # Modelos comprovadamente rápidos/ativos primeiro (flash-lite e 3-flash evitam timeout/503)
    priority_known = [
        "gemini-3-flash-preview",
        "gemini-3.1-flash-lite",
        "gemini-3.1-flash-lite-preview",
        "gemini-3.5-flash-lite",
        "gemini-3.6-flash",
        "gemini-3.5-flash",
    ]

    list_url = f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}&pageSize=100"
    try:
        req = urllib.request.Request(list_url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        excluded = (
            "embedding", "imagen", "veo", "aqa", "tts", "audio", "live", "nano",
            "robotics", "computer-use", "vision", "learnlm", "gemma", "deep-research",
            "2.5-", "2.0-", "1.5-", "1.0-"
        )
        available_set = set()
        scored = []
        for m in data.get("models", []):
            if "generateContent" not in m.get("supportedGenerationMethods", []):
                continue
            mid = m.get("name", "").replace("models/", "").strip()
            low = mid.lower()
            if not low.startswith("gemini-") or any(tok in low for tok in excluded):
                continue
            available_set.add(mid)
            ver = re.search(r"gemini-(\d+)(?:\.(\d+))?", low)
            major = int(ver.group(1)) if ver else 0
            minor = int(ver.group(2)) if (ver and ver.group(2)) else 0
            is_flash = 2 if ("flash" in low and "lite" not in low) else (1 if "flash-lite" in low else 0)
            scored.append(((is_flash, major, minor), mid))

        for known in priority_known:
            if known in available_set and known not in candidates:
                candidates.append(known)

        scored.sort(key=lambda x: x[0], reverse=True)
        for _, mid in scored:
            if mid not in candidates:
                candidates.append(mid)
    except Exception as e:
        print(f"      [WARN] ListModels falhou ({e}); usando lista padrão.")
        candidates.extend(priority_known)

    return candidates[:6]


def try_gemini_provider(prompt: str, cfg: dict) -> tuple[dict | None, str]:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        return None, "GEMINI_API_KEY não configurada"

    cands = discover_latest_gemini_models(api_key, cfg.get("gemini_model", "auto"))
    print(f"      [Gemini] Candidatos ativos: {', '.join(cands[:4])}")
    payload = json.dumps({
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }).encode("utf-8")

    last_err = "sem resposta"
    for idx_m, model in enumerate(cands):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
        for attempt in range(2):
            try:
                if attempt > 0:
                    print(f"      [Gemini] Re-tentando {model} após pausa (tentativa 2)...")
                else:
                    print(f"      [Gemini] Tentando {model}...")
                req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
                with urllib.request.urlopen(req, timeout=65) as resp:
                    raw = json.loads(resp.read().decode("utf-8"))
                text = raw["candidates"][0]["content"]["parts"][0]["text"]
                text = re.sub(r"^```json\s*|\s*```$", "", text.strip(), flags=re.IGNORECASE)
                parsed = json.loads(text)
                parsed["ai_engine"] = f"Gemini ({model})"
                print(f"      [OK] Triagem concluída via Gemini ({model})!")
                return parsed, ""
            except Exception as e:
                last_err = str(e)
                print(f"      [WARN] Gemini '{model}' falhou ({e})")
                # Só faz retry no mesmo modelo se for 503/429 transitório na 1ª tentativa
                if attempt == 0 and any(code in last_err for code in ("503", "429", "timed out")):
                    time.sleep(3)
                    continue
                break
        if idx_m < len(cands) - 1:
            time.sleep(1.5)
    return None, f"Gemini indisponível ({last_err[:50]})"


def try_openai_compatible(provider_name: str, endpoint: str, api_key: str, models: list, prompt: str) -> tuple[dict | None, str]:
    if not api_key:
        return None, f"{provider_name} sem chave"

    last_err = "sem resposta"
    for model in models:
        payload = json.dumps({
            "model": model,
            "temperature": 0.1,
            "response_format": {"type": "json_object"},
            "messages": [
                {"role": "system", "content": "Você é um analista financeiro sênior. Responda estritamente em JSON válido em Português do Brasil."},
                {"role": "user", "content": prompt},
            ],
        }).encode("utf-8")
        try:
            print(f"      [{provider_name}] Tentando {model}...")
            req = urllib.request.Request(
                endpoint,
                data=payload,
                headers={
                    "Content-Type": "application/json",
                    "Authorization": f"Bearer {api_key}",
                    "User-Agent": USER_AGENT,
                },
            )
            with urllib.request.urlopen(req, timeout=55) as resp:
                raw = json.loads(resp.read().decode("utf-8"))
            text = raw["choices"][0]["message"]["content"]
            text = re.sub(r"^```json\s*|\s*```$", "", text.strip(), flags=re.IGNORECASE)
            parsed = json.loads(text)
            parsed["ai_engine"] = f"{provider_name} ({model})"
            print(f"      [OK] Triagem concluída via {provider_name} ({model})!")
            return parsed, ""
        except Exception as e:
            last_err = str(e)
            print(f"      [WARN] {provider_name} '{model}' falhou ({e})")
    return None, f"{provider_name} indisponível ({last_err[:50]})"


def offline_fallback_triage(articles: list, market_data: list, mode_name: str, reason: str) -> dict:
    high_kw = [
        "selic", "ipca", "inflacao", "juros", "copom", "banco central", "fed", "fiscal", "pacote",
        "dolar", "cambio", "petroleo", "brent", "pib", "balanco", "lucro", "dividendos", "ibovespa",
        "tarifa", "imposto", "orcamento", "governo", "tesouro", "petrobras", "vale", "itau", "btg",
    ]
    cat_rules = [
        ("Inflação & Fiscal", ["inflacao", "ipca", "fiscal", "pacote", "orcamento", "imposto", "tribut", "gastos", "deficit"]),
        ("Macro & Juros", ["selic", "juros", "copom", "banco central", "fed", "pib", "economia", "tesouro", "credito"]),
        ("Câmbio & Commodities", ["dolar", "cambio", "petroleo", "brent", "ouro", "minerio", "commodit", "agro"]),
        ("Ações & Empresas", ["ibovespa", "acoes", "balanco", "lucro", "dividendo", "petrobras", "vale", "banco", "empresa", "fusao", "ipo"]),
    ]

    classified = []
    for a in articles:
        norm = unicodedata.normalize("NFKD", f"{a['title']} {a['snippet']}".lower())
        norm = "".join(c for c in norm if not unicodedata.combining(c))

        cat = "Mercados Globais"
        for c_name, kws in cat_rules:
            if any(k in norm for k in kws):
                cat = c_name
                break

        hits = sum(1 for k in high_kw if k in norm)
        if hits >= 2:
            score, tier = (5 if hits >= 3 else 4), "Alto Impacto"
        elif hits == 1:
            score, tier = 3, "Monitorar"
        else:
            score, tier = 1, "Ruído"

        neg_w = ["queda", "cai", "baixa", "risco", "deficit", "crise", "prejuizo", "pressao", "recua", "desaba"]
        pos_w = ["sobe", "alta", "avanca", "lucro", "crescimento", "recorde", "otimismo", "supera", "valoriza"]
        neg_hits = sum(1 for w in neg_w if w in norm)
        pos_hits = sum(1 for w in pos_w if w in norm)
        sent = "Negativo" if neg_hits > pos_hits else ("Positivo" if pos_hits > neg_hits else "Neutro")

        snippet_clean = a["snippet"][:200].rstrip(".") + "." if a["snippet"] else f"Matéria classificada em {cat}."
        classified.append({
            "id": a["id"],
            "category": cat,
            "impact_score": score,
            "tier": tier,
            "sentiment": sent,
            "why_it_matters": snippet_clean,
        })

    m_map = {m["symbol"]: m for m in market_data if m["last"] is not None}
    usd, ibov, sp, brent, selic = (m_map.get(k) for k in ("USDBRL=X", "^BVSP", "^GSPC", "BZ=F", "BCB-432"))

    parts = [f"Sessão: {mode_name}."]
    if usd and ibov:
        parts.append(f"No Brasil, o dólar fechou em R$ {usd['last']:.2f} ({usd['chg_1d_pct']:+.2f}% no dia) e o Ibovespa em {ibov['last']:,.0f} pontos ({ibov['chg_1d_pct']:+.2f}%).")
    if sp and brent:
        parts.append(f"No exterior, o S&P 500 marcou {sp['last']:,.2f} pontos ({sp['chg_1d_pct']:+.2f}%) e o petróleo Brent encerrou a US$ {brent['last']:.2f} ({brent['chg_1d_pct']:+.2f}%).")

    radar = (
        f"Com a Selic em {selic['last']:.2f}% a.a. e o dólar em R$ {usd['last']:.2f}, acompanhe de perto os sinais fiscais, o apetite a risco local e o impacto do câmbio sobre inflação e juros futuros."
        if (selic and usd) else "Acompanhe os principais vetores de câmbio, juros e política fiscal para calibrar o cenário de mercado."
    )

    return {
        "ai_engine": f"Fallback Offline ({reason})",
        "executive_brief": " ".join(parts),
        "macro_radar": radar,
        "articles": classified,
    }


def run_multi_provider_triage(articles: list, market_data: list, cfg: dict, mode_name: str) -> dict:
    print("[3/4] Executando triagem estruturada de IA (Cascata Multi-Provedor R$ 0)...")
    prompt = build_triage_prompt_ptbr(articles, market_data, cfg, mode_name)
    errors = []

    # 1º Provedor: Google Gemini
    res, err = try_gemini_provider(prompt, cfg)
    if res:
        return res
    errors.append(err)

    # 2º Provedor (Backup automático no GitHub Actions!): GitHub Models (GPT-4.1-mini / GPT-4o-mini)
    gh_token = os.environ.get("GITHUB_TOKEN", "").strip()
    if gh_token:
        for ep, mdls in (
            ("https://models.github.ai/inference/chat/completions", ["openai/gpt-4.1-mini", "openai/gpt-4o-mini"]),
            ("https://models.inference.ai.azure.com/chat/completions", ["gpt-4o-mini"]),
        ):
            res, err = try_openai_compatible("GitHub Models", ep, gh_token, mdls, prompt)
            if res:
                return res
            errors.append(err)

    # 3º Provedor (Backup opcional ultrarrápido): Groq Free Tier (Llama 3.3 70B)
    groq_key = os.environ.get("GROQ_API_KEY", "").strip()
    if groq_key:
        res, err = try_openai_compatible(
            "Groq",
            "https://api.groq.com/openai/v1/chat/completions",
            groq_key,
            ["llama-3.3-70b-versatile", "llama-3.1-8b-instant"],
            prompt,
        )
        if res:
            return res
        errors.append(err)

    reason = " | ".join(e for e in errors if e)[:90] or "Nenhum provedor configurado"
    print(f"      [WARN] Todos os provedores falharam ({reason}) -> usando Fallback Offline.")
    return offline_fallback_triage(articles, market_data, mode_name, reason=reason)


def merge_triage_results(articles: list, triage: dict, valid_categories: list) -> list:
    by_id = {int(item["id"]): item for item in triage.get("articles", []) if "id" in item}
    valid_cat_set = set(valid_categories)
    merged = []

    for a in articles:
        ai = by_id.get(a["id"], {})
        cat = ai.get("category", "Mercados Globais")
        if cat not in valid_cat_set:
            cat = "Mercados Globais"
        tier = ai.get("tier", "Ruído")
        if tier not in ("Alto Impacto", "Monitorar", "Ruído"):
            tier = "Ruído"
        score = ai.get("impact_score", 2)
        try:
            score = max(1, min(5, int(score)))
        except (ValueError, TypeError):
            score = 2
        sent = ai.get("sentiment", "Neutro")
        if sent not in ("Positivo", "Negativo", "Neutro"):
            sent = "Neutro"

        merged.append({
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
            "why_it_matters": ai.get("why_it_matters", "Notícia secundária de acompanhamento."),
        })

    merged.sort(key=lambda x: (-x["impact_score"], x["tier"] != "Alto Impacto", x["source"]))

    for art in merged:
        if art["tier"] == "Alto Impacto" and not art["image_url"]:
            art["image_url"] = fetch_og_image(art["url"])

    return merged


# =============================================================================
# CAMADA 4A: BRIEFING HTML MOBILE EM PORTUGUÊS (GRÁFICOS 5D + FOTOS + LINKS)
# =============================================================================
def fmt_br(val: float, decimals: int = 2) -> str:
    s = f"{val:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def render_sparkline_svg(series_5d: list, chg_5d_pct: float, grad_id: str) -> str:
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
            f'<title>{lbl}: {fmt_br(val, 2)}</title></circle>'
        )

    first_lbl, last_lbl = series_5d[0]["label"], series_5d[-1]["label"]
    return f"""
    <div class="spark-wrap">
      <svg viewBox="0 0 {w} {h}" class="spark-svg" preserveAspectRatio="none" aria-label="Tendência de 5 dias">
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
      <div class="spark-axis"><span>{first_lbl}</span><span>5D ({chg_5d_pct:+.2f}%)</span><span>{last_lbl}</span></div>
    </div>
    """


def build_html_brief(run_record: dict, market_data: list, articles: list, mode_desc: str, cfg: dict):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    os.makedirs(DOCS_DIR, exist_ok=True)

    high_impact = [a for a in articles if a["tier"] == "Alto Impacto"]
    monitor = [a for a in articles if a["tier"] == "Monitorar"][:12]

    src_stats = defaultdict(lambda: {"total": 0, "high": 0, "noise": 0})
    for a in articles:
        src_stats[a["source"]]["total"] += 1
        if a["tier"] == "Alto Impacto":
            src_stats[a["source"]]["high"] += 1
        elif a["tier"] == "Ruído":
            src_stats[a["source"]]["noise"] += 1

    # Agrupar indicadores por categoria na ordem configurada
    group_order = cfg.get("market_groups_order", ["Câmbio", "Bolsas", "Commodities", "Cripto & Macro Brasil"])
    grouped = defaultdict(list)
    for m in market_data:
        if m["last"] is not None:
            grouped[m["category"]].append(m)

    # Dados serializados em JS para alternância instantânea 1D / 5D / 1M / 6M / 1A estilo Google Finance
    js_series_map = {}
    market_sections_html = []
    card_idx = 0

    for g_name in group_order:
        items = grouped.get(g_name, [])
        if not items:
            continue
        cards_html = []
        for m in items:
            cid = f"asset_{card_idx}"
            card_idx += 1
            chg = m["chg_1d_pct"]
            is_bcb = m["symbol"].startswith("BCB-")

            if is_bcb:
                val_str = f"{fmt_br(m['last'], 2)}%"
                sub_str = f"Oficial BCB &bull; {m['as_of']} ({m['unit']})"
                chg_cls = "neutral"
                chart_block = '<div class="macro-tag">Banco Central do Brasil (SGS)</div>'
            else:
                val_str = f"{m['unit']} {fmt_br(m['last'], 2)}" if m["unit"] in ("R$", "US$") else f"{fmt_br(m['last'], 0)} pts"
                arrow = "▲" if chg > 0 else ("▼" if chg < 0 else "•")
                sub_str = f"{arrow} {chg:+.2f}% (1D) &nbsp;&bull;&nbsp; Ref. {m['as_of']}"
                chg_cls = "pos" if chg > 0 else ("neg" if chg < 0 else "neutral")
                js_series_map[cid] = {
                    "unit": m["unit"],
                    "as_of": m["as_of"],
                    "chg_1d": m["chg_1d_pct"],
                    "series": m.get("series_1y", []),
                }
                chart_block = (
                    f'<div class="spark-wrap" data-cid="{cid}">'
                    f'  <div class="spark-hover" id="hov_{cid}">&nbsp;</div>'
                    f'  <svg class="spark-svg" id="svg_{cid}" viewBox="0 0 220 62" preserveAspectRatio="none"></svg>'
                    f'  <div class="spark-axis" id="ax_{cid}"><span></span><span></span><span></span></div>'
                    f'</div>'
                )

            # Barra de Mínimo e Máximo das últimas 52 semanas
            w52_html = ""
            low52, high52 = m.get("low_52w"), m.get("high_52w")
            if low52 is not None and high52 is not None and high52 >= low52:
                pct_pos = ((m["last"] - low52) / (high52 - low52) * 100.0) if high52 > low52 else 50.0
                pct_pos = max(0.0, min(100.0, pct_pos))
                dec = 0 if m["unit"] == "pts" else 2
                pfx = f"{m['unit']} " if m["unit"] in ("R$", "US$") else ""
                sfx = "%" if is_bcb else ""
                w52_html = (
                    f'<div class="range-52w">'
                    f'  <div class="range-52w-labels">'
                    f'    <span>Mín 52s: <strong>{pfx}{fmt_br(low52, dec)}{sfx}</strong></span>'
                    f'    <span>Máx 52s: <strong>{pfx}{fmt_br(high52, dec)}{sfx}</strong></span>'
                    f'  </div>'
                    f'  <div class="range-track"><div class="range-fill" style="width:{pct_pos:.1f}%"></div>'
                    f'  <div class="range-dot" style="left:{pct_pos:.1f}%"></div></div>'
                    f'</div>'
                )

            anom_badge = '<span class="badge-anom">OSCILAÇÃO FORTE</span>' if m["flag"] == "OSCILAÇÃO FORTE" else ""
            cards_html.append(f"""
                <div class="kpi-card">
                  <div class="kpi-top"><span class="kpi-name">{html.escape(m['name'])}</span>{anom_badge}</div>
                  <div class="kpi-val">{val_str}</div>
                  <div class="kpi-sub {chg_cls}" id="sub_{cid}">{sub_str}</div>
                  {chart_block}
                  {w52_html}
                </div>
            """)

        market_sections_html.append(f"""
            <div class="mkt-group">
              <div class="mkt-group-title">{html.escape(g_name)}</div>
              <div class="kpi-grid">{''.join(cards_html)}</div>
            </div>
        """)

    js_data_blob = json.dumps(js_series_map, ensure_ascii=False)

    sent_map = {"Positivo": "positivo", "Negativo": "negativo", "Neutro": "neutro"}

    def render_story(a):
        sent_cls = sent_map.get(a["sentiment"], "neutro")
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
              <span class="pill-score">Impacto {a['impact_score']}/5</span>
            </div>
            <a class="story-title" href="{html.escape(a['url'])}" target="_blank" rel="noopener">{html.escape(a['title'])}</a>
            <p class="story-why">{html.escape(a['why_it_matters'])}</p>
            <div class="story-actions">
              <a class="read-btn" href="{html.escape(a['url'])}" target="_blank" rel="noopener">Ler matéria completa no {html.escape(a['source'])} &#8599;</a>
            </div>
          </div>
        </div>
        """

    high_html = "\n".join(render_story(a) for a in high_impact) or "<p class='muted'>Nenhum alerta de alto impacto identificado nesta rodada.</p>"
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
            f"<td>{st['high']}</td><td>{st['noise']}</td><td><strong>{fmt_br(sig_rate, 1)}%</strong></td></tr>"
        )

    page = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Mercado Hoje">
<meta name="theme-color" content="#0f2540">
<title>Briefing de Mercado &amp; Macro — {run_record['run_date']}</title>
<style>
  :root {{
    --navy: #0f2540; --blue: #2563eb; --bg: #f4f6f9; --card: #ffffff;
    --text: #1e293b; --muted: #64748b; --border: #e2e8f0;
    --green: #15803d; --green-bg: #dcfce7; --red: #b91c1c; --red-bg: #fee2e2;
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

  .period-bar {{ display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 10px; margin: 18px 0 8px; background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 10px 16px; }}
  .period-label {{ font-size: 12.5px; font-weight: 700; color: var(--navy); }}
  .period-btns {{ display: flex; gap: 6px; }}
  .p-btn {{ border: 1px solid var(--border); background: #f8fafc; color: #334155; font-size: 12px; font-weight: 700; padding: 5px 12px; border-radius: 999px; cursor: pointer; transition: all 0.15s; }}
  .p-btn:hover {{ background: #e2e8f0; }}
  .p-btn.active {{ background: var(--navy); color: #fff; border-color: var(--navy); }}

  .mkt-group {{ margin: 14px 0 18px; }}
  .mkt-group-title {{ font-size: 12px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.6px; color: var(--blue); margin: 0 0 8px 2px; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(225px, 1fr)); gap: 12px; }}
  .kpi-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px 16px; box-shadow: 0 2px 6px rgba(15,37,64,0.05); display: flex; flex-direction: column; }}
  .kpi-top {{ display: flex; justify-content: space-between; align-items: center; gap: 6px; }}
  .kpi-name {{ font-size: 11.5px; font-weight: 700; text-transform: uppercase; color: var(--muted); letter-spacing: 0.4px; }}
  .kpi-val {{ font-size: 21px; font-weight: 700; color: var(--navy); margin: 4px 0 2px; }}
  .kpi-sub {{ font-size: 11.5px; font-weight: 600; margin-bottom: 4px; }}
  .pos {{ color: var(--green); }} .neg {{ color: var(--red); }} .neutral {{ color: var(--muted); }}
  .badge-anom {{ background: var(--red-bg); color: var(--red); font-size: 9px; font-weight: 800; padding: 2px 6px; border-radius: 4px; }}
  .spark-wrap {{ margin-top: 2px; position: relative; }}
  .spark-hover {{ font-size: 10.5px; font-weight: 700; color: var(--navy); min-height: 15px; text-align: right; }}
  .spark-svg {{ width: 100%; height: 60px; display: block; overflow: visible; cursor: crosshair; }}
  .spark-axis {{ display: flex; justify-content: space-between; font-size: 10px; color: var(--muted); margin-top: 2px; font-weight: 600; }}
  .macro-tag {{ margin: 8px 0; padding: 8px 10px; background: #f8fafc; border-radius: 8px; font-size: 11px; color: var(--muted); font-weight: 600; text-align: center; }}
  .range-52w {{ margin-top: auto; padding-top: 9px; border-top: 1px solid #f1f5f9; }}
  .range-52w-labels {{ display: flex; justify-content: space-between; font-size: 10px; color: var(--muted); margin-bottom: 5px; }}
  .range-52w-labels strong {{ color: #334155; }}
  .range-track {{ position: relative; height: 5px; background: #e2e8f0; border-radius: 999px; }}
  .range-fill {{ position: absolute; left: 0; top: 0; bottom: 0; background: #93c5fd; border-radius: 999px; }}
  .range-dot {{ position: absolute; top: 50%; width: 9px; height: 9px; background: var(--navy); border: 2px solid #fff; border-radius: 50%; transform: translate(-50%, -50%); box-shadow: 0 0 0 1px var(--navy); }}

  .brief-grid {{ display: grid; grid-template-columns: 1.45fr 1fr; gap: 16px; margin-bottom: 22px; }}
  @media (max-width: 780px) {{ .brief-grid {{ grid-template-columns: 1fr; }} }}
  .panel {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }}
  .panel h2 {{ margin: 0 0 10px; font-size: 14.5px; color: var(--navy); text-transform: uppercase; letter-spacing: 0.4px; }}
  .radar-panel {{ background: #f0fdf4; border-color: #bbf7d0; }}
  .radar-panel h2 {{ color: #166534; }}

  .section-title {{ font-size: 16px; font-weight: 700; color: var(--navy); margin: 24px 0 12px; }}
  .story-card {{ background: var(--card); border: 1px solid var(--border); border-left: 4px solid var(--navy); border-radius: 12px; padding: 14px; margin-bottom: 14px; display: flex; gap: 16px; align-items: stretch; box-shadow: 0 2px 6px rgba(15,37,64,0.04); }}
  .story-thumb-link {{ flex: 0 0 210px; display: block; border-radius: 8px; overflow: hidden; background: #0f2540; text-decoration: none; }}
  .story-thumb {{ width: 100%; height: 100%; min-height: 132px; max-height: 168px; object-fit: cover; display: block; }}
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
  .pill-sent.positivo {{ background: var(--green-bg); color: var(--green); }}
  .pill-sent.negativo {{ background: var(--red-bg); color: var(--red); }}
  .pill-sent.neutro {{ background: #f1f5f9; color: #475569; }}
  .story-title {{ display: block; font-size: 16px; font-weight: 700; color: var(--navy); text-decoration: none; margin-bottom: 6px; }}
  .story-title:hover {{ color: var(--blue); text-decoration: underline; }}
  .story-why {{ margin: 0 0 12px; font-size: 14px; color: #334155; }}
  .story-actions {{ margin-top: auto; }}
  .read-btn {{ display: inline-block; background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; font-size: 12.5px; font-weight: 700; padding: 6px 12px; border-radius: 8px; text-decoration: none; }}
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
      <h1>Briefing Diário de Mercado &amp; Macro</h1>
      <span class="mode-pill">{html.escape(run_record['mode'])} &bull; {run_record['run_timestamp']}</span>
    </div>
    <p class="header-sub">{html.escape(mode_desc)} &nbsp;|&nbsp; Motor IA: <strong>{html.escape(run_record['ai_engine'])}</strong></p>
    <div class="funnel-bar">
      <div class="funnel-chip">Manchetes Brutas: <strong>{run_record['raw_articles']}</strong></div>
      <div class="funnel-chip">Após Deduplicação: <strong>{run_record['after_dedup']}</strong></div>
      <div class="funnel-chip">Alto Impacto: <strong>{run_record['high_impact']}</strong></div>
      <div class="funnel-chip">Ruído Filtrado: <strong>{fmt_br(run_record['noise_reduction_pct'], 1)}%</strong></div>
    </div>
  </div>

  <div class="period-bar">
    <span class="period-label">Indicadores de Mercado &mdash; Período de Análise:</span>
    <div class="period-btns">
      <button class="p-btn active" data-range="1D">1D (Dia)</button>
      <button class="p-btn" data-range="5D">5D</button>
      <button class="p-btn" data-range="1M">1M</button>
      <button class="p-btn" data-range="6M">6M</button>
      <button class="p-btn" data-range="1A">1A</button>
    </div>
  </div>

  {''.join(market_sections_html)}

  <div class="brief-grid">
    <div class="panel">
      <h2>Panorama Executivo (Dados Verificados)</h2>
      <p style="margin:0; font-size:14px;">{html.escape(run_record['executive_brief'])}</p>
    </div>
    <div class="panel radar-panel">
      <h2>Radar Macro &amp; Economia Real</h2>
      <p style="margin:0; font-size:14px;">{html.escape(run_record['macro_radar'])}</p>
    </div>
  </div>

  <div class="section-title">Principais Notícias de Alto Impacto ({len(high_impact)})</div>
  {high_html}

  <div class="bottom-grid">
    <div class="panel">
      <h2>Radar Secundário (Monitorar)</h2>
      <ul class="monitor-list">{mon_html or '<li class="muted">Nenhum item secundário nesta rodada.</li>'}</ul>
    </div>
    <div class="panel">
      <h2>Qualidade das Fontes (Sinal vs. Ruído)</h2>
      <table>
        <thead><tr><th>Portal</th><th>Triadas</th><th>Alto Imp.</th><th>Ruído</th><th>Sinal %</th></tr></thead>
        <tbody>{''.join(src_rows)}</tbody>
      </table>
    </div>
  </div>

  <div class="footer">
    Dados Determinísticos (AwesomeAPI + Yahoo Finance + Banco Central) + 7 Portais Brasileiros + IA Multi-Provedor (R$ 0/mês)<br>
    <a href="Market_Intelligence_Log.xlsx" style="color:#2563eb; font-weight:600; text-decoration:none;">Baixar Planilha Analítica Histórica (.xlsx)</a>
  </div>
</div>
<script>
(function() {{
  const ASSETS = {js_data_blob};
  const RANGE_N = {{ "1D": 5, "5D": 5, "1M": 22, "6M": 126, "1A": 365 }};

  function fmtVal(v, unit) {{
    const dec = unit === "pts" ? 0 : 2;
    const s = Number(v).toLocaleString("pt-BR", {{ minimumFractionDigits: dec, maximumFractionDigits: dec }});
    return (unit === "R$" || unit === "US$") ? (unit + " " + s) : (s + " pts");
  }}

  function renderChart(cid, rangeKey) {{
    const meta = ASSETS[cid];
    if (!meta || !meta.series || meta.series.length < 2) return;
    const all = meta.series;
    const nTake = RANGE_N[rangeKey] || 5;
    const slice = all.slice(-Math.min(nTake, all.length));
    const vals = slice.map(p => p[1]);
    const first = vals[0], last = vals[vals.length - 1];
    const chg = rangeKey === "1D" ? meta.chg_1d : (first ? ((last - first) / first) * 100 : 0);

    // Atualizar subtítulo de variação
    const subEl = document.getElementById("sub_" + cid);
    if (subEl) {{
      const arrow = chg > 0 ? "▲" : (chg < 0 ? "▼" : "•");
      const sign = chg >= 0 ? "+" : "";
      subEl.className = "kpi-sub " + (chg > 0 ? "pos" : (chg < 0 ? "neg" : "neutral"));
      subEl.innerHTML = arrow + " " + sign + chg.toFixed(2).replace(".", ",") + "% (" + rangeKey + ") &nbsp;&bull;&nbsp; Ref. " + meta.as_of;
    }}

    const vmin = Math.min(...vals), vmax = Math.max(...vals);
    const span = (vmax - vmin) > 0 ? (vmax - vmin) : 1;
    const w = 220, h = 62, padX = 5, padT = 7, padB = 7;
    const plotW = w - 2 * padX, plotH = h - padT - padB;
    const isUp = chg >= 0;
    const stroke = isUp ? "#16a34a" : "#dc2626";
    const fillTop = isUp ? "#22c55e" : "#ef4444";

    const pts = slice.map((p, i) => {{
      const x = padX + (i / (slice.length - 1)) * plotW;
      const y = padT + (1 - (p[1] - vmin) / span) * plotH;
      return [x, y, p[0], p[1]];
    }});
    const lineStr = pts.map(p => p[0].toFixed(1) + "," + p[1].toFixed(1)).join(" ");
    const areaStr = pts[0][0].toFixed(1) + "," + (h - padB) + " " + lineStr + " " + pts[pts.length - 1][0].toFixed(1) + "," + (h - padB);
    const baseY = pts[0][1].toFixed(1);
    const endP = pts[pts.length - 1];
    const gradId = "g_" + cid + "_" + rangeKey;

    const svg = document.getElementById("svg_" + cid);
    svg.innerHTML =
      '<defs><linearGradient id="' + gradId + '" x1="0" y1="0" x2="0" y2="1">' +
      '<stop offset="0%" stop-color="' + fillTop + '" stop-opacity="0.28"/>' +
      '<stop offset="100%" stop-color="' + fillTop + '" stop-opacity="0.02"/>' +
      '</linearGradient></defs>' +
      '<line x1="' + padX + '" y1="' + baseY + '" x2="' + (w - padX) + '" y2="' + baseY + '" stroke="#94a3b8" stroke-width="1" stroke-dasharray="3,3" opacity="0.6"/>' +
      '<polygon points="' + areaStr + '" fill="url(#' + gradId + ')"/>' +
      '<polyline points="' + lineStr + '" fill="none" stroke="' + stroke + '" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>' +
      '<circle cx="' + endP[0].toFixed(1) + '" cy="' + endP[1].toFixed(1) + '" r="3.4" fill="' + stroke + '"/>' +
      '<line id="cl_' + cid + '" x1="0" y1="' + padT + '" x2="0" y2="' + (h - padB) + '" stroke="#0f2540" stroke-width="1" stroke-dasharray="2,2" opacity="0"/>' +
      '<circle id="cd_' + cid + '" cx="0" cy="0" r="3.8" fill="#0f2540" opacity="0"/>';

    const ax = document.getElementById("ax_" + cid);
    if (ax) {{
      const chg5 = first ? ((last - first) / first) * 100 : 0;
      const lblMid = rangeKey === "1D" ? "Últimos 5D (" + (chg5 >= 0 ? "+" : "") + chg5.toFixed(1).replace(".", ",") + "%)" : ("Período " + rangeKey);
      ax.innerHTML = "<span>" + slice[0][0] + "</span><span>" + lblMid + "</span><span>" + slice[slice.length - 1][0] + "</span>";
    }}

    const hov = document.getElementById("hov_" + cid);
    svg.onmousemove = svg.ontouchmove = function(ev) {{
      const rect = svg.getBoundingClientRect();
      const clientX = ev.touches ? ev.touches[0].clientX : ev.clientX;
      const rel = Math.max(0, Math.min(1, (clientX - rect.left) / rect.width));
      const idx = Math.round(rel * (pts.length - 1));
      const pt = pts[idx];
      const cl = document.getElementById("cl_" + cid);
      const cd = document.getElementById("cd_" + cid);
      if (cl && cd) {{
        cl.setAttribute("x1", pt[0].toFixed(1)); cl.setAttribute("x2", pt[0].toFixed(1)); cl.setAttribute("opacity", "0.55");
        cd.setAttribute("cx", pt[0].toFixed(1)); cd.setAttribute("cy", pt[1].toFixed(1)); cd.setAttribute("opacity", "1");
      }}
      if (hov) hov.textContent = pt[2] + ": " + fmtVal(pt[3], meta.unit);
    }};
    svg.onmouseleave = svg.ontouchend = function() {{
      const cl = document.getElementById("cl_" + cid);
      const cd = document.getElementById("cd_" + cid);
      if (cl) cl.setAttribute("opacity", "0");
      if (cd) cd.setAttribute("opacity", "0");
      if (hov) hov.innerHTML = "&nbsp;";
    }};
  }}

  function setGlobalRange(rk) {{
    document.querySelectorAll(".p-btn").forEach(b => b.classList.toggle("active", b.dataset.range === rk));
    Object.keys(ASSETS).forEach(cid => renderChart(cid, rk));
  }}

  document.querySelectorAll(".p-btn").forEach(btn => {{
    btn.addEventListener("click", () => setGlobalRange(btn.dataset.range));
  }});

  setGlobalRange("1D");
}})();
</script>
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
# CAMADA 4B: PLANILHA HISTÓRICA EXCEL EM PORTUGUÊS (100% FÓRMULAS)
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
    ws_dash.title = "1_Dashboard_Analitico"
    ws_runs = wb.create_sheet("2_Historico_Diario")
    ws_audit = wb.create_sheet("3_Auditoria_Noticias")
    ws_mkt = wb.create_sheet("4_Cotacoes_Atuais")

    ws_dash.sheet_properties.tabColor = NAVY
    ws_runs.sheet_properties.tabColor = ACCENT_BLUE
    ws_audit.sheet_properties.tabColor = "166534"
    ws_mkt.sheet_properties.tabColor = MUTED_TXT

    runs = history.get("runs", [])
    all_articles = history.get("articles", [])

    # TAB 2: 2_Historico_Diario
    run_headers = [
        "Data", "Sessão", "Dólar (R$)", "Ibovespa", "S&P 500", "Brent (US$)", "Selic (%)",
        "Brutas", "Após Dedup", "Alto Impacto", "Ruído Filtrado %", "Motor IA",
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
    for i, w in enumerate([13, 24, 12, 13, 12, 13, 11, 12, 12, 13, 16, 28], start=1):
        ws_runs.column_dimensions[get_column_letter(i)].width = w

    # TAB 3: 3_Auditoria_Noticias
    aud_headers = [
        "Data", "Portal", "Categoria", "Nota (1-5)", "Nível", "Sentimento", "Manchete", "Resumo / Por que importa", "URL Original"
    ]
    for c, h in enumerate(aud_headers, start=1):
        ws_audit.cell(1, c, h)
    style_hdr(ws_audit, 1, 1, len(aud_headers), bg="166534", height=28)

    for idx, a in enumerate(all_articles, start=2):
        ws_audit.cell(idx, 1, a["run_date"])
        ws_audit.cell(idx, 2, a["source"])
        ws_audit.cell(idx, 3, a["category"])
        ws_audit.cell(idx, 4, a["impact_score"])
        ws_audit.cell(idx, 5, a["tier"])
        ws_audit.cell(idx, 6, a["sentiment"])
        ws_audit.cell(idx, 7, a["title"])
        ws_audit.cell(idx, 8, a["why_it_matters"])
        ws_audit.cell(idx, 9, a["url"])
        for c in range(1, 10):
            ws_audit.cell(idx, c).font = Font(name=FONT_FAMILY, size=9)
            ws_audit.cell(idx, c).border = thin_border
            if c in (1, 4, 5, 6):
                ws_audit.cell(idx, c).alignment = Alignment(horizontal="center")

    last_aud_row = max(len(all_articles) + 1, 2)
    ws_audit.conditional_formatting.add(
        f"E2:E{last_aud_row}",
        CellIsRule(operator="equal", formula=['"Alto Impacto"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(color=GREEN_TXT, bold=True)),
    )
    ws_audit.conditional_formatting.add(
        f"E2:E{last_aud_row}",
        CellIsRule(operator="equal", formula=['"Monitorar"'], fill=PatternFill("solid", fgColor=AMBER_BG), font=Font(color=AMBER_TXT, bold=True)),
    )
    ws_audit.freeze_panes = "A2"
    ws_audit.auto_filter.ref = f"A1:I{last_aud_row}"
    for i, w in enumerate([12, 20, 22, 11, 14, 12, 48, 50, 36], start=1):
        ws_audit.column_dimensions[get_column_letter(i)].width = w

    # TAB 4: 4_Cotacoes_Atuais
    mkt_headers = ["Símbolo", "Indicador", "Grupo", "Último Valor", "Unidade", "Var. 1D (%)", "Var. 5D (%)", "Mín. 52 Sem", "Máx. 52 Sem", "Alerta", "Data Ref."]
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
        ws_mkt.cell(idx, 8, m.get("low_52w")).number_format = "#,##0.00"
        ws_mkt.cell(idx, 9, m.get("high_52w")).number_format = "#,##0.00"
        ws_mkt.cell(idx, 10, m["flag"])
        ws_mkt.cell(idx, 11, m["as_of"])
        for c in range(1, 12):
            if c != 2:
                ws_mkt.cell(idx, c).font = Font(name=FONT_FAMILY, size=10)
            ws_mkt.cell(idx, c).border = thin_border
            if c in (1, 5, 10, 11):
                ws_mkt.cell(idx, c).alignment = Alignment(horizontal="center")

    for i, w in enumerate([13, 24, 22, 14, 10, 13, 13, 14, 14, 18, 14], start=1):
        ws_mkt.column_dimensions[get_column_letter(i)].width = w

    # TAB 1: 1_Dashboard_Analitico
    ws_dash.views.sheetView[0].showGridLines = False
    ws_dash.merge_cells("B2:I2")
    ws_dash["B2"] = "INTELIGÊNCIA DE MERCADO — DASHBOARD ANALÍTICO & QUALIDADE DAS FONTES"
    ws_dash["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color=WHITE)
    ws_dash["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 34

    ws_dash.merge_cells("B3:I3")
    ws_dash["B3"] = "7 Portais Brasileiros | Funil Sinal vs. Ruído | Cascata Multi-Provedor R$ 0/mês"
    ws_dash["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=DARK_SLATE)
    ws_dash["B3"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws_dash["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 22

    kpis = [
        ("B", "C", "TOTAL DE EXECUÇÕES", f"=COUNTA('2_Historico_Diario'!$A$2:$A${last_run_row})", "#,##0", NAVY),
        ("D", "E", "MÉDIA RUÍDO FILTRADO", f"=IFERROR(AVERAGE('2_Historico_Diario'!$K$2:$K${last_run_row}),0)", "0.0%", "166534"),
        ("F", "G", "MANCHETES COLETADAS", f"=SUM('2_Historico_Diario'!$H$2:$H${last_run_row})", "#,##0", ACCENT_BLUE),
        ("H", "I", "MÉDIA ALTO IMPACTO/DIA", f"=IFERROR(AVERAGE('2_Historico_Diario'!$J$2:$J${last_run_row}),0)", "0.0", DARK_SLATE),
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

    ws_dash.merge_cells("B9:I9")
    ws_dash["B9"] = "1. RANKING DE QUALIDADE DOS PORTAIS BRASILEIROS (SINAL VS. RUÍDO)"
    ws_dash["B9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_dash["B9"].border = bottom_navy
    ws_dash.row_dimensions[9].height = 24

    src_headers = ["Portal", "Região", "Triadas", "Alto Impacto", "Monitorar", "Ruído", "Taxa de Sinal (%)", "Nota Média"]
    for idx, h in enumerate(src_headers, start=2):
        ws_dash.cell(10, idx, h)
    style_hdr(ws_dash, 10, 2, 9, bg=NAVY, height=24)

    for i, feed in enumerate(cfg["rss_feeds"]):
        r = 11 + i
        ws_dash.row_dimensions[r].height = 21
        ws_dash.cell(r, 2, feed["name"]).font = Font(name=FONT_FAMILY, size=10, bold=True)
        ws_dash.cell(r, 3, feed["region"]).alignment = Alignment(horizontal="center")
        ws_dash.cell(r, 4, f"=COUNTIF('3_Auditoria_Noticias'!$B$2:$B${last_aud_row},B{r})").number_format = "#,##0"
        ws_dash.cell(r, 5, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$B$2:$B${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$E$2:$E${last_aud_row},"Alto Impacto")').number_format = "#,##0"
        ws_dash.cell(r, 6, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$B$2:$B${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$E$2:$E${last_aud_row},"Monitorar")').number_format = "#,##0"
        ws_dash.cell(r, 7, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$B$2:$B${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$E$2:$E${last_aud_row},"Ruído")').number_format = "#,##0"
        ws_dash.cell(r, 8, f"=IFERROR(E{r}/D{r},0)").number_format = "0.0%"
        ws_dash.cell(r, 9, f"=IFERROR(SUMIF('3_Auditoria_Noticias'!$B$2:$B${last_aud_row},B{r},'3_Auditoria_Noticias'!$D$2:$D${last_aud_row})/D{r},0)").number_format = "0.00"
        for c in range(2, 10):
            if c != 2:
                ws_dash.cell(r, c).font = Font(name=FONT_FAMILY, size=10)
                ws_dash.cell(r, c).alignment = Alignment(horizontal="center")
            ws_dash.cell(r, c).border = thin_border
            if i % 2 == 1:
                ws_dash.cell(r, c).fill = PatternFill("solid", fgColor=SOFT_GRAY)

    sr_tot = 11 + len(cfg["rss_feeds"])
    ws_dash.row_dimensions[sr_tot].height = 23
    ws_dash.cell(sr_tot, 2, "TOTAL / MÉDIA GERAL")
    ws_dash.cell(sr_tot, 3, "Brasil")
    ws_dash.cell(sr_tot, 4, f"=SUM(D11:D{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 5, f"=SUM(E11:E{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 6, f"=SUM(F11:F{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 7, f"=SUM(G11:G{sr_tot-1})").number_format = "#,##0"
    ws_dash.cell(sr_tot, 8, f"=IFERROR(E{sr_tot}/D{sr_tot},0)").number_format = "0.0%"
    ws_dash.cell(sr_tot, 9, f"=IFERROR(AVERAGE('3_Auditoria_Noticias'!$D$2:$D${last_aud_row}),0)").number_format = "0.00"
    for c in range(2, 10):
        cell = ws_dash.cell(sr_tot, c)
        cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.border = thin_border
        if c > 2:
            cell.alignment = Alignment(horizontal="center")

    sec2_title = sr_tot + 3
    sec2_hdr = sec2_title + 1
    sec2_start = sec2_hdr + 1
    sec2_end = sec2_start + len(cfg["controlled_categories"]) - 1

    ws_dash.merge_cells(f"B{sec2_title}:I{sec2_title}")
    ws_dash[f"B{sec2_title}"] = "2. DISTRIBUIÇÃO POR TEMA FINANCEIRO"
    ws_dash[f"B{sec2_title}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_dash[f"B{sec2_title}"].border = bottom_navy
    ws_dash.row_dimensions[sec2_title].height = 24

    cat_headers = ["Categoria", "Total Triadas", "Alto Impacto", "Positivo", "Negativo", "Neutro", "% do Sinal", "Nota Média"]
    for idx, h in enumerate(cat_headers, start=2):
        ws_dash.cell(sec2_hdr, idx, h)
    style_hdr(ws_dash, sec2_hdr, 2, 9, bg=DARK_SLATE, height=24)

    for i, cat in enumerate(cfg["controlled_categories"]):
        r = sec2_start + i
        ws_dash.row_dimensions[r].height = 21
        ws_dash.cell(r, 2, cat).font = Font(name=FONT_FAMILY, size=10, bold=True)
        ws_dash.cell(r, 3, f"=COUNTIF('3_Auditoria_Noticias'!$C$2:$C${last_aud_row},B{r})").number_format = "#,##0"
        ws_dash.cell(r, 4, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$C$2:$C${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$E$2:$E${last_aud_row},"Alto Impacto")').number_format = "#,##0"
        ws_dash.cell(r, 5, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$C$2:$C${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$F$2:$F${last_aud_row},"Positivo")').number_format = "#,##0"
        ws_dash.cell(r, 6, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$C$2:$C${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$F$2:$F${last_aud_row},"Negativo")').number_format = "#,##0"
        ws_dash.cell(r, 7, f'=COUNTIFS(\'3_Auditoria_Noticias\'!$C$2:$C${last_aud_row},B{r},\'3_Auditoria_Noticias\'!$F$2:$F${last_aud_row},"Neutro")').number_format = "#,##0"
        ws_dash.cell(r, 8, f"=IFERROR(D{r}/SUM($D${sec2_start}:$D${sec2_end}),0)").number_format = "0.0%"
        ws_dash.cell(r, 9, f"=IFERROR(SUMIF('3_Auditoria_Noticias'!$C$2:$C${last_aud_row},B{r},'3_Auditoria_Noticias'!$D$2:$D${last_aud_row})/C{r},0)").number_format = "0.00"
        for c in range(2, 10):
            if c != 2:
                ws_dash.cell(r, c).font = Font(name=FONT_FAMILY, size=10)
                ws_dash.cell(r, c).alignment = Alignment(horizontal="center")
            ws_dash.cell(r, c).border = thin_border
            if i % 2 == 1:
                ws_dash.cell(r, c).fill = PatternFill("solid", fgColor=SOFT_GRAY)

    chart_row = sec2_end + 3
    ch1 = BarChart()
    ch1.type = "col"
    ch1.grouping = "stacked"
    ch1.title = "Qualidade das Fontes: Alto Impacto vs. Monitorar vs. Ruído"
    ch1.style = 10
    ch1.add_data(Reference(ws_dash, min_col=5, max_col=7, min_row=10, max_row=sr_tot - 1), titles_from_data=True)
    ch1.set_categories(Reference(ws_dash, min_col=2, min_row=11, max_row=sr_tot - 1))
    ch1.width, ch1.height, ch1.legend.position = 16.0, 9.0, "t"
    ws_dash.add_chart(ch1, f"B{chart_row}")

    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.title = "Notícias Triadas & Alto Impacto por Categoria"
    ch2.style = 11
    ch2.add_data(Reference(ws_dash, min_col=3, max_col=4, min_row=sec2_hdr, max_row=sec2_end), titles_from_data=True)
    ch2.set_categories(Reference(ws_dash, min_col=2, min_row=sec2_start, max_row=sec2_end))
    ch2.width, ch2.height, ch2.legend.position = 16.0, 9.0, "t"
    ws_dash.add_chart(ch2, f"F{chart_row}")

    for i, w in enumerate([3, 22, 14, 15, 13, 12, 12, 16, 15], start=1):
        ws_dash.column_dimensions[get_column_letter(i)].width = w

    wb.save(EXCEL_LOG)
    os.makedirs(DOCS_DIR, exist_ok=True)
    shutil.copy2(EXCEL_LOG, DOCS_EXCEL)


def send_optional_email(run_record: dict):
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
                f'Abrir Briefing Mobile Interativo &rarr;</a></div>'
            )
            html_body = html_body.replace("<body>", f"<body>{banner}", 1)
        msg = MIMEMultipart("alternative")
        msg["Subject"] = f"Briefing de Mercado ({run_record['run_date']}) — {run_record['high_impact']} Destaques"
        msg["From"] = gmail_user
        msg["To"] = email_to
        msg.attach(MIMEText(html_body, "html", "utf-8"))
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as server:
            server.login(gmail_user, gmail_pass)
            server.sendmail(gmail_user, [email_to], msg.as_string())
        print(f"      [EMAIL] Briefing enviado para {email_to}!")
    except Exception as e:
        print(f"      [WARN] Envio de e-mail ignorado: {e}")


def main():
    load_dotenv()
    cfg = load_json(CONFIG_PATH, {})
    now = datetime.datetime.now(BRT_TZ)
    run_date = now.strftime("%Y-%m-%d")
    mode_name, mode_desc = detect_session_mode(now)

    print("============================================================")
    print(f" Briefing Diário de Mercado & Macro | {run_date} ({mode_name})")
    print("============================================================")

    market_data = collect_market_data(cfg)
    dedup_articles, funnel = collect_and_dedup_news(cfg)
    triage = run_multi_provider_triage(dedup_articles, market_data, cfg, mode_name)
    classified_articles = merge_triage_results(dedup_articles, triage, cfg["controlled_categories"])

    high_n = sum(1 for a in classified_articles if a["tier"] == "Alto Impacto")
    noise_red = (1.0 - (high_n / funnel["raw_count"])) * 100.0 if funnel["raw_count"] else 0.0

    m_lookup = {m["symbol"]: m["last"] for m in market_data}
    run_record = {
        "run_date": run_date,
        "run_timestamp": now.strftime("%d/%m/%Y %H:%M BRT"),
        "mode": mode_name,
        "ai_engine": triage.get("ai_engine", "Desconhecido"),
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
        "macro_radar": triage.get("macro_radar", ""),
    }

    history = load_json(HISTORY_PATH, {"runs": [], "articles": []})
    # Limpa registros antigos em inglês se houver mudança de idioma de schema
    history["runs"] = [r for r in history["runs"] if r["run_date"] != run_date and "macro_radar" in r]
    history["runs"].append(run_record)
    valid_dates = {r["run_date"] for r in history["runs"]}
    history["articles"] = [a for a in history["articles"] if a["run_date"] != run_date and a["run_date"] in valid_dates]
    for a in classified_articles:
        entry = dict(a)
        entry["run_date"] = run_date
        history["articles"].append(entry)
    save_json(HISTORY_PATH, history)

    print("[4/4] Gerando Briefing HTML Mobile (PT-BR) & Planilha Excel...")
    build_html_brief(run_record, market_data, classified_articles, mode_desc, cfg)
    build_excel_tracker(history, market_data, cfg)
    send_optional_email(run_record)

    print("\n=== CONCLUÍDO ===")
    print(f"  Motor IA : {run_record['ai_engine']}")
    print(f"  Funil    : {funnel['raw_count']} brutas -> {funnel['after_dedup']} únicas -> {high_n} Alto Impacto ({noise_red:.1f}% ruído filtrado)")
    print(f"  HTML     : {HTML_LATEST}")
    print(f"  Mobile   : {DOCS_INDEX}")
    print(f"  Excel    : {EXCEL_LOG}")


if __name__ == "__main__":
    main()
