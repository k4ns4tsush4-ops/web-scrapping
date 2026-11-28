"""
Saint-Gobain Full-Year Results Scraper & ETL Pipeline Integrado (v3)
===================================================================
Integrado com o projeto de análise financeira da Saint-Gobain:
  - Ponto 1 (Filtro Expandido): Baixa tanto os Press Releases anuais (FY, EN)
    quanto os Consolidated Financial Statements / Financial Reports (EN) para
    capturar DRE/Fluxo de Caixa E Balanço Patrimonial (Ativo/Passivo Circulante, Caixa).
  - Ponto 2 (Mapeamento e Nomes): Exporta diretamente para o schema exato de
    `metricas_e_margens_2020_2025.xlsx` (aba "Métricas e Margens"), preservando
    históricos existentes (upsert por Ano) e calculando margens/liquidez.
  - Ponto 3 (Compatibilidade e Rastreabilidade): Converte (unpivot/melt) as
    tabelas extraídas para o formato longo de `Dados_padronizados_corrigidos.xlsx`
    (aba "dados padronizados") e `dados_padronizado.xlsx` (para o
    `tratamento_de_valores.py`), alimentando automaticamente as pastas do projeto.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import re
import time
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import pandas as pd
import pdfplumber
from bs4 import BeautifulSoup
from openpyxl.utils import get_column_letter
from playwright.sync_api import BrowserContext, Error as PlaywrightError, Page, sync_playwright

# ---------------------------------------------------------------------------
# Configurações e Caminhos do Projeto
# ---------------------------------------------------------------------------
BASE_URL = "https://www.saint-gobain.com/en/finance/financial-results"
ALLOWED_DOMAIN = "saint-gobain.com"

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent if SCRIPT_DIR.name.startswith("1.") else SCRIPT_DIR

DATA_DIR = SCRIPT_DIR / "saint_gobain_data"
PDF_DIR = DATA_DIR / "pdfs"
OUTPUT_DIR = DATA_DIR / "output"
BROWSER_PROFILE_DIR = DATA_DIR / ".browser_profile"
STATE_FILE = DATA_DIR / "processed_state.json"

# Pastas de destino integradas ao repositório do Drive
STAGE1_DIR = PROJECT_ROOT / "1.Extração de valores fundamentais"
STAGE2_DIR = PROJECT_ROOT / "2.Tratamento de valores"
DASHBOARD_DATA_DIR = PROJECT_ROOT / "5.Dashboard_Streamlit" / "data"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("saint_gobain_scraper")


@dataclass
class PdfDocument:
    url: str
    title: str
    year: int | None
    period: str
    doc_type: str  # "Press Release" ou "Financial Statements"
    filename: str
    sha256: str = ""
    local_path: str = ""
    discovered_at: str = ""
    processed_at: str = ""


# ---------------------------------------------------------------------------
# Utilitários de classificação (Ponto 1: Press Release FY + Financial Statements)
# ---------------------------------------------------------------------------
def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_")
    return cleaned[:160] or "document.pdf"


def infer_fiscal_year(link_text: str, section_context: str, url: str) -> int | None:
    """
    Identifica o ano fiscal real do documento anual.
    Ex.: 'CP_Resultats_2025_VA_t.pdf' ou 'Press release on February 26, 2026' -> 2025.
    """
    url_match = re.search(r"(?:resultats?|results?|fy|comptes|statements?|report)[_-]?(20\d{2})", url, re.I)
    if url_match:
        return int(url_match.group(1))

    feb_match = re.search(r"(?:february|feb|march|mar|january|jan)\s+\d{1,2},?\s+(20\d{2})", link_text, re.I)
    if feb_match:
        return int(feb_match.group(1)) - 1

    url_date_match = re.search(r"(20\d{2})[_-]0[123][_-]\d{2}", url)
    if url_date_match:
        return int(url_date_match.group(1)) - 1

    ctx_match = re.search(r"(20\d{2})\s+(?:results|annual|full[\s-]?year|financial)", section_context, re.I)
    if ctx_match:
        return int(ctx_match.group(1))

    all_years = re.findall(r"(20\d{2})", f"{url} {link_text} {section_context}")
    return int(all_years[0]) if all_years else None


def classify_annual_document(link_text: str, section_context: str, url: str) -> str | None:
    """
    PONTO 1 — Filtro Expandido:
    Retorna:
      - "Press Release" para comunicados anuais (Full-Year, EN) -> DRE, EBITDA, FCF, Dívida.
      - "Financial Statements" para demonstrações financeiras consolidadas anuais (EN) -> Balanço (Ativo/Passivo Circulante, Caixa).
      - None para qualquer outro documento (francês, H1, Q1, Q3, 9M, slides, áudio, etc.).
    """
    link_low = link_text.lower()
    url_low = url.lower()

    # 1. Excluir idiomas diferentes de inglês (francês)
    if (
        "communiqu" in link_low
        or "le lien est externe" in link_low
        or "comptes" in link_low
        or "rapport" in link_low
        or re.search(r"[_-](vf|fr|fra)(?:[_.-]|$)", url_low)
        or ("resultats" in url_low and "_vf" in url_low)
    ):
        return None

    # 2. Excluir períodos intermediários (H1, Q1, Q3, 9M) e materiais não tabulares
    excluded_keywords = (
        "presentation",
        "slides",
        "deck",
        "workbook",
        "urd",
        "universal registration",
        "transcript",
        "webcast",
        "video",
        "audio",
        "replay",
        "first-half",
        "first half",
        "half-year",
        "half year",
        "half yearly",
        "h1 ",
        " h1",
        "q1 ",
        " q1",
        "q3 ",
        " q3",
        "9m",
        "nine-month",
        "nine month",
        "first-quarter",
        "third-quarter",
        "sales for",
        "outlook",
        "privacy",
        "chatbot",
        "egypte",
    )
    if any(k in link_low for k in excluded_keywords):
        return None

    if re.search(
        r"(?:^|[/_-])(presentation|slides|deck|h1|s1|q1|q3|t1|t3|9m|9mois|rapport|comptes|urd|ca_)(?:[/_.-]|$)",
        url_low,
    ):
        return None

    # 3. Verificar se é Demonstração Financeira Consolidada Anual (Balanço Patrimonial)
    is_fin_statements = any(
        k in link_low
        for k in (
            "consolidated financial statements",
            "financial statements",
            "annual financial report",
            "financial report",
        )
    ) or bool(re.search(r"(?:financial[_-]statements?|consolidated[_-]accounts?|financial[_-]report)", url_low))

    if is_fin_statements:
        return "Financial Statements"

    # 4. Verificar se é Press Release Anual (Full-Year)
    is_press_release = (
        "press release" in link_low
        or "cp_resultats" in url_low
        or "cp_fy" in url_low
        or "resultats20" in url_low
        or "results20" in url_low
        or "com_presse" in url_low
        or "com_press" in url_low
    )
    if not is_press_release:
        return None

    is_annual = bool(
        re.search(r"(january|jan|february|feb|march|mar)", link_low)
        or re.search(r"(?:resultats?|results?|fy)[_-]?20\d{2}", url_low)
        or re.search(r"20\d{2}[_-]0[123][_-]\d{2}", url_low)
    )
    return "Press Release" if is_annual else None


def load_state(state_file: Path = STATE_FILE) -> dict[str, dict[str, Any]]:
    if state_file.exists():
        return json.loads(state_file.read_text(encoding="utf-8"))
    return {"documents": {}}


def save_state(state: dict[str, dict[str, Any]], state_file: Path = STATE_FILE) -> None:
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------------
# Descoberta e Download via Playwright
# ---------------------------------------------------------------------------
def extract_full_year_pdfs_from_html(html: str, base_url: str = BASE_URL) -> list[PdfDocument]:
    soup = BeautifulSoup(html, "html.parser")
    found: dict[str, PdfDocument] = {}

    for anchor in soup.find_all("a", href=True):
        href = anchor["href"].strip()
        abs_url = urljoin(base_url, href)
        parsed = urlparse(abs_url)

        if ALLOWED_DOMAIN not in parsed.netloc or not parsed.path.lower().endswith(".pdf"):
            continue

        link_text = " ".join(anchor.get_text(" ", strip=True).split())
        section_context = ""
        parent = anchor.find_parent(["article", "section", "div", "li", "tr"])
        if parent:
            section_context = " ".join(parent.get_text(" ", strip=True).split())[:400]

        doc_type = classify_annual_document(link_text, section_context, abs_url)
        if not doc_type:
            continue

        year = infer_fiscal_year(link_text, section_context, abs_url)
        title = re.sub(r"\s*\(link is external\)\s*", "", link_text, flags=re.I).strip() or Path(parsed.path).name
        raw_name = Path(parsed.path).name
        type_slug = "PR" if doc_type == "Press Release" else "FS"
        prefix = f"{year}_FY_{type_slug}_" if year else f"FY_{type_slug}_"
        filename = sanitize_filename(f"{prefix}{raw_name}")

        if abs_url not in found:
            found[abs_url] = PdfDocument(
                url=abs_url,
                title=title,
                year=year,
                period="FY",
                doc_type=doc_type,
                filename=filename,
                discovered_at=utc_now_iso(),
            )

    return sorted(found.values(), key=lambda d: (d.year or 0, d.doc_type, d.filename), reverse=True)


def safe_page_content(page: Page, retries: int = 5) -> str:
    for _ in range(retries):
        try:
            return page.content()
        except PlaywrightError:
            time.sleep(1.0)
    return ""


def wait_for_cloudflare(page: Page, timeout_sec: int = 60) -> None:
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        try:
            title = (page.title() or "").lower()
            content = (page.content() or "").lower()
        except PlaywrightError:
            time.sleep(1.5)
            continue

        is_challenge = (
            "just a moment" in title
            or "verifying your browser" in title
            or "checking your browser before allowing access" in content
            or "enable javascript and cookies to continue" in content
        )
        if not is_challenge and len(content) > 1000:
            try:
                page.wait_for_load_state("domcontentloaded", timeout=15000)
            except PlaywrightError:
                pass
            return
        time.sleep(2)
    raise TimeoutError("Tempo esgotado aguardando verificação do Cloudflare. Execute com --headed.")


def expand_year_tabs(page: Page) -> list[str]:
    initial_html = safe_page_content(page)
    html_snapshots = [initial_html] if initial_html else []

    for cookie_sel in [
        "button:has-text('Accept all')",
        "button:has-text('Accept All')",
        "button#onetrust-accept-btn-handler",
    ]:
        try:
            btn = page.locator(cookie_sel).first
            if btn.is_visible(timeout=1200):
                btn.click()
                time.sleep(0.4)
                break
        except Exception:
            pass

    selects = page.locator("select")
    for i in range(selects.count()):
        sel = selects.nth(i)
        options = sel.locator("option")
        for j in range(options.count()):
            val = options.nth(j).get_attribute("value")
            txt = (options.nth(j).inner_text() or "").strip()
            if val and re.search(r"20\d{2}", f"{val} {txt}"):
                try:
                    sel.select_option(val)
                    time.sleep(0.8)
                    snap = safe_page_content(page)
                    if snap:
                        html_snapshots.append(snap)
                except Exception:
                    pass

    clickable_selectors = [
        "[role='tab']",
        "button[aria-expanded='false']",
        "summary",
        "button:has-text('20')",
        "button:has-text('Load more')",
        "button:has-text('Show more')",
    ]
    clicked_labels: set[str] = set()
    for css in clickable_selectors:
        loc = page.locator(css)
        count = min(loc.count(), 30)
        for idx in range(count):
            el = loc.nth(idx)
            try:
                if not el.is_visible(timeout=400):
                    continue
                label = " ".join((el.inner_text() or "").split())
                if not label or label in clicked_labels:
                    continue
                if (
                    re.search(r"20\d{2}", label)
                    or re.search(r"(more|all|results)", label, re.I)
                    or css in ("[role='tab']", "button[aria-expanded='false']", "summary")
                ):
                    clicked_labels.add(label)
                    el.click(timeout=1500)
                    time.sleep(0.7)
                    snap = safe_page_content(page)
                    if snap:
                        html_snapshots.append(snap)
            except Exception:
                continue

    return html_snapshots


def download_pdf_with_context(context: BrowserContext, url: str, dest_path: Path) -> bool:
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    resp = context.request.get(
        url,
        headers={
            "Referer": BASE_URL,
            "Accept": "application/pdf,application/octet-stream,*/*",
        },
        timeout=60000,
    )
    if resp.status != 200:
        logger.warning("Falha HTTP %s ao baixar %s", resp.status, url)
        return False

    body = resp.body()
    if not body[:8].startswith(b"%PDF"):
        logger.warning("Conteúdo recebido não é um PDF válido (%s)", url)
        return False

    dest_path.write_bytes(body)
    return True


def discover_and_download_pdfs(headed: bool = False, min_year: int | None = None) -> list[PdfDocument]:
    BROWSER_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    state = load_state()

    discovered_docs: dict[str, PdfDocument] = {}

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_PROFILE_DIR),
            headless=not headed,
            accept_downloads=True,
            ignore_default_args=["--enable-automation"],
            args=["--disable-blink-features=AutomationControlled"],
            viewport={"width": 1440, "height": 900},
        )
        try:
            page = context.pages[0] if context.pages else context.new_page()
            logger.info("Acessando %s", BASE_URL)
            page.goto(BASE_URL, wait_until="domcontentloaded", timeout=60000)
            wait_for_cloudflare(page, timeout_sec=90 if headed else 45)
            time.sleep(1.5)

            snapshots = expand_year_tabs(page)
            for html in snapshots:
                for doc in extract_full_year_pdfs_from_html(html, BASE_URL):
                    if min_year and doc.year and doc.year < min_year:
                        continue
                    discovered_docs[doc.url] = doc

            logger.info("Documentos anuais encontrados (PR + Financial Statements): %d", len(discovered_docs))

            for url, doc in discovered_docs.items():
                existing = state["documents"].get(url)
                dest_path = PDF_DIR / doc.filename

                if existing and Path(existing.get("local_path", "")).exists():
                    doc.sha256 = existing["sha256"]
                    doc.local_path = existing["local_path"]
                    doc.processed_at = existing.get("processed_at", "")
                    state["documents"][url] = asdict(doc)
                    continue

                logger.info("Baixando [%s | %s]: %s", doc.year, doc.doc_type, doc.filename)
                ok = download_pdf_with_context(context, url, dest_path)
                if ok:
                    doc.local_path = str(dest_path)
                    doc.sha256 = file_sha256(dest_path)
                    state["documents"][url] = asdict(doc)
                    save_state(state)
                else:
                    logger.error("Não foi possível baixar: %s", url)
        finally:
            context.close()

    return list(discovered_docs.values())


# ---------------------------------------------------------------------------
# Limpeza e Normalização Inteligente de Tabelas do pdfplumber
# ---------------------------------------------------------------------------
def _clean_cell_lines(cell: str | None) -> list[str]:
    if not cell:
        return []
    lines = [" ".join(line.split()) for line in str(cell).splitlines()]
    return [ln for ln in lines if ln]


def _has_metric_value(cells: list[str]) -> bool:
    for c in cells[1:]:
        cleaned = c.strip()
        if not cleaned:
            continue
        if re.fullmatch(r"20\d{2}(?:\s*\(.*\))?", cleaned):
            continue
        if re.search(r"\d", cleaned) or cleaned in ("---", "n.s.", "n/a", "-"):
            return True
    return False


def clean_and_normalize_table(raw_table: list[list[str | None]]) -> tuple[list[str], list[list[str]]]:
    if not raw_table:
        return [], []

    max_cols = max(len(r) for r in raw_table)
    padded = [list(r) + [None] * (max_cols - len(r)) for r in raw_table]
    non_empty_col_indices = [
        c_idx for c_idx in range(max_cols) if any((row[c_idx] or "").strip() for row in padded)
    ]
    if not non_empty_col_indices:
        return [], []

    trimmed = [[row[c_idx] for c_idx in non_empty_col_indices] for row in padded]
    trimmed = [r for r in trimmed if any((c or "").strip() for c in r)]
    if not trimmed:
        return [], []

    first_data_idx = 0
    for idx, row in enumerate(trimmed):
        flat_row = [" ".join((c or "").split()) for c in row]
        if idx > 0 and _has_metric_value(flat_row):
            first_data_idx = idx
            break
    else:
        first_data_idx = 1 if len(trimmed) > 1 else 0

    header_rows = trimmed[:first_data_idx]
    body_rows = trimmed[first_data_idx:]

    num_cols = len(trimmed[0])
    col_names: list[str] = []
    seen_names: dict[str, int] = {}
    for c_idx in range(num_cols):
        parts = []
        for h_row in header_rows:
            txt = " ".join((h_row[c_idx] or "").split())
            if txt and txt not in parts:
                parts.append(txt)
        name = " ".join(parts).strip()
        if not name:
            name = "Metric" if c_idx == 0 else f"Column_{c_idx}"
        if name in seen_names:
            seen_names[name] += 1
            name = f"{name}_{seen_names[name]}"
        else:
            seen_names[name] = 1
        col_names.append(name)

    expanded_rows: list[list[str]] = []
    for row in body_rows:
        cell_lines = [_clean_cell_lines(c) for c in row]
        max_lines = max((len(lines) for lines in cell_lines), default=0)
        if max_lines == 0:
            continue

        if max_lines > 1:
            for line_i in range(max_lines):
                new_row = [lines[line_i] if line_i < len(lines) else "" for lines in cell_lines]
                if any(new_row):
                    expanded_rows.append(new_row)
        else:
            flat = [lines[0] if lines else "" for lines in cell_lines]
            if flat[0] and all(not v for v in flat[1:]) and expanded_rows and any(expanded_rows[-1][1:]):
                if flat[0][0].islower() or flat[0].startswith("("):
                    expanded_rows[-1][0] = f"{expanded_rows[-1][0]} {flat[0]}".strip()
                    continue
            expanded_rows.append(flat)

    cleaned_body = [r for r in expanded_rows if any(cell.strip() for cell in r)]
    valid_cols = [c_idx for c_idx in range(num_cols) if any(r[c_idx].strip() for r in cleaned_body)]
    final_headers = [col_names[c_idx] for c_idx in valid_cols]
    final_rows = [[r[c_idx] for c_idx in valid_cols] for r in cleaned_body]

    return final_headers, final_rows


# ---------------------------------------------------------------------------
# Extração de KPIs Consolidados + Balanço (Ponto 1 & Ponto 2)
# ---------------------------------------------------------------------------
def parse_number_clean(raw: str | None) -> float | None:
    if not raw:
        return None
    s = str(raw).strip()
    # Trata parênteses contábeis como negativo: (511) -> -511
    is_neg = s.startswith("(") and s.endswith(")")
    m = re.search(r"([+-]?\d[\d,.\s]*)", s)
    if not m:
        return None
    token = m.group(1).replace(" ", "").replace(",", "")
    try:
        val = round(float(token), 2)
        return -abs(val) if is_neg else val
    except ValueError:
        return None


def extract_kpis_from_tables_and_text(
    normalized_tables: list[tuple[int, int, str, list[str], list[list[str]]]],
    full_text: str,
    fiscal_year: int | None,
) -> dict[str, float | None]:
    """
    Extrai tanto os indicadores de DRE/Fluxo de Caixa (Press Release) quanto os
    indicadores de Balanço Patrimonial (Financial Statements) para o ano fiscal.
    """
    kpis: dict[str, float | None] = {
        "Sales": None,
        "Operating Income": None,
        "EBITDA": None,
        "NET INCOME": None,
        "CURRENT ASSETS": None,
        "Current Liabilities": None,
        "Cash and cash equivalents": None,
        "Operational Working Capital Reported": None,
        # Extras úteis para auditoria
        "free_cash_flow_eur_m": None,
        "net_debt_eur_m": None,
        "roce_pct": None,
        "like_for_like_growth_pct": None,
    }

    target_year_str = str(fiscal_year) if fiscal_year else ""

    for page_num, tbl_idx, section_name, headers, rows in normalized_tables:
        # Press releases concentram resumos nas primeiras 10 páginas; Financial Statements têm balanço até ~pág 20
        if page_num > 25:
            continue

        year_col_idx: int | None = None
        if target_year_str:
            for idx, h in enumerate(headers):
                if target_year_str in h and "%" not in h.lower() and "change" not in h.lower():
                    year_col_idx = idx
                    break
        if year_col_idx is None:
            for idx in range(1, len(headers)):
                if re.search(r"20\d{2}", headers[idx]) and "change" not in headers[idx].lower():
                    year_col_idx = idx
                    break
        # Fallback para tabelas de balanço onde o ano aparece na primeira linha de dados (ex.: "(in € millions) | 2025 | 2024")
        if year_col_idx is None and rows:
            for idx, cell in enumerate(rows[0][1:], start=1):
                if target_year_str and target_year_str in cell:
                    year_col_idx = idx
                    break
            if year_col_idx is None and len(headers) >= 2:
                year_col_idx = 1

        lfl_col_idx: int | None = None
        for idx, h in enumerate(headers):
            if "like-for-like" in h.lower():
                lfl_col_idx = idx
                break

        if year_col_idx is None:
            continue

        for r in rows:
            label = re.sub(r"\s*\([0-9.]+\)\s*$", "", r[0].lower().strip()).strip()
            val_str = r[year_col_idx] if year_col_idx < len(r) else ""
            val = parse_number_clean(val_str)
            if val is None:
                continue

            # DRE & Fluxo de Caixa
            if label in ("sales", "consolidated sales", "net sales") and kpis["Sales"] is None and val > 10000:
                kpis["Sales"] = val
                if lfl_col_idx and lfl_col_idx < len(r):
                    kpis["like_for_like_growth_pct"] = parse_number_clean(r[lfl_col_idx])
            elif label == "operating income" and kpis["Operating Income"] is None and val > 500:
                kpis["Operating Income"] = val
            elif label == "ebitda" and kpis["EBITDA"] is None and val > 1000:
                kpis["EBITDA"] = val
            elif label in ("net income", "consolidated net income", "net attributable income", "recurring net income") and val > 200:
                # Prioriza o lucro líquido consolidado (Net income) se disponível, usando recurring como fallback
                if kpis["NET INCOME"] is None or "recurring" not in label:
                    kpis["NET INCOME"] = val
            elif label.startswith("free cash flow") and "conversion" not in label and kpis["free_cash_flow_eur_m"] is None and val > 300:
                kpis["free_cash_flow_eur_m"] = val
            elif "consolidated net debt" in label and kpis["net_debt_eur_m"] is None and val > 1000:
                kpis["net_debt_eur_m"] = val
            elif label == "roce" and kpis["roce_pct"] is None:
                kpis["roce_pct"] = val

            # Balanço Patrimonial (Financial Statements)
            elif label in ("current assets", "total current assets") and kpis["CURRENT ASSETS"] is None and val > 5000:
                kpis["CURRENT ASSETS"] = val
            elif label in ("current liabilities", "total current liabilities") and kpis["Current Liabilities"] is None and val > 5000:
                kpis["Current Liabilities"] = val
            elif label in ("cash and cash equivalents", "cash & cash equivalents") and kpis["Cash and cash equivalents"] is None and val > 1000:
                kpis["Cash and cash equivalents"] = val
            elif label in ("operating working capital", "operational working capital") and kpis["Operational Working Capital Reported"] is None:
                kpis["Operational Working Capital Reported"] = val

    # Fallback via regex no texto inicial para campos de DRE faltantes
    head_text = re.sub(r"\s+", " ", full_text[:15000])
    fallback_patterns = {
        "Sales": (r"(?:sales|revenue)\s+(?:of|reached|at|stood\s+at)?\s*€?\s*([\d.,]+)\s*(billion|bn|million|m)", 10000),
        "Operating Income": (r"operating\s+income\s+(?:of|reached|at|stood\s+at)?\s*€?\s*([\d.,]+)\s*(billion|bn|million|m)", 500),
        "EBITDA": (r"ebitda\s+(?:of|reached|at|stood\s+at)?\s*€?\s*([\d.,]+)\s*(billion|bn|million|m)", 1000),
        "NET INCOME": (r"(?:recurring\s+)?net\s+income\s+(?:of|reached|at|stood\s+at)?\s*€?\s*([\d.,]+)\s*(billion|bn|million|m)", 200),
    }

    for key, (pat, min_threshold) in fallback_patterns.items():
        if kpis[key] is not None:
            continue
        m = re.search(pat, head_text, re.I)
        if m:
            val = parse_number_clean(m.group(1))
            if val is not None:
                if m.lastindex and m.lastindex >= 2 and m.group(2).lower() in ("billion", "bn"):
                    val = round(val * 1000.0, 2)
                if val >= min_threshold:
                    kpis[key] = val

    return kpis


# ---------------------------------------------------------------------------
# Parse de um PDF completo (com contexto de seção para rastreabilidade)
# ---------------------------------------------------------------------------
def infer_page_section(page_text: str) -> str:
    for line in page_text.splitlines()[:8]:
        clean = " ".join(line.split()).strip()
        if any(
            kw in clean.lower()
            for kw in (
                "consolidated balance sheet",
                "consolidated income statement",
                "consolidated statement of cash flows",
                "key figures",
                "financial highlights",
                "operating income",
            )
        ):
            return clean.lower()
    return "tabela_extraida"


def parse_single_pdf(doc: PdfDocument) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    pdf_path = Path(doc.local_path)
    all_pages_text: list[str] = []
    normalized_tables: list[tuple[int, int, str, list[str], list[list[str]]]] = []
    table_rows_flat: list[dict[str, Any]] = []

    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)
        for page_idx, page in enumerate(pdf.pages, start=1):
            txt = page.extract_text() or ""
            all_pages_text.append(txt)
            section_name = infer_page_section(txt)

            raw_tables = page.extract_tables() or []
            for tbl_idx, raw_table in enumerate(raw_tables, start=1):
                headers, rows = clean_and_normalize_table(raw_table)
                if not rows:
                    continue

                normalized_tables.append((page_idx, tbl_idx, section_name, headers, rows))
                col_headers_joined = " | ".join(headers)

                for row_idx, r in enumerate(rows, start=1):
                    record: dict[str, Any] = {
                        "fiscal_year": doc.year,
                        "doc_type": doc.doc_type,
                        "document_title": doc.title,
                        "pdf_filename": doc.filename,
                        "page_number": page_idx,
                        "table_index": tbl_idx,
                        "section_name": section_name,
                        "row_index": row_idx,
                        "headers": headers,
                        "table_columns": col_headers_joined,
                        "metric": r[0],
                        "values": r[1:],
                    }
                    for c_idx in range(1, len(r)):
                        record[f"val_{c_idx}"] = r[c_idx]
                    table_rows_flat.append(record)

    combined_text = "\n".join(all_pages_text)
    kpis = extract_kpis_from_tables_and_text(normalized_tables, combined_text, doc.year)

    summary_record: dict[str, Any] = {
        "Ano": doc.year,
        "doc_type": doc.doc_type,
        "document_title": doc.title,
        "pdf_filename": doc.filename,
        "source_url": doc.url,
        "page_count": page_count,
        "tables_extracted": len(normalized_tables),
        **kpis,
        "sha256": doc.sha256,
        "extracted_at": utc_now_iso(),
    }
    return summary_record, table_rows_flat


# ---------------------------------------------------------------------------
# PONTO 2 & PONTO 3: Adaptadores de Schema para o Dashboard e Tratamento
# ---------------------------------------------------------------------------
def build_standardized_long_df(all_table_rows: list[dict[str, Any]]) -> pd.DataFrame:
    """
    PONTO 3 — Converte (unpivot/melt) as linhas tabulares extraídas pelo scraper
    para o schema exato de `Dados_padronizados_corrigidos.xlsx` (aba 'dados padronizados')
    e `dados_padronizado.xlsx` (usado pelo `tratamento_de_valores.py`).
    """
    long_records: list[dict[str, Any]] = []
    reg_id = 1

    for row in all_table_rows:
        headers = row.get("headers", [])
        values = row.get("values", [])
        raw_metric = str(row.get("metric", "")).strip()

        # Extrair nota de referência entre parênteses no final, ex: "goodwill (6.1)"
        nota_match = re.search(r"(\([0-9.]+\)(?:\s*\([0-9.]+\))*)\s*$", raw_metric)
        nota_ref = nota_match.group(1) if nota_match else ""
        campo_limpo = re.sub(r"\s*(\([0-9.]+\))+\s*$", "", raw_metric).strip().lower()

        # Detectar unidade a partir do cabeçalho da tabela
        table_cols_low = str(row.get("table_columns", "")).lower()
        if "%" in table_cols_low:
            default_unit = "%"
        elif "€m" in table_cols_low or "eur" in table_cols_low or "million" in table_cols_low:
            default_unit = "eur milhoes"
        else:
            default_unit = "eur milhoes"

        for col_pos, val_str in enumerate(values, start=1):
            val_clean = str(val_str or "").strip()
            if not val_clean or val_clean in ("-", "---", "n/a", "n.s."):
                continue

            col_header = headers[col_pos] if col_pos < len(headers) else "nao_informado"
            unit = "%" if "%" in val_clean else default_unit
            num_val = parse_number_clean(val_clean)

            long_records.append(
                {
                    "id_registro": reg_id,
                    "arquivo_origem": row["pdf_filename"],
                    "ano_documento": row["fiscal_year"],
                    "pagina_origem": row["page_number"],
                    "tabela_origem": row["section_name"],
                    "secao_origem": row["section_name"],
                    "ordem_linha_pagina": row["row_index"],
                    "campo_original": campo_limpo,
                    "nota_referencia": nota_ref,
                    "posicao_coluna": col_pos,
                    "cabecalho_coluna": col_header.lower() if col_header else "nao_informado",
                    "valor_original": val_clean,
                    "valor_numerico": num_val,
                    "unidade_original": unit,
                    "observacao_extracao": "extração automática via scrapping.py v3; schema compatibilizado.",
                    "status_validacao": "validado_estruturalmente" if num_val is not None else "revisar_valor",
                    "confianca_extracao": "alta" if num_val is not None else "media",
                }
            )
            reg_id += 1

    return pd.DataFrame(long_records)


def compute_derived_dashboard_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    PONTO 2 — Calcula as colunas derivadas exigidas pelo `metricas_e_margens_2020_2025.xlsx`
    e validadas pelo `utils/data_cleaning.py` do Streamlit.
    """
    out = df.copy()
    out["Ano"] = pd.to_numeric(out["Ano"], errors="coerce")
    out = out.dropna(subset=["Ano"]).copy()
    out["Ano"] = out["Ano"].astype(int)
    out = out.sort_values("Ano").drop_duplicates(subset=["Ano"], keep="last").reset_index(drop=True)

    numeric_cols = [
        "CURRENT ASSETS",
        "Cash and cash equivalents",
        "Current Liabilities",
        "EBITDA",
        "NET INCOME",
        "Operating Income",
        "Sales",
        "Operational Working Capital Reported",
    ]
    for col in numeric_cols:
        if col not in out.columns:
            out[col] = pd.NA
        out[col] = pd.to_numeric(out[col], errors="coerce")

    out["Net Working Capital"] = out["CURRENT ASSETS"] - out["Current Liabilities"]
    out["Margem EBITDA (%)"] = (out["EBITDA"] / out["Sales"]) * 100
    out["Margem Operacional (%)"] = (out["Operating Income"] / out["Sales"]) * 100
    out["Margem Líquida (%)"] = (out["NET INCOME"] / out["Sales"]) * 100
    out["Crescimento Receita YoY (%)"] = out["Sales"].pct_change(fill_method=None) * 100
    out["Liquidez Corrente (x)"] = out["CURRENT ASSETS"] / out["Current Liabilities"]

    ordered_cols = [
        "Ano",
        "CURRENT ASSETS",
        "Cash and cash equivalents",
        "Current Liabilities",
        "EBITDA",
        "NET INCOME",
        "Operating Income",
        "Sales",
        "Net Working Capital",
        "Operational Working Capital Reported",
        "Margem EBITDA (%)",
        "Margem Operacional (%)",
        "Margem Líquida (%)",
        "Crescimento Receita YoY (%)",
        "Liquidez Corrente (x)",
    ]
    return out[ordered_cols]


def merge_and_sync_project_files(
    df_new_kpis: pd.DataFrame,
    df_new_long: pd.DataFrame,
) -> None:
    """
    PONTO 2 & PONTO 3 — Faz o upsert dos anos extraídos sobre a base consolidada
    existente (preservando dados históricos de Balanço 2020–2025) e salva nos
    caminhos esperados pelo Dashboard Streamlit e pelo script de tratamento.
    """
    existing_metrics_candidates = [
        DASHBOARD_DATA_DIR / "metricas_e_margens_2020_2025.xlsx",
        STAGE1_DIR / "metricas_e_margens_2020_2025.xlsx",
    ]
    base_metrics = pd.DataFrame()
    for path in existing_metrics_candidates:
        if path.exists():
            try:
                base_metrics = pd.read_excel(path, sheet_name="Métricas e Margens", engine="openpyxl")
                logger.info("Base histórica carregada de: %s (%d anos)", path, len(base_metrics))
                break
            except Exception as exc:
                logger.warning("Não foi possível ler %s: %s", path, exc)

    if not df_new_kpis.empty:
        # Consolidar por Ano (mesclando Press Release + Financial Statements do mesmo ano)
        scraped_by_year = (
            df_new_kpis.sort_values("doc_type")  # Financial Statements + Press Release
            .groupby("Ano", as_index=False)
            .first()
        )

        if not base_metrics.empty:
            base_metrics["Ano"] = pd.to_numeric(base_metrics["Ano"], errors="coerce")
            base_metrics = base_metrics.dropna(subset=["Ano"]).set_index("Ano")
            scraped_indexed = scraped_by_year.set_index("Ano")

            for yr, row in scraped_indexed.iterrows():
                for col in [
                    "CURRENT ASSETS",
                    "Cash and cash equivalents",
                    "Current Liabilities",
                    "EBITDA",
                    "NET INCOME",
                    "Operating Income",
                    "Sales",
                    "Operational Working Capital Reported",
                ]:
                    val = row.get(col)
                    if pd.notna(val):
                        base_metrics.loc[yr, col] = val

            merged_metrics = compute_derived_dashboard_columns(base_metrics.reset_index())
        else:
            merged_metrics = compute_derived_dashboard_columns(scraped_by_year)
    else:
        merged_metrics = compute_derived_dashboard_columns(base_metrics) if not base_metrics.empty else pd.DataFrame()

    # Salvar `metricas_e_margens_2020_2025.xlsx` nas pastas do projeto
    notas_df = pd.DataFrame(
        [
            {"Item": "Atualização Automática", "Descrição": f"Sincronizado via scrapping.py em {utc_now_iso()}"},
            {"Item": "Net Working Capital", "Descrição": "CURRENT ASSETS - Current Liabilities"},
            {"Item": "Margem EBITDA", "Descrição": "EBITDA / Sales"},
            {"Item": "Margem Operacional", "Descrição": "Operating Income / Sales"},
            {"Item": "Margem Líquida", "Descrição": "NET INCOME / Sales"},
            {"Item": "Liquidez Corrente", "Descrição": "CURRENT ASSETS / Current Liabilities"},
        ]
    )

    target_metrics_paths = [
        OUTPUT_DIR / "metricas_e_margens_atualizado.xlsx",
    ]
    if STAGE1_DIR.exists():
        target_metrics_paths.append(STAGE1_DIR / "metricas_e_margens_2020_2025.xlsx")
    if DASHBOARD_DATA_DIR.exists():
        target_metrics_paths.append(DASHBOARD_DATA_DIR / "metricas_e_margens_2020_2025.xlsx")

    for target_path in target_metrics_paths:
        target_path.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(target_path, engine="openpyxl") as writer:
            merged_metrics.to_excel(writer, sheet_name="Métricas e Margens", index=False)
            notas_df.to_excel(writer, sheet_name="Notas e Fórmulas", index=False)
        logger.info("Planilha de métricas sincronizada: %s", target_path)

    # Salvar base padronizada longa (`Dados_padronizados_corrigidos.xlsx` e `dados_padronizado.xlsx`)
    if not df_new_long.empty:
        existing_raw_candidates = [
            DASHBOARD_DATA_DIR / "Dados_padronizados_corrigidos.xlsx",
            STAGE1_DIR / "Dados_padronizados_corrigidos.xlsx",
        ]
        base_raw = pd.DataFrame()
        for path in existing_raw_candidates:
            if path.exists():
                try:
                    base_raw = pd.read_excel(path, sheet_name="dados padronizados", engine="openpyxl")
                    break
                except Exception:
                    pass

        if not base_raw.empty:
            novos_anos = set(df_new_long["ano_documento"].dropna().unique())
            base_filtrada = base_raw[~base_raw["ano_documento"].isin(novos_anos)]
            merged_raw = pd.concat([base_filtrada, df_new_long], ignore_index=True)
            merged_raw["id_registro"] = range(1, len(merged_raw) + 1)
        else:
            merged_raw = df_new_long

        target_raw_paths = [OUTPUT_DIR / "Dados_padronizados_corrigidos.xlsx"]
        if STAGE1_DIR.exists():
            target_raw_paths.append(STAGE1_DIR / "Dados_padronizados_corrigidos.xlsx")
        if DASHBOARD_DATA_DIR.exists():
            target_raw_paths.append(DASHBOARD_DATA_DIR / "Dados_padronizados_corrigidos.xlsx")
        if STAGE2_DIR.exists():
            target_raw_paths.append(STAGE2_DIR / "dados_padronizado.xlsx")

        for target_path in target_raw_paths:
            target_path.parent.mkdir(parents=True, exist_ok=True)
            with pd.ExcelWriter(target_path, engine="openpyxl") as writer:
                merged_raw.to_excel(writer, sheet_name="dados padronizados", index=False)
            logger.info("Base padronizada sincronizada: %s", target_path)


# ---------------------------------------------------------------------------
# Processamento Consolidado
# ---------------------------------------------------------------------------
def process_all_downloaded_pdfs(reprocess: bool = False, sync_project: bool = True) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    state = load_state()

    valid_docs: list[PdfDocument] = []
    for url, meta in state.get("documents", {}).items():
        title = meta.get("title", "")
        doc_type = classify_annual_document(title, "", url)
        if not doc_type:
            continue
        doc = PdfDocument(**meta)
        doc.year = infer_fiscal_year(doc.title, "", doc.url)
        doc.period = "FY"
        doc.doc_type = doc_type
        doc.title = re.sub(r"\s*\(link is external\)\s*", "", doc.title, flags=re.I).strip()
        valid_docs.append(doc)

    # Deduplicar por (ano fiscal, tipo de documento) mantendo o mais recente
    by_year_type: dict[tuple[int, str], PdfDocument] = {}
    for d in sorted(valid_docs, key=lambda x: x.filename):
        if d.year:
            by_year_type[(d.year, d.doc_type)] = d
    docs = sorted(by_year_type.values(), key=lambda d: (d.year or 0, d.doc_type), reverse=True)

    if not docs:
        logger.warning("Nenhum documento anual (Press Release ou Financial Statements EN) encontrado.")
        return

    logger.info("Processando %d documentos anuais (PR + Financial Statements)...", len(docs))

    kpi_records: list[dict[str, Any]] = []
    all_table_rows: list[dict[str, Any]] = []

    for doc in docs:
        pdf_path = Path(doc.local_path)
        if not pdf_path.exists():
            logger.warning("Arquivo local não encontrado: %s", pdf_path)
            continue

        logger.info("Extraindo [%s | %s]: %s", doc.year, doc.doc_type, pdf_path.name)
        try:
            summary_row, tbl_rows = parse_single_pdf(doc)
            kpi_records.append(summary_row)
            all_table_rows.extend(tbl_rows)
            state["documents"][doc.url]["processed_at"] = utc_now_iso()
            state["documents"][doc.url]["year"] = doc.year
            state["documents"][doc.url]["period"] = "FY"
            state["documents"][doc.url]["doc_type"] = doc.doc_type
        except Exception as exc:
            logger.exception("Erro ao processar %s: %s", pdf_path.name, exc)

    save_state(state)

    kpi_csv_path = OUTPUT_DIR / "saint_gobain_kpis.csv"
    tables_csv_path = OUTPUT_DIR / "saint_gobain_tables.csv"
    xlsx_path = OUTPUT_DIR / "saint_gobain_financials.xlsx"

    df_kpis = pd.DataFrame(kpi_records)
    if not df_kpis.empty:
        df_kpis = df_kpis.sort_values(by=["Ano", "doc_type"], ascending=[False, True])
        df_kpis.to_csv(kpi_csv_path, index=False, encoding="utf-8-sig")

    flat_rows_for_csv = [
        {k: v for k, v in r.items() if k not in ("headers", "values")} for r in all_table_rows
    ]
    df_tables = pd.DataFrame(flat_rows_for_csv)
    if not df_tables.empty:
        df_tables = df_tables.dropna(axis=1, how="all")
        df_tables.to_csv(tables_csv_path, index=False, encoding="utf-8-sig")

    df_long = build_standardized_long_df(all_table_rows)
    df_catalog = pd.DataFrame([asdict(d) for d in docs])

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        (df_kpis if not df_kpis.empty else pd.DataFrame()).to_excel(
            writer, sheet_name="KPIs_Summary", index=False
        )
        (df_tables if not df_tables.empty else pd.DataFrame()).to_excel(
            writer, sheet_name="Extracted_Tables", index=False
        )
        (df_long if not df_long.empty else pd.DataFrame()).to_excel(
            writer, sheet_name="Dados_Padronizados_Long", index=False
        )
        (df_catalog if not df_catalog.empty else pd.DataFrame()).to_excel(
            writer, sheet_name="Documents_Catalog", index=False
        )

        for ws in writer.sheets.values():
            ws.freeze_panes = "A2"
            for col in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 55)

    logger.info("Arquivos brutos/intermediários salvos em: %s", OUTPUT_DIR.resolve())

    if sync_project:
        merge_and_sync_project_files(df_kpis, df_long)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def run_once(headed: bool, min_year: int | None, reprocess: bool, sync_project: bool) -> None:
    if not reprocess:
        discover_and_download_pdfs(headed=headed, min_year=min_year)
    else:
        logger.info("Modo --reprocess ativo: pulando acesso web e processando PDFs locais...")
    process_all_downloaded_pdfs(reprocess=reprocess, sync_project=sync_project)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Scraper integrado Saint-Gobain (Press Release + Financial Statements -> Pipeline & Dashboard)"
    )
    parser.add_argument("--headed", action="store_true", help="Abre o navegador visível.")
    parser.add_argument("--min-year", type=int, default=2020, help="Ano fiscal mínimo (padrão: 2020).")
    parser.add_argument("--reprocess", action="store_true", help="Reprocessa PDFs locais sem acessar a web.")
    parser.add_argument("--no-sync", action="store_true", help="Não sobrescreve as planilhas nas pastas do Dashboard/Etapa 2.")
    parser.add_argument("--watch-hours", type=float, default=0, help="Loop contínuo a cada N horas.")
    args = parser.parse_args()

    sync_project = not args.no_sync

    if args.watch_hours and args.watch_hours > 0:
        interval_sec = int(args.watch_hours * 3600)
        while True:
            try:
                run_once(
                    headed=args.headed,
                    min_year=args.min_year,
                    reprocess=args.reprocess,
                    sync_project=sync_project,
                )
            except Exception as exc:
                logger.exception("Erro no ciclo de monitoramento: %s", exc)
            logger.info("Aguardando %d segundos até a próxima verificação...", interval_sec)
            time.sleep(interval_sec)
    else:
        run_once(
            headed=args.headed,
            min_year=args.min_year,
            reprocess=args.reprocess,
            sync_project=sync_project,
        )


if __name__ == "__main__":
    main()
