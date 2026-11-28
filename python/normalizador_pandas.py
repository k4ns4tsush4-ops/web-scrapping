"""
Normalizador Estrutural Pandas — Saint-Gobain Pipeline
======================================================
Limpa, normaliza e padroniza arquivos CSV e XLSX heterogêneos (linhas vazias,
colunas 'Unnamed', cabeçalhos deslocados, células concatenadas e formatos
numéricos mistos) para compatibilidade total com `scrapping_compat.py`,
`tratamento_de_valores.py` e o Dashboard Streamlit.
"""

from __future__ import annotations

import argparse
import io
import logging
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd

logger = logging.getLogger("normalizador_pandas")

# ---------------------------------------------------------------------------
# Aliases de colunas esperados pelo pipeline Saint-Gobain
# ---------------------------------------------------------------------------
METRICS_CANONICAL_COLUMNS: dict[str, list[str]] = {
    "Ano": ["ano", "year", "fiscal_year", "ano_documento", "exercicio", "fy"],
    "CURRENT ASSETS": ["current assets", "total current assets", "ativo circulante", "ativos circulantes"],
    "Cash and cash equivalents": [
        "cash and cash equivalents",
        "cash & cash equivalents",
        "caixa e equivalentes",
        "caixa e equivalentes de caixa",
    ],
    "Current Liabilities": [
        "current liabilities",
        "total current liabilities",
        "passivo circulante",
        "passivos circulantes",
    ],
    "EBITDA": ["ebitda", "adjusted ebitda"],
    "NET INCOME": [
        "net income",
        "consolidated net income",
        "net attributable income",
        "recurring net income",
        "lucro liquido",
    ],
    "Operating Income": ["operating income", "ebit", "resultado operacional"],
    "Sales": ["sales", "consolidated sales", "net sales", "revenue", "receita", "vendas"],
    "Operational Working Capital Reported": [
        "operational working capital reported",
        "operational working capital",
        "operating working capital",
        "capital de giro operacional",
    ],
}

LONG_SCHEMA_COLUMNS = [
    "id_registro",
    "arquivo_origem",
    "ano_documento",
    "pagina_origem",
    "tabela_origem",
    "secao_origem",
    "ordem_linha_pagina",
    "campo_original",
    "nota_referencia",
    "posicao_coluna",
    "cabecalho_coluna",
    "valor_original",
    "valor_numerico",
    "unidade_original",
    "observacao_extracao",
    "status_validacao",
    "confianca_extracao",
]


@dataclass
class CleaningReport:
    source_name: str
    sheet_name: str
    original_rows: int = 0
    original_cols: int = 0
    cleaned_rows: int = 0
    cleaned_cols: int = 0
    empty_rows_removed: int = 0
    empty_cols_removed: int = 0
    unnamed_cols_fixed: int = 0
    header_row_promoted: int = 0
    columns_split: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Utilitários de texto e números (locale-aware)
# ---------------------------------------------------------------------------
def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_column_label(raw: Any) -> str:
    txt = re.sub(r"[\r\n\t]+", " ", str(raw or "")).strip()
    return txt


def parse_number_locale(raw: Any) -> float | None:
    """
    Converte strings numéricas nos formatos EN (46,568.50), PT/EU (46.568,50),
    percentuais (14,3%) e negativos contábeis ((511)) para float.
    """
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return None
    if isinstance(raw, (int, float)):
        return round(float(raw), 4)

    s = str(raw).strip()
    if not s or s.lower() in ("nan", "none", "null", "n/a", "n.s.", "-", "---", "—"):
        return None
    if any(sep in s for sep in ("|", ";", "/")):
        return None

    is_neg = (s.startswith("(") and s.endswith(")")) or s.startswith("-")
    cleaned = s.replace("\xa0", " ")
    cleaned = re.sub(r"^(?:EUR|USD|BRL|€|\$)\s*", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s*(?:%|€|\$|m|bn|million|billion|eur)\.?$", "", cleaned, flags=re.I)
    cleaned = cleaned.strip("() ")
    if not re.fullmatch(r"[+-]?\d[\d.,\s]*", cleaned):
        return None

    token = cleaned.replace(" ", "")
    if not token:
        return None

    # Heurística de separador decimal vs milhar
    has_dot = "." in token
    has_comma = "," in token
    if has_dot and has_comma:
        # O último separador é o decimal
        if token.rfind(",") > token.rfind("."):
            token = token.replace(".", "").replace(",", ".")
        else:
            token = token.replace(",", "")
    elif has_comma:
        parts = token.split(",")
        # Ex: "46,568" (milhar EN) vs "14,3" ou "46,56" (decimal PT/EU)
        if len(parts) == 2 and len(parts[1]) in (1, 2):
            token = token.replace(",", ".")
        elif len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            token = token.replace(",", "")
        else:
            token = token.replace(",", ".")
    elif has_dot:
        parts = token.split(".")
        if len(parts) > 2 and all(len(p) == 3 for p in parts[1:]):
            token = token.replace(".", "")

    try:
        val = round(float(token), 4)
        return -abs(val) if is_neg else val
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Limpeza estrutural de DataFrame bruto (sem cabeçalho confiável)
# ---------------------------------------------------------------------------
def _is_blank_value(val: Any) -> bool:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return True
    s = str(val).strip()
    if not s:
        return True
    if s.lower() in ("nan", "none", "null"):
        return True
    if re.fullmatch(r"[-=_*~.\s]{3,}", s):
        return True
    return False


def _is_data_cell(val: str) -> bool:
    if not val:
        return False
    if parse_number_locale(val) is not None and not re.fullmatch(r"20\d{2}", val):
        return True
    parts = [p for p in re.split(r"\s*[|;\t]\s*|\s{2,}", val) if p]
    if len(parts) >= 2:
        num_parts = [p for p in parts if parse_number_locale(p) is not None and not re.fullmatch(r"20\d{2}", p)]
        if len(num_parts) >= (len(parts) + 1) // 2:
            return True
    return False


def _detect_header_row(df_raw: pd.DataFrame, max_scan: int = 15) -> int:
    """
    Identifica o índice da linha que melhor representa o cabeçalho real,
    parando ao encontrar a primeira linha de dados numéricos.
    """
    best_idx = 0
    best_score = -1.0
    limit = min(len(df_raw), max_scan)

    for idx in range(limit):
        row = df_raw.iloc[idx].tolist()
        non_empty = [normalize_column_label(v) for v in row if not _is_blank_value(v)]
        if len(non_empty) < 2:
            continue

        secondary = [normalize_column_label(v) for v in row[1:] if not _is_blank_value(v)]
        if secondary and (sum(1 for v in secondary if _is_data_cell(v)) / len(secondary)) >= 0.5 and best_score >= 0:
            break

        unique_ratio = len(set(v.lower() for v in non_empty)) / len(non_empty)
        text_tokens = sum(1 for v in non_empty if re.search(r"[A-Za-zÀ-ÿ]", v) and not _is_data_cell(v))
        year_tokens = sum(1 for v in non_empty if re.search(r"\b20\d{2}\b", v) and not _is_data_cell(v))
        numeric_only = sum(1 for v in non_empty if _is_data_cell(v))

        score = (len(non_empty) * 1.5) + (text_tokens * 2.0) + (year_tokens * 2.5) - (numeric_only * 2.2)
        score *= (0.5 + 0.5 * unique_ratio)

        if score > best_score:
            best_score = score
            best_idx = idx

    return best_idx


def _split_concatenated_series(df: pd.DataFrame, report: CleaningReport) -> pd.DataFrame:
    """
    Detecta colunas cujos valores estão concatenados (ex: 'Sales | 46,568 | 47,944',
    '46,568; 47,944', ou múltiplos valores separados por 2+ espaços / tab / barra)
    e expande automaticamente em colunas separadas.
    """
    out = df.copy()
    cols_to_process = list(out.columns)

    for idx_col, col in enumerate(cols_to_process):
        if col not in out.columns:
            continue
        series = out[col].dropna().astype(str).str.strip()
        series = series[series != ""]
        if series.empty:
            continue

        # 1. Separar referência de nota em colunas de métrica: "goodwill (6.1)"
        if idx_col == 0 or any(k in str(col).lower() for k in ("metric", "campo", "descri", "indicador", "item", "conta")):
            has_note = series.str.contains(r"\(\d+(?:\.\d+)*\)\s*$", regex=True).mean()
            if has_note >= 0.15 and "nota_referencia" not in out.columns:
                notes = out[col].astype(str).str.extract(r"(\(\d+(?:\.\d+)*\))\s*$")[0].fillna("")
                out[col] = out[col].astype(str).str.replace(r"\s*\(\d+(?:\.\d+)*\)\s*$", "", regex=True).str.strip()
                insert_pos = out.columns.get_loc(col) + 1
                out.insert(insert_pos, "nota_referencia", notes)
                report.columns_split.append(f"{col} -> ({col}, nota_referencia)")

        # 2. Separar delimitadores explícitos compostos (|, ;, \t, ou 2+ espaços entre números)
        sample = series.head(50)
        delimiter_pattern: str | None = None
        for pat in (r"\s*\|\s*", r"\s*;\s*", r"\t+", r"\s+/\s+", r"\s{2,}"):
            hit_rate = sample.str.contains(pat, regex=True).mean()
            if hit_rate >= 0.40:
                delimiter_pattern = pat
                break

        # Caso especial: múltiplos números juntos na mesma célula separados por espaço
        if delimiter_pattern is None:
            multi_num_rate = sample.str.contains(
                r"^[+-]?\(?\d[\d.,]*\)?%?\s+[+-]?\(?\d[\d.,]*\)?%?", regex=True
            ).mean()
            if multi_num_rate >= 0.40:
                delimiter_pattern = r"\s+"

        if delimiter_pattern:
            split_df = out[col].fillna("").astype(str).str.strip().str.split(delimiter_pattern, expand=True)
            if split_df.shape[1] > 1:
                col_str = str(col)
                # Tenta extrair nomes de cabeçalho preservando termos compostos (separados por 2+ espaços)
                header_pat = r"\s{2,}" if delimiter_pattern == r"\s+" else delimiter_pattern
                header_parts = re.split(header_pat, col_str)
                new_names: list[str] = []
                for idx in range(split_df.shape[1]):
                    candidate = header_parts[idx].strip() if idx < len(header_parts) and header_parts[idx].strip() else f"{col_str}_parte_{idx + 1}"
                    while candidate in out.columns or candidate in new_names:
                        candidate = f"{candidate}_{idx + 1}"
                    new_names.append(candidate)

                split_df.columns = new_names
                for c in split_df.columns:
                    split_df[c] = split_df[c].map(lambda v: pd.NA if _is_blank_value(v) else str(v).strip())

                pos = out.columns.get_loc(col)
                out = out.drop(columns=[col])
                for offset, new_c in enumerate(split_df.columns):
                    out.insert(pos + offset, new_c, split_df[new_c])
                report.columns_split.append(f"{col_str} -> {', '.join(new_names)}")

    return out


def normalize_dataframe_with_pandas(
    df_raw: pd.DataFrame,
    source_name: str = "arquivo",
    sheet_name: str = "Sheet1",
    has_header: bool = False,
) -> tuple[pd.DataFrame, CleaningReport]:
    """
    Pipeline completo de limpeza e normalização estrutural usando pandas:
      1. Converte strings vazias / separadores em pd.NA e remove linhas/colunas 100% vazias.
      2. Promove automaticamente o cabeçalho verdadeiro e corrige colunas 'Unnamed'.
      3. Desmembra colunas concatenadas (delimitadores ou múltiplos valores numéricos).
      4. Normaliza tipos numéricos (EN/PT-BR) e remove linhas residuais vazias.
    """
    report = CleaningReport(
        source_name=source_name,
        sheet_name=sheet_name,
        original_rows=int(df_raw.shape[0]),
        original_cols=int(df_raw.shape[1]),
    )

    if df_raw.empty:
        return pd.DataFrame(), report

    # Se veio com header já lido pelo pandas, preservar como linha 0 para análise uniforme
    if has_header:
        header_row = pd.DataFrame([list(df_raw.columns)], columns=range(df_raw.shape[1]))
        body = df_raw.copy()
        body.columns = range(df_raw.shape[1])
        work = pd.concat([header_row, body], ignore_index=True)
    else:
        work = df_raw.copy()
        work.columns = range(work.shape[1])

    # 1. Padronizar nulos e remover linhas/colunas completamente vazias
    work = work.map(lambda v: pd.NA if _is_blank_value(v) else normalize_column_label(v))
    before_rows = len(work)
    work = work.dropna(how="all").reset_index(drop=True)
    report.empty_rows_removed += before_rows - len(work)

    before_cols = work.shape[1]
    work = work.dropna(axis=1, how="all")
    report.empty_cols_removed += before_cols - work.shape[1]

    if work.empty:
        return pd.DataFrame(), report

    work.columns = range(work.shape[1])

    # 2. Detectar e promover linha de cabeçalho real
    hdr_idx = _detect_header_row(work)
    report.header_row_promoted = hdr_idx
    raw_headers = work.iloc[hdr_idx].tolist()
    body_df = work.iloc[hdr_idx + 1 :].reset_index(drop=True)

    # Caso a próxima linha seja uma linha complementar de unidade/ano (ex: "(in € millions) | 2025 | 2024")
    if not body_df.empty:
        first_body = body_df.iloc[0].tolist()
        year_hits = sum(1 for v in first_body[1:] if pd.notna(v) and re.fullmatch(r"20\d{2}(?:\s*\(.*\))?", str(v)))
        unnamed_hits = sum(1 for h in raw_headers[1:] if pd.isna(h) or str(h).startswith("Unnamed"))
        if year_hits >= 1 and unnamed_hits >= 1:
            merged_headers = []
            for h, sub in zip(raw_headers, first_body):
                h_str = "" if pd.isna(h) else str(h).strip()
                sub_str = "" if pd.isna(sub) else str(sub).strip()
                if h_str.startswith("Unnamed"):
                    h_str = ""
                combined = f"{h_str} {sub_str}".strip() if (h_str and sub_str and sub_str not in h_str) else (sub_str or h_str)
                merged_headers.append(combined)
            raw_headers = merged_headers
            body_df = body_df.iloc[1:].reset_index(drop=True)

    # 3. Corrigir colunas sem nome / Unnamed / duplicadas
    clean_cols: list[str] = []
    seen: dict[str, int] = {}
    for c_idx, h in enumerate(raw_headers):
        h_str = "" if pd.isna(h) else str(h).strip()
        is_unnamed = not h_str or bool(re.match(r"^unnamed:\s*\d+$", h_str, re.I))
        if is_unnamed:
            report.unnamed_cols_fixed += 1
            # Tentar inferir nome semântico pelo conteúdo da coluna
            col_vals = body_df.iloc[:, c_idx].dropna().astype(str) if c_idx < body_df.shape[1] else pd.Series(dtype=str)
            if not col_vals.empty and col_vals.str.fullmatch(r"(?i)(eur|usd|brl|%|€|\$|eur milhoes|eur millions|in € millions)").mean() >= 0.5:
                h_str = "unidade"
            elif c_idx == 0 and not col_vals.empty and col_vals.str.contains(r"[A-Za-zÀ-ÿ]").mean() > 0.5:
                h_str = "campo_metrica"
            else:
                h_str = f"coluna_{c_idx + 1}"

        if h_str in seen:
            seen[h_str] += 1
            h_final = f"{h_str}_{seen[h_str]}"
        else:
            seen[h_str] = 1
            h_final = h_str
        clean_cols.append(h_final)

    body_df.columns = clean_cols

    # Remover novamente linhas e colunas que ficaram 100% vazias após promoção de cabeçalho
    r_before = len(body_df)
    body_df = body_df.dropna(how="all").reset_index(drop=True)
    report.empty_rows_removed += r_before - len(body_df)

    c_before = body_df.shape[1]
    body_df = body_df.dropna(axis=1, how="all")
    report.empty_cols_removed += c_before - body_df.shape[1]

    # 4. Desmembrar colunas concatenadas
    body_df = _split_concatenated_series(body_df, report)
    body_df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in body_df.columns]
    body_df = body_df.map(lambda v: v if pd.isna(v) else re.sub(r"\s+", " ", str(v)).strip())

    # 5. Remover linhas duplicadas exatas ou rodapés soltos sem valores nas demais colunas
    if body_df.shape[1] >= 2:
        non_first_empty = body_df.iloc[:, 1:].isna().all(axis=1)
        first_str = body_df.iloc[:, 0].fillna("").astype(str).str.strip()
        # Mantém apenas linhas que têm ao menos 1 valor nas colunas secundárias OU parecem sub-seções relevantes
        is_noise = non_first_empty & (
            (first_str == "")
            | first_str.str.lower().str.startswith(("source:", "fonte:", "note:", "nota:", "*"))
        )
        if is_noise.any():
            report.empty_rows_removed += int(is_noise.sum())
            body_df = body_df.loc[~is_noise].reset_index(drop=True)

    report.cleaned_rows = int(body_df.shape[0])
    report.cleaned_cols = int(body_df.shape[1])
    return body_df, report


# ---------------------------------------------------------------------------
# Leitura automática de CSV / XLSX com detecção de delimitador e encoding
# ---------------------------------------------------------------------------
def read_csv_auto(source: str | Path | bytes) -> pd.DataFrame:
    raw_bytes = source.read_bytes() if isinstance(source, (str, Path)) and Path(source).exists() else (
        source if isinstance(source, bytes) else Path(source).read_bytes()
    )
    decoded: str | None = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            decoded = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        decoded = raw_bytes.decode("utf-8", errors="replace")

    # Detectar delimitador dominante nas primeiras linhas não vazias
    sample_lines = [ln for ln in decoded.splitlines()[:20] if ln.strip()]
    best_sep = ","
    best_score = -1
    for sep in (";", ",", "\t", "|"):
        counts = [ln.count(sep) for ln in sample_lines]
        if counts and max(counts) > 0:
            consistent = sum(1 for c in counts if c == counts[0] and c > 0)
            score = consistent * 10 + sum(counts)
            if score > best_score:
                best_score = score
                best_sep = sep

    return pd.read_csv(
        io.StringIO(decoded),
        sep=best_sep,
        header=None,
        dtype=str,
        keep_default_na=False,
        engine="python",
        on_bad_lines="skip",
    )


def map_to_metrics_schema(df: pd.DataFrame) -> pd.DataFrame | None:
    """
    Mapeia um DataFrame normalizado para o schema canônico de
    `metricas_e_margens_2020_2025.xlsx` se as colunas correspondentes forem encontradas.
    """
    if df.empty:
        return None

    col_lookup: dict[str, str] = {}
    for col in df.columns:
        norm = _strip_accents(str(col)).lower().strip()
        col_lookup[norm] = str(col)

    rename_map: dict[str, str] = {}
    for canonical, aliases in METRICS_CANONICAL_COLUMNS.items():
        for alias in aliases:
            if alias in col_lookup:
                rename_map[col_lookup[alias]] = canonical
                break

    if "Ano" not in rename_map.values() or len(rename_map) < 3:
        return None

    mapped = df.rename(columns=rename_map).copy()
    for canonical in METRICS_CANONICAL_COLUMNS:
        if canonical not in mapped.columns:
            mapped[canonical] = pd.NA
        elif canonical != "Ano":
            mapped[canonical] = mapped[canonical].map(parse_number_locale)

    mapped["Ano"] = pd.to_numeric(mapped["Ano"].map(parse_number_locale), errors="coerce")
    mapped = mapped.dropna(subset=["Ano"]).copy()
    mapped["Ano"] = mapped["Ano"].astype(int)
    mapped = mapped.sort_values("Ano").drop_duplicates(subset=["Ano"], keep="last").reset_index(drop=True)

    mapped["Net Working Capital"] = mapped["CURRENT ASSETS"] - mapped["Current Liabilities"]
    mapped["Margem EBITDA (%)"] = (mapped["EBITDA"] / mapped["Sales"]) * 100
    mapped["Margem Operacional (%)"] = (mapped["Operating Income"] / mapped["Sales"]) * 100
    mapped["Margem Líquida (%)"] = (mapped["NET INCOME"] / mapped["Sales"]) * 100
    mapped["Crescimento Receita YoY (%)"] = mapped["Sales"].pct_change(fill_method=None) * 100
    mapped["Liquidez Corrente (x)"] = mapped["CURRENT ASSETS"] / mapped["Current Liabilities"]
    return mapped


def clean_file_with_pandas(path: Path) -> dict[str, tuple[pd.DataFrame, CleaningReport]]:
    """
    Lê um arquivo CSV ou XLSX, aplica `normalize_dataframe_with_pandas` em todas
    as abas e retorna um dicionário {nome_aba: (df_limpo, report)}.
    """
    results: dict[str, tuple[pd.DataFrame, CleaningReport]] = {}
    suffix = path.suffix.lower()

    if suffix == ".csv":
        raw_df = read_csv_auto(path)
        cleaned_df, report = normalize_dataframe_with_pandas(raw_df, source_name=path.name, sheet_name="CSV")
        results["CSV"] = (cleaned_df, report)
    elif suffix in (".xlsx", ".xls"):
        excel = pd.ExcelFile(path, engine="openpyxl" if suffix == ".xlsx" else None)
        for sheet in excel.sheet_names:
            raw_df = pd.read_excel(excel, sheet_name=sheet, header=None, dtype=str)
            cleaned_df, report = normalize_dataframe_with_pandas(
                raw_df, source_name=path.name, sheet_name=str(sheet)
            )
            results[str(sheet)] = (cleaned_df, report)
    else:
        raise ValueError(f"Formato não suportado: {path.suffix}")

    return results


def process_directory(input_dir: Path, output_dir: Path) -> list[CleaningReport]:
    output_dir.mkdir(parents=True, exist_ok=True)
    reports: list[CleaningReport] = []

    files = sorted(
        [p for p in input_dir.rglob("*") if p.is_file() and p.suffix.lower() in (".csv", ".xlsx", ".xls")]
    )
    for file_path in files:
        cleaned_sheets = clean_file_with_pandas(file_path)
        rel = file_path.relative_to(input_dir)
        dest_base = output_dir / rel
        dest_base.parent.mkdir(parents=True, exist_ok=True)

        if file_path.suffix.lower() == ".csv":
            df_clean, rep = cleaned_sheets["CSV"]
            reports.append(rep)
            df_clean.to_csv(dest_base, index=False, encoding="utf-8-sig")
        else:
            dest_xlsx = dest_base.with_suffix(".xlsx")
            with pd.ExcelWriter(dest_xlsx, engine="openpyxl") as writer:
                for sheet_name, (df_clean, rep) in cleaned_sheets.items():
                    reports.append(rep)
                    safe_sheet = sheet_name[:31] or "Dados"
                    df_clean.to_excel(writer, sheet_name=safe_sheet, index=False)

    return reports


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    parser = argparse.ArgumentParser(description="Normalizador estrutural automático (CSV/XLSX) com Pandas.")
    parser.add_argument("--input", required=True, help="Pasta ou arquivo de entrada.")
    parser.add_argument("--output", required=True, help="Pasta de saída normalizada.")
    args = parser.parse_args()

    in_path = Path(args.input)
    out_path = Path(args.output)

    if in_path.is_file():
        out_path.mkdir(parents=True, exist_ok=True)
        sheets = clean_file_with_pandas(in_path)
        if in_path.suffix.lower() == ".csv":
            df_clean, rep = sheets["CSV"]
            df_clean.to_csv(out_path / in_path.name, index=False, encoding="utf-8-sig")
            logger.info("%s: %dx%d -> %dx%d", rep.source_name, rep.original_rows, rep.original_cols, rep.cleaned_rows, rep.cleaned_cols)
        else:
            with pd.ExcelWriter(out_path / in_path.with_suffix(".xlsx").name, engine="openpyxl") as writer:
                for s_name, (df_clean, rep) in sheets.items():
                    df_clean.to_excel(writer, sheet_name=s_name[:31], index=False)
                    logger.info("%s [%s]: %dx%d -> %dx%d", rep.source_name, s_name, rep.original_rows, rep.original_cols, rep.cleaned_rows, rep.cleaned_cols)
    else:
        reports = process_directory(in_path, out_path)
        for rep in reports:
            logger.info(
                "%s [%s]: linhas %d->%d (-%d vazias) | cols %d->%d (unnamed=%d, split=%d)",
                rep.source_name,
                rep.sheet_name,
                rep.original_rows,
                rep.cleaned_rows,
                rep.empty_rows_removed,
                rep.original_cols,
                rep.cleaned_cols,
                rep.unnamed_cols_fixed,
                len(rep.columns_split),
            )


if __name__ == "__main__":
    main()
