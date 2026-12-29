"""
Extractor: Banco do Brasil Agribusiness Credit Indicators

Source: BB Investor Relations - Central de Resultados
URL: https://ri.bb.com.br/informacoes-financeiras/central-de-resultados/
Data: "Séries Históricas" (Historical Series) Excel spreadsheet

Output (all R$ milhões unless noted):
  1) BR_BB_AGRO_BY_LINE.csv         - portfolio by credit line (Pronaf, Pronamp, FCO, etc.)
  2) BR_BB_AGRO_BY_DESTINATION.csv  - portfolio by destination (Custeio, Investimento, Comercialização, etc.)
  3) BR_BB_AGRO_BY_SOURCE.csv       - portfolio by funding source (Poupança, LCA, FCO, etc.)
  4) BR_BB_AGRO_BY_ITEM.csv         - portfolio by crop/activity (Soja, Bovinocultura, Milho, etc.)
  5) BR_BB_AGRO_BY_SIZE.csv         - portfolio by client size (Pequeno, Médio e Grande, etc.)
  6) BR_BB_AGRO_DELINQUENCY.csv     - delinquency rates, provisions, write-offs
  7) BR_BB_AGRO_COVERAGE.csv        - 30d/90d NPL + coverage ratio (from Cobertura de Crédito)
  8) BR_BB_AGRO_EQUALIZATION.csv    - equalization revenue and resources

Notes:
- Uses Playwright (headless Chromium) to navigate the mziq CMS and discover download URLs
- Spreadsheet is cached locally for 24h to avoid redundant downloads
- Bovinocultura = Carne + Leite (subtotal); Total = items + CPR + CDCA
"""

import io
import os
import sys
import re
import time
import logging
import warnings
import unicodedata
from pathlib import Path
from datetime import datetime, timedelta
from typing import Optional, Dict, List, Tuple

import pandas as pd
import numpy as np
import requests

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from import_utils import save_dataset  # noqa: E402

from offline_io import track_run, record_series  # noqa: E402
OFFLINE_ENABLED = True

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)
warnings.filterwarnings("ignore")

# Month abbreviation -> month number (Portuguese)
MONTH_MAP = {
    "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
    "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12,
}
QUARTER_END_DAY = {3: 31, 6: 30, 9: 30, 12: 31}


def parse_date_header(val: str) -> Optional[str]:
    """Parse date headers: 'Mar/14', '1T14', '2017-03-01 00:00:00' -> 'YYYY-MM-DD'."""
    if not isinstance(val, str):
        return None
    val = val.strip()

    m = re.match(r"(\d{4})-(\d{2})-\d{2}", val)
    if m:
        year, month = int(m.group(1)), int(m.group(2))
        day = QUARTER_END_DAY.get(month)
        return f"{year}-{month:02d}-{day:02d}" if day else None

    m = re.match(r"([A-Za-záàãâéêíóôõúç]{3})/(\d{2,4})", val)
    if m:
        month = MONTH_MAP.get(m.group(1).lower()[:3])
        year = int(m.group(2))
        if year < 100:
            year += 2000
        if month:
            day = QUARTER_END_DAY.get(month)
            return f"{year}-{month:02d}-{day:02d}" if day else None
        return None

    m = re.match(r"(\d)[TQ](\d{2,4})", val, re.IGNORECASE)
    if m:
        quarter, year = int(m.group(1)), int(m.group(2))
        if year < 100:
            year += 2000
        month = quarter * 3
        day = QUARTER_END_DAY.get(month, 30)
        return f"{year}-{month:02d}-{day:02d}"

    return None


def clean_col_name(label: str) -> str:
    s = unicodedata.normalize("NFKD", label)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^a-zA-Z0-9]+", "_", s)
    return s.strip("_")


# ── Section definitions for the "Carteira Agro" sheet ──────────
# Each section starts with a header row (all-nan values) and ends before
# the next header row.  We define them by their header text prefix.

PORTFOLIO_SECTIONS = {
    "by_line": {
        "file": "BR_BB_AGRO_BY_LINE.csv",
        "start_after_row": 2,
        "end_before": "Carteira de Agronegócios por Destinação",
        # Credito_Rural is subtotal of Pronaf+Pronamp+... — drop it.
        # Keep Carteira_de_Credito as cross-check total.
        # CPR and CDCA are instruments — they belong here (their native view).
        "drop_cols": ["Credito_Rural"],
        # BB shortened the source label in 3Q26; retain the dashboard schema.
        "column_aliases": {"BB_Regulariza_Agro": "BB_Regulariza_Agro_MP_1314"},
    },
    "by_destination": {
        "file": "BR_BB_AGRO_BY_DESTINATION.csv",
        "start_after": "Carteira de Agronegócios por Destinação",
        "end_before": "Carteira de Agronegócios por Fonte",
        "drop_cols": [],
    },
    "by_source": {
        "file": "BR_BB_AGRO_BY_SOURCE.csv",
        "start_after": "Carteira de Agronegócios por Fonte",
        "end_before": "Carteira de Agronegócios por Item",
        "drop_cols": [],
    },
    "by_item": {
        "file": "BR_BB_AGRO_BY_ITEM.csv",
        "start_after": "Carteira de Agronegócios por Item",
        "end_before": "Carteira de Agronegócios por Porte",
        # Bovinocultura is subtotal of Carne+Leite — drop it.
        "drop_cols": ["Bovinocultura"],
        "column_aliases": {"BB_Regulariza_Agro": "BB_Regulariza_Agro_MP_1_314_25"},
    },
    "by_size": {
        "file": "BR_BB_AGRO_BY_SIZE.csv",
        "start_after": "Carteira de Agronegócios por Porte",
        "end_before": None,
        "drop_cols": [],
    },
}


class BancoDoBrasilAgroCreditExtractor:

    PAGE_URL = "https://ri.bb.com.br/informacoes-financeiras/central-de-resultados/"
    CACHE_DIR = Path(__file__).parent / "cache" / "bb_agro"
    CACHE_TTL_HOURS = 24

    def __init__(self):
        self._ensure_cache_dir()

    def _ensure_cache_dir(self):
        self.CACHE_DIR.mkdir(parents=True, exist_ok=True)

    # ── Download logic ─────────────────────────────────────────────

    def _get_cached_file(self) -> Optional[bytes]:
        cache_files = sorted(self.CACHE_DIR.glob("*.xlsx")) + sorted(self.CACHE_DIR.glob("*.xls"))
        if not cache_files:
            return None
        latest = cache_files[-1]
        age = datetime.now() - datetime.fromtimestamp(latest.stat().st_mtime)
        if age < timedelta(hours=self.CACHE_TTL_HOURS):
            logger.info(f"Using cached file: {latest.name} (age: {age})")
            return latest.read_bytes()
        logger.info(f"Cache expired (age: {age}), will re-download")
        return None

    def _cache_file(self, content: bytes, filename: str):
        cache_path = self.CACHE_DIR / filename
        cache_path.write_bytes(content)
        logger.info(f"Cached: {cache_path} ({len(content):,} bytes)")

    def _discover_and_download_playwright(self) -> Optional[bytes]:
        from playwright.sync_api import sync_playwright

        downloaded_bytes = None

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent=(
                    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/120.0.0.0 Safari/537.36"
                ),
                accept_downloads=True,
            )
            page = context.new_page()

            try:
                logger.info(f"Navigating to {self.PAGE_URL}")
                page.goto(self.PAGE_URL, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_selector("#fano", timeout=30000)
                time.sleep(5)
                try:
                    page.wait_for_selector("a[href*='filemanager']", timeout=15000)
                except Exception:
                    time.sleep(5)

                all_links = page.eval_on_selector_all(
                    "a[href]",
                    """els => els.map(e => ({
                        href: e.href,
                        text: e.textContent.trim(),
                        parentText: (e.closest('tr') || e.closest('div') || e.parentElement)?.textContent?.trim()?.substring(0, 200) || ''
                    }))"""
                )

                series_links = []
                for link in all_links:
                    href = link.get("href", "")
                    combined = (link.get("text", "") + " " + link.get("parentText", "")).lower()
                    if any(kw in combined for kw in [
                        "séries históricas", "series historicas",
                        "série histórica", "serie historica",
                        "historical series", "historical data"
                    ]) and "filemanager" in href:
                        series_links.append(link)

                if series_links:
                    cookies_dict = {c["name"]: c["value"] for c in context.cookies()}
                    best_bytes = None
                    best_date = ""
                    for i, sl in enumerate(series_links):
                        try:
                            resp = requests.get(sl["href"], cookies=cookies_dict, timeout=120)
                            resp.raise_for_status()
                            data = resp.content
                            latest = self._get_latest_quarter(data)
                            logger.info(f"Link {i+1}/{len(series_links)}: {len(data):,} bytes, latest: {latest}")
                            if latest and latest > best_date:
                                best_date = latest
                                best_bytes = data
                        except Exception as e:
                            logger.warning(f"Failed to download link {i+1}: {e}")

                    if best_bytes:
                        downloaded_bytes = best_bytes
                        ext = ".xlsx" if downloaded_bytes[:4] == b"PK\x03\x04" else ".xls"
                        self._cache_file(downloaded_bytes, f"series_historicas{ext}")
                        logger.info(f"Selected file with latest quarter: {best_date}")
                else:
                    logger.error("No Séries Históricas links found")

            except Exception as e:
                logger.error(f"Playwright failed: {e}")
            finally:
                browser.close()

        return downloaded_bytes

    def _download_spreadsheet(self) -> Optional[bytes]:
        cached = self._get_cached_file()
        if cached:
            return cached
        content = self._discover_and_download_playwright()
        if not content:
            cache_files = sorted(self.CACHE_DIR.glob("*.xlsx")) + sorted(self.CACHE_DIR.glob("*.xls"))
            if cache_files:
                logger.warning(f"Using expired cache: {cache_files[-1].name}")
                return cache_files[-1].read_bytes()
        return content

    @staticmethod
    def _get_latest_quarter(content: bytes) -> str:
        try:
            with io.BytesIO(content) as bio:
                xf = pd.ExcelFile(bio, engine="openpyxl")
                for sn in ["Agro-Inad", "Carteira Agro"]:
                    if sn in xf.sheet_names:
                        df = xf.parse(sn, header=None, dtype=str, nrows=5)
                        df = df.dropna(how="all").dropna(axis=1, how="all")
                        for i in range(min(5, len(df))):
                            dates = [parse_date_header(str(v)) for v in df.iloc[i].tolist()]
                            dates = [d for d in dates if d]
                            if len(dates) >= 3:
                                return max(dates)
        except Exception:
            pass
        return ""

    # ── Sheet parsing helpers ──────────────────────────────────────

    def _read_raw_sheet(self, content: bytes, sheet_name: str) -> Optional[pd.DataFrame]:
        """Read a full sheet as raw strings, cleaned."""
        try:
            with io.BytesIO(content) as bio:
                df = pd.read_excel(bio, sheet_name=sheet_name, header=None, dtype=str)
        except Exception as e:
            logger.warning(f"Cannot read sheet '{sheet_name}': {e}")
            return None
        return df.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)

    def _find_date_header(self, df: pd.DataFrame) -> Optional[int]:
        """Find the row index containing date column headers."""
        for i in range(min(10, len(df))):
            date_count = sum(1 for v in df.iloc[i].tolist() if parse_date_header(str(v)))
            if date_count >= 3:
                return i
        return None

    def _build_col_map(self, df: pd.DataFrame, header_idx: int) -> Tuple[Dict[int, str], int]:
        """Build col_index->date mapping from header row. Returns (col_map, label_col)."""
        headers = df.iloc[header_idx].tolist()
        col_map = {}
        label_col = None
        for ci, val in enumerate(headers):
            date_str = parse_date_header(str(val))
            if date_str:
                col_map[ci] = date_str
            elif label_col is None and str(val).strip().lower() not in ("nan", ""):
                label_col = ci
        return col_map, label_col or 0

    def _rows_to_wide(self, df: pd.DataFrame, row_indices: List[int],
                      col_map: Dict[int, str], label_col: int) -> pd.DataFrame:
        """Extract specific rows from a sheet and pivot to wide DATE-indexed format."""
        records = []
        for ri in row_indices:
            if ri >= len(df):
                continue
            label = str(df.iloc[ri, label_col]).strip() if pd.notna(df.iloc[ri, label_col]) else ""
            if not label or label == "nan" or label.startswith("*"):
                continue
            col_name = clean_col_name(label)
            for ci, date_str in col_map.items():
                if ci < df.shape[1]:
                    val = pd.to_numeric(df.iloc[ri, ci], errors="coerce") if pd.notna(df.iloc[ri, ci]) else np.nan
                    records.append({"DATE": date_str, "col": col_name, "value": val})

        if not records:
            return pd.DataFrame()

        long = pd.DataFrame(records)
        wide = long.pivot_table(index="DATE", columns="col", values="value", aggfunc="first")
        wide = wide.reset_index()
        wide["DATE"] = pd.to_datetime(wide["DATE"])
        wide = wide.sort_values("DATE").reset_index(drop=True)
        wide.columns.name = None
        return wide

    def _simple_sheet_to_wide(self, content: bytes, sheet_name: str) -> Optional[pd.DataFrame]:
        """Read a simple sheet (one header, all data rows below) and return wide format."""
        df = self._read_raw_sheet(content, sheet_name)
        if df is None or len(df) < 3:
            return None

        header_idx = self._find_date_header(df)
        if header_idx is None:
            logger.warning(f"No date header in '{sheet_name}'")
            return None

        col_map, label_col = self._build_col_map(df, header_idx)
        if not col_map:
            return None

        data_rows = list(range(header_idx + 1, len(df)))
        result = self._rows_to_wide(df, data_rows, col_map, label_col)
        if not result.empty:
            logger.info(f"  {sheet_name}: {len(result)} rows x {len(result.columns)-1} quarters")
        return result if not result.empty else None

    # ── Section-based extraction from "Carteira Agro" ──────────────

    def _find_section_rows(self, df: pd.DataFrame, header_idx: int,
                           start_after: Optional[str], end_before: Optional[str],
                           start_after_row: Optional[int] = None) -> List[int]:
        """Find data row indices for a section delimited by header text markers."""
        start_idx = header_idx + 1
        if start_after_row is not None:
            start_idx = start_after_row + 1

        if start_after:
            for i in range(header_idx + 1, len(df)):
                label = str(df.iloc[i, 0]).strip() if pd.notna(df.iloc[i, 0]) else ""
                if start_after in label:
                    start_idx = i + 1
                    break

        end_idx = len(df)
        if end_before:
            for i in range(start_idx, len(df)):
                label = str(df.iloc[i, 0]).strip() if pd.notna(df.iloc[i, 0]) else ""
                if end_before in label:
                    end_idx = i
                    break

        # Return only rows that have a non-empty label and some data
        rows = []
        for i in range(start_idx, end_idx):
            label = str(df.iloc[i, 0]).strip() if pd.notna(df.iloc[i, 0]) else ""
            if label and label != "nan" and not label.startswith("R$") and label != "Índice":
                rows.append(i)
        return rows

    def _extract_portfolio_sections(self, content: bytes) -> Dict[str, pd.DataFrame]:
        """Split the Carteira Agro sheet into separate DataFrames by section."""
        df = self._read_raw_sheet(content, "Carteira Agro")
        if df is None:
            return {}

        header_idx = self._find_date_header(df)
        if header_idx is None:
            logger.warning("No date header in 'Carteira Agro'")
            return {}

        col_map, label_col = self._build_col_map(df, header_idx)
        if not col_map:
            return {}

        output = {}
        for section_key, cfg in PORTFOLIO_SECTIONS.items():
            rows = self._find_section_rows(
                df, header_idx,
                start_after=cfg.get("start_after"),
                end_before=cfg.get("end_before"),
                start_after_row=cfg.get("start_after_row"),
            )
            if not rows:
                logger.warning(f"  No rows for section '{section_key}'")
                continue

            wide = self._rows_to_wide(df, rows, col_map, label_col)
            if not wide.empty:
                wide = wide.rename(columns=cfg.get("column_aliases", {}))
                # Drop subtotals and cross-cutting columns
                drop = [c for c in cfg.get("drop_cols", []) if c in wide.columns]
                if drop:
                    wide = wide.drop(columns=drop)
                    logger.info(f"  Dropped subtotals/instruments: {drop}")
                logger.info(f"  {cfg['file']}: {len(wide)} rows x {len(wide.columns)-1} cols")
                output[cfg["file"]] = wide

        return output

    # ── Coverage extraction (Agro section from Cobertura de Crédito) ──

    def _extract_coverage(self, content: bytes) -> Optional[pd.DataFrame]:
        """Extract agro-specific rows from 'Cobertura de Crédito' sheet.
        Uses hardcoded row mapping since labels repeat across PF/PJ/Agro sections."""
        df = self._read_raw_sheet(content, "Cobertura de Crédito")
        if df is None:
            return None

        header_idx = self._find_date_header(df)
        if header_idx is None:
            return None

        col_map, label_col = self._build_col_map(df, header_idx)
        if not col_map:
            return None

        # Find the "Carteira de Crédito Agronegócio" row
        agro_start = None
        for i in range(header_idx + 1, len(df)):
            label = str(df.iloc[i, 0]).strip() if pd.notna(df.iloc[i, 0]) else ""
            norm = unicodedata.normalize("NFKD", label.lower())
            if "agroneg" in norm and "carteira" in norm:
                agro_start = i
                break

        if agro_start is None:
            logger.warning("  No Agro section in Cobertura de Crédito")
            return None

        # The agro section has 7 rows with fixed meaning:
        # row+0: Carteira de Crédito Agronegócio
        # row+1: Perda Esperada
        # row+2: Operações Vencidas + 30 dias
        # row+3: Op Vencidas +30d / Carteira (%)
        # row+4: Operações Vencidas + 90 dias
        # row+5: Op Vencidas +90d / Carteira (%)
        # row+6: Índice de Cobertura
        label_map = {
            agro_start + 0: "Carteira_Agro",
            agro_start + 1: "Perda_Esperada",
            agro_start + 2: "Op_Vencidas_30d",
            agro_start + 3: "Op_Vencidas_30d_Pct",
            agro_start + 4: "Op_Vencidas_90d",
            agro_start + 5: "Op_Vencidas_90d_Pct",
            agro_start + 6: "Indice_Cobertura",
        }

        records = []
        for ri, col_name in label_map.items():
            if ri >= len(df):
                continue
            for ci, date_str in col_map.items():
                if ci < df.shape[1]:
                    val = pd.to_numeric(df.iloc[ri, ci], errors="coerce") if pd.notna(df.iloc[ri, ci]) else np.nan
                    records.append({"DATE": date_str, "col": col_name, "value": val})

        if not records:
            return None

        long = pd.DataFrame(records)
        wide = long.pivot_table(index="DATE", columns="col", values="value", aggfunc="first")
        wide = wide.reset_index()
        wide["DATE"] = pd.to_datetime(wide["DATE"])
        wide = wide.sort_values("DATE").reset_index(drop=True)
        wide.columns.name = None

        if not wide.empty:
            logger.info(f"  BR_BB_AGRO_COVERAGE.csv: {len(wide)} rows x {len(wide.columns)-1} cols")
        return wide if not wide.empty else None

    # ── Delinquency: 3 sections with repeated labels ─────────────

    def _extract_delinquency(self, content: bytes) -> Optional[pd.DataFrame]:
        """Extract Agro-Inad with prefixed columns for Total / NaoProrrog / Prorrog."""
        df = self._read_raw_sheet(content, "Agro-Inad")
        if df is None:
            return None

        header_idx = self._find_date_header(df)
        if header_idx is None:
            return None

        col_map, _ = self._build_col_map(df, header_idx)
        if not col_map:
            return None

        # Agro-Inad has 3 sections of 6 rows each, with identical labels.
        # Row offsets from header_idx+1:
        #   Total:         rows 0-5   (Carteira, Provisão, OpVenc90d, NPL%, Prov%, Baixa)
        #   NãoProrrog:    rows 6-11  (OpNaoProrrog, Provisão, OpVenc90d, NPL%, Prov%, Baixa)
        #   Prorrogadas:   rows 12-17 (OpProrrog, Provisão, OpVenc90d, NPL%, Prov%, Baixa)
        base = header_idx + 1
        sections = {
            "Total": {
                base + 0: "Carteira_de_Credito",
                base + 1: "Provisao",
                base + 2: "Op_Vencidas_90d",
                base + 3: "Op_Vencidas_90d_Pct",
                base + 4: "Provisao_Carteira_Pct",
                base + 5: "Baixa_para_Prejuizo",
            },
            "NaoProrrog": {
                base + 6: "Carteira",
                base + 7: "Provisao",
                base + 8: "Op_Vencidas_90d",
                base + 9: "Op_Vencidas_90d_Pct",
                base + 10: "Provisao_Carteira_Pct",
                base + 11: "Baixa_para_Prejuizo",
            },
            "Prorrog": {
                base + 12: "Carteira",
                base + 13: "Provisao",
                base + 14: "Op_Vencidas_90d",
                base + 15: "Op_Vencidas_90d_Pct",
                base + 16: "Provisao_Carteira_Pct",
                base + 17: "Baixa_para_Prejuizo",
            },
        }

        records = []
        for prefix, row_map in sections.items():
            for ri, metric in row_map.items():
                col_name = f"{prefix}_{metric}"
                if ri >= len(df):
                    continue
                for ci, date_str in col_map.items():
                    if ci < df.shape[1]:
                        val = pd.to_numeric(df.iloc[ri, ci], errors="coerce") if pd.notna(df.iloc[ri, ci]) else np.nan
                        records.append({"DATE": date_str, "col": col_name, "value": val})

        if not records:
            return None

        long = pd.DataFrame(records)
        wide = long.pivot_table(index="DATE", columns="col", values="value", aggfunc="first")
        wide = wide.reset_index()
        wide["DATE"] = pd.to_datetime(wide["DATE"])
        wide = wide.sort_values("DATE").reset_index(drop=True)
        wide.columns.name = None

        if not wide.empty:
            logger.info(f"  BR_BB_AGRO_DELINQUENCY.csv: {len(wide)} rows x {len(wide.columns)-1} cols")
        return wide if not wide.empty else None

    # ── Equalization: revenue vs book values ───────────────────────

    def _extract_equalization(self, content: bytes) -> Dict[str, pd.DataFrame]:
        """Split Equalização - Agro into revenue and resources files."""
        df = self._read_raw_sheet(content, "Equalização - Agro")
        if df is None:
            return {}

        header_idx = self._find_date_header(df)
        if header_idx is None:
            return {}

        col_map, _ = self._build_col_map(df, header_idx)
        if not col_map:
            return {}

        # Rows (relative to header_idx+1):
        #  0: Receitas de Equalização     (revenue)
        #  1: Fator de Ponderação         (revenue)
        #  2: Total                        (revenue: Receitas + Fator)
        #  3: Carteira de Crédito          (book)
        #  4: Recursos Equalizáveis        (book)
        #  5: Investimento                 (book, component of Equalizáveis)
        #  6: Custeio                      (book, component of Equalizáveis)
        #  7: Comercialização              (book, component of Equalizáveis)
        #  8: Demais                       (book, component of Equalizáveis)
        #  9: Recursos Não-Equalizáveis    (book)
        # 10: CPR                          (book)
        # 11: CDCA                         (book)
        base = header_idx + 1

        revenue_map = {
            base + 0: "Receitas_de_Equalizacao",
            base + 1: "Fator_de_Ponderacao",
        }
        # Drop "Total" (row base+2) — it's sum of Receitas + Fator

        resources_map = {
            base + 3: "Carteira_de_Credito",
            base + 4: "Recursos_Equalizaveis",
            base + 5: "Equalizaveis_Investimento",
            base + 6: "Equalizaveis_Custeio",
            base + 7: "Equalizaveis_Comercializacao",
            base + 8: "Equalizaveis_Demais",
            base + 9: "Recursos_Nao_Equalizaveis",
            base + 10: "Cedula_de_Produto_Rural_e_Garantias",
            base + 11: "Certificados_de_Direitos_Creditorios_do_Agronegocio",
        }

        output = {}
        for fname, row_map in [
            ("BR_BB_AGRO_EQUAL_REVENUE.csv", revenue_map),
            ("BR_BB_AGRO_EQUAL_RESOURCES.csv", resources_map),
        ]:
            records = []
            for ri, col_name in row_map.items():
                if ri >= len(df):
                    continue
                for ci, date_str in col_map.items():
                    if ci < df.shape[1]:
                        val = pd.to_numeric(df.iloc[ri, ci], errors="coerce") if pd.notna(df.iloc[ri, ci]) else np.nan
                        records.append({"DATE": date_str, "col": col_name, "value": val})

            if records:
                long = pd.DataFrame(records)
                wide = long.pivot_table(index="DATE", columns="col", values="value", aggfunc="first")
                wide = wide.reset_index()
                wide["DATE"] = pd.to_datetime(wide["DATE"])
                wide = wide.sort_values("DATE").reset_index(drop=True)
                wide.columns.name = None
                if not wide.empty:
                    logger.info(f"  {fname}: {len(wide)} rows x {len(wide.columns)-1} cols")
                    output[fname] = wide

        return output

    # ── Main processing ────────────────────────────────────────────

    def process_data(self, content: bytes) -> Dict[str, pd.DataFrame]:
        output = {}

        logger.info("Extracting portfolio sections from Carteira Agro...")
        output.update(self._extract_portfolio_sections(content))

        logger.info("Extracting delinquency (Agro-Inad)...")
        delinquency = self._extract_delinquency(content)
        if delinquency is not None:
            output["BR_BB_AGRO_DELINQUENCY.csv"] = delinquency

        logger.info("Extracting coverage (Cobertura de Crédito)...")
        coverage = self._extract_coverage(content)
        if coverage is not None:
            output["BR_BB_AGRO_COVERAGE.csv"] = coverage

        logger.info("Extracting equalization (Equalização - Agro)...")
        output.update(self._extract_equalization(content))

        return output

    def save_data(self, dataframes: Dict[str, pd.DataFrame]):
        for filename, df in dataframes.items():
            if df is not None and not df.empty:
                save_dataset(df, filename, index=False)
                logger.info(f"Saved {len(df)} rows x {len(df.columns)-1} cols -> {filename}")

    def run(self):
        with track_run("br_bb_agro_credit") as stats:
            logger.info("Starting BB Agro Credit extraction")
            content = self._download_spreadsheet()
            if content is None:
                logger.error("No spreadsheet available. Aborting.")
                return

            logger.info(f"Spreadsheet: {len(content):,} bytes")
            dataframes = self.process_data(content)

            if dataframes:
                self.save_data(dataframes)
                logger.info(f"Extraction completed: {len(dataframes)} files")

                # Compatibility conversion: each wide file -> one series, melt into (date, metric, value)
                for filename, df in dataframes.items():
                    if df is None or df.empty or "DATE" not in df.columns:
                        continue
                    series_id = filename.replace(".csv", "")
                    value_cols = [c for c in df.columns if c != "DATE"]
                    long = df.melt(
                        id_vars=["DATE"], value_vars=value_cols,
                        var_name="metric", value_name="value",
                    )
                    long["value"] = pd.to_numeric(long["value"], errors="coerce")
                    long = long.dropna(subset=["value"])
                    long["date"] = pd.to_datetime(long["DATE"]).dt.date
                    long["dims"] = long["metric"].map(lambda m: {"metric": m})
                    long = long[["date", "value", "dims"]]
                    if long.empty:
                        continue
                    result = record_series(long, series_id=series_id, run_id=stats["run_id"])
                    stats["rows_written"] += result.rows_written
                    stats["rows_added"]   += result.rows_added
                    stats["rows_revised"] += result.rows_revised
                    logger.info(
                        f"Offline {series_id}: wrote {result.rows_written}, "
                        f"added {result.rows_added}, revised {result.rows_revised}"
                    )
            else:
                logger.warning("No agro data extracted")


def main():
    extractor = BancoDoBrasilAgroCreditExtractor()
    extractor.run()


if __name__ == "__main__":
    main()
