"""Smart CSV and Excel parser that preserves EAN leading zeros and handles messy supplier formats."""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass
from typing import Optional

import pandas as pd


@dataclass
class ParsedFile:
    df: pd.DataFrame
    filename: str
    detected_encoding: str
    detected_delimiter: Optional[str]
    sheet_names: list[str]
    selected_sheet: Optional[str]


def _detect_encoding(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            raw_bytes[:65536].decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"


def _detect_delimiter(sample_text: str) -> str:
    candidates = [";", ",", "\t", "|"]
    try:
        dialect = csv.Sniffer().sniff(sample_text[:8192], delimiters="".join(candidates))
        if dialect.delimiter in candidates:
            return dialect.delimiter
    except csv.Error:
        pass
    first_lines = [line for line in sample_text.splitlines()[:10] if line.strip()]
    if not first_lines:
        return ";"
    scores = {d: sum(line.count(d) for line in first_lines) for d in candidates}
    best = max(scores, key=scores.get)
    return best if scores[best] > 0 else ";"


def load_supplier_file(
    raw_bytes: bytes,
    filename: str,
    sheet_name: Optional[str] = None,
) -> ParsedFile:
    """Load an uploaded CSV or Excel file with all columns read as strings to protect EANs."""
    lower = filename.lower()

    if lower.endswith(".pdf"):
        return _load_pdf_tables(raw_bytes, filename)

    if lower.endswith((".xlsx", ".xls", ".xlsm")):
        bio = io.BytesIO(raw_bytes)
        excel_file = pd.ExcelFile(bio, engine="openpyxl")
        sheets = list(excel_file.sheet_names)
        chosen = sheet_name if sheet_name in sheets else sheets[0]
        df = pd.read_excel(
            excel_file,
            sheet_name=chosen,
            dtype=str,
            keep_default_na=False,
        )
        df.columns = [str(c).strip() for c in df.columns]
        # Drop completely empty rows
        df = df[df.apply(lambda row: any(str(v).strip() != "" for v in row), axis=1)].reset_index(drop=True)
        return ParsedFile(
            df=df,
            filename=filename,
            detected_encoding="excel",
            detected_delimiter=None,
            sheet_names=sheets,
            selected_sheet=chosen,
        )

    encoding = _detect_encoding(raw_bytes)
    text = raw_bytes.decode(encoding, errors="replace")
    delimiter = _detect_delimiter(text)
    df = pd.read_csv(
        io.StringIO(text),
        sep=delimiter,
        dtype=str,
        keep_default_na=False,
        on_bad_lines="skip",
    )
    df.columns = [str(c).strip() for c in df.columns]
    df = df[df.apply(lambda row: any(str(v).strip() != "" for v in row), axis=1)].reset_index(drop=True)
    return ParsedFile(
        df=df,
        filename=filename,
        detected_encoding=encoding,
        detected_delimiter=delimiter,
        sheet_names=[],
        selected_sheet=None,
    )


def _load_pdf_tables(raw_bytes: bytes, filename: str) -> ParsedFile:
    """Extract tabular price lists from PDF files using pdfplumber (multi-page stitching)."""
    import pdfplumber

    all_rows: list[list[str]] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables() or []
            if not tables:
                # Fallback: text-based table extraction for borderless supplier PDFs
                tables = page.extract_tables(
                    table_settings={
                        "vertical_strategy": "text",
                        "horizontal_strategy": "text",
                    }
                ) or []
            for table in tables:
                for row in table:
                    if not row:
                        continue
                    cleaned = [re.sub(r"\s+", " ", str(cell or "")).strip() for cell in row]
                    if any(cleaned):
                        all_rows.append(cleaned)

    if not all_rows:
        raise ValueError(
            "Keine Tabelle im PDF erkannt. Hinweis: Gescannte Bild-PDFs ohne Text-Ebene werden noch nicht unterstützt."
        )

    # Determine dominant column count to filter out stray header/footer noise
    col_counts: dict[int, int] = {}
    for r in all_rows:
        col_counts[len(r)] = col_counts.get(len(r), 0) + 1
    dominant_cols = max(col_counts, key=lambda k: (col_counts[k], k))
    filtered = [r for r in all_rows if len(r) == dominant_cols]

    if len(filtered) < 2:
        # Pad/trim fallback
        max_c = max(len(r) for r in all_rows)
        filtered = [r + [""] * (max_c - len(r)) for r in all_rows]

    raw_header = filtered[0]
    header = [
        h if h else f"Spalte_{idx + 1}"
        for idx, h in enumerate(raw_header)
    ]
    # Deduplicate column names
    seen: dict[str, int] = {}
    unique_header: list[str] = []
    for h in header:
        if h in seen:
            seen[h] += 1
            unique_header.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 1
            unique_header.append(h)

    # Drop repeated page headers inside multi-page PDFs
    data_rows = [r for r in filtered[1:] if r != raw_header]
    df = pd.DataFrame(data_rows, columns=unique_header, dtype=str)
    df = df[df.apply(lambda row: any(str(v).strip() != "" for v in row), axis=1)].reset_index(drop=True)

    return ParsedFile(
        df=df,
        filename=filename,
        detected_encoding="pdf-table",
        detected_delimiter=None,
        sheet_names=[],
        selected_sheet=None,
    )


def parse_price(value: object) -> Optional[float]:
    """Parse messy German/US supplier price strings such as '1.234,56 €', '12,50', '12.50 EUR'."""
    if value is None:
        return None
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "null", "-", "n/a", "k.a."}:
        return None

    # Remove currency symbols and whitespace
    s = re.sub(r"[€$£\s]|EUR|USD|CHF|netto|brutto", "", s, flags=re.IGNORECASE)
    # Keep digits, comma, dot, minus
    s = re.sub(r"[^0-9,.\-]", "", s)
    if not s or s in {"-", ".", ","}:
        return None

    # Handle both dot and comma present
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # German format: 1.234,56
            s = s.replace(".", "").replace(",", ".")
        else:
            # US format: 1,234.56
            s = s.replace(",", "")
    elif "," in s:
        # Assume comma is decimal separator unless multiple commas (thousands)
        if s.count(",") > 1:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif s.count(".") > 1:
        # Multiple dots -> thousands separator
        s = s.replace(".", "")

    try:
        val = float(s)
        return val if val >= 0 else None
    except ValueError:
        return None


def parse_stock(value: object) -> Optional[float]:
    """Parse stock quantities, including German availability words like 'auf Lager' or 'nicht lieferbar'."""
    if value is None:
        return None
    s = str(value).strip().lower()
    if not s or s in {"nan", "none", "-"}:
        return None
    if any(w in s for w in ("nicht lieferbar", "ausverkauft", "out of stock", "nein", "no", "vergriffen")):
        return 0.0
    if any(w in s for w in ("auf lager", "lieferbar", "in stock", "ja", "yes", "verfügbar")):
        # If there's also a number like "> 50 auf Lager", extract the number
        m = re.search(r"\d+", s)
        return float(m.group()) if m else 10.0
    num = parse_price(s)
    return num


def normalize_id(value: object) -> str:
    """Normalize SKU / EAN without destroying leading zeros, stripping accidental '.0' from Excel."""
    if value is None:
        return ""
    s = str(value).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def guess_columns(columns: list[str]) -> dict[str, Optional[str]]:
    """Heuristically guess SKU, EAN, Name, Price, and Stock columns in German and English."""
    lower_map = {c: c.lower() for c in columns}

    def find_best(patterns: list[str], exclude: set[str]) -> Optional[str]:
        for pat in patterns:
            for col, low in lower_map.items():
                if col in exclude:
                    continue
                if re.search(pat, low):
                    return col
        return None

    used: set[str] = set()

    sku = find_best(
        [
            r"^(sku|artikel[\s\-]*nr|artikelnummer|art\.?[\s\-]*nr|hersteller[\s\-]*nr|han|lieferanten.*nr|item.*no|product.*id)",
            r"(artikel[\s\-]*nr|artikelnummer|art\.?[\s\-]*nr|sku|han)",
        ],
        used,
    )
    if sku:
        used.add(sku)

    ean = find_best(
        [r"^(ean|gtin|barcode|upc|ean-?13)", r"(ean|gtin|barcode)"],
        used,
    )
    if ean:
        used.add(ean)

    name = find_best(
        [r"^(artikelname|bezeichnung|produktname|titel|name|title|description|beschreibung)", r"(name|bezeichnung|titel|produkt)"],
        used,
    )
    if name:
        used.add(name)

    price = find_best(
        [
            r"^(ek|ekp|einkaufspreis|ek.*netto|preis.*netto|preis|price|cost|netto|vk)",
            r"(einkauf|ek\b|preis|price|cost|netto)",
        ],
        used,
    )
    if price:
        used.add(price)

    stock = find_best(
        [r"^(bestand|lagerbestand|menge|stock|qty|quantity|verfügbar|lieferbar)", r"(bestand|lager|stock|qty|verfügbar)"],
        used,
    )

    # Fallback: if no SKU found, use EAN or first column
    if not sku:
        sku = ean or (columns[0] if columns else None)

    return {
        "sku": sku,
        "ean": ean,
        "name": name,
        "price": price,
        "stock": stock,
    }
