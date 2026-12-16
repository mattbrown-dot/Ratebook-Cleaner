from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd


TERM_MILEAGE_PATTERN = re.compile(
    r"^\s*(\d{2,3})\s*[*x×/_\-]\s*(\d+)\s*([kKmM]?)\s*$"
)
PAYMENT_PROFILE_PATTERN = re.compile(r"^\s*(\d+)\s*\+\s*(\d+)\s*$")


@dataclass
class DetectionRecipe:
    layout_type: str  # "flat", "matrix", "quote_matrix", or "stacked"
    header_row: int = 0
    id_columns: list[str] = field(default_factory=list)
    value_columns: list[str] = field(default_factory=list)
    rate_types: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


RatebookRecipe = DetectionRecipe


def _normalize_cell(val: Any) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    return str(val).strip()


def _as_series(df: pd.DataFrame, col: str) -> pd.Series:
    """Return a single Series even if duplicate column names exist."""
    obj = df[col]
    if isinstance(obj, pd.DataFrame):
        combined = obj.iloc[:, 0]
        for i in range(1, obj.shape[1]):
            combined = combined.where(combined.notna(), obj.iloc[:, i])
        return combined
    return obj


def _slug_rental_type(label: Any) -> str:
    """Convert a rate type like 'Finance', 'Service', or 'Total' into a clean column name."""
    cleaned = re.sub(r"[^a-z0-9]+", "_", _normalize_cell(label).lower()).strip("_")
    if not cleaned:
        cleaned = "rental"
    return cleaned if cleaned.endswith("_rental") else f"{cleaned}_rental"


def _parse_term_mileage(token: str) -> tuple[int | None, int | None]:
    """Parse tokens like '24*10K', '36x15k', or '60_25K' into (term_months, total_mileage)."""
    text = token.strip()
    match = TERM_MILEAGE_PATTERN.match(text)
    if not match:
        return None, None
    term = int(match.group(1))
    raw_miles = int(match.group(2))
    suffix = match.group(3).lower()
    total_mileage = raw_miles * 1000 if suffix == "k" else raw_miles
    return term, total_mileage


def _is_quote_matrix(raw_df: pd.DataFrame) -> bool:
    """Detect stacked quote matrices containing Customer/Funder headers and X+Y payment profiles."""
    has_customer = False
    has_funder = False
    has_profile = False
    for r in range(len(raw_df)):
        for v in raw_df.iloc[r]:
            s = _normalize_cell(v).lower()
            if s == "customer":
                has_customer = True
            elif s == "funder":
                has_funder = True
            elif PAYMENT_PROFILE_PATTERN.match(s):
                has_profile = True
    return has_customer and has_funder and has_profile


def _read_csv_safe(source: str | Path | io.BytesIO, **kwargs: Any) -> pd.DataFrame:
    """Read a CSV trying UTF-8 first, then Windows-1252 (for £ / 0xa3) and Latin-1."""
    encodings = ("utf-8", "cp1252", "latin1")
    last_exc: Exception | None = None

    for enc in encodings:
        if isinstance(source, io.BytesIO):
            source.seek(0)
        try:
            return pd.read_csv(source, encoding=enc, low_memory=False, **kwargs)
        except UnicodeDecodeError as exc:
            last_exc = exc
            continue

    if isinstance(source, io.BytesIO):
        source.seek(0)
    try:
        return pd.read_csv(
            source,
            encoding="cp1252",
            encoding_errors="replace",
            low_memory=False,
            **kwargs,
        )
    except Exception:
        if last_exc is not None:
            raise last_exc
        raise


def _read_raw_sheet(source: str | Path | io.BytesIO, sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a CSV or Excel worksheet with no assumed header row."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        if path.suffix.lower() == ".csv":
            return _read_csv_safe(path, header=None)
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=None, engine="calamine")
        except Exception:
            try:
                return pd.read_excel(path, sheet_name=sheet_name, header=None, engine="openpyxl")
            except Exception:
                return _read_csv_safe(path, header=None)

    source.seek(0)
    header_bytes = source.read(4)
    source.seek(0)

    if not header_bytes.startswith(b"PK"):
        try:
            return _read_csv_safe(source, header=None)
        except Exception:
            source.seek(0)
            return _read_csv_safe(source, header=None, sep=None, engine="python")

    try:
        return pd.read_excel(source, sheet_name=sheet_name, header=None, engine="calamine")
    except Exception:
        source.seek(0)
        try:
            return pd.read_excel(source, sheet_name=sheet_name, header=None, engine="openpyxl")
        except Exception:
            source.seek(0)
            return _read_csv_safe(source, header=None)


def list_excel_sheets(source: str | Path | io.BytesIO) -> list[str]:
    """Return sheet names for an Excel workbook."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        if path.suffix.lower() == ".csv":
            return ["CSV"]
        try:
            with pd.ExcelFile(path, engine="calamine") as xl:
                return list(xl.sheet_names)
        except Exception:
            with pd.ExcelFile(path, engine="openpyxl") as xl:
                return list(xl.sheet_names)

    source.seek(0)
    header_bytes = source.read(4)
    source.seek(0)
    if not header_bytes.startswith(b"PK"):
        return ["CSV"]

    try:
        with pd.ExcelFile(source, engine="calamine") as xl:
            return list(xl.sheet_names)
    except Exception:
        source.seek(0)
        with pd.ExcelFile(source, engine="openpyxl") as xl:
            return list(xl.sheet_names)


def _find_header_row(raw_df: pd.DataFrame) -> int:
    """Locate the main column header row (e.g. Manufacturer, Model, CAP CODE, Rental)."""
    markers = {
        "cap code",
        "cap_code",
        "cap id",
        "manufacturer",
        "make",
        "model",
        "vehicle description",
        "description",
    }
    best_row = 0
    best_score = -1

    scan_limit = min(len(raw_df), 25)
    for r in range(scan_limit):
        row_vals = [_normalize_cell(v).lower() for v in raw_df.iloc[r]]
        score = 0
        for cell in row_vals:
            if not cell:
                continue
            if cell in markers or any(m in cell for m in markers):
                score += 3
            if cell == "rental":
                score += 1
        if score > best_score:
            best_score = score
            best_row = r

    return best_row


def _forward_fill_matrix_row(raw_df: pd.DataFrame, header_row: int) -> list[str]:
    """Find and forward-fill term*mileage headers above the main header row."""
    n_cols = raw_df.shape[1]
    best_filled: list[str] = [""] * n_cols
    best_hits = 0

    for r in range(max(0, header_row - 4), min(len(raw_df), header_row + 2)):
        filled: list[str] = []
        current = ""
        hits = 0
        for c in range(n_cols):
            val = _normalize_cell(raw_df.iloc[r, c])
            t, m = _parse_term_mileage(val)
            if t is not None and m is not None:
                current = val
                hits += 1
            elif current:
                main_h = (
                    _normalize_cell(raw_df.iloc[header_row, c]).lower()
                    if r != header_row
                    else ""
                )
                if main_h and main_h != "rental":
                    current = ""
            filled.append(current)
        if hits > best_hits:
            best_hits = hits
            best_filled = filled

    return best_filled


def auto_detect_recipe(raw_df: pd.DataFrame) -> DetectionRecipe:
    """Detect whether a sheet is a quote matrix, term*mileage matrix, stacked grid, or flat table."""
    if _is_quote_matrix(raw_df):
        return DetectionRecipe(
            layout_type="quote_matrix",
            header_row=0,
            id_columns=[
                "vehicle",
                "cap_id",
                "quote_ref",
                "maintenance",
                "payment_profile",
                "upfront",
                "term",
                "mileage",
            ],
            value_columns=["customer_rental", "funder_rental"],
            rate_types=["Customer", "Funder"],
            notes=[
                "Detected stacked quote matrix with payment profiles (e.g. 12+23) and Customer/Funder rentals."
            ],
        )

    header_row
