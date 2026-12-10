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


@dataclass
class DetectionRecipe:
    layout_type: str  # "flat", "matrix", or "stacked"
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


def _read_raw_sheet(source: str | Path | io.BytesIO, sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a worksheet with no assumed header row using calamine or openpyxl fallback."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        if path.suffix.lower() == ".csv":
            return pd.read_csv(path, header=None, low_memory=False)
        try:
            return pd.read_excel(path, sheet_name=sheet_name, header=None, engine="calamine")
        except Exception:
            return pd.read_excel(path, sheet_name=sheet_name, header=None, engine="openpyxl")

    source.seek(0)
    try:
        return pd.read_excel(source, sheet_name=sheet_name, header=None, engine="calamine")
    except Exception:
        source.seek(0)
        return pd.read_excel(source, sheet_name=sheet_name, header=None, engine="openpyxl")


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
                # Keep carrying the active matrix block until a new term*mileage token or non-rental header appears
                main_h = _normalize_cell(raw_df.iloc[header_row, c]).lower() if r != header_row else ""
                if main_h and main_h != "rental":
                    current = ""
            filled.append(current)
        if hits > best_hits:
            best_hits = hits
            best_filled = filled

    return best_filled


def auto_detect_recipe(raw_df: pd.DataFrame) -> DetectionRecipe:
    """Detect whether a sheet is a flat table, matrix grid, or vertically stacked grid."""
    header_row = _find_header_row(raw_df)
    header_vals = [_normalize_cell(v) for v in raw_df.iloc[header_row]]
    ff_matrix = _forward_fill_matrix_row(raw_df, header_row)

    matrix_tokens = sorted({tok for tok in ff_matrix if tok})

    rate_types: set[str] = set()
    for r in range(max(0, header_row - 3), min(len(raw_df), header_row + 2)):
        for v in raw_df.iloc[r]:
            s = _normalize_cell(v)
            if s.lower() in {"finance", "service", "total"}:
                rate_types.add(s)
    if len(matrix_tokens) >= 2 and any(h.lower() == "rental" for h in header_vals):
        rate_types.add("Finance")

    stacked_headers = 0
    for r in range(header_row + 2, len(raw_df)):
        row_str = " ".join(_normalize_cell(v).lower() for v in raw_df.iloc[r])
        if "cap code" in row_str and ("manufacturer" in row_str or "rental" in row_str):
            stacked_headers += 1

    id_cols = [
        h if h else f"col_{i}"
        for i, h in enumerate(header_vals)
        if not ff_matrix[i] and _parse_term_mileage(h) == (None, None)
    ]
    val_cols = [h if h else f"col_{i}" for i, h in enumerate(header_vals) if h]

    notes: list[str] = []
    if len(matrix_tokens) >= 2:
        layout_type = "matrix"
        notes.append(f"Detected {len(matrix_tokens)} term*mileage matrix blocks.")
        if rate_types:
            notes.append(f"Detected rate types: {', '.join(sorted(rate_types))}.")
    elif stacked_headers > 0:
        layout_type = "stacked"
        notes.append(f"Detected {stacked_headers} repeated header block(s).")
    else:
        layout_type = "flat"
        notes.append("Detected flat tabular ratebook layout.")

    return DetectionRecipe(
        layout_type=layout_type,
        header_row=header_row,
        id_columns=id_cols,
        value_columns=val_cols,
        rate_types=sorted(rate_types),
        notes=notes,
    )


def _unpivot_matrix_sheet(raw_df: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Unpivot a term*mileage matrix sheet into normalized rows with term, mileage, and annual_mileage."""
    n_cols = raw_df.shape[1]
    main_headers = [_normalize_cell(v) for v in raw_df.iloc[header_row]]
    ff_matrix = _forward_fill_matrix_row(raw_df, header_row)

    # Locate sub-header row (e.g. Finance / Service / Total) if present
    sub_row_idx: int | None = None
    for r in range(max(0, header_row - 3), min(len(raw_df), header_row + 3)):
        if r == header_row:
            continue
        row_lower = {_normalize_cell(v).lower() for v in raw_df.iloc[r]}
        if row_lower & {"finance", "service", "total"}:
            sub_row_idx = r
            break

    sub_headers = (
        [_normalize_cell(v) for v in raw_df.iloc[sub_row_idx]]
        if sub_row_idx is not None
        else [""] * n_cols
    )

    matrix_specs: list[dict[str, Any]] = []
    static_cols: list[tuple[int, str]] = []
    seen_static: dict[str, int] = {}

    for c_idx in range(n_cols):
        term, total_mileage = _parse_term_mileage(ff_matrix[c_idx])
        h_lower = main_headers[c_idx].lower()
        if term is not None and total_mileage is not None and (h_lower == "rental" or not main_headers[c_idx]):
            sub_val = sub_headers[c_idx]
            rtype = sub_val if sub_val else "Finance"
            annual_mileage = int(round(total_mileage / (term / 12.0))) if term > 0 else np.nan
            matrix_specs.append({
                "col_idx": c_idx,
                "term": term,
                "mileage": total_mileage,
                "annual_mileage": annual_mileage,
                "rental_type": rtype,
            })
        else:
            base_name = main_headers[c_idx] if main_headers[c_idx] else f"col_{c_idx}"
            cnt = seen_static.get(base_name, 0)
            seen_static[base_name] = cnt + 1
            col_name = base_name if cnt == 0 else f"{base_name}_{cnt}"
            static_cols.append((c_idx, col_name))

    if not matrix_specs:
        col_names = [name for _, name in static_cols]
        body = raw_df.iloc[header_row + 1 :].copy()
        body.columns = col_names
        return body.dropna(how="all").reset_index(drop=True)

    # Determine where actual data rows begin (after header_row and sub_row_idx if below header_row)
    data_start = header_row + 1
    if sub_row_idx is not None and sub_row_idx >= data_start:
        data_start = sub_row_idx + 1

    body = raw_df.iloc[data_start:].dropna(how="all").copy()
    rename_map: dict[int, str] = {idx: name for idx, name in static_cols}
    for spec in matrix_specs:
        rename_map[spec["col_idx"]] = f"__m_{spec['col_idx']}"

    body = body.rename(columns=rename_map)
    id_vars = [name for _, name in static_cols]
    value_vars = [f"__m_{spec['col_idx']}" for spec in matrix_specs]
    meta_lookup = {f"__m_{spec['col_idx']}": spec for spec in matrix_specs}

    melted = body.melt(
        id_vars=id_vars,
        value_vars=value_vars,
        var_name="__m_col",
        value_name="rental",
    )

    ren_str = melted["rental"].astype(str).str.strip()
    melted = melted[melted["rental"].notna() & ren_str.ne("") & ren_str.str.lower().ne("nan")]

    melted["term"] = melted["__m_col"].map(lambda k: meta_lookup[k]["term"])
    melted["mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["mileage"])
    melted["annual_mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["annual_mileage"])
    melted["rental_type"] = melted["__m_col"].map(lambda k: meta_lookup[k]["rental_type"])
    melted = melted.drop(columns=["__m_col"])

    melted["rental"] = pd.to_numeric(melted["rental"], errors="coerce")
    melted = melted.dropna(subset=["rental"])

    front_order = [
        c
        for c in [
            "Manufacturer",
            "Model",
            "Vehicle Description",
            "CAP CODE",
            "CAP ID",
            "term",
            "mileage",
            "annual_mileage",
            "rental_type",
            "rental",
        ]
        if c in melted.columns
    ]
    rest_order = [c for c in melted.columns if c not in front_order]
    return melted[front_order + rest_order].reset_index(drop=True)


def clean_ratebook_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Consolidate rental columns, remove repeated headers, and drop empty columns."""
    if df is None or df.empty:
        return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()

    out = df.copy()

    rename_map: dict[str, str] = {}
    if "Dec-26" in out.columns and "manufacturer" not in out.columns:
        rename_map["Dec-26"] = "manufacturer"

    if rename_map:
        out = out.rename(columns=rename_map)

    rate_type_cols = [c for c in ["Finance", "Service", "Total"] if c in out.columns]
    rental_sources = [c for c in ["rental", "val_0"] + rate_type_cols if c in out.columns]

    if rental_sources:
        source_series = pd.Series(pd.NA, index=out.index, dtype="object")
        for col in reversed(rental_sources):
            s = _as_series(out, col)
            s_str = s.astype(str).str.strip()
            mask = s.notna() & s_str.ne("") & s_str.str.lower().ne("nan")
            source_series = source_series.where(~mask, col)

        coalesced = pd.Series(pd.NA, index=out.index, dtype="object")
        priority_order = [c for c in ["val_0"] + rate_type_cols + ["rental"] if c in out.columns]
        for col in priority_order:
            s = _as_series(out, col)
            s_str = s.astype(str).str.strip()
            mask = coalesced.isna() & s.notna() & s_str.ne("") & s_str.str.lower().ne("nan")
            coalesced = coalesced.where(~mask, s)

        cols_to_drop = [c for c in ["val_0"] + rate_type_cols if c in out.columns]
        if "rental" in out.columns:
            cols_to_drop.append("rental")
        out = out.drop(columns=cols_to_drop)

        insert_at = min(4, len(out.columns))
        out.insert(insert_at, "rental", coalesced)

        if "rental_type" not in out.columns:
            rental_type = source_series.replace({
                "Finance": "Finance",
                "Service": "Service",
                "Total": "Total",
                "val_0": "Rental",
                "rental": "Rental",
            })
            out.insert(insert_at + 1, "rental_type", rental_type)

    for cap_col in ["cap_code", "CAP CODE"]:
        if cap_col in out.columns:
            cap_s = _as_series(out, cap_col)
            out = out[cap_s.astype(str).str.strip().str.upper() != "CAP CODE"]
    if "rental" in out.columns:
        ren_s = _as_series(out, "rental")
        out = out[ren_s.astype(str).str.strip().str.lower() != "rental"]

    if "rental" in out.columns:
        ren_s = _as_series(out, "rental")
        numeric_rental = pd.to_numeric(ren_s, errors="coerce")
        if numeric_rental.notna().any():
            out["rental"] = numeric_rental

    out = out.loc[:, ~out.columns.duplicated()]
    out = out.dropna(axis=1, how="all")

    keep_cols: list[str] = []
    for col in out.columns:
        s = _as_series(out, col)
        non_null = s.dropna().astype(str).str.strip()
        meaningful = non_null[~non_null.str.lower().isin(["", "nan", "none", "<na>"])]
        if len(meaningful) > 0:
            keep_cols.append(col)
    out = out[keep_cols]

    return out.reset_index(drop=True)


def convert_ratebook(
    source: str | Path | io.BytesIO,
    sheet_name: str | int = 0,
) -> tuple[pd.DataFrame, DetectionRecipe]:
    """Read a ratebook sheet, auto-detect its layout, normalize rows, and clean columns."""
    raw_df = _read_raw_sheet(source, sheet_name=sheet_name)
    recipe = auto_detect_recipe(raw_df)

    if recipe.layout_type == "matrix":
        df = _unpivot_matrix_sheet(raw_df, header_row=recipe.header_row)
    else:
        h_row = recipe.header_row
        header_vals = [_normalize_cell(v) for v in raw_df.iloc[h_row]]
        col_names = [h if h else f"col_{i}" for i, h in enumerate(header_vals)]
        df = raw_df.iloc[h_row + 1 :].copy()
        df.columns = col_names
        df = df.dropna(how="all")

    cleaned_df = clean_ratebook_columns(df)
    return cleaned_df, recipe
