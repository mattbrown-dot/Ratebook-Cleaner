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
TERM_ONLY_PATTERN = re.compile(r"^\s*(\d{2,3})\s*(?:m|mo|mos|months?)?\s*$", re.I)
MILEAGE_PATTERN = re.compile(r"^\s*(\d[\d,\s]*)\s*([kKmM]?)\s*$")


@dataclass
class DetectionRecipe:
    layout_type: str  # "flat", "matrix", or "stacked"
    header_row: int = 0
    id_columns: list[str] = field(default_factory=list)
    value_columns: list[str] = field(default_factory=list)
    rate_types: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def _normalize_cell(val: Any) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    return str(val).strip()


def _parse_term_mileage(token: str) -> tuple[int | None, int | None]:
    """Parse tokens like '24*10K', '36x15k', or '60_25K' into (term_months, annual_mileage)."""
    text = token.strip()
    match = TERM_MILEAGE_PATTERN.match(text)
    if not match:
        return None, None
    term = int(match.group(1))
    raw_miles = int(match.group(2))
    suffix = match.group(3).lower()
    mileage = raw_miles * 1000 if suffix == "k" else raw_miles
    return term, mileage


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

    # BytesIO / uploaded file-like object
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
    """Locate the primary header row containing vehicle/lease identifiers or matrix keys."""
    markers = {
        "cap code",
        "cap_code",
        "cap id",
        "manufacturer",
        "make",
        "model",
        "vehicle description",
        "description",
        "term",
        "mileage",
        "rental",
        "finance",
        "service",
        "total",
    }
    best_row = 0
    best_score = -1

    scan_limit = min(len(raw_df), 25)
    for r in range(scan_limit):
        row_vals = [_normalize_cell(v).lower() for v in raw_df.iloc[r]]
        score = 0
        matrix_hits = 0
        for cell in row_vals:
            if not cell:
                continue
            if cell in markers or any(m in cell for m in markers):
                score += 2
            t, m = _parse_term_mileage(cell)
            if t is not None and m is not None:
                matrix_hits += 1
                score += 2
        if matrix_hits >= 2:
            score += 4
        if score > best_score:
            best_score = score
            best_row = r

    return best_row


def auto_detect_recipe(raw_df: pd.DataFrame) -> DetectionRecipe:
    """Detect whether a sheet is a flat table, matrix grid, or vertically stacked grid."""
    header_row = _find_header_row(raw_df)
    header_vals = [_normalize_cell(v) for v in raw_df.iloc[header_row]]
    sub_header_vals = (
        [_normalize_cell(v) for v in raw_df.iloc[header_row + 1]]
        if header_row + 1 < len(raw_df)
        else []
    )

    matrix_cols = []
    for idx, h in enumerate(header_vals):
        t, m = _parse_term_mileage(h)
        if t is not None and m is not None:
            matrix_cols.append((idx, h, t, m))

    rate_types = sorted({
        v.strip()
        for v in sub_header_vals
        if v.strip().lower() in {"finance", "service", "total", "rental"}
    })

    # Detect repeated header blocks further down the sheet (stacked grids)
    stacked_headers = 0
    for r in range(header_row + 2, len(raw_df)):
        row_str = " ".join(_normalize_cell(v).lower() for v in raw_df.iloc[r])
        if "cap code" in row_str and ("manufacturer" in row_str or "rental" in row_str):
            stacked_headers += 1

    id_cols = [
        h if h else f"col_{i}"
        for i, h in enumerate(header_vals)
        if _parse_term_mileage(h) == (None, None)
    ]
    val_cols = [h if h else f"col_{i}" for i, h in enumerate(header_vals) if h]

    notes: list[str] = []
    if len(matrix_cols) >= 2:
        layout_type = "matrix"
        notes.append(f"Detected {len(matrix_cols)} term*mileage matrix blocks.")
        if rate_types:
            notes.append(f"Detected sub-header rate types: {', '.join(rate_types)}.")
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
        rate_types=rate_types,
        notes=notes,
    )


def _unpivot_matrix_block(
    block_df: pd.DataFrame,
    header_row_vals: list[str],
    sub_header_vals: list[str],
    data_start_offset: int,
) -> pd.DataFrame:
    """Melt a matrix block (e.g. 24*10K with Finance/Service/Total sub-headers) into long rows."""
    n_cols = block_df.shape[1]
    col_names: list[str] = []
    for c in range(n_cols):
        base = header_row_vals[c] if c < len(header_row_vals) and header_row_vals[c] else f"col_{c}"
        sub = sub_header_vals[c] if c < len(sub_header_vals) and sub_header_vals[c] else ""
        if sub and sub.lower() != "rental":
            col_names.append(f"{base}__{sub}")
        else:
            col_names.append(base)

    # Deduplicate column names cleanly while keeping track of matrix slots
    seen: dict[str, int] = {}
    unique_cols: list[str] = []
    for name in col_names:
        count = seen.get(name, 0)
        seen[name] = count + 1
        unique_cols.append(name if count == 0 else f"{name}_{count}")

    body = block_df.iloc[data_start_offset:].copy()
    body.columns = unique_cols
    body = body.dropna(how="all")

    matrix_specs: list[tuple[str, int | None, int | None, str | None]] = []
    id_cols: list[str] = []

    for c_idx, col_name in enumerate(unique_cols):
        raw_top = header_row_vals[c_idx] if c_idx < len(header_row_vals) else ""
        # Forward-fill matrix header (e.g. '24*10K' spanning Finance/Service/Total columns)
        if not raw_top and c_idx > 0:
            for prev_idx in range(c_idx - 1, -1, -1):
                prev_top = header_row_vals[prev_idx] if prev_idx < len(header_row_vals) else ""
                t_prev, m_prev = _parse_term_mileage(prev_top)
                if t_prev is not None and m_prev is not None:
                    raw_top = prev_top
                    break

        term, mileage = _parse_term_mileage(raw_top)
        sub_val = sub_header_vals[c_idx] if c_idx < len(sub_header_vals) else ""
        if term is not None and mileage is not None:
            rtype = sub_val if sub_val else "Rental"
            matrix_specs.append((col_name, term, mileage, rtype))
        else:
            id_cols.append(col_name)

    if not matrix_specs:
        return body.reset_index(drop=True)

    records: list[dict[str, Any]] = []
    id_data = body[id_cols].to_dict(orient="records")
    for row_idx, (_, row) in enumerate(body.iterrows()):
        base_rec = dict(id_data[row_idx])
        for col_name, term, mileage, rtype in matrix_specs:
            val = row[col_name]
            if pd.isna(val) or _normalize_cell(val) == "":
                continue
            rec = dict(base_rec)
            rec["term"] = term
            rec["mileage"] = mileage
            rec["rental_type"] = rtype
            rec["rental"] = val
            records.append(rec)

    return pd.DataFrame(records) if records else pd.DataFrame(columns=id_cols + ["term", "mileage", "rental_type", "rental"])


def clean_ratebook_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Consolidate rental columns, remove repeated headers, and drop empty columns."""
    if df is None or df.empty:
        return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()

    out = df.copy()

    # Standardize common vehicle/spec headers where generic/date headers appear
    rename_map: dict[str, str] = {}
    if "Dec-26" in out.columns and "manufacturer" not in out.columns:
        rename_map["Dec-26"] = "manufacturer"

    spec_fallbacks = {
        "col_1": "model",
        "col_2": "vehicle_description",
        "col_4": "cap_id",
        "col_5": "mst",
        "col_6": "otr",
        "col_7": "p11d",
        "col_8": "fuel",
        "col_93": "co2_emissions",
        "col_94": "combined_mpg",
        "col_95": "ncap_rating",
        "col_96": "euro_rating",
        "col_97": "ins_group",
        "col_98": "rde_cert_level",
        "col_99": "emissions_test_cycle",
        "col_100": "wltp_co2_comb_min",
        "col_101": "wltp_cons_comb_mpg",
        "col_102": "model_year",
    }
    for src, dst in spec_fallbacks.items():
        if src in out.columns and dst not in out.columns:
            rename_map[src] = dst

    if rename_map:
        out = out.rename(columns=rename_map)

    # Consolidate scattered rental / rate-type columns into one 'rental' + 'rental_type'
    rate_type_cols = [c for c in ["Finance", "Service", "Total"] if c in out.columns]
    rental_sources = [c for c in ["rental", "val_0"] + rate_type_cols if c in out.columns]

    if rental_sources:
        source_series = pd.Series(pd.NA, index=out.index, dtype="object")
        for col in reversed(rental_sources):
            s_str = out[col].astype(str).str.strip()
            mask = out[col].notna() & s_str.ne("") & s_str.str.lower().ne("nan")
            source_series = source_series.where(~mask, col)

        coalesced = pd.Series(pd.NA, index=out.index, dtype="object")
        priority_order = [c for c in ["val_0"] + rate_type_cols + ["rental"] if c in out.columns]
        for col in priority_order:
            s_str = out[col].astype(str).str.strip()
            mask = coalesced.isna() & out[col].notna() & s_str.ne("") & s_str.str.lower().ne("nan")
            coalesced = coalesced.where(~mask, out[col])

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
        else:
            existing_rt = out["rental_type"].astype(str).str.strip()
            mapped_rt = source_series.replace({
                "Finance": "Finance",
                "Service": "Service",
                "Total": "Total",
                "val_0": "Rental",
                "rental": "Rental",
            })
            missing_rt = out["rental_type"].isna() | existing_rt.eq("") | existing_rt.str.lower().eq("nan")
            out["rental_type"] = out["rental_type"].where(~missing_rt, mapped_rt)

    # Remove repeated sub-header rows (e.g. CAP CODE or literal 'Rental' header rows)
    for cap_col in ["cap_code", "CAP CODE"]:
        if cap_col in out.columns:
            out = out[out[cap_col].astype(str).str.strip().str.upper() != "CAP CODE"]
    if "rental" in out.columns:
        out = out[out["rental"].astype(str).str.strip().str.lower() != "rental"]

    # Convert 'rental' to numeric where possible
    if "rental" in out.columns:
        numeric_rental = pd.to_numeric(out["rental"], errors="coerce")
        if numeric_rental.notna().any():
            out["rental"] = numeric_rental

    # Drop completely empty columns (including columns with only whitespace or 'nan')
    out = out.dropna(axis=1, how="all")
    keep_cols: list[str] = []
    for col in out.columns:
        non_null = out[col].dropna().astype(str).str.strip()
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

    h_row = recipe.header_row
    header_vals = [_normalize_cell(v) for v in raw_df.iloc[h_row]]
    sub_vals = (
        [_normalize_cell(v) for v in raw_df.iloc[h_row + 1]]
        if h_row + 1 < len(raw_df)
        else []
    )

    if recipe.layout_type == "matrix":
        has_sub_headers = any(
            v.lower() in {"finance", "service", "total", "rental"} for v in sub_vals
        )
        offset = 2 if has_sub_headers else 1
        df = _unpivot_matrix_block(
            raw_df.iloc[h_row:],
            header_row_vals=header_vals,
            sub_header_vals=sub_vals if has_sub_headers else [],
            data_start_offset=offset,
        )
    else:
        col_names = [h if h else f"col_{i}" for i, h in enumerate(header_vals)]
        df = raw_df.iloc[h_row + 1 :].copy()
        df.columns = col_names
        df = df.dropna(how="all")

    cleaned_df = clean_ratebook_columns(df)
    return cleaned_df, recipe


if __name__ == "__main__":
    sample_