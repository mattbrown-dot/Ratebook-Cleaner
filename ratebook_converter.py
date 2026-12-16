from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd


TERM_MILEAGE_PATTERN = re.compile(
    r"^\s*(\d{2,3})\s*[*x/_\-]\s*(\d+)\s*([kKmM]?)\s*$"
)
TERM_ONLY_PATTERN = re.compile(
    r"^\s*(\d{1,3})\s*(?:m|mo|mos|mths?|months?)\s*$", re.IGNORECASE
)
MPA_MILEAGE_PATTERN = re.compile(
    r"^\s*(\d[\d,\s]*)\s*(?:mpa|pa|miles?(?:\s*p\.?\s*a\.?|\s*per\s*annum)?)\s*$",
    re.IGNORECASE,
)
PAYMENT_PROFILE_PATTERN = re.compile(r"^\s*(\d+)\s*\+\s*(\d+)\s*$")
UPFRONT_COLUMN_PATTERN = re.compile(
    r"^(?:payment[_\s-]*plan|upfront|initial[_\s-]*(?:rentals?|payments?)|down[_\s-]*payment|spread[_\s-]*rentals?)$",
    re.IGNORECASE,
)
UPFRONT_WORD_MAP: dict[str, int] = {
    "one": 1,
    "single": 1,
    "three": 3,
    "six": 6,
    "nine": 9,
    "twelve": 12,
}
ALLOWED_UPFRONT_VALUES = {1, 3, 6, 9, 12}
ALLOWED_TERMS = {24, 36, 48}
MAX_ANNUAL_MILEAGE = 30000
RATE_SUBHEADERS = {
    "finance",
    "service",
    "total",
    "xs ppm",
    "xs_ppm",
    "maintenance",
    "non-maintenance",
    "#name?",
}
EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}
OLE2_MAGIC = b"\xd0\xcf\x11\xe0"
ZIP_MAGIC = b"PK"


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
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return str(val).strip()


def _parse_term_token(token: str) -> int | None:
    s = _normalize_cell(token)
    if not s:
        return None
    match = TERM_ONLY_PATTERN.match(s)
    if not match:
        return None
    val = int(match.group(1))
    return val if 6 <= val <= 120 else None


def _parse_mpa_token(token: str) -> int | None:
    s = _normalize_cell(token)
    if not s:
        return None
    match = MPA_MILEAGE_PATTERN.match(s)
    if match:
        cleaned = re.sub(r"[\s,]+", "", match.group(1))
        if cleaned.isdigit():
            val = int(cleaned)
            return val if 1000 <= val <= 250000 else None
    k_match = re.match(r"^\s*(\d{1,3})\s*[kK]\s*(?:mpa|pa|miles?)?\s*$", s)
    if k_match:
        val = int(k_match.group(1)) * 1000
        return val if 1000 <= val <= 250000 else None
    plain_num = re.sub(r"[\s,]+", "", s)
    if plain_num.isdigit():
        val = int(plain_num)
        if 4000 <= val <= 100000 and val % 500 == 0:
            return val
    return None


def _detect_sheet_upfront(raw_df: pd.DataFrame) -> int | None:
    """Check C2 (initial payment value under 'Initial Payments') or nearby metadata for upfront months."""
    if raw_df is None or raw_df.empty:
        return None

    if raw_df.shape[0] > 1 and raw_df.shape[1] > 2:
        c1_text = _normalize_cell(raw_df.iloc[0, 2]).lower()
        c2_val = extract_upfront_months(raw_df.iloc[1, 2])
        if c2_val is not None and ("initial" in c1_text or "upfront" in c1_text or "payment" in c1_text):
            return c2_val
        if c2_val is not None and not c1_text:
            return c2_val

    scan_rows = min(len(raw_df), 7)
    for r in range(scan_rows):
        for c in range(raw_df.shape[1]):
            cell_text = _normalize_cell(raw_df.iloc[r, c]).lower()
            if "initial" in cell_text and "payment" in cell_text:
                if r + 1 < len(raw_df):
                    val = extract_upfront_months(raw_df.iloc[r + 1, c])
                    if val is not None:
                        return val
                if c + 1 < raw_df.shape[1]:
                    val = extract_upfront_months(raw_df.iloc[r, c + 1])
                    if val is not None:
                        return val

    return None


def _has_binary_magic(source: str | Path | io.BytesIO) -> bool:
    """Check whether the stream/file starts with OLE2 (.xls) or ZIP (.xlsx) magic bytes."""
    if isinstance(source, (str, Path)):
        try:
            with open(source, "rb") as fh:
                magic = fh.read(4)
            return magic.startswith(ZIP_MAGIC) or magic.startswith(OLE2_MAGIC)
        except OSError:
            return False

    source.seek(0)
    magic = source.read(4)
    source.seek(0)
    return magic.startswith(ZIP_MAGIC) or magic.startswith(OLE2_MAGIC)


def is_excel_source(source: str | Path | io.BytesIO, filename: str | None = None) -> bool:
    """Return True if the file or buffer is an Excel (.xls / .xlsx) workbook."""
    if filename:
        ext = Path(filename).suffix.lower()
        if ext in EXCEL_EXTENSIONS:
            return True
        if ext == ".csv":
            return False

    if isinstance(source, (str, Path)):
        ext = Path(source).suffix.lower()
        if ext in EXCEL_EXTENSIONS:
            return True
        if ext == ".csv":
            return False
        return _has_binary_magic(source)

    return _has_binary_magic(source)


def _read_excel_with_engines(
    source: str | Path | io.BytesIO,
    sheet_name: str | int = 0,
    header: int | None = None,
) -> pd.DataFrame:
    """Read an Excel sheet trying xlrd, calamine, and openpyxl."""
    engines = ("xlrd", "calamine", "openpyxl")
    failures: list[str] = []
    for eng in engines:
        if isinstance(source, io.BytesIO):
            source.seek(0)
        try:
            df = pd.read_excel(source, sheet_name=sheet_name, header=header, engine=eng)
            if isinstance(df, dict):
                first_key = next(iter(df))
                df = df[first_key]
            if df is not None:
                return df
        except Exception as exc:
            failures.append(f"{eng}: {type(exc).__name__}: {exc}")
            continue

    raise ValueError(
        "Excel reader could not parse this workbook ("
        + "; ".join(failures)
        + ")."
    )


def extract_upfront_months(val: Any) -> int | None:
    """Extract upfront rental count strictly as 1, 3, 6, 9, or 12, or return None."""
    s = _normalize_cell(val).lower()
    if not s or s in {"nan", "none", "<na>"}:
        return None

    prof_match = PAYMENT_PROFILE_PATTERN.match(s)
    if prof_match:
        leading = int(prof_match.group(1))
        return leading if leading in ALLOWED_UPFRONT_VALUES else None

    try:
        num = float(s)
        if num.is_integer() and int(num) in ALLOWED_UPFRONT_VALUES:
            return int(num)
    except ValueError:
        pass

    word_match = re.search(
        r"\b(one|single|three|six|nine|twelve)\b(?:\s+(?:down|upfront|initial|advance|payment|payments|rental|rentals))?",
        s,
    )
    if word_match:
        return UPFRONT_WORD_MAP[word_match.group(1)]

    return None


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
    """Convert a rate type like 'Finance', 'Service', 'Total', or 'XS PPM' into a column name."""
    raw = _normalize_cell(label).lower()
    if raw in {"xs ppm", "xs_ppm"}:
        return "xs_ppm"
    if raw in {"service", "#name?"}:
        return "service_rental"
    cleaned = re.sub(r"[^a-z0-9]+", "_", raw).strip("_")
    if not cleaned:
        cleaned = "rental"
    return cleaned if cleaned.endswith("_rental") else f"{cleaned}_rental"


def _parse_term_mileage(token: str) -> tuple[int | None, int | None]:
    """Parse tokens like '24*10K', '36x15k', or '60_25K' into (term_months, total_mileage)."""
    text = _normalize_cell(token)
    if not text:
        return None, None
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
    if raw_df is None or raw_df.empty:
        return False
    has_customer = False
    has_funder = False
    has_profile = False
    scan_rows = min(len(raw_df), 200)
    for r in range(scan_rows):
        for v in raw_df.iloc[r]:
            s = _normalize_cell(v).lower()
            if not s:
                continue
            if s == "customer":
                has_customer = True
            elif s == "funder":
                has_funder = True
            elif PAYMENT_PROFILE_PATTERN.match(s):
                has_profile = True
        if has_customer and has_funder and has_profile:
            return True
    return False


def _read_csv_safe(source: str | Path | io.BytesIO, **kwargs: Any) -> pd.DataFrame:
    """Read a CSV trying UTF-8, Windows-1252, and Latin-1 with ragged-row fallbacks."""
    if _has_binary_magic(source):
        raise ValueError("File is a binary Excel workbook and cannot be read as CSV.")

    encodings = ("utf-8", "cp1252", "latin1")

    for enc in encodings:
        for extra in (
            {},
            {"on_bad_lines": "skip"},
            {"sep": None, "engine": "python", "on_bad_lines": "skip"},
        ):
            if isinstance(source, io.BytesIO):
                source.seek(0)
            merged_kwargs = {**kwargs, **extra}
            if merged_kwargs.get("engine") == "python":
                merged_kwargs.pop("low_memory", None)
            else:
                merged_kwargs.setdefault("low_memory", False)
            try:
                df = pd.read_csv(source, encoding=enc, **merged_kwargs)
                if df is not None and not df.empty:
                    return df
            except UnicodeDecodeError:
                break
            except Exception:
                continue

    if isinstance(source, io.BytesIO):
        source.seek(0)
    fallback_kwargs = {k: v for k, v in kwargs.items() if k != "low_memory"}
    return pd.read_csv(
        source,
        encoding="cp1252",
        encoding_errors="replace",
        sep=None,
        engine="python",
        on_bad_lines="skip",
        **fallback_kwargs,
    )


def _read_raw_sheet(source: str | Path | io.BytesIO, sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a CSV or Excel worksheet with no assumed header row."""
    if isinstance(source, io.BytesIO):
        source.seek(0)

    if is_excel_source(source):
        target_sheet: str | int = 0 if sheet_name in (None, "CSV") else sheet_name
        return _read_excel_with_engines(source, sheet_name=target_sheet, header=None)

    return _read_csv_safe(source, header=None)


def list_excel_sheets(source: str | Path | io.BytesIO, filename: str | None = None) -> list[str]:
    """Return sheet names for an Excel workbook."""
    if isinstance(source, io.BytesIO):
        source.seek(0)

    if not is_excel_source(source, filename=filename):
        return ["CSV"]

    failures: list[str] = []
    for eng in ("xlrd", "calamine", "openpyxl"):
        if isinstance(source, io.BytesIO):
            source.seek(0)
        try:
            with pd.ExcelFile(source, engine=eng) as xl:
                names = [str(n) for n in xl.sheet_names]
                if names:
                    return names
        except Exception as exc:
            failures.append(f"{eng}: {type(exc).__name__}: {exc}")
            continue

    raise ValueError(
        "Could not list worksheets in this Excel file ("
        + "; ".join(failures)
        + ")."
    )


def _find_header_row(raw_df: pd.DataFrame) -> int:
    """Locate the main column header row (e.g. CAP Code, Vehicle Brand, Finance, Service)."""
    if raw_df is None or raw_df.empty:
        return 0

    markers = {
        "cap code",
        "cap_code",
        "cap id",
        "manufacturer",
        "make",
        "model",
        "vehicle brand",
        "vehicle model",
        "vehicle description",
        "description",
    }
    best_row = 0
    best_score = -1

    scan_limit = min(len(raw_df), 30)
    for r in range(scan_limit):
        row_vals = [_normalize_cell(v).lower() for v in raw_df.iloc[r]]
        score = 0
        for cell in row_vals:
            if not cell:
                continue
            if cell in markers or any(m in cell for m in markers):
                score += 3
            if cell in {"rental", "finance", "service", "total", "xs ppm", "#name?"}:
                score += 1
        if score > best_score:
            best_score = score
            best_row = r

    return best_row


def _has_grouped_term_mpa_blocks(raw_df: pd.DataFrame) -> bool:
    """Detect sheets with repeating rate subheader groups (e.g. Finance/Service/Total/XS PPM)."""
    if raw_df is None or raw_df.empty:
        return False
    sub_hits = 0
    scan_limit = min(len(raw_df), 60)
    for r in range(scan_limit):
        for v in raw_df.iloc[r]:
            if _normalize_cell(v).lower() in RATE_SUBHEADERS:
                sub_hits += 1
    return sub_hits >= 4


def auto_detect_recipe(raw_df: pd.DataFrame) -> DetectionRecipe:
    """Detect whether a sheet is a quote matrix, term*mileage matrix, stacked grid, or flat table."""
    if raw_df is None or raw_df.empty:
        return DetectionRecipe(layout_type="flat", header_row=0, notes=["Empty input."])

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

    header_row = min(_find_header_row(raw_df), len(raw_df) - 1)

    if _has_grouped_term_mpa_blocks(raw_df):
        return DetectionRecipe(
            layout_type="matrix",
            header_row=header_row,
            id_columns=["upfront", "term", "annual_mileage", "mileage"],
            value_columns=["finance_rental", "service_rental", "total_rental", "xs_ppm"],
            rate_types=["Finance", "Service", "Total", "XS PPM"],
            notes=[
                "Detected repeating matrix rate blocks; unpivoting terms 24/36/48 up to 30,000 annual miles."
            ],
        )

    header_vals = [_normalize_cell(v) for v in raw_df.iloc[header_row]]
    return DetectionRecipe(
        layout_type="flat",
        header_row=header_row,
        id_columns=[h if h else f"col_{i}" for i, h in enumerate(header_vals)],
        value_columns=[h if h else f"col_{i}" for i, h in enumerate(header_vals) if h],
        rate_types=[],
        notes=["Detected flat tabular ratebook layout."],
    )


def _pivot_rental_types_wide(
    melted: pd.DataFrame,
    id_vars: list[str],
    term_cols: list[str],
) -> pd.DataFrame:
    """Spread distinct rental_type values into separate columns per vehicle + term/mileage."""
    if melted is None or melted.empty or "rental_type" not in melted.columns or "rental" not in melted.columns:
        return melted

    index_cols = id_vars + [c for c in term_cols if c in melted.columns]
    work = melted.copy()
    work["__rental_col"] = work["rental_type"].map(_slug_rental_type)
    work["__seq"] = work.groupby(index_cols + ["__rental_col"], dropna=False).cumcount()

    pivoted = work.pivot_table(
        index=index_cols + ["__seq"],
        columns="__rental_col",
        values="rental",
        aggfunc="first",
    ).reset_index()
    pivoted = pivoted.drop(columns=["__seq"])
    pivoted.columns.name = None

    rental_type_cols = [c for c in pivoted.columns if c not in index_cols]
    for rc in rental_type_cols:
        pivoted[rc] = pd.to_numeric(pivoted[rc], errors="coerce")

    front_order = [
        c
        for c in [
            "CAP Code",
            "IDS ID",
            "Vehicle Brand",
            "Vehicle Model",
            "Vehicle Derivative",
            "P11D",
            "Rentals in P11D",
            "upfront",
            "term",
            "annual_mileage",
            "mileage",
            "finance_rental",
            "service_rental",
            "total_rental",
            "xs_ppm",
        ]
        if c in pivoted.columns
    ]
    rest_order = [c for c in pivoted.columns if c not in front_order]
    return pivoted[front_order + rest_order].reset_index(drop=True)


def _unpivot_grouped_term_mpa(raw_df: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Unpivot repeating rate blocks for terms (24/36/48) and annual mileages up to 30,000."""
    n_cols = raw_df.shape[1]
    term_by_col: list[int | None] = [None] * n_cols
    mpa_by_col: list[int | None] = [None] * n_cols

    for r in range(len(raw_df)):
        row_vals = [_normalize_cell(raw_df.iloc[r, c]) for c in range(n_cols)]
        terms_in_row = [
            (c, _parse_term_token(s))
            for c, s in enumerate(row_vals)
            if _parse_term_token(s) is not None
        ]
        mpas_in_row = [
            (c, _parse_mpa_token(s))
            for c, s in enumerate(row_vals)
            if _parse_mpa_token(s) is not None
        ]

        if terms_in_row:
            for idx, (c_start, t_val) in enumerate(terms_in_row):
                c_end = terms_in_row[idx + 1][0] if idx + 1 < len(terms_in_row) else n_cols
                for c in range(c_start, c_end):
                    term_by_col[c] = t_val

        if mpas_in_row:
            for idx, (c_start, m_val) in enumerate(mpas_in_row):
                c_end = mpas_in_row[idx + 1][0] if idx + 1 < len(mpas_in_row) else n_cols
                for c in range(c_start, c_end):
                    mpa_by_col[c] = m_val

    sub_headers = [_normalize_cell(raw_df.iloc[header_row, c]) for c in range(n_cols)]

    matrix_specs: list[dict[str, Any]] = []
    static_cols: list[tuple[int, str]] = []
    seen_static: dict[str, int] = {}

    for c_idx in range(n_cols):
        sub_h = sub_headers[c_idx]
        sub_lower = sub_h.lower()
        term_val = term_by_col[c_idx]
        mpa_val = mpa_by_col[c_idx]

        in_target_scope = (
            (term_val in ALLOWED_TERMS if term_val is not None else True)
            and (mpa_val <= MAX_ANNUAL_MILEAGE if mpa_val is not None else True)
        )

        if sub_lower in RATE_SUBHEADERS and in_target_scope:
            total_mileage: Any = (
                int(round(mpa_val * (term_val / 12.0)))
                if term_val is not None and mpa_val is not None and term_val > 0
                else mpa_val
            )
            canon_type = "Service" if sub_lower in {"service", "#name?"} else sub_h
            matrix_specs.append({
                "col_idx": c_idx,
                "term": term_val,
                "annual_mileage": mpa_val,
                "mileage": total_mileage,
                "rental_type": canon_type,
            })
        elif term_val is None and mpa_val is None:
            base_name = sub_h if sub_h else f"col_{c_idx}"
            cnt = seen_static.get(base_name, 0)
            seen_static[base_name] = cnt + 1
            col_name = base_name if cnt == 0 else f"{base_name}_{cnt}"
            static_cols.append((c_idx, col_name))

    if not matrix_specs:
        return pd.DataFrame()

    body = raw_df.iloc[header_row + 1 :].dropna(how="all").copy()
    if body.empty:
        return pd.DataFrame()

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
    melted = melted[melted["rental"].notna() & ren_str.ne("") & ren_str.str.lower().ne("nan")].copy()

    melted["term"] = melted["__m_col"].map(lambda k: meta_lookup[k]["term"])
    melted["annual_mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["annual_mileage"])
    melted["mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["mileage"])
    melted["rental_type"] = melted["__m_col"].map(lambda k: meta_lookup[k]["rental_type"])
    melted = melted.drop(columns=["__m_col"])

    melted["rental"] = pd.to_numeric(melted["rental"], errors="coerce")
    melted = melted.dropna(subset=["rental"])

    term_cols = [c for c in ["term", "annual_mileage", "mileage"] if melted[c].notna().any()]
    for c in ["term", "annual_mileage", "mileage"]:
        if c not in term_cols:
            melted = melted.drop(columns=[c])

    return _pivot_rental_types_wide(
        melted=melted,
        id_vars=id_vars,
        term_cols=term_cols,
    )


def clean_ratebook_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure separate rental-type columns, normalize upfront values, and drop empty columns."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return pd.DataFrame()

    out = df.copy()

    upfront_candidates = [
        c for c in out.columns if UPFRONT_COLUMN_PATTERN.search(str(c).strip())
    ]
    if upfront_candidates:
        target_upfront = "upfront" if "upfront" in out.columns else upfront_candidates[0]
        s = _as_series(out, target_upfront)
        parsed_upfront = s.map(extract_upfront_months)
        if parsed_upfront.notna().any():
            out[target_upfront] = parsed_upfront
            if target_upfront != "upfront" and "upfront" not in out.columns:
                out = out.rename(columns={target_upfront: "upfront"})
    elif "upfront" in out.columns:
        parsed_upfront = _as_series(out, "upfront").map(extract_upfront_months)
        if parsed_upfront.notna().any():
            out["upfront"] = parsed_upfront

    if "rental_type" in out.columns and "rental" in out.columns:
        term_cols = [c for c in ["upfront", "term", "annual_mileage", "mileage"] if c in out.columns]
        id_vars = [c for c in out.columns if c not in term_cols + ["rental_type", "rental"]]
        out = _pivot_rental_types_wide(melted=out, id_vars=id_vars, term_cols=term_cols)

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
    if raw_df is None or not isinstance(raw_df, pd.DataFrame) or raw_df.empty:
        return pd.DataFrame(), DetectionRecipe(layout_type="flat", notes=["No data rows found."])

    sheet_upfront = _detect_sheet_upfront(raw_df)
    recipe = auto_detect_recipe(raw_df)

    if recipe.layout_type == "matrix":
        df = _unpivot_grouped_term_mpa(raw_df, header_row=recipe.header_row)
    else:
        h_row = min(max(recipe.header_row, 0), len(raw_df) - 1)
        header_vals = [_normalize_cell(v) for v in raw_df.iloc[h_row]]
        col_names = [h if h else f"col_{i}" for i, h in enumerate(header_vals)]
        df = raw_df.iloc[h_row + 1 :].copy()
        df.columns = col_names
        df = df.dropna(how="all")

    if sheet_upfront is not None and not df.empty:
        if "upfront" not in df.columns:
            df["upfront"] = sheet_upfront
        else:
            df["upfront"] = df["upfront"].fillna(sheet_upfront)

    cleaned_df = clean_ratebook_columns(df)
    return cleaned_df, recipe
import numpy as np
import pandas as pd


TERM_MILEAGE_PATTERN = re.compile(
    r"^\s*(\d{2,3})\s*[*x/_\-]\s*(\d+)\s*([kKmM]?)\s*$"
)
TERM_ONLY_PATTERN = re.compile(
    r"^\s*(\d{1,3})\s*(?:m|mo|mos|mths?|months?)?\s*$", re.IGNORECASE
)
MPA_MILEAGE_PATTERN = re.compile(
    r"^\s*(\d[\d,\s]*)\s*(?:mpa|pa|miles?(?:\s*p\.?\s*a\.?|\s*per\s*annum)?)\s*$",
    re.IGNORECASE,
)
PAYMENT_PROFILE_PATTERN = re.compile(r"^\s*(\d+)\s*\+\s*(\d+)\s*$")
UPFRONT_COLUMN_PATTERN = re.compile(
    r"^(?:payment[_\s-]*plan|upfront|initial[_\s-]*(?:rentals?|payments?)|down[_\s-]*payment|spread[_\s-]*rentals?)$",
    re.IGNORECASE,
)
UPFRONT_WORD_MAP: dict[str, int] = {
    "one": 1,
    "single": 1,
    "three": 3,
    "six": 6,
    "nine": 9,
    "twelve": 12,
}
ALLOWED_UPFRONT_VALUES = {1, 3, 6, 9, 12}
RATE_SUBHEADERS = {
    "finance",
    "service",
    "total",
    "xs ppm",
    "xs_ppm",
    "maintenance",
    "non-maintenance",
}
EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}
OLE2_MAGIC = b"\xd0\xcf\x11\xe0"
ZIP_MAGIC = b"PK"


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
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return str(val).strip()


def _parse_term_token(token: str) -> int | None:
    s = _normalize_cell(token)
    if not s:
        return None
    match = re.match(r"^\s*(\d{1,3})\s*(?:m|mo|mos|mths?|months?)\s*$", s, re.IGNORECASE)
    if not match:
        return None
    val = int(match.group(1))
    return val if 6 <= val <= 120 else None


def _parse_mpa_token(token: str) -> int | None:
    s = _normalize_cell(token)
    if not s:
        return None
    match = MPA_MILEAGE_PATTERN.match(s)
    if match:
        cleaned = re.sub(r"[\s,]+", "", match.group(1))
        if cleaned.isdigit():
            val = int(cleaned)
            return val if 1000 <= val <= 250000 else None
    k_match = re.match(r"^\s*(\d{1,3})\s*[kK]\s*(?:mpa|pa|miles?)?\s*$", s)
    if k_match:
        val = int(k_match.group(1)) * 1000
        return val if 1000 <= val <= 250000 else None
    plain_num = re.sub(r"[\s,]+", "", s)
    if plain_num.isdigit():
        val = int(plain_num)
        if 4000 <= val <= 100000 and val % 500 == 0:
            return val
    return None


def _detect_sheet_upfront(raw_df: pd.DataFrame) -> int | None:
    """Check C2 (initial payment value under 'Initial Payments') or nearby metadata for upfront months."""
    if raw_df is None or raw_df.empty:
        return None

    if raw_df.shape[0] > 1 and raw_df.shape[1] > 2:
        c1_text = _normalize_cell(raw_df.iloc[0, 2]).lower()
        c2_val = extract_upfront_months(raw_df.iloc[1, 2])
        if c2_val is not None and ("initial" in c1_text or "upfront" in c1_text or "payment" in c1_text):
            return c2_val
        if c2_val is not None and not c1_text:
            return c2_val

    scan_rows = min(len(raw_df), 7)
    for r in range(scan_rows):
        for c in range(raw_df.shape[1]):
            cell_text = _normalize_cell(raw_df.iloc[r, c]).lower()
            if "initial" in cell_text and "payment" in cell_text:
                if r + 1 < len(raw_df):
                    val = extract_upfront_months(raw_df.iloc[r + 1, c])
                    if val is not None:
                        return val
                if c + 1 < raw_df.shape[1]:
                    val = extract_upfront_months(raw_df.iloc[r, c + 1])
                    if val is not None:
                        return val

    return None


def _has_binary_magic(source: str | Path | io.BytesIO) -> bool:
    """Check whether the stream/file starts with OLE2 (.xls) or ZIP (.xlsx) magic bytes."""
    if isinstance(source, (str, Path)):
        try:
            with open(source, "rb") as fh:
                magic = fh.read(4)
            return magic.startswith(ZIP_MAGIC) or magic.startswith(OLE2_MAGIC)
        except OSError:
            return False

    source.seek(0)
    magic = source.read(4)
    source.seek(0)
    return magic.startswith(ZIP_MAGIC) or magic.startswith(OLE2_MAGIC)


def is_excel_source(source: str | Path | io.BytesIO, filename: str | None = None) -> bool:
    """Return True if the file or buffer is an Excel (.xls / .xlsx) workbook."""
    if filename:
        ext = Path(filename).suffix.lower()
        if ext in EXCEL_EXTENSIONS:
            return True
        if ext == ".csv":
            return False

    if isinstance(source, (str, Path)):
        ext = Path(source).suffix.lower()
        if ext in EXCEL_EXTENSIONS:
            return True
        if ext == ".csv":
            return False
        return _has_binary_magic(source)

    return _has_binary_magic(source)


def _read_excel_with_engines(
    source: str | Path | io.BytesIO,
    sheet_name: str | int = 0,
    header: int | None = None,
) -> pd.DataFrame:
    """Read an Excel sheet trying xlrd, calamine, and openpyxl."""
    engines = ("xlrd", "calamine", "openpyxl")
    failures: list[str] = []
    for eng in engines:
        if isinstance(source, io.BytesIO):
            source.seek(0)
        try:
            df = pd.read_excel(source, sheet_name=sheet_name, header=header, engine=eng)
            if isinstance(df, dict):
                first_key = next(iter(df))
                df = df[first_key]
            if df is not None:
                return df
        except Exception as exc:
            failures.append(f"{eng}: {type(exc).__name__}: {exc}")
            continue

    raise ValueError(
        "Excel reader could not parse this workbook ("
        + "; ".join(failures)
        + ")."
    )


def extract_upfront_months(val: Any) -> int | None:
    """Extract upfront rental count strictly as 1, 3, 6, 9, or 12, or return None."""
    s = _normalize_cell(val).lower()
    if not s or s in {"nan", "none", "<na>"}:
        return None

    prof_match = PAYMENT_PROFILE_PATTERN.match(s)
    if prof_match:
        leading = int(prof_match.group(1))
        return leading if leading in ALLOWED_UPFRONT_VALUES else None

    try:
        num = float(s)
        if num.is_integer() and int(num) in ALLOWED_UPFRONT_VALUES:
            return int(num)
    except ValueError:
        pass

    word_match = re.search(
        r"\b(one|single|three|six|nine|twelve)\b(?:\s+(?:down|upfront|initial|advance|payment|payments|rental|rentals))?",
        s,
    )
    if word_match:
        return UPFRONT_WORD_MAP[word_match.group(1)]

    return None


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
    """Convert a rate type like 'Finance', 'Service', 'Total', or 'XS PPM' into a column name."""
    raw = _normalize_cell(label).lower()
    if raw in {"xs ppm", "xs_ppm"}:
        return "xs_ppm"
    cleaned = re.sub(r"[^a-z0-9]+", "_", raw).strip("_")
    if not cleaned:
        cleaned = "rental"
    return cleaned if cleaned.endswith("_rental") else f"{cleaned}_rental"


def _parse_term_mileage(token: str) -> tuple[int | None, int | None]:
    """Parse tokens like '24*10K', '36x15k', or '60_25K' into (term_months, total_mileage)."""
    text = _normalize_cell(token)
    if not text:
        return None, None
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
    if raw_df is None or raw_df.empty:
        return False
    has_customer = False
    has_funder = False
    has_profile = False
    scan_rows = min(len(raw_df), 200)
    for r in range(scan_rows):
        for v in raw_df.iloc[r]:
            s = _normalize_cell(v).lower()
            if not s:
                continue
            if s == "customer":
                has_customer = True
            elif s == "funder":
                has_funder = True
            elif PAYMENT_PROFILE_PATTERN.match(s):
                has_profile = True
        if has_customer and has_funder and has_profile:
            return True
    return False


def _read_csv_safe(source: str | Path | io.BytesIO, **kwargs: Any) -> pd.DataFrame:
    """Read a CSV trying UTF-8, Windows-1252, and Latin-1 with ragged-row fallbacks."""
    if _has_binary_magic(source):
        raise ValueError("File is a binary Excel workbook and cannot be read as CSV.")

    encodings = ("utf-8", "cp1252", "latin1")

    for enc in encodings:
        for extra in (
            {},
            {"on_bad_lines": "skip"},
            {"sep": None, "engine": "python", "on_bad_lines": "skip"},
        ):
            if isinstance(source, io.BytesIO):
                source.seek(0)
            merged_kwargs = {**kwargs, **extra}
            if merged_kwargs.get("engine") == "python":
                merged_kwargs.pop("low_memory", None)
            else:
                merged_kwargs.setdefault("low_memory", False)
            try:
                df = pd.read_csv(source, encoding=enc, **merged_kwargs)
                if df is not None and not df.empty:
                    return df
            except UnicodeDecodeError:
                break
            except Exception:
                continue

    if isinstance(source, io.BytesIO):
        source.seek(0)
    fallback_kwargs = {k: v for k, v in kwargs.items() if k != "low_memory"}
    return pd.read_csv(
        source,
        encoding="cp1252",
        encoding_errors="replace",
        sep=None,
        engine="python",
        on_bad_lines="skip",
        **fallback_kwargs,
    )


def _read_raw_sheet(source: str | Path | io.BytesIO, sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a CSV or Excel worksheet with no assumed header row."""
    if isinstance(source, io.BytesIO):
        source.seek(0)

    if is_excel_source(source):
        target_sheet: str | int = 0 if sheet_name in (None, "CSV") else sheet_name
        return _read_excel_with_engines(source, sheet_name=target_sheet, header=None)

    return _read_csv_safe(source, header=None)


def list_excel_sheets(source: str | Path | io.BytesIO, filename: str | None = None) -> list[str]:
    """Return sheet names for an Excel workbook."""
    if isinstance(source, io.BytesIO):
        source.seek(0)

    if not is_excel_source(source, filename=filename):
        return ["CSV"]

    failures: list[str] = []
    for eng in ("xlrd", "calamine", "openpyxl"):
        if isinstance(source, io.BytesIO):
            source.seek(0)
        try:
            with pd.ExcelFile(source, engine=eng) as xl:
                names = [str(n) for n in xl.sheet_names]
                if names:
                    return names
        except Exception as exc:
            failures.append(f"{eng}: {type(exc).__name__}: {exc}")
            continue

    raise ValueError(
        "Could not list worksheets in this Excel file ("
        + "; ".join(failures)
        + ")."
    )


def _find_header_row(raw_df: pd.DataFrame) -> int:
    """Locate the main column header row (e.g. Manufacturer, Model, CAP CODE, Rental)."""
    if raw_df is None or raw_df.empty:
        return 0

    markers = {
        "cap code",
        "cap_code",
        "cap id",
        "manufacturer",
        "make",
        "model",
        "vehicle brand",
        "vehicle model",
        "vehicle description",
        "description",
    }
    best_row = 0
    best_score = -1

    scan_limit = min(len(raw_df), 30)
    for r in range(scan_limit):
        row_vals = [_normalize_cell(v).lower() for v in raw_df.iloc[r]]
        score = 0
        for cell in row_vals:
            if not cell:
                continue
            if cell in markers or any(m in cell for m in markers):
                score += 3
            if cell in {"rental", "finance", "service", "total"}:
                score += 1
        if score > best_score:
            best_score = score
            best_row = r

    return best_row


def _has_grouped_term_mpa_blocks(raw_df: pd.DataFrame) -> bool:
    """Detect sheets with repeating rate subheader groups (e.g. Finance/Service/Total/XS PPM) across blocks."""
    if raw_df is None or raw_df.empty:
        return False
    sub_hits = 0
    scan_limit = min(len(raw_df), 60)
    for r in range(scan_limit):
        for v in raw_df.iloc[r]:
            if _normalize_cell(v).lower() in RATE_SUBHEADERS:
                sub_hits += 1
    return sub_hits >= 4


def _forward_fill_matrix_row(raw_df: pd.DataFrame, header_row: int) -> list[str]:
    """Find and forward-fill term*mileage headers above the main header row."""
    if raw_df is None or raw_df.empty:
        return []

    n_cols = raw_df.shape[1]
    best_filled: list[str] = [""] * n_cols
    best_hits = 0

    for r in range(max(0, header_row - 5), min(len(raw_df), header_row + 3)):
        filled: list[str] = []
        current = ""
        hits = 0
        for c in range(n_cols):
            val = _normalize_cell(raw_df.iloc[r, c])
            t, m = _parse_term_mileage(val)
            if t is not None and m is not None:
                current = val
                hits += 1
            elif _parse_mpa_token(val) is not None:
                current = val
                hits += 1
            elif current:
                main_h = (
                    _normalize_cell(raw_df.iloc[header_row, c]).lower()
                    if r != header_row
                    else ""
                )
                if main_h and main_h not in RATE_SUBHEADERS and main_h != "rental":
                    current = ""
            filled.append(current)
        if hits > best_hits:
            best_hits = hits
            best_filled = filled

    return best_filled


def auto_detect_recipe(raw_df: pd.DataFrame) -> DetectionRecipe:
    """Detect whether a sheet is a quote matrix, term*mileage matrix, stacked grid, or flat table."""
    if raw_df is None or raw_df.empty:
        return DetectionRecipe(layout_type="flat", header_row=0, notes=["Empty input."])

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

    if _has_grouped_term_mpa_blocks(raw_df):
        header_row = min(_find_header_row(raw_df), len(raw_df) - 1)
        return DetectionRecipe(
            layout_type="matrix",
            header_row=header_row,
            id_columns=["upfront", "term", "annual_mileage", "mileage"],
            value_columns=["finance_rental", "service_rental", "total_rental", "xs_ppm"],
            rate_types=["Finance", "Service", "Total", "XS PPM"],
            notes=[
                "Detected repeating matrix rate blocks; unpivoting into single term, mileage, and rental columns."
            ],
        )

    header_row = min(_find_header_row(raw_df), len(raw_df) - 1)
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
        if (i >= len(ff_matrix) or not ff_matrix[i]) and _parse_term_mileage(h) == (None, None)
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


def _unpivot_quote_matrix(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Unpivot stacked quote blocks (CCH / mileages / Maintained / Customer & Funder / X+Y)."""
    if raw_df is None or raw_df.empty:
        return pd.DataFrame()

    vehicle: str | None = None
    cap_id: Any = None
    blp: Any = None
    otr: Any = None
    quote_ref: str | None = None

    for r in range(min(10, len(raw_df))):
        c0 = _normalize_cell(raw_df.iloc[r, 0])
        c1 = _normalize_cell(raw_df.iloc[r, 1]) if raw_df.shape[1] > 1 else ""
        if r == 0 and c0:
            vehicle = c0
        elif c0.lower().startswith("quote ref"):
            quote_ref = c1 or None

        for c in range(raw_df.shape[1] - 1):
            key = _normalize_cell(raw_df.iloc[r, c]).upper()
            val = raw_df.iloc[r, c + 1]
            if pd.notna(val):
                if key == "CAP ID":
                    cap_id = val
                elif key == "BLP":
                    blp = val
                elif key == "OTR":
                    otr = val

    records: list[dict[str, Any]] = []
    current_mileages: dict[int, int] = {}
    current_roles: dict[int, str] = {}
    current_maint = "Maintained"

    for r in range(len(raw_df)):
        row = [raw_df.iloc[r, c] for c in range(raw_df.shape[1])]
        c0_str = _normalize_cell(row[0])
        row_strs = [_normalize_cell(v) for v in row if _normalize_cell(v)]

        if c0_str.upper() == "CCH" or any(s.upper() == "CCH" for s in row_strs):
            current_mileages = {}
            last_m: int | None = None
            for c_idx, val in enumerate(row):
                if c_idx == 0 or pd.isna(val):
                    continue
                s = _normalize_cell(val).replace(",", "")
                if re.match(r"^\d{3,6}$", s):
                    last_m = int(s)
                    current_mileages[c_idx] = last_m
                elif s.lower() in {"customer", "funder"} and last_m is not None:
                    current_mileages[c_idx] = last_m
            continue

        row_lower = {s.lower() for s in row_strs}
        if "customer" in row_lower and "funder" in row_lower:
            current_roles = {}
            for c_idx in range(1, len(row)):
                role_s = _normalize_cell(row[c_idx]).lower()
                if role_s in {"customer", "funder"}:
                    current_roles[c_idx] = role_s
            if c0_str.lower() in {"maintained", "non-maintained", "unmaintained"}:
                current_maint = c0_str
            continue

        if c0_str.lower() in {"maintained", "non-maintained", "unmaintained"}:
            current_maint = c0_str
            continue

        match = PAYMENT_PROFILE_PATTERN.match(c0_str)
        if match:
            upfront = extract_upfront_months(c0_str)
            term = int(match.group(2))
            by_mileage: dict[int | None, dict[str, float]] = {}

            for c_idx in range(1, len(row)):
                val = row[c_idx]
                if pd.isna(val):
                    continue
                num_val = pd.to_numeric(val, errors="coerce")
                if pd.isna(num_val):
                    continue

                mile = current_mileages.get(c_idx)
                if mile is None:
                    for lc in range(c_idx, 0, -1):
                        if lc in current_mileages:
                            mile = current_mileages[lc]
                            break

                role = current_roles.get(c_idx, "")
                if not role:
                    role = "customer" if c_idx % 2 == 1 else "funder"
                by_mileage.setdefault(mile, {})[role] = float(num_val)

            for mile, roles in by_mileage.items():
                records.append({
                    "vehicle": vehicle,
                    "cap_id": cap_id,
                    "blp": blp,
                    "otr": otr,
                    "quote_ref": quote_ref,
                    "maintenance": current_maint,
                    "payment_profile": c0_str,
                    "upfront": upfront,
                    "term": term,
                    "mileage": mile,
                    "customer_rental": roles.get("customer"),
                    "funder_rental": roles.get("funder"),
                })

    if not records:
        return pd.DataFrame()
    return pd.DataFrame(records).dropna(axis=1, how="all").reset_index(drop=True)


def _pivot_rental_types_wide(
    melted: pd.DataFrame,
    id_vars: list[str],
    term_cols: list[str],
) -> pd.DataFrame:
    """Spread distinct rental_type values into separate columns per vehicle + term/mileage."""
    if melted is None or melted.empty or "rental_type" not in melted.columns or "rental" not in melted.columns:
        return melted

    index_cols = id_vars + [c for c in term_cols if c in melted.columns]
    work = melted.copy()
    work["__rental_col"] = work["rental_type"].map(_slug_rental_type)
    work["__seq"] = work.groupby(index_cols + ["__rental_col"], dropna=False).cumcount()

    pivoted = work.pivot_table(
        index=index_cols + ["__seq"],
        columns="__rental_col",
        values="rental",
        aggfunc="first",
    ).reset_index()
    pivoted = pivoted.drop(columns=["__seq"])
    pivoted.columns.name = None

    rental_type_cols = [c for c in pivoted.columns if c not in index_cols]
    for rc in rental_type_cols:
        pivoted[rc] = pd.to_numeric(pivoted[rc], errors="coerce")

    front_order = [
        c
        for c in [
            "CAP Code",
            "IDS ID",
            "Vehicle Brand",
            "Vehicle Model",
            "Vehicle Derivative",
            "Manufacturer",
            "Model",
            "Vehicle Description",
            "CAP CODE",
            "CAP ID",
            "upfront",
            "term",
            "annual_mileage",
            "mileage",
        ]
        if c in pivoted.columns
    ] + rental_type_cols
    rest_order = [c for c in pivoted.columns if c not in front_order]
    return pivoted[front_order + rest_order].reset_index(drop=True)


def _unpivot_grouped_term_mpa(raw_df: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Unpivot sheets with repeating rate subheader blocks (Finance/Service/Total/XS PPM) across terms & mileages."""
    n_cols = raw_df.shape[1]
    term_by_col: list[int | None] = [None] * n_cols
    mpa_by_col: list[int | None] = [None] * n_cols

    for r in range(len(raw_df)):
        row_vals = [_normalize_cell(raw_df.iloc[r, c]) for c in range(n_cols)]
        terms_in_row = [
            (c, _parse_term_token(s))
            for c, s in enumerate(row_vals)
            if _parse_term_token(s) is not None
        ]
        mpas_in_row = [
            (c, _parse_mpa_token(s))
            for c, s in enumerate(row_vals)
            if _parse_mpa_token(s) is not None
        ]

        if terms_in_row:
            for idx, (c_start, t_val) in enumerate(terms_in_row):
                c_end = terms_in_row[idx + 1][0] if idx + 1 < len(terms_in_row) else n_cols
                for c in range(c_start, c_end):
                    term_by_col[c] = t_val

        if mpas_in_row:
            for idx, (c_start, m_val) in enumerate(mpas_in_row):
                c_end = mpas_in_row[idx + 1][0] if idx + 1 < len(mpas_in_row) else n_cols
                for c in range(c_start, c_end):
                    mpa_by_col[c] = m_val

    sub_headers = [_normalize_cell(raw_df.iloc[header_row, c]) for c in range(n_cols)]

    matrix_specs: list[dict[str, Any]] = []
    static_cols: list[tuple[int, str]] = []
    seen_static: dict[str, int] = {}
    block_num = 0
    in_block = False

    for c_idx in range(n_cols):
        sub_h = sub_headers[c_idx]
        sub_lower = sub_h.lower()

        if sub_lower in RATE_SUBHEADERS:
            if not in_block:
                block_num += 1
                in_block = True
            term_val = term_by_col[c_idx]
            mpa_val = mpa_by_col[c_idx]
            if term_val is not None and mpa_val is not None:
                total_mileage: Any = int(round(mpa_val * (term_val / 12.0))) if term_val > 0 else np.nan
            else:
                total_mileage = mpa_val
            matrix_specs.append({
                "col_idx": c_idx,
                "block_idx": block_num,
                "term": term_val,
                "annual_mileage": mpa_val,
                "mileage": total_mileage,
                "rental_type": sub_h,
            })
        else:
            in_block = False
            base_name = sub_h if sub_h else f"col_{c_idx}"
            cnt = seen_static.get(base_name, 0)
            seen_static[base_name] = cnt + 1
            col_name = base_name if cnt == 0 else f"{base_name}_{cnt}"
            static_cols.append((c_idx, col_name))

    if not matrix_specs:
        return pd.DataFrame()

    body = raw_df.iloc[header_row + 1 :].dropna(how="all").copy()
    if body.empty:
        return pd.DataFrame()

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
    melted = melted[melted["rental"].notna() & ren_str.ne("") & ren_str.str.lower().ne("nan")].copy()

    melted["__block"] = melted["__m_col"].map(lambda k: meta_lookup[k]["block_idx"])
    melted["term"] = melted["__m_col"].map(lambda k: meta_lookup[k]["term"])
    melted["annual_mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["annual_mileage"])
    melted["mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["mileage"])
    melted["rental_type"] = melted["__m_col"].map(lambda k: meta_lookup[k]["rental_type"])
    melted = melted.drop(columns=["__m_col"])

    melted["rental"] = pd.to_numeric(melted["rental"], errors="coerce")
    melted = melted.dropna(subset=["rental"])

    term_cols = ["__block"]
    if melted["term"].notna().any():
        term_cols.append("term")
    else:
        melted = melted.drop(columns=["term"])
    if melted["annual_mileage"].notna().any():
        term_cols.append("annual_mileage")
    else:
        melted = melted.drop(columns=["annual_mileage"])
    if melted["mileage"].notna().any():
        term_cols.append("mileage")
    else:
        melted = melted.drop(columns=["mileage"])

    pivoted = _pivot_rental_types_wide(
        melted=melted,
        id_vars=id_vars,
        term_cols=term_cols,
    )
    if "__block" in pivoted.columns:
        pivoted = pivoted.drop(columns=["__block"])
    return pivoted


def _unpivot_matrix_sheet(raw_df: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """Unpivot a term*mileage matrix sheet with each rental type in its own column."""
    if raw_df is None or raw_df.empty:
        return pd.DataFrame()

    if _has_grouped_term_mpa_blocks(raw_df):
        grouped = _unpivot_grouped_term_mpa(raw_df, header_row=header_row)
        if not grouped.empty:
            return grouped

    n_cols = raw_df.shape[1]
    main_headers = [_normalize_cell(v) for v in raw_df.iloc[header_row]]
    ff_matrix = _forward_fill_matrix_row(raw_df, header_row)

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
        m_token = ff_matrix[c_idx] if c_idx < len(ff_matrix) else ""
        term, total_mileage = _parse_term_mileage(m_token)
        h_val = main_headers[c_idx] if c_idx < len(main_headers) else ""
        h_lower = h_val.lower()
        if term is not None and total_mileage is not None and (h_lower == "rental" or not h_val):
            sub_val = sub_headers[c_idx] if c_idx < len(sub_headers) else ""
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
            base_name = h_val if h_val else f"col_{c_idx}"
            cnt = seen_static.get(base_name, 0)
            seen_static[base_name] = cnt + 1
            col_name = base_name if cnt == 0 else f"{base_name}_{cnt}"
            static_cols.append((c_idx, col_name))

    if not matrix_specs:
        col_names = [name for _, name in static_cols]
        body = raw_df.iloc[header_row + 1 :].copy()
        body.columns = col_names
        return body.dropna(how="all").reset_index(drop=True)

    data_start = header_row + 1
    if sub_row_idx is not None and sub_row_idx >= data_start:
        data_start = sub_row_idx + 1

    body = raw_df.iloc[data_start:].dropna(how="all").copy()
    if body.empty:
        return pd.DataFrame()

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
    melted = melted[melted["rental"].notna() & ren_str.ne("") & ren_str.str.lower().ne("nan")].copy()

    melted["term"] = melted["__m_col"].map(lambda k: meta_lookup[k]["term"])
    melted["mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["mileage"])
    melted["annual_mileage"] = melted["__m_col"].map(lambda k: meta_lookup[k]["annual_mileage"])
    melted["rental_type"] = melted["__m_col"].map(lambda k: meta_lookup[k]["rental_type"])
    melted = melted.drop(columns=["__m_col"])

    melted["rental"] = pd.to_numeric(melted["rental"], errors="coerce")
    melted = melted.dropna(subset=["rental"])

    return _pivot_rental_types_wide(
        melted=melted,
        id_vars=id_vars,
        term_cols=["term", "mileage", "annual_mileage"],
    )


def clean_ratebook_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure separate rental-type columns, normalize upfront values, and drop empty columns."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return pd.DataFrame()

    out = df.copy()

    if "Dec-26" in out.columns and "manufacturer" not in out.columns:
        out = out.rename(columns={"Dec-26": "manufacturer"})

    upfront_candidates = [
        c for c in out.columns if UPFRONT_COLUMN_PATTERN.search(str(c).strip())
    ]
    if upfront_candidates:
        target_upfront = "upfront" if "upfront" in out.columns else upfront_candidates[0]
        s = _as_series(out, target_upfront)
        parsed_upfront = s.map(extract_upfront_months)
        if parsed_upfront.notna().any():
            out[target_upfront] = parsed_upfront
            if target_upfront != "upfront" and "upfront" not in out.columns:
                out = out.rename(columns={target_upfront: "upfront"})
    elif "upfront" in out.columns:
        parsed_upfront = _as_series(out, "upfront").map(extract_upfront_months)
        if parsed_upfront.notna().any():
            out["upfront"] = parsed_upfront

    if "rental_type" in out.columns and "rental" in out.columns:
        term_cols = [c for c in ["upfront", "term", "annual_mileage", "mileage"] if c in out.columns]
        id_vars = [c for c in out.columns if c not in term_cols + ["rental_type", "rental"]]
        out = _pivot_rental_types_wide(melted=out, id_vars=id_vars, term_cols=term_cols)

    for cap_col in ["cap_code", "CAP CODE", "CAP Code"]:
        if cap_col in out.columns:
            cap_s = _as_series(out, cap_col)
            out = out[cap_s.astype(str).str.strip().str.upper() != "CAP CODE"]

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
    if raw_df is None or not isinstance(raw_df, pd.DataFrame) or raw_df.empty:
        return pd.DataFrame(), DetectionRecipe(layout_type="flat", notes=["No data rows found."])

    sheet_upfront = _detect_sheet_upfront(raw_df)
    recipe = auto_detect_recipe(raw_df)

    if recipe.layout_type == "quote_matrix":
        df = _unpivot_quote_matrix(raw_df)
    elif recipe.layout_type == "matrix":
        df = _unpivot_matrix_sheet(raw_df, header_row=recipe.header_row)
    else:
        h_row = min(max(recipe.header_row, 0), len(raw_df) - 1)
        header_vals = [_normalize_cell(v) for v in raw_df.iloc[h_row]]
        col_names = [h if h else f"col_{i}" for i, h in enumerate(header_vals)]
        df = raw_df.iloc[h_row + 1 :].copy()
        df.columns = col_names
        df = df.dropna(how="all")

    if sheet_upfront is not None and not df.empty:
        if "upfront" not in df.columns:
            df["upfront"] = sheet_upfront
        else:
            df["upfront"] = df["upfront"].fillna(sheet_upfront)

    cleaned_df = clean_ratebook_columns(df)
    return cleaned_df, recipe
