import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, BinaryIO, Dict, List, Optional, Tuple, Union
import pandas as pd

CORE_COLS = ["cap_code", "upfront", "term", "mileage", "rental"]
FileInput = Union[str, Path, BinaryIO]


@dataclass
class RatebookRecipe:
    name: str
    mode: str = "auto"
    sheet_name: Optional[Union[str, int]] = 0
    header_row: int = 0
    sub_header_row: Optional[int] = None
    skip_rows_after_header: int = 0
    matrix_start_col: Optional[int] = None
    matrix_end_col: Optional[int] = None
    matrix_step: int = 1
    matrix_pattern: str = r"^(\d+)\s*\*\s*(\d+)(?:\s*[kK])?$"
    matrix_mileage_is_total: bool = True
    sub_labels: List[str] = field(default_factory=list)
    grid_header_row: Optional[int] = None
    grid_data_start_row: Optional[int] = None
    grid_cap_col: int = 0
    grid_mileage_col: int = 1
    grid_price_start_col: int = 2
    grid_mileage_is_total: bool = False
    cap_code_col: Optional[Union[str, int]] = None
    cap_id_col: Optional[Union[str, int]] = None
    fixed_cap_id: Optional[int] = None
    upfront_col: Optional[Union[str, int]] = None
    fixed_upfront: Optional[int] = None
    omit_upfront_col: bool = False
    term_col: Optional[Union[str, int]] = None
    mileage_col: Optional[Union[str, int]] = None
    mileage_is_total: bool = False
    rental_col: Optional[Union[str, int]] = None
    pch_col: Optional[Union[str, int]] = None
    maintenance_col: Optional[Union[str, int]] = None
    excess_mileage_col: Optional[Union[str, int]] = None
    vat_rate: float = 0.20
    round_decimals: int = 2
    include_pch_col: bool = False
    include_other_cols: bool = True


def _order_columns(df: pd.DataFrame, omit_upfront: bool = False) -> pd.DataFrame:
    base_cols = [c for c in CORE_COLS if not (omit_upfront and c == "upfront")]
    for c in base_cols:
        if c not in df.columns:
            df[c] = ""
    extra_cols = [c for c in df.columns if c not in CORE_COLS]
    return df[base_cols + extra_cols]


def clean_currency(val: Any) -> Optional[float]:
    if pd.isna(val):
        return None
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none", "n/a", "-"}:
        return None
    s = re.sub(r"[£$€,\s]", "", s)
    try:
        return round(float(s), 4)
    except ValueError:
        return None


def parse_upfront(val: Any) -> Optional[int]:
    if pd.isna(val):
        return None
    s = str(val).strip()
    m = re.match(r"^(\d+)", s)
    return int(m.group(1)) if m else None


def parse_mileage_value(val: Any, term_months: Optional[int], is_total: bool) -> Optional[int]:
    if pd.isna(val):
        return None
    s = str(val).strip().lower().replace(",", "")
    m = re.search(r"(\d+(?:\.\d+)?)\s*k?", s)
    if not m:
        return None
    num = float(m.group(1))
    if "k" in s and num < 1000:
        num *= 1000.0
    if is_total and term_months and term_months > 0:
        return int(round(num / (term_months / 12.0)))
    return int(round(num))


def _rewind_buffer(buf: Any) -> None:
    if hasattr(buf, "seek"):
        buf.seek(0)


def load_raw_table(filepath: FileInput, recipe: RatebookRecipe, encoding: str = "cp1252") -> pd.DataFrame:
    is_excel = False
    if isinstance(filepath, (str, Path)):
        is_excel = str(filepath).lower().endswith((".xlsx", ".xls"))
    elif hasattr(filepath, "name"):
        is_excel = str(getattr(filepath, "name", "")).lower().endswith((".xlsx", ".xls"))

    if is_excel:
        _rewind_buffer(filepath)
        xls = pd.ExcelFile(filepath)
        sheet = recipe.sheet_name if recipe.sheet_name is not None else xls.sheet_names[0]
        _rewind_buffer(filepath)
        return pd.read_excel(xls, sheet_name=sheet, header=None)

    _rewind_buffer(filepath)
    try:
        return pd.read_csv(filepath, header=None, encoding="utf-8", low_memory=False)
    except UnicodeDecodeError:
        _rewind_buffer(filepath)
        return pd.read_csv(filepath, header=None, encoding=encoding, low_memory=False)


def _resolve_col(df: pd.DataFrame, col_ref: Optional[Union[str, int]]) -> Optional[str]:
    if col_ref is None:
        return None
    if isinstance(col_ref, int):
        return df.columns[col_ref] if 0 <= col_ref < len(df.columns) else None
    if col_ref in df.columns:
        return col_ref
    target = str(col_ref).strip().lower()
    for c in df.columns:
        if str(c).strip().lower() == target:
            return c
    return None


def _detect_fixed_initial(raw: pd.DataFrame) -> Optional[int]:
    max_r = min(len(raw), 6)
    max_c = min(raw.shape[1], 12)
    for r in range(max_r):
        for c in range(max_c):
            val = raw.iloc[r, c]
            if pd.isna(val):
                continue
            lbl = str(val).strip().lower()
            if lbl in {"initial payments", "initial payment", "initial rentals", "initial rental"}:
                for rr, cc in [(r + 1, c), (r, c + 1)]:
                    if rr < len(raw) and cc < raw.shape[1] and pd.notna(raw.iloc[rr, cc]):
                        parsed = parse_upfront(raw.iloc[rr, cc])
                        if parsed is not None:
                            return parsed
    return None


def _detect_banner_cap_id(raw: pd.DataFrame) -> Optional[int]:
    max_r = min(len(raw), 8)
    for r in range(max_r):
        for c in range(raw.shape[1]):
            val = raw.iloc[r, c]
            if pd.isna(val):
                continue
            lbl = str(val).strip().lower()
            if lbl in {"cap id", "cap_id", "capid"}:
                for rr, cc in [(r, c + 1), (r + 1, c)]:
                    if rr < len(raw) and cc < raw.shape[1] and pd.notna(raw.iloc[rr, cc]):
                        m = re.search(r"(\d+)", str(raw.iloc[rr, cc]).strip())
                        if m:
                            return int(m.group(1))
    return None


def auto_detect_recipe(raw: pd.DataFrame) -> RatebookRecipe:
    max_scan_rows = min(len(raw), 10)
    plus_pattern = re.compile(r"^(\d+)\s*\+\s*(\d+)$")
    star_pattern = re.compile(r"^(\d+)\s*\*\s*(\d+)(?:\s*[kK])?$")
    term_pattern = re.compile(r"^(\d+)\s*m$", re.IGNORECASE)
    mpa_pattern = re.compile(r"^(\d[\d,\s]*)\s*mpa$", re.IGNORECASE)

    # 1. Check for stacked vertical term blocks (e.g. "CCH" + mileages, "Customer"/"Funder", "12+23" rows)
    stacked_hits = 0
    for r in range(max(0, len(raw) - 2)):
        c0 = str(raw.iloc[r, 0]).strip().lower() if pd.notna(raw.iloc[r, 0]) else ""
        next_lbl = str(raw.iloc[r + 2, 0]).strip() if pd.notna(raw.iloc[r + 2, 0]) else ""
        if c0 == "cch" and plus_pattern.match(next_lbl):
            stacked_hits += 1
    if stacked_hits >= 1:
        return RatebookRecipe(
            name="Auto-Detected Stacked Term Grid",
            mode="stacked_term_grid",
            fixed_cap_id=_detect_banner_cap_id(raw),
            vat_rate=0.20,
        )

    # 2. Check for 3-tier Term (e.g. 24m/36m/48m) + Mileage (e.g. 6000 mpa) matrix
    term_row: Optional[int] = None
    mpa_row: Optional[int] = None
    for r in range(max_scan_rows):
        t_hits = sum(
            1 for c in range(raw.shape[1])
            if pd.notna(raw.iloc[r, c]) and term_pattern.match(str(raw.iloc[r, c]).strip())
        )
        m_hits = sum(
            1 for c in range(raw.shape[1])
            if pd.notna(raw.iloc[r, c]) and mpa_pattern.match(str(raw.iloc[r, c]).strip())
        )
        if t_hits >= 2 and term_row is None:
            term_row = r
        if m_hits >= 2 and mpa_row is None:
            mpa_row = r

    if term_row is not None and mpa_row is not None:
        fixed_init = _detect_fixed_initial(raw)
        return RatebookRecipe(
            name="Auto-Detected Term + MPA Matrix",
            mode="term_mpa_matrix",
            header_row=term_row,
            sub_header_row=mpa_row,
            cap_code_col=0,
            fixed_upfront=fixed_init,
            omit_upfront_col=fixed_init is not None,
            matrix_mileage_is_total=False,
        )

    # 3. Check for Upfront+Term grid
    for r in range(max_scan_rows):
        matched_cols = [
            c for c in range(raw.shape[1])
            if pd.notna(raw.iloc[r, c]) and plus_pattern.match(str(raw.iloc[r, c]).strip())
        ]
        if len(matched_cols) >= 2:
            mileage_col = 1
            data_start = r + 1
            for c in range(min(raw.shape[1], matched_cols[0])):
                col_vals = [
                    str(raw.iloc[rr, c]).lower()
                    for rr in range(data_start, min(len(raw), data_start + 8))
                    if pd.notna(raw.iloc[rr, c])
                ]
                if any("mile" in v or re.search(r"\d+\s*k\b", v) for v in col_vals):
                    mileage_col = c
                    break
            return RatebookRecipe(
                name="Auto-Detected Upfront+Term Grid",
                mode="upfront_term_grid",
                grid_header_row=r,
                grid_data_start_row=data_start,
                grid_cap_col=0,
                grid_mileage_col=mileage_col,
                grid_price_start_col=min(matched_cols),
                vat_rate=0.20,
            )

    # 4. Check for Wide Matrix with term*mileage headers
    for r in range(max_scan_rows):
        star_cols = [
            c for c in range(raw.shape[1])
            if pd.notna(raw.iloc[r, c]) and star_pattern.match(str(raw.iloc[r, c]).strip())
        ]
        if len(star_cols) >= 2:
            start_c = min(star_cols)
            diffs = [star_cols[i + 1] - star_cols[i] for i in range(len(star_cols) - 1) if star_cols[i + 1] > star_cols[i]]
            step = min(diffs) if diffs else 1
            return RatebookRecipe(
                name="Auto-Detected Wide Matrix",
                mode="wide_matrix",
                header_row=r,
                sub_header_row=r + 1 if r + 1 < len(raw) else None,
                matrix_start_col=start_c,
                matrix_end_col=max(star_cols) + step,
                matrix_step=step,
                sub_labels=["Finance", "Service", "Total"] if step == 3 else [],
                cap_code_col=3 if raw.shape[1] > 3 else 0,
                cap_id_col=4 if raw.shape[1] > 4 else 1,
                fixed_upfront=3,
                rental_col="Finance" if step == 3 else None,
                maintenance_col="Service" if step == 3 else None,
            )

    # 5. Fallback to Flat Ratebook
    header_r = 0
    for r in range(max_scan_rows):
        non_empty = sum(1 for c in range(raw.shape[1]) if pd.notna(raw.iloc[r, c]) and str(raw.iloc[r, c]).strip() != "")
        if non_empty >= 4:
            header_r = r
            break

    headers = [str(raw.iloc[header_r, c]).strip().lower() if pd.notna(raw.iloc[header_r, c]) else "" for c in range(raw.shape[1])]

    def find_col(candidates: List[str]) -> Optional[int]:
        for cand in candidates:
            for idx, h in enumerate(headers):
                if cand == h or cand in h:
                    return idx
        return None

    return RatebookRecipe(
        name="Auto-Detected Flat Ratebook",
        mode="flat",
        header_row=header_r,
        cap_code_col=find_col(["capcode", "cap code", "cap_code"]),
        cap_id_col=find_col(["capid", "cap id", "cap_id"]),
        upfront_col=find_col(["advance", "upfront", "initial", "deposit"]),
        term_col=find_col(["term", "months", "duration"]),
        mileage_col=find_col(["mileage", "miles", "annual"]),
        rental_col=find_col(["financerental", "bch", "rental", "business", "finance"]),
        pch_col=find_col(["pch", "personal"]),
        maintenance_col=find_col(["servicerental", "maintenance", "maint", "service"]),
    )


def convert_ratebook(filepath: FileInput, recipe: RatebookRecipe) -> Tuple[pd.DataFrame, List[str]]:
    raw = load_raw_table(filepath, recipe)
    warnings: List[str] = []
    if raw.empty:
        return pd.DataFrame(), ["Input file is empty."]
    if recipe.mode == "auto":
        recipe = auto_detect_recipe(raw)
        warnings.append(f"Auto-detected layout: {recipe.name}.")

    if recipe.mode == "stacked_term_grid":
        plus_re = re.compile(r"^(\d+)\s*\+\s*(\d+)$")
        cap_id_val = recipe.fixed_cap_id if recipe.fixed_cap_id is not None else _detect_banner_cap_id(raw)
        rows_out: List[Dict[str, Any]] = []
        r = 0
        while r < len(raw) - 2:
            c0 = str(raw.iloc[r, 0]).strip().lower() if pd.notna(raw.iloc[r, 0]) else ""
            next_lbl = str(raw.iloc[r + 2, 0]).strip() if pd.notna(raw.iloc[r + 2, 0]) else ""
            if c0 == "cch" and plus_re.match(next_lbl):
                mile_row = raw.iloc[r]
                sub_row = raw.iloc[r + 1]
                mile_cols: List[Tuple[int, Optional[int], Optional[int]]] = []
                for c in range(1, raw.shape[1]):
                    if pd.notna(mile_row.iloc[c]) and str(mile_row.iloc[c]).strip() != "":
                        m_val = parse_mileage_value(mile_row.iloc[c], None, is_total=False)
                        if m_val is None:
                            continue
                        sub_curr = str(sub_row.iloc[c]).strip().lower() if pd.notna(sub_row.iloc[c]) else ""
                        sub_next = str(sub_row.iloc[c + 1]).strip().lower() if (c + 1 < raw.shape[1] and pd.notna(sub_row.iloc[c + 1])) else ""
                        cust_c = c if "customer" in sub_curr else (c if sub_curr == "" else None)
                        fund_c = (c + 1) if "funder" in sub_next else None
                        mile_cols.append((m_val, cust_c, fund_c))

                rr = r + 2
                while rr < len(raw):
                    lbl = str(raw.iloc[rr, 0]).strip() if pd.notna(raw.iloc[rr, 0]) else ""
                    m_plus = plus_re.match(lbl)
                    if not m_plus:
                        break
                    upfront_val = int(m_plus.group(1))
                    term_val = int(m_plus.group(2)) + 1
                    for m_val, cust_c, fund_c in mile_cols:
                        cust_val = clean_currency(raw.iloc[rr, cust_c]) if cust_c is not None else None
                        fund_val = clean_currency(raw.iloc[rr, fund_c]) if fund_c is not None else None
                        if cust_val is None and fund_val is None:
                            continue
                        primary_rental = cust_val if cust_val is not None else fund_val
                        item: Dict[str, Any] = {
                            "cap_code": str(cap_id_val) if cap_id_val is not None else "",
                            "upfront": upfront_val,
                            "term": term_val,
                            "mileage": m_val,
                            "rental": round(primary_rental, recipe.round_decimals) if primary_rental is not None else None,
                        }
                        if recipe.include_pch_col and primary_rental is not None:
                            item["pch_rental"] = round(primary_rental * (1.0 + recipe.vat_rate), recipe.round_decimals)
                        if recipe.include_other_cols:
                            if cap_id_val is not None:
                                item["cap_id"] = cap_id_val
                            if cust_val is not None:
                                item["customer_rental"] = round(cust_val, recipe.round_decimals)
                            if fund_val is not None:
                                item["funder_rental"] = round(fund_val, recipe.round_decimals)
                        rows_out.append(item)
                    rr += 1
                r = rr
            else:
                r += 1

        if not rows_out:
            return pd.DataFrame(), warnings + ["No stacked term blocks could be extracted."]
        return _order_columns(pd.DataFrame(rows_out), omit_upfront=recipe.omit_upfront_col), warnings

    if recipe.mode == "term_mpa_matrix":
        term_row = recipe.header_row
        mpa_row = recipe.sub_header_row if recipe.sub_header_row is not None else (term_row + 1)
        sub_row = mpa_row + 1
        data_start = sub_row + 1 + recipe.skip_rows_after_header

        term_re = re.compile(r"^(\d+)\s*m$", re.IGNORECASE)
        mpa_re = re.compile(r"^(\d[\d,\s]*)\s*mpa$", re.IGNORECASE)

        term_markers: List[Tuple[int, int]] = []
        for c in range(raw.shape[1]):
            if pd.notna(raw.iloc[term_row, c]):
                m = term_re.match(str(raw.iloc[term_row, c]).strip())
                if m:
                    term_markers.append((c, int(m.group(1))))

        def active_term(col_idx: int) -> Optional[int]:
            curr = None
            for t_col, t_val in term_markers:
                if t_col <= col_idx:
                    curr = t_val
                else:
                    break
            return curr

        mpa_cols = [
            c for c in range(raw.shape[1])
            if pd.notna(raw.iloc[mpa_row, c]) and mpa_re.match(str(raw.iloc[mpa_row, c]).strip())
        ]

        blocks = []
        for idx, m_col in enumerate(mpa_cols):
            t_val = active_term(m_col)
            m_match = mpa_re.match(str(raw.iloc[mpa_row, m_col]).strip())
            if t_val is None or not m_match:
                continue
            m_val = int(re.sub(r"[,\s]", "", m_match.group(1)))
            next_bound = mpa_cols[idx + 1] if idx + 1 < len(mpa_cols) else raw.shape[1]
            sub_map: Dict[str, int] = {}
            for c in range(m_col, next_bound):
                sh = str(raw.iloc[sub_row, c]).strip() if (sub_row < len(raw) and pd.notna(raw.iloc[sub_row, c])) else ""
                if sh in {"Finance", "Service", "Total", "XS PPM"}:
                    sub_map[sh] = c
            if "Finance" in sub_map:
                blocks.append((t_val, m_val, sub_map))

        if not blocks:
            return pd.DataFrame(), warnings + ["No term + MPA blocks with Finance columns found."]

        cap_col_idx = recipe.cap_code_col if isinstance(recipe.cap_code_col, int) else 0
        df_data = raw.iloc[data_start:].copy()
        df_data = df_data.dropna(how="all")
        cap_vals = df_data.iloc[:, cap_col_idx].astype(str).str.strip()
        valid_mask = cap_vals.ne("") & cap_vals.str.lower().ne("nan")
        df_data = df_data[valid_mask]
        cap_vals = cap_vals[valid_mask]

        melted_parts = []
        for t_val, m_val, sub_map in blocks:
            fin_vals = df_data.iloc[:, sub_map["Finance"]].apply(clean_currency)
            part = pd.DataFrame({
                "cap_code": cap_vals.values,
                "term": t_val,
                "mileage": m_val,
                "rental": fin_vals.apply(lambda x: round(x, recipe.round_decimals) if x is not None else None).values,
            })
            if recipe.include_pch_col:
                part["pch_rental"] = fin_vals.apply(
                    lambda x: round(x * (1.0 + recipe.vat_rate), recipe.round_decimals) if x is not None else None
                ).values
            if recipe.include_other_cols:
                if "Service" in sub_map:
                    part["service"] = df_data.iloc[:, sub_map["Service"]].apply(clean_currency).values
                if "Total" in sub_map:
                    part["total"] = df_data.iloc[:, sub_map["Total"]].apply(clean_currency).values
                if "XS PPM" in sub_map:
                    part["xs_ppm"] = df_data.iloc[:, sub_map["XS PPM"]].apply(clean_currency).values
            melted_parts.append(part)

        out = pd.concat(melted_parts, ignore_index=True).dropna(subset=["rental"])
        if recipe.fixed_upfront is not None and not recipe.omit_upfront_col:
            out["upfront"] = recipe.fixed_upfront
        return _order_columns(out, omit_upfront=recipe.omit_upfront_col), warnings

    if recipe.mode == "upfront_term_grid":
        h_row = recipe.grid_header_row if recipe.grid_header_row is not None else 0
        d_start = recipe.grid_data_start_row if recipe.grid_data_start_row is not None else (h_row + 1)
        plus_re = re.compile(r"^(\d+)\s*\+\s*(\d+)$")
        cap_series = raw.iloc[d_start:, recipe.grid_cap_col].ffill() if recipe.grid_cap_col < raw.shape[1] else pd.Series([""] * (len(raw) - d_start), index=raw.index[d_start:])
        rows_out = []
        for idx in range(d_start, len(raw)):
            row_vals = raw.iloc[idx]
            if row_vals.isna().all():
                continue
            cap_val = str(cap_series.loc[idx]).strip() if pd.notna(cap_series.loc[idx]) else ""
            mile_raw = row_vals.iloc[recipe.grid_mileage_col] if recipe.grid_mileage_col < len(row_vals) else None
            mile_str = str(mile_raw).strip() if pd.notna(mile_raw) else ""
            if not re.search(r"\d", mile_str):
                continue
            for c_idx in range(recipe.grid_price_start_col, raw.shape[1]):
                h_str = str(raw.iloc[h_row, c_idx]).strip() if pd.notna(raw.iloc[h_row, c_idx]) else ""
                m_plus = plus_re.match(h_str)
                if not m_plus:
                    continue
                upfront_val = int(m_plus.group(1))
                term_val = int(m_plus.group(2)) + 1
                annual_m = parse_mileage_value(mile_raw, term_val, recipe.grid_mileage_is_total)
                rental_val = clean_currency(row_vals.iloc[c_idx])
                if rental_val is None:
                    continue
                item: Dict[str, Any] = {
                    "cap_code": cap_val,
                    "upfront": upfront_val,
                    "term": term_val,
                    "mileage": annual_m,
                    "rental": round(rental_val, recipe.round_decimals),
                }
                if recipe.include_pch_col:
                    item["pch_rental"] = round(rental_val * (1.0 + recipe.vat_rate), recipe.round_decimals)
                rows_out.append(item)
        if not rows_out:
            return pd.DataFrame(), warnings + ["No quote rows could be extracted from grid."]
        return _order_columns(pd.DataFrame(rows_out), omit_upfront=recipe.omit_upfront_col), warnings

    header_vals = raw.iloc[recipe.header_row].tolist()
    sub_vals = raw.iloc[recipe.sub_header_row].tolist() if recipe.sub_header_row is not None else [None] * len(header_vals)
    seen: Dict[str, int] = {}
    col_names: List[str] = []
    for idx, h in enumerate(header_vals):
        base = str(h).strip() if pd.notna(h) and str(h).strip() != "" else f"col_{idx}"
        if base in seen:
            seen[base] += 1
            col_names.append(f"{base}__{seen[base]}")
        else:
            seen[base] = 0
            col_names.append(base)

    data_start = max(recipe.header_row, recipe.sub_header_row if recipe.sub_header_row is not None else -1) + 1 + recipe.skip_rows_after_header
    df = raw.iloc[data_start:].copy()
    df.columns = col_names
    df = df.dropna(how="all").reset_index(drop=True)

    if recipe.mode == "wide_matrix":
        start_c = recipe.matrix_start_col if recipe.matrix_start_col is not None else 0
        end_c = recipe.matrix_end_col if recipe.matrix_end_col is not None else len(col_names)
        step = max(1, recipe.matrix_step)
        pattern = re.compile(recipe.matrix_pattern)
        prefix_cols = col_names[:start_c]
        suffix_cols = col_names[end_c:]
        blocks = []
        c_idx = start_c
        while c_idx < end_c:
            raw_h = str(header_vals[c_idx]).strip() if pd.notna(header_vals[c_idx]) else ""
            sub_h = str(sub_vals[c_idx]).strip() if (c_idx < len(sub_vals) and pd.notna(sub_vals[c_idx])) else ""
            col_h = str(col_names[c_idx]).split("__")[0].strip()
            m = pattern.match(raw_h) or pattern.match(sub_h) or pattern.match(col_h)
            matched_str = m.group(0) if m else ""
            if m:
                term_val = int(m.group(1))
                mile_raw = float(m.group(2))
                mile_total = mile_raw * 1000.0 if (re.search(r"[kK]", matched_str) or mile_raw < 500) else mile_raw
                mileage_val = int(round(mile_total / (term_val / 12.0))) if recipe.matrix_mileage_is_total and term_val > 0 else int(round(mile_total))
                sub_slice = []
                for k in range(c_idx, min(c_idx + step, end_c)):
                    off = k - c_idx
                    if off < len(recipe.sub_labels) and recipe.sub_labels[off]:
                        sub_slice.append(recipe.sub_labels[off])
                    elif k < len(sub_vals) and pd.notna(sub_vals[k]) and str(sub_vals[k]).strip() != "":
                        sub_slice.append(str(sub_vals[k]).strip())
                    else:
                        sub_slice.append(f"val_{off}")
                blocks.append((c_idx, term_val, mileage_val, sub_slice))
            else:
                warnings.append(f"Skipped non-matching matrix header at col {c_idx}: {raw_h!r}")
            c_idx += step
        if not blocks:
            return pd.DataFrame(), ["No wide-matrix blocks matched pattern."]
        melted_parts = []
        for c_idx, term_val, mileage_val, sub_slice in blocks:
            part = df[prefix_cols].copy()
            part["term"] = term_val
            part["mileage"] = mileage_val
            for offset, label in enumerate(sub_slice):
                part[label] = df[col_names[c_idx + offset]].values
            for s_col in suffix_cols:
                part[s_col] = df[s_col].values
            melted_parts.append(part)
        melted = pd.concat(melted_parts, ignore_index=True)
        cap_code_src = _resolve_col(melted, recipe.cap_code_col)
        rental_src = _resolve_col(melted, recipe.rental_col)
        used_sources = {x for x in [cap_code_src, rental_src, "term", "mileage"] if x is not None}
        out = pd.DataFrame()
        out["cap_code"] = melted[cap_code_src].astype(str).str.strip() if cap_code_src else ""
        out["upfront"] = recipe.fixed_upfront if recipe.fixed_upfront is not None else ""
        out["term"] = melted["term"]
        out["mileage"] = melted["mileage"]
        rental_vals = melted[rental_src].apply(clean_currency) if rental_src else pd.Series([None] * len(melted))
        out["rental"] = rental_vals.apply(lambda x: round(x, recipe.round_decimals) if x is not None else None)
        if recipe.include_pch_col:
            out["pch_rental"] = rental_vals.apply(lambda x: round(x * (1.0 + recipe.vat_rate), recipe.round_decimals) if x is not None else None)
        if recipe.include_other_cols:
            for col in melted.columns:
                if col not in used_sources and col not in out.columns:
                    out[col] = melted[col].values
        return _order_columns(out, omit_upfront=recipe.omit_upfront_col), warnings

    cap_code_src = _resolve_col(df, recipe.cap_code_col)
    term_src = _resolve_col(df, recipe.term_col)
    mileage_src = _resolve_col(df, recipe.mileage_col)
    upfront_src = _resolve_col(df, recipe.upfront_col)
    rental_src = _resolve_col(df, recipe.rental_col)
    used_sources = {x for x in [cap_code_src, term_src, mileage_src, upfront_src, rental_src] if x is not None}
    out = pd.DataFrame()
    out["cap_code"] = df[cap_code_src].astype(str).str.strip() if cap_code_src else ""
    if recipe.fixed_upfront is not None:
        out["upfront"] = recipe.fixed_upfront
    elif upfront_src:
        out["upfront"] = df[upfront_src].apply(parse_upfront).astype("Int64")
    else:
        out["upfront"] = pd.NA
    out["term"] = pd.to_numeric(df[term_src], errors="coerce").astype("Int64") if term_src else pd.NA
    out["mileage"] = [
        parse_mileage_value(m_val, int(t_val) if pd.notna(t_val) else None, recipe.mileage_is_total)
        for m_val, t_val in zip(df[mileage_src], out["term"])
    ] if mileage_src else pd.NA
    rental_vals = df[rental_src].apply(clean_currency) if rental_src else pd.Series([None] * len(df))
    out["rental"] = rental_vals.apply(lambda x: round(x, recipe.round_decimals) if x is not None else None)
    if recipe.include_pch_col:
        out["pch_rental"] = rental_vals.apply(lambda x: round(x * (1.0 + recipe.vat_rate), recipe.round_decimals) if x is not None else None)
    if recipe.include_other_cols:
        for col in df.columns:
            if col not in used_sources and col not in out.columns:
                out[col] = df[col].values
    return _order_columns(out, omit_upfront=recipe.omit_upfront_col), warnings