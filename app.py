from __future__ import annotations

import io
from pathlib import Path

import streamlit as st

from ratebook_converter import (
    DetectionRecipe,
    clean_ratebook_columns,
    convert_ratebook,
    list_excel_sheets,
)

st.set_page_config(
    page_title="Ratebook Cleaner v1",
    page_icon="📊",
    layout="wide",
)

st.title("Ratebook Cleaner v1")
st.caption(
    "Upload a leasing ratebook (.xlsx, .xls, or .csv) to auto-detect its layout, "
    "put rental types in separate columns, drop empty columns, and export a clean CSV."
)

uploaded_file = st.file_uploader(
    "Upload ratebook file",
    type=["xlsx", "xls", "csv"],
    help="Supports flat tables, term*mileage matrices, stacked quote matrices, and CSVs.",
)

if uploaded_file is not None:
    file_bytes = io.BytesIO(uploaded_file.getvalue())
    suffix = Path(uploaded_file.name).suffix.lower()

    try:
        if suffix == ".csv":
            selected_sheet: str | int = 0
            sheet_label = "CSV"
        else:
            sheet_names = list_excel_sheets(file_bytes)
            if not sheet_names:
                st.error("No sheets were found in the uploaded workbook.")
                st.stop()
            chosen_sheet = st.selectbox("Select worksheet", options=sheet_names, index=0)
            selected_sheet = chosen_sheet
            sheet_label = str(chosen_sheet)

        with st.spinner("Detecting layout and cleaning ratebook..."):
            cleaned_df, recipe = convert_ratebook(file_bytes, sheet_name=selected_sheet)
            cleaned_df = clean_ratebook_columns(cleaned_df)

        col1, col2, col3 = st.columns(3)
        col1.metric("Detected Layout", recipe.layout_type.replace("_", " ").title())
        col2.metric("Cleaned Rows", f"{len(cleaned_df):,}")
        col3.metric("Cleaned Columns", f"{len(cleaned_df.columns):,}")

        if recipe.notes:
            st.info(" • ".join(recipe.notes))

        st.subheader("Preview (First 100 Rows)")
        st.dataframe(cleaned_df.head(100), use_container_width=True)

        csv_bytes = cleaned_df.to_csv(index=False).encode("utf-8")
        stem = Path(uploaded_file.name).stem
        sheet_suffix = f"_{sheet_label}" if suffix != ".csv" else ""
        output_name = f"{stem}{sheet_suffix}_clean.csv"

        st.download_button(
            label="Download Clean CSV",
            data=csv_bytes,
            file_name=output_name,
            mime="text/csv",
        )

    except Exception as exc:
        st.error(f"Could not convert ratebook: {exc}")
