import io
from pathlib import Path
import pandas as pd
import streamlit as st
from ratebook_converter import RatebookRecipe, convert_ratebook

st.set_page_config(page_title="Ratebook Converter", layout="wide")
st.title("Ratebook Converter")
st.caption("Upload a CSV or Excel ratebook to format it for import.")

uploaded = st.file_uploader("Upload ratebook (.csv or .xlsx or .xls)", type=["csv", "xlsx", "xls"])

if uploaded is not None:
    buf = io.BytesIO(uploaded.getvalue())
    buf.name = uploaded.name
    suffix = Path(uploaded.name).suffix.lower()

    sheet = 0
    if suffix in {".xlsx", ".xls"}:
        sheets = pd.ExcelFile(buf).sheet_names
        sheet = st.selectbox("Sheet", sheets)
        buf.seek(0)

    include_other = st.checkbox("Include extra columns from the ratebook", value=True)

    recipe = RatebookRecipe(
        name="Auto",
        mode="auto",
        sheet_name=sheet,
        include_other_cols=include_other,
    )
    out_df, warnings = convert_ratebook(buf, recipe)

    for w in warnings:
        st.caption(w)

    if not out_df.empty:
        st.write(f"**Rows:** {len(out_df):,} | **Columns:** {', '.join(out_df.columns)}")
        st.dataframe(out_df.head(100), use_container_width=True)

        st.download_button(
            label="Download Clean CSV",
            data=out_df.to_csv(index=False).encode("utf-8"),
            file_name=f"{Path(uploaded.name).stem}_clean.csv",
            mime="text/csv",
        )