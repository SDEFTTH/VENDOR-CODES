import io
import re
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Excel Sheet Consolidator", page_icon="📊", layout="wide")

st.title("📊 Excel Same-Sheet Consolidator")
st.write(
    "Upload multiple Excel workbooks. The app finds a worksheet with the same name "
    "in each workbook, combines its rows into one Raw Data sheet, and creates numeric totals."
)

with st.sidebar:
    st.header("Settings")
    sheet_name = st.text_input("Worksheet name to consolidate", placeholder="e.g. FTTH WARANGAL PROVISIONS DATA")
    header_row = st.number_input("Header row (Excel row number)", min_value=1, value=1, step=1)
    include_source = st.checkbox("Add source workbook and source row columns", value=True)
    totals_mode = st.selectbox(
        "Totals calculation",
        ["Sum all numeric columns", "Sum selected numeric columns"],
    )
    selected_columns_text = ""
    if totals_mode == "Sum selected numeric columns":
        selected_columns_text = st.text_input(
            "Numeric column names (comma-separated)",
            placeholder="Provision, Disconnection",
        )

uploaded_files = st.file_uploader(
    "Upload Excel workbooks (.xlsx, .xlsm, .xls)",
    type=["xlsx", "xlsm", "xls"],
    accept_multiple_files=True,
)

def safe_sheet_name(name: str) -> str:
    name = re.sub(r"[\[\]\*:/\\?]", "_", name)
    return name[:31] or "Sheet1"

def read_matching_sheet(upload, target_sheet, header):
    # Read workbook sheet names first; exact match is preferred, case-insensitive fallback is supported.
    engine = "openpyxl" if Path(upload.name).suffix.lower() in {".xlsx", ".xlsm"} else "xlrd"
    xls = pd.ExcelFile(upload, engine=engine)
    matches = [s for s in xls.sheet_names if s == target_sheet]
    if not matches:
        matches = [s for s in xls.sheet_names if s.strip().casefold() == target_sheet.strip().casefold()]
    if not matches:
        return None, xls.sheet_names
    actual_sheet = matches[0]
    upload.seek(0)
    df = pd.read_excel(upload, sheet_name=actual_sheet, header=int(header) - 1, engine=engine)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    return (actual_sheet, df), xls.sheet_names

if uploaded_files and sheet_name.strip():
    combined_parts = []
    found, missing, errors = [], [], []

    for upload in uploaded_files:
        try:
            result, available_sheets = read_matching_sheet(upload, sheet_name.strip(), header_row)
            if result is None:
                missing.append((upload.name, available_sheets))
                continue
            actual_sheet, df = result
            if df.empty:
                errors.append(f"{upload.name}: worksheet '{actual_sheet}' has no data rows.")
                continue
            if include_source:
                df.insert(0, "Source Workbook", upload.name)
                df.insert(1, "Source Excel Row", range(int(header_row) + 1, int(header_row) + 1 + len(df)))
            combined_parts.append(df)
            found.append(upload.name)
        except Exception as exc:
            errors.append(f"{upload.name}: {exc}")

    if combined_parts:
        # Union of columns is retained; missing fields in individual workbooks become blank.
        raw = pd.concat(combined_parts, ignore_index=True, sort=False)

        # Convert object columns to numeric only when all non-empty values can be converted.
        for col in raw.columns:
            if col in {"Source Workbook", "Source Excel Row"}:
                continue
            if raw[col].dtype == "object":
                converted = pd.to_numeric(
                    raw[col].astype(str).str.replace(",", "", regex=False).str.strip(),
                    errors="coerce",
                )
                nonblank = raw[col].notna() & raw[col].astype(str).str.strip().ne("")
                if nonblank.any() and converted[nonblank].notna().all():
                    raw[col] = converted

        if totals_mode == "Sum selected numeric columns":
            requested = [c.strip() for c in selected_columns_text.split(",") if c.strip()]
            numeric_cols = [c for c in requested if c in raw.columns and pd.api.types.is_numeric_dtype(raw[c])]
            invalid = [c for c in requested if c not in numeric_cols]
        else:
            numeric_cols = [
                c for c in raw.select_dtypes(include="number").columns
                if c != "Source Excel Row"
            ]
            invalid = []

        totals = pd.DataFrame({
            "Column": numeric_cols,
            "Total": [raw[c].sum(min_count=1) for c in numeric_cols],
            "Non-empty Values": [int(raw[c].count()) for c in numeric_cols],
        })

        st.success(f"Consolidated {len(found)} workbook(s) into {len(raw):,} data row(s).")
        c1, c2, c3 = st.columns(3)
        c1.metric("Uploaded workbooks", len(uploaded_files))
        c2.metric("Matched workbooks", len(found))
        c3.metric("Combined rows", f"{len(raw):,}")

        with st.expander("Workbook processing details", expanded=bool(missing or errors)):
            st.write("**Included:**", found or "None")
            for filename, sheets in missing:
                st.warning(f"'{filename}' does not contain '{sheet_name}'. Available sheets: {', '.join(sheets)}")
            for message in errors:
                st.error(message)
            if invalid:
                st.warning("These selected columns were not found as numeric columns and were skipped: " + ", ".join(invalid))

        st.subheader("Raw Data preview")
        st.dataframe(raw.head(500), use_container_width=True, hide_index=True)

        st.subheader("Column totals")
        if totals.empty:
            st.info("No numeric columns were detected. Raw Data will still be available for download.")
        else:
            st.dataframe(totals, use_container_width=True, hide_index=True)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            raw.to_excel(writer, sheet_name="Raw Data", index=False)
            totals.to_excel(writer, sheet_name="Totals", index=False)
            # A compact log helps identify which files were included or skipped.
            log_rows = [{"Workbook": n, "Status": "Included"} for n in found]
            log_rows += [{"Workbook": n, "Status": f"Sheet not found: {sheet_name}"} for n, _ in missing]
            log_rows += [{"Workbook": e.split(":")[0], "Status": e} for e in errors]
            pd.DataFrame(log_rows).to_excel(writer, sheet_name="Processing Log", index=False)

        st.download_button(
            "⬇️ Download consolidated Excel workbook",
            data=output.getvalue(),
            file_name="Consolidated_Raw_Data_and_Totals.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    else:
        st.error("No usable data was found. Check the worksheet name and header row.")
elif uploaded_files:
    st.info("Enter the common worksheet name in the sidebar to start consolidation.")
else:
    st.info("Upload two or more Excel workbooks, then enter the common worksheet name.")
