import io
from copy import copy
from pathlib import Path

import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Excel Template Consolidator", page_icon="📊", layout="wide")
st.title("📊 Excel Template Sheet Consolidator")
st.write(
    "Upload multiple workbooks. The app combines rows from each workbook's "
    "**Template** sheet, includes only rows where column **E** has a value, "
    "and copies the common first six header rows only once."
)

with st.sidebar:
    st.header("Consolidation settings")
    sheet_name = st.text_input("Worksheet name", value="Template")
    header_rows = st.number_input("Common header rows to keep once", min_value=1, max_value=100, value=6)
    filter_column = st.text_input("Include row only when this column is filled", value="E").strip().upper()
    first_data_row = int(header_rows) + 1
    st.caption(f"Rows {1}–{int(header_rows)} are copied once. Data starts at row {first_data_row}.")

uploads = st.file_uploader(
    "Upload Excel workbooks (.xlsx or .xlsm)",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True
)

def copy_cell(source, target):
    """Copy cell content and formatting safely between different workbooks."""
    target.value = source.value

    # Do NOT assign target._style directly: style IDs belong to the
    # source workbook and can cause IndexError when the output is saved.
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)
        target.number_format = source.number_format

    if source.hyperlink:
        target._hyperlink = copy(source.hyperlink)
    if source.comment:
        target.comment = copy(source.comment)

def copy_row(source_ws, target_ws, row_num, max_col):
    new_row = target_ws.max_row + 1
    for col_num in range(1, max_col + 1):
        copy_cell(source_ws.cell(row=row_num, column=col_num),
                  target_ws.cell(row=new_row, column=col_num))
    source_dim = source_ws.row_dimensions[row_num]
    target_dim = target_ws.row_dimensions[new_row]
    target_dim.height = source_dim.height
    target_dim.hidden = source_dim.hidden
    target_dim.outlineLevel = source_dim.outlineLevel

def copy_header(source_ws, target_ws, header_count, max_col):
    for row_num in range(1, header_count + 1):
        for col_num in range(1, max_col + 1):
            copy_cell(source_ws.cell(row=row_num, column=col_num),
                      target_ws.cell(row=row_num, column=col_num))
        target_ws.row_dimensions[row_num].height = source_ws.row_dimensions[row_num].height
    # Copy merged ranges in the common header area.
    for merged_range in source_ws.merged_cells.ranges:
        if merged_range.min_row >= 1 and merged_range.max_row <= header_count:
            try:
                target_ws.merge_cells(str(merged_range))
            except Exception:
                pass

if uploads:
    if len(filter_column) == 0 or not filter_column.isalpha():
        st.error("Enter a valid Excel column letter, such as E.")
        st.stop()

    filter_col_num = 0
    for char in filter_column:
        filter_col_num = filter_col_num * 26 + ord(char) - 64

    output_wb = None
    output_ws = None
    included_files, skipped_files, errors = [], [], []
    total_rows_added = 0
    max_output_col = 1

    for uploaded in uploads:
        try:
            keep_vba = Path(uploaded.name).suffix.lower() == ".xlsm"
            uploaded.seek(0)
            source_wb = load_workbook(uploaded, data_only=False, keep_vba=keep_vba)
            if sheet_name not in source_wb.sheetnames:
                # Allow case-insensitive sheet name matching.
                found_sheet = next((s for s in source_wb.sheetnames if s.casefold() == sheet_name.casefold()), None)
                if found_sheet is None:
                    skipped_files.append((uploaded.name, f"Worksheet '{sheet_name}' not found"))
                    continue
                actual_sheet_name = found_sheet
            else:
                actual_sheet_name = sheet_name

            source_ws = source_wb[actual_sheet_name]
            max_output_col = max(max_output_col, source_ws.max_column, filter_col_num)

            if output_wb is None:
                output_wb = load_workbook(io.BytesIO(uploaded.getvalue()), data_only=False, keep_vba=keep_vba)
                # Remove all sheets except the chosen Template sheet; retain the chosen sheet as output.
                for ws_name in list(output_wb.sheetnames):
                    if ws_name != actual_sheet_name:
                        del output_wb[ws_name]
                output_ws = output_wb[actual_sheet_name]
                output_ws.delete_rows(1, output_ws.max_row)
                copy_header(source_ws, output_ws, int(header_rows), max_output_col)
                # Use the first source workbook's worksheet as the output template.
                included_files.append(uploaded.name)
            else:
                # Append only qualifying data rows; do not repeat common header rows.
                pass

            start_row = int(header_rows) + 1
            rows_this_file = 0
            for row_num in range(start_row, source_ws.max_row + 1):
                value = source_ws.cell(row=row_num, column=filter_col_num).value
                if value is None or (isinstance(value, str) and value.strip() == ""):
                    continue
                copy_row(source_ws, output_ws, row_num, max_output_col)
                rows_this_file += 1

            if uploaded.name not in included_files:
                included_files.append(uploaded.name)
            total_rows_added += rows_this_file
            source_wb.close()
        except Exception as exc:
            errors.append(f"{uploaded.name}: {exc}")

    if output_wb is not None and output_ws is not None:
        # Apply column widths from the first source workbook where available.
        # Output sheet has one copy of the six-row common header and all qualifying data rows.
        out = io.BytesIO()
        output_wb.save(out)
        output_wb.close()

        st.success(f"Completed: {total_rows_added:,} data rows included from {len(included_files)} workbook(s).")
        a, b, c = st.columns(3)
        a.metric("Uploaded workbooks", len(uploads))
        b.metric("Workbooks processed", len(included_files))
        c.metric("Rows included", f"{total_rows_added:,}")

        st.markdown(
            f"**Rule applied:** only rows with a non-empty value in column **{filter_column}** "
            f"are included. The first **{int(header_rows)} rows** are retained once."
        )
        with st.expander("Processing details", expanded=bool(skipped_files or errors)):
            st.write("**Included workbooks:**", included_files or "None")
            for name, reason in skipped_files:
                st.warning(f"{name}: {reason}")
            for message in errors:
                st.error(message)

        st.download_button(
            "⬇️ Download consolidated Excel workbook",
            data=out.getvalue(),
            file_name="Consolidated_Template_Data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
    else:
        st.error("No workbook contained the requested worksheet. Please check the worksheet name.")
else:
    st.info("Upload the Excel workbooks to begin.")
