# Excel Same-Sheet Consolidator

A Streamlit application that lets an end user upload multiple Excel workbooks and consolidate data from a worksheet with the same name.

## Features

- Upload multiple `.xlsx`, `.xlsm`, or `.xls` workbooks.
- Enter the worksheet name to consolidate.
- Matches worksheet names exactly first, then case-insensitively.
- Combines rows from all matching worksheets into a **Raw Data** sheet.
- Keeps the union of columns if workbooks have slightly different layouts.
- Optionally adds source workbook and source Excel row columns.
- Creates a **Totals** sheet containing sums for numeric columns (or selected numeric columns).
- Creates a **Processing Log** sheet for included and skipped workbooks.
- Preview data before downloading the consolidated Excel file.

## Run locally

```bash
python -m venv .venv
```

Activate the environment:

**Windows**
```powershell
.venv\Scripts\activate
```

**macOS / Linux**
```bash
source .venv/bin/activate
```

Install dependencies and run:

```bash
pip install -r requirements.txt
streamlit run app.py
```

The application opens in your browser, usually at `http://localhost:8501`.

## Deploy on Streamlit Community Cloud

1. Create a new GitHub repository.
2. Upload `app.py`, `requirements.txt`, and `README.md`.
3. Open [Streamlit Community Cloud](https://share.streamlit.io/).
4. Select **Create app**, connect your GitHub account and repository.
5. Choose `app.py` as the main file and deploy.

## How to use

1. Upload the Excel workbooks.
2. In the sidebar, enter the common worksheet name exactly as it appears in the workbooks.
3. Confirm the header row number (default is row 1).
4. Choose whether to total all numeric columns or selected numeric columns.
5. Review the Raw Data preview and totals.
6. Download `Consolidated_Raw_Data_and_Totals.xlsx`.

## Notes and assumptions

- The first row of the selected worksheet is assumed to contain column headers by default. Change **Header row** if needed.
- Rows that are completely blank and columns that are completely blank are removed.
- The totals sheet sums numeric fields; it does not create business-specific subtotals or grouping.
- If the same column has different names in different workbooks, those columns remain separate. Standardize column headings before upload if they represent the same field.
- For legacy `.xls` files, `xlrd` is used. Password-protected workbooks are not supported.
- Uploaded workbook data is processed in the running app session and is not intentionally saved to a database.
