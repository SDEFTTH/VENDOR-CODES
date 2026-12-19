# Excel Template Sheet Consolidator

A Streamlit app for consolidating the `Template` worksheet from multiple Excel workbooks.

## Requested consolidation rules

1. Every workbook should contain a worksheet named `Template` (case-insensitive matching is supported).
2. The first six rows are common headers and are copied only once from the first matching workbook.
3. Data begins from row 7.
4. A data row is included only when column E is not blank.
5. Rows with an empty or whitespace-only column E are excluded.
6. The output is an Excel workbook named `Consolidated_Template_Data.xlsx`.

The app preserves cell values, formulas, basic cell formatting, row heights, and header merged cells when copying.

## Run locally

```bash
python -m venv .venv
```

Windows:
```powershell
.venv\Scripts\activate
```

Install and run:
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy to Streamlit Community Cloud

1. Upload `app.py`, `requirements.txt`, `README.md`, `.gitignore`, and `LICENSE` to a GitHub repository.
2. Go to https://share.streamlit.io/ and connect GitHub.
3. Select the repository and set `app.py` as the main file.
4. Deploy and share the generated app URL with end users.

## Supported files

`.xlsx` and `.xlsm`. Legacy `.xls` files are not supported by this version because the app preserves Excel formatting using openpyxl.
