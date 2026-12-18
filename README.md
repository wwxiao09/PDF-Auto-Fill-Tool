# PDF Auto Fill Tool

Fill a fillable PDF form once for every row of an Excel or CSV file, and download all the filled forms as a ZIP.

**Live app:** https://pdf-auto-fill-tool.streamlit.app/

## How to use

1. Upload a fillable PDF form.
2. Upload an Excel (.xlsx) or CSV file with one row per form and a header row on top.
3. Check how the form fields are matched to your columns. Matching ignores capitals, spaces and underscores, and you can change any match.
4. Pick which column to name the files by and the text that goes after the name.
5. Click **Generate PDFs** and download the ZIP.

For checkboxes, put Yes, X or True in the cell to tick the box.

## Try it with examples

`Example Pay Rate Form.pdf` and `Example Employee Data.xlsx` are a sample fillable PDF and a matching spreadsheet. You can also download both from inside the app.

## Run locally

```bash
pip install -r requirements.txt
streamlit run pdf_script.py
```
