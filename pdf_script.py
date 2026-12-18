import re
import zipfile
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject, NameObject

st.set_page_config(page_title="Auto Fill PDF Forms", page_icon="📄")

HERE = Path(__file__).parent


def find_example(name):
    """Example files may sit in an examples/ folder or next to this script."""
    for path in (HERE / "examples" / name, HERE / name):
        if path.exists():
            return path
    return None


EXAMPLE_PDF = find_example("Example Pay Rate Form.pdf")
EXAMPLE_XLSX = find_example("Example Employee Data.xlsx")
SKIP = "(leave blank)"
TRUTHY = {"yes", "y", "true", "x", "1", "checked", "on"}


def normalize(text):
    """Lowercase and drop spaces/punctuation so 'First Name' matches 'first_name'."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def clean_value(value):
    """Turn a spreadsheet cell into the text that should appear on the form."""
    if value is None or value is pd.NaT or (isinstance(value, float) and pd.isna(value)):
        return ""
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def safe_filename(text):
    text = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", text)
    return re.sub(r"\s+", " ", text).strip(" .")


def read_form_fields(pdf_bytes):
    """Return {field name: info} for every fillable field in the PDF."""
    fields = PdfReader(BytesIO(pdf_bytes)).get_fields() or {}
    info = {}
    for name, field in fields.items():
        ftype = field.get("/FT")
        if ftype not in ("/Tx", "/Btn", "/Ch"):
            continue
        on_value = None
        if ftype == "/Btn":
            states = [s for s in (field.get("/_States_") or []) if s != "/Off"]
            on_value = states[0] if states else "/Yes"
        info[name] = {"type": ftype, "on": on_value}
    return info


def fill_pdf(pdf_bytes, values, lock):
    writer = PdfWriter(clone_from=PdfReader(BytesIO(pdf_bytes)))
    writer.set_need_appearances_writer(True)
    for page in writer.pages:
        if "/Annots" in page:
            writer.update_page_form_field_values(page, values, auto_regenerate=False, flatten=lock)
    if lock:
        # The values are now printed onto the page, so remove the editable fields.
        for page in writer.pages:
            if "/Annots" in page:
                kept = [a for a in page["/Annots"] if a.get_object().get("/Subtype") != "/Widget"]
                if kept:
                    page[NameObject("/Annots")] = ArrayObject(kept)
                else:
                    del page["/Annots"]
        if "/AcroForm" in writer._root_object:
            del writer._root_object["/AcroForm"]
    out = BytesIO()
    writer.write(out)
    return out.getvalue()


def row_values(row, mapping, fields):
    values = {}
    for field_name, column in mapping.items():
        if column == SKIP:
            continue
        text = clean_value(row[column])
        if fields[field_name]["type"] == "/Btn":
            values[field_name] = fields[field_name]["on"] if text.lower() in TRUTHY else "/Off"
        else:
            values[field_name] = text
    return values


# --- Page --------------------------------------------------------------------
st.title("📄 Auto Fill PDF Forms from Excel")
st.write(
    "Upload a fillable PDF and a spreadsheet. You'll get one filled-out copy of the form "
    "for every row in the spreadsheet."
)

with st.expander("👀 New here? Try it with example files"):
    st.write(
        "Download these two files, then upload them below. Each column in the spreadsheet "
        "lines up with a field on the form, and each row becomes one filled PDF."
    )
    c1, c2 = st.columns(2)
    if EXAMPLE_PDF: c1.download_button(
        "Example fillable PDF", EXAMPLE_PDF.read_bytes(), EXAMPLE_PDF.name, "application/pdf"
    )
    if EXAMPLE_XLSX: c2.download_button(
        "Example spreadsheet",
        EXAMPLE_XLSX.read_bytes(),
        EXAMPLE_XLSX.name,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.markdown(
        "**Tips for your own files**\n"
        "- The PDF must have fillable fields (you can add them in Adobe Acrobat → *Prepare Form*).\n"
        "- Put one form's worth of data per row, with a header row on top.\n"
        "- Column names that match field names are paired automatically; you can fix any "
        "mismatches in step 3.\n"
        "- For checkboxes, put Yes / X / True in the cell to tick the box."
    )

pdf_file = st.file_uploader("1. Fillable PDF form", type="pdf")
excel_file = st.file_uploader("2. Excel or CSV file (one row per form)", type=["xlsx", "csv"])

if not (pdf_file and excel_file):
    st.stop()

pdf_bytes = pdf_file.getvalue()
try:
    fields = read_form_fields(pdf_bytes)
except Exception as exc:
    st.error(f"Couldn't read this PDF: {exc}")
    st.stop()

if not fields:
    st.error(
        "This PDF has no fillable fields. Open it in Adobe Acrobat (Prepare Form) to add "
        "fields first, then upload it again."
    )
    st.stop()

try:
    if excel_file.name.lower().endswith(".csv"):
        df = pd.read_csv(excel_file)
    else:
        df = pd.read_excel(excel_file)
except Exception as exc:
    st.error(f"Couldn't read this spreadsheet: {exc}")
    st.stop()

df = df.dropna(how="all")
df.columns = [str(c).strip() for c in df.columns]
columns = list(df.columns)

if df.empty:
    st.error("The spreadsheet has no rows.")
    st.stop()

st.subheader("Spreadsheet preview")
st.dataframe(df, use_container_width=True)

# --- Match PDF fields to spreadsheet columns ---------------------------------
st.subheader("3. Match form fields to columns")
st.caption(
    "Matches are guessed automatically (ignoring capitals, spaces and underscores). "
    "Change any that are wrong, or leave a field blank."
)

by_norm = {normalize(c): c for c in columns}
options = [SKIP] + columns
mapping = {}
for field_name, meta in fields.items():
    guess = by_norm.get(normalize(field_name), SKIP)
    label = field_name + ("  (checkbox)" if meta["type"] == "/Btn" else "")
    mapping[field_name] = st.selectbox(
        label, options, index=options.index(guess), key=f"map::{pdf_file.name}::{field_name}"
    )

matched = sum(1 for c in mapping.values() if c != SKIP)
if matched == 0:
    st.warning("No fields are matched yet, so the forms would come out blank.")
else:
    st.info(f"{matched} of {len(fields)} form fields will be filled.")

# --- File naming and options --------------------------------------------------
st.subheader("4. File names")
name_like = [c for c in columns if "name" in c.lower()]
name_col = st.selectbox(
    "Name each file using this column",
    columns,
    index=columns.index(name_like[0]) if name_like else 0,
)
default_suffix = re.sub(r"\.pdf$", "", pdf_file.name, flags=re.I)
suffix = st.text_input("Text after the name", value=default_suffix)
example = safe_filename(f"{clean_value(df.iloc[0][name_col])} {suffix}") or "Row 1"
st.caption(f"Example: **{example}.pdf**")

lock = st.checkbox("Lock the filled forms so they can't be edited", value=True)

# --- Generate ----------------------------------------------------------------
if st.button("Generate PDFs", type="primary", disabled=matched == 0):
    zip_buffer = BytesIO()
    used, errors = set(), []
    progress = st.progress(0.0)
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        for i, (_, row) in enumerate(df.iterrows(), start=1):
            base = safe_filename(f"{clean_value(row[name_col])} {suffix}") or f"Row {i}"
            filename, n = f"{base}.pdf", 2
            while filename.lower() in used:
                filename, n = f"{base} ({n}).pdf", n + 1
            used.add(filename.lower())
            try:
                zipf.writestr(filename, fill_pdf(pdf_bytes, row_values(row, mapping, fields), lock))
            except Exception as exc:
                errors.append(f"Row {i}: {exc}")
            progress.progress(i / len(df))

    made = len(df) - len(errors)
    if errors:
        st.warning("Some rows couldn't be filled:\n\n" + "\n".join(f"- {e}" for e in errors))
    if made:
        st.success(f"✅ {made} PDF{'s' if made != 1 else ''} generated!")
        st.download_button(
            "📥 Download all PDFs as ZIP",
            data=zip_buffer.getvalue(),
            file_name=f"{safe_filename(suffix) or 'Filled Forms'}.zip",
            mime="application/zip",
        )
