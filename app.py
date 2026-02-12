import io
import re
import zipfile

import pandas as pd
import streamlit as st
import qrcode
from docx import Document
from docx.shared import Inches

SAFE_FILENAME_RE = re.compile(r"[^A-Za-z0-9._-]+")
TEMPLATE_URL = "https://raw.githubusercontent.com/s-j-e-d/south_sudan_learn/main/qr_payload_template.xlsx"

# -----------------------
# Helpers
# -----------------------
def safe_filename(s: str, fallback: str = "row") -> str:
    s = str(s) if s is not None else ""
    s = s.strip() or fallback
    s = SAFE_FILENAME_RE.sub("_", s)
    return s[:120]


def make_qr_png_bytes(payload: str, box_size: int, border: int, err_level: str) -> bytes:
    err_map = {
        "L (7%)": qrcode.constants.ERROR_CORRECT_L,
        "M (15%)": qrcode.constants.ERROR_CORRECT_M,
        "Q (25%)": qrcode.constants.ERROR_CORRECT_Q,
        "H (30%)": qrcode.constants.ERROR_CORRECT_H,
    }
    qr = qrcode.QRCode(
        version=None,
        error_correction=err_map[err_level],
        box_size=box_size,
        border=border,
    )
    qr.add_data(payload)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_word_doc(rows, qr_png_by_id, image_width_inches: float = 1.3) -> bytes:
    doc = Document()
    doc.add_heading("QR Codes", level=1)

    table = doc.add_table(rows=len(rows) + 1, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Payload"
    table.cell(0, 1).text = "QR"

    for i, (rid, payload) in enumerate(rows, start=1):
        table.cell(i, 0).text = payload
        run = table.cell(i, 1).paragraphs[0].add_run()
        run.add_picture(io.BytesIO(qr_png_by_id[rid]), width=Inches(image_width_inches))

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


# -----------------------
# UI
# -----------------------
st.set_page_config(page_title="Excel → QR codes", layout="wide")
st.title("Excel → QR codes")
st.write("Upload an Excel file with a **payload** column and generate QR codes (Word or ZIP).")

with st.expander("Template"):
    st.write("Download the standard Excel template and fill in the **payload** column:")
    st.link_button("Download Excel template", TEMPLATE_URL)
    st.caption("Required column: **payload**. Optional column(s) are ignored.")

uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
if not uploaded:
    st.info("Upload an .xlsx file to generate QR codes.")
    st.stop()

# Read workbook + sheet list
try:
    xls = pd.ExcelFile(uploaded)
except Exception as e:
    st.error(f"Could not read Excel file: {e}")
    st.stop()

# Default to QR_Data if present, otherwise fall back to first sheet
default_sheet_idx = xls.sheet_names.index("QR_Data") if "QR_Data" in xls.sheet_names else 0
sheet = st.selectbox("Sheet", xls.sheet_names, index=default_sheet_idx)

try:
    df = pd.read_excel(uploaded, sheet_name=sheet, dtype=object)
except Exception as e:
    st.error(f"Could not load sheet '{sheet}': {e}")
    st.stop()

df.columns = [str(c).strip() for c in df.columns]

st.subheader("Preview")
st.dataframe(df.head(25), use_container_width=True)

if "payload" not in df.columns:
    st.error("Missing required column: **payload**")
    st.stop()

with st.sidebar:
    st.header("QR settings")

    st.caption(
        "These settings control how the QR code is generated:\n"
        "- **Box size**: overall QR image size (bigger = easier to scan / print).\n"
        "- **Border**: white margin around the QR (recommended ≥ 4).\n"
        "- **Error correction**: allows scanning even if the code is partially damaged/obscured "
        "(higher = more robust but slightly denser QR)."
    )

    box_size = st.slider("Box size", 4, 20, 10)
    border = st.slider("Border", 1, 10, 4)
    err_level = st.selectbox("Error correction", ["M (15%)", "L (7%)", "Q (25%)", "H (30%)"], index=0)

    st.header("Output")
    output_mode = st.radio("Output type", ["Word (.docx)", "ZIP (PNGs + index.csv)"], index=0)

skip_blank = st.checkbox("Skip blank payload rows", value=True)

if not st.button("Generate", type="primary"):
    st.stop()

rows = []
qr_png_by_id = {}
index_rows = []

with st.spinner("Generating QR codes..."):
    for i, row in df.iterrows():
        payload = "" if pd.isna(row.get("payload")) else str(row.get("payload")).strip()
        if skip_blank and not payload:
            continue

        rid = safe_filename(f"row_{i+1}")
        try:
            png = make_qr_png_bytes(payload, box_size, border, err_level)
            rows.append((rid, payload))
            qr_png_by_id[rid] = png
            index_rows.append({"row_index": i, "id": rid, "payload": payload, "status": "OK"})
        except Exception as e:
            index_rows.append({"row_index": i, "id": rid, "payload": payload, "status": f"ERROR: {e}"})

ok = sum(1 for r in index_rows if r["status"] == "OK")
err = sum(1 for r in index_rows if str(r["status"]).startswith("ERROR"))
st.caption(f"Generated OK: {ok} | Errors: {err}")

if ok == 0:
    st.warning("No QR codes were generated. Check that the 'payload' column has values.")
    st.stop()

if output_mode == "Word (.docx)":
    docx_bytes = build_word_doc(rows, qr_png_by_id, image_width_inches=1.3)
    st.download_button(
        "Download Word (.docx)",
        data=docx_bytes,
        file_name="qr_codes.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
else:
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for (rid, payload) in rows:
            zf.writestr(f"qrs/{rid}.png", qr_png_by_id[rid])
        index_df = pd.DataFrame(index_rows)
        zf.writestr("index.csv", index_df.to_csv(index=False).encode("utf-8"))
    zip_buf.seek(0)

    st.download_button(
        "Download ZIP",
        data=zip_buf,
        file_name="qr_codes.zip",
        mime="application/zip",
    )
