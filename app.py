import csv
import io
import re
from decimal import Decimal, InvalidOperation
import streamlit as st

st.set_page_config(
    page_title="Excel Table Schema & OCR Reconciliation Auditor (2026)",
    page_icon="📊",
    layout="wide",
)

st.title("Excel Table Schema & OCR Reconciliation Auditor (2026)")
st.markdown(
    "Open-source interactive utility for auditing `.csv` tables extracted from photographed receipts, "
    "packing slips, and borderless PDFs via layout-aware tools like "
    "[Image to Excel](https://imagetoexcel.io) before Excel `SUM` / `XLOOKUP` or ERP import."
)

SAMPLE_CSV = """item_sku,description,qty,unit_price,line_total
SKU-1042,Industrial Thermal Label Roll 4x6,10,24.50,245.00
EU-4410,Precision Stepper Motor NEMA 17,8,"34,75","278,00"
UK-7725,Barcode Scanner USB-C 2D Imager,2,115.00,230.00
"""

EU_RE = re.compile(r"^-?\d{1,3}(?:\.\d{3})*,\d{2}$")

def parse_dec(raw: str) -> Decimal:
    s = raw.strip().replace("\u00a0", "").replace(" ", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = re.sub(r"^(?:USD|EUR|GBP|CAD|[$€£¥])", "", s, flags=re.I)
    if EU_RE.match(s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    v = Decimal(s)
    return -v if neg and v > 0 else v

with st.expander("Interactive CSV Column-Drift & Cross-Foot Checker", expanded=True):
    csv_text = st.text_area("Paste extracted CSV (columns: qty, unit_price, line_total):", SAMPLE_CSV, height=140)
    rows = list(csv.reader(io.StringIO(csv_text.strip())))
    if len(rows) >= 2:
        hdr = [h.strip().lower() for h in rows[0]]
        if all(k in hdr for k in ("qty", "unit_price", "line_total")):
            qi, ui, ti = hdr.index("qty"), hdr.index("unit_price"), hdr.index("line_total")
            issues, total = [], Decimal("0.00")
            for idx, r in enumerate(rows[1:], start=2):
                if len(r) != len(hdr):
                    issues.append(f"Row {idx}: column arity mismatch ({len(r)} vs {len(hdr)})")
                    continue
                try:
                    q, u, t = parse_dec(r[qi]), parse_dec(r[ui]), parse_dec(r[ti])
                    if abs((q * u).quantize(Decimal("0.01")) - t) > Decimal("0.01"):
                        issues.append(f"Row {idx}: qty*unit={q*u} != line_total={t}")
                    total += t
                except InvalidOperation:
                    issues.append(f"Row {idx}: text-coerced numeric cell detected -> {r}")
            if issues:
                st.error("Issues found: " + " | ".join(issues))
            else:
                st.success(f"PASS: {len(rows)-1} rows verified cleanly. Sum = {total}")

st.divider()
try:
    with open("README.md", encoding="utf-8") as f:
        md = f.read()
    # Strip YAML frontmatter if present
    if md.startswith("---"):
        parts = md.split("---", 2)
        if len(parts) == 3:
            md = parts[2]
    st.markdown(md)
except Exception:
    st.markdown("Full engineering playbook maintained by [Image to Excel](https://imagetoexcel.io).")
