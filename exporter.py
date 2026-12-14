import os
import tempfile
from copy import deepcopy
from io import BytesIO
import pandas as pd
from docx import Document
from fpdf import FPDF

TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "template.docx")
PURPLE_RGB = (137, 43, 136)


def _set_para_text(p, new_text):
    runs = p.runs
    if not runs:
        p.text = new_text
        return
    target = next((r for r in runs if r.text.strip()), runs[0])
    target.text = new_text
    for r in runs:
        if r is not target:
            r.text = ""


def _clean_refunds(refunds_df):
    r = refunds_df.copy()
    r["Order ID"] = r["Order ID"].fillna("").astype(str).str.strip()
    r["Refund Issued (£)"] = pd.to_numeric(r["Refund Issued (£)"], errors="coerce").fillna(0.0)
    return r[r["Order ID"] != ""]


def build_docx(vendor, date_range, payout_date, df, refunds_df, cancelled):
    doc = Document(TEMPLATE_PATH)

    # 1. Header Vendor & Date + Footer Pay-out Date
    _set_para_text(doc.paragraphs[0], vendor)
    _set_para_text(doc.paragraphs[1], date_range)
    _set_para_text(doc.paragraphs[15], f"Pay-out Date: {payout_date}")

    # 2. Order Summary Table (Table 0)
    df_clean = df.reset_index(drop=True)
    t0 = doc.tables[0]
    sample_tr = deepcopy(t0.rows[1]._tr)
    total_tr = t0.rows[-1]._tr
    for row in list(t0.rows)[1:-1]:
        t0._tbl.remove(row._tr)

    for _, row in df_clean.iterrows():
        total_tr.addprevious(deepcopy(sample_tr))
        new_row = t0.rows[-2]
        vals = [
            row["Order ID"],
            row["Order Type"],
            f"£{row['Order Amount (£)']:.2f}",
            f"£{row['Gateway Fee (£)']:.2f}",
            f"£{row['Knockit Charges (£)']:.2f}",
            f"£{row['After Deduction (£)']:.2f}",
        ]
        for j, v in enumerate(vals):
            _set_para_text(new_row.cells[j].paragraphs[0], str(v))

    tot_str = (
        f"       £{df_clean['Order Amount (£)'].sum():.2f}\t"
        f"              £{df_clean['Gateway Fee (£)'].sum():.2f}\t"
        f"                 £{df_clean['Knockit Charges (£)'].sum():.2f}\t"
        f"      £{df_clean['After Deduction (£)'].sum():.2f}"
    )
    _set_para_text(t0.rows[-1].cells[2].paragraphs[0], tot_str)

    # 3. Refund Summary Table (Table 1)
    r_rows = _clean_refunds(refunds_df)
    refund_total = float(r_rows["Refund Issued (£)"].sum()) if len(r_rows) else 0.0
    t1 = doc.tables[1]
    r_sample = deepcopy(t1.rows[1]._tr)
    r_total_tr = t1.rows[-1]._tr
    for row in list(t1.rows)[1:-1]:
        t1._tbl.remove(row._tr)

    if len(r_rows) == 0:
        r_total_tr.addprevious(deepcopy(r_sample))
        _set_para_text(t1.rows[-2].cells[0].paragraphs[0], "-")
        _set_para_text(t1.rows[-2].cells[1].paragraphs[0], "-")
        _set_para_text(t1.rows[-1].cells[1].paragraphs[0], "-")
    else:
        for _, r in r_rows.iterrows():
            r_total_tr.addprevious(deepcopy(r_sample))
            nr = t1.rows[-2]
            _set_para_text(nr.cells[0].paragraphs[0], r["Order ID"])
            _set_para_text(nr.cells[1].paragraphs[0], f"£{r['Refund Issued (£)']:.2f}")
        _set_para_text(t1.rows[-1].cells[1].paragraphs[0], f"£{refund_total:.2f}")

    # 4. Final Settlement Summary (Table 3)
    total_after = round(float(df_clean["After Deduction (£)"].sum()), 2)
    final_amt = round(total_after - refund_total, 2)
    t3 = doc.tables[3]
    _set_para_text(t3.rows[1].cells[1].paragraphs[0], f"£{total_after:.2f}")
    _set_para_text(t3.rows[2].cells[1].paragraphs[0], f"-   £{refund_total:.2f}")
    _set_para_text(t3.rows[3].cells[1].paragraphs[0], f"£{final_amt:.2f}")

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_pdf(vendor, date_range, payout_date, df, refunds_df, cancelled):
    docx_bytes = build_docx(vendor, date_range, payout_date, df, refunds_df, cancelled)
    try:
        import pythoncom
        from docx2pdf import convert

        pythoncom.CoInitialize()
        with tempfile.TemporaryDirectory() as tmp:
            in_path = os.path.join(tmp, "report.docx")
            out_path = os.path.join(tmp, "report.pdf")
            with open(in_path, "wb") as f:
                f.write(docx_bytes)
            convert(in_path, out_path)
            with open(out_path, "rb") as f:
                return f.read()
    except Exception:
        pdf = FPDF()
        pdf.add_page()
        pdf.set_fill_color(*PURPLE_RGB)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 14)
        pdf.cell(0, 10, "THE LUNAR PARK - Weekly Vendor Payout Statement", new_x="LMARGIN", new_y="NEXT", fill=True)
        pdf.set_font("Helvetica", "", 10)
        pdf.cell(0, 7, f"Vendor: {vendor}   |   Date: {date_range}", new_x="LMARGIN", new_y="NEXT", fill=True)
        pdf.ln(5)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(0, 8, f"Completed Orders: {len(df)}  |  Final Settlement: £{df['After Deduction (£)'].sum():.2f}", new_x="LMARGIN", new_y="NEXT")
        pdf.cell(0, 7, f"Pay-out Date: {payout_date}", new_x="LMARGIN", new_y="NEXT")
        return bytes(pdf.output())