import pandas as pd
import glob, openpyxl  # this module is mostly used for pattern matching searches
from fpdf import FPDF
from pathlib import Path


filepaths = glob.glob("invoices/*.xlsx")


for filepath in filepaths:
    df = pd.read_excel(filepath, sheet_name="Sheet 1")
    pdf = FPDF(orientation="P", unit="mm", format="A4")   # P for Portrait
    pdf.add_page()
    filename = Path(filepath).stem
    invoice_nr = filename.split("-")[0]
    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=8, txt=f"Invoice nr.{invoice_nr}", ln=True)


    # Table Header
    pdf.set_font(family="Times", size=12, style="B")
    for col in df.columns:
        pdf.cell(w=40, h=8, txt=str(col), border=1)
    pdf.ln()  # move to next line

    # Table Rows
    pdf.set_font(family="Times", size=12)
    for _, row in df.iterrows():
        for value in row:
            pdf.cell(w=40, h=8, txt=str(value), border=1)
        pdf.ln()

    pdf.output(f"PDFs/{filename}.pdf")