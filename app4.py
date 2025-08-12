import pandas as pd
import glob
from fpdf import FPDF
from pathlib import Path


filepath= glob.glob("*.xlsx")
print(filepath)
for file in filepath:
    df=pd.read_excel(file)

    pdf=FPDF(orientation="P", unit='mm', format='A4')
    pdf.add_page()
    filename= Path(file).stem
    invoice_no, date= filename.split("-")

    pdf.set_font('Times', 'B', 16)
    pdf.cell(w=50,h=8,txt=f"Invoice Number.{invoice_no}", ln=1)
    pdf.set_font('Times', 'B', 16)
    pdf.cell(w=50, h=8, txt=f"Date: {date}",ln=1)
    col = list(df.columns)
    col = [item.replace('_', " ").title() for item in col]
    pdf.set_font('Times', 'B', 10)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(w=30, h=8, txt=col[0], border=1)
    pdf.cell(w=70, h=8, txt=col[1], border=1)
    pdf.cell(w=30, h=8, txt=col[2], border=1)
    pdf.cell(w=70, h=8, txt=col[3], border=1)
    pdf.cell(w=30, h=8, txt=col[4], border=1, ln=1)
    df = pd.read_excel(file)
    for index, row in df.iterrows():
        pdf.set_font('Times', 'B', 10)
        pdf.set_text_color(80, 80, 80)
        pdf.cell(w=30, h=8, txt=str(row["product_id"]), border=1)
        pdf.cell(w=70, h=8, txt=str(row["product_name"]),border=1)
        pdf.cell(w=30, h=8, txt=str(row["amount_purchased"]),border=1)
        pdf.cell(w=70, h=8, txt=str(row["price_per_unit"]),border=1)
        pdf.cell(w=30, h=8, txt=str(row["total_price"]),border=1,ln=1)






    pdf.output(f"pdfs/{filename}.pdf")

