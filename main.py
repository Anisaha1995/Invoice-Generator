import pandas as pd
import glob
from fpdf import FPDF
from pathlib import Path

filepaths = glob.glob("invoices/*.xlsx")

for filepath in filepaths:
    pdf = FPDF(orientation="P",unit="mm",format="A4")
    pdf.add_page()

    filename = Path(filepath).stem
    invoice_nr,date = filename.split("-")

    pdf.set_font(family="Times",style="B",size=16)
    pdf.cell(w=50,h=8,txt=f"Invoice nr. {invoice_nr}",ln=1)
    pdf.set_font(family="Times",style="B",size=16)
    pdf.cell(w=50,h=8,txt=f"Date: {date}",ln=1)

    df = pd.read_excel(filepath, sheet_name="Sheet 1")
    #Table Header
    col = list(df.columns)
    pdf.set_font(family="Times",style="B", size=10)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(w=30, h=8, txt=col[0].replace("_"," ").title(), border=1)
    pdf.cell(w=60, h=8, txt=col[1].replace("_"," ").title(), border=1)
    pdf.cell(w=40, h=8, txt=col[2].replace("_"," ").title(), border=1)
    pdf.cell(w=30, h=8, txt=col[3].replace("_"," ").title(), border=1)
    pdf.cell(w=30, h=8, txt=col[4].replace("_"," ").title(), border=1, ln=1)

    #Inside Table Content
    for index, row in df.iterrows():
        pdf.set_font(family="Times", size=10)
        pdf.set_text_color(100,100,100)
        pdf.cell(w=30, h=8, txt= str(row["product_id"]),border= 1)
        pdf.cell(w=60, h=8, txt=str(row["product_name"]), border=1)
        pdf.cell(w=40, h=8, txt=str(row["amount_purchased"]), border=1)
        pdf.cell(w=30, h=8, txt=str(row["price_per_unit"]), border=1)
        pdf.cell(w=30, h=8, txt=str(row["total_price"]), border=1,ln=1)

    #Last Row
    total_sum = df["total_price"].sum()
    pdf.set_font(family="Times",style= "B", size=10)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(w=30, h=8, txt="", border=1)
    pdf.cell(w=60, h=8, txt="", border=1)
    pdf.cell(w=40, h=8, txt="", border=1)
    pdf.cell(w=30, h=8, txt="", border=1)
    pdf.cell(w=30, h=8, txt=str(total_sum), border=1, ln=1)

    # Last Part
    pdf.set_font(family="Times",style= "B", size=14)
    pdf.set_text_color(0, 50, 100)
    pdf.cell(w=30, h=8, txt=f"Total Price: {total_sum}",ln=1)
    pdf.cell(w=45, h=8, txt="Piyas Saha Company")
    pdf.image("logo.png",w=10)

    pdf.output(f"PDFs/{filename}.pdf")

