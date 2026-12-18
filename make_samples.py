from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from reportlab.pdfgen import canvas
D=[("01 May 2024","Amazon","-89.99"),("02 May 2024","Starbucks","-5.45"),("03 May 2024","Uber","-18.75"),
("04 May 2024","Shell Oil","-60.00"),("05 May 2024","Netflix","-15.49"),("06 May 2024","Walmart","-120.30"),
("08 May 2024","McDonald's","-8.90"),("09 May 2024","Hilton Hotel","-230.00"),("10 May 2024","Payment Received","1,000.00")]
# 1) table-style PDF
doc=SimpleDocTemplate("pdfs/statement_table.pdf",pagesize=letter); st=getSampleStyleSheet()
t=Table([["Date","Description","Amount"]]+[list(r) for r in D])
t.setStyle(TableStyle([("GRID",(0,0),(-1,-1),.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.lightgrey)]))
hdr=[Paragraph(x,st["Normal"]) for x in ["Statement Date: 15 May 2024","Card Number: **** **** **** 1234","Cardholder Name: John Doe","Visa Credit Card"]]
doc.build([Paragraph("CREDIT CARD STATEMENT",st["Title"])]+hdr+[Spacer(1,12),t])
# 2) plain-text-style PDF (no grid)
c=canvas.Canvas("pdfs/statement_text.pdf",pagesize=letter); y=740; c.drawString(72,y+20,"ACCOUNT STATEMENT")
for d,desc,a in [("12/05/2024","Zomato","-14.20"),("13/05/2024","Spotify","-9.99"),("14/05/2024","Ola","-11.30"),("15/05/2024","Flipkart","-45.00")]:
    c.drawString(72,y,f"{d}   {desc}   {a}"); y-=18
c.save()

# 3) scanned PDF: render a statement to an image, then save as image-only PDF
from pdf2image import convert_from_path
convert_from_path("pdfs/statement_table.pdf", dpi=200)[0].convert("L").save("pdfs/statement_scanned.pdf", resolution=200)
