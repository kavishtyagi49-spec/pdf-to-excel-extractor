"""PDF -> Excel extractor: tables first, text-line fallback, auto category, summary sheet."""
import re, glob, os
import pdfplumber, pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment

CATS = {
    "Shopping": ["amazon", "walmart", "apple.com", "flipkart", "target"],
    "Food & Dining": ["starbucks", "mcdonald", "restaurant", "cafe", "zomato", "swiggy"],
    "Transport": ["uber", "ola", "lyft", "metro"],
    "Fuel": ["shell", "bp ", "indian oil", "petrol"],
    "Entertainment": ["netflix", "spotify", "cinema", "prime"],
    "Travel": ["hilton", "hotel", "airline", "irctc", "makemytrip"],
    "Payment": ["payment received", "thank you"],
}
DATE = r"(\d{1,2}[ /-][A-Za-z]{3}[ /-]\d{4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})"
LINE = re.compile(rf"^{DATE}\s+(.+?)\s+(\(?-?[$₹]?\s?[\d,]+\.\d{{2}}\)?)$")

def category(desc):
    d = desc.lower()
    return next((c for c, keys in CATS.items() if any(k in d for k in keys)), "Other")

def amount(x):
    s = str(x).strip()
    neg = s.startswith("(") or "-" in s
    s = re.sub(r"[^\d.]", "", s)
    return (-float(s) if neg else float(s)) if s else None

def ocr_text(src):
    """Scanned PDF -> text using OCR (needs tesseract + poppler installed)."""
    import pytesseract
    from pdf2image import convert_from_path, convert_from_bytes
    pages = convert_from_bytes(src.read()) if hasattr(src, "read") else convert_from_path(src)
    if hasattr(src, "seek"): src.seek(0)
    return [pytesseract.image_to_string(remove_lines(im), config="--psm 6") for im in pages]

def remove_lines(im):
    """Table borders confuse OCR: erase long horizontal/vertical lines first."""
    import cv2, numpy as np
    g = np.array(im.convert("L"))
    bw = cv2.threshold(g, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    lines = np.zeros_like(bw)
    for k in (cv2.getStructuringElement(cv2.MORPH_RECT, (60, 1)), cv2.getStructuringElement(cv2.MORPH_RECT, (1, 40))):
        lines |= cv2.morphologyEx(bw, cv2.MORPH_OPEN, k)
    g[cv2.dilate(lines, np.ones((3, 3), np.uint8)) > 0] = 255
    from PIL import Image
    return Image.fromarray(g)

def metadata(text):
    """Statement date, cardholder, card number (last 4) from the header text."""
    def g(p):
        m = re.search(p, text, re.I); return m.group(1).strip() if m else ""
    last4 = g(r"card\s*(?:number|no\.?)\s*:?\s*[\*xX\d\s-]*?(\d{4})\b")
    return {"Statement Date": g(r"statement\s*date\s*:?\s*([0-9A-Za-z /-]+?)(?:\n|$)"),
            "Cardholder": g(r"card\s*holder\s*name\s*:?\s*([A-Za-z .]+)"),
            "Card Last4": last4,
            "Card Type": next((t for t in ["Visa", "Mastercard", "Amex", "RuPay"] if t.lower() in text.lower()), "")}

def rows_from_text(text):
    out = []
    for line in text.splitlines():
        m = LINE.match(line.strip())
        if m: out.append((m[1], m[2], amount(m[3])))
    return out

def rows_from_page(page):
    out = []
    for table in page.extract_tables():              # 1) real tables
        for r in table:
            cells = [(c or "").strip() for c in r]
            if len(cells) >= 3 and re.fullmatch(DATE, cells[0]) and amount(cells[-1]) is not None:
                out.append((cells[0], cells[1], amount(cells[-1])))
    if not out:                                       # 2) plain text lines
        for line in (page.extract_text() or "").splitlines():
            m = LINE.match(line.strip())
            if m:
                out.append((m[1], m[2], amount(m[3])))
    return out

def extract_pdf(src, name=None, use_ocr=True):
    rows, texts, method = [], [], "Table/Text"
    with pdfplumber.open(src) as pdf:
        for p in pdf.pages:
            rows += rows_from_page(p)
            texts.append(p.extract_text() or "")
    if hasattr(src, "seek"): src.seek(0)
    if not rows and use_ocr and not "".join(texts).strip():      # scanned PDF -> OCR
        try:
            texts = ocr_text(src); method = "OCR"
            for t in texts: rows += rows_from_text(t)
        except Exception as e:
            print("OCR failed:", e)
    df = pd.DataFrame(rows, columns=["Date", "Description", "Amount"])
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce", dayfirst=True)
    df["Category"] = df["Description"].map(category)
    for k, v in metadata("\n".join(texts)).items(): df[k] = v or ""
    df["Source File"] = name or os.path.basename(str(src))
    df["Method"] = method
    df["Check"] = df.apply(lambda r: "Review" if pd.isna(r["Date"]) or pd.isna(r["Amount"]) else "OK", axis=1)
    return df[["Date", "Description", "Category", "Amount", "Cardholder", "Card Type", "Card Last4",
               "Statement Date", "Source File", "Method", "Check"]]

def build_excel(df, path):
    spend = df[df["Amount"] < 0]
    summary = spend.groupby("Category")["Amount"].agg(["count", "sum"]).reset_index()
    summary.columns = ["Category", "Transactions", "Total Spent"]
    summary["Total Spent"] = summary["Total Spent"].abs()
    summary = summary.sort_values("Total Spent", ascending=False)
    files = df.groupby("Source File").agg(Transactions=("Amount", "count"), Net=("Amount", "sum"),
                                          Method=("Method", "first"), NeedsReview=("Check", lambda c: (c != "OK").sum())).reset_index()
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="DD-MMM-YYYY") as xw:
        df.to_excel(xw, sheet_name="Transactions", index=False)
        summary.to_excel(xw, sheet_name="Summary", index=False)
        files.to_excel(xw, sheet_name="Files Report", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1E6B3A")
                c.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(40, max(len(str(c.value or "")) for c in col) + 3)
        for cell in xw.book["Transactions"]["D"][1:]:
            cell.number_format = '#,##0.00;[Red]-#,##0.00'
        ws = xw.book["Summary"]
        ch = BarChart(); ch.title = "Spending by Category"; ch.height, ch.width = 8, 16
        ch.add_data(Reference(ws, min_col=3, min_row=1, max_row=len(summary) + 1), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(summary) + 1)); ch.legend = None
        ws.add_chart(ch, "F2")
    return summary

def batch(folder, out="output.xlsx"):
    frames, failed = [], []
    for f in sorted(glob.glob(os.path.join(folder, "*.pdf"))):
        try:
            d = extract_pdf(f)
            (frames if len(d) else failed).append(d if len(d) else f)
        except Exception:
            failed.append(f)
    df = pd.concat(frames, ignore_index=True)
    build_excel(df, out)
    return df, failed

if __name__ == "__main__":
    import sys
    df, failed = batch(sys.argv[1] if len(sys.argv) > 1 else "pdfs")
    print(f"{len(df)} transactions saved to output.xlsx | failed files: {failed or 'none'}")
