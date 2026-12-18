import glob, os, shutil
from io import BytesIO
import streamlit as st, pandas as pd, altair as alt
from extractor import extract_pdf, build_excel

st.set_page_config(page_title="PDF to Excel Extractor", page_icon="📊", layout="wide")

st.markdown("""<style>
#MainMenu, footer, header[data-testid="stHeader"]{visibility:hidden;height:0}
.stApp{background:#fbfdfb;color:#1b2a21}
.block-container{padding-top:1.6rem;max-width:1120px}
.hero{background:linear-gradient(120deg,#0f5132,#1e6b3a 55%,#2e8b57);border-radius:18px;padding:36px 40px;color:#fff;margin-bottom:20px}
.hero h1{font-size:2.3rem;margin:0 0 8px;color:#fff;letter-spacing:-.01em}
.hero p{font-size:1.05rem;opacity:.93;margin:0 0 16px;max-width:660px;color:#fff}
.chip{display:inline-block;background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.32);padding:5px 14px;border-radius:999px;margin:0 8px 6px 0;font-size:.88rem;color:#fff}
.steps{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:20px}
.step{background:#f1f7f3;border:1px solid #d8e6dc;border-radius:14px;padding:16px 18px;color:#1b2a21}
.step b{display:block;color:#0f5132;margin-bottom:3px}
.step span{color:#52645a;font-size:.93rem}
.kpi{background:#fff;border:1px solid #d8e6dc;border-radius:14px;padding:16px 18px;box-shadow:0 1px 3px rgba(15,81,50,.07)}
.kpi span{color:#52645a;font-size:.86rem}
.kpi b{display:block;font-size:1.75rem;color:#0f5132;line-height:1.25}
.kpi.warn b{color:#b45309}
div.stDownloadButton button{background:#1e6b3a;color:#fff;border:0;padding:.7rem 1.6rem;border-radius:10px;font-weight:600}
div.stDownloadButton button:hover{background:#0f5132;color:#fff}
@media(max-width:700px){.steps{grid-template-columns:1fr}.hero{padding:26px 22px}}
</style>""", unsafe_allow_html=True)

st.markdown("""<div class="hero">
<h1>PDF to Excel Extractor</h1>
<p>Upload bank and credit card statement PDFs. Tables, scanned pages, and categories are automatically extracted into a clean Excel workbook—no manual entry required.</p>
<span class="chip">Table extraction</span><span class="chip">Scanned PDF (OCR)</span>
<span class="chip">Auto category</span><span class="chip">Excel + Summary chart</span></div>
<div class="steps">
<div class="step"><b>1. Upload</b><span>Select one or more PDF files at once.</span></div>
<div class="step"><b>2. Check</b><span>Inspect extracted data, categories, and rows needing review.</span></div>
<div class="step"><b>3. Download</b><span>Get a 3-sheet Excel workbook in one click.</span></div></div>""", unsafe_allow_html=True)

ocr_ok = bool(shutil.which("tesseract") and shutil.which("pdftoppm"))
left, right = st.columns([3, 1])
uploaded = left.file_uploader("Upload PDF files here", type="pdf", accept_multiple_files=True, label_visibility="collapsed")
use_sample = right.button("Try sample PDFs", use_container_width=True)
if use_sample:
    st.session_state["sample"] = True
if uploaded:
    st.session_state["sample"] = False

sources = [(f, f.name) for f in uploaded]
if not sources and st.session_state.get("sample"):
    here = os.path.dirname(os.path.abspath(__file__))
    for p in sorted(glob.glob(os.path.join(here, "pdfs", "*.pdf"))):
        if "scanned" in p and not ocr_ok:
            continue
        sources.append((p, os.path.basename(p)))
    st.caption("Using sample PDFs.")

if sources:
    frames, bad = [], []
    with st.spinner("Reading PDFs..."):
        for src, name in sources:
            d = extract_pdf(src, name)
            (frames if len(d) else bad).append(d if len(d) else name)
    if bad:
        st.warning("Could not read these PDFs: " + ", ".join(bad) + (" (Tesseract + Poppler are required for scanned PDFs)" if not ocr_ok else ""))
    if frames:
        df = pd.concat(frames, ignore_index=True)
        review = df[df["Check"] != "OK"]
        spend = df[df["Amount"] < 0].assign(Spent=lambda x: x["Amount"].abs())
        k = [("PDFs processed", f"{len(frames)}", ""), ("Transactions", f"{len(df)}", ""),
             ("Total spent", f"{spend['Spent'].sum():,.2f}", ""), ("Needs review", f"{len(review)}", "warn" if len(review) else "")]
        for col, (lab, val, cls) in zip(st.columns(4), k):
            col.markdown(f'<div class="kpi {cls}"><span>{lab}</span><b>{val}</b></div>', unsafe_allow_html=True)
        st.write("")
        t1, t2, t3, t4 = st.tabs(["Transactions", "Spending chart", "Files report", "Review"])
        with t1:
            st.dataframe(df.drop(columns=["Check"]), use_container_width=True, hide_index=True, height=380,
                         column_config={"Date": st.column_config.DateColumn(format="DD MMM YYYY"),
                                        "Amount": st.column_config.NumberColumn(format="%.2f")})
        with t2:
            by = spend.groupby("Category", as_index=False)["Spent"].sum().sort_values("Spent", ascending=False)
            if len(by):
                st.altair_chart(alt.Chart(by).mark_bar(color="#1e6b3a", cornerRadiusEnd=5).encode(
                    x=alt.X("Spent:Q", title="Spent"), y=alt.Y("Category:N", sort="-x", title=None),
                    tooltip=["Category", alt.Tooltip("Spent:Q", format=",.2f")]).properties(height=max(200, 46 * len(by))),
                    use_container_width=True)
            else:
                st.info("No expense rows found.")
        with t3:
            rep = df.groupby("Source File").agg(Transactions=("Amount", "count"), Method=("Method", "first"),
                                                NeedsReview=("Check", lambda c: int((c != "OK").sum()))).reset_index()
            st.dataframe(rep, use_container_width=True, hide_index=True)
        with t4:
            if len(review):
                st.dataframe(review, use_container_width=True, hide_index=True)
            else:
                st.success("All rows look good—nothing needs review.")
        buf = BytesIO(); build_excel(df, buf)
        st.write("")
        st.download_button("Download Excel", buf.getvalue(), "extracted_data.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Upload PDFs above, or click **Try sample PDFs** to view a demo.")
