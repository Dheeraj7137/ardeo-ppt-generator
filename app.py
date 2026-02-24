import tempfile
from pathlib import Path
import streamlit as st

from generator import build_ppt

st.set_page_config(page_title="ARDEO PPT Generator", layout="wide")

st.title("ARDEO by KEUS — PPT Generator")
st.caption("Upload Layout+Legend PDF and Quote PDF. Generate a premium room-wise ARDEO presentation.")

col1, col2 = st.columns(2)
with col1:
    layout_file = st.file_uploader("Upload Layout + Legend PDF", type=["pdf"])
with col2:
    quote_file = st.file_uploader("Upload Quote PDF", type=["pdf"])

dpi = st.slider("PDF render DPI (higher = sharper, larger file)", 120, 320, 200, 10)

plan_pages_str = st.text_input("Layout PDF pages to include (comma-separated)", value="1,2")
out_name = st.text_input("Output filename", value="ARDEO_Presentation.pptx")

def parse_pages(s: str):
    pages = []
    for p in s.split(","):
        p = p.strip()
        if p.isdigit():
            pages.append(int(p))
    if not pages:
        pages = [1, 2]
    # de-dup keep order
    seen = set()
    out = []
    for p in pages:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return tuple(out)

if st.button("Generate PPT", type="primary", disabled=not(layout_file and quote_file)):
    with st.spinner("Generating…"):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            layout_path = tmp / "layout.pdf"
            quote_path = tmp / "quote.pdf"

            layout_path.write_bytes(layout_file.getbuffer())
            quote_path.write_bytes(quote_file.getbuffer())

            out_path = tmp / (out_name if out_name.lower().endswith(".pptx") else f"{out_name}.pptx")

            pptx_path = build_ppt(
                layout_pdf=str(layout_path),
                quote_pdf=str(quote_path),
                out_pptx=str(out_path),
                dpi=int(dpi),
                plan_pages=parse_pages(plan_pages_str),
            )

            data = Path(pptx_path).read_bytes()
            st.success("PPT generated ✅")
            st.download_button(
                "Download PPTX",
                data=data,
                file_name=Path(pptx_path).name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )