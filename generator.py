import re, math
from pathlib import Path
from io import BytesIO

import pdfplumber
import fitz  # PyMuPDF
from PIL import Image

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

MODEL_PAT = re.compile(r"\b[A-Z]{2,}[A-Z0-9\-]*\d+[A-Z0-9/]*\b")

BAD_WORDS = (
    "Finish","Diffuser","Driver","Accessories","Length","DIM","IP Rating",
    "Programmable","Connector","Track)","Set in"
)
EXCLUDE_TOKENS = (
    "Profile","connector","Bracket","Black","Trimless","Wall","Thin",
    "Bendable","Straight","Lumen","SL.","Description","No Image"
)

# Brand colors (quiet luxury)
BG     = RGBColor(8, 8, 8)
FG     = RGBColor(245, 245, 245)
MUTED  = RGBColor(165, 165, 165)
ACCENT = RGBColor(212, 175, 55)
CARD   = RGBColor(22, 22, 22)
STROKE = RGBColor(60, 60, 60)

def extract_text_pages(pdf_path: Path, max_pages=None):
    pages_text = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for i, page in enumerate(pdf.pages):
            if max_pages is not None and i >= max_pages:
                break
            try:
                txt = page.extract_text() or ""
            except Exception:
                txt = ""
            pages_text.append(txt)
    return pages_text

def guess_rooms_from_lines(lines):
    candidates = []
    for i, ln in enumerate(lines):
        if len(ln) <= 40 and not re.search(r"\d", ln) and "/" not in ln and "," not in ln:
            if any(bw in ln for bw in BAD_WORDS):
                continue
            look = " ".join(lines[i+1:i+8])
            if MODEL_PAT.search(look):
                candidates.append(ln)

    # de-dup preserve order
    seen, ordered = set(), []
    for c in candidates:
        if c in seen:
            continue
        seen.add(c)
        ordered.append(c)

    rooms = [r for r in ordered if not any(tok in r for tok in EXCLUDE_TOKENS) and not r.endswith("-")]
    return rooms

def parse_room_items(lines, start_i, end_i):
    seg = lines[start_i:end_i]
    items = []
    desc_buf = []
    for ln in seg:
        if MODEL_PAT.search(ln):
            model = MODEL_PAT.search(ln).group(0)

            qty = None
            parts = ln.split()
            try:
                mi = parts.index(model)
            except ValueError:
                mi = None
            if mi is not None:
                for j in range(mi+1, min(mi+6, len(parts))):
                    if parts[j].isdigit():
                        qty = int(parts[j])
                        break
            if qty is None:
                m = re.search(r"\b(\d+)\b", ln)
                if m:
                    qty = int(m.group(1))

            desc = " ".join(desc_buf).strip()
            desc_buf = []
            name = desc.split(",")[0].strip() if desc else model

            watt = ""
            m = re.search(r"(\d+(\.\d+)?)\s*W", desc, re.IGNORECASE)
            if m:
                watt = m.group(1) + "W"

            cct = ""
            m = re.search(r"CCT[: ]\s*(\d{4})K", desc, re.IGNORECASE)
            if m:
                cct = m.group(1) + "K"
            else:
                m = re.search(r"\b(\d{4})K\b", desc)
                if m:
                    cct = m.group(1) + "K"

            beam = ""
            m = re.search(r"(\d+\s*-\s*\d+)\s*Deg", desc, re.IGNORECASE)
            if m:
                beam = m.group(1).replace(" ", "") + "°"
            else:
                m = re.search(r"(\d+)\s*Deg", desc, re.IGNORECASE)
                if m:
                    beam = m.group(1) + "°"

            items.append({"name": name, "model": model, "qty": qty or "", "watt": watt, "cct": cct, "beam": beam})
        else:
            if ln not in ("SL. Product Product Offered Total","Description Qty ListPrice Discount","No Image Model Price Amount"):
                desc_buf.append(ln)
    return items

def parse_quote_rooms(quote_pdf: Path):
    pages = extract_text_pages(quote_pdf)
    full = "\n".join(pages)
    lines = [ln.strip() for ln in full.splitlines() if ln.strip()]

    rooms = guess_rooms_from_lines(lines)
    room_positions = [(i, ln) for i, ln in enumerate(lines) if ln in rooms]

    room_data = {}
    for idx, (pos, room) in enumerate(room_positions):
        end = room_positions[idx+1][0] if idx+1 < len(room_positions) else len(lines)
        room_data[room] = parse_room_items(lines, pos+1, end)
    return rooms, room_data

def render_pdf_pages_to_images(pdf_path: Path, pages=(1,2), dpi=200):
    # PyMuPDF: no poppler dependency (works on Streamlit Cloud)
    doc = fitz.open(str(pdf_path))
    images = []
    zoom = dpi / 72.0  # 72dpi base
    mat = fitz.Matrix(zoom, zoom)
    for p in pages:
        page_index = max(0, p-1)
        if page_index >= len(doc):
            continue
        pix = doc[page_index].get_pixmap(matrix=mat, alpha=False)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        images.append(img)
    doc.close()
    return images

# ---------- PPT helpers ----------
def set_bg(slide, prs, rgb=BG):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb
    bg.line.fill.background()
    slide.shapes._spTree.remove(bg._element)
    slide.shapes._spTree.insert(2, bg._element)

def add_header(slide, title, subtitle=None):
    tb = slide.shapes.add_textbox(Inches(0.9), Inches(0.7), Inches(11.8), Inches(1.0))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = FG
    if subtitle:
        p2 = tf.add_paragraph()
        p2.text = subtitle
        p2.font.size = Pt(14)
        p2.font.color.rgb = MUTED

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(1.85), Inches(11.8), Inches(0.03))
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT
    line.line.fill.background()

def add_footer(slide, left="ARDEO by KEUS", right="Auto-generated from Legend + Quote"):
    y = Inches(7.08)
    tb = slide.shapes.add_textbox(Inches(0.9), y, Inches(6), Inches(0.3))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = left
    p.font.size = Pt(10)
    p.font.color.rgb = MUTED

    tb2 = slide.shapes.add_textbox(Inches(7.0), y, Inches(5.7), Inches(0.3))
    tf2 = tb2.text_frame
    tf2.clear()
    p2 = tf2.paragraphs[0]
    p2.text = right
    p2.font.size = Pt(10)
    p2.font.color.rgb = MUTED
    p2.alignment = PP_ALIGN.RIGHT

def add_plan_slide(prs, title, pil_image, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, prs)
    add_header(slide, title, subtitle)

    bio = BytesIO()
    pil_image.save(bio, format="PNG")
    bio.seek(0)
    slide.shapes.add_picture(bio, Inches(0.9), Inches(2.15), width=Inches(11.8), height=Inches(4.75))

    add_footer(slide, right="Plan extracted from layout PDF")

def add_room_slide(prs, room, items, part=1, total_parts=1):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, prs)

    subtitle = "Room-wise fixture schedule and technical parameters"
    if total_parts > 1:
        subtitle += f"  •  Part {part} of {total_parts}"
    add_header(slide, room, subtitle)

    per_slide = 8
    x0, y0 = Inches(0.9), Inches(2.15)
    col_w = Inches(5.75)
    row_h = Inches(1.18)
    gap_y = Inches(0.22)
    gap_x = Inches(0.3)

    for idx, it in enumerate(items[:per_slide]):
        r = idx // 2
        c = idx % 2
        x = x0 + c * (col_w + gap_x)
        y = y0 + r * (row_h + gap_y)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, col_w, row_h)
        card.fill.solid()
        card.fill.fore_color.rgb = CARD
        card.line.color.rgb = STROKE
        card.line.width = Pt(1)

        tb = slide.shapes.add_textbox(x + Inches(0.25), y + Inches(0.18), col_w - Inches(0.5), row_h - Inches(0.28))
        tf = tb.text_frame
        tf.clear()

        p = tf.paragraphs[0]
        p.text = (it.get("name") or it.get("model") or "").strip()
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = ACCENT

        meta = []
        if it.get("qty","") != "":
            meta.append(f"Qty {it['qty']}")
        if it.get("watt",""):
            meta.append(it["watt"])
        if it.get("cct",""):
            meta.append(it["cct"])
        if it.get("beam",""):
            meta.append(it["beam"])
        meta_text = "  •  ".join(meta) if meta else "—"

        p2 = tf.add_paragraph()
        p2.text = meta_text
        p2.font.size = Pt(12)
        p2.font.color.rgb = FG

        p3 = tf.add_paragraph()
        p3.text = it.get("model","")
        p3.font.size = Pt(10)
        p3.font.color.rgb = MUTED

    add_footer(slide, right="Data parsed from quote PDF")

def build_ppt(layout_pdf: str, quote_pdf: str, out_pptx: str, dpi: int = 200, plan_pages=(1, 2)):
    layout_pdf = Path(layout_pdf)
    quote_pdf = Path(quote_pdf)
    out_pptx = Path(out_pptx)

    rooms, room_data = parse_quote_rooms(quote_pdf)

    plan_imgs = render_pdf_pages_to_images(layout_pdf, pages=plan_pages, dpi=dpi)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, prs)
    add_header(slide, "ARDEO", "Lighting Design Presentation • Generated pack")
    add_footer(slide, right="Streamlit Cloud")

    # Plan slides (first two selected pages)
    if len(plan_imgs) >= 1:
        add_plan_slide(prs, "Lighting Layout", plan_imgs[0], "Plan sheet extracted from layout PDF")
    if len(plan_imgs) >= 2:
        add_plan_slide(prs, "Legend & Fixture Key", plan_imgs[1], "Legend sheet extracted from layout PDF")

    # Room slides
    for room in rooms:
        items = room_data.get(room, [])
        if not items:
            continue
        per = 8
        total_parts = math.ceil(len(items) / per)
        for part in range(total_parts):
            chunk = items[part*per:(part+1)*per]
            add_room_slide(prs, room, chunk, part+1, total_parts)

    prs.save(out_pptx)
    return str(out_pptx)
