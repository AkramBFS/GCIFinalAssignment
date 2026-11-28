import os
import json
import base64
import warnings
warnings.filterwarnings("ignore")

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

V2_DIR = r"c:\Users\akram\Desktop\GCIfinalassignment\v2"
NB_PATH = os.path.join(V2_DIR, "Company_A_Churn_Analysis_v2.ipynb")
CHART_DIR = os.path.join(V2_DIR, "charts")
OUT_PPTX = os.path.join(V2_DIR, "Company_A_Churn_Proposal_v2.pptx")
os.makedirs(CHART_DIR, exist_ok=True)

# Ultra-minimalist palette: pure white canvas, dark blue headings, thin gray dividers, zero colored cards
FONT = "Arial"
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_NAVY = RGBColor(0x00, 0x20, 0x60)      # Dark blue headings (Sample 2 cue)
C_BLUE = RGBColor(0x2F, 0x55, 0x97)      # Subtle accent blue for top rule & arrows
C_TEXT = RGBColor(0x22, 0x22, 0x22)      # Crisp near-black body text
C_SUB = RGBColor(0x55, 0x55, 0x55)       # Subtitle / muted body
C_MUTED = RGBColor(0x76, 0x76, 0x76)     # Footnotes / page numbers
C_RED = RGBColor(0xC0, 0x00, 0x00)       # Minimal emphasis for key loss numbers
C_LINE = RGBColor(0xD9, 0xD9, 0xD9)      # Thin gray divider line
C_TBL_HDR = RGBColor(0xED, 0xF2, 0xF8)   # Very pale blue-gray table header
C_TBL_ALT = RGBColor(0xFA, 0xFB, 0xFD)   # Barely-there alternating row


def extract_notebook_outputs(nb_path):
    """Extract literal image/png outputs and the sample DataFrame table directly from the executed .ipynb."""
    with open(nb_path, "r", encoding="utf-8") as f:
        nb = json.load(f)

    plot_paths = []
    sample_df_rows = []

    for cell in nb["cells"]:
        if cell.get("cell_type") != "code":
            continue
        src = "".join(cell.get("source", []))
        for out in cell.get("outputs", []):
            data = out.get("data", {})
            if "image/png" in data:
                raw_b64 = data["image/png"]
                if isinstance(raw_b64, list):
                    raw_b64 = "".join(raw_b64)
                img_bytes = base64.b64decode(raw_b64)
                p_idx = len(plot_paths) + 1
                out_p = os.path.join(CHART_DIR, f"notebook_plot_{p_idx:02d}.png")
                with open(out_p, "wb") as wf:
                    wf.write(img_bytes)
                plot_paths.append(out_p)
            elif "text/plain" in data and "Customer_ID" in src and ".head()" in src:
                txt = "".join(data["text/plain"]) if isinstance(data["text/plain"], list) else data["text/plain"]
                lines = [ln.strip() for ln in txt.strip().splitlines() if ln.strip()]
                if len(lines) >= 2:
                    sample_df_rows = [ln.split() for ln in lines]

    if len(plot_paths) != 8:
        raise RuntimeError(f"Expected 8 inline matplotlib image/png outputs from executed notebook, found {len(plot_paths)}")
    return plot_paths, sample_df_rows


def no_shadow(shp):
    shp.shadow.inherit = False
    spPr = shp._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)


def white_bg(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE


def hline(slide, x1, y, x2, color=C_LINE, pt=0.9):
    c = slide.shapes.add_connector(1, Inches(x1), Inches(y), Inches(x2), Inches(y))
    c.line.color.rgb = color
    c.line.width = Pt(pt)
    return c


def vline(slide, x, y1, y2, color=C_LINE, pt=0.9):
    c = slide.shapes.add_connector(1, Inches(x), Inches(y1), Inches(x), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(pt)
    return c


def arrow_right(slide, x, y, w=0.34, h=0.26, color=C_BLUE):
    shp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    no_shadow(shp)
    return shp


def step_outline(slide, x, y, w, h, border_color=C_LINE):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    try:
        shp.adjustments[0] = 0.05
    except Exception:
        pass
    shp.fill.solid()
    shp.fill.fore_color.rgb = C_WHITE
    shp.line.color.rgb = border_color
    shp.line.width = Pt(1.0)
    no_shadow(shp)
    return shp


def txt(slide, x, y, w, h, text, size=11.0, bold=False, italic=False, color=C_TEXT, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, spacing=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        r = p.add_run()
        r.text = ln
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb


def bullets(slide, x, y, w, h, items, size=10.8, color=C_TEXT, space_after=6, bullet="• "):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18
        if isinstance(item, tuple):
            lead, rest = item
            r0 = p.add_run()
            r0.text = bullet + lead + (" " if rest else "")
            r0.font.name = FONT
            r0.font.size = Pt(size)
            r0.font.bold = True
            r0.font.color.rgb = color
            if rest:
                r1 = p.add_run()
                r1.text = rest
                r1.font.name = FONT
                r1.font.size = Pt(size)
                r1.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = bullet + item
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def add_pic(slide, path, x, y, max_w, max_h, center=True):
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    w, h = iw * ratio, ih * ratio
    px = x + (max_w - w) / 2.0 if center else x
    py = y + (max_h - h) / 2.0 if center else y
    return slide.shapes.add_picture(path, Inches(px), Inches(py), width=Inches(w), height=Inches(h))


def simple_table(slide, x, y, w, h, rows, col_widths, font_size=10.0, row_heights=None, align_cols=None):
    t_sh = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = t_sh.table
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)
    for ri, rv in enumerate(rows):
        if row_heights and ri < len(row_heights):
            tbl.rows[ri].height = Inches(row_heights[ri])
        is_hdr = (ri == 0)
        bg = C_TBL_HDR if is_hdr else (C_WHITE if ri % 2 == 1 else C_TBL_ALT)
        for ci, val in enumerate(rv):
            cell = tbl.cell(ri, ci)
            cell.text = str(val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            for p in cell.text_frame.paragraphs:
                if align_cols and ci in align_cols:
                    p.alignment = align_cols[ci]
                for run in p.runs:
                    run.font.name = FONT
                    run.font.size = Pt(font_size)
                    run.font.bold = is_hdr
                    run.font.color.rgb = C_NAVY if is_hdr else C_TEXT
    return tbl


def header(slide, section_label, title, subtitle, page_num, footer_note=None):
    white_bg(slide)
    # Thin subtle top blue bar (minimalist, clean)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(13.333), Inches(0.10))
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_BLUE
    bar.line.fill.background()
    no_shadow(bar)

    txt(slide, 0.55, 0.18, 8.0, 0.24, section_label, size=9.5, bold=True, color=C_BLUE)
    t_sz = 20.0 if len(title) <= 68 else (18.0 if len(title) <= 84 else 16.5)
    txt(slide, 0.55, 0.42, 12.23, 0.44, title, size=t_sz, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE)
    if subtitle:
        txt(slide, 0.55, 0.86, 12.23, 0.34, subtitle, size=11.0, color=C_SUB, valign=MSO_ANCHOR.MIDDLE)
    hline(slide, 0.55, 1.24, 12.78, color=C_BLUE, pt=1.1)

    if footer_note:
        txt(slide, 0.55, 7.00, 11.40, 0.34, footer_note, size=8.5, italic=True, color=C_MUTED, valign=MSO_ANCHOR.MIDDLE)
    txt(slide, 12.25, 7.00, 0.53, 0.34, str(page_num), size=9.5, color=C_MUTED, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def build_deck():
    plots, df_head_lines = extract_notebook_outputs(NB_PATH)
    p_market, p_sample_vs_real, p_tenure, p_rev, p_featimp, p_methods, p_risk5, p_profit = plots

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1 — COVER (Pure white, ultra-simple like Sample 2 Slide 1)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    white_bg(s1)
    bar1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(13.333), Inches(0.18))
    bar1.fill.solid()
    bar1.fill.fore_color.rgb = C_BLUE
    bar1.line.fill.background()
    no_shadow(bar1)

    txt(s1, 0.90, 2.35, 11.53, 0.95, "Keeping Company A's Customers", size=38.0, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
    hline(s1, 4.40, 3.42, 8.93, color=C_BLUE, pt=1.5)
    txt(
        s1, 1.40, 3.68, 10.53, 0.80,
        "A proposal to identify customers who may leave and help keep them with the company.",
        size=16.0, color=C_SUB, align=PP_ALIGN.CENTER,
    )
    txt(s1, 0.90, 6.72, 11.53, 0.36, "GCI World Final Assignment  |  Company A  |  November 2026", size=10.0, color=C_MUTED, align=PP_ALIGN.CENTER)
    notes(s1, "Welcome. Today we present a straightforward proposal to help Company A identify customers who may leave and keep more valuable customers.")

    # =========================================================================
    # SLIDE 2 — OUR PROPOSAL (No colored cards: clean typography + thin dividers + 4-step arrow diagram)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    header(
        s2, "Our Proposal",
        "We can reduce customer losses by focusing on the right customers.",
        "By understanding customer behaviour, we can identify those who may leave and offer them a reason to stay.",
        2,
    )

    # Three crisp metrics separated ONLY by thin vertical gray hairlines (zero colored boxes!)
    stats = [
        ("The problem", "$15.1 million", C_RED, "Estimated revenue lost every year through customer departures."),
        ("Our approach", "2,000 customers", C_NAVY, "Contact high-value customers each month with targeted offers."),
        ("Expected result", "+\u2060$114k–$279k", C_NAVY, "Estimated annual campaign profit before the service fee."),
    ]
    for i, (lbl, big, col, desc) in enumerate(stats):
        sx = 0.65 + i * 4.10
        if i > 0:
            vline(s2, sx - 0.25, 1.65, 3.80, color=C_LINE, pt=1.0)
        txt(s2, sx, 1.68, 3.65, 0.34, lbl, size=12.0, bold=True, color=C_BLUE)
        txt(s2, sx, 2.08, 3.65, 0.68, big, size=30.0, bold=True, color=col)
        txt(s2, sx, 2.86, 3.65, 0.95, desc, size=11.0, color=C_TEXT)

    hline(s2, 0.55, 4.18, 12.78, color=C_LINE, pt=0.9)
    txt(s2, 0.55, 4.40, 12.23, 0.34, "Our plan", size=13.0, bold=True, color=C_NAVY)

    plan_steps = [
        ("1", "Understand why\ncustomers leave."),
        ("2", "Identify customers\nwho may leave soon."),
        ("3", "Offer them a\nreason to stay."),
        ("4", "Test the results\nbefore expanding."),
    ]
    for i, (num, stxt) in enumerate(plan_steps):
        px = 0.55 + i * 3.16
        step_outline(s2, px, 4.90, 2.72, 1.48, border_color=C_BLUE)
        txt(s2, px + 0.16, 5.02, 2.40, 0.34, f"Step {num}", size=10.5, bold=True, color=C_BLUE)
        txt(s2, px + 0.16, 5.40, 2.40, 0.85, stxt, size=12.0, bold=True, color=C_NAVY)
        if i < 3:
            arrow_right(s2, px + 2.80, 5.51, 0.28, 0.24, color=C_BLUE)

    notes(s2, "Here is our proposal in one view: Company A loses an estimated $15.1M/year to departures. Contacting 2,000 high-value customers per month projects +$114k to +$279k in annual campaign profit before fees, starting with a controlled test.")

    # =========================================================================
    # SLIDE 3 — CURRENT STATE OF THE MOBILE INDUSTRY
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    header(
        s3, "Current State of the Mobile Industry",
        "Keeping existing customers is becoming increasingly important.",
        "Most people already own a mobile phone, so companies must work harder to keep their customers.",
        3,
        footer_note="Sources: CTIA Annual Survey (2024–2026); Pew Research Center; FCC & carrier reports (2024–2026); Duke/Teradata dataset benchmark (1.8% assumed base rate).",
    )

    # Left: Literal Notebook Plot 1 + simple 3-row table
    add_pic(s3, p_market, 0.55, 1.44, 6.20, 3.65)
    simple_table(
        s3, 1.25, 5.18, 4.80, 1.48,
        [["Year", "Connections"], ["2023", "558 million"], ["2024", "579 million"], ["2025", "603 million"]],
        [1.80, 3.00], font_size=10.0, row_heights=[0.38, 0.36, 0.36, 0.36],
        align_cols={0: PP_ALIGN.CENTER, 1: PP_ALIGN.CENTER},
    )

    vline(s3, 7.05, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: Clean plain headings & bullets on white (explicit assumption, NO 2001-vs-today comparison!)
    txt(s3, 7.35, 1.55, 5.40, 0.34, "What is happening in the market?", size=13.0, bold=True, color=C_NAVY)
    bullets(s3, 7.35, 1.98, 5.40, 1.65, [
        "98% of U.S. adults own a mobile phone.",
        "Mobile companies are competing for the same customers.",
        "Major U.S. providers report ~0.8–0.95% monthly postpaid losses (2024–2026).",
    ], size=10.8, space_after=8)

    hline(s3, 7.35, 3.74, 12.65, color=C_LINE, pt=0.8)
    txt(s3, 7.35, 3.92, 5.40, 0.34, "Company A — assumed baseline", size=13.0, bold=True, color=C_NAVY)
    txt(s3, 7.35, 4.30, 5.40, 0.42, "1.8% assumed monthly loss", size=19.0, bold=True, color=C_RED)
    txt(
        s3, 7.35, 4.78, 5.40, 0.86,
        "Company A's actual monthly loss rate is not in the provided files. Following the Duke/Teradata dataset benchmark, we assume 1.8%/month as our base case, test 1.0%–3.0% on Slide 11, and verify the true rate in Month 1.",
        size=10.4, color=C_TEXT,
    )

    hline(s3, 7.35, 5.76, 12.65, color=C_LINE, pt=0.8)
    txt(s3, 7.35, 5.90, 5.40, 0.72, "Conclusion: Keeping existing customers is a major opportunity to protect Company A's revenue.", size=11.0, bold=True, color=C_NAVY)

    notes(s3, "U.S. mobile connections reached 603 million with 98% adult phone ownership, making retention essential. Because Company A's actual monthly departure rate is not provided in the course files, we transparently assume 1.8%/month based on the Duke/Teradata dataset overview (rather than comparing historical dataset rates directly against 2024–2026 carriers), test 1.0%–3.0% sensitivity on Slide 11, and verify the live rate during Month-1 setup.")

    # =========================================================================
    # SLIDE 4 — UNDERSTANDING CUSTOMER LOSSES
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    header(
        s4, "Understanding Customer Losses",
        "Not all customers in the data represent real customer losses.",
        "The original data contains almost equal numbers of customers who left and stayed. This does not reflect the real customer population.",
        4,
        footer_note="Source: Company A dataset (n = 100,000) weighted to an assumed 1.8% monthly loss benchmark (Duke/Teradata Tournament Overview; confirmed in Month 1). Billings: $5.92M/mo ($71.02M/yr).",
    )

    # Left: Literal Notebook Plot 2 + 1 clear sentence underneath
    add_pic(s4, p_sample_vs_real, 0.55, 1.50, 6.20, 3.85)
    txt(
        s4, 0.65, 5.48, 6.00, 1.00,
        "What the data shows: 49.6% of records in the study file left, so we weight the sample to an assumed 1.8% monthly loss benchmark (tested at 1.0%–3.0% on Slide 11).",
        size=10.6, color=C_SUB,
    )

    vline(s4, 7.05, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: What this means & Our focus
    txt(s4, 7.35, 1.58, 5.40, 0.34, "What this means under the 1.8% assumption", size=13.0, bold=True, color=C_NAVY)
    bullets(s4, 7.35, 2.02, 5.40, 2.55, [
        "Around 1,800 customers leave every month (98,200 stay).",
        ("Assumed annual revenue at risk:", "$15.1 million/year."),
        "Using the raw 49.6% rate would greatly overestimate losses ($34.65M) and lead to unnecessary offers.",
        "Month-1 setup will verify Company A's true live monthly departure rate before scaling.",
    ], size=11.0, space_after=9)

    hline(s4, 7.35, 4.78, 12.65, color=C_LINE, pt=0.9)
    txt(s4, 7.35, 5.02, 5.40, 0.34, "Our focus", size=13.0, bold=True, color=C_NAVY)
    txt(
        s4, 7.35, 5.44, 5.40, 1.00,
        "Identify customers who may leave while protecting the revenue they bring to the company.",
        size=12.0, bold=True, color=C_BLUE,
    )

    notes(s4, "Because the study dataset was balanced ~50/50 (49.6% departures), using raw counts would severely overstate losses. Following the Duke/Teradata Tournament Overview benchmark, we assume a 1.8% monthly departure rate (~1,800 leavers/month, $15.1M/year) and test 1.0% and 3.0% rates on Slide 11.")

    # =========================================================================
    # SLIDE 5 — UNDERSTANDING CUSTOMER BEHAVIOUR
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    header(
        s5, "Understanding Customer Behaviour",
        "Customers are much more likely to leave around their first contract anniversary.",
        "We examined how customer departures change over time and found a clear increase around Month 11.",
        5,
        footer_note="Note: 28.8% (Month 9) and 65.1% (Month 11) are rates in the original study sample, not company-wide monthly rates (adjusted Month-11 rate: 3.37%/month).",
    )

    # Left: Literal Notebook Plot 3 + clean callout numbers & 1 sentence below
    add_pic(s5, p_tenure, 0.50, 1.42, 7.15, 4.15)
    txt(s5, 0.65, 5.64, 3.20, 0.72, "Month 9:  28.8%", size=16.0, bold=True, color=C_NAVY)
    txt(s5, 3.85, 5.64, 3.60, 0.72, "Month 11:  65.1%  (~2.3x)", size=16.0, bold=True, color=C_RED)
    txt(s5, 0.65, 6.18, 6.90, 0.55, "Rates in the original study sample, not actual company-wide monthly departure rates.", size=9.8, italic=True, color=C_SUB)

    vline(s5, 7.85, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: Other findings + What we recommend
    txt(s5, 8.12, 1.55, 4.65, 0.34, "Other findings", size=13.0, bold=True, color=C_NAVY)
    bullets(s5, 8.12, 1.98, 4.65, 2.55, [
        "Customers who leave have older phones on average (422 vs. 364 days).",
        "Their phone usage tends to drop more sharply.",
        "2,870 inactive lines (≤5 mins/mo) were identified and excluded from paid offers.",
        "We also corrected missing and incorrect customer information (133 negative phone ages).",
    ], size=10.8, space_after=9)

    hline(s5, 8.12, 4.78, 12.65, color=C_LINE, pt=0.9)
    txt(s5, 8.12, 5.00, 4.65, 0.34, "What we recommend", size=13.0, bold=True, color=C_NAVY)
    txt(
        s5, 8.12, 5.42, 4.65, 1.15,
        "Contact customers before Month 10, rather than waiting until they start considering other providers.",
        size=11.8, bold=True, color=C_BLUE,
    )

    notes(s5, "Our notebook plot shows departures rising sharply around Month 11 as first-year contracts approach renewal. Reaching out before Month 10 lets Company A intervene early.")

    # =========================================================================
    # SLIDE 6 — UNDERSTANDING CUSTOMER VALUE
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    header(
        s6, "Understanding Customer Value",
        "Our highest-spending customers bring in more than half of the company's revenue.",
        "The highest-spending 30% of customers account for 54.4% of total revenue.",
        6,
        footer_note="Source: Company A customer records (n = 99,643 valid billing records). Monthly departure rate stays close to 1.8% across spending groups.",
    )

    # Left: Literal Notebook Plot 4 + one clear sentence underneath
    add_pic(s6, p_rev, 0.50, 1.44, 7.15, 4.35)
    txt(
        s6, 0.65, 5.92, 6.85, 0.72,
        "The top three spending groups (highlighted in dark blue) generate 54.4% of all revenue, with the highest 10% alone bringing 26.7%.",
        size=10.6, color=C_SUB,
    )

    vline(s6, 7.85, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: What we found, What this means, Conclusion
    txt(s6, 8.12, 1.52, 4.65, 0.34, "What we found", size=12.5, bold=True, color=C_NAVY)
    bullets(s6, 8.12, 1.90, 4.65, 2.25, [
        "Customers with higher bills do not necessarily leave more often.",
        "Customers who leave tend to have older phones and lower usage.",
        "Unexpected extra charges may contribute to departures.",
        "Customers approaching their first contract anniversary are more likely to leave.",
    ], size=10.4, space_after=6)

    hline(s6, 8.12, 4.32, 12.65, color=C_LINE, pt=0.8)
    txt(s6, 8.12, 4.48, 4.65, 0.32, "What this means", size=12.5, bold=True, color=C_NAVY)
    txt(
        s6, 8.12, 4.84, 4.65, 0.85,
        "We should not only look at who is likely to leave — we should also consider how much revenue each customer brings to Company A.",
        size=10.6, color=C_TEXT,
    )

    hline(s6, 8.12, 5.76, 12.65, color=C_LINE, pt=0.8)
    txt(
        s6, 8.12, 5.90, 4.65, 0.78,
        "Conclusion: The best customers to focus on are those who may leave and are valuable to retain.",
        size=10.8, bold=True, color=C_BLUE,
    )

    notes(s6, "This 10-bar plot directly from our notebook shows revenue is heavily concentrated in the top 30% of customers (54.4%), while departure risk stays flat across spending groups.")

    # =========================================================================
    # SLIDE 7 — OUR OBJECTIVE (3-step arrow diagram + literal notebook df.head() rows!)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    header(
        s7, "Our Objective",
        "Identify customers who may leave in the next 31–60 days.",
        "We use existing customer information to identify early warning signs and prepare a list of customers to contact.",
        7,
    )

    # Top: Simple 3-step horizontal arrow diagram ("How it works")
    txt(s7, 0.55, 1.38, 12.23, 0.32, "How it works", size=12.5, bold=True, color=C_NAVY)
    flow7 = [
        ("1. Customer information", "Bills, phone usage, contract dates,\nphone age and service history."),
        ("2. Customer analysis", "Identify customers who may\nleave in the next 31–60 days."),
        ("3. Monthly contact list", "Select 2,000 valuable customers\nfor targeted retention offers."),
    ]
    for i, (ft, fb) in enumerate(flow7):
        fx = 0.55 + i * 4.24
        step_outline(s7, fx, 1.78, 3.74, 1.48, border_color=C_BLUE)
        txt(s7, fx + 0.18, 1.92, 3.38, 0.34, ft, size=11.5, bold=True, color=C_NAVY)
        txt(s7, fx + 0.18, 2.32, 3.38, 0.80, fb, size=10.6, color=C_TEXT)
        if i < 2:
            arrow_right(s7, fx + 3.84, 2.38, 0.30, 0.26, color=C_BLUE)

    hline(s7, 0.55, 3.52, 12.78, color=C_LINE, pt=0.9)

    # Bottom Left: Literal first 5 rows from our executed notebook's df.head() output!
    txt(s7, 0.55, 3.70, 7.20, 0.32, "Sample rows from Company A's customer records (notebook output)", size=11.2, bold=True, color=C_NAVY)
    tbl_rows_7 = [["Customer ID", "Monthly Bill", "Months", "Phone Days", "Usage Change", "Left (31–60d)"]]
    if len(df_head_lines) >= 6:
        for row_toks in df_head_lines[1:6]:
            # row_toks: [idx, Customer_ID, rev_Mean, months, eqpdays, change_mou, churn]
            cid = row_toks[1]
            bill = f"${float(row_toks[2]):.2f}"
            mos = row_toks[3]
            eqp = str(int(float(row_toks[4])))
            chg = f"{float(row_toks[5]):+.0f}"
            left = "Yes (1)" if int(float(row_toks[6])) == 1 else "No (0)"
            tbl_rows_7.append([cid, bill, mos, eqp, chg, left])
    simple_table(
        s7, 0.55, 4.10, 7.35, 2.48, tbl_rows_7,
        [1.30, 1.18, 0.90, 1.15, 1.32, 1.50], font_size=9.5,
        row_heights=[0.42] + [0.41]*5,
        align_cols={0: PP_ALIGN.CENTER, 1: PP_ALIGN.RIGHT, 2: PP_ALIGN.CENTER, 3: PP_ALIGN.CENTER, 4: PP_ALIGN.RIGHT, 5: PP_ALIGN.CENTER},
    )

    vline(s7, 8.15, 3.70, 6.65, color=C_LINE, pt=0.9)

    # Bottom Right: Our objective & Important note
    txt(s7, 8.42, 3.72, 4.35, 0.34, "Our objective", size=12.5, bold=True, color=C_NAVY)
    txt(s7, 8.42, 4.10, 4.35, 0.60, "Protect valuable customers before they leave.", size=12.0, bold=True, color=C_BLUE)

    hline(s7, 8.42, 4.86, 12.65, color=C_LINE, pt=0.8)
    txt(s7, 8.42, 5.04, 4.35, 0.34, "Important", size=12.5, bold=True, color=C_RED)
    txt(
        s7, 8.42, 5.42, 4.35, 1.15,
        "Identifying customers who may leave does not guarantee that they will accept an offer. We will test how effective our offers actually are.",
        size=10.8, color=C_TEXT,
    )

    notes(s7, "We show the simple three-step workflow alongside literal customer rows from our executed notebook. Critically, predicting who may leave is only step one — we will test offer effectiveness directly.")

    # =========================================================================
    # SLIDE 8 — IMPORTANT CUSTOMER INFORMATION (Literal XGBoost Feature Importance + Actionability!)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    header(
        s8, "Important Customer Information",
        "Phone age, contract timing, and family changes are the strongest departure signals.",
        "Most of the top signals found by XGBoost are practical levers Company A can act on directly.",
        8,
        footer_note="Source: Average XGBoost gain across five separate data splits (Company_A_Churn_Analysis_v2.ipynb).",
    )

    # Left: Literal Notebook Plot 5 (XGBoost gain feature importance with "Can act" vs "Context" tags!)
    add_pic(s8, p_featimp, 0.45, 1.40, 6.75, 4.30)
    txt(
        s8, 0.55, 5.80, 6.55, 0.85,
        "Blue bars mark signals Company A can act on (upgrades, early renewal offers, family credits); gray bars provide timing context.",
        size=10.3, color=C_SUB,
    )

    vline(s8, 7.35, 1.45, 6.65, color=C_LINE, pt=0.9)

    # Right: Clean 6-row signal table with "Can we act?" column
    rows_s8 = [
        ["Signal group", "What it tells us", "Can we act?"],
        ["Contract dates", "Approaching end of 1st contract", "Yes (early offer)"],
        ["Phone age & type", "Older or refurbished phone", "Yes (upgrade credit)"],
        ["Phone usage", "Sudden drop in call activity", "Yes (check-in)"],
        ["Monthly bills", "Unexpected extra charges", "Yes (spending cap)"],
        ["Call quality", "Frequent dropped/blocked calls", "Yes (network fix)"],
        ["Family accounts", "Other inactive family lines", "Yes (family credit)"],
    ]
    simple_table(
        s8, 7.55, 1.46, 5.23, 4.22, rows_s8,
        [1.55, 2.25, 1.43], font_size=9.4,
        row_heights=[0.44] + [0.63]*6,
        align_cols={2: PP_ALIGN.CENTER},
    )

    txt(
        s8, 7.55, 5.84, 5.23, 0.82,
        "Conclusion: Actionable customer behaviour — not fixed demographics — drives the strongest risk predictions.",
        size=10.5, bold=True, color=C_NAVY,
    )

    notes(s8, "Directly answering Tutorial Sec. 7.1, the chart from our executed notebook shows the top XGBoost gain features tagged by whether Company A can directly act on them. Device age/type, first-year contract timing, and inactive family lines lead — all controllable operational levers.")

    # =========================================================================
    # SLIDE 9 — CHOOSING THE BEST PREDICTION METHOD
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    header(
        s9, "Choosing the Best Prediction Method",
        "We tested several methods to find the best way to identify customers who may leave.",
        "XGBoost performed best across five separate data splits.",
        9,
        footer_note="Technical reference: 5-fold cross-validation ROC-AUC = 0.7019 (folds: 0.6984–0.7057); all imputers/scalers fit strictly inside each split.",
    )

    # Left: Literal Notebook Plot 6 + 1 crisp sentence underneath
    add_pic(s9, p_methods, 0.50, 1.48, 6.95, 4.10)
    txt(
        s9, 0.65, 5.72, 6.65, 0.85,
        "XGBoost achieved the highest ranking score (70.2%), clearly outperforming random selection (50.0%) and both alternative methods.",
        size=10.6, color=C_SUB,
    )

    vline(s9, 7.65, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: Clean 4-row results table naming XGBoost directly + What 70.2% means + Why ROC-AUC sentence!
    txt(s9, 7.95, 1.48, 4.80, 0.30, "Results (five-split check)", size=12.0, bold=True, color=C_NAVY)
    simple_table(
        s9, 7.95, 1.82, 4.80, 1.80,
        [["Method", "Ranking score"], ["XGBoost (selected)", "70.2%"], ["Random Forest", "68.3%"], ["Logistic Regression", "65.7%"], ["Random selection", "50.0%"]],
        [3.20, 1.60], font_size=10.0, row_heights=[0.36]*5,
        align_cols={1: PP_ALIGN.CENTER},
    )

    txt(s9, 7.95, 3.78, 4.80, 0.28, "What does 70.2% mean?", size=11.5, bold=True, color=C_NAVY)
    txt(
        s9, 7.95, 4.08, 4.80, 0.90,
        "When comparing one customer who leaves with one who stays, XGBoost gives the higher risk score to the customer who leaves 70.2% of the time.",
        size=10.0, color=C_TEXT,
    )

    hline(s9, 7.95, 5.08, 12.65, color=C_LINE, pt=0.8)
    txt(s9, 7.95, 5.20, 4.80, 0.28, "Why ranking score (ROC-AUC) instead of accuracy?", size=11.0, bold=True, color=C_BLUE)
    txt(
        s9, 7.95, 5.50, 4.80, 1.15,
        "At 1.8% monthly losses, predicting everyone stays is 98.2% accurate yet finds zero departing customers — so we measure how well each method ranks leavers above stayers.",
        size=10.0, color=C_TEXT,
    )

    notes(s9, "Our notebook compares four methods across five separate data splits with zero data leakage. XGBoost (ROC-AUC = 0.7019 or 70.2%) beats Random Forest (68.3%), Logistic Regression (65.7%), and random selection (50.0%). We chose ROC-AUC over simple accuracy because predicting 'always stay' scores 98.2% accuracy while identifying zero departing customers.")

    # =========================================================================
    # SLIDE 10 — IDENTIFYING CUSTOMERS AT RISK
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    header(
        s10, "Identifying Customers at Risk",
        "Customers identified as most likely to leave have a much higher departure rate.",
        "We divided customers into five groups according to their likelihood of leaving.",
        10,
        footer_note="Source: Five-split predictions adjusted to Company A's 1.8% monthly departure rate (20,000 customers per group).",
    )

    # Left: Literal Notebook Plot 6 + 1 crisp sentence underneath
    add_pic(s10, p_risk5, 0.50, 1.44, 7.15, 4.35)
    txt(
        s10, 0.65, 5.92, 6.85, 0.72,
        "Monthly departures climb steadily from 0.47% in the lowest-risk group to 4.04% in the highest-risk group — an 8.5x difference.",
        size=10.6, color=C_SUB,
    )

    vline(s10, 7.85, 1.50, 6.60, color=C_LINE, pt=0.9)

    # Right: Compact 5-row table + What we found + Important
    txt(s10, 8.12, 1.48, 4.65, 0.30, "Monthly customer departure rates", size=12.0, bold=True, color=C_NAVY)
    simple_table(
        s10, 8.12, 1.84, 4.65, 2.16,
        [["Customer group", "Departure rate"], ["Lowest risk", "0.47%"], ["Low-to-medium", "0.94%"], ["Medium", "1.44%"], ["High-to-medium", "2.11%"], ["Highest risk", "4.04%"]],
        [2.95, 1.70], font_size=9.8, row_heights=[0.36]*6,
        align_cols={1: PP_ALIGN.CENTER},
    )

    txt(s10, 8.12, 4.18, 4.65, 0.30, "What we found", size=12.0, bold=True, color=C_NAVY)
    bullets(s10, 8.12, 4.50, 4.65, 1.15, [
        "Highest-risk customers leave 8.5 times more often than lowest-risk customers.",
        "The highest-risk 20% account for ~45% of expected monthly departures.",
    ], size=10.0, space_after=4)

    hline(s10, 8.12, 5.72, 12.65, color=C_LINE, pt=0.8)
    txt(s10, 8.12, 5.82, 4.65, 0.85, "Important: Not every customer who may leave will accept an offer — we must test who we can actually convince to stay.", size=10.2, bold=True, color=C_RED)

    notes(s10, "Dividing all 100,000 customers into five equal risk groups confirms strong separation: the highest-risk group leaves 8.5x as often as the lowest-risk group and captures ~45% of monthly departures.")

    # =========================================================================
    # SLIDE 11 — EXPECTED BUSINESS IMPACT (Base-Rate Sensitivity 1% / 1.8% / 3% + 30% Stayer Uptake!)
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    header(
        s11, "Expected Business Impact",
        "Keeping more valuable customers can generate additional profit.",
        "By contacting 2,000 selected customers each month, we expect to retain more customers and protect their future revenue.",
        11,
        footer_note="Assumptions: 25% retention success, 65% profit margin, $25 credit, $1.50 contact cost, and 30% credit uptake among staying customers (~$170k of $214k/yr cost).",
    )

    # Left: Simple 3-step funnel diagram + Base-Rate Sensitivity (1.0%, 1.8%, 3.0%) + Fee & Break-even
    txt(s11, 0.55, 1.36, 6.00, 0.28, "How the campaign works (at 1.8% assumed monthly loss)", size=11.2, bold=True, color=C_NAVY)
    funnel = [
        ("2,000 / mo", "Contacted\n($184.85 avg bill)"),
        ("~108 / mo", "Expected\nto be at risk"),
        ("~27 / mo", "Retained at 25%\n(~323 / year)"),
    ]
    for i, (fbig, fsub) in enumerate(funnel):
        fx = 0.55 + i * 2.02
        step_outline(s11, fx, 1.70, 1.72, 1.06, border_color=C_BLUE)
        txt(s11, fx + 0.06, 1.78, 1.60, 0.32, fbig, size=13.0, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
        txt(s11, fx + 0.06, 2.12, 1.60, 0.56, fsub, size=9.0, color=C_TEXT, align=PP_ALIGN.CENTER)
        if i < 2:
            arrow_right(s11, fx + 1.77, 2.13, 0.20, 0.18, color=C_BLUE)

    txt(s11, 0.55, 2.92, 6.00, 0.28, "Base-rate sensitivity — annual profit before $85k fee (25% success)", size=10.8, bold=True, color=C_NAVY)
    simple_table(
        s11, 0.55, 3.24, 5.85, 1.48,
        [
            ["Assumed monthly loss", "At-risk / mo", "12-mo value", "18-mo value"],
            ["1.0% (low / major-carrier)", "62", "-$29k", "+\u2060$63k"],
            ["1.8% (base case)", "108", "+\u2060$114k", "+\u2060$279k"],
            ["3.0% (higher loss)", "170", "+\u2060$322k", "+\u2060$590k"],
        ],
        [2.25, 1.05, 1.25, 1.30], font_size=9.4, row_heights=[0.37]*4,
        align_cols={1: PP_ALIGN.CENTER, 2: PP_ALIGN.CENTER, 3: PP_ALIGN.CENTER},
    )
    txt(s11, 0.55, 4.78, 5.85, 0.28, "All figures are after $214k/yr campaign costs (including 30% stayer uptake) and before the fee.", size=8.8, italic=True, color=C_SUB)

    bullets(s11, 0.55, 5.12, 5.85, 1.72, [
        ("After Year-1 consulting fee ($85,000) at 1.8%:", "+\u2060$29k (12-month) or +\u2060$194k (18-month); Year 2+ fee drops to $30k."),
        ("Break-even retention rate (at 1.8%):", "16.1% (12-month) or 10.6% (18-month). If true loss is 1.0%, Month-1 calibration shrinks list size."),
    ], size=9.6, space_after=5)

    vline(s11, 6.60, 1.45, 6.65, color=C_LINE, pt=0.9)

    # Right: Literal Notebook Plot 8 + 1 simple sentence underneath
    add_pic(s11, p_profit, 6.80, 1.48, 6.00, 4.10)
    txt(
        s11, 6.90, 5.74, 5.85, 0.90,
        "At the 1.8% base rate, profit is strongly positive at 25%–35% success, while 15% creates a small -$14k loss (12m) — proving why confirming the real rate and testing first matters.",
        size=10.0, color=C_SUB,
    )

    notes(s11, "This slide shows both success-rate sensitivity (right chart) and base-rate sensitivity (left table: 1.0%, 1.8%, 3.0%). At 1.8% assumed monthly loss, annual profit before fees is +$114k (12m) to +$279k (18m), or +$29k to +$194k after the $85k fee. If Company A's true rate is closer to 1.0%, 12-month profit turns -$29k while 18-month stays +$63k — which is why Month 1 confirms the real rate. Footnote explicitly discloses the 30% stayer-uptake cost assumption (~$170k of $214k/yr).")

    # =========================================================================
    # SLIDE 12 — OUR RETENTION CAMPAIGN (Adding 1,000 / 2,000 / 3,000 & Pure-Risk / 15k cutoff proof!)
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    header(
        s12, "Our Retention Campaign",
        "Different customers need different reasons to stay.",
        "We propose three types of customer support, with a one-time offer of up to $25.",
        12,
    )

    # Top: Clean 3-row campaign table
    simple_table(
        s12, 0.55, 1.42, 12.23, 2.08,
        [
            ["Customer group", "Monthly contacts", "Proposed action"],
            ["Customers with high bills", "1,608", "Help control extra charges and offer a $25 allowance increase."],
            ["Customers approaching contract renewal", "346", "Contact them early (days 210–299) and offer a $25 renewal credit."],
            ["Customers with family or service issues", "46", "Check service problems and offer a $25 family credit where appropriate."],
        ],
        [4.05, 1.95, 6.23], font_size=10.5, row_heights=[0.44, 0.54, 0.54, 0.54],
        align_cols={1: PP_ALIGN.CENTER},
    )
    txt(s12, 0.55, 3.58, 12.23, 0.28, "All offers are conditional on a 12-month renewal.", size=10.0, italic=True, color=C_SUB)

    hline(s12, 0.55, 3.96, 12.78, color=C_LINE, pt=0.9)

    # Bottom Left: Exact Cutoff Justification (1,000 vs 2,000 vs 3,000 + Pure-risk -$8k + Broad 15k -$516k!)
    txt(s12, 0.55, 4.12, 6.30, 0.30, "Why focus on 2,000 valuable customers/month?", size=11.8, bold=True, color=C_NAVY)
    bullets(s12, 0.55, 4.44, 6.30, 1.05, [
        "Average monthly bill of $185 yields peak 12-month profit: +\u2060$114k/yr (vs. +\u2060$99k at 1,000/mo and +\u2060$96k at 3,000/mo).",
        "Under the 18-month view, campaign profit reaches +\u2060$279k/yr before fees.",
    ], size=10.0, space_after=4)

    txt(s12, 0.55, 5.54, 6.30, 0.30, "Why not target highest risk only or a broader list?", size=11.8, bold=True, color=C_NAVY)
    bullets(s12, 0.55, 5.86, 6.30, 1.05, [
        "Pure-risk Top 2,000/mo averages $50 bills and loses -$8k/yr (12-month).",
        "A broad 15,000/mo list wastes offers on loyal stayers and loses -$516k/yr.",
    ], size=10.0, space_after=4)

    vline(s12, 7.05, 4.12, 6.75, color=C_LINE, pt=0.9)

    # Bottom Right: Simple Proposed Service Fee table
    txt(s12, 7.35, 4.12, 5.40, 0.32, "Our proposed service fee", size=12.0, bold=True, color=C_NAVY)
    simple_table(
        s12, 7.35, 4.50, 5.40, 2.02,
        [
            ["Service", "Price"],
            ["Initial setup", "$55,000"],
            ["Monthly customer analysis", "$2,500"],
            ["First-year total", "$85,000"],
            ["Annual fee from Year 2", "$30,000"],
        ],
        [3.45, 1.95], font_size=10.4, row_heights=[0.40]*5,
        align_cols={1: PP_ALIGN.RIGHT},
    )

    notes(s12, "Cutoff proof from our notebook: Top 2,000/mo maximizes 12-month profit (+$114k vs +$99k at 1,000/mo and +$96k at 3,000/mo), whereas pure-risk Top 2,000 loses -$7.6k/yr and broad 15,000/mo loses -$516k/yr.")

    # =========================================================================
    # SLIDE 13 — RISKS AND PRECAUTIONS (Adding cannibalization, involuntary departures & seasonality!)
    # =========================================================================
    s13 = prs.slides.add_slide(blank)
    header(
        s13, "Risks and Precautions",
        "We have identified four main risks and ways to prevent them.",
        None,
        13,
    )

    rows_s13 = [
        ["Risk", "How we will handle it"],
        ["Paying stayers & fee cannibalization", "Tie $25 offers to a 12-month renewal; track total monthly bill in the control group to verify allowance changes do not erode loyal overage revenue."],
        ["Customers refusing the offers", "Run a 50/50 test against customers who receive no offer; stop any offer group that fails to improve retention."],
        ["Data quality & non-voluntary losses", "Run pre-campaign data checks, exclude inactive lines, and separate involuntary disconnects (non-payment) from voluntary departures in Month 1."],
        ["Seasonality & shifting behaviour", "Test across three consecutive monthly waves to smooth seasonal swings, monitor monthly results, and refresh XGBoost every three months."],
    ]
    simple_table(
        s13, 0.65, 1.48, 12.03, 4.18, rows_s13,
        [4.10, 7.93], font_size=10.6, row_heights=[0.48, 0.925, 0.925, 0.925, 0.925],
    )

    hline(s13, 0.65, 5.92, 12.68, color=C_LINE, pt=0.9)
    txt(s13, 0.65, 6.08, 12.03, 0.30, "Our approach", size=12.5, bold=True, color=C_NAVY)
    txt(
        s13, 0.65, 6.42, 12.03, 0.45,
        "We will monitor retention and net monthly revenue throughout the 50/50 test and expand only when results benefit Company A.",
        size=11.2, bold=True, color=C_BLUE,
    )

    notes(s13, "Addresses stayer credits and potential overage cannibalization on high-bill customers (tracked directly via control-group billing), voluntary vs. involuntary departures, seasonal swings across 3 monthly waves, and quarterly model refreshes.")

    # =========================================================================
    # SLIDE 14 — IMPLEMENTATION PLAN (Resized 50/50 Control Split & Lower $89,300 Pilot Cap!)
    # =========================================================================
    s14 = prs.slides.add_slide(blank)
    header(
        s14, "Implementation Plan",
        "We propose a 50/50 controlled test before introducing the campaign company-wide.",
        None,
        14,
    )

    # Top: Clean 4-step horizontal arrow diagram (50/50 split: 1,000 offered vs 1,000 no-offer per month!)
    steps14 = [
        ("Step 1 — Preparation", "Month 1", [
            "Connect billing feeds & confirm live monthly loss rate.",
            "Prepare the list of 2,000 customers.",
            "Split 50/50: 1,000 with offers and 1,000 with no offers.",
        ]),
        ("Step 2 — Campaign test", "90 days", [
            "Run three monthly rounds (3,000 offered vs. 3,000 control).",
            "Gives ~161 expected departures per group for a reliable test.",
            "Track retention and monthly billing in both groups.",
        ]),
        ("Step 3 — Review", "Month 4", [
            "Measure real retention lift and any fee cannibalization.",
            "Calculate actual net profit against live departure rate.",
            "Approve expansion only if profit clears break-even.",
        ]),
        ("Step 4 — Expansion", "Month 5 onward", [
            "Roll out to full 2,000/month (adjusted to live rate).",
            "Monitor monthly results and billing.",
            "Update XGBoost every three months.",
        ]),
    ]
    for i, (st, timing, spts) in enumerate(steps14):
        sx = 0.55 + i * 3.16
        step_outline(s14, sx, 1.44, 2.74, 2.74, border_color=C_BLUE)
        txt(s14, sx + 0.12, 1.54, 2.50, 0.30, st, size=10.8, bold=True, color=C_NAVY)
        txt(s14, sx + 0.12, 1.84, 2.50, 0.26, timing, size=9.8, bold=True, color=C_BLUE)
        hline(s14, sx + 0.12, 2.14, sx + 2.62, color=C_LINE, pt=0.7)
        bullets(s14, sx + 0.10, 2.22, 2.54, 1.88, spts, size=9.2, space_after=4)
        if i < 3:
            arrow_right(s14, sx + 2.81, 2.68, 0.27, 0.24, color=C_BLUE)

    hline(s14, 0.55, 4.40, 12.78, color=C_LINE, pt=0.9)

    # Bottom Left: Updated 50/50 Pilot budget ($89,300!) + simple 3-row table
    txt(s14, 0.55, 4.56, 5.90, 0.34, "Pilot budget:  $89,300", size=14.0, bold=True, color=C_NAVY)
    txt(s14, 0.55, 4.90, 5.90, 0.28, "Maximum cap for setup & 90-day 50/50 test (3,000 offered customers).", size=9.8, color=C_SUB)
    simple_table(
        s14, 0.55, 5.24, 5.80, 1.52,
        [
            ["Item", "Cost"],
            ["Setup", "$55,000"],
            ["Three months of analysis", "$7,500"],
            ["Customer contact and offers (50% treated)", "$26,800"],
        ],
        [3.90, 1.90], font_size=10.0, row_heights=[0.38]*4,
        align_cols={1: PP_ALIGN.RIGHT},
    )

    vline(s14, 6.70, 4.56, 6.75, color=C_LINE, pt=0.9)

    # Bottom Right: Decision requested
    txt(s14, 7.05, 4.62, 5.70, 0.36, "Decision requested", size=14.0, bold=True, color=C_NAVY)
    txt(
        s14, 7.05, 5.10, 5.70, 0.44,
        "Approve the initial setup and 90-day 50/50 test ($89,300 cap).",
        size=12.6, bold=True, color=C_BLUE,
    )
    txt(
        s14, 7.05, 5.66, 5.70, 1.00,
        "Company A will only proceed with full rollout if Month-4 test results beat break-even (16.1% at 12-month value or 10.6% at 18-month value at 1.8% loss rate) and net monthly revenue is positive.",
        size=10.6, color=C_TEXT,
    )

    notes(s14, "Resized the pilot to a 50/50 split (1,000 offered vs. 1,000 no-offer per month for 3 months = 3,000 per arm, ~161 expected departures per group), giving strong statistical power while cutting pilot cash exposure to an $89,300 cap ($55,000 setup + $7,500 analysis + $26,800 offers/contacts, which is 50% of the $53,600 full-list 3-month outreach cost).")

    # =========================================================================
    # SLIDE 15 — REFERENCES (Fixing Duke/Teradata vs Neslin et al. citation accurately!)
    # =========================================================================
    s15 = prs.slides.add_slide(blank)
    header(
        s15, "References",
        "Sources and References",
        "The analysis is based on Company A's customer records, industry reports and published research.",
        15,
    )

    rows_s15 = [
        ["Source", "Information used"],
        ["Company A customer data", "Customer behaviour and billing information (100,000 records)."],
        ["Duke / Teradata Tournament Overview", "Assumed 1.8% monthly departure benchmark and 50/50 dataset sampling design."],
        ["GSMA & CTIA", "Global mobile industry scale and U.S. mobile connections (2024–2026)."],
        ["Pew Research Center", "U.S. adult mobile phone ownership statistics (98%)."],
        ["FCC and carrier reports", "Recent postpaid departure rates at major U.S. providers (2024–2026)."],
        ["Neslin et al. (2006)", "Customer departure model evaluation and ranking accuracy research."],
        ["Ascarza et al. (2016)", "Research on customer retention offers and controlled testing."],
        ["Verbeke et al. (2012)", "Research on customer value and profit-based targeting."],
    ]
    simple_table(
        s15, 0.55, 1.40, 12.23, 3.86, rows_s15,
        [3.95, 8.28], font_size=10.0, row_heights=[0.42] + [0.43]*8,
    )

    hline(s15, 0.55, 5.40, 12.78, color=C_LINE, pt=0.8)
    full_refs = (
        "Full references & URLs: Company A Client.csv (100k × 50), Record.csv (100k × 51) & Company_A_Churn_Analysis_v2.ipynb  |  "
        "Duke University / Teradata Center Churn Modeling Tournament Overview (Cell2Cell ~1.8% monthly benchmark): https://www.scribd.com/document/433910105/Tournament-Overview-pdf  |  "
        "GSMA Intelligence (2025/2026): https://www.gsma.com/solutions-and-impact/connectivity-for-good/mobile-economy/  |  "
        "CTIA Annual Survey (2024–2026): https://www.ctia.org/news/2026-annual-survey-highlights\n"
        "Pew Research Mobile Fact Sheet: https://www.pewresearch.org/internet/fact-sheet/mobile/  |  "
        "FCC 2024 CMR (https://docs.fcc.gov/public/attachments/FCC-24-136A1.pdf) & AT&T / Verizon / T-Mobile IR filings  |  "
        "Neslin et al. (2006), JMR 43(2):204–211 (doi:10.1509/jmkr.43.2.204)  |  "
        "Ascarza et al. (2016), JMR 53(1):46–60 (doi:10.1509/jmr.13.0483)  |  "
        "Verbeke et al. (2012), EJOR 218(1):211–229 (doi:10.1016/j.ejor.2011.09.031)."
    )
    txt(s15, 0.55, 5.50, 12.23, 1.44, full_refs, size=7.6, color=C_MUTED, spacing=1.22)

    notes(s15, "All external industry reports, Duke/Teradata tournament documentation for the 1.8% assumed benchmark, peer-reviewed papers, and dataset files used across Slides 1–14 are listed with canonical URLs and DOIs.")

    prs.save(OUT_PPTX)
    print(f"Generated ultra-simple white deck: {OUT_PPTX} ({len(prs.slides)} slides, 8 literal notebook plots extracted directly from .ipynb, 0 PowerPoint charts)")


if __name__ == "__main__":
    build_deck()
