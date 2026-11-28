import os
import re
import json
import subprocess
import fitz
from pptx import Presentation

V2_DIR = r"c:\Users\akram\Desktop\GCIfinalassignment\v2"
PPTX_PATH = os.path.join(V2_DIR, "Company_A_Churn_Proposal_v2.pptx")
NB_PATH = os.path.join(V2_DIR, "Company_A_Churn_Analysis_v2.ipynb")
PREV_DIR = os.path.join(V2_DIR, "_previews")
os.makedirs(PREV_DIR, exist_ok=True)

# 1. Verify inline plots exist inside executed .ipynb
with open(NB_PATH, "r", encoding="utf-8") as f:
    nb = json.load(f)
inline_pngs = sum(
    1 for c in nb["cells"] for o in c.get("outputs", [])
    if "data" in o and "image/png" in o["data"]
)
print(f"Audit: Inline matplotlib image/png outputs inside executed .ipynb = {inline_pngs}")
assert inline_pngs == 8, f"Expected 8 inline PNG outputs inside .ipynb, found {inline_pngs}"

# 2. Audit PPTX
prs = Presentation(PPTX_PATH)
sw, sh = prs.slide_width.inches, prs.slide_height.inches

BANNED_TERMS = [
    r"\bchurn\b", r"\bchurners?\b", r"\bEDA\b", r"\bARPU\b", r"\bOOF\b", r"\bPDCA\b",
    r"\bMLOps\b", r"\bquintiles?\b", r"\bwin-?back\b", r"\bA/B\b", r"\bfalse positives?\b",
    r"\bfeature engineering\b", r"\bfeature scaling\b", r"\bmodel drift\b",
    r"\bdata leakage\b", r"\bgross margin\b", r"\bcross-?validation\b",
]

bad_dims, oob, no_notes, jargon_hits = [], [], [], []
native_charts, embedded_pics, tables = 0, 0, 0

for idx, slide in enumerate(prs.slides, 1):
    try:
        if not slide.notes_slide.notes_text_frame.text.strip():
            no_notes.append(idx)
    except Exception:
        no_notes.append(idx)

    for shp in slide.shapes:
        if shp.shape_type == 9:  # Connector line
            if shp.width <= 0 and shp.height <= 0:
                bad_dims.append((idx, shp.name))
        elif shp.width <= 0 or shp.height <= 0:
            bad_dims.append((idx, shp.name))
        l, t = shp.left.inches, shp.top.inches
        r, b = l + shp.width.inches, t + shp.height.inches
        if l < -0.05 or t < -0.05 or r > sw + 0.05 or b > sh + 0.05:
            oob.append((idx, shp.name, round(l, 2), round(t, 2), round(r, 2), round(b, 2)))
        if shp.has_chart:
            native_charts += 1
        if shp.shape_type == 13:
            embedded_pics += 1
        if shp.has_table:
            tables += 1

        chunks = []
        if shp.has_text_frame:
            chunks.append(shp.text_frame.text)
        if shp.has_table:
            for row in shp.table.rows:
                for c in row.cells:
                    chunks.append(c.text)
        txt = " ".join(chunks)
        if idx == 9 and ("Technical reference:" in txt or "ROC-AUC" in txt):
            continue
        if idx == 11 and "Base-rate sensitivity" in txt:
            continue
        if idx == 15 and "Full references & URLs:" in txt:
            continue
        for pat in BANNED_TERMS:
            if re.search(pat, txt, re.IGNORECASE):
                jargon_hits.append((idx, pat, txt[:90]))

print(f"Audit: Total slides = {len(prs.slides)} (Rule: <= 15)")
print(f"Audit: Native PowerPoint charts = {native_charts} (Rule: 0)")
print(f"Audit: Embedded literal notebook plots = {embedded_pics} (Rule: 8)")
print(f"Audit: Plain simple tables = {tables}")
print(f"Audit: Bad dims = {bad_dims}")
print(f"Audit: Out of bounds = {oob}")
print(f"Audit: Missing speaker notes = {no_notes}")
print(f"Audit: Jargon hits = {jargon_hits}")

assert len(prs.slides) == 15
assert native_charts == 0
assert embedded_pics == 8
assert not bad_dims
assert not oob
assert not no_notes
assert not jargon_hits, f"Jargon hits: {jargon_hits}"

soffice = r"C:\Program Files\LibreOffice\program\soffice.exe"
print("Rendering PDF via LibreOffice for visual inspection & size check...")
subprocess.run(
    [soffice, "--headless", "--convert-to", "pdf", "--outdir", PREV_DIR, PPTX_PATH],
    check=True,
    stdout=subprocess.PIPE,
    stderr=subprocess.PIPE,
)
pdf_path = os.path.join(PREV_DIR, "Company_A_Churn_Proposal_v2.pdf")
pdf_mb = os.path.getsize(pdf_path) / (1024 * 1024)
print(f"Rendered PDF size: {pdf_mb:.2f} MB (Rule: <= 10.00 MB)")
assert pdf_mb <= 10.0

doc = fitz.open(pdf_path)
print(f"PDF page count: {len(doc)}")
assert len(doc) == 15
for i, page in enumerate(doc):
    page.get_pixmap(dpi=150).save(os.path.join(PREV_DIR, f"slide_{i+1:02d}.png"))
doc.close()
print(f"Saved all 15 slide PNGs to {PREV_DIR}")
