#!/usr/bin/env python3
"""Convert the research-report markdown into a styled .docx.

Handles: YAML front matter, ATX headings, blockquotes, pipe tables,
ordered/unordered lists, images (rendered as labelled placeholders because
the referenced PNGs are not shipped with the source file), and inline
**bold** / ==highlight== / `code` spans. Chinese text is bound to the
WenQuanYi Zen Hei font so it renders in both Word and the LibreOffice PDF.
"""
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

CJK_FONT = "WenQuanYi Zen Hei"
HL = RGBColor(0xB0, 0x00, 0x20)      # deep red for ==highlight==
GREY = RGBColor(0x66, 0x66, 0x66)
LINK = RGBColor(0x1A, 0x5F, 0xB4)

SRC, OUT = sys.argv[1], sys.argv[2]


def set_cjk(run):
    """Bind a run to a CJK-capable font for all script ranges."""
    run.font.name = CJK_FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), CJK_FONT)


# --- inline span parsing: **bold**, ==highlight==, `code` ---------------
TOKEN = re.compile(r"(\*\*.+?\*\*|==.+?==|`.+?`)")


def add_runs(paragraph, text, base_bold=False, base_color=None, size=None):
    for part in TOKEN.split(text):
        if not part:
            continue
        bold, color, code = base_bold, base_color, False
        inner = part
        if part.startswith("**") and part.endswith("**"):
            inner, bold = part[2:-2], True
        elif part.startswith("==") and part.endswith("=="):
            inner, bold, color = part[2:-2], True, HL
        elif part.startswith("`") and part.endswith("`"):
            inner, code = part[1:-1], True
        run = paragraph.add_run(inner)
        set_cjk(run)
        run.bold = bold
        if code:
            run.font.name = "Consolas"
            run._element.get_or_add_rPr().find(qn("w:rFonts")).set(qn("w:ascii"), "Consolas")
        if color is not None:
            run.font.color.rgb = color
        if size is not None:
            run.font.size = Pt(size)


def shade_cell(cell, hexcolor):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.makeelement(qn("w:shd"), {})
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexcolor)
    tcpr.append(shd)


# --- read + split front matter ------------------------------------------
raw = open(SRC, encoding="utf-8").read().split("\n")
front, body = [], raw
if raw and raw[0].strip() == "---":
    end = next(i for i in range(1, len(raw)) if raw[i].strip() == "---")
    front, body = raw[1:end], raw[end + 1:]

doc = Document()
style = doc.styles["Normal"]
style.font.name = CJK_FONT
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn("w:eastAsia"), CJK_FONT)

# --- title page from front matter ---------------------------------------
meta = {}
key = None
for line in front:
    m = re.match(r"^(\w+):\s*(.*)$", line)
    if m:
        key = m.group(1)
        meta[key] = m.group(2).strip()
    elif line.strip().startswith("-") and key:
        meta.setdefault(key + "_list", []).append(line.strip()[1:].strip())

title = meta.get("title", "Research Report").strip('"')
tp = doc.add_paragraph()
tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_runs(tp, title, base_bold=True, size=17)

for label in ("date", "analyst", "type", "confidence"):
    if label in meta and meta[label]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"{label}: {meta[label]}")
        set_cjk(r)
        r.font.size = Pt(9)
        r.font.color.rgb = GREY

if meta.get("sources_list"):
    doc.add_paragraph()
    sp = doc.add_paragraph()
    add_runs(sp, "**数据与信源 / Sources**", size=10)
    for s in meta["sources_list"]:
        b = doc.add_paragraph(style="List Bullet")
        add_runs(b, s.strip().strip('"'), size=8.5, base_color=GREY)

doc.add_page_break()


# --- table flushing ------------------------------------------------------
def flush_table(rows):
    if not rows:
        return
    rows = [r for r in rows if not re.match(r"^[\s|:\-]+$", r)]  # drop separator
    grid = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    ncol = max(len(r) for r in grid)
    grid = [r + [""] * (ncol - len(r)) for r in grid]
    t = doc.add_table(rows=len(grid), cols=ncol)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(grid):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            add_runs(p, val, base_bold=(i == 0), size=8.5)
            if i == 0:
                shade_cell(cell, "2F3B52")
                for run in p.runs:
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    doc.add_paragraph()


IMG = re.compile(r"^!\[\]?\(([^)]*)\)\s*$")
tbl_buf = []
i = 0
while i < len(body):
    line = body[i]
    stripped = line.strip()

    if "|" in line and stripped.startswith("|"):
        tbl_buf.append(line)
        i += 1
        continue
    elif tbl_buf:
        flush_table(tbl_buf)
        tbl_buf = []

    if not stripped:
        i += 1
        continue

    # images -> placeholder box
    m = IMG.match(stripped)
    if m:
        path = m.group(1)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"[ 图表占位 / figure: {path} ]")
        set_cjk(r)
        r.italic = True
        r.font.size = Pt(8.5)
        r.font.color.rgb = LINK
        ppr = p._p.get_or_add_pPr()
        pbdr = ppr.makeelement(qn("w:pBdr"), {})
        for edge in ("top", "bottom", "left", "right"):
            e = pbdr.makeelement(qn("w:" + edge), {})
            for k, v in (("val", "dashed"), ("sz", "6"), ("space", "6"), ("color", "AAAAAA")):
                e.set(qn("w:" + k), v)
            pbdr.append(e)
        ppr.append(pbdr)
        i += 1
        continue

    # headings
    hm = re.match(r"^(#{1,6})\s+(.*)$", stripped)
    if hm:
        level = len(hm.group(1))
        h = doc.add_heading(level=min(level, 4))
        h.text = ""
        add_runs(h, hm.group(2), base_bold=True)
        for run in h.runs:
            set_cjk(run)
            run.font.color.rgb = RGBColor(0x1A, 0x2A, 0x44)
        i += 1
        continue

    # blockquote
    if stripped.startswith(">"):
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Inches(0.3)
        add_runs(q, stripped.lstrip("> ").rstrip(), base_color=GREY, size=9.5)
        q.runs and setattr(q.runs[0].font, "italic", True)
        i += 1
        continue

    # horizontal rule
    if re.match(r"^-{3,}$", stripped):
        i += 1
        continue

    # ordered list
    om = re.match(r"^(\d+)\.\s+(.*)$", stripped)
    if om:
        p = doc.add_paragraph(style="List Number")
        add_runs(p, om.group(2))
        i += 1
        continue

    # unordered list / checkbox
    um = re.match(r"^[-*]\s+(.*)$", stripped)
    if um:
        txt = um.group(1)
        txt = re.sub(r"^\[ \]\s*", "☐ ", txt)
        txt = re.sub(r"^\[x\]\s*", "☑ ", txt)
        p = doc.add_paragraph(style="List Bullet")
        add_runs(p, txt)
        i += 1
        continue

    # plain paragraph
    p = doc.add_paragraph()
    add_runs(p, stripped)
    i += 1

if tbl_buf:
    flush_table(tbl_buf)

doc.save(OUT)
print("wrote", OUT)
