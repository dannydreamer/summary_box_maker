"""
Build a Word document with scenario "boxes" - a bordered box containing the
scenario title and full summary block, sized to fill half an A4 page.

Modes:
  --copies 1  -> one box on the page (default; the rest of the page is blank)
  --copies 2  -> two identical boxes stacked on one page (e.g. for printing
                 a sign for each of 2 simulation rooms running the same
                 scenario, then cutting the page in half)

Usage:
    python3 build_scenario_box_docx.py output.docx scenario.docx [--copies 1|2]

Multiple input files can be given; each produces its own page (or page-pair
if --copies 2).
"""

import sys
import argparse
import math
print(f"[build_scenario_box_docx] loaded from: {__file__}")

from docx import Document
from docx.shared import Cm, Pt, Emu, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from extract_scenario import extract_scenario


# ---- Page / box geometry -------------------------------------------------

PAGE_W = Cm(21)
PAGE_H = Cm(29.7)
MARGIN = Cm(1.5)
CONTENT_W = Emu(PAGE_W - 2 * MARGIN)
CONTENT_H = Emu(PAGE_H - 2 * MARGIN)

# A small reserved gap (between the two boxes + trailing paragraph) so that
# two boxes still fit on a single page without spilling onto a second one.
DOUBLE_RESERVE = Cm(2.0)
SPACER_HEIGHT = Cm(0.5)

BOX_H_SINGLE = Emu(CONTENT_H // 2)
BOX_H_DOUBLE = Emu((CONTENT_H - DOUBLE_RESERVE) // 2)

BORDER_COLOR = "1E2761"   # navy
FILL_COLOR = "FFFFFF"     # white
FONT_NAME = "Calibri"

CELL_MARGIN = Inches(0.4)

PARA_SPACE_AFTER_PT = 4     # space_after applied to each non-blank body paragraph
SPACER_FONT_PT = 10         # the small spacer between title and body
BLANK_LINE_PT = 6           # fixed small size for blank lines within the summary



# ---- XML helpers -----------------------------------------------------------

def fix_rtl_punctuation(text):
    """Append RLM at end of line so all trailing punctuation stays anchored to RTL context."""
    return text + "‏" if text.strip() else text


def set_rtl(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.insert(0, OxmlElement('w:bidi'))


def set_cell_border(cell, color=BORDER_COLOR, sz=16):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)
        borders.append(el)
    tcPr.append(borders)


def set_cell_shading(cell, fill=FILL_COLOR):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def set_row_height_exact(row, height):
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(int(height.twips)))
    trHeight.set(qn('w:hRule'), 'exact')
    trPr.append(trHeight)


def set_fixed_layout(table):
    tblPr = table._tbl.tblPr
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)


def set_run_size(run, pt):
    """Set font size and font name for both normal and complex-script (Hebrew) text."""
    run.font.size = Pt(pt)
    run.font.name = FONT_NAME
    rPr = run._r.get_or_add_rPr()
    # complex-script size (w:szCs) — used by Word for Hebrew/Arabic
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), str(int(pt * 2)))
    rPr.append(szCs)
    # complex-script font name (w:rFonts cs attribute)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:cs'), FONT_NAME)


def set_no_space(paragraph):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


# ---- Content sizing ---------------------------------------------------------

CPL_FACTOR = 0.58   # char width relative to pt; lower = larger fonts chosen
LH = 1.2            # line-height multiplier
TITLE_DELTA = 4     # title is this many pt larger than body


def _estimate_height(title, summary_lines, body_pt, box_inner_w_pt):
    """Estimate total content height in pt for a given body font size.

    Uses continuous (non-ceil) wrapping so the estimate scales smoothly
    with font size and doesn't plateau at integer line-count boundaries.
    """
    title_pt = body_pt + TITLE_DELTA

    cpl_title = max(1.0, box_inner_w_pt / (CPL_FACTOR * title_pt))
    n_title = max(1.0, len(title) / cpl_title)
    h = n_title * title_pt * LH
    h += SPACER_FONT_PT * LH

    cpl_body = max(1.0, box_inner_w_pt / (CPL_FACTOR * body_pt))
    total_chars = 0
    n_non_blank = 0
    for line in summary_lines:
        if line.strip():
            total_chars += len(line)
            n_non_blank += 1
        else:
            h += BLANK_LINE_PT * LH

    # continuous wrap estimate: at minimum one rendered line per paragraph
    wrapped_lines = max(float(n_non_blank), total_chars / cpl_body)
    h += wrapped_lines * body_pt * LH + n_non_blank * PARA_SPACE_AFTER_PT

    return h


def compute_sizes(title, summary_lines, box_height):
    """Pick the largest body font that fills (but doesn't overflow) the box."""
    box_inner_w_pt = CONTENT_W.pt - CELL_MARGIN.pt * 2
    available_h = box_height.pt * 0.88 - CELL_MARGIN.pt

    total_chars = sum(len(l) for l in summary_lines if l.strip())
    n_lines = sum(1 for l in summary_lines if l.strip())
    print(f"[sizing] title={len(title)} chars | body={total_chars} chars across {n_lines} non-blank lines | box_w={box_inner_w_pt:.0f}pt available_h={available_h:.1f}pt")
    for body_pt in range(40, 7, -1):
        h = _estimate_height(title, summary_lines, body_pt, box_inner_w_pt)
        if h <= available_h:
            title_pt = body_pt + TITLE_DELTA
            print(f"[sizing] body={body_pt}pt title={title_pt}pt  estimated_h={h:.1f}")
            return float(title_pt), float(body_pt)

    return float(9 + TITLE_DELTA), 9.0


# ---- Box construction ---------------------------------------------------------

def add_box(doc, title, summary, box_height):
    table = doc.add_table(rows=1, cols=1)
    table.style = None
    set_fixed_layout(table)
    table.autofit = False

    row = table.rows[0]
    set_row_height_exact(row, box_height)

    cell = row.cells[0]
    cell.width = CONTENT_W
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    set_cell_border(cell)
    set_cell_shading(cell)

    summary_lines = summary.split("\n")
    title_pt, body_pt = compute_sizes(title, summary_lines, box_height)

    box_inner_w_pt = CONTENT_W.pt - CELL_MARGIN.pt * 2
    content_h = _estimate_height(title, summary_lines, body_pt, box_inner_w_pt)
    cell_h = box_height.pt
    top_pad_pt = 4.0
    if content_h < cell_h * 0.65:
        top_pad_pt = min((cell_h - content_h) / 2, cell_h * 0.25)

    # Use the cell's default paragraph as a tiny no-content opener
    p_top = cell.paragraphs[0]
    set_no_space(p_top)
    p_top.add_run("").font.size = Pt(1)

    # Title paragraph - apply the vertical centering pad as space_before
    p_title = cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl(p_title)
    set_no_space(p_title)
    p_title.paragraph_format.space_before = Pt(top_pad_pt)
    run = p_title.add_run(fix_rtl_punctuation(title))
    run.bold = True
    run.underline = True
    set_run_size(run, title_pt)

    # Small spacer
    p_spacer = cell.add_paragraph()
    set_no_space(p_spacer)
    sp_run = p_spacer.add_run("")
    set_run_size(sp_run, SPACER_FONT_PT)

    try:
        center_from = summary_lines.index("")
    except ValueError:
        center_from = len(summary_lines)

    for idx, line in enumerate(summary_lines):
        p = cell.add_paragraph()
        set_rtl(p)
        set_no_space(p)
        if idx >= center_from:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(fix_rtl_punctuation(line) if line.strip() else "")
        if line.strip():
            p.paragraph_format.space_after = Pt(PARA_SPACE_AFTER_PT)
            set_run_size(run, body_pt)
        else:
            set_run_size(run, BLANK_LINE_PT)

    return table


def remove_paragraph(paragraph):
    p = paragraph._p
    p.getparent().remove(p)


def build_doc(output_path, jobs):
    """jobs: list of (path_or_bytesio, copies) tuples.
    output_path may be a file path string or a BytesIO object."""
    doc = Document()

    section = doc.sections[0]
    section.page_width = PAGE_W
    section.page_height = PAGE_H
    section.left_margin = MARGIN
    section.right_margin = MARGIN
    section.top_margin = MARGIN
    section.bottom_margin = MARGIN

    for job_index, (path, copies) in enumerate(jobs):
        data = extract_scenario(path)
        name = data["title"] or ""
        title = f"תרחיש {job_index + 1}: {name}" if name else f"תרחיש {job_index + 1}"
        summary = data["summary"] or ""

        box_height = BOX_H_DOUBLE if copies == 2 else BOX_H_SINGLE

        for i in range(copies):
            add_box(doc, title, summary, box_height)
            if i < copies - 1:
                # Sized spacer between stacked boxes on the same page
                p = doc.add_paragraph()
                set_no_space(p)
                run = p.add_run("")
                run.font.size = Pt(round(SPACER_HEIGHT.pt / 1.2))

        # One paragraph must follow the last table in the body. For all but
        # the last job, give it page_break_before so the next job starts on
        # a fresh page (this single paragraph satisfies both roles - no
        # extra blank page).
        trailing = doc.add_paragraph()
        set_no_space(trailing)
        if job_index < len(jobs) - 1:
            trailing.paragraph_format.page_break_before = True
        r = trailing.add_run("")
        r.font.size = Pt(1)

    doc.save(output_path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("output")
    parser.add_argument("inputs", nargs="+")
    parser.add_argument("--copies", type=int, default=1, choices=[1, 2])
    args = parser.parse_args()

    jobs = [(p, args.copies) for p in args.inputs]
    build_doc(args.output, jobs)
    print(f"Wrote {args.output}: {len(jobs)} page(s), {args.copies} box(es) per page")
