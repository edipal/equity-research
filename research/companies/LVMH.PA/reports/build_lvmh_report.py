#!/usr/bin/env python3
"""
Task 5 — Assemble Institutional Initiating Coverage Report (.docx) for LVMH SE (MC.PA / LVMH.PA).

Reads dynamically from:
  - research/companies/LVMH.PA/models/LVMH.PA_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/LVMH.PA/data/model_summary.json
  - research/companies/LVMH.PA/data/source_log.json
  - research/companies/LVMH.PA/reports/LVMH.PA_Research_Document_2026-11-30.md
  - research/companies/LVMH.PA/reports/LVMH.PA_Valuation_Analysis_2026-11-30.md
  - research/companies/LVMH.PA/thesis.md
  - research/companies/LVMH.PA/reports/charts/*.png (all 20 300 DPI charts)
"""
import json
import os
import re
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = "/home/antigravity/edipal/equity-research/research/companies/LVMH.PA"
MODEL_PATH = os.path.join(ROOT, "models", "LVMH.PA_Financial_Model_2026-11-30.xlsx")
SUMMARY_PATH = os.path.join(ROOT, "data", "model_summary.json")
SRC_LOG_PATH = os.path.join(ROOT, "data", "source_log.json")
RES_MD_PATH = os.path.join(ROOT, "reports", "LVMH.PA_Research_Document_2026-11-30.md")
VAL_MD_PATH = os.path.join(ROOT, "reports", "LVMH.PA_Valuation_Analysis_2026-11-30.md")
THESIS_MD_PATH = os.path.join(ROOT, "thesis.md")
CHARTS_DIR = os.path.join(ROOT, "reports", "charts")
OUT_DOCX = os.path.join(ROOT, "reports", "LVMH.PA_Initiation_Report_2026-11-30.docx")

with open(SUMMARY_PATH) as f:
    MS = json.load(f)
with open(SRC_LOG_PATH) as f:
    SRC_LOG = json.load(f)

WB = openpyxl.load_workbook(MODEL_PATH, data_only=True)
BASE = MS["base"]
FY = BASE["fy25_fy30"]

# Colors
C_NAVY_HEX = "1B365D"
C_GOLD_HEX = "C5A059"
C_STEEL_HEX = "3B6E8C"
C_SUBHDR_HEX = "E8EEF5"
C_ZEBRA_HEX = "F8FAFC"
C_RED_BG_HEX = "FEF2F2"
C_GREEN_BG_HEX = "ECFDF5"
C_BORDER_HEX = "CBD5E1"

RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_GOLD = RGBColor(0x9A, 0x72, 0x28)
RGB_SLATE = RGBColor(0x47, 0x55, 0x69)
RGB_DARK = RGBColor(0x0F, 0x17, 0x2A)
RGB_GREEN = RGBColor(0x1E, 0x7B, 0x4E)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=C_BORDER_HEX, inside_h=True, inside_v=False, outer_tb=True):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    spec = {
        "top": ("single", "6", C_NAVY_HEX) if outer_tb else ("none", "0", "auto"),
        "bottom": ("single", "8", C_NAVY_HEX) if outer_tb else ("none", "0", "auto"),
        "left": ("none", "0", "auto"),
        "right": ("none", "0", "auto"),
        "insideH": ("single", "4", color) if inside_h else ("none", "0", "auto"),
        "insideV": ("single", "4", color) if inside_v else ("none", "0", "auto"),
    }
    for side, (val, sz, col) in spec.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), col)
        borders.append(el)
    tblPr.append(borders)


def remove_table_borders(table):
    set_table_borders(table, inside_h=False, inside_v=False, outer_tb=False)


def set_col_widths_fixed(table, widths_in):
    table.autofit = False
    tblPr = table._tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
    total_dxa = int(sum(widths_in) * 1440)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblGrid = table._tbl.tblGrid
    for old in list(tblGrid):
        tblGrid.remove(old)
    for w in widths_in:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w * 1440)))
        tblGrid.append(gc)
    for row in table.rows:
        for j, w in enumerate(widths_in):
            tcPr = row.cells[j]._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(w * 1440)}" w:type="dxa"/>'))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text, url, font_size=8.5, color_hex="1D4ED8"):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_toc_field(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)
    return p


def strip_latex_tokens(text):
    """Clean any LaTeX math delimiters into crisp institutional Unicode text."""
    s = text
    s = s.replace("$R_f$", "Rf").replace("$K_e$", "Ke").replace("$K_d$", "Kd")
    s = s.replace("$K_e = R_f + \\beta \\times \\text{ERP}$", "Ke = Rf + Beta × ERP")
    s = s.replace("$K_d \\times (1 - T)$", "Kd × (1 - T)")
    s = s.replace("$\\beta$", "Beta").replace("$g$", "g").replace("$t = 5.0$", "t = 5.0").replace("$t$", "t")
    s = s.replace("$T$", "T").replace("$E / (E + D)$", "E / (E + D)").replace("$D / (E + D)$", "D / (E + D)")
    s = s.replace("$UFCF_{2030E} \\times (1+g) / (\\text{WACC} - g)$", "UFCF_2030E × (1 + g) / (WACC - g)")
    s = re.sub(r"\$([^$]+)\$", r"\1", s)
    return s


def add_rich_runs(paragraph, text, font_size=9.5, base_color=RGB_DARK, base_bold=False, base_italic=False):
    """Parse **bold**, *italic*, and `code` cleanly with zero raw markdown markers left behind."""
    text = strip_latex_tokens(text)
    pattern = re.compile(r"(\*\*.*?\*\*|\*[^*]+?\*|`[^`]+?`)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        bold = base_bold
        italic = base_italic
        content = part
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            bold = True
            content = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            italic = True
            content = part[1:-1]
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            content = part[1:-1]
        r = paragraph.add_run(content)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = base_color


def add_section_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = doc.styles[f"Heading {level}"]
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{C_NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(14.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    else:
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.bold = True
        r.font.color.rgb = RGB_GOLD
    return p


def add_body_p(doc, text, space_after=4.5, font_size=9.5, italic=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_rich_runs(p, text, font_size=font_size, base_color=color, base_italic=italic)
    return p


def add_bullet_p(doc, text, bullet="■ ", font_size=9.2, space_after=3.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY if bullet == "■ " else RGB_GOLD
    add_rich_runs(p, text, font_size=font_size, base_color=RGB_DARK)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, font_size=8.2, bold_last=False, highlight_rows=None):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, C_NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        add_rich_runs(p, str(h), font_size=font_size, base_color=RGB_WHITE, base_bold=True)

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        set_row_cant_split(row)
        is_tot = (bold_last and i == len(rows) - 1) or (i in highlight_rows)
        fill = C_SUBHDR_HEX if is_tot else (C_ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, str(val), font_size=font_size, base_color=RGB_NAVY if is_tot else RGB_DARK, base_bold=is_tot)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart_figure(doc, filename, fig_num, caption, width_in=5.85):
    path = os.path.join(CHARTS_DIR, filename)
    if not os.path.exists(path):
        print(f"WARNING: Missing chart {path}")
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(path, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.5)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.5)
    r2.font.italic = True
    r2.font.color.rgb = RGB_SLATE


def render_markdown_section(doc, md_text, heading_offset=1, skip_sections=None, chart_injections=None):
    """Render clean markdown prose/tables/bullets into Word with zero raw markdown tokens."""
    skip_sections = skip_sections or set()
    chart_injections = chart_injections or {}
    lines = md_text.splitlines()
    i = 0
    skipping = False
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("# ") and heading_offset >= 1:
            # Skip document H1 title & metadata header block
            i += 1
            continue
        if line.startswith("**DRAFT") or line.startswith("**Author:") or line.startswith("**Report Date:") or line.startswith("**Exchange /") or line.startswith("**Rating:") or line.startswith("**Market Capitalization") or line.startswith("**WACC:") or line.startswith("**Model Companion:"):
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            skipping = any(s.lower() in title.lower() for s in skip_sections)
            if not skipping:
                add_section_heading(doc, title, level=min(heading_offset + 1, 3))
                # Check chart injection right after heading if keyed as "BEFORE:<key>"
                for k, (fn, fnum, cap) in chart_injections.items():
                    if k.startswith("AFTER_HDR:") and k.split(":", 1)[1].lower() in title.lower():
                        add_chart_figure(doc, fn, fnum, cap)
            i += 1
            continue
        if skipping:
            i += 1
            continue
        if line.startswith("### "):
            sub = line[4:].strip()
            add_section_heading(doc, sub, level=3)
            for k, (fn, fnum, cap) in chart_injections.items():
                if k.startswith("AFTER_SUB:") and k.split(":", 1)[1].lower() in sub.lower():
                    add_chart_figure(doc, fn, fnum, cap)
            i += 1
            continue
        if line.startswith("> "):
            # Callout box
            quote_txt = line[2:].strip()
            tbl = doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.rows[0].cells[0]
            set_cell_shading(cell, C_SUBHDR_HEX)
            set_cell_margins(cell, top=65, bottom=65, left=110, right=110)
            tcPr = cell._tc.get_or_add_tcPr()
            tcPr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="24" w:color="{C_NAVY_HEX}"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tcBorders>'))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, quote_txt, font_size=9.0, base_color=RGB_NAVY)
            doc.add_paragraph().paragraph_format.space_after = Pt(3)
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", tl.strip().strip("|"))]
                if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                    continue
                parsed.append(cells)
            if len(parsed) >= 2:
                hdr = parsed[0]
                ncols = len(hdr)
                body = [(r + [""] * ncols)[:ncols] for r in parsed[1:]]
                # Decide right_align_from cleanly
                ra = 1 if ncols <= 8 else 2
                if any("Period" in hdr[0] or "Competitor" in hdr[0] or "Target Date" in hdr[0] for _ in [0]):
                    ra = 3 if ncols >= 6 else 99
                if "Source ID" in hdr[0]:
                    ra = 99
                bold_last = any(w in body[-1][0].lower() for w in ["total", "blended", "lvmh (subject)", "headline"])
                add_styled_table(doc, hdr, body, right_align_from=ra, font_size=7.8 if ncols >= 7 else 8.3, bold_last=bold_last)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            bullet = "• " if line.startswith("- ") else "▪ "
            add_bullet_p(doc, txt, bullet=bullet, font_size=9.2)
            i += 1
            continue
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            add_body_p(doc, line.strip("*"), space_after=4, font_size=8.2, italic=True, color=RGB_SLATE)
            i += 1
            continue
        add_body_p(doc, line, space_after=4.5, font_size=9.4)
        i += 1


def build_report():
    doc = Document()

    # Page setup: Letter, clean 0.65" margins
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.60)
        sec.right_margin = Inches(0.60)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("LVMH Moët Hennessy Louis Vuitton SE (MC.PA / LVMH.PA)  |  Initiating Coverage  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.color.rgb = RGB_SLATE

        # Running footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("November 30, 2026  |  BUY — Target Price: €515.00  |  Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = RGB_SLATE
        rf_pg = ftr.add_run()
        rf_pg.font.name = "Calibri"
        rf_pg.font.size = Pt(7.8)
        rf_pg.font.color.rgb = RGB_SLATE
        add_page_number_field(rf_pg)

    # Set base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET (FITS SINGLE PAGE!)
    # ==========================================================================
    # 1. Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_draft = t_draft.rows[0].cells[0]
    c_draft.width = Inches(7.3)
    set_cell_shading(c_draft, C_RED_BG_HEX)
    set_cell_margins(c_draft, top=35, bottom=35, left=80, right=80)
    remove_table_borders(t_draft)
    p_d = c_draft.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0)
    p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = RGB_RED

    # 2. Masthead Navy Banner
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_mast)
    set_col_widths_fixed(t_mast, [5.25, 2.05])
    cm0, cm1 = t_mast.rows[0].cells[0], t_mast.rows[0].cells[1]
    set_cell_shading(cm0, C_NAVY_HEX)
    set_cell_shading(cm1, C_NAVY_HEX)
    set_cell_margins(cm0, top=65, bottom=65, left=95, right=50)
    set_cell_margins(cm1, top=65, bottom=65, left=50, right=95)

    p_m0 = cm0.paragraphs[0]
    p_m0.paragraph_format.space_after = Pt(1)
    r = p_m0.add_run("INITIATING COVERAGE  |  EUROPEAN LUXURY GOODS\n")
    r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.bold = True; r.font.color.rgb = RGBColor(0xE8, 0xC9, 0x82)
    r2 = p_m0.add_run("LVMH Moët Hennessy Louis Vuitton SE")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.8); r2.font.bold = True; r2.font.color.rgb = RGB_WHITE
    p_m0b = cm0.add_paragraph()
    p_m0b.paragraph_format.space_before = Pt(1); p_m0b.paragraph_format.space_after = Pt(0)
    r3 = p_m0b.add_run("Euronext Paris: MC.PA  [Coverage Ticker: LVMH.PA]  |  IFRS (EUR, €)")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.5); r3.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    p_m1 = cm1.paragraphs[0]
    p_m1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_m1.paragraph_format.space_after = Pt(0)
    r4 = p_m1.add_run("November 30, 2026\n")
    r4.font.name = "Calibri"; r4.font.size = Pt(9.2); r4.font.bold = True; r4.font.color.rgb = RGB_WHITE
    r5 = p_m1.add_run("Market Close: Nov 27, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r5.font.name = "Calibri"; r5.font.size = Pt(7.5); r5.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(2); sp1.paragraph_format.space_after = Pt(2)

    # 3. Tear Sheet Two-Column Grid (Left: Rating + Snapshot + Fig 1 | Right: Thesis + 4 Bullets + FY24-28 Table)
    t_grid = doc.add_table(rows=1, cols=2)
    t_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_grid)
    set_col_widths_fixed(t_grid, [2.55, 4.75])
    c_left, c_right = t_grid.rows[0].cells[0], t_grid.rows[0].cells[1]
    set_cell_margins(c_left, top=0, bottom=0, left=0, right=85)
    set_cell_margins(c_right, top=0, bottom=0, left=75, right=0)

    # Shrink default empty top paragraph in left cell so Rating Box aligns flush with right headline
    p_top_l = c_left.paragraphs[0]
    p_top_l.paragraph_format.space_before = Pt(0); p_top_l.paragraph_format.space_after = Pt(0)
    r_tl = p_top_l.add_run(""); r_tl.font.size = Pt(1)

    # --- LEFT COLUMN: Rating Box ---
    t_rat = c_left.add_table(rows=2, cols=2)
    remove_table_borders(t_rat)
    set_col_widths_fixed(t_rat, [1.10, 1.32])
    for row in t_rat.rows:
        set_row_cant_split(row)
    c_r00, c_r01 = t_rat.rows[0].cells[0], t_rat.rows[0].cells[1]
    c_r10, c_r11 = t_rat.rows[1].cells[0], t_rat.rows[1].cells[1]
    for cc in (c_r00, c_r01, c_r10, c_r11):
        set_cell_shading(cc, C_GREEN_BG_HEX)
        set_cell_margins(cc, top=35, bottom=35, left=45, right=45)
    p = c_r00.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
    rr = p.add_run("RATING\n"); rr.font.size = Pt(7.2); rr.font.bold = True; rr.font.color.rgb = RGB_SLATE
    rr2 = p.add_run("BUY"); rr2.font.size = Pt(15.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_GREEN

    p = c_r01.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p.paragraph_format.space_after = Pt(0)
    rr = p.add_run("12M TARGET PRICE\n"); rr.font.size = Pt(7.2); rr.font.bold = True; rr.font.color.rgb = RGB_SLATE
    rr2 = p.add_run("€515.00"); rr2.font.size = Pt(15.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_NAVY

    p = c_r10.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
    rr = p.add_run("Price: "); rr.font.size = Pt(7.6); rr.font.color.rgb = RGB_SLATE
    rr2 = p.add_run("€400.95"); rr2.font.size = Pt(8.0); rr2.font.bold = True; rr2.font.color.rgb = RGB_DARK

    p = c_r11.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p.paragraph_format.space_after = Pt(0)
    rr2 = p.add_run("+28.4% (+31.7% TR)"); rr2.font.size = Pt(7.6); rr2.font.bold = True; rr2.font.color.rgb = RGB_GREEN

    # --- LEFT COLUMN: Market Data Snapshot Table ---
    p_sp = c_left.add_paragraph(); p_sp.paragraph_format.space_before = Pt(5); p_sp.paragraph_format.space_after = Pt(2)
    r_sh = p_sp.add_run("KEY MARKET & VALUATION DATA")
    r_sh.font.size = Pt(8.2); r_sh.font.bold = True; r_sh.font.color.rgb = RGB_NAVY

    snap_rows = [
        ("52-Week Range", "€375.65 – €643.80"),
        ("Diluted Shares (H1-26)", "494.96M"),
        ("Market Cap (Diluted)", "€198,453M (€198.5B)"),
        ("Enterprise Value (Ex-Lease)", "€213,526M (€213.5B)"),
        ("Net Financial Debt (H1-26)", "€8,245M (0.41x EBITDA)"),
        ("Economic NCI (Incl. Put)", "€8,015M"),
        ("FY26E Dividend / Yield", "€13.00 / 3.24%"),
        ("WACC / Terminal Growth", "8.44% / 3.00%"),
        ("LTM EV/EBITDA | P/E", "10.5x | 18.2x"),
        ("FY27E EV/EBITDA | P/E", "9.6x | 15.9x"),
        ("Bear / Base / Bull DCF", "€336 / €503 / €662"),
        ("EUR / USD Spot (Nov 27)", "1.0972"),
    ]
    t_sn = c_left.add_table(rows=len(snap_rows), cols=2)
    set_table_borders(t_sn, inside_h=True, inside_v=False, outer_tb=True)
    set_col_widths_fixed(t_sn, [1.24, 1.18])
    for idx, (k, v) in enumerate(snap_rows):
        row = t_sn.rows[idx]
        set_row_cant_split(row)
        fill = C_ZEBRA_HEX if idx % 2 == 1 else "FFFFFF"
        for j, txt in enumerate([k, v]):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=22, bottom=22, left=30, right=30)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j == 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(7.4)
            r.font.bold = (j == 1)
            r.font.color.rgb = RGB_NAVY if j == 1 else RGB_DARK

    # --- LEFT COLUMN: Compact Figure 1 Stock Chart ---
    p_fig1 = c_left.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(6); p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(os.path.join(CHARTS_DIR, "chart_01_stock_price_performance.png"), width=Inches(2.40))
    p_f1c = c_left.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_before = Pt(0); p_f1c.paragraph_format.space_after = Pt(0)
    rf1c = p_f1c.add_run("Figure 1: MC.PA vs. CAC 40 & STOXX 600 (2Y Indexed)")
    rf1c.font.size = Pt(6.8); rf1c.font.italic = True; rf1c.font.color.rgb = RGB_SLATE

    # --- RIGHT COLUMN: Investment Headline & 4 Quantified Bullets ---
    p_hl = c_right.paragraphs[0]
    p_hl.paragraph_format.space_before = Pt(0); p_hl.paragraph_format.space_after = Pt(3.5)
    rhl = p_hl.add_run("Trough Multiple Meets Multi-Division Inflection; Initiating BUY at €515")
    rhl.font.name = "Calibri"; rhl.font.size = Pt(11.5); rhl.font.bold = True; rhl.font.color.rgb = RGB_NAVY

    p_intro = c_right.add_paragraph()
    p_intro.paragraph_format.space_before = Pt(0); p_intro.paragraph_format.space_after = Pt(4)
    p_intro.paragraph_format.line_spacing = 1.05
    add_rich_runs(
        p_intro,
        "We initiate coverage of **LVMH Moët Hennessy Louis Vuitton SE (MC.PA / LVMH.PA)** with a **BUY** rating and **€515.00** 12-month target price (**+28.4%** price upside; **+31.7%** total return incl. 3.2% dividend yield). Down **-37.7%** from its 52-week high (€643.80), the world's premier luxury compounder trades at **10.5x LTM EV/Economic EBITDA** and **15.9x FY27E P/E** — pricing in near-Bear stagnation while overlooking a multi-division inflection, portfolio pruning, and 104%+ Operating FCF conversion.",
        font_size=8.3
    )

    tear_bullets = [
        "**Four of Five Divisions Already Positive in 9M 2026:** Despite China F&LG softness (-5% Q3 organic), Selective Retailing (+8% Q3 on Sephora), Watches & Jewelry (+6% on Tiffany/Bulgari), Wines & Spirits (+6% Q3, +11% H1 PRO turnaround), and Perfumes & Cosmetics (+1%) have all inflected positive, keeping Group organic growth positive for five consecutive quarters.",
        "**Portfolio Pruning Unlocks Structural Margin Accretion:** Divesting Marc Jacobs ($850M, closed Sept 1, 2026), DFS Greater China (Jan 2026), DFS LAX/SFO/Okinawa, and Patou strips out travel-retail losses and exposes Sephora's double-digit margin engine — lifting consolidated PRO margin from 22.0% (FY25A) toward 24.8% by FY30E (+280 bps).",
        "**Generational Creative Reset Catalyzes 2027–2028 F&LG Recovery:** New creative leaders across Christian Dior (Jonathan Anderson), Celine (Michael Rider), Loewe (McCollough & Hernandez), Givenchy (Sarah Burton), and Fendi (Maria Grazia Chiuri) plus La Beauté Louis Vuitton and moderated pricing position F&LG for a 2027 volume re-acceleration.",
        "**Fortress Cash Conversion & 4-to-1 Asymmetric Skew:** Operating FCF APM rose +8.2% to €11.3B in FY25A (104% net profit conversion; Net Financial Debt 0.41x EBITDA). Trading at a 23% EV/EBITDA discount to peers (13.7x), Bull upside (€662, +65.2%) outweighs Bear downside (€336, -16.1%) by >4:1. Key risks: China F&LG slump, U.S./EU tariffs, French tax surtax, and Arnault succession.",
    ]
    for btxt in tear_bullets:
        pb = c_right.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.13)
        pb.paragraph_format.first_line_indent = Inches(-0.11)
        pb.paragraph_format.space_before = Pt(0); pb.paragraph_format.space_after = Pt(2.8)
        pb.paragraph_format.line_spacing = 1.05
        rb = pb.add_run("■ "); rb.font.size = Pt(7.9); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
        add_rich_runs(pb, btxt, font_size=8.0)

    # --- RIGHT COLUMN: Compact FY24A-FY28E Financial Table (FIXED WIDTHS = 4.60") ---
    p_ft = c_right.add_paragraph()
    p_ft.paragraph_format.space_before = Pt(3.5); p_ft.paragraph_format.space_after = Pt(2)
    rft = p_ft.add_run("KEY FINANCIAL SUMMARY (IFRS, €M EXCEPT PER-SHARE & MULTIPLES)")
    rft.font.size = Pt(8.0); rft.font.bold = True; rft.font.color.rgb = RGB_NAVY

    c_idx = [1, 2, 5, 6, 7]
    f_hdrs = ["Metric", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    f_widths = [1.65, 0.59, 0.59, 0.59, 0.59, 0.59]  # Sum = 4.60" fits cleanly inside 4.75" right col!
    f_rows = [
        ["Revenue (€M)"] + [f"{FY['revenue'][i]:,.0f}" for i in c_idx],
        ["YoY Growth (%)"] + [f"{FY['rev_growth'][i]*100:+.1f}%" for i in c_idx],
        ["Gross Margin (%)"] + [f"{FY['gross_margin'][i]*100:.1f}%" for i in c_idx],
        ["Recurring EBIT / PRO (€M)"] + [f"{FY['pro'][i]:,.0f}" for i in c_idx],
        ["PRO Margin (%)"] + [f"{FY['pro_margin'][i]*100:.1f}%" for i in c_idx],
        ["Economic EBITDA (€M)"] + [f"{FY['econ_ebitda'][i]:,.0f}" for i in c_idx],
        ["Net Profit, Group (€M)"] + [f"{FY['net_income_group'][i]:,.0f}" for i in c_idx],
        ["Diluted EPS (€)"] + [f"€{FY['diluted_eps'][i]:.2f}" for i in c_idx],
        ["Operating FCF APM (€M)"] + [f"{FY['op_fcf_apm'][i]:,.0f}" for i in c_idx],
        ["EV / Econ. EBITDA (x)"] + [f"{BASE['current_ev']/FY['econ_ebitda'][i]:.1f}x" for i in c_idx],
        ["P/E at €400.95 (x)"] + [f"{BASE['current_price']/FY['diluted_eps'][i]:.1f}x" for i in c_idx],
    ]
    t_fs = c_right.add_table(rows=1 + len(f_rows), cols=6)
    set_table_borders(t_fs, inside_h=True, inside_v=False, outer_tb=True)
    set_col_widths_fixed(t_fs, f_widths)
    for j, h in enumerate(f_hdrs):
        cell = t_fs.rows[0].cells[j]
        set_cell_shading(cell, C_NAVY_HEX)
        set_cell_margins(cell, top=22, bottom=22, left=20, right=20)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(0)
        add_rich_runs(p, h, font_size=7.2, base_color=RGB_WHITE, base_bold=True)
    for i, rdata in enumerate(f_rows):
        row = t_fs.rows[1 + i]
        set_row_cant_split(row)
        is_hl = i in (0, 3, 7, 8)
        fill = C_SUBHDR_HEX if is_hl else (C_ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=18, bottom=18, left=20, right=20)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, val, font_size=7.1, base_color=RGB_NAVY if is_hl else RGB_DARK, base_bold=is_hl)

    p_src1 = c_right.add_paragraph()
    p_src1.paragraph_format.space_before = Pt(3); p_src1.paragraph_format.space_after = Pt(0)
    p_src1.paragraph_format.line_spacing = 1.02
    rs1 = p_src1.add_run("Sources: LVMH Audited FY25 Financial Documents (Jan 27, 2026), H1 2026 PR (Jul 27, 2026), Q3 2026 Release (Oct 12, 2026), Yahoo Finance (Nov 27, 2026), Analyst Model. Standard Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%.")
    rs1.font.size = Pt(6.5); rs1.font.italic = True; rs1.font.color.rgb = RGB_SLATE

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE REPORT ROADMAP
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    add_body_p(doc, "Note: Right-click the Table of Contents field in Microsoft Word or LibreOffice Writer and select 'Update Field' to refresh exact dynamic page numbers if edited.", font_size=8.3, italic=True, color=RGB_SLATE)
    add_toc_field(doc)

    add_section_heading(doc, "Report Roadmap & Analytical Scope", level=2)
    roadmap_rows = [
        ["Section 1", "Investment Thesis, Catalysts & Disconfirming Evidence", "5-pillar BUY thesis, quarterly inflection proof points, catalyst calendar, bear triggers"],
        ["Section 2", "Company 101: Operations, History, Management & Industry", "75 Maisons, 5 business groups, executive bios, Bain/Altagamma 2026 TAM, 8 peers, 12 risks"],
        ["Section 3", "Financial Analysis, 3-Statement Projections & Scenarios", "FY23A–FY30E IS/BS/CF tables, segment & geographic forecasts, Bear/Base/Bull trajectories"],
        ["Section 4", "Multi-Methodology Valuation & Peer Benchmarking", "EUR Gross-Debt WACC (8.44%), DCF (€503.36), 5×5 sensitivities, 7 luxury comps, €515 Target"],
        ["Appendix A", "IFRS 16 & Minority Interest Accounting Methodology", "Ex-Lease EV symmetry, Economic EBITDA reconciliation, Diageo 34% MH put option treatment"],
        ["Appendix B", "Primary Source Log & Verified Hyperlinks", "Audited LVMH filings, regulated releases, peer filings, sovereign rates & market data"],
        ["Appendix C", "Disclosures, Rating System & Important Disclaimers", "Standardized rating definitions, draft review disclaimer, conflict disclosures"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Analytical Deliverables"], roadmap_rows, col_widths=[1.0, 2.7, 3.6], right_align_from=99, font_size=8.3)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis, Catalysts & Key Debate", level=1)
    with open(THESIS_MD_PATH) as f:
        thesis_md = f.read()
    render_markdown_section(
        doc, thesis_md, heading_offset=1,
        skip_sections={"Thesis Revision Log"},
        chart_injections={
            "AFTER_SUB:Five Core Thesis Pillars": ("chart_06_quarterly_organic_growth.png", 2, "Quarterly Organic Revenue Growth by Business Group (Q1 2025 – Q3 2026): Four of Five Divisions Inflecting Positive"),
            "AFTER_HDR:Disconfirming Evidence": ("chart_14_scenario_valuation_skew.png", 3, "Bear / Base / Bull & Probability-Weighted Valuation Skew vs. Current €400.95 Share Price"),
        }
    )

    # ==========================================================================
    # SECTION 2: COMPANY 101 (COMPLETE TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business Model, Management, Industry & Risks", level=1)
    with open(RES_MD_PATH) as f:
        res_md = f.read()
    render_markdown_section(
        doc, res_md, heading_offset=1,
        skip_sections={"Primary Data Sources"},
        chart_injections={
            "AFTER_HDR:Executive Summary": ("chart_02_revenue_pro_trajectory.png", 4, "LVMH 10-Year Consolidated Revenue & PRO Margin Trajectory (FY2021A–FY2030E)"),
            "AFTER_SUB:Revenue & Profit Disaggregation": ("chart_03_revenue_by_product_stacked_area.png", 5, "Consolidated Revenue by Business Group — Stacked Area (FY2023A–FY2030E)"),
            "AFTER_SUB:Geographic Footprint": ("chart_04_revenue_by_geography_stacked_bar.png", 6, "Consolidated Revenue by Geographic Region — Stacked Bar (FY2023A–FY2030E)"),
            "AFTER_SUB:4.1 Fashion": ("chart_05_business_group_pro_mix.png", 7, "Business Group Operating Profit (PRO) & Margin Expansion: FY2025A vs. FY2030E"),
            "AFTER_SUB:4.5 Wines": ("chart_08_wines_spirits_volumes.png", 8, "Wines & Spirits (Moët Hennessy) Cyclical Trough & Margin Recovery Trajectory"),
            "AFTER_HDR:6. Industry Overview": ("chart_15_luxury_tam_evolution.png", 9, "Global Luxury Industry TAM & Personal Luxury Goods Evolution (Bain/Altagamma Fall 2026)"),
        }
    )

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, 3-STATEMENT PROJECTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, 3-Statement Projections & Scenario Modeling", level=1)
    add_body_p(
        doc,
        "Our integrated 3-statement IFRS financial model (`LVMH.PA_Financial_Model_2026-11-30.xlsx`, 1,537 live formulas, 0 errors, exact 0.00 balance sheet and cash flow tie-outs across Bear, Base, and Bull cases) projects LVMH's financial performance from FY2026E through FY2030E anchored on audited FY2023A–FY2025A annual statements, H1 2026A condensed statements, and Q3 / 9M 2026A revenue actuals."
    )

    # 3.1 Consolidated Income Statement Table (FY23A-FY30E)
    add_section_heading(doc, "3.1 Consolidated Income Statement (IFRS, FY2023A–FY2030E Base Case)", level=2)
    is_idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    is_hdrs = ["IFRS Income Statement (€M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_ws = WB["Income Statement"]
    is_col_map = [2, 3, 4, 7, 8, 9, 10, 11]

    def get_row_fmt(ws, row, fmt_fn):
        return [fmt_fn(ws.cell(row, c).value) for c in is_col_map]

    is_rows = [
        ["Total Revenue"] + get_row_fmt(is_ws, 6, lambda v: f"{v:,.0f}"),
        ["YoY Revenue Growth (%)"] + ["—" if c == 2 else f"{is_ws.cell(7, c).value*100:+.1f}%" for c in is_col_map],
        ["Gross Profit"] + get_row_fmt(is_ws, 9, lambda v: f"{v:,.0f}"),
        ["Gross Margin (%)"] + get_row_fmt(is_ws, 10, lambda v: f"{v*100:.1f}%"),
        ["Marketing & Selling Expenses"] + get_row_fmt(is_ws, 11, lambda v: f"{v:,.0f}"),
        ["General & Administrative Expenses"] + get_row_fmt(is_ws, 12, lambda v: f"{v:,.0f}"),
        ["Profit from Recurring Operations (PRO)"] + get_row_fmt(is_ws, 14, lambda v: f"{v:,.0f}"),
        ["PRO Margin (%)"] + get_row_fmt(is_ws, 15, lambda v: f"{v*100:.1f}%"),
        ["Operating Profit (IFRS EBIT)"] + get_row_fmt(is_ws, 17, lambda v: f"{v:,.0f}"),
        ["Net Financial Income / (Expense)"] + get_row_fmt(is_ws, 22, lambda v: f"{v:,.0f}"),
        ["Income Taxes"] + get_row_fmt(is_ws, 24, lambda v: f"{v:,.0f}"),
        ["Effective Tax Rate (%)"] + get_row_fmt(is_ws, 25, lambda v: f"{v*100:.1f}%"),
        ["Net Profit, Group Share"] + get_row_fmt(is_ws, 28, lambda v: f"{v:,.0f}"),
        ["Diluted Shares (M)"] + get_row_fmt(is_ws, 31, lambda v: f"{v:,.2f}"),
        ["Diluted EPS (€)"] + get_row_fmt(is_ws, 33, lambda v: f"€{v:.2f}"),
        ["Economic EBITDA (Pre-IFRS 16)"] + get_row_fmt(is_ws, 41, lambda v: f"{v:,.0f}"),
        ["Economic EBITDA Margin (%)"] + get_row_fmt(is_ws, 42, lambda v: f"{v*100:.1f}%"),
        ["Statutory IFRS 16 EBITDA (Memo)"] + get_row_fmt(is_ws, 43, lambda v: f"{v:,.0f}"),
    ]
    add_styled_table(doc, is_hdrs, is_rows, right_align_from=1, font_size=7.4, highlight_rows={0, 6, 12, 14, 15})
    add_chart_figure(doc, "chart_07_margin_bridge_progression.png", 10, "Consolidated Margin Progression: Gross, Economic EBITDA, PRO & Net Margin (FY2023A–FY2030E)")

    # 3.2 Cash Flow & Capital Allocation
    add_section_heading(doc, "3.2 Cash Flow Statement, CapEx Normalization & Capital Allocation", level=2)
    add_body_p(
        doc,
        "LVMH's cash generation is an institutional standout. Despite a €5.3B cyclical revenue pullback from FY2023A (€86.2B) to FY2025A (€80.8B), Operating Cash Flow held resilient at **€18,874M** in FY2025A while CapEx normalized sharply from €7,478M (8.7% of sales in FY23A) to €4,567M (5.7% in FY25A) and an estimated **€4,214M (5.3%)** in FY2026E. Consequently, LVMH's post-lease **Operating Free Cash Flow (APM)** surged +8.2% YoY to **€11,333M** in FY2025A (104.2% net profit conversion) and is projected to compound toward **€16,376M by FY2030E**, comfortably funding €6.4B–€8.1B in annual dividends plus €1.2B–€1.8B in annual share repurchases while simultaneously deleveraging."
    )
    cf_ws = WB["Cash Flow Statement"]
    cf_rows = [
        ["Cash Flow from Operating Activities (CFO)"] + get_row_fmt(cf_ws, 12, lambda v: f"{v:,.0f}"),
        ["Operating CapEx"] + get_row_fmt(cf_ws, 15, lambda v: f"{v:,.0f}"),
        ["Standard Free Cash Flow (CFO - CapEx)"] + get_row_fmt(cf_ws, 36, lambda v: f"{v:,.0f}"),
        ["Less: IFRS 16 Lease Principal Repayments"] + get_row_fmt(cf_ws, 27, lambda v: f"{v:,.0f}"),
        ["Operating Free Cash Flow (LVMH APM)"] + get_row_fmt(cf_ws, 39, lambda v: f"{v:,.0f}"),
        ["Operating FCF Conversion (% of Net Profit)"] + get_row_fmt(cf_ws, 41, lambda v: f"{v*100:.1f}%"),
        ["Dividends Paid to LVMH Shareholders"] + get_row_fmt(cf_ws, 21, lambda v: f"{v:,.0f}"),
        ["Share Repurchases & Equity Transactions"] + get_row_fmt(cf_ws, 22, lambda v: f"{v:,.0f}"),
        ["Ending Cash & Cash Equivalents (BS Basis)"] + get_row_fmt(cf_ws, 31, lambda v: f"{v:,.0f}"),
    ]
    add_styled_table(doc, ["Cash Flow Summary (€M)"] + is_hdrs[1:], cf_rows, right_align_from=1, font_size=7.4, highlight_rows={0, 4, 8})
    add_chart_figure(doc, "chart_09_cash_flow_conversion.png", 11, "Operating Cash Flow, CapEx Normalization & Post-Lease Operating FCF (FY2023A–FY2030E)")
    add_chart_figure(doc, "chart_10_capital_allocation_waterfall.png", 12, "3-Year Cumulative Capital Allocation (FY2023A–FY2025A: €56.2B CFO Deployed)")

    # 3.3 Balance Sheet & Capital Structure
    add_section_heading(doc, "3.3 Balance Sheet Strength & Capital Structure (FY2023A–FY2030E)", level=2)
    bs_ws = WB["Balance Sheet"]
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]  # FY23A, FY24A, FY25A, H1-26A, FY26E..FY30E
    bs_hdrs = ["Balance Sheet (€M)", "FY23A", "FY24A", "FY25A", "H1-26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_pick = [
        ("Cash & Cash Equivalents", 16),
        ("Current AFS Financial Assets (STI)", 15),
        ("Inventories & Work in Progress", 12),
        ("Brands, Goodwill & Intangibles (Net)", 7),
        ("Right-of-Use (ROU) Assets (IFRS 16)", 9),
        ("Total Assets", 19),
        ("Gross Financial Borrowings (Ex-Leases)", 47),
        ("IFRS 16 Lease Liabilities (NC + Curr)", 48),
        ("Purchase Commitments (Diageo Put)", 29),
        ("Total Equity (Group + Book NCI)", 24),
        ("Net Financial Debt (BS Basis)", 50),
        ("Balance Sheet Check (Assets - L&E)", 52),
    ]
    bs_rows = []
    for lbl, rnum in bs_pick:
        if rnum == 47:
            vals = [f"{(bs_ws.cell(26,c).value or 0)+(bs_ws.cell(34,c).value or 0):,.0f}" for c in bs_cols]
        elif rnum == 48:
            vals = [f"{(bs_ws.cell(27,c).value or 0)+(bs_ws.cell(35,c).value or 0):,.0f}" for c in bs_cols]
        elif rnum == 50:
            vals = [f"{((bs_ws.cell(26,c).value or 0)+(bs_ws.cell(34,c).value or 0)-(bs_ws.cell(16,c).value or 0)-(bs_ws.cell(15,c).value or 0)):,.0f}" for c in bs_cols]
        else:
            vals = [f"{(bs_ws.cell(rnum, c).value or 0):,.0f}" if rnum != 52 else f"{(bs_ws.cell(rnum, c).value or 0):.2f}" for c in bs_cols]
        bs_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdrs, bs_rows, right_align_from=1, font_size=7.0, highlight_rows={5, 9, 10, 11})
    add_chart_figure(doc, "chart_11_balance_sheet_debt_bridge.png", 13, "Balance Sheet Liquidity, Gross/Net Financial Debt, IFRS 16 Leases & Economic NCI (June 30, 2026)")

    # 3.4 Scenario Trajectories
    add_section_heading(doc, "3.4 Bear, Base & Bull Financial Trajectories", level=2)
    add_body_p(
        doc,
        "Across our three dynamic operating regimes, FY2030E consolidated revenue spans **€86.6B (Bear, +1.4% 5Y CAGR)** to **€98.9B (Base, +4.1% CAGR)** to **€110.5B (Bull, +6.5% CAGR)**, while FY2030E Profit from Recurring Operations ranges from **€18.9B (21.8% margin)** in Bear to **€24.5B (24.8% margin)** in Base and **€30.3B (27.5% margin)** in Bull — translating into a wide yet highly asymmetric €25.18 / €33.85 / €43.00 FY2030E Diluted EPS dispersion."
    )
    add_chart_figure(doc, "chart_13_scenario_revenue_pro.png", 14, "Bear / Base / Bull Consolidated Revenue & PRO Trajectories (FY2025A–FY2030E)")

    # ==========================================================================
    # SECTION 4: MULTI-METHODOLOGY VALUATION ANALYSIS (COMPLETE TASK 3 + CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Multi-Methodology Valuation & Peer Benchmarking", level=1)
    with open(VAL_MD_PATH) as f:
        val_md = f.read()
    render_markdown_section(
        doc, val_md, heading_offset=1,
        skip_sections=set(),
        chart_injections={
            "AFTER_HDR:1. Executive Valuation Summary": ("chart_32_valuation_football_field.png", 15, "LVMH Multi-Methodology Valuation Football Field (€/Share vs. Current €400.95 & Target €515.00)"),
            "AFTER_HDR:3. WACC Build": ("chart_18_wacc_breakdown.png", 16, "EUR Gross-Debt WACC Build (8.44%) & German 10Y Bund vs. French 10Y OAT Spread Context"),
            "AFTER_SUB:Terminal Value": ("chart_12_ev_to_equity_bridge.png", 17, "Base Case DCF Implied Enterprise Value to Equity Value Bridge Waterfall (€B & €/sh)"),
            "AFTER_SUB:Live 5": ("chart_28_dcf_sensitivity_heatmap.png", 18, "5×5 Perpetuity DCF Sensitivity Heatmap: WACC (±50 bps) × Terminal Growth Rate (±25 bps)"),
            "AFTER_HDR:6. Comparable Company Analysis": ("chart_16_peer_ebitda_margin_vs_multiple.png", 19, "Global Luxury Peer Benchmarking: EV / LTM EBITDA vs. LTM EBITDA Margin"),
            "AFTER_SUB:Relative Multiple Selection": ("chart_17_peer_valuation_multiples.png", 20, "Global Luxury Peer EV / LTM EBITDA & LTM P/E Multiples vs. 7-Peer Median"),
        }
    )

    # ==========================================================================
    # APPENDICES A, B, C
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Accounting Methodology — IFRS 16, SBC & Minority Interests", level=1)
    app_a_bullets = [
        "**Ex-IFRS 16 Valuation Symmetry:** Statutory IFRS 16 capitalizes boutique operating leases onto the balance sheet (€16,261M lease liabilities; €15,729M ROU assets as of June 30, 2026) and splits rent into ROU depreciation (€3,143M FY25A) and lease interest (€553M FY25A). To prevent optical multiple distortion against peers owning more store real estate (e.g., Hermès), our primary EV excludes IFRS 16 lease liabilities, our Economic EBITDA deducts lease interest and adds back only Non-ROU D&A (€3,380M FY25A), and our DCF UFCF follows identical pre-IFRS 16 cash-rent economics.",
        "**Stock-Based Compensation (SBC) Discipline:** Bonus share plan expense (€117M FY23A, €191M FY24A, €165M FY25A; modeled at 0.21% of revenue, Note 17.2) remains strictly expensed inside General & Administrative expenses, Profit from Recurring Operations, Economic EBIT, and DCF UFCF — zero non-GAAP add-back inflation.",
        "**Economic Minority Interests & Diageo 34% Moët Hennessy Put Option:** Under IAS 32, Diageo's contractual put option on its 34% Moët Hennessy stake (exercisable at 80% of fair value, Note 21) is booked as a €6,416M financial liability ('Purchase commitments for minority interests' shares') rather than equity NCI (€1,599M). Our Enterprise Value bridge deducts the combined **€8,015M** economic claim to ensure complete fidelity to LVMH Group shareholders.",
        "**LVMH Operating FCF (APM) vs. Standard FCF:** Both Standard FCF (`CFO - CapEx`: €14,307M FY25A) and LVMH's stringent Operating FCF APM (`CFO - CapEx - IFRS 16 Lease Principal`: €11,333M FY25A) are reconciled line-by-line on the `Cash Flow Statement` tab.",
    ]
    for b in app_a_bullets:
        add_bullet_p(doc, b, bullet="▪ ", font_size=9.0)

    add_section_heading(doc, "Appendix B: Primary Data Sources & Verified Hyperlinks", level=1)
    add_body_p(doc, "All historical figures, peer benchmarks, sovereign bond yields, and live market prices are sourced exclusively from primary audited filings, official investor relations releases, and live market data feeds as of November 27, 2026:", font_size=9.0)

    t_src = doc.add_table(rows=1 + len(SRC_LOG["primary_sources"]), cols=4)
    t_src.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_src)
    shdrs = ["Source ID", "Primary Document / Feed", "Date", "Verified Reference Link"]
    sws = [1.05, 2.75, 0.85, 2.65]
    set_repeat_header(t_src.rows[0])
    for j, h in enumerate(shdrs):
        c = t_src.rows[0].cells[j]
        c.width = Inches(sws[j])
        set_cell_shading(c, C_NAVY_HEX)
        set_cell_margins(c, top=45, bottom=45, left=55, right=55)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        add_rich_runs(p, h, font_size=8.0, base_color=RGB_WHITE, base_bold=True)

    for idx, item in enumerate(SRC_LOG["primary_sources"]):
        row = t_src.rows[1 + idx]
        set_row_cant_split(row)
        fill = C_ZEBRA_HEX if idx % 2 == 1 else "FFFFFF"
        vals = [item["id"], item["title"], item["date"], item["url"]]
        for j, v in enumerate(vals):
            c = row.cells[j]
            c.width = Inches(sws[j])
            set_cell_shading(c, fill)
            set_cell_margins(c, top=35, bottom=35, left=55, right=55)
            p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
            if j == 3 and v.startswith("http"):
                short_url = v if len(v) <= 46 else v[:43] + "..."
                add_hyperlink(p, short_url, v, font_size=7.6)
            else:
                add_rich_runs(p, v, font_size=7.8, base_bold=(j == 0))

    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    add_section_heading(doc, "Appendix C: Disclosures, Rating System & Important Disclaimers", level=1)
    disc_items = [
        "**Draft Status & Internal Review Only:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This report was prepared as an institutional equity research draft by [ANALYST NAME — REVIEW REQUIRED] and has not been approved for external publication, client distribution, or trade execution.",
        "**Standardized Equity Rating Definitions (12-Month Expected Price Return):** BUY: Expected 12-month price appreciation of >= +15.0% relative to current market price. HOLD: Expected 12-month price return between -10.0% and +15.0%. SELL: Expected 12-month price decline of <= -10.0%. LVMH's €515.00 12-month target price implies +28.4% price upside (+31.7% total return including dividend yield), mapping strictly to **BUY**.",
        "**No Personalized Investment Advice:** The information, financial projections, and valuations contained herein are based on publicly available IFRS filings and market sources believed to be reliable as of November 27, 2026, but no representation or warranty is made as to accuracy or completeness. Forward-looking estimates labeled [ASSUMPTION] reflect analytical modeling hypotheses subject to macroeconomic, FX, fiscal, tariff, and competitive risks. Nothing in this draft constitutes a solicitation, offer, or personalized recommendation to buy, hold, or sell any financial instrument.",
        "**Issuer & Currency Notice:** LVMH Moët Hennessy Louis Vuitton SE is a non-U.S. Euronext Paris issuer (`MC.PA`, canonical workspace ticker `LVMH.PA`) reporting under International Financial Reporting Standards (IFRS) in Euros (EUR). Non-Eurozone investors face EUR foreign exchange translation risk.",
    ]
    for dtxt in disc_items:
        add_body_p(doc, dtxt, space_after=4.5, font_size=8.4, color=RGB_SLATE)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
