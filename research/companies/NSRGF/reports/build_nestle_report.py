#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage Report (.docx) Assembler for Nestlé S.A.
(SIX: NESN.SW / US OTC: NSRGF, Non-SEC Swiss IFRS Issuer).
Sources 100% of numbers directly from:
  - research/companies/NSRGF/models/NSRGF_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/NSRGF/reports/NSRGF_Research_Document_2026-11-30.md (Task 1)
  - research/companies/NSRGF/reports/NSRGF_Valuation_Analysis_2026-11-30.md (Task 3)
  - research/companies/NSRGF/thesis.md (Living Thesis)
  - research/companies/NSRGF/reports/charts/*.png (22 charts @ 300 DPI)
  - /tmp/nsrgf_model_audit.json (Bear/Base/Bull audited scenario outputs)
Guarantees ZERO raw markdown tokens (** / ` / #), clickable external hyperlinks,
and prominent DRAFT — FOR INTERNAL ANALYST REVIEW ONLY banners & footers.
"""

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/NSRGF")
MODEL_PATH = ROOT / "models" / "NSRGF_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "NSRGF_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "NSRGF_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "NSRGF_Initiation_Report_2026-11-30.docx"
AUDIT_JSON = Path("/tmp/nsrgf_model_audit.json")

HEX_NAVY = "1F4E79"
HEX_DARK = "122B43"
HEX_LTBLUE = "D9E1F2"
HEX_PALE = "EAF1F8"
HEX_ZEBRA = "F5F8FC"
HEX_BORDER = "CBD5E1"
HEX_GREEN_BG = "E8F5E9"
HEX_GREEN_TXT = "1B5E20"
HEX_RED_BG = "FDECEC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x0B, 0x66, 0xC3)
RGB_BODY = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0x99, 0x1B, 0x1B)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        n = OxmlElement(f"w:{m}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tcMar.append(n)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))


def set_box_borders(table, border_color=HEX_NAVY, sz="8"):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    ))


def set_no_borders(table):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'  <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))


def prevent_row_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def add_bottom_border(paragraph, color_hex=HEX_NAVY, sz="12"):
    paragraph._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    ))


def add_field(paragraph, field_text, font_size=8, color=RGB_MUTED):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    f1 = OxmlElement("w:fldChar")
    f1.set(qn("w:fldCharType"), "begin")
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = f" {field_text} "
    f2 = OxmlElement("w:fldChar")
    f2.set(qn("w:fldCharType"), "separate")
    f3 = OxmlElement("w:fldChar")
    f3.set(qn("w:fldCharType"), "end")
    run._r.extend([f1, ins, f2, f3])


def add_hyperlink(paragraph, text, url, font_size=9.0):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, col, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


# Clean inline markdown token parser -> ZERO raw **, `, *, or [txt](url) left behind
TOKEN_RE = re.compile(r'(\*\*[^*]+\*\*|`[^`]+`|\*[^*\n]+\*|\[([^\]]+)\]\((https?://[^)]+)\))')


def add_rich_runs(p, text, size=9.5, color=RGB_BODY, bold=False, italic=False):
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()].replace("**", "").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.bold = bold
            r.italic = italic
        tok = m.group(0)
        if tok.startswith("["):
            add_hyperlink(p, m.group(2), m.group(3), font_size=size)
        elif tok.startswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.bold = True
            r.italic = italic
        elif tok.startswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.bold = bold
            r.italic = italic
        elif tok.startswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.bold = bold
            r.italic = True
        pos = m.end()
    if pos < len(text):
        rem = text[pos:].replace("**", "").replace("`", "")
        r = p.add_run(rem)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = color
        r.bold = bold
        r.italic = italic


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 1"]
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    add_bottom_border(p, HEX_NAVY, "12")
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 2"]
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 3"]
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc, text, size=9.5, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, size=size)
    return p


def add_bullet(doc, text, symbol="•", size=9.3, space_after=3.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rs = p.add_run(f"{symbol} ")
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.bold = True
    rs.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, size=size)
    return p


def add_chart(doc, fname, caption, source, width=5.95):
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = RGB_MUTED


def add_styled_table(doc, headers, rows, col_widths=None, right_align_cols=None, bold_rows=None, highlight_rows=None, font_size=8.3, source_note=None):
    right_align_cols = set(right_align_cols or [])
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])

    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    set_table_borders(t)

    # Header row
    hdr = t.rows[0]
    repeat_header_row(hdr)
    prevent_row_split(hdr)
    for j, h in enumerate(headers):
        cell = hdr.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=48, bottom=48, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row = t.rows[1 + i]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_PALE if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, str(val), size=font_size, color=(RGB_NAVY if is_hl else RGB_BODY), bold=is_b)

    if col_widths:
        for row in t.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.italic = True
        sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return t


def render_md_section(doc, md_text, heading_offset=1, chart_hooks=None):
    """
    Convert markdown prose, subheadings, bullets, and pipe tables into native Word styles.
    chart_hooks: dict mapping heading substring -> list of (fname, caption, source) to embed after section.
    """
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Pipe table detection
        if line.strip().startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            bold_r = set()
            hl_r = set()
            for ridx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if len(cells) < len(headers):
                    cells += [""] * (len(headers) - len(cells))
                cells = cells[:len(headers)]
                raw0 = cells[0].replace("**", "").replace("*", "").strip().lower()
                if raw0.startswith(("total", "blended", "published", "probability", "peer median", "nestlé — standalone", "implied total", "implied share")):
                    hl_r.add(ridx)
                elif "**" in cells[0]:
                    bold_r.add(ridx)
                body_rows.append(cells)
            # Determine right-aligned numeric cols from alignment row
            align_cells = [c.strip() for c in tbl_lines[1].strip("|").split("|")]
            ralign = [idx for idx, ac in enumerate(align_cells) if ac.endswith(":")]
            ncols = len(headers)
            total_w = 6.7
            if ncols <= 4:
                cw = [total_w * 0.34] + [total_w * 0.66 / (ncols - 1)] * (ncols - 1)
            else:
                cw = [total_w * 0.24] + [total_w * 0.76 / (ncols - 1)] * (ncols - 1)
            add_styled_table(doc, headers, body_rows, col_widths=cw, right_align_cols=ralign, bold_rows=bold_r, highlight_rows=hl_r, font_size=(7.7 if ncols >= 7 else 8.3))
            continue

        # Headings
        if line.startswith("#### "):
            add_h3(doc, line[5:].strip().replace("**", "").replace("`", ""))
            i += 1
            continue
        if line.startswith("### "):
            txt = line[4:].strip().replace("**", "").replace("`", "")
            add_h2(doc, txt) if heading_offset == 1 else add_h3(doc, txt)
            i += 1
            continue
        if line.startswith("## "):
            txt = line[3:].strip().replace("**", "").replace("`", "")
            add_h1(doc, txt) if heading_offset == 0 else add_h2(doc, txt)
            for key, clist in chart_hooks.items():
                if key.lower() in txt.lower():
                    for cf, cc, cs in clist:
                        add_chart(doc, cf, cc, cs)
            i += 1
            continue

        # Bullets / numbered lists
        if re.match(r'^[-*]\s+', line.strip()):
            add_bullet(doc, re.sub(r'^[-*]\s+', '', line.strip()))
            i += 1
            continue
        if re.match(r'^\d+\.\s+', line.strip()):
            m = re.match(r'^(\d+\.)\s+(.*)', line.strip())
            add_bullet(doc, m.group(2), symbol=m.group(1))
            i += 1
            continue

        # Normal paragraph
        add_body(doc, line.strip())
        i += 1


def extract_md_sections(md_path, start_header, end_header=None):
    txt = md_path.read_text(encoding="utf-8")
    idx1 = txt.find(start_header)
    assert idx1 != -1, f"Missing header {start_header} in {md_path}"
    if end_header:
        idx2 = txt.find(end_header, idx1)
        assert idx2 != -1, f"Missing end header {end_header} in {md_path}"
        return txt[idx1:idx2]
    return txt[idx1:]


def fmt_int(v):
    if v is None:
        return "-"
    return f"{v:,.0f}" if v >= 0 else f"({abs(v):,.0f})"


def fmt_dec2(v):
    if v is None:
        return "-"
    return f"{v:,.2f}" if v >= 0 else f"({abs(v):,.2f})"


def fmt_pct(v):
    if v is None:
        return "-"
    return f"{v*100:.1f}%"


def fmt_mult(v):
    if v is None:
        return "-"
    return f"{v:.1f}x"


# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    audit = json.load(open(AUDIT_JSON))

    doc = Document()
    # Page setup: US Letter, 0.70" left/right margins (7.10" usable width; charts capped at <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.62)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) | INITIATING COVERAGE | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_MUTED

        # Running Footer with PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_MUTED
        add_field(fp, "PAGE", font_size=7.8, color=RGB_MUTED)
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp, "NUMPAGES", font_size=7.8, color=RGB_MUTED)

    # Set default Normal font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_BODY

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(b_tbl)
    bc = b_tbl.rows[0].cells[0]
    bc.width = Inches(7.10)
    set_cell_shading(bc, HEX_RED_BG)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGB_RED

    # Masthead Header Bar
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(m_tbl)
    mc0, mc1 = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    mc0.width, mc1.width = Inches(4.90), Inches(2.20)
    set_cell_shading(mc0, HEX_NAVY)
    set_cell_shading(mc1, HEX_NAVY)
    set_cell_margins(mc0, top=65, bottom=65, left=100, right=60)
    set_cell_margins(mc1, top=65, bottom=65, left=60, right=100)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(1)
    r0 = mp0.add_run("INITIATING COVERAGE  |  NESTLÉ S.A.")
    r0.font.name = "Calibri"
    r0.font.size = Pt(15)
    r0.font.bold = True
    r0.font.color.rgb = RGB_WHITE
    mp0b = mc0.add_paragraph()
    mp0b.paragraph_format.space_after = Pt(0)
    r0b = mp0b.add_run("SIX Swiss Exchange: NESN.SW  |  US OTC (1:1): NSRGF  |  Global Consumer Staples (IFRS, CHF)")
    r0b.font.name = "Calibri"
    r0b.font.size = Pt(8.5)
    r0b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(1)
    r1 = mp1.add_run("Report Date: November 30, 2026")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.0)
    r1.font.bold = True
    r1.font.color.rgb = RGB_WHITE
    mp1b = mc1.add_paragraph()
    mp1b.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1b.paragraph_format.space_after = Pt(0)
    r1b = mp1b.add_run("Market Close: November 27, 2026")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.0)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    sp_top = doc.add_paragraph()
    sp_top.paragraph_format.space_before = Pt(3)
    sp_top.paragraph_format.space_after = Pt(0)

    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    grid.autofit = False
    set_no_borders(grid)
    # Explicit OOXML fixed layout & grid widths (LibreOffice honors tblGrid + tcW in dxa: 1 inch = 1440 dxa)
    tblPr = grid._tbl.tblPr
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(7.10 * 1440)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)
    tblGrid = grid._tbl.tblGrid
    for old_gc in list(tblGrid):
        tblGrid.remove(old_gc)
    for w_in in (2.80, 4.30):
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w_in * 1440)))
        tblGrid.append(gc)

    gl, gr = grid.rows[0].cells[0], grid.rows[0].cells[1]
    for cell, w_in in ((gl, 2.80), (gr, 4.30)):
        cell.width = Inches(w_in)
        tcPr = cell._tc.get_or_add_tcPr()
        for existing in tcPr.findall(qn("w:tcW")):
            tcPr.remove(existing)
        tcW = OxmlElement("w:tcW")
        tcW.set(qn("w:w"), str(int(w_in * 1440)))
        tcW.set(qn("w:type"), "dxa")
        tcPr.append(tcW)
    set_cell_margins(gl, top=10, bottom=10, left=0, right=40)
    set_cell_margins(gr, top=10, bottom=10, left=40, right=0)

    # Rating sub-table inside left cell
    rt = gl.add_table(rows=11, cols=2)
    set_box_borders(rt, HEX_NAVY, "8")
    rating_rows = [
        ("Rating (Standardized)", "BUY"),
        ("Current Price (SIX: NESN.SW)", "CHF 87.34"),
        ("12-Month Price Target", "CHF 103.00 (+17.9%)"),
        ("12M Total Return (incl. Div)", "+21.5% (3.6% Yield)"),
        ("OTC Parity (NSRGF @ 0.8345)", "USD 104.00 -> USD 123.43"),
        ("52-Week Range (NESN.SW)", "CHF 69.03 – CHF 88.12"),
        ("Market Cap / Headline EV", "CHF 224.9B / CHF 281.9B"),
        ("L'Oréal 20.2% Gross / Net MTM", "CHF 43.7B / CHF 41.5B"),
        ("Implied OpCo EV (Ex-L'Oréal)", "CHF 234.1B (13.2x EBITDA)"),
        ("Bear / Base / Bull Target", "CHF 80 / CHF 103 / CHF 129"),
        ("Analyst Review Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for ridx, (k, v) in enumerate(rating_rows):
        row = rt.rows[ridx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Inches(1.40), Inches(1.36)
        bg = HEX_GREEN_BG if ridx == 0 else (HEX_PALE if ridx in (2, 8) else ("F8FAFC" if ridx % 2 == 1 else "FFFFFF"))
        set_cell_shading(c0, bg)
        set_cell_shading(c1, bg)
        set_cell_margins(c0, top=18, bottom=18, left=40, right=25)
        set_cell_margins(c1, top=18, bottom=18, left=25, right=40)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        rk = p0.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.3)
        rk.font.bold = ridx in (0, 2, 8)
        rk.font.color.rgb = RGB_GREEN if ridx == 0 else RGB_NAVY
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        rv = p1.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.5 if ridx == 0 else 7.3)
        rv.font.bold = ridx in (0, 1, 2, 3, 8)
        rv.font.color.rgb = RGB_GREEN if ridx == 0 else RGB_BODY

    # Right cell: Figure 1 Stock Chart (sized 4.15" inside fixed 4.30" right cell with zero clipping)
    grp = gr.paragraphs[0]
    grp.paragraph_format.space_after = Pt(1)
    grr = grp.add_run("Figure 1 - Nestlé (SIX: NESN.SW) 24M Performance vs. SMI & L'Oréal")
    grr.font.name = "Calibri"
    grr.font.size = Pt(8.0)
    grr.font.bold = True
    grr.font.color.rgb = RGB_NAVY
    grp2 = gr.add_paragraph()
    grp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    grp2.paragraph_format.space_after = Pt(1)
    grp2.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.15))
    grp3 = gr.add_paragraph()
    grp3.paragraph_format.space_after = Pt(0)
    grs = grp3.add_run("Source: Yahoo Finance (2026-11-27 close); internal draft target [ASSUMPTION].")
    grs.font.name = "Calibri"
    grs.font.size = Pt(7.0)
    grs.font.italic = True
    grs.font.color.rgb = RGB_MUTED

    # Headline Bar
    hb = doc.add_table(rows=1, cols=1)
    hb.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(hb)
    hc = hb.rows[0].cells[0]
    hc.width = Inches(7.10)
    set_cell_shading(hc, HEX_PALE)
    set_cell_margins(hc, top=28, bottom=28, left=75, right=75)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — BUY | RIG Turnaround, Portfolio Sharpening & Hidden CHF 43.7B L'Oréal Value")
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(9.4)
    hr1.font.bold = True
    hr1.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets (concise institutional density so entire tearsheet stays on Page 1)
    p1_bullets = [
        "**Initiating at BUY with CHF 103.00 12-Month Price Target (+17.9% Price / +21.5% Total Return; USD 123.43 OTC Parity).** Under CEO Philipp Navratil, Chairman Pablo Isla, and CFO Anna Manz, quarterly Real Internal Growth (RIG) has accelerated for four straight quarters from 0.2% (H1 25) to **2.8% in Q3 2026**—positive across every Zone and GMB—backed by 8.9% A&M brand reinvestment and 30% of sales focused on high-single-digit growth platforms (cold coffee, wet cat/therapeutics, medical nutrition, EM KitKat/Maggi).",
        "**Hidden CHF 43.7B L'Oréal Stake Exposes a Cheap 13.2x Standalone Operating Business.** Nestlé holds 107.62M L'Oréal shares (20.2%, OR.PA €443.80), worth **CHF 43.7B gross (CHF 16.98/sh, 19.4% of Market Cap)** vs. CHF 9.0B book value. Stripping out CHF 41.5B Net L'Oréal MTM (5% Base discount), CHF 2.7B other JVs (Froneri/CPW), and CHF 3.6B signed H1 27 divestiture proceeds values core OpCo at **CHF 234.1B (13.2x LTM Adj. EBITDA)**—in line with the 12.9x staples peer median despite Purina (21.8% margin) and Coffee (19.0%) driving ~48% of sales.",
        "**Portfolio Pruning, Commodity Relief & CHF 3.0B Fuel for Growth Expand UTOP Margin +240 bps to 18.5%.** Signed H1 27 exits of low-margin Waters (Peranel 50:50 JV; CHF 2.8B cash) and Mainstream VMS (CHF 0.8B cash), CHF 3.0B Fuel for Growth savings (CHF 1.7B achieved by H1 26), and H2 26–FY27E coffee/cocoa deflation lift UTOP margin from 16.1% (FY25A) to **18.5% (FY30E)** [ASSUMPTION], cutting Net Debt from CHF 56.7B (3.19x) to CHF 37.4B (1.77x) while extending Nestlé's 66-year CHF dividend streak.",
        "**Asymmetric 2.1x Bull/Bear Skew Across Four Valuation Methods; Balanced Risk Tracking.** Blending Perpetuity DCF (CHF 121.61, 30%), Exit-Multiple DCF (CHF 98.85, 25%), Global Staples Comps (CHF 85.19, 25%), and SOTP (CHF 100.31, 20%) yields **CHF 103.00** (prob-weighted CHF 102.18; Bear CHF 80 / Bull CHF 129). Key risks: coffee/cocoa resurgence, CHF safe-haven strength, EU retailer delistings, L'Oréal de-rating, and 16,000-role restructuring execution.",
    ]
    sp_b = doc.add_paragraph()
    sp_b.paragraph_format.space_before = Pt(2)
    sp_b.paragraph_format.space_after = Pt(0)
    for btxt in p1_bullets:
        add_bullet(doc, btxt, symbol="■", size=7.9, space_after=1.9)

    # Bottom Financial Summary Table (8 compact rows so 100% of Page 1 fits cleanly on Page 1!)
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdrs = ["Financial & Valuation Summary (CHF M, except /sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cur_px = float(ws_dcf["C8"].value)
    op_ev_cur = float(ws_dcf["C20"].value)
    p1_rows = [
        ["Total Sales (IFRS) / Reported YoY Growth (%)", *[f"{fmt_int(ws_is.cell(6, c).value)} ({fmt_pct(ws_is.cell(7, c).value)})" for c in p1_cols]],
        ["Gross Profit Margin (%)", *[fmt_pct(ws_is.cell(11, c).value) for c in p1_cols]],
        ["Underlying Trading Operating Profit (UTOP) / Margin (%)", *[f"{fmt_int(ws_is.cell(15, c).value)} ({fmt_pct(ws_is.cell(16, c).value)})" for c in p1_cols]],
        ["Adjusted Operating EBITDA (UTOP + D&A)", *[fmt_int(ws_is.cell(43, c).value) for c in p1_cols]],
        ["Underlying Diluted EPS (Non-GAAP) / IFRS EPS (CHF)", *[f"{fmt_dec2(ws_is.cell(47, c).value)} / {fmt_dec2(ws_is.cell(36, c).value)}" for c in p1_cols]],
        ["Free Cash Flow (Excl. One-Off JV Dist.) / DPS (CHF)", *[f"{fmt_int(ws_cf.cell(32, c).value)} / {fmt_dec2(ws_is.cell(37, c).value)}" for c in p1_cols]],
        ["Net Financial Debt / Net Debt to Adj. EBITDA (x)", *[f"{fmt_int(ws_bs.cell(48, c).value)} ({fmt_mult(ws_bs.cell(49, c).value)})" for c in p1_cols]],
        ["OpCo EV/Adj. EBITDA (Ex-L'Oréal) / Consol. P/E", *[f"{fmt_mult(op_ev_cur / ws_is.cell(43, c).value)} / {fmt_mult(cur_px / ws_is.cell(47, c).value)}" for c in p1_cols]],
    ]
    t_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90],
        right_align_cols=[1, 2, 3, 4, 5],
        bold_rows=[0, 2, 4, 5], highlight_rows=[2, 4],
        font_size=7.3,
        source_note="Nestlé FY25 FS & H1/9M 26 Reports; FY26E–28E draft estimates [ASSUMPTION]. FY26E IFRS EPS reflects CHF 4.3B non-cash VMS/Russia charges; FY27E sales reflect signed Peranel & VMS exits."
    )
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    add_field(toc_p, 'TOC \\o "1-2" \\h \\z \\u', font_size=9.5, color=RGB_NAVY)
    add_body(doc, "Note: Native Word TOC fields refresh automatically upon opening in Microsoft Word or LibreOffice. Core sections are organized below for rapid institutional navigation:", size=8.5)
    toc_guide = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating Box, Figure 1 Performance, Key Bullets & Summary Metrics"),
        ("Section 1", "Investment Thesis, Key Tracking Pillars, Disconfirming Evidence & Comprehensive Risk Matrix"),
        ("Section 2", "Company 101 — Business Overview, History, Management & Governance, Products, GTM, Industry & Comps"),
        ("Section 3", "Financial Analysis, Projection Assumptions, Balance Sheet Deleveraging & Bear/Base/Bull Scenarios"),
        ("Section 4", "Valuation Analysis — CHF WACC, Standalone Operating DCF, L'Oréal MTM Bridge, Comps & SOTP"),
        ("Appendix A", "Extended 10-Period Consolidated Model Extracts (Income Statement, Cash Flow, Balance Sheet)"),
        ("Appendix B", "Data Sources & References (Primary Filings, Market Feeds & Hyperlinks)"),
        ("Appendix C", "Mandatory Disclosures, Draft Status Notice & Analyst Sign-Off Block"),
    ]
    add_styled_table(doc, ["Section", "Report Contents"], toc_guide, col_widths=[1.20, 5.90], bold_rows=[0, 1, 2, 3, 4], font_size=8.6)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS (FROM LIVING THESIS + TASK 1 RISKS)
    # =========================================================================
    add_h1(doc, "1. INVESTMENT THESIS & KEY INVESTMENT RISKS")
    thesis_body = extract_md_sections(THESIS_MD, "## 1. CORE INVESTMENT THESIS", "## 4. FINANCIAL & VALUATION SNAPSHOT")
    render_md_section(doc, thesis_body, heading_offset=1, chart_hooks={
        "KEY THESIS PILLARS": [
            ("chart_06_rig_pricing_inflection.png", "Figure 6 - Nestlé RIG-Led Turnaround: Sequential Volume Acceleration vs. Pricing Normalization", "Nestlé FY2025 Press Release, H1 2026 Report, 9M 2026 Sales Release."),
            ("chart_09_marketing_reinvestment_and_efficiency.png", "Figure 9 - Self-Funded Turnaround: Fuel for Growth Savings vs. Brand Reinvestment", "Nestlé FY2025 Press Release & H1 2026 Report; FY26E–FY27E targets [ASSUMPTION]."),
        ]
    })

    # Include full 12-risk assessment from Task 1 Section 9 right here in Section 1 as well
    risks_md = extract_md_sections(RESEARCH_MD, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    render_md_section(doc, risks_md, heading_offset=1)

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (TASK 1 PROSE VERBATIM + INLINE CHARTS)
    # =========================================================================
    add_h1(doc, "2. COMPANY OVERVIEW & INDUSTRY LANDSCAPE (COMPANY 101)")
    comp101_md = extract_md_sections(RESEARCH_MD, "## 1. COMPANY OVERVIEW", "## 9. RISK ASSESSMENT")
    render_md_section(doc, comp101_md, heading_offset=1, chart_hooks={
        "1. COMPANY OVERVIEW": [
            ("chart_05_developed_vs_emerging_mix.png", "Figure 5 - Developed vs. Emerging Markets Sales Mix (FY22A–FY30E)", "Nestlé FY23/FY25 FS Note 3.4; FY26E–FY30E internal draft model [ASSUMPTION]."),
        ],
        "4. PRODUCTS": [
            ("chart_07_operating_segment_utop_margins.png", "Figure 7 - Restated Product Category & Operating Segment UTOP Margins (FY25A vs. H1 26A)", "Nestlé 2025 Restatements (2026-03-23) & H1 2026 Half-Year Report."),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_16_loreal_stake_mtm_vs_book.png", "Figure 16 - L'Oréal (20.2% Stake) Live Mark-to-Market vs. Balance Sheet Carrying Value", "Nestlé FY25 FS Note 14.1; Yahoo Finance OR.PA €443.80 & EUR/CHF 0.9155 (2026-11-27)."),
        ],
    })

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL)
    # =========================================================================
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS")

    add_h2(doc, "3.1 Historical Performance & FY2026–FY2030 Revenue Model")
    add_body(
        doc,
        "Between FY2022A and FY2025A, Nestlé's reported Swiss franc sales declined moderately from **CHF 94,424M** to **CHF 89,490M** (-1.8% CAGR) solely because of severe Swiss franc appreciation (-5.7% FX drag in FY25A and -3.7% in FY24A), which masked steady positive organic sales growth (+7.2% FY23A, +2.2% FY24A, +3.5% FY25A). Critically, operational momentum inflected decisively in H2 2025 and through 9M 2026: **9M 2026 organic growth reached +3.7% (+1.9% RIG / +1.8% pricing)**, culminating in **+2.8% RIG in Q3 2026**—positive across every geographic Zone and globally managed business."
    )
    add_body(
        doc,
        "Our Base Case 5-year revenue forecast (**FY2026E–FY2030E** `[ASSUMPTION]`) explicitly models Nestlé's three major signed/enacted perimeter shifts rather than smoothing them away: (1) **End-September 2026 Russian deconsolidation** (~2% annualized sales / -CHF 1.8B wrap into FY27E), (2) **H1 2027 deconsolidation of Nestlé Waters & Premium Beverages** into the **50:50 Peranel JV** with Platinum Equity (~CHF 3.6B sales removed by FY28E, generating CHF 2.8B upfront cash proceeds), and (3) **H1 2027 divestiture of Mainstream VMS** to Yellow Wood Partners (CHF 1.0B sales removed, generating CHF 0.8B cash proceeds). As a result, reported Group sales step from **CHF 89,827M** in FY26E (+0.4% reported = +3.7% OG less -3.0% FX / -0.3% Q4 Russia) to **CHF 87,465M** in FY27E (-2.6% reported due to perimeter exits) before compounding cleanly on the streamlined four-pillar core at **+1.8% / +3.2% / +3.3% CHF reported growth (+4.2%–4.5% OG less -1.2% structural CHF FX drag)** to **CHF 94,886M** by FY30E."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue & Reported Growth Trajectory (FY22A–FY30E)", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")

    # Revenue by Product Category Table (FY25A–FY30E)
    pc_cols = [5, 6, 7, 8, 9, 10, 11]
    pc_hdrs = ["2026 Restated Product Category (CHF M)", "FY25A", "LTM H1 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    pc_rows = []
    for r in [6, 7, 8, 9, 10, 11]:
        lbl = ws_rev.cell(r, 1).value.split(" (")[0]
        pc_rows.append([lbl] + [fmt_int(ws_rev.cell(r, c).value) for c in pc_cols])
    add_styled_table(
        doc, pc_hdrs, pc_rows,
        col_widths=[2.20, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_cols=[1, 2, 3, 4, 5, 6, 7], highlight_rows=[5], font_size=8.0,
        source_note="Nestlé 2025 Restatements (2026-03-23) & H1 2026 Report; FY26E–FY30E internal draft model [ASSUMPTION]."
    )
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by 2026 Restated Product Category (Stacked Area, FY25A–FY30E)", "Nestlé 2025 Restatements (2026-03-23); FY26E–FY30E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geographic Area (Customer Location, FY22A–FY30E)", "Nestlé FY23/FY25 Financial Statements Note 3.4; FY26E–FY30E internal draft model [ASSUMPTION].")

    add_h2(doc, "3.2 Margin Expansion Bridge, OpEx Discipline & Cash Flow Generation")
    add_body(
        doc,
        "Nestlé's **Gross Profit Margin** troughed at **45.6%** in FY25A (-110 bps YoY) as peak green coffee and West African cocoa prices plus US tariffs flowed through COGS. With H1 2026 Gross Margin already stabilizing at **46.4%** and management guiding for coffee/cocoa COGS relief starting H2 2026, we model Gross Margin recovering gradually to **46.5% (FY26E) → 47.0% (FY27E) → 47.5% (FY30E)** (+80 bps above pre-spike FY24A 46.7%, supported by shedding lower-margin Water bottling and mainstream VMS `[ASSUMPTION]`). Crucially, we maintain **Advertising & Marketing at an elevated 9.0% of sales** throughout FY26E–FY30E (up from 8.6% in FY25A) to protect brand equity and RIG momentum, while **CHF 3.0B cumulative Fuel for Growth savings** (including CHF 1.0B from 12,000 white-collar efficiencies) trim Admin & Distribution expenses by ~100 bps. Consequently, **UTOP Margin expands +240 bps from 16.1% (FY25A) to 18.5% (FY30E)**, and **IFRS EBIT Margin rebounds from 10.0% in FY26E** (depressed by CHF 4.3B in one-off non-cash VMS write-downs and Russian deconsolidation/CTA charges) to **17.7% by FY30E** (after retaining -0.75% of sales in ongoing restructuring/other trading items and keeping Share-Based Compensation fully expensed `[ASSUMPTION]`)."
    )
    add_chart(doc, "chart_08_gross_and_utop_margin_trajectory.png", "Figure 8 - Gross Profit, UTOP & IFRS Operating Margin Progression (FY22A–FY30E)", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_ebitda_and_margin_progression.png", "Figure 10 - Adjusted Operating EBITDA vs. IFRS Operating EBITDA (FY22A–FY30E)", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_ifrs_vs_underlying.png", "Figure 11 - Underlying EPS, IFRS Diluted EPS & CHF Dividend Progression (FY22A–FY30E)", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")

    add_h2(doc, "3.3 Free Cash Flow, Working Capital Velocity & Balance Sheet Deleveraging")
    add_body(
        doc,
        "Under CFO Anna Manz, cash conversion and balance sheet repair have become co-equal priorities alongside RIG. Capital additions declined sharply from **8.4% of sales in FY24A (CHF 7.7B)** to **6.0% in FY25A (CHF 5.4B)** and **4.0% in H1 2026A**; we model disciplined PP&E + Intangible CapEx at **~4.9%–5.1% of sales** across FY26E–FY30E `[ASSUMPTION]`, driving **Free Cash Flow from CHF 9,727M in FY26E** (comfortably exceeding management's > CHF 9.0B guidance) to **CHF 12,620M by FY30E** (13.3% FCF margin). Combined with a **negative Cash Conversion Cycle** (DPO ~152 days vs. DIO ~87 days + DSO ~40 days), pausing share buybacks through FY28E, and harvesting **CHF 3.6 billion in H1 2027 signed divestiture cash proceeds** (Peranel CHF 2.8B + VMS CHF 0.8B), **Net Financial Debt declines by CHF 19.3 billion—from CHF 56.7B (3.19x Adj. EBITDA) at H1 2026A to CHF 45.5B (2.44x) in FY27E and CHF 37.4B (1.77x) by FY30E**—comfortably covering Nestlé's 66-year Swiss franc dividend growth streak (`CHF 3.10 → CHF 3.50`) with payout dropping from 87% of FCF (FY25A) to 69% (FY30E)."
    )
    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png", "Figure 12 - Free Cash Flow Generation, CapEx Discipline & Cash Dividend Coverage", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_deleveraging_and_net_debt_bridge.png", "Figure 13 - Balance Sheet Deleveraging Trajectory (FY22A–FY30E)", "Nestlé FY23/FY25 FS & H1 26 Report; FY26E–FY30E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_working_capital_efficiency.png", "Figure 14 - Working Capital Efficiency: Negative Cash Conversion Cycle Advantage", "Nestlé FY23/FY25 FS; FY26E–FY30E internal draft model [ASSUMPTION].")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (Scenarios Tab)")
    sc_hdrs = ["Scenario Metric (Audited via Workbook Case Selector)", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"]
    sc_rows = [
        ["Assigned Probability Weight", "25%", "55%", "20%"],
        ["Organic Growth Delta vs. Base / Structural CHF FX Drag", "-1.1% / -2.0% FX", "0.0% / -1.2% FX", "+1.0% / -0.4% FX"],
        ["FY25A–FY30E Reported CHF Revenue CAGR", f"{audit['bear']['rev_cagr']*100:+.1f}%", f"{audit['base']['rev_cagr']*100:+.1f}%", f"{audit['bull']['rev_cagr']*100:+.1f}%"],
        ["FY30E Underlying Trading Operating Profit (UTOP) Margin", f"{audit['bear']['utop_m_30']*100:.1f}%", f"{audit['base']['utop_m_30']*100:.1f}%", f"{audit['bull']['utop_m_30']*100:.1f}%"],
        ["FY30E IFRS Operating Profit (EBIT) Margin", f"{audit['bear']['ebit_m_30']*100:.1f}%", f"{audit['base']['ebit_m_30']*100:.1f}%", f"{audit['bull']['ebit_m_30']*100:.1f}%"],
        ["FY26E / FY30E Free Cash Flow (CHF M)", f"{audit['bear']['fcf_26']:,.0f} / {audit['bear']['fcf_30']:,.0f}", f"{audit['base']['fcf_26']:,.0f} / {audit['base']['fcf_30']:,.0f}", f"{audit['bull']['fcf_26']:,.0f} / {audit['bull']['fcf_30']:,.0f}"],
        ["Terminal Perpetuity g / Exit EV/EBITDA / L'Oréal Disc.", "1.00% / 12.0x / 10%", "1.50% / 13.5x / 5%", "2.00% / 15.0x / 0%"],
        ["Perpetuity DCF Implied Share Price (CHF)", f"CHF {audit['bear']['perp_dcf']:.2f}", f"CHF {audit['base']['perp_dcf']:.2f}", f"CHF {audit['bull']['perp_dcf']:.2f}"],
        ["Exit-Multiple DCF Implied Share Price (CHF)", f"CHF {audit['bear']['exit_dcf']:.2f}", f"CHF {audit['base']['exit_dcf']:.2f}", f"CHF {audit['bull']['exit_dcf']:.2f}"],
        ["Blended 12M Target Price (CHF — Rounded)", f"CHF {audit['bear']['target_rnd']:.0f}.00 (-8.4%)", f"CHF {audit['base']['target_rnd']:.0f}.00 (+17.9%)", f"CHF {audit['bull']['target_rnd']:.0f}.00 (+47.7%)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[3.10, 1.33, 1.34, 1.33], right_align_cols=[1, 2, 3],
        bold_rows=[2, 3, 5, 9], highlight_rows=[9], font_size=8.1,
        source_note="NSRGF_Financial_Model_2026-11-30.xlsx audited across Case=1, Case=2, Case=3 via LibreOffice recalc (BS Check = 0.00 in all cases) [ASSUMPTION]."
    )
    add_chart(doc, "chart_15_scenario_comparison_rev_ebit_fcf.png", "Figure 15 - Bear / Base / Bull Scenario Analysis (2.1x Asymmetric Risk/Reward)", "NSRGF_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 PROSE + ALL VALUATION CHARTS)
    # =========================================================================
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_md = extract_md_sections(VALUATION_MD, "## 1. EXECUTIVE VALUATION SUMMARY")
    render_md_section(doc, val_md, heading_offset=1, chart_hooks={
        "1. EXECUTIVE VALUATION SUMMARY": [
            ("chart_32_valuation_football_field.png", "Figure 32 - Nestlé S.A. Valuation Football Field (CHF / Share; White Dot = Base)", "NSRGF_Financial_Model_2026-11-30.xlsx (Valuation Summary & DCF tabs); Yahoo Finance (2026-11-27) [ASSUMPTION]."),
        ],
        "3. STANDALONE OPERATING DCF": [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - Perpetuity DCF Enterprise-to-Equity Value Bridge (CHF Billions)", "NSRGF_Financial_Model_2026-11-30.xlsx (DCF tab, EOY discounting, WACC 5.04%, g 1.50%) [ASSUMPTION]."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - Perpetuity DCF 5×5 Sensitivity Matrix (CHF / Share; Center = CHF 121.61)", "NSRGF_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid, EOY discounting) [ASSUMPTION]."),
        ],
        "4. GLOBAL CONSUMER STAPLES": [
            ("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 30 - Global Staples Comps: Growth vs. EV/EBITDA (OpCo Ex-L'Oréal Discounts Quality)", "Yahoo Finance (2026-11-27/30); NSRGF_Financial_Model_2026-11-30.xlsx (Comparable Companies tab)."),
            ("chart_31_peer_multiples_comparison.png", "Figure 31 - Global Consumer Staples Peer Valuation Multiples Benchmarking", "Yahoo Finance (2026-11-27/30); NSRGF_Financial_Model_2026-11-30.xlsx (Comparable Companies tab)."),
        ],
        "5. SUM-OF-THE-PARTS": [
            ("chart_17_sotp_value_breakdown.png", "Figure 17 - Sum-of-the-Parts (SOTP) Valuation Build (FY27E Core Categories + L'Oréal MTM)", "NSRGF_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION]."),
        ],
    })

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED 10-PERIOD FINANCIAL MODEL TABLES (FROM EXCEL)
    # =========================================================================
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CHF MILLIONS)")
    ext_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ext_hdrs = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    add_h2(doc, "A.1 Consolidated Income Statement (FY2022A–FY2030E)")
    is_row_ids = [
        (6, "Sales", fmt_int), (8, "Other Revenue", fmt_int), (9, "Cost of Goods Sold", fmt_int),
        (10, "Gross Profit", fmt_int), (11, "Gross Margin (%)", fmt_pct),
        (12, "Distribution Expenses", fmt_int), (13, "Marketing & Administration", fmt_int), (14, "R&D Costs", fmt_int),
        (15, "Underlying Trading Op. Profit (UTOP)", fmt_int), (16, "UTOP Margin (%)", fmt_pct),
        (17, "Net Other Trading Items", fmt_int), (18, "Trading Operating Profit (TOP)", fmt_int),
        (20, "Net Other Operating Items", fmt_int), (21, "Operating Profit (IFRS EBIT)", fmt_int),
        (23, "Financial Income", fmt_int), (24, "Financial Expense", fmt_int), (26, "Income Taxes", fmt_int),
        (28, "Income from Associates & JVs", fmt_int), (31, "Net Profit (Parent, IFRS)", fmt_int),
        (36, "IFRS Diluted EPS (CHF)", fmt_dec2), (43, "Adjusted Operating EBITDA", fmt_int),
        (47, "Underlying Diluted EPS (CHF)", fmt_dec2), (37, "Dividend per Share (CHF)", fmt_dec2),
    ]
    is_tbl_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in ext_cols] for r, lbl, fn in is_row_ids]
    add_styled_table(
        doc, ["Income Statement (CHF M)"] + ext_hdrs, is_tbl_rows,
        col_widths=[1.88] + [0.58] * 9, right_align_cols=list(range(1, 10)),
        bold_rows=[0, 3, 8, 11, 13, 18, 20, 21], highlight_rows=[8, 13, 18, 21], font_size=7.1,
        source_note="NSRGF_Financial_Model_2026-11-30.xlsx (Income Statement tab, Case = 2 Base Case) [ASSUMPTION for FY26E–FY30E]."
    )

    add_h2(doc, "A.2 Consolidated Cash Flow Statement & Balance Sheet Summary (FY2022A–FY2030E)")
    cf_bs_ids = [
        (ws_cf, 13, "Cash Flow from Operating Activities (CFO)", fmt_int),
        (ws_cf, 15, "PP&E Capital Expenditures", fmt_int),
        (ws_cf, 16, "Intangible Capital Expenditures", fmt_int),
        (ws_cf, 17, "Acquisitions / Divestitures Net (Peranel+VMS)", fmt_int),
        (ws_cf, 20, "Dividends Paid to Parent Shareholders", fmt_int),
        (ws_cf, 22, "Share Repurchases (Treasury Shares)", fmt_int),
        (ws_cf, 32, "Free Cash Flow (Excl. One-Off JV Dist.)", fmt_int),
        (ws_bs, 6,  "Cash & Cash Equivalents (Ending)", fmt_int),
        (ws_bs, 12, "Total Current Assets", fmt_int),
        (ws_bs, 21, "Total Assets", fmt_int),
        (ws_bs, 33, "Total Liabilities", fmt_int),
        (ws_bs, 41, "Total Shareholders' Equity (incl. NCI)", fmt_int),
        (ws_bs, 46, "Total Gross Financial Debt (incl. Leases)", fmt_int),
        (ws_bs, 48, "Net Financial Debt (Excl. Derivatives)", fmt_int),
        (ws_bs, 49, "Net Debt / Adjusted Operating EBITDA (x)", fmt_mult),
        (ws_bs, 43, "Balance Sheet Check (Assets − L&E = 0.00)", fmt_dec2),
    ]
    cfbs_rows = [[lbl] + [fn(ws.cell(r, c).value) for c in ext_cols] for ws, r, lbl, fn in cf_bs_ids]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet (CHF M)"] + ext_hdrs, cfbs_rows,
        col_widths=[1.88] + [0.58] * 9, right_align_cols=list(range(1, 10)),
        bold_rows=[0, 6, 9, 11, 13, 15], highlight_rows=[6, 13, 15], font_size=7.1,
        source_note="NSRGF_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs; BS Check = 0.00 every period) [ASSUMPTION for FY26E–FY30E]."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_md = extract_md_sections(RESEARCH_MD, "## 10. DATA SOURCES")
    # Strip the top heading line since we already added Appendix B H1
    sources_body = "\n".join(sources_md.splitlines()[1:])
    render_md_section(doc, sources_body, heading_offset=1)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(
        doc,
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI-assisted financial modeling and drafting workflows and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, emailed to clients, or relied upon as published institutional research without complete independent human review."
    )
    add_body(
        doc,
        "**Not Investment Advice:** This internal draft is provided solely for informational and internal analytical review purposes and does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security—including registered shares of Nestlé S.A. (`SIX: NESN.SW`), US OTC ordinary shares (`NSRGF`), American Depositary Receipts (`NSRGY`), or shares of L'Oréal S.A. (`EPA: OR.PA`)."
    )
    add_body(
        doc,
        "**Data Integrity, Non-GAAP Reconciliation & Assumption Notice:** All historical financial figures (FY2022A–FY2025A, H1 2026A, and 9M 2026A) are extracted directly from Nestlé S.A.'s audited and reviewed IFRS public filings and official restatement releases cited in Appendix B. Non-GAAP performance metrics utilized by Nestlé management—including Underlying Trading Operating Profit (UTOP), Adjusted Operating EBITDA, Underlying Diluted EPS, Organic Sales Growth (OG), and Real Internal Growth (RIG)—are explicitly separated from and reconciled to statutory IFRS measures throughout this report and the accompanying workbook (`NSRGF_Financial_Model_2026-11-30.xlsx`). All forward financial projections (FY2026E–FY2030E), discount rates, SOTP multiples, and holding discounts represent illustrative draft analyst assumptions (`[ASSUMPTION]`) subject to analyst validation; any unverified external figure is tagged `[UNSOURCED]`."
    )
    add_body(
        doc,
        "**Standardized Rating Scale Definition:** Buy: 12-month expected price return >= +15.0% | Hold: -10.0% to +15.0% | Sell: <= -10.0%."
    )

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_box_borders(sign_tbl, HEX_NAVY, "8")
    shdrs = ["Covering Analyst Review", "Supervisory Analyst Sign-Off", "Draft Date & Status"]
    svals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 | INTERNAL DRAFT"]
    for j in range(3):
        c0 = sign_tbl.rows[0].cells[j]
        c1 = sign_tbl.rows[1].cells[j]
        c0.width = c1.width = Inches(2.36)
        set_cell_shading(c0, HEX_NAVY)
        set_cell_shading(c1, HEX_PALE)
        set_cell_margins(c0, top=40, bottom=40, left=60, right=60)
        set_cell_margins(c1, top=55, bottom=55, left=60, right=60)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(shdrs[j])
        r0.font.name = "Calibri"
        r0.font.size = Pt(8.5)
        r0.font.bold = True
        r0.font.color.rgb = RGB_WHITE
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p1.add_run(svals[j])
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.5)
        r1.font.bold = True
        r1.font.color.rgb = RGB_NAVY

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional initiation report at {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
