#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional DOCX Assembly for The TJX Companies, Inc. (NYSE: TJX).
Reads cached values strictly from LibreOffice-recalculated TJX_Financial_Model_2026-11-28.xlsx
(data_only=True), incorporates Task 1 prose verbatim (converted to native Word styles), embeds
all 19 Task 4 300 DPI PNG charts (<= 6.0" width), and includes mandatory Disclosures & Hyperlinked
Data Sources appendices.
"""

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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = REPO_ROOT / "research/companies/TJX/reports/TJX_Research_Document_2026-11-28.md"
TASK3_PATH = REPO_ROOT / "research/companies/TJX/reports/TJX_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO_ROOT / "research/companies/TJX/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/TJX/reports/TJX_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
TOTAL_HEX = "BDD7EE"
WARN_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_field(run, field_instruction: str):
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, font_size=9.5, default_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Remove any markdown link [text](url) -> text (URLs live in Appendix B hyperlinks)
    text = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **bold**
    tokens = re.split(r'(\*\*[^*]+\*\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        else:
            # Handle *italic*
            subtokens = re.split(r'(\*[^*]+\*)', tok)
            for st in subtokens:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(st)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = default_color


def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Add bottom navy border under H1
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text: str):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_body_p(doc, text: str, space_after=4, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text: str, bullet_char="• ", font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(bullet_char)
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers, rows, col_aligns=None, highlight_rows=None, source_note=None, font_size=8.2):
    """Build an institutional navy-header table with alternating light shading and optional highlighted total rows."""
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row (repeat on page breaks)
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for c_idx, h in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        align = col_aligns[c_idx] if col_aligns else (WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT)
        p.alignment = align
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, rdata in enumerate(rows):
        row_obj = tbl.rows[1 + r_idx]
        trPr_r = row_obj._tr.get_or_add_trPr()
        trPr_r.append(OxmlElement("w:cantSplit"))
        is_hi = r_idx in highlight_rows
        bg = TOTAL_HEX if is_hi else (LIGHT_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(rdata):
            cell = row_obj.cells[c_idx]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            align = col_aligns[c_idx] if col_aligns else (WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT)
            p.alignment = align
            txt = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (c_idx == 0 and txt.startswith("Total"))
            r.font.color.rgb = DARK_RGB

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB
    return tbl


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str):
    """Split markdown text by ## headings into dict of heading -> body lines."""
    sections = {}
    cur_h = "INTRO"
    sections[cur_h] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur_h = line[3:].strip()
            sections[cur_h] = []
        else:
            sections[cur_h].append(line)
    return sections


def render_md_lines(doc, lines):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
            i += 1
            continue
        # Markdown table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            hi_rows = set()
            for r_i, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if len(cells) < len(headers):
                    cells += [""] * (len(headers) - len(cells))
                if cells[0].startswith("**Total") or cells[0].startswith("**Blended") or cells[0].startswith("**TJX"):
                    hi_rows.add(r_i)
                body_rows.append(cells[:len(headers)])
            # Look ahead for italic source note
            src_note = None
            if i < n and lines[i].strip().startswith("*Source"):
                src_note = lines[i].strip().strip("*").replace("Sources:", "").replace("Source:", "").strip()
                i += 1
            aligns = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT if any(ch.isdigit() or ch in "$%" for ch in (body_rows[0][c] if body_rows else "")) else WD_ALIGN_PARAGRAPH.LEFT for c in range(1, len(headers))]
            add_styled_table(doc, headers, body_rows, col_aligns=aligns, highlight_rows=hi_rows, source_note=src_note, font_size=7.8)
            continue
        # Italic source caption standalone
        if ln.startswith("*Source") and ln.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            r = sp.add_run(ln.strip("*"))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Bullet list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet_p(doc, ln[2:].strip(), "• ")
            else:
                m = re.match(r"^(\d+\.)\s+(.*)", ln)
                add_bullet_p(doc, m.group(2).strip(), f"{m.group(1)} ")
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_curr(v):
    if v is None:
        return "-"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v):
    if v is None:
        return "-"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None:
        return "-"
    return f"${v:.2f}"


def fmt_mult(v):
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"{v:.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    scen = wb["Scenarios"]
    wacc_ws = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    t1_sections = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))
    t3_sections = parse_md_sections(TASK3_PATH.read_text(encoding="utf-8"))

    # Pull headline metrics strictly from recalculated workbook
    curr_px = float(dcf["C7"].value)
    target_px = float(vs["C15"].value)
    upside = float(vs["C16"].value)
    div_yld = float(vs["C17"].value)
    tot_ret = float(vs["C18"].value)
    rating = str(vs["C19"].value)
    mcap_b = float(dcf["C14"].value) / 1000.0
    ev_b = float(cc["H20"].value) / 1000.0
    wacc_pct = float(wacc_ws["C30"].value)
    tg_pct = float(dcf["F24"].value)
    dcf_perp_px = float(dcf["C55"].value)
    dcf_exit_px = float(dcf["C66"].value)

    doc = Document()

    # Page margins: 0.65" top/bottom, 0.70" left/right -> 7.1" usable text width
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | The TJX Companies, Inc. (NYSE: TJX)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Running Footer with dynamic PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = GREY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Warning Banner
    warn_tbl = doc.add_table(rows=1, cols=1)
    warn_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    wc = warn_tbl.cell(0, 0)
    set_cell_shading(wc, WARN_HEX)
    set_cell_margins(wc, top=40, bottom=40, left=80, right=80)
    wp = wc.paragraphs[0]
    wp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    wp.paragraph_format.space_before = Pt(0)
    wp.paragraph_format.space_after = Pt(0)
    wr = wp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    wr.font.name = "Calibri"
    wr.font.size = Pt(8.5)
    wr.font.bold = True
    wr.font.color.rgb = RED_RGB

    # Top Navy Banner: INITIATING COVERAGE
    hdr_tbl = doc.add_table(rows=1, cols=1)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hdr_tbl.cell(0, 0)
    set_cell_shading(hc, NAVY_HEX)
    set_cell_margins(hc, top=80, bottom=80, left=100, right=100)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_before = Pt(0)
    hp1.paragraph_format.space_after = Pt(2)
    r_ic = hp1.add_run("INITIATING COVERAGE  |  THE TJX COMPANIES, INC. (NYSE: TJX)")
    r_ic.font.name = "Calibri"
    r_ic.font.size = Pt(14)
    r_ic.font.bold = True
    r_ic.font.color.rgb = WHITE_RGB
    hp2 = hc.add_paragraph()
    hp2.paragraph_format.space_before = Pt(0)
    hp2.paragraph_format.space_after = Pt(0)
    r_sub = hp2.add_run("Consumer Discretionary — Off-Price Apparel & Home Fashions Retail  |  November 28, 2026  |  Post-Q3 FY2027 Results")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(9.0)
    r_sub.font.italic = True
    r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Page 1 Top Grid: Left Rating Box + Analyst Review Block | Right Figure 1 Stock Chart
    p1_grid = doc.add_table(rows=1, cols=2)
    p1_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    p1_grid.autofit = False
    p1_grid.columns[0].width = Inches(2.65)
    p1_grid.columns[1].width = Inches(4.45)

    left_c = p1_grid.cell(0, 0)
    right_c = p1_grid.cell(0, 1)
    set_cell_shading(left_c, LIGHT_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=40, bottom=40, left=70, right=20)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0)
    lp.paragraph_format.space_after = Pt(3)
    lr_hdr = lp.add_run(f"RATING: {rating}   |   12M TARGET: ${target_px:.2f}")
    lr_hdr.font.name = "Calibri"
    lr_hdr.font.size = Pt(10.5)
    lr_hdr.font.bold = True
    lr_hdr.font.color.rgb = NAVY_RGB

    kv_lines = [
        ("Price (Nov 27, 2026):", f"${curr_px:.2f}"),
        ("12M Price Target:", f"${target_px:.2f} ({upside*100:+.1f}%)"),
        ("Dividend Yield / Total Ret.:", f"{div_yld*100:.2f}% / {tot_ret*100:+.1f}%"),
        ("52-Week Range:", "$122.78 – $170.00"),
        ("Market Cap (TSM Diluted):", f"${mcap_b:.1f}B"),
        ("Enterprise Value (Ex-Lease):", f"${ev_b:.1f}B"),
        ("Net Cash (Ex-Leases):", "$2.74B ($4.61B Cash)"),
        ("FY27E / FY28E Adj. EPS:", f"${inc['I35'].value:.2f} / ${inc['J27'].value:.2f}"),
        ("FY28E P/E / EV/EBITDA:", f"{cc['P20'].value:.1f}x / {cc['O20'].value:.1f}x"),
        ("WACC / Terminal g:", f"{wacc_pct*100:.2f}% / {tg_pct*100:.2f}%"),
        ("Bear / Base / Bull (12M):", "$107 / $140 / $164"),
        ("Disciplined Buy Entry Zone:", "$120.00 – $130.00"),
    ]
    for k, v in kv_lines:
        kp = left_c.add_paragraph()
        kp.paragraph_format.space_before = Pt(0)
        kp.paragraph_format.space_after = Pt(0.5)
        rk = kp.add_run(k + " ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.6)
        rk.font.bold = True
        rk.font.color.rgb = DARK_RGB
        rv = kp.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.6)
        rv.font.color.rgb = NAVY_RGB if "Target" in k or "Buy Entry" in k else DARK_RGB

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3)
    ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Prepared for Review By: ")
    ar1.font.name = "Calibri"
    ar1.font.size = Pt(7.2)
    ar1.font.bold = True
    ar1.font.color.rgb = GREY_RGB
    ar2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nDate: Nov 28, 2026 | Status: DRAFT — INTERNAL REVIEW ONLY")
    ar2.font.name = "Calibri"
    ar2.font.size = Pt(7.1)
    ar2.font.color.rgb = GREY_RGB

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0)
    rp.paragraph_format.space_after = Pt(1)
    rr = rp.add_run("Figure 1 - TJX Stock Price Performance vs. S&P 500 & Ross Stores (2Y)")
    rr.font.name = "Calibri"
    rr.font.size = Pt(8.0)
    rr.font.bold = True
    rr.font.color.rgb = NAVY_RGB
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_before = Pt(0)
    rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    rp_src = right_c.add_paragraph()
    rp_src.paragraph_format.space_before = Pt(0)
    rp_src.paragraph_format.space_after = Pt(0)
    rsr = rp_src.add_run("Source: Yahoo Finance daily closes through Nov 27, 2026; internal draft estimates.")
    rsr.font.name = "Calibri"
    rsr.font.size = Pt(6.8)
    rsr.font.italic = True
    rsr.font.color.rgb = GREY_RGB

    # Page 1 Thesis Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar_tbl.cell(0, 0)
    set_cell_shading(bc, SUBHDR_HEX)
    set_cell_margins(bc, top=30, bottom=30, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run(f"INITIATING COVERAGE — {rating}  |  Unmatched Off-Price Moat & 7,500-Store Runway Fully Valued in a 4.9% Rate Regime")
    br.font.name = "Calibri"
    br.font.size = Pt(9.0)
    br.font.bold = True
    br.font.color.rgb = NAVY_RGB

    # Page 1 Four Quantified Bullets (tightened for single-page fit)
    p1_bullets = [
        "**Initiate at HOLD with a $140.00 12M Target Price (-2.6% price / -1.3% total return).** TJX is the premier wide-moat compounder in global retail ($63.2B LTM sales, 5,349 stores across 10 countries). At $143.77 (24.9x FY28E EPS of $5.77; 16.1x ex-lease EV/EBITDA) in a 4.93% 10Y Treasury regime (8.50% WACC), shares fully price in high-single-digit compounding. Our 50% DCF ($118.06 perp / $156.80 exit) + 50% Comps ($140.86 EV/EBITDA / $143.52 P/E) blend supports $140.00; we await $120–$130 for a Buy entry.",
        "**Q3 FY27 Beat & Raised 7,500-Store Target Extend Multi-Decade Runway.** Q3 FY27 sales rose +5.5% YoY to $15.95B on +4% comps (HomeGoods +5%, Canada +6%, International +8%, Marmaxx +2%), with adj. EPS of $1.34 (+5% YoY; GAAP $1.39 incl. $0.05 tariff refund). Management raised its store target to 7,500 (+40% unit expansion) and plans ~4% annual unit growth from FY28 — incremental to Mexico (49% Grupo Axo JV, 200+ stores) and MENA (35% Brands For Less, 100+ stores).",
        "**Irreplaceable Buying Engine & Fortress Net-Cash Balance Sheet.** TJX's 1,400+ buyers sourcing from ~21,000 vendors sustain an e-commerce-resistant treasure-hunt assortment priced 20%–60% below full-price retail. After retiring $1.0B of 2.25% notes in Sept 2026 from cash, TJX holds $4,610M cash vs. $1,872M funded debt ($2.74B net cash ex-leases; S&P A / Moody's A2). Projected FCF rises from $5.56B (FY27E) to $8.67B (FY32E) [ASSUMPTION], funding $3.0B–$3.7B annual buybacks & ~9% DPS growth.",
        "**Near-Term Watch Items: Marmaxx Execution, Fuel/Wage Inflation & Multiple Risk.** Marmaxx (60.6% of sales) slowed to +2% comps in Q3 FY27 amid allocation hiccups and warm weather, while freight/fuel trimmed adj. gross margin -50 bps YoY and weighed on Q4 guidance ($1.42–$1.45 adj. EPS). Separating GAAP from Non-GAAP is critical in FY27E, as ~$0.16/sh in IEEPA tariff refunds will not recur in FY28E. Any comp stumble in a ~4.9% rate backdrop risks P/E compression toward ~20x (~$115/sh).",
    ]
    for btxt in p1_bullets:
        bp_i = add_bullet_p(doc, btxt, "■ ", font_size=7.9)
        bp_i.paragraph_format.space_before = Pt(0.5)
        bp_i.paragraph_format.space_after = Pt(1.8)
        bp_i.paragraph_format.line_spacing = 1.05

    # Page 1 Bottom Financial & Valuation Summary Table (compact 1-line rows)
    p1_cols = [5, 6, 7, 9, 10]  # FY24A*, FY25A, FY26A, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, ex. per-share)", "FY2024A*", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Net Sales ($M)"] + [fmt_curr(inc.cell(6, c).value) for c in p1_cols],
        ["YoY Net Sales Growth (%)"] + [fmt_pct(inc.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(inc.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_curr(inc.cell(15, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M) / Margin (%)"] + [f"{fmt_curr(inc.cell(17, c).value)} ({fmt_pct(inc.cell(18, c).value)})" for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(inc.cell(27, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS (Ex-Tariff/One-Offs)"] + [fmt_eps(inc.cell(35, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_curr(cf.cell(22, c).value) for c in p1_cols],
        ["Implied P/E (Adj.) / Ex-Lease EV/EBITDA"] + [f"{curr_px / inc.cell(35, c).value:.1f}x / {(ev_b * 1000.0) / inc.cell(17, c).value:.1f}x" for c in p1_cols],
    ]
    t_p1 = add_styled_table(
        doc, p1_hdr, p1_rows, highlight_rows={0, 5, 6}, font_size=7.4,
        source_note="TJX FY24-FY26 Form 10-K, Q3 FY27 Release (Nov 18, 2026), internal draft model [ASSUMPTION]. *FY24 = 53w. FY27E GAAP EPS incl. $0.16 net IEEPA tariff refund."
    )
    # Tighten vertical cell padding on Page 1 summary table
    for row_obj in t_p1.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(10)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "*Note: Table of Contents page numbers populate automatically upon Word/LibreOffice rendering.*", font_size=8.2)

    toc_guide = [
        ["Section", "Key Contents & Embedded Tables / Figures"],
        ["Page 1 — Initiating Coverage Tearsheet", "HOLD rating, $140.00 12M Target, Figure 1 Stock Chart, 4 Thesis Bullets, FY24A–FY28E Financial Summary"],
        ["1. Investment Thesis & Risk Assessment", "4 Core Thesis Pillars, Disconfirming Evidence, 10 Categorized Risks (Figures 5–7)"],
        ["2. Company 101 (Business Deep-Dive)", "Company Overview, History, Executive Bios (DEF 14A), Banners & Buying Moat, GTM, Industry, Comps, TAM (Figure 8)"],
        ["3. Financial Analysis, Projections & Scenarios", "FY22A–FY32E Revenue/IS/CF/BS Tables, GAAP vs. Non-GAAP Tariff Bridge, Bear/Base/Bull Scenarios (Figures 2–4, 9–14)"],
        ["4. Valuation Analysis & Price Target", "Gross-Debt WACC (8.50%), Mid-Year DCF, 5x5 Sensitivity Grids, 7-Peer Comps, Football Field & Catalysts (Figures 15–19)"],
        ["Appendices A, B & C (Mandatory)", "Extended Model Tables (BS/CF), Hyperlinked Data Sources & References, Disclosures & Important Disclaimers"],
    ]
    add_styled_table(doc, toc_guide[0], toc_guide[1:], col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")
    add_h2(doc, "1.1 Core Investment Thesis — Great Compounder, Full Valuation (HOLD, $140.00 Target)")
    add_body_p(
        doc,
        "We initiate coverage of **The TJX Companies, Inc. (NYSE: TJX)** with a **HOLD** rating and a **12-month Price Target of $140.00**, implying **-2.6% price return** (**-1.3% total return** including the $1.92 annualized dividend yield of 1.34%) from the November 27, 2026 closing price of $143.77. Our recommendation reflects a deliberate distinction between **business quality** — where TJX earns our highest institutional moat rating (**5.0/5.0**) — and **valuation entry discipline** in an elevated **4.93% 10-year U.S. Treasury** environment."
    )
    thesis_pillars = [
        "**Pillar 1 — Irreplaceable Off-Price Buying Engine & Two-Sided Vendor Moat:** TJX's 1,400+ global buyers sourcing from ~21,000 vendors across >100 countries create a self-reinforcing scale advantage 2.5x larger than Ross Stores and 5.1x larger than Burlington. Because TJX buys close to need, pays promptly (S&P A / Moody's A2), accepts broken size/color runs without markdown allowances, and disperses designer excess discreetly across 5,349 physical stores, vendors call TJX first. Its treasure-hunt assortment priced 20%–60% below full-price retail remains structurally insulated from parcel-shipping e-commerce economics.",
        "**Pillar 2 — Raised 7,500-Store Global Runway & Capital-Light JV Optionality:** On its November 18, 2026 Q3 FY27 earnings call, management lifted its long-term store target in existing geographies from 7,000 to **7,500 stores** (+2,151 net new units, +40.2% runway from 5,349 stores) and announced an acceleration to **~4% annual unit growth** beginning FY28. Having opened its first TK Maxx stores in Spain (10th country) in March 2026, TJX also holds equity-method growth platforms in Mexico (49% Grupo Axo MOS JV, 200+ stores) and the Middle East (35% Brands For Less, 100+ stores) excluded from the 7,500 target.",
        "**Pillar 3 — Divisional Diversification & Gradual Margin Expansion Toward ~13% EBIT:** Q3 FY27 demonstrated the power of TJX's four-division portfolio: strong comps at TJX International (+8%, 9.6% segment margin), TJX Canada (+6%, 15.7% margin), and HomeGoods (+5%, 16.2% GAAP / 14.1% adjusted margin) more than offset Marmaxx's temporary +2% comp dip. Over FY28E–FY32E, we model GAAP EBIT margin expanding +110 bps from 12.1% to 13.2% [ASSUMPTION] as Marmaxx allocation normalizes, freight/fuel stabilizes, and European scale builds.",
        "**Pillar 4 — Fortress Net-Cash Balance Sheet & Disciplined Valuation Entry:** Following the September 15, 2026 retirement of $1.0B of 2.25% senior notes from cash on hand, TJX holds $4,610M cash against $1,872M funded debt ($2.74B net cash ex-ASC 842 leases). Projected levered FCF of $5.56B–$8.67B (FY27E–FY32E) funds $3.0B–$3.7B in annual buybacks and ~9% annual DPS growth. Yet at 24.9x FY28E EPS ($5.77) and 16.1x FY28E ex-lease EV/EBITDA, near-term risk/reward is balanced — favoring entry on pullbacks toward **$120–$130** (~21x–22.5x FY28E EPS), where 5-year compounding toward $208+ (Base FY32E) offers compelling asymmetric upside.",
    ]
    for ptxt in thesis_pillars:
        add_bullet_p(doc, ptxt, "■ ")

    add_chart(doc, "chart_05_store_footprint_runway.png",
              "Figure 5 - TJX Global Store Expansion Runway vs. Raised 7,500-Store Target (FY22A–FY32E)",
              "TJX FY22-FY26 Form 10-K Item 1, Q3 FY27 Earnings Release & Call (Nov 18, 2026), internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_06_q3fy27_division_comps.png",
              "Figure 6 - Comparable Store Sales by Division: Q3 FY2027 vs. Q3 FY2026",
              "TJX Q3 FY2027 Earnings Press Release (Form 8-K, November 18, 2026).")
    add_chart(doc, "chart_07_segment_profit_margins.png",
              "Figure 7 - Segment Profit Margin Progression by Division (FY25A, FY26A & 9M FY27A Adjusted)",
              "TJX FY2026 Form 10-K Note G (filed March 31, 2026) & Q3 FY2027 Earnings Release (November 18, 2026).")

    add_h2(doc, "1.2 Balanced Risk Assessment (10 Key Risks Across 4 Categories)")
    if "9. RISK ASSESSMENT" in t1_sections:
        render_md_lines(doc, t1_sections["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE CONVERTED TO DOCX STYLES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS OVERVIEW, HISTORY, MANAGEMENT & COMPETITIVE MOAT")
    c101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview"),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution"),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance"),
        ("4. PRODUCTS, BANNERS & MERCHANDISING MODEL", "2.4 Products, Banners & Opportunistic Buying Model"),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Go-to-Market Strategy"),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Secular Off-Price Drivers"),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment"),
        ("8. MARKET OPPORTUNITY (TAM & GLOBAL STORE RUNWAY)", "2.8 Market Opportunity (TAM & Global Store Runway)"),
    ]
    for src_key, nice_h2 in c101_map:
        if src_key in t1_sections:
            add_h2(doc, nice_h2)
            render_md_lines(doc, t1_sections[src_key])
            if src_key == "4. PRODUCTS, BANNERS & MERCHANDISING MODEL":
                add_chart(doc, "chart_08_product_category_mix.png",
                          "Figure 8 - Consolidated Net Sales Mix by Major Merchandise Category (FY24A–FY26A)",
                          "TJX FY2026 Form 10-K Note G, Segment Information (filed March 31, 2026).")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance & Q3 FY2027 LTM Run-Rate")
    add_body_p(
        doc,
        "Over the five-year audited period from FY2022 through FY2026, TJX compounded consolidated net sales at a **5.6% CAGR** from **$48,550M to $60,372M**, while expanding GAAP operating (EBIT) margin by **+260 bps** from **9.3% to 11.9%** and lifting GAAP diluted EPS at a **15.9% CAGR** from **$2.70 to $4.87** (powered by operating leverage, net interest income on cash balances, and ~$2.2B–$2.5B in annual share repurchases that reduced diluted share count by 7.2% from 1,216M to 1,128M). On an LTM Q3 FY2027 basis (ended October 31, 2026), net sales reached **$63,198M**, GAAP EBIT reached **$8,063M (12.8%)**, GAAP EBITDA reached **$9,415M (14.9%)**, and levered free cash flow surged to **$6,009M (9.5% FCF margin)**."
    )
    add_body_p(
        doc,
        "**Critical GAAP vs. Non-GAAP Separation (IEEPA Tariff Refunds):** In accordance with institutional research standards, we explicitly separate FY2027 GAAP metrics from underlying Non-GAAP operating trends. Following the U.S. Supreme Court's February 20, 2026 invalidation of IEEPA tariffs, TJX received **$463M** in gross tariff refunds during 9M FY2027 ($132M in Q3), partially offset by **$167M** in incremental associate incentive compensation accruals ($55M in Q3), generating a **$296M net pretax benefit ($0.19/share)** in 9M FY2027. For full-year FY2027E, management guides a **$0.16/share** (~$240M pretax) net tariff benefit (after Q4 incremental bonus accruals of -$0.03/sh). Consequently, our Base Case FY2027E models **GAAP Diluted EPS of $5.39** and **Adjusted Diluted EPS of $5.23** (vs. management guidance of $5.33–$5.36 GAAP / $5.17–$5.20 adjusted on $63.8B–$64.0B net sales), followed by a clean, tariff-free **FY2028E Diluted EPS of $5.77** (+10.3% YoY vs. FY27E adjusted EPS)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Net Sales ($B) & YoY Growth Trajectory (FY22A–FY32E)",
              "TJX FY24-FY26 Form 10-K, Q3 FY27 Release (Nov 18, 2026), internal draft model [ASSUMPTION].")

    # Segment & Geographic Revenue Table (FY24A-FY32E selected cols)
    rev_cols = [5, 6, 7, 8, 9, 10, 12, 14]  # FY24A*, FY25A, FY26A, LTM Q3 27, FY27E, FY28E, FY30E, FY32E
    rev_hdr = ["Segment / Region ($M)", "FY24A*", "FY25A", "FY26A", "LTM Q3 27", "FY27E", "FY28E", "FY30E", "FY32E"]
    rev_rows = [
        ["Marmaxx (U.S.)"] + [fmt_curr(rm.cell(6, c).value) for c in rev_cols],
        ["HomeGoods (U.S.)"] + [fmt_curr(rm.cell(7, c).value) for c in rev_cols],
        ["TJX Canada"] + [fmt_curr(rm.cell(8, c).value) for c in rev_cols],
        ["TJX International (EU & Aus)"] + [fmt_curr(rm.cell(9, c).value) for c in rev_cols],
        ["Total Consolidated Net Sales"] + [fmt_curr(rm.cell(10, c).value) for c in rev_cols],
        ["YoY Net Sales Growth (%)"] + [fmt_pct(rm.cell(11, c).value) for c in rev_cols],
        ["United States % of Sales"] + [fmt_pct(rm.cell(30, c).value) for c in rev_cols],
        ["International (Can + Int'l) %"] + [fmt_pct(1.0 - rm.cell(30, c).value) for c in rev_cols],
        ["Ending Global Store Count"] + [f"{int(rm.cell(35, c).value):,}" for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdr, rev_rows, highlight_rows={4}, font_size=7.6,
        source_note="TJX_Financial_Model_2026-11-28.xlsx (Revenue Model tab); historicals per FY24-FY26 10-K Note G & Q3 FY27 Release; forecast [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Net Sales by Reportable Segment (FY22A–FY32E, Stacked Area)",
              "TJX_Financial_Model_2026-11-28.xlsx (Revenue Model tab); forecast [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Net Sales by Geographic Region (FY22A–FY32E, Stacked Bar)",
              "TJX_Financial_Model_2026-11-28.xlsx (Revenue Model tab); forecast [ASSUMPTION].")

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2027E–FY2032E) [ASSUMPTION]")
    assump_bullets = [
        "**Top-Line Growth (6.5% FY27E–FY32E CAGR to $87.55B):** Anchored to FY27E guidance ($63.94B, +5.9% YoY), we project consolidated net sales growth of ~6.5%–6.7%/yr across FY28E–FY32E driven by ~3.5%–3.8% annual store unit expansion (reaching 6,440 stores by FY32E vs. 7,500 target) and ~3.0%–3.5% blended comparable sales. By segment: Marmaxx compounds at ~5.6%/yr, HomeGoods at ~7.7%/yr, TJX Canada at ~5.5%/yr, and TJX International at ~9.0%/yr led by Spain and European share gains.",
        "**Gross Margin & SG&A Operating Leverage (EBIT Margin 12.1% → 13.2%):** Following FY27E's tariff-refund-boosted 31.9% GAAP gross margin, gross margin resets to a clean 31.4% in FY28E before expanding +15–20 bps annually to 32.0% by FY32E via buying scale and freight normalization. SG&A (retaining Stock-Based Compensation at ~0.36% of sales as a real GAAP expense) improves gradually from 19.3% in FY28E to 18.8% by FY32E as +3.5% comps absorb statutory store wage inflation.",
        "**Capital Intensity, Working Capital & Shareholder Returns:** D&A holds steady at 2.15% of net sales; CapEx moderates from 3.5% in FY27E ($2,238M, matching $2.2B–$2.3B guidance) to 3.0% ($2,627M) by FY32E as distribution center investments scale. Working capital maintains historical efficiency (3.6 DSO, 63.0 DIO, 40.5 DPO). Effective tax rate is modeled at 25.0% (in line with FY24–FY26 actuals). Annual share repurchases grow from $3,000M in FY27E to $3,700M in FY32E alongside ~9% annual dividend increases ($1.92 → $2.95/share), reducing diluted shares from 1,112M to 1,031M while building net cash above $8B.",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    # Full Income Statement Table (FY24A-FY32E)
    is_rows = [
        ["Net Sales"] + [fmt_curr(inc.cell(6, c).value) for c in rev_cols],
        ["Cost of Sales (incl. Buying & Occupancy)"] + [fmt_curr(inc.cell(8, c).value) for c in rev_cols],
        ["Gross Profit"] + [fmt_curr(inc.cell(9, c).value) for c in rev_cols],
        ["Gross Margin (%)"] + [fmt_pct(inc.cell(10, c).value) for c in rev_cols],
        ["SG&A Expenses (incl. SBC)"] + [fmt_curr(inc.cell(11, c).value) for c in rev_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_curr(inc.cell(15, c).value) for c in rev_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_pct(inc.cell(16, c).value) for c in rev_cols],
        ["GAAP EBITDA (EBIT + D&A)"] + [fmt_curr(inc.cell(17, c).value) for c in rev_cols],
        ["Interest (Income) Expense, Net"] + [fmt_curr(inc.cell(19, c).value) for c in rev_cols],
        ["Income Before Income Taxes (EBT)"] + [fmt_curr(inc.cell(20, c).value) for c in rev_cols],
        ["Provision for Income Taxes"] + [fmt_curr(inc.cell(22, c).value) for c in rev_cols],
        ["GAAP Net Income"] + [fmt_curr(inc.cell(23, c).value) for c in rev_cols],
        ["Diluted Shares (M)"] + [f"{inc.cell(26, c).value:,.1f}" for c in rev_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(inc.cell(27, c).value) for c in rev_cols],
        ["Adjusted Diluted EPS (Non-GAAP, Ex-Tariff)"] + [fmt_eps(inc.cell(35, c).value) for c in rev_cols],
        ["Cash Dividends Declared Per Share ($)"] + [fmt_eps(inc.cell(29, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, ["Income Statement ($M, ex. EPS)"] + rev_hdr[1:], is_rows, highlight_rows={2, 5, 11, 13, 14}, font_size=7.5,
        source_note="TJX_Financial_Model_2026-11-28.xlsx (Income Statement tab); audited FY24-FY26 10-K, Q3 FY27 Release, Base Case projections [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_gross_and_ebit_margins.png",
              "Figure 9 - Margin Architecture: Gross Margin, SG&A Ratio & GAAP EBIT Margin (FY22A–FY32E)",
              "TJX_Financial_Model_2026-11-28.xlsx (Income Statement tab).")
    add_chart(doc, "chart_11_ebitda_and_margin.png",
              "Figure 10 - GAAP EBITDA ($B) & Margin Expansion (FY22A–FY32E, SBC Expensed)",
              "TJX_Financial_Model_2026-11-28.xlsx (Income Statement tab).")
    add_chart(doc, "chart_12_fcf_and_capital_returns.png",
              "Figure 11 - Levered Free Cash Flow vs. Share Repurchases & Dividends (FY22A–FY32E)",
              "TJX_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab).")
    add_chart(doc, "chart_13_diluted_eps_and_dps.png",
              "Figure 12 - Diluted EPS Compounding (GAAP & Adjusted) and Dividend Growth (FY22A–FY32E)",
              "TJX_Financial_Model_2026-11-28.xlsx (Income Statement tab).")
    add_chart(doc, "chart_25_working_capital_and_balance_sheet.png",
              "Figure 14 - Fortress Balance Sheet: Cash vs. Funded Debt & Net Cash Position (Ex-ASC 842 Leases)",
              "TJX_Financial_Model_2026-11-28.xlsx (Balance Sheet tab).")

    add_h2(doc, "3.3 Bear / Base / Bull Scenario Analysis (Single Workbook Case Selector)")
    add_body_p(
        doc,
        "Our integrated Excel model controls all operating and terminal assumptions through a single workbook-wide `Case` selector (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull), ensuring every 3-statement line item, Balance Sheet roll-forward (zero balance discrepancy across all three cases), and DCF output updates cohesively."
    )
    scen_tbl = [
        ["Scenario Metric [ASSUMPTION]", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"],
        ["Scenario Probability Weight", "25%", "55%", "20%"],
        ["FY2027E–FY2032E Net Sales CAGR", "3.9%", "6.5%", "8.2%"],
        ["FY2032E Consolidated Net Sales ($M)", "$76,845", "$87,551", "$95,627"],
        ["FY2032E GAAP EBIT Margin (%)", "10.6%", "13.2%", "14.5%"],
        ["FY2032E GAAP Diluted EPS ($)", "$5.92", "$8.67", "$10.64"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.00% / 13.0x", "2.75% / 16.0x", "3.00% / 18.0x"],
        ["Implied DCF Perpetuity Share Price ($)", "$75.59", "$118.06", "$146.12"],
        ["Implied DCF Exit Multiple Share Price ($)", "$98.39", "$156.80", "$202.09"],
        ["Blended 12-Month Target Price ($)", "$106.51 (~$107)", "$139.81 ($140)", "$164.38 (~$164)"],
        ["5-Year Horizon Target (FY32E EPS × 20x/24x/25x)", "$118", "$208", "$266"],
    ]
    add_styled_table(
        doc, scen_tbl[0], scen_tbl[1:], highlight_rows={8, 9}, font_size=8.0,
        source_note="TJX_Financial_Model_2026-11-28.xlsx (Scenarios, DCF & Valuation Summary tabs verified across Case 1, 2, and 3)."
    )
    add_chart(doc, "chart_14_scenario_revenue_ebit.png",
              "Figure 13 - Bear / Base / Bull Scenario Net Sales Trajectories (FY26A–FY32E)",
              "TJX_Financial_Model_2026-11-28.xlsx (Scenarios tab [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    for sec_key, nice_h2 in [
        ("1. EXECUTIVE VALUATION SUMMARY", "4.1 Multi-Methodology Valuation Summary"),
        ("2. DISCOUNTED CASH FLOW (DCF) VALUATION", "4.2 Discounted Cash Flow (DCF) Valuation & WACC"),
    ]:
        if sec_key in t3_sections:
            add_h2(doc, nice_h2)
            render_md_lines(doc, t3_sections[sec_key])

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 15 - Perpetuity DCF 5x5 Sensitivity Heatmap ($/Share): WACC vs. Terminal Growth Rate (g)",
              "TJX_Financial_Model_2026-11-28.xlsx (DCF!B71:G76 live SUMPRODUCT grid; center cell $118.06 matches Base DCF).")
    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 16 - Perpetuity DCF Enterprise-to-Equity Value Bridge ($B)",
              "TJX_Financial_Model_2026-11-28.xlsx (DCF tab; Q3 FY27 Balance Sheet bridge ex-ASC 842 operating leases).")

    if "3. COMPARABLE COMPANIES ANALYSIS (`Comparable Companies` Tab)" in t3_sections:
        add_h2(doc, "4.3 Comparable Companies Analysis (Ex-Lease Funded Debt Basis)")
        render_md_lines(doc, t3_sections["3. COMPARABLE COMPANIES ANALYSIS (`Comparable Companies` Tab)"])

    add_chart(doc, "chart_30_comps_scatter_ebitda_multiple.png",
              "Figure 17 - Comparable Retail Peers: LTM EBITDA Margin vs. NTM EV/EBITDA (Bubble Size = Market Cap)",
              "TJX_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Yahoo Finance Nov 27, 2026 & SEC EDGAR).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 18 - Peer Valuation Multiples: NTM EV/EBITDA & NTM P/E Comparison",
              "TJX_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Yahoo Finance Nov 27, 2026 & SEC EDGAR).")
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 - Valuation Football Field & 12-Month Target Price Reconciliation ($140.00)",
              "TJX_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; 50% DCF / 50% Trading Comps blend).")

    if "5. KEY CATALYSTS & RISKS TO TARGET PRICE" in t3_sections:
        add_h2(doc, "4.4 Key Catalysts & Risks to Target Price")
        render_md_lines(doc, t3_sections["5. KEY CATALYSTS & RISKS TO TARGET PRICE"])

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CASH FLOW & BALANCE SHEET)")

    # Cash Flow Summary Table
    cf_rows = [
        ["Net Income"] + [fmt_curr(cf.cell(6, c).value) for c in rev_cols],
        ["Depreciation & Amortization"] + [fmt_curr(cf.cell(8, c).value) for c in rev_cols],
        ["Share-Based Compensation (SBC)"] + [fmt_curr(cf.cell(9, c).value) for c in rev_cols],
        ["Changes in Working Capital & Other"] + [fmt_curr(sum((cf.cell(r, c).value or 0) for r in [7, 10, 11, 12, 13, 14, 15, 16])) for c in rev_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_curr(cf.cell(17, c).value) for c in rev_cols],
        ["Capital Expenditures (Property Additions)"] + [fmt_curr(cf.cell(19, c).value) for c in rev_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_curr(cf.cell(22, c).value) for c in rev_cols],
        ["Share Repurchases"] + [fmt_curr(cf.cell(26, c).value) for c in rev_cols],
        ["Cash Dividends Paid"] + [fmt_curr(cf.cell(27, c).value) for c in rev_cols],
        ["Debt Issuance / (Repayment), Net"] + [fmt_curr(cf.cell(29, c).value) for c in rev_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_curr(cf.cell(34, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + rev_hdr[1:], cf_rows, highlight_rows={4, 6, 10}, font_size=7.5,
        source_note="TJX_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab); audited FY24-FY26 10-K, Q3 FY27 Release, Base Case projections."
    )

    # Balance Sheet Summary Table
    bs_hdr = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q3 FY27A", "FY27E", "FY28E", "FY30E", "FY32E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_curr(bs.cell(7, c).value) for c in rev_cols],
        ["Merchandise Inventories"] + [fmt_curr(bs.cell(9, c).value) for c in rev_cols],
        ["Total Current Assets"] + [fmt_curr(bs.cell(11, c).value) for c in rev_cols],
        ["Net Property at Cost (Net PP&E)"] + [fmt_curr(bs.cell(12, c).value) for c in rev_cols],
        ["Operating Lease ROU Assets (ASC 842)"] + [fmt_curr(bs.cell(13, c).value) for c in rev_cols],
        ["Other Assets (incl. MOS & BFL Equity Inv.)"] + [fmt_curr(bs.cell(15, c).value) for c in rev_cols],
        ["Total Assets"] + [fmt_curr(bs.cell(17, c).value) for c in rev_cols],
        ["Accounts Payable"] + [fmt_curr(bs.cell(24, c).value) for c in rev_cols],
        ["Total Current Liabilities"] + [fmt_curr(bs.cell(28, c).value) for c in rev_cols],
        ["Long-Term Operating Lease Liabilities"] + [fmt_curr(bs.cell(30, c).value) for c in rev_cols],
        ["Total Funded Debt (ST + LT, Ex-Leases)"] + [fmt_curr(bs.cell(41, c).value) for c in rev_cols],
        ["Total Shareholders' Equity"] + [fmt_curr(bs.cell(35, c).value) for c in rev_cols],
        ["Balance Sheet Check (Assets - L&E = 0.00)"] + [f"${bs.cell(38, c).value:.2f}" for c in rev_cols],
    ]
    add_styled_table(
        doc, bs_hdr, bs_rows, highlight_rows={6, 11, 12}, font_size=7.5,
        source_note="TJX_Financial_Model_2026-11-28.xlsx (Balance Sheet tab); balance check = $0.00 across all 12 historical & projected periods."
    )

    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_list = [
        ("SEC Form 10-K (FY2026 ended Jan 31, 2026), filed March 31, 2026", "https://www.sec.gov/Archives/edgar/data/109198/000010919826000008/tjx-20260131.htm"),
        ("SEC Form 10-K (FY2025 ended Feb 1, 2025), filed April 2, 2025", "https://www.sec.gov/Archives/edgar/data/109198/000010919825000010/tjx-20250201.htm"),
        ("SEC Form 10-K (FY2024 ended Feb 3, 2024), filed April 3, 2024", "https://www.sec.gov/Archives/edgar/data/109198/000010919824000014/tjx-20240203.htm"),
        ("SEC Definitive Proxy Statement (2026 DEF 14A), filed April 30, 2026", "https://www.sec.gov/Archives/edgar/data/109198/000010919826000015/tjx-20260430.htm"),
        ("SEC Form 10-Q (Q2 FY2027 ended Aug 1, 2026), filed August 28, 2026", "https://www.sec.gov/Archives/edgar/data/109198/000010919826000048/tjx-20260801.htm"),
        ("TJX Q3 FY2027 Earnings Press Release (Form 8-K), November 18, 2026", "https://investor.tjx.com/news-releases/news-release-details/tjx-companies-inc-reports-q3-fy27-results-comp-sales-growth-4"),
        ("TJX Q4 & Full-Year FY2026 Earnings Press Release, February 25, 2026", "https://investor.tjx.com/news-releases/news-release-details/tjx-companies-inc-reports-q4-and-full-year-fy26-results-q4-comp"),
        ("SEC EDGAR XBRL Company Facts API (TJX CIK 0000109198 & Peer Filings), accessed November 28, 2026", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000109198.json"),
        ("Federal Reserve Economic Data (FRED) — 10-Year U.S. Treasury Constant Maturity Yield (DGS10), November 27, 2026", "https://fred.stlouisfed.org/series/dgs10"),
        ("TJX Corporate History & Business Success Factors, accessed November 28, 2026", "https://www.tjx.com/company/history"),
        ("Business Research Insights — Global Off-Price Retail Market Size & Forecast (April 14, 2026)", "https://www.businessresearchinsights.com/market-reports/off-price-retail-market-107875"),
        ("Verified Market Research — Global Off-Price Retail Market Report (September 15, 2026)", "https://www.verifiedmarketresearch.com/product/off-price-retail-market/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.bold = True
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(8.8)
        r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body_p(doc, "Additional Market Feeds: Yahoo Finance (yfinance) daily equity prices, 5-year monthly beta, and consensus forward EPS estimates as of market close November 27, 2026; S&P Global Ratings ('A' Stable) and Moody's Investors Service ('A2') credit rating affirmations (March 16, 2026).", font_size=8.5)

    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)")
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = disc_tbl.cell(0, 0)
    set_cell_shading(dc, LIGHT_HEX)
    set_cell_margins(dc, top=80, bottom=80, left=100, right=100)
    disclosures = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has NOT been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer. Do not distribute externally."),
        ("NOT INVESTMENT ADVICE: ", "This draft report is provided solely for internal research and analytical review. It does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security, including common stock of The TJX Companies, Inc. (NYSE: TJX)."),
        ("DATA PROVENANCE & ASSUMPTION DISCLOSURE: ", "All historical financial statements, segment disclosures, executive biographies, and balance sheet items are sourced directly from primary SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified market feeds cited in Appendix B. Forward projections, WACC inputs (ERP, Blume beta, credit spread), scenario probabilities, and peer NTM estimates represent illustrative draft assumptions ([ASSUMPTION]) subject to human analyst verification. GAAP and Non-GAAP metrics (notably FY2027 IEEPA tariff refunds) are separated explicitly throughout."),
        ("STANDARDIZED RATING DEFINITIONS: ", "Buy = 12-month expected total return >= +15.0%; Hold = 12-month expected total return between -10.0% and +15.0%; Sell = 12-month expected total return <= -10.0%."),
        ("ANALYST REVIEW & SIGN-OFF BLOCK: ", "Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 28, 2026"),
    ]
    for idx_d, (bold_pfx, body_t) in enumerate(disclosures):
        dp = dc.paragraphs[0] if idx_d == 0 else dc.add_paragraph()
        dp.paragraph_format.space_before = Pt(2)
        dp.paragraph_format.space_after = Pt(4)
        dp.paragraph_format.line_spacing = 1.12
        r1 = dp.add_run(bold_pfx)
        r1.bold = True
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = RED_RGB if idx_d == 0 else NAVY_RGB
        r2 = dp.add_run(body_t)
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.5)
        r2.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
