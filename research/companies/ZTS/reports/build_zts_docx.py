#!/usr/bin/env python3
"""
Task 5: Programmatically assemble the institutional Equity Research Initiation Report (.docx)
for Zoetis Inc. (NYSE: ZTS) using python-docx + openpyxl (data_only=True on recalculated workbook).
Zero raw markdown tokens (#, **, backticks) in rendered text. All 23 300-DPI charts embedded inline.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
ZTS_DIR = REPO_ROOT / "research" / "companies" / "ZTS"
MODEL_PATH = ZTS_DIR / "models" / "ZTS_Financial_Model_2026-11-30.xlsx"
RES_MD = ZTS_DIR / "reports" / "ZTS_Research_Document_2026-11-30.md"
VAL_MD = ZTS_DIR / "reports" / "ZTS_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ZTS_DIR / "reports" / "charts"
OUT_DOCX = ZTS_DIR / "reports" / "ZTS_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HDR_HEX = "D9E1F2"
ACCENT_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
BORDER_HEX = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x3A)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=45, bottom=45, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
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


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=RGB_DARK, base_bold: bool = False):
    """Parse inline **bold**, *italic*, `code`, and [text](url) cleanly with ZERO raw tokens left."""
    # First replace markdown links [label](url) with label (links handled explicitly in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.italic = True
            r.bold = base_bold
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = base_bold


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.style = doc.styles[f"Heading {level}"]
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(13)
        r.font.color.rgb = RGB_NAVY
        # Bottom border under H1
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    elif level == 2:
        r.font.size = Pt(11)
        r.font.color.rgb = RGB_NAVY
    else:
        r.font.size = Pt(10)
        r.font.color.rgb = RGB_DARK


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", font_size: float = 9.2) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.1
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     source_note: str | None = None,
                     font_size: float = 8.2) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = ACCENT_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.italic = True; sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.bold = True; cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.italic = True; sr.font.color.rgb = RGB_MUTED


def render_markdown_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None):
    """Convert clean markdown prose, bullets, subheadings, and tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Subheadings
        if line.startswith("### "):
            title = line[4:].strip()
            add_section_heading(doc, title, level=3)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_section_heading(doc, title, level=2)
            # Check if a chart hook triggers right after this heading
            for key, (fn, cap, src) in chart_hooks.items():
                if key.lower() in title.lower():
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Markdown table
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hi = set()
                for r_idx, raw_r in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in raw_r.strip("|").split("|")]
                    if len(cells) < len(hdrs):
                        cells += [""] * (len(hdrs) - len(cells))
                    cells = cells[:len(hdrs)]
                    if any(k in cells[0].lower() for k in ("total", "median", "blended", "zoetis inc.", "probability-weighted")):
                        hi.add(len(body))
                    body.append(cells)
                # Check if next line is an italic *Source:...*
                src_txt = None
                if i < len(lines) and lines[i].strip().startswith("*Source:"):
                    src_txt = lines[i].strip().strip("*").replace("Source:", "").replace("**", "").replace("`", "").strip()
                    i += 1
                add_styled_table(doc, hdrs, body, highlight_rows=hi, source_note=src_txt, font_size=7.8)
            continue
        # Bullets / numbered items
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            if line.startswith("- "):
                add_bullet_p(doc, line[2:].strip(), "•")
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", line)
                add_bullet_p(doc, m.group(2).strip(), m.group(1))
            i += 1
            continue
        # Italic source caption line alone
        if line.startswith("*") and line.endswith("*") and len(line) > 4:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4)
            clean_ital = line.strip("*").replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_ital)
            r.font.name = "Calibri"; r.font.size = Pt(8.2); r.italic = True; r.font.color.rgb = RGB_MUTED
            i += 1
            continue
        # Normal paragraph
        add_body_p(doc, line)
        i += 1


def extract_section(full_md: str, start_header: str, end_header: str | None = None) -> str:
    idx1 = full_md.find(start_header)
    if idx1 == -1:
        return ""
    if end_header:
        idx2 = full_md.find(end_header, idx1 + len(start_header))
        return full_md[idx1:idx2] if idx2 != -1 else full_md[idx1:]
    return full_md[idx1:]


def fmt_m(v) -> str:
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v) -> str:
    return f"{v*100:.1f}%"


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    price = float(ws_dcf["C8"].value)
    target = float(ws_val["C16"].value)
    target_raw = float(ws_val["C15"].value)
    upside = float(ws_val["C17"].value)
    div_yld = float(ws_val["C18"].value)
    tot_ret = float(ws_val["C19"].value)
    rating = str(ws_val["C20"].value)
    mcap = float(ws_dcf["C12"].value)
    ev = float(ws_dcf["C19"].value)
    shares = float(ws_dcf["C11"].value)
    wacc = float(ws_wacc["C30"].value)
    dcf_perp = float(ws_dcf["C50"].value)
    dcf_exit = float(ws_dcf["G50"].value)
    comps_val = float(ws_val["D9"].value)
    prob_val = float(ws_val["F29"].value)

    doc = Document()

    # Page Setup: US Letter, 0.70" margins (7.1" printable width for dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Zoetis Inc. (NYSE: ZTS) | Initiating Coverage — Buy ($120.00 Target)")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = RGB_MUTED

        # Running Footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")
        for r in fp.runs:
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = RGB_MUTED

        # First-page Footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: November 30, 2026 | Page 1")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_MUTED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Top Draft & Header Banner Table
    btbl = doc.add_table(rows=2, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_top = btbl.cell(0, 0)
    shade_cell(c_top, "9C0006")
    set_cell_margins(c_top, top=30, bottom=30, left=90, right=90)
    p_top = c_top.paragraphs[0]; p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(0); p_top.paragraph_format.space_after = Pt(0)
    rt = p_top.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rt.font.name = "Calibri"; rt.font.size = Pt(8.5); rt.bold = True; rt.font.color.rgb = RGB_WHITE

    c_hdr = btbl.cell(1, 0)
    shade_cell(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=70, bottom=70, left=100, right=100)
    p_hdr = c_hdr.paragraphs[0]
    p_hdr.paragraph_format.space_before = Pt(0); p_hdr.paragraph_format.space_after = Pt(2)
    r_ic = p_hdr.add_run("INITIATING COVERAGE   |   ZOETIS INC. (NYSE: ZTS)")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(14); r_ic.bold = True; r_ic.font.color.rgb = RGB_WHITE
    p_sub = c_hdr.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0); p_sub.paragraph_format.space_after = Pt(0)
    r_sub = p_sub.add_run("Global Animal Health & Veterinary Biopharmaceuticals   |   Report Date: November 30, 2026 (Market Close: November 27, 2026)")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.8); r_sub.italic = True; r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    for row in btbl.rows:
        row.cells[0].width = Inches(7.1)

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(2); sp0.paragraph_format.space_after = Pt(2)

    # Top 2-Column Tearsheet Grid: Left = Rating & Analyst Box (2.75"), Right = Figure 1 Stock Chart (4.35")
    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = grid.cell(0, 0), grid.cell(0, 1)
    left_c.width = Inches(2.75); right_c.width = Inches(4.35)
    shade_cell(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=20, bottom=20, left=50, right=20)

    # Rating Box inside Left Cell
    p_rat = left_c.paragraphs[0]
    p_rat.paragraph_format.space_before = Pt(0); p_rat.paragraph_format.space_after = Pt(3)
    rr1 = p_rat.add_run("RATING: ")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(10.5); rr1.bold = True; rr1.font.color.rgb = RGB_NAVY
    rr2 = p_rat.add_run(f"{rating.upper()}")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(12); rr2.bold = True; rr2.font.color.rgb = RGB_GREEN

    box_lines = [
        ("Price (2026-11-27):", f"${price:.2f}"),
        ("12M Price Target:", f"${target:.2f} (+{upside*100:.1f}%)"),
        ("Dividend Yield / Tot. Ret.:", f"{div_yld*100:.1f}% / +{tot_ret*100:.1f}%"),
        ("52-Week Range:", "$68.77 – $132.49"),
        ("Market Cap / Dil. Shares:", f"${mcap/1000:.1f}B / {shares:.1f}M"),
        ("Enterprise Value:", f"${ev/1000:.1f}B (Net Debt $7.5B)"),
        ("LTM EV/EBITDA | Fwd P/E:", "10.5x | 11.9x (FY27E Adj)"),
        ("Bear / Base / Bull:", "$81.35 / $119.87 / $154.07"),
    ]
    for k, v in box_lines:
        pl = left_c.add_paragraph()
        pl.paragraph_format.space_before = Pt(0.5); pl.paragraph_format.space_after = Pt(1.5)
        rk = pl.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.bold = True; rk.font.color.rgb = RGB_DARK
        rv = pl.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = RGB_NAVY if "Target" in k else RGB_DARK
        if "Target" in k:
            rv.bold = True

    p_an = left_c.add_paragraph()
    p_an.paragraph_format.space_before = Pt(5); p_an.paragraph_format.space_after = Pt(0)
    ra = p_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nReview Date: November 30, 2026\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = "Calibri"; ra.font.size = Pt(7.6); ra.italic = True; ra.font.color.rgb = RGB_MUTED

    # Right Cell: Figure 1 Chart
    pr_cap = right_c.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0); pr_cap.paragraph_format.space_after = Pt(1)
    rc = pr_cap.add_run("Figure 1 — ZTS 24M Price Action & Relative Performance")
    rc.font.name = "Calibri"; rc.font.size = Pt(8.2); rc.bold = True; rc.font.color.rgb = RGB_NAVY
    pr_img = right_c.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(0)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))

    # Section Bar
    sbar = doc.add_table(rows=1, cols=1)
    sbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    sc = sbar.cell(0, 0); sc.width = Inches(7.1); shade_cell(sc, BLUE_HDR_HEX)
    set_cell_margins(sc, top=25, bottom=25, left=80, right=80)
    ps = sc.paragraphs[0]; ps.paragraph_format.space_before = Pt(0); ps.paragraph_format.space_after = Pt(0)
    rs = ps.add_run("INITIATING COVERAGE — BUY ($120.00 TARGET) | PRICED FOR PERMANENT IMPAIRMENT, POSITIONED FOR STABILIZATION")
    rs.font.name = "Calibri"; rs.font.size = Pt(9.0); rs.bold = True; rs.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets (■)
    p1_bullets = [
        "**Asymmetric Deep-Value Entry in the Global Animal Health Leader:** Down -66.9% from its December 2021 peak ($249.27) and -37.8% from its February 2026 high ($132.49), Zoetis at $82.45 trades at 10.5x LTM GAAP EV/EBITDA, 13.1x FY2026E Adjusted P/E (14.8x GAAP), and a 6.7% LTM levered FCF yield — a -4.1x discount to our 10-peer median (14.7x) and -5.1x below half-as-profitable rival Elanco (15.6x, 20.7% EBITDA margin vs. Zoetis 41.1%). At $82.45, the market prices in our Bear Case ($81.35/sh, -0.6% 5Y CAGR), creating a ~3.5:1 skew to our $120.00 12M target (+45.5% upside).",
        "**Dermatology Erosion Is Real, But Inflection & Counter-Offensive Catalysts Are Underway:** Elanco's *Zenrelia* and Merck's *Numelvi* ended Zoetis's decade-long canine dermatology monopoly, driving a -13.5% YoY drop in 9M 2026 Dermatology ($1,145M) and May 2026's -21.5% guidance reset. Yet Q3 2026 filings show U.S. derm share loss slowed from 7pp in Q2 to 4pp in Q3, while U.S. FDA approval of *long-acting Cytopoint* (>60% of chronic itch doses) was pulled forward to Q4 2026E alongside *Simparica Duo* and FDA-approved *Convenia RTU* (Q1 2027).",
        "**Broad Portfolio Resilience & Next-Wave Chronic Disease Pipeline Offset U.S. Headwinds:** Despite -10% U.S. Companion Animal pressure in 9M 2026, consolidated revenue stayed positive (+0.4% to $7,121M) as Livestock surged +11% (+10% organic operational), Diagnostics climbed +12.9% (+VitalRADS acquisition, upcoming *OmniMax* analyzer), and Pain & Sedation stabilized flat YoY in Q3 ($200M) with 3-month OA mAbs *Lenivia* (97% sat.) and *Portela* (95% sat.) ramping ahead of canine CKD (2027E) and oncology (2028–2029E).",
        "**Leadership Reset, Margin Durability & FCF-Funded Deleveraging:** Appointed August 17, 2026 from GE HealthCare and Baxter, new EVP, CFO & COO James Saccaro oversees Finance and Manufacturing/Supply — raising FY26E Adjusted EPS guidance ($6.25–$6.35) and driving a $165M productivity program. With GAAP Gross Margin holding 70.8%–72.7% and EBIT Margin expanding to 40.2% by FY30E (SBC expensed), Zoetis generates $2.4B–$3.5B annual FCF to deleverage ahead of its $2.0B 2029 converts and fund organic buybacks.",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.13)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.04
        rb = p.add_run("■ ")
        rb.font.name = "Calibri"; rb.font.size = Pt(7.8); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
        add_rich_runs(p, b, font_size=7.8)

    # Bottom Page 1 Compact Financial Summary Table (FY2023A – FY2028E)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth %"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(34, c).value) for c in p1_cols],
        ["  GAAP EBITDA Margin %"] + [fmt_pct(ws_is.cell(35, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(29, c).value:.2f}" for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($)"] + [f"${ws_is.cell(38, c).value:.2f}" for c in p1_cols],
        ["Levered FCF (CFO - CapEx)"] + [fmt_m(ws_cf.cell(34, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (at $82.45)"] + [f"{ev / ws_is.cell(34, c).value:.1f}x" for c in p1_cols],
        ["P / E (Non-GAAP Adj., at $82.45)"] + [f"{price / ws_is.cell(38, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.3, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8],
        highlight_rows={0, 5, 6, 8},
        source_note="Zoetis FY24/FY25 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Base Case [ASSUMPTION]; SBC strictly expensed).",
        font_size=7.2
    )
    # Tighten Page 1 table row padding slightly so all 10 rows fit cleanly on Page 1
    p1_tbl = doc.tables[-1]
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Table of Contents fields populate automatically in Microsoft Word / LibreOffice. Section roadmap below summarizes report coverage:", font_size=8.5)
    toc_map = [
        ["Page 1", "Initiating Coverage Tearsheet — Buy ($120.00 Target, +45.5% Upside)"],
        ["Section 1", "Investment Thesis, 2025–2026 De-Rating Analysis & Key Risks"],
        ["Section 2", "Company 101 — Business Model, History, Governance, Products, GTM & Industry (Task 1)"],
        ["Section 3", "Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios (Task 2)"],
        ["Section 4", "Valuation Analysis — WACC, DCF, 5×5 Sensitivities, 10-Peer Comps & Football Field (Task 3)"],
        ["Appendix A", "Extended Financial Statements — Balance Sheet, Cash Flows & Debt Maturity Schedule"],
        ["Appendix B", "Data Sources & Primary SEC EDGAR References (Clickable Hyperlinks)"],
        ["Appendix C", "Mandatory Disclosures, Draft Status & Analyst Sign-Off Block"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], toc_map, col_widths=[1.4, 5.7], font_size=8.5)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_body_p(
        doc,
        "We initiate coverage of **Zoetis Inc. (NYSE: ZTS)** with a **Buy** rating and a **12-month Price Target of $120.00**, representing **+45.5% price upside** (+48.1% total return including the 2.6% dividend yield) from the November 27, 2026 closing price of $82.45. Our target is anchored on a disciplined blend of 50% DCF Perpetuity Growth ($121.16/sh at 7.97% WACC, 2.50% terminal growth, EOY discounting, SBC strictly expensed), 25% DCF Exit Multiple ($125.13/sh at 13.5x FY2030E GAAP EBITDA), and 25% Trading Comparables ($112.03/sh at 13.16x FY2027E GAAP EBITDA — a deliberate 1.5x discount to our 10-peer median of 14.66x)."
    )
    add_body_p(
        doc,
        "The central debate surrounding Zoetis after its -66.9% peak-to-trough collapse ($249.27 in December 2021 to $82.45 today) is whether the company represents an **asymmetric deep-value quality compounder** or a **structural moat-erosion value trap**. Based on exhaustive primary-filing verification across the FY2024 and FY2025 Form 10-Ks, Q3 2026 Form 10-Q, 2026 Proxy Statement, and 2025–2026 Form 8-Ks, our answer is nuanced but decisive: **Zoetis's decade-long U.S. dermatology monopoly is permanently over, yet the market has over-extrapolated a -13.5% dermatology rebasing into permanent enterprise decay.** At 10.5x LTM GAAP EV/EBITDA and 13.1x FY2026E Adjusted P/E, ZTS trades right at our Bear Case ($81.35/sh, which assumes negative -0.6% 5-year revenue CAGR and 530 bps of EBITDA margin compression), offering compelling downside protection paired with high-conviction 2027–2029 recovery catalysts."
    )
    add_section_heading(doc, "Five Core Investment Pillars", level=2)
    pillars = [
        "**Pillar 1 — Decelerating U.S. Dermatology Loss & Long-Acting Cytopoint Counter-Punch:** While Elanco's *Zenrelia* and Merck's *Numelvi* drove a -13.5% decline in 9M 2026 Dermatology ($1,145M vs. $1,324M), U.S. share loss narrowed from 7pp in Q2 2026 to 4pp in Q3 2026, and U.S. FDA approval for *long-acting Cytopoint* (protecting >60% of chronic itch doses in an injectable biologic modality insulated from oral JAK discounting) was pulled forward to Q4 2026E. Our Base Case conservatively models Dermatology bottoming at -3.0% in FY2027E before resuming modest +2.5%–4.5% growth in FY2028–2030E `[ASSUMPTION]`.",
        "**Pillar 2 — OA Pain mAb Stabilization & Next-Gen 3-Month Transition:** Following the February 2025 *Librela* FDA label update, Pain & Sedation stabilized flat YoY in Q3 2026 ($200M vs. $200M). Meanwhile, Zoetis's 3-month long-acting OA mAbs *Lenivia* (canine) and *Portela* (feline) launched across Europe, Canada, and Great Britain with 97% and 95% veterinarian satisfaction, positioning Pain & Sedation to re-accelerate from $811M (FY2026E) to $1,126M (FY2030E) `[ASSUMPTION]`.",
        "**Pillar 3 — Unappreciated Diversification Across Livestock, Vaccines & Diagnostics:** Post-MFA divestiture (Oct 2024 to Phibro), Zoetis's higher-margin Livestock franchise surged +11% reported (+10% organic operational) in 9M 2026 ($2,248M), Vaccines rose +8.1% ($1,580M), and Animal Health Diagnostics expanded +12.9% ($368M, +14.3% Q3) aided by the Q3 2026 *VitalRADS* teleradiology acquisition and upcoming *OmniMax* analyzer. These engines kept consolidated 9M 2026 revenue positive despite -10% U.S. Companion Animal contraction.",
        "**Pillar 4 — Industry-Best Margin Floor & Operational Reset Under CFO/COO James Saccaro:** Even in its trough year, Zoetis delivers 70.8%–71.7% GAAP gross margins and 39.3%–41.1% GAAP EBITDA margins — nearly double Elanco (20.7%) and Virbac (19.5%). Newly appointed EVP, CFO & COO James Saccaro (ex-GE HealthCare / Baxter CFO, started August 17, 2026) brings direct oversight over Finance and Global Manufacturing & Supply, executing a $165M restructuring/productivity program and targeting inventory DIO optimization (330d -> 308d) `[ASSUMPTION]`.",
        "**Pillar 5 — Self-Funded Deleveraging & Accretive Capital Returns:** Following FY2025's debt-funded buyback spike ($2.0B 0.25% convertible notes due June 2029), Zoetis's $2.4B–$3.5B annual levered FCF easily funds scheduled debt retirement (reducing gross debt from $9.04B to $6.54B and Net Debt/EBITDA from 1.9x to 0.6x by FY2030E), steady +6% dividend growth, and $0.9B–$1.2B/year of FCF-funded buybacks `[ASSUMPTION]`.",
    ]
    for p_txt in pillars:
        add_bullet_p(doc, p_txt, "•", font_size=9.2)

    add_chart(
        doc, "chart_06_9m26_franchise_inflection.png",
        "Figure 6 — The 2026 Divergence: 9M 2026 YoY Revenue Growth by Franchise & Segment",
        "Zoetis Q3 2026 Form 10-Q Note 4 & Q3 2026 Earnings Release Ex 99.1 (filed 2026-11-05)."
    )

    # Risk Summary Table (4 categories, 12 risks from Task 1)
    add_section_heading(doc, "Balanced Risk Summary & Disconfirming Evidence", level=2)
    res_full = RES_MD.read_text(encoding="utf-8")
    risk_md = extract_section(res_full, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    # Strip the top "## 9. RISK ASSESSMENT" header since we added our own H2
    risk_md_body = "\n".join(risk_md.splitlines()[1:])
    render_markdown_section(doc, risk_md_body)

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & INDUSTRY ANALYSIS (COMPANY 101)", level=1)
    comp101_md = extract_section(res_full, "## 1. COMPANY OVERVIEW", "## 9. RISK ASSESSMENT")
    comp101_hooks = {
        "1. COMPANY OVERVIEW": ("chart_05_species_mix_evolution.png", "Figure 5 — Revenue by Species: Companion Animal vs. Livestock (FY2022A–FY2030E)", "Zoetis FY24/FY25 10-K Note 4, Q3 26 10-Q, Revenue Model tab [ASSUMPTION]."),
        "4. PRODUCTS": ("chart_23_rd_and_pipeline_timeline.png", "Figure 17 — Sustained Innovation Firepower: R&D Expense ($M) & Intensity (FY22A–FY30E)", "Zoetis FY24/FY25 10-K, Income Statement tab [ASSUMPTION]."),
        "5. CUSTOMERS": ("chart_07_international_markets_breakdown.png", "Figure 7 — Top 12 International Markets: LTM Revenue & 9M 2026 Organic Growth", "Zoetis FY25 10-K Note 4 & Q3 26 Earnings Release Ex 99.1 (filed 2026-11-05)."),
        "7. COMPETITIVE LANDSCAPE": ("chart_16_competitive_margin_vs_growth.png", "Figure 15 — Profitability Leadership: LTM Gross Margin vs. EBITDA Margin Across 10 Peers", "yfinance live peer data (2026-11-30) & Zoetis Q3 26 10-Q."),
        "8. MARKET OPPORTUNITY": ("chart_15_tam_sam_som_evolution.png", "Figure 14 — Global Animal Health TAM, Serviceable Market (SAM) & Zoetis Revenue", "Industry market sizing & internal Base Case [ASSUMPTION]."),
    }
    render_markdown_section(doc, comp101_md, chart_hooks=comp101_hooks)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Performance & FY2026E Guidance Anchor", level=2)
    add_body_p(
        doc,
        "Between FY2022A and FY2025A, Zoetis compounded consolidated revenue from $8,080M to $9,467M (+5.4% 3Y CAGR, including a -$266M headwind in FY2025 from the October 31, 2024 MFA divestiture to Phibro), while expanding GAAP gross margin by +220 bps (69.6% to 71.8%) and GAAP EBIT margin by +140 bps (36.1% to 37.5%, with stock-based compensation strictly expensed). In 9M 2026, consolidated revenue remained essentially flat at $7,121M (+0.4% reported, -1% organic operational) as surging International (+9.4% to $3,438M) and Livestock (+11.1% to $2,248M) revenue offset U.S. Companion Animal contraction (-10.2% to $2,889M). GAAP Net Income in 9M 2026 declined -8.1% YoY to $1,883M ($4.51 diluted EPS vs. $4.60), burdened by $142M in productivity restructuring charges and a $78M Q3 PetMedix IPR&D impairment; excluding purchase accounting and certain significant items, 9M 2026 Non-GAAP Adjusted Net Income fell just -1.4% to $2,147M while Adjusted Diluted EPS rose +5.1% to $5.14 on a -6.4% lower diluted share count (Q3 2026 Form 10-Q & Ex 99.1)."
    )
    add_body_p(
        doc,
        "Our Base Case FY2026E forecast anchors directly to management's updated November 5, 2026 guidance: projected **FY2026E Revenue of $9,262M** (-2.2% reported) sits squarely at the midpoint of management's narrowed **$9,220M–$9,320M** range; **FY2026E GAAP Net Income of $2,307M ($5.57 GAAP Diluted EPS)** matches guidance of $2,300M–$2,340M ($5.50–$5.60); and **FY2026E Non-GAAP Adjusted Diluted EPS of $6.28** matches management's raised **$6.25–$6.35** outlook `[ASSUMPTION]`."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "Zoetis FY24/FY25 10-K, Q3 26 10-Q, Income Statement tab (Base Case [ASSUMPTION]).")

    # Full Consolidated Income Statement Table (FY22A–FY30E)
    add_section_heading(doc, "3.2 Consolidated Income Statement (GAAP Primary & Non-GAAP Memo)", level=2)
    is_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    is_hdrs = ["Line Item ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in is_cols]
    is_rows = [
        ["**Revenue**"] + [fmt_m(ws_is.cell(5, c).value) for c in is_cols],
        ["  YoY Growth %"] + ["—" if c == 3 else fmt_pct(ws_is.cell(6, c).value) for c in is_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["**Gross Profit**"] + [fmt_m(ws_is.cell(8, c).value) for c in is_cols],
        ["  Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in is_cols],
        ["SG&A (incl. SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in is_cols],
        ["R&D (incl. SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in is_cols],
        ["Intangible Amortization"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Restructuring & Acq/Div"] + [fmt_m(ws_is.cell(13, c).value) for c in is_cols],
        ["**GAAP EBIT (SBC Exp.)**"] + [fmt_m(ws_is.cell(15, c).value) for c in is_cols],
        ["  GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(16, c).value) for c in is_cols],
        ["Interest Expense, Net"] + [fmt_m(ws_is.cell(17, c).value) for c in is_cols],
        ["Other (Income)/Deduct"] + [fmt_m(ws_is.cell(18, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(19, c).value) for c in is_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(20, c).value) for c in is_cols],
        ["**GAAP Net Income (ZTS)**"] + [fmt_m(ws_is.cell(24, c).value) for c in is_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(27, c).value:.1f}" for c in is_cols],
        ["**GAAP Diluted EPS ($)**"] + [f"${ws_is.cell(29, c).value:.2f}" for c in is_cols],
        ["Memo: GAAP EBITDA"] + [fmt_m(ws_is.cell(34, c).value) for c in is_cols],
        ["  GAAP EBITDA Margin %"] + [fmt_pct(ws_is.cell(35, c).value) for c in is_cols],
        ["Memo: SBC (Expensed)"] + [fmt_m(ws_is.cell(36, c).value) for c in is_cols],
        ["Memo: Non-GAAP Adj. EPS"] + [f"${ws_is.cell(38, c).value:.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows, highlight_rows={0, 3, 9, 15, 17, 18},
        source_note="Zoetis FY24/FY25 Form 10-K, Q3 2026 Form 10-Q, Income Statement tab (Base Case [ASSUMPTION]).",
        font_size=6.9
    )

    add_section_heading(doc, "3.3 Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    assump_bullets = [
        "**Product Category & Segment Revenue Build (+3.5% FY25A–FY30E CAGR; +5.0% FY26E–FY30E CAGR):** Dermatology declines -16.5% in FY2026E ($1,465M) and -3.0% in FY2027E ($1,421M) as *Zenrelia* and *Numelvi* reach mature clinic penetration, before recovering +2.5%–4.5% in FY2028–2030E ($1,589M) aided by *long-acting Cytopoint*. Parasiticides grow +2.0% in FY2026E and +4.0%–6.0% in FY2027–2030E ($2,916M) on international growth and *Simparica Duo*. Pain & Sedation rebounds from -3.5% in FY2026E ($811M) to +4.5%–11.0% in FY2027–2030E ($1,126M) as *Lenivia* and *Portela* scale. Diagnostics compounds +10.5%–12.5% annually ($775M by FY2030E), while Vaccines compound +5.0%–5.5% ($2,508M by FY2030E). U.S. share stabilizes near 51.5% of Animal Health revenue (International ~48.5%).",
        "**Gross Margin & Operating Leverage Bridge (SBC Strictly Expensed):** GAAP Gross Margin troughs at 70.8% in FY2026E (per guidance ~29.1% COGS) before expanding +190 bps to 72.7% by FY2030E via companion animal biologic/diagnostic mix shift and manufacturing/supply efficiencies under CFO/COO Saccaro, while permanently embedding -100 bps of competitive derm/parasiticide rebating vs. prior peak potential. GAAP SG&A declines from 25.8% of revenue in FY2026E to 24.0% by FY2030E as 2026 productivity initiatives yield structural savings, R&D holds steady at 7.4%–7.7% ($713M–$833M/yr), and restructuring normalizes from $165M in FY2026E to $25M/yr. Consequently, GAAP EBIT margin expands from 34.2% (FY2026E) to 40.2% (FY2030E) and GAAP EBITDA margin reaches 44.9%.",
        "**Cash Flow, Working Capital & Capital Structure:** CapEx moderates from 6.6% of revenue in FY2025 ($621M) to 4.8%–5.2% ($478M–$540M/yr) following major manufacturing buildouts, while DIO improves gradually from 330 days to 308 days. Levered FCF expands from $2,431M in FY2026E (26.2% margin) to $3,469M by FY2030E (30.8% margin). Effective interest rate rises gradually from 2.73% (FY2026E) to 3.70% (FY2030E) as the $2.0B 0.25% convertible notes due June 2029 are partially refinanced ($1,500M new debt / $500M cash paydown), reducing total gross debt from $9,042M to $6,542M and Net Debt/EBITDA from 1.9x to 0.6x by FY2030E.",
    ]
    for b in assump_bullets:
        add_bullet_p(doc, b, "•", font_size=9.1)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Revenue by Major Product Category (FY2022A–FY2030E)", "Zoetis FY24/FY25 10-K Note 4, Q3 26 10-Q Note 4, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by GAAP Operating Segment: U.S. vs. International", "Zoetis FY24/FY25 10-K Note 19, Q3 26 10-Q Note 16, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_08_segment_margin_comparison.png", "Figure 8 — Segment Profitability: U.S. Margin Premium vs. International Expansion", "Zoetis FY25 10-K Note 19 & Q3 26 10-Q Note 16.")
    add_chart(doc, "chart_10_gross_and_ebit_margin_bridge.png", "Figure 9 — Consolidated GAAP Gross Margin & EBIT Margin Trajectory (FY2022A–FY2030E)", "Income Statement tab (Base Case [ASSUMPTION]; SBC strictly expensed).")
    add_chart(doc, "chart_11_ebitda_and_margin.png", "Figure 10 — Consolidated GAAP EBITDA ($M) & Margin Trajectory (FY2022A–FY2030E)", "Income Statement tab (Base Case [ASSUMPTION]; zero SBC add-back).")
    add_chart(doc, "chart_12_fcf_and_conversion.png", "Figure 11 — Levered Free Cash Flow, CapEx & FCF Margin Expansion (FY2022A–FY2030E)", "Cash Flow Statement tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_13_eps_gaap_vs_nongaap.png", "Figure 12 — GAAP vs. Non-GAAP Diluted EPS Growth & Buyback-Driven Share Count Shrinkage", "Income Statement tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_18_capital_allocation_waterfall.png", "Figure 16 — Capital Allocation Shift: From FY25 Debt-Funded Buybacks to FCF-Funded Returns", "Cash Flow Statement tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_25_working_capital_days.png", "Figure 18 — Working Capital Cycle: DIO Optimization Opportunity Under New CFO/COO", "Balance Sheet tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_26_debt_maturity_and_leverage.png", "Figure 19 — Credit Profile: Debt Maturity Wall & Rapid Deleveraging Trajectory", "Q3 2026 Form 10-Q Note 9 & Balance Sheet tab [ASSUMPTION].")

    # Section 3.4: Bear / Base / Bull Scenarios
    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(
        doc,
        "Our workbook incorporates a single live `Case` selector (`Scenarios!$B$4`) that dynamically switches every operating statement, balance sheet (maintaining `0.00` balance check across all three cases), cash flow statement, and DCF valuation across **Case 1 (Bear — 25% probability)**, **Case 2 (Base — 55% probability)**, and **Case 3 (Bull — 20% probability)**. The Bear Case explicitly tests the structural moat-erosion thesis: Dermatology contracts -18.5% in FY2026E and -10.0% in FY2027E, Parasiticides stall at +0.5%–1.5%, *Librela*/*Lenivia* fail to re-accelerate, consolidated 5-year revenue CAGR turns negative (-0.6%), and Gross Margin slips to 69.5% — yet even this harsh Bear Case produces **$81.35/sh** (-1.3% vs. $82.45), demonstrating that the equity already reflects severe competitive impairment."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebitda.png", "Figure 13 — Bear / Base / Bull Scenario Revenue & GAAP EBITDA Trajectories", "Scenarios tab (verified Case 1/2/3 runs [ASSUMPTION]).")

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + CHARTS 28, 29, 30, 32)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    val_full = VAL_MD.read_text(encoding="utf-8")
    val_body = extract_section(val_full, "## 1. COST OF CAPITAL")
    val_hooks = {
        "2. DISCOUNTED CASH FLOW": ("chart_29_dcf_value_bridge_waterfall.png", "Figure 21 — DCF Perpetuity Growth Valuation Bridge ($121.16/sh)", "DCF tab (Q3 2026 10-Q debt/cash bridge; 407.39M TSM diluted shares [ASSUMPTION])."),
        "3. COMPARABLE COMPANY": ("chart_30_comps_ev_ebitda_vs_margin.png", "Figure 22 — Relative Valuation Dislocation: LTM EV/EBITDA vs. EBITDA Margin", "Comparable Companies tab & yfinance live peer feed (2026-11-30)."),
        "4. BLENDED VALUATION": ("chart_32_valuation_football_field.png", "Figure 23 — Zoetis Inc. (NYSE: ZTS) Valuation Football Field Summary ($/share)", "Valuation Summary tab (50% DCF Perp / 25% DCF Exit / 25% Comps [ASSUMPTION])."),
    }
    render_markdown_section(doc, val_body, chart_hooks=val_hooks)
    # Also embed the mandatory 5x5 DCF Sensitivity Heatmap right after Valuation Analysis!
    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        f"Figure 20 — 5×5 DCF Sensitivity Heatmap ($/sh) | Base = ${dcf_perp:.2f} vs. Current ${price:.2f}",
        "DCF tab live SUMPRODUCT 5×5 matrix (EOY discounting; Base WACC 7.97%, g 2.50% [ASSUMPTION]).",
        width_in=5.5
    )

    # ==========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BS & CASH FLOW)", level=1)

    # Compact Balance Sheet Table (FY22A–FY30E)
    add_section_heading(doc, "A.1 Consolidated Balance Sheet Summary ($M)", level=2)
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in is_cols]
    bs_rows = [
        ["Cash & Short-Term Inv."] + [fmt_m(ws_bs.cell(6, c).value + ws_bs.cell(7, c).value) for c in is_cols],
        ["Accounts Receivable"] + [fmt_m(ws_bs.cell(8, c).value) for c in is_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(9, c).value) for c in is_cols],
        ["**Total Current Assets**"] + [fmt_m(ws_bs.cell(11, c).value) for c in is_cols],
        ["PP&E, Net"] + [fmt_m(ws_bs.cell(12, c).value) for c in is_cols],
        ["Goodwill & Intangibles"] + [fmt_m(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value) for c in is_cols],
        ["**TOTAL ASSETS**"] + [fmt_m(ws_bs.cell(18, c).value) for c in is_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(26, c).value) for c in is_cols],
        ["Long-Term Debt, Net"] + [fmt_m(ws_bs.cell(27, c).value) for c in is_cols],
        ["**TOTAL LIABILITIES**"] + [fmt_m(ws_bs.cell(31, c).value) for c in is_cols],
        ["**TOTAL EQUITY**"] + [fmt_m(ws_bs.cell(39, c).value) for c in is_cols],
        ["Balance Check (A - L - E)"] + [f"{ws_bs.cell(41, c).value:.2f}" for c in is_cols],
        ["Total Gross Debt"] + [fmt_m(ws_bs.cell(44, c).value) for c in is_cols],
        ["Net Debt"] + [fmt_m(ws_bs.cell(45, c).value) for c in is_cols],
        ["Net Debt / GAAP EBITDA"] + [f"{ws_bs.cell(47, c).value:.1f}x" for c in is_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, highlight_rows={6, 9, 10, 11}, source_note="Balance Sheet tab (FY22A–FY25A per 10-K; LTM Q3 26A = Sep 30, 2026 10-Q; Balance Check = 0.00 all periods).", font_size=6.8)

    # Compact Cash Flow Table (FY22A–FY30E)
    add_section_heading(doc, "A.2 Consolidated Cash Flow Summary ($M)", level=2)
    cf_hdrs = ["Cash Flow ($M)"] + [ws_cf.cell(4, c).value for c in is_cols]
    cf_rows = [
        ["Net Income (Before NCI)"] + [fmt_m(ws_cf.cell(6, c).value) for c in is_cols],
        ["D&A + SBC + Other Non-Cash"] + [fmt_m(ws_cf.cell(7, c).value + ws_cf.cell(8, c).value + ws_cf.cell(9, c).value) for c in is_cols],
        ["Working Capital Changes"] + [fmt_m(sum(ws_cf.cell(r, c).value for r in range(10, 14))) for c in is_cols],
        ["**Operating Cash Flow (CFO)**"] + [fmt_m(ws_cf.cell(14, c).value) for c in is_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(17, c).value) for c in is_cols],
        ["Acquisitions / STI / Divest."] + [fmt_m(ws_cf.cell(18, c).value) for c in is_cols],
        ["**Investing Cash Flow (CFI)**"] + [fmt_m(ws_cf.cell(19, c).value) for c in is_cols],
        ["Net Debt Issuance / (Repay)"] + [fmt_m(ws_cf.cell(22, c).value + ws_cf.cell(23, c).value) for c in is_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(24, c).value) for c in is_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(25, c).value) for c in is_cols],
        ["**Financing Cash Flow (CFF)**"] + [fmt_m(ws_cf.cell(27, c).value) for c in is_cols],
        ["**Levered FCF (CFO - CapEx)**"] + [fmt_m(ws_cf.cell(34, c).value) for c in is_cols],
        ["  Levered FCF Margin %"] + [fmt_pct(ws_cf.cell(35, c).value) for c in is_cols],
        ["Cash Tie-Out Check (CF - BS)"] + [f"{ws_cf.cell(37, c).value:.2f}" for c in is_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, highlight_rows={3, 11, 13}, source_note="Cash Flow Statement tab (Base Case [ASSUMPTION]; Ending Cash ties to BS = 0.00 all periods).", font_size=6.8)

    # Appendix B: Clickable Hyperlinked Data Sources & References
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES", level=1)
    sec_links = [
        ("Zoetis Inc. Q3 2026 Form 10-Q (period ended September 30, 2026; filed November 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000050/zts-20260930.htm"),
        ("Zoetis Inc. Q3 2026 Earnings Release Form 8-K & Exhibit 99.1 (filed November 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000048/exhibit99q32026.htm"),
        ("Zoetis Inc. Form 8-K — Appointment of Iris Knobloch to Board (filed October 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000044/zts-20261008.htm"),
        ("Zoetis Inc. Form 8-K — Q4 2026 $0.53 Dividend Declaration (filed October 8, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000042/zts-20261008.htm"),
        ("Zoetis Inc. Form 8-K — Appointment of James Saccaro as EVP, CFO & COO (filed August 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000119312526338080/d166736d8k.htm"),
        ("Zoetis Inc. 2026 Definitive Proxy Statement DEF 14A (filed April 8, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000015/zts-20260406.htm"),
        ("Zoetis Inc. FY2025 Form 10-K (period ended December 31, 2025; filed February 12, 2026)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528026000011/zts-20251231.htm"),
        ("Zoetis Inc. Form 8-K — $2.0B 0.25% Convertible Senior Notes due 2029 & Capped Calls (filed December 18, 2025)", "https://www.sec.gov/Archives/edgar/data/1555280/000119312525324853/d35588d8k.htm"),
        ("Zoetis Inc. FY2024 Form 10-K (period ended December 31, 2024; filed February 13, 2025)", "https://www.sec.gov/Archives/edgar/data/1555280/000155528025000102/zts-20241231.htm"),
        ("U.S. FDA Center for Veterinary Medicine — Librela Dear Veterinarian Letter (December 16, 2024)", "https://www.fda.gov/animal-veterinary/product-safety-information/dear-veterinarian-letter-notifying-veterinarians-about-adverse-events-reported-dogs-treated-librela"),
    ]
    for label, url in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(9); rb.bold = True; rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_body_p(doc, "Market & Peer Data: Live daily prices, 5Y monthly beta (0.678), 10Y U.S. Treasury yield (^TNX = 4.936% close 2026-11-27), EUR/USD spot FX (1.0891), and peer trading multiples sourced via yfinance as of November 27–30, 2026. Credit ratings sourced from S&P Global Ratings (BBB+ Stable, upgraded April 2025) and Moody's Investors Service (Baa1 Stable).", font_size=8.8)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst.",
        "**Not Investment Advice:** This internal draft is prepared strictly for analytical research and discussion purposes. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security. No investment decision should be made without independent verification and formal supervisory approval.",
        "**Data Integrity & Assumption Policy:** All historical financial figures are sourced from primary SEC EDGAR filings (CIK 0001555280) and live market feeds cited in Appendix B, and verified deterministically against SEC XBRL and live market ground truth. All forward operating projections, WACC inputs, terminal parameters, and TAM/market-share estimates represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review. GAAP and Non-GAAP metrics are explicitly separated; stock-based compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month expected price return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for d_txt in disc_items:
        add_body_p(doc, d_txt, space_after=4, font_size=8.8)

    # Mandatory Analyst Review Sign-Off Box
    sign_tbl = doc.add_table(rows=4, cols=2)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    sign_data = [
        ("Primary Reviewing Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Supervisory Analyst Sign-Off:", "[SUPERVISORY REVIEW — PENDING]"),
        ("Draft Staging Date:", "November 30, 2026 (Market Close: November 27, 2026)"),
        ("Publication / Distribution Status:", "DRAFT — INTERNAL REVIEW ONLY (DO NOT DISTRIBUTE EXTERNALLY)"),
    ]
    for i, (k, v) in enumerate(sign_data):
        c0, c1 = sign_tbl.cell(i, 0), sign_tbl.cell(i, 1)
        c0.width = Inches(2.4); c1.width = Inches(4.7)
        shade_cell(c0, BLUE_HDR_HEX); shade_cell(c1, ZEBRA_HEX)
        set_cell_margins(c0, top=40, bottom=40, left=70, right=70)
        set_cell_margins(c1, top=40, bottom=40, left=70, right=70)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r0.font.name = "Calibri"; r0.font.size = Pt(8.8); r0.bold = True; r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]; p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(8.8); r1.bold = (i == 3); r1.font.color.rgb = RGB_RED if i == 3 else RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
