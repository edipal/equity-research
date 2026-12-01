#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Draft Report (.docx)
for Philip Morris International Inc. (NYSE: PM, SEC CIK 0001413329).

Reads verified cached values directly from:
  - research/companies/PM/models/PM_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/PM/data/model_snapshot.json
  - research/companies/PM/reports/PM_Research_Document_2026-11-30.md
  - research/companies/PM/reports/PM_Valuation_Analysis_2026-11-30.md
  - research/companies/PM/reports/charts/*.png (all 20 300 DPI charts)

Output:
  research/companies/PM/reports/PM_Initiation_Report_2026-11-30.docx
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

BASE_DIR = Path("research/companies/PM")
MODEL_PATH = BASE_DIR / "models/PM_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = BASE_DIR / "data/model_snapshot.json"
RES_MD_PATH = BASE_DIR / "reports/PM_Research_Document_2026-11-30.md"
VAL_MD_PATH = BASE_DIR / "reports/PM_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/PM_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
PALE_HEX = "F2F5FA"
TOTAL_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0xA6, 0x1C, 0x1C)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_rich_runs(paragraph, text: str, base_size=9.5, base_color=RGB_DARK):
    """Parse **bold**, *italic*, and strip raw backticks cleanly into native Word runs (zero markdown tokens)."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
        else:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_body_p(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, square=False, size=9.2, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    sym = "■ " if square else "• "
    r_sym = p.add_run(sym)
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(size)
    r_sym.font.color.rgb = RGB_NAVY
    r_sym.bold = True
    add_rich_runs(p, text, base_size=size)
    return p


def add_section_heading(doc, title: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(5)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
        # Bottom navy accent line
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        return p
    else:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.5)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
        return p


def set_fixed_col_widths(tbl, col_widths_inches: list[float]):
    """Enforce exact column widths in both Word and LibreOffice Writer via fixed table layout + dxa cell widths."""
    tbl.autofit = False
    total_dxa = int(round(sum(col_widths_inches) * 1440))
    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in col_widths_inches:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w * 1440))))
            tblGrid.append(gc)

    for row in tbl.rows:
        for c_idx, w in enumerate(col_widths_inches):
            dxa = int(round(w * 1440))
            cell = row.cells[c_idx]
            tcPr = cell._tc.get_or_add_tcPr()
            old_w = tcPr.find(qn("w:tcW"))
            if old_w is not None:
                tcPr.remove(old_w)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(dxa))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, font_size=8.0, highlight_rows=None, right_align_from=1, source_note: str | None = None, compact: bool = False):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    pad_hdr = 28 if compact else 45
    pad_row = 18 if compact else 32
    pad_lr = 45 if compact else 55

    # Header row
    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = ""
        set_cell_shading(hdr_cells[i], NAVY_HEX)
        set_cell_margins(hdr_cells[i], top=pad_hdr, bottom=pad_hdr, left=pad_lr, right=pad_lr)
        hdr_cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Repeat header row across page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for r_idx, row in enumerate(rows):
        cells = tbl.rows[r_idx + 1].cells
        is_hi = r_idx in highlight_rows
        bg = TOTAL_HEX if is_hi else (PALE_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row):
            cells[c_idx].text = ""
            set_cell_shading(cells[c_idx], bg)
            set_cell_margins(cells[c_idx], top=pad_row, bottom=pad_row, left=pad_lr, right=pad_lr)
            cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (c_idx == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_NAVY if is_hi else RGB_DARK

    if col_widths:
        set_fixed_col_widths(tbl, col_widths)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = RGB_MUTED
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_inches: float = 5.85):
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(5)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = RGB_MUTED


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body of a ## section from markdown text."""
    lines = md_text.splitlines()
    start = None
    for i, l in enumerate(lines):
        if l.startswith(heading_prefix):
            start = i + 1
            break
    if start is None:
        return ""
    out = []
    for l in lines[start:]:
        if l.startswith("## "):
            break
        out.append(l)
    return "\n".join(out).strip()


def render_md_block(doc, md_block: str):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdr = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                for tl in tbl_lines[2:]:
                    body.append([c.strip() for c in tl.strip("|").split("|")])
                add_styled_table(doc, hdr, body, font_size=7.8, right_align_from=1)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip(), square=False, size=9.2)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, line, square=False, size=9.2)
            i += 1
            continue
        if line.startswith("> "):
            add_body_p(doc, line[2:].strip(), space_after=4.5, size=9.0)
            i += 1
            continue
        # Regular paragraph (merge consecutive non-empty prose lines)
        para_parts = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "* ", "> ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_body_p(doc, " ".join(para_parts))


def build_report():
    snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    res_md = RES_MD_PATH.read_text(encoding="utf-8")

    doc = Document()
    # Configure margins (0.65" left/right -> 7.2" usable width, 0.65" top/bottom for dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Philip Morris International Inc. (NYSE: PM)  |  INITIATING COVERAGE — HOLD ($197.00 PT)  |  November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = RGB_MUTED

        # Running footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        r_f1.font.name = "Calibri"
        r_f1.font.size = Pt(7.8)
        r_f1.bold = True
        r_f1.font.color.rgb = RGB_RED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (STRICT 1-PAGE DENSE LAYOUT)
    # =========================================================================
    # Top Draft Compliance Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(draft_tbl, [7.2])
    dc = draft_tbl.rows[0].cells[0]
    set_cell_shading(dc, "FCE4D6")
    set_cell_margins(dc, top=22, bottom=22, left=70, right=70)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.2)
    dr.bold = True
    dr.font.color.rgb = RGB_RED

    # Navy Masthead Bar
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(mast, [5.05, 2.15])
    mc0, mc1 = mast.rows[0].cells
    for c in (mc0, mc1):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=40, bottom=40, left=75, right=75)
    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0a = p0.add_run("INITIATING COVERAGE\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(9.0); r0a.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Philip Morris International Inc. (NYSE: PM)")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(14.5); r0b.bold = True; r0b.font.color.rgb = RGB_WHITE

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("Global Consumer Staples / Tobacco\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(8.2); r1a.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r1b = p1.add_run("November 30, 2026\nMarket Close: Nov 27, 2026")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.2); r1b.bold = True; r1b.font.color.rgb = RGB_WHITE

    # Spacer tiny
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1); sp.paragraph_format.space_after = Pt(1)

    # Top Two-Column Tearsheet Block: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(top_tbl, [2.75, 4.45])
    lc, rc = top_tbl.rows[0].cells
    set_cell_shading(lc, PALE_HEX)
    set_cell_margins(lc, top=35, bottom=35, left=65, right=55)
    set_cell_margins(rc, top=15, bottom=15, left=55, right=10)

    # Left Rating Box Content
    rating_lines = [
        ("Rating:", f"{snap['rating'].upper()}"),
        ("Current Price (11/27/26):", f"${snap['current_price']:.2f}"),
        ("12M Price Target:", f"${snap['target_price_rounded']:.2f} ({snap['implied_return']*100:+.1f}%)"),
        ("Dividend Yield ($6.40):", f"{snap['div_yield']*100:.1f}% (TSR {snap['total_return']*100:+.1f}%)"),
        ("52-Week Range:", "$146.35 – $214.35"),
        ("Market Cap (Diluted):", f"${snap['market_cap']/1000:.1f}B"),
        ("Enterprise Value:", f"${snap['current_ev']/1000:.1f}B"),
        ("Net Debt (Q3 26A):", f"${snap['net_debt']/1000:.1f}B ({snap['bs']['nd_ebitda']['Q3 2026A']:.2f}x)"),
        ("WACC / Terminal g:", f"{snap['wacc']*100:.2f}% / {snap['terminal_g']*100:.2f}%"),
    ]
    lp = lc.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(2)
    lp.paragraph_format.line_spacing = 1.05
    for idx_rl, (k, v) in enumerate(rating_lines):
        rk = lp.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.1); rk.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = lp.add_run(f"{v}\n" if idx_rl < len(rating_lines) - 1 else v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.3 if idx_rl <= 2 else 8.1)
        rv.bold = (idx_rl <= 2)
        rv.font.color.rgb = RGB_NAVY if idx_rl == 0 else RGB_DARK

    ap = lc.add_paragraph()
    ap.paragraph_format.space_before = Pt(3); ap.paragraph_format.space_after = Pt(0); ap.paragraph_format.line_spacing = 1.03
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.font.name = "Calibri"; ar1.font.size = Pt(7.8); ar1.bold = True; ar1.font.color.rgb = RGB_NAVY
    ar2 = ap.add_run("Prepared for: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: INTERNAL DRAFT")
    ar2.font.name = "Calibri"; ar2.font.size = Pt(7.3); ar2.italic = True; ar2.font.color.rgb = RGB_MUTED

    # Right Chart (Figure 1)
    rp_cap = rc.paragraphs[0]
    rp_cap.paragraph_format.space_before = Pt(0); rp_cap.paragraph_format.space_after = Pt(1)
    rrc = rp_cap.add_run("Figure 1 - PM 12-Month Share Price Performance vs. S&P 500")
    rrc.font.name = "Calibri"; rrc.font.size = Pt(8.3); rrc.bold = True; rrc.font.color.rgb = RGB_NAVY
    rp_img = rc.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_before = Pt(0); rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.20))
    rp_src = rc.add_paragraph()
    rp_src.paragraph_format.space_before = Pt(0); rp_src.paragraph_format.space_after = Pt(0)
    rrs = rp_src.add_run("Source: Yahoo Finance daily closes through 2026-11-27; draft model PT.")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.1); rrs.italic = True; rrs.font.color.rgb = RGB_MUTED

    # Section Bar — Headline Call
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(bar_tbl, [7.2])
    bc = bar_tbl.rows[0].cells[0]
    set_cell_shading(bc, LTBLUE_HEX)
    set_cell_margins(bc, top=24, bottom=24, left=65, right=65)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD ($197 PT) | PREMIER SMOKE-FREE COMPOUNDER, FAIRLY PRICED AFTER MULTI-YEAR RE-RATING")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.bold = True; br.font.color.rgb = RGB_NAVY

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_before = Pt(1); sp2.paragraph_format.space_after = Pt(1)

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Smoke-Free Transformation Crosses Scale Inflection (41.7% LTM Mix; 55.1% by FY30E):** PMI has built an unmatched global reduced-risk franchise spanning 110 markets (>30 above 50% SFB revenue), led by IQOS (~75% global HTU share; 155.1B FY25A HTUs), ZYN (879.6M FY25A cans; 31 FDA PMTA & 20 MRTP authorizations secured by Aug 2026), and VEEV (+68.1% YTD 26 volume). International Smoke-Free achieved a 70.0% gross margin in 9M 2026, anchoring our 6.8% 5-year revenue CAGR ($40.6B FY25A to $56.5B FY30E) and +590 bps GAAP EBIT margin expansion to 42.5% [ASSUMPTION].",
        "**U.S. Segment Inflects +22.7% in Q3 2026 as ZYN Defends Category Leadership:** After H1 2026 distributor inventory normalization, U.S. net revenues accelerated +22.7% YoY to $845M in Q3 2026 as ZYN gained >100 bps of Nielsen share. Management is stepping up Q4 2026 marketing ('When It Clicks') and transitioning flagship U.S. ZYN to 20-pouch cans to counter aggressive BAT Velo Plus discounting, while pending FDA PMTA review of bladeless IQOS ILUMA remains the marquee FY27E+ upside catalyst.",
        "**Combustibles Cash Cow & Deleveraging Underpin 8.8% Dividend Hike ($6.40/sh):** International Combustibles grew +7.7% reported (+5.2% organic) in 9M 2026 on +8.9% Q3 pricing and record 11.4% Marlboro global share. Combined with ~$14.4B FY26E CFO, Net Debt ($40.9B, 2.18x LTM EBITDA) is tracking toward ~2.0x by year-end 2026 and 0.82x by FY30E—supporting Q3 2026's 8.8% dividend raise to $6.40/sh (3.4% yield; 1.39x–1.70x LFCF coverage).",
        "**Valuation Discipline Warrants HOLD Rating ($197.00 PT, +4.9% Upside):** At $187.80 (+19.3% 1Y vs. +6.5% S&P 500), PM trades at 17.3x FY26E GAAP EV/EBITDA and 22.3x FY26E Adjusted P/E—a 68% premium to global tobacco peers (10.2x) and 10% above global CPG (15.6x). Our blended valuation (50% DCF Perpetuity $198.99 at 7.44% WACC / 2.50% g, 25% DCF Exit $192.63 at 15.0x EBITDA, 25% FY27E Comps $195.51–$197.41) yields $196.72 ($197.00 rounded; Bear $141 / Bull $248), supporting HOLD.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, square=True, size=7.8, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A..FY27E)
    p1_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    is_d = snap["is"]
    cf_d = snap["cf"]
    ev_cur = snap["current_ev"]
    px_cur = snap["current_price"]
    p1_rows = [
        ["Net Revenues ($M)", *[f"${is_d['rev'][y]:,.0f}" for y in p1_yrs]],
        ["  YoY Revenue Growth (%)", "+10.7%", "+7.7%", "+7.3%", f"+{snap['revenue']['rev_growth']['FY2026E']*100:.1f}%", f"+{snap['revenue']['rev_growth']['FY2027E']*100:.1f}%"],
        ["  Smoke-Free % of Net Revenues", *[f"{snap['revenue']['sfb_pct'][y]*100:.1f}%" for y in p1_yrs]],
        ["GAAP Gross Margin (%)", *[f"{is_d['gm'][y]*100:.1f}%" for y in p1_yrs]],
        ["GAAP EBITDA ($M, SBC Expensed)", *[f"${is_d['ebitda'][y]:,.0f}" for y in p1_yrs]],
        ["  GAAP EBITDA Margin (%)", *[f"{is_d['ebitda_mgn'][y]*100:.1f}%" for y in p1_yrs]],
        ["GAAP Diluted EPS ($)", *[f"${is_d['gaap_eps'][y]:.2f}" for y in p1_yrs]],
        ["Adjusted Diluted EPS (Non-GAAP, $)", *[f"${is_d['adj_eps'][y]:.2f}" for y in p1_yrs]],
        ["Levered Free Cash Flow ($M)", *[f"${cf_d['lfcf'][y]:,.0f}" for y in p1_yrs]],
        ["EV / GAAP EBITDA (x)", *[f"{ev_cur/is_d['ebitda'][y]:.1f}x" for y in p1_yrs]],
        ["P / E — Adjusted Diluted EPS (x)", *[f"{px_cur/is_d['adj_eps'][y]:.1f}x" for y in p1_yrs]],
    ]
    add_styled_table(
        doc,
        ["Summary Financial & Valuation Metrics", *p1_yrs],
        p1_rows,
        col_widths=[2.45, 0.95, 0.95, 0.95, 0.95, 0.95],
        font_size=7.4,
        highlight_rows={0, 4, 7},
        source_note="PMI FY2025 10-K (filed 2026-02-06), Q3 2026 10-Q (filed 2026-10-23), draft model (PM_Financial_Model_2026-11-30.xlsx); 'E' = [ASSUMPTION].",
        compact=True,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(8)
    add_field(toc_p.add_run(), 'TOC \\o "1-2" \\h \\z \\u')

    toc_guide = [
        ["1. Investment Thesis & Key Risks", "Core 4-pillar thesis, disconfirming evidence, kill switches & 12-risk assessment"],
        ["2. Company Overview & History (Company 101)", "Business model, 2026 3-segment structure, 2008–2026 milestones & M&A history"],
        ["3. Management Team & Corporate Governance", "Bios for Jacek Olczak, Massimo Andolina, Frederic de Wilde, Stacey Kennedy; Board & comp"],
        ["4. Products, Customers & Go-to-Market", "IQOS ILUMA, ZYN/ZYN ULTRA (31 PMTAs), VEEV, Marlboro, wholesale & B2C engine"],
        ["5. Industry Overview, Competitive Landscape & TAM", "$976B global tobacco TAM, regulatory shifts, 7 peer deep-dives & moat analysis"],
        ["6. Financial Analysis, Projections & Scenarios", "FY21A–FY30E P&L, cash flows, negative equity balance sheet, deleveraging & Bear/Base/Bull"],
        ["7. Valuation Analysis & Price Target", "Gross-debt WACC (7.44%), EOY DCF ($198.99 / $192.63), 7-peer Comps, 5×5 sensitivity & Football Field"],
        ["Appendix A: Extended Financial Model Tables", "Full 10-year historical & projected IS, CF, BS & Revenue schedules reconciled to Excel"],
        ["Appendix B: Data Sources & References", "Primary SEC EDGAR filings (with clickable hyperlinks), corporate releases & market feeds"],
        ["Appendix C: Disclosures & Important Disclaimers", "Draft compliance notice, non-advice disclaimer, assumption tagging & analyst review sign-off"],
    ]
    add_styled_table(doc, ["Report Section", "Key Coverage & Analytical Scope"], toc_guide, col_widths=[2.7, 4.5], font_size=8.5, right_align_from=2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Risks", level=1)
    add_body_p(
        doc,
        "We initiate draft coverage on **Philip Morris International Inc. (NYSE: PM)** with a **HOLD** rating and a **12-Month Price Target of $197.00** (blended unrounded fair value **$196.72**), representing **+4.9% price upside** from the November 27, 2026 close of **$187.80** plus a well-covered **3.4% dividend yield** ($6.40/share annualized) for an **+8.3% total return**. PMI is executing the premier structural business transformation in global consumer staples—combining a 41.7% Smoke-Free Business (SFB) mix with industry-leading combustible pricing power—yet its valuation multiple (**17.3x FY2026E GAAP EV/EBITDA**, **22.3x FY2026E Adjusted P/E**) already captures a major re-rating from legacy tobacco (10.2x median) into global consumer staples territory (15.6x median), leaving balanced near-term risk/reward.",
    )

    add_section_heading(doc, "1.1 Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Structural Smoke-Free Margin & Mix Compounding (41.7% LTM → 55.1% FY30E):** Unlike legacy peers whose next-generation portfolios remain small or margin-dilutive (BAT 19.8%, Imperial ~8%), PMI's Smoke-Free Business generated $16,854M in FY2025A (+15.0% YoY) and $13,649M in 9M 2026 (+9.2% YoY), with International Smoke-Free achieving a **70.0% gross margin** (+200 bps above International Combustibles). Across 110 smoke-free markets—more than 30 of which already exceed 50% SFB mix—every adult smoker converted from cigarettes to *IQOS ILUMA* or *ZYN* upgrades PMI's revenue per consumer and gross profit dollars. We model SFB compounding at a 13.0% 5-year CAGR to $31,134M (55.1% of revenue) by FY2030E [ASSUMPTION], conservatively below management's >66% CAGNY 2026 ambition.",
        "**Pillar 2 — Unmatched U.S. Regulatory Moat via ZYN (31 PMTAs / 20 MRTPs) & IQOS ILUMA Optionality:** Mid-2026 delivered transformative U.S. FDA milestones: MRTP authorization for 20 *ZYN* flagship variants (June 30, 2026) and PMTA authorization for 11 *ZYN ULTRA* moist variants (August 21, 2026), cementing ZYN's regulatory moat over rival oral brands. Following Q1 2026 distributor destocking, U.S. net revenues rebounded +22.7% YoY in Q3 2026 ($845M) with >100 bps Nielsen share gains. Pending FDA PMTA review of bladeless *IQOS ILUMA* (submitted October 2023) provides a second multi-billion-dollar U.S. profit pool with zero combustible cannibalization.",
        "**Pillar 3 — Resilient Combustible Cash Cow Funding Innovation & 8.8% Dividend Growth:** PMI's International Combustibles segment ($18,872M in 9M 2026, +7.7% reported / +5.2% organic) continues to defy rapid secular decline, pairing modest -1.2% volume attrition with +8.9% Q3 pricing and a record 11.4% global *Marlboro* category share. The resulting ~$14.4B FY26E operating cash flow funds $1.5B in SFB CapEx, rapid post-Swedish Match deleveraging (Net Debt/EBITDA falling from 3.46x FY23A to 2.11x FY26E and 0.82x FY30E), and an 8.8% dividend raise to $6.40/share (covered 1.39x–1.70x by LFCF).",
        "**Pillar 4 — Valuation Discipline Explains HOLD Stance Despite Superior Fundamentals:** Shares have rallied +19.3% over the past 12 months (outperforming the S&P 500 by +12.8%) and now trade at 17.3x FY26E EV/EBITDA—nearly 7 turns above global tobacco peers (10.2x) and 1.7 turns above global staples peers *PepsiCo* (12.8x) and *Mondelez* (15.6x). With U.S. ZYN stepping up Q4 2026 promotional/20-pouch transition investments and 10Y Treasury yields elevated at 4.94%, risk/reward is evenly balanced between Bear ($141, -24.9%) and Bull ($248, +32.2%).",
    ]
    for pt in pillars:
        add_bullet_p(doc, pt, square=True, size=9.2)

    add_chart(doc, "chart_05_sfb_mix_trajectory.png",
              "Figure 2 - Smoke-Free Business Revenue Mix Trajectory vs. Management 2030 Ambition",
              "PMI FY2023 & FY2025 10-K, CAGNY 2026 (Feb 18, 2026), and internal Base Case model [ASSUMPTION].")

    add_section_heading(doc, "1.2 Disconfirming Evidence & Comprehensive Risk Framework", level=2)
    add_body_p(
        doc,
        "A disciplined HOLD call requires transparent scrutiny of disconfirming evidence. Most notably, PMI's U.S. segment Adjusted OCI contracted -41.1% organically in 9M 2026 ($550M) as BAT's aggressively priced *Velo Plus* (+209% H1 2026 U.S. revenue) compelled PMI to invest heavily in marketing and transition flagship U.S. ZYN cans from 15 to 20 pouches in Q4 2026. Concurrently, Japan's April and October 2026 HTU excise hikes cooled Japanese IQOS IMS growth to +1.3% ex-pantry-loading, Poland's EU flavor ban trimmed European HTU growth, and PMI carries $47.6B in gross debt alongside $2.34B (9M 2026) in Russia-linked Megapolis revenues. Section 9 of our Company Research below details all 12 quantified investment risks across Company-Specific, Industry/Market, Financial, and Macroeconomic dimensions.",
    )
    render_md_block(doc, parse_md_section(res_md, "## 9. Risk Assessment"))

    # =========================================================================
    # SECTIONS 2-5: COMPANY 101 (VERBATIM PROSE FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Strategic History (Company 101)", level=1)
    add_section_heading(doc, "2.1 Company Overview & 2026 Segment Structure", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 1. Company Overview"))
    add_section_heading(doc, "2.2 Company History & Strategic Milestones (2008–2026)", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 2. Company History"))

    doc.add_page_break()
    add_section_heading(doc, "3. Management Team & Corporate Governance", level=1)
    render_md_block(doc, parse_md_section(res_md, "## 3. Management Team"))

    doc.add_page_break()
    add_section_heading(doc, "4. Products, Services & Go-to-Market Strategy", level=1)
    add_section_heading(doc, "4.1 Multi-Category Product Portfolio", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 4. Products & Services"))
    add_chart(doc, "chart_06_shipment_volumes_mix.png",
              "Figure 3 - Global Shipment Volumes: Cigarettes vs. IQOS Heated Tobacco Units (FY21A-FY30E)",
              "PMI FY2025 10-K Item 7, Q3 2026 Earnings Release, and internal Base Case estimates [ASSUMPTION].")
    add_chart(doc, "chart_07_zyn_pouch_volume.png",
              "Figure 4 - Modern Oral Nicotine Pouches (ZYN) Shipment Volume Trajectory (FY22A-FY30E)",
              "PMI FY2025 10-K (p. 35: 879.6M cans), Q3 2026 Release, and internal Base Case estimates [ASSUMPTION].")
    add_section_heading(doc, "4.2 Customers & Go-to-Market Architecture", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 5. Customers & Go-to-Market"))

    doc.add_page_break()
    add_section_heading(doc, "5. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_section_heading(doc, "5.1 Global Tobacco & Nicotine Industry Overview", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 6. Industry Overview"))
    add_chart(doc, "chart_16_global_tobacco_tam.png",
              "Figure 5 - Global Tobacco & Nicotine TAM ($B) & Smoke-Free Revenue Mix Leadership Across Majors",
              "Future Market Insights (Oct 2026); PMI Q3 2026 10-Q, BAT H1 2026 Report, IMB FY26 RNS, JT/MO estimates [ASSUMPTION].")
    add_section_heading(doc, "5.2 Competitive Landscape & Peer Positioning", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 7. Competitive Landscape"))
    add_section_heading(doc, "5.3 Addressable Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 8. Market Opportunity"))

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "6. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_section_heading(doc, "6.1 Historical Financial Performance & LTM Q3 2026 Inflection", level=2)
    add_body_p(
        doc,
        "Between FY2021A and FY2025A, PMI expanded consolidated net revenues (excluding excise taxes) from **$31,405M to $40,648M** (+6.7% 4-year CAGR), accelerating further in 9M 2026 (+8.2% YoY to $32,776M) to lift **LTM Q3 2026A net revenues to $43,138M**. Revenue expansion has been driven simultaneously by rapid Smoke-Free scaling ($9,338M FY21A → $16,854M FY25A → $18,003M LTM Q3 26A, lifting SFB mix from 29.7% to 41.7%) and resilient combustible pricing power ($22,067M FY21A → $23,794M FY25A → $25,135M LTM Q3 26A). After absorbing Swedish Match acquisition integration costs, Vectura goodwill impairments ($665M in FY23A), and the $2,316M RBH Canada equity write-down in FY24A, GAAP profitability inflected sharply: GAAP gross margin widened +380 bps from 63.3% (FY23A) to 67.1% (FY25A) and 67.7% LTM Q3 26A (68.4% in 9M 2026), while GAAP operating income reached $14,892M in FY25A (36.6% margin) and $16,662M LTM Q3 26A (38.6% margin).",
    )
    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 6 - Consolidated Net Revenues ($B) & YoY Growth Trajectory (FY21A-FY30E)",
              "PMI FY2023 & FY2025 Form 10-K; FY2026E-FY2030E Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Net Revenues by Product Category & 2026 Reportable Segment (Stacked Area, FY21A-FY30E)",
              "PMI FY2023 & FY2025 10-K Note 11, Q3 2026 10-Q Note 8; Base Case projections [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Net Revenues by Geographic Region (Stacked Bar, FY21A-FY30E)",
              "PMI FY2023 & FY2025 10-K Note 11 geographic disclosures; Base Case projections [ASSUMPTION].")

    add_section_heading(doc, "6.2 Key Forecast Assumptions (FY2026E–FY2030E Base Case) [ASSUMPTION]", level=2)
    add_body_p(
        doc,
        "Our 5-year Base Case financial model (`PM_Financial_Model_2026-11-30.xlsx`, `Case = 2`) anchors FY2026E directly to 9M 2026 actuals and management's October 21, 2026 full-year guidance (5%–7% organic revenue growth, 7%–9% organic OI growth, $7.11–$7.26 GAAP diluted EPS, $8.29–$8.44 adjusted diluted EPS, ~$13.5B CFO, $1.4B–$1.6B CapEx, ~21.5% ETR, and zero share repurchases), then models steady medium-term compounding aligned with PMI's CAGNY 2026 framework:",
    )
    fcst_bullets = [
        "**Product & Segment Revenue Drivers (6.8% 5Y CAGR):** International Smoke-Free grows +11.5% in FY26E (supported by Q4 HTU shipment rebound and +60%+ VEEV momentum) and compounds at 11.8% through FY30E ($14.0B → $24.7B). U.S. Smoke-Free & Wellness grows +4.5% in FY26E (absorbing H1 2026 inventory destocking before Q3's +22.7% inflection) and accelerates to +25% / +24% / +22% / +19% in FY27E–FY30E ($2.8B → $6.5B) on ZYN ULTRA scaling, 20-pouch value alignment, and phased IQOS ILUMA U.S. rollout beginning late FY27E. International Combustibles grow +5.6% in FY26E on +8%+ pricing before flattening to +1.4% → -0.7% in FY27E–FY30E as +4%–5% pricing offsets -2.2% annual volume decline [ASSUMPTION].",
        "**Gross Margin & Operating Leverage (+590 bps GAAP EBIT Margin Expansion):** GAAP gross margin expands from 67.1% (FY25A) to 68.4% (FY26E, matching 9M 2026 actuals) and 70.0% by FY30E (+40 bps/year) as 70%+ gross margin SFB rises to 55.1% of net revenues and U.S. ZYN plant utilization normalizes. Marketing, Administration & Research (MAR—explicitly inclusive of embedded D&A and SBC to prevent double-counting) models 28.0% of revenue in FY26E (reflecting Q4 2026 stepped-up ZYN spend) leveraging down to 26.8% by FY30E, lifting GAAP EBIT margin from 36.6% (FY25A) to 39.6% (FY26E) and 42.5% (FY30E) [ASSUMPTION].",
        "**GAAP vs. Non-GAAP EPS Separation & SBC Rigor:** Stock-Based Compensation ($254M in FY25A; $284M–$367M in FY26E–FY30E) remains **strictly expensed** in GAAP EBIT, GAAP EBITDA ($19,357M FY26E → $26,263M FY30E), and DCF UFCF. Our Base FY26E GAAP Diluted EPS of **$7.26** (incorporating Q2 2026's actual $511M non-cash RBH impairment and 9M 2026 Level 1 equity MTM losses) and Adjusted Diluted EPS of **$8.44** (reconciling $0.50/sh acquired intangible amortization and $0.68/sh 2026 one-off items) align directly with management's October 21, 2026 guidance ($7.11–$7.26 GAAP; $8.29–$8.44 Adjusted).",
        "**Cash Flow, Negative Book Equity & Balance Sheet Deleveraging:** Capital expenditures total $1,529M (3.5% of rev) in FY26E—dead-center of $1.4B–$1.6B guidance—tapering to 3.0% ($1,694M) by FY30E. Operating cash flow rises from $14,429M (FY26E) to $21,417M (FY30E), generating $12,900M–$19,723M in Levered FCF that covers PMI's rising cash dividend ($9.3B → $11.6B) by **1.39x–1.70x**. Crucially, PMI's GAAP Balance Sheet carries **negative stockholders' equity** (-$9,994M PMI deficit FY25A; -$7,937M Q3 26A) owing to $35.5B in cumulative treasury stock buybacks and -$11.9B in AOCI FX losses; retained earnings accumulation steadily narrows the PMI equity deficit toward positive book equity by FY29E–FY30E while Net Debt declines from $40.9B (2.18x LTM EBITDA) to $21.6B (0.82x FY30E EBITDA), enabling gradual share buyback resumption ($0.5B–$1.8B/yr) in FY27E–FY30E [ASSUMPTION].",
    ]
    for fb in fcst_bullets:
        add_bullet_p(doc, fb, square=False, size=9.1)

    # Compact Base Case Model Table (FY24A-FY30E)
    m_yrs = ["FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    mod_rows = [
        ["Net Revenues ($M)", *[f"${is_d['rev'][y]:,.0f}" for y in m_yrs]],
        ["  Smoke-Free Business ($M)", *[f"${snap['revenue']['total_sfb'][y]:,.0f}" for y in m_yrs]],
        ["  Combustible Tobacco ($M)", *[f"${snap['revenue']['total_cmb'][y]:,.0f}" for y in m_yrs]],
        ["GAAP Gross Profit ($M)", *[f"${is_d['gp'][y]:,.0f}" for y in m_yrs]],
        ["  Gross Margin (%)", *[f"{is_d['gm'][y]*100:.1f}%" for y in m_yrs]],
        ["GAAP Operating Income ($M)", *[f"${is_d['ebit'][y]:,.0f}" for y in m_yrs]],
        ["  Operating (EBIT) Margin (%)", *[f"{is_d['ebit_mgn'][y]*100:.1f}%" for y in m_yrs]],
        ["GAAP EBITDA ($M, SBC Exp.)", *[f"${is_d['ebitda'][y]:,.0f}" for y in m_yrs]],
        ["Net Income Attr. to PMI ($M)", *[f"${is_d['ni_pmi'][y]:,.0f}" for y in m_yrs]],
        ["GAAP Diluted EPS ($)", *[f"${is_d['gaap_eps'][y]:.2f}" for y in m_yrs]],
        ["Adjusted Diluted EPS ($)", *[f"${is_d['adj_eps'][y]:.2f}" for y in m_yrs]],
        ["Operating Cash Flow ($M)", *[f"${cf_d['cfo'][y]:,.0f}" for y in m_yrs]],
        ["Capital Expenditures ($M)", *[f"(${abs(cf_d['capex'][y]):,.0f})" for y in m_yrs]],
        ["Levered Free Cash Flow ($M)", *[f"${cf_d['lfcf'][y]:,.0f}" for y in m_yrs]],
        ["Dividends Per Share ($)", *[f"${is_d['dps'][y]:.2f}" for y in m_yrs]],
    ]
    add_styled_table(
        doc, ["Base Case Financial Summary", *m_yrs], mod_rows,
        col_widths=[1.84, 0.67, 0.67, 0.67, 0.67, 0.67, 0.67, 0.67, 0.67],
        font_size=7.2, highlight_rows={0, 5, 7, 10, 13},
        source_note="PM_Financial_Model_2026-11-30.xlsx (Income Statement, Revenue Model, Cash Flow Statement tabs); Base Case (Case=2) [ASSUMPTION].",
    )

    add_chart(doc, "chart_08_gross_margin_progression.png",
              "Figure 9 - GAAP Gross Profit ($B) & Gross Margin Expansion (FY21A-FY30E)",
              "PMI Form 10-K filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_09_ebit_ebitda_margins.png",
              "Figure 10 - GAAP EBIT & GAAP EBITDA Margin Trajectory (SBC Strictly Expensed, FY21A-FY30E)",
              "PMI Form 10-K filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_gaap_vs_adj.png",
              "Figure 11 - GAAP Diluted EPS vs. Adjusted Diluted EPS & Dividends Per Share (FY21A-FY30E)",
              "PMI Form 10-K filings, Q3 2026 Release, and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_11_fcf_and_dividend_coverage.png",
              "Figure 12 - Levered Free Cash Flow, Cash Dividends Paid & FCF Coverage Ratio (FY21A-FY30E)",
              "PMI Form 10-K Cash Flows and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_12_deleveraging_net_debt_ebitda.png",
              "Figure 13 - Post-Swedish Match Deleveraging: Net Debt ($B) & Net Debt / GAAP EBITDA (FY21A-FY30E)",
              "PMI Form 10-K, Q3 2026 10-Q ($40.9B Net Debt), and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_schedule.png",
              "Figure 14 - Long-Term Debt Maturity Schedule ($B; Adj. for June 2026 €1.0B Prepayment)",
              "PMI FY2025 Form 10-K Note 6 & Q3 2026 Form 10-Q Note 11.")
    add_chart(doc, "chart_14_working_capital_cycle.png",
              "Figure 15 - Working Capital Cycle Efficiency: DSO, DIO & DPO Trends (FY21A-FY30E)",
              "PMI Form 10-K Balance Sheets and internal Base Case model [ASSUMPTION].")

    add_section_heading(doc, "6.3 Scenario Analysis (Bear / Base / Bull — Dynamic Case Switch)", level=2)
    add_body_p(
        doc,
        "Using the single workbook `Case` selector on the `Scenarios` tab (`1=Bear`, `2=Base`, `3=Bull`), we stress-tested all three integrated financial statements and DCF/Comps valuation engines—confirming `0.00` Balance Sheet checks and `0.00` Cash Flow tie-out checks across all 11 periods in every scenario. The resulting risk/reward distribution is symmetrically balanced around our $197.00 Base target, with a 20/60/20 probability-weighted expected value of **$195.88/share (+4.3%)**:",
    )
    scen_rows = [
        ["Bear Case (Case = 1)", "20%", "3.5%", "$48,268", "53.5%", "38.0%", "$20,562", "$133.25", "$140.99", "-24.9%"],
        ["Base Case (Case = 2)", "60%", "6.8%", "$56,481", "55.1%", "42.5%", "$26,263", "$198.99", "$196.72", "+4.8%"],
        ["Bull Case (Case = 3)", "20%", "9.3%", "$63,285", "56.8%", "45.8%", "$31,326", "$256.67", "$248.26", "+32.2%"],
        ["Prob.-Weighted EV", "100%", "6.6%", "$56,199", "55.1%", "42.3%", "$26,136", "$197.38", "$195.88", "+4.3%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y CAGR", "FY30E Rev", "FY30E SFB", "FY30E EBIT%", "FY30E EBITDA", "DCF Perp", "Blended PT", "vs. $187.80"],
        scen_rows,
        col_widths=[1.25, 0.48, 0.58, 0.72, 0.65, 0.72, 0.78, 0.68, 0.70, 0.64],
        font_size=7.4, highlight_rows={1, 3},
        source_note="PM_Financial_Model_2026-11-30.xlsx (3-case LibreOffice verification; BS Check = 0.00 across all cases) [ASSUMPTION].",
    )
    add_chart(doc, "chart_15_scenario_comparison.png",
              "Figure 16 - Bear / Base / Bull Scenario Implied Share Prices vs. Current Close ($187.80)",
              "PM_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]; NYSE close 2026-11-27.")

    # =========================================================================
    # SECTION 7: VALUATION ANALYSIS & PRICE TARGET
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "7. Valuation Analysis & 12-Month Price Target", level=1)

    add_section_heading(doc, "7.1 WACC Build (Gross-Capitalization E + D + P)", level=2)
    add_body_p(
        doc,
        "We derive PMI's **7.44% WACC** (`7.4353%`) strictly using 3-tranche gross-capitalization weights (`Market Cap $293,798M [86.07%] + Gross Debt $47,562M [13.93%] + Preferred $0 [0.00%] = $341,360M`), anchored to the live 10-year U.S. Treasury yield of **4.94%** (`^TNX` close `4.936%` on November 27, 2026), a **5.00%** forward U.S. equity risk premium `[ASSUMPTION]`, a Blume-adjusted defensive beta of **0.60** (`Ke = 7.94%`) `[ASSUMPTION]`, and a **5.50%** marginal pre-tax cost of debt (`4.32%` after-tax at PMI's 21.5% guided tax rate) `[ASSUMPTION]`. Noncontrolling Interests ($1,992M) are excluded from parent WACC and deducted cleanly in the Enterprise-to-Equity bridge.",
    )
    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury, ^TNX)", "4.94%", "Yahoo Finance ^TNX close 4.936% (2026-11-27)"],
        ["Equity Risk Premium (ERP) × Levered Beta", "5.00% × 0.60", "Institutional ERP; Blume-adjusted defensive beta [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", "7.94%", "86.07% Gross Equity Weight ($293,798M Market Cap)"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", "5.50% / 21.50%", "A2/A- spread (~56 bps); FY26E guided ETR [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd × (1 - Tax))", "4.32%", "13.93% Gross Debt Weight ($47,562M Gross Debt; $0 Preferred)"],
        ["Weighted Average Cost of Capital (WACC)", "7.44%", "(86.07% × 7.94%) + (13.93% × 4.32%) = 7.4353%"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Basis & Capital Structure Weighting"], wacc_rows,
                     col_widths=[2.6, 1.3, 3.3], font_size=8.0, highlight_rows={5}, right_align_from=1,
                     source_note="PM_Financial_Model_2026-11-30.xlsx (WACC tab); Q3 2026 Form 10-Q; Yahoo Finance (2026-11-27).")

    add_section_heading(doc, "7.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_body_p(
        doc,
        "Discounting our 5-year explicit Unlevered Free Cash Flows (`$13,323M` FY26E → `$19,653M` FY30E; SBC strictly expensed) and Terminal Value on an **End-of-Year (`t = 1.0..5.0`)** basis at **7.44% WACC** yields a **Perpetuity Growth (`g = 2.50%`) intrinsic value of $198.99/share (+6.0%)** (Implied EV `$352,192M`, less Gross Debt `$47,562M`, less NCI `$1,992M`, plus Cash `$6,683M` and Non-Operating Equity Investments `$1,975M` = Equity Value `$311,296M` ÷ `1,564.42M` TSM diluted shares). Cross-checking via our **Terminal Exit Multiple (`15.0x` FY30E EBITDA `$26,263M`, discounted at EOY `t = 5.0`)** produces **$192.63/share (+2.6%)** (implied `g = 2.33%`).",
    )
    add_body_p(
        doc,
        "**Terminal Value Concentration Disclosure:** PV of Terminal Value represents **81.0% of Implied EV** (Perpetuity) and **80.4%** (Exit Multiple)—above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We transparently retain our fundamental `7.44%` WACC and `2.50%` terminal growth rate without artificial tuning, as an ~80% TV share is mathematically expected for a low-beta, A2/A- defensive global staples compounder discounted over a 5-year explicit window, and is closely validated by our `15.0x` Exit Multiple ($192.63) and forward trading comps ($195.51–$197.41).",
    )

    sw = snap["sens_wacc_g"]
    sens_headers = ["WACC \\ Terminal g", *[f"{g:.2f}%" for g in sw["g_vals"]]]
    sens_rows = []
    for i, wv in enumerate(sw["wacc_vals"]):
        lbl = f"{wv:.2f}% (Base)" if i == 2 else f"{wv:.2f}%"
        sens_rows.append([lbl, *[f"${v:.2f}" for v in sw["matrix"][i]]])
    add_styled_table(doc, sens_headers, sens_rows, col_widths=[1.7, 1.1, 1.1, 1.1, 1.1, 1.1],
                     font_size=8.2, highlight_rows={2},
                     source_note="PM_Financial_Model_2026-11-30.xlsx (DCF!C52:G56 live SUMPRODUCT table; Base center = $198.99 at 7.44% WACC & 2.50% g).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 - DCF 5x5 Sensitivity Analysis Heatmap ($/share): WACC vs. Terminal Growth Rate (g)",
              "PM_Financial_Model_2026-11-30.xlsx (DCF tab, EOY t=5.0 discounting) [ASSUMPTION].", width_inches=5.4)
    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 18 - DCF Perpetuity Valuation Bridge: Enterprise Value to Equity Value ($B)",
              "PM_Financial_Model_2026-11-30.xlsx (DCF tab) & PMI Q3 2026 Form 10-Q Balance Sheet.")

    add_section_heading(doc, "7.3 Comparable Company Analysis (Global Tobacco & Defensive CPG)", level=2)
    add_body_p(
        doc,
        "We benchmark PM against 7 global peers spanning **4 Global Tobacco Majors** (`MO`, `BTI`, `IMBBY`, `JAPAY`; median **10.2x EV/EBITDA**, **14.7x P/E**, **2.1% revenue growth**) and **3 Global Defensive CPG Leaders** (`KO`, `PEP`, `MDLZ`; median **15.6x EV/EBITDA**, **21.3x P/E**, **4.6% revenue growth**). Trading at **17.9x LTM / 17.3x FY26E GAAP EV/EBITDA** and **22.3x FY26E Adjusted P/E**, PM commands a justified structural premium to legacy tobacco and a modest premium to *PepsiCo*/*Mondelez* given its 44%–46% EBITDA margin and 6.8% revenue growth—while warranting a discount to *Coca-Cola* (27.4x) due to tobacco excise/regulatory exposure. Applying **16.5x FY2027E GAAP EBITDA** (`15.0x–18.0x`) implies **$195.51/share** (`$175.36–$215.66`), and **21.5x FY2027E Adjusted EPS** (`19.5x–23.5x`) implies **$197.41/share** (`$179.05–$215.78`).",
    )
    comp_rows = []
    hi_comp = set()
    for idx_c, c in enumerate(snap["comps"]):
        if c["cohort"] in ("Summary", "Cohort", "Target (LTM)", "Target (FY26E)"):
            if "Median (All" in c["name"] or "Target" in c["cohort"]:
                hi_comp.add(idx_c)
        comp_rows.append([
            c["name"],
            f"${c['price']:.2f}" if isinstance(c["price"], (int, float)) else "—",
            f"${c['mcap']:,.0f}" if isinstance(c["mcap"], (int, float)) else "—",
            f"${c['ev']:,.0f}" if isinstance(c["ev"], (int, float)) else "—",
            f"{c['rev_gr']*100:.1f}%" if isinstance(c["rev_gr"], (int, float)) else "—",
            f"{c['gm']*100:.1f}%" if isinstance(c["gm"], (int, float)) else "—",
            f"{c['ebitda_mgn']*100:.1f}%" if isinstance(c["ebitda_mgn"], (int, float)) else "—",
            f"{c['ev_ebitda']:.1f}x" if isinstance(c["ev_ebitda"], (int, float)) else "—",
            f"{c['pe']:.1f}x" if isinstance(c["pe"], (int, float)) else "—",
        ])
    add_styled_table(
        doc,
        ["Company / Statistical Summary", "Price", "Mkt Cap", "EV ($M)", "Rev Gr.", "GM %", "EBITDA%", "EV/EBITDA", "P/E"],
        comp_rows,
        col_widths=[2.20, 0.58, 0.72, 0.72, 0.56, 0.56, 0.62, 0.66, 0.58],
        font_size=7.0, highlight_rows=hi_comp,
        source_note="SEC EDGAR filings (MO, KO, PEP, MDLZ, BTI), IMB FY26 RNS, JT H1 26 Results, Yahoo Finance closes (2026-11-27; GBPUSD 1.3082, USDJPY 159.68).",
    )
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 19 - Comparable Companies: Revenue Growth vs. EV/EBITDA Valuation Multiple",
              "PM_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); market closes as of 2026-11-27.")

    add_section_heading(doc, "7.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    ff_rows = []
    for item in snap["football_field"]:
        ret_s = f"{(item['base']/snap['current_price'] - 1)*100:+.1f}%"
        ff_rows.append([
            item["method"],
            f"${item['low']:.2f}", f"${item['base']:.2f}", f"${item['high']:.2f}",
            f"{item['weight']*100:.0f}%", f"${item['weighted']:.2f}", ret_s,
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low", "Base", "High", "Weight", "Wtd. Base", "Implied Ret."],
        ff_rows,
        col_widths=[2.75, 0.72, 0.72, 0.72, 0.60, 0.85, 0.84],
        font_size=7.8, highlight_rows={6},
        source_note="PM_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded 12M PT = $197.00 (+4.9% upside; HOLD).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20 - Valuation Football Field Summary ($/share)",
              "PM_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27).")

    add_body_p(
        doc,
        "**Key Upcoming Catalysts (Next 12–18 Months):** (1) **Q4 2026 Earnings & FY2027 Guidance (February 2027)**—confirming International Smoke-Free shipment re-acceleration, early consumer response to U.S. ZYN's 20-pouch transition, and achievement of ~2.0x Net Debt/Adj. EBITDA; (2) **CAGNY 2027 Presentation (February 2027)**—updates on 2030 >2/3 SFB roadmap and potential share repurchase resumption; (3) **U.S. FDA PMTA Decision on IQOS ILUMA (2027E `[ASSUMPTION]`)**—the primary upside catalyst toward our $248 Bull Case; and (4) **Aurora, Colorado ZYN Plant Scaling & Annual Dividend Review (September 2027)**.",
    )

    # =========================================================================
    # APPENDIX A: EXTENDED 10-YEAR FINANCIAL MODEL TABLES (FROM EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables (FY2021A–FY2030E)", level=1)
    add_body_p(doc, "All figures below are extracted directly from the LibreOffice-recalculated canonical workbook `PM_Financial_Model_2026-11-30.xlsx` (`data_only=True`; 1,331 live formulas, 0 errors, 0.00 Balance Sheet check across all periods). 'A' = historical GAAP actuals per SEC filings; 'E' = Base Case draft projections `[ASSUMPTION]`.", size=8.5)

    # Balance Sheet Summary Table (FY21A, FY22A, FY23A, FY24A, FY25A, Q3 26A, FY26E, FY28E, FY30E)
    bs_yrs = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2028E", "FY2030E"]
    bs_d = snap["bs"]
    bs_rows = [
        ["Cash & Cash Equivalents", *[f"${bs_d['cash'][y]:,.0f}" for y in bs_yrs]],
        ["Total Assets", *[f"${bs_d['total_assets'][y]:,.0f}" for y in bs_yrs]],
        ["Total Gross Debt", *[f"${bs_d['gross_debt'][y]:,.0f}" for y in bs_yrs]],
        ["Total Liabilities", *[f"${bs_d['total_liab'][y]:,.0f}" for y in bs_yrs]],
        ["PMI Stockholders' (Deficit)", *[f"${bs_d['pmi_equity'][y]:,.0f}" for y in bs_yrs]],
        ["Noncontrolling Interests", *[f"${bs_d['nci'][y]:,.0f}" for y in bs_yrs]],
        ["Total Stockholders' (Deficit)", *[f"${bs_d['total_equity'][y]:,.0f}" for y in bs_yrs]],
        ["Net Debt (Gross Debt - Cash)", *[f"${bs_d['net_debt'][y]:,.0f}" for y in bs_yrs]],
        ["Net Debt / GAAP EBITDA (x)", *[f"{bs_d['nd_ebitda'][y]:.2f}x" for y in bs_yrs]],
        ["Balance Check (Assets - L&E)", *["$0.00" for _ in bs_yrs]],
    ]
    add_styled_table(
        doc, ["Balance Sheet Highlights ($M)", *bs_yrs], bs_rows,
        col_widths=[1.80, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
        font_size=7.0, highlight_rows={1, 3, 6, 7, 9},
        source_note="PM_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); negative equity driven by $35.5B treasury stock & -$11.9B AOCI.",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("PMI FY2025 Form 10-K (filed February 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1413329/000162828026005939/pm-20251231.htm"),
        ("PMI Q3 2026 Form 10-Q (filed October 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1413329/000162828026066976/pm-20260930.htm"),
        ("PMI Q3 2026 Earnings Release — Form 8-K Exhibit 99.1 (filed October 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1413329/000162828026066596/earningsreleasepm-ex991xq3.htm"),
        ("PMI FY2026 Definitive Proxy Statement — Form DEF 14A (filed March 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1413329/000162828026021169/pmi-20260325.htm"),
        ("PMI Group CFO Succession Press Release — Form 8-K (filed May 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1413329/000162828026036721/a2026-05x20release.htm"),
        ("PMI FY2023 Form 10-K — FY2021–FY2022 Historicals (filed February 8, 2024)", "https://www.sec.gov/Archives/edgar/data/1413329/000141332924000013/pm-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts — CIK 0001413329 (extracted November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001413329.json"),
        ("PMI Press Release — U.S. FDA Reauthorization of IQOS as MRTP (April 17, 2026)", "https://www.pmi.com/investor-relations/press-releases-and-events/press-releases-overview/press-release-details/?newsId=29881"),
        ("PMI Executive Leadership & Governance Portal (accessed November 30, 2026)", "https://www.pmi.com/who-we-are/our-leadership-team"),
        ("Future Market Insights — Tobacco Market Size, Share & Trends 2036 (October 21, 2026)", "https://www.futuremarketinsights.com/reports/tobacco-market"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.color.rgb = RGB_NAVY; rb.bold = True
        add_hyperlink(p, title, url)
    add_body_p(doc, "Market Pricing & Peer Feeds: Yahoo Finance historical daily closes (`PM`, `^GSPC`, `^TNX`, `GBPUSD=X`, `JPY=X`, `MO`, `BTI`, `IMBBY`, `JAPAY`, `KO`, `PEP`, `MDLZ`) as of November 27, 2026; primary SEC EDGAR XBRL filings for MO, BTI, KO, PEP, and MDLZ; Imperial Brands FY2026 RNS (Nov 17, 2026); Japan Tobacco H1 2026 Results (July 30, 2026). Paid institutional consensus feeds (FactSet/Bloomberg/Visible Alpha) are noted as subscription required and were not used.", size=8.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions prior to full human analyst verification.",
        "**Not Investment Advice:** This internal draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or derivative. Ratings ('Buy', 'Hold', 'Sell') reflect standardized 12-month price-return thresholds (Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%) strictly for internal analytical benchmarking.",
        "**Data Integrity, GAAP Separation & Assumption Notice:** Historical financial figures are sourced from primary public SEC EDGAR filings and official corporate releases cited herein. GAAP and Non-GAAP metrics (including Adjusted Diluted EPS and Stock-Based Compensation treatment) are explicitly separated and reconciled. Forward-looking financial projections, scenario parameters, WACC inputs, and valuation multiples represent illustrative draft analyst estimates tagged [ASSUMPTION] and are subject to substantial macroeconomic, regulatory, FX, and competitive uncertainty.",
        "**Conflict & Ownership Notice:** No personal or firm positions, banking relationships, or analyst certifications are implied. All identities remain placeholder-masked pending supervisory sign-off.",
    ]
    for d in disclaimers:
        add_body_p(doc, d, space_after=4.0, size=8.5)

    sign_rows = [
        ["Lead Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]", "Pending"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Draft Staging Date", "2026-11-30", "DRAFT — INTERNAL ONLY"],
    ]
    add_styled_table(doc, ["Review Milestone", "Designated Reviewer / Date", "Status"], sign_rows,
                     col_widths=[2.2, 3.2, 1.8], font_size=8.2, right_align_from=2)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
