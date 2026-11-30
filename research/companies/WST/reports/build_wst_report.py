#!/usr/bin/env python3
"""
West Pharmaceutical Services, Inc. (NYSE: WST)
Task 5: Institutional Initiating Coverage Report Assembly (.docx)
Output: research/companies/WST/reports/WST_Initiation_Report_2026-11-28.docx

Reads:
- Cached values from LibreOffice-recalculated WST_Financial_Model_2026-11-28.xlsx (data_only=True)
- Task 1 prose verbatim from WST_Research_Document_2026-11-28.md
- Task 3 valuation narrative from WST_Valuation_Analysis_2026-11-28.md
- All 19 300-DPI PNG charts from research/companies/WST/reports/charts/ (embedded <= 6.0" width)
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

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/WST/models/WST_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = REPO / "research/companies/WST/reports/WST_Research_Document_2026-11-28.md"
TASK3_PATH = REPO / "research/companies/WST/reports/WST_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO / "research/companies/WST/reports/charts"
OUT_DOCX = REPO / "research/companies/WST/reports/WST_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOT_HEX = "BDD7EE"
ALT_HEX = "F7F9FC"
WARN_HEX = "FFF2CC"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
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


def add_rich_runs(p, text: str, base_size=9.5, base_color=RGB_DARK):
    """Convert inline markdown **bold**, *italic*, `code`, and [text](url) into native Word runs (zero raw tokens)."""
    # Strip escaped or stray backticks cleanly
    text = text.replace("`", "")
    # Pattern splits links, bold, and italic
    pattern = re.compile(r'(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(p, lbl, url)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    # Bottom accent border on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, bullet_char="▪ ", size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHARTS_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8)
    rs.italic = True
    rs.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, bold_rows=None, right_align_from=1, font_size=8.0, title=None):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    bold_rows = set(bold_rows or [])

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_b = i in bold_rows
        bg = TOT_HEX if is_b else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and is_b)
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body of a level-2 markdown section starting with '## <heading_prefix>'."""
    lines = md_text.splitlines()
    capturing = False
    out = []
    for line in lines:
        if line.startswith("## "):
            if capturing:
                break
            if line[3:].strip().startswith(heading_prefix):
                capturing = True
                continue
        elif capturing:
            out.append(line)
    return "\n".join(out).strip()


def render_md_block(doc, md_block: str):
    """Render markdown paragraphs, ### subheadings, numbered/bulleted lists, and pipe tables cleanly into Word."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h2(doc, line[4:].strip())
            i += 1
            continue
        # Pipe table detection
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip("|").split("|")]
                if len(vals) == len(hdrs):
                    trows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, trows, right_align_from=len(hdrs), font_size=7.8)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet(doc, line, bullet_char="")
            i += 1
            continue
        if line.startswith("> "):
            p = add_body(doc, line[2:].strip(), size=9.0)
            p.paragraph_format.left_indent = Inches(0.25)
            i += 1
            continue
        # Normal paragraph (coalesce multi-line)
        para_lines = [line]
        i += 1
        while i < len(lines) and lines[i].strip() and not lines[i].strip().startswith(("#", "-", "*", "|", ">")) and not re.match(r"^\d+\.\s+", lines[i].strip()):
            para_lines.append(lines[i].strip())
            i += 1
        add_body(doc, " ".join(para_lines))


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_p(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_ps(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:+.{dec}f}%"


def fmt_px(v):
    if v is None:
        return "—"
    return f"${float(v):,.2f}"


def fmt_x(v):
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    t1_md = TASK1_PATH.read_text(encoding="utf-8")

    # Key headline numbers read directly from recalculated Excel workbook
    curr_px = float(ws_wacc["C6"].value)
    tgt_px = float(ws_val["D12"].value)
    exact_tp = float(ws_val["G11"].value)
    ret_pct = float(ws_val["H12"].value)
    rating = str(ws_val["D14"].value)
    dil_sh = float(ws_wacc["C12"].value)
    mcap = float(ws_wacc["C13"].value)
    ev_wst = float(ws_comp["F20"].value)
    wacc_v = float(ws_wacc["C37"].value)
    tg_v = float(ws_dcf["C7"].value)
    exit_m = float(ws_dcf["C8"].value)
    perp_px = float(ws_dcf["C41"].value)
    exit_px = float(ws_dcf["D41"].value)
    blend_dcf_px = float(ws_dcf["E41"].value)
    tv_pct = float(ws_dcf["C33"].value)
    prob_ev = float(ws_val["G21"].value)

    doc = Document()
    # Page setup: Letter, 0.75" margins -> 7.0" printable width (charts <= 6.0" sit cleanly with breathing room!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  West Pharmaceutical Services, Inc. (NYSE: WST)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_GREY

        # Footer with dynamic Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = RGB_GREY
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.5)
        r_np.font.color.rgb = RGB_GREY
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, WARN_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGB_RED

    # Header Box: INITIATING COVERAGE + Company + Rating Box
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.rows[0].cells
    c_left.width = Inches(4.7)
    c_right.width = Inches(2.3)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, RED_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=80, right=80)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r_ic = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(9); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r_co = pl.add_run("West Pharmaceutical Services, Inc. (NYSE: WST)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(15); r_co.font.bold = True; r_co.font.color.rgb = RGB_WHITE
    r_sub = pl.add_run("Healthcare / Parenteral Drug Containment & Delivery  |  November 28, 2026")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.5); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(0)
    r_rat = pr.add_run(f"RATING: {rating}\n")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(13); r_rat.font.bold = True; r_rat.font.color.rgb = RGB_WHITE
    r_tp = pr.add_run(f"12M Target Price: {fmt_px(tgt_px)}\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(10.5); r_tp.font.bold = True; r_tp.font.color.rgb = RGB_WHITE
    r_cp = pr.add_run(f"Current: {fmt_px(curr_px)} ({fmt_ps(ret_pct)})")
    r_cp.font.name = "Calibri"; r_cp.font.size = Pt(9); r_cp.font.color.rgb = RGB_WHITE

    # Compact Market & Valuation Snapshot Strip
    snap_rows = [
        ["Share Price (Nov 27, 2026)", fmt_px(curr_px), "Market Cap (TSM Diluted)", f"${mcap/1000:.2f}B", "LTM EV / Adj. EBITDA", fmt_x(ws_comp["M20"].value)],
        ["52-Week Trading Range", "$223.83 – $438.27", "Enterprise Value (EV)", f"${ev_wst/1000:.2f}B", "FY2027E P/E (Base)", fmt_x(ws_comp["N20"].value)],
        ["Fully Diluted Shares (TSM)", f"{dil_sh:.2f}M", "Net Cash / +49% Daikyo", "+$261.2M / +$215.8M", "Annualized Div / Yield", "$1.04 / 0.28%"],
        ["Bear / Base / Bull Targets", "$200 / $283 / $365", "WACC / g / Exit Mult.", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / {exit_m:.0f}x", "Analyst Review Lead", "[ANALYST NAME — REVIEW REQUIRED]"],
    ]
    add_styled_table(doc, ["Market Metric", "Value", "Capitalization / Model", "Value", "Multiples / Governance", "Value"],
                     snap_rows, right_align_from=6, font_size=7.0)

    # Headline Investment Call
    p_head = doc.add_paragraph()
    p_head.paragraph_format.space_before = Pt(0)
    p_head.paragraph_format.space_after = Pt(2)
    rh = p_head.add_run("Wide-Moat Biologics Compounder Priced for Bull-Case Perfection; Initiate at SELL ($283 PT)")
    rh.font.name = "Calibri"; rh.font.size = Pt(10.5); rh.font.bold = True; rh.font.color.rgb = RGB_NAVY

    # 4 Quantified Executive Bullets (concise & punchy for single-page Tear Sheet)
    p1_bullets = [
        "**Initiate at SELL, $283.00 12M Target Price (-22.7% Downside):** West commands an oligopolistic ~70%+ biologics elastomer share [ASSUMPTION] backed by FDA/EMA DMF switching costs and a 10-year Daikyo Seiko renewal (through July 2036). Yet at $366.17 (26.4x LTM EV/EBITDA; 35.2x FY27E P/E) vs. a 4.94% 10Y Treasury, shares sit at a ~98% premium to packaging peers (13.3x median) and price in Bull-case execution ($365 Bull value).",
        "**Operational Inflection & CapEx Normalization:** 9M 2026 sales rose +14.2% (+13.2% organic) to $2,591.7M led by HVP Components (+20.4% organic; 53.4% of Q3 sales). Management raised FY26 guidance to $3.41B–$3.42B sales and $9.38–$9.48 Adj. EPS while cutting CapEx to $215M–$220M (vs. $377M FY24), lifting FY27E FCF to ~$699M [ASSUMPTION].",
        "**Refreshed C-Suite & Portfolio Discipline:** New CEO Michel Lagarde (ex-Thermo Fisher COO, Aug 2026) and CFO Bob McMahon (ex-Agilent CFO, Aug 2025) sharpened mix via the SmartDose 3.5mL sale to AbbVie ($126.9M cash, July 2026), $685.3M in 9M26 buybacks, an +18% dividend hike ($0.26/qtr), and an Oct 2026 $950M credit refinancing to 2031.",
        "**Asymmetric Downside & Concentration Risk:** Our 50/50 blend of DCF ($201.95 Perpetuity at 9.82% WACC/3.25% g; $337.48 Exit at 20.0x FY31E EBITDA) and Quality-Adj. Comps ($304.29 at 19.3x EV/EBITDA; $285.63 at 27.4x P/E) yields $283.00 (prob.-weighted $278.65). Single-customer concentration (15.8%, $485.9M) and oral GLP-1 risk (~12% GLP-1 sales) drive $200 Bear downside (-45.4%).",
    ]
    for b in p1_bullets:
        bp_i = add_bullet(doc, b, bullet_char="■ ", size=7.8)
        bp_i.paragraph_format.space_after = Pt(1.8)
        bp_i.paragraph_format.line_spacing = 1.03

    # Figure 1 Stock Chart on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — WST 2-Year Share Price Performance vs. S&P 500 & $283.00 12M Target Price",
              "Yahoo Finance daily close (Nov 2024 – Nov 27, 2026); Analyst 12M Target Price [ASSUMPTION].",
              width_inches=4.4)

    # Page 1 Financial Summary Table (FY2024A–FY2028E)
    p1_cols = ["E", "F", "H", "I", "J"]
    p1_hdrs = ["Financial Summary ($M, ex-EPS)"] + [ws_is[f"{c}4"].value for c in p1_cols]
    p1_rows = [
        ["Consolidated Net Sales"] + [fmt_m(ws_is[f"{c}6"].value) for c in p1_cols],
        ["YoY Revenue Growth %"] + [fmt_ps(ws_is[f"{c}7"].value) for c in p1_cols],
        ["Gross Profit Margin %"] + [fmt_p(ws_is[f"{c}10"].value) for c in p1_cols],
        ["Adjusted Operating Profit (EBIT)"] + [fmt_m(ws_is[f"{c}38"].value) for c in p1_cols],
        ["Adjusted EBITDA (SBC Expensed)"] + [fmt_m(ws_is[f"{c}40"].value) for c in p1_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_px(ws_is[f"{c}45"].value) for c in p1_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf[f"{c}28"].value) for c in p1_cols],
        ["EV / Adjusted EBITDA (at $366.17)"] + [fmt_x(ev_wst / float(ws_is[f"{c}40"].value)) for c in p1_cols],
        ["P / Adjusted Diluted EPS (at $366.17)"] + [fmt_x(curr_px / float(ws_is[f"{c}45"].value)) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 5, 6], font_size=7.0)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    toc_rows = [
        ["Cover Tear Sheet", "Initiating Coverage Summary, Rating Box, Figure 1 & Financial Snapshot"],
        ["Section 1", "Investment Thesis, Four Core Pillars & Comprehensive Risk Framework (11 Risks)"],
        ["Section 2", "Company 101: Overview, 100-Year History, Refreshed C-Suite, Products & Customers"],
        ["Section 3", "Industry Overview, Competitive Landscape (7 Peers) & TAM / SAM / SOM Sizing"],
        ["Section 4", "Financial Analysis, Explicit Base Assumptions, 3-Statement Tables & Bear/Base/Bull Scenarios"],
        ["Section 5", "Valuation Analysis: WACC Build, 2-Method DCF, Sensitivity Grids, Comps & Football Field"],
        ["Appendix A", "Model Architecture & Automated QA Verification (recalc_xlsx.py & validate_dcf.py)"],
        ["Appendix B", "Data Sources & References (Dated Clickable SEC EDGAR & IR Hyperlinks)"],
        ["Appendix C", "Disclosures, Important Disclaimers & Analyst Review Sign-Off"],
    ]
    add_styled_table(doc, ["Section", "Report Contents & Analytical Coverage"], toc_rows, right_align_from=2, font_size=8.8)

    add_h2(doc, "List of Financial Tables & Embedded Figures")
    add_body(doc,
        "This draft initiating coverage report integrates **8 model-linked financial and valuation tables** extracted directly from "
        "the recalculated 9-tab workbook (`WST_Financial_Model_2026-11-28.xlsx`) and **19 publication-grade 300 DPI figures** "
        "covering share price performance, product/geographic revenue mix, HVP mix shift, segment margin bifurcation, gross/EBITDA "
        "margins, CapEx normalization and FCF inflection, EPS & capital returns, working capital efficiency, Bear/Base/Bull scenarios, "
        "global parenteral TAM, DCF waterfall & dual 5×5 sensitivity heatmaps, peer comps scatter/bar benchmarks, and the Valuation Football Field.",
        size=9.0
    )
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Risk Framework")
    add_body(doc,
        "West Pharmaceutical Services, Inc. (NYSE: WST) sits at one of the most defensible bottlenecks in modern healthcare. "
        "As the global standard-bearer in sterile elastomeric primary containment components—stoppers, syringe plungers, cartridge pistons, "
        "and seals that directly contact injectable biologics, monoclonal antibodies, vaccines, and GLP-1 therapies—West converts small-ticket "
        "consumables ($0.05–$1.50 per dose [ASSUMPTION]) into high-margin, multi-decade annuities protected by FDA/EMA Drug Master File (DMF) "
        "switching barriers. Our initiation at **SELL ($283.00 12-month target price, -22.7% downside)** is therefore a disciplined valuation call "
        "rather than a critique of franchise durability. At **$366.17** (November 27, 2026), the equity market is extrapolating peak 2026 post-destocking "
        "momentum indefinitely while discounting future cash flows as if 10-Year US Treasury yields sat at 2.5% rather than **4.94%**."
    )

    add_h2(doc, "Four Core Pillars of Our Investment View")
    pillars = [
        "**Pillar 1 — Unassailable Regulatory Moat & 49% Daikyo Seiko Extension (Bullish Fundamental Anchor):** Re-qualifying an alternate primary elastomer on an approved biologic requires 18–36 months of extractables/leachables testing, stability studies, and FDA Prior Approval Supplements while offering negligible cost savings on $500–$10,000+ therapies. On July 14, 2026, West reinforced this moat by executing a fresh 10-year renewal (through July 2036) of its cross-licensing and exclusive ex-Japan distributorship agreements with 49%-owned Daikyo Seiko (FluroTec®, D Sigma®, Crystal Zenith®). Proprietary Products gross margins already reached 44.4% in Q3 2026 (+360 bps YoY).",
        "**Pillar 2 — High-Value Product (HVP) Mix Shift & CapEx Inflection Driving FCF Expansion:** HVP Components rose +20.3% organically in Q3 2026 to 53.4% of total revenue (up from 45% in FY2024), powered by >200 EU GMP Annex 1 upgrade projects added in 2026 and >30% YoY GLP-1 component growth (~12% of total revenue). Simultaneously, West is exiting its $1.28B FY2021–FY2024 pandemic/GLP-1 CapEx buildout: FY2026 CapEx guidance dropped to $215M–$220M (6.4% of sales), positioning free cash flow to compound from $468.9M in FY2025 to ~$699M in FY2027E and ~$1.10B by FY2031E [ASSUMPTION].",
        "**Pillar 3 — Valuation Leaves Zero Margin of Safety (Core Driver of SELL Rating):** At 26.4x LTM Adjusted EV/EBITDA and 35.2x FY2027E GAAP EPS ($10.42), WST trades at nearly double its 8-company primary pharmaceutical packaging peer median (13.3x EV/EBITDA; 17.7x forward P/E). Our Gross-Capitalization WACC of **9.82%** (anchored on spot 4.94% 10Y Treasury, Blume-adjusted beta 1.09, and 4.50% ERP) yields **$201.95/sh** on Perpetuity Growth DCF (`g = 3.25%`) and **$337.48/sh** on Exit Multiple DCF (`20.0x` FY2031E EBITDA). Even after granting a +45% to +55% quality premium on NTM trading comps ($304.29 EV/EBITDA; $285.63 P/E), our 50/50 blended target is **$283.00**—and even our Bull Case ($365.00) barely matches today's share price.",
        "**Pillar 4 — Concentration, Oral GLP-1 Substitution & Post-Surge Deceleration Overhangs:** West's ten largest customers generated 47.6% of FY2025 sales, with a single customer representing **15.8% ($485.9M)** (FY2025 Form 10-K). As oral small-molecule GLP-1s commercialize across 2026–2027 and FY2026's ~20% HVP rebound laps harder comparisons in FY2027, any deceleration toward normalized high-single-digit organic growth (7%–9%) risks sharp multiple compression toward 19x–21x EV/EBITDA.",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt)

    add_h2(doc, "Key Risks to Thesis & Balanced Assessment")
    render_md_block(doc, parse_md_section(t1_md, "9. RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 2: COMPANY 101 (REUSING TASK 1 PROSE VERBATIM + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company 101: Business Model, History, Management & Products")

    add_h2(doc, "2.1 Company Overview")
    render_md_block(doc, parse_md_section(t1_md, "1. COMPANY OVERVIEW"))
    add_chart(doc, "chart_05_hvp_mix_evolution.png",
              "Figure 2 — Structural Mix Shift Toward High-Value Products (HVP) (FY2022A–FY2031E)",
              "WST FY2023/FY2025 Form 10-K, Q3 2026 Release; Analyst Base Projections [ASSUMPTION].")
    add_chart(doc, "chart_07_segment_profitability.png",
              "Figure 3 — Segment Margin Bifurcation: Proprietary Products vs. West Vantage™",
              "WST FY2025 Form 10-K Note 19 & Q3 2026 Earnings Release (October 29, 2026).")

    add_h2(doc, "2.2 Company History & Strategic Evolution")
    render_md_block(doc, parse_md_section(t1_md, "2. COMPANY HISTORY"))

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, parse_md_section(t1_md, "3. MANAGEMENT TEAM"))

    add_h2(doc, "2.4 Products, Technologies & Pricing Architecture")
    render_md_block(doc, parse_md_section(t1_md, "4. PRODUCTS & SERVICES"))

    add_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    render_md_block(doc, parse_md_section(t1_md, "5. CUSTOMERS & GO-TO-MARKET"))
    add_chart(doc, "chart_06_market_group_mix.png",
              "Figure 4 — 9M 2026 Net Sales by Customer Market Group & YoY Organic Growth",
              "West Pharmaceutical Services Q3 2026 Earnings Release (October 29, 2026).")

    # =========================================================================
    # SECTION 3: INDUSTRY, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity")

    add_h2(doc, "3.1 Industry Structure & Secular Drivers")
    render_md_block(doc, parse_md_section(t1_md, "6. INDUSTRY OVERVIEW"))

    add_h2(doc, "3.2 Competitive Positioning & Moat Assessment")
    render_md_block(doc, parse_md_section(t1_md, "7. COMPETITIVE LANDSCAPE"))

    add_h2(doc, "3.3 Total Addressable Market (TAM / SAM / SOM)")
    render_md_block(doc, parse_md_section(t1_md, "8. MARKET OPPORTUNITY"))
    add_chart(doc, "chart_15_tam_market_opportunity.png",
              "Figure 5 — Global Parenteral Packaging TAM & WST Serviceable Market Trajectory (2025–2034E)",
              "The Insight Partners (April 2026) for Global Parenteral Packaging TAM; Analyst SAM Sizing [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Financial Analysis, Model Assumptions & Scenario Framework")

    add_h2(doc, "4.1 Historical Financial Performance & 2026 Inflection")
    add_body(doc,
        "West's five-year financial trajectory (FY2022A–LTM Q3 2026) reflects a pronounced pandemic-to-destocking-to-GLP-1 cycle. "
        "After net sales plateaued near $2.89B–$2.95B in FY2022–FY2023 and dipped -1.9% to $2,893.2M in FY2024 as pharmaceutical "
        "customers worked down COVID-era safety stocks (compressing GAAP gross margin by 380 bps to 34.5%), fundamentals inflected "
        "sharply in H2 2025 and accelerated across 9M 2026. Full-year 2025 net sales rose +6.3% (+4.3% organic) to $3,074.1M, and "
        "LTM Q3 2026 net sales reached **$3,396.7M** (+10.5% vs. FY2025A), driving LTM GAAP gross margin up +170 bps to **37.6%** "
        "and LTM Adjusted Operating Margin to **22.7%** ($771.9M; Q3 2026 alone reached **25.3%** Adjusted EBIT margin and **39.7%** "
        "consolidated gross margin). Importantly, we separate GAAP and Non-GAAP metrics explicitly: 9M 2026 GAAP operating profit ($623.6M) "
        "benefited from the one-time **$55.7M pre-tax gain** on the July 1, 2026 divestiture of SmartDose® 3.5mL to AbbVie (net of "
        "$9.3M restructuring, $9.2M legal/May 2026 cybersecurity fees, and $3.5M investment impairments), whereas 9M 2026 Adjusted "
        "Operating Profit of **$599.9M** (23.1% margin, +330 bps YoY) reflects clean recurring operating power (Q3 2026 Form 10-Q)."
    )

    add_chart(doc, "chart_02_revenue_growth.png",
              "Figure 6 — Consolidated Net Sales & YoY Growth Trajectory (FY2022A–FY2031E)",
              "SEC Filings (FY2023/FY2025 10-K, Q3 2026 10-Q); Analyst Base Projections [ASSUMPTION].")

    # Revenue Disaggregation Table from Revenue Model tab
    m_cols = ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
    rev_hdrs = ["Revenue Model ($M)"] + [ws_rev[f"{c}4"].value for c in m_cols]
    rev_rows = [
        ["HVP Components"] + [fmt_m(ws_rev[f"{c}6"].value) for c in m_cols],
        ["HVP Delivery Devices"] + [fmt_m(ws_rev[f"{c}8"].value) for c in m_cols],
        ["Standard Products"] + [fmt_m(ws_rev[f"{c}10"].value) for c in m_cols],
        ["Total Proprietary Products"] + [fmt_m(ws_rev[f"{c}12"].value) for c in m_cols],
        ["West Vantage™ (Contract Mfg.)"] + [fmt_m(ws_rev[f"{c}14"].value) for c in m_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev[f"{c}17"].value) for c in m_cols],
        ["YoY Growth (%)"] + [fmt_ps(ws_rev[f"{c}18"].value) for c in m_cols],
        ["Total HVP (% of Sales)"] + [fmt_p(ws_rev[f"{c}23"].value) for c in m_cols],
        ["Americas Net Sales"] + [fmt_m(ws_rev[f"{c}31"].value) for c in m_cols],
        ["EMEA Net Sales"] + [fmt_m(ws_rev[f"{c}32"].value) for c in m_cols],
        ["Asia Pacific Net Sales"] + [fmt_m(ws_rev[f"{c}33"].value) for c in m_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, bold_rows=[3, 5, 7], font_size=7.0,
                     title="Table 1 — Revenue Disaggregation by Product Category, Segment & Geography (FY2023A–FY2031E)")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 — Revenue by Product Category & Segment (Stacked Area, FY2022A–FY2031E)",
              "WST Financial Model (Revenue Model tab) [ASSUMPTION for FY2026E–FY2031E].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 — Consolidated Net Sales by Geography (Stacked Bar, FY2022A–FY2031E)",
              "WST Financial Model (Revenue Model tab) [ASSUMPTION for FY2026E–FY2031E].")

    add_h2(doc, "4.2 Explicit Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]")
    assump_bullets = [
        "**FY2026E Guidance Bridge ($3,416.0M Sales, $9.43 Adj. EPS, $218.0M CapEx):** Anchored directly on 9M 2026 actuals ($2,591.7M sales) and Q3 2026 raised full-year guidance ($3.41B–$3.42B revenue; $9.38–$9.48 Adjusted EPS; $9.31–$9.41 GAAP EPS; $215M–$220M CapEx), incorporating the July 1, 2026 SmartDose® 3.5mL divestiture.",
        "**Top-Line Growth Algorithm (7.9% Base 5-Year CAGR, FY2026E–FY2031E):** HVP Components compounds at **11.1% annually** (stepping smoothly from 13.5% in FY2027E to 9.0% in FY2031E) on biologics pipeline growth, >200 EU Annex 1 upgrade projects, and durable injectable GLP-1 demand, lifting HVP Components from 51.4% of sales in FY2026E to **59.4%** by FY2031E. HVP Delivery Devices grows **8.5%/yr** post-SmartDose 3.5mL on Synchrony™ S1 PFS and SmartDose® 10mL adoption. Standard Products grows **1.0%/yr** (reflecting ongoing Annex 1 migration into HVP), while West Vantage™ recovers to **3.5%/yr** post-CGM roll-off.",
        "**Margin Expansion & Operating Leverage:** Favorable HVP mix drives **+65 bps/year** of consolidated gross margin expansion from **38.2% in FY2026E to 41.4% in FY2031E** (approaching the 2021 COVID peak of 41.5% on a structurally superior recurring biologics base). R&D is modeled at **2.3% of sales** ($85M–$115M/yr) while SG&A leverages **15 bps/yr** from 12.3% (FY2027E) to 11.7% (FY2031E), expanding GAAP/Adjusted Operating Margin from **23.8% (FY2027E) to 27.1% (FY2031E)** and EBITDA Margin from **29.1% to 32.0%**. Stock-based compensation (`0.85%` of sales) is retained as a real expense inside SG&A.",
        "**Capital Intensity Normalization & Balance Sheet Strength:** Following the $1.28B FY2021–FY2024 expansion cycle, CapEx steps down from **6.4% of sales in FY2026E ($218M)** to **6.0% in FY2027E** and **5.0% by FY2031E ($250M)**. Working capital ratios normalize at **67 DSO, 78 DIO, and 46 DPO** (~99-day cash conversion cycle). Under the October 26, 2026 refinancing ($200M New Term Loan A maturing Oct 2031, $750M undrawn revolver), West maintains an ultra-conservative net cash balance sheet while deploying **$450M/year** in share repurchases plus 8% annual dividend growth.",
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab)

    # Full Income Statement Table (FY2023A–FY2031E)
    is_hdrs = ["Income Statement ($M, ex-EPS)"] + [ws_is[f"{c}4"].value for c in m_cols]
    is_rows = [
        ["Consolidated Net Sales"] + [fmt_m(ws_is[f"{c}6"].value) for c in m_cols],
        ["Cost of Goods & Services Sold"] + [fmt_m(ws_is[f"{c}8"].value) for c in m_cols],
        ["Gross Profit"] + [fmt_m(ws_is[f"{c}9"].value) for c in m_cols],
        ["Gross Margin %"] + [fmt_p(ws_is[f"{c}10"].value) for c in m_cols],
        ["Research & Development (R&D)"] + [fmt_m(ws_is[f"{c}11"].value) for c in m_cols],
        ["Selling, General & Admin (SG&A)"] + [fmt_m(ws_is[f"{c}13"].value) for c in m_cols],
        ["Other Operating Exp. / (Inc.)"] + [fmt_m(ws_is[f"{c}15"].value) for c in m_cols],
        ["Operating Profit (GAAP EBIT)"] + [fmt_m(ws_is[f"{c}17"].value) for c in m_cols],
        ["GAAP Operating Margin %"] + [fmt_p(ws_is[f"{c}18"].value) for c in m_cols],
        ["Adjusted Operating Profit (Non-GAAP)"] + [fmt_m(ws_is[f"{c}38"].value) for c in m_cols],
        ["Adjusted EBITDA (SBC Expensed)"] + [fmt_m(ws_is[f"{c}40"].value) for c in m_cols],
        ["Adjusted EBITDA Margin %"] + [fmt_p(ws_is[f"{c}41"].value) for c in m_cols],
        ["Pre-Tax Income Before Affiliates"] + [fmt_m(ws_is[f"{c}25"].value) for c in m_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is[f"{c}26"].value) for c in m_cols],
        ["Equity Income of Daikyo (Neg=Inc)"] + [fmt_m(ws_is[f"{c}28"].value) for c in m_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is[f"{c}29"].value) for c in m_cols],
        ["Diluted Shares (millions)"] + [f"{float(ws_is[f'{c}32'].value):.1f}" for c in m_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is[f"{c}33"].value) for c in m_cols],
        ["Adjusted Diluted EPS (Non-GAAP)"] + [fmt_px(ws_is[f"{c}45"].value) for c in m_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows=[0, 2, 7, 10, 15, 18], font_size=6.8,
                     title="Table 2 — Consolidated Income Statement & Non-GAAP Reconciliation (FY2023A–FY2031E)")

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 9 — Gross Profit & Gross Margin Expansion Trajectory (FY2022A–FY2031E)",
              "WST Financial Model (Income Statement tab) [ASSUMPTION for FY2026E–FY2031E].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 10 — Adjusted EBITDA, Operating & GAAP Net Margin Progression (FY2022A–FY2031E)",
              "WST Financial Model (Income Statement tab) [ASSUMPTION for FY2026E–FY2031E].")

    add_h2(doc, "4.3 Cash Flow Generation, Balance Sheet & Capital Allocation")
    add_body(doc,
        "West's cash flow profile is transitioning from heavy capacity investment to harvesting high-margin HVP cash generation. "
        "During 9M 2026, operating cash flow temporarily dipped to $403.4M (from $503.7M in 9M 2025) due to a -$208.2M working capital "
        "outflow driven by receivables expansion on surging sales ($748.2M AR at Q3 2026 vs. $574.4M at YE2025). As working capital "
        "normalizes and CapEx drops from 13.0% of sales in FY2024 ($377.0M) to 5.0%–6.0% of sales in FY2027E–FY2031E, we model levered "
        "free cash flow jumping from **$468.9M (FY2025A)** and **$498.1M (FY2026E)** to **$698.9M in FY2027E** and **$1,101.8M by FY2031E** "
        "(22.1% FCF margin). Every period in our integrated three-statement model reconciles cash tie-out and balance sheet checks to **$0.00**."
    )

    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [ws_cf[f"{c}4"].value for c in m_cols]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf[f"{c}21"].value) for c in m_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf[f"{c}24"].value) for c in m_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf[f"{c}28"].value) for c in m_cols],
        ["FCF Margin (% of Sales)"] + [fmt_p(ws_cf[f"{c}29"].value) for c in m_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf[f"{c}33"].value) for c in m_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf[f"{c}32"].value) for c in m_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_bs[f"{c}6"].value) for c in m_cols],
        ["Total Gross Debt (Ex-Leases)"] + [fmt_m(ws_bs[f"{c}41"].value) for c in m_cols],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs[f"{c}42"].value) for c in m_cols],
        ["Investments in Affiliates (Daikyo)"] + [fmt_m(ws_bs[f"{c}16"].value) for c in m_cols],
        ["Total Assets"] + [fmt_m(ws_bs[f"{c}19"].value) for c in m_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs[f"{c}33"].value) for c in m_cols],
        ["Balance Sheet Check (Must = 0.0)"] + [fmt_m(ws_bs[f"{c}35"].value) for c in m_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, bold_rows=[0, 2, 6, 8, 12], font_size=6.8,
                     title="Table 3 — Cash Flow Statement & Balance Sheet Summary (FY2023A–FY2031E)")

    add_chart(doc, "chart_12_fcf_and_capex_cycle.png",
              "Figure 11 — Cash Flow Inflection: CapEx Normalization & FCF Expansion (FY2022A–FY2031E)",
              "WST Financial Model (Cash Flow Statement tab) [ASSUMPTION for FY2026E–FY2031E].")
    add_chart(doc, "chart_13_eps_and_buybacks.png",
              "Figure 12 — Adjusted Diluted EPS Growth & Capital Return Allocation (FY2022A–FY2031E)",
              "WST Financial Model (Income Statement & Cash Flow tabs) [ASSUMPTION for FY2026E–FY2031E].")
    add_chart(doc, "chart_25_working_capital_cycle.png",
              "Figure 13 — Working Capital Efficiency & Cash Conversion Cycle (FY2022A–FY2031E)",
              "WST Financial Model (Balance Sheet tab) [ASSUMPTION for FY2026E–FY2031E].")

    add_h2(doc, "4.4 Bear / Base / Bull Scenario Analysis")
    sc_hdrs = ["Scenario Driver / Output [ASSUMPTION]", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    sc_rows = [
        ["Probability Weight", "25%", "55%", "20%"],
        ["HVP Components Growth (FY27E → FY31E)", "7.0% → 4.5%", "13.5% → 9.0%", "17.5% → 11.5%"],
        ["FY2026E–FY2031E Revenue CAGR", "2.9%", "7.9%", "11.2%"],
        ["Annual Consolidated Gross Margin Shift", "-20 bps / yr", "+65 bps / yr", "+110 bps / yr"],
        ["FY2031E Operating (EBIT) Margin", "21.2%", "27.1%", "29.9%"],
        ["Terminal CapEx (% of Sales, FY2031E)", "6.0%", "5.0%", "4.8%"],
        ["DCF Terminal Growth (g) / Exit EBITDA Mult.", "2.50% / 16.0x", "3.25% / 20.0x", "3.50% / 24.0x"],
        ["Implied Scenario Target Price ($)", "$200.00", "$283.00", "$365.00"],
        ["Implied Return vs. Current ($366.17)", "-45.4%", "-22.7%", "-0.3%"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, bold_rows=[2, 4, 7, 8], font_size=8.0,
                     title="Table 4 — Bear / Base / Bull Operating & Valuation Scenario Matrix")
    add_chart(doc, "chart_14_scenario_revenue_ebitda.png",
              "Figure 14 — Bear / Base / Bull Scenario Comparison: FY2031E Revenue & EBITDA",
              "WST Financial Model (Scenarios tab, Case = 1/2/3 toggles) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS & TARGET PRICE DERIVATION
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "5. Valuation Analysis & 12-Month Target Price")
    add_body(doc,
        f"We value West Pharmaceutical Services using an institutional 50/50 blend of intrinsic Discounted Cash Flow (DCF) valuation "
        f"(25% Perpetuity Growth at {fmt_px(perp_px)} + 25% Exit Multiple at {fmt_px(exit_px)} = {fmt_px(blend_dcf_px)} blended DCF) "
        f"and quality-adjusted Trading Comparables (30% NTM EV/EBITDA at {fmt_px(ws_comp['I26'].value)} + 20% NTM P/E at {fmt_px(ws_comp['I29'].value)}). "
        f"Our blended 12-month target price is **{fmt_px(tgt_px)}** (exact {fmt_px(exact_tp)}), representing **{fmt_ps(ret_pct)}** downside from "
        f"the November 27, 2026 NYSE closing price of **{fmt_px(curr_px)}** and supporting our **{rating}** rating under our standardized scale "
        f"(Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%). Our probability-weighted scenario expected value of **{fmt_px(prob_ev)}** "
        f"(-23.9%) closely corroborates our $283.00 target."
    )

    add_h2(doc, "5.1 WACC Build & Discounted Cash Flow (DCF) Valuation")
    add_body(doc,
        f"Our Gross-Capitalization WACC (`E + D + P`) equals **{wacc_v*100:.2f}%**, derived from a spot **4.94%** 10-Year US Treasury yield "
        f"(`^TNX`, Nov 27, 2026), a **1.093** Blume-adjusted levered beta (moderating WST's 1.139 raw 5Y beta), a **4.50%** US implied equity "
        f"risk premium [ASSUMPTION] (`Ke = 9.86%`), and a **4.35%** after-tax cost of gross debt (`5.50%` pre-tax New Term Loan A at `21.0%` "
        f"marginal tax rate; Equity weight **99.22%**, Debt weight **0.78%**, Preferred **0.00%**). Explicit annual UFCFs for **FY2027E–FY2031E** "
        f"(avoiding double-counting actualized 9M 2026 cash flows or one-time SmartDose divestiture gains) are discounted mid-year (`t - 0.5`), "
        f"Perpetuity Terminal Value (`g = 3.25%`) is discounted mid-year (`4.5`), and Exit Multiple Terminal Value (`20.0x` FY2031E EBITDA) is "
        f"discounted strictly end-of-year (`5.0`)."
    )
    add_body(doc,
        f"**Terminal Value Concentration Disclosure:** Under our Perpetuity Growth DCF, PV of Terminal Value equals **{tv_pct*100:.1f}%** of "
        f"Enterprise Value (above the 50%–70% mature-company diagnostic benchmark). Rather than artificially tuning WACC or terminal growth to "
        f"clear this diagnostic, we retain our fundamental assumptions, note that high TV share is inherent to a ~8%–11% compounding wide-moat "
        f"biologics franchise, and cross-check directly against Exit Multiple DCF ($337.48) and Trading Comps ($285.63–$304.29). Our complete "
        f"equity bridge subtracts Q3 2026 gross debt ($202.9M, excluding ASC 842 operating leases already expensed in EBIT) and adds cash "
        f"($464.1M) plus the 49% Daikyo Seiko equity-method carrying value ($215.8M, since Daikyo earnings sit below EBIT), dividing by "
        f"**{dil_sh:.3f}M** TSM fully diluted shares."
    )

    # DCF Explicit UFCF + Bridge Table
    dcf_cols = ["C", "D", "E", "F", "G", "H"]
    dcf_hdrs = ["Explicit DCF Projection ($M)"] + [ws_dcf[f"{c}12"].value for c in dcf_cols]
    dcf_rows = [
        ["Consolidated Net Sales"] + [fmt_m(ws_dcf[f"{c}13"].value) for c in dcf_cols],
        ["Operating Profit (GAAP EBIT, SBC Expensed)"] + [fmt_m(ws_dcf[f"{c}14"].value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT (21.0%)"] + [fmt_m(ws_dcf[f"{c}15"].value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(ws_dcf[f"{c}16"].value) for c in dcf_cols],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_dcf[f"{c}17"].value) for c in dcf_cols],
        ["Less: Capital Expenditures"] + [fmt_m(ws_dcf[f"{c}18"].value) for c in dcf_cols],
        ["Less: Change in Net Working Capital"] + [fmt_m(ws_dcf[f"{c}19"].value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf[f"{c}20"].value) for c in dcf_cols],
        ["EBITDA (= EBIT + D&A)"] + [fmt_m(ws_dcf[f"{c}21"].value) for c in dcf_cols],
        ["Present Value of Explicit UFCF (Mid-Yr)"] + [fmt_m(ws_dcf[f"{c}24"].value) for c in dcf_cols],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, bold_rows=[3, 7, 9], font_size=7.6,
                     title="Table 5 — Base Case 5-Year Unlevered Free Cash Flow Schedule (FY2027E–FY2031E)")

    br_hdrs = ["DCF Valuation Bridge ($M, ex-Per Share)", "Perpetuity (g=3.25%)", "Exit Mult. (20.0x)", "50/50 Blended DCF"]
    br_rows = [
        ["PV of Explicit 5-Year UFCFs", fmt_m(ws_dcf["C28"].value), fmt_m(ws_dcf["D28"].value), fmt_m(ws_dcf["E28"].value)],
        ["Undiscounted Terminal Value", fmt_m(ws_dcf["C29"].value), fmt_m(ws_dcf["D29"].value), fmt_m(ws_dcf["E29"].value)],
        ["PV of Terminal Value", fmt_m(ws_dcf["C31"].value), fmt_m(ws_dcf["D31"].value), fmt_m(ws_dcf["E31"].value)],
        ["Implied Enterprise Value (EV)", fmt_m(ws_dcf["C32"].value), fmt_m(ws_dcf["D32"].value), fmt_m(ws_dcf["E32"].value)],
        ["Terminal Value % of EV (Diagnostic)", fmt_p(ws_dcf["C33"].value), fmt_p(ws_dcf["D33"].value), fmt_p(ws_dcf["E33"].value)],
        ["Less: Total Gross Debt (Ex-Leases)", fmt_m(ws_dcf["C35"].value), fmt_m(ws_dcf["D35"].value), fmt_m(ws_dcf["E35"].value)],
        ["Plus: Cash & Cash Equivalents", fmt_m(ws_dcf["C37"].value), fmt_m(ws_dcf["D37"].value), fmt_m(ws_dcf["E37"].value)],
        ["Plus: 49% Daikyo Affiliate Carrying Value", fmt_m(ws_dcf["C38"].value), fmt_m(ws_dcf["D38"].value), fmt_m(ws_dcf["E38"].value)],
        ["Implied Equity Value", fmt_m(ws_dcf["C39"].value), fmt_m(ws_dcf["D39"].value), fmt_m(ws_dcf["E39"].value)],
        ["Fully Diluted Shares (TSM, millions)", f"{dil_sh:.3f}", f"{dil_sh:.3f}", f"{dil_sh:.3f}"],
        ["Implied Share Price ($)", fmt_px(ws_dcf["C41"].value), fmt_px(ws_dcf["D41"].value), fmt_px(ws_dcf["E41"].value)],
        ["Implied Return vs. $366.17", fmt_ps(ws_dcf["C42"].value), fmt_ps(ws_dcf["D42"].value), fmt_ps(ws_dcf["E42"].value)],
    ]
    add_styled_table(doc, br_hdrs, br_rows, bold_rows=[3, 8, 10, 11], font_size=7.8,
                     title="Table 6 — DCF Enterprise-to-Equity Bridge (Perpetuity Growth vs. Exit Multiple)")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 15 — Blended DCF Enterprise-to-Equity Value Bridge Waterfall ($269.71/sh vs. $366.17 Current)",
              "WST Financial Model (DCF tab, Q3 2026 Balance Sheet bridge) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 — Dual 5x5 DCF Sensitivity Analysis (Perpetuity Growth & Exit Multiple)",
              "WST Financial Model (DCF tab live SUMPRODUCT sensitivity matrices) [ASSUMPTION].",
              width_inches=6.0)

    add_h2(doc, "5.2 Comparable Company Analysis (8 Global Pharma Packaging & Injectable Peers)")
    add_body(doc,
        "We benchmark West against eight direct primary pharmaceutical packaging, elastomeric closure, and injectable delivery peers "
        "(AptarGroup, Stevanato Group, SCHOTT Pharma, Datwyler, Gerresheimer, Becton Dickinson, Baxter, and Avantor), converted to USD "
        "at November 27, 2026 spot FX. West's superior profitability (28.2% LTM Adjusted EBITDA margin vs. 19.3% peer median) and organic "
        "growth (+10.5% LTM vs. +5.2% peer median) justify a material quality premium—we apply **+45% on EV/EBITDA (19.3x FY2027E EBITDA = $304.29/sh)** "
        "and **+55% on Forward P/E (27.4x FY2027E EPS = $285.63/sh)**. Even after these generous premiums, WST's actual 26.4x LTM EV/EBITDA "
        "and 35.2x NTM P/E multiples remain materially stretched."
    )

    comp_hdrs = ["Company (Ticker)", "MCap ($M)", "EV ($M)", "LTM Rev", "EBITDA Mgn", "Gross Mgn", "Rev Gr.", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 14)) + [14, 15, 16, 17, 18, 20]:
        nm = ws_comp[f"B{r}"].value
        tk = ws_comp[f"C{r}"].value
        lbl = f"{nm} ({tk})" if tk else nm
        comp_rows.append([
            lbl,
            f"${float(ws_comp[f'E{r}'].value):,.0f}",
            f"${float(ws_comp[f'F{r}'].value):,.0f}",
            f"${float(ws_comp[f'G{r}'].value):,.0f}",
            fmt_p(ws_comp[f"I{r}"].value),
            fmt_p(ws_comp[f"J{r}"].value),
            fmt_ps(ws_comp[f"K{r}"].value),
            fmt_x(ws_comp[f"L{r}"].value),
            fmt_x(ws_comp[f"M{r}"].value),
            fmt_x(ws_comp[f"N{r}"].value),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows, bold_rows=[10, 13], font_size=7.0,
                     title="Table 7 — Comparable Company Operating Benchmarks & Trading Multiples (Nov 27, 2026)")

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 17 — Relative Valuation Scatter: LTM EBITDA Margin vs. EV/LTM EBITDA",
              "Yahoo Finance (Nov 27, 2026); WST Financial Model (Comparable Companies tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 18 — Trading Multiples Benchmark: WST vs. Pharma Packaging Peers",
              "Yahoo Finance (Nov 27, 2026); WST Financial Model (Comparable Companies tab).")

    add_h2(doc, "5.3 Valuation Reconciliation, Football Field & Catalysts")
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base", "Implied Ret."]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            ws_val[f"B{r}"].value,
            fmt_px(ws_val[f"C{r}"].value),
            fmt_px(ws_val[f"D{r}"].value),
            fmt_px(ws_val[f"E{r}"].value),
            fmt_p(ws_val[f"F{r}"].value, 0),
            fmt_px(ws_val[f"G{r}"].value),
            fmt_ps(ws_val[f"H{r}"].value),
        ])
    val_rows.append(["Published 12-Month Target Price (Rounded) — SELL", "—", fmt_px(tgt_px), "—", "100%", fmt_px(tgt_px), fmt_ps(ret_pct)])
    add_styled_table(doc, val_hdrs, val_rows, bold_rows=[5, 6], font_size=7.5,
                     title="Table 8 — Multi-Methodology Valuation Reconciliation & Target Price Derivation")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 — West Pharmaceutical Services (WST) Valuation Football Field Summary",
              "WST Financial Model (Valuation Summary tab); Yahoo Finance (Nov 27, 2026) [ASSUMPTION].")

    add_h2(doc, "5.4 Upcoming Catalysts & Upside Risks to Our SELL Rating")
    render_md_block(doc, parse_md_section(TASK3_PATH.read_text(encoding="utf-8"), "6. UPCOMING CATALYSTS"))

    # =========================================================================
    # APPENDICES (A: MODEL AUDIT, B: DATA SOURCES WITH HYPERLINKS, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Model Architecture & Automated QA Verification")
    add_body(doc,
        "The accompanying 9-tab Excel financial model (`WST_Financial_Model_2026-11-28.xlsx`) is constructed with 100% live Excel formulas "
        "(1,525 formulas across `Revenue Model`, `Income Statement`, `Cash Flow Statement`, `Balance Sheet`, `Scenarios`, `WACC`, `DCF`, "
        "`Comparable Companies`, and `Valuation Summary`), institutional color coding (Blue = inputs, Black = same-sheet formulas, Green = "
        "cross-sheet links), a single workbook-wide `Case` scenario selector (`1=Bear, 2=Base, 3=Bull`), and zero What-If data tables "
        "(live `SUMPRODUCT` sensitivity grids with `IF(WACC<=g,\"NM\",...)` guards). Automated LibreOffice recalculation (`recalc_xlsx.py`) "
        "and DCF structural validation (`validate_dcf.py`) verified **0 formula errors, 0 uncached formulas, 0.00 balance-sheet checks across "
        "all 11 historical/projected periods, 0.00 cash tie-out checks, and status = PASS**."
    )

    add_h1(doc, "Appendix B: Data Sources & References")
    sources = [
        ("FY2025 Form 10-K (filed February 17, 2026) — SEC EDGAR CIK 0000105770", "https://www.sec.gov/Archives/edgar/data/105770/000010577026000010/wst-20251231.htm"),
        ("Q3 2026 Form 10-Q (filed October 29, 2026) — SEC EDGAR CIK 0000105770", "https://www.sec.gov/Archives/edgar/data/105770/000010577026000121/wst-20260930.htm"),
        ("2026 Proxy Statement — DEF 14A (filed March 12, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/105770/000110465926026778/wst-20260504xdef14a.htm"),
        ("Form 8-K: Appointment of Michel Lagarde as President & CEO (filed June 1, 2026)", "https://www.sec.gov/Archives/edgar/data/105770/000010577026000080/wst-20260531.htm"),
        ("Form 8-K: Daikyo Seiko 10-Year Amended Crosslicense & Distributorship Agreements (filed July 14, 2026)", "https://www.sec.gov/Archives/edgar/data/105770/000010577026000093/wst-20260714.htm"),
        ("Form 8-K: Appointment of Robert W. McMahon as SVP & CFO (filed July 21, 2025)", "https://www.sec.gov/Archives/edgar/data/105770/000010577025000058/wst-20250721.htm"),
        ("FY2023 Form 10-K (filed February 20, 2024) — FY2021–FY2023 Historicals", "https://www.sec.gov/Archives/edgar/data/105770/000010577024000015/wst-20231231.htm"),
        ("West Reports Third-Quarter 2026 Results (October 29, 2026) — West IR", "https://investor.westpharma.com/news-releases/news-release-details/west-reports-third-quarter-2026-results"),
        ("West Reports Fourth-Quarter & Full-Year 2025 Results (February 12, 2026) — West IR", "https://investor.westpharma.com/news-releases/news-release-details/west-reports-fourth-quarter-and-full-year-2025-results"),
        ("West Completes Sale of SmartDose 3.5mL to AbbVie (July 1, 2026) — West IR", "https://investor.westpharma.com/news-releases/news-release-details/west-completes-sale-and-transfer-manufacturing-and-supply-rights"),
        ("West Corporate Governance & Management Biographies (accessed November 28, 2026)", "https://investor.westpharma.com/corporate-governance"),
        ("The Insight Partners — Parenteral Packaging Market Size & Forecast 2034 (April 2026)", "https://www.theinsightpartners.com/reports/parenteral-packaging-market"),
        ("MarketsandMarkets — Injectable Drug Delivery Market Forecast (September 2026)", "https://www.globenewswire.com/news-release/2026/09/07/3357157/0/en/injectable-drug-delivery-market-forecast-usd-1-034-78-billion-by-2030-marketsandmarkets.html"),
    ]
    for lbl, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r0 = p.add_run("▪ ")
        r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = RGB_NAVY
        add_hyperlink(p, lbl, url)

    add_body(doc, "Market Pricing & Peer Data: Yahoo Finance equity prices, market capitalizations, betas, peer multiples, FX rates (EUR/USD 1.0939, CHF/USD 1.1966), and 10-Year US Treasury Yield (^TNX 4.936%) as of NYSE close November 27, 2026.", size=8.5)

    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status & Internal Use Only:** This report is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external publication, client distribution, or regulatory filing and requires full human analyst and supervisory review prior to any external use.",
        "**Not Investment Advice or Solicitation:** Nothing in this document constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to enter into any financial transaction. Investors should consult qualified independent financial, tax, and legal advisors before making investment decisions.",
        "**Methodology, Assumptions & Data Integrity:** All historical financial figures are sourced from primary SEC filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A) and official company earnings releases as dated herein. Forward projections, scenario assumptions, WACC inputs, and quality-adjusted peer premiums are explicitly tagged `[ASSUMPTION]` and reflect analytical estimates subject to material uncertainty. GAAP and Non-GAAP (Adjusted) measures are separated and reconciled throughout.",
        "**Standardized Rating System:** Buy (>= +15.0% expected 12-month return), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
        "**Analyst & Supervisory Review Sign-Off:** Lead Analyst: `[ANALYST NAME — REVIEW REQUIRED]`  |  Supervisory Analyst Review: `[SUPERVISORY REVIEW — PENDING]`  |  Draft Date: `November 28, 2026`.",
    ]
    for d_txt in disclaimers:
        add_bullet(doc, d_txt, bullet_char="▪ ", size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
