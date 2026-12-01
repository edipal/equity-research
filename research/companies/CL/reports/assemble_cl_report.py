#!/usr/bin/env python3
"""
Colgate-Palmolive Company (NYSE: CL) — Task 5 Institutional DOCX Report Assembler
Programmatically assembles:
  research/companies/CL/reports/CL_Initiation_Report_2026-11-30.docx

Reads directly from:
  - research/companies/CL/models/CL_Financial_Model_2026-11-30.xlsx (data_only=True cached values)
  - research/companies/CL/reports/CL_Research_Document_2026-11-30.md
  - research/companies/CL/reports/CL_Valuation_Analysis_2026-11-30.md
  - research/companies/CL/reports/charts/chart_*.png (all 20 300-DPI PNGs)
  - research/companies/CL/data/model_summary.json
"""

from pathlib import Path
import json
import re
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
import openpyxl

ROOT = Path("research/companies/CL")
MODEL_PATH = ROOT / "models/CL_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports/CL_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/CL_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports/charts"
SUMMARY_JSON = ROOT / "data/model_summary.json"
OUT_DOCX = ROOT / "reports/CL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
HIGHLIGHT_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)

fig_counter = 0


def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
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


def add_formatted_text(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly — zero raw markdown left behind."""
    # Strip backticks first while preserving content
    text = text.replace("`", "")
    # Split on **bold** tokens
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = p.add_run(part[2:-2])
            run.bold = True
            run.font.name = "Calibri"
            run.font.size = Pt(base_size)
            run.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            subparts = re.split(r"(\*[^*]+?\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    run = p.add_run(sp[1:-1])
                    run.italic = True
                else:
                    run = p.add_run(sp)
                run.font.name = "Calibri"
                run.font.size = Pt(base_size)
                run.font.color.rgb = base_color


def add_section_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.bold = True
    if level == 1:
        run.font.size = Pt(14)
        run.font.color.rgb = NAVY_RGB
        # Add bottom border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        run.font.size = Pt(11.5)
        run.font.color.rgb = NAVY_RGB
    else:
        run.font.size = Pt(10.5)
        run.font.color.rgb = DARK_RGB
    return p


def add_body_para(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_text(p, text, base_size=size)
    return p


def add_bullet(doc, text, symbol="■ ", size=9.2, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.color.rgb = NAVY_RGB
    r0.bold = True
    add_formatted_text(p, text, base_size=size)
    return p


def add_chart(doc, fname, title, source, width_inches=5.95):
    global fig_counter
    fig_counter += 1
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(f"Figure {fig_counter} — {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.bold = True
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None,
                     font_size=8.2, title=None, source=None, right_align_from=1):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for ri, row_vals in enumerate(rows):
        row = tbl.rows[1 + ri]
        prevent_row_split(row)
        bg = HIGHLIGHT_HEX if ri in highlight_rows else (LIGHT_HEX if ri % 2 == 1 else None)
        is_bold = (ri in bold_rows) or (ri in highlight_rows)
        for ci, val in enumerate(row_vals):
            cell = row.cells[ci]
            if bg:
                set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def fmt_m(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.1f}x"


def parse_md_section(md_text, sec_prefix):
    """Extract markdown body under '## <sec_prefix>...' up to next '## '."""
    pat = re.compile(rf"^## {re.escape(sec_prefix)}.*$", re.MULTILINE)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    nxt = re.search(r"^## \d+\.", md_text[start:], re.MULTILINE)
    end = start + nxt.start() if nxt else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc, md_block):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word styles."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        # Markdown pipe table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            for tl in tbl_lines[2:]:
                body_rows.append([c.strip().replace("**", "").replace("`", "") for c in tl.strip("|").split("|")])
            add_styled_table(doc, hdrs, body_rows, font_size=8.0, right_align_from=2 if len(hdrs) > 4 else 1)
            continue
        # Bullet or numbered item
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            clean = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet(doc, clean, symbol="• ", size=9.2, space_after=3.0)
            i += 1
            continue
        # Regular paragraph (merge consecutive lines until blank)
        para_lines = [ln]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("- ") or nxt == "---" or re.match(r"^\d+\.\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        txt = " ".join(para_lines)
        # Skip redundant pure-italic footnote lines that repeat table source if needed, or render cleanly
        add_body_para(doc, txt, space_after=4.5, size=9.4)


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

    summary = json.loads(SUMMARY_JSON.read_text())
    res_md = RES_MD.read_text(encoding="utf-8")

    doc = Document()

    # Configure Page Setup (Letter, 0.70" left/right, 0.65" top/bottom -> 7.10" usable width, charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY | Colgate-Palmolive Company (NYSE: CL) — Initiating Coverage | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Disclosures & Important Disclaimers | Page 1")
        r_f1.font.name = "Calibri"
        r_f1.font.size = Pt(7.8)
        r_f1.font.color.rgb = MUTED_RGB

    # Set default Normal style font to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    set_cell_bg(c0, "9C0006")
    set_cell_margins(c0, top=30, bottom=30, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c1 = b_tbl.rows[1].cells[0]
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c1, top=65, bottom=65, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE  |  Colgate-Palmolive Company (NYSE: CL)  |  November 30, 2026")
    r1.font.name = "Calibri"
    r1.font.size = Pt(13.5)
    r1.bold = True
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for r in b_tbl.rows:
        r.cells[0].width = Inches(7.10)

    # Spacer
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(3)
    sp.paragraph_format.space_after = Pt(2)

    # Top Tearsheet 2-Column Layout: Left = Rating & Analyst Box (2.70"), Right = Figure 1 Stock Chart (4.40")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.70)
    right_c.width = Inches(4.40)
    set_cell_bg(left_c, LIGHT_HEX)
    set_cell_margins(left_c, top=45, bottom=45, left=70, right=60)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=15)

    # Left Rating & Key Stats
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr = lp.add_run("RATING: HOLD")
    lr.font.name = "Calibri"
    lr.font.size = Pt(12.5)
    lr.bold = True
    lr.font.color.rgb = NAVY_RGB

    kv_items = [
        ("Price (2026-11-27):", "$99.76"),
        ("12M Target Price:", "$103.00 (+3.25%)"),
        ("Total Return (incl. Div):", "+5.38% (2.13% Yield)"),
        ("52-Week Range:", "$75.96 – $101.81"),
        ("Market Cap (Diluted):", "$79.8B ($79,827M)"),
        ("Enterprise Value:", "$86.3B ($86,283M)"),
        ("Net Debt / Book NCI:", "$6,104M / $352M"),
        ("Diluted Shares (TSM):", "800.2M"),
        ("Bear / Bull Targets:", "$73.00 / $132.00"),
        ("Valuation Anchors:", "WACC 7.38% | g 2.75%"),
    ]
    for k, v in kv_items:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.bold = True
        rk.font.color.rgb = DARK_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.font.color.rgb = NAVY_RGB if "Target" in k or "Price" in k else DARK_RGB

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3.5)
    ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.font.name = "Calibri"
    ar1.font.size = Pt(7.8)
    ar1.bold = True
    ar1.font.color.rgb = NAVY_RGB
    ar2 = ap.add_run("Prepared for: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT — INTERNAL ONLY\nSector: Consumer Defensive (HPC & Pet Nutrition)")
    ar2.font.name = "Calibri"
    ar2.font.size = Pt(7.2)
    ar2.font.color.rgb = MUTED_RGB

    # Right Figure 1 Stock Chart (sized cleanly inside 4.40" cell with zero clipping)
    global fig_counter
    fig_counter += 1
    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_after = Pt(1.5)
    rr = rp.add_run(f"Figure {fig_counter} — CL 24-Month Stock Price & Relative Performance")
    rr.font.name = "Calibri"
    rr.font.size = Pt(8.0)
    rr.bold = True
    rr.font.color.rgb = NAVY_RGB
    rpic = right_c.add_paragraph()
    rpic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rpic.paragraph_format.space_after = Pt(1)
    rpic.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    rsrc = right_c.add_paragraph()
    rsrc.paragraph_format.space_after = Pt(0)
    rsr = rsrc.add_run("Source: Yahoo Finance daily closes through 2026-11-27; internal draft model.")
    rsr.font.name = "Calibri"
    rsr.font.size = Pt(7.0)
    rsr.italic = True
    rsr.font.color.rgb = MUTED_RGB

    # Section Headline Bar
    bar = doc.add_paragraph()
    bar.paragraph_format.space_before = Pt(3.5)
    bar.paragraph_format.space_after = Pt(3)
    pPr = bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>'))
    br = bar.add_run("  INITIATING COVERAGE — HOLD | WIDE-MOAT ORAL CARE & HILL'S COMPOUNDER PRICED NEAR FAIR VALUE")
    br.font.name = "Calibri"
    br.font.size = Pt(9.2)
    br.bold = True
    br.font.color.rgb = NAVY_RGB

    # 4 Dense Page-1 Bullets (tightened cleanly so full Page 1 + 10-row table fit on 1 page)
    p1_bullets = [
        "**Sequential Global Volume Inflection & Raised FY2026 Guidance Validate 2030 Strategy.** We initiate coverage of Colgate-Palmolive (NYSE: CL) with a **Hold** rating and **$103.00 12-month Target Price (+3.25% upside; +5.38% total return)**. Q3 2026 marked Colgate's fourth straight quarter of sequential global volume improvement (+1.7% volume, +2.0% pricing, +3.6% organic sales), prompting management on October 30, 2026 to narrow FY2026 net sales guidance to +4%–5% and raise Base Business EPS growth guidance to +5%–7% (Q3 2026 Form 8-K). Our Base Case models FY2026E net sales of $21,347M (+4.7% YoY) and GAAP Diluted EPS of $3.47 (+31.9% YoY vs. impairment-depressed FY25A $2.63; $3.84 Base Business) [ASSUMPTION].",
        "**Industry-Leading 60%+ Gross Margin & Productivity Engine Fund Brand Reinvestment.** Anchored by 41.4% global toothpaste share and 33.1% manual toothbrush share, Colgate expanded 9M 2026 GAAP gross margin +70 bps YoY to 60.8% (+1,645 bps vs. 44.2% peer median). 'Funding the Growth' savings and the expanded $350M–$550M Strategic Growth and Productivity Program (2025–2028) fund ~13.8%–14.0% advertising spend while expanding Base Case GAAP EBIT margin from 19.5% in FY26E (21.3% Base Business) to 23.3% by FY30E [ASSUMPTION].",
        "**Hill's Pet Nutrition Mix Upgrade Offsets North America Volume Drag.** Exiting inherited Red Collar private-label contracts creates a ~20 bps consolidated 2026 sales drag while freeing automated dry and Tonganoxie wet capacity—paired with the $293M Prime100 fresh pet food acquisition—to power +5.5%–6.2% annual Hill's growth in FY27E–FY30E [ASSUMPTION]. Conversely, North America posted -3.6% organic volume in 9M 2026 (-3.7% in Q3; margin -210 bps to 19.5%) amid PG/CHD rivalry, making Americas stabilization under COO Shane Grant a key catalyst.",
        "**Valuation Converges at $102–$106 Against a 4.94% 10Y Treasury; Risks Balanced.** After rallying +31% off its $75.96 52W low to $99.76 (98% of 52W high), CL trades at 24.5x FY27E GAAP EPS ($4.08) and 15.9x FY27E EV/EBITDA ($5,421M), with its 2.13% dividend yield lagging 10Y Treasuries by 281 bps. Our 50/25/25 blend—Perpetuity DCF ($103.18 at 7.38% WACC, 2.75% g, EOY t=5.0), Exit Multiple DCF ($105.81 at 16.0x FY30E EBITDA), and Quality-Adjusted Comps ($101.63)—yields $103.45 (rounded **$103.00**). Risks include EM FX (~45% EM sales), Skin Health turnaround post-FY25's $919M Filorga impairment, and CL India's 49% float (~$2.55B mkt value vs. $352M book NCI, -$2.75/sh nuance).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■ ", size=7.8, space_after=2.0)

    # Page 1 Financial & Valuation Metrics Summary Table (FY23A - FY27E) — compact row height to fit Page 1!
    p1_cols = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Summary Financials ($M, except $/sh & x)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    cur_ev = ws_dcf["C18"].value
    cur_px = ws_dcf["C8"].value
    p1_rows = [
        ["Net Sales (Revenue) ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(8, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(11, c).value) for c in p1_cols],
        ["GAAP Operating Profit (EBIT) ($M)"] + [fmt_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed) ($M)"] + [fmt_m(ws_is.cell(31, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(27, c).value) for c in p1_cols],
        ["Non-GAAP Base Business EPS ($)"] + [fmt_px(ws_is.cell(39, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(24, c).value) for c in p1_cols],
        ["P/E (GAAP Diluted, at $99.76)"] + [fmt_x(cur_px / ws_is.cell(27, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (at $86.3B EV)"] + [fmt_x(cur_ev / ws_is.cell(31, c).value) for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows=[0, 5, 6, 7], font_size=7.3,
        source="CL FY2025 10-K, Q3 2026 10-Q/8-K, internal draft model (A = actuals; E = Base Case [ASSUMPTION]; FY25A GAAP reflects $919M Skin Health impairment)."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=55, right=55)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE SUMMARY DASHBOARD
    # =========================================================================
    toc_h = add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_h.paragraph_format.page_break_before = True
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(8)
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')

    add_body_para(
        doc,
        "Note: Table of Contents page numbers populate dynamically upon LibreOffice/Word field update. All financial tables and charts in this draft are extracted directly from the LibreOffice-recalculated, 100% live-formula workbook CL_Financial_Model_2026-11-30.xlsx (1,331 formulas, zero errors).",
        size=8.5
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK FRAMEWORK", level=1)
    add_body_para(
        doc,
        "Colgate-Palmolive Company (NYSE: CL) stands out among global consumer staples leaders for pairing an unmatched emerging-market oral hygiene franchise (41.4% global toothpaste share, 33.1% manual toothbrush share) with a science-backed, veterinarian-recommended specialty pet food engine (Hill's Pet Nutrition, 23% of sales). Following a multi-year period of inflation-led pricing and portfolio repositioning under CEO Noel Wallace's 2025 Strategy, Colgate is demonstrating renewed operational balance under its 2030 Strategy: Q3 2026 delivered a fourth consecutive quarter of sequential worldwide volume improvement (+1.7% volume, +2.0% pricing, +3.6% organic sales) alongside +80 bps of GAAP gross margin expansion (to 60.2%; 60.8% across 9M 2026). Despite these high-quality fundamentals, shares have appreciated +31% from their 52-week low ($75.96) to $99.76 (98% of the $101.81 52-week high), pricing CL at 24.5x FY2027E GAAP EPS and 15.9x FY2027E GAAP EBITDA against a 4.94% 10-Year US Treasury yield. With all three standalone valuation methodologies converging tightly between $101.63 and $105.81 (blended target $103.00, +3.25% upside), we initiate coverage at Hold.",
        size=9.5
    )

    add_section_heading(doc, "Core Investment Pillars", level=2)
    pillars = [
        "**Pillar 1 — Broad-Based Volume Inflection & Raised 2026 Guidance:** Organic sales grew in all four product categories and four of five realigned divisions in Q3 2026 (Latin America +6.0%, Hill's +5.7%, Asia Pacific +4.6%, EMEA +2.7%), lifting 9M 2026 reported sales +6.0% (+3.0% organic) and prompting management to raise full-year 2026 Base Business EPS growth guidance to +5%–7% (Q3 2026 Form 8-K, filed 2026-10-30).",
        "**Pillar 2 — 60%+ Gross Margin Moat & Strategic Growth Productivity Engine:** Colgate's 60.8% 9M 2026 GAAP gross margin stands +1,645 bps above the 44.2% peer median. Continuous 'Funding the Growth' supply-chain savings and the expanded $350M–$550M Strategic Growth and Productivity Program (2025–2028) fund elevated ~13.8%–14.0% advertising spend while driving Base Case GAAP operating margin from 19.5% in FY26E (21.3% Base Business) to 23.3% by FY30E [ASSUMPTION].",
        "**Pillar 3 — Hill's Pet Nutrition Structural Mix Upgrade:** Winding down inherited Red Collar private-label pet food contracts creates a modest ~20 bps top-line headwind in 2026 while unlocking dedicated manufacturing capacity for higher-margin Science Diet, Prescription Diet, wet food (Tonganoxie, KS plant), and fresh pet food (Prime100, acquired in 2025 for $293M)—supporting +5.5%–6.2% annual Hill's growth through FY30E [ASSUMPTION].",
        "**Pillar 4 — High-ROIC Cash Machine & 63-Year Dividend King Track Record:** Structural negative operating working capital (-$2,053M at Q3 2026) and disciplined ~2.8% CapEx intensity generate $3.6B–$4.7B in annual levered FCF (~31%–38% normalized ROIC), comfortably funding 63 consecutive annual dividend increases ($2.12/sh indicated) and $1.25B–$1.70B/yr in share buybacks at conservative ~1.2x Net Debt/EBITDA.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, symbol="■ ", size=9.2, space_after=3.5)

    add_chart(doc, "chart_05_q3_2026_organic_growth_drivers.png",
              "Q3 2026 Divisional Sales Growth Decomposition (Volume, Pricing, FX & Organic)",
              "CL Q3 2026 Earnings Release Form 8-K Table 6 (filed 2026-10-30)")

    add_section_heading(doc, "Disconfirming Evidence & Bear Case Guardrails", level=2)
    add_body_para(
        doc,
        "Analytical objectivity requires weighing clear structural headwinds against Colgate's wide-moat franchise. First, North America remains an operational drag (-3.6% organic volume in 9M 2026; Q3 operating margin down 210 bps YoY to 19.5%) due to value-conscious U.S. consumers and heightened promotional competition from Procter & Gamble and Church & Dwight. Second, Q4 2025's $919 million pre-tax ($794M after-tax) Skin Health impairment—primarily Filorga in China—brought cumulative Skin Health impairments above $2.2 billion since 2021, underscoring capital-allocation risk outside core Oral Care and Hill's. Third, approximately 45% emerging-market sales exposure creates recurring currency volatility (Latin America's +8.1% FX tailwind in 9M 2026 could reverse rapidly on USD strength). Fourth, at a 4.94% 10-Year US Treasury yield, every +50 bps rise in WACC trims Perpetuity DCF equity value by ~$11 per share.",
        size=9.4
    )

    cat_hdrs = ["Target Window", "Catalyst / Milestone", "Bull Signal", "Bear / Thesis-Break Signal"]
    cat_rows = [
        ["Late Jan 2027", "Q4 2026 Earnings & FY27 Guidance", "FY26 sales +4.5%-5.0%, Base EPS +6%-7%, FY27 organic +4%-5%", "FY27 organic guide <3%; SGPP charges exceed $550M ceiling"],
        ["Mar 2027", "Annual Dividend Declaration", "64th consecutive hike >= +4.5% (to >= $2.22/sh)", "Dividend hike slows below +2.5%"],
        ["Apr 2027", "Q1 2027 Results (Post-PL Exit)", "North America volume turns flat/positive; Hill's vol >= +3%", "North America volume <= -3%; Hill's pricing stalls"],
        ["Jul 2027", "Q2 2027 Results & EMEA Update", "Skin Health stabilizes under EMEA; GAAP GM > 61.2%", "Further Skin Health weakness or EM FX > -3% drag"],
    ]
    add_styled_table(doc, cat_hdrs, cat_rows, col_widths=[1.05, 1.85, 2.10, 2.10],
                     font_size=8.1, title="Table 1 — Upcoming Catalysts & Decision Milestones",
                     source="Company SEC filings, internal coverage calendar [ASSUMPTION].", right_align_from=4)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & INDUSTRY ANALYSIS (COMPANY 101)", level=1)

    sec_map = [
        ("1.", "2.1 Company Overview", None),
        ("2.", "2.2 Company History & Strategic Evolution", None),
        ("3.", "2.3 Management Team & Corporate Governance", None),
        ("4.", "2.4 Products & Services Portfolio", ("chart_03_revenue_by_product_stacked_area.png",
                                                    "Revenue by Product Category — Stacked Area (FY2023A–FY2030E)",
                                                    "CL FY2025 10-K Note 1 & Note 14; Base Case model [ASSUMPTION]")),
        ("5.", "2.5 Customers & Go-to-Market Architecture", ("chart_09_advertising_and_rd_investment.png",
                                                             "Advertising & R&D Brand Reinvestment Engine (FY2022A–FY2030E)",
                                                             "CL FY2025 10-K Note 17; Base Case model [ASSUMPTION]")),
        ("6.", "2.6 Industry Overview & Structural Dynamics", None),
        ("7.", "2.7 Competitive Landscape & Moat Assessment", ("chart_30_peer_margin_vs_multiple_scatter.png",
                                                               "Peer Benchmarking: Gross Margin (%) vs. EV / LTM EBITDA (x)",
                                                               "Yahoo Finance (2026-11-27); CL Base Business LTM EBITDA")),
        ("8.", "2.8 Market Opportunity (TAM / SAM / SOM)", None),
        ("9.", "2.9 Comprehensive Risk Assessment", None),
    ]
    for prefix, heading, chart_spec in sec_map:
        add_section_heading(doc, heading, level=2)
        block = parse_md_section(res_md, prefix)
        render_md_block(doc, block)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & Segment Recast (FY2022A–LTM Q3 2026A)", level=2)
    add_body_para(
        doc,
        "Colgate-Palmolive compounded consolidated net sales from $17,967 million in FY2022A to $20,382 million in FY2025A (+4.3% 3-year CAGR) and accelerated to $21,285 million on an LTM Q3 2026 basis (+6.0% YoY in 9M 2026; +3.0% organic). Profitability expanded sharply following the 2022 commodity inflation trough: GAAP gross margin climbed +310 bps from 57.0% in FY2022A to 60.1% in FY2025A and reached 60.8% in 9M 2026. While GAAP operating profit fell 22.5% in FY2025A to $3,306 million (16.2% margin; GAAP diluted EPS $2.63), this distortion stemmed almost entirely from the non-cash $919 million pre-tax Skin Health goodwill and intangible impairment ($794M after-tax, or $0.98/sh). On a clean Non-GAAP Base Business basis, FY2025 operating profit held steady at $4,347 million (21.3% margin) and Base Business EPS rose +2.5% to $3.69, accelerating to $2.94 (+7.3% YoY) in 9M 2026 despite $333 million in GAAP Strategic Growth and Productivity Program (SGPP) restructuring charges.",
        size=9.4
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2022A–FY2030E)",
              "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Revenue by Recast Operating Division / Geography (FY2023A–FY2030E)",
              "CL Segment Recast Form 8-K (2026-03-17), Q3 2026 10-Q; Base Case [ASSUMPTION]")

    add_chart(doc, "chart_06_segment_operating_margins.png",
              "Operating Profit Margin by Recast Division (FY2023A–LTM Q3 2026A)",
              "CL Segment Recast Form 8-K (2026-03-17) & Q3 2026 Form 10-Q")

    # Segment Revenue Table (FY23A-FY30E)
    seg_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    seg_hdrs = ["Segment Net Sales ($M)", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_rows = [
        ["North America"] + [fmt_m(ws_rev.cell(6, c).value) for c in seg_cols],
        ["Latin America"] + [fmt_m(ws_rev.cell(7, c).value) for c in seg_cols],
        ["EMEA (incl. Skin Health)"] + [fmt_m(ws_rev.cell(8, c).value) for c in seg_cols],
        ["Asia Pacific"] + [fmt_m(ws_rev.cell(9, c).value) for c in seg_cols],
        ["Total Oral, Personal & Home Care"] + [fmt_m(ws_rev.cell(11, c).value) for c in seg_cols],
        ["Hill's Pet Nutrition"] + [fmt_m(ws_rev.cell(12, c).value) for c in seg_cols],
        ["Consolidated Net Sales"] + [fmt_m(ws_rev.cell(13, c).value) for c in seg_cols],
        ["  YoY Growth (%)"] + ["N/A"] + [fmt_pct(ws_rev.cell(22, c).value) for c in seg_cols[1:]],
    ]
    add_styled_table(doc, seg_hdrs, seg_rows, col_widths=[1.88] + [0.58]*9,
                     bold_rows=[4, 5, 6], highlight_rows=[6], font_size=7.4,
                     title="Table 2 — Recast Segment Revenue Model (FY2023A–FY2030E, Base Case [ASSUMPTION])",
                     source="CL Segment Recast 8-K (2026-03-17), Q3 2026 10-Q; CL_Financial_Model_2026-11-30.xlsx.")

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_para(
        doc,
        "Our Base Case 5-year forecast (FY2026E–FY2030E) is anchored directly to management's raised October 30, 2026 full-year guidance (+4%–5% net sales, expanding gross margin, elevated advertising, double-digit GAAP EPS growth, +5%–7% Base Business EPS growth) and long-term 2030 Strategy algorithm (3%–5% organic growth, positive operating leverage):",
        size=9.4
    )
    assump_bullets = [
        "**Revenue Build (+4.5% FY25A–FY30E CAGR):** FY2026E net sales reach $21,347M (+4.7% YoY), led by Latin America (+9.8% reflecting 9M26 +13.7% run-rate), Hill's Pet Nutrition (+5.2% despite the private-label exit), Asia Pacific (+5.0%), and EMEA (+4.0%), offsetting North America (-1.8%). Across FY27E–FY30E, consolidated growth sustains ~4.4%–4.5% as Hill's accelerates to +5.5%–6.2% post-private-label exit and North America stabilizes at +1.5%–2.0%.",
        "**Gross Margin Progression (60.1% FY25A → 61.8% FY30E):** Modeled +50 bps to 60.6% in FY26E (vs. 60.8% 9M26 actual) and +20–40 bps annually through FY30E driven by Funding the Growth productivity, Hill's high-margin Prescription/wet/fresh mix, and disciplined RGM.",
        "**SG&A & Restructuring Normalization:** SG&A (inclusive of ~13.8%–14.0% advertising, ~1.8% R&D, SBC, and SG&A D&A) steps up to 39.2% in FY26E on double-digit ad reinvestment before leveraging 100 bps to 38.2% by FY30E as SGPP overhead savings accrue. Other (income) expense absorbs $415M in FY26E (reflecting $300M 9M26 SGPP charges plus Q4), tapering to $180M in FY27E, $120M in FY28E, and $85M normalized in FY29E–FY30E.",
        "**Capital Intensity, Cash Flow & Capital Allocation:** D&A holds at ~3.0% of sales, CapEx stabilizes at 2.8% of sales post-Tonganoxie build ($598M–$712M), working capital stays structurally negative (29.5 DSO, 88.5 DIO, 93.5 DPO), and normalized effective tax rate sits at 23.5%. Annual share repurchases scale from $1,250M in FY26E to $1,700M by FY30E alongside +3.5%–4.5% annual DPS growth and $150M–$200M/yr modest debt paydown.",
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab, symbol="• ", size=9.1, space_after=3.2)

    add_chart(doc, "chart_07_gross_margin_progression.png",
              "Consolidated GAAP Gross Margin Expansion vs. Peer Median (FY2022A–FY2030E)",
              "CL FY2023/FY2025 10-Ks, Yahoo Finance (2026-11-27), Base Case [ASSUMPTION]")
    add_chart(doc, "chart_08_ebit_ebitda_margins.png",
              "GAAP EBIT, Base Business EBIT & GAAP EBITDA Margin Trajectory (FY2022A–FY2030E)",
              "CL SEC Filings & Earnings Releases; Base Case model [ASSUMPTION]")
    add_chart(doc, "chart_10_eps_trajectory_gaap_base.png",
              "Diluted EPS Trajectory: GAAP vs. Non-GAAP Base Business (FY2022A–FY2030E)",
              "CL SEC Filings & Non-GAAP Tables; Base Case model [ASSUMPTION]")

    # Full Consolidated Income Statement Table (FY22A - FY30E)
    is_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement ($M, except $/sh)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Net Sales (Revenue)"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(10, c).value) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(11, c).value) for c in is_cols],
        ["SG&A Expenses (incl. Ad, R&D, SBC)"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Other (Income) Expense, Net"] + [fmt_m(ws_is.cell(13, c).value) for c in is_cols],
        ["Goodwill & Intangible Impairments"] + [fmt_m(ws_is.cell(14, c).value) for c in is_cols],
        ["Operating Profit (GAAP EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(16, c).value) for c in is_cols],
        ["Net Interest & Postretirement, Net"] + [fmt_m(ws_is.cell(17, c).value + ws_is.cell(18, c).value - ws_is.cell(19, c).value) for c in is_cols],
        ["Income Before Income Taxes (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in is_cols],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(21, c).value) for c in is_cols],
        ["Less: Net Income to NCI"] + [fmt_m(ws_is.cell(24, c).value) for c in is_cols],
        ["Net Income Attributable to CL"] + [fmt_m(ws_is.cell(25, c).value) for c in is_cols],
        ["Weighted-Avg. Diluted Shares (M)"] + [f"{ws_is.cell(26, c).value:.1f}" for c in is_cols],
        ["Diluted EPS (GAAP) ($)"] + [fmt_px(ws_is.cell(27, c).value) for c in is_cols],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(31, c).value) for c in is_cols],
        ["Memo: Non-GAAP Base Business EPS ($)"] + [fmt_px(ws_is.cell(39, c).value) for c in is_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, col_widths=[2.06] + [0.56]*9,
                     bold_rows=[0, 2, 7, 13, 15, 16, 17], highlight_rows=[7, 15], font_size=7.2,
                     title="Table 3 — Consolidated Income Statement (US GAAP, FY2022A–FY2030E Base Case [ASSUMPTION])",
                     source="CL FY2023 & FY2025 Form 10-Ks; CL_Financial_Model_2026-11-30.xlsx.")

    add_section_heading(doc, "3.3 Cash Flow Generation, Balance Sheet & Capital Allocation", level=2)
    add_body_para(
        doc,
        "Colgate-Palmolive's high gross margin, negative operating working capital, and disciplined ~2.8% CapEx-to-sales intensity convert earnings into free cash flow at near-100%+ productivity. Levered FCF rose from $1,860M in FY2022A (inventory/capacity build trough) to $3,634M in FY2025A (17.8% FCF margin) and $3,789M on an LTM Q3 2026 basis. In our Base Case, levered FCF expands from $3,237M in FY2026E (reflecting cash SGPP outlays) to $4,663M by FY2030E (18.3% margin), fully funding $1.7B–$2.1B in annual dividends plus $1.25B–$1.70B in annual share repurchases while driving Net Debt / GAAP EBITDA down from 1.56x at FY2025A to 0.72x by FY2030E.",
        size=9.4
    )
    add_chart(doc, "chart_11_fcf_and_conversion.png",
              "Cash Generation Engine: CFO, CapEx & Levered FCF Margin (FY2022A–FY2030E)",
              "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")
    add_chart(doc, "chart_12_capital_return_machine.png",
              "Shareholder Capital Returns: Dividends & Share Repurchases vs. FCF (FY2022A–FY2030E)",
              "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")
    add_chart(doc, "chart_13_working_capital_cycle.png",
              "Working Capital Discipline: DSO, DIO, DPO & Cash Conversion Cycle (FY2022A–FY2030E)",
              "CL FY2023/FY2025 10-Ks; Base Case model [ASSUMPTION]")
    add_chart(doc, "chart_14_debt_maturity_and_leverage.png",
              "Scheduled Long-Term Debt Maturities & Net Leverage Trajectory",
              "CL FY2025 Form 10-K Note 6 ($7,839M excl. CP); Base Case [ASSUMPTION]")

    # Cash Flow & Balance Sheet Summary Table
    cf_hdrs = ["Cash Flow & Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in is_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(19, c).value) for c in is_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(24, c).value) for c in is_cols],
        ["Total Dividends Paid (incl. NCI)"] + [fmt_m(ws_cf.cell(28, c).value + ws_cf.cell(29, c).value) for c in is_cols],
        ["Share Repurchases (Treasury)"] + [fmt_m(ws_cf.cell(30, c).value) for c in is_cols],
        ["Cash & Cash Equivalents (Ending)"] + [fmt_m(ws_bs.cell(7, c).value) for c in is_cols],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(43, c).value) for c in is_cols],
        ["Net Debt (Gross Debt - Cash)"] + [fmt_m(ws_bs.cell(44, c).value) for c in is_cols],
        ["CL Shareholders' Equity (Book)"] + [fmt_m(ws_bs.cell(30, c).value) for c in is_cols],
        ["Noncontrolling Interests (Book)"] + [fmt_m(ws_bs.cell(31, c).value) for c in is_cols],
        ["Net Debt / GAAP EBITDA (x)"] + [fmt_x(ws_bs.cell(45, c).value) for c in is_cols],
        ["Normalized ROIC (%)"] + [fmt_pct(ws_bs.cell(47, c).value) for c in is_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, col_widths=[2.06] + [0.56]*9,
                     bold_rows=[0, 2, 5, 6, 7, 11], highlight_rows=[2, 11], font_size=7.2,
                     title="Table 4 — Cash Flow, Balance Sheet & Capital Efficiency Summary (FY2022A–FY2030E [ASSUMPTION])",
                     source="CL FY2023/FY2025 10-Ks, Q3 2026 10-Q; CL_Financial_Model_2026-11-30.xlsx (Balance Check = 0.00 every year).")

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_para(
        doc,
        "To stress-test Colgate-Palmolive's sensitivity to North America promotional trends, emerging-market foreign exchange, Hill's volume trajectory, and margin leverage, our integrated workbook implements a single dynamic Case switch (Scenarios!C4: 1=Bear, 2=Base, 3=Bull) flowing live across all three financial statements and DCF valuation tabs:",
        size=9.4
    )
    sc_hdrs = ["Scenario Metric [ASSUMPTION]", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    sc_rows = [
        ["FY25A–FY30E Revenue CAGR", "+2.2%", "+4.5%", "+6.3%"],
        ["FY2030E Consolidated Net Sales ($M)", fmt_m(summary["bear"]["is_summary"]["FY30E"]["rev"]), fmt_m(summary["base"]["is_summary"]["FY30E"]["rev"]), fmt_m(summary["bull"]["is_summary"]["FY30E"]["rev"])],
        ["FY2030E GAAP Gross Margin (%)", f"{summary['bear']['is_summary']['FY30E']['gm']:.1f}%", f"{summary['base']['is_summary']['FY30E']['gm']:.1f}%", f"{summary['bull']['is_summary']['FY30E']['gm']:.1f}%"],
        ["FY2030E GAAP Operating Margin (%)", f"{summary['bear']['is_summary']['FY30E']['ebit_m']:.1f}%", f"{summary['base']['is_summary']['FY30E']['ebit_m']:.1f}%", f"{summary['bull']['is_summary']['FY30E']['ebit_m']:.1f}%"],
        ["FY2030E GAAP Diluted EPS ($)", fmt_px(summary["bear"]["is_summary"]["FY30E"]["dil_eps"]), fmt_px(summary["base"]["is_summary"]["FY30E"]["dil_eps"]), fmt_px(summary["bull"]["is_summary"]["FY30E"]["dil_eps"])],
        ["FY2030E Levered FCF ($M)", fmt_m(summary["bear"]["is_summary"]["FY30E"]["fcf"]), fmt_m(summary["base"]["is_summary"]["FY30E"]["fcf"]), fmt_m(summary["bull"]["is_summary"]["FY30E"]["fcf"])],
        ["DCF Terminal Growth g / Exit Mult", "2.25% / 14.0x", "2.75% / 16.0x", "3.25% / 17.5x"],
        ["Perpetuity DCF Implied Price ($)", fmt_px(summary["bear"]["dcf_perp_price"]), fmt_px(summary["base"]["dcf_perp_price"]), fmt_px(summary["bull"]["dcf_perp_price"])],
        ["Blended 12M Implied Target ($)", f"${summary['bear']['target_raw']:.2f} ($73)", f"${summary['base']['target_raw']:.2f} ($103)", f"${summary['bull']['target_raw']:.2f} ($132)"],
        ["Implied Return vs. $99.76 / Rating", "-26.8% (Sell)", "+3.25% (Hold)", "+32.3% (Buy)"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, col_widths=[2.65, 1.48, 1.48, 1.49],
                     bold_rows=[1, 4, 7, 8, 9], highlight_rows=[8], font_size=8.2,
                     title="Table 5 — Bear / Base / Bull Scenario Matrix (Prob-Weighted Value = $103.05)",
                     source="CL_Financial_Model_2026-11-30.xlsx (dynamic Case switch 1/2/3; BS Check = 0.00 in all 3 cases).")

    add_chart(doc, "chart_15_scenarios_comparison.png",
              "Bear / Base / Bull Scenario Comparison (FY30E Revenue, EPS & Blended Share Price)",
              "CL Financial Model Scenarios tab (Case 1/2/3) [ASSUMPTION]")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 WACC Build & Intrinsic DCF Valuation", level=2)
    add_body_para(
        doc,
        "We value Colgate-Palmolive using a multi-methodology framework anchored on intrinsic cash-flow generation (50% Perpetuity Growth DCF, 25% Exit EV/EBITDA Multiple DCF) and cross-checked against live public Household/Personal Care and Pet Nutrition peers (25% Quality-Adjusted Trading Comps). Our WACC of 7.38% uses gross capitalization weights (91.19% Equity $79,827M + 8.81% Gross Debt $7,716M + 0.00% Preferred; NCI excluded from parent WACC and deducted in the equity bridge), a live 4.94% 10-Year US Treasury risk-free rate (^TNX as of 2026-11-27), a 0.55 Blume-adjusted institutional beta (raw 5Y monthly beta 0.286; yf 0.308), a 5.00% ERP (Ke = 7.69%), and a 5.45% marginal pre-tax cost of debt (4.17% after-tax at 23.5% marginal tax rate). Stock-based compensation is strictly expensed in GAAP EBIT and UFCF, and End-of-Year (EOY) discounting (t = 1.0..5.0; Terminal Value t = 5.0) is applied consistently.",
        size=9.4
    )

    # WACC Summary Table
    w_hdrs = ["WACC Component", "Symbol", "Value", "Source / Basis"]
    w_rows = [
        ["Risk-Free Rate (10Y US Treasury)", "Rf", "4.94%", "Yahoo Finance ^TNX close = 4.936% (2026-11-27)"],
        ["Equity Beta (Blume-Adjusted)", "β", "0.55x", "Raw 5Y monthly 0.29 / yf 0.31; Blume 0.52 -> 0.55 [ASSUMPTION]"],
        ["Equity Risk Premium (US Market)", "ERP", "5.00%", "Institutional US market ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM)", "Ke", "7.69%", "Rf + β × ERP"],
        ["Marginal Pre-Tax / After-Tax Cost of Debt", "Kd / Kd(1-t)", "5.45% / 4.17%", "10Y UST + 51 bps Aa3/A+ spread; 23.5% tax rate [ASSUMPTION]"],
        ["Gross Capitalization Weights (E / D / P)", "We / Wd / Wp", "91.19% / 8.81% / 0.00%", "$79,827M Diluted Mkt Cap / $7,716M Gross Debt (Sum = 100.0%)"],
        ["Weighted Average Cost of Capital", "WACC", "7.38%", "Single workbook WACC output (WACC!C30 -> DCF!C19)"],
    ]
    add_styled_table(doc, w_hdrs, w_rows, col_widths=[2.30, 0.85, 1.35, 2.60],
                     bold_rows=[3, 6], highlight_rows=[6], font_size=8.1,
                     title="Table 6 — Gross-Capitalization WACC Build (As of 2026-11-27)",
                     source="CL_Financial_Model_2026-11-30.xlsx (WACC tab); Yahoo Finance (2026-11-27).", right_align_from=2)

    # DCF Summary & Equity Bridge Table
    dcf_hdrs = ["DCF Valuation Bridge ($M, except $/sh)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)"]
    dcf_rows = [
        ["Terminal Assumption [ASSUMPTION]", "g = 2.75% (< WACC, <= 3.5%)", "16.0x FY2030E GAAP EBITDA"],
        ["Sum of PV of Explicit UFCFs (FY26E–FY30E, EOY)", fmt_m(ws_dcf["C39"].value), fmt_m(ws_dcf["C39"].value)],
        ["Undiscounted Terminal Value", fmt_m(ws_dcf["C40"].value), fmt_m(ws_dcf["C56"].value)],
        ["PV of Terminal Value (EOY t = 5.0 @ 7.38%)", fmt_m(ws_dcf["C41"].value), fmt_m(ws_dcf["C57"].value)],
        ["Implied Enterprise Value ($M)", fmt_m(ws_dcf["C42"].value), fmt_m(ws_dcf["C58"].value)],
        ["Terminal Value % of EV (Diagnostic Disclosure)", f"{ws_dcf['C43'].value*100:.1f}%", f"{ws_dcf['C57'].value/ws_dcf['C58'].value*100:.1f}%"],
        ["Implied Cross-Check Metric", f"Implied Exit Mult: {ws_dcf['C44'].value:.1f}x", f"Implied Term g: {ws_dcf['C59'].value*100:.2f}%"],
        ["Less: Total Gross Debt (Q3 2026A BS)", fmt_m(-ws_dcf["C14"].value), fmt_m(-ws_dcf["C14"].value)],
        ["Less: Noncontrolling Interests (Book Value, Q3 2026A)*", fmt_m(-ws_dcf["C16"].value), fmt_m(-ws_dcf["C16"].value)],
        ["Plus: Cash & Marketable Securities ($1,527M + $85M)", fmt_m(ws_dcf["C17"].value), fmt_m(ws_dcf["C17"].value)],
        ["Implied Equity Value ($M)", fmt_m(ws_dcf["C49"].value), fmt_m(ws_dcf["C60"].value)],
        ["Fully Diluted Shares (TSM, M)", f"{ws_dcf['C12'].value:.2f}", f"{ws_dcf['C12'].value:.2f}"],
        ["Implied Share Price ($)", fmt_px(ws_dcf["C51"].value), fmt_px(ws_dcf["C61"].value)],
        ["Implied Return vs. Current ($99.76)", f"{ws_dcf['C52'].value*100:+.1f}%", f"{ws_dcf['C62'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, col_widths=[3.40, 1.85, 1.85],
                     bold_rows=[4, 10, 12, 13], highlight_rows=[12], font_size=8.1,
                     title="Table 7 — Base Case DCF Enterprise-to-Equity Value Bridge",
                     source="CL_Financial_Model_2026-11-30.xlsx (DCF tab). *Deducting CL India 49% market value (~$2,554M) vs $352M book NCI trims value by ~$2.75/sh.")

    add_body_para(
        doc,
        "Diagnostic Disclosure on Terminal Value Concentration (81.7% of EV) & India NCI Nuance: Terminal Value represents 81.7% of Perpetuity Enterprise Value—above the generic 50%–70% mature-company benchmark—reflecting Colgate's 220-year brand durability, low 7.38% WACC, and recurring staples cash flows extending well beyond five years. We intentionally retain fundamental WACC and terminal growth (2.75%) without artificial tuning and cross-check the implied 15.6x FY30E exit EBITDA multiple directly against our 16.0x Exit Multiple DCF ($105.81) and 16.0x peer median EV/EBITDA. Separately, while our GAAP equity bridge deducts $352M book NCI, the 49% public float of NSE/BSE-listed Colgate-Palmolive (India) Limited carried a ~$2,554M market value as of 2026-11-27 (₹48,141 Cr total cap × 49% / 92.37 INR/USD)—representing a -$2.75/share incremental mark-to-market nuance (lowering Base Perpetuity DCF to $100.43) that reinforces our disciplined Hold stance.",
        size=9.2
    )

    add_chart(doc, "chart_16_dcf_value_bridge_waterfall.png",
              "Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($103.18 / Share)",
              "CL Financial Model DCF tab (7.38% WACC, 2.75% g, EOY t=5.0) [ASSUMPTION]")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "DCF 5×5 Sensitivity Heatmap: Implied Share Price (WACC × Terminal Growth g)",
              "CL Financial Model DCF tab live SUMPRODUCT sensitivity grid [ASSUMPTION]")

    add_section_heading(doc, "4.2 Comparable Company Analysis (Trading Multiples)", level=2)
    comp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA", "NTM P/E"]
    comp_rows = []
    for r in range(6, 14):
        comp_rows.append([
            ws_comps.cell(r, 1).value,
            ws_comps.cell(r, 2).value,
            fmt_px(ws_comps.cell(r, 3).value),
            fmt_m(ws_comps.cell(r, 4).value),
            fmt_m(ws_comps.cell(r, 6).value),
            fmt_pct(ws_comps.cell(r, 8).value),
            fmt_pct(ws_comps.cell(r, 10).value),
            fmt_x(ws_comps.cell(r, 11).value) if isinstance(ws_comps.cell(r, 11).value, (int, float)) else "NM",
            fmt_x(ws_comps.cell(r, 12).value) if isinstance(ws_comps.cell(r, 12).value, (int, float)) else "NM",
            fmt_x(ws_comps.cell(r, 13).value),
        ])
    for r in range(15, 20):
        comp_rows.append([
            ws_comps.cell(r, 1).value, "Peers", "—", "—", "—",
            fmt_pct(ws_comps.cell(r, 8).value),
            fmt_pct(ws_comps.cell(r, 10).value),
            fmt_x(ws_comps.cell(r, 11).value),
            fmt_x(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value),
        ])
    comp_rows.append([
        "Colgate-Palmolive (Subject)", "CL",
        fmt_px(ws_comps.cell(21, 3).value),
        fmt_m(ws_comps.cell(21, 4).value),
        fmt_m(ws_comps.cell(21, 6).value),
        fmt_pct(ws_comps.cell(21, 8).value),
        fmt_pct(ws_comps.cell(21, 10).value),
        fmt_x(ws_comps.cell(21, 11).value),
        fmt_x(ws_comps.cell(21, 12).value),
        fmt_x(ws_comps.cell(21, 13).value),
    ])
    add_styled_table(doc, comp_hdrs, comp_rows,
                     col_widths=[1.62, 0.48, 0.56, 0.64, 0.64, 0.54, 0.64, 0.56, 0.72, 0.70],
                     bold_rows=[8, 9, 10, 11, 12, 13], highlight_rows=[10, 13], font_size=7.2,
                     title="Table 8 — Comparable Company Analysis & Quartile Statistics (As of 2026-11-27)",
                     source="Yahoo Finance (2026-11-27); UL converted at EUR/USD 1.0927; KVUE acquired by KMB in 2026 (KMB LTM EV multiples NM); CL Base LTM EBITDA $5,064M, FY27E GAAP EPS $4.08.",
                     right_align_from=2)

    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Peer Trading Multiples Comparison (EV / LTM EBITDA & NTM P/E)",
              "Yahoo Finance (2026-11-27); CL Base LTM EBITDA & FY27E GAAP EPS")

    add_section_heading(doc, "4.3 Valuation Reconciliation & Football Field Summary", level=2)
    vs_hdrs = ["Valuation Methodology", "Parameters", "Low", "Base", "High", "Weight", "Wtd Base"]
    vs_rows = []
    for r in range(15, 21):
        vs_rows.append([
            ws_val.cell(r, 1).value,
            ws_val.cell(r, 2).value,
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_px(ws_val.cell(r, 5).value),
            fmt_pct(ws_val.cell(r, 6).value),
            fmt_px(ws_val.cell(r, 7).value),
        ])
    add_styled_table(doc, vs_hdrs, vs_rows,
                     col_widths=[1.95, 1.85, 0.65, 0.65, 0.65, 0.60, 0.75],
                     bold_rows=[0, 1, 2, 5], highlight_rows=[5], font_size=7.6,
                     title="Table 9 — Blended 12-Month Target Price Reconciliation ($103.45 -> Rounded $103.00, Hold)",
                     source="CL_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Precedent M&A assigned 0% weight (takeover unlikely at $86.3B EV).",
                     right_align_from=2)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Valuation Football Field Summary vs. Current Price ($99.76) & 12M Target ($103.00)",
              "CL Financial Model Valuation Summary tab; Yahoo Finance (2026-11-27)")

    # =========================================================================
    # APPENDICES (A: EXTENDED TABLES, B: DATA SOURCES WITH HYPERLINKS, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED MODEL SENSITIVITIES & IMPLIED MULTIPLES", level=1)

    # Full 5x5 DCF Sensitivity Matrix extracted from DCF!B65:G70
    s_hdrs = ["WACC \\ Terminal g"] + [f"g = {ws_dcf.cell(65, c).value*100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(66, 71):
        lbl = f"WACC {ws_dcf.cell(r, 2).value*100:.2f}%" + (" (Base)" if r == 68 else "")
        vals = [fmt_px(ws_dcf.cell(r, c).value) for c in range(3, 8)]
        s_rows.append([lbl] + vals)
    add_styled_table(doc, s_hdrs, s_rows, col_widths=[1.85] + [1.05]*5,
                     bold_rows=[2], highlight_rows=[2], font_size=8.2,
                     title="Table A1 — Live 5×5 Perpetuity DCF Sensitivity Matrix ($ per Share)",
                     source="CL_Financial_Model_2026-11-30.xlsx (DCF!B65:G70; Center Cell = $103.18).")

    # Implied Valuation Multiples Table (Current vs Target vs Peer Median)
    im_hdrs = ["Valuation Multiple", "CL Metric", "At Current ($99.76)", "At Target ($103.00)", "Peer Median", "Prem./(Disc.) at Current"]
    im_rows = []
    for r in range(25, 30):
        nm = ws_val.cell(r, 1).value
        met = fmt_px(ws_val.cell(r, 2).value) if "EPS" in nm else f"${fmt_m(ws_val.cell(r, 2).value)}M"
        im_rows.append([
            nm, met,
            fmt_x(ws_val.cell(r, 3).value),
            fmt_x(ws_val.cell(r, 4).value),
            fmt_x(ws_val.cell(r, 5).value),
            f"{ws_val.cell(r, 6).value*100:+.1f}%",
        ])
    add_styled_table(doc, im_hdrs, im_rows, col_widths=[1.95, 1.00, 1.05, 1.05, 0.95, 1.10],
                     bold_rows=[2, 4], font_size=8.0,
                     title="Table A2 — Implied Valuation Multiples at Current Price vs. $103.00 Target Price",
                     source="CL_Financial_Model_2026-11-30.xlsx (Valuation Summary tab).")

    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources = [
        ("Colgate-Palmolive FY2025 Form 10-K (filed 2026-02-23)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000006/cl-20251231.htm"),
        ("Colgate-Palmolive Q3 2026 Form 10-Q (filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000048/cl-20260930.htm"),
        ("Colgate-Palmolive Q3 2026 Earnings Release Form 8-K Exhibit 99 (filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000047/q32026pressreleasetables.htm"),
        ("Colgate-Palmolive Segment Realignment Recast Form 8-K Exhibit 99 (filed 2026-03-17)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000010/segmentrecast.htm"),
        ("Colgate-Palmolive 2026 Definitive Proxy Statement Form DEF 14A (filed 2026-03-25)", "https://www.sec.gov/Archives/edgar/data/21665/000130817926000136/cl015164-def14a.htm"),
        ("Colgate-Palmolive Officer Transition Form 8-K Item 5.02 (filed 2026-04-09)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000015/cl-20260408.htm"),
        ("Colgate-Palmolive Q4 & FY2025 Earnings Release Form 8-K Exhibit 99 (filed 2026-01-30)", "https://www.sec.gov/Archives/edgar/data/21665/000002166526000003/a4q2025pressreleasetables.htm"),
        ("Colgate-Palmolive FY2023 Form 10-K (historical FY21-FY22; filed 2024-02-15)", "https://www.sec.gov/Archives/edgar/data/21665/000002166524000003/cl-20231231.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0000021665)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000021665.json"),
        ("Colgate-Palmolive Corporate Leadership & Investor Relations", "https://www.colgatepalmolive.com/en-us/who-we-are/our-leadership-team"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(f"• {label}: ")
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        r.bold = True
        r.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    add_body_para(
        doc,
        "Market Data & Peer Benchmarking: Yahoo Finance historical daily closing prices, 10-Year US Treasury yield (^TNX = 4.936%), FX spot rates (EUR/USD = 1.0927; USD/INR = 92.37), and comparable company financials/consensus estimates for CL, PG, UL, CHD, CLX, EL, GIS, FRPT, and KMB as of market close November 27, 2026. Colgate-Palmolive (India) Ltd. (NSE: COLPAL) shareholding and market capitalization as of November 27, 2026.",
        size=8.6
    )

    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security. Any investment decision requires independent verification and consultation with qualified financial professionals.",
        "**Data Sources, Assumptions & Non-GAAP Reconciliation Notice:** Historical financial figures are extracted from primary SEC EDGAR filings cited herein. All forward estimates (FY2026E–FY2030E), scenario parameters, WACC inputs, and peer adjustments represent illustrative analyst assumptions ([ASSUMPTION]) subject to human review. GAAP and Non-GAAP Base Business figures are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Methodology:** Standardized 12-month expected price return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for dtxt in disclosures:
        add_bullet(doc, dtxt, symbol="■ ", size=8.6, space_after=3.5)

    sign_hdrs = ["Review Role", "Assigned Reviewer", "Status", "Date"]
    sign_rows = [
        ["Primary Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING REVIEW", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "PENDING SIGN-OFF", "—"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, col_widths=[2.10, 2.30, 1.50, 1.20],
                     bold_rows=[0], font_size=8.2, right_align_from=4)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({fig_counter} embedded figures).")


if __name__ == "__main__":
    build_report()
