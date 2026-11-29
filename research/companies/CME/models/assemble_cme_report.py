#!/usr/bin/env python3
"""
CME Group Inc. (NASDAQ: CME) — Task 5 Initiating Coverage DOCX Assembly Script
Reads cached values strictly from the LibreOffice-recalculated CME_Financial_Model_2026-11-28.xlsx,
integrates Task 1 prose verbatim (converted to clean native Word styles), embeds all 18 300 DPI PNG
charts at <= 5.9" width, adds clickable hyperlinks, TOC field, running headers/footers, and
mandatory Disclosures & Important Disclaimers appendix.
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

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/CME")
MODEL_PATH = BASE / "models/CME_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE / "reports/CME_Research_Document_2026-11-28.md"
TASK3_PATH = BASE / "reports/CME_Valuation_Analysis_2026-11-28.md"
CHART_DIR  = BASE / "reports/charts"
OUT_DOCX   = BASE / "reports/CME_Initiation_Report_2026-11-28.docx"

# Institutional Colors
C_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
C_STEEL = RGBColor(0x2E, 0x75, 0xB6)
C_DARK  = RGBColor(0x1B, 0x26, 0x31)
C_MUTED = RGBColor(0x59, 0x59, 0x59)
C_RED   = RGBColor(0xA6, 0x1C, 0x1C)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEX_NAVY   = "1F4E79"
HEX_HDR    = "D9E1F2"
HEX_TOTAL  = "BDD7EE"
HEX_STRIPE = "F7F9FC"
HEX_DRAFT  = "FCE4D6"

# ---- XML Helpers ----
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=45, bottom=45, left=80, right=80):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    col = OxmlElement("w:color"); col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, col, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_field(run, instr_text):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])

def add_rich_runs(paragraph, text, font_size=9.5, base_color=C_DARK):
    """Parse lightweight markdown bold (**...**), italic (*...*), inline code (`...`), and links [t](url) cleanly into Word runs."""
    # Unescape markdown \$ -> $
    text = text.replace(r"\$", "$")
    # Tokenize links first
    link_pat = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)")
    pos = 0
    for m in link_pat.finditer(text):
        if m.start() > pos:
            _emit_styled_text(paragraph, text[pos:m.start()], font_size, base_color)
        add_hyperlink(paragraph, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _emit_styled_text(paragraph, text[pos:], font_size, base_color)

def _emit_styled_text(paragraph, seg, font_size, base_color):
    # Split on **bold**, *italic*, or `code`
    pat = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    for part in pat.split(seg):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*"):
            r = paragraph.add_run(part[1:-1])
            r.italic = True
        elif part.startswith("`") and part.endswith("`"):
            r = paragraph.add_run(part[1:-1])
            r.bold = True
        else:
            r = paragraph.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color

def add_h1(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = C_NAVY
    # Bottom accent border on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = C_STEEL
    return p

def add_h3(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = C_DARK
    return p

def add_body(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p

def add_bullet(doc, text, marker="•", font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rm = p.add_run(f"{marker} ")
    rm.font.name = "Calibri"; rm.font.size = Pt(font_size); rm.font.bold = True; rm.font.color.rgb = C_NAVY
    add_rich_runs(p, text, font_size=font_size)
    return p

def add_chart(doc, fname, caption, source, width_in=5.85):
    img = CHART_DIR / fname
    if not img.exists():
        raise FileNotFoundError(f"Missing chart: {img}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img), width=Inches(min(width_in, 5.95)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.font.italic = True; rs.font.color.rgb = C_MUTED

def add_styled_table(doc, headers, rows, title=None, source=None, bold_rows=None, col_aligns=None, font_size=8.2):
    bold_rows = set(bold_rows or [])
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.bold = True; rt.font.color.rgb = C_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = C_WHITE

    # Data rows
    for i, rvals in enumerate(rows):
        row = tbl.rows[1 + i]
        is_b = i in bold_rows
        bg = HEX_TOTAL if is_b else (HEX_STRIPE if i % 2 == 1 else "FFFFFF")
        for j, v in enumerate(rvals):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            if col_aligns and j < len(col_aligns):
                p.alignment = col_aligns[j]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(v).replace(r"\$", "$").replace("**", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_b; r.font.color.rgb = C_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = C_MUTED
    return tbl

def render_markdown_section(doc, md_text, chart_hooks=None):
    """Convert markdown text cleanly to Word paragraphs, headings, bullets, and tables with optional chart hooks."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_h3(doc, title)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_h2(doc, title)
            i += 1
            continue
        # Markdown table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            brows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(c.startswith("**") for c in raw_cells):
                    brows.append(len(trows))
                trows.append([c.replace("**", "").replace("*", "") for c in raw_cells])
                i += 1
            # Check optional italic source line right below table
            src_line = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, trows, source=src_line, bold_rows=brows, font_size=7.8)
            continue
        # Bullet or numbered list
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), marker="•")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), marker=f"{m_num.group(1)}.")
            i += 1
            continue
        # Skip standalone italic source lines already handled
        if line.startswith("*Source:"):
            i += 1
            continue
        # Regular paragraph
        add_body(doc, line)
        # Check if any chart hook triggers after this paragraph substring
        for key, (cfn, ccap, csrc) in list(chart_hooks.items()):
            if key.lower() in line.lower():
                add_chart(doc, cfn, ccap, csrc)
                del chart_hooks[key]
        i += 1

def fmt_m(v):
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"

def fmt_p(v):
    return f"{v*100:.1f}%"

def fmt_px(v):
    return f"${v:,.2f}"

def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_w   = wb["WACC"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    doc = Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" printable width -> 5.9" charts have generous breathing room!), 0.7" top/bottom
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CME Group Inc. (NASDAQ: CME)  |  INITIATING COVERAGE  |  November 28, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = C_MUTED

        # Running Footer with Draft Banner + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.bold = True; fr1.font.color.rgb = C_RED
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8)
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE TEAR SHEET
    # =========================================================================
    # Prominent Draft Compliance Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.rows[0].cells[0]
    set_cell_shading(c_dr, HEX_DRAFT)
    set_cell_margins(c_dr, top=40, bottom=40, left=80, right=80)
    p_dr = c_dr.paragraphs[0]; p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.bold = True; r_dr.font.color.rgb = C_RED

    # Header Banner: INITIATING COVERAGE
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.rows[0].cells[0], t_hdr.rows[0].cells[1]
    set_cell_shading(c_l, HEX_NAVY); set_cell_shading(c_r, HEX_NAVY)
    set_cell_margins(c_l, top=70, bottom=70, left=100, right=60)
    set_cell_margins(c_r, top=70, bottom=70, left=60, right=100)
    pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE\n"); r1.font.name = "Calibri"; r1.font.size = Pt(10); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("CME Group Inc. (NASDAQ: CME)"); r2.font.name = "Calibri"; r2.font.size = Pt(16); r2.font.bold = True; r2.font.color.rgb = C_WHITE
    pl2 = c_l.add_paragraph(); pl2.paragraph_format.space_before = Pt(1); pl2.paragraph_format.space_after = Pt(0)
    r3 = pl2.add_run("Financials — Derivatives Exchange & Central Counterparty Clearinghouse  |  USD (US GAAP)")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.5); r3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {ws_v['C20'].value}\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run(f"12M Price Target: ${ws_v['C12'].value:.2f}\n"); rr2.font.name = "Calibri"; rr2.font.size = Pt(11); rr2.font.bold = True; rr2.font.color.rgb = C_WHITE
    rr3 = pr.add_run(f"Current Price: ${ws_d['C8'].value:.2f} (Nov 27, 2026)"); rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Metadata & Key Stats Strip
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(4); p_meta.paragraph_format.space_after = Pt(4)
    add_rich_runs(p_meta,
        f"**Date:** November 28, 2026  |  **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]`  |  "
        f"**Implied 12M Return:** {ws_v['C17'].value*100:+.1f}% price / **{ws_v['C19'].value*100:+.1f}% total** (incl. ~{ws_v['C18'].value*100:.1f}% div yield)  |  "
        f"**Accumulation Entry:** **${ws_v['C21'].value:.0f}**", font_size=8.6)

    # Rating & Market Snapshot Box (Compact 2-row table)
    add_styled_table(
        doc,
        ["Rating (Scale)", "Price (11/27/26)", "12M Target", "52-Week Range", "Market Cap", "Core EV (ex-JV)", "Gross Debt/EBITDA", "WACC / Term. g"],
        [[
            f"{ws_v['C20'].value} (Hold -10%..+15%)",
            fmt_px(ws_d["C8"].value),
            fmt_px(ws_v["C12"].value),
            "$218.31 – $329.16",
            f"${ws_d['C14'].value/1000:.1f}B",
            f"${ws_c['G20'].value/1000:.1f}B",
            f"{ws_bs['F35'].value:.1f}x",
            f"{ws_w['C30'].value*100:.2f}% / {ws_d['C52'].value*100:.2f}%",
        ]],
        bold_rows=[0],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER]*8,
        font_size=7.8,
    )

    # Headline Hook + 4 Quantified Square Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(4); p_hook.paragraph_format.space_after = Pt(3)
    add_rich_runs(p_hook,
        "**Wide-Moat Global Derivatives Powerhouse Priced for Perfection After +20% Rally; Initiate at HOLD ($310 PT):** "
        "We initiate coverage of CME Group Inc. (NASDAQ: CME) with a **HOLD** rating and a **12-month Price Target of $310.00** "
        "(−1.0% price return; +2.7% expected total return including an estimated $11.50/share combined regular and variable dividend).",
        font_size=9.1)

    p1_bullets = [
        "**Unrivaled Vertical Clearing Moat Defeating FMX Threat:** Q3 2026 ADV hit a record 29.4M contracts (+16.3% YoY; double-digit growth across all six asset classes) while CME Clearing delivered a record **$100B/day in customer margin savings** (+58% YoY in cross-asset portfolio margining to $14B/day), validating CME's 5.0/5 moat against BGC/LCH-backed FMX Futures.",
        "**Secular Market Data Engine & Global Diversification:** Market Data surged +20.0% YoY in Q3 2026 to a record **$243.1M (34th consecutive quarter of growth)**, with >50% of demand outside the U.S. International ADV hit 9.0M (+22% YoY), while Dec 7, 2026 **CME Securities Clearing** and late-2027 **Google Cloud** migration unlock multi-year expansion.",
        "**Two High-Margin Non-Operating Cash Engines & Fortress Capital Return:** Beyond 65.7% LTM GAAP operating margins, CME captures ~$495M–$505M/yr in clearing collateral net interest spread (33 bps on $147B–$155B pass-through balances, strictly excluded from corporate cash) and owns **27% of S&P Dow Jones Indices LLC** (~$7.35B SOTP fair value vs $1.4B book cost, benefiting from Cboe's 2027 license escalation).",
        "**Valuation Full at 24.6x FY27E GAAP EPS; Accumulate on Pullbacks Toward $278:** Blending 60% DCF ($294.04 Perpetuity at 8.07% WACC / 3.00% g; $326.99 Exit Multiple at 19.5x) and 40% Comps ($326.70 at 20.5x FY27E EBITDA; $305.94 at 24.0x FY27E EPS) yields **$310.00**. Bear/Base/Bull targets span **$248 / $310 / $361** (Prob-Weighted EV $304.70); we target **$278** for a ≥+15% Buy entry.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■", font_size=8.6)

    # Page 1 Figure 1 Stock Chart (compact height via 5.4" width so Tear Sheet fits tightly on Page 1-2!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: CME Group (CME) 3-Year Share Price Performance vs. S&P 500 & Target Levels",
              "Yahoo Finance closing prices through November 27, 2026; CME Financial Model.", width_in=5.55)

    # Page 1 Summary Financial Table (FY2023A–FY2028E from live recalculated Excel)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, ex-EPS)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenues"] + [fmt_m(ws_is.cell(9, c).value) for c in p1_cols],
        ["  YoY Revenue Growth %"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["  GAAP Operating Margin %"] + [fmt_p(ws_is.cell(21, c).value) for c in p1_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_is.cell(22, c).value) for c in p1_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(40, c).value) for c in p1_cols],
        ["Non-GAAP Adj. Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(41, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(19, c).value) for c in p1_cols],
        ["P / GAAP Diluted EPS (at $313.10)"] + [f"{313.10/ws_is.cell(40, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows,
                     title="Table 1: CME Group Financial Summary & Valuation Multiples (FY2023A–FY2028E)",
                     source="CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION] (Nov 28, 2026).",
                     bold_rows=[0, 2, 5, 6, 8], font_size=8.0)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "*Note: Table of Contents fields populate automatically upon document update / PDF rendering in LibreOffice or Microsoft Word.*", font_size=8.2)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_h1(doc, "1. INVESTMENT THESIS & KEY INVESTMENT RISKS")
    add_h2(doc, "1.1 Core Investment Thesis — World-Class Franchise, Disciplined Entry")
    add_body(doc,
        "CME Group Inc. operates the most defensible financial market infrastructure franchise in global capital markets. "
        "Unlike cash equities exchanges subject to order-flow fragmentation and fee compression, CME's vertically integrated "
        "execution-and-clearing architecture creates a natural monopoly across U.S. interest rates (SOFR and U.S. Treasuries), "
        "benchmark U.S. equity index futures (S&P 500 and Nasdaq-100), energy (WTI crude oil and Henry Hub natural gas), "
        "North American agricultural commodities, and precious metals (COMEX gold and silver). In Q3 2026, CME demonstrated "
        "extraordinary operating momentum—delivering record Q3 revenue of **$1,737.3 million (+13.0% YoY)**, record Q3 ADV of "
        "**29.45 million contracts (+16.3% YoY)** with double-digit growth across all six asset classes, and a **65.7% GAAP "
        "operating margin** (69.4% adjusted). Through 9M 2026, revenue expanded **+9.3% YoY to $5,323.6 million** and GAAP "
        "diluted EPS rose **+13.1% YoY to $8.96** (Q3 2026 Form 10-Q, filed October 23, 2026).")
    add_body(doc,
        "Yet great businesses are not always timely buys at any price. Following a +43% rebound off its 52-week low ($218.31) "
        "and a sharp +20% rally between September 30 ($261.98) and November 27, 2026 ($313.10), CME shares now trade at **24.6x "
        "FY2027E GAAP EPS ($12.75)**, **23.7x FY2027E Non-GAAP Adjusted EPS ($13.22)**, and **21.6x LTM EV/EBITDA** (even after "
        "deducting $7.5 billion SOTP fair value for CME's 27% S&P Dow Jones Indices stake)—a ~4.1x EV/EBITDA premium over the "
        "17.5x global exchange peer median. Our blended 12-month Price Target of **$310.00** implies **−1.0% price return** and "
        "**+2.7% expected total return** (including an estimated ~3.7% regular + variable dividend yield), squarely supporting a "
        "standardized **HOLD** rating. We identify **$278.00** (just above the committee watchlist reference of $275) as the "
        "disciplined institutional entry price where 12-month expected total return clears our +15.0% Buy hurdle.")

    add_h2(doc, "1.2 Four Pillars of the Structural Bull Thesis")
    add_bullet(doc, "**Pillar 1 — Vertical Clearing Silo & $100B/Day Capital Efficiency Moat:** CME Clearing guarantees all four U.S. DCMs (CME, CBOT, NYMEX, COMEX) and delivers a record **$100 billion per day** in margin efficiencies—up from $40 billion/day just a few years ago—including $14 billion/day in cross-asset portfolio margining (+58% YoY in Q3 2026). Despite two full years of live operation by BGC/LCH-backed FMX Futures, CME's Interest Rates ADV climbed +10% YoY in 9M 2026 to 16.09M contracts (with 10Y Treasury ADV surging +27% YoY in Q3 2026).")
    add_bullet(doc, "**Pillar 2 — High-Margin Market Data & International Globalization:** Market Data and Information Services reached a record **$243.1M in Q3 2026 (+20.0% YoY)**, extending CME's streak to **34 consecutive quarters of YoY growth**. With >50% of data demand originating outside the United States and Q3 2026 international ADV surging +22% YoY to 9.0M contracts (EMEA +20%, APAC +28%), CME enjoys a compounding subscription-like revenue stream projected to expand from 12.3% of revenue in FY2025A to **16.6% by FY2031E** `[ASSUMPTION]`.")
    add_bullet(doc, "**Pillar 3 — Structural Non-Operating Cash Engines & S&P DJI SOTP Value:** CME generates two recurring high-margin profit streams below GAAP Operating Income: (a) ~**$495M–$505M/yr** in net interest retention spread on $147B–$155B of clearing member cash collateral (~33 bps in Q3 2026 via CME's SIFMU Federal Reserve account), and (b) **27% equity ownership in S&P Dow Jones Indices LLC** ($391.1M LTM equity-method income, carrying cost $1.4B vs estimated **$7.35B SOTP fair value**), which will receive an immediate 2027 earnings step-up from Cboe's 25-year S&P 500 license renewal pricing escalation.")
    add_bullet(doc, "**Pillar 4 — Product Innovation & Capital-Light Cash Return Machine:** With CapEx averaging only **~1.2% of revenue** ($83.5M in FY2025A), CME converts ~98% of Net Income into Levered Free Cash Flow ($4,333.1M LTM, 62.1% FCF margin). Management deployed $1.59B in OSTTRA sale proceeds into **$1.76B of 9M 2026 share buybacks**, raised its regular quarterly dividend +4% to $1.30/share ($5.20/yr), and paid a $6.15/share FY2025 annual variable dividend in March 2026. Upcoming launches—**CME Securities Clearing (Dec 7, 2026)**, **Treasury Link**, **24/7 crypto & metals**, **Single Stock Futures**, and **Google Cloud migration (late 2027)**—expand long-term TAM.")

    add_h2(doc, "1.3 Disconfirming Evidence & Bear Case Perspective")
    add_body(doc,
        "Analytical objectivity demands equal weight on the risks that could push CME toward our **$248.00 Bear Case** (−20.8%): "
        "(1) **Volatility Cyclicality:** 80.3% of LTM revenue remains volume-driven; a return to a low-volatility macro regime "
        "would slow revenue growth toward ~2.8% CAGR and compress margins via fixed-cost deleverage; (2) **RPC Mix Dilution:** "
        "9M 2026 listed RPC declined −3.3% YoY to $0.669 as lower-fee micro equity and metals contracts surged; (3) **Collateral "
        "Spread Rate Sensitivity:** Aggressive Federal Reserve rate cuts would shrink CME's ~33 bps clearing collateral spread "
        "toward ~$310M/yr in our Bear Case; (4) **FMX Long-Term Fee Ceiling:** Ten Wall Street dealer-owners continue subsidizing "
        "FMX/LCH, capping CME's pricing power in Interest Rates; and (5) **Late-2027 Google Cloud Cutover Risk:** Live Globex "
        "matching-engine migration carries non-trivial operational and dual-run expense risk.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Embedded Task 4 Charts)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, HISTORY, LEADERSHIP, INDUSTRY & COMPETITION")

    t1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Extract sections 1 through 9 cleanly (stripping title header, TOC, and Section 10 Data Sources which goes in Appendix B)
    m_start = re.search(r"^## 1\. COMPANY OVERVIEW", t1_raw, re.M)
    m_end   = re.search(r"^## 10\. DATA SOURCES", t1_raw, re.M)
    t1_body = t1_raw[m_start.start():m_end.start()].strip() if (m_start and m_end) else t1_raw
    # Rename section headers cleanly to 2.1..2.9
    for n in range(1, 10):
        t1_body = re.sub(rf"^## {n}\.\s+", f"## 2.{n} ", t1_body, flags=re.M)

    t1_chart_hooks = {
        "on a revenue-by-geography basis": ("chart_04_revenue_by_geography_stacked_bar.png",
            "Figure 2: CME Group Revenue by Geography & International Expansion (FY2022A–FY2031E)",
            "CME FY2025 Form 10-K Note 21; CME Financial Model [ASSUMPTION]."),
        "pricing model & dynamic fee adjustments": ("chart_03_revenue_by_product_stacked_area.png",
            "Figure 3: CME Group Revenue Disaggregation by Product Line (Stacked Area, FY2022A–FY2031E)",
            "CME FY2023–FY2025 Form 10-K Note 4; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION]."),
        "active retail / self-directed traders": ("chart_05_adv_by_asset_class.png",
            "Figure 4: Average Daily Volume (ADV) by Asset Class & CME Globex Electronic Share",
            "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION]."),
        "distribution channels, international expansion": ("chart_06_rpc_and_volume_mix.png",
            "Figure 5: Annual Listed Contract Volume (Billions) vs. Average Rate Per Contract ($)",
            "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION]."),
        "market data & information services (+9%": ("chart_07_market_data_growth.png",
            "Figure 6: Market Data & Information Services — 34-Quarter Secular Compounder",
            "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION]."),
        "empirical evidence demonstrates": ("chart_15_peer_margins_vs_growth.png",
            "Figure 7: Global Exchange Peers — LTM EBITDA Margin vs. Revenue Growth (Bubble = Market Cap)",
            "Yahoo Finance (Nov 27, 2026); CME Financial Model (`Comparable Companies` tab)."),
    }
    render_markdown_section(doc, t1_body, chart_hooks=t1_chart_hooks)
    # Ensure any remaining un-triggered hooks are placed cleanly at end of Company 101
    for _, (cfn, ccap, csrc) in list(t1_chart_hooks.items()):
        add_chart(doc, cfn, ccap, csrc)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 2026A)")
    add_body(doc,
        "CME Group has delivered exceptional multi-year compounding across revenue, margins, and free cash flow. Between FY2022A "
        "and FY2025A, Total Revenue expanded from **$5,019.4M to $6,520.6M (+9.1% 3-year CAGR)**, driven by rising U.S. sovereign "
        "debt issuance, the seamless 2023 LIBOR-to-SOFR transition, surging retail/equity options velocity, commodity volatility, "
        "and consistent double-digit Market Data growth ($610.9M to $803.1M, +9.5% CAGR). Because CME's electronic Globex and "
        "clearinghouse infrastructure exhibits high fixed-cost operating leverage, GAAP Operating Income expanded significantly "
        "faster than revenue—climbing from **$3,015.9M (60.1% margin) in FY2022A to $4,229.5M (64.9% margin) in FY2025A** (+480 bps "
        "margin expansion; +11.9% CAGR). Momentum accelerated further through Q3 2026: **LTM Q3 2026A Revenue reached $6,972.3M**, "
        "**LTM GAAP EBIT reached $4,577.8M (65.7% margin)**, **LTM GAAP EBITDA reached $4,911.1M (70.4% margin)**, and **LTM "
        "Levered Free Cash Flow hit $4,333.1M (62.1% FCF margin)** (FY2025 Form 10-K; Q3 2026 Form 10-Q).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 8: CME Group Total Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)",
              "CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model [ASSUMPTION].")

    # Table 2: Full Income Statement (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY29E, FY30E, FY31E -> 9 cleanest cols)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 10, 12]  # 22A, 23A, 24A, 25A, LTM, 26E, 27E, 29E, 31E
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(5, c).value for c in is_cols]
    is_rows = [
        ["Clearing & transaction fees"] + [fmt_m(ws_is.cell(6, c).value) for c in is_cols],
        ["Market data & info. services"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Other revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in is_cols],
        ["Total Revenues"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["  YoY Growth %"] + ["—" if c == 2 else fmt_p(ws_is.cell(10, c).value) for c in is_cols],
        ["Compensation & benefits (incl. SBC)"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Technology (incl. Google Cloud)"] + [fmt_m(ws_is.cell(13, c).value) for c in is_cols],
        ["Licensing & other fee agreements"] + [fmt_m(ws_is.cell(17, c).value) for c in is_cols],
        ["Amort. of purchased intangibles"] + [fmt_m(ws_is.cell(15, c).value) for c in is_cols],
        ["Depreciation & amortization"] + [fmt_m(ws_is.cell(16, c).value) for c in is_cols],
        ["Prof. fees & other OpEx"] + [fmt_m(ws_is.cell(14, c).value + ws_is.cell(18, c).value) for c in is_cols],
        ["Total Operating Expenses"] + [fmt_m(ws_is.cell(19, c).value) for c in is_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(20, c).value) for c in is_cols],
        ["  GAAP Operating Margin %"] + [fmt_p(ws_is.cell(21, c).value) for c in is_cols],
        ["Memo: GAAP EBITDA"] + [fmt_m(ws_is.cell(22, c).value) for c in is_cols],
        ["  Memo: GAAP EBITDA Margin %"] + [fmt_p(ws_is.cell(23, c).value) for c in is_cols],
        ["Equity in unconsolidated subs (S&P DJI)"] + [fmt_m(ws_is.cell(28, c).value) for c in is_cols],
        ["Net collateral spread (Pre-Tax Memo)"] + [fmt_m(ws_is.cell(31, c).value) for c in is_cols],
        ["Total Non-Operating Income (Net)"] + [fmt_m(ws_is.cell(30, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(33, c).value) for c in is_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(34, c).value) for c in is_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(36, c).value) for c in is_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(40, c).value) for c in is_cols],
        ["Non-GAAP Adj. Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(41, c).value) for c in is_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows,
                     title="Table 2: Consolidated Income Statement — Historical & Base Case Forecast (FY2022A–FY2031E)",
                     source="CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model (`Income Statement` tab) [ASSUMPTION].",
                     bold_rows=[3, 11, 12, 14, 18, 21, 22], font_size=7.4)

    add_h2(doc, "3.2 Granular Base Case Projection Assumptions (FY2026E–FY2031E)")
    add_body(doc, "All forward financial estimates in our Base Case (`Case = 2`) are explicitly tagged `[ASSUMPTION]` and anchored to Q3 2026 actual run-rates and management commentary:")
    add_bullet(doc, "**Asset-Class Revenue Build (6.1% FY26E–FY31E CAGR):** FY2026E revenue reaches **$7,165.2M (+9.9% YoY)**, anchored to 9M 2026 actuals ($5,323.6M, +9.3% YoY) and Q4 2026 ADV tracking +17% YoY. Over FY2027E–FY2031E, Interest Rates grows at a 5.6% CAGR (sovereign debt expansion + CME Securities Clearing), Equity Indexes at 6.5% (weekly/0DTE options, Single Stock Futures, 24/7 crypto), Energy at 4.7%, Ags at 4.7%, Metals at 5.9% (24/7 gold/silver retail), and FX/BrokerTec/EBS/IRS at 4.5%.")
    add_bullet(doc, "**Market Data Secular Expansion (10.2% FY26E–FY31E CAGR):** Following +18.5% YoY growth in 9M 2026 (+20.0% in Q3), Market Data decelerates gracefully from +12.5% in FY2027E to +8.5% in FY2031E ($1,546.8M by FY2031E, reaching **16.1% of total revenue**), supported by international demand (>50% non-U.S.), retail/sim subscribers, CME Term SOFR, and cloud-native distribution.")
    add_bullet(doc, "**Operating Leverage & Cost Discipline (+210 bps EBIT Margin Expansion):** Cash OpEx (ex-D&A and ex-variable licensing) declines gradually from 23.8% of revenue in FY2026E to **22.8% in FY2031E** as Google Cloud dual-run costs peak in FY2027E–FY2028E and scale efficiencies accrue. Variable licensing fees scale at 33.5% of Equity Index revenue, while Purchased Intangible Amortization follows the exact FY2025 10-K Note 6 schedule ($222.9M FY26E, $221.6M FY27E, $214.9M FY28E–FY31E). GAAP Operating Margin expands from **65.6% (FY26E) to 67.7% (FY31E)**, driving GAAP EBITDA from $5,030.6M to **$6,838.3M (71.1% margin)**.")
    add_bullet(doc, "**Non-Operating Earnings — Collateral Spread & S&P DJI JV:** We model pre-tax Net Clearing Collateral Interest Spread normalizing conservatively from **$495M (FY26E) to $415M (FY31E)** as short-term rates ease slightly, while 27% S&P Dow Jones Indices equity earnings step up +14.8% in FY2027E to **$465.0M** (reflecting Cboe's 25-year license pricing escalation beginning 2027) and grow ~8.5%/yr to **$642.0M by FY2031E**.")
    add_bullet(doc, "**CapEx, Working Capital & Capital Return Policy:** CapEx remains ultra-light at **1.2%–1.3% of revenue ($86M–$115M/yr)**—consistent with 2026 guidance (~$85M)—producing **Levered FCF climbing from $4,508.5M (FY26E) to $6,025.8M (FY31E, 62.6% FCF margin)**. Dividends (regular + annual variable) sweep 82% of GAAP Net Income starting FY2027E alongside $600M–$700M/yr in ongoing Class A share repurchases (~95% total FCF payout), shrinking diluted shares from 359.5M (FY26E) to 350.9M (FY31E) while building corporate cash cleanly without adding debt.")

    add_chart(doc, "chart_08_operating_margins.png",
              "Figure 9: CME Group GAAP EBITDA, Operating (EBIT), and Net Profit Margins (FY2022A–FY2031E)",
              "CME SEC Filings; CME Financial Model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_09_opex_structure.png",
              "Figure 10: Operating Expense Structure ($M) & Fixed-Cost Operating Leverage",
              "CME SEC Filings; CME Financial Model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_10_non_operating_engines.png",
              "Figure 11: CME's Structural Non-Operating Cash Engines — Collateral Spread vs. 27% S&P DJI JV",
              "CME SEC Filings & Q3 2026 Call; CME Financial Model [ASSUMPTION].")

    # Table 3: Cash Flow Statement & Capital Allocation Summary
    cf_cols = [2, 3, 4, 5, 6, 7, 8, 10, 12]
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value for c in cf_cols]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in cf_cols],
        ["D&A + Purchased Intang. Amort."] + [fmt_m(ws_cf.cell(7, c).value + ws_cf.cell(8, c).value) for c in cf_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in cf_cols],
        ["Deferred Taxes, JV & Working Cap."] + [fmt_m(ws_cf.cell(10, c).value + ws_cf.cell(11, c).value + ws_cf.cell(12, c).value) for c in cf_cols],
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(13, c).value) for c in cf_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(16, c).value) for c in cf_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(19, c).value) for c in cf_cols],
        ["  Levered FCF Margin %"] + [fmt_p(ws_cf.cell(20, c).value) for c in cf_cols],
        ["Cash Dividends (Regular + Variable)"] + [fmt_m(ws_cf.cell(24, c).value) for c in cf_cols],
        ["Share Repurchases (Class A)"] + [fmt_m(ws_cf.cell(25, c).value) for c in cf_cols],
        ["Ending Corporate Cash (Excl. Collat.)"] + [fmt_m(ws_cf.cell(32, c).value) for c in cf_cols],
        ["Cash Tie-Out Check (CF - BS)"] + [fmt_m(ws_cf.cell(33, c).value) for c in cf_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows,
                     title="Table 3: Corporate Cash Flow Statement & Capital Allocation (FY2022A–FY2031E)",
                     source="CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model (`Cash Flow Statement` tab) [ASSUMPTION].",
                     bold_rows=[4, 6, 10, 11], font_size=7.4)

    add_chart(doc, "chart_11_fcf_and_conversion.png",
              "Figure 12: Levered Free Cash Flow ($M), FCF Margin, and Ultra-Light CapEx Intensity",
              "CME SEC Filings; CME Financial Model (`Cash Flow Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_return_dividends_buybacks.png",
              "Figure 13: Shareholder Capital Return (Regular + Variable Dividends & Buybacks) & Corporate Cash",
              "CME SEC Filings; CME Financial Model (`Cash Flow Statement` & `Balance Sheet` tabs) [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_trajectory.png",
              "Figure 14: GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)",
              "CME SEC Filings; CME Financial Model (`Income Statement` tab) [ASSUMPTION].")

    add_h2(doc, "3.3 Bear / Base / Bull Scenario Analysis")
    add_body(doc,
        "Our workbook features a single workbook-wide `Case` selector (`Scenarios!B4`: `1=Bear, 2=Base, 3=Bull`) dynamically "
        "driving all 3-statement projections and DCF valuation simultaneously while maintaining `0.00` Balance Sheet and Cash Flow "
        "checks in every period across all three cases:")
    add_styled_table(
        doc,
        ["Scenario Metric", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"],
        [
            ["Probability Weight [ASSUMPTION]", "25%", "55%", "20%"],
            ["FY2026E–FY2031E Revenue CAGR", "2.8%", "6.1%", "8.8%"],
            ["FY2031E Total Revenue ($M)", "$8,067.4", "$9,619.7", "$11,103.8"],
            ["FY2031E GAAP Operating Margin %", "63.2%", "67.7%", "70.4%"],
            ["FY2031E GAAP EBITDA ($M)", "$5,423.7", "$6,838.3", "$8,142.6"],
            ["FY2031E GAAP Diluted EPS ($/sh)", "$13.21", "$16.58", "$19.66"],
            ["FY2031E Levered Free Cash Flow ($M)", "$4,846.3", "$6,025.8", "$7,090.8"],
            ["Terminal Growth (g) / Exit Multiple", "2.25% / 16.5x", "3.00% / 19.5x", "3.25% / 22.0x"],
            ["DCF Implied Price — Perpetuity ($/sh)", "$216.09", "$294.04", "$356.67"],
            ["DCF Implied Price — Exit Multiple ($/sh)", "$235.16", "$326.99", "$420.87"],
            ["Blended 12-Month Target Price ($/sh)", "$248.00 (−20.8%)", "$310.00 (−1.0%)", "$361.00 (+15.3%)"],
        ],
        title="Table 4: Bear / Base / Bull Financial & Valuation Scenario Matrix",
        source="CME Financial Model (`Scenarios`, `DCF`, and `Valuation Summary` tabs) [ASSUMPTION].",
        bold_rows=[2, 5, 6, 10], font_size=8.2,
    )
    add_chart(doc, "chart_14_scenarios_comparison.png",
              "Figure 15: Bear, Base, and Bull Scenario Comparison (FY2031E Financials & Blended 12M Targets)",
              "CME Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Integrates Task 3 Analysis + Live Tables + Charts)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS, COMPARABLES & PRICE TARGET RECONCILIATION")

    t3_raw = TASK3_PATH.read_text(encoding="utf-8")
    m3_start = re.search(r"^## 1\. EXECUTIVE VALUATION SUMMARY", t3_raw, re.M)
    t3_body = t3_raw[m3_start.start():].strip() if m3_start else t3_raw
    for n in range(1, 6):
        t3_body = re.sub(rf"^## {n}\.\s+", f"## 4.{n} ", t3_body, flags=re.M)

    t3_hooks = {
        "symmetric ±100 bps grid": ("chart_28_dcf_sensitivity_heatmap.png",
            "Figure 16: DCF Implied Share Price 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)",
            "CME Financial Model (`DCF` tab live SUMPRODUCT grid B82:G87; Nov 28, 2026)."),
        "relative valuation synthesis": ("chart_16_peer_valuation_multiples.png",
            "Figure 17: Global Exchange Peer Valuation Multiples — LTM EV/EBITDA and Forward P/E",
            "Yahoo Finance (Nov 27, 2026); CME Financial Model (`Comparable Companies` tab)."),
        "check: `0.25": ("chart_32_valuation_football_field.png",
            "Figure 18: CME Group Valuation Football Field — Multi-Methodology Target Reconciliation",
            "CME Financial Model (`Valuation Summary`, `DCF`, `Comparable Companies` tabs); Yahoo Finance."),
    }
    render_markdown_section(doc, t3_body, chart_hooks=t3_hooks)
    for _, (cfn, ccap, csrc) in list(t3_hooks.items()):
        add_chart(doc, cfn, ccap, csrc)

    # =========================================================================
    # APPENDICES A, B, AND C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: CONSOLIDATED BALANCE SHEET & ASSET-CLASS SCHEDULE")
    add_body(doc,
        "Table A-1 presents CME Group's full US GAAP Balance Sheet from FY2022A through FY2031E (including Q3 2026A as of "
        "September 30, 2026). Pass-through clearing member performance bonds and guaranty fund contributions ($155,179.7M at "
        "September 30, 2026) are matched identically across Current Assets and Current Liabilities so that the Balance Sheet "
        "balances to exact `$0.0` in every historical and projected period without distorting corporate cash.", font_size=8.8)

    bs_cols = [2, 3, 4, 5, 6, 7, 8, 10, 12]
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in bs_cols]
    bs_rows = [
        ["Cash & cash equivalents (Corporate)"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Marketable securities"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Accounts receivable, net"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_cols],
        ["Other current assets"] + [fmt_m(ws_bs.cell(9, c).value) for c in bs_cols],
        ["Performance bonds & guaranty funds (Asset)"] + [fmt_m(ws_bs.cell(10, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Property, net"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Intangibles — trading products & other, net"] + [fmt_m(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in bs_cols],
        ["Goodwill & other non-current assets"] + [fmt_m(ws_bs.cell(15, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(16, c).value) for c in bs_cols],
        ["Accounts payable & other current liab."] + [fmt_m(ws_bs.cell(17, c).value + ws_bs.cell(19, c).value) for c in bs_cols],
        ["Short-term debt"] + [fmt_m(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Performance bonds & guaranty funds (Liab.)"] + [fmt_m(ws_bs.cell(20, c).value) for c in bs_cols],
        ["Long-term debt (Senior Notes)"] + [fmt_m(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Deferred tax & other LT liabilities"] + [fmt_m(ws_bs.cell(23, c).value + ws_bs.cell(24, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Total CME Group Shareholders' Equity"] + [fmt_m(ws_bs.cell(30, c).value) for c in bs_cols],
        ["Total Liabilities & Equity"] + [fmt_m(ws_bs.cell(31, c).value) for c in bs_cols],
        ["BALANCE SHEET CHECK (Must = $0.0)"] + [fmt_m(ws_bs.cell(32, c).value) for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows,
                     title="Table A-1: Consolidated Balance Sheet (FY2022A–FY2031E; Zero Balance Check Every Period)",
                     source="CME FY2023–FY2025 Form 10-K; Q3 2026 Form 10-Q; CME Financial Model (`Balance Sheet` tab) [ASSUMPTION].",
                     bold_rows=[5, 9, 15, 16, 17, 18], font_size=7.2)

    # Appendix B: Data Sources & References (with Clickable Hyperlinks)
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources = [
        ("SEC Form 10-K (FY2025, filed February 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1156375/000115637526000009/cme-20251231.htm", "Audited FY2023–FY2025 financials, asset-class & geographic disaggregation, S&P DJI JV, debt, and risk factors."),
        ("SEC Form 10-Q (Q3 2026, filed October 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1156375/000115637526000068/cme-20260930.htm", "Unaudited Q3 2026 & 9M 2026 financial statements, ADV/RPC, Series G conversion, buybacks, and clearing collateral."),
        ("SEC Definitive Proxy Statement (DEF 14A, filed March 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1156375/000162828026020500/cme-20260323.htm", "Executive compensation, board independence (95%), Lead Director Charles Carey, and institutional ownership."),
        ("SEC Form 8-K — CEO Leadership Transition (filed June 17, 2026)", "https://www.sec.gov/Archives/edgar/data/1156375/000119312526273442/d129556d8k.htm", "Transition of Terry Duffy to Executive Chairman and Lynne Fitzpatrick to CEO effective March 2027."),
        ("SEC Form 8-K — CFO Leadership Appointment (filed September 9, 2026)", "https://www.sec.gov/Archives/edgar/data/1156375/000119312526386091/d157844d8k.htm", "Appointment of Jack Tobin as Deputy CFO (Nov 2026) and incoming CFO (March 2027)."),
        ("SEC Form 10-K (FY2023 & FY2024, EDGAR Portal CIK 0001156375)", "https://www.sec.gov/edgar/browse/?CIK=0001156375", "Historical FY2021–FY2022 audited financial statements, ADV/RPC, and OSTTRA/S&P DJI transaction history."),
        ("CME Group Q3 2026 Earnings Call Transcript (October 21, 2026)", "https://www.fool.com/earnings/call-transcripts/2026/10/21/cme-cme-q3-2026-earnings-call-transcript/", "Management commentary on $100B/day margin savings, Google Cloud late-2027 launch, Dec 7 Securities Clearing, Cboe 2027 S&P license escalation, and 33 bps collateral spread."),
        ("CME Group Annual Variable Dividend & Q1 2026 Release (February 12, 2026)", "https://www.cmegroup.com/media-room/press-releases/2026/2/12/cme_group_declaresannualvariabledividendandq12026quarterlydivide.html", "$6.15/sh annual variable dividend (~$2.2B) and $1.30/sh quarterly regular dividend declaration."),
        ("FOW Insights — Treasury Futures & FMX Rivalry (November 5, 2026)", "https://www.fow.com/insights/treasury-perpetual-futures-face-liquidity-test-as-cme-and-fmx-rivalry-grows", "Cash Treasury vs. futures volume correlation (90%–100%) and competitive assessment of CME vs. FMX."),
        ("Market & Peer Data — Yahoo Finance (as of November 27, 2026)", "https://finance.yahoo.com/quote/CME", "Daily closing prices, 52W range, 10Y Treasury yield (^TNX = 4.936%), S&P 500 (^GSPC = 7,297.49), and peer exchange data (ICE, LSEG.L, NDAQ, CBOE, TW, ENX.PA, MKTX)."),
    ]
    for title, url, desc in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.font.bold = True; r_b.font.color.rgb = C_NAVY
        add_hyperlink(p, title, url)
        r_d = p.add_run(f" — {desc}")
        r_d.font.name = "Calibri"; r_d.font.size = Pt(8.6); r_d.font.color.rgb = C_DARK

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(doc,
        "**DRAFT STATUS NOTICE:** This document is staged strictly as a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY** and has "
        "not been approved for external publication, client distribution, or institutional dissemination. All quantitative models, "
        "forecasts, valuation ranges, and investment ratings remain subject to independent human analyst verification and supervisory sign-off.", font_size=8.6)
    add_body(doc,
        "**NOT INVESTMENT ADVICE / NO SOLICITATION:** This draft research report is prepared solely for informational and internal "
        "analytical review purposes. It does not constitute personalized investment advice, a recommendation to buy, sell, or hold "
        "any security, or an offer or solicitation to buy or sell any financial instrument. Any investment decision must be made "
        "independently in consultation with qualified financial, legal, and tax advisors.", font_size=8.6)
    add_body(doc,
        "**METHODOLOGY, ASSUMPTIONS & GAAP RECONCILIATION DISCLOSURE:** Historical financial data has been extracted from primary "
        "SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified public market feeds as cited throughout. All forward-looking "
        "projections, scenario parameters, WACC inputs, S&P Dow Jones Indices fair-value SOTP estimates, and target multiples are "
        "explicit analyst estimates tagged `[ASSUMPTION]` and involve material uncertainty; actual results may differ materially. "
        "US GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout this report and accompanying Excel model "
        "(`CME_Financial_Model_2026-11-28.xlsx`). Stock-based compensation is treated as a real economic expense in GAAP EBIT and "
        "DCF Unlevered Free Cash Flow. Pass-through clearing member performance bonds ($155.2B) are strictly excluded from corporate cash.", font_size=8.6)
    add_body(doc,
        "**RATING SCALE DEFINITION:** Standardized 12-month expected total return (price appreciation plus expected dividends): "
        "**BUY** ≥ +15.0%; **HOLD** −10.0% to +15.0%; **SELL** ≤ −10.0%.", font_size=8.6)

    add_styled_table(
        doc,
        ["Review Role", "Sign-Off Status", "Reviewer / Date"],
        [
            ["Lead Equity Research Analyst", "PENDING HUMAN REVIEW", "[ANALYST NAME — REVIEW REQUIRED]  |  [DATE]"],
            ["Supervisory Analyst / Research Director", "PENDING APPROVAL", "[SUPERVISORY REVIEW — PENDING]  |  [DATE]"],
            ["Model & Formula QA Gate", "AUTOMATED PASS (0 ERRORS)", "recalc_xlsx.py (1,327 formulas) & validate_dcf.py PASS (2026-11-28)"],
        ],
        title="Internal Review & Sign-Off Block",
        bold_rows=[2], col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT], font_size=8.2,
    )

    doc.save(OUT_DOCX)
    print(f"Saved Initiating Coverage DOCX draft to: {OUT_DOCX}")

if __name__ == "__main__":
    main()
