#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX report for
Advanced Micro Devices, Inc. (NASDAQ: AMD) from Task 1–4 verified deliverables.

Output: research/companies/AMD/reports/AMD_Initiation_Report_2026-11-30.docx
Font: Calibri throughout | All embedded charts <= 6.0 inches wide | Zero raw markdown tokens
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""
from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO = Path("/home/antigravity/edipal/equity-research")
AMD_DIR = REPO / "research/companies/AMD"
MODEL_PATH = AMD_DIR / "models/AMD_Financial_Model_2026-11-30.xlsx"
RES_MD = AMD_DIR / "reports/AMD_Research_Document_2026-11-30.md"
VAL_MD = AMD_DIR / "reports/AMD_Valuation_Analysis_2026-11-30.md"
THESIS_MD = AMD_DIR / "thesis.md"
SNAP_PATH = AMD_DIR / "data/model_snapshot.json"
CHARTS_DIR = AMD_DIR / "reports/charts"
OUT_DOCX = AMD_DIR / "reports/AMD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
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


def add_inline_formatted(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_italic: bool = False) -> None:
    """Parse **bold**, *italic*, `code` cleanly without leaving any raw markdown tokens!"""
    # Clean markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = True; r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.italic = True
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.italic = base_italic


def add_h1(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    # Add thin navy bottom border
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_h2(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted(p, text, base_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "•", size: float = 9.2) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{symbol} ")
    r0.font.name = "Calibri"; r0.font.size = Pt(size); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
    add_inline_formatted(p, text, base_size=size)


def add_chart(doc: Document, fname: str, caption: str, source: str, width: float = 5.95) -> None:
    img_path = CHARTS_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.bold = True; cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.italic = True; sr.font.color.rgb = GREY_RGB


def add_styled_table(doc: Document, title: str, headers: list[str], rows: list[list[str]],
                     source: str, highlight_rows: set[int] | None = None,
                     font_size: float = 8.0, right_align_from: int = 1) -> None:
    tp = doc.add_paragraph()
    tp.paragraph_format.space_before = Pt(6)
    tp.paragraph_format.space_after = Pt(2)
    tp.paragraph_format.keep_with_next = True
    tr = tp.add_run(title)
    tr.font.name = "Calibri"; tr.font.size = Pt(9.5); tr.font.bold = True; tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("`", "").replace("**", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    hl = highlight_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in hl
        bg = MBLUE_HEX if is_hl else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "").replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_hl; r.font.color.rgb = DARK_RGB

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1.5); sp.paragraph_format.space_after = Pt(5.5)
    sr = sp.add_run(f"Source: {str(source).replace('`', '').replace('**', '')}")
    sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.italic = True; sr.font.color.rgb = GREY_RGB


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body under a specific ## N. heading until next ## heading."""
    pat = re.compile(rf"^##\s+{re.escape(heading_prefix)}.*$", re.M)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", md_text[start:], re.M)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, md_block: str, table_title_fallback: str = "Summary Table",
                    table_source: str = "AMD SEC Filings (FY2025 10-K, Q3 2026 10-Q) & yfinance (2026-11-27)") -> None:
    """Convert markdown subsections, paragraphs, bullets, and tables cleanly into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            # Parse pipe table
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if all(re.fullmatch(r"[:\-\s]+", c) for c in cells):
                    continue
                parsed.append(cells)
            if len(parsed) >= 2:
                src = table_source
                # Check if next non-empty line is *Source:...*
                if i < len(lines) and lines[i].strip().startswith("*Source:"):
                    src = lines[i].strip().strip("*").replace("Source:", "").strip()
                    i += 1
                hl = {len(parsed) - 2} if any("Total" in parsed[-1][0] for _ in [0]) else set()
                add_styled_table(doc, table_title_fallback, parsed[0], parsed[1:], src, highlight_rows=hl, font_size=7.6)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), symbol="▪")
            i += 1
            continue
        if ln.startswith("*Source:") or ln.startswith("*\\*"):
            i += 1
            continue
        # Regular paragraph (merge consecutive non-empty plain lines)
        para_parts = [ln]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "* ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_body(doc, " ".join(para_parts))


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_b(v) -> str:
    if v is None:
        return "—"
    v = float(v) / 1000.0
    return f"(${abs(v):,.1f}B)" if v < 0 else f"${v:,.1f}B"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
    res_text = RES_MD.read_text(encoding="utf-8")

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure margins (0.65" left/right -> 7.2" usable width so 6.0" charts & dense tables fit cleanly!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Advanced Micro Devices, Inc. (NASDAQ: AMD) | Initiating Coverage | 2026-11-30")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.italic = True; hr.font.color.rgb = GREY_RGB

        # Running Footer with Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = RED_RGB; fr1.font.bold = True
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = DARK_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = DARK_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = DARK_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER / EXECUTIVE SUMMARY
    # =========================================================================
    # Draft warning banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.bold = True; br.font.color.rgb = WHITE_RGB

    # Masthead Header Table (INITIATING COVERAGE + Company Title + Analyst Placeholder)
    m_tbl = doc.add_table(rows=2, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c00, c01 = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    shade_cell(c00, NAVY_HEX); shade_cell(c01, NAVY_HEX)
    set_cell_margins(c00, top=60, bottom=60, left=90, right=60)
    set_cell_margins(c01, top=60, bottom=60, left=60, right=90)
    p00 = c00.paragraphs[0]; p00.paragraph_format.space_after = Pt(1)
    r = p00.add_run("INITIATING COVERAGE  |  SEMICONDUCTORS & AI INFRASTRUCTURE\n")
    r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p00.add_run("Advanced Micro Devices, Inc. (NASDAQ: AMD)")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.0); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB

    p01 = c01.paragraphs[0]; p01.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p01.paragraph_format.space_after = Pt(0)
    ra = p01.add_run("Report Date: November 30, 2026\nMarket Close: November 27, 2026\nPrepared for: [ANALYST NAME — REVIEW REQUIRED]")
    ra.font.name = "Calibri"; ra.font.size = Pt(8.5); ra.font.color.rgb = WHITE_RGB

    # Row 2: Rating & Headline Valuation Strip
    c10, c11 = m_tbl.rows[1].cells[0], m_tbl.rows[1].cells[1]
    shade_cell(c10, LBLUE_HEX); shade_cell(c11, LBLUE_HEX)
    set_cell_margins(c10, top=55, bottom=55, left=90, right=60)
    set_cell_margins(c11, top=55, bottom=55, left=60, right=90)
    p10 = c10.paragraphs[0]; p10.paragraph_format.space_after = Pt(0)
    r_rt = p10.add_run("RATING: SELL   |   12M TARGET: $329.00   |   RETURN: -22.5%\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(11.5); r_rt.font.bold = True; r_rt.font.color.rgb = RED_RGB
    r_st = p10.add_run("Current Price: $424.54  |  52-Week Range: $188.22 – $658.52  |  Pro Forma Warrant-Adj. Target: $296.89 (-30.1%)")
    r_st.font.name = "Calibri"; r_st.font.size = Pt(8.2); r_st.font.bold = True; r_st.font.color.rgb = DARK_RGB

    p11 = c11.paragraphs[0]; p11.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p11.paragraph_format.space_after = Pt(0)
    r_mk = p11.add_run("Market Cap: $706.9B  |  Enterprise Value: $698.2B\nDiluted Shares: 1,665.1M (ex-320M Warrants)  |  WACC: 14.97% | g: 3.50%")
    r_mk.font.name = "Calibri"; r_mk.font.size = Pt(8.2); r_mk.font.bold = True; r_mk.font.color.rgb = NAVY_RGB

    # Headline Hook Paragraph
    hp = doc.add_paragraph()
    hp.paragraph_format.space_before = Pt(6); hp.paragraph_format.space_after = Pt(4)
    r_hook = hp.add_run("World-Class Helios AI Execution Priced Beyond Perfection; 320M Warrant Overhang Skews Risk/Reward Downside")
    r_hook.font.name = "Calibri"; r_hook.font.size = Pt(11.5); r_hook.font.bold = True; r_hook.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiate at Sell ($329.00 12M Target, -22.5% Downside):** At $424.54/sh ($706.9B Market Cap; $698.2B EV), AMD trades at **62.9x LTM / 23.1x FY27E GAAP EV/EBITDA** and **26.5x FY27E Non-GAAP EPS ($16.03)**—a steep premium to **NVIDIA (14.7x LTM EV/EBITDA, 9.1x Fwd P/E)** and **Broadcom (16.2x Fwd P/E)**. Our blended **50% Perpetuity DCF ($208.36) / 25% Exit Multiple DCF ($521.79) / 25% Trading Comps ($376.95)** methodology implies **$328.86 (rounded $329.00)**.",
        "**Modeling a Historic 5.5x Helios/MI450 Revenue Surge Still Leaves Downside:** Anchored to 9M FY26 actuals ($35.2B) and Q4 FY26 guidance ($17.0B ± 3%, +66% YoY), our Base Case models revenue scaling from **$34.6B (FY25A)** to **$52.2B (FY26E)**, **$91.2B (FY27E)**, and **$189.0B (FY30E, 40.4% 5Y CAGR)** with GAAP EBIT margin expanding **+2,530 bps to 37.1%** (SBC strictly expensed). Even so, a **14.97% gross-cap WACC** (4.94% 10Y Treasury, 2.03 Blume Beta, 5.0% ERP) limits intrinsic Perpetuity DCF value to $208.36/sh.",
        "**Unpriced 320M Customer Warrants (+19.2%) & $8.2B All-Stock World Labs Dilution:** AMD granted **OpenAI (160M, Oct 2025)** and **Meta Platforms (160M, Feb 2026)** 5-year **$0.01-strike warrants** (`$4.5B` unrecognized ASC 606 contra-revenue; `-$1,179M` 9M26 warrant FV charge), plus pending **$8.2B all-stock World Labs (~19.3M shs)** and **$2.9B Taalas** M&A. Under 50%–100% warrant vesting + World Labs (`1,844M–2,004M` pro forma shares), Base fair value drops to **$296.89 – $273.19/sh (-30.1% to -35.6%)**.",
        "**Gross Margin Ceiling (~55%–59%) & Fabless Working Capital Drag:** Rack-scale Helios pass-through and tight HBM/TSMC CoWoS pricing cap Non-GAAP GM near **55%–59%** vs. NVIDIA's **74.9%**, while 9M FY26 AR and Inventory jumped **+$6.44B** (`$11.46B` inventory) alongside CapEx doubling to `$1.85B`—tempering near-term FCF conversion.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.6)

    # Page 1 Figure 1 Stock Price Chart (compact 5.4" width to stay tight on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — AMD 24-Month Indexed Price Performance vs. NVDA, SOXX & S&P 500 (Nov 2024 – Nov 2026)",
              "yfinance daily closes through 2026-11-27 (AMD close $424.54; 52W range $188.22–$658.52).", width=5.4)

    # Page 1 Financial Summary Table (FY23A..FY28E pulled directly from Excel!)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Financial Summary ($M, ex-EPS)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["Net Revenue (US GAAP)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth %"] + ["—"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols[1:]],
        ["GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(12, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(39, c).value) for c in p1_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(28, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS Memo ($/sh)"] + [fmt_eps(ws_is.cell(47, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (CFO-CapEx)"] + [fmt_m(ws_cf.cell(41, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (at $698.2B EV)"] + [fmt_x(float(ws_dcf["C17"].value) / float(ws_is.cell(39, c).value)) for c in p1_cols],
    ]
    add_styled_table(doc, "Table 1 — AMD Consolidated Financial Summary (US GAAP Primary; FY2023A–FY2028E [ASSUMPTION])",
                     p1_hdrs, p1_rows,
                     "AMD FY2025 10-K, Q3 2026 10-Q, AMD_Financial_Model_2026-11-30.xlsx (Base Case; SBC strictly expensed).",
                     highlight_rows={0, 4, 6, 8}, font_size=7.6)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (automatically populated on LibreOffice PDF export). All forward estimates are tagged [ASSUMPTION] and staged as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY.", size=8.2)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Key Investment Risks")
    add_body(doc,
        "We initiate coverage of Advanced Micro Devices, Inc. (**NASDAQ: AMD**) with a **Sell** rating and a **12-Month Target Price of $329.00** (unrounded **$328.86**), representing **-22.5% downside** from the November 27, 2026 closing price of **$424.54** (`$706.9B` Market Cap; `$698.2B` Enterprise Value). Our thesis does not dispute AMD's extraordinary engineering renaissance or its genuine commercial breakthrough in rack-scale AI infrastructure. Rather, our rating reflects strict valuation discipline: at `$424.54/share`, the equity market is already pricing in near-flawless Bull-case AI GPU market share capture (`>$240B` FY30E revenue) while simultaneously overlooking (1) a **14.97% gross-cap WACC** driven by `4.94%` 10-year Treasury yields and AMD's `2.03` Blume-adjusted beta, (2) a **55%–59% structural gross margin ceiling** versus NVIDIA's `74.9%`, (3) heavy fabless working capital absorption, and (4) **up to 320 million near-zero-strike customer warrants** (`OpenAI` and `Meta Platforms`) plus **$8.2 billion in pending all-stock M&A (`World Labs`)** that threaten up to **`+20.4%` cumulative share dilution**."
    )

    add_h2(doc, "1.1 Four Core Pillars of Our Sell Thesis")
    pillars = [
        "**Pillar 1 — Steep Multiple Premium to Superior-Margin AI Leaders:** Even after retreating `-35.5%` from its October 6, 2026 52-week high (`$658.52`), AMD trades at **62.9x LTM GAAP EV/EBITDA**, **23.1x FY2027E GAAP EV/EBITDA**, and **26.5x our FY2027E Non-GAAP EPS (`$16.03`)** (`24.1x` Street consensus `$17.64`). By comparison, market leader **NVIDIA (`NVDA`)**—growing `+103.2%` YoY on a `$361.8B` revenue base with `74.9%` gross margin and `67.2%` EBITDA margin—trades at just **14.7x LTM EV/EBITDA** and **9.1x Forward P/E**, while custom-AI powerhouse **Broadcom (`AVGO`)** (`75.5%` GM, `+85.5%` growth) trades at **16.2x Forward P/E**. Across our 10-peer semiconductor universe, median LTM EV/EBITDA is **20.5x** and median Forward P/E is **16.8x**, implying `$376.95/sh` (`-11.2%`) on FY27E EV/EBITDA and `$269.36/sh` (`-36.6%`) on Forward P/E.",
        "**Pillar 2 — Unpriced 320M Customer Warrant Overhang & ASC 606 Contra-Revenue:** To anchor multi-gigawatt `Helios` rack-scale demand, AMD issued 5-year **`$0.01`-strike warrants** for up to **`160 million` shares to OpenAI (Oct 2025)** and up to **`160 million` shares to Meta Platforms (Feb 2026)** (`Q3 FY2026 Form 10-Q`, Note 14). Excluded from current GAAP diluted shares (`1,665.1M`) until purchase and technical milestones vest, these `320M` warrants represent **`+19.2%` incremental equity dilution** (worth `~$135.8B` at `$424.54/sh`), alongside `$4.5B` of unrecognized grant-date fair value that will be recorded directly as an **ASC 606 revenue reduction** as qualifying shipments occur. Combined with the pending **`$8.2B` all-stock World Labs acquisition (`~19.3M` shares)**, pro forma diluted shares climb to **`1,844.4M` (`+10.8%`)** at 50% warrant vesting and **`2,004.4M` (`+20.4%`)** at 100% vesting—lowering Base fair value to **`$296.89/sh` (`-30.1%`)** and **`$273.19/sh` (`-35.6%`)**, respectively.",
        "**Pillar 3 — Structural Gross Margin Ceiling (55%–59%) & Working Capital Cash Drag:** Unlike NVIDIA's proprietary `NVLink`/`CUDA` software-enhanced pricing (`74.9%` GM), AMD sells merchant GPUs and turnkey `Helios` rack systems where HBM3E/HBM4 memory (Micron LTM GM `80.7%`), TSMC CoWoS packaging, and system BOM pass-through cap Non-GAAP gross margin around `55%–59%` (Q4 `2026` Non-GAAP GM guided down sequentially from `56%` to `55%`). Simultaneously, scaling fabless rack hardware drove **`-$6.44B`** of cash outflow into Accounts Receivable (`+$2.89B`) and Inventories (`+$3.54B`, reaching `$11.46B`) during `9M FY2026`, while CapEx more than doubled to `$1.85B`.",
        "**Pillar 4 — High Cost of Capital Meets Dual-Front Competitive Pressure:** At `4.94%` 10-year Treasury yields (`^TNX`) and a `2.03` Blume-adjusted beta (`2.54` raw 5Y monthly), AMD's **14.97% WACC** heavily discounts back-end-loaded FY2028–FY2030 cash flows (`72.2%` of Perpetuity EV sits in Terminal Value). Meanwhile, AMD remains squeezed between NVIDIA's annual `Blackwell Ultra` → `Rubin` cadence and hyperscaler in-house custom ASICs (`AVGO`/`MRVL`/Google TPU/AWS Trainium), raising risk of hyperscaler AI CapEx digestion beyond `2027`.",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, symbol="■")

    add_h2(doc, "1.2 Balanced View: Disconfirming Evidence & Thesis Invalidation Triggers")
    add_body(doc,
        "Intellectual honesty requires acknowledging strong bullish counter-evidence: AMD delivered **`+96.9%` YoY Data Center growth in `Q3 FY2026` (`$8,546M`, `33.7%` segment margin)** and guided **`Q4 FY2026` consolidated revenue to `$17.0B ± 3%` (`+66%` YoY, `+27%` QoQ)** as Anthropic, Meta, Microsoft, OpenAI, and OCI deploy initial `Helios` (`MI450` + `6th Gen EPYC Venice`) clusters (`Form 8-K`, `2026-11-03`). Furthermore, AMD holds `$15.78B` of cash and short-term investments (`$8.70B` net cash) and `$9.2B` of remaining share repurchase authority. We would reassess our **Sell** rating if: (a) shares pull back into the **`$290–$310`** range, (b) `FY2027E` Non-GAAP gross margin breaks durably above **`60%`** alongside Bull-case `$105B+` revenue without heavy warrant dilution, or (c) U.S. 10-year yields fall below `3.75%` alongside lower realized equity volatility."
    )

    add_h2(doc, "1.3 Summary of 12 Key Investment Risks Across Four Categories")
    render_md_block(doc, parse_md_section(res_text, "9. Risk Assessment"),
                    table_title_fallback="Risk Assessment Summary",
                    table_source="AMD FY2025 Form 10-K Item 1A & Q3 FY2026 Form 10-Q Part II Item 1A.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company 101: Business Model, History, Leadership & Competitive Landscape")

    add_h2(doc, "2.1 Company Overview & Business Model")
    render_md_block(doc, parse_md_section(res_text, "1. Company Overview"),
                    table_title_fallback="Table 2 — Historical Reportable Segment Revenue Breakdown (FY2023A–LTM Q3 FY2026A)",
                    table_source="AMD FY2025 Form 10-K Note 4 & Q3 FY2026 Form 10-Q Note 4.")
    add_chart(doc, "chart_05_quarterly_datacenter_inflection.png",
              "Figure 5 — Quarterly Revenue & Data Center AI Inflection (Q1 FY2025A – Q4 FY2026E Guidance)",
              "AMD Q1–Q3 FY2026 Form 10-Qs, FY2025 10-K, Q3 2026 Earnings Release ($17.0B ± 3% Q4 guidance).")

    add_h2(doc, "2.2 Company History & Strategic Transformation")
    render_md_block(doc, parse_md_section(res_text, "2. Company History"))
    add_chart(doc, "chart_06_corporate_milestones_timeline.png",
              "Figure 6 — AMD Strategic Transformation & AI Infrastructure Milestones (2014–2026)",
              "AMD SEC Filings (FY2025 Form 10-K, Q3 FY2026 Form 10-Q, 2025–2026 Forms 8-K, 2026 DEF 14A).")

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, parse_md_section(res_text, "3. Management Team"))

    add_h2(doc, "2.4 Products & Services Portfolio")
    render_md_block(doc, parse_md_section(res_text, "4. Products"))

    add_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    render_md_block(doc, parse_md_section(res_text, "5. Customers"))

    add_h2(doc, "2.6 Industry Overview: The AI Infrastructure Supercycle")
    render_md_block(doc, parse_md_section(res_text, "6. Industry Overview"))

    add_h2(doc, "2.7 Competitive Landscape & Peer Positioning")
    render_md_block(doc, parse_md_section(res_text, "7. Competitive Landscape"),
                    table_title_fallback="Table 3 — Semiconductor & AI Compute Competitive Peer Matrix (As of 2026-11-27)",
                    table_source="yfinance market data (2026-11-27) & peer primary filings; TSM converted at 32.50 TWD/USD.")
    add_chart(doc, "chart_16_competitive_positioning_matrix.png",
              "Figure 14 — Competitive Positioning Matrix: Gross Margin vs. YoY Revenue Growth (Bubble = Market Cap)",
              "yfinance peer data (2026-11-27) & AMD_Financial_Model_2026-11-30.xlsx.")
    add_chart(doc, "chart_18_peer_margin_benchmarking.png",
              "Figure 15 — Gross Margin & EBITDA Margin Benchmarking vs. 10 Semiconductor Peers",
              "yfinance peer data (2026-11-27) & AMD_Financial_Model_2026-11-30.xlsx.")

    add_h2(doc, "2.8 Market Opportunity (TAM / SAM / SOM)")
    render_md_block(doc, parse_md_section(res_text, "8. Market Opportunity"))
    add_chart(doc, "chart_15_ai_datacenter_tam_som.png",
              "Figure 13 — Data Center AI + Server CPU TAM vs. AMD Implied Market Share (2025A–2030E [ASSUMPTION])",
              "Analyst TAM framework [ASSUMPTION] & AMD_Financial_Model_2026-11-30.xlsx (Base Case).")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios")

    add_h2(doc, "3.1 Historical Financial Performance & FY2026 Inflection")
    add_body(doc,
        "AMD's financial profile underwent a decisive inflection between `FY2023` and `Q3 FY2026`. After navigating a post-pandemic PC/gaming and industrial FPGA trough in `FY2023` (`$22,680M` revenue, `1.8%` GAAP EBIT margin due to `$2,811M` of Xilinx acquisition intangible amortization), revenue rebounded `+13.7%` in `FY2024` (`$25,785M`) and accelerated `+34.3%` in `FY2025` to `$34,639M` (`10.7%` GAAP EBIT margin, `$4,335M` GAAP Net Income, `$2.65` Diluted EPS) despite `$440M` of net MI308 China export control charges (`FY2025 Form 10-K`). Across `9M FY2026`, revenue surged `+44.3%` YoY to `$35,166M` (pushing `LTM Q3 FY2026` revenue to `$45,436M`, GAAP EBIT to `$8,050M` [`17.7%` margin], and GAAP EBITDA to `$11,096M` [`24.4%` margin]). Importantly, GAAP `9M FY2026` Net Income (`$6,108M`) absorbed a **`-$1,179M` non-cash fair value remeasurement loss on OpenAI/Meta customer warrant liabilities** inside Other Expense, partially offset by `$616M` in long-term investment gains and a `-$65M` net tax benefit (`Q3 FY2026 Form 10-Q`)."
    )
    add_chart(doc, "chart_02_revenue_growth_trajectory.png",
              "Figure 2 — Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2030E, Base Case)",
              "AMD FY2025 10-K, Q3 2026 10-Q & AMD_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    # Segment & Geography Revenue Model Table
    FULL_COLS = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    rev_hdrs = ["Segment / Geo ($M)"] + [ws_rev.cell(5, c).value for c in FULL_COLS]
    rev_rows = [
        ["Data Center"] + [fmt_m(ws_rev.cell(6, c).value) for c in FULL_COLS],
        ["  Data Center Mix %"] + [fmt_pct(ws_rev.cell(8, c).value) for c in FULL_COLS],
        ["Client (Ryzen)"] + [fmt_m(ws_rev.cell(9, c).value) for c in FULL_COLS],
        ["Gaming (Semi-Custom/Radeon)"] + [fmt_m(ws_rev.cell(11, c).value) for c in FULL_COLS],
        ["Client and Gaming (Total)"] + [fmt_m(ws_rev.cell(13, c).value) for c in FULL_COLS],
        ["Embedded (Xilinx)"] + [fmt_m(ws_rev.cell(16, c).value) for c in FULL_COLS],
        ["Total Net Revenue"] + [fmt_m(ws_rev.cell(19, c).value) for c in FULL_COLS],
        ["United States"] + [fmt_m(ws_rev.cell(24, c).value) for c in FULL_COLS],
        ["China (incl. HK)"] + [fmt_m(ws_rev.cell(25, c).value) for c in FULL_COLS],
        ["Taiwan"] + [fmt_m(ws_rev.cell(26, c).value) for c in FULL_COLS],
        ["Singapore"] + [fmt_m(ws_rev.cell(27, c).value) for c in FULL_COLS],
        ["Other Regions"] + [fmt_m(ws_rev.cell(28, c).value) for c in FULL_COLS],
        ["Geo-Segment Recon Check"] + [fmt_m(ws_rev.cell(30, c).value) for c in FULL_COLS],
    ]
    add_styled_table(doc, "Table 4 — Integrated Revenue Model by Segment & Geography (FY2023A–FY2030E [ASSUMPTION])",
                     rev_hdrs, rev_rows,
                     "AMD_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Base Case; exact $0 reconciliation check).",
                     highlight_rows={0, 4, 6, 12}, font_size=7.0)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Reportable Segment & Sub-Line (FY2023A–FY2030E, Stacked Area)",
              "AMD FY2025 10-K Note 4, Q3 2026 10-Q & Revenue Model tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Consolidated Revenue by Geographic Region (FY2023A–FY2030E, Stacked Bar)",
              "AMD FY2025 10-K Note 4 Geographic Information & Revenue Model tab (Forward mix [ASSUMPTION]).")

    add_h2(doc, "3.2 Projection Assumptions: Segment Ramp, Margins, Intangibles & SBC Discipline")
    add_body(doc,
        "Our Base Case 5-year forecast (`FY2026E–FY2030E`, all forward drivers `[ASSUMPTION]`) anchors `FY2026E` directly to `9M FY2026` actuals (`$35,166M`) plus management's `Q4 FY2026` guidance midpoint (`$17,000M ± 3%`) for **`$52,166M` (`+50.6%` YoY)**, followed by a multi-year `Helios` (`MI450`/`MI500`) and `6th Gen EPYC Venice` supercycle driving **`$91,170M` (`FY2027E`, `+74.8%`)**, **`$131,804M` (`FY2028E`, `+44.6%`)**, **`$163,604M` (`FY2029E`, `+24.1%`)**, and **`$189,042M` (`FY2030E`, `+15.5%`; `40.4%` 5Y CAGR)**."
    )
    add_bullet(doc, "**Data Center (`$16.6B` FY25A → `$161.5B` FY30E, `85.4%` Mix):** Models `+98.4%` growth in `FY26E` (`$33.0B`, Q4 exit run-rate `~$48B` annualized), `+110.0%` in `FY27E` (`$69.3B`) as initial OpenAI/Meta/Microsoft/OCI `Helios` waves scale, tapering to `+55%` (`FY28E`), `+28%` (`FY29E`), and `+17.5%` (`FY30E`).")
    add_bullet(doc, "**Client & Gaming (`$14.6B` FY25A → `$20.9B` FY30E) & Embedded (`$3.5B` → `$6.6B`):** Client (`Ryzen AI PRO 400`) grows `+12.8%` (`FY26E`) moderating to `+5.0%` (`FY30E`); Gaming bottoms `-23.3%` in `FY26E` before a `FY27E–FY29E` next-gen semi-custom console refresh; Embedded rebounds `+20.6%` (`FY26E`) and `+18.8%` (`FY27E`) backed by `$17B` of `FY25` design wins.")
    add_bullet(doc, "**Gross Margin & Intangible Amortization Wind-Down:** Non-GAAP Gross Margin (ex-intangibles & COGS SBC) starts at `55.6%` (`FY26E`, reflecting Q4 `55%` Helios launch guide) and expands gradually to `59.0%` by `FY30E`—deliberately capped `~1,600 bps` below NVIDIA (`74.9%`) due to merchant GPU pricing and HBM/rack BOM pass-through. Meanwhile, acquisition-related intangible amortization winds down strictly per AMD's `Q3 FY2026` 10-Q XBRL schedule (`$2,156M` FY26E → `$1,457M` FY30E), narrowing the GAAP-to-Non-GAAP Gross Margin spread from `310 bps` (`FY25A`) to just `40 bps` (`FY30E`).")
    add_bullet(doc, "**Strict SBC Expense Treatment & Operating Leverage:** Stock-Based Compensation (`$1,638M` FY25A → `$5,293M` FY30E, `2.8%` of revenue) remains **100% expensed inside GAAP EBIT, GAAP EBITDA, and DCF UFCF (zero SBC add-back)**. R&D scales aggressively in absolute dollars (`$8.1B` FY25A → `$27.6B` FY30E) while leveraging from `23.4%` to `14.6%` of revenue; MG&A leverages from `12.0%` to `6.5%`, lifting GAAP EBIT margin from `10.7%` (`FY25A`) to **`37.1%` (`FY30E`)**.")

    add_chart(doc, "chart_08_segment_operating_margins.png",
              "Figure 7 — Segment Operating Margins vs. Consolidated GAAP EBIT Margin (FY2024A–Q3 FY2026A)",
              "AMD FY2025 Form 10-K Note 4 & Q3 FY2026 Form 10-Q Note 4.")
    add_chart(doc, "chart_10_gross_margin_bridge.png",
              "Figure 8 — GAAP vs. Non-GAAP Gross Margin Convergence & Structural Ceiling vs. NVIDIA",
              "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab) & yfinance NVDA LTM GM.")
    add_chart(doc, "chart_11_ebit_ebitda_margin_expansion.png",
              "Figure 9 — GAAP EBIT, GAAP EBITDA (SBC Expensed) & Non-GAAP Operating Margin Expansion (FY23A–FY30E)",
              "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab; Base Case [ASSUMPTION]).")

    # Full Consolidated Income Statement Table
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(5, c).value for c in FULL_COLS]
    is_rows = [
        ["Net Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in FULL_COLS],
        ["  YoY Growth %"] + ["—"] + [fmt_pct(ws_is.cell(7, c).value) for c in FULL_COLS[1:]],
        ["Total Cost of Sales (GAAP)"] + [fmt_m(ws_is.cell(10, c).value) for c in FULL_COLS],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(11, c).value) for c in FULL_COLS],
        ["  GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(12, c).value) for c in FULL_COLS],
        ["Research & Development"] + [fmt_m(ws_is.cell(13, c).value) for c in FULL_COLS],
        ["Marketing, G&A"] + [fmt_m(ws_is.cell(14, c).value) for c in FULL_COLS],
        ["Intangibles Amort. (OpEx)"] + [fmt_m(ws_is.cell(15, c).value) for c in FULL_COLS],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in FULL_COLS],
        ["  GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(19, c).value) for c in FULL_COLS],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(39, c).value) for c in FULL_COLS],
        ["  GAAP EBITDA Margin %"] + [fmt_pct(ws_is.cell(40, c).value) for c in FULL_COLS],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(28, c).value) for c in FULL_COLS],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(33, c).value) for c in FULL_COLS],
        ["Memo: Stock-Based Comp."] + [fmt_m(ws_is.cell(41, c).value) for c in FULL_COLS],
        ["Memo: Non-GAAP Op. Margin %"] + [fmt_pct(ws_is.cell(46, c).value) for c in FULL_COLS],
        ["Memo: Non-GAAP Diluted EPS"] + [fmt_eps(ws_is.cell(47, c).value) for c in FULL_COLS],
    ]
    add_styled_table(doc, "Table 5 — Consolidated Income Statement (US GAAP Primary + Non-GAAP Memo; FY2023A–FY2030E)",
                     is_hdrs, is_rows,
                     "AMD FY2025 10-K, Q3 2026 10-Q & AMD_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).",
                     highlight_rows={0, 3, 8, 10, 12, 13}, font_size=6.9)

    add_chart(doc, "chart_13_gaap_vs_nongaap_eps_bridge.png",
              "Figure 11 — GAAP vs. Non-GAAP Diluted EPS Convergence (FY2023A–FY2030E, Ex-Warrants)",
              "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab).")
    add_chart(doc, "chart_23_rd_sbc_intensity.png",
              "Figure 16 — R&D Investment Scaling & Stock-Based Compensation Intensity (FY2023A–FY2030E)",
              "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed).")

    add_h2(doc, "3.3 Working Capital Absorption, Cash Flow & Capital Structure")
    add_body(doc,
        "A critical structural nuance of AMD's AI pivot is the cash absorption required to stage HBM3E/HBM4 stacks, TSMC CoWoS-L wafers, and `Helios` rack assemblies ahead of hyperscaler deliveries. Inventories expanded from `$4,351M` (`FY2023A`) to `$7,920M` (`FY2025A`) and **`$11,463M` (`Q3 FY2026A`, ~165 DIO)**, while Accounts Receivable jumped to **`$9,209M`** (`Q3 FY2026 Form 10-Q`). Our Base Case models DIO normalizing gradually from `150` days (`FY26E`) to `120` days (`FY30E`) and CapEx scaling at `4.8% → 3.2%` of revenue (`$2.5B` → `$6.0B`) for AI validation clusters. Even with `$24B+` of cumulative trade working capital absorption over `FY26E–FY30E`, Levered FCF expands from `$6.7B` (`FY25A`) to **`$57.8B` (`FY30E`, `30.6%` margin)**. On the balance sheet, AMD's August 17, 2026 **`$4.75B` investment-grade senior notes offering** (`4.60%` due `2029` to `5.50%` due `2036`) raised gross debt to `$7,079M` carrying (`$7,125M` principal), comfortably covered by **`$15,776M` in cash & short-term investments (`$8.70B` net cash)** plus an undrawn `$5.0B` revolver (`Q3 FY2026 Form 10-Q`, Note 9)."
    )
    add_chart(doc, "chart_12_fcf_and_ufcf_generation.png",
              "Figure 10 — Operating Cash Flow, CapEx, Levered FCF & DCF Unlevered FCF (FY2023A–FY2030E)",
              "AMD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & DCF tabs; Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_25_working_capital_and_inventory.png",
              "Figure 17 — Fabless AI Working Capital Absorption: Inventories, Receivables & Payables (FY23A–FY30E)",
              "AMD FY2025 10-K, Q3 2026 10-Q & Balance Sheet tab (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_26_debt_maturity_and_liquidity.png",
              "Figure 18 — Senior Notes Maturity Wall ($7,125M Principal) vs. Q3 FY2026A Liquidity ($15.78B Cash + $5B Revolver)",
              "AMD Q3 FY2026 Form 10-Q Note 9 & Form 8-K (2026-08-17).")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (Workbook Cases 1 / 2 / 3)")
    add_body(doc,
        "All three scenarios run dynamically through the single workbook `Case` toggle (`Scenarios!B4`), preserving `0.00` Balance Sheet and Cash Tie-Out integrity across Bear (`Case 1`), Base (`Case 2`), and Bull (`Case 3`):"
    )
    scen_hdrs = ["Scenario Metric [ASSUMPTION]", "Bear Case (Case 1, 25%)", "Base Case (Case 2, 55%)", "Bull Case (Case 3, 20%)"]
    scen_rows = [
        ["FY2026E Consolidated Revenue", fmt_b(snap["Bear"]["revenue"]["FY2026E"]), fmt_b(snap["Base"]["revenue"]["FY2026E"]), fmt_b(snap["Bull"]["revenue"]["FY2026E"])],
        ["FY2027E Consolidated Revenue", fmt_b(snap["Bear"]["revenue"]["FY2027E"]), fmt_b(snap["Base"]["revenue"]["FY2027E"]), fmt_b(snap["Bull"]["revenue"]["FY2027E"])],
        ["FY2030E Consolidated Revenue (5Y CAGR)", f"{fmt_b(snap['Bear']['revenue']['FY2030E'])} (25.5%)", f"{fmt_b(snap['Base']['revenue']['FY2030E'])} (40.4%)", f"{fmt_b(snap['Bull']['revenue']['FY2030E'])} (48.1%)"],
        ["FY2030E GAAP Operating Margin (EBIT %)", f"{snap['Bear']['ebit_pct']['FY2030E']:.1f}%", f"{snap['Base']['ebit_pct']['FY2030E']:.1f}%", f"{snap['Bull']['ebit_pct']['FY2030E']:.1f}%"],
        ["FY2030E GAAP EBITDA ($B / Margin %)", f"{fmt_b(snap['Bear']['ebitda']['FY2030E'])} ({snap['Bear']['ebitda_pct']['FY2030E']:.1f}%)", f"{fmt_b(snap['Base']['ebitda']['FY2030E'])} ({snap['Base']['ebitda_pct']['FY2030E']:.1f}%)", f"{fmt_b(snap['Bull']['ebitda']['FY2030E'])} ({snap['Bull']['ebitda_pct']['FY2030E']:.1f}%)"],
        ["FY2030E Unlevered FCF (SBC Expensed)", fmt_b(snap["Bear"]["ufcf"]["FY2030E"]), fmt_b(snap["Base"]["ufcf"]["FY2030E"]), fmt_b(snap["Bull"]["ufcf"]["FY2030E"])],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.50% / 16.0x", "3.50% / 20.5x", "3.50% / 25.0x"],
        ["DCF Perpetuity Implied Price (50% Wt)", f"${snap['Bear']['px_perp']:.2f}", f"${snap['Base']['px_perp']:.2f}", f"${snap['Bull']['px_perp']:.2f}"],
        ["DCF Exit Multiple Implied Price (25% Wt)", f"${snap['Bear']['px_exit']:.2f}", f"${snap['Base']['px_exit']:.2f}", f"${snap['Bull']['px_exit']:.2f}"],
        ["Trading Comps Implied Price (25% Wt)", f"${snap['Bear']['comps_base']:.2f}", f"${snap['Base']['comps_base']:.2f}", f"${snap['Bull']['comps_base']:.2f}"],
        ["Blended 12M Target Price (Rounded)", f"${snap['Bear']['target_rounded']:.0f}.00 ({snap['Bear']['implied_return_pct']:+.1f}%)", f"${snap['Base']['target_rounded']:.0f}.00 ({snap['Base']['implied_return_pct']:+.1f}%)", f"${snap['Bull']['target_rounded']:.0f}.00 ({snap['Bull']['implied_return_pct']:+.1f}%)"],
    ]
    add_styled_table(doc, "Table 6 — Bear / Base / Bull Scenario Comparison (Live Workbook Cases 1 / 2 / 3)",
                     scen_hdrs, scen_rows,
                     "AMD_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary tabs; Prob.-Weighted Expected Value = $320.79).",
                     highlight_rows={2, 4, 10}, font_size=7.8)
    add_chart(doc, "chart_14_scenario_revenue_ebitda_comparison.png",
              "Figure 12 — Bear / Base / Bull Consolidated Revenue & GAAP EBITDA Trajectories (FY2026E–FY2030E)",
              "AMD_Financial_Model_2026-11-30.xlsx (Scenarios Cases 1/2/3 [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & DILUTION OVERHANG
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Valuation Analysis, Sensitivities & Warrant Dilution Overhang")

    add_h2(doc, "4.1 Gross-Capitalization WACC Build (14.97%)")
    add_body(doc,
        "We compute AMD's cost of capital on a strict **gross-capitalization basis (`E + D + P = 100.0%`)**, avoiding net-debt distortion. Anchoring to the `2026-11-27` U.S. 10-year Treasury yield (`^TNX = 4.94%`), AMD's `2.54` 5-year monthly raw beta (`2.03` Blume-adjusted), an institutional `5.00%` Equity Risk Premium, and AMD's actual `5.50%` 10-year investment-grade bond coupon (`August 17, 2026` Senior Notes due `2036`, `4.35%` after-tax at `21%` federal rate) yields a **Cost of Equity of `15.07%`** and a **WACC of `14.97%`** (`99.01%` equity weight / `0.99%` debt weight)."
    )
    wacc_rows = [
        ["Risk-Free Rate (Rf — US 10Y ^TNX)", "4.94%", "yfinance ^TNX close 2026-11-27 (4.936%)"],
        ["Raw 5Y Monthly Beta / Blume-Adjusted Beta", "2.54 / 2.03", "yfinance 5Y monthly beta; Blume = (2/3)×Raw + 1/3"],
        ["Equity Risk Premium (ERP)", "5.00%", "Institutional US market ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Blume Beta × ERP)", "15.07%", "4.94% + 2.027 × 5.00%"],
        ["Pre-Tax / After-Tax Cost of Debt (Kd)", "5.50% / 4.35%", "Aug 2026 10Y 5.500% Senior Notes; 21% US statutory tax"],
        ["Gross Capitalization Weights (E / D / P)", "99.01% / 0.99% / 0.00%", "Mkt Cap $706,896M / Gross Debt $7,079M / Pref $0M"],
        ["Weighted Average Cost of Capital (WACC)", "14.97%", "99.01% × 15.07% + 0.99% × 4.35%"],
    ]
    add_styled_table(doc, "Table 7 — Gross-Capitalization WACC Build (As of 2026-11-27)",
                     ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     "AMD_Financial_Model_2026-11-30.xlsx (WACC tab), Form 8-K (2026-08-17), yfinance (2026-11-27).",
                     highlight_rows={3, 6}, font_size=8.0, right_align_from=1)

    add_h2(doc, "4.2 Discounted Cash Flow Valuation (EOY Discounting, SBC Strictly Expensed)")
    add_body(doc,
        "Using End-of-Year (`EOY`) discounting (`t = 1..5`) at `WACC = 14.97%` and keeping Stock-Based Compensation strictly expensed inside GAAP EBIT and UFCF, our 5-year explicit Base Case UFCFs (`$7.9B` FY26E → `$54.3B` FY30E) discount to **`$94,116M`**. Under **Perpetuity Growth (`g = 3.50%`)**, PV of Terminal Value is `$244,119M` (**`72.2%` of EV**—disclosed transparently without tuning WACC or `g`, reflecting back-end-loaded AI scale), yielding Implied EV of `$338,235M`, Implied Equity Value of `$346,932M` (adding `$8,697M` net cash), and **`$208.36/sh` (`-50.9%`)**. Under **Exit Multiple (`20.5x` FY30E GAAP EBITDA `$75.1B`, anchored to our 10-peer median `20.45x`)**, PV of Terminal Value is `$766,016M`, yielding Implied EV of `$860,132M` and **`$521.79/sh` (`+22.9%`)**."
    )
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 20 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($ Billions)",
              "AMD_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 14.97%, g 3.50%, EOY discounting).")

    # 5x5 Perpetuity Sensitivity Table extracted directly from Excel!
    s_hdrs = ["WACC \\ Terminal g"] + [f"{float(ws_dcf.cell(56, c).value)*100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(57, 62):
        row_arr = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"] + [fmt_eps(ws_dcf.cell(r, c).value) for c in range(3, 8)]
        s_rows.append(row_arr)
    add_styled_table(doc, "Table 8 — Live-Formula 5×5 Sensitivity Matrix: Perpetuity DCF Implied Share Price ($/sh)",
                     s_hdrs, s_rows,
                     "AMD_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; Base center = $208.36).",
                     highlight_rows={2}, font_size=8.0)

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 — Perpetuity DCF 5×5 Sensitivity Heatmap ($/share; Base Center = $208.36)",
              "AMD_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 13.97%–15.97% × Terminal g 2.50%–4.50%).", width=5.6)

    add_h2(doc, "4.3 Comparable Company Analysis (10 Semiconductor & AI Compute Peers)")
    comp_hdrs = ["Company", "Ticker", "Price", "EV ($B)", "LTM Rev", "Growth", "GM %", "EV/EBITDA", "EV/Rev", "Fwd P/E"]
    peer_display = {
        "NVDA": "NVIDIA Corp.", "AVGO": "Broadcom Inc.", "MRVL": "Marvell Technology",
        "INTC": "Intel Corp.", "QCOM": "QUALCOMM Inc.", "ARM": "Arm Holdings plc",
        "MU": "Micron Technology", "TXN": "Texas Instruments", "TSM": "TSMC (ADR)",
        "ADI": "Analog Devices",
    }
    comp_rows = []
    for r in range(6, 16):
        tkr = str(ws_cp.cell(r, 2).value)
        comp_rows.append([
            peer_display.get(tkr, str(ws_cp.cell(r, 1).value)),
            tkr,
            fmt_eps(ws_cp.cell(r, 3).value),
            fmt_b(ws_cp.cell(r, 7).value),
            fmt_b(ws_cp.cell(r, 8).value),
            fmt_pct(ws_cp.cell(r, 9).value),
            fmt_pct(ws_cp.cell(r, 10).value),
            fmt_x(ws_cp.cell(r, 12).value),
            fmt_x(ws_cp.cell(r, 13).value),
            fmt_x(ws_cp.cell(r, 14).value),
        ])
    for r, lbl in [(16, "Maximum"), (17, "75th Percentile"), (18, "Median (Benchmark)"), (19, "25th Percentile"), (20, "Minimum")]:
        comp_rows.append([
            lbl, "—", "—", "—", "—",
            fmt_pct(ws_cp.cell(r, 9).value),
            fmt_pct(ws_cp.cell(r, 10).value),
            fmt_x(ws_cp.cell(r, 12).value),
            fmt_x(ws_cp.cell(r, 13).value),
            fmt_x(ws_cp.cell(r, 14).value),
        ])
    for r, lbl in [(23, "AMD (LTM Q3 26A)"), (24, "AMD (FY2027E Base)")]:
        comp_rows.append([
            lbl, "AMD", fmt_eps(ws_cp.cell(r, 3).value), fmt_b(ws_cp.cell(r, 7).value),
            fmt_b(ws_cp.cell(r, 8).value), fmt_pct(ws_cp.cell(r, 9).value), fmt_pct(ws_cp.cell(r, 10).value),
            fmt_x(ws_cp.cell(r, 12).value), fmt_x(ws_cp.cell(r, 13).value), fmt_x(ws_cp.cell(r, 14).value),
        ])
    add_styled_table(doc, "Table 9 — Comparable Companies Analysis: 10 Global Semiconductor Peers vs. AMD (As of 2026-11-27)",
                     comp_hdrs, comp_rows,
                     "yfinance (2026-11-27) & AMD_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; TSM FX 32.50 TWD/USD).",
                     highlight_rows={12, 15, 16}, font_size=7.0, right_align_from=2)
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 21 — Relative Valuation Multiples: AMD vs. 10 Semiconductor Peers (EV/EBITDA & Forward P/E)",
              "yfinance (2026-11-27) & Comparable Companies tab (Peer Median: 20.5x EV/EBITDA, 16.8x Forward P/E).")

    add_h2(doc, "4.4 Blended Valuation Reconciliation, Football Field & Warrant Dilution Impact")
    val_hdrs = ["Valuation Methodology", "Low", "Base", "High", "Weight", "Weighted", "vs. $424.54"]
    val_rows = []
    for r in range(14, 19):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
            fmt_pct(ws_val.cell(r, 7).value),
        ])
    add_styled_table(doc, "Table 10 — Blended 12-Month Target Price Derivation (50% DCF Perp / 25% DCF Exit / 25% Comps)",
                     val_hdrs, val_rows,
                     "AMD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Rounded Headline Target = $329.00, Rating = Sell).",
                     highlight_rows={4}, font_size=7.8)

    # Warrant & World Labs Dilution Table
    dil_hdrs = ["Pro Forma Dilution Scenario (Base Blended Equity Value)", "Pro Forma Shs (M)", "Dilution %", "Pro Forma Target", "Return vs. $424.54"]
    dil_rows = []
    for d in snap["Base"]["warrant_overhang"]:
        dil_rows.append([d["scenario"], f"{d['pf_shs']:,.1f}", f"{d['dil_pct']:+.1f}%", f"${d['pf_target']:.2f}", f"{d['pf_ret_pct']:+.1f}%"])
    add_styled_table(doc, "Table 11 — Pro Forma OpenAI/Meta Warrant (320M) & World Labs ($8.2B) Dilution Overhang",
                     dil_hdrs, dil_rows,
                     "AMD Q3 FY2026 Form 10-Q Notes 5 & 14, Form 8-K (2026-09-28) & Valuation Summary tab.",
                     highlight_rows={2}, font_size=7.8)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 — AMD Valuation Football Field Summary ($/share, Market Close 2026-11-27)",
              "AMD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; 12M Target $329.00 vs. Current $424.54).")
    add_chart(doc, "chart_33_scenario_and_warrant_dilution.png",
              "Figure 23 — Bear/Base/Bull Implied Prices & OpenAI/Meta Warrant / World Labs Dilution Impact",
              "AMD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Q3 2026 Form 10-Q Notes 5 & 14.")

    add_h2(doc, "4.5 Upcoming 12-Month Catalysts")
    add_bullet(doc, "**Late Q4 2026 (Dec 2026) — World Labs ($8.2B All-Stock) & Taalas ($2.9B) Closings:** Final VWAP share issuance (~19.3M shares) and purchase-accounting intangible amortization disclosure.")
    add_bullet(doc, "**Early Feb 2027 — Q4 FY2026 Earnings Release:** Critical execution test on `$17.0B ± 3%` revenue guidance, `55%` Non-GAAP gross margin floor, Helios rack deliveries, and initial FY2027 outlook.")
    add_bullet(doc, "**H1 2027 — Initial OpenAI & Meta Customer Warrant Tranche Vesting:** First GAAP diluted share count jump and proportional ASC 606 contra-revenue recognition on qualifying gigawatt purchases.")
    add_bullet(doc, "**Mid-2027 — Instinct MI500 Architecture & NVIDIA Rubin Head-to-Head:** Benchmarks on FP4/HBM4 TCO per token and 2028 hyperscaler CapEx visibility.")

    # =========================================================================
    # APPENDICES (A: EXTENDED MODEL TABLES | B: HYPERLINKED SOURCES | C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Statements (Balance Sheet & Cash Flow)")

    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in FULL_COLS]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in FULL_COLS],
        ["Short-Term Investments"] + [fmt_m(ws_bs.cell(7, c).value) for c in FULL_COLS],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in FULL_COLS],
        ["Inventories"] + [fmt_m(ws_bs.cell(9, c).value) for c in FULL_COLS],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in FULL_COLS],
        ["Property & Equipment, Net"] + [fmt_m(ws_bs.cell(12, c).value) for c in FULL_COLS],
        ["Goodwill & Intangibles, Net"] + [fmt_m(float(ws_bs.cell(13, c).value) + float(ws_bs.cell(14, c).value)) for c in FULL_COLS],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(18, c).value) for c in FULL_COLS],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(21, c).value) for c in FULL_COLS],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in FULL_COLS],
        ["Total Gross Debt (Curr + LT)"] + [fmt_m(ws_bs.cell(45, c).value) for c in FULL_COLS],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(32, c).value) for c in FULL_COLS],
        ["TOTAL STOCKHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(39, c).value) for c in FULL_COLS],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(46, c).value) for c in FULL_COLS],
        ["Balance Check (A - L&E = 0)"] + [fmt_eps(ws_bs.cell(41, c).value) for c in FULL_COLS],
    ]
    add_styled_table(doc, "Table A1 — Consolidated Balance Sheet Summary (FY2023A–FY2030E, Base Case)",
                     bs_hdrs, bs_rows,
                     "AMD FY2024/FY2025 10-Ks, Q3 2026 10-Q & AMD_Financial_Model_2026-11-30.xlsx (Balance Sheet tab).",
                     highlight_rows={4, 7, 12, 13, 14}, font_size=6.8)

    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value for c in FULL_COLS]
    cf_rows = [
        ["Net Income (GAAP)"] + [fmt_m(ws_cf.cell(6, c).value) for c in FULL_COLS],
        ["PP&E Depreciation & Amort."] + [fmt_m(ws_cf.cell(7, c).value) for c in FULL_COLS],
        ["Acquisition Intangibles Amort."] + [fmt_m(ws_cf.cell(8, c).value) for c in FULL_COLS],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in FULL_COLS],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(17, c).value) for c in FULL_COLS],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(21, c).value) for c in FULL_COLS],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(25, c).value) for c in FULL_COLS],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(33, c).value) for c in FULL_COLS],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(37, c).value) for c in FULL_COLS],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(41, c).value) for c in FULL_COLS],
        ["  FCF Margin %"] + [fmt_pct(ws_cf.cell(42, c).value) for c in FULL_COLS],
    ]
    add_styled_table(doc, "Table A2 — Consolidated Cash Flow Statement Summary (FY2023A–FY2030E, Base Case)",
                     cf_hdrs, cf_rows,
                     "AMD FY2025 10-K, Q3 2026 10-Q & AMD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab).",
                     highlight_rows={4, 8, 9}, font_size=6.8)

    # Appendix B: Clickable Hyperlinked Data Sources & References
    add_h1(doc, "Appendix B: Data Sources & Primary Filing References")
    add_body(doc, "All historical financial statements, corporate actions, governance data, and market prices in this draft report are sourced exclusively from primary SEC EDGAR filings (CIK 0000002488) and live market feeds as of November 27, 2026:")
    SOURCES = [
        ("AMD FY2025 Form 10-K (Fiscal Year Ended Dec 27, 2025; filed 2026-02-04)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000018/amd-20251227.htm"),
        ("AMD Q3 FY2026 Form 10-Q (Quarter Ended Sep 26, 2026; filed 2026-11-04)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000191/amd-20260926.htm"),
        ("AMD Q2 FY2026 Form 10-Q (Quarter Ended Jun 27, 2026; filed 2026-08-05)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000123/amd-20260627.htm"),
        ("AMD Q1 FY2026 Form 10-Q (Quarter Ended Mar 28, 2026; filed 2026-05-06)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000076/amd-20260328.htm"),
        ("AMD 2026 Proxy Statement (Form DEF 14A; filed 2026-03-27)", "https://www.sec.gov/Archives/edgar/data/2488/000119312526129057/d85856ddef14a.htm"),
        ("AMD FY2024 Form 10-K (Fiscal Year Ended Dec 28, 2024; filed 2025-02-05)", "https://www.sec.gov/Archives/edgar/data/2488/000000248825000012/amd-20241228.htm"),
        ("AMD Q3 FY2026 Earnings Release & Q4 Guidance (Form 8-K Ex. 99.1; filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000188/q32026991.htm"),
        ("AMD World Labs $8.2B All-Stock Acquisition Agreement (Form 8-K; filed 2026-09-28)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000182/amd-20260926.htm"),
        ("AMD $4.75B Investment-Grade Senior Notes Offering (Form 8-K; filed 2026-08-17)", "https://www.sec.gov/Archives/edgar/data/2488/000119312526354029/d142696d8k.htm"),
        ("AMD Meta Platforms Strategic Warrant Agreement (Form 8-K; filed 2026-02-24)", "https://www.sec.gov/Archives/edgar/data/2488/000000248826000045/amd-20260223.htm"),
        ("AMD ZT Manufacturing Divestiture to Sanmina Closing (Form 8-K; filed 2025-10-27)", "https://www.sec.gov/Archives/edgar/data/2488/000119312525250803/d917887d8k.htm"),
        ("AMD OpenAI 6 GW Strategic Partnership & Warrant (Form 8-K; filed 2025-10-06)", "https://www.sec.gov/Archives/edgar/data/2488/000119312525230895/d28189d8k.htm"),
        ("AMD MI308 Export Control Assessment (Form 8-K; filed 2025-04-16)", "https://www.sec.gov/Archives/edgar/data/2488/000000248825000039/amd-20250415.htm"),
        ("AMD SEC EDGAR XBRL Company Facts API (CIK 0000002488; retrieved 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000002488.json"),
    ]
    for lbl, url in SOURCES:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.0)
        r0 = p.add_run("• ")
        r0.font.name = "Calibri"; r0.font.size = Pt(8.8); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        add_hyperlink(p, lbl, url)
    add_body(doc, "Market & Peer Data: Yahoo Finance (yfinance API) daily closing prices, 52-week ranges, U.S. 10-Year Treasury Yield (^TNX = 4.936%), S&P 500 (^GSPC), SOXX ETF, and peer LTM/consensus forward estimates for NVDA, AVGO, MRVL, INTC, QCOM, ARM, MU, TXN, TSM, and ADI as of market close November 27, 2026.", size=8.5)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    d_tbl = doc.add_table(rows=1, cols=1)
    d_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc_cell = d_tbl.rows[0].cells[0]
    shade_cell(dc_cell, LGREY_HEX)
    set_cell_margins(dc_cell, top=80, bottom=80, left=100, right=100)
    dp = dc_cell.paragraphs[0]
    dp.paragraph_format.space_after = Pt(4)
    dr1 = dp.add_run("DRAFT STATUS & INTERNAL USE ONLY — NOT INVESTMENT ADVICE\n")
    dr1.font.name = "Calibri"; dr1.font.size = Pt(9.5); dr1.font.bold = True; dr1.font.color.rgb = RED_RGB
    dr2 = dp.add_run(
        "This document is a preliminary research draft staged strictly for internal analyst review and quality assurance ("
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY). It has NOT been approved by supervisory research review, does NOT "
        "constitute personalized investment advice, a recommendation, or a solicitation to buy, sell, or hold any security "
        "or financial instrument, and must NOT be distributed externally without independent human analyst sign-off and "
        "compliance clearance.\n\n"
        "METHODOLOGY, GAAP/NON-GAAP SEPARATION & ASSUMPTION DISCLOSURE:\n"
        "All forward-looking financial projections, TAM estimates, WACC parameters, and scenario probabilities represent "
        "explicit analyst estimates tagged [ASSUMPTION] and are subject to substantial forecasting uncertainty. Historical "
        "figures are sourced from primary SEC EDGAR filings (CIK 0000002488) and live market feeds as of November 27, 2026. "
        "GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation (SBC) is "
        "retained as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow (zero SBC add-back). "
        "Rating Scale: Buy (>= +15.0% 12-month expected return), Hold (-10.0% to +15.0%), Sell (<= -10.0%).\n\n"
        "ANALYST REVIEW SIGN-OFF:\n"
        "Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]   |   Supervisory Review: [SUPERVISORY REVIEW — PENDING]   |   Date: 2026-11-30"
    )
    dr2.font.name = "Calibri"; dr2.font.size = Pt(8.5); dr2.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
