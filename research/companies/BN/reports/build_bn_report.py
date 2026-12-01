#!/usr/bin/env python3
"""Institutional Initiation Report DOCX Assembler for Brookfield Corporation (NYSE: BN) — Task 5.

Programmatically assembles research/companies/BN/reports/BN_Initiation_Report_2026-11-30.docx
using python-docx + openpyxl (data_only=True on the verified recalculated workbook), integrating:
  - Page 1 INITIATING COVERAGE front cover (draft banner, Buy/$52.00 rating box, Figure 1, 4 quantified bullets, summary table)
  - Page 2 Table of Contents (Word TOC field)
  - Section 1: Investment Thesis, Structural Catalysts & Key Risks
  - Section 2: Company 101 (converted cleanly from Task 1 BN_Research_Document_2026-11-30.md, zero raw markdown)
  - Section 3: Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios
  - Section 4: Valuation Analysis (SOTP / Plan Value, Equity-Level Economic DE DCF, 8-Peer Comps, Reconciliation)
  - Appendix A: Extended Consolidated IFRS & Economic DE Financial Tables
  - Appendix B: Data Sources & References (Clickable Hyperlinks)
  - Appendix C: Disclosures & Important Disclaimers (Mandatory Draft Sign-Off)

All 22 charts (300 DPI PNG) embedded inline at <= 5.9 inches wide with sequential figure numbers and dated citations.
ZERO raw markdown tokens (#, **, backticks). ZERO drive.google.com URLs.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
BN_DIR = REPO_ROOT / "research" / "companies" / "BN"
MODEL_XLSX = BN_DIR / "models" / "BN_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BN_DIR / "reports" / "BN_Research_Document_2026-11-30.md"
VALUATION_MD = BN_DIR / "reports" / "BN_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BN_DIR / "reports" / "charts"
OUT_DOCX = BN_DIR / "reports" / "BN_Initiation_Report_2026-11-30.docx"
SUMMARY_JSON = BN_DIR / "data" / "model_summary.json"

NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
TOTAL_HEX  = "BDD7EE"
ZEBRA_HEX  = "F5F7FA"
WARN_HEX   = "FFF2CC"
NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
SLATE_RGB  = RGBColor(0x40, 0x40, 0x40)
GRAY_RGB   = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB  = RGBColor(0x1B, 0x6B, 0x2F)
RED_RGB    = RGBColor(0xB0, 0x00, 0x20)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)

FIG_COUNTER = 0


def set_cell_bg(cell, hex_color: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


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
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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


def strip_md_tokens(text: str) -> str:
    """Guarantee zero raw markdown syntax (#, **, backticks, markdown links) leaks into DOCX."""
    # Convert markdown links [label](url) to label
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', text)
    text = text.replace("`", "")
    text = text.replace("**", "")
    text = re.sub(r'(?<!\w)\*(?!\s)(.+?)(?<!\s)\*(?!\w)', r'\1', text)
    return text.strip()


def add_rich_runs(p, raw_text: str, base_size: float = 9.5, base_color=SLATE_RGB):
    """Parse **bold** and *italic* cleanly into native Word runs with zero raw markdown tokens."""
    # Remove backticks and markdown link URLs first
    txt = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', raw_text)
    txt = txt.replace("`", "")
    tokens = re.split(r'(\*\*[^*]+\*\*)', txt)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("*", "")
            r = p.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            sub = re.split(r'(\*[^*]+\*)', tok)
            for s in sub:
                if not s:
                    continue
                if s.startswith("*") and s.endswith("*") and len(s) > 2:
                    r = p.add_run(s[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(s.replace("*", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color


def add_heading_styled(doc, text: str, level: int = 1):
    p = doc.add_heading(strip_md_tokens(text), level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.bold = True
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, marker: str = "• ", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.bold = True
    mr.font.name = "Calibri"
    mr.font.size = Pt(size)
    mr.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, title: str, source: str, width_in: float = 5.85):
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHARTS_DIR / fname
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(f"Figure {FIG_COUNTER}: {title}")
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     right_align_from: int = 1,
                     font_size: float = 8.2,
                     caption: str | None = None,
                     source: str | None = None):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB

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
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 65, 65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(strip_md_tokens(str(h)))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 45, 45, 65, 65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(strip_md_tokens(str(val)))
            run.bold = is_hl or (j == 0 and str(val).startswith(("Total", "Subtotal", "Economic", "Net Income", "BLENDED", "Headline", "Institutional", "Intrinsic", "Peer Median", "Brookfield")))
            run.font.name = "Calibri"
            run.font.size = Pt(font_size)
            run.font.color.rgb = NAVY_RGB if is_hl else SLATE_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = GRAY_RGB


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v else "-"
    if v < 0:
        return f"(${abs(v):,.0f})"
    return f"${v:,.0f}"


def fmt_ps(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v else "-"
    if v < 0:
        return f"(${abs(v):,.2f})"
    return f"${v:,.2f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v else "-"
    return f"{v*100:.1f}%"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v else "NM"
    return f"{v:.1f}x"


def parse_research_sections(md_text: str) -> dict[str, list[str]]:
    """Parse Task 1 markdown sections 1..9 cleanly into a dict keyed by section number."""
    sections = {}
    cur_key = None
    for line in md_text.splitlines():
        m = re.match(r'^##\s+(\d+)\.\s+(.+)$', line.strip())
        if m:
            cur_key = m.group(1)
            sections[cur_key] = [m.group(2).strip()]
            continue
        if cur_key is not None:
            sections[cur_key].append(line)
    return sections


def render_md_section_into_doc(doc, lines: list[str], inline_charts: dict[str, list[tuple]] | None = None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    inline_charts = inline_charts or {}
    i = 1  # skip title at index 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        # Subheading ### or ####
        if raw.startswith("### "):
            add_heading_styled(doc, raw[4:], level=2)
            i += 1
            continue
        if raw.startswith("#### "):
            add_heading_styled(doc, raw[5:], level=3)
            i += 1
            continue
        # Markdown Table
        if raw.startswith("|") and raw.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                for tl in tbl_lines[2:]:
                    body.append([c.strip() for c in tl.strip("|").split("|")])
                add_styled_table(doc, hdrs, body, right_align_from=max(1, len(hdrs) - 3), font_size=7.8)
            continue
        # Bullet or numbered list
        if raw.startswith("- ") or raw.startswith("* "):
            add_bullet_p(doc, raw[2:], marker="• ")
            i += 1
            continue
        m_num = re.match(r'^(\d+\.)\s+(.+)$', raw)
        if m_num:
            add_bullet_p(doc, m_num.group(2), marker=f"{m_num.group(1)} ")
            i += 1
            continue
        # Italic source caption line
        if raw.startswith("*Source:") or raw.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(strip_md_tokens(raw))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.color.rgb = GRAY_RGB
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, raw)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_sotp = wb["SOTP Valuation"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    summary = json.loads(SUMMARY_JSON.read_text())

    doc = docx.Document()

    # Configure Page Geometry (Letter, 0.7" margins -> 7.1" usable width, dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BROOKFIELD CORPORATION (NYSE: BN)  |  INITIATING COVERAGE (BUY — $52.00 PT)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GRAY_RGB

        # Running Footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = GRAY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

        # First Page Footer
        fftr = sec.first_page_footer
        ffp = fftr.paragraphs[0]
        ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Important Disclosures  |  Page 1")
        ffr.font.name = "Calibri"
        ffr.font.size = Pt(7.8)
        ffr.font.color.rgb = GRAY_RGB

    # Base Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = SLATE_RGB

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE COVER PAGE (Institutional Tear-Sheet Layout)
    # ==========================================================================
    # Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = ban_tbl.cell(0, 0)
    set_cell_bg(bc, WARN_HEX)
    set_cell_margins(bc, 35, 35, 80, 80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RED_RGB

    # Masthead Header Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width = Inches(4.7)
    c_right.width = Inches(2.4)
    set_cell_bg(c_left, NAVY_HEX)
    set_cell_bg(c_right, NAVY_HEX)
    set_cell_margins(c_left, 75, 75, 100, 80)
    set_cell_margins(c_right, 75, 75, 80, 100)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(1)
    lr1 = lp1.add_run("INITIATING COVERAGE  |  ALTERNATIVE ASSET MANAGERS & HOLDCO")
    lr1.bold = True
    lr1.font.name = "Calibri"
    lr1.font.size = Pt(8.5)
    lr1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_after = Pt(1)
    lr2 = lp2.add_run("Brookfield Corporation (NYSE: BN / TSX: BN)")
    lr2.bold = True
    lr2.font.name = "Calibri"
    lr2.font.size = Pt(16.5)
    lr2.font.color.rgb = WHITE_RGB

    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_after = Pt(0)
    lr3 = lp3.add_run("Simplification & U.S. GAAP Catalyst Unlocking Deep SOTP Discount; Initiate at Buy ($52.00 PT)")
    lr3.italic = True
    lr3.font.name = "Calibri"
    lr3.font.size = Pt(9.2)
    lr3.font.color.rgb = WHITE_RGB

    rp1 = c_right.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp1.paragraph_format.space_after = Pt(1)
    rr1 = rp1.add_run("RATING: BUY")
    rr1.bold = True
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(14.0)
    rr1.font.color.rgb = RGBColor(0xA9, 0xE5, 0xBB)

    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp2.paragraph_format.space_after = Pt(1)
    rr2 = rp2.add_run("12M Target Price: $52.00 (+25.7%)")
    rr2.bold = True
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(10.0)
    rr2.font.color.rgb = WHITE_RGB

    rp3 = c_right.add_paragraph()
    rp3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp3.paragraph_format.space_after = Pt(0)
    rr3 = rp3.add_run("Report Date: 2026-11-30 | Close: 2026-11-27\n[ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.name = "Calibri"
    rr3.font.size = Pt(8.0)
    rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Rating & Key Market Snapshot Strip (2-row 6-column KPI table)
    kpi_t = doc.add_table(rows=2, cols=6)
    kpi_t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(kpi_t)
    kpi_pairs = [
        ("Current Price (11/27/26)", "$41.37"),
        ("12M Target / Upside", "$52.00 (+25.7%)"),
        ("52-Week Range", "$35.61 – $49.57"),
        ("Diluted Market Cap", "$97.5B (2,356M sh)"),
        ("Corp Recourse Debt", "$16.1B (5.7% Consol.)"),
        ("WACC (Ke) / Term. g", "11.56% / 3.00%"),
    ]
    for j, (k, v) in enumerate(kpi_pairs):
        c0 = kpi_t.cell(0, j)
        c1 = kpi_t.cell(1, j)
        set_cell_bg(c0, SUB_HEX)
        set_cell_bg(c1, "FFFFFF")
        set_cell_margins(c0, 28, 28, 40, 40)
        set_cell_margins(c1, 28, 28, 40, 40)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.bold = True
        r0.font.name = "Calibri"
        r0.font.size = Pt(7.5)
        r0.font.color.rgb = NAVY_RGB

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v)
        r1.bold = True
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = GREEN_RGB if j == 1 else SLATE_RGB

    # Page 1: 4 Quantified Investment Bullets
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(2)
    r_th = p_sp.add_run("INVESTMENT HIGHLIGHTS")
    r_th.bold = True
    r_th.font.name = "Calibri"
    r_th.font.size = Pt(9.5)
    r_th.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating Coverage at Buy with $52.00 12-Month Target Price (+25.7% Price Return; +26.4% Total Return):** At $41.37 (12.9x FY27E Economic DE of $3.22/sh, SBC strictly expensed), BN trades at a 28.7% discount to our conservatively hair-cut Institutional SOTP Intrinsic NAV ($58.03/sh) and a 41.0% discount to Management's live mark-to-market Plan Value ($70.12/sh). Our $52.00 PT blends 45% Institutional SOTP ($52.23 post-10% HoldCo discount), 35% Equity-Level Economic DE DCF ($53.08 at Ke = 11.56%, g = 3.00%), and 20% 8-Peer Comps ($48.58 at 15.1x NTM P/DE).",
        "**Imminent Structural Catalysts — Dec 1, 2026 Simplification & Jan 1, 2027 U.S. GAAP Transition:** Combining BN and paired entity Brookfield Wealth Solutions (BNT) into unified Brookfield Corporation Ltd. (trading Dec 3) followed by U.S. GAAP adoption on Jan 1, 2027 will deconsolidate $266.0B of non-recourse subsidiary debt (94.3% of consolidated debt), permit unrealized carry recognition, and position BN for U.S. equity index eligibility — compressing the HoldCo discount toward 10%.",
        "**Three Compounding Capital Engines Scaling Ahead of Plan:** BAM ($681.8B FBC, +13% YoY; 74% owned by BN) achieved 100% Oaktree ownership in July 2026 and $26B first-close commitments on its flagship infrastructure fund; Wealth Solutions (BWS) scaled to $189.3B in insurance assets (+$51B YoY post-Just Group closed Apr 2026) earning $2.04B annualized DOE (15.9% ROE); and Operating Businesses (BIP/BEP/BBUC/BPG) delivered $1.65B LTM cash distributions with 95.2% Super Core real estate occupancy.",
        "**Strict Institutional Conservatism & Asymmetric 18:1 Bull/Bear Skew:** Rather than accepting Management Plan Value, we apply -50% haircut to target carry (5.0x vs. 10.0x), -23% to BWS (11.5x vs. 15.0x DOE), and -18% to BPG IFRS real estate (-22% vs. Mgmt Blended), while strictly expensing SBC in Economic DE. Live Bear/Base/Bull scenarios yield $40.04 (-3.2%) / $52.00 (+25.7%) / $65.63 (+58.6%), with a $52.21 probability-weighted expected value.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, marker="■ ", size=7.8, space_after=1.5)

    # Page 1 Figure 1 (compact width so Page 1 fits cleanly on 1 single page!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Brookfield Corporation (BN) 3-Year Relative Performance vs. BAM, S&P 500 & XLF (Indexed = 100)",
              "yfinance daily closes through 2026-11-27 (post-3:2 split Oct 9, 2025).", width_in=3.45)

    # Page 1 Compact Financial Summary Table (FY2023A–FY2028E)
    p1_cols = [3, 4, 5, 6, 7, 8, 9]  # FY23A, FY24A, FY25A, LTM Q3'26, FY26E, FY27E, FY28E
    p1_hdrs = ["Summary Metrics ($M)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["IFRS Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["IFRS NI (BN Parent)"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["IFRS Diluted EPS"] + [fmt_ps(ws_is.cell(22, c).value) for c in p1_cols],
        ["Economic DE (ex-SBC)"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
        ["Economic DE / Share"] + [fmt_ps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Mgmt DE (Pre-SBC)"] + [fmt_m(ws_is.cell(38, c).value) for c in p1_cols],
        ["P / Economic DE"] + [fmt_x(41.37 / ws_is.cell(37, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[1.55, 0.79, 0.79, 0.79, 0.82, 0.79, 0.79, 0.78],
                     highlight_rows={3, 4}, font_size=7.0,
                     source="Audited FY23–FY25 Form 40-F, Q3 2026 6-K & Supp., BN Model [ASSUMPTION] FY26E–28E.")

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    toc_note = doc.add_paragraph()
    toc_note.paragraph_format.space_before = Pt(8)
    tnr = toc_note.add_run(
        "Note: This institutional draft report integrates Task 1 Company Research, Task 2 Consolidated IFRS & Economic DE Financial Model "
        "(1,207 live Excel formulas, 0 errors), Task 3 Valuation Analysis (SOTP, Equity-Level Ke-Discounted DCF, 8-Peer Comps), and Task 4 "
        "Charts (22 charts at 300 DPI). All per-share figures reflect the 3-for-2 stock split completed October 9, 2025. "
        "Valuation Date: 2026-11-27 Market Close ($41.37) | Report Date: 2026-11-30 | Rating: Buy ($52.00 12M Target Price)."
    )
    tnr.italic = True
    tnr.font.name = "Calibri"
    tnr.font.size = Pt(8.5)
    tnr.font.color.rgb = GRAY_RGB

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK MATRIX
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. INVESTMENT THESIS, STRUCTURAL CATALYSTS & KEY RISKS", level=1)

    add_body_p(doc,
        "We initiate coverage of **Brookfield Corporation (NYSE: BN, TSX: BN)** with a **Buy** rating and a **12-month target price of $52.00** "
        "(blended unrounded **$51.80**), representing **+25.7% price upside** and **+26.4% total return** including its $0.28 annualized post-split dividend "
        "(0.68% yield) from the November 27, 2026 closing price of **$41.37**. Brookfield represents one of the sharpest structural mispricings in global "
        "large-cap financials: investors can acquire a controlling 74% stake in premier asset manager Brookfield Asset Management (NYSE: BAM), a $189.3B "
        "investment-led insurance float platform (Brookfield Wealth Solutions), $21.8B of live mark-to-market listed infrastructure/renewable/industrial stakes "
        "(BIP, BEP, BBUC), $21.7B of conservatively hair-cut gateway commercial real estate (BPG), and $20.9B of discounted carried interest at just "
        "**12.9x FY2027E Economic Distributable Earnings ($3.22/share, SBC strictly expensed)** — a **28.7% discount** to our Institutional SOTP Intrinsic NAV "
        "($58.03/share) and a **41.0% discount** to Management's live Plan Value ($70.12/share)."
    )

    add_heading_styled(doc, "Four Core Pillars of Our Investment Thesis", level=2)
    pillars = [
        "**Pillar 1 — Asset Management Compounder (57.1% of Gross Institutional SOTP):** Brookfield owns 1,193M shares (74% combined: 70% direct + 4% inside BWS corporate accounts) of NYSE: BAM ($61.9B net MTM after $2.0B non-recourse financing), which manages $1.3T AUM and $681.8B Fee-Bearing Capital (+13% YoY) at a 54% FRE margin. Full 100% Oaktree ownership (closed July 31, 2026), $157B of LTM fundraising, $68B of shadow FBC (~$680M embedded fees), and a record $26B first close on its flagship infrastructure fund anchor our 12.5% Base Case annual Asset Management DE growth through FY2031E [ASSUMPTION].",
        "**Pillar 2 — Wealth Solutions (BWS) Insurance Float Flywheel ($189.3B Assets):** Built organically and via disciplined acquisitions (American National, AEL, and UK pension-risk-transfer leader Just Group closed April 1, 2026), BWS generated $511M Q3 2026 DE (+22% YoY; $2.04B annualized run-rate = 15.9% ROE on $12.8B equity). As BWS rotates its $189.3B portfolio (over 95% public IG and ~80% private IG credit) into proprietary Brookfield real-asset credit at ~8% target yields (+16 bps QoQ net yield gain to 5.7% in Q3 2026), we project BWS DE compounds at 14.5% annually to $4.0B by FY2031E — still conservative vs. Management's ~$5.0B Investor Day target [ASSUMPTION].",
        "**Pillar 3 — Imminent Structural Simplification & U.S. GAAP Re-Rating Catalysts:** Historically, IFRS consolidation of $266.0B in 100% non-recourse subsidiary borrowings and paired-entity complexity (BN + BNT) caused quantitative screens and U.S. generalist investors to misclassify BN as an over-leveraged industrial conglomerate. The **December 1, 2026 Corporate Simplification** merging BN and BWS into Brookfield Corporation Ltd. (trading Dec 3) and the **January 1, 2027 U.S. GAAP transition** (reporting private funds at NAV rather than line-by-line consolidation and permitting unrealized carry recognition) directly remove these barriers and unlock U.S. equity index eligibility (S&P/Russell).",
        "**Pillar 4 — Carry Monetization Inflection & Accretive Buybacks:** With $53B of YTD Q3 2026 asset sales driving Q3 net realized carry up +44% YoY to $222M ($588M LTM vs. $7,320M net accumulated unrealized carry and $2,706M annualized net target carry), cash realizations are inflecting upward. Meanwhile, BN repurchased $889M of discounted shares YTD Q3 2026 ($912M LTM) at ~29% below Institutional NAV — compounding per-share intrinsic value for long-term owners.",
    ]
    for p_txt in pillars:
        add_bullet_p(doc, p_txt, marker="■ ")

    add_chart(doc, "chart_02_stock_52w_trading_range.png",
              "BN 52-Week Daily Trading Range ($35.61–$49.57), Moving Averages & $52.00 Target Price",
              "yfinance daily closing prices (2025-11-27 to 2026-11-27) & BN Financial Model.", width_in=5.8)

    add_heading_styled(doc, "Thesis Scorecard & Key Disconfirming Risks", level=2)
    add_body_p(doc,
        "Maintaining analytical objectivity requires weighing material bear-case risks honestly: (1) **$26.5B of IFRS commercial real estate equity (BPG)** "
        "valued at 4.9% Super Core / 5.6% Core Plus terminal cap rates remains sensitive to higher-for-longer 10-year Treasury yields (^TNX at 4.94%); "
        "(2) **carried interest realizations ($588M LTM)** still trail Management's $2.7B net target run-rate; (3) **BWS insurance integration and private-credit "
        "regulatory capital (NAIC/PRA)** require strict underwriting discipline following the Just Group acquisition; and (4) **dual-class Class B governance** "
        "(85,120 Class B shares held by the 7-partner BAM Partnership electing 50% of the Board) may keep a permanent partial HoldCo discount intact. "
        "Our valuation explicitly incorporates these risks via tiered BPG haircuts (-18% vs. IFRS), 5.0x target carry (vs. 10.0x Mgmt), 11.5x BWS DOE "
        "(vs. 15.0x Mgmt), and a 10% Base HoldCo discount."
    )

    # ==========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Research Sections + Inline Charts)
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. COMPANY 101: BUSINESS MODEL, HISTORY, MANAGEMENT & COMPETITIVE POSITION", level=1)

    t1_sections = parse_research_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    sec_chart_map = {
        "1": [("chart_07_bam_fbc_composition.png", "BAM Fee-Bearing Capital ($681.8B) by Strategy & Capital Duration (Sep 30, 2026)", "Q3 2026 Form 6-K Interim Report p. 36 & Q3 2026 Supplemental p. 12.")],
        "4": [
            ("chart_08_bam_fre_scaling.png", "BAM Fee-Bearing Capital ($B) & Fee-Related Earnings ($B) Scaling Trajectory (FY22A–FY31E)", "Q3 2026 Supplemental p. 12 & BN Financial Model [ASSUMPTION]."),
            ("chart_10_bws_insurance_scaling.png", "Brookfield Wealth Solutions (BWS): Insurance Float ($189.3B) & Distributable Earnings Growth", "Q3 2026 Interim p. 41, 2026 Investor Day & BN Financial Model [ASSUMPTION]."),
        ],
        "5": [("chart_09_carried_interest_engine.png", "Carried Interest Engine: Accumulated Unrealized ($13.0B Gross / $7.3B Net) vs. Realized Ramp", "Q3 2026 Supplemental pp. 13–14 & BN Financial Model [ASSUMPTION].")],
        "7": [("chart_20_peer_comps_multiples.png", "Alt-Manager & Financial HoldCo Peer Forward P/E (NTM P/DE) Benchmarking", "yfinance live snapshot (2026-11-27/30) & BN Financial Model.")],
    }

    for sec_num in ["1", "2", "3", "4", "5", "6", "7", "8", "9"]:
        if sec_num not in t1_sections:
            continue
        lines = t1_sections[sec_num]
        sec_title = lines[0]
        add_heading_styled(doc, f"2.{sec_num} {sec_title}", level=2)
        render_md_section_into_doc(doc, lines)
        for cf_name, cf_title, cf_src in sec_chart_map.get(sec_num, []):
            add_chart(doc, cf_name, cf_title, cf_src, width_in=5.8)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING", level=1)

    add_heading_styled(doc, "3.1 Separating Consolidated IFRS Accounting from Deconsolidated Economic Earnings", level=2)
    add_body_p(doc,
        "A foundational requirement of institutional Brookfield analysis is distinguishing between **Consolidated IFRS Financial Statements** and "
        "**Deconsolidated Economic Distributable Earnings (DE)**. Under IFRS 10, Brookfield consolidates 100% of the revenues, operating expenses, "
        "depreciation ($10.8B LTM), non-recourse interest ($17.0B LTM), assets ($552.9B), and non-recourse debt ($266.0B) of controlled subsidiaries and "
        "managed funds in which BN may hold only a 26%–45% economic interest (such as BIP, BEP, and BBUC portfolio companies). Consequently, consolidated "
        "IFRS revenue declined from $95,924M in FY2023A to $75,100M in FY2025A (rebounding to $78,833M LTM Q3 2026) primarily because BBUC sold and "
        "deconsolidated high-revenue, low-margin industrial and energy-trading subsidiaries — even as BN's true economic cash earnings compounded steadily "
        "from $4,670M in FY2023A to $6,240M in LTM Q3 2026 (+10.1% CAGR on a strictly SBC-expensed basis)."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Consolidated IFRS Revenue by Operating Segment (FY2022A–FY2031E, Stacked Area)",
              "Audited FY2022–FY2025 Form 40-F (IFRS 8 Note 22), Q3 2026 6-K & BN Financial Model [ASSUMPTION].")

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Consolidated IFRS Revenue by Geographic Region (FY2022A–FY2031E, Stacked Bar)",
              "Audited FY2022–FY2025 Form 40-F (Note 2d), Q3 2026 6-K & BN Financial Model [ASSUMPTION].")

    add_body_p(doc,
        "Over LTM Q3 2026, Consolidated IFRS Net Income attributable to BN shareholders totaled **$2,514M ($1.00/diluted share)**, compared with "
        "**Management Reported DE of $6,403M ($2.72/share)** and our stricter **Economic DE of $6,240M ($2.65/share)** after keeping **$163M of "
        "Stock-Based Compensation ($119M BN corporate + $44M BAM 74% share) strictly expensed**. The $3.73B bridge between IFRS Net Income and Economic DE "
        "is overwhelmingly driven by non-cash depreciation & amortization at BN's share (+$2,514M) and non-cash IFRS fair-value adjustments (+$2,216M), "
        "partially offset by deferred tax recoveries and working capital timing. Effective **January 1, 2027**, Brookfield's adoption of **U.S. GAAP** "
        "will eliminate line-by-line consolidation of private fund investments (reporting them at NAV) and allow recognition of unrealized carried interest, "
        "narrowing this optical GAAP-to-DE chasm."
    )

    add_chart(doc, "chart_14_ifrs_vs_economic_earnings.png",
              "GAAP/IFRS vs. Economic Earnings: LTM Q3 2026 Net Income to Economic DE Bridge ($B)",
              "Q3 2026 Supplemental p. 10 & p. 36 Endnotes 3 & 7; BN Financial Model (SBC strictly expensed).")

    add_heading_styled(doc, "3.2 Deconsolidated Economic Distributable Earnings Model & Forecast Assumptions [ASSUMPTION]", level=2)
    add_body_p(doc,
        "We model Brookfield's 5-year explicit forward Economic DE (**FY2027E–FY2031E**, following a **FY2026E** full-year anchor of **$6,572M** built "
        "directly on 9M 2026 actuals plus full-quarter Just Group and 100% Oaktree run-rates) from the bottom up across every operating pillar. "
        "Our Base Case deliberately embeds meaningful conservatism relative to Management's 2026 Investor Day Plan ($16.8B total DE by 2031E):"
    )
    fcst_assumps = [
        "**Asset Management DE (+12.5% Base CAGR FY27E–FY31E -> $5,622M by FY31E):** Anchored on BAM's $681.8B FBC (+13% YoY), $68B shadow FBC (~$680M high-margin fees upon deployment), 54% FRE margin, and $26B flagship infrastructure first close — conservative vs. BAM's 15%+ annual FRE growth target [ASSUMPTION].",
        "**Wealth Solutions DE (+14.5% Base CAGR FY27E–FY31E -> $4,025M by FY31E):** Reflects full-year contribution from Just Group ($189.3B total insurance assets), $28B–$40B annual inflows across U.S. annuities, UK PRT, and funding agreements, and gradual real-asset credit yield optimization (5.7% net yield) — conservative vs. Management's ~$5.0B organic 2031 target [ASSUMPTION].",
        "**Operating Businesses Distributions (+5.5% Base CAGR -> $2,170M by FY31E):** Mirrors the low end of BIP and BEP's 5%–9% annual distribution growth targets alongside modest BPG cash flow stabilization as leasing spreads (+16% office) offset targeted asset dispositions [ASSUMPTION].",
        "**Realized Carried Interest, Net ($650M FY26E -> $850M FY27E -> $2,100M FY31E):** Ramps linearly from $850M in FY2027E to $2,100M by FY2031E — reaching only **78%** of BN's *current* $2,706M annualized net target carry on $265.9B of carry-eligible capital ($7,320M net accumulated unrealized balance already earned) [ASSUMPTION].",
        "**Strict SBC Expensing & Buybacks:** Economic SBC grows 5.0%/yr ($168M FY26E -> $214M FY31E) and is strictly deducted in Economic DE; opportunistic buybacks (~$950M/yr) reduce diluted shares by -0.8%/yr (from 2,356.2M to 2,263.5M by FY31E), amplifying Economic DE/share compounding to **15.3% CAGR** ($2.79 FY26E -> $5.68 FY31E) [ASSUMPTION].",
    ]
    for fa in fcst_assumps:
        add_bullet_p(doc, fa, marker="• ")

    # Economic DE Forecast Table (extracted directly from Income Statement Section B!)
    de_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY24A..FY31E
    de_hdrs = ["Economic DE Build ($M, ex-PS)"] + [ws_is.cell(5, c).value for c in de_cols]
    de_tbl_rows = [
        ["Asset Management DE (74% BAM + Direct)"] + [fmt_m(ws_is.cell(26, c).value) for c in de_cols],
        ["Wealth Solutions (BWS) DE"] + [fmt_m(ws_is.cell(27, c).value) for c in de_cols],
        ["Operating Businesses Distributions"] + [fmt_m(ws_is.cell(30, c).value) for c in de_cols],
        ["Corporate Costs, Recourse Int. & Prefs"] + [fmt_m(ws_is.cell(31, c).value) for c in de_cols],
        ["Less: Economic SBC (Strictly Expensed)"] + [fmt_m(ws_is.cell(32, c).value) for c in de_cols],
        ["Economic DE Before Realizations"] + [fmt_m(ws_is.cell(33, c).value) for c in de_cols],
        ["Realized Carried Interest, Net (+ Disp.)"] + [fmt_m((ws_is.cell(34, c).value or 0) + (ws_is.cell(35, c).value or 0)) for c in de_cols],
        ["Economic Distributable Earnings"] + [fmt_m(ws_is.cell(36, c).value) for c in de_cols],
        ["Economic DE / Diluted Share ($/sh)"] + [fmt_ps(ws_is.cell(37, c).value) for c in de_cols],
        ["Memo: Mgmt Reported DE (Pre-SBC)"] + [fmt_m(ws_is.cell(38, c).value) for c in de_cols],
    ]
    add_styled_table(doc, de_hdrs, de_tbl_rows, highlight_rows={5, 7, 8}, font_size=7.0,
                     caption="Table 1: Deconsolidated Economic Distributable Earnings Build (FY2024A–FY2031E Base Case)",
                     source="FY2024–FY2025 Form 40-F, Q3 2026 Supplemental p. 6, BN Financial Model (Income Statement Rows 26–38) [ASSUMPTION].")

    add_chart(doc, "chart_05_de_growth_by_pillar.png",
              "Deconsolidated Economic Distributable Earnings by Operating Pillar (FY2022A–FY2031E Base Case)",
              "FY2022–FY2025 Form 40-F, Q3 2026 Supplemental & BN Financial Model (SBC strictly expensed).")

    add_chart(doc, "chart_06_de_per_share_bridge.png",
              "Economic DE vs. Management Reported DE per Post-Split Diluted Share (FY2022A–FY2031E)",
              "BN Financial Model (Income Statement Rows 37 & 39); 3-for-2 split-adjusted share basis.")

    add_heading_styled(doc, "3.3 Corporate Balance Sheet Discipline, Recourse Debt & Liquidity Profile", level=2)
    add_body_p(doc,
        "Brookfield's balance sheet architecture is built around a strict firewall between **Corporate Recourse Capital** and **Non-Recourse Managed Entity "
        "Financing**. As of September 30, 2026, only **$16,056M (5.7%)** of $282,069M consolidated borrowings have recourse to Brookfield Corporation, "
        "consisting of $14,955M fixed-rate senior bonds (4.8% weighted-average coupon, **14-year weighted-average maturity**, zero 2026 maturities, and "
        "only $351M maturing in 2027) plus $1,211M commercial paper backed by a 2031 revolving facility (Q3 2026 Interim Report, pp. 50–51). "
        "Market access remains fortress-grade: in September 2026, Brookfield issued $600M of 5-year senior notes (5.65%) at an ultra-tight **82 bps spread "
        "over Treasuries** (4x oversubscribed). Supplemented by $4,086M of permanent perpetual preferred shares (5.1% average coupon) and $230M of perpetual "
        "subordinated notes, corporate debt-to-market-capitalization stands at just **13.6%**, backed by **$5.4B of core corporate liquidity** and "
        "**$206.6B of group-wide deployable capital**."
    )

    add_chart(doc, "chart_12_recourse_vs_nonrecourse_debt.png",
              "Consolidated Debt Firewall ($282.1B vs. $16.1B Recourse) & Corporate Maturity Wall (Sep 30, 2026)",
              "Q3 2026 Form 6-K Interim Report p. 50 & Q3 2026 Supplemental p. 9.")

    add_chart(doc, "chart_13_deployable_capital_liquidity.png",
              "Group-Wide Deployable Capital & Core Corporate Liquidity ($206.6B as of Sep 30, 2026)",
              "Q3 2026 Supplemental Information p. 9.")

    add_chart(doc, "chart_15_capital_allocation_buybacks.png",
              "Capital Returned to Common Shareholders (Dividends + Buybacks) & Diluted Share Reduction",
              "Q3 2026 Supplemental Information pp. 5 & 29 (excludes Dec 2022 $13.1B BAM special distribution).")

    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis (Live Case 1 / 2 / 3 Toggle)", level=2)
    add_body_p(doc,
        "Our integrated workbook houses a single `Case` toggle (`Scenarios!B4`) driving all three statements, SOTP haircuts, DCF growth/terminal "
        "parameters, and trading comps multiples simultaneously, with **Balance Sheet Check = $0.00** and **Cash Tie-Out = $0.00** verified across all three "
        "scenarios. Bear Case (`Case 1`, 20% probability) models higher-for-longer rates, slower BAM/BWS growth (8.0%/9.5%), steeper BPG haircuts "
        "(-20%/-35%/-50%), 3.5x target carry, and a 20% HoldCo discount — yielding **$40.04/share (-3.2%)**. Bull Case (`Case 3`, 20% probability) models "
        "execution closer to Investor Day (16.5% BAM / 19.5% BWS growth, $15.9B FY31E Economic DE) and U.S. index inclusion eliminating the HoldCo discount "
        "(0%) — yielding **$65.63/share (+58.6%)**."
    )

    scen_tbl_hdrs = ["Scenario Driver / Output", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    scen_tbl_rows = [
        ["Probability Weight", "20%", "60%", "20%"],
        ["Asset Management DE Growth (FY27E–31E)", "8.0%", "12.5%", "16.5%"],
        ["Wealth Solutions DE Growth (FY27E–31E)", "9.5%", "14.5%", "19.5%"],
        ["FY2031E Realized Carried Interest, Net", "$1,250M", "$2,100M", "$2,750M"],
        ["FY2031E Economic DE (SBC-Expensed)", "$9,791M", "$12,850M", "$15,904M"],
        ["SOTP — Target Carry / BWS DOE Multiples", "3.5x / 9.5x", "5.0x / 11.5x", "8.0x / 14.0x"],
        ["SOTP — BPG Haircuts (Super/Core+/VA)", "-20% / -35% / -50%", "-10% / -20% / -35%", "0% / -10% / -20%"],
        ["SOTP — Applied HoldCo Discount", "20.0%", "10.0%", "0.0%"],
        ["DCF — Perpetuity Terminal Growth (g)", "2.50%", "3.00%", "3.50%"],
        ["Implied SOTP NAV / Share (Post-Disc.)", "$42.03", "$52.23", "$65.49"],
        ["Implied Equity-Level DE DCF / Share", "$39.89", "$53.08", "$67.64"],
        ["Implied Comps Valuation / Share", "$35.79", "$48.58", "$62.40"],
        ["Blended 12M Target Price (Unrounded)", "$40.04 (-3.2%)", "$51.80 (+25.2%)", "$65.63 (+58.6%)"],
    ]
    add_styled_table(doc, scen_tbl_hdrs, scen_tbl_rows, highlight_rows={4, 12}, font_size=7.9,
                     caption="Table 2: Bear / Base / Bull Scenario Assumptions & Valuation Outputs (Verified via Live Case Toggle)",
                     source="BN Financial Model (Scenarios, SOTP Valuation, DCF, Comparable Companies, Valuation Summary tabs) [ASSUMPTION].")

    add_chart(doc, "chart_19_scenario_comparison_de.png",
              "Bear / Base / Bull Economic DE Trajectory (FY2026E–FY2031E) vs. 2026 Investor Day Target ($16.8B)",
              "BN Financial Model (Live Case 1/2/3 Toggle) & 2026 Investor Day Presentation (2026-09-23).")

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. VALUATION ANALYSIS: SOTP NAV, EQUITY-LEVEL DE DCF & PEER COMPS", level=1)

    add_body_p(doc,
        "To capture both Brookfield's net asset value floor and its multi-decade cash compounding trajectory, we triangulate our **$52.00 12-month target "
        "price** across three institutional methodologies: **(1) 45% Institutional SOTP / Plan Value NAV ($52.23)**, **(2) 35% Equity-Level Economic DE DCF "
        "($53.08 at WACC / Cost of Equity Ke = 11.56%, g = 3.00%)**, and **(3) 20% 8-Peer Alt-Manager & Financial HoldCo Trading Comps ($48.58 at 15.1x NTM P/DE)**. "
        "Industrial EV/EBITDA is explicitly rejected as economically invalid due to $266.0B of consolidated non-recourse subsidiary debt."
    )

    # 4.1 Institutional SOTP Valuation
    add_heading_styled(doc, "4.1 Institutional Sum-of-the-Parts (SOTP) Valuation & Plan Value Bridge (45% Weight)", level=2)
    add_body_p(doc,
        "Using live November 27, 2026 market prices for BAM ($53.56), BIP ($45.88), BEP ($31.35), and BBUC ($28.91) alongside exact Q3 2026 Supplemental "
        "ownership counts (strictly verified for zero double-counting: BAM's 4% and BBUC's 43% stakes held inside BWS corporate holding accounts are "
        "explicitly excluded from BWS insurance assets and DOE, and BAM's share of carried interest is excluded from BN's net carry), Management's live "
        "mark-to-market Plan Value stands at **$70.12/share**. Applying disciplined institutional haircuts — cutting target carry by 50% (5.0x vs. 10.0x), "
        "BWS by 23% (11.5x vs. 15.0x DOE, equating to 1.83x P/B on 15.9% ROE), Direct Investments by 10%, and BPG real estate by 18% vs. IFRS (-22% vs. "
        "Mgmt Blended) — reduces Intrinsic SOTP NAV (0% HoldCo discount) to **$58.03/share** (-$12.08/sh vs. Management). Applying a transparent **10.0% "
        "Base Case HoldCo discount** yields our **$52.23/share** Institutional SOTP target (+26.3% upside)."
    )

    # Extract full SOTP table directly from Excel SOTP Valuation tab
    sotp_hdrs = ["SOTP Component ($M, ex-PS)", "Basis", "Inst. SOTP (Base)", "Mgmt Plan Val.", "IFRS Book", "vs. Mgmt", "% Gross"]
    sotp_rows = []
    for r in [7, 8, 9, 10, 11, 13, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 28, 29, 30, 31, 32, 33, 34, 35]:
        lbl = ws_sotp.cell(r, 1).value
        bas = ws_sotp.cell(r, 2).value or ""
        is_ps = r in (33, 35)
        fn_f = fmt_ps if is_ps else fmt_m
        sotp_rows.append([
            lbl, bas,
            fn_f(ws_sotp.cell(r, 3).value),
            fn_f(ws_sotp.cell(r, 4).value),
            fn_f(ws_sotp.cell(r, 5).value),
            fmt_pct(ws_sotp.cell(r, 6).value) if ws_sotp.cell(r, 6).value is not None else "-",
            fmt_pct(ws_sotp.cell(r, 7).value) if (ws_sotp.cell(r, 7).value is not None and r <= 26) else "-",
        ])
    add_styled_table(doc, sotp_hdrs, sotp_rows, highlight_rows={4, 15, 16, 21, 22, 24}, right_align_from=2, font_size=7.0,
                     caption="Table 3: Institutional SOTP NAV vs. Management Live Plan Value (as of 2026-11-27, USD Millions)",
                     source="BN Financial Model (SOTP Valuation tab); Q3 2026 Supplemental pp. 7, 12–26; yfinance 2026-11-27 closes.")

    add_chart(doc, "chart_11_bpg_real_estate_portfolio.png",
              "Brookfield Property Group (BPG): Disaggregated Real Estate IFRS Equity vs. Institutional Haircuts",
              "Q3 2026 Supplemental pp. 22–25 & BN Financial Model (SOTP Valuation tab) [ASSUMPTION].")

    add_chart(doc, "chart_16_sotp_waterfall_nav.png",
              "Institutional SOTP Valuation Waterfall Bridge ($ per Diluted Share)",
              "BN Financial Model (SOTP Valuation tab); live 2026-11-27 market closes; 2,356.2M diluted shares.")

    add_chart(doc, "chart_17_plan_value_vs_inst_sotp.png",
              "Management Live Plan Value ($70.12) vs. Institutional SOTP ($52.23) vs. Market Price ($41.37)",
              "BN Financial Model (SOTP & Valuation Summary tabs).")

    add_chart(doc, "chart_18_holdco_discount_sensitivity.png",
              "HoldCo / Conglomerate Discount Sensitivity: Implied Share Price Across 0%–35% Discount Range",
              "BN Financial Model (SOTP Valuation tab); Institutional Intrinsic NAV (0% discount) = $58.03/share.")

    # 4.2 Equity-Level Economic DE DCF
    add_heading_styled(doc, "4.2 Equity-Level Economic DE DCF (35% Weight — WACC / Cost of Equity Ke = 11.56%)", level=2)
    add_body_p(doc,
        "Because corporate recourse interest ($757M LTM) and preferred dividends ($182M LTM) are already deducted inside Distributable Earnings, we discount "
        "Brookfield's **Equity-Level Economic DE** (with Stock-Based Compensation strictly expensed) strictly at **Cost of Equity (Ke) / WACC = 11.56%**, "
        "built transparently via CAPM: **4.94% Risk-Free Rate** (spot 10Y US Treasury `^TNX` close `4.936%` on `2026-11-27`) + **1.33 Blume-Adjusted Beta** "
        "(empirical 60-month BN vs. S&P 500 Raw Beta `1.49`, adjusted `2/3 × 1.49 + 1/3 × 1.0`) × **5.00% Equity Risk Premium**. Discounting 5 explicit "
        "forward years (`FY2027E–FY2031E`) on an End-of-Year (`EOY`, `t = 1..5`) basis from November 27, 2026 with a **3.00% perpetuity terminal growth rate "
        "(g)** yields **$35,615M** PV of explicit Economic DE (`28.5%`) and **$89,455M** PV of Terminal Value (`71.5%`) = **$125,070M Implied Equity Value**, "
        "or **$53.08/diluted share** (+28.3% upside). *(TV% Disclosure: The 71.5% terminal share reflects BN's 14.4% multi-year compounding and deferred carry "
        "realizations; we retain fundamental Ke and g without assumption-tuning and cross-check via 13.0x FY31E Exit Multiple DCF = **$56.14/share**.)*"
    )

    # DCF Summary Table
    dcf_sum_hdrs = ["Equity-Level DCF Component", "Perpetuity (Primary)", "Exit Multiple (Cross-Check)", "Key Parameter / Anchor"]
    dcf_sum_rows = [
        ["WACC (Cost of Equity Ke)", "11.56%", "11.56%", "4.94% ^TNX Rf + 1.33 Blume Beta x 5.00% ERP"],
        ["Terminal Growth (g) / Exit P/DE", "3.00%", "13.0x", "Strictly < Ke & <= 3.5% / vs. 15.1x Peer Median"],
        ["PV of 5Y Explicit Economic DE (FY27E–31E)", fmt_m(ws_dcf["C35"].value), fmt_m(ws_dcf["D35"].value), "EOY t = 1..5; SBC strictly expensed"],
        ["Undiscounted Terminal Value (End FY31E)", fmt_m(ws_dcf["C36"].value), fmt_m(ws_dcf["D36"].value), "Perp implies 12.0x FY31E DE; Exit implies 3.55% g"],
        ["PV of Terminal Value (EOY t = 5.0)", fmt_m(ws_dcf["C37"].value), fmt_m(ws_dcf["D37"].value), "71.5% TV share (disclosed; never assumption-tuned)"],
        ["Implied Total Equity Value ($M)", fmt_m(ws_dcf["C38"].value), fmt_m(ws_dcf["D38"].value), "Corp debt & prefs serviced inside Economic DE"],
        ["Fully Diluted Shares (Post-Split, M)", "2,356.2M", "2,356.2M", "Q3'26 Supp. p. 29 (2,227.6M basic + 128.6M TSM)"],
        ["Implied DCF Value per Share ($/sh)", fmt_ps(ws_dcf["C40"].value), fmt_ps(ws_dcf["D40"].value), "Base Perpetuity +28.3% vs. $41.37 Close"],
    ]
    add_styled_table(doc, dcf_sum_hdrs, dcf_sum_rows, highlight_rows={5, 7}, right_align_from=1, font_size=7.9,
                     caption="Table 4: Equity-Level Economic DE DCF Valuation Summary (Ke = 11.56%, EOY t = 1..5)",
                     source="BN Financial Model (WACC & DCF tabs) [ASSUMPTION].")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Equity-Level Economic DE DCF 5×5 Two-Way Sensitivity Heatmap (Cost of Equity Ke vs. Terminal Growth g)",
              "BN Financial Model (DCF tab, live SUMPRODUCT 5×5 matrix; Base Center Cell = $53.08 vs. $41.37 Current).")

    # 4.3 Comparable Companies
    add_heading_styled(doc, "4.3 Alt-Manager & Financial HoldCo Comparable Companies (20% Weight)", level=2)
    comp_hdrs = ["Company", "Ticker", "Price ($)", "MCap ($B)", "Fwd P/E (P/DE)", "Trail. P/E", "P/B", "Div Yield", "Beta"]
    comp_rows = []
    for r in list(range(6, 14)) + [14, 15, 16, 17, 18, 19]:
        nm = ws_comp.cell(r, 1).value
        tk = ws_comp.cell(r, 2).value or ""
        px = fmt_ps(ws_comp.cell(r, 4).value) if r <= 13 or r == 19 else "-"
        mc = f"${ws_comp.cell(r, 5).value/1000:,.1f}B" if isinstance(ws_comp.cell(r, 5).value, (int, float)) else "-"
        fpe = fmt_x(ws_comp.cell(r, 6).value)
        tpe = fmt_x(ws_comp.cell(r, 7).value)
        pb  = fmt_x(ws_comp.cell(r, 8).value)
        dy  = f"{ws_comp.cell(r, 9).value*100:.2f}%" if isinstance(ws_comp.cell(r, 9).value, (int, float)) else "-"
        bt  = f"{ws_comp.cell(r, 10).value:.2f}" if isinstance(ws_comp.cell(r, 10).value, (int, float)) else "-"
        comp_rows.append([nm, tk, px, mc, fpe, tpe, pb, dy, bt])
    add_styled_table(doc, comp_hdrs, comp_rows, highlight_rows={10, 13}, right_align_from=2, font_size=7.3,
                     caption="Table 5: 8-Peer Alternative Asset Manager & Financial HoldCo Trading Comparables (as of 2026-11-27/30)",
                     source="yfinance live market snapshot (2026-11-27/30); BN metrics on Economic DE basis ($3.22 FY27E, $2.65 LTM).")

    # 4.4 Final Triangulated Valuation Summary & Football Field
    add_heading_styled(doc, "4.4 Triangulated 12-Month Target Price ($52.00) & Valuation Football Field", level=2)
    val_hdrs = ["Valuation Methodology", "Weight", "Base ($)", "Low ($)", "High ($)", "Weighted ($)", "Upside"]
    val_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_pct(ws_val.cell(r, 2).value),
            fmt_ps(ws_val.cell(r, 3).value),
            fmt_ps(ws_val.cell(r, 4).value),
            fmt_ps(ws_val.cell(r, 5).value),
            fmt_ps(ws_val.cell(r, 6).value),
            fmt_pct(ws_val.cell(r, 7).value),
        ])
    val_rows.append(["Headline 12-Month Target Price (Rounded)", "100.0%", "$52.00", "-", "-", "$52.00", "+25.7%"])
    add_styled_table(doc, val_hdrs, val_rows, highlight_rows={6, 7}, right_align_from=1, font_size=7.6,
                     caption="Table 6: Multi-Methodology Valuation Summary & 12-Month Target Price Reconciliation",
                     source="BN Financial Model (Valuation Summary tab). Rating = Buy (+25.7% price return; +26.4% total return incl. 0.68% yield).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Brookfield Corporation (NYSE: BN) — Valuation Football Field Summary ($ per Post-Split Share)",
              "BN Financial Model (Valuation Summary, SOTP, DCF & Comps tabs); Current Price $41.37 vs. Target Price $52.00.")

    # ==========================================================================
    # APPENDIX A: EXTENDED CONSOLIDATED IFRS FINANCIAL TABLES
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: EXTENDED CONSOLIDATED IFRS FINANCIAL MODEL TABLES", level=1)

    ext_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY22A..FY31E
    # Condensed to 8 key columns (FY22A, FY23A, FY24A, FY25A, LTM/Q3'26, FY26E, FY27E, FY31E) so tables fit cleanly inside 7.1" margins!
    a_cols = [2, 3, 4, 5, 6, 7, 8, 12]
    a_hdrs_is = ["Consolidated IFRS Income Statement ($M)"] + [ws_is.cell(5, c).value for c in a_cols]
    a_rows_is = [
        ["Revenues"] + [fmt_m(ws_is.cell(6, c).value) for c in a_cols],
        ["Direct Costs (ex-D&A)"] + [fmt_m(ws_is.cell(7, c).value) for c in a_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_is.cell(8, c).value) for c in a_cols],
        ["Other Income & Gains"] + [fmt_m(ws_is.cell(9, c).value) for c in a_cols],
        ["Equity Accounted Income (incl. BWS)"] + [fmt_m(ws_is.cell(10, c).value) for c in a_cols],
        ["Interest — Corporate Recourse"] + [fmt_m(ws_is.cell(11, c).value) for c in a_cols],
        ["Interest — Non-Recourse Subs"] + [fmt_m(ws_is.cell(12, c).value) for c in a_cols],
        ["Corporate Costs & Fair Value Marks"] + [fmt_m((ws_is.cell(13, c).value or 0)+(ws_is.cell(14, c).value or 0)) for c in a_cols],
        ["Income Before Taxes (EBT)"] + [fmt_m(ws_is.cell(15, c).value) for c in a_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(16, c).value) for c in a_cols],
        ["Consolidated Net Income"] + [fmt_m(ws_is.cell(17, c).value) for c in a_cols],
        ["Less: Non-Controlling Interests"] + [fmt_m(ws_is.cell(18, c).value) for c in a_cols],
        ["Net Income Attributable to BN Parent"] + [fmt_m(ws_is.cell(19, c).value) for c in a_cols],
        ["Diluted Shares (Post-Split, M)"] + [f"{ws_is.cell(21, c).value:,.1f}" for c in a_cols],
        ["IFRS Diluted EPS ($/sh)"] + [fmt_ps(ws_is.cell(22, c).value) for c in a_cols],
    ]
    add_styled_table(doc, a_hdrs_is, a_rows_is, highlight_rows={0, 10, 12, 14}, font_size=7.0,
                     caption="Table A-1: Consolidated IFRS Statement of Operations (FY2022A–FY2031E Base Case)",
                     source="Audited FY2022–FY2025 Form 40-F, Q3 2026 Form 6-K, BN Financial Model (Income Statement tab) [ASSUMPTION].")

    a_hdrs_bs = ["Consolidated IFRS Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in a_cols]
    a_rows_bs = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in a_cols],
        ["Other Financial Assets"] + [fmt_m(ws_bs.cell(7, c).value) for c in a_cols],
        ["Equity Accounted Investments (incl. BWS)"] + [fmt_m(ws_bs.cell(11, c).value) for c in a_cols],
        ["Investment Properties"] + [fmt_m(ws_bs.cell(12, c).value) for c in a_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in a_cols],
        ["Goodwill & Intangible Assets"] + [fmt_m((ws_bs.cell(14, c).value or 0)+(ws_bs.cell(15, c).value or 0)) for c in a_cols],
        ["All Other Assets (AR, Inv, HFS, DTA)"] + [fmt_m(sum(ws_bs.cell(r, c).value or 0 for r in [8, 9, 10, 16])) for c in a_cols],
        ["Total Consolidated Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in a_cols],
        ["Corporate Borrowings (Recourse)"] + [fmt_m(ws_bs.cell(22, c).value) for c in a_cols],
        ["Non-Recourse Borrowings (Managed)"] + [fmt_m(ws_bs.cell(24, c).value) for c in a_cols],
        ["All Other Liabilities (AP, DTL, HFS, Sub Eq)"] + [fmt_m(sum(ws_bs.cell(r, c).value or 0 for r in [21, 23, 25, 26])) for c in a_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(27, c).value) for c in a_cols],
        ["Preferred Equity (Perpetual)"] + [fmt_m(ws_bs.cell(31, c).value) for c in a_cols],
        ["Common Equity (BN Shareholders)"] + [fmt_m(ws_bs.cell(32, c).value) for c in a_cols],
        ["Non-Controlling Interests"] + [fmt_m(ws_bs.cell(33, c).value) for c in a_cols],
        ["Total Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in a_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [fmt_ps(ws_bs.cell(40, c).value) for c in a_cols],
    ]
    add_styled_table(doc, a_hdrs_bs, a_rows_bs, highlight_rows={7, 8, 13, 15, 16}, font_size=7.0,
                     caption="Table A-2: Consolidated IFRS Balance Sheet & Accounting Check (FY2022A–FY2031E Base Case)",
                     source="Audited FY2022–FY2025 Form 40-F, Q3 2026 Form 6-K, BN Financial Model (Balance Sheet tab; Balance Check = $0.00 every period).")

    a_hdrs_cf = ["Consolidated IFRS Cash Flow ($M)"] + [ws_cf.cell(5, c).value for c in a_cols]
    a_rows_cf = [
        ["Cash Flow from Operating Activities (CFO)"] + [fmt_m(ws_cf.cell(12, c).value) for c in a_cols],
        ["  incl. Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in a_cols],
        ["  incl. Share-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in a_cols],
        ["Capital Expenditures (PP&E Additions)"] + [fmt_m(ws_cf.cell(13, c).value) for c in a_cols],
        ["Cash Flow from Investing Activities (CFI)"] + [fmt_m(ws_cf.cell(17, c).value) for c in a_cols],
        ["Cash Flow from Financing Activities (CFF)"] + [fmt_m(ws_cf.cell(24, c).value) for c in a_cols],
        ["  incl. Common & Preferred Distributions"] + [fmt_m(ws_cf.cell(22, c).value) for c in a_cols],
        ["  incl. Common Share Repurchases"] + [fmt_m(ws_cf.cell(23, c).value) for c in a_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(ws_cf.cell(27, c).value) for c in a_cols],
        ["Cash Tie-Out Check (CF - BS Cash)"] + [fmt_ps(ws_cf.cell(28, c).value) for c in a_cols],
    ]
    add_styled_table(doc, a_hdrs_cf, a_rows_cf, highlight_rows={0, 4, 5, 8, 9}, font_size=7.0,
                     caption="Table A-3: Consolidated IFRS Cash Flow Summary & Tie-Out Check (FY2022A–FY2031E Base Case)",
                     source="Audited FY2022–FY2025 Form 40-F, Q3 2026 Form 6-K, BN Financial Model (Cash Flow Statement tab; Tie-Out = $0.00).")

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    add_body_p(doc, "All historical financials, segment disclosures, ownership counts, governance facts, and market prices in this report were verified directly from primary SEC EDGAR filings (CIK 0001001085), official Brookfield Investor Relations disclosures, and Yahoo Finance (yfinance) market feeds:")

    refs = [
        ("Q3 2026 Form 6-K Interim Report (Period Ended Sep 30, 2026; filed 2026-11-16)", "https://www.sec.gov/Archives/edgar/data/1001085/000100108526000030/a2026-q3bninterimreport.htm"),
        ("Q3 2026 Earnings Release Form 6-K (filed 2026-11-12)", "https://www.sec.gov/Archives/edgar/data/1001085/000117184326007374/exh_991.htm"),
        ("Q3 2026 Brookfield Corporation Supplemental Information (2026-11-12)", "https://bn.brookfield.com/sites/brookfield-bn-v2/files/Brookfield-BN-IR-V2/2026/Q3/2026-q3-bn-supplemental.pdf"),
        ("FY2025 Annual Report Form 40-F (Year Ended Dec 31, 2025; filed 2026-03-18)", "https://www.sec.gov/Archives/edgar/data/1001085/000100108526000006/bn-20251231_d2.htm"),
        ("FY2025 Annual Information Form (AIF — Exhibit 99.1 to Form 40-F; filed 2026-03-18)", "https://www.sec.gov/Archives/edgar/data/1001085/000100108526000006/a2025-40xfex991aif.htm"),
        ("FY2023 Annual Report Form 40-F (Audited FY2022–FY2023 Comparative Tables; filed 2024-03-19)", "https://www.sec.gov/Archives/edgar/data/1001085/000100108524000007/bn-20231231_d2.htm"),
        ("Form 6-K Senior Notes Offering ($600M 5.650% Notes due 2031; filed 2026-09-21)", "https://www.sec.gov/Archives/edgar/data/1001085/000117184326006141/exh_991.htm"),
        ("Brookfield Corporation 2026 Investor Day Presentation (2026-09-23)", "https://bn.brookfield.com/sites/brookfield-bn-v2/files/brookfield-bn/events-news/investor-day/bn-ir-day-presentation-2026.pdf"),
        ("BN & BWS Corporate Simplification Board Approval Release (2026-05-26)", "https://bnt.brookfield.com/press-releases/brookfield-corporation-and-brookfield-wealth-solutions-receive-board-approval"),
        ("SEC EDGAR Company Search — Brookfield Corporation (CIK 0001001085)", "https://www.sec.gov/edgar/browse/?CIK=0001001085"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3)
        b_r = p.add_run("• ")
        b_r.bold = True
        b_r.font.name = "Calibri"
        b_r.font.size = Pt(9.0)
        b_r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_body_p(doc,
        "Market Data: Yahoo Finance (yfinance) verified daily closing prices, 52-week ranges, 3-for-2 stock-split history (2025-10-10), 60-month beta "
        "regression (BN vs. ^GSPC), spot 10-Year US Treasury yield (^TNX = 4.936% on 2026-11-27), affiliate prices (BAM $53.56, BIP $45.88, BEP $31.35, "
        "BBUC $28.91), and 8-peer trading multiples (BX, KKR, APO, ARES, BAM, BRK-B, CG, TPG).",
        size=8.8
    )

    # ==========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # ==========================================================================
    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)

    discs = [
        "**Draft Status & Internal Review Notice:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. It has not been approved for external client distribution, publication, or solicitation, and remains subject to supervisory research review and final analyst sign-off.",
        "**Not Investment Advice:** Nothing contained in this draft report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any securities transaction. Past performance (including Brookfield Corporation's historical 15%+ annualized return track record) is not indicative of future results.",
        "**IFRS vs. Non-IFRS & Forward Assumptions Disclosure:** Historical GAAP/IFRS figures are extracted from audited Form 40-F and unaudited Form 6-K filings prepared under IFRS Accounting Standards (transitioning to U.S. GAAP effective January 1, 2027). Distributable Earnings (DE), Economic DE (SBC-expensed), Fee-Related Earnings (FRE), Distributable Operating Earnings (DOE), and Plan Value / SOTP NAV are non-IFRS analytical metrics reconciled explicitly to IFRS Net Income and Common Equity herein. All forward financial projections, growth rates, SOTP haircuts, HoldCo discounts, discount rates (Ke), and terminal growth assumptions are analyst estimates tagged [ASSUMPTION] and carry material uncertainty.",
        "**Rating Scale Definition:** Standardized institutional 12-month expected total return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for d_txt in discs:
        add_bullet_p(doc, d_txt, marker="▪ ", size=8.5, space_after=3.5)

    # Sign-Off Table
    sign_hdrs = ["Role", "Name / Status", "Date"]
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "[DATE — 2026-11-30]"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", "[PENDING]"],
        ["Compliance / Draft Classification", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", "2026-11-30"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, right_align_from=3, font_size=8.3,
                     caption="Internal Research Review & Sign-Off Block")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {FIG_COUNTER} embedded 300 DPI figures.")


if __name__ == "__main__":
    build_report()
