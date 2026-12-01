#!/usr/bin/env python3
"""Programmatically assemble the institutional Initiating Coverage DOCX report for Insulet Corporation (NASDAQ: PODD).

Integrates:
  - Task 1 prose (PODD_Research_Document_2026-11-30.md)
  - Task 2 & 3 Excel tables read from recalculated PODD_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 3 valuation analysis & scenarios
  - Task 4 25 institutional 300 DPI PNG charts (sized <= 6.0 inches)
  - Mandatory Appendices (Extended Tables, Hyperlinked Data Sources, Disclosures & Important Disclaimers)

Zero raw markdown tokens left in rendered prose.
"""

from __future__ import annotations

import re
from pathlib import Path

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
PODD_DIR = REPO_ROOT / "research" / "companies" / "PODD"
MODEL_PATH = PODD_DIR / "models" / "PODD_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = PODD_DIR / "reports" / "PODD_Research_Document_2026-11-30.md"
VALUATION_MD = PODD_DIR / "reports" / "PODD_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = PODD_DIR / "reports" / "charts"
OUT_DOCX = PODD_DIR / "reports" / "PODD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
PALE_HEX = "F4F7FB"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF") -> None:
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


def clean_md_escapes(text: str) -> str:
    # Remove markdown dollar escapes and backticks cleanly
    text = text.replace(r"\$", "$").replace("`", "")
    # Strip markdown links [label](url) -> label (urls placed cleanly in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    return text


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Render inline **bold** and *italic* segments into native Word runs with zero raw markdown tokens."""
    text = clean_md_escapes(text)
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            bold = True
            content = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            italic = True
            content = tok[1:-1]
        # Strip any stray markdown asterisks
        content = content.replace("**", "").replace("*", "")
        run = p.add_run(content)
        run.font.name = "Calibri"
        run.font.size = Pt(base_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = base_color


def add_p(doc, text: str, *, size: float = 9.5, space_after: float = 4.5, space_before: float = 0.0, color=DARK_RGB, bold: bool = False, italic: bool = False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold or italic:
        r = p.add_run(clean_md_escapes(text).replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    else:
        add_formatted_runs(p, text, base_size=size, base_color=color)
    return p


def add_h1(doc, text: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    # Bottom border under H1
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_bullet(doc, text: str, marker: str = "• ", size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.font.name = "Calibri"
    mr.font.size = Pt(size)
    mr.font.bold = True
    mr.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *, title: str | None = None, source: str | None = None, font_size: float = 8.0, highlight_rows: set[int] | None = None, bold_rows: set[int] | None = None):
    highlight_rows = highlight_rows or set()
    bold_rows = bold_rows or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_escapes(str(h)).replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_vals in enumerate(rows):
        is_hl = i in highlight_rows
        is_bold = i in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (PALE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = tbl.cell(i + 1, j)
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = clean_md_escapes(str(val)).replace("**", "").replace("*", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or (j == 0 and is_bold)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GRAY_RGB


def fmt_num(v, kind="usd"):
    if v is None:
        return "-"
    if isinstance(v, str):
        return v
    if kind == "usd":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "usd_int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "price":
        return f"${v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "sh":
        return f"{v:.2f}"
    return str(v)


def parse_research_sections(md_text: str) -> dict[str, list[str]]:
    """Split Task 1 markdown into numbered top-level sections 1..9."""
    sections: dict[str, list[str]] = {}
    cur = None
    for ln in md_text.splitlines():
        m = re.match(r"^##\s+(\d+\.\s+.+)$", ln.strip())
        if m:
            cur = m.group(1).strip()
            sections[cur] = []
        elif cur is not None:
            sections[cur].append(ln)
    return sections


def render_markdown_lines(doc, lines: list[str]) -> None:
    """Convert clean Task 1 markdown paragraphs, subheadings, bullets, and tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].rstrip()
        s = ln.strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("#### "):
            add_h3(doc, clean_md_escapes(s[5:]))
            i += 1
            continue
        if s.startswith("### "):
            add_h2(doc, clean_md_escapes(s[4:]))
            i += 1
            continue
        # Markdown table
        if s.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in s.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, trows, font_size=7.6)
            continue
        # Bullet or numbered list
        m_b = re.match(r"^[-*]\s+(.+)$", s)
        m_n = re.match(r"^(\d+\.)\s+(.+)$", s)
        if m_b:
            add_bullet(doc, m_b.group(1), marker="• ")
            i += 1
            continue
        if m_n:
            add_bullet(doc, m_n.group(2), marker=f"{m_n.group(1)} ")
            i += 1
            continue
        # Normal paragraph (coalesce consecutive plain lines)
        para_parts = [s]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("---") or re.match(r"^([-*]|\d+\.)\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        txt = " ".join(para_parts)
        if txt.startswith("*(") and txt.endswith(")*"):
            add_p(doc, txt[1:-1], size=8.2, italic=True, color=GRAY_RGB)
        else:
            add_p(doc, txt, size=9.5)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = docx.Document()

    # Configure page setup (Letter, 0.75" margins -> 7.0" usable width; charts capped at <=6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running header (light gray)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("INSULET CORPORATION (NASDAQ: PODD) — INITIATING COVERAGE | DRAFT FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = GRAY_RGB

        # Running footer with Draft Notice + Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.0)
        r1.font.color.rgb = GRAY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        r2 = ftr.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.0)
        r2.font.color.rgb = GRAY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_bg(bc, "FFF3CD")
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) — NOT FOR EXTERNAL DISTRIBUTION")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Title Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    set_cell_bg(mc0, NAVY_HEX)
    set_cell_bg(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=90, bottom=90, left=110, right=60)
    set_cell_margins(mc1, top=90, bottom=90, left=60, right=110)
    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r_tag = p0.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
    r_tag.font.name = "Calibri"
    r_tag.font.size = Pt(9.0)
    r_tag.font.bold = True
    r_tag.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = p0.add_run("Insulet Corporation (NASDAQ: PODD)")
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(17.5)
    r_co.font.bold = True
    r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p0b = mc0.add_paragraph()
    p0b.paragraph_format.space_after = Pt(0)
    r_sub = p0b.add_run("Medical Technology / Diabetes Care  |  SEC CIK: 0001145197  |  Date: November 30, 2026")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(8.5)
    r_sub.font.color.rgb = RGBColor(0xE0, 0xEB, 0xF5)

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r_rat = p1.add_run("RATING: BUY\n")
    r_rat.font.name = "Calibri"
    r_rat.font.size = Pt(16.0)
    r_rat.font.bold = True
    r_rat.font.color.rgb = RGBColor(0x90, 0xEE, 0x90)
    r_pt = p1.add_run("12-Month Target Price: $231.00\n")
    r_pt.font.name = "Calibri"
    r_pt.font.size = Pt(11.5)
    r_pt.font.bold = True
    r_pt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r_up = p1.add_run("Current Price (Nov 27): $138.90  |  Upside: +66.3%")
    r_up.font.name = "Calibri"
    r_up.font.size = Pt(8.8)
    r_up.font.color.rgb = RGBColor(0xE0, 0xEB, 0xF5)

    # Headline Hook
    add_p(doc, "Tubeless Category Leader Mispriced After Temporary 2026 Quality & Governance Overhang; Initiate at Buy ($231 Target)",
          size=11.0, bold=True, color=NAVY_RGB, space_before=6, space_after=4)

    # Market Data Strip (Compact 4-col key-value table)
    kv_rows = [
        ["Prepared For Review By", "[ANALYST NAME — REVIEW REQUIRED]", "52-Week Trading Range", "$126.40 – $325.00"],
        ["Market Data Anchor", "November 27, 2026 (NASDAQ Close)", "Market Capitalization", f"${ws_dcf['C10'].value:,.1f}M (69.97M Diluted Sh.)"],
        ["Latest Reported Quarter", "Q3 2026 (Ended Sept 30, 2026)", "Enterprise Value / Net Debt", f"${ws_dcf['C16'].value:,.1f}M / ${ws_dcf['C17'].value:,.1f}M"],
        ["WACC / Terminal Growth (g)", "9.70% / 3.00% (Rf: 4.94%, β: 1.05)", "Bear / Base / Bull Targets", "$160.20 / $231.36 / $299.11"],
    ]
    kv_tbl = doc.add_table(rows=len(kv_rows), cols=4)
    kv_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(kv_tbl, color="D9E1F2")
    for i, rvals in enumerate(kv_rows):
        for j, v in enumerate(rvals):
            c = kv_tbl.cell(i, j)
            set_cell_bg(c, SUBHDR_HEX if j in (0, 2) else "FFFFFF")
            set_cell_margins(c, top=28, bottom=28, left=55, right=55)
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(v)
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.bold = j in (0, 2)
            r.font.color.rgb = NAVY_RGB if j in (0, 2) else DARK_RGB

    # 4 Quantified Square Bullets
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(1)
    add_bullet(doc, "**Dislocated Valuation Despite +25% Operational Momentum:** Shares fell 57.3% from their $325.00 52-week high following March/May 2026 voluntary cannula MDCs ($32.2M net 9M'26 cost), the July 2026 Hu v. Insulet class action, and CFO transition optics. Yet 9M 2026 revenue surged +25.0% YoY ($2,405.4M), Q3 GAAP gross margin hit 75.1%, and management reaffirmed FY2026 guidance (+22%–23% GAAP revenue) on Nov 24 while launching a $1.0B buyback ($400M planned in Q4'26).", marker="■ ", size=8.8)
    add_bullet(doc, "**Wide Tubeless & Pharmacy-Channel Moat (>90% Recurring Revenue):** Omnipod 5's disposable, zero-upfront-cost pharmacy model (86% global intermediary mix) and dual-CGM breadth (Dexcom G6/G7 + Abbott Libre 2 Plus/3 Plus) drive ~72%–75% GAAP gross margins—~1,500 bps above tubed pump rivals (TNDM 56.6%, MMED 57.0%, BBNX 58.6%).", marker="■ ", size=8.8)
    add_bullet(doc, "**Secular Type 2 & International Runway + Self-Help Leverage:** With <10% pump penetration across ~6M insulin-intensive T2D patients and ~25% in international T1D, we project revenue compounding at 14.6% CAGR (FY25A–FY31E) to $6.13B, expanding GAAP EBIT margin from 17.5% (FY25A) to 23.0% (FY27E) and 30.0% (FY31E) [ASSUMPTION].", marker="■ ", size=8.8)
    add_bullet(doc, "**Compelling Asymmetric Risk/Reward ($231 Target, +66.3%):** Blending Perpetuity DCF ($236.97 at 9.70% WACC, 3.00% g, SBC strictly expensed; 50% wt), FY27E EV/EBITDA Comps ($223.68 at 15.5x; 30% wt), and FY27E EV/Rev Comps ($228.84 at 4.2x; 20% wt) yields $231.00 (+66.3%), backed by a $230.68 probability-weighted target and $130.51 Bear DCF floor (-6.0%).", marker="■ ", size=8.8)

    # Compact Figure 1 Stock Chart on Page 1 (sized so entire Financial Summary table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — Insulet (PODD) 2-Year Share Price Performance vs. S&P 500 & $231 Target",
              "Yahoo Finance closing prices through 2026-11-27; Valuation Summary.", width_in=4.10)

    # Page 1 Compact Financial Summary Table (FY24A-FY28E)
    p1_cols = [3, 4, 6, 7, 8]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, ex. EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_num(ws_is.cell(5, c).value, "usd") for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_num(ws_is.cell(6, c).value, "pct") for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_num(ws_is.cell(9, c).value, "pct") for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_num(ws_is.cell(15, c).value, "usd") for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_num(ws_is.cell(33, c).value, "usd") for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_num(ws_is.cell(29, c).value, "price") for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_num(ws_cf.cell(30, c).value, "usd") for c in p1_cols],
        ["EV / GAAP EBITDA (at Spot)"] + [fmt_num(ws_dcf["C16"].value / ws_is.cell(33, c).value, "mult") for c in p1_cols],
        ["P / E (GAAP Diluted, at Spot)"] + [fmt_num(ws_dcf["C7"].value / ws_is.cell(29, c).value, "mult") for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, font_size=7.4, bold_rows={0, 4, 5, 6},
                     source="FY2025 Form 10-K, Q3 2026 Form 10-Q, and PODD Financial Model (FY2026E–FY2028E [ASSUMPTION]).")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_p(doc, "(Table of Contents fields are populated dynamically upon Word / LibreOffice PDF export.)", size=8.2, italic=True, color=GRAY_RGB, space_before=6)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & KEY RISKS")

    add_p(doc, "We initiate coverage of **Insulet Corporation (NASDAQ: PODD)** with a **Buy** rating and a **12-month Price Target of $231.00** (unrounded: $231.36), representing **+66.3% upside** from the November 27, 2026 closing price of $138.90. Over the past nine months, Insulet's valuation has compressed by more than 57% from its $325.00 52-week high due to three intersecting headwinds: two voluntary cannula medical device corrections (MDCs) issued in March and May 2026, a subsequent July 2026 putative securities class action (Hu v. Insulet Corporation), and optics around C-suite turnover (two CFO transitions in 15 months following the April 2025 CEO transition). Yet our comprehensive audit of Insulet's primary SEC filings, Q3 2026 operational print, manufacturing capacity roadmap, and clinical pipeline demonstrates that the company's underlying franchise remains intact—and in several dimensions is accelerating.")

    add_h2(doc, "Four Core Pillars of Our Buy Thesis")
    add_bullet(doc, "**Pillar 1 — Category-Defining Tubeless & Pharmacy-Channel Moat (>90% Recurring Consumables):** Insulet's disposable Omnipod 5 platform eliminates external tubing and $4,000–$6,000 upfront DME hardware lock-ins, capturing 86% of global product sales through intermediary/pharmacy channels (FY2025 Form 10-K). Its automated manufacturing footprint (Acton, MA; Johor, Malaysia; Costa Rica under construction) yields **71.9% LTM GAAP gross margins** (75.1% in Q3 2026)—a ~1,500 bps structural margin advantage over tubed rivals Tandem (56.6%), MiniMed (57.0%), and Beta Bionics (58.6%).")
    add_bullet(doc, "**Pillar 2 — Massive Underpenetrated Type 2 & International Runway:** Across its 25 served countries, Insulet addresses ~6 million Type 1 and ~6 million insulin-intensive Type 2 patients (plus ~3 million U.S. basal-only Type 2 patients), yet insulin pump penetration remains only ~40% in U.S. Type 1, ~25% in international Type 1, and <10% in insulin-intensive Type 2 (FY2025 Form 10-K). Following August 2024 FDA Type 2 clearance and expanded European/APAC sensor launches (Dexcom G7 + Abbott FreeStyle Libre 3 Plus across 10 international markets), International Omnipod surged **+40.8% YoY** in 9M 2026 while U.S. Omnipod expanded **+20.6% YoY** (Q3 2026 Form 10-Q).")
    add_bullet(doc, "**Pillar 3 — Margin Inflection, De-Risked Balance Sheet & $1.0B Capital Return:** Following the 2025 retirement of $800M in convertible notes and the September 2026 credit refinancing ($475M TLB repriced to SOFR+1.75%, undrawn revolver upsized to $750M), Insulet carries modest net leverage (~0.5x LTM EBITDA) and authorized a **$1.0 billion share repurchase program** on November 4, 2026 ($400M planned in Q4 2026, retiring ~4% of shares at trough multiples). Combined with gross margin expansion toward 75.0% and SG&A leverage post-2026 sales expansion, we model GAAP EBIT margin expanding from 17.5% (FY25A) to **30.0% (FY31E)** [ASSUMPTION].")
    add_bullet(doc, "**Pillar 4 — Next-Gen Innovation Pipeline (Omnipod 6 & Fully Closed-Loop Type 2) Counters GLP-1 & Competitive Fears:** Enrollment completed in Q3 2026 for both **STRIVE2** (Omnipod 6) and **EVOLVE** (fully closed-loop Type 2 AID eliminating mealtime bolusing), while **EVOLUTION 3** data presented at EASD 2026 confirmed that Type 2 adults already using GLP-1 RAs and CGMs achieve meaningful additional Time-in-Range gains on Insulet's fully closed-loop Pod.")

    add_h2(doc, "Balanced View: Disconfirming Evidence & Bear Case Risks")
    add_p(doc, "Analytical objectivity requires weighing legitimate bear arguments carefully. First, the March and May 2026 voluntary cannula MDCs ($37.0M initial accrual, net $26.3M after $10.7M reversals; $32.2M total 9M'26 MDC impact) demonstrated that high-speed Pod automation carries non-zero quality execution risk—and triggered the Hu v. Insulet securities class action (motion to dismiss due February 15, 2027). Second, U.S. Omnipod YoY growth moderated from +27.2% in FY2025 to +14.7% in Q3 2026, raising investor questions about near-term Type 2 onboarding velocity, GLP-1 delay of Type 2 insulin progression, and intensifying competition from Tandem Mobi/Sigi, MiniMed Group (MMED), Beta Bionics (BBNX), and Sequel Med Tech (twiist). Third, incoming CFO Todd Trapp (effective December 7, 2026) marks Insulet's third CFO in 15 months, while 9M 2026 working capital absorption (-$282.6M AR and inventory build) temporarily compressed 9M FCF to $211.7M. Even incorporating these risks conservatively in our Bear Case (10.4% Rev CAGR, 22.7% terminal EBIT margin), our Bear DCF yields **$130.51/share** (-6.0% downside)—confirming that the market at $138.90 is already pricing in near-bear fundamentals.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & COMPETITIVE LANDSCAPE")

    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    sections = parse_research_sections(res_text)

    chart_inserts = {
        "2. COMPANY HISTORY": ("chart_06_company_milestones_timeline.png", "Figure 6 — Insulet Corporation: 26-Year Strategic & Product Timeline (2000–2026)", "FY2025 Form 10-K, Q3 2026 Earnings Release, and SEC Form 8-K filings."),
        "5. CUSTOMERS & GO-TO-MARKET": ("chart_18_distributor_concentration_ppe.png", "Figure 18 — Distribution Concentration (9M 2026) & Global Manufacturing PP&E Footprint", "Q3 2026 Form 10-Q (Notes 2 and 12) and FY2025 Form 10-K (Note 3)."),
        "7. COMPETITIVE LANDSCAPE": ("chart_17_competitive_positioning_matrix.png", "Figure 17 — Competitive Positioning: Revenue Growth vs. Gross Margin (Bubble = Market Cap)", "Yahoo Finance (peers_yf.json, 2026-11-30); PODD per Q3 2026 10-Q & FY2026E guidance."),
        "8. MARKET OPPORTUNITY (TAM)": ("chart_16_diabetes_tam_penetration.png", "Figure 16 — Global Addressable Diabetes Market (~15M Patients) & Pump Penetration Runway", "FY2025 Form 10-K Item 1 (disclosed patient pools & T1D penetration; T2D [ASSUMPTION])."),
    }

    for sec_title, sec_lines in sections.items():
        if sec_title.startswith("10."):
            continue  # Data Sources goes cleanly into Appendix B with clickable hyperlinks!
        add_h2(doc, f"2.{sec_title}")
        render_markdown_lines(doc, sec_lines)
        if sec_title in chart_inserts:
            fn, cap, src = chart_inserts[sec_title]
            add_chart(doc, fn, cap, src)
        if sec_title == "7. COMPETITIVE LANDSCAPE":
            add_chart(doc, "chart_19_peer_relative_stock_performance.png", "Figure 19 — 2-Year Indexed Stock Performance: PODD vs. Diabetes & MedTech Peers",
                      "Yahoo Finance daily closing prices (peer_prices_2y.json) through 2026-11-27.")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance (FY2023A – LTM Q3 2026A)")
    add_p(doc, "Insulet has delivered one of the strongest organic compounding profiles in medical technology over the past three years. Consolidated revenue expanded from **$1,697.1M** in FY2023 to **$2,071.6M** in FY2024 (+22.1% YoY) and **$2,708.1M** in FY2025 (+30.7% YoY), driven by rapid U.S. Omnipod 5 adoption (+27.2% in FY25) and surging International Omnipod rollouts (+44.1% in FY25). Through the first nine months of FY2026, total revenue climbed **+25.0% YoY** (+23.8% constant currency) to **$2,405.4M**, bringing **LTM Q3 2026 revenue to $3,189.3M** (Q3 2026 Form 10-Q). Crucially, GAAP gross margin expanded +330 bps from 68.3% (FY23A) to 71.6% (FY25A) and reached a record **75.1%** in Q3 2026 (74.2% adjusted; 71.7% GAAP / 72.8% adjusted for 9M 2026 after absorbing $26.4M net COGS charges from the March and May 2026 voluntary cannula MDCs). Operating leverage pushed GAAP operating margin up +450 bps from 13.0% (FY23A) to 17.5% (FY25A) and **22.5% in Q3 2026** (18.4% LTM Q3'26A).")

    # Revenue Disaggregation Table
    rev_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    rev_hdr = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_rows = [
        ["U.S. Omnipod"] + [fmt_num(ws_rev.cell(6, c).value, "usd") for c in rev_cols],
        ["  YoY Growth (%)"] + [fmt_num(ws_rev.cell(7, c).value, "pct") for c in rev_cols],
        ["International Omnipod"] + [fmt_num(ws_rev.cell(9, c).value, "usd") for c in rev_cols],
        ["  YoY Growth (%)"] + [fmt_num(ws_rev.cell(10, c).value, "pct") for c in rev_cols],
        ["Total Omnipod Products"] + [fmt_num(ws_rev.cell(12, c).value, "usd") for c in rev_cols],
        ["Drug Delivery"] + [fmt_num(ws_rev.cell(15, c).value, "usd") for c in rev_cols],
        ["Total Consolidated Revenue"] + [fmt_num(ws_rev.cell(18, c).value, "usd") for c in rev_cols],
        ["  Total YoY Growth (%)"] + [fmt_num(ws_rev.cell(19, c).value, "pct") for c in rev_cols],
        ["United States (Geography)"] + [fmt_num(ws_rev.cell(22, c).value, "usd") for c in rev_cols],
        ["International (Geography)"] + [fmt_num(ws_rev.cell(24, c).value, "usd") for c in rev_cols],
        ["Reconciliation Check (Prod - Geo)"] + [fmt_num(ws_rev.cell(27, c).value, "usd") for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdr, rev_rows, title="Table 1 — Disaggregated Revenue by Product Line & Geography (FY2023A–FY2031E)",
                     font_size=7.0, highlight_rows={6}, bold_rows={4, 6, 10},
                     source="FY2025 Form 10-K Note 4, Q3 2026 Form 10-Q Note 2, and Revenue Model tab [ASSUMPTION] for FY2026E–FY2031E.")

    add_chart(doc, "chart_02_revenue_growth_trajectory.png", "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and PODD Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Product Line Stacked Area (FY2023A–FY2031E)",
              "FY2025 Form 10-K Note 4, Q3 2026 Form 10-Q Note 2, and Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography & International Mix Expansion (FY2023A–FY2031E)",
              "FY2025 Form 10-K Note 3, Q3 2026 Form 10-Q Note 12, and Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_05_quarterly_revenue_progression.png", "Figure 5 — Quarterly Revenue Progression & YoY Momentum (Q1 2025A–Q3 2026A)",
              "Insulet Q1, Q2, and Q3 2026 Form 10-Qs (Note 2) and FY2025 Form 10-K.")

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2026E – FY2031E) [ASSUMPTION]")
    add_p(doc, "Our Base Case model anchors FY2026E tightly to management's reaffirmed November 4 / November 24, 2026 guidance (total GAAP revenue growth +22%–23%, U.S. Omnipod +17.5%–18.5%, International Omnipod +35%–36% GAAP, Drug Delivery ~-40%) and projects gradual, disciplined growth moderation through FY2031E:")
    add_bullet(doc, "**Revenue Drivers:** U.S. Omnipod grows +18.0% in FY26E ($2,265.4M), tapering steadily to +15.5% (FY27E), +13.5% (FY28E), +11.5% (FY29E), +10.0% (FY30E), and +8.5% (FY31E; $3,952.0M) as Type 2 commercial execution and Omnipod 6 / FCL (T2) launches offset competitive entrants and GLP-1 drag [ASSUMPTION]. International Omnipod grows +35.5% in FY26E ($1,022.1M), moderating to +24.0% (FY27E) and +10.5% by FY31E ($2,165.5M, reaching 35.3% of total revenue). Drug Delivery stabilizes at ~$17.5M. Consolidated revenue reaches **$6,134.9M in FY2031E (14.6% 6-year CAGR)**.")
    add_bullet(doc, "**Gross Margin & Operating Leverage:** GAAP gross margin expands from 71.6% (FY25A) to **72.4% (FY26E)** (absorbing 9M'26 MDC charges), **73.5% (FY27E)** as MDC costs roll off and Malaysia scale builds, reaching **75.0% by FY31E** as Costa Rica production ramps [ASSUMPTION]. R&D stays elevated at 11.0%–9.8% of revenue to fund Omnipod 6, EVOLVE, and Omnipod Discover, while SG&A scales from 43.0% (FY25A) to 39.7% (FY27E) and 35.2% (FY31E)—driving GAAP EBIT margin to **23.0% (FY27E)** and **30.0% (FY31E)**.")
    add_bullet(doc, "**SBC, Taxes & Share Repurchases:** Stock-based compensation (~2.5% of revenue tapering to 2.0%) is **strictly expensed** in GAAP EBIT, GAAP EBITDA, and DCF UFCF. Effective tax rate normalizes from 20.0% (9M'26A) to 20.5% (FY26E), 21.5% (FY27E), and 22.0% (FY28E–FY31E) [ASSUMPTION]. We model **$700M in FY26E buybacks** ($300M actual 9M'26A + $400M guided Q4'26E under the $1.0B authorization) and **$300M/year in FY27E–FY31E**, reducing diluted shares from 69.97M to ~64.9M by FY31E while keeping net cash positive from FY28E onward (zero revolver draws across all scenarios).")

    # Full Income Statement Table
    is_hdr = ["Income Statement ($M, ex. EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Total Revenue"] + [fmt_num(ws_is.cell(5, c).value, "usd") for c in rev_cols],
        ["Cost of Revenue"] + [fmt_num(ws_is.cell(7, c).value, "usd") for c in rev_cols],
        ["Gross Profit"] + [fmt_num(ws_is.cell(8, c).value, "usd") for c in rev_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_num(ws_is.cell(9, c).value, "pct") for c in rev_cols],
        ["R&D Expenses"] + [fmt_num(ws_is.cell(10, c).value, "usd") for c in rev_cols],
        ["SG&A Expenses"] + [fmt_num(ws_is.cell(12, c).value, "usd") for c in rev_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_num(ws_is.cell(15, c).value, "usd") for c in rev_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_num(ws_is.cell(16, c).value, "pct") for c in rev_cols],
        ["Net Interest & Other"] + [fmt_num(sum(float(ws_is.cell(r, c).value or 0) for r in (17, 18, 19, 20)), "usd") for c in rev_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_num(ws_is.cell(21, c).value, "usd") for c in rev_cols],
        ["Income Tax Expense / (Benefit)"] + [fmt_num(ws_is.cell(22, c).value, "usd") for c in rev_cols],
        ["GAAP Net Income"] + [fmt_num(ws_is.cell(24, c).value, "usd") for c in rev_cols],
        ["Diluted Shares (M)"] + [fmt_num(ws_is.cell(27, c).value, "sh") for c in rev_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_num(ws_is.cell(29, c).value, "price") for c in rev_cols],
        ["Memo: D&A"] + [fmt_num(ws_is.cell(32, c).value, "usd") for c in rev_cols],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_num(ws_is.cell(33, c).value, "usd") for c in rev_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_num(ws_is.cell(34, c).value, "pct") for c in rev_cols],
        ["Memo: Stock-Based Comp (SBC)"] + [fmt_num(ws_is.cell(35, c).value, "usd") for c in rev_cols],
        ["Memo: Adjusted EBITDA (Ex-SBC)"] + [fmt_num(ws_is.cell(36, c).value, "usd") for c in rev_cols],
    ]
    add_styled_table(doc, is_hdr, is_rows, title="Table 2 — Consolidated Income Statement & EBITDA Reconciliation (FY2023A–FY2031E)",
                     font_size=6.8, highlight_rows={6, 11, 15}, bold_rows={0, 2, 6, 11, 13, 15, 18},
                     source="FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION] for FY2026E–FY2031E.")

    add_chart(doc, "chart_07_gross_margin_expansion.png", "Figure 7 — GAAP Gross Profit & Structural Manufacturing Margin Expansion",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_08_operating_leverage_opex.png", "Figure 8 — Operating Expense Discipline & GAAP Operating Margin Inflection",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_ebitda_margin_reconciliation.png", "Figure 9 — GAAP EBITDA (SBC Strictly Expensed) vs. Adjusted EBITDA",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_trajectory.png", "Figure 10 — GAAP Diluted EPS Compounding & Share Count Reduction",
              "FY2025 Form 10-K and Income Statement tab ($1.0B buyback authorization) [ASSUMPTION].")

    add_h2(doc, "3.3 Cash Flow, Working Capital & Balance Sheet Integrity")
    add_p(doc, "Although 9M 2026 cash flow from operations ($325.7M) and free cash flow ($211.7M) were temporarily weighed down by a -$282.6M working capital build in accounts receivable (DSO rising to 78.9 days) and inventories (DIO reaching 225 days to buffer Malaysia/Costa Rica scaling and MDC replacements), we expect working capital intensity to normalize steadily (DSO tapering to 66 days, DIO to 178 days by FY31E). Combined with CapEx moderating from 7.1% of revenue (FY25A) and 6.5% (FY26E) toward 3.8% steady-state post-Costa Rica commissioning, **Levered Free Cash Flow expands nearly 4x from $384.3M (FY26E, 11.6% margin) to $1,518.4M (FY31E, 24.8% margin)**—transitioning Insulet from $377.7M net debt at Q3 2026 to **$3,150.6M net cash by FY31E** even after $1.9B of cumulative share repurchases [ASSUMPTION].")

    # Cash Flow Table
    cf_hdr = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_num(ws_cf.cell(6, c).value, "usd") for c in rev_cols],
        ["Depreciation & Amortization"] + [fmt_num(ws_cf.cell(7, c).value, "usd") for c in rev_cols],
        ["Stock-Based Compensation"] + [fmt_num(ws_cf.cell(8, c).value, "usd") for c in rev_cols],
        ["Other Non-Cash Items"] + [fmt_num(ws_cf.cell(9, c).value, "usd") for c in rev_cols],
        ["Changes in Working Capital (ΔNWC)"] + [fmt_num(ws_cf.cell(10, c).value, "usd") for c in rev_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_num(ws_cf.cell(11, c).value, "usd") for c in rev_cols],
        ["Capital Expenditures"] + [fmt_num(ws_cf.cell(14, c).value, "usd") for c in rev_cols],
        ["Capitalized Software & Other CFI"] + [fmt_num(ws_cf.cell(15, c).value, "usd") for c in rev_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_num(ws_cf.cell(16, c).value, "usd") for c in rev_cols],
        ["Net Debt Issuance / (Repayment)"] + [fmt_num(float(ws_cf.cell(18, c).value or 0) + float(ws_cf.cell(19, c).value or 0) + float(ws_cf.cell(20, c).value or 0), "usd") for c in rev_cols],
        ["Share Repurchases"] + [fmt_num(ws_cf.cell(21, c).value, "usd") for c in rev_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_num(ws_cf.cell(23, c).value, "usd") for c in rev_cols],
        ["Ending Cash & Equivalents"] + [fmt_num(ws_cf.cell(25, c).value, "usd") for c in rev_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_num(ws_cf.cell(30, c).value, "usd") for c in rev_cols],
        ["  Levered FCF Margin (%)"] + [fmt_num(ws_cf.cell(31, c).value, "pct") for c in rev_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, title="Table 3 — Consolidated Statement of Cash Flows & FCF Summary (FY2023A–FY2031E)",
                     font_size=6.8, highlight_rows={5, 13}, bold_rows={5, 8, 11, 12, 13},
                     source="FY2025 Form 10-K, Q3 2026 Form 10-Q, and Cash Flow Statement tab [ASSUMPTION].")

    # Balance Sheet Summary Table
    bs_hdr = ["Balance Sheet Summary ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_num(ws_bs.cell(6, c).value, "usd") for c in rev_cols],
        ["Accounts Receivable, net"] + [fmt_num(ws_bs.cell(7, c).value, "usd") for c in rev_cols],
        ["Inventories"] + [fmt_num(ws_bs.cell(8, c).value, "usd") for c in rev_cols],
        ["Total Current Assets"] + [fmt_num(ws_bs.cell(10, c).value, "usd") for c in rev_cols],
        ["PP&E, net"] + [fmt_num(ws_bs.cell(11, c).value, "usd") for c in rev_cols],
        ["Total Assets"] + [fmt_num(ws_bs.cell(16, c).value, "usd") for c in rev_cols],
        ["Total Current Liabilities"] + [fmt_num(ws_bs.cell(21, c).value, "usd") for c in rev_cols],
        ["Total Gross Debt (Curr + LT + Rev)"] + [fmt_num(ws_bs.cell(43, c).value, "usd") for c in rev_cols],
        ["Total Liabilities"] + [fmt_num(ws_bs.cell(26, c).value, "usd") for c in rev_cols],
        ["Total Stockholders' Equity"] + [fmt_num(ws_bs.cell(31, c).value, "usd") for c in rev_cols],
        ["Balance Check (Assets - L&E)"] + [fmt_num(ws_bs.cell(33, c).value, "usd") for c in rev_cols],
        ["Net Debt / (Net Cash)"] + [fmt_num(ws_bs.cell(44, c).value, "usd") for c in rev_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, title="Table 4 — Consolidated Balance Sheet & Net Debt Trajectory (FY2023A–FY2031E)",
                     font_size=6.8, highlight_rows={5, 10}, bold_rows={3, 5, 7, 8, 9, 10, 11},
                     source="FY2025 Form 10-K, Q3 2026 Form 10-Q, and Balance Sheet tab (0.00 balance check across all periods).")

    add_chart(doc, "chart_11_free_cash_flow_conversion.png", "Figure 11 — Cash Generation Profile: CFO, CapEx & Levered Free Cash Flow",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_cycle.png", "Figure 13 — Working Capital Cycle Efficiency: DSO, DIO & DPO",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_14_balance_sheet_net_debt.png", "Figure 14 — Balance Sheet Transformation: Net Cash Inflection by FY2028E",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_15_debt_maturity_profile.png", "Figure 15 — Debt Maturity Profile ($973.8M Principal) vs. $1.33B Total Liquidity",
              "Q3 2026 Form 10-Q Note 8, FY2025 Form 10-K Note 13, and Form 8-K (September 21, 2026).")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_p(doc, "To stress-test operating sensitivity across Type 2 adoption velocity, GLP-1 headwinds, competitive pricing, and Costa Rica/Malaysia manufacturing execution, we built a single workbook-wide Case selector (Scenarios!B4) toggling all 3-statement and DCF tabs simultaneously. Every scenario balances to 0.00 with zero revolver draws:")
    add_chart(doc, "chart_12_scenario_comparison_rev_ebit.png", "Figure 12 — Bear / Base / Bull Scenario Revenue Trajectories (FY2025A–FY2031E)",
              "PODD Financial Model Scenarios tab (verified live Case=1, Case=2, Case=3 toggles) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & 12-MONTH PRICE TARGET
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    add_p(doc, "We value Insulet using a disciplined, multi-methodology framework anchored on **Primary Perpetuity DCF (50% weight)**, **FY2027E EV / GAAP EBITDA Trading Comps (30% weight)**, and **FY2027E EV / Revenue Trading Comps (20% weight)**, cross-checked against Exit Multiple DCF (0% weight), FY2027E Forward P/E (0% weight), and our Bear/Base/Bull probability-weighted expected value. Because 11 months of FY2026 have elapsed as of November 27, 2026, our DCF explicitly discounts the five full forward fiscal years **FY2027E–FY2031E** to prevent double-counting FY2026 cash flows.")

    add_h2(doc, "4.1 Weighted Average Cost of Capital (WACC = 9.70%)")
    wacc_rows = [
        ["Risk-Free Rate (Rf)", fmt_num(ws_wacc["C6"].value, "pct2"), "10-Year U.S. Treasury (^TNX, 4.936%) close as of November 27, 2026"],
        ["Equity Beta (β)", f"{ws_wacc['C7'].value:.2f}", "Yahoo Finance 5-Year Monthly Beta vs. S&P 500 (peers_yf.json)"],
        ["Equity Risk Premium (ERP)", fmt_num(ws_wacc["C8"].value, "pct2"), "Institutional U.S. large-cap implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", fmt_num(ws_wacc["C9"].value, "pct2"), "4.94% + 1.05 × 5.00% = 10.19%"],
        ["Pre-Tax Cost of Debt (Kd)", fmt_num(ws_wacc["C12"].value, "pct2"), "Weighted YTM on 6.50% Notes due 2033 & swapped TLB (~5.22%) [ASSUMPTION]"],
        ["Marginal Tax Rate (t)", fmt_num(ws_wacc["C13"].value, "pct2"), "21.0% U.S. Federal + ~2.0% state net of federal benefit [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", fmt_num(ws_wacc["C14"].value, "pct2"), "6.20% × (1 - 23.00%) = 4.77%"],
        ["Gross Equity Weight (E / (E + D + P))", fmt_num(ws_wacc["C22"].value, "pct2"), f"Market Cap ${ws_wacc['C18'].value:,.1f}M / Total Gross Cap ${ws_wacc['C21'].value:,.1f}M"],
        ["Gross Debt Weight (D / (E + D + P))", fmt_num(ws_wacc["C23"].value, "pct2"), f"Gross Debt ${ws_wacc['C19'].value:,.1f}M (Excl. ASC 842 operating leases); Preferred = $0"],
        ["Weighted Average Cost of Capital (WACC)", fmt_num(ws_wacc["C30"].value, "pct2"), "90.99% × 10.19% + 9.01% × 4.77% = 9.70%"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     title="Table 5 — Gross-Capitalization WACC Build (As of November 27, 2026)",
                     font_size=8.0, highlight_rows={9}, bold_rows={3, 6, 9},
                     source="WACC tab of PODD_Financial_Model_2026-11-30.xlsx; Yahoo Finance (^TNX, beta); Q3 2026 Form 10-Q.")

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Build & Sensitivity Analysis")
    add_p(doc, "Our explicit 5-year Unlevered Free Cash Flow (UFCF) projections link directly from the 3-statement model with **Stock-Based Compensation strictly expensed** inside GAAP EBIT and NOPAT. Explicit UFCFs are discounted using the **mid-year convention** (t = 0.5, 1.5, 2.5, 3.5, 4.5), Perpetuity Growth Terminal Value (g = 3.00%) is consistently discounted at **mid-year N - 0.5 = 4.5**, and our Exit Multiple cross-check (13.0x FY31E GAAP EBITDA) is strictly discounted at **end-of-year N = 5.0**. Note on TV Concentration: PV of Terminal Value represents **78.6% of Enterprise Value**—above the 50%–70% mature-company diagnostic band, which is normal for a double-digit growth MedTech compounder investing in global capacity. We never artificially tune WACC or g to clear diagnostic warnings; notably, our perpetuity TV implies an ultra-conservative terminal exit multiple of just **9.9x FY31E GAAP EBITDA** (far below the 18.3x current peer median).")

    # UFCF Table
    dcf_cols = [3, 4, 5, 6, 7, 8]
    ufcf_hdr = ["Explicit UFCF Build ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"]
    ufcf_rows = [
        ["Total Revenue"] + [fmt_num(ws_dcf.cell(24, c).value, "usd") for c in dcf_cols],
        ["GAAP EBIT (SBC Strictly Expensed)"] + [fmt_num(ws_dcf.cell(26, c).value, "usd") for c in dcf_cols],
        ["Less: Cash Taxes on EBIT"] + [fmt_num(ws_dcf.cell(29, c).value, "usd") for c in dcf_cols],
        ["NOPAT"] + [fmt_num(ws_dcf.cell(30, c).value, "usd") for c in dcf_cols],
        ["Plus: Depreciation & Amortization"] + [fmt_num(ws_dcf.cell(31, c).value, "usd") for c in dcf_cols],
        ["Less: CapEx & Capitalized Software"] + [fmt_num(ws_dcf.cell(32, c).value, "usd") for c in dcf_cols],
        ["Less: Change in Net Working Capital"] + [fmt_num(ws_dcf.cell(33, c).value, "usd") for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_num(ws_dcf.cell(34, c).value, "usd") for c in dcf_cols],
        ["  UFCF Margin (% of Revenue)"] + [fmt_num(ws_dcf.cell(35, c).value, "pct") for c in dcf_cols],
        ["Present Value of Explicit UFCF (Mid-Yr)"] + [fmt_num(ws_dcf.cell(39, c).value, "usd") for c in dcf_cols],
    ]
    add_styled_table(doc, ufcf_hdr, ufcf_rows, title="Table 6 — 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E–FY2031E)",
                     font_size=7.8, highlight_rows={7, 9}, bold_rows={3, 7, 9},
                     source="DCF tab of PODD_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # DCF Bridge Table
    br_rows = [
        ["PV of Explicit 5-Year UFCFs (FY27E–FY31E)", fmt_num(ws_dcf["C42"].value, "usd"), fmt_num(ws_dcf["C42"].value, "usd")],
        ["Undiscounted Terminal Value (g=3.00% / 13.0x EBITDA)", fmt_num(ws_dcf["C44"].value, "usd"), fmt_num(ws_dcf["C57"].value, "usd")],
        ["PV of Terminal Value (t=4.5 Perp / t=5.0 Exit)", fmt_num(ws_dcf["C45"].value, "usd"), fmt_num(ws_dcf["C58"].value, "usd")],
        ["Implied Enterprise Value ($M)", fmt_num(ws_dcf["C46"].value, "usd"), fmt_num(ws_dcf["C59"].value, "usd")],
        ["Terminal Value % of EV / Implied FY31E Exit Multiple", f"{ws_dcf['C47'].value*100:.1f}% / {ws_dcf['C48'].value:.1f}x", f"{ws_dcf['C58'].value/ws_dcf['C59'].value*100:.1f}% / 13.0x"],
        ["Less: Total Gross Debt (Q3 2026A BS Carrying)", fmt_num(ws_dcf["C49"].value, "usd"), fmt_num(ws_dcf["C49"].value, "usd")],
        ["Plus: Cash & Equivalents (Q3 2026A BS)", fmt_num(ws_dcf["C51"].value, "usd"), fmt_num(ws_dcf["C51"].value, "usd")],
        ["Implied Equity Value ($M)", fmt_num(ws_dcf["C52"].value, "usd"), fmt_num(ws_dcf["C60"].value, "usd")],
        ["Fully Diluted Shares (TSM, M)", fmt_num(ws_dcf["C9"].value, "sh"), fmt_num(ws_dcf["C9"].value, "sh")],
        ["Implied Share Price ($)", fmt_num(ws_dcf["C53"].value, "price"), fmt_num(ws_dcf["C61"].value, "price")],
        ["Implied Upside vs. $138.90 Spot", f"+{ws_dcf['D53'].value*100:.1f}%", f"+{ws_dcf['D61'].value*100:.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge ($M, except per share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)"], br_rows,
                     title="Table 7 — DCF Enterprise-to-Equity Valuation Bridge (Base Case)",
                     font_size=8.0, highlight_rows={3, 9}, bold_rows={3, 7, 9, 10},
                     source="DCF tab of PODD_Financial_Model_2026-11-30.xlsx; Q3 2026 Form 10-Q Balance Sheet & Cover Page.")

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 21 — Primary Perpetuity DCF: Enterprise-to-Equity Value Bridge Waterfall",
              "PODD Financial Model DCF tab (WACC 9.70%, g 3.00%; Q3 2026A BS Debt/Cash).")

    # Live 5x5 Sensitivity Table #1
    s1_hdr = ["WACC \\ g"] + [fmt_num(ws_dcf.cell(64, c).value, "pct2") for c in range(3, 8)]
    s1_rows = []
    for r in range(65, 70):
        s1_rows.append([fmt_num(ws_dcf.cell(r, 2).value, "pct2")] + [fmt_num(ws_dcf.cell(r, c).value, "price") for c in range(3, 8)])
    add_styled_table(doc, s1_hdr, s1_rows, title="Table 8 — DCF 5×5 Sensitivity Matrix: Implied Share Price ($) — WACC × Terminal Growth (g)",
                     font_size=8.2, highlight_rows={2}, bold_rows={2},
                     source="DCF tab live SUMPRODUCT sensitivity grid (DCF!B64:G69); Base center = $236.97.")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20 — DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth Rate g)",
              "PODD Financial Model DCF tab (live SUMPRODUCT sensitivity grid; spot = $138.90).", width_in=5.45)

    add_h2(doc, "4.3 Comparable Company Analysis (10 Diabetes & High-Growth MedTech Peers)")
    add_p(doc, "Benchmarking Insulet against 10 public Diabetes & MedTech peers (DXCM, MMED, TNDM, BBNX, ISRG, EW, SYK, BSX, ABT, MDT) highlights a striking valuation disconnect. At $138.90, PODD trades at **3.2x LTM EV/Revenue** and **14.6x LTM GAAP EBITDA**—material discounts to the peer medians of **4.7x EV/Revenue** and **18.3x EV/EBITDA**—despite growing more than twice as fast (+22.1% FY26E / +18.0% FY27E vs. 10.9% peer median) with a 71.9% LTM gross margin (+760 bps above peer median). Conservatively applying discounted NTM multiples of **15.5x FY27E GAAP EBITDA** ($1,034.1M) and **4.2x FY27E Revenue** ($3,902.3M) to reflect temporary MDC/litigation/CFO overhangs implies **$223.68/share** and **$228.84/share**, respectively.")

    c_hdr = ["Company", "Price", "Mkt Cap", "EV", "LTM Rev", "Rev Gr", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA"]
    c_rows = []
    for r in list(range(6, 16)) + [17, 18, 19, 20, 21, 23]:
        nm = ws_comps.cell(r, 1).value
        if r in (17, 18, 19, 20, 21):
            c_rows.append([
                nm, "-", "-", "-", "-",
                fmt_num(ws_comps.cell(r, 8).value, "pct"),
                fmt_num(ws_comps.cell(r, 9).value, "pct"),
                fmt_num(ws_comps.cell(r, 11).value, "pct"),
                fmt_num(ws_comps.cell(r, 12).value, "mult"),
                fmt_num(ws_comps.cell(r, 13).value, "mult"),
            ])
        else:
            c_rows.append([
                nm,
                fmt_num(ws_comps.cell(r, 2).value, "price"),
                fmt_num(ws_comps.cell(r, 3).value, "usd_int"),
                fmt_num(ws_comps.cell(r, 6).value, "usd_int"),
                fmt_num(ws_comps.cell(r, 7).value, "usd_int"),
                fmt_num(ws_comps.cell(r, 8).value, "pct"),
                fmt_num(ws_comps.cell(r, 9).value, "pct"),
                fmt_num(ws_comps.cell(r, 11).value, "pct"),
                fmt_num(ws_comps.cell(r, 12).value, "mult"),
                fmt_num(ws_comps.cell(r, 13).value, "mult") if isinstance(ws_comps.cell(r, 13).value, (int, float)) else "NM",
            ])
    add_styled_table(doc, c_hdr, c_rows, title="Table 9 — Comparable Companies Operating & Valuation Multiples (USD Millions)",
                     font_size=7.0, highlight_rows={12, 15}, bold_rows={10, 11, 12, 13, 14, 15},
                     source="Comparable Companies tab (Yahoo Finance peers_yf.json as of 2026-11-30; PODD at $138.90 close on 2026-11-27).")

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 22 — Comparable Companies Regression: Revenue Growth vs. LTM EV/EBITDA",
              "Comparable Companies tab (Yahoo Finance 2026-11-30; TNDM & BBNX excluded as NM negative EBITDA).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 23 — Trading Multiples Benchmarking: PODD vs. MedTech Peer Group",
              "Comparable Companies tab (Yahoo Finance 2026-11-30; PODD at $138.90 close on 2026-11-27).")

    add_h2(doc, "4.4 Valuation Summary, Football Field & Probability-Weighted Scenarios")
    v_hdr = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base", "Implied Return"]
    v_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12, 13]:
        v_rows.append([
            ws_val.cell(r, 1).value,
            fmt_num(ws_val.cell(r, 2).value, "price"),
            fmt_num(ws_val.cell(r, 3).value, "price"),
            fmt_num(ws_val.cell(r, 4).value, "price"),
            fmt_num(ws_val.cell(r, 5).value, "pct") if isinstance(ws_val.cell(r, 5).value, (int, float)) else str(ws_val.cell(r, 5).value),
            fmt_num(ws_val.cell(r, 6).value, "price") if isinstance(ws_val.cell(r, 6).value, (int, float)) else str(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%" if isinstance(ws_val.cell(r, 7).value, (int, float)) else str(ws_val.cell(r, 7).value),
        ])
    add_styled_table(doc, v_hdr, v_rows, title="Table 10 — Multi-Methodology Valuation Summary & Blended 12-Month Target Price",
                     font_size=7.6, highlight_rows={7}, bold_rows={0, 1, 2, 6, 7},
                     source="Valuation Summary tab of PODD_Financial_Model_2026-11-30.xlsx (Spot: $138.90 as of 2026-11-27).")

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 24 — Valuation Football Field: Multi-Methodology Implied Share Price Ranges",
              "PODD Financial Model Valuation Summary tab; Market close as of 2026-11-27.")

    # Probability-weighted scenario table
    sc_hdr = ["Scenario (Case)", "Prob.", "Rev CAGR", "FY31E EBIT %", "DCF Value", "Blended Target", "Weighted Val.", "Implied Return"]
    sc_rows = []
    for r in [17, 18, 19, 20]:
        sc_rows.append([
            ws_val.cell(r, 1).value,
            fmt_num(ws_val.cell(r, 2).value, "pct"),
            fmt_num(ws_val.cell(r, 3).value, "pct"),
            fmt_num(ws_val.cell(r, 4).value, "pct"),
            fmt_num(ws_val.cell(r, 5).value, "price"),
            fmt_num(ws_val.cell(r, 6).value, "price"),
            fmt_num(ws_val.cell(r, 7).value, "price"),
            f"{ws_val.cell(r, 8).value*100:+.1f}%",
        ])
    add_styled_table(doc, sc_hdr, sc_rows, title="Table 11 — Bear / Base / Bull Probability-Weighted Scenario Valuation",
                     font_size=7.6, highlight_rows={3}, bold_rows={1, 3},
                     source="Valuation Summary tab (verified live Case=1, Case=2, Case=3 LibreOffice recalculations).")

    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 25 — Scenario Valuation Skew: Bear / Base / Bull & Expected Value ($230.68)",
              "PODD Financial Model Valuation Summary tab (verified live Case=1/2/3 toggles).")

    add_h2(doc, "4.5 Key Catalysts & Downside Triggers (Next 12–18 Months)")
    add_bullet(doc, "**December 7, 2026 — Incoming CFO Todd Trapp Onboarding:** Seasoned MedTech CFO (Abiomed, Resonetics) assumes finance leadership, strengthening investor communication and working capital discipline (Form 8-K, November 24, 2026).")
    add_bullet(doc, "**February 2027 — Q4 2026 Earnings & FY2027 Guidance:** Confirmation of FY2026 guidance delivery (+22%–23% GAAP rev), completion of the $400M Q4 2026 share buyback, and clean FY2027 margin trajectory.")
    add_bullet(doc, "**February 15, 2027 — Motion to Dismiss in Hu v. Insulet:** Court briefing milestone following the December 10, 2026 amended complaint; narrowing or dismissal would lift legal overhang (Q3 2026 Form 10-Q, Note 11).")
    add_bullet(doc, "**2027 — Omnipod 6 (STRIVE2) & Fully Closed-Loop Type 2 (EVOLVE) Readouts & FDA Filings:** Pivotal trial readouts following Q3 2026 enrollment completion, reinforcing Insulet's multi-year product lead.")

    # =========================================================================
    # APPENDIX A: EXTENDED MODEL TABLES
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL & VALUATION SCHEDULES")

    # Quarterly Revenue Table (Q1'25A-Q3'26A)
    q_hdr = [ws_rev.cell(30, c).value for c in range(1, 12)]
    q_rows = []
    for r in [31, 32, 33, 34]:
        q_rows.append([ws_rev.cell(r, 1).value] + [fmt_num(ws_rev.cell(r, c).value, "usd") for c in range(2, 11)] + [fmt_num(ws_rev.cell(r, 11).value, "pct")])
    add_styled_table(doc, q_hdr, q_rows, title="Table A1 — Quarterly Disaggregated Revenue Actuals (Q1 2025A – Q3 2026A)",
                     font_size=7.2, highlight_rows={3}, bold_rows={3},
                     source="Insulet Q1, Q2, and Q3 2026 Form 10-Qs (Note 2) and FY2025 Form 10-K.")

    # Sensitivity #2: WACC x Exit Multiple
    s2_hdr = ["WACC \\ Exit Mult"] + [fmt_num(ws_dcf.cell(73, c).value, "mult") for c in range(3, 8)]
    s2_rows = []
    for r in range(74, 79):
        s2_rows.append([fmt_num(ws_dcf.cell(r, 2).value, "pct2")] + [fmt_num(ws_dcf.cell(r, c).value, "price") for c in range(3, 8)])
    add_styled_table(doc, s2_hdr, s2_rows, title="Table A2 — DCF Sensitivity Matrix #2: WACC × Terminal Exit EV/EBITDA Multiple (End-of-Year t = 5.0)",
                     font_size=8.2, highlight_rows={2}, bold_rows={2},
                     source="DCF tab live SUMPRODUCT sensitivity grid (DCF!B73:G78); Base center = $285.29.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    edgar_url = "https://www.sec.gov/edgar/browse/?CIK=0001145197"
    sources_list = [
        ("Insulet Corporation FY2025 Form 10-K (Filed February 18, 2026) — Business, TAM, Competition, Risk Factors, Audited Financials & Notes", edgar_url),
        ("Insulet Corporation Q1 2026 Form 10-Q (Filed May 6, 2026) — Q1 2026 Unaudited Financial Statements & Revenue Disaggregation", edgar_url),
        ("Insulet Corporation Q2 2026 Form 10-Q (Filed August 5, 2026) — Q2 2026 Unaudited Financial Statements & Revenue Disaggregation", edgar_url),
        ("Insulet Corporation Q3 2026 Form 10-Q (Filed November 4, 2026) — Q3/9M 2026 Financials, Warranty/MDCs (Note 7), Debt (Note 8), Swaps (Note 10), Litigation (Note 11), Cover Shares", edgar_url),
        ("Insulet Corporation 2026 Definitive Proxy Statement (DEF 14A, Filed April 6, 2026) — Executive Biographies, Board Governance, Ownership & Compensation", edgar_url),
        ("Insulet Corporation Form 8-K (Filed September 21, 2026) — Ninth Amendment to Credit Agreement ($475M TLB Repricing to SOFR+1.75%, $750M Revolver)", edgar_url),
        ("Insulet Corporation Form 8-K & Exhibit 99.1 (Filed November 4, 2026) — Q3 2026 Earnings Release, Non-GAAP Reconciliations, FY2026 Guidance, $1.0B Buyback Authorization", edgar_url),
        ("Insulet Corporation Form 8-K (Filed November 20, 2026) — Reappointment of Michael R. Minogue to Board of Directors", edgar_url),
        ("Insulet Corporation Form 8-K & Exhibits 10.1/99.1 (Filed November 24, 2026) — Appointment of Todd A. Trapp as EVP & CFO and Reaffirmation of FY2026 Guidance", edgar_url),
        ("Yahoo Finance Market Data (Accessed November 30, 2026; Market Close Anchor November 27, 2026) — PODD Equity Prices, ^TNX 10Y Treasury Yield (4.94%), and Peer Comps", "https://finance.yahoo.com/quote/PODD"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(8.8)
        r_b.font.bold = True
        r_b.font.color.rgb = NAVY_RGB
        r_t = p.add_run(label + " — ")
        r_t.font.name = "Calibri"
        r_t.font.size = Pt(8.8)
        r_t.font.color.rgb = DARK_RGB
        add_hyperlink(p, "Link", url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_p(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This initiating coverage draft has been prepared solely for internal research review and discussion. It has not been approved for external publication or client distribution and MUST NOT be construed as personalized investment advice, an offer to buy or sell any security, or a solicitation of any investment strategy.", size=8.5, space_after=4)
    add_p(doc, "**METHODOLOGY & ASSUMPTION TRANSPARENCY:** Historical financial figures are extracted from Insulet Corporation's primary SEC filings (Form 10-K, Form 10-Q, Form 8-K, and DEF 14A) and verified programmatically against SEC EDGAR XBRL company facts. All forward-looking financial projections (FY2026E–FY2031E), scenario probabilities, discount rate inputs (ERP, marginal cost of debt), and valuation multiples represent analyst estimates tagged [ASSUMPTION]. Any unverified third-party metrics or undisclosed operational details are explicitly labeled [UNSOURCED]. Stock-based compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.", size=8.5, space_after=4)
    add_p(doc, "**RATING DEFINITIONS (STANDARDIZED SCALE):** Buy = expected 12-month total return >= +15.0%; Hold = expected 12-month total return between -10.0% and +15.0%; Sell = expected 12-month total return <= -10.0%. Past performance is not indicative of future results, and investing in medical technology equities involves substantial regulatory, clinical, competitive, litigation, and market risks.", size=8.5, space_after=6)

    sign_rows = [
        ["Prepared For Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Data Anchor", "November 30, 2026 / November 27, 2026"],
        ["Canonical Model Reference", "research/companies/PODD/models/PODD_Financial_Model_2026-11-30.xlsx"],
    ]
    add_styled_table(doc, ["Review Control Field", "Status / Attribution"], sign_rows, font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
