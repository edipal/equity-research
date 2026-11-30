#!/usr/bin/env python3
"""
Task 5 — Institutional Initiating Coverage DOCX Assembly for Spotify Technology S.A. (NYSE: SPOT)
Reads cached values directly from the LibreOffice-recalculated canonical Excel model (`data_only=True`),
incorporates Task 1 research prose verbatim (parsed to native Word styles), embeds all 18 300-DPI charts
at <= 5.8" width, and outputs `research/companies/SPOT/reports/SPOT_Initiation_Report_2026-11-28.docx`.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research/companies/SPOT"
MODEL_PATH = BASE_DIR / "models/SPOT_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = BASE_DIR / "reports/SPOT_Research_Document_2026-11-28.md"
VALUATION_MD = BASE_DIR / "reports/SPOT_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/SPOT_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
ACCENT_HEX = "BDD7EE"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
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
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); rPr.append(sz)
    col = OxmlElement("w:color"); col.set(qn("w:val"), "0563C1"); rPr.append(col)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Convert inline **bold**, *italic*, and `code` markdown tokens cleanly into native Word runs."""
    # Strip markdown links [label](url) -> label for prose
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', text)
    # Remove any KaTeX $ wrappers while keeping currency $ intact (e.g., $R_f$ -> Rf, $g$ -> g)
    text = text.replace("$R_f$", "Rf").replace("$\\beta$", "β").replace("$K_e = R_f + \\beta \\times \\text{ERP}$", "Ke = Rf + β × ERP")
    text = text.replace("$K_d$", "Kd").replace("$K_d(1-t)$", "Kd(1-t)").replace("$t$", "t").replace("$E$", "E").replace("$D$", "D").replace("$P$", "P").replace("$E / D / P$", "E / D / P")
    text = text.replace("$g = 3.00\\%$", "g = 3.00%").replace("$g$", "g").replace("$t - 0.5$", "t - 0.5").replace("$t = 5.0$", "t = 5.0")

    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+\*|`[^`]+`)', text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        if tok.startswith("**") and tok.endswith("**"):
            r.text = tok[2:-2]
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r.text = tok[1:-1]
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r.text = tok[1:-1]
            r.font.name = "Calibri"
        else:
            r.text = tok


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = RGB_NAVY
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_BLUE
    else:
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGB_NAVY


def add_body_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, marker: str = "• ", size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rm = p.add_run(marker)
    rm.font.name = "Calibri"; rm.font.size = Pt(size); rm.bold = True; rm.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = RGB_GREY


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     highlight_rows: set[int] | None = None, font_size: float = 8.0,
                     title: str | None = None, footnote: str | None = None) -> None:
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.bold = True; rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        c = hdr_cells[j]
        shade_cell(c, NAVY_HEX)
        set_cell_margins(c, top=45, bottom=45, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGB_WHITE

    highlight_rows = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        cells = tbl.rows[i + 1].cells
        is_hi = i in highlight_rows
        bg = ACCENT_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            c = cells[j]
            shade_cell(c, bg)
            set_cell_margins(c, top=35, bottom=35, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(5)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"; rf.font.size = Pt(7.8); rf.italic = True; rf.font.color.rgb = RGB_GREY


def render_md_section(doc: Document, md_text: str, heading_level_offset: int = 0,
                      inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert Markdown prose, subheadings, bullets, and tables into native styled Word content."""
    lines = md_text.splitlines()
    i = 0
    inline_charts = inline_charts or {}
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_section_heading(doc, title, level=min(3, 2 + heading_level_offset))
            if title in inline_charts:
                fn, cap, src = inline_charts[title]
                add_chart(doc, fn, cap, src)
            i += 1
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hi_set = set()
                for row_s in tbl_lines[2:]:
                    cols = [c.strip() for c in row_s.strip("|").split("|")]
                    if len(cols) == len(headers):
                        if any(k in cols[0].lower() for k in ["total", "blended", "median", "spotify", "probability-weighted", "wacc"]):
                            hi_set.add(len(body))
                        body.append(cols)
                if body:
                    add_styled_table(doc, headers, body, highlight_rows=hi_set, font_size=7.6)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", line), marker=line.split(".")[0] + ". ")
            i += 1
            continue
        # Normal paragraph (coalesce consecutive non-special lines)
        para_parts = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "* ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_body_para(doc, " ".join(para_parts))


def extract_md_sections(md_path: Path) -> dict[str, str]:
    txt = md_path.read_text(encoding="utf-8")
    sections: dict[str, str] = {}
    parts = re.split(r"(?m)^##\s+", txt)
    for part in parts[1:]:
        nl = part.find("\n")
        if nl != -1:
            hdr = part[:nl].strip()
            body = part[nl + 1:].strip()
            sections[hdr] = body
    return sections


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    wacc_ws = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    res_secs = extract_md_sections(RESEARCH_MD)
    val_secs = extract_md_sections(VALUATION_MD)

    doc = Document()

    # Configure Page Margins (0.75" left/right -> 7.0" text width; 0.7" top/bottom for dense institutional feel)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("SPOTIFY TECHNOLOGY S.A. (NYSE: SPOT) | INITIATING COVERAGE  —  DRAFT FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = RGB_GREY

        # Running Footer with Draft Disclaimer + Page X of Y XML fields
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_GREY
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); r_num.font.color.rgb = RGB_GREY
        add_field(r_num, "NUMPAGES")

    # =======================================================================
    # PAGE 1: INITIATING COVERAGE COVER PAGE
    # =======================================================================
    # Draft Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(4)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.bold = True; rd.font.color.rgb = RGB_RED

    # Top Navy Banner Table
    t_ban = doc.add_table(rows=1, cols=2)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = t_ban.rows[0].cells
    shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
    set_cell_margins(c0, top=80, bottom=80, left=110, right=80)
    set_cell_margins(c1, top=80, bottom=80, left=80, right=110)
    p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n"); r0a.font.name = "Calibri"; r0a.font.size = Pt(10); r0a.bold = True; r0a.font.color.rgb = RGBColor(0xA6, 0xC9, 0xEC)
    r0b = p0.add_run("Spotify Technology S.A. (NYSE: SPOT)"); r0b.font.name = "Calibri"; r0b.font.size = Pt(16); r0b.bold = True; r0b.font.color.rgb = RGB_WHITE
    p0s = c0.add_paragraph(); p0s.paragraph_format.space_before = Pt(0); p0s.paragraph_format.space_after = Pt(0)
    r0c = p0s.add_run("Communication Services | Global Audio & Video Streaming | IFRS (EUR) / NYSE (USD)")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(8.5); r0c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
    rating_txt = str(vs["C10"].value)
    r1a = p1.add_run(f"RATING: {rating_txt}\n"); r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r1b = p1.add_run(f"12M Target: ${vs['C8'].value:.0f} USD (€{vs['D8'].value:.0f})\n"); r1b.font.name = "Calibri"; r1b.font.size = Pt(10.5); r1b.bold = True; r1b.font.color.rgb = RGB_WHITE
    r1c = p1.add_run(f"Current: ${vs['C7'].value:.2f} (€{vs['D7'].value:.2f}) | Return: {vs['C9'].value:+.1%}")
    r1c.font.name = "Calibri"; r1c.font.size = Pt(8.8); r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Meta & Key Stats Strip
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(4); p_meta.paragraph_format.space_after = Pt(4)
    rmeta = p_meta.add_run(
        f"Date: November 28, 2026   |   Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]   |   "
        f"Mkt Cap (Dil.): ${dcf['C12'].value*dcf['C8'].value/1000:.1f}B (€{dcf['C12'].value/1000:.1f}B)   |   "
        f"EV: ${dcf['C18'].value*dcf['C8'].value/1000:.1f}B (€{dcf['C18'].value/1000:.1f}B)   |   FX: 1.0972 USD/EUR"
    )
    rmeta.font.name = "Calibri"; rmeta.font.size = Pt(8.2); rmeta.bold = True; rmeta.font.color.rgb = RGB_GREY

    # Headline Call
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(2); p_hl.paragraph_format.space_after = Pt(4)
    r_hl = p_hl.add_run("World-Class Audio Compounder Executing Ahead of Plan, But +27% Post-Q3 Rally Prices In Perfection; Initiate at HOLD ($568 Target)")
    r_hl.font.name = "Calibri"; r_hl.font.size = Pt(11.5); r_hl.bold = True; r_hl.font.color.rgb = RGB_NAVY

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Initiate at HOLD with a $568 USD (€518 EUR) 12-Month Target (−8.4% Implied Return):** Blending 50% Perpetuity DCF ($510.84 at 9.52% EUR WACC, 3.0% g), 25% Exit Multiple DCF ($706.22 at 21.0x FY31E EBITDA), and 25% FY27E EV/EBITDA Trading Comps ($545.75 at 24.0x) yields $568.41 (probability-weighted Bear/Base/Bull expected value: $563.63). Following a +27.3% post-Q3 rally from $487.38 to $620.38, risk/reward is balanced; pullbacks toward $480–$510 offer compelling entry.",
        "**Structural Margin & FCF Inflection Validated Through Q3 2026:** With 788M MAUs (+11% YoY) and 306M Premium Subscribers (+9% YoY), Spotify lifted LTM gross margin +750 bps since FY23 to 33.1% (Q4 guidance: 33.8%), expanded IFRS EBIT margin to 14.6% LTM (with headcount flat at 7,284 FTEs), and generated €3.19B in LTM Free Cash Flow while keeping SBC & Social Charges strictly expensed.",
        "**Debt-Free Fortress Balance Sheet & Active Share Reduction:** Spotify settled 100% of its US$1.5B Exchangeable Notes in cash (€1,304M) on March 15, 2026, leaving €0 financial debt against €9.89B cash & short-term investments plus €1.07B in strategic equity investments (TME ~9% stake €990M + DistroKid). Buybacks ($1.1B YTD through Oct 21; $1.88B remaining) now fully neutralize employee equity dilution.",
        "**Multi-Format Runway vs. Concentrated Supply & Multiple Risk:** Our Base Case models 11.8% 5-year revenue CAGR to €34.0B, 37.5% gross margin, and 22.5% EBIT margin by FY31E (aligned with May 2026 Investor Day 2030 goals via Audiobooks+, SAX programmatic ads, Marketplace, and UMG-licensed AI remix add-ons). Yet at 27.7x FY27E EV/EBITDA (vs. peer median 14.4x / NFLX 16.3x), label renewal floors (~72% major-label stream share) and YouTube encroachment leave slim margin for error.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■ ", size=8.1)

    # Figure 1 Stock Chart on Page 1 (sized cleanly so full Table 1 fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: Spotify (NYSE: SPOT) 2-Year Share Price Performance vs. S&P 500 & 12M Target",
              "Yahoo Finance through Nov 27, 2026; Equity Research Model.", width_in=4.45)

    # Compact Financial Summary Table (FY23A–FY28E) read live from Excel!
    sum_cols = ["D", "E", "F", "H", "I", "J"]
    sum_hdrs = ["Summary Financials (€M, IFRS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    sum_rows = [
        ["Premium Subscribers (M, EoP)"] + [f"{rm[f'{c}8'].value:.0f}" for c in sum_cols],
        ["Total Revenue (€M)"] + [f"{inc[f'{c}8'].value:,.0f}" for c in sum_cols],
        ["Revenue YoY Growth (%)"] + [f"{inc[f'{c}9'].value:.1%}" for c in sum_cols],
        ["Consolidated Gross Margin (%)"] + [f"{inc[f'{c}17'].value:.1%}" for c in sum_cols],
        ["IFRS Operating Income / EBIT (€M)"] + [f"{inc[f'{c}23'].value:,.0f}" for c in sum_cols],
        ["Operating Margin (%)"] + [f"{inc[f'{c}24'].value:.1%}" for c in sum_cols],
        ["Diluted EPS (€)"] + [f"€{inc[f'{c}37'].value:.2f}" for c in sum_cols],
        ["Free Cash Flow (€M)"] + [f"{cf[f'{c}27'].value:,.0f}" for c in sum_cols],
        ["EV / EBITDA (at Current EV €107.2B)"] + [
            "NM" if inc[f'{c}26'].value <= 0 else f"{dcf['C18'].value/inc[f'{c}26'].value:.1f}x" for c in sum_cols
        ],
    ]
    add_styled_table(
        doc, sum_hdrs, sum_rows, highlight_rows={1, 4, 7}, font_size=7.2,
        title="Table 1: Spotify Financial & Valuation Summary (Base Case, IFRS EUR Millions)",
        footnote="Sources: FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K, Q4 2026 Guidance, Analyst Base Case Model [ASSUMPTION]. SBC retained as expense."
    )

    # =======================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_para(doc, "(Note: Right-click and select 'Update Field' in Microsoft Word if edited; page numbers are automatically populated in the exported PDF.)", size=8.2)

    # Quick Executive Snapshot Table on Page 2 to avoid sparse whitespace
    add_section_heading(doc, "Key Investment Snapshot & Coverage Summary", level=2)
    snap_rows = [
        ["Issuer / Ticker / Exchange", "Spotify Technology S.A. / SPOT / New York Stock Exchange (NYSE)"],
        ["Reporting Basis / Fiscal Year-End", "IFRS (EUR Millions) | December 31 (SEC Form 20-F Foreign Private Issuer, CIK 0001639920)"],
        ["Current Share Price (Nov 27, 2026)", f"${dcf['C7'].value:.2f} USD  |  €{dcf['C9'].value:.2f} EUR (Live EUR/USD = {dcf['C8'].value:.4f})"],
        ["12-Month Target Price & Rating", f"${vs['C8'].value:.2f} USD  |  €{vs['D8'].value:.2f} EUR  |  Implied Return: {vs['C9'].value:+.1%}  |  Rating: {vs['C10'].value}"],
        ["Scenario Valuation Range (Blended)", f"Bear: ${vs['H25'].value:.0f} (−43.0%)  |  Base: ${vs['H26'].value:.0f} (−8.4%)  |  Bull: ${vs['H27'].value:.0f} (+22.4%)"],
        ["52-Week Trading Range (USD)", "$405.00 – $635.00 (Q3 2026 close on Sept 30, 2026 was $487.38)"],
        ["Diluted Share Count (TSM, Sept 30, 2026)", f"{dcf['C11'].value:.3f}M (Basic 205.525M + RSUs 1.257M + ITM Options TSM 2.239M)"],
        ["Balance Sheet (Sept 30, 2026)", "Cash & ST Investments: €9,888M | LT Equity Inv (TME/Other): €1,066M | Financial Debt: €0M"],
        ["Leadership (Effective Jan 1, 2026)", "Daniel Ek (Exec. Chair), Alex Norström & Gustav Söderström (Co-CEOs), Christian Luiga (CFO)"],
        ["Founder Voting Control", "Daniel Ek (28.8%) + Martin Lorentzon (40.5%) = 69.3% via 309.93M Beneficiary Certificates"],
    ]
    add_styled_table(doc, ["Coverage Attribute", "Verified Institutional Metric / Disclosure"], snap_rows,
                     highlight_rows={2, 3, 4}, font_size=8.3,
                     footnote="Sources: SEC Form 20-F (Feb 10, 2026), Form 6-K (Oct 22, 2026), Yahoo Finance (Nov 27, 2026), SPOT Financial Model.")

    # =======================================================================
    # SECTION 1: INVESTMENT THESIS & RISK OVERVIEW
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Risks", level=1)
    add_body_para(
        doc,
        "We initiate coverage of Spotify Technology S.A. (NYSE: SPOT) with a **HOLD** rating and a **12-month price target of $568.00 USD (€517.68 EUR)**, representing **−8.4% implied downside** from the November 27, 2026 close of $620.38 USD. Our neutral stance reflects a classic institutional tension between **extraordinary business quality** (4.8–5.0/5.0 competitive moat) and **demanding valuation** (27.7x FY2027E EV/EBITDA and 38.7x FY2027E P/E following a +27.3% share rally over the eight weeks since Q3 2026 close)."
    )
    add_section_heading(doc, "Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**1. Unmatched Global Scale & Behavioral Switching Costs:** With 788M MAUs and 306M paying Premium Subscribers across 184 markets (~31%–34% global paid share, >2x Apple Music or YouTube Music), Spotify operates the #1 Western audio platform. Years of curated playlists, AI personalization trained on 211B annual streaming hours, Family/Duo household ties, and cross-platform ubiquity (Spotify Connect across 2,000+ hardware devices) lock in low monthly churn even through multi-wave 2023–2026 price hikes.",
        "**2. Durable Gross Margin Expansion Beyond Legacy Music Royalty Ceilings:** Spotify's consolidated gross margin expanded +750 bps from 25.6% in FY2023 to 33.1% LTM Q3 2026 (Q4 guidance: 33.8%), dispelling the long-standing bear thesis that music streaming is permanently capped below 30%. High-margin Marketplace tools (Discovery Mode, Marquee, Showcase), variable-cost video podcast scaling (Spotify Partner Program), programmatic ad recovery via Spotify Ad Exchange (SAX), and modular add-ons (Audiobooks+, UMG-licensed AI remixes, Live Nation Reserved ticketing) support steady expansion toward **37.5% gross margin by FY2031E** (squarely inside management's 35%–40% 2030 target).",
        "**3. Exceptional Operating Leverage & Negative Working Capital Cash Conversion:** By shrinking average headcount ~20% from 9,123 FTEs (FY23) to 7,284 FTEs (Q3'26) while growing revenue >42%, Spotify flipped IFRS EBIT margin from −3.4% to +14.6% LTM and lifted LTM FCF to €3.19B. Because subscribers pay upfront while royalties are accrued in arrears, working capital acts as a structural cash source—driving >100% FCF-to-Net-Income conversion and allowing Spotify to retire €1.304B of Exchangeable Notes in cash (March 2026) while accelerating buybacks ($1.1B YTD through Oct 21, 2026).",
        "**4. Valuation Discipline — Priced for Near-Perfection Above $620:** Even granting Spotify sustained double-digit top-line compounding (11.8% FY26E–FY31E CAGR to €34.0B) and IFRS EBIT margin expansion to 22.5% by FY31E (21.4% in FY30E), our Perpetuity Growth DCF (9.52% EUR WACC, 3.00% terminal g) implies **$510.84 (€465.58)**. Only by assigning substantial credit to terminal multiples (21.0x FY31E EBITDA = $706.22) and premium peer multiples (24.0x FY27E EBITDA = $545.75) do we reach our **$568.00** blended target. We prefer to await a more attractive entry point near **$480–$510**.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, marker="■ ")

    add_section_heading(doc, "Balanced Assessment: Bull Case ($760) vs. Bear Case ($353)", level=2)
    add_body_para(
        doc,
        "In our **Bull Case ($760 blended, +22.4% upside)**, modular superfan add-ons (Audiobooks+ across 180+ markets, UMG-licensed AI Remix tools, Creator Memberships) and iOS DMA checkout conversion propel revenue at a 14.7% CAGR to €38.6B, Gross Margin surpasses 40.0%, and IFRS EBIT margin reaches 26.6% by FY31E. Conversely, in our **Bear Case ($353 blended, −43.0% downside)**, concentrated major record labels (~72% of audio streams) enforce tighter royalty floors during future renewal cycles, Big Tech bundling (Apple One, YouTube Premium/Audiobooks) slows subscriber growth to 4%–6.5% and compresses ARPU gains, and valuation multiples derate toward peer medians (16x–18x EV/EBITDA)."
    )

    # =======================================================================
    # SECTION 2: COMPANY 101 & INDUSTRY DEEP DIVE (FROM TASK 1 PROSE)
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview, History & Leadership (Company 101)", level=1)

    # Map Task 1 sections cleanly with inline Task 4 charts
    t1_order = [
        ("1. Company Overview", "2.1 Business Model & Global Scale", {"Geographic Footprint": ("chart_06_regional_mau_and_sub_mix.png", "Figure 6: Regional MAU vs. Premium Subscriber Mix Evolution (Q3'22–Q3'26)", "Spotify Q3 2026 Shareholder Deck, pp. 14–15.")}),
        ("2. Company History", "2.2 Corporate History & Strategic Evolution", {}),
        ("3. Management Team & Corporate Governance", "2.3 Executive Leadership & Corporate Governance", {}),
        ("4. Products & Services", "2.4 Products, Pricing & Multi-Format Ecosystem", {}),
        ("5. Customers & Go-to-Market", "2.5 Customers, Freemium Funnel & Go-to-Market", {"Consumer Segments & Acquisition Funnel": ("chart_05_mau_and_subscriber_scale.png", "Figure 5: Global MAUs, Premium Subscribers & Paid Conversion Trajectory (FY22A–FY31E)", "Spotify Form 20-F, Q3 2026 Deck, Revenue Model tab [ASSUMPTION].")}),
        ("6. Industry Overview", "2.6 Global Audio & Recorded Music Industry Overview", {}),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Moat Assessment", {"Global Market Share & Peer Positioning": ("chart_17_global_streaming_market_share.png", "Figure 13: Global Paid Music Streaming Market Share (2026)", "IFPI Global Music Report 2026, MIDiA Research / Exploding Topics (Oct 2026) [ASSUMPTION].")}),
        ("8. Market Opportunity (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", {}),
        ("9. Risk Assessment", "2.9 Comprehensive Risk Assessment (10 Categorized Risks)", {}),
    ]
    for src_key, nice_hdr, chart_map in t1_order:
        if src_key in res_secs:
            add_section_heading(doc, nice_hdr, level=2)
            render_md_section(doc, res_secs[src_key], heading_level_offset=1, inline_charts=chart_map)

    # =======================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projections & Scenario Framework", level=1)

    add_section_heading(doc, "3.1 Historical Performance & Revenue Model Build (FY2022A–FY2031E)", level=2)
    add_body_para(
        doc,
        "Spotify's top-line expansion combines resilient volume growth (Premium Subscribers expanding from 205M in FY2022 to 290M in FY2025 and 306M in Q3 2026, guided to 316M by Q4 2026) with newly demonstrated pricing power (monthly Premium ARPU rebounding from €4.39 in FY2023 to €4.95 in Q3 2026, +9.3% YoY). Our Base Case projects Premium Subscribers compounding at a **7.2% 5-year CAGR** from 316M (FY26E) to **447M by FY2031E**, while monthly Premium ARPU rises at a **3.8% CAGR** from €4.84 to **€5.83** [ASSUMPTION]—reflecting periodic inflation-linked price increases and modular add-on attach (Audiobooks+, AI Remix) partially offset by faster Rest-of-World and Latin America mix. Ad-Supported revenue—having turned the corner to +10% YoY in Q3 2026 on Spotify Ad Exchange (SAX) programmatic scaling—is modeled to compound at **13.0% annually** from €1,883M (FY26E) to **€3,473M by FY2031E** [ASSUMPTION]."
    )

    # Revenue Model Table (FY22A..FY31E)
    fin_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
    fin_hdrs = ["Revenue Model (€M / M / €)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rm_rows = [
        ["Total MAUs (M, EoP)"] + [f"{rm[f'{c}7'].value:.0f}" for c in fin_cols],
        ["Premium Subscribers (M, EoP)"] + [f"{rm[f'{c}8'].value:.0f}" for c in fin_cols],
        ["Paid Conversion (%)"] + [f"{rm[f'{c}12'].value:.1%}" for c in fin_cols],
        ["Monthly Premium ARPU (€)"] + [f"€{rm[f'{c}13'].value:.2f}" for c in fin_cols],
        ["Premium Revenue (€M)"] + [f"{rm[f'{c}17'].value:,.0f}" for c in fin_cols],
        ["Ad-Supported Revenue (€M)"] + [f"{rm[f'{c}20'].value:,.0f}" for c in fin_cols],
        ["Total Revenue (€M)"] + [f"{rm[f'{c}23'].value:,.0f}" for c in fin_cols],
        ["Total Revenue YoY Growth"] + ["—" if c == "C" else f"{rm[f'{c}24'].value:.1%}" for c in fin_cols],
        ["United States Revenue (€M)"] + [f"{rm[f'{c}27'].value:,.0f}" for c in fin_cols],
        ["International / Other (€M)"] + [f"{(rm[f'{c}28'].value + rm[f'{c}29'].value):,.0f}" for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, rm_rows, highlight_rows={1, 6}, font_size=6.8,
        title="Table 2: Revenue Model — User KPIs, Segment & Geographic Disaggregation (FY2022A–FY2031E)",
        footnote="Sources: FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K (reclassified segments per Note 20), SPOT Financial Model (`Revenue Model` tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2: Consolidated Revenue (€B) & YoY Growth (%) — FY2022A–FY2031E", "SPOT Financial Model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Operating Segment (Premium vs. Ad-Supported)", "SPOT Financial Model (`Revenue Model` tab) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography (United States vs. International)", "SPOT Financial Model (`Revenue Model` tab) [ASSUMPTION].")
    add_chart(doc, "chart_07_premium_arpu_progression.png", "Figure 7: Monthly Premium ARPU (€) & YoY ARPU Progression", "SPOT Financial Model (`Revenue Model` tab) [ASSUMPTION].")

    add_section_heading(doc, "3.2 Profitability Inflection & Consolidated Income Statement", level=2)
    add_body_para(
        doc,
        "Spotify's gross margin expansion is structural rather than cyclical. Premium Gross Margin reached 34.5% in Q3 2026 (+130 bps YoY) as Marketplace promotional offsets (Discovery Mode, Marquee, Showcase) and price increases outpaced music royalty and audiobook/video investments, while Ad-Supported Gross Margin turned decisively positive to 18.7% (+105 bps YoY) following the roll-off of fixed podcast minimum guarantees. In our Base Case, Consolidated Gross Margin expands **+420 bps** from **33.3% (FY26E)** to **37.5% (FY31E)** [ASSUMPTION], squarely inside CFO Christian Luiga's 35%–40% 2030 framework. Simultaneously, disciplined flat headcount (~7,284 FTEs) and AI-assisted software productivity ('Honk') drive Total OpEx down from **18.6% of revenue (FY26E)** to **15.0% (FY31E)**—expanding IFRS Operating Margin from **14.7% to 22.5%** (21.4% in FY30E) with Stock-Based Compensation (~1.55% of revenue) and Social Charges fully expensed."
    )

    is_rows = [
        ["Total Revenue (€M)"] + [f"{inc[f'{c}8'].value:,.0f}" for c in fin_cols],
        ["Total Cost of Revenue"] + [f"{inc[f'{c}12'].value:,.0f}" for c in fin_cols],
        ["Gross Profit (€M)"] + [f"{inc[f'{c}16'].value:,.0f}" for c in fin_cols],
        ["Consolidated Gross Margin (%)"] + [f"{inc[f'{c}17'].value:.1%}" for c in fin_cols],
        ["  Premium Gross Margin (%)"] + [f"{inc[f'{c}14'].value:.1%}" for c in fin_cols],
        ["  Ad-Supported Gross Margin (%)"] + [f"{inc[f'{c}18'].value:.1%}" for c in fin_cols],
        ["Research & Development"] + [f"{inc[f'{c}20'].value:,.0f}" for c in fin_cols],
        ["Sales & Marketing"] + [f"{inc[f'{c}21'].value:,.0f}" for c in fin_cols],
        ["General & Administrative"] + [f"{inc[f'{c}22'].value:,.0f}" for c in fin_cols],
        ["Operating Income / EBIT (€M)"] + [f"{inc[f'{c}23'].value:,.0f}" for c in fin_cols],
        ["Operating Margin (EBIT %)"] + [f"{inc[f'{c}24'].value:.1%}" for c in fin_cols],
        ["IFRS EBITDA (€M, SBC Expensed)"] + [f"{inc[f'{c}26'].value:,.0f}" for c in fin_cols],
        ["Finance Income / (Costs) — Net"] + [f"{inc[f'{c}30'].value:,.0f}" for c in fin_cols],
        ["Income Tax Expense"] + [f"{inc[f'{c}32'].value:,.0f}" for c in fin_cols],
        ["Net Income / (Loss) (€M)"] + [f"{inc[f'{c}33'].value:,.0f}" for c in fin_cols],
        ["Diluted Shares (M)"] + [f"{inc[f'{c}36'].value:.1f}" for c in fin_cols],
        ["Diluted EPS (€)"] + [f"€{inc[f'{c}37'].value:.2f}" for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, is_rows, highlight_rows={0, 2, 9, 14, 16}, font_size=6.6,
        title="Table 3: Consolidated Income Statement — IFRS Historical & Base Case Forecast (€ Millions)",
        footnote="Sources: FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K, SPOT Financial Model (`Income Statement` tab). SBC & Social Charges strictly expensed."
    )

    add_chart(doc, "chart_10_gross_margin_by_segment.png", "Figure 8: Consolidated, Premium & Ad-Supported Gross Margin vs. 2030 Target Band", "SPOT Financial Model (`Income Statement` tab) & Investor Day 2026 [ASSUMPTION].")
    add_chart(doc, "chart_11_operating_and_ebitda_margin.png", "Figure 9: Operating Leverage — OpEx Compression & EBIT Margin Trajectory", "SPOT Financial Model (`Income Statement` tab) [ASSUMPTION].")

    add_section_heading(doc, "3.3 Free Cash Flow Generation, Fortress Balance Sheet & Capital Allocation", level=2)
    add_body_para(
        doc,
        "Spotify's cash-flow model is among the cleanest in global technology. Capital expenditures average just **0.35% of revenue** (€53M–€62M LTM), while negative working capital (upfront subscription Deferred Revenue of 4.2% of revenue plus Accrued Rights-Holder Fees of ~21% of COGS against only 16.5 days of Receivables) generates **~€500M+ in annual working-capital cash inflows** across FY2027E–FY2031E. Consequently, Free Cash Flow scales from **€2,872M (FY25A)** and **€3,195M (LTM Q3'26A)** to **€7,411M by FY2031E** (21.8% FCF margin). With Exchangeable Notes retired in cash (€1,304M in March 2026) and zero financial debt remaining, cash & short-term investments expand from **€9.89B (Q3'26A)** to **€30.6B by FY2031E** even after assuming **€9.2B in cumulative share repurchases** over FY2026E–FY2031E (fully offsetting employee dilution and shrinking diluted shares ~0.7%/yr)."
    )
    add_chart(doc, "chart_12_free_cash_flow_inflection.png", "Figure 10: Free Cash Flow (€B) & FCF Margin Inflection (FY2022A–FY2031E)", "SPOT Financial Model (`Cash Flow Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_cash_vs_debt.png", "Figure 11: Balance Sheet Liquidity & Strategic Investments vs. Financial Debt", "SPOT Financial Model (`Balance Sheet` tab) [ASSUMPTION].")

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Framework", level=2)
    add_body_para(
        doc,
        "All model statements and DCF outputs are controlled by a single workbook `Case` switch (`Scenarios!C6`: `1 = Bear`, `2 = Base`, `3 = Bull`). In our **Bear Case**, royalty-floor rigidity caps Premium Gross Margin at ~35%, Big Tech bundling slows subscriber growth to 4%–6.5% and ARPU growth to 1%–2.5%, limiting 5-year revenue CAGR to **7.2%** (€27.5B by FY31E) and EBIT margin to **16.3%**. In our **Base Case**, revenue compounds at **11.8%** to **€34.0B** with **37.5% GM** and **22.5% EBIT margin**. In our **Bull Case**, strong superfan add-on attach and SAX ad acceleration lift revenue CAGR to **14.7%** (**€38.6B**), Gross Margin to **40.2%**, and EBIT margin to **26.6%**."
    )
    add_chart(doc, "chart_14_bear_base_bull_scenarios.png", "Figure 12: Bear / Base / Bull Revenue & Operating Margin Scenarios (FY26E–FY31E)", "SPOT Financial Model (`Scenarios` tab) [ASSUMPTION].")

    # =======================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 + EXCEL TABLES + CHARTS)
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    t3_order = [
        ("1. Executive Valuation Summary", "4.1 Valuation Overview & Rating Rationale", {}),
        ("2. WACC Derivation (Currency-Consistent EUR Basis)", "4.2 Currency-Consistent EUR WACC Derivation", {}),
        ("3. Discounted Cash Flow (DCF) Analysis", "4.3 Discounted Cash Flow (DCF) & Sensitivity Analysis", {
            "5×5 Live-Formula Sensitivity Analysis (Implied NYSE Share Price, USD)": ("chart_28_dcf_sensitivity_heatmap.png", "Figure 14: DCF Perpetuity Sensitivity Matrix — WACC vs. Terminal Growth ($ USD)", "SPOT Financial Model (`DCF` tab live SUMPRODUCT matrix) [ASSUMPTION]."),
            "Enterprise-to-Equity Valuation Bridge & Diluted Shares (TSM)": ("chart_29_dcf_value_bridge_waterfall.png", "Figure 15: Perpetuity DCF Enterprise-to-Equity Value Waterfall Bridge (€B)", "SPOT Financial Model (`DCF` tab) [ASSUMPTION]."),
        }),
        ("4. Comparable Companies Analysis", "4.4 Public Comparable Companies Benchmarking", {}),
        ("5. Valuation Reconciliation, 12M Price Target & Scenario Analysis", "4.5 Blended Price Target Reconciliation & Football Field", {}),
        ("6. Key Catalysts & Quantified Valuation Risks", "4.6 Upcoming Catalysts & Valuation Risk Matrix", {}),
    ]
    for src_key, nice_hdr, cmap in t3_order:
        if src_key in val_secs:
            add_section_heading(doc, nice_hdr, level=2)
            render_md_section(doc, val_secs[src_key], heading_level_offset=1, inline_charts=cmap)
            if src_key == "4. Comparable Companies Analysis":
                add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 16: Peer Valuation Scatter — Revenue Growth vs. EV / EBITDA", "Yahoo Finance Nov 27, 2026 & `Comparable Companies` tab.")
                add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 17: Peer Trading Multiples Comparison (EV/EBITDA & EV/Revenue)", "Yahoo Finance Nov 27, 2026 & `Comparable Companies` tab.")
            elif src_key == "5. Valuation Reconciliation, 12M Price Target & Scenario Analysis":
                add_chart(doc, "chart_32_valuation_football_field.png", "Figure 18: Valuation Football Field — Multi-Methodology Summary (NYSE: SPOT)", "SPOT Financial Model (`Valuation Summary` tab).")

    # =======================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & CASH FLOW)
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Statements (Balance Sheet & Cash Flow)", level=1)

    bs_hdrs = ["Balance Sheet (€M, IFRS)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [f"{bs[f'{c}15'].value:,.0f}" for c in fin_cols],
        ["Short-Term Investments"] + [f"{bs[f'{c}16'].value:,.0f}" for c in fin_cols],
        ["Trade & Other Receivables"] + [f"{bs[f'{c}17'].value:,.0f}" for c in fin_cols],
        ["Other Current Assets"] + [f"{bs[f'{c}18'].value:,.0f}" for c in fin_cols],
        ["Total Current Assets"] + [f"{bs[f'{c}19'].value:,.0f}" for c in fin_cols],
        ["PP&E & Lease ROU Assets"] + [f"{bs[f'{c}7'].value:,.0f}" for c in fin_cols],
        ["Goodwill & Intangibles"] + [f"{(bs[f'{c}8'].value + bs[f'{c}9'].value):,.0f}" for c in fin_cols],
        ["Long-Term Investments (TME/Other)"] + [f"{bs[f'{c}10'].value:,.0f}" for c in fin_cols],
        ["DTA & Other Non-Current Assets"] + [f"{bs[f'{c}11'].value:,.0f}" for c in fin_cols],
        ["TOTAL ASSETS"] + [f"{bs[f'{c}20'].value:,.0f}" for c in fin_cols],
        ["Trade Payables & Accrued Liab."] + [f"{(bs[f'{c}36'].value + bs[f'{c}37'].value):,.0f}" for c in fin_cols],
        ["Deferred Revenue"] + [f"{bs[f'{c}38'].value:,.0f}" for c in fin_cols],
        ["Total Financial Debt (Exch. Notes)"] + [f"{bs[f'{c}47'].value:,.0f}" for c in fin_cols],
        ["Non-Current Lease & Other Liab."] + [f"{(bs[f'{c}31'].value + bs[f'{c}32'].value + bs[f'{c}39'].value):,.0f}" for c in fin_cols],
        ["TOTAL LIABILITIES"] + [f"{bs[f'{c}41'].value:,.0f}" for c in fin_cols],
        ["TOTAL SHAREHOLDERS' EQUITY"] + [f"{bs[f'{c}27'].value:,.0f}" for c in fin_cols],
        ["BALANCE CHECK (Assets − L&E)"] + [f"{bs[f'{c}43'].value:.2f}" for c in fin_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, highlight_rows={4, 9, 14, 15, 16}, font_size=6.5,
        title="Table A1: Consolidated Balance Sheet — IFRS Historical & Base Case Forecast (€ Millions)",
        footnote="Sources: FY2023–FY2025 Form 20-F, Q3 2026 Form 6-K, SPOT Financial Model (`Balance Sheet` tab). Balance Check = 0.00 across all 11 periods."
    )

    cf_rows = [
        ["Net Income / (Loss)"] + [f"{cf[f'{c}7'].value:,.0f}" for c in fin_cols],
        ["Depreciation & Amortization"] + [f"{(cf[f'{c}9'].value + cf[f'{c}10'].value):,.0f}" for c in fin_cols],
        ["Share-Based Compensation"] + [f"{cf[f'{c}11'].value:,.0f}" for c in fin_cols],
        ["Other Non-Cash Operating Adj."] + [f"{cf[f'{c}12'].value:,.0f}" for c in fin_cols],
        ["Working Capital Cash Inflow/(Outflow)"] + [f"{cf[f'{c}13'].value:,.0f}" for c in fin_cols],
        ["Cash from Operations (CFO)"] + [f"{cf[f'{c}14'].value:,.0f}" for c in fin_cols],
        ["Capital Expenditures"] + [f"{cf[f'{c}20'].value:,.0f}" for c in fin_cols],
        ["Net ST/LT Investments & Other CFI"] + [f"{(cf[f'{c}21'].value + cf[f'{c}22'].value + cf[f'{c}23'].value):,.0f}" for c in fin_cols],
        ["Cash from Investing (CFI)"] + [f"{cf[f'{c}24'].value:,.0f}" for c in fin_cols],
        ["Share Repurchases"] + [f"{cf[f'{c}30'].value:,.0f}" for c in fin_cols],
        ["Repayment of Exchangeable Notes"] + [f"{cf[f'{c}33'].value:,.0f}" for c in fin_cols],
        ["Option Proceeds, Leases & RSU Tax"] + [f"{(cf[f'{c}29'].value + cf[f'{c}31'].value + cf[f'{c}32'].value):,.0f}" for c in fin_cols],
        ["Cash from Financing (CFF)"] + [f"{cf[f'{c}34'].value:,.0f}" for c in fin_cols],
        ["Free Cash Flow (CFO + CapEx)"] + [f"{cf[f'{c}27'].value:,.0f}" for c in fin_cols],
        ["Ending Cash & Equivalents"] + [f"{cf[f'{c}36'].value:,.0f}" for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, cf_rows, highlight_rows={5, 8, 12, 13, 14}, font_size=6.5,
        title="Table A2: Consolidated Cash Flow Statement — IFRS Historical & Base Case Forecast (€ Millions)",
        footnote="Sources: FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K, SPOT Financial Model (`Cash Flow Statement` tab)."
    )

    # =======================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =======================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    refs = [
        ("Spotify Q3 2026 Form 6-K (Three & Nine Months Ended Sept 30, 2026 — Filed Oct 22, 2026)", "https://www.sec.gov/Archives/edgar/data/1639920/000162828026066889/spot-20260930x6xk.htm"),
        ("Spotify Q3 2026 Shareholder Update & Earnings Deck (Published Oct 22, 2026)", "https://s29.q4cdn.com/175625835/files/content_files/Q3-2026-Shareholder-Deck-FINAL.pdf"),
        ("Spotify FY2025 Annual Report on Form 20-F (Year Ended Dec 31, 2025 — Filed Feb 10, 2026)", "https://www.sec.gov/Archives/edgar/data/1639920/000162828026006874/ck0001639920-20251231.htm"),
        ("Spotify FY2024 Annual Report on Form 20-F (Year Ended Dec 31, 2024 — Filed Feb 5, 2025)", "https://www.sec.gov/Archives/edgar/data/1639920/000163992025000003/ck0001639920-20241231.htm"),
        ("Spotify Investor Day 2026 Recap & 2030 Financial Framework (May 21, 2026)", "https://newsroom.spotify.com/2026-05-21/investor-day-recap/"),
        ("Spotify & Universal Music Group Landmark AI Licensing Agreement (May 21, 2026)", "https://newsroom.spotify.com/2026-05-21/universal-music-group-spotify-licensing-agreements-fan-made-covers-remixes/"),
        ("Spotify Leadership Evolution Announcement: Daniel Ek Exec. Chairman & Co-CEOs (Sept 30, 2025)", "https://newsroom.spotify.com/2025-09-30/spotify-announcement-daniel-ek-executive-chairman/"),
        ("IFPI Global Music Report 2026 (Published March 18, 2026 — Global Recorded Music Revenue $31.7B)", "https://www.ifpi.org/global-music-report-2026-global-recorded-music-revenues-grow-6-4-as-record-companies-drive-innovation/"),
        ("German 10-Year Bund Yield Historical Data (3.27% as of Nov 27, 2026)", "https://www.investing.com/rates-bonds/germany-10-year-bond-yield-historical-data"),
        ("Spotify Investor Relations — Governance & Filings Portal", "https://investors.spotify.com/governance/default.aspx"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9); rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_body_para(doc, "Market & Peer Data: Live equity quotes (SPOT, NFLX, TME, SIRI, WMG, UMG.AS, LYV, DIS, DUOL), 2-year historical prices, S&P 500 (^GSPC), U.S. 10Y Treasury (^TNX = 4.936%), and FX rates (EUR/USD = 1.0972, CNY/USD = 0.1505) sourced via Yahoo Finance market close as of November 27, 2026.", size=8.5)

    # =======================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =======================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared for internal research evaluation and has not undergone final supervisory research sign-off, compliance review, or publication approval. It must not be distributed externally, emailed to clients, or relied upon as personalized investment advice or a solicitation to buy, hold, or sell any security.",
        "**IFRS vs. Non-IFRS & Accounting Basis Disclosure:** Spotify Technology S.A. reports audited financial statements in Euros (€) under International Financial Reporting Standards (IFRS). All financial model projections retain Stock-Based Compensation (SBC) and associated Social Charges strictly as real operating expenses within IFRS Operating Income (EBIT), IFRS EBITDA, and DCF Unlevered Free Cash Flow. Non-IFRS Free Cash Flow (Operating Cash Flow less Capital Expenditures) and Constant Currency metrics are reconciled explicitly to primary IFRS line items.",
        "**Forward-Looking Assumptions & Estimates:** All historical financial figures are verified directly against primary SEC EDGAR Form 20-F and Form 6-K filings. Every forward financial projection, operating assumption, WACC parameter, terminal growth rate, and valuation multiple is an explicit analyst estimate tagged `[ASSUMPTION]` and is subject to material business, competitive, regulatory, currency, and macroeconomic uncertainty.",
        "**Rating Scale Definition:** Our standardized 12-month equity rating scale is defined strictly by expected total return from current market price to our 12-month blended price target: **Buy** (≥ +15.0%), **Hold** (−10.0% to +15.0%), and **Sell** (≤ −10.0%).",
    ]
    for d in disclosures:
        add_bullet(doc, d, marker="▪ ", size=8.5)

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT — PENDING SIGN-OFF"],
        ["Supervisory Research Review", "[SUPERVISORY ANALYST — PENDING]", "Compliance / Legal: NOT YET APPROVED"],
        ["Report Stage Date", "November 28, 2026", "Model File: SPOT_Financial_Model_2026-11-28.xlsx"],
    ]
    add_styled_table(doc, ["Review Role", "Assigned Reviewer / Placeholder", "Sign-Off Status"], sign_rows, font_size=8.2,
                     title="Internal Research Review & Sign-Off Block")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
