#!/usr/bin/env python3
"""Programmatically assemble TRP_Initiation_Report_2026-11-30.docx from Task 1–4 deliverables."""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("research/companies/TRP")
DATA_DIR = ROOT / "data"
REPORTS_DIR = ROOT / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
OUT_DOCX = REPORTS_DIR / "TRP_Initiation_Report_2026-11-30.docx"

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
RESEARCH_MD = (REPORTS_DIR / "TRP_Research_Document_2026-11-30.md").read_text(encoding="utf-8")
VALUATION_MD = (REPORTS_DIR / "TRP_Valuation_Analysis_2026-11-30.md").read_text(encoding="utf-8")

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "B91C1C"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(col)
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [lbl](url)) cleanly with zero raw tokens."""
    # Strip inline markdown links to plain text (hyperlinks handled separately in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run()
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        if tok.startswith("**") and tok.endswith("**"):
            r.text = tok[2:-2]
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r.text = tok[1:-1]
            r.italic = True
        else:
            r.text = tok


def add_h1(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    p.style = doc.styles["Heading 1"]
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_h2(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 2"]
    clean_t = title.replace("**", "").replace("`", "")
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "•", size: float = 9.2, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.07
    r0 = p.add_run(f"{symbol} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=size)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], *,
              highlight_rows: set[int] | None = None,
              font_size: float = 8.2,
              right_align_from: int = 1,
              caption: str | None = None,
              source: str | None = None,
              cell_pad: int = 38) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    highlight_rows = highlight_rows or set()
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = MEDBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and (clean_val.startswith("Total") or clean_val.startswith("Blended") or clean_val.startswith("Peer Median") or clean_val.startswith("TC Energy")))
            r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.6)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body of a ## heading section from markdown."""
    pattern = rf"^##\s+{re.escape(heading_prefix)}.*$"
    m = re.search(pattern, md_text, flags=re.MULTILINE)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", md_text[start:], flags=re.MULTILINE)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, md_block: str) -> None:
    """Render markdown paragraphs, ### subheadings, bullets, and tables cleanly into native Word elements."""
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
        if line.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            hdr = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            add_table(doc, hdr, t_rows, font_size=7.8, right_align_from=2 if len(hdr) > 4 else 1)
            continue
        if re.match(r"^[-•]\s+", line):
            add_bullet(doc, re.sub(r"^[-•]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet(doc, line, symbol="▪")
            i += 1
            continue
        # Regular paragraph (merge consecutive non-blank plain lines)
        para_lines = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "-", "•", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        add_body(doc, " ".join(para_lines))


def build_docx() -> None:
    doc = Document()

    # Configure Margins (0.75 in left/right -> 7.0 in usable width; 0.65 in top/bottom for dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("TC ENERGY CORPORATION (NYSE: TRP | TSX: TRP.TO) — INITIATING COVERAGE | DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Banner + Live Page Numbers
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.bold = True
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    hl = SNAP["headline"]
    is_d = SNAP["is"]
    bs_d = SNAP["bs"]
    cf_d = SNAP["cf"]

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_bg(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9)
    br.font.bold = True
    br.font.color.rgb = WHITE_RGB

    # Main Title Banner
    h_tbl = doc.add_table(rows=1, cols=2)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = h_tbl.rows[0].cells[0], h_tbl.rows[0].cells[1]
    set_cell_bg(c_l, NAVY_HEX)
    set_cell_bg(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=65, bottom=65, left=100, right=60)
    set_cell_margins(c_r, top=65, bottom=65, left=60, right=100)
    c_l.width = Inches(4.8)
    c_r.width = Inches(2.2)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
    r_ic = pl.add_run("INITIATING COVERAGE  |  NORTH AMERICAN ENERGY INFRASTRUCTURE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = pl.add_run("TC Energy Corporation (NYSE: TRP | TSX: TRP.TO)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(15); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_sub = pl.add_run("\nPost-Spinoff Execution Shines, But 14.1x Valuation Prices In AI Power & LNG Upside")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.font.italic = True; r_sub.font.color.rgb = WHITE_RGB

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    r_rt = pr.add_run(f"RATING: {hl['rating'].upper()}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(13); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFD, 0xE0, 0x47)
    r_tp = pr.add_run(f"12M Target: ${hl['target_round_usd']:.2f} USD (C${hl['target_round_cad']:.2f})\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(9.5); r_tp.font.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_dt = pr.add_run("November 30, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Rating & Market Snapshot Strip
    snap_hdrs = ["NYSE Price (11/27)", "TSX Price (11/27)", "12M Target (USD/CAD)", "Implied Return", "Div Yield (C$3.51)", "Market Cap", "Enterprise Value", "52W Range (NYSE)"]
    snap_vals = [[
        f"${hl['px_usd']:.2f}",
        f"C${hl['px_cad']:.2f}",
        f"${hl['target_round_usd']:.2f} / C${hl['target_round_cad']:.2f}",
        f"+{hl['implied_return_pct']:.1f}% (+6.5% TR)",
        "3.91%",
        f"${hl['mcap_usd']/1000:.1f}B (C${hl['mcap_cad']/1000:.1f}B)",
        f"${hl['ev_usd']/1000:.1f}B (C${hl['ev_cad']/1000:.1f}B)",
        "$52.71 – $71.47",
    ]]
    add_table(doc, snap_hdrs, snap_vals, font_size=7.6, right_align_from=0)

    # Figure 1 on Page 1 (compact height so Page 1 fits completely on 1 single page!)
    add_chart(
        doc, "chart_01_stock_price_performance.png",
        "Figure 1: TC Energy (NYSE: TRP) 2-Year Share Price Performance vs. S&P 500 & AMLP (as of 2026-11-27)",
        "Yahoo Finance daily closing prices (2024-11-27 to 2026-11-27); Analyst 12M Target Price $65.00 USD (C$93.00 CAD).",
        width_in=3.45,
    )

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating Coverage at HOLD ($65.00 USD / C$93.00 CAD Target; +2.6% Price Upside, +6.5% Total Return):** Post-South Bow spinoff, TRP trades at 14.1x FY26E EV/Comparable EBITDA and 21.8x FY27E Comparable P/E (3.91% yield). Our blended valuation — 50% DCF ($63.60 Perpetuity at 6.57% CAD WACC / 2.50% g; $62.27 Exit at 14.0x FY30E EBITDA) and 50% Trading Comps ($67.84 at 13.9x peer median) — yields $65.39 raw ($65.00 rounded), indicating balanced risk/reward.",
        "**Best-in-Class Execution & 98% Regulated/Contracted Visibility:** 9M 2026 Comparable EBITDA rose +13.2% YoY to C$9,040M (LTM C$12,004M), lifting FY26E guidance to C$11.8B–$12.0B (Base Case: C$11,898M) with a 5%–7% CAGR outlook through 2031. Projects placed in service across 2025–9M 2026 finished >10% under budget, including Southeast Gateway (Q2 2025) and Bruce Power Unit 3 MCR (June 2026).",
        "**C$24.7B Secured Backlog Levered to AI Data Centers & LNG, Tempered by 2027 Pause:** Sanctioned ~C$6B YTD 2026 at ~6.5x build multiples — led by Crossroads (US$1.8B) and Appalachia Supply (US$1.5B) plus de-risked Coastal GasLink Phase 2 (LNG Canada leads execution; TRP equity capped at ~C$250M). Yet FY27E EBITDA growth slows to ~4%–5% during Bruce Power Unit 5's MCR outage, with flagship AI pipelines online only in 2029–2030.",
        "**Deleveraging Below 4.75x Achieved, But Duration & Rate Risk Warrant Entry Discipline:** Adjusted Debt/EBITDA improves from 5.1x (FY23A) and 4.8x (FY25A) to 4.67x (FY26E) and 4.35x (FY30E) with zero equity issuance, supporting 3.5% annual dividend growth (C$3.51 → C$4.03). With 88.7% of DCF EV in terminal value and C$63.0B gross debt, +50 bps in WACC cuts Perpetuity DCF by ~$13/sh; we await pullbacks ≤ $56.50 USD (C$80.50 CAD) for a Buy entry.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=7.6, space_after=1.4)

    # Page 1 Financial Summary Table (FY23A–FY28E)
    idx_p1 = [0, 1, 2, 4, 5, 6]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary (C$M / sh)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Revenue (Cont. Ops)"] + [f"C${is_d['revenue'][i]:,.0f}" for i in idx_p1],
        ["Comparable EBITDA"] + [f"C${is_d['comp_ebitda'][i]:,.0f}" for i in idx_p1],
        ["GAAP Operating Income"] + [f"C${is_d['ebit'][i]:,.0f}" for i in idx_p1],
        ["Comparable Diluted EPS"] + [f"C${is_d['comp_eps'][i]:.2f}" for i in idx_p1],
        ["GAAP Diluted EPS (Cont.)"] + [f"C${is_d['diluted_eps_cont'][i]:.2f}" for i in idx_p1],
        ["Common Dividend / Share"] + [f"C${is_d['div_ps'][i]:.2f}" for i in idx_p1],
        ["Operating Cash Flow"] + [f"C${cf_d['cfo'][i]:,.0f}" for i in idx_p1],
        ["Adj. Debt / Comp. EBITDA"] + [f"{bs_d['adj_lev'][i]:.2f}x" for i in idx_p1],
        ["EV / Comp. EBITDA"] + [f"{hl['ev_cad']/is_d['comp_ebitda'][i]:.1f}x" for i in idx_p1],
    ]
    add_table(doc, p1_hdrs, p1_rows, highlight_rows={1, 7}, font_size=7.2, cell_pad=12,
              source="FY2025 Form 40-F (2026-02-13), Q3 2026 Form 6-K (2026-11-05), & TRP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')

    add_body(doc, "Report Navigation Roadmap (Updated automatically upon PDF rendering):", space_after=4)
    toc_items = [
        ["Page 1", "Initiating Coverage Tear Sheet — Rating Box, Figure 1 Stock Chart, Executive Bullets & Financial Summary"],
        ["Section 1", "Investment Thesis, Core Pillars, Catalysts & Key Disconfirming Risks"],
        ["Section 2", "Company 101 — Overview, History, Management & Governance, Assets, Customers, Industry, Peers & TAM (Task 1)"],
        ["Section 3", "Financial Analysis, Projection Assumptions, Deleveraging & Bear/Base/Bull Scenarios (Task 2)"],
        ["Section 4", "Valuation Analysis — 3-Tranche CAD WACC, DCF, 5×5 Sensitivities, 8-Peer Comps & Football Field (Task 3)"],
        ["Appendix A", "Extended Consolidated Financial Model Schedules (FY2023A–FY2030E: IS, CF, BS, Segment Revenue & EBITDA)"],
        ["Appendix B", "Data Sources & References (Primary SEC EDGAR Form 40-F / 6-K Filings, Macro Yields & Peer Sources)"],
        ["Appendix C", "Mandatory Disclosures, GAAP-to-Non-GAAP Notes & Important Disclaimers"],
    ]
    add_table(doc, ["Section", "Contents"], toc_items, font_size=8.5, right_align_from=2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & RISK FRAMEWORK")
    add_body(
        doc,
        "We initiate coverage on **TC Energy Corporation (NYSE: TRP | TSX: TRP.TO)** with a **HOLD** rating and a **12-month Price Target of $65.00 USD (C$93.00 CAD)**, representing **+2.6% price upside (+6.5% total return including the 3.91% annualized dividend yield)** from the November 27, 2026 NYSE closing price of **$63.38 USD (C$89.84 CAD)** (`USD/CAD = 1.4245`). TC Energy's multi-year restructuring — highlighted by the C$5.3B Columbia 40% monetization to GIP (Oct 2023), the tax-free spinoff of its Liquids Pipelines business into South Bow Corporation (Oct 2024), completion of Southeast Gateway ahead of schedule (Q2 2025), and Bruce Power Unit 3 MCR completion (June 2026) — has fundamentally de-risked the franchise. Today, ~98% of Comparable EBITDA flows from cost-of-service regulated tariffs or long-term take-or-pay contracts across a continental natural gas and nuclear power footprint directly positioned for North America's AI data-center power and LNG export supercycle."
    )
    add_body(
        doc,
        "Yet disciplined equity research requires separating **business quality** from **entry valuation**. Following a strong post-spinoff rally (+21% over the past year toward its 52-week high of $71.47 / C$100.18), TRP trades at **14.1x FY26E EV/Comparable EBITDA**, **13.4x FY27E EV/Comparable EBITDA**, and **21.8x FY27E Comparable P/E** — broadly in line with our 8-peer North American midstream median (13.9x LTM EV/EBITDA) and tightly aligned with our intrinsic DCF valuations ($63.60 Perpetuity Growth; $62.27 Exit Multiple). With near-term FY27E EBITDA growth pausing to ~4%–5% during Bruce Power Unit 5's MCR outage and major U.S. AI power projects (Crossroads, Appalachia Supply) coming online only in 2029–2030, we see balanced near-term risk/reward and recommend **HOLD** pending either a rate-driven pullback toward ≤ $56.50 USD (C$80.50 CAD) or incremental high-return Canadian/U.S. power origination wins."
    )

    add_h2(doc, "Five Core Investment Thesis Pillars")
    pillars = [
        "**1. Unmatched Tri-National Natural Gas & Nuclear Moat (98% Regulated/Take-or-Pay):** Moving 55.0 Bcf/d (>30% of North American natural gas) across Canada (24.3 Bcf/d), the U.S. (27.0 Bcf/d), and Mexico (3.7 Bcf/d) alongside a 48.3% stake in 6,550+ MW Bruce Power (contracted to 2064), TC Energy has met or exceeded Comparable EBITDA guidance every year since 2021.",
        "**2. Proven Post-Spinoff Execution & De-Risked Project Structuring:** Projects placed in service across 2025–9M 2026 finished >10% under budget. Crucially, the newly sanctioned C$4.9B Coastal GasLink Phase 2 expansion transfers construction management to LNG Canada with C$3.3B non-recourse project debt and caps TC Energy's equity commitment at ~C$250M, eliminating historical megaproject overrun trauma.",
        "**3. Multi-Decade AI Data-Center Power & LNG Backlog (C$24.7B Secured + >C$40B Origination):** Sanctioned ~C$6B YTD 2026 at ~6.5x build multiples — anchored by Crossroads Expansion (US$1.8B, 1.4 Bcf/d), Appalachia Supply (US$1.5B, 0.8 Bcf/d), American Midwest (US$0.4B gross), and Central Virginia (US$0.3B) — underpinning management's 5%–7% Comparable EBITDA CAGR outlook through 2031.",
        "**4. Balance-Sheet Repair Below 4.75x Without Equity Issuance:** Adjusted Debt/EBITDA improves from 5.1x (FY23A) and 4.8x (FY25A) to 4.67x (FY26E) and 4.35x (FY30E) under self-funded capital allocation (C$6.1B–$6.9B gross CapEx + equity contributions/yr), aided by the C$560M Guadalajara-Manzanillo divestiture closing H1 2027 and supporting 3.5% annual dividend growth.",
        "**5. Full Valuation & Duration Sensitivity Cap Near-Term Upside:** At 14.1x FY26E EV/EBITDA and a 3.91% yield (below 4.5% peer median), TRP offers modest +2.6% price upside to our $65.00 target; with 88.7% of Perpetuity DCF EV in terminal value and C$63.0B gross debt, sovereign yield spikes remain a potent near-term valuation headwind.",
    ]
    for pil in pillars:
        add_bullet(doc, pil)

    add_chart(
        doc, "chart_02_dual_listing_usdcad.png",
        "Figure 2: Dual-Listing Parity (TSX: TRP.TO in CAD vs. NYSE: TRP in USD) & USD/CAD FX Rate (2024–2026)",
        "Yahoo Finance daily closes through 2026-11-27 (TRP $63.38 USD, TRP.TO C$89.84 CAD, CAD=X 1.4245).",
    )

    add_h2(doc, "Key Disconfirming Evidence & Thesis Risks")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "9. RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, ASSETS, MANAGEMENT & INDUSTRY")

    add_h2(doc, "2.1 Company Overview")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "1. COMPANY OVERVIEW"))
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 [Core]: Continuing Operations Revenue by Segment (FY2023A–FY2030E, CAD Billions)",
        "FY2025 Form 40-F Note 5, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 [Core]: Consolidated Revenue by Geography (FY2023A–FY2030E, CAD Billions)",
        "FY2025 Form 40-F Note 5 Geographic Information & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "2.2 Company History & Strategic Evolution")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "2. COMPANY HISTORY"))

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "3. MANAGEMENT TEAM"))

    add_h2(doc, "2.4 Products, Assets & Services")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "4. PRODUCTS"))
    add_chart(
        doc, "chart_06_segment_asset_mix.png",
        "Figure 5: Continuing Operations Total Assets by Segment (FY2025A, C$118.6B Excl. Discontinued Ops)",
        "FY2025 Form 40-F Note 5 Total Assets by Segment (filed 2026-02-13).",
    )
    add_chart(
        doc, "chart_14_operating_flows_by_region.png",
        "Figure 6: Q3 2026 Daily Natural Gas Pipeline Throughput by Region (55.0 Bcf/d Total)",
        "Q3 2026 Form 6-K Operational Highlights (filed 2026-11-05).",
    )

    add_h2(doc, "2.5 Customers, Contracting & Go-to-Market")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "5. CUSTOMERS"))

    add_h2(doc, "2.6 Industry Overview & Secular Demand Drivers")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "6. INDUSTRY OVERVIEW"))

    add_h2(doc, "2.7 Competitive Landscape & Peer Positioning")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "7. COMPETITIVE LANDSCAPE"))
    add_chart(
        doc, "chart_15_peer_ev_ebitda_comparison.png",
        "Figure 7: Relative Valuation — EV / LTM EBITDA Across 8 North American Midstream Peers",
        "Yahoo Finance & Company Filings as of 2026-11-27 (Consistent USD Millions; TRP uses LTM Comp. EBITDA).",
    )
    add_chart(
        doc, "chart_16_peer_div_yield_vs_ev_ebitda.png",
        "Figure 8: Midstream Peer Map — EV / LTM EBITDA vs. Dividend Yield (Bubble Size = Enterprise Value)",
        "Yahoo Finance & Company Filings as of 2026-11-27 (Consistent USD EV).",
    )

    add_h2(doc, "2.8 Market Opportunity (TAM / SAM / SOM) & Capital Backlog")
    render_md_block(doc, parse_md_section(RESEARCH_MD, "8. MARKET OPPORTUNITY"))
    add_chart(
        doc, "chart_10_secured_capital_program.png",
        "Figure 9: C$24.7B Secured Capital Program Breakdown by Project & Segment (Q3 2026A)",
        "Q3 2026 Form 6-K MD&A p.14 Secured Projects Table (filed 2026-11-05).",
    )

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance (FY2023A–LTM Q3'26A, Continuing Operations)")
    add_body(
        doc,
        "Following the October 1, 2024 spinoff of South Bow Corporation, TC Energy recast historical results on a Continuing Operations basis under US GAAP (CAD millions). Consolidated Continuing Operations revenue expanded from **C$13,267M (FY23A)** to **C$13,771M (FY24A, +3.8%)**, **C$15,239M (FY25A, +10.7%)**, and **C$16,016M (LTM Q3'26A, +5.1% vs FY25A)**, propelled by the commercial in-service of Southeast Gateway in Q2 2025 (lifting Mexico revenue +66.7% in FY25A to C$1,450M and to C$1,721M LTM), constructive FERC rate settlements on Columbia Gas/Gulf and ANR, and NGTL rate-base expansion. Non-GAAP Comparable EBITDA from continuing operations demonstrated consistent compounding from **C$9,472M (FY23A)** to **C$10,049M (FY24A, +6.1%)**, **C$10,952M (FY25A, +9.0%)**, and **C$12,004M (LTM Q3'26A, +9.6% vs FY25A)** — representing a **75.0% Comparable EBITDA margin** on LTM revenue (reflecting equity-method income from Bruce Power, Sur de Texas, Coastal GasLink, and Northern Border included in segmented profitability)."
    )
    add_body(
        doc,
        "On a US GAAP basis, Operating Income (Segmented Earnings) recovered sharply from **C$5,097M (FY23A)** — which absorbed the one-time C$2,100M Coastal GasLink equity impairment — to **C$7,964M (FY24A, including a C$620M asset sale gain)**, **C$8,036M (FY25A)**, and **C$8,499M (LTM Q3'26A, after Q3'26's C$70M Bécancour impairment)**. Continuing Operations Net Income attributable to controlling interests totaled **C$2,310M (FY23A)**, **C$4,303M (FY24A)**, and **C$3,731M (FY25A)** (Continuing Diluted EPS: **C$2.15**, **C$4.05**, **C$3.47**; Non-GAAP Comparable EPS: **C$3.78**, **C$3.73**, **C$3.51**, rising to **C$3.86 LTM**). Operating Cash Flow (CFO) reached **C$7,346M in FY25A** and surged **+21.1% YoY in 9M 2026 to C$6,602M** (**C$8,496M LTM**), reflecting higher cash distributions from Bruce Power (C$1,595M in 9M 2026 vs. C$1,091M YoY) and lower working capital drag."
    )

    add_chart(
        doc, "chart_05_comparable_ebitda_by_segment.png",
        "Figure 10: Comparable EBITDA by Segment (Non-GAAP, Continuing Operations, FY2023A–FY2030E)",
        "FY2025 MD&A p.25, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_07_ebit_ebitda_margins.png",
        "Figure 11: Profitability Trajectory — Comparable EBITDA Margin & GAAP Operating Margin (FY23A–FY30E)",
        "FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]")
    assump_rows = [
        ["Canadian NG Pipelines Rev Growth", "2.0% / yr", "3.8% / yr", "5.5% / yr", "NGTL rate base (C$19B -> C$22B+), CGL Phase 2 compression, Alberta Growth Connector"],
        ["U.S. NG Pipelines Rev Growth", "3.5% / yr", "6.2% / yr", "8.8% / yr", "Columbia Gas/Gulf rate step-ups, Heartland, Northwoods, Crossroads & Appalachia AI/power"],
        ["Mexico NG Pipelines Rev Growth", "-2.0% / yr", "1.2% / yr", "4.0% / yr", "H1 2027 Guadalajara-Manzanillo sale drag offset by Southeast Gateway full-year & escalators"],
        ["Power & Energy Solutions Rev Growth", "1.0% / yr", "4.0% / yr", "7.5% / yr", "Cogeneration & Alberta storage; Bruce Power nuclear flows through Equity Income"],
        ["Equity Investments Income Growth", "2.5% / yr", "6.0% / yr", "9.5% / yr", "Bruce Power Unit 3 online Jun 2026, Unit 4 returns 2027, Unit 5 MCR 2026–2030, higher pricing"],
        ["Plant Operating Costs (% of Rev)", "30.8%", "29.1%", "27.4%", "FY25A 30.3%, 9M26A 28.5%; aligns FY26E Comp. EBITDA to C$11.9B & FY27E to C$12.5B"],
        ["Effective Tax Rate (Continuing Ops)", "22.0%", "20.5%", "19.5%", "FY25A 20.9%, 9M26A 19.9%; blended Canada/US/Mexico regulated & equity income"],
        ["Gross CapEx + Equity Contrib. (27E–30E)", "C$6.25B/yr", "C$6.90B/yr", "C$7.50B/yr", "C$5.95B CapEx + C$0.95B Equity Contrib. Base Case (~C$6.3B net of GIP NCI)"],
        ["Common Dividend Growth (FY27E–30E)", "3.0% / yr", "3.5% / yr", "4.5% / yr", "Aligned with management's 3%–5% annual growth target from C$3.51 FY26E base"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.0% / 13.0x", "2.5% / 14.0x", "3.0% / 15.0x", "Anchored below 3.65% Canada 10Y GoC & aligned with 13.9x peer median"],
    ]
    add_table(doc, ["Key Driver (FY27E–FY30E unless noted)", "Bear (1)", "Base (2)", "Bull (3)", "Analytical Rationale / Filing Anchor [ASSUMPTION]"],
              assump_rows, highlight_rows={5, 7, 9}, font_size=7.8, right_align_from=1,
              caption="Table 1: Integrated 3-Statement & Valuation Scenario Driver Matrix",
              source="TRP_Financial_Model_2026-11-30.xlsx (Scenarios tab; single workbook Case switch).")

    add_h2(doc, "3.3 Cash Flow Generation, Capital Structure & Deleveraging Trajectory")
    add_body(
        doc,
        "A central pillar of our thesis is tracking **cash conversion, equity-affiliate distributions, and Adjusted Debt/EBITDA deleveraging** against management's **4.75x ceiling**. In our Base Case, Operating Cash Flow expands steadily from **C$7,346M (FY25A)** to **C$8,070M (FY26E)** and **C$9,782M (FY30E)** — supported by operating equity distributions exceeding GAAP equity income at a 1.15x ratio (vs. 1.27x in FY25A and 1.28x in 9M 2026). With consolidated gross capital spending disciplined at **C$6,100M in FY26E** (lower end of management's C$6.0B–$6.5B gross guidance) and **C$6,900M/yr in FY27E–FY30E** (C$5,950M CapEx + C$950M equity contributions, equivalent to ~C$6.3B/yr net of GIP's 40% Columbia funding share), Levered Free Cash Flow turns structurally positive at **+C$1,970M in FY26E** and reaches **+C$2,882M by FY30E**. Combined with C$560M proceeds from the Guadalajara-Manzanillo sale in H1 2027, TC Energy funds its growing common dividend (C$3.51 → C$4.03/sh) and capital backlog with **zero new common equity issuance**, driving **Adjusted Debt / Adjusted Comparable EBITDA** steadily down from **4.81x (FY25A)** to **4.67x (FY26E)**, **4.58x (FY27E)**, and **4.35x (FY30E)**."
    )

    add_chart(
        doc, "chart_08_equity_income_and_distributions.png",
        "Figure 12: Equity-Method Affiliates (Bruce Power, Sur de Texas, CGL, NB) — GAAP Income vs. Cash Distributions",
        "FY2025 Form 40-F Note 10 & Cash Flow Statement; TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_09_cfo_capex_fcf.png",
        "Figure 13: Cash Flow Inflection — Operating Cash Flow, Gross Capital Spending & Levered FCF (FY23A–FY30E)",
        "FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_11_deleveraging_debt_ebitda.png",
        "Figure 14: Adjusted Debt / Adjusted Comparable EBITDA Deleveraging vs. 4.75x Ceiling & Interest Coverage",
        "Q3 2026 Earnings Release Reconciliation (FY23–25) & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_12_capital_structure_stack.png",
        "Figure 15: Multi-Tranche Capital Structure & Enterprise Value Bridge (Q3 2026A; EV = C$168.0B)",
        "Q3 2026 Form 6-K Balance Sheet (2026-09-30) & Market Cap as of 2026-11-27.",
    )
    add_chart(
        doc, "chart_13_dividend_and_eps_coverage.png",
        "Figure 16: Comparable EPS vs. Common Dividend per Share & Payout Coverage (FY23A–FY30E)",
        "FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Stress-Testing")
    add_body(
        doc,
        "Toggling our single workbook `Case` switch (`Scenarios!B4`) across **Bear (`1`), Base (`2`), and Bull (`3`)** confirms complete accounting integrity (Balance Sheet Check = **0.00** in every period across all three cases) and illustrates TC Energy's asymmetric sensitivity to execution and operating leverage. In the **Bear Case ($47.47 USD / C$67.62 CAD, -25.1%)**, slower U.S./Canadian growth (2.4% EBITDA CAGR to C$12.5B by FY30E), 170 bps higher plant OpEx, and a 13.0x exit multiple push Adjusted Debt/EBITDA back above the 4.75x threshold (reaching 5.31x by FY30E). Conversely, in the **Bull Case ($86.89 USD / C$123.77 CAD, +37.1%)**, rapid sanctioning of U.S./Canadian AI data-center power pipelines drives 7.5% EBITDA CAGR to C$16.6B by FY30E, deleveraging to 3.55x and supporting a Williams-like 15.0x exit re-rating."
    )
    add_chart(
        doc, "chart_18_scenario_comparison.png",
        "Figure 17: Bear / Base / Bull Scenario Valuation (USD & CAD) & FY2030E Comparable EBITDA",
        "TRP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs, Live Case Toggle) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + INLINE CORE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    add_h2(doc, "4.1 Executive Valuation Summary & 3-Tranche CAD WACC")
    render_md_block(doc, parse_md_section(VALUATION_MD, "1. EXECUTIVE VALUATION SUMMARY"))
    render_md_block(doc, parse_md_section(VALUATION_MD, "2. 3-TRANCHE GROSS-CAPITALIZATION CAD WACC BUILD"))

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Matrices")
    render_md_block(doc, parse_md_section(VALUATION_MD, "3. DISCOUNTED CASH FLOW"))
    add_chart(
        doc, "chart_17_ufcf_bridge_dcf.png",
        "Figure 18: DCF Explicit Unlevered Free Cash Flow (FY26E–FY30E) & Steady-State Terminal Normalization",
        "TRP_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case, SBC expensed) [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 19 [Core]: 5×5 DCF Perpetuity Sensitivity Heatmap — CAD WACC vs. Terminal Growth Rate (USD/sh)",
        "TRP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity; Center Base = $63.60 USD).",
    )

    add_h2(doc, "4.3 Comparable Company Analysis & Relative Multiple Valuation")
    render_md_block(doc, parse_md_section(VALUATION_MD, "4. COMPARABLE COMPANY ANALYSIS"))

    add_h2(doc, "4.4 Multi-Methodology Reconciliation, Football Field & Catalysts")
    render_md_block(doc, parse_md_section(VALUATION_MD, "5. VALUATION RECONCILIATION"))
    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 20 [Core]: TC Energy Valuation Football Field — Multi-Methodology Summary (HOLD | Target: $65.00)",
        "TRP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Current = $63.38 USD, Target = $65.00 USD).",
    )
    render_md_block(doc, parse_md_section(VALUATION_MD, "6. KEY CATALYSTS"))

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (EXTRACTED FROM EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2023A–FY2030E)")

    cols_full = ["CAD Millions", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Total Revenues (Cont. Ops)"] + [f"{v:,.0f}" for v in is_d["revenue"]],
        ["Income from Equity Investments"] + [f"{v:,.0f}" for v in is_d["eq_income"]],
        ["Plant Operating Costs & Other"] + [f"({v:,.0f})" for v in is_d["plant_opex"]],
        ["Depreciation & Amortization"] + [f"({v:,.0f})" for v in is_d["da"]],
        ["Operating Income (GAAP Segmented)"] + [f"{v:,.0f}" for v in is_d["ebit"]],
        ["Comparable EBITDA (Non-GAAP)"] + [f"{v:,.0f}" for v in is_d["comp_ebitda"]],
        ["Interest Expense"] + [f"({v:,.0f})" for v in is_d["interest"]],
        ["Pre-Tax Income (Cont. Ops)"] + [f"{v:,.0f}" for v in is_d["ebt"]],
        ["Income Tax Expense"] + [f"({v:,.0f})" for v in is_d["tax"]],
        ["Net Income (Cont. Ops, Ctrl)"] + [f"{v:,.0f}" for v in is_d["ni_cont_ctrl"]],
        ["Common Earnings (Total GAAP)"] + [f"{v:,.0f}" for v in is_d["common_earn_total"]],
        ["Diluted EPS — Cont. Ops (CAD)"] + [f"${v:.2f}" for v in is_d["diluted_eps_cont"]],
        ["Comparable EPS (Non-GAAP, CAD)"] + [f"${v:.2f}" for v in is_d["comp_eps"]],
        ["Dividends Declared / Share (CAD)"] + [f"${v:.2f}" for v in is_d["div_ps"]],
    ]
    add_table(doc, cols_full, is_rows, highlight_rows={4, 5, 9, 12}, font_size=7.0,
              caption="Table A-1: Consolidated Income Statement Summary (US GAAP + Non-GAAP Memo, CAD Millions)",
              source="FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx (Base Case) [ASSUMPTION].")

    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [f"{v:,.0f}" for v in cf_d["cfo"]],
        ["Capital Expenditures & Projects"] + [f"{v:,.0f}" for v in cf_d["capex"]],
        ["Contributions to Equity Inv."] + [f"{v:,.0f}" for v in cf_d["eq_contrib"]],
        ["Cash Flow from Investing (CFI)"] + [f"{v:,.0f}" for v in cf_d["cfi"]],
        ["Levered Free Cash Flow (LFCF)"] + [f"{v:,.0f}" for v in cf_d["lfcf"]],
        ["Common Dividends Paid"] + [f"{v:,.0f}" for v in cf_d["div_common"]],
        ["Cash Flow from Financing (CFF)"] + [f"{v:,.0f}" for v in cf_d["cff"]],
        ["Ending Cash & Equivalents"] + [f"{v:,.0f}" for v in cf_d["end_cash"]],
    ]
    add_table(doc, cols_full, cf_rows, highlight_rows={0, 4, 7}, font_size=7.0,
              caption="Table A-2: Consolidated Cash Flow Statement Summary (US GAAP, CAD Millions)",
              source="FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx (Base Case) [ASSUMPTION].")

    cols_bs = ["CAD Millions", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [f"{v:,.0f}" for v in bs_d["cash"]],
        ["Total Assets"] + [f"{v:,.0f}" for v in bs_d["total_assets"]],
        ["Total Gross Debt (Notes+LTD+Hyb)"] + [f"{v:,.0f}" for v in bs_d["gross_debt"]],
        ["Total Liabilities"] + [f"{v:,.0f}" for v in bs_d["total_liab"]],
        ["Controlling Interests Equity"] + [f"{v:,.0f}" for v in bs_d["ctrl_equity"]],
        ["Non-Controlling Interests (NCI)"] + [f"{v:,.0f}" for v in bs_d["nci"]],
        ["Total Equity"] + [f"{v:,.0f}" for v in bs_d["total_equity"]],
        ["Balance Check (Assets - L&E)"] + [f"{v:.2f}" for v in bs_d["bs_check"]],
        ["Adjusted Net Debt (Mgmt Basis)"] + [f"{v:,.0f}" for v in bs_d["adj_debt"]],
        ["Adj. Debt / Adj. Comp. EBITDA"] + [f"{v:.2f}x" for v in bs_d["adj_lev"]],
    ]
    add_table(doc, cols_bs, bs_rows, highlight_rows={1, 2, 6, 7, 9}, font_size=7.0,
              caption="Table A-3: Consolidated Balance Sheet & Deleveraging Summary (US GAAP, CAD Millions)",
              source="FY2025 Form 40-F, Q3 2026 Form 6-K, & TRP_Financial_Model_2026-11-30.xlsx (Base Case) [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources = [
        ("SEC EDGAR — FY2025 Form 40-F Annual Report, AIF, MD&A & Audited US GAAP Financial Statements (filed 2026-02-13)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000015/0001232384-26-000015-index.htm"),
        ("SEC EDGAR — Q3 2026 Form 6-K Quarterly Report, Unaudited Financial Statements, MD&A & Earnings Release (filed 2026-11-05)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000060/0001232384-26-000060-index.htm"),
        ("SEC EDGAR — Q2 2026 Form 6-K Quarterly Report (filed 2026-07-30)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000045/0001232384-26-000045-index.htm"),
        ("SEC EDGAR — Q1 2026 Form 6-K Quarterly Report (filed 2026-05-01)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000029/0001232384-26-000029-index.htm"),
        ("SEC EDGAR — 2026 Management Information Circular / Proxy Statement (Form 6-K, filed 2026-03-20)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000023/0001232384-26-000023-index.htm"),
        ("SEC EDGAR — Form 6-K: Next Phase of NGTL System Growth & Alberta Growth Connector (filed 2026-11-16)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000064/0001232384-26-000064-index.htm"),
        ("SEC EDGAR — Form 6-K: Indigenous Investment in Coastal GasLink (filed 2026-10-13)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000055/0001232384-26-000055-index.htm"),
        ("SEC EDGAR — Form 6-K: Coastal GasLink Phase 2 to Proceed Following LNG Canada FID (filed 2026-09-29)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000050/0001232384-26-000050-index.htm"),
        ("SEC EDGAR — Form 6-K: Sale of Guadalajara-Manzanillo Pipeline for C$560M / US$400M (filed 2026-09-22)",
         "https://www.sec.gov/Archives/edgar/data/1232384/000123238426000047/0001232384-26-000047-index.htm"),
        ("Bank of Canada / YCharts — Canada 10-Year Benchmark Bond Yield (3.65%, Nov 25–27, 2026)",
         "https://ycharts.com/indicators/canada_10_year_benchmark_bond_yield"),
        ("TC Energy Investor Relations — Official Executive Leadership Biographies",
         "https://www.tcenergy.com/about/people/"),
        ("UGI Corporation — Board of Directors Biography (Tina V. Faraca)",
         "https://www.ugicorp.com/board-member/tina-faraca/"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        r0 = p.add_run("• ")
        r0.font.name = "Calibri"; r0.font.size = Pt(9); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_body(
        doc,
        "Market Data Note: Historical share prices, 52-week ranges, 5-year monthly betas, FX spot rates (`CAD=X`), and peer comparable company financial metrics were retrieved via Yahoo Finance (`yfinance`) reflecting market closes as of November 27, 2026.",
        size=8.5,
    )

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status & Internal Review Notice:** This document is staged strictly as a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY**. It has not been approved for external client distribution, publication, or solicitation, and requires independent human analyst verification and supervisory sign-off prior to any distribution.",
        "**Not Investment Advice:** Nothing in this draft report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to purchase or sell financial instruments. Investors must perform their own due diligence and consult qualified financial, legal, and tax advisors.",
        "**Basis of Estimates, GAAP vs. Non-GAAP & Model Methodology:** Historical financial figures are extracted directly from TC Energy Corporation's audited Form 40-F and unaudited Form 6-K SEC EDGAR filings prepared under US GAAP in Canadian dollars (CAD). Forward projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and valuation weights represent explicit analyst estimates tagged `[ASSUMPTION]`. Non-GAAP metrics reported by management (Comparable EBITDA, Comparable EPS, Adjusted Debt/EBITDA) are separated from and reconciled to US GAAP measures (Operating Income / Segmented Earnings, Net Income from Continuing Operations, Reported Total Debt). Stock-Based Compensation is treated strictly as an operating expense in GAAP EBIT and DCF UFCF. Operating equity-method affiliates (Bruce Power, Sur de Texas, Coastal GasLink, Northern Border) are valued inside consolidated UFCF and Comparable EBITDA and are NOT double-counted in the Enterprise-to-Equity bridge.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Target prices are denominated in USD for NYSE: TRP (translated from CAD intrinsic values at verified 2026-11-27 spot USD/CAD = 1.4245) with TSX: TRP.TO CAD equivalents displayed alongside.",
    ]
    for d in disclaimers:
        add_body(doc, d, size=8.5)

    sign_rows = [
        ["Lead Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT — Pending Human Sign-Off"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Compliance Review: Pending"],
        ["Report Date / Valuation Date", "November 30, 2026 / November 27, 2026", "Model File: TRP_Financial_Model_2026-11-30.xlsx"],
    ]
    add_table(doc, ["Review Role", "Sign-Off Placeholder", "Control Metadata"], sign_rows, font_size=8.2, right_align_from=3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX report to {OUT_DOCX}")


if __name__ == "__main__":
    build_docx()
