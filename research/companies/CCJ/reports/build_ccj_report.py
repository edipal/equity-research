#!/usr/bin/env python3
"""
Programmatically assemble Cameco Corporation (NYSE: CCJ / TSX: CCO.TO) Institutional Initiating Coverage Report (.docx).
Reads live cached values directly from the LibreOffice-recalculated Excel model (data_only=True),
incorporates Task 1 Company Research prose verbatim, Task 3 Valuation Analysis, and embeds all 20 300 DPI PNG charts.
Zero raw markdown tokens in output.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("research/companies/CCJ")
MODEL_PATH = ROOT / "models/CCJ_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data/model_snapshot.json"
RESEARCH_MD = ROOT / "reports/CCJ_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/CCJ_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
CHART_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/CCJ_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ALT_HEX = "F4F7FB"
RED_BG = "FFC7CE"
RED_TXT = RGBColor(0x9C, 0x00, 0x06)
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x55, 0x55, 0x55)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, color_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_bottom_border(paragraph, color=NAVY_HEX, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/></w:pBdr>'
    )
    pPr.append(pBdr)


def add_rich_runs(p, text: str, base_size=9.5, base_color=DARK_RGB, base_bold=False, base_italic=False):
    """Parse markdown inline **bold**, *italic*, and `code` cleanly into python-docx runs with ZERO raw tokens."""
    # Strip backticks cleanly
    clean = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(clean):
        if m.start() > pos:
            r = p.add_run(clean[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        else:
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        pos = m.end()
    if pos < len(clean):
        r = p.add_run(clean[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


def add_section_heading(doc: Document, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    add_bottom_border(p, NAVY_HEX, "10")
    return p


def add_sub_heading(doc: Document, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_body_para(doc: Document, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_para(doc: Document, text: str, bullet_char="• ", size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None, font_size=8.0,
                     bold_row_indices: set[int] | None = None,
                     right_align_from: int = 1, footnote: str | None = None):
    bold_row_indices = bold_row_indices or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        c = hdr_cells[j]
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=40, bottom=40, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h.replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_bold_row = i in bold_row_indices
        bg = SUB_HEX if is_bold_row else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            c = row_obj.cells[j]
            set_cell_shading(c, bg)
            set_cell_margins(c, top=32, bottom=32, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            add_rich_runs(p, str(val), base_size=font_size, base_bold=is_bold_row)

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(5)
        add_rich_runs(pf, footnote, base_size=7.5, base_color=GREY_RGB, base_italic=True)
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc: Document, fname: str, fig_num: int, caption: str, width_in=5.85):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(CHART_DIR / fname), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(f"Figure {fig_num}: {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(8.2)
    r.font.italic = True
    r.font.color.rgb = GREY_RGB


def parse_md_section(md_text: str, heading_pattern: str) -> str:
    """Extract a markdown section between '## <heading>' and the next '## '."""
    m = re.search(rf"^##\s+{heading_pattern}.*$", md_text, re.M | re.I)
    if not m:
        return ""
    start = m.end()
    nxt = re.search(r"^##\s+", md_text[start:], re.M)
    end = start + nxt.start() if nxt else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, block: str):
    """Render clean markdown paragraphs, ### subheadings, bullets, and tables into native Word elements."""
    lines = block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_sub_heading(doc, line[4:].replace("`", "").replace("**", ""))
            i += 1
            continue
        if line.startswith("> "):
            quote_txt = line[2:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(5)
            add_rich_runs(p, quote_txt, base_size=8.8, base_color=NAVY_RGB, base_italic=True)
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            # Markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            bold_rows = set()
            for r_line in tbl_lines[2:]:
                cells = [c.strip() for c in r_line.strip("|").split("|")]
                if len(cells) < len(hdrs):
                    cells += [""] * (len(hdrs) - len(cells))
                cells = cells[:len(hdrs)]
                if any(c.startswith("**") and c.endswith("**") for c in cells[:2]):
                    bold_rows.add(len(data_rows))
                data_rows.append(cells)
            add_styled_table(doc, hdrs, data_rows, font_size=7.6, bold_row_indices=bold_rows, right_align_from=1)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            bullet_txt = line[2:] if line.startswith("- ") else re.sub(r"^\d+\.\s+", "", line)
            prefix = "■ " if line.startswith("- ") else f"{re.match(r'^(\d+\.)', line).group(1)} "
            add_bullet_para(doc, bullet_txt, bullet_char=prefix, size=9.2)
            i += 1
            continue
        # Regular paragraph (merge consecutive plain lines)
        para_parts = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "> ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_body_para(doc, " ".join(para_parts))


def build_docx():
    snap = json.loads(SNAP_PATH.read_text())
    H = snap["headline"]
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    res_md = RESEARCH_MD.read_text()
    val_md = VAL_MD.read_text()

    doc = Document()
    # Configure margins (0.65" all around -> 7.2" printable width on 8.5" Letter paper)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Cameco Corporation (NYSE: CCJ / TSX: CCO.TO) — Initiating Coverage | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Running footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("Institutional Equity Research Draft — Not Investment Advice | Analyst: [ANALYST NAME — REVIEW REQUIRED]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.color.rgb = GREY_RGB

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # ==========================================================================
    # Draft Warning Strip
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.rows[0].cells[0]
    c_dr.width = Inches(7.2)
    set_cell_shading(c_dr, RED_BG)
    set_cell_margins(c_dr, top=30, bottom=30, left=60, right=60)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0)
    p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"
    r_dr.font.size = Pt(8.5)
    r_dr.font.bold = True
    r_dr.font.color.rgb = RED_TXT

    # Navy Masthead Banner
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.rows[0].cells
    c_l.width = Inches(5.15)
    c_r.width = Inches(2.05)
    for c in (c_l, c_r):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=45, bottom=45, left=80, right=80)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(1)
    r1 = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Cameco Corporation (NYSE: CCJ / TSX: CCO.TO)")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.0); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB
    pl2 = c_l.add_paragraph()
    pl2.paragraph_format.space_before = Pt(1); pl2.paragraph_format.space_after = Pt(0)
    r3 = pl2.add_run("Energy / Nuclear Fuel Cycle & Reactor Technology  |  IFRS (CAD) -> USD Target")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.2); r3.font.italic = True; r3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 30, 2026\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(9.0); rr1.font.bold = True; rr1.font.color.rgb = WHITE_RGB
    rr2 = pr.add_run("[ANALYST NAME — REVIEW REQUIRED]\nMarket Close: 2026-11-27\nFX: 1.4245 USD/CAD")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(7.5); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Rating & Market Data Strip (2 rows x 4 columns)
    t_box = doc.add_table(rows=2, cols=4)
    t_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_box, color="D9E1F2")
    box_data = [
        [
            ("RATING", f"{H['rating']}", RED_TXT, RED_BG),
            ("12-MONTH TARGET PRICE", f"US${H['target_usd_rounded']:.2f} (C${H['target_cad_rounded']:.2f})", NAVY_RGB, SUB_HEX),
            ("CURRENT PRICE (NOV 27)", f"US${H['current_usd']:.2f} (C${H['current_cad']:.2f})", DARK_RGB, ALT_HEX),
            ("IMPLIED 12M RETURN", f"{H['implied_return_usd_pct']:+.1f}% USD ({H['implied_return_cad_pct']:+.1f}% CAD)", RED_TXT, ALT_HEX),
        ],
        [
            ("MARKET CAP / ENTERPRISE VALUE", f"US${H['mcap_usd_m']/1000:.2f}B / US${H['parent_ev_usd_m']/1000:.2f}B", DARK_RGB, "FFFFFF"),
            ("52-WEEK RANGE (CCJ / CCO)", "$56.75–$135.24 / C$80.83–C$182.72", DARK_RGB, "FFFFFF"),
            ("WACC / TERM g / EXIT MULT", f"{H['wacc_pct']:.2f}% / {H['term_g_pct']:.2f}% / {H['exit_mult']:.1f}x", DARK_RGB, "FFFFFF"),
            ("BEAR / BASE / BULL (USD)", "$23.08 / $52.74 / $84.05", DARK_RGB, "FFFFFF"),
        ],
    ]
    for r_i, row_items in enumerate(box_data):
        for c_i, (k_lbl, v_txt, v_col, bg_hex) in enumerate(row_items):
            cell = t_box.rows[r_i].cells[c_i]
            cell.width = Inches(1.8)
            set_cell_shading(cell, bg_hex)
            set_cell_margins(cell, top=24, bottom=24, left=40, right=40)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            rk = p.add_run(k_lbl + "\n")
            rk.font.name = "Calibri"; rk.font.size = Pt(6.8); rk.font.bold = True; rk.font.color.rgb = GREY_RGB
            rv = p.add_run(v_txt)
            rv.font.name = "Calibri"; rv.font.size = Pt(10.0 if r_i == 0 else 8.0); rv.font.bold = True; rv.font.color.rgb = v_col

    # Page 1 Headline & 4 Quantified Investment Bullets
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(3)
    p_hl.paragraph_format.space_after = Pt(2)
    r_hl = p_hl.add_run("Elite Western Nuclear Moat, Still-Stretched Valuation: Initiate at SELL (US$52.65 / C$75.00 Target)")
    r_hl.font.name = "Calibri"; r_hl.font.size = Pt(10.2); r_hl.font.bold = True; r_hl.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiate at SELL (US$52.65 / C$75.00 Target, -17.7% Downside):** After a 53% pullback from US$135.24, Cameco still carries a C$39.72B (US$27.88B) Market Cap and C$39.86B (US$27.98B) Parent Enterprise Value (C$42.09B / US$29.54B Proportional EV incl. 49% WEC net debt)—trading at **24.9x FY26E / 19.9x FY27E Proportional Adjusted EBITDA** and **43.1x FY27E Adjusted EPS** vs. 18.6x peer median forward P/E.",
        "**Contract Ceiling Lag & Key Lake Cost Inflation Compress Near-Term FCF:** Legacy capped contracts hold FY26E–FY28E realized U3O8 to **US$66.80–$79.00/lb** despite US$91.55 spot / US$98.00 term (Oct 2026). Extended Q3 Key Lake maintenance pushed Q3 unit costs +21% YoY to C$72.17/lb (FY26E C$67–$70/lb), while C$440–$490M CapEx drove 9M26 Levered FCF negative (-C$209.5M).",
        "**49% Westinghouse SOTP Rigor (C$9.98B / US$7.01B Equity Value = $16.09/sh):** Valuing Cameco's 49% Westinghouse stake at **18.5x FY27E EBITDA (C$660M)** implies US$17.5B 100% EV (C$12.21B 49% EV) less C$2,229M 49% non-recourse JV net debt and NCI. Sovereign US$80B US Govt / US$120B Korea AP1000 frameworks offer upside, but binding FIDs remain multi-year catalysts.",
        "**US$1.0B ATM Overhang & Entry Discipline:** Cameco's Nov 5, 2026 US$1.0B ATM equity program (~3.6% potential dilution) caps near-term rerating. Blending CAD Perpetuity DCF (9.21% WACC, 3.00% g → US$47.00), Exit Multiple DCF (16.5x FY30E Core → US$60.58), and FY27E SOTP Comps (US$52.56) yields **US$52.65 (C$75.00)**; constructive entry <US$44.00.",
    ]
    for b in p1_bullets:
        p_b = add_bullet_para(doc, b, bullet_char="■ ", size=7.9)
        p_b.paragraph_format.space_after = Pt(1.8)
        p_b.paragraph_format.line_spacing = 1.05

    # Figure 1 on Page 1 (compact 4.15" width so entire Tear Sheet + Summary Table fits on Page 1 cleanly!)
    add_chart(doc, "chart_01_stock_price_vs_benchmarks.png", 1,
              "Cameco (NYSE: CCJ) 2-Year Indexed Performance vs. URA ETF & S&P 500 (Nov 2024 – Nov 2026)", width_in=4.15)

    # Page 1 Compact Financial Summary Table (single-line labels + crisp 7.2pt fit on Page 1!)
    p1_hdrs = ["Key Metrics (C$M, except EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    is_s = snap["is"]
    cf_s = snap["cf"]
    p1_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2030E"]
    p1_rows = [
        ["Consolidated Rev. (IFRS, ex-WEC)"] + [f"{is_s['rev'][y]:,.1f}" for y in p1_yrs],
        ["Core Consol. EBITDA (SBC Exp.)"] + [f"{is_s['core_ebitda'][y]:,.1f}" for y in p1_yrs],
        ["49% Westinghouse Adj. EBITDA"] + [f"{is_s['wec_49_ebitda'][y]:,.1f}" for y in p1_yrs],
        ["Proportional Adj. EBITDA (Non-IFRS)"] + [f"{is_s['prop_ebitda'][y]:,.1f}" for y in p1_yrs],
        ["IFRS Diluted EPS (C$/sh)"] + [f"C${is_s['eps_dil'][y]:.2f}" for y in p1_yrs],
        ["Adjusted Diluted EPS (C$/sh)"] + [f"C${is_s['adj_eps'][y]:.2f}" for y in p1_yrs],
        ["Consolidated Levered FCF"] + [f"{cf_s['lfcf'][y]:,.1f}" for y in p1_yrs],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
                     font_size=7.2, bold_row_indices={0, 3, 6},
                     footnote="Source: Cameco Form 40-F (FY23–FY25), Q3 2026 Form 6-K, & CCJ_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS, KEY DEBATES & CATALYSTS
    # ==========================================================================
    p_s1 = add_section_heading(doc, "1. INVESTMENT THESIS, KEY DEBATES & CATALYST CALENDAR")
    p_s1.paragraph_format.page_break_before = True
    render_md_block(doc, parse_md_section(val_md, r"1\.\s*Executive Valuation Summary"))
    add_chart(doc, "chart_02_ccj_price_volume_drawdown.png", 2,
              "Cameco (NYSE: CCJ) Technical Price Action, Moving Averages & 12-Month SELL Target ($52.65)")
    add_sub_heading(doc, "Upcoming Catalysts & Rating Upgrade / Downgrade Triggers")
    render_md_block(doc, parse_md_section(val_md, r"7\.\s*Key Upcoming Catalysts"))

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW & ASSET FOOTPRINT (Task 1 Verbatim + Charts)
    # ==========================================================================
    add_section_heading(doc, "2. COMPANY OVERVIEW & ASSET FOOTPRINT")
    render_md_block(doc, parse_md_section(res_md, r"1\.\s*COMPANY OVERVIEW"))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 3,
              "Consolidated Revenue by Operating Segment (FY2022A–FY2030E, C$M — Excludes Equity-Method Westinghouse)")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 4,
              "Consolidated Revenue by Customer Geography (Americas, Europe, Asia — FY2022A–FY2030E)")
    add_chart(doc, "chart_09_mineral_reserves_grade_comparison.png", 5,
              "Cameco Tier-1 Attributable Mineral Reserves (~437M lbs) & Athabasca Ore Grade Dominance")

    # ==========================================================================
    # SECTION 3: COMPANY HISTORY & STRATEGIC TRANSFORMATION (Task 1 Verbatim)
    # ==========================================================================
    add_section_heading(doc, "3. COMPANY HISTORY & STRATEGIC TRANSFORMATION")
    render_md_block(doc, parse_md_section(res_md, r"2\.\s*COMPANY HISTORY"))

    # ==========================================================================
    # SECTION 4: MANAGEMENT TEAM & CORPORATE GOVERNANCE (Task 1 Verbatim)
    # ==========================================================================
    add_section_heading(doc, "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE")
    render_md_block(doc, parse_md_section(res_md, r"3\.\s*MANAGEMENT TEAM"))

    # ==========================================================================
    # SECTION 5: PRODUCTS, CONTRACT BOOK & WESTINGHOUSE 49% JV DEEP DIVE
    # ==========================================================================
    add_section_heading(doc, "5. PRODUCTS, CONTRACT PORTFOLIO & 49% WESTINGHOUSE DEEP DIVE")
    render_md_block(doc, parse_md_section(res_md, r"4\.\s*PRODUCTS"))
    add_chart(doc, "chart_05_contract_mix_evolution.png", 6,
              "Contract Pricing Disaggregation: Fixed-Price vs. Market-Related Revenue Mix (FY2022A–FY2030E)")
    add_chart(doc, "chart_06_uranium_volume_realized_price.png", 7,
              "Uranium Production, Sales Delivery Volumes & Realized Pricing Trajectory (FY2022A–FY2030E)")
    add_chart(doc, "chart_07_uranium_price_sensitivity_curve.png", 8,
              "Cameco Official Contract Portfolio Realized Price Sensitivity vs. Spot U3O8 (Sep 30, 2026)")
    add_chart(doc, "chart_08_uranium_unit_margin_cost.png", 9,
              "Uranium Realized Price vs. Unit Cost of Sales (C$/lb) & Implied Gross Margin Spread")
    add_chart(doc, "chart_12_westinghouse_ebitda_debt_bridge.png", 10,
              "49% Westinghouse Electric Company: Bear/Base/Bull EBITDA Scenarios & Non-Recourse Debt-to-Equity Bridge")

    # ==========================================================================
    # SECTION 6: CUSTOMERS, GO-TO-MARKET & INDUSTRY OVERVIEW
    # ==========================================================================
    add_section_heading(doc, "6. CUSTOMERS, GO-TO-MARKET & GLOBAL NUCLEAR FUEL CYCLE INDUSTRY")
    render_md_block(doc, parse_md_section(res_md, r"5\.\s*CUSTOMERS"))
    add_sub_heading(doc, "Global Nuclear Fuel Cycle Industry Dynamics")
    render_md_block(doc, parse_md_section(res_md, r"6\.\s*INDUSTRY OVERVIEW"))

    # ==========================================================================
    # SECTION 7: COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY (TAM)
    # ==========================================================================
    add_section_heading(doc, "7. COMPETITIVE LANDSCAPE & ADDRESSABLE MARKET (TAM)")
    render_md_block(doc, parse_md_section(res_md, r"7\.\s*COMPETITIVE LANDSCAPE"))
    add_sub_heading(doc, "Market Opportunity & Total Addressable Market (TAM)")
    render_md_block(doc, parse_md_section(res_md, r"8\.\s*MARKET OPPORTUNITY"))

    # ==========================================================================
    # SECTION 8: FINANCIAL ANALYSIS & 5-YEAR MODEL PROJECTIONS (Extracted Live from Excel)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "8. FINANCIAL ANALYSIS & 5-YEAR PROJECTION MODEL (FY2022A–FY2030E)")
    render_md_block(doc, parse_md_section(val_md, r"3\.\s*Financial Model Summary"))

    add_chart(doc, "chart_10_gross_ebit_margin_trajectory.png", 11,
              "Consolidated Gross Margin & IFRS Operating (EBIT) Margin Progression (FY2022A–FY2030E)")
    add_chart(doc, "chart_11_proportional_ebitda_bridge.png", 12,
              "Proportional Look-Through Adjusted EBITDA Composition (Core + 49% WEC + 40% JV Inkai)")

    # Extract Full Projected Balance Sheet Summary directly from Excel (data_only=True)
    add_sub_heading(doc, "Consolidated Balance Sheet & Liquidity Profile (IFRS, C$ Millions)")
    bs_ws = wb["Balance Sheet"]
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 10, 11]  # FY22A, 23A, 24A, 25A, Q3 26A, 26E, 27E, 29E, 30E
    bs_hdrs = ["Balance Sheet Item (C$M)"] + [str(bs_ws.cell(4, c).value) for c in bs_cols]
    bs_row_ids = [
        (8, "Cash & Short-Term Investments", True),
        (9, "Accounts Receivable", False),
        (10, "Inventories", False),
        (12, "Total Current Assets", True),
        (14, "Property, Plant & Equipment (Net)", False),
        (16, "Equity-Accounted Investees (WEC + Inkai)", False),
        (20, "Total Assets", True),
        (26, "Total Current Liabilities", False),
        (32, "Total Gross Parent Debt", True),
        (31, "Total Liabilities", False),
        (40, "Total Shareholders' Equity", True),
        (42, "Balance Check (Assets - L&E)", True),
    ]
    bs_table_rows = []
    bs_bolds = set()
    for idx_r, (r_num, lbl, is_b) in enumerate(bs_row_ids):
        if is_b:
            bs_bolds.add(idx_r)
        vals = [f"{bs_ws.cell(r_num, c).value:,.1f}" if r_num != 42 else f"{bs_ws.cell(r_num, c).value:.2f}" for c in bs_cols]
        bs_table_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdrs, bs_table_rows, font_size=7.2, bold_row_indices=bs_bolds,
                     footnote="Source: CCJ_Financial_Model_2026-11-30.xlsx (Balance Sheet tab, LibreOffice-recalculated). Balance Check = 0.00 every period across Bear/Base/Bull.")

    add_chart(doc, "chart_13_cfo_capex_fcf_inflection.png", 13,
              "Consolidated Operating Cash Flow, Parent Capital Expenditures & Levered FCF Inflection")
    add_chart(doc, "chart_15_balance_sheet_debt_maturity.png", 14,
              "Parent Balance Sheet Cash vs. Gross Debt & Unsecured Debenture Maturity Schedule")
    add_chart(doc, "chart_16_eps_ifrs_vs_adjusted.png", 15,
              "IFRS Diluted EPS vs. Non-IFRS Adjusted Diluted EPS Reconciliation (C$/sh)")

    # ==========================================================================
    # SECTION 9: MULTI-METHODOLOGY VALUATION ANALYSIS (DCF + WEC/INKAI SOTP + COMPS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "9. VALUATION ANALYSIS: WACC, CORE DCF, 49% WESTINGHOUSE SOTP & COMPS")
    render_md_block(doc, parse_md_section(val_md, r"2\.\s*Capitalization"))
    render_md_block(doc, parse_md_section(val_md, r"4\.\s*Valuation Methodology 1"))

    add_chart(doc, "chart_14_core_ufcf_dcf_bridge.png", 16,
              "5-Year Core Consolidated UFCF Ramp & Perpetuity DCF Enterprise-to-Equity Decomposition")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 17,
              "Perpetuity DCF 2-Way Sensitivity Heatmap — Implied NYSE: CCJ Price (US$, WACC × Terminal g)")

    add_sub_heading(doc, "Comparable Companies & Sum-of-the-Parts (SOTP) Benchmarking")
    render_md_block(doc, parse_md_section(val_md, r"5\.\s*Valuation Methodology 3"))
    add_chart(doc, "chart_17_peer_ev_ebitda_comparison.png", 18,
              "Nuclear Power, Nuclear OEM & Uranium Peer Comparison — EV / EBITDA Multiples")
    add_chart(doc, "chart_18_peer_forward_pe_comparison.png", 19,
              "Nuclear & Uranium Peer Valuation Comparison — Forward P/E Multiples")

    add_sub_heading(doc, "Scenario Analysis & Multi-Methodology Valuation Football Field")
    render_md_block(doc, parse_md_section(val_md, r"6\.\s*Scenario Analysis"))
    add_chart(doc, "chart_32_valuation_football_field.png", 20,
              "Cameco Corporation (NYSE: CCJ) Multi-Methodology Valuation Football Field (USD per Share)")

    # ==========================================================================
    # SECTION 10: COMPREHENSIVE RISK ASSESSMENT (Task 1 Verbatim — 12 Risks)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "10. COMPREHENSIVE RISK ASSESSMENT")
    render_md_block(doc, parse_md_section(res_md, r"9\.\s*RISK ASSESSMENT"))

    # ==========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # ==========================================================================
    add_section_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILING REFERENCES")
    render_md_block(doc, parse_md_section(res_md, r"10\.\s*DATA SOURCES"))

    # ==========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Research Status:** This initiating coverage document is staged strictly as an internal draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for review, verification, and sign-off by a qualified human equity analyst (`[ANALYST NAME — REVIEW REQUIRED]`). It has not been approved for external distribution, publication, or client circulation.",
        "**Not Investment Advice:** Nothing contained in this report or its accompanying financial model (`CCJ_Financial_Model_2026-11-30.xlsx`) constitutes personalized investment advice, a solicitation, or an offer to buy, sell, or hold any security. Investors must conduct independent due diligence and consult registered financial advisors.",
        "**Rating Scale Definition:** Our standardized 12-month expected return scale assigns **BUY** for expected total/price upside >= +15.0%, **HOLD** for expected returns between -10.0% and +15.0%, and **SELL** for expected downside <= -10.0%. Cameco's 12-month target price of US$52.65 (C$75.00) implies -17.7% USD (-17.8% CAD) return relative to the November 27, 2026 closing price of US$63.97 (C$91.19), corresponding to a **SELL** rating.",
        "**Accounting, Currency & Forward-Looking Estimates:** Historical financial figures reflect Cameco Corporation's audited IFRS filings (Form 40-F for FY2022–FY2025) and unaudited interim Form 6-K filings (Q3 2026 ended September 30, 2026) in Canadian dollars. All forward projections (FY2026E–FY2030E), uranium price decks, Westinghouse growth trajectories, WACC assumptions, and valuation multiples represent explicit analyst estimates (`[ASSUMPTION]`) subject to material operational, regulatory, commodity-price, and macroeconomic risks.",
        "**Analyst Review Sign-Off:** Reviewed By: `[ANALYST NAME — REVIEW REQUIRED]`  |  Supervisory Analyst: `[SUPERVISORY REVIEW REQUIRED]`  |  Date: `2026-11-30`.",
    ]
    for d_txt in disclaimers:
        add_body_para(doc, d_txt, space_after=4.0, size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,d} bytes)")


if __name__ == "__main__":
    build_docx()
