#!/usr/bin/env python3
"""
Task 5 Institutional Initiating Coverage Report Assembler (.docx)
Novo Nordisk A/S (NYSE: NVO 1:1 USD ADR / CPH: NOVO-B.CO)
Report Date: 2026-11-30 | Market Close: 2026-11-27

Reads strictly from:
  - Audited Excel Model: research/companies/NVO/models/NVO_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 1 Research Document: research/companies/NVO/reports/NVO_Research_Document_2026-11-30.md
  - Task 3 Valuation Analysis: research/companies/NVO/reports/NVO_Valuation_Analysis_2026-11-30.md
  - Living Thesis: research/companies/NVO/thesis.md
  - Task 4 300-DPI Charts: research/companies/NVO/reports/charts/*.png (22 charts)

Outputs:
  - research/companies/NVO/reports/NVO_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/NVO")
MODEL_PATH = BASE / "models/NVO_Financial_Model_2026-11-30.xlsx"
RES_MD = BASE / "reports/NVO_Research_Document_2026-11-30.md"
VAL_MD = BASE / "reports/NVO_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE / "thesis.md"
CHART_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/NVO_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_BG = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x55, 0x55, 0x55)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
GREEN_RGB = RGBColor(0x1E, 0x56, 0x31)


def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CCCCCC"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def clean_inline_md(text: str, strip_stars: bool = False) -> str:
    """Strip markdown links/backticks (and optionally **/*) while keeping clean readable text."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    text = text.replace("`", "")
    if strip_stars:
        text = text.replace("**", "").replace("*", "")
    return text.strip()


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB, base_bold=False):
    """Parse **bold** and *italic* cleanly into native python-docx runs with ZERO raw markdown tokens."""
    text = clean_inline_md(text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.bold = base_bold
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Remove any stray single/double asterisks
            clean_tok = tok.replace("**", "").replace("*", "")
            r = p.add_run(clean_tok)
            r.bold = base_bold
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color


def add_heading_bar(doc, text: str, level: int = 1):
    clean_text = clean_inline_md(text, strip_stars=True)
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(clean_text.upper())
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(12.5)
        r.font.color.rgb = NAVY_RGB
    else:
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(clean_text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.color.rgb = NAVY_RGB
    return p


def add_body_para(doc, text: str, space_after=4.0, bullet=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bullet:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        rb = p.add_run("■  ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.5)
        rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=9.5, base_color=DARK_RGB)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     highlight_last=False, highlight_rows=None, font_size=8.0, align_right_from=1):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_inline_md(h, strip_stars=True))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = (highlight_last and i == len(rows) - 1) or (i in highlight_rows)
        bg = MBLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            s = str(val)
            add_formatted_runs(p, s, base_size=font_size, base_color=DARK_RGB, base_bold=is_hl)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc, fname: str, caption: str, width_in: float = 5.9):
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        print(f"WARNING: Missing chart {fname}")
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(caption)
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))


def render_md_section(doc, md_text: str):
    """Render clean markdown text (headings, paragraphs, bullets, tables) into native DOCX."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---" or line.startswith("> **DRAFT"):
            i += 1
            continue
        # Table block
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl = {len(trows) - 1} if trows and any(k in trows[-1][0].lower() for k in ["total", "blended", "probability", "headline", "novo nordisk"]) else set()
            add_styled_table(doc, hdrs, trows, font_size=7.6, highlight_rows=hl)
            continue
        if line.startswith("### "):
            add_heading_bar(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("## "):
            add_heading_bar(doc, line[3:].strip(), level=1)
            i += 1
            continue
        if line.startswith("* ") or line.startswith("- "):
            add_body_para(doc, line[2:].strip(), space_after=2.5, bullet=True)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_body_para(doc, line, space_after=3.0, bullet=False)
            i += 1
            continue
        # Paragraph
        add_body_para(doc, line, space_after=4.0)
        i += 1


def extract_md_sections(path: Path) -> dict[str, str]:
    txt = path.read_text()
    parts = re.split(r"\n(?=## \d+\. )", txt)
    out = {}
    for p in parts:
        m = re.match(r"## (\d+)\.\s+([^\n]+)", p.strip())
        if m:
            out[m.group(1)] = p.strip()
    return out


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page setup (0.65" margins -> 7.2" printable width)
    for sec in doc.sections:
        sec.top_margin = Inches(0.6)
        sec.bottom_margin = Inches(0.6)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header & footer on pages 2+
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Novo Nordisk A/S (NYSE: NVO / CPH: NOVO-B.CO)  |  Initiating Coverage  |  2026-11-30")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = GREY_RGB

        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.font.color.rgb = RED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER & EXECUTIVE SUMMARY
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.cell(0, 0)
    set_cell_shading(c_dr, RED_BG)
    set_cell_margins(c_dr, top=40, bottom=40, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  STAGE FOR ANALYST SIGN-OFF")
    r_dr.bold = True; r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.color.rgb = RED_RGB

    # Masthead Banner
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_m1, c_m2 = t_mast.cell(0, 0), t_mast.cell(0, 1)
    set_cell_shading(c_m1, NAVY_HEX); set_cell_shading(c_m2, NAVY_HEX)
    set_cell_margins(c_m1, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_m2, top=80, bottom=80, left=60, right=100)
    c_m1.width = Inches(4.8); c_m2.width = Inches(2.4)

    pm1 = c_m1.paragraphs[0]; pm1.paragraph_format.space_after = Pt(2)
    r1 = pm1.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n"); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pm1.add_run("Novo Nordisk A/S (NYSE: NVO / CPH: NOVO-B.CO)\n"); r2.font.name = "Calibri"; r2.font.size = Pt(15); r2.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r3 = pm1.add_run("Priced for Permanent Decline While Oral GLP-1 & FCF Inflect: Initiate Buy"); r3.font.name = "Calibri"; r3.font.size = Pt(10); r3.italic = True; r3.font.color.rgb = RGBColor(0xEE, 0xEE, 0xEE)

    pm2 = c_m2.paragraphs[0]; pm2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pm2.paragraph_format.space_after = Pt(0)
    r4 = pm2.add_run("RATING: BUY\n"); r4.font.name = "Calibri"; r4.font.size = Pt(14); r4.bold = True; r4.font.color.rgb = RGBColor(0xA9, 0xD1, 0x8E)
    r5 = pm2.add_run("12M Target: $57.00 (DKK 390)\n"); r5.font.name = "Calibri"; r5.font.size = Pt(10.5); r5.bold = True; r5.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r6 = pm2.add_run("Price Return: +39.4% (+43.6% Total)\nReport Date: 2026-11-30\n[ANALYST NAME — REVIEW REQUIRED]"); r6.font.name = "Calibri"; r6.font.size = Pt(8); r6.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Key Market Data Strip
    cur_usd = float(ws_dcf["C8"].value)
    cur_dkk = float(ws_dcf["C20"].value)
    fx_val = float(ws_dcf["C9"].value)
    tgt_raw = float(ws_val["B8"].value)
    tgt_rnd = float(ws_val["B9"].value)
    tgt_dkk = float(ws_val["C9"].value)
    mcap_usd = float(ws_dcf["C12"].value) / fx_val / 1000.0
    ev_usd = float(ws_dcf["C18"].value) / fx_val / 1000.0
    wacc_v = float(ws_wacc["C30"].value) * 100.0
    div_y = float(ws_val["B11"].value) * 100.0

    add_styled_table(
        doc,
        ["NYSE: NVO Close", "NOVO-B.CO Close", "12M Target (USD / DKK)", "Market Cap / EV (USD)", "52W Range (NVO)", "DKK WACC / g", "Div Yield / FX"],
        [[
            f"${cur_usd:.2f} (11/27)", f"DKK {cur_dkk:.2f}",
            f"${tgt_rnd:.0f} (${tgt_raw:.2f}) / DKK {tgt_dkk:.0f}",
            f"${mcap_usd:.1f}B / ${ev_usd:.1f}B",
            "$35.12 – $64.16",
            f"{wacc_v:.2f}% / 1.75%",
            f"{div_y:.1f}% / {fx_val:.4f}"
        ]],
        font_size=7.8, align_right_from=0
    )

    # 4 Quantified Executive Thesis Bullets
    p_th = doc.add_paragraph(); p_th.paragraph_format.space_before = Pt(2); p_th.paragraph_format.space_after = Pt(2)
    rt = p_th.add_run("INVESTMENT SUMMARY & KEY THESIS PILLARS"); rt.bold = True; rt.font.name = "Calibri"; rt.font.size = Pt(10); rt.font.color.rgb = NAVY_RGB

    exec_bullets = [
        "**Historic -72% Derating Prices Structural Contraction Despite 80% Gross Margins:** Trading at $41.07 (DKK 280.60), Novo Nordisk commands just 8.7x FY2026E Core EBITDA (9.2x FY2027E trough EBITDA) and 13.3x FY2027E Adjusted Diluted EPS — a -41% EV/EBITDA and -24% Forward P/E discount to global biopharma peers (14.7x / 17.4x medians) despite delivering #2-highest EBITDA margins (48.8%) and a 4.2% dividend yield.",
        "**First-Mover Oral GLP-1 Breakout Offsets U.S. Pricing Reset:** FDA-approved in Dec 2025 and launched Jan 2026 across 8 countries, Wegovy® pill scaled to DKK 5,394M in Q3 2026 (DKK 10,868M in 9M 2026), keeping Novo at >50% U.S. branded obesity NBRx share and driving Q3 2026 guidance raises (-2% to +2% CER sales & EBIT; DKK 60B–70B FCF).",
        "**Post-Peak CapEx Moderation Unlocks DKK 95B–119B Annual FCF (FY28E–FY31E):** Following the $11.7B Catalent 3-site fill-finish acquisition and peak DKK 60.1B FY2025 CapEx, management guided FY2026 CapEx down to ~DKK 50B and declining thereafter — driving FCF margin expansion from 19.1% (FY25A) toward 31.9%–32.6% (FY30E–FY31E) while funding resumed buybacks (DKK 15B 2026 program) and a DKK 11.70+ progressive dividend.",
        "**Conservative Valuation Explicitly Prices 2027 IRA/WAC Reset & 2031–32 Semaglutide LOE:** Even modeling flat/trough FY2027E sales (-0.7% vs FY26E Adj on $274 IRA MFP & $675 WAC cuts), 2031 EU/JP LOE, 1.75% perpetuity g, 10.5x exit EBITDA, and SBC strictly expensed in IFRS EBIT/UFCF, our 50% DCF Perp ($57.32) / 25% DCF Exit ($53.76) / 25% Comps ($60.67) blend yields $57.27 ($57.00 / DKK 390.00 target; +39.4% upside; Bear $35.41 / Bull $86.04)."
    ]
    for b in exec_bullets:
        add_body_para(doc, b, space_after=2.5, bullet=True)

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_performance_5y.png",
              "Figure 1: Novo Nordisk A/S (NYSE: NVO) — 5-Year Share Price Performance, Moving Averages & 12M Target ($57.00)",
              width_in=5.85)

    # Page 1 Financial Summary Table (Live from Excel!)
    p_fs = doc.add_paragraph(); p_fs.paragraph_format.space_before = Pt(3); p_fs.paragraph_format.space_after = Pt(2); p_fs.paragraph_format.keep_with_next = True
    rfs = p_fs.add_run("Table 1: Financial Summary & Valuation Multiples (IFRS, DKK Millions Except Per-Share; Base Case [ASSUMPTION for E])")
    rfs.bold = True; rfs.font.name = "Calibri"; rfs.font.size = Pt(8.8); rfs.font.color.rgb = NAVY_RGB

    yr_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    yr_hdrs = ["Metric (DKKM / DKK)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    def row_fmt(ws, r, kind="int"):
        vals = []
        for c in yr_cols:
            v = float(ws.cell(r, c).value or 0.0)
            if kind == "int": vals.append(f"{v:,.0f}")
            elif kind == "pct": vals.append(f"{v*100:.1f}%")
            elif kind == "dec2": vals.append(f"{v:.2f}")
            elif kind == "mult": vals.append(f"{v:.1f}x")
        return vals

    ev_dkk = float(ws_dcf["C18"].value)
    px_dkk = float(ws_dcf["C10"].value)
    pe_row = [f"{px_dkk / float(ws_is.cell(44, c).value):.1f}x" for c in yr_cols]
    ev_eb_row = [f"{ev_dkk / float(ws_is.cell(37, c).value):.1f}x" for c in yr_cols]

    fin_sum_rows = [
        ["Underlying Net Sales (Excl. 340B)"] + row_fmt(ws_rev, 30, "int"),
        ["Reported IFRS Net Sales"] + row_fmt(ws_rev, 33, "int"),
        ["Non-IFRS Adjusted EBIT (SBC Exp.)"] + row_fmt(ws_is, 41, "int"),
        ["  Adjusted EBIT Margin %"] + row_fmt(ws_is, 42, "pct"),
        ["Core Recurring EBITDA (SBC Exp.)"] + row_fmt(ws_is, 37, "int"),
        ["IFRS Net Profit"] + row_fmt(ws_is, 23, "int"),
        ["IFRS Diluted EPS (DKK)"] + row_fmt(ws_is, 28, "dec2"),
        ["Non-IFRS Adjusted Diluted EPS (DKK)"] + row_fmt(ws_is, 44, "dec2"),
        ["PP&E CapEx (DKKM)"] + [f"{-float(ws_cf.cell(15, c).value):,.0f}" for c in yr_cols],
        ["Free Cash Flow (CFO - CapEx)"] + row_fmt(ws_cf, 30, "int"),
        ["Dividend Per Share (DKK)"] + row_fmt(ws_is, 45, "dec2"),
        ["EV / Core EBITDA (at $41.07)"] + ev_eb_row,
        ["P / Adjusted Diluted EPS (at $41.07)"] + pe_row,
    ]
    add_styled_table(doc, yr_hdrs, fin_sum_rows, font_size=7.4, highlight_rows={0, 4, 6, 9})

    doc.add_page_break()

    # =========================================================================
    # BODY SECTIONS: TASK 1 RESEARCH VERBATIM + INTEGRATED TASK 4 CHARTS
    # =========================================================================
    t1_secs = extract_md_sections(RES_MD)

    # Section 1: Company Overview
    render_md_section(doc, t1_secs["1"])
    add_chart(doc, "chart_16_patients_reached_scale.png",
              "Figure 2: Global Patient Reach Expansion (47.8M Total; Obesity Patients +75% YoY to 5.6M in 9M 2026)", width_in=5.8)

    # Section 2: Company History
    render_md_section(doc, t1_secs["2"])

    # Section 3: Management Team & Governance
    render_md_section(doc, t1_secs["3"])

    # Section 4: Products & Services + Core Charts 03, 05, 06, 17
    render_md_section(doc, t1_secs["4"])
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 (Core): Underlying Net Sales by Product Franchise (FY2023A–FY2031E, DKK Billions)", width_in=5.9)
    add_chart(doc, "chart_05_obesity_franchise_inflection.png",
              "Figure 4: Obesity & MASH Franchise Evolution — Injectable to Oral Wegovy® Pill & Next-Gen Pipeline", width_in=5.8)
    add_chart(doc, "chart_17_patent_expiry_and_pipeline_timeline.png",
              "Figure 5: Semaglutide Patent Exclusivity Cliff (2026–2032) vs. Next-Generation Pipeline Runway", width_in=5.9)
    add_chart(doc, "chart_06_glp1_diabetes_vs_ira_loe.png",
              "Figure 6: Semaglutide Revenue Concentration vs. Next-Gen & Rare Disease Diversification Mix", width_in=5.75)

    # Section 5: Customers & Go-to-Market + Charts 04, 07, 15
    render_md_section(doc, t1_secs["5"])
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7 (Core): Underlying Net Sales by Geographic Region (FY2023A–FY2031E, DKK Billions)", width_in=5.9)
    add_chart(doc, "chart_07_us_vs_international_growth_divergence.png",
              "Figure 8: 9M 2026 Actual CER Sales Growth Divergence Across Regions and Therapeutic Areas", width_in=5.75)
    add_chart(doc, "chart_15_working_capital_rebate_reset.png",
              "Figure 9: Balance Sheet US Rebate & Sales Deductions Reset Following 340B Reversal & 2027 WAC Cut", width_in=5.75)

    # Section 6: Industry Overview
    render_md_section(doc, t1_secs["6"])

    # Section 7: Competitive Landscape + Chart 02
    render_md_section(doc, t1_secs["7"])
    add_chart(doc, "chart_02_relative_performance_vs_lly_xlv_spx.png",
              "Figure 10: 3-Year Indexed Total Return Performance — NVO vs. Eli Lilly (LLY), XLV & S&P 500", width_in=5.8)

    # Section 8: Market Opportunity (TAM)
    render_md_section(doc, t1_secs["8"])

    # =========================================================================
    # FINANCIAL MODELING, PROJECTIONS & SCENARIO ANALYSIS (LIVE EXCEL TABLES)
    # =========================================================================
    add_heading_bar(doc, "9. FINANCIAL MODEL PROJECTIONS & SCENARIO ANALYSIS (IFRS, DKK MILLIONS)", level=1)
    add_body_para(
        doc,
        "Our integrated 9-tab financial model (NVO_Financial_Model_2026-11-30.xlsx, 1,722 live formulas, zero errors, zero uncached formulas, Balance Sheet Check = 0.00 across Bear/Base/Bull) anchors on audited FY2023A–FY2025A Form 20-F statements and Q3/9M 2026 Form 6-K interim actuals, projecting FY2026E as a current-year bridge (incorporating Q1 2026's one-time DKK 26,760M 340B provision reversal and 9M 2026's DKK 15,037M non-cash impairments) followed by a clean 5-year explicit forecast (FY2027E–FY2031E). Stock-Based Compensation (DKK 1,435M in FY2025A; DKK 1,650M–2,400M projected) remains strictly expensed in IFRS EBIT and DCF UFCF."
    )

    # Revenue Segment & Geo Summary Table
    add_heading_bar(doc, "9.1 Revenue Model Summary by Product & Geography (Base Case, DKKM)", level=2)
    rev_tbl = [
        ["Ozempic® (Injectable)"] + row_fmt(ws_rev, 6),
        ["Ozempic® Pill / Rybelsus®"] + row_fmt(ws_rev, 7),
        ["Victoza®"] + row_fmt(ws_rev, 8),
        ["Wegovy® Injectable"] + row_fmt(ws_rev, 11),
        ["Wegovy® Pill (Oral 25mg)"] + row_fmt(ws_rev, 12),
        ["Next-Gen Obesity & MASH"] + row_fmt(ws_rev, 14),
        ["Insulin & Other Diabetes"] + row_fmt(ws_rev, 22),
        ["Rare Disease (Blood & Endo.)"] + row_fmt(ws_rev, 28),
        ["Underlying Net Sales (Excl. 340B)"] + row_fmt(ws_rev, 30),
        ["One-Time 340B Reversal"] + row_fmt(ws_rev, 32),
        ["Total Reported IFRS Net Sales"] + row_fmt(ws_rev, 33),
        ["  US Operations (Underlying)"] + row_fmt(ws_rev, 37),
        ["  International Operations"] + row_fmt(ws_rev, 45),
    ]
    add_styled_table(doc, yr_hdrs, rev_tbl, font_size=7.3, highlight_rows={8, 10})

    # Income Statement Summary Table
    add_heading_bar(doc, "9.2 Consolidated IFRS Income Statement & Non-IFRS Reconciliation (DKKM)", level=2)
    is_tbl = [
        ["Reported IFRS Net Sales"] + row_fmt(ws_is, 6),
        ["Cost of Goods Sold"] + row_fmt(ws_is, 8),
        ["Gross Profit (IFRS)"] + row_fmt(ws_is, 9),
        ["  Gross Margin % (IFRS)"] + row_fmt(ws_is, 10, "pct"),
        ["Sales & Distribution Costs"] + row_fmt(ws_is, 11),
        ["Research & Development Costs"] + row_fmt(ws_is, 12),
        ["Administrative Costs"] + row_fmt(ws_is, 13),
        ["Other Operating Inc./(Exp.)"] + row_fmt(ws_is, 14),
        ["Operating Profit (IFRS EBIT)"] + row_fmt(ws_is, 15),
        ["  IFRS EBIT Margin %"] + row_fmt(ws_is, 16, "pct"),
        ["Net Financial Items"] + row_fmt(ws_is, 19),
        ["Income Taxes"] + row_fmt(ws_is, 21),
        ["Net Profit (IFRS)"] + row_fmt(ws_is, 23),
        ["IFRS Diluted EPS (DKK)"] + row_fmt(ws_is, 28, "dec2"),
        ["Non-IFRS Adjusted EBIT"] + row_fmt(ws_is, 41),
        ["Core Recurring EBITDA (SBC Exp.)"] + row_fmt(ws_is, 37),
        ["Non-IFRS Adjusted Diluted EPS (DKK)"] + row_fmt(ws_is, 44, "dec2"),
    ]
    add_styled_table(doc, yr_hdrs, is_tbl, font_size=7.2, highlight_rows={2, 8, 12, 15, 16})

    add_chart(doc, "chart_08_gross_ebit_ebitda_margins.png",
              "Figure 11: Gross Margin, Core Recurring EBITDA Margin & Adjusted EBIT Margin (FY2023A–FY2031E)", width_in=5.8)
    add_chart(doc, "chart_09_opex_efficiency_restructuring.png",
              "Figure 12: Operating Expense Ratio Evolution — 2025 Transformation S&D Savings vs. R&D Reinvestment", width_in=5.75)
    add_chart(doc, "chart_10_ebit_and_eps_trajectory.png",
              "Figure 13: Adjusted Operating Profit (DKKB) & Adjusted Diluted EPS Trajectory (FY2023A–FY2031E)", width_in=5.8)

    # Cash Flow & Balance Sheet Summary Table
    add_heading_bar(doc, "9.3 Cash Flow, Free Cash Flow & Balance Sheet Highlights (DKKM)", level=2)
    cf_bs_tbl = [
        ["Cash Flow from Operations (CFO)"] + row_fmt(ws_cf, 11),
        ["PP&E Capital Expenditures"] + row_fmt(ws_cf, 15),
        ["Intangible / BD Additions"] + row_fmt(ws_cf, 14),
        ["Free Cash Flow (CFO - PP&E CapEx)"] + row_fmt(ws_cf, 30),
        ["  FCF Margin (% of Adj. Sales)"] + row_fmt(ws_cf, 31, "pct"),
        ["Dividends Paid"] + row_fmt(ws_cf, 21),
        ["Share Repurchases"] + row_fmt(ws_cf, 20),
        ["Ending Cash & Equivalents"] + row_fmt(ws_bs, 19),
        ["Total Gross Borrowings (incl. Leases)"] + row_fmt(ws_bs, 48),
        ["Net Debt (IFRS incl. Leases)"] + row_fmt(ws_bs, 50),
        ["Total Assets"] + row_fmt(ws_bs, 21),
        ["Total Shareholders' Equity"] + row_fmt(ws_bs, 27),
        ["Balance Sheet Check (= 0.00)"] + row_fmt(ws_bs, 44, "dec2"),
    ]
    add_styled_table(doc, yr_hdrs, cf_bs_tbl, font_size=7.2, highlight_rows={0, 3, 9, 12})

    add_chart(doc, "chart_11_capex_peak_and_fcf_inflection.png",
              "Figure 14: Post-Peak CapEx Moderation & Free Cash Flow Inflection (FY2023A–FY2031E)", width_in=5.85)
    add_chart(doc, "chart_12_capital_allocation_waterfall.png",
              "Figure 15: Capital Deployment — Reinvestment vs. Shareholder Cash Returns (Dividends + Buybacks)", width_in=5.8)
    add_chart(doc, "chart_13_balance_sheet_deleveraging.png",
              "Figure 16: Balance Sheet Deleveraging — Gross Borrowings, Cash & Net Debt / Core EBITDA", width_in=5.8)
    add_chart(doc, "chart_14_dividend_and_payout_profile.png",
              "Figure 17: Progressive Dividend Per Share Trajectory (DKK) & Yield vs. 10 Biopharma Peers", width_in=5.9)

    # Scenario Analysis Chart
    add_heading_bar(doc, "9.4 Bear / Base / Bull Scenario Analysis (Single Workbook Case Toggle)", level=2)
    add_body_para(
        doc,
        "Toggling the single workbook Case selector (Scenarios!B5: 1=Bear, 2=Base, 3=Bull) dynamically recalculates all product revenues, margins, CapEx, buybacks, debt paydown, balance sheets (BS Check = 0.00 and Min Cash >= DKK 18.3B across all 3 scenarios), and DCF valuations. Bear Case (25% probability, $35.41 / DKK 241.20) models severe 2027 IRA/WAC commercial spillover (-3.0% 5Y CAGR, 38.3% FY31E EBIT margin, g=1.00%, 8.5x exit). Base Case (55% probability, $57.27 / DKK 390.14) models a 2027 reset followed by Wegovy® pill and CagriSema/Zenagamtide recovery (+3.4% CAGR, 42.5% EBIT margin, g=1.75%, 10.5x exit). Bull Case (20% probability, $86.04 / DKK 586.13) models rapid oral obesity leadership and pipeline outperformance (+8.8% CAGR, 46.5% EBIT margin, g=2.25%, 12.5x exit)."
    )
    add_chart(doc, "chart_20_scenario_revenue_ebit_comparison.png",
              "Figure 18: Bear / Base / Bull Revenue Trajectories & Asymmetric Valuation Skew (25% / 55% / 20%)", width_in=5.9)

    # =========================================================================
    # SECTION 10: VALUATION ANALYSIS (FROM TASK 3 + CORE CHARTS 24, 25, 28, 32)
    # =========================================================================
    add_heading_bar(doc, "10. VALUATION ANALYSIS & 12-MONTH TARGET PRICE ($57.00 / DKK 390.00)", level=1)
    t3_secs = extract_md_sections(VAL_MD)
    for k in ["1", "2", "3"]:
        if k in t3_secs:
            # Strip top "## k. " so it renders as subsection cleanly
            body_k = re.sub(r"^## \d+\.\s+([^\n]+)", r"### 10." + k + r" \1", t3_secs[k])
            render_md_section(doc, body_k)

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 (Core): Live-Formula 5x5 DCF Sensitivity Heatmaps — WACC x Terminal g & WACC x Exit Multiple", width_in=5.95)

    if "4" in t3_secs:
        body_4 = re.sub(r"^## 4\.\s+([^\n]+)", r"### 10.4 \1", t3_secs["4"])
        render_md_section(doc, body_4)
    add_chart(doc, "chart_24_peer_margins_vs_ev_ebitda.png",
              "Figure 20: Global Biopharma Valuation Dislocation — Core EBITDA Margin vs. EV/EBITDA (10 Peers)", width_in=5.8)
    add_chart(doc, "chart_25_peer_multiples_comparison.png",
              "Figure 21: Global Biopharma Trading Multiples Comparison — EV/EBITDA & Forward P/E", width_in=5.9)

    if "5" in t3_secs:
        body_5 = re.sub(r"^## 5\.\s+([^\n]+)", r"### 10.5 \1", t3_secs["5"])
        render_md_section(doc, body_5)
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 (Core): Multi-Methodology Valuation Football Field — NYSE: NVO (USD) & NOVO-B.CO (DKK Parity)", width_in=5.95)

    if "6" in t3_secs:
        body_6 = re.sub(r"^## 6\.\s+([^\n]+)", r"### 10.6 \1", t3_secs["6"])
        render_md_section(doc, body_6)

    # =========================================================================
    # SECTION 11: RISK ASSESSMENT (FROM TASK 1 SECTION 9)
    # =========================================================================
    risk_txt = re.sub(r"^## 9\.\s+", "## 11. ", t1_secs["9"])
    render_md_section(doc, risk_txt)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES (FROM TASK 1 SECTION 10)
    # =========================================================================
    src_txt = re.sub(r"^## 10\.\s+", "## APPENDIX A: ", t1_secs["10"])
    render_md_section(doc, src_txt)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared for internal research review and sign-off by [ANALYST NAME — REVIEW REQUIRED] and has not been approved for external publication, client distribution, or trade execution.",
        "**Not Personalized Investment Advice:** Nothing in this report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security, including Novo Nordisk A/S Class B shares (CPH: NOVO-B.CO) or American Depositary Receipts (NYSE: NVO). Investors should evaluate independent risk tolerance, tax status, foreign currency exposure (DKK/USD), and liquidity before making investment decisions.",
        "**Accounting Basis & Non-IFRS Disclosures:** All primary financial statements are presented in Danish Kroner (DKK millions) under audited International Financial Reporting Standards (IFRS). Stock-Based Compensation (DKK 1,435M in FY2025A) is strictly expensed in IFRS Operating Profit (EBIT) and DCF Unlevered Free Cash Flow (zero SBC add-back). Where Non-IFRS Adjusted metrics are presented (excluding the Q1 2026 DKK 26,760M U.S. 340B rebate provision reversal and 9M 2026 DKK 15,037M major non-cash impairments), they are explicitly labeled and reconciled to reported IFRS figures per Q3 2026 Form 6-K Appendix 7.",
        "**Forward-Looking Assumptions & Model Limitations:** Forward financial projections (FY2026E–FY2031E), scenario probabilities (25% Bear / 55% Base / 20% Bull), WACC parameters (7.53% DKK nominal gross-cap WACC), terminal growth rates (1.75% Base), and exit multiples (10.5x Base) represent analytical estimates labeled [ASSUMPTION]. Actual clinical outcomes, regulatory approvals (FDA/EMA/CDE), U.S. IRA/MFN pricing developments, FX movements, and competitive dynamics may differ materially.",
        "**Rating Scale Definition:** Buy (>= +15.0% expected 12-month price return), Hold (-10.0% to +15.0%), Sell (<= -10.0%). Analyst Review Sign-Off: [ANALYST NAME — REVIEW REQUIRED] | Date: 2026-11-30."
    ]
    for d in disclaimers:
        add_body_para(doc, d, space_after=4.0)

    doc.save(OUT_DOCX)
    print(f"Saved DOCX report to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
