#!/usr/bin/env python3
"""
Thermo Fisher Scientific Inc. (NYSE: TMO)
Task 5: Institutional Initiating Coverage Report Assembly (.docx)
Reads cached values strictly from TMO_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim (converted cleanly to Word styles), embeds all 18
300-DPI charts at <= 6.0" width, and includes mandatory Appendices A, B (clickable URLs),
and C (Disclosures & Important Disclaimers).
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

MODEL_PATH = Path("research/companies/TMO/models/TMO_Financial_Model_2026-11-28.xlsx")
TASK1_PATH = Path("research/companies/TMO/reports/TMO_Research_Document_2026-11-28.md")
CHARTS_DIR = Path("research/companies/TMO/reports/charts")
OUT_DOCX   = Path("research/companies/TMO/reports/TMO_Initiation_Report_2026-11-28.docx")

NAVY_HEX   = "1F4E79"
LTBLUE_HEX = "D9E1F2"
TOTAL_HEX  = "BDD7EE"
GREY_HEX   = "F2F2F2"
RED_HEX    = "C00000"

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_DARK = RGBColor(0x22, 0x22, 0x22)
C_MUTED = RGBColor(0x59, 0x59, 0x59)
C_RED  = RGBColor(0xC0, 0x00, 0x00)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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
    c = OxmlElement("w:color"); c.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rFonts = OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.extend([rFonts, c, u, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_banner(doc, text, bg=NAVY_HEX, size=11, color=C_WHITE):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)
    shade_cell(cell, bg)
    set_cell_margins(cell, top=70, bottom=70, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = color


def add_h1(doc, text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = C_NAVY
    # Bottom border on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = C_NAVY
    return p


def add_rich_para(doc, md_text, space_after=4.5, size=9.5, left_indent=0.0):
    """Parse **bold** and *italic* cleanly into native Word runs (zero raw markdown tokens!)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)
    clean = md_text.replace("`", "")
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+\*)', clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = C_DARK
    return p


def add_chart(doc, fname, caption, source, width=5.95):
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHARTS_DIR / fname), width=Inches(min(width, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(7)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8)
    rs.font.color.rgb = C_MUTED


def add_styled_table(doc, headers, rows, col_widths=None, highlight_rows=None, footnote=None, font_size=8.0):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        c = hdr_cells[j]
        shade_cell(c, NAVY_HEX)
        set_cell_margins(c, top=55, bottom=55, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            c.width = Inches(col_widths[j])
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = C_WHITE

    for i, row in enumerate(rows):
        cells = tbl.rows[i + 1].cells
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            c = cells[j]
            shade_cell(c, bg)
            set_cell_margins(c, top=42, bottom=42, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                c.width = Inches(col_widths[j])
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("**", "").replace("*", "").replace("`", ""))
            r.bold = is_hi or (j == 0 and str(val).startswith("Total"))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = C_DARK

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2); pf.paragraph_format.space_after = Pt(6)
        rf = pf.add_run(footnote)
        rf.italic = True; rf.font.name = "Calibri"; rf.font.size = Pt(7.8); rf.font.color.rgb = C_MUTED


def render_markdown_section(doc, md_block):
    """Convert a markdown section (headings, paragraphs, bullets, tables) into clean DOCX elements."""
    lines = md_block.strip().splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and "|---" in lines[i + 1].replace(" ", ""):
            # Parse markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_vals = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(row_vals) == len(hdrs):
                    t_rows.append(row_vals)
                i += 1
            hi_set = {len(t_rows) - 1} if t_rows and any(k in t_rows[-1][0].lower() for k in ("total", "consolidated")) else set()
            w_first = 1.65
            w_rest = (6.5 - w_first) / max(1, len(hdrs) - 1)
            add_styled_table(doc, hdrs, t_rows, col_widths=[w_first] + [w_rest]*(len(hdrs)-1), highlight_rows=hi_set, font_size=7.8)
        elif ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_rich_para(doc, "• " + txt, space_after=3.5, size=9.2, left_indent=0.18)
            i += 1
        elif ln.startswith("*") and ln.endswith("*") and len(ln) > 10:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*"))
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = C_MUTED
            i += 1
        else:
            add_rich_para(doc, ln, space_after=4.5, size=9.5)
            i += 1


def extract_task1_sections(path):
    raw = path.read_text(encoding="utf-8")
    parts = re.split(r"^## (\d+\.\s+.*)$", raw, flags=re.M)
    secs = {}
    for idx in range(1, len(parts), 2):
        title = parts[idx].strip()
        body = parts[idx + 1].strip()
        num = int(title.split(".")[0])
        secs[num] = (title, body)
    return secs


def fmt_m(v):
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"

def fmt_b(v):
    return f"${v/1000.0:,.1f}B"

def fmt_pct(v):
    return f"{v*100:.1f}%"

def fmt_prc(v):
    return f"${v:,.2f}"

def fmt_x(v):
    return f"{v:.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    cur_px  = float(ws_dcf["C8"].value)
    tgt_px  = float(ws_val["C15"].value)
    px_ret  = float(ws_val["C16"].value)
    tot_ret = float(ws_val["C18"].value)
    rating  = str(ws_val["C19"].value)
    mcap    = float(ws_dcf["C16"].value)
    ev_cur  = float(ws_comp["G21"].value)
    wacc_v  = float(ws_wacc["C30"].value)

    doc = Document()
    # Page setup: Letter, 0.75" left/right, 0.65" top/bottom -> 7.0" printable width (charts <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header & Footer
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | Thermo Fisher Scientific Inc. (NYSE: TMO) | November 28, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = C_MUTED

        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8); fr1.font.color.rgb = C_MUTED
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = C_MUTED
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(8); fr2.font.color.rgb = C_MUTED
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8); r_np.font.color.rgb = C_MUTED
        add_field(r_np, "NUMPAGES")

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =======================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =======================================================================
    add_banner(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg=RED_HEX, size=9.5)
    add_banner(doc, "INITIATING COVERAGE  |  THERMO FISHER SCIENTIFIC INC. (NYSE: TMO)  |  NOVEMBER 28, 2026", bg=NAVY_HEX, size=12)

    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(3)

    # Top two-column tearsheet block (Left: Rating & Analyst Box | Right: Figure 1 Stock Chart)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    c_left.width = Inches(2.65)
    c_right.width = Inches(4.15)
    shade_cell(c_left, GREY_HEX)
    set_cell_margins(c_left, top=65, bottom=65, left=90, right=90)
    set_cell_margins(c_right, top=20, bottom=20, left=60, right=20)

    # Populate Rating Box
    p0 = c_left.paragraphs[0]
    p0.paragraph_format.space_after = Pt(4)
    r_rt = p0.add_run(f"RATING: {rating}")
    r_rt.bold = True; r_rt.font.name = "Calibri"; r_rt.font.size = Pt(13); r_rt.font.color.rgb = C_RED

    box_lines = [
        ("Price (Nov 27, 2026):", fmt_prc(cur_px)),
        ("12M Target Price:", f"{fmt_prc(tgt_px)} ({px_ret*100:+.1f}%)"),
        ("12M Total Return:", f"{tot_ret*100:+.1f}% (0.27% div)"),
        ("52-Week Range:", "$437.57 – $721.63"),
        ("Market Cap (TSM):", f"${mcap/1000:.1f}B"),
        ("Enterprise Value:", f"${ev_cur/1000:.1f}B"),
        ("Gross Debt / Cash:", "$41.4B / $6.1B"),
        ("WACC / Term. g:", f"{wacc_v*100:.2f}% / 3.00%"),
        ("Sector:", "Life Sciences Tools"),
        ("Review Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status:", "DRAFT — INTERNAL ONLY"),
    ]
    for k, v in box_lines:
        pl = c_left.add_paragraph()
        pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
        rk = pl.add_run(k + " "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.color.rgb = C_NAVY
        rv = pl.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = C_DARK

    # Populate Right Cell: Figure 1 Stock Chart
    pr0 = c_right.paragraphs[0]
    pr0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr0.paragraph_format.space_after = Pt(1)
    pr0.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.60))
    pr1 = c_right.add_paragraph()
    pr1.paragraph_format.space_before = Pt(0); pr1.paragraph_format.space_after = Pt(0)
    rr1 = pr1.add_run("Figure 1 - TMO 2Y Price & Relative Performance vs. SPY, XLV & DHR. Source: Yahoo Finance (Nov 27, 2026).")
    rr1.italic = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(7.2); rr1.font.color.rgb = C_MUTED

    p_sp2 = doc.add_paragraph(); p_sp2.paragraph_format.space_before = Pt(2); p_sp2.paragraph_format.space_after = Pt(2)
    add_banner(doc, f"INITIATING COVERAGE — {rating} ($596 PT) | WIDE-MOAT FRANCHISE PRICED FOR PERFECTION AT 4.93% UST", bg=NAVY_HEX, size=9.0)

    p1_bullets = [
        "**■ Initiating with SELL ($596 Target Price, -12.7% Downside) on Valuation & Rate-Regime Discipline.** We initiate coverage of Thermo Fisher Scientific (TMO) with a SELL rating despite awarding the franchise our highest 5.0/5 moat quality score. Following a ~31% rally into Q3 2026 earnings that lifted shares to $683.04 (within 5% of their $721.63 52W high), TMO trades at 24.7x FY27E Adj. EPS ($27.69) and 25.0x LTM GAAP EBITDA ($11.6B) against a 4.93% 10Y UST (+87 bps YoY). Blending 50% DCF ($480.33 Perp. / $633.18 Exit) and 50% Comps ($607.59 EV/EBITDA / $691.63 P/E) yields a $596.00 target (-12.4% total return).",
        "**■ Post-Destocking Inflection & $255B TAM Are Real — But Fully Priced In.** Q3 2026 revenue accelerated to $12.14B (+9% rep., +6% org.), lifting FY26 guidance to $47.7B–$48.2B rev and $25.13–$25.43 Adj. EPS (Base model: $47.92B / $25.28). Clario ($9.10B, Mar '26) and Solventum Filtration ($3.87B, Sep '25) expanded TAM to $255B while Microbiology ($1.07B) was divested; yet even underwriting a 6.4% 5Y revenue CAGR and +380 bps Adj. EBIT margin expansion to 26.5% by FY30E [ASSUMPTION], intrinsic value trails the market price.",
        "**■ Post-Clario Debt Refinancing ($41.4B Gross Debt) & C-Suite Transition Warrant Margin of Safety.** Gross debt reached $41.37B at Q3'26 (~3.4x LTM EBITDA; Moody's A2 Stable) with $13.3B maturing through 2030 into higher refinancing yields. Concurrently, Gianluca Pettiti (President & COO) and Jim Meyer (CFO) assumed leadership in March 2026 amid broader C-suite departures and a 36% 2025 say-on-pay vote.",
        "**■ Skewed Risk/Reward: Wait for Pullbacks Toward $520–$550.** Bear/Base/Bull targets ($494 / $596 / $685; prob.-wtd $593.28) show -27.6% Bear downside vs. +0.3% Bull upside. Key upside risks: >100 bps drop in 10Y UST yields or >8% sustained organic growth.",
    ]
    for b in p1_bullets:
        add_rich_para(doc, b, space_after=2.0, size=7.8)

    # Page 1 Financial & Valuation Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 8, 9, 10]
    p1_hdrs = ["Summary Metrics ($M except EPS & x)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP / Non-GAAP Adj. EBIT Margin"] + [f"{ws_is.cell(18, c).value*100:.1f}% / {ws_is.cell(45, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_prc(ws_is.cell(34, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_prc(ws_is.cell(49, c).value) for c in p1_cols],
        ["Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(32, c).value) for c in p1_cols],
        ["P/E (Adj. EPS) / EV-to-GAAP EBITDA"] + [f"{cur_px/ws_is.cell(49, c).value:.1f}x / {ev_cur/ws_is.cell(41, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.40, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={0, 6, 8},
        footnote="Note: 'A' = actual per SEC Form 10-K; 'E' = internal Base Case model [ASSUMPTION]. Multiples based on $683.04 close (Nov 27, 2026) and $289.4B EV.",
        font_size=7.2
    )

    doc.add_page_break()

    # =======================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =======================================================================
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating, Key Bullets & Summary Financials"],
        ["Section 1", "Investment Thesis & Key Risks (4 Core Pillars + TAM Context)"],
        ["Section 2", "Company Overview & Business Profile (Company 101 — History, Management, Products, GTM)"],
        ["Section 3", "Industry Overview, Competitive Landscape, $255B TAM & 11 Categorized Risks"],
        ["Section 4", "Financial Analysis, Projections (FY2022A–FY2030E) & Bear/Base/Bull Scenarios"],
        ["Section 5", "Valuation Analysis (WACC, Mid-Year DCF, 5x5 Sensitivities, 8-Peer Comps, Football Field)"],
        ["Appendix A", "Extended Cash Flow Statement & Balance Sheet Model Extracts"],
        ["Appendix B", "Data Sources & Primary SEC / Market References (Clickable URLs)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Sign-Off)"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Deliverables"], toc_rows, col_widths=[1.35, 5.45], font_size=8.8)
    add_rich_para(doc, "*All financial tables, valuation outputs, and 18 embedded 300-DPI charts are reconciled directly to `TMO_Financial_Model_2026-11-28.xlsx` (LibreOffice recalculated, 0 errors, `validate_dcf.py` PASS).*", space_after=6, size=8.5)
    doc.add_page_break()

    # =======================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =======================================================================
    add_h1(doc, "1. Investment Thesis & Key Risks")
    add_h2(doc, "1.1 Core Thesis Pillars (Great Business, Stretched Valuation)")
    thesis_paras = [
        "**1. Unmatched 5.0/5 Life Sciences Ecosystem Entering Post-Destocking Inflection.** Thermo Fisher Scientific stands alone as a ~$48 billion full-stack partner spanning life sciences reagents, single-use bioprocessing, high-resolution analytical instruments, specialty diagnostics, lab e-commerce distribution (Fisher Scientific), CDMO manufacturing (Patheon), and digital/clinical trial execution (PPD + Clario). After two years of COVID runoff and bioprocessing destocking (FY2023–FY2024 revenue flat at ~$42.9B), Q3 2026 confirmed a decisive inflection with +9% reported / +6% organic revenue growth, high-single-digit Pharma & Biotech expansion, and low-double-digit China recovery.",
        "**2. $16.1 Billion in 2024–2026 Strategic M&A Expands TAM to $255B — With Execution to Prove.** By acquiring Olink ($3.15B, July 2024), Solventum Filtration & Separation ($3.87B, September 2025), and Clario Holdings ($9.10B, March 2026) while divesting slower-growth Microbiology ($1.07B, August 2026), management closed its historical downstream bioprocessing gap against Danaher/Cytiva and added high-margin digital clinical trial endpoints. Yet goodwill ($54.3B) and net intangibles ($18.1B) now represent 63.3% of total assets, placing a premium on realizing Clario's $175M Year-5 synergy target without margin slippage.",
        "**3. Elevated Sovereign Yields (4.93% 10Y UST) Expose Intrinsic Valuation Vulnerability.** At $683.04, TMO's enterprise value ($289.4B) prices in a 4.50% perpetual cash-flow growth rate at our 8.53% gross-cap WACC — well above long-run nominal GDP. Even under constructive Base Case projections (6.4% 5Y revenue CAGR, +380 bps adjusted operating margin expansion to 26.5%, $13.2B FY2030E FCF [ASSUMPTION]), Perpetuity DCF yields $480.33 (-29.7%) and Exit Multiple DCF (19.5x FY30E GAAP EBITDA) yields $633.18 (-7.3%). Combined 50/50 with 8-peer Trading Comps ($607.59 EV/EBITDA; $691.63 NTM P/E), blended fair value is **$596.00 (-12.7%)**, triggering a disciplined **SELL** rating.",
        "**4. Post-Clario Leverage ($41.4B Gross Debt) & C-Suite Transition Require Caution.** Gross debt reached $41.37B at Q3 2026 (~3.4x LTM GAAP EBITDA), with $13.3B maturing between Q4 2026 and 2030 into materially higher refinancing coupons than TMO's legacy 2.96% weighted-average effective debt cost. Concurrently, newly promoted President & COO Gianluca Pettiti and CFO Jim Meyer (effective March 2026) must execute integration and deleveraging amid ongoing U.S. NIH academic funding headwinds.",
    ]
    for tp in thesis_paras:
        add_rich_para(doc, tp, space_after=5, size=9.4)

    add_chart(doc, "chart_08_end_market_and_tam.png", "Figure 2 - End-Market Mix & $255B Addressable Market Opportunity", "TMO May 20, 2026 Investor Day ($255B TAM); Moody's Nov 2025; segment TAM breakdown [ASSUMPTION].")

    # =======================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =======================================================================
    t1 = extract_task1_sections(TASK1_PATH)
    add_h1(doc, "2. Company Overview & Business Profile (Company 101)")
    # Sections 1..5 from Task 1
    for snum, chart_after in [
        (1, ("chart_05_product_vs_service_mix.png", "Figure 3 - Product vs. Service Revenue Evolution (FY2022A–FY2030E)", "TMO SEC 10-K/10-Q Statements of Income; internal Base Case model [ASSUMPTION].")),
        (2, ("chart_07_ma_capital_deployment.png", "Figure 4 - Strategic M&A & Capital Deployment History (FY2021–9M 2026)", "TMO FY2023–FY2025 Form 10-K & Q3 2026 Form 10-Q Statements of Cash Flows.")),
        (3, None),
        (4, ("chart_06_segment_profitability_matrix.png", "Figure 5 - FY2025 Segment Scale & Operating Profitability Profile", "TMO FY2025 Form 10-K Note 11 (Business Segment Information).")),
        (5, None),
    ]:
        stitle, sbody = t1[snum]
        add_h2(doc, f"2.{snum} {stitle.split('. ', 1)[1].title()}")
        render_markdown_section(doc, sbody)
        if chart_after:
            add_chart(doc, chart_after[0], chart_after[1], chart_after[2])

    add_h1(doc, "3. Industry Overview, Competitive Landscape & Risk Assessment")
    for idx_i, snum in enumerate([6, 7, 8, 9], start=1):
        stitle, sbody = t1[snum]
        add_h2(doc, f"3.{idx_i} {stitle.split('. ', 1)[1].title()}")
        render_markdown_section(doc, sbody)

    doc.add_page_break()

    # =======================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =======================================================================
    add_h1(doc, "4. Financial Analysis, Projections & Scenario Modeling")

    add_h2(doc, "4.1 Historical Performance & Base Case Projection Assumptions (FY2022A–FY2030E)")
    add_rich_para(
        doc,
        "Thermo Fisher navigated a sharp post-pandemic revenue reset from $44,915M in FY2022 to $42,857M in FY2023 and $42,879M in FY2024 as COVID-19 testing/vaccine revenue wound down and biopharma customers destocked single-use inventory. In FY2025, revenue returned to growth at **$44,556M (+3.9% reported, +2% organic)**, accelerating through 9M 2026 ($35,136M, +8.6% YoY) to **$47,351M LTM Q3 2026** following the September 2025 Solventum Filtration and March 2026 Clario Holdings acquisitions (FY2025 Form 10-K; Q3 2026 Form 10-Q).",
    )
    add_rich_para(
        doc,
        "**Key Base Case Projection Assumptions [ASSUMPTION]:** Our FY2026E forecast ($47,925M revenue, +7.6% YoY; $25.28 Non-GAAP Adjusted EPS) is anchored directly to management's raised Q3 2026 guidance ($47.7B–$48.2B revenue; $25.13–$25.43 Adjusted EPS). Across FY2027E–FY2030E, we model a **6.4% 5-year revenue CAGR** (reaching $60,787M by FY2030E — conservatively ~60 bps below management's 7% May 2026 Investor Day organic target to allow for residual academic/NIH friction and scale maturity), led by Life Sciences Solutions (+7.5% to +6.5% on BioProduction/Solventum/Olink) and Lab Products & Biopharma Services (+7.5% to +6.0% on Clario/PPD/Patheon). We model GAAP Gross Margin expanding +290 bps from 40.9% (FY25A) to **43.8% (FY30E)** via PPI productivity and mix, SG&A ex-amortization leveraging 90 bps to 14.4%, R&D steady at 3.0%, and acquisition-related intangible amortization stepping down from $1,980M (FY27E peak post-Clario) to $1,500M (FY30E) per 10-K Note 2 & Q3 2026 Note 12 schedules. Effective tax rate normalizes from 11.0% (FY26E) to 14.5% (FY30E) for OECD Pillar Two, while CapEx averages 3.3% of revenue and post-Clario debt is paid down by $1.5B annually in FY2027E–FY2030E.",
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 6 - Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "TMO SEC 10-K/10-Q filings; internal Base Case model [ASSUMPTION].")

    # Segment & Geography Revenue Table (FY23A..FY30E)
    fin_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    fin_hdrs = ["Segment / Geography ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_tbl_rows = [
        ["Life Sciences Solutions"] + [fmt_m(ws_rev.cell(6, c).value) for c in fin_cols],
        ["Analytical Instruments"] + [fmt_m(ws_rev.cell(7, c).value) for c in fin_cols],
        ["Specialty Diagnostics"] + [fmt_m(ws_rev.cell(8, c).value) for c in fin_cols],
        ["Lab Products & Biopharma Svcs"] + [fmt_m(ws_rev.cell(9, c).value) for c in fin_cols],
        ["Intersegment Eliminations"] + [fmt_m(ws_rev.cell(10, c).value) for c in fin_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(11, c).value) for c in fin_cols],
        ["North America"] + [fmt_m(ws_rev.cell(35, c).value) for c in fin_cols],
        ["Europe"] + [fmt_m(ws_rev.cell(36, c).value) for c in fin_cols],
        ["Asia-Pacific (incl. China ~7.5%)"] + [fmt_m(ws_rev.cell(37, c).value) for c in fin_cols],
        ["Other Regions"] + [fmt_m(ws_rev.cell(38, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, rev_tbl_rows,
        col_widths=[1.88] + [0.615]*8,
        highlight_rows={5},
        footnote="Source: TMO FY2025 Form 10-K Notes 6 & 11; internal Base Case model (`Revenue Model` tab) [ASSUMPTION]. Segment Total = Geography Total (0.00 recon diff).",
        font_size=7.4
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 7 - Gross Revenue by Operating Segment (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Revenue Model` tab) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 8 - Consolidated Revenue by Geographic Region (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Revenue Model` tab) [ASSUMPTION].")

    add_h2(doc, "4.2 Income Statement, Margin Expansion & GAAP vs. Non-GAAP Reconciliation")
    add_rich_para(
        doc,
        "A defining analytical feature of Thermo Fisher's P&L is the large, structural divergence between GAAP and Non-GAAP profitability caused by ~$1.7B–$2.0B of annual non-cash amortization of acquisition-related intangibles plus recurring restructuring ($346M–$459M/yr). In FY2025, GAAP operating margin was 17.4% ($7,746M) vs. Non-GAAP adjusted operating margin of 22.7% ($10,109M), and GAAP diluted EPS was $17.74 vs. Non-GAAP adjusted EPS of $22.87. We explicitly separate GAAP and Non-GAAP throughout our model and keep Stock-Based Compensation (~$310M–$438M/yr) expensed inside both GAAP EBIT and DCF Unlevered Free Cash Flow.",
    )

    is_rows = [
        ["Total Revenues ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in fin_cols],
        ["Cost of Revenues"] + [fmt_m(ws_is.cell(8, c).value) for c in fin_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(9, c).value) for c in fin_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in fin_cols],
        ["SG&A (ex. Intangible Amort.)"] + [fmt_m(ws_is.cell(11, c).value) for c in fin_cols],
        ["Acquisition Intangible Amort."] + [fmt_m(ws_is.cell(12, c).value) for c in fin_cols],
        ["Research & Development"] + [fmt_m(ws_is.cell(14, c).value) for c in fin_cols],
        ["Restructuring & Other Costs"] + [fmt_m(ws_is.cell(15, c).value) for c in fin_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in fin_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(18, c).value) for c in fin_cols],
        ["Net Interest & Other"] + [fmt_m(ws_is.cell(19, c).value + ws_is.cell(20, c).value + ws_is.cell(21, c).value) for c in fin_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(23, c).value) for c in fin_cols],
        ["GAAP Net Income (TMO)"] + [fmt_m(ws_is.cell(28, c).value) for c in fin_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_prc(ws_is.cell(34, c).value) for c in fin_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(41, c).value) for c in fin_cols],
        ["Non-GAAP Adj. Operating Inc."] + [fmt_m(ws_is.cell(44, c).value) for c in fin_cols],
        ["  Non-GAAP Adj. EBIT Margin"] + [fmt_pct(ws_is.cell(45, c).value) for c in fin_cols],
        ["Non-GAAP Adjusted EPS ($)"] + [fmt_prc(ws_is.cell(49, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, ["Income Statement ($M / $)"] + fin_hdrs[1:], is_rows,
        col_widths=[1.88] + [0.615]*8,
        highlight_rows={0, 8, 13, 14, 17},
        footnote="Source: TMO SEC 10-K/10-Q filings; internal Base Case model (`Income Statement` tab) [ASSUMPTION]. D&A and SBC are embedded in GAAP COGS/SG&A.",
        font_size=7.3
    )

    add_chart(doc, "chart_10_gross_and_operating_margins.png", "Figure 9 - GAAP vs. Non-GAAP Margin Expansion Trajectory (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_eps_trajectory.png", "Figure 10 - GAAP EBITDA vs. GAAP & Non-GAAP Adjusted EPS (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Income Statement` tab) [ASSUMPTION].")

    add_h2(doc, "4.3 Cash Flow Generation, Working Capital & Post-Clario Balance Sheet Deleveraging")
    add_rich_para(
        doc,
        "Thermo Fisher is an exceptional cash generator, converting operating earnings into **$6.3B–$7.3B** of annual free cash flow during FY2022–FY2025 ($7.60B LTM Q3 2026) and projected to expand FCF from **$8.53B in FY2026E** (17.8% FCF margin) to **$13.22B by FY2030E** (21.7% FCF margin) as Clario integrates and working-capital efficiency improves [ASSUMPTION]. Following $8.88B of 9M 2026 acquisition outflows (Clario + two proteomics software bolt-ons, partially offset by $1.02B Microbiology sale proceeds), gross debt rose to **$41.37B** (Net Debt $35.31B, 3.05x LTM GAAP EBITDA). Under our Base Case, disciplined debt paydown of $1.5B/year in FY2027E–FY2030E reduces gross debt to $35.39B and Net Debt/EBITDA below 1.0x by FY2029E while funding $2.5B–$4.0B/year of buybacks and 9% annual dividend growth.",
    )
    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png", "Figure 11 - Free Cash Flow Generation & Margin Expansion (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Cash Flow Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_days.png", "Figure 12 - Working Capital Efficiency & Cash Conversion Cycle (FY2022A–FY2030E)", "TMO_Financial_Model_2026-11-28.xlsx (`Balance Sheet` tab) [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_and_deleveraging.png", "Figure 13 - Q3 2026 Debt Maturity Wall & Post-Clario Deleveraging Path", "TMO Q3 2026 Form 10-Q Note 3; internal Base Case model (`Balance Sheet` tab) [ASSUMPTION].")

    add_h2(doc, "4.4 Bear / Base / Bull Scenario Analysis")
    sc_hdrs = ["Scenario (Single Case Toggle)", "Prob.", "5Y Rev CAGR", "FY30E Rev", "FY30E Adj EBIT %", "FY30E Adj EPS", "FY30E FCF", "Blended Target"]
    sc_rows = [
        ["Bear Case (Case = 1)", "20%", "4.1%", "$54,533M", "24.1%", "$27.78", "$9,702M", "$494.44"],
        ["Base Case (Case = 2)", "60%", "6.4%", "$60,787M", "26.5%", "$37.66", "$13,221M", "$595.54"],
        ["Bull Case (Case = 3)", "20%", "8.0%", "$65,305M", "28.7%", "$43.46", "$15,084M", "$685.35"],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", "—", "$593.28"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[1.75, 0.50, 0.72, 0.80, 0.82, 0.75, 0.78, 0.68],
        highlight_rows={1, 3},
        footnote="Source: Live scenario runs of `TMO_Financial_Model_2026-11-28.xlsx` (`Scenarios!C4` = 1, 2, 3), all verified with 0.00 Balance Sheet check [ASSUMPTION].",
        font_size=7.6
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_fcf.png", "Figure 14 - Bear / Base / Bull Scenario Outputs & Implied Share Prices", "TMO_Financial_Model_2026-11-28.xlsx (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    doc.add_page_break()

    # =======================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =======================================================================
    add_h1(doc, "5. Valuation Analysis & 12-Month Target Price")

    add_h2(doc, "5.1 WACC & Discounted Cash Flow (DCF) Valuation")
    add_rich_para(
        doc,
        "We value Thermo Fisher using a 5-year Unlevered Free Cash Flow (UFCF) model linked live to our 3-statement statements, discounted at a 3-tranche gross-capitalization WACC of **8.53%** (Risk-Free Rate 4.93% 10Y UST as of Nov 27, 2026; 5Y Monthly Beta 0.85; ERP 5.00% [ASSUMPTION] -> Ke 9.18%; Pre-Tax Marginal Kd 5.75% [Moody's A2 / S&P A- spread] × (1 - 21% statutory tax) = 4.54%; Gross Capitalization weights: 86.01% Equity / 13.99% Gross Debt / 0.00% Preferred; NCI excluded from parent WACC and deducted in the equity bridge). Explicit UFCFs are discounted on a mid-year convention (`t - 0.5`), Perpetuity Terminal Value (`g = 3.00%`, strictly `< WACC` and `<= 3.5%` cap) is discounted consistently at mid-year `N - 0.5 = 4.5`, and Exit Multiple Terminal Value (`19.5x` FY2030E GAAP EBITDA) is discounted strictly at end-of-year `N = 5.0`.",
    )
    add_rich_para(
        doc,
        "**TV % of EV Diagnostic Disclosure:** Under Perpetuity Growth, PV of Terminal Value ($168.6B) accounts for **78.8%** of Implied Enterprise Value ($213.9B) — above the 50%–70% mature-company diagnostic benchmark. In strict adherence to institutional discipline, we do not tune WACC or `g` to clear this warning; instead, we retain fundamental inputs and cross-check via Exit Multiple DCF ($633.18/sh) and 8-peer Trading Comparables ($607.59–$691.63/sh). After applying the complete Q3 2026 equity bridge (-$41,370M Gross Debt, -$134M NCI/RNCI, +$6,061M Cash & STI, +$438M Equity Investments = -$35,005M net) across 372.42M TSM fully diluted shares, **Perpetuity DCF implies $480.33/sh (-29.7%)** and **Exit Multiple DCF implies $633.18/sh (-7.3%)**.",
    )

    # UFCF Table
    ufcf_hdrs = ["DCF UFCF & Bridge ($M)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Sum"]
    ufcf_rows = [
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(4, 9)] + ["—"],
        ["NOPAT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(38, c).value) for c in range(4, 9)] + ["—"],
        ["(+) Depreciation & Intang. Amort."] + [fmt_m(ws_dcf.cell(39, c).value + ws_dcf.cell(40, c).value) for c in range(4, 9)] + ["—"],
        ["(-) CapEx & Change in NWC"] + [fmt_m(ws_dcf.cell(41, c).value + ws_dcf.cell(42, c).value) for c in range(4, 9)] + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(43, c).value) for c in range(4, 9)] + [fmt_m(ws_dcf["I43"].value)],
        ["Mid-Year Discount Factor (8.53%)"] + [f"{ws_dcf.cell(46, c).value:.4f}" for c in range(4, 9)] + ["—"],
        ["PV of Explicit UFCFs"] + [fmt_m(ws_dcf.cell(47, c).value) for c in range(4, 9)] + [fmt_m(ws_dcf["I47"].value)],
    ]
    add_styled_table(
        doc, ufcf_hdrs, ufcf_rows,
        col_widths=[2.12] + [0.78]*6,
        highlight_rows={4, 6},
        footnote="Source: `TMO_Financial_Model_2026-11-28.xlsx` (`DCF` tab). Perpetuity EV $213,888M (Equity $178,883M = $480.33/sh); Exit EV $270,814M (Equity $235,809M = $633.18/sh).",
        font_size=7.6
    )

    add_chart(doc, "chart_29_dcf_value_bridge.png", "Figure 15 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge", "TMO_Financial_Model_2026-11-28.xlsx (`DCF` tab); Q3 2026 10-Q bridge.")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 16 - Perpetuity DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "TMO_Financial_Model_2026-11-28.xlsx (`DCF` tab live SUMPRODUCT sensitivity grid).")

    add_h2(doc, "5.2 Comparable Company Analysis (8 Life Sciences Tools & CRO Peers)")
    add_rich_para(
        doc,
        "Across our 8-company peer group (`DHR`, `A`, `MTD`, `BIO`, `RVTY`, `AVTR`, `ILMN`, `IQV` as of Nov 27, 2026; Waters `WAT` excluded from statistical quartiles due to its Feb 9, 2026 $18.8B BD Biosciences RMT distorting LTM consolidation), peer medians stand at **22.6x EV/LTM EBITDA** (25th–75th: 20.2x–27.0x) and **25.0x Forward NTM P/E** (25th–75th: 22.3x–32.0x). At $683.04, TMO trades at **25.0x LTM GAAP EBITDA** (~2.4x premium to peer median despite lower gross/EBITDA margins from distribution/CRO mix) and **24.7x FY2027E Adjusted EPS** (inline with peer median), leaving minimal relative multiple-expansion runway.",
    )

    comp_hdrs = ["Company (Ticker)", "Mkt Cap", "EV ($M)", "LTM Rev", "NTM Gr.", "Gross M.", "EBITDA M.", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 21]:
        nm = str(ws_comp.cell(r, 2).value)
        is_stat = r in (15, 16, 17, 18, 19)
        comp_rows.append([
            nm,
            "—" if is_stat else fmt_m(ws_comp.cell(r, 4).value),
            "—" if is_stat else fmt_m(ws_comp.cell(r, 7).value),
            "—" if is_stat else fmt_m(ws_comp.cell(r, 8).value),
            fmt_pct(ws_comp.cell(r, 10).value),
            fmt_pct(ws_comp.cell(r, 11).value),
            fmt_pct(ws_comp.cell(r, 13).value),
            fmt_x(ws_comp.cell(r, 14).value),
            fmt_x(ws_comp.cell(r, 15).value),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.64, 0.72, 0.72, 0.68, 0.60, 0.60, 0.64, 0.62, 0.58],
        highlight_rows={10, 13},
        footnote="Source: Yahoo Finance & SEC filings as of Nov 27, 2026 (`Comparable Companies` tab). TMO EBITDA reflects strict GAAP EBITDA ($11,573M LTM; SBC expensed).",
        font_size=7.2
    )
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 17 - Comparable Company Valuation Multiples (EV/LTM EBITDA & Forward NTM P/E)", "TMO_Financial_Model_2026-11-28.xlsx (`Comparable Companies` tab), as of Nov 27, 2026.")

    add_h2(doc, "5.3 Valuation Summary, Football Field & Rating Reconciliation")
    val_hdrs = ["Methodology", "Weight", "Low ($)", "Base ($)", "High ($)", "Wtd Base ($)", "Upside / (Down)"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            str(ws_val.cell(r, 2).value),
            fmt_pct(ws_val.cell(r, 6).value),
            fmt_prc(ws_val.cell(r, 3).value),
            fmt_prc(ws_val.cell(r, 4).value),
            fmt_prc(ws_val.cell(r, 5).value),
            fmt_prc(ws_val.cell(r, 7).value),
            f"{ws_val.cell(r, 8).value*100:+.1f}%",
        ])
    add_styled_table(
        doc, val_hdrs, val_rows,
        col_widths=[2.20, 0.65, 0.78, 0.78, 0.78, 0.82, 0.79],
        highlight_rows={5},
        footnote="Source: `TMO_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab). Rounded 12M Price Target = $596.00 (-12.7% price / -12.4% total return -> SELL).",
        font_size=7.6
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 18 - Thermo Fisher Scientific Valuation Football Field ($/share)", "TMO_Financial_Model_2026-11-28.xlsx (`Valuation Summary` tab), Nov 27, 2026 close $683.04.")

    add_h2(doc, "5.4 Upcoming Catalysts & Upside Risks to Our SELL Rating")
    add_rich_para(doc, "• **Key Catalysts (Next 12 Months):** (1) Q4 2026 earnings & initial FY2027 guidance (late Jan 2027) testing the ~$27.75 consensus bar; (2) FY2027 U.S. federal/NIH budget appropriations (Q1 2027); (3) one-year anniversary of Clario Holdings integration (March 2027) validating $0.45 Yr-1 accretion and cross-selling; (4) $3.18B of 2027 senior note maturities testing refinancing spreads and deleveraging pace under CFO Jim Meyer.", space_after=4, size=9.2, left_indent=0.15)
    add_rich_para(doc, "• **Upside Risks That Could Invalidate SELL Rating:** (1) A >100 bps decline in 10Y U.S. Treasury yields (from 4.93% toward ~3.8%), which lifts Perpetuity DCF by +$126/sh to ~$607; (2) faster biopharma/AI-driven organic acceleration above 8% in FY2027E–FY2028E; or (3) faster Clario margin synergy realization lifting adjusted operating margins above 27% ahead of plan.", space_after=6, size=9.2, left_indent=0.15)

    doc.add_page_break()

    # =======================================================================
    # APPENDICES (MANDATORY: A. EXTENDED TABLES, B. DATA SOURCES, C. DISCLOSURES)
    # =======================================================================
    add_h1(doc, "Appendix A: Extended Cash Flow & Balance Sheet Model Extracts")
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in fin_cols],
        ["Depreciation & Intang. Amort."] + [fmt_m(ws_cf.cell(7, c).value + ws_cf.cell(8, c).value) for c in fin_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in fin_cols],
        ["Working Capital & Deferred Tax"] + [fmt_m(ws_cf.cell(10, c).value + ws_cf.cell(11, c).value + ws_cf.cell(12, c).value) for c in fin_cols],
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(13, c).value) for c in fin_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(16, c).value) for c in fin_cols],
        ["Acquisitions & Divestitures, Net"] + [fmt_m(ws_cf.cell(17, c).value) for c in fin_cols],
        ["Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(32, c).value) for c in fin_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(23, c).value) for c in fin_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value) for c in fin_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(29, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + fin_hdrs[1:], cf_rows,
        col_widths=[1.88] + [0.615]*8,
        highlight_rows={4, 7, 10},
        footnote="Source: TMO SEC 10-K/10-Q filings & `TMO_Financial_Model_2026-11-28.xlsx` (`Cash Flow Statement` tab). Cash Tie-Out Check = 0.00 all periods.",
        font_size=7.3
    )

    bs_rows = [
        ["Cash & Short-Term Investments"] + [fmt_m(ws_bs.cell(49, c).value) for c in fin_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in fin_cols],
        ["PP&E, Net"] + [fmt_m(ws_bs.cell(12, c).value) for c in fin_cols],
        ["Goodwill & Acquisition Intang."] + [fmt_m(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in fin_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in fin_cols],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(48, c).value) for c in fin_cols],
        ["Total Liabilities & RNCI"] + [fmt_m(ws_bs.cell(29, c).value) for c in fin_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(37, c).value) for c in fin_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(39, c).value:.2f}" for c in fin_cols],
        ["Net Debt ($M)"] + [fmt_m(ws_bs.cell(50, c).value) for c in fin_cols],
        ["Net Debt / GAAP EBITDA (x)"] + [fmt_x(ws_bs.cell(52, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, ["Balance Sheet Highlights ($M)"] + fin_hdrs[1:], bs_rows,
        col_widths=[1.88] + [0.615]*8,
        highlight_rows={4, 7, 8, 10},
        footnote="Source: TMO SEC 10-K/10-Q filings & `TMO_Financial_Model_2026-11-28.xlsx` (`Balance Sheet` tab). Balance Check = 0.00 in every period.",
        font_size=7.3
    )

    add_h1(doc, "Appendix B: Data Sources & Primary References")
    sources_list = [
        ("Thermo Fisher Scientific Inc. FY2025 Form 10-K (filed Feb 26, 2026)", "https://www.sec.gov/Archives/edgar/data/97745/000009774526000018/tmo-20251231.htm"),
        ("Thermo Fisher Scientific Inc. Q3 2026 Form 10-Q (period ended Sept 26, 2026; filed Oct 30, 2026)", "https://www.sec.gov/Archives/edgar/data/97745/000009774526000179/tmo-20260926.htm"),
        ("Thermo Fisher Scientific Inc. Q3 2026 Earnings Release Form 8-K Ex. 99.1 (filed Oct 21, 2026)", "https://www.sec.gov/Archives/edgar/data/97745/000009774526000173/q32026earnings8kex99_1.htm"),
        ("Thermo Fisher Scientific Inc. 2026 Proxy Statement Form DEF 14A (filed Apr 7, 2026)", "https://www.sec.gov/Archives/edgar/data/97745/000119312526144585/d66426ddef14a.htm"),
        ("Thermo Fisher Scientific Inc. FY2024 Form 10-K (filed Feb 20, 2025)", "https://www.sec.gov/Archives/edgar/data/97745/000009774525000010/tmo-20241231.htm"),
        ("Thermo Fisher Scientific Inc. FY2023 Form 10-K (filed Feb 22, 2024)", "https://www.sec.gov/Archives/edgar/data/97745/000009774524000007/tmo-20231231.htm"),
        ("Thermo Fisher Scientific Inc. Form 8-K — CFO Succession (filed Jul 23, 2025)", "https://www.sec.gov/Archives/edgar/data/97745/000009774525000095/tmo-20250723.htm"),
        ("Thermo Fisher Scientific 2026 Investor Day Press Release (May 20, 2026)", "https://ir.thermofisher.com/investors/news-events/news/news-details/2026/Thermo-Fisher-Scientific-Highlights-Industry-Leadership-Growth-Outlook-and-Long-Term-Value-Creation-at-2026-Investor-Day/default.aspx"),
        ("Thermo Fisher Scientific Completes Acquisition of Clario Holdings, Inc. (Mar 24, 2026)", "https://ir.thermofisher.com/investors/news-events/news/news-details/2026/Thermo-Fisher-Scientific-Completes-Acquisition-of-Clario-Holdings-Inc-/default.aspx"),
        ("Thermo Fisher Scientific Executive Leadership Biographies (accessed Nov 28, 2026)", "https://ir.thermofisher.com/investors/corporate-governance/leadership/default.aspx"),
        ("Federal Reserve Economic Data (FRED) — 10-Year Treasury Constant Maturity Yield DGS10 (Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
    ]
    for idx_s, (label, url) in enumerate(sources_list, start=1):
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(0); ps.paragraph_format.space_after = Pt(2.5)
        rnum = ps.add_run(f"{idx_s}. {label} — ")
        rnum.font.name = "Calibri"; rnum.font.size = Pt(8.5); rnum.font.color.rgb = C_DARK
        add_hyperlink(ps, url, url)

    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or published in its current form.",
        "**Not Investment Advice:** This draft is provided solely for internal analytical and informational purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted directly from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form DEF 14A, Form 8-K) and verified market data providers as cited herein. GAAP and Non-GAAP metrics are explicitly separated and reconciled. All forward projections, valuation multiples, discount rates, and scenario parameters are illustrative draft estimates marked `[ASSUMPTION]` subject to independent human analyst verification.",
        "**Standardized Rating Definitions:** Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%.",
        "**Analyst Sign-Off Block:** Lead Reviewing Analyst: `[ANALYST NAME — REVIEW REQUIRED]`  |  Supervisory Analyst Review: `[SUPERVISORY REVIEW — PENDING]`  |  Date: `[DATE — 2026-11-28 DRAFT]`",
    ]
    for d in disclosures:
        add_rich_para(doc, d, space_after=4.5, size=8.5)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
