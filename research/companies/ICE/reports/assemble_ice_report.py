#!/usr/bin/env python3
"""
Task 5 — Programmatic Institutional Initiation Report Assembler (DOCX)
Intercontinental Exchange, Inc. (NYSE: ICE) as of 2026-11-28
Reads cached values from LibreOffice-recalculated ICE_Financial_Model_2026-11-28.xlsx (data_only=True),
integrates Task 1 prose verbatim (converted to native Word styles), embeds all 20 300-DPI PNG charts (<=5.9"),
and appends Data Sources (clickable hyperlinks) & Mandatory Disclosures appendices.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR   = Path("/home/antigravity/edipal/equity-research/research/companies/ICE")
MODEL_PATH = BASE_DIR / "models/ICE_Financial_Model_2026-11-28.xlsx"
T1_MD_PATH = BASE_DIR / "reports/ICE_Research_Document_2026-11-28.md"
T3_MD_PATH = BASE_DIR / "reports/ICE_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX   = BASE_DIR / "reports/ICE_Initiation_Report_2026-11-28.docx"

NAVY_HEX   = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLU_HEX = "BDD7EE"
GREY_HEX   = "F2F2F2"
RED_HEX    = "C00000"

NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB  = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB  = RGBColor(0x1E, 0x6B, 0x38)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_scen = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]


# ── XML Helpers ──
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def set_table_borders(table, border_color="BFBFBF"):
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
    rPr.append(c); rPr.append(u); rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text, font_size=9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* inline markdown cleanly into Word runs (zero raw * tokens)."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Consolas"
        else:
            r = p.add_run(tok)
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_styled_table(doc, headers, rows, col_widths=None, highlight_rows=None, right_align_from=1, font_size=8.2):
    highlight_rows = highlight_rows or set()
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
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        clean_h = str(h).replace("**", "").replace("`", "")
        r = p.add_run(clean_h)
        r.bold = True
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = MEDBLU_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname, caption, source, width=5.85):
    p_img = CHARTS_DIR / fname
    if not p_img.exists():
        raise FileNotFoundError(f"Missing chart PNG: {p_img}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = NAVY_RGB

    p_pic = doc.add_paragraph()
    p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_pic.paragraph_format.space_before = Pt(0)
    p_pic.paragraph_format.space_after = Pt(2)
    p_pic.paragraph_format.keep_with_next = True
    p_pic.add_run().add_picture(str(p_img), width=Inches(min(width, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = MUTED_RGB


def add_h1(doc, text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
    # Bottom accent border under H1
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>'))
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_body(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc, text, symbol="■ ", font_size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(symbol)
    r_sym.bold = True
    r_sym.font.size = Pt(font_size)
    r_sym.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def render_md_section(doc, md_text, chart_hooks=None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].rstrip()
        if not ln.strip() or ln.strip() == "---":
            i += 1
            continue
        # Skip raw markdown top banner / TOC handled natively
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_h2(doc, title)
            if title in chart_hooks:
                for ch_args in chart_hooks[title]:
                    add_chart(doc, *ch_args)
            i += 1
            continue
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
            i += 1
            continue
        # Markdown table
        if ln.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in ln.strip().strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl = {idx for idx, r in enumerate(trows) if r and ("Total" in r[0] or "Blended" in r[0] or "Median" in r[0])}
            add_styled_table(doc, hdrs, trows, highlight_rows=hl, right_align_from=1, font_size=7.8)
            continue
        # Bullet or numbered list
        m_bul = re.match(r"^[-*]\s+(.*)$", ln.strip())
        m_num = re.match(r"^(\d+\.)\s+(.*)$", ln.strip())
        if m_bul:
            add_bullet(doc, m_bul.group(1), symbol="• ", font_size=9.3)
            i += 1
            continue
        if m_num:
            add_bullet(doc, m_num.group(2), symbol=m_num.group(1) + " ", font_size=9.3)
            i += 1
            continue
        # Paragraph (merge consecutive plain lines)
        buf = [ln.strip()]
        i += 1
        while i < len(lines) and lines[i].strip() and not lines[i].startswith(("#", "|", "- ", "* ")) and not re.match(r"^\d+\.\s+", lines[i].strip()) and lines[i].strip() != "---":
            buf.append(lines[i].strip())
            i += 1
        para_txt = " ".join(buf)
        if para_txt.startswith("*Source:") and para_txt.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(para_txt.strip("*"))
            r.italic = True; r.font.size = Pt(8.0); r.font.color.rgb = MUTED_RGB
        else:
            add_body(doc, para_txt)


# ── Formatting helpers for Excel extracts ──
def f_usd(v): return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
def f_px(v):  return f"${v:,.2f}"
def f_pct(v): return f"{v*100:.1f}%"
def f_mult(v): return f"{v:.1f}x" if isinstance(v, (int, float)) else str(v)


# ==============================================================================
# BUILD DOCUMENT
# ==============================================================================
doc = Document()

# Page margins (0.75" left/right -> 7.0" usable width; charts capped <= 5.85")
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = False

    # Header
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE)  |  INITIATING COVERAGE  |  NOVEMBER 28, 2026")
    rh.font.name = "Calibri"; rh.font.size = Pt(8); rh.font.color.rgb = MUTED_RGB

    # Footer with mandatory draft banner + PAGE of NUMPAGES
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(8); rf1.font.color.rgb = RED_RGB; rf1.bold = True
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = MUTED_RGB
    add_field(r_pg, "PAGE")
    rf2 = ftr.add_run(" of ")
    rf2.font.name = "Calibri"; rf2.font.size = Pt(8); rf2.font.color.rgb = MUTED_RGB
    r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8); r_np.font.color.rgb = MUTED_RGB
    add_field(r_np, "NUMPAGES")

# Default Normal style
style_n = doc.styles["Normal"]
style_n.font.name = "Calibri"
style_n.font.size = Pt(9.5)
style_n.font.color.rgb = DARK_RGB

# Pull headline numbers directly from Excel cache
cur_px   = float(ws_val["C14"].value)
tgt_px   = float(ws_val["C15"].value)
upside   = float(ws_val["C16"].value)
div_yld  = float(ws_val["C17"].value)
tot_ret  = float(ws_val["C18"].value)
rating   = str(ws_val["C19"].value)
mkt_cap  = float(ws_dcf["C14"].value) / 1000.0
ev_mkt   = float(ws_comp["G20"].value) / 1000.0
wacc_val = float(ws_wacc["C30"].value)
perp_px  = float(ws_dcf["C64"].value)
exit_px  = float(ws_dcf["C75"].value)
bear_px  = float(ws_val["F23"].value)
bull_px  = float(ws_val["F25"].value)
prob_px  = float(ws_val["F26"].value)

# ==============================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
# ==============================================================================
# Top Draft Banner
ban = doc.add_table(rows=1, cols=1)
ban.alignment = WD_TABLE_ALIGNMENT.CENTER
bc = ban.rows[0].cells[0]
set_cell_shading(bc, RED_HEX)
set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
bp = bc.paragraphs[0]
bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
br.bold = True; br.font.size = Pt(9); br.font.color.rgb = WHITE_RGB

# Main Title Masthead Table (Left: Initiating Coverage + Company; Right: Rating Box)
mast = doc.add_table(rows=1, cols=2)
mast.alignment = WD_TABLE_ALIGNMENT.CENTER
c_left, c_right = mast.rows[0].cells
c_left.width = Inches(4.8); c_right.width = Inches(2.2)
set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, MEDBLU_HEX)
set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
set_cell_margins(c_right, top=80, bottom=80, left=80, right=80)

pl = c_left.paragraphs[0]
pl.paragraph_format.space_after = Pt(2)
r_k = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
r_k.bold = True; r_k.font.size = Pt(9); r_k.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_co = pl.add_run("Intercontinental Exchange, Inc. (NYSE: ICE)\n")
r_co.bold = True; r_co.font.size = Pt(16); r_co.font.color.rgb = WHITE_RGB
r_sub = pl.add_run("Global Exchanges, Fixed Income Data & Mortgage Technology  |  November 28, 2026\n")
r_sub.font.size = Pt(8.8); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
r_an = pl.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
r_an.italic = True; r_an.font.size = Pt(8.2); r_an.font.color.rgb = WHITE_RGB

pr = c_right.paragraphs[0]
pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
pr.paragraph_format.space_after = Pt(0)
rr1 = pr.add_run(f"RATING: {rating.upper()}\n")
rr1.bold = True; rr1.font.size = Pt(14); rr1.font.color.rgb = GREEN_RGB
rr2 = pr.add_run(f"12M Target: {f_px(tgt_px)}\n")
rr2.bold = True; rr2.font.size = Pt(12); rr2.font.color.rgb = NAVY_RGB
rr3 = pr.add_run(f"Price (Nov 27): {f_px(cur_px)}\nUpside: {upside:+.1%} | Tot Ret: {tot_ret:+.1%}\nMkt Cap: ${mkt_cap:.1f}B | EV: ${ev_mkt:.1f}B")
rr3.font.size = Pt(8.3); rr3.font.color.rgb = DARK_RGB

# Headline Hook
p_hook = doc.add_paragraph()
p_hook.paragraph_format.space_before = Pt(6); p_hook.paragraph_format.space_after = Pt(4)
rhk = p_hook.add_run("Wide-Moat Energy, Fixed Income Data & Mortgage Digitization Compounder Trading at a 21% Peer Discount; Initiating at BUY ($216 Target)")
rhk.bold = True; rhk.font.size = Pt(11); rhk.font.color.rgb = NAVY_RGB

# 4 Quantified Page 1 Bullets
add_bullet(doc, f"**Secular Energy & European Rate Moat Driving Accelerating Growth:** Consolidated Net Revenues rose +13.2% YoY in 9M 2026 ($8,408M; Q3 record $2,765M, +14.7% YoY) as global Brent, Dutch TTF (+40% Oct ADV), AI-driven North American gas/power, and European rate futures drove Exchanges GAAP operating margins to 75.9% (+220 bps YoY).", font_size=8.8)
add_bullet(doc, f"**80%-Recurring FIDS Franchise Supercharged by Pending $6.0B MarketAxess Acquisition:** FIDS recurring revenue guidance was raised to +8% for FY2026E ($935B ETF AUM benchmarked to ICE indices, +24% YoY). Following October 21, 2026 DOJ/FTC HSR early termination, the all-cash MarketAxess deal (~10.6x pro forma EBITDA with $100M synergies) is on track to close in Q1 2027—representing unmodeled upside above our standalone $216 target.", font_size=8.8)
add_bullet(doc, f"**Black Knight Synergies Ahead of Plan & Latent Mortgage Rate Torque:** Annualized Black Knight expense synergies are exiting 2026 at ~$270M (vs. $200M initial 5-year target), lifting Mortgage Tech Adjusted operating margins to ~41% (~75% recurring SaaS) despite multi-decade lows in U.S. loan originations. Any normalization in 30Y mortgage rates below 6% unlocks substantial Encompass/Simplifile upside.", font_size=8.8)
add_bullet(doc, f"**Compelling Valuation Discount & Asymmetric Risk/Reward:** At 14.3x FY2027E EV/EBITDA and 19.4x FY2027E Adj. P/E—a 21% EV/EBITDA discount to 7 U.S. peers (18.1x median) despite 68.2% EBITDA margins—ICE offers +22.2% total return to our $216 blended target (Perpetuity DCF $199.23 at 8.21% WACC / 2.75% g; Exit DCF $227.64; Comps $212–$233), with Bear $175 (-2%) vs. Bull $259 (+45%).", font_size=8.8)

# Figure 1 Stock Chart on Page 1 (compact 5.3" width so Page 1 fits tightly!)
add_chart(doc, "chart_01_stock_price_performance.png",
          "Figure 1 — ICE 24-Month Share Price vs. S&P 500 & $216.00 Target Price",
          "Yahoo Finance closing prices through Nov 27, 2026; Equity Research Harness.", width=5.15)

# Page 1 Financial Summary Table (FY2023A–FY2028E)
p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
p1_hdrs = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
p1_rows = [
    ["**Consolidated Net Revenues (Less TBE)**"] + [f_usd(ws_is.cell(8, c).value) for c in p1_cols],
    ["  Net Revenue YoY Growth (%)"]              + [f_pct(ws_is.cell(9, c).value) for c in p1_cols],
    ["GAAP Operating Income (EBIT)"]              + [f_usd(ws_is.cell(22, c).value) for c in p1_cols],
    ["  GAAP Operating Margin (%)"]               + [f_pct(ws_is.cell(23, c).value) for c in p1_cols],
    ["Adjusted Operating Income (Non-GAAP)"]      + [f_usd(ws_is.cell(45, c).value) for c in p1_cols],
    ["  Adjusted Operating Margin (%)"]           + [f_pct(ws_is.cell(46, c).value) for c in p1_cols],
    ["GAAP EBITDA"]                               + [f_usd(ws_is.cell(24, c).value) for c in p1_cols],
    ["GAAP Diluted EPS ($)"]                      + [f_px(ws_is.cell(42, c).value) for c in p1_cols],
    ["**Adjusted Diluted EPS (Non-GAAP, $)**"]    + [f_px(ws_is.cell(48, c).value) for c in p1_cols],
    ["GAAP Free Cash Flow ($M)"]                  + [f_usd(ws_cf.cell(20, c).value) for c in p1_cols],
    ["Corporate Gross Debt ($M, Ex-Clearing)"]    + [f_usd(ws_bs.cell(53, c).value) for c in p1_cols],
]
add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 8}, font_size=7.8)

# ==============================================================================
# PAGE 2: TABLE OF CONTENTS
# ==============================================================================
doc.add_page_break()
add_h1(doc, "TABLE OF CONTENTS")
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
p_toc_note = doc.add_paragraph()
r_tn = p_toc_note.add_run("(Right-click and select 'Update Field' in Microsoft Word or open exported PDF for resolved page numbers.)")
r_tn.italic = True; r_tn.font.size = Pt(8.2); r_tn.font.color.rgb = MUTED_RGB

# ==============================================================================
# SECTION 1: EXECUTIVE INVESTMENT THESIS & KEY RISKS
# ==============================================================================
doc.add_page_break()
add_h1(doc, "1. INVESTMENT THESIS & RISK SUMMARY")

add_body(doc, "We initiate coverage of **Intercontinental Exchange, Inc. (NYSE: ICE)** with a **BUY** rating and a **12-month Target Price of $216.00**, representing **+21.0% price upside** and a **+22.2% expected 12-month total return** (including ICE's 1.2% dividend yield) from the November 27, 2026 closing price of **$178.49**. Our valuation reflects a disciplined standalone multi-methodology blend (35% Perpetuity DCF at $199.23, 25% Exit-Multiple DCF at $227.64, 20% EV/FY2027E EBITDA Trading Comps at $233.25, and 20% FY2027E Adjusted P/E Comps at $211.92), cross-checked against our Bear ($175.00), Base ($216.00), and Bull ($259.00) probability-weighted expected value of **$216.50**.")

add_h2(doc, "Four Core Investment Thesis Pillars")
add_bullet(doc, "**1. Unassailable Global Energy & European Rates Liquidity Moat:** ICE owns the world's indispensable commodity price-discovery benchmarks—ICE Brent crude (~75%–80% of seaborne crude pricing), Dutch TTF natural gas (the global LNG benchmark; October 2026 ADV +40% YoY, record 5.9M OI), JKM Asia LNG, North American financial gas/power across 70+ regional hubs (propelled by AI data center grid bottlenecks), global softs, and European interest rates (Euribor/SONIA/Gilts). Backed by $113.3 billion in clearing-member margin collateral across vertically integrated clearing houses, Exchanges delivered $4,787M Net Revenue (+18.3% YoY) and a 75.9% GAAP operating margin in 9M 2026.")
add_bullet(doc, "**2. Durable 80%-Recurring Fixed Income Data Engine + Pending MarketAxess Catalyst:** FIDS generated $1,976M in 9M 2026 (+9.1% YoY; 46.3% Adjusted operating margin), with management raising full-year 2026 recurring revenue growth guidance to +8% as ETF AUM benchmarked to ICE indices hit $935B (+24% YoY). On July 29, 2026, ICE announced the $6.0 billion all-cash acquisition of MarketAxess Holdings Inc. ($167/sh; ~10.6x pro forma EBITDA incl. $100M targeted synergies). Following October 21, 2026 DOJ/FTC HSR early termination, closing is accelerated to Q1 2027—creating a unified institutional pre-trade data + credit execution powerhouse not yet credited in our standalone $216 target.")
add_bullet(doc, "**3. Life-of-Loan Mortgage Software Turnaround & Embedded Rate Optionality:** Three years post-Black Knight close, ICE lifted annualized expense synergies to ~$270M exiting 2026 (surpassing its original $200M 5-year target), stabilizing Mortgage Technology at ~41% Adjusted operating margins with ~75% recurring SaaS revenue (MSP servicing + Encompass subscription minimums). While elevated ~7% mortgage rates continue to suppress near-term loan origination transactions, ICE signed 90 new Encompass logos in FY2025 plus 5 new MSP clients YTD 2026 (including Freedom Mortgage and Wells Fargo renewals), positioning the segment for powerful operating leverage whenever U.S. rates normalize.")
add_bullet(doc, "**4. Mispriced Valuation Multiple & $5.4B–$7.6B Free Cash Flow Compounding:** Despite higher GAAP EBITDA margins (68.2% FY2027E vs. 58.5% peer median) and accelerating EPS growth (+19.7% Adjusted EPS in 9M 2026), ICE trades at 14.3x FY2027E EV/EBITDA and 19.4x FY2027E Adjusted P/E—discounts of -21% and -16% vs. U.S. exchange and data peers. ICE also holds $2,994M in strategic non-operating equity investments (anchored by a $1.0B Series D preferred stake in Polymarket and a 40% stake in OCC) and returned $2.5B to stockholders through 9M 2026 ($1.6B buybacks + $884M dividends).")

add_h2(doc, "Key Risks & Bear Case Triggers")
add_body(doc, "Key risks to our Buy thesis include: (1) **MarketAxess integration and pro forma leverage** rising to ~$26.0B (~3.2x–3.4x pro forma EBITDA) alongside Tradeweb competitive pressure in U.S. IG credit; (2) **prolonged 7%+ U.S. mortgage rates** delaying Mortgage Technology transaction recovery and mega-servicer consolidation (e.g., Rocket/Mr. Cooper) testing MSP retention; (3) **2027 macro/commodity volume normalization** following ICE's extraordinary 2026 derivatives surge; (4) **regulatory fee-cap and clearing oversight** (SEC Reg NMS, EU TTF rules, CFTC/BoE CCP capital rules); and (5) **founder succession** around Chair/CEO Jeffrey Sprecher (age 70). See Section 2.9 for our full 12-risk assessment across four risk categories.")

# ==============================================================================
# SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "2. COMPANY 101: BUSINESS, LEADERSHIP, INDUSTRY & COMPETITIVE MOAT")

t1_raw = T1_MD_PATH.read_text(encoding="utf-8")
# Split Task 1 by ## N. headings (sections 1 through 9; section 10 Data Sources goes in Appendix B!)
sec_splits = re.split(r"(?m)^## (\d+\. .*)$", t1_raw)
# sec_splits = [preamble, hdr1, body1, hdr2, body2, ...]
t1_chart_hooks = {
    "1. COMPANY OVERVIEW": [
        ("chart_05_recurring_vs_transaction_mix.png",
         "Figure 5 — Recurring vs. Net Transaction Revenue Mix (FY2022A–FY2031E)",
         "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", 5.8),
    ],
    "4. PRODUCTS & SERVICES": [
        ("chart_06_exchanges_subsegment_breakdown.png",
         "Figure 6 — Exchanges Segment Sub-Line Net Revenue Growth (FY2022A–FY2031E)",
         "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", 5.8),
        ("chart_07_fids_subsegment_breakdown.png",
         "Figure 7 — Fixed Income & Data Services (FIDS) Revenue Mix (Standalone Pre-MKTX)",
         "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; Standalone Base Case [ASSUMPTION].", 5.8),
        ("chart_08_mortgage_tech_subsegment_breakdown.png",
         "Figure 8 — Mortgage Technology Life-of-Loan Revenue Evolution (FY2022A–FY2031E)",
         "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", 5.8),
    ],
}

for idx in range(1, len(sec_splits), 2):
    sec_hdr = sec_splits[idx].strip()
    sec_body = sec_splits[idx + 1]
    if sec_hdr.startswith("10."):
        continue  # Sources handled in Appendix B with clickable hyperlinks
    num_str, rest = sec_hdr.split(".", 1)
    add_h2(doc, f"2.{num_str.strip()} {rest.strip().title()}")
    render_md_section(doc, sec_body)
    if sec_hdr in t1_chart_hooks:
        for ch_args in t1_chart_hooks[sec_hdr]:
            add_chart(doc, *ch_args)

# ==============================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS
# ==============================================================================
doc.add_page_break()
add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

add_h2(doc, "3.1 Historical Performance & Exchange Accounting Framework (FY2022A–LTM Q3 2026A)")
add_body(doc, "ICE has compiled a remarkable multi-year compounding record across sharply divergent macroeconomic regimes. Between FY2022A and LTM Q3 2026A, **Consolidated Net Revenues (Less Transaction-Based Expenses)** expanded from **$7,292 million to $10,912 million** (+49.6% cumulative; +11.4% annualized), driven by organic global energy/rates volume compounding, steady 6%–9% recurring FIDS expansion, and the September 2023 acquisition of Black Knight. Crucially, GAAP operating income climbed from **$3,638 million (49.9% margin) in FY2022A to $5,703 million (52.3% margin) in LTM Q3 2026A**, while Adjusted operating income (excluding $951M–$1,011M/year of non-cash acquisition intangible amortization and integration costs) expanded to **$6,775 million (62.1% Adjusted operating margin)**. GAAP Free Cash Flow jumped +57% from **$3,072 million in FY2022A to $4,831 million in LTM Q3 2026A** (44.3% FCF margin), funding both post-Black Knight deleveraging and a record $2.5 billion capital return in 9M 2026.")

add_body(doc, "**Critical Accounting Distinctions:** (1) All margins, growth rates, and valuation multiples strictly measure **Net Revenues** after deducting pass-through SEC Section 31 fees and cash liquidity payments ($2,709M FY2025A; $2,499M 9M 2026A). (2) On the Balance Sheet, **$113,274 million of clearing-member cash margin deposits and guaranty funds** and **$2,811 million of invested margin deposits** (as of September 30, 2026) are matched 1:1 with offsetting current liabilities and are **strictly excluded from corporate cash and Enterprise Value**. (3) Stock-Based Compensation ($238M FY2025A; ~$275M FY2026E) is retained inside GAAP operating expenses and Unlevered Free Cash Flow as a real economic cost.")

add_chart(doc, "chart_02_net_revenue_growth.png",
          "Figure 2 — Consolidated Net Revenues (Less TBE) & YoY Growth (FY2022A–FY2031E)",
          "ICE FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")

add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
          "Figure 3 — Consolidated Net Revenues by Operating Segment (FY2022A–FY2031E)",
          "ICE Financial Model (Revenue Model tab); FY2026E–FY2031E Base Case [ASSUMPTION].")

add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
          "Figure 4 — Consolidated Net Revenues by Geography (FY2022A–FY2031E)",
          "ICE FY2023 & FY2025 10-K Note 19 Geographical Information; FY2026E–FY2031E Base Case [ASSUMPTION].")

add_h2(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]")
add_body(doc, "Our Base Case projects standalone ICE (excluding unclosed MarketAxess revenues/EBITDA until deal close) across FY2026E (anchored directly to 9M 2026A actuals plus Q4 2026 guidance) and five full forward years (**FY2027E–FY2031E**):")
add_bullet(doc, "**Consolidated Net Revenue Trajectory (+6.5% 5Y CAGR, FY26E–FY31E):** FY2026E Net Revenues reach **$11,205M (+12.8% YoY)**, reflecting 9M 2026A ($8,408M) plus Q4 2026E (~$2,797M on strong October ADV +14% YoY). From FY2027E through FY2031E, consolidated Net Revenues compound at **+6.5% annually to $15,325M**: Exchanges normalizes to +6.0% in FY2027E (lapping 2026 geopolitical/rate spikes) before compounding +5.0%–6.5% on TTF/LNG, North American AI power/gas, and 8%–9% recurring exchange data; FIDS compounds +6.0%–7.5% on 8% recurring pricing/index/network growth; and Mortgage Technology accelerates from +3.7% (FY26E) to +6.5%–8.5% as MSP cross-sells scale and U.S. mortgage rates gradually ease.")
add_bullet(doc, "**Operating Leverage & Intangible Amortization Roll-Off:** Cash operating expenses (Compensation & Benefits, Tech & Comm, Prof Services/Rent/SG&A) improve modestly by ~250 bps as a % of Net Revenues across FY26E–FY31E on ~$270M realized Black Knight synergies and high incremental exchange margins, lifting **Adjusted Operating Margin from 62.6% (FY26E) to 65.6% (FY31E)**. Simultaneously, gradual amortization roll-off of Black Knight and Ellie Mae acquired intangibles (from $952M in FY26E down to $705M by FY31E) drives **+790 bps of GAAP Operating Margin expansion** (from 53.0% in FY26E to **60.9% in FY31E**).")
add_bullet(doc, "**CapEx Normalization & Free Cash Flow Generation:** Total Capital Expenditures (PP&E + Capitalized Software Development Costs) peak at **$1,053M (9.4% of Net Rev)** in FY2026E—matching management's ~$1.05B guidance incorporating the one-time Atlanta corporate campus acquisition—before normalizing to **6.0%–6.8% of Net Revenues** ($812M–$920M) across FY27E–FY31E. Consequently, **GAAP Free Cash Flow expands from $5,057M in FY2026E to $7,587M by FY2031E** (49.5% FCF margin), supporting both rapid debt reduction and $2.0B–$2.8B/year in share repurchases plus steady 5%–6% annual dividend growth.")

# Full Income Statement Table (FY22A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY30E, FY31E)
t_cols = [3, 4, 5, 6, 8, 9, 10, 12, 13]
t_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value for c in t_cols]
is_rows = [
    ["Consolidated Gross Revenues"]                + [f_usd(ws_is.cell(6, c).value) for c in t_cols],
    ["Less: Transaction-Based Expenses"]           + [f_usd(ws_is.cell(7, c).value) for c in t_cols],
    ["**Consolidated Net Revenues (Less TBE)**"]   + [f_usd(ws_is.cell(8, c).value) for c in t_cols],
    ["  YoY Net Revenue Growth (%)"]               + [f_pct(ws_is.cell(9, c).value) for c in t_cols],
    ["Compensation & Benefits (incl. SBC)"]        + [f_usd(ws_is.cell(12, c).value) for c in t_cols],
    ["Technology & Communication"]                 + [f_usd(ws_is.cell(13, c).value) for c in t_cols],
    ["Prof. Services, Rent & SG&A"]                + [f_usd(ws_is.cell(14, c).value + ws_is.cell(15, c).value + ws_is.cell(16, c).value) for c in t_cols],
    ["Acquisition & Integration Costs"]            + [f_usd(ws_is.cell(17, c).value) for c in t_cols],
    ["Total Depreciation & Amortization"]          + [f_usd(ws_is.cell(20, c).value) for c in t_cols],
    ["Total GAAP Operating Expenses"]              + [f_usd(ws_is.cell(21, c).value) for c in t_cols],
    ["**GAAP Operating Income (EBIT)**"]           + [f_usd(ws_is.cell(22, c).value) for c in t_cols],
    ["  GAAP Operating Margin (%)"]                + [f_pct(ws_is.cell(23, c).value) for c in t_cols],
    ["GAAP EBITDA (EBIT + Total D&A)"]             + [f_usd(ws_is.cell(24, c).value) for c in t_cols],
    ["  GAAP EBITDA Margin (%)"]                   + [f_pct(ws_is.cell(25, c).value) for c in t_cols],
    ["Total Other Income / (Expense), net"]        + [f_usd(ws_is.cell(31, c).value) for c in t_cols],
    ["Income Tax Expense"]                         + [f_usd(ws_is.cell(33, c).value) for c in t_cols],
    ["**Net Income Attributable to ICE (GAAP)**"]  + [f_usd(ws_is.cell(37, c).value) for c in t_cols],
    ["Diluted Weighted Avg Shares (M)"]            + [f"{ws_is.cell(40, c).value:.1f}" for c in t_cols],
    ["GAAP Diluted EPS ($)"]                       + [f_px(ws_is.cell(42, c).value) for c in t_cols],
    ["Memo: Adjusted Operating Income"]            + [f_usd(ws_is.cell(45, c).value) for c in t_cols],
    ["  Memo: Adjusted Operating Margin (%)"]      + [f_pct(ws_is.cell(46, c).value) for c in t_cols],
    ["**Memo: Adjusted Diluted EPS (Non-GAAP)**"]  + [f_px(ws_is.cell(48, c).value) for c in t_cols],
]
add_styled_table(doc, t_hdrs, is_rows, highlight_rows={2, 10, 16, 21}, font_size=7.0)

add_chart(doc, "chart_10_gaap_vs_adjusted_margins.png",
          "Figure 9 — GAAP vs. Adjusted Operating Margin & EBITDA Margin Expansion (FY2022A–FY2031E)",
          "ICE 10-K/10-Q GAAP & Non-GAAP Reconciliations; FY2026E–FY2031E Base Case [ASSUMPTION].")

add_chart(doc, "chart_11_eps_trajectory_gaap_vs_adj.png",
          "Figure 10 — GAAP vs. Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)",
          "ICE Financial Model (Income Statement tab); Base Case [ASSUMPTION].")

add_h2(doc, "3.3 Cash Flow Generation, Corporate Balance Sheet & Debt Maturity Profile")
cf_hdrs = ["Cash Flow & Balance Sheet Summary ($M)"] + [ws_is.cell(4, c).value for c in t_cols]
cf_rows = [
    ["**Operating Cash Flow (CFO)**"]              + [f_usd(ws_cf.cell(13, c).value) for c in t_cols],
    ["Less: CapEx & Capitalized Software"]         + [f_usd(ws_cf.cell(16, c).value) for c in t_cols],
    ["**GAAP Free Cash Flow (FCF)**"]              + [f_usd(ws_cf.cell(20, c).value) for c in t_cols],
    ["  FCF Margin (% of Net Revenues)"]           + [f_pct(ws_cf.cell(21, c).value) for c in t_cols],
    ["Common Stock Repurchases"]                   + [f_usd(ws_cf.cell(24, c).value) for c in t_cols],
    ["Cash Dividends Paid"]                        + [f_usd(ws_cf.cell(25, c).value) for c in t_cols],
    ["Unrestricted Corporate Cash (YE)"]           + [f_usd(ws_bs.cell(6, c).value) for c in t_cols],
    ["ST Restricted Cash (incl. $3.71B MKTX Esc)"] + [f_usd(ws_bs.cell(7, c).value) for c in t_cols],
    ["Clearing Margin Deposits (Matched A=L)"]     + [f_usd(ws_bs.cell(9, c).value) for c in t_cols],
    ["**Total Corporate Gross Debt (ST + LT)**"]   + [f_usd(ws_bs.cell(53, c).value) for c in t_cols],
    ["Corporate Net Debt (Ex-Escrow & Unrestr.)"]  + [f_usd(ws_bs.cell(55, c).value) for c in t_cols],
    ["Gross Debt / GAAP EBITDA (x)"]               + [f_mult(ws_bs.cell(57, c).value) for c in t_cols],
    ["Total ICE Stockholders' Equity"]             + [f_usd(ws_bs.cell(46, c).value) for c in t_cols],
    ["**Balance Sheet Check (Assets - L&E)**"]     + [f_usd(ws_bs.cell(50, c).value) for c in t_cols],
]
add_styled_table(doc, cf_hdrs, cf_rows, highlight_rows={2, 9, 13}, font_size=7.0)

add_chart(doc, "chart_12_fcf_and_conversion.png",
          "Figure 11 — Operating Cash Flow, GAAP Free Cash Flow & FCF Margin (FY2022A–FY2031E)",
          "ICE Cash Flow Statements (10-K/10-Q); FY2026E–FY2031E Base Case [ASSUMPTION].")

add_chart(doc, "chart_13_deleveraging_and_capital_return.png",
          "Figure 12 — Standalone Corporate Deleveraging Trajectory (Excludes Clearing Collateral)",
          "ICE Balance Sheets (10-K/Q3 2026 10-Q Note 8); Standalone Model [ASSUMPTION].")

add_chart(doc, "chart_14_capital_returns.png",
          "Figure 13 — Shareholder Capital Returns: Dividends & Buybacks (FY2022A–FY2031E)",
          "ICE Cash Flow Statements (10-K/Q3 2026 10-Q); FY2026E–FY2031E Base Case [ASSUMPTION].")

add_chart(doc, "chart_26_debt_maturity_profile.png",
          "Figure 14 — Corporate Debt Maturity Wall as of September 30, 2026 ($23.3B Carrying Value)",
          "ICE Q3 2026 Form 10-Q Note 8 (12-Year Avg Maturity, 3.9% Weighted Avg Senior Notes Coupon).")

add_h2(doc, "3.4 Bear, Base & Bull Scenario Analysis")
add_body(doc, "Our integrated workbook uses a single scenario switch (`Scenarios!B4`, named range `Case`) toggling all 3-statement and DCF projections cleanly across Bear (`Case = 1`), Base (`Case = 2`), and Bull (`Case = 3`) regimes:")
sc_hdrs = ["Scenario Comparison (Standalone ICE)", "Bear Case (25%)", "Base Case (50%)", "Bull Case (25%)"]
sc_rows = [
    ["FY2026E–FY2031E Consolidated Net Rev CAGR", "+3.5%", "+6.5%", "+8.9%"],
    ["Exchanges Growth Range (FY27E–FY31E)", "+1.5% – +3.5%", "+5.0% – +6.5%", "+7.0% – +9.5%"],
    ["FIDS Growth Range (FY27E–FY31E)", "+4.0% – +5.0%", "+6.0% – +7.5%", "+7.5% – +9.5%"],
    ["Mortgage Technology Growth Range (FY27E–FY31E)", "+2.0% – +4.0%", "+6.5% – +8.5%", "+8.5% – +13.5%"],
    ["FY2031E GAAP Operating Margin", "57.4%", "60.9%", "63.4%"],
    ["Perpetuity Terminal Growth Rate (g)", "2.25%", "2.75%", "3.25%"],
    ["Terminal Exit EV/EBITDA Multiple (EoY)", "14.0x", "16.0x", "18.0x"],
    ["Implied Perpetuity DCF Share Price ($)", "$148.74", f_px(perp_px), "$255.77"],
    ["Implied Exit-Multiple DCF Share Price ($)", "$163.93", f_px(exit_px), "$296.13"],
    ["**Blended 12-Month Target Price ($)**", f_px(bear_px), f_px(tgt_px), f_px(bull_px)],
    ["**Implied Return vs. $178.49 Current Price**", f"{bear_px/cur_px-1:+.1%}", f"{tgt_px/cur_px-1:+.1%}", f"{bull_px/cur_px-1:+.1%}"],
]
add_styled_table(doc, sc_hdrs, sc_rows, highlight_rows={9, 10}, font_size=8.2)

# ==============================================================================
# SECTION 4: VALUATION ANALYSIS (WACC, DCF, COMPS, FOOTBALL FIELD, CATALYSTS)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

# Parse and embed Task 3 Valuation Analysis markdown prose + live charts!
t3_raw = T3_MD_PATH.read_text(encoding="utf-8")
t3_splits = re.split(r"(?m)^## (\d+\. .*)$", t3_raw)
t3_chart_hooks = {
    "4. DISCOUNTED CASH FLOW (DCF) VALUATION (FY2027E–FY2031E)": [
        ("chart_29_dcf_ev_to_equity_bridge.png",
         "Figure 16 — Standalone Base Case DCF Enterprise-to-Equity Bridge ($199.23/sh)",
         "ICE Financial Model (DCF tab); excludes $116.1B pass-through clearing collateral.", 5.8),
        ("chart_28_dcf_sensitivity_heatmap.png",
         "Figure 15 — Perpetuity DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth, $/Share)",
         "ICE Financial Model (DCF tab, live SUMPRODUCT grid; Base WACC 8.21%, g 2.75%).", 5.5),
    ],
    "5. COMPARABLE COMPANY ANALYSIS (7 U.S. EXCHANGE & FINANCIAL DATA PEERS)": [
        ("chart_30_comps_growth_vs_multiple.png",
         "Figure 17 — Valuation vs. Growth: ICE Trades ~21% Below Peer EV/EBITDA Regression",
         "Yahoo Finance market & consensus data (Nov 27, 2026); Comparable Companies tab.", 5.6),
        ("chart_31_peer_multiples_comparison.png",
         "Figure 18 — Peer Valuation Multiples Benchmarking (EV/FY2027E EBITDA & FY2027E P/E)",
         "Yahoo Finance market & consensus data (Nov 27, 2026); Comparable Companies tab.", 5.9),
    ],
    "6. SCENARIO ANALYSIS & PENDING MARKETAXESS OPTIONALITY": [
        ("chart_32_valuation_football_field.png",
         "Figure 19 — Intercontinental Exchange (ICE) Valuation Football Field",
         "ICE Financial Model (Valuation Summary tab); Current $178.49 vs. Target $216.00.", 5.8),
        ("chart_33_scenario_target_prices.png",
         "Figure 20 — Scenario Valuation Range: Asymmetric Risk/Reward (+45% Bull vs. -2% Bear)",
         "ICE Financial Model (Valuation Summary & Scenarios tabs); Buy Rating ($216 Target).", 5.6),
    ],
}

for idx in range(1, len(t3_splits), 2):
    sec_hdr = t3_splits[idx].strip()
    sec_body = t3_splits[idx + 1]
    num_str, rest = sec_hdr.split(".", 1)
    add_h2(doc, f"4.{num_str.strip()} {rest.strip().title()}")
    render_md_section(doc, sec_body)
    if sec_hdr in t3_chart_hooks:
        for ch_args in t3_chart_hooks[sec_hdr]:
            add_chart(doc, *ch_args)

# ==============================================================================
# APPENDIX A: EXTENDED SUB-SEGMENT REVENUE SCHEDULE (FY2022A–FY2031E)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "APPENDIX A: EXTENDED SUB-SEGMENT REVENUE SCHEDULE")
add_body(doc, "Complete historical and Base Case projected sub-segment revenue build mirroring ICE Form 10-K Note 19 and Form 10-Q Note 15 disclosures (USD Millions; forward projections tagged `[ASSUMPTION]`):")

app_cols = [3, 4, 5, 6, 8, 9, 10, 11, 13]  # FY22A..FY25A, FY26E..FY29E, FY31E
app_hdrs = ["Segment / Sub-Line ($M)"] + [ws_rev.cell(4, c).value for c in app_cols]
app_rows = [
    ["Energy futures and options"]              + [f_usd(ws_rev.cell(6, c).value) for c in app_cols],
    ["Agricultural & metals futures/options"]   + [f_usd(ws_rev.cell(7, c).value) for c in app_cols],
    ["Financial futures and options"]           + [f_usd(ws_rev.cell(8, c).value) for c in app_cols],
    ["Cash equities & options (Gross)"]         + [f_usd(ws_rev.cell(9, c).value) for c in app_cols],
    ["OTC and other"]                           + [f_usd(ws_rev.cell(10, c).value) for c in app_cols],
    ["Data and connectivity services"]          + [f_usd(ws_rev.cell(11, c).value) for c in app_cols],
    ["Listings (NYSE)"]                         + [f_usd(ws_rev.cell(12, c).value) for c in app_cols],
    ["Less: Transaction-Based Expenses"]        + [f_usd(-ws_rev.cell(16, c).value) for c in app_cols],
    ["**Exchanges Net Revenues**"]              + [f_usd(ws_rev.cell(17, c).value) for c in app_cols],
    ["Fixed income execution (ICE Bonds)"]      + [f_usd(ws_rev.cell(21, c).value) for c in app_cols],
    ["CDS clearing (ICE Clear Credit)"]         + [f_usd(ws_rev.cell(22, c).value) for c in app_cols],
    ["Fixed income data and analytics"]         + [f_usd(ws_rev.cell(23, c).value) for c in app_cols],
    ["Data and network technology"]             + [f_usd(ws_rev.cell(24, c).value) for c in app_cols],
    ["**FIDS Total Revenues**"]                 + [f_usd(ws_rev.cell(25, c).value) for c in app_cols],
    ["Origination technology (Encompass)"]      + [f_usd(ws_rev.cell(29, c).value) for c in app_cols],
    ["Closing solutions (Simplifile / MERS)"]   + [f_usd(ws_rev.cell(30, c).value) for c in app_cols],
    ["Servicing software (Black Knight MSP)"]   + [f_usd(ws_rev.cell(31, c).value) for c in app_cols],
    ["Data and analytics (Mortgage)"]           + [f_usd(ws_rev.cell(32, c).value) for c in app_cols],
    ["**Mortgage Technology Total Revenues**"]  + [f_usd(ws_rev.cell(33, c).value) for c in app_cols],
    ["**Consolidated Net Revenues (Less TBE)**"]+ [f_usd(ws_rev.cell(39, c).value) for c in app_cols],
    ["  United States Net Revenues"]            + [f_usd(ws_rev.cell(52, c).value) for c in app_cols],
    ["  Foreign Countries Net Revenues"]        + [f_usd(ws_rev.cell(53, c).value) for c in app_cols],
]
add_styled_table(doc, app_hdrs, app_rows, highlight_rows={8, 13, 18, 19}, font_size=6.9)

# ==============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# ==============================================================================
add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
SOURCES = [
    ("ICE FY2025 Form 10-K (Filed February 5, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000157194926000004/ice-20251231.htm",
     "Audited FY2023–FY2025 consolidated financial statements, segment revenues (Note 19), geographic disclosures, employees (12,844), executive biographies (Item 10), and Non-GAAP reconciliations."),
    ("ICE Q3 2026 Form 10-Q (Filed October 29, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000157194926000015/ice-20260930.htm",
     "9M 2026 and Q3 2026 statements, Note 3 (Pending MarketAxess Acquisition), Note 4 (Investments / Polymarket $1.0B Series D), Note 8 (Debt / $3.75B Aug 2026 Senior Notes), MD&A Restricted Cash & Liquidity."),
    ("ICE 2026 Definitive Proxy Statement — DEF 14A (Filed March 31, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000119312526134700/ice-20260330.htm",
     "Executive compensation, 10x salary stock ownership guidelines, beneficial ownership table (Sprecher 3.48M shares; Vanguard 10.1%; BlackRock 6.9%), and Board governance."),
    ("ICE FY2023 Form 10-K (Filed February 8, 2024)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000157194924000007/ice-20231231.htm",
     "Historical FY2021–FY2023 consolidated financial statements, segment breakdowns, and geographic revenue splits."),
    ("ICE Q3 2026 Earnings Release — Form 8-K, Exhibit 99.1 (Filed October 29, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000110465926119880/tm2628301d1_ex99-1.htm",
     "Q3 2026 GAAP/Non-GAAP reconciliations, DOJ/FTC HSR early termination for MarketAxess, and updated Q4/FY2026 financial guidance."),
    ("ICE MarketAxess Merger Agreement — Form 8-K (Filed July 29, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1571949/000119312526324909/d116245d8k.htm",
     "$167.00/sh all-cash acquisition terms (~$6.0B equity / $5.7B EV), financing bridge, and closing conditions."),
    ("ICE Investor Relations & Monthly Volume Releases (October–November 2026)",
     "https://ir.theice.com/home/default.aspx",
     "Q3 2026 earnings call commentary (~$270M Black Knight synergies, $935B ETF AUM, Trade[XYZ], Apollo ICE IDs) and October 2026 ADV/OI statistics."),
    ("Yahoo Finance Live Market & Consensus Feeds (Retrieved November 28, 2026)",
     "https://finance.yahoo.com/quote/ICE",
     "Closing prices as of November 27, 2026: ICE ($178.49), ^TNX 10Y Treasury (4.936%), S&P 500 (7,297.49), 5Y monthly beta (0.844), and 7-peer comparable metrics."),
]
for idx, (label, url, desc) in enumerate(SOURCES, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Inches(0.20)
    r_n = p.add_run(f"{idx}. "); r_n.bold = True; r_n.font.size = Pt(8.8)
    add_hyperlink(p, label, url)
    r_d = p.add_run(f" — {desc}"); r_d.font.size = Pt(8.8); r_d.font.color.rgb = DARK_RGB

# ==============================================================================
# APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
# ==============================================================================
add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
add_body(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This document is an internal equity research draft prepared by an AI-assisted research workflow for review, verification, and sign-off by a qualified human equity analyst. It has NOT been approved for external publication, client distribution, or trade execution.", font_size=8.8)
add_body(doc, "**NOT INVESTMENT ADVICE OR SOLICITATION:** Nothing in this draft report, accompanying Excel financial model (`ICE_Financial_Model_2026-11-28.xlsx`), or charts constitutes personalized investment advice, a recommendation to buy or sell any security, or an offer or solicitation of any kind. Investors must conduct independent due diligence and consult licensed financial advisors before making investment decisions.", font_size=8.8)
add_body(doc, "**ASSUMPTION & DATA INTEGRITY DISCLOSURE:** All historical financial figures are extracted from Intercontinental Exchange, Inc.'s primary SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified public market feeds (Yahoo Finance as of November 27, 2026). All forward financial projections, operating margins, capital expenditure ratios, discount rates, terminal growth rates, and scenario probabilities are explicit analyst estimates tagged `[ASSUMPTION]` and involve material uncertainty. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; clearing-member margin deposits ($113.3B) are excluded from corporate liquidity.", font_size=8.8)
add_body(doc, "**RATING DEFINITIONS (STANDARDIZED SCALE):** Buy = Expected 12-month total return >= +15.0%; Hold = Expected 12-month total return between -10.0% and +15.0%; Sell = Expected 12-month total return <= -10.0%.", font_size=8.8)

# Sign-off block
sign_tbl = doc.add_table(rows=2, cols=3)
sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(sign_tbl)
for j, h in enumerate(["Lead Analyst Sign-Off", "Supervisory Analyst Review", "Review Date"]):
    c = sign_tbl.rows[0].cells[j]
    set_cell_shading(c, LTBLUE_HEX); set_cell_margins(c, top=40, bottom=40, left=60, right=60)
    r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(8.5)
for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-28 (DRAFT)"]):
    c = sign_tbl.rows[1].cells[j]
    set_cell_margins(c, top=45, bottom=45, left=60, right=60)
    r = c.paragraphs[0].add_run(v); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = RED_RGB if j < 2 else DARK_RGB

doc.save(OUT_DOCX)
print(f"Successfully assembled initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")
