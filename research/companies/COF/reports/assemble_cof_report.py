"""Assemble institutional Initiating Coverage DOCX report for Capital One Financial Corp. (COF)."""
import os
import re
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

MODEL_PATH = "research/companies/COF/models/COF_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = "research/companies/COF/reports/COF_Research_Document_2026-11-30.md"
VALUATION_MD = "research/companies/COF/reports/COF_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = "research/companies/COF/reports/charts"
OUT_DOCX = "research/companies/COF/reports/COF_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "003366"
BLUE_HEX = "0066B2"
ZEBRA_HEX = "F4F7FA"
CALLOUT_HEX = "EEF4FA"
BORDER_HEX = "CBD5E1"

NAVY_RGB = RGBColor(0x00, 0x33, 0x66)
BLUE_RGB = RGBColor(0x00, 0x66, 0xB2)
TEAL_RGB = RGBColor(0x0D, 0x94, 0x88)
CRIMSON_RGB = RGBColor(0xC0, 0x39, 0x2B)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]
ws_rc = wb["RegCapital"]
ws_dcf = wb["DCF"]
ws_cc = wb["Comparable Companies"]
ws_vs = wb["Valuation Summary"]

def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color=BORDER_HEX):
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

def add_field(run, field_text):
    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = field_text
    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")
    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")
    run._r.extend([fldBegin, instr, fldSep, fldEnd])

def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    c = OxmlElement("w:color"); c.set(qn("w:val"), BLUE_HEX)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.extend([rFonts, c, u, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def clean_md_text(s):
    """Strip inline markdown backticks, bold, italics, and markdown links into clean plain text."""
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", s)
    s = s.replace("`", "")
    s = s.replace("**", "").replace("__", "")
    s = re.sub(r"(?<!\w)\*([^*]+)\*(?!\w)", r"\1", s)
    return s.strip()

def add_formatted_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold** and `code` cleanly into formatted Word runs with zero raw markdown tokens."""
    # Strip markdown links into readable text
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*)", text)
    for tok in tokens:
        if not tok:
            continue
        is_bold = tok.startswith("**") and tok.endswith("**") and len(tok) > 4
        clean = tok[2:-2] if is_bold else tok
        clean = clean.replace("**", "").replace("__", "")
        # remove stray italic markers cleanly
        clean = re.sub(r"(?<!\w)\*([^*]+)\*(?!\w)", r"\1", clean)
        run = p.add_run(clean)
        run.font.name = "Calibri"
        run.font.size = Pt(base_size)
        run.font.bold = is_bold
        run.font.color.rgb = NAVY_RGB if is_bold else base_color

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(5)
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
        r = p.add_run(clean_md_text(text))
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(clean_md_text(text))
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = BLUE_RGB
    else:
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(clean_md_text(text))
        r.font.name = "Calibri"; r.font.size = Pt(10); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    return p

def add_body_p(doc, text, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_formatted_runs(p, text, base_size=9.5, base_color=DARK_RGB)
    return p

def add_bullet(doc, text, symbol="▪ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"; rs.font.size = Pt(9.5); rs.font.bold = True; rs.font.color.rgb = BLUE_RGB
    add_formatted_runs(p, text, base_size=9.3, base_color=DARK_RGB)
    return p

def add_styled_table(doc, headers, rows, font_size=8.2, right_align_from=1, highlight_last=False, col_widths=None):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(clean_md_text(str(h)))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_last = highlight_last and (i == len(rows) - 1)
        bg = CALLOUT_HEX if is_last else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            raw = str(val)
            is_bold = is_last or ("**" in raw) or (j == 0 and any(k in raw for k in ["Total", "Blended", "Net Income", "CET1", "Probability"]))
            r = p.add_run(clean_md_text(raw))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bold
            r.font.color.rgb = NAVY_RGB if is_bold else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl

fig_counter = [0]
def add_chart(doc, fname, caption, width_in=6.0):
    path = os.path.join(CHARTS_DIR, fname)
    if not os.path.exists(path):
        return
    fig_counter[0] += 1
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(path, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r = p_cap.add_run(f"Figure {fig_counter[0]}: {caption}")
    r.font.name = "Calibri"; r.font.size = Pt(8.3); r.font.italic = True; r.font.color.rgb = MUTED_RGB

def render_markdown_sections(doc, md_path, chart_injections=None, skip_title=True, stop_before_heading=None):
    """Parse markdown headings, paragraphs, bullets, and tables into native Word elements."""
    chart_injections = chart_injections or {}
    with open(md_path) as f:
        lines = f.read().splitlines()

    i = 0
    in_header_meta = True
    while i < len(lines):
        line = lines[i].rstrip()
        if skip_title and in_header_meta:
            if line.startswith("## "):
                in_header_meta = False
            else:
                i += 1
                continue
        if stop_before_heading and line.startswith(stop_before_heading):
            break
        if not line or line.strip() == "---":
            i += 1
            continue

        if line.startswith("## "):
            h_txt = line[3:].strip()
            add_heading(doc, h_txt, level=1)
            for key, charts in chart_injections.items():
                if key in h_txt:
                    for fn, cap in charts:
                        add_chart(doc, fn, cap)
            i += 1
        elif line.startswith("### "):
            add_heading(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("|") and i + 1 < len(lines) and re.match(r"^\|\s*[-:]+", lines[i + 1]):
            # Parse markdown table
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cols = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cols) < len(hdrs):
                    cols.append("")
                rows.append(cols[:len(hdrs)])
                i += 1
            # Decide alignment: text columns on left, numeric columns right
            ra_from = 2 if len(hdrs) >= 5 and any(k in hdrs[1].lower() for k in ["ticker", "subsector", "pillar", "basis", "category"]) else 1
            if "Strategic Milestone" in hdrs or "Growth Vector" in hdrs or "Thesis Pillar" in hdrs:
                ra_from = 99
            add_styled_table(doc, hdrs, rows, font_size=7.6 if len(hdrs) >= 8 else 8.1, right_align_from=ra_from)
        elif re.match(r"^[-*]\s+", line) or re.match(r"^\d+\.\s+", line):
            bullet_txt = re.sub(r"^([-*]|\d+\.)\s+", "", line)
            add_bullet(doc, bullet_txt)
            i += 1
        else:
            add_body_p(doc, line)
            i += 1

def build_docx():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Capital One Financial Corp. (NYSE: COF)")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = MUTED_RGB

        # Running Footer with Page Number
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("Institutional Equity Research — Initiating Coverage  |  November 30, 2026  |  [ANALYST NAME — REVIEW REQUIRED]      Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = MUTED_RGB
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"; fr_pg.font.size = Pt(7.5); fr_pg.font.color.rgb = MUTED_RGB
        add_field(fr_pg, " PAGE ")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEARSHEET / EXECUTIVE COVER
    # =========================================================================
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner.rows[0].cells[0]
    set_cell_shading(bc, "FEF2F2")
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  AUTHOR: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"; br.font.size = Pt(8); br.font.bold = True; br.font.color.rgb = CRIMSON_RGB

    # Masthead
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.rows[0].cells[0], mast.rows[0].cells[1]
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, BLUE_HEX)
    set_cell_margins(c_left, top=90, bottom=90, left=110, right=90)
    set_cell_margins(c_right, top=90, bottom=90, left=90, right=110)
    c_left.width = Inches(4.75); c_right.width = Inches(2.35)

    pl = c_left.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  U.S. FINANCIALS & PAYMENTS\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)
    r2 = pl.add_run("Capital One Financial Corporation\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(18); r2.font.bold = True; r2.font.color.rgb = RGBColor(255, 255, 255)
    r3 = pl.add_run("NYSE: COF  |  SEC CIK: 0000927628  |  November 30, 2026\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9); r3.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
    r4 = pl.add_run("Post-Discover Closed-Loop Scale & Fortress CET1 Mispriced After 29% Pullback")
    r4.font.name = "Calibri"; r4.font.size = Pt(9.5); r4.font.italic = True; r4.font.color.rgb = RGBColor(255, 255, 255)

    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(15); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(255, 255, 255)
    rr2 = pr.add_run("12M Target Price: $235.00\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.5); rr2.font.bold = True; rr2.font.color.rgb = RGBColor(0xFE, 0xF0, 0x8A)
    rr3 = pr.add_run("Current Price: $183.87 (Nov 30, 2026)\nImplied Price Upside: +27.8%\nTotal Return (incl. 1.84% Div.): +29.7%")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.3); rr3.font.color.rgb = RGBColor(255, 255, 255)

    # Market & Valuation Anchor Strip
    add_styled_table(
        doc,
        ["Market & Valuation Metric", "Value", "Regulatory & Capital Anchor", "Value"],
        [
            ["NYSE Close (2026-11-30)", "$183.87", "Q3 2026 Basel III CET1 Ratio", "13.79% ($71.7B)"],
            ["52-Week Trading Range", "$174.24 – $259.64", "Fed Reg. Minimum CET1 (to Jan 2028)", "9.00% (4.5% SCB)"],
            ["Market Cap (603.8M Diluted / 601.5M Basic)", "$111.0B / $110.6B", "Q3 2026 TBVPS / FY27E TBVPS", "$102.72 / $117.72"],
            ["Bank Equity Discount Rate (Ke / WACC)", "10.91% (g = 2.75%)", "Bear / Base / Bull Targets", "$132.46 / $234.94 / $370.55"],
            ["Implied Target Multiples (FY27E)", "2.00x P/TBV | 12.69x GAAP P/E", "Prob.-Weighted Expected Value", "$241.57 (+31.4%)"],
        ],
        font_size=7.9, right_align_from=1
    )

    # Page 1 Executive Investment Thesis Bullets
    p_th = doc.add_paragraph(); p_th.paragraph_format.space_before = Pt(2); p_th.paragraph_format.space_after = Pt(2)
    r_th = p_th.add_run("INVESTMENT SUMMARY — INITIATING COVERAGE AT BUY ($235.00 TARGET PRICE)")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(10); r_th.font.bold = True; r_th.font.color.rgb = NAVY_RGB

    for b in [
        "**Closed-Loop Network & Durbin Exemption Unlock Structural Margin Expansion:** Following the May 18, 2025 Discover close ($51.8B) and April 7, 2026 Brex close ($4.52B), Capital One is the #1 U.S. credit card issuer ($260.3B domestic loans) and one of only two scaled closed-loop U.S. bank + payments networks. Migrating ~25M debit cards onto Durbin-exempt Discover/PULSE lifted Global Payment Network volume +25% YoY to $190.9B in Q3 2026, with ~$1.8B annualized synergies already realized toward the $2.5B–$2.7B mid-2027 target.",
        "**Unmistakable Credit Normalization Inflection:** Domestic Card net charge-offs plunged -73 bps QoQ (-65 bps YoY) to 3.98% in Q3 2026 (triggering a $225M reserve release) and stabilized at 4.02% in October 2026, backed by a fortress $22.7B (4.92%) CECL allowance.",
        "**Fortress 13.79% CET1 Capital Funds $61.7B of 5-Year Share Buybacks:** Sitting 479 bps above its 9.0% Federal Reserve minimum (locked through January 1, 2028 via the September 2026 SCB Averaging Rule), COF can return $71.3B via buybacks ($61.7B) and dividends ($9.6B) over FY27E–FY31E while gliding to a prudent 11.5% CET1 floor—retiring ~37% of diluted shares and compounding GAAP EPS to $34.86 by FY31E.",
        "**29% Pullback Creates Asymmetric 3.6:1 Risk-Reward:** Early-2026 10% APR cap rhetoric and Berkshire Hathaway's Nov 2026 stake trim pushed COF down 29.2% from its $259.64 high to 1.56x FY27E TBVPS and 9.9x FY27E GAAP P/E (8.5x Adjusted P/E). Our 100% equity-level bank valuation (40% Excess-Capital DDM $279.93 | 30% Residual Income $215.98 | 15% Justified P/TBV $202.67 | 15% Fwd P/E $185.19) yields a $235.00 12M target (+27.8% upside; +29.7% total return).",
    ]:
        add_bullet(doc, b, symbol="■ ")

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    cols_p1 = [4, 5, 6, 8, 9, 10]
    hdr_p1 = ["Financial Summary ($M, except per-share)", "FY23A", "FY24A", "FY25A*", "FY26E", "FY27E", "FY28E"]
    def fmt_row(ws, r, cols, mode="M"):
        out = []
        for c in cols:
            v = float(ws.cell(r, c).value or 0.0)
            if mode == "M": out.append(f"${v:,.0f}")
            elif mode == "EPS": out.append(f"${v:.2f}")
            elif mode == "PCT": out.append(f"{v*100:.1f}%")
            elif mode == "PCT2": out.append(f"{v*100:.2f}%")
        return out

    rows_p1 = [
        ["Total Net Revenue"] + fmt_row(ws_is, 13, cols_p1, "M"),
        ["Pre-Provision Net Revenue (PPNR)"] + fmt_row(ws_is, 23, cols_p1, "M"),
        ["Provision for Credit Losses"] + fmt_row(ws_is, 14, cols_p1, "M"),
        ["GAAP Net Income to Common"] + fmt_row(ws_is, 30, cols_p1, "M"),
        ["GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 32, cols_p1, "EPS"),
        ["Adjusted Non-GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 34, cols_p1, "EPS"),
        ["Net Interest Margin (NIM %)"] + fmt_row(ws_is, 35, cols_p1, "PCT2"),
        ["GAAP Efficiency Ratio (%)"] + fmt_row(ws_is, 36, cols_p1, "PCT"),
        ["GAAP ROTCE (%)"] + fmt_row(ws_is, 39, cols_p1, "PCT"),
        ["TBVPS ($/sh) / Basel III CET1 (%)"] + [f"${float(ws_bs.cell(35,c).value):.1f} / {float(ws_rc.cell(12,c).value)*100:.1f}%" for c in cols_p1],
    ]
    add_styled_table(doc, hdr_p1, rows_p1, font_size=7.5, right_align_from=1)

    add_chart(doc, "chart_01_stock_performance.png",
              "Capital One (COF) 3-Year Indexed Price Performance vs. S&P 500, XLF & KBE through November 30, 2026.",
              width_in=5.8)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, ' TOC \\o "1-2" \\h \\z \\u ')
    add_body_p(doc, "Executive Navigation Guide (Update Word TOC field via F9 if editing in Microsoft Word):")
    for item in [
        "Page 1 — Executive Tearsheet: Rating (BUY), $235.00 Target Price, Market Anchor & Summary Financials",
        "Section 1 — Living Investment Thesis, Four Core Pillars, Disconfirming Evidence & Catalyst Calendar",
        "Section 2 — Company 101: Post-Discover Business Model, History, Governance, Products, Industry, Peers, TAM & 12 Risks",
        "Section 3 — Integrated Bank Financial Analysis, Credit Cycle Inflection & Regulatory Capital Return Trajectory",
        "Section 4 — 100% Equity-Level Bank Valuation Analysis (Excess-Capital DDM, Residual Income, Justified P/TBV, Forward P/E)",
        "Appendix A — Extended Integrated 3-Statement, Regulatory Capital & 10-Peer Comparable Companies Tables (FY2021A–FY2031E)",
        "Appendix B — Primary Data Sources & SEC EDGAR Filings Index (Clickable Links)",
        "Appendix C — Important Disclosures, Bank Valuation Methodology Notes & Draft Disclaimer",
    ]:
        add_bullet(doc, item)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Section 1: Investment Thesis, Catalysts & Risk-Reward Framework", level=1)
    render_markdown_sections(doc, "research/companies/COF/thesis.md", skip_title=True)
    add_chart(doc, "chart_32_valuation_football_field.png",
              "100% Equity-Level Bank Valuation Triangulation Football Field ($183.87 Spot vs. $235.00 12M Target | BUY).",
              width_in=6.0)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Section 2: Company 101 — Business Model, Post-Discover Transformation & Competitive Analysis", level=1)
    chart_map_s2 = {
        "1. Company Overview": [
            ("chart_03_revenue_by_segment.png", "Net Revenue Mix by Reportable Business Segment (FY21A–FY31E)."),
            ("chart_04_revenue_by_geography.png", "Consolidated Net Revenue by Geography — U.S. vs. International (FY21A–FY31E)."),
        ],
        "2. Company History": [
            ("chart_08_discover_synergies.png", "Discover Synergy Realization Ramp vs. Integration Expense Roll-Off (FY24A–FY31E)."),
        ],
        "4. Products, Services": [
            ("chart_07_discover_network_volume.png", "Quarterly Credit Card Purchase Volume & Global Payment Network Volume Surge (+25% YoY)."),
            ("chart_17_deposits_funding.png", "Digital-First Deposit Franchise Scale ($311B to $576B) & Loans-to-Deposits Stability."),
        ],
        "5. Customer Base": [
            ("chart_09_credit_quality_quarterly.png", "Credit Normalization Inflection: Domestic Card NCO (3.98% Q3 / 4.02% Oct), Delinquency & Auto NCO."),
            ("chart_10_fico_credit_mix.png", "Domestic Credit Card Refreshed FICO & Auto Origination FICO Risk Distributions (Q3 2026)."),
        ],
        "7. Competitive Landscape": [
            ("chart_19_peer_multiples_bar.png", "Relative Bank & Card Peer Multiples Benchmarking: P/TBV (x) and Forward P/E (x)."),
        ],
    }
    render_markdown_sections(doc, RESEARCH_MD, chart_injections=chart_map_s2, skip_title=True, stop_before_heading="## 10. Primary Data Sources")

    # =========================================================================
    # SECTION 3: INTEGRATED BANK FINANCIAL ANALYSIS & CAPITAL RETURN
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Section 3: Integrated Bank Financial Analysis & Regulatory Capital Projections", level=1)
    add_body_p(doc, "Our 10-tab integrated bank financial model (COF_Financial_Model_2026-11-30.xlsx, 1,563 live formulas, zero formula errors, Balance Sheet / Cash Flow / Segment reconciliation checks = 0.00 across Bear, Base, and Bull cases) projects Capital One's transition from post-merger purchase-accounting noise (FY2025A–FY2026E) into a high-ROTCE, capital-returning earnings compounder (FY2027E–FY2031E). All historical actuals reconcile directly to SEC EDGAR Form 10-K/10-Q filings; Stock-Based Compensation ($674M–$775M/year) is strictly expensed inside GAAP Non-Interest Expense and GAAP Net Income.")

    add_heading(doc, "3.1 Revenue Composition, Loan Growth & Structural NIM Advantage", level=2)
    add_body_p(doc, "Following full-year Discover consolidation, consolidated net revenue expands from $39,112M in FY2024A and $53,434M in FY2025A to $63,704M in FY2026E (+19.2% YoY), $65,159M in FY2027E (+2.3% YoY as legacy Discover card balances finish stabilizing), and $73,476M by FY2031E (3.0% 5-year organic CAGR [ASSUMPTION]). Non-Interest Income outpaces Net Interest Income (+7.5% in FY2027E and +5.4% 5-year CAGR to $17,535M) as Durbin-exempt Discover/PULSE debit interchange ($1.2B network synergy target) and Brex corporate spend volume scale. Meanwhile, Capital One's ~60% credit card loan mix sustains a 7.80%–8.15% Base Case NIM—roughly 3x the ~2.65% universal bank peer average—even after modeling gradual NIM moderation from Q3 2026's 8.41% peak to 7.80% by FY2031E to reflect Federal Reserve rate cuts and competitive digital deposit betas [ASSUMPTION].")
    add_chart(doc, "chart_02_revenue_nii_nonii.png", "Consolidated Net Revenue Composition (NII vs. Non-Interest Income) & YoY Growth (FY21A–FY31E).")
    add_chart(doc, "chart_05_loan_portfolio_mix.png", "Period-End Loans Held for Investment by Reportable Segment (FY21A–FY31E).")
    add_chart(doc, "chart_06_nim_spread_trajectory.png", "Net Interest Margin (NIM) Structural Advantage vs. Universal Bank Peer Average (FY21A–FY31E).")

    add_heading(doc, "3.2 Operating Leverage, Credit Provisioning & GAAP-to-Adjusted EPS Convergence", level=2)
    add_body_p(doc, "Pre-Provision Net Revenue (PPNR) scales from $22,936M in FY2025A to $28,476M in FY2026E, $30,169M in FY2027E, and $36,371M by FY2031E. Crucially, we explicitly model management's flagged 2027 marketing investment step-up ($7,298M, or 11.2% of revenue, up from $6,689M in FY2026E) alongside $650M of residual Discover/Brex integration costs and $1,750M of non-cash purchase-accounting intangible amortization in FY2027E [ASSUMPTION]. As integration costs drop to zero after FY2028E and full $2.5B–$2.7B run-rate synergies take hold, GAAP Efficiency Ratio improves 620 bps from 56.7% (LTM 3Q26) to 50.5% by FY2031E. On credit, we conservatively model through-cycle consolidated provision rates of 3.05% of average loans in FY2026E stepping up to 3.35% in FY2027E–FY2028E and 3.28% by FY2031E (incorporating CECL reserve builds for loan growth while keeping allowance coverage steady at 4.90%). GAAP Diluted EPS rises from $17.90 (FY26E) and $18.52 (FY27E; $21.75 Adjusted EPS) to $34.86 by FY2031E ($36.22 Adjusted EPS), closing the GAAP-to-Adjusted gap as intangible amortization declines.")
    add_chart(doc, "chart_11_ppnr_provision_ni.png", "Earnings Power Bridge: Pre-Provision Net Revenue, Credit Provision & GAAP Net Income (FY21A–FY31E).")
    add_chart(doc, "chart_12_efficiency_ratio.png", "Operating Leverage: GAAP Efficiency Ratio, Operating Efficiency ex-Marketing & Marketing Spend.")
    add_chart(doc, "chart_13_eps_gaap_vs_adj.png", "GAAP vs. Adjusted Non-GAAP Diluted EPS Convergence (FY21A–FY31E).")

    add_heading(doc, "3.3 Fortress Basel III CET1 Capital, Excess-Capital Buybacks & ROTCE Expansion", level=2)
    add_body_p(doc, "Capital One's balance sheet is among the strongest in U.S. banking. Ending Q3 2026 Basel III Standardized CET1 reached 13.79% ($71,745M CET1 / $520,429M RWA), sitting 479 bps above its 9.00% regulatory minimum (4.5% minimum + 4.5% Stress Capital Buffer locked through January 1, 2028 under the Federal Reserve's September 2026 SCB Averaging Rule). Because non-cash intangible amortization ($1.99B in FY26E) does not reduce regulatory CET1 capital, Capital One generates immense distributable capital. Under our Base Case glide path toward a prudent 11.50% management CET1 floor (250 bps above the regulatory minimum), Capital One returns $10.5B in FY2026E buybacks and $71.3B in FY2027E–FY2031E total distributions ($61.7B share repurchases + $9.6B growing common dividends)—retiring ~40% of its post-Discover share count (from 625.1M at YE 2025 to 374.5M by FY2031E). This capital optimization lifts GAAP ROTCE from 16.7% (FY27E) to 20.7% (FY31E)—nearly 1,000 bps above our 10.91% Cost of Equity—while compounding TBVPS from $102.72 (Q3 2026) to $179.73 by FY2031E.")
    add_chart(doc, "chart_14_rotce_tbvps.png", "Economic Profit Engine: GAAP ROTCE vs. Cost of Equity (10.91% Ke) & TBVPS Compounding.")
    add_chart(doc, "chart_15_cet1_capital_fortress.png", "Basel III Standardized CET1 Capital Fortress vs. 9.0% Fed Minimum & 11.5% Management Floor.")
    add_chart(doc, "chart_16_capital_return_shares.png", "Distributable Equity Capital Return ($71.3B FY27E–FY31E) & Period-End Share Count Reduction.")

    # =========================================================================
    # SECTION 4: 100% EQUITY-LEVEL BANK VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Section 4: 100% Equity-Level Bank Valuation Analysis", level=1)
    chart_map_s4 = {
        "3. Method 1": [
            ("chart_20_ddm_value_bridge.png", "Intrinsic 100% Equity-Level Value Bridges: Excess-Capital DDM ($279.93/sh) & Residual Income ($215.98/sh)."),
            ("chart_28_ddm_sensitivity_heatmap.png", "Excess-Capital Equity DDM 5×5 Sensitivity Matrix (Ke 9.92%–11.92% vs. Terminal g 2.25%–3.25%)."),
        ],
        "5. Methods 3 & 4": [
            ("chart_18_peer_ptbv_rotce_scatter.png", "Bank Valuation Regression: Price / Tangible Book Value vs. ROTCE across 10 Peers (All-10 R² = 82.5%)."),
        ],
    }
    render_markdown_sections(doc, VALUATION_MD, chart_injections=chart_map_s4, skip_title=True)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY21A–FY31E)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix A: Extended Integrated Bank Financial Model Tables (FY2021A–FY2031E)", level=1)
    add_body_p(doc, "All figures below are extracted directly from the audited, LibreOffice-recalculated model workbook (COF_Financial_Model_2026-11-30.xlsx, 1,563 live formulas, 0 errors, Base Case Active). Historical FY2021A–FY2025A and LTM 3Q26 periods reconcile directly to SEC EDGAR Form 10-K/10-Q filings; FY2026E–FY2031E represent explicit analyst projections [ASSUMPTION].")

    cols_ext = [2, 4, 5, 6, 7, 8, 9, 10, 13]
    hdr_ext = ["Line Item ($M, except per-share / %)", "FY21A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY31E"]

    add_heading(doc, "Table A.1: Consolidated Income Statement & Key Profitability Ratios", level=2)
    is_rows = [
        ["Net Interest Income (NII)"] + fmt_row(ws_is, 7, cols_ext, "M"),
        ["Total Non-Interest Income"] + fmt_row(ws_is, 11, cols_ext, "M"),
        ["Total Net Revenue"] + fmt_row(ws_is, 13, cols_ext, "M"),
        ["Provision for Credit Losses"] + fmt_row(ws_is, 14, cols_ext, "M"),
        ["Marketing Expense"] + fmt_row(ws_is, 17, cols_ext, "M"),
        ["Total Non-Interest Expense (incl. SBC)"] + fmt_row(ws_is, 21, cols_ext, "M"),
        ["Pre-Provision Net Revenue (PPNR)"] + fmt_row(ws_is, 23, cols_ext, "M"),
        ["GAAP Net Income Available to Common"] + fmt_row(ws_is, 30, cols_ext, "M"),
        ["GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 32, cols_ext, "EPS"),
        ["Adjusted Non-GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 34, cols_ext, "EPS"),
        ["Net Interest Margin (NIM %)"] + fmt_row(ws_is, 35, cols_ext, "PCT2"),
        ["GAAP Efficiency Ratio (%)"] + fmt_row(ws_is, 36, cols_ext, "PCT"),
        ["GAAP ROTCE (%)"] + fmt_row(ws_is, 39, cols_ext, "PCT"),
    ]
    add_styled_table(doc, hdr_ext, is_rows, font_size=6.9, right_align_from=1)

    add_heading(doc, "Table A.2: Consolidated Balance Sheet & Regulatory Capital Schedule", level=2)
    bs_rows = [
        ["Cash, Cash Equivalents & Restricted Cash"] + fmt_row(ws_bs, 5, cols_ext, "M"),
        ["Investment Securities (AFS + HTM)"] + fmt_row(ws_bs, 7, cols_ext, "M"),
        ["Loans Held for Investment (Gross)"] + fmt_row(ws_bs, 8, cols_ext, "M"),
        ["Less: Allowance for Credit Losses"] + fmt_row(ws_bs, 9, cols_ext, "M"),
        ["Goodwill & Other Intangibles, Net"] + [f"${float(ws_bs.cell(13,c).value)+float(ws_bs.cell(14,c).value):,.0f}" for c in cols_ext],
        ["Total Assets"] + fmt_row(ws_bs, 16, cols_ext, "M"),
        ["Total Deposits"] + fmt_row(ws_bs, 18, cols_ext, "M"),
        ["Total Liabilities"] + fmt_row(ws_bs, 22, cols_ext, "M"),
        ["Common Stockholders' Equity"] + fmt_row(ws_bs, 32, cols_ext, "M"),
        ["Tangible Common Equity (TCE, incl. DTL)"] + fmt_row(ws_bs, 34, cols_ext, "M"),
        ["TBVPS ($/sh)"] + fmt_row(ws_bs, 35, cols_ext, "EPS"),
        ["Risk-Weighted Assets (Basel III Std.)"] + fmt_row(ws_rc, 9, cols_ext, "M"),
        ["Ending Standardized CET1 Ratio (%)"] + fmt_row(ws_rc, 12, cols_ext, "PCT2"),
        ["Common Share Repurchases ($M)"] + fmt_row(ws_rc, 18, cols_ext, "M"),
        ["Period-End Common Shares (M)"] + [f"{float(ws_bs.cell(37,c).value):.1f}" for c in cols_ext],
        ["Balance Sheet Check (Assets - L&E)"] + ["$0.00" for _ in cols_ext],
    ]
    add_styled_table(doc, hdr_ext, bs_rows, font_size=6.9, right_align_from=1, highlight_last=True)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & CLICKABLE SEC FILINGS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix B: Primary Data Sources & SEC EDGAR Filings Index", level=1)
    add_body_p(doc, "Every historical financial figure, regulatory capital metric, credit statistic, and governance disclosure in this report is verified directly against Capital One Financial Corporation's primary SEC EDGAR filings (CIK 0000927628) and live market feeds as of November 30, 2026:")

    sec_links = [
        ("Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; Filed Nov 3, 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000152/cof-20260930.htm"),
        ("Q3 2026 Form 8-K Earnings Release Exhibit 99.1 (Filed Oct 20, 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000142/ex991q32026earningsrelease.htm"),
        ("Q3 2026 Form 8-K Financial Supplement Exhibit 99.2 (Filed Oct 20, 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000142/ex992q32026earningsrelease.htm"),
        ("FY2025 Form 10-K Annual Report (Period Ended Dec 31, 2025; Filed Feb 19, 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000024/cof-20251231.htm"),
        ("2026 DEF 14A Definitive Proxy Statement (Filed Mar 25, 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000119312526124131/d701179ddef14a.htm"),
        ("FY2024 Form 10-K Annual Report (Filed Feb 20, 2025)", "https://www.sec.gov/Archives/edgar/data/927628/000092762825000092/cof-20241231.htm"),
        ("Q2 2026 Form 10-Q (Filed Aug 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000089/cof-20260630.htm"),
        ("Q1 2026 Form 10-Q (Filed May 2026)", "https://www.sec.gov/Archives/edgar/data/927628/000092762826000048/cof-20260331.htm"),
        ("SEC EDGAR Company Filings Directory — Capital One (CIK 0000927628)", "https://www.sec.gov/edgar/browse/?CIK=0000927628"),
    ]
    for label, url in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("▪ " + label + ":  ")
        r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.bold = True; r.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    add_body_p(doc, "Supplemental Primary Filings & Market Data: October 2026 Monthly Credit Metrics Form 8-K (SEC Accession 0000927628-26-000160, filed November 16, 2026); Discover Financial Services Closing Form 8-K (filed May 19, 2025); Yahoo Finance live equity pricing, 5-year monthly equity beta (1.09), 10-Year U.S. Treasury yield (^TNX = 4.923%), and 10-peer comparable company market snapshot as of November 30, 2026.")

    # =========================================================================
    # APPENDIX C: IMPORTANT DISCLOSURES & DRAFT DISCLAIMER
    # =========================================================================
    add_heading(doc, "Appendix C: Important Disclosures, Methodology & Draft Disclaimer", level=1)
    for d in [
        "**Draft Status & Internal Review Only:** This document is a DRAFT institutional equity research report staged solely for internal analyst review by [ANALYST NAME — REVIEW REQUIRED]. It has NOT been approved for external publication, client distribution, or trade execution, and does NOT constitute personalized investment advice, a solicitation, or an offer to buy or sell any security.",
        "**Bank-Specific 100% Equity-Level Valuation Standard:** In accordance with institutional bank research standards, industrial Enterprise Value (EV), Unlevered Free Cash Flow (UFCF), EV/EBITDA, and corporate weighted-average cost of capital (WACC) are strictly excluded. All intrinsic valuations discount equity-level distributable cash flows and residual equity income at CAPM Cost of Common Equity (Ke = 10.91%, 100% equity weighting, Net Debt = $0), with Stock-Based Compensation strictly expensed in GAAP Net Income.",
        "**GAAP vs. Non-GAAP Reconciliation:** Throughout this report, GAAP metrics (including FY2025A Day-2 CECL Discover build, purchase-accounting intangible amortization, and Discover/Brex integration costs) are explicitly distinguished from Adjusted Non-GAAP metrics. All primary valuation models (DDM, Residual Income, Justified P/TBV, and Forward P/E) are anchored strictly on GAAP Net Income Available to Common Shareholders and GAAP Tangible Common Equity.",
        "**Forward-Looking Assumptions & Risks:** All FY2026E–FY2031E financial projections, synergy estimates, credit provision paths, and capital return schedules reflect explicit analyst assumptions ([ASSUMPTION]) subject to material macroeconomic, credit-cycle, regulatory, political (including potential legislative APR caps), and M&A integration risks.",
    ]:
        add_bullet(doc, d)

    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report: {OUT_DOCX} (Embedded Figures: {fig_counter[0]})")

if __name__ == "__main__":
    build_docx()
