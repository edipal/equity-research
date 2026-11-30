#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional Initiation Report Assembler (.docx)
Canadian Pacific Kansas City Limited (NYSE: CP / TSX: CP.TO) — As of November 28, 2026
Reads live cached values from CP_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim (converted cleanly to Word styles with zero raw markdown),
embeds all 20 300-DPI PNG charts (<= 6.0" width), and includes mandatory Disclosures appendix.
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

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/CP")
MODEL_PATH = ROOT / "models/CP_Financial_Model_2026-11-28.xlsx"
RES_MD = ROOT / "reports/CP_Research_Document_2026-11-28.md"
VAL_MD = ROOT / "reports/CP_Valuation_Analysis_2026-11-28.md"
CHART_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/CP_Initiation_Report_2026-11-28.docx"

# Institutional Colors
C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_STEEL = RGBColor(0x2E, 0x75, 0xB6)
C_DARK = RGBColor(0x1A, 0x1A, 0x1A)
C_GREY = RGBColor(0x59, 0x59, 0x59)
C_RED = RGBColor(0xC0, 0x00, 0x00)
C_AMBER = RGBColor(0xB4, 0x53, 0x09)
HEX_NAVY = "1F4E79"
HEX_LTBLUE = "D9E1F2"
HEX_MEDBLUE = "BDD7EE"
HEX_GREY = "F2F2F2"
HEX_BANNER = "FFF2CC"


# ---------------------------------------------------------------------------
# Low-level XML / python-docx Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str):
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


def add_field(run, field_instruction: str):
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


def add_formatted_runs(p, text: str, base_size=9.5, base_color=C_DARK):
    """Convert inline **bold**, *italic*, `code`, and [text](url) cleanly into native Word runs (zero raw markdown)."""
    # Strip markdown backticks first
    text = text.replace("`", "")
    # Handle links [label](url) or **bold** or *italic*
    token_re = re.compile(r'(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(p, lbl, url)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_heading_bar(doc, text: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(text, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(13)
            run.font.bold = True
            run.font.color.rgb = C_NAVY
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
        return p
    else:
        p = doc.add_heading(text, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(11)
            run.font.bold = True
            run.font.color.rgb = C_STEEL
        return p


def add_body_p(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, symbol="■ ", size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.color.rgb = C_NAVY
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     bold_rows=None, highlight_rows=None, font_size=8.0, right_from=1, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bd = i in bold_rows or is_hl
        bg = HEX_MEDBLUE if is_hl else (HEX_GREY if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_from else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bd
            r.font.color.rgb = C_NAVY if is_hl else C_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = C_GREY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


fig_counter = [0]
def add_chart(doc, fname: str, title: str, source: str, width_in: float = 5.95):
    fig_counter[0] += 1
    fnum = fig_counter[0]
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(f"Figure {fnum} — {title}")
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(CHART_DIR / fname), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.italic = True
    rs.font.color.rgb = C_GREY


def render_md_section(doc, md_text: str):
    """Parse clean markdown prose, ### subheadings, bullet points, and markdown tables into native Word styles."""
    lines = md_text.strip().splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_heading_bar(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "").replace("*", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = []
                for idx_r, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if any(c.startswith("**") for c in cells):
                        b_rows.append(idx_r)
                    body.append([c.replace("**", "").replace("*", "").replace("`", "") for c in cells])
                add_styled_table(doc, headers, body, bold_rows=b_rows, font_size=7.4, right_from=2)
            continue
        if line.startswith("- ") or re.match(r'^\d+\.\s+', line):
            clean = re.sub(r'^(- |\d+\.\s+)', '', line)
            add_bullet_p(doc, clean, symbol="• ", size=9.3)
            i += 1
            continue
        # Regular paragraph (skip pure italic table footnotes already rendered or keep nicely)
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = C_GREY
        else:
            add_body_p(doc, line, size=9.4)
        i += 1


# ---------------------------------------------------------------------------
# Main Assembly Pipeline
# ---------------------------------------------------------------------------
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

    # Extract key cached metrics
    cur_cad = float(wb["Scenarios"]["D17"].value)      # 133.89
    cur_usd = float(wb["Scenarios"]["D18"].value)      # 93.94
    fx_rate = float(wb["Scenarios"]["D16"].value)      # 1.4248
    tgt_cad = float(ws_val["D16"].value)               # 123.00
    tgt_usd = float(ws_val["G16"].value)               # 86.00
    ret_cad = float(ws_val["D17"].value) * 100         # -8.1%
    totret_cad = float(ws_val["D19"].value) * 100      # -7.3%
    ret_usd = float(ws_val["G17"].value) * 100         # -8.5%
    totret_usd = float(ws_val["G19"].value) * 100      # -7.7%
    rating = str(ws_val["D20"].value)                  # HOLD
    mcap_cad = float(ws_wacc["B25"].value) / 1e3       # 116.6B
    mcap_usd = mcap_cad / fx_rate                      # 81.9B
    ev_cad = (float(ws_wacc["B25"].value) + float(ws_bs["F41"].value) + float(ws_bs["F36"].value)
              - float(ws_bs["F7"].value) - float(ws_bs["F12"].value)) / 1e3  # 142.5B
    ev_usd = ev_cad / fx_rate                          # 100.0B
    wacc_pct = float(ws_wacc["E28"].value) * 100       # 7.96%
    tg_pct = float(ws_dcf["C7"].value) * 100           # 3.00%
    exit_m = float(ws_dcf["C8"].value)                 # 15.0x
    dcf_perp_cad = float(ws_dcf["C42"].value)          # 106.59
    dcf_perp_usd = float(ws_dcf["C43"].value)          # 74.81
    dcf_exit_cad = float(ws_dcf["D42"].value)          # 134.47
    dcf_exit_usd = float(ws_dcf["D43"].value)          # 94.38

    # Parse Task 1 markdown into numbered sections
    res_raw = RES_MD.read_text(encoding="utf-8")
    sec_splits = re.split(r'\n## (\d+\.\s+[^\n]+)\n', res_raw)
    t1_sections = {}
    for k in range(1, len(sec_splits), 2):
        hdr = sec_splits[k].strip()
        num = int(hdr.split(".")[0])
        t1_sections[num] = (hdr, sec_splits[k + 1])

    doc = Document()
    # Margins: 0.70" L/R (gives 7.1" usable width, so 6.0" charts sit with generous breathing room!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.62)
        sec.bottom_margin = Inches(0.62)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | Canadian Pacific Kansas City Limited (NYSE: CP / TSX: CP.TO) | November 28, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = C_GREY

        # Running Footer (Draft Banner + Page X of Y)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = C_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = C_GREY
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = C_GREY
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = C_GREY
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, HEX_BANNER)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.bold = True; br.font.color.rgb = C_RED

    # Main Navy Header Banner
    h_tbl = doc.add_table(rows=1, cols=2)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = h_tbl.rows[0].cells[0], h_tbl.rows[0].cells[1]
    set_cell_shading(c_l, HEX_NAVY); set_cell_shading(c_r, HEX_NAVY)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_r, top=80, bottom=80, left=60, right=100)
    c_l.width = Inches(4.7); c_r.width = Inches(2.4)
    pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.font.name = "Calibri"; rl1.font.size = Pt(10); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Canadian Pacific Kansas City Limited"); rl2.font.name = "Calibri"; rl2.font.size = Pt(15); rl2.font.bold = True; rl2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    pl2 = c_l.add_paragraph(); pl2.paragraph_format.space_after = Pt(0)
    rl3 = pl2.add_run("NYSE: CP  |  TSX: CP.TO  |  Industrials — Class I Freight Railroads"); rl3.font.name = "Calibri"; rl3.font.size = Pt(8.8); rl3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 28, 2026\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(9.5); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr2 = pr.add_run(f"Rating: {rating}\n12M Target: C${tgt_cad:.0f} / US${tgt_usd:.0f}"); rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.bold = True; rr2.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_after = Pt(3)

    # Page 1 Split Grid: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    lc, rc_cell = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    lc.width = Inches(2.65); rc_cell.width = Inches(4.45)
    set_cell_shading(lc, HEX_GREY)
    set_cell_margins(lc, top=45, bottom=45, left=70, right=55)
    set_cell_margins(rc_cell, top=15, bottom=15, left=45, right=15)

    kv_lines = [
        ("Rating:", f"{rating} (Standardized)"),
        ("TSX Price (Nov 27):", f"C${cur_cad:.2f}"),
        ("NYSE Price (Nov 27):", f"US${cur_usd:.2f}"),
        ("12M Target (TSX):", f"C${tgt_cad:.0f} ({ret_cad:+.1f}%)"),
        ("12M Target (NYSE):", f"US${tgt_usd:.0f} ({ret_usd:+.1f}%)"),
        ("Expected Total Ret.:", f"{totret_cad:+.1f}% CAD / {totret_usd:+.1f}% USD"),
        ("USD/CAD Spot FX:", f"{fx_rate:.4f} (Nov 28, 2026)"),
        ("52-Wk Range (NYSE):", "$70.01 – $96.90"),
        ("52-Wk Range (TSX):", "C$97.00 – C$136.04"),
        ("Market Cap (Diluted):", f"C${mcap_cad:.1f}B / US${mcap_usd:.1f}B"),
        ("Enterprise Value:", f"C${ev_cad:.1f}B / US${ev_usd:.1f}B"),
        ("Dividend Yield:", "0.80% (C$1.072/sh)"),
        ("S&P Credit Rating:", "A- (Upgraded Nov 24, 2026)"),
    ]
    p_box = lc.paragraphs[0]; p_box.paragraph_format.space_after = Pt(1)
    p_box.paragraph_format.line_spacing = 1.04
    for k, v in kv_lines:
        rk = p_box.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(7.6); rk.font.bold = True; rk.font.color.rgb = C_NAVY
        rv = p_box.add_run(f"{v}\n"); rv.font.name = "Calibri"; rv.font.size = Pt(7.6); rv.font.bold = (k == "Rating:"); rv.font.color.rgb = C_AMBER if k == "Rating:" else C_DARK

    p_an = lc.add_paragraph(); p_an.paragraph_format.space_before = Pt(2); p_an.paragraph_format.space_after = Pt(0)
    ra1 = p_an.add_run("Prepared for Review By:\n"); ra1.font.name = "Calibri"; ra1.font.size = Pt(7.2); ra1.font.bold = True; ra1.font.color.rgb = C_NAVY
    ra2 = p_an.add_run("[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY"); ra2.font.name = "Calibri"; ra2.font.size = Pt(7.2); ra2.font.color.rgb = C_GREY

    # Figure 1 inside right cell (3.95" width fits comfortably inside 4.45" cell with zero clipping)
    fig_counter[0] = 1
    pr_cap = rc_cell.paragraphs[0]; pr_cap.paragraph_format.space_after = Pt(1)
    rc1 = pr_cap.add_run("Figure 1 — CPKC (NYSE: CP) 24-Month Indexed Stock Performance"); rc1.font.name = "Calibri"; rc1.font.size = Pt(8.0); rc1.font.bold = True; rc1.font.color.rgb = C_NAVY
    pr_img = rc_cell.add_paragraph(); pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    pr_src = rc_cell.add_paragraph(); pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Source: Yahoo Finance daily closes through November 27, 2026."); rs1.font.name = "Calibri"; rs1.font.size = Pt(6.8); rs1.italic = True; rs1.font.color.rgb = C_GREY

    # Page 1 Headline Bar
    p_bar = doc.add_paragraph(); p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(2.5)
    rb = p_bar.add_run("INITIATING COVERAGE — HOLD | UNRIVALED TRI-NATIONAL RAIL MOAT FULLY PRICED NEAR 52-WEEK HIGHS")
    rb.font.name = "Calibri"; rb.font.size = Pt(9.6); rb.font.bold = True; rb.font.color.rgb = C_NAVY

    # Page 1 4 Quantified Bullets
    p1_bullets = [
        "**Wide-Moat Tri-National Franchise Compounding Ahead of Peers.** We initiate coverage on Canadian Pacific Kansas City (NYSE: CP / TSX: CP.TO) with a **HOLD** rating and a **12-month target price of C$123.00 / US$86.00** (-7.3% CAD / -7.7% USD total return vs. Nov 27, 2026 closes of C$133.89 / US$93.94). As North America's sole single-line railway spanning Canada, the U.S., and Mexico (~20,000 route miles), CPKC has already unlocked >C$1.2B in merger synergies, scaled its Canada–Mexico land bridge to a >C$600M run rate, and identified another ~C$500M commercial pipeline alongside a new five-year Elk Valley Resources coal contract taking effect January 1, 2027.",
        "**Strong Q3 2026 Operational Execution Masks Temporary Fuel Headwind.** Q3 2026 revenue surged 15.2% YoY to C$4,219M on 6% RTM growth, while train speed (+8% to 20.5 mph), terminal dwell (-7% to 9.4 hrs), fuel efficiency (-3%), and FRA train accidents (-60%) hit post-merger highs. Although a 53% YoY diesel price spike created a 170–190 bps OR drag (GAAP OR 64.8%, Core Adj. OR 61.9%), Core Adjusted Diluted EPS still rose 16.4% YoY to C$1.28. We model 5.5% FY26E–FY31E revenue CAGR `[ASSUMPTION]`, GAAP OR improving from 63.4% to 56.5%, and Core Adjusted EPS compounding 11.4% annually to C$8.65 by FY31E.",
        "**CapEx Normalization Drives FCF Inflection & S&P A- Credit Upgrade.** Following C$3.14B peak integration CapEx in FY2025, capital intensity is stepping down to C$2.65B–C$2.87B/year, propelling Levered FCF from C$2.17B (FY25A) to C$3.38B (FY26E) and C$6.08B by FY31E `[ASSUMPTION]`. S&P Global Ratings upgraded CPKC to **A-** on November 24, 2026, validating balance sheet resilience even after C$7.33B in FY25–9M26 NCIB share buybacks.",
        "**Valuation & Entry Discipline Keep Us at HOLD.** At 18.0x LTM GAAP EV/EBITDA and 23.4x FY27E Core Adjusted P/E—a ~2.6x EV/EBITDA premium to pure Class I peers (15.4x median)—the market already prices in most 2027–2028 upside. Our blended C$123 / US$86 target weights Perpetuity DCF (35%; C$106.59 @ 7.96% WACC, 3.0% g), Exit Multiple DCF (25%; C$134.47 @ 15.0x), NTM EV/EBITDA Comps (20%; C$133.42), and NTM P/E Comps (20%; C$127.79). Key watch items: 2026 USMCA tariff review and the STB's 2027 ruling on the proposed US$85B UP–NS merger; we would become constructive buyers near **US$75–$80 (C$107–C$114)**."
    ]
    for b in p1_bullets:
        pb = add_bullet_p(doc, b, symbol="■ ", size=7.85)
        pb.paragraph_format.space_after = Pt(2.0)
        pb.paragraph_format.line_spacing = 1.05

    # Page 1 Financial Summary Table (FY24A–FY28E directly from Excel)
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdr = ["Financial Summary (CAD M, ex-EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenues (CAD M)"] + [f"{ws_is.cell(8, c).value:,.0f}" for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [f"{ws_is.cell(9, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP Operating Ratio (OR %)"] + [f"{ws_is.cell(19, c).value*100:.1f}%" for c in p1_cols],
        ["Core Adjusted OR (Non-GAAP %)"] + [f"{ws_is.cell(41, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA (CAD M)"] + [f"{ws_is.cell(21, c).value:,.0f}" for c in p1_cols],
        ["GAAP Diluted EPS (CAD)"] + [f"C${ws_is.cell(36, c).value:.2f}" for c in p1_cols],
        ["Core Adjusted Diluted EPS (CAD)"] + [f"C${ws_is.cell(43, c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow (CAD M)"] + [f"{ws_cf.cell(22, c).value:,.0f}" for c in p1_cols],
        ["P / Core Adjusted EPS (x)"] + [f"{cur_cad / ws_is.cell(43, c).value:.1f}x" for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [f"{(ev_cad * 1e3) / ws_is.cell(21, c).value:.1f}x" for c in p1_cols],
    ]
    t1 = add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.4, 0.94, 0.94, 0.94, 0.94, 0.94],
                          bold_rows=[0, 3, 6, 7], font_size=7.2, right_from=1,
                          source_note="CPKC FY2025 10-K (filed Feb 26, 2026), Q3 2026 10-Q (filed Oct 29, 2026), internal draft model [ASSUMPTION]. 'A' = actual; 'E' = estimate.")
    for row in t1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Table of Contents page numbers populate automatically upon rendering in LibreOffice / Microsoft Word.", size=8.3)

    # Concise executive roadmap table on Page 2 so Page 2 looks sharp even before TOC field expansion
    toc_rows = [
        ["Section 1", "Investment Thesis & Key Investment Risks", "4 Thesis Pillars, Disconfirming Evidence & 12 Categorized Risks"],
        ["Section 2", "Company Overview & History (Company 101)", "Business Model, Tri-National Network, 1881–2026 Milestones"],
        ["Section 3", "Management Team & Corporate Governance", "4 Executive Bios (Creel, Velani, Redd, Brooks), Board & Alignment"],
        ["Section 4", "Products, Freight Lines & Go-to-Market", "9 Commodity Verticals, Pricing, Unit Economics & Industrial Dev."],
        ["Section 5", "Industry Overview, Competitive Landscape & TAM", "Class I Oligopoly, UP–NS Merger Battle, 7 Peers & Market Sizing"],
        ["Section 6", "Financial Analysis, Projections & Scenarios", "FY23A–FY31E Model, Operating Leverage, FCF, Bear/Base/Bull"],
        ["Section 7", "Valuation Analysis & 12-Month Target Price", "Gross-Debt CAD WACC, Dual DCF, 5×5 Sensitivities, Comps, Football Field"],
        ["Appendix A", "Extended Financial Model Tables", "Audited & Projected IS, CF, BS & Revenue Disaggregation"],
        ["Appendix B", "Data Sources & References", "Primary SEC EDGAR Filings, Earnings Releases & Market Data Links"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory Draft Notice, Non-Advice Disclaimer & Analyst Sign-Off"],
    ]
    add_styled_table(doc, ["Section", "Report Chapter", "Key Coverage"], toc_rows,
                     col_widths=[1.0, 2.7, 3.4], bold_rows=[], font_size=8.3, right_from=3)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_body_p(doc, (
        "Canadian Pacific Kansas City Limited (CPKC) represents a rare generational infrastructure compounder: the sole Class I freight railroad "
        "operating a single-line network across Canada, the United States, and Mexico. Yet institutional equity research requires separating "
        "business quality from stock valuation. While CPKC scores at the top of North American industrials on moat durability (5.0/5) and multi-year "
        "commercial visibility (4.0/5), its current market price of **C$133.89 on the TSX (US$93.94 on the NYSE)**—trading at **18.0x LTM GAAP EV/EBITDA** "
        "and **23.4x FY27E Core Adjusted P/E**—already embeds substantial execution credit. We initiate at **HOLD** with a **C$123.00 / US$86.00** 12-month target."
    ))

    add_heading_bar(doc, "Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Unreplicable Tri-National Monopoly Network & Synergy Flywheel:** CPKC's ~20,000-mile network eliminates multi-carrier interchanges across Canada, the U.S. Midwest/Gulf Coast, and Mexico's industrial heartland. Since the April 14, 2023 KCS Control Date, CPKC has realized over **C$1.2 billion in cumulative merger-enabled revenue synergies**, expanded its **Canada–Mexico land bridge from C$100M to a >C$600M annualized run rate exiting 2026**, and built an additional **~C$500 million commercial pipeline** across MMX/SMX intermodal, Americold refrigerated lanes, and Gulf Coast–Mexico energy/plastics (Q3 2026 Earnings Call; Nov 17, 2026 Scotiabank Conference).",
        "**Pillar 2 — High-Visibility 2027 Self-Help Volume Catalysts:** Unlike cyclical U.S. peers heavily tethered to industrial production, CPKC enters 2027 with contracted self-help volume wins—led by its **five-year Elk Valley Resources (EVR) metallurgical coal contract** effective January 1, 2027 (reclaiming ~1.5 trains/day previously interchanged with CN at Kamloops, driving +14.0% modeled FY27E coal revenue growth `[ASSUMPTION]`), expanding Gemini Cooperation marine port volumes across Vancouver, Saint John, and Lázaro Cárdenas, and 30% sequential Q3 2026 growth on the CSX-partnered SMX corridor.",
        "**Pillar 3 — PSR Operating Leverage Driving Sub-60% Operating Ratio:** Q3 2026 operations hit post-merger highs across train speed (20.5 mph, +8% YoY), terminal dwell (9.4 hours, -7%), locomotive productivity (+4%), fuel efficiency (-3%), and FRA train accidents (-60%). With CFO Nadeem Velani reiterating **60%–70% incremental margins** on new corridor volumes, we project GAAP Operating Ratio compressing **690 bps from 63.4% (FY26E) to 56.5% (FY31E)** and Core Adjusted OR reaching **54.9%** `[ASSUMPTION]`, driving **11.4% Core Adjusted Diluted EPS CAGR**.",
        "**Pillar 4 — CapEx Step-Down, FCF Inflection & S&P A- Credit Validation:** As post-merger capital spending steps down from C$3.14B (FY25A) to a normalized C$2.65B–C$2.87B range (`13.4%–16.2%` of revenue), Levered Free Cash Flow expands **2.8x from C$2.17B (FY25A) to C$6.08B by FY31E** `[ASSUMPTION]`. S&P Global Ratings recognized this cash durability by upgrading CPKC to **A-** on November 24, 2026, providing ample headroom to pair ~C$2.5B–C$3.3B annual NCIB share buybacks with steady Net Debt/EBITDA deleveraging from `3.22x` (Q3 26A) to `1.54x` by FY31E."
    ]
    for pl_txt in pillars:
        add_bullet_p(doc, pl_txt, symbol="■ ", size=9.3)

    add_chart(doc, "chart_08_psr_operating_kpis.png",
              "CPKC Precision Scheduled Railroading (PSR) Operational Momentum (Q3 2025 vs. Q3 2026)",
              "CPKC Q3 2026 Earnings Release Exhibit 99.1 (October 28, 2026).")

    add_heading_bar(doc, "Disconfirming Evidence & Comprehensive Risk Assessment", level=2)
    # Render Section 9 (Risk Assessment) from Task 1 directly here for balanced front-loaded thesis + risks
    if 9 in t1_sections:
        render_md_section(doc, t1_sections[9][1])

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 2–5: COMPANY 101 (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    add_heading_bar(doc, "2. COMPANY OVERVIEW & CORPORATE HISTORY (COMPANY 101)", level=1)
    if 1 in t1_sections:
        render_md_section(doc, t1_sections[1][1])
    add_chart(doc, "chart_06_company_milestones_timeline.png",
              "CPKC Strategic Evolution & Post-Merger Execution Milestones (1881–2026)",
              "CPKC Form 10-K filings, press releases, and S&P Global Ratings (Nov 24, 2026).")
    if 2 in t1_sections:
        add_heading_bar(doc, "Corporate Heritage, PSR Turnaround & KCS Combination", level=2)
        render_md_section(doc, t1_sections[2][1])

    add_heading_bar(doc, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", level=1)
    if 3 in t1_sections:
        render_md_section(doc, t1_sections[3][1])

    add_heading_bar(doc, "4. PRODUCTS, FREIGHT LINES & GO-TO-MARKET STRATEGY", level=1)
    if 4 in t1_sections:
        render_md_section(doc, t1_sections[4][1])
    add_chart(doc, "chart_05_commodity_mix_ltm.png",
              "CPKC Freight Revenue by Commodity (LTM Q3 2026A) & 9M 2026 YoY Growth",
              "CPKC FY2025 Form 10-K (Note 4) & Q3 2026 Form 10-Q (Note 3, filed Oct 29, 2026).")
    add_chart(doc, "chart_07_rtm_yield_trends.png",
              "CPKC Volume Growth (RTMs) & Core Pricing Yield Trajectory (FY2024A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    if 5 in t1_sections:
        add_heading_bar(doc, "Customers, Commercial Contracts & Industrial Development", level=2)
        render_md_section(doc, t1_sections[5][1])

    add_heading_bar(doc, "5. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)
    if 6 in t1_sections:
        render_md_section(doc, t1_sections[6][1])
    if 7 in t1_sections:
        add_heading_bar(doc, "Competitive Landscape & Wide-Moat Positioning", level=2)
        render_md_section(doc, t1_sections[7][1])
    add_chart(doc, "chart_20_peer_ev_ebitda_comparison.png",
              "North American Rail & Freight Peers: LTM EV/EBITDA Valuation Benchmarking",
              "Yahoo Finance (Nov 27, 2026) & CPKC Draft Model (FX-normalized to USD @ 1.4248).")
    if 8 in t1_sections:
        add_heading_bar(doc, "Total Addressable Market (TAM / SAM / SOM)", level=2)
        render_md_section(doc, t1_sections[8][1])

    doc.add_page_break()

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_heading_bar(doc, "6. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", level=1)
    add_body_p(doc, (
        "All financial statements are modeled in CPKC's native US GAAP reporting currency (**CAD Millions**) to eliminate translation distortion "
        "against audited SEC Form 10-K and Form 10-Q filings. Our forecast spans **FY2026E** (anchored tightly to audited 9M 2026 actuals of "
        "C$12,084M revenue and management's Q4 2026 guidance for sub-60% OR and +6.5% QTD RTMs) through **FY2031E** (our 5-year explicit DCF window "
        "FY2027E–FY2031E). Throughout this report, GAAP metrics (including ~C$360M–C$380M/year of non-cash KCS purchase accounting amortization and "
        "C$44M of 9M 2026 rail consolidation advisory costs) are explicitly separated from management's Non-GAAP Core Adjusted metrics."
    ))

    add_heading_bar(doc, "Revenue Growth Trajectory, Commodity Mix & Tri-National Geography", level=2)
    add_body_p(doc, (
        "We project total revenues expanding from **C$15,078M in FY2025A** to **C$16,341M in FY2026E (+8.4% YoY)** and **C$21,400M by FY2031E** "
        "(**5.5% FY26E–FY31E CAGR**, `[ASSUMPTION]`). Near-term FY2026E growth reflects surging Grain (+16.5%E on record Canadian harvest and U.S.–Mexico "
        "shuttles), Intermodal (+12.0%E on MMX/SMX/Gemini port ramps), and MMCP (+10.0%E), offsetting temporary Coal (-7.5%E) and Forest Products (-1.5%E) "
        "softness. In FY2027E (+6.3% YoY to C$17,376M), Coal rebounds sharply (+14.0%E) as the five-year Elk Valley Resources contract commences January 1, 2027, "
        "while Intermodal (+10.5%E), Automotive (+7.0%E), and ECP (+6.5%E) sustain high-single-digit expansion. Geographically, Mexico's share of total "
        "revenues gradually expands from **18.0% in FY2025A (C$2,711M)** to **20.0% by FY2031E (C$4,280M)** `[ASSUMPTION]` as cross-border nearshoring "
        "and Laredo double-bridge capacity scale."
    ))
    add_chart(doc, "chart_02_revenue_trajectory.png",
              "CPKC Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "CPKC Revenue by Freight Category — Stacked Area (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K (Note 4), Q3 2026 Form 10-Q (Note 3), internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "CPKC Tri-National Revenue by Geography: Canada, U.S. & Mexico (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K (Note 28: Geographic Information), internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "Operating Leverage, Margin Expansion & Cost Structure", level=2)
    add_body_p(doc, (
        "CPKC's PSR operating leverage is the central earnings catalyst in our model. While Q3 2026 diesel prices (US$4.49/gal, +53% YoY) temporarily "
        "lifted FY2026E Fuel expense to `13.6%` of revenue (keeping FY2026E GAAP OR at **63.4%** and Core Adjusted OR at **60.6%**), normalization of "
        "fuel costs alongside 60%–70% incremental volume margins and fixed-cost amortization drives steady operating ratio improvement across FY2027E–FY2031E. "
        "Specifically, we model Compensation & Benefits declining from `17.2%` of revenue in FY26E to `15.3%` in FY31E (incorporating the 3% annual TCRC "
        "wage agreement through YE27 offset by train-length and crew productivity), Purchased Services improving from `14.3%` to `13.1%` as rail-consolidation "
        "advisory and merger integration costs roll off, and D&A moderating from `12.8%` to `11.5%` as CapEx normalizes `[ASSUMPTION]`. Consequently, "
        "GAAP EBITDA margins expand **+560 bps** from **49.4% (C$8,072M) in FY26E** to **55.0% (C$11,770M) in FY31E**."
    ))
    add_chart(doc, "chart_09_operating_ratio_trajectory.png",
              "CPKC GAAP vs. Core Adjusted Operating Ratio Trajectory (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Ex 99.1, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_opex_structure_bridge.png",
              "CPKC Operating Cost Structure Decomposition (% of Revenue, FY2024A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_margin_growth.png",
              "CPKC GAAP EBITDA & Margin Expansion Trajectory (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "Free Cash Flow Inflection, Balance Sheet Deleveraging & Capital Allocation", level=2)
    add_body_p(doc, (
        "Following ~C$8.5 billion in cumulative 2023–2025 capital outlays to complete KCS corridor sidings, IT integration, and the second Laredo international "
        "bridge span, CPKC is entering a multi-year free cash flow harvesting phase. Anchored to management's FY2026E CapEx guidance (~C$2.65B) and steady-state "
        "C$2.6B–C$2.8B framework (Nov 17, 2026 Scotiabank Conference), we project CapEx stepping down from `20.8%` of revenue in FY25A to `16.2%` in FY26E "
        "(C$2,647M) and `13.4%` by FY31E (C$2,868M) `[ASSUMPTION]`. Operating Cash Flow climbs from **C$5,309M (FY25A)** to **C$8,943M (FY31E)**, driving "
        "**Levered Free Cash Flow from C$2,169M (14.4% margin) to C$6,075M (28.4% margin)**—nearly **C$28.5 billion in cumulative FCF across FY26E–FY31E**."
    ))
    add_body_p(doc, (
        "Capital allocation balances three priorities: (1) ~9% annual dividend growth off Q3 2026's C$0.268/quarter base (`C$877M` in FY26E → `C$1,349M` in FY31E), "
        "(2) disciplined debt paydown of C$600M/year from FY27E onward—reducing **Net Debt / GAAP EBITDA from 3.22x (Q3 26A) to 2.29x (FY28E) and 1.54x (FY31E)** "
        "and comfortably safeguarding S&P's newly granted **A-** credit rating (23% FFO/debt downgrade threshold)—and (3) returning 70% of post-dividend FCF via "
        "NCIB share repurchases (`C$2.05B–C$3.31B/year`), shrinking weighted-average diluted shares from **917.1M (FY25A)** to **790.1M (FY31E)**."
    ))
    add_chart(doc, "chart_12_fcf_capex_conversion.png",
              "CPKC Cash Flow Inflection: CFO, CapEx Normalization & Levered FCF (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_and_share_count.png",
              "CPKC GAAP vs. Core Adjusted Diluted EPS & NCIB Share Shrinkage (FY2023A–FY2031E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Ex 99.1, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_15_balance_sheet_deleveraging.png",
              "CPKC Balance Sheet Deleveraging Trajectory (FY2023A–FY2031E; S&P Rated A-)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_16_capital_allocation_mix.png",
              "CPKC Capital Allocation: Reinvestment, Buybacks, Dividends & Deleveraging (FY24A–FY31E)",
              "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "Bear / Base / Bull Scenario Analysis (Single Workbook Case Selector)", level=2)
    add_body_p(doc, (
        "Toggling our single workbook-wide `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`) dynamically updates all five forecast years across "
        "revenue growth, operating ratio, CapEx intensity, buyback allocation, effective tax rate, terminal growth (`g`), and exit EV/EBITDA multiple, "
        "while preserving a `0.00` Balance Sheet check across every period in all three scenarios."
    ))
    scen_tbl = [
        ["Bear Case (Case = 1)", "25%", "3.1%", "C$18,921", "58.5%", "56.7%", "C$6.80", "2.50% / 13.5x", "C$97.29", "$68.29", "-27.3%"],
        ["Base Case (Case = 2)", "50%", "5.5%", "C$21,400", "56.5%", "54.9%", "C$8.65", "3.00% / 15.0x", "C$123.17", "$86.44", "-8.0%"],
        ["Bull Case (Case = 3)", "25%", "7.5%", "C$23,573", "55.0%", "53.6%", "C$10.38", "3.50% / 16.5x", "C$148.91", "$104.51", "+11.2%"],
        ["Prob.-Weighted Value", "100%", "—", "—", "—", "—", "—", "—", "C$123.14", "$86.43", "-8.0%"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "26-31 CAGR", "FY31E Rev", "GAAP OR", "Core OR", "FY31E Adj EPS", "Term g / Mult", "Target CAD", "Target USD", "vs. Curr."],
                     scen_tbl, bold_rows=[1, 3], highlight_rows=[3], font_size=7.2, right_from=1,
                     source_note="CPKC Integrated Financial Model (Scenarios tab toggle Case=1/2/3) [ASSUMPTION]. Current price C$133.89 / US$93.94.")
    add_chart(doc, "chart_14_scenario_comparison.png",
              "CPKC Bear / Base / Bull Scenario Comparison (FY2031E Metrics & Blended Targets)",
              "CPKC Integrated Financial Model (Scenarios tab Case=1, 2, 3) [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 7: VALUATION ANALYSIS
    # =========================================================================
    add_heading_bar(doc, "7. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    add_body_p(doc, (
        "We value CPKC using a balanced **four-method institutional framework** combining **60% Intrinsic DCF** (35% Perpetuity Growth + 25% Exit EV/EBITDA Multiple) "
        "and **40% Relative Trading Comparables** (20% NTM EV/EBITDA + 20% NTM Core Adjusted P/E), yielding a **12-Month Blended Target Price of C$123.00 on the TSX (`CP.TO`) "
        "and US$86.00 on the NYSE (`CP`)** at the verified November 28, 2026 spot rate of `1.4248` CAD/USD. Precedent rail M&A transactions are assigned **0% weight** "
        "because sovereign Canadian ownership statutes (*Investment Canada Act*) and STB rules preclude a third-party takeover of CPKC."
    ))

    add_heading_bar(doc, "Gross-Capitalization CAD WACC & Dual-Method DCF Analysis", level=2)
    add_body_p(doc, (
        "To maintain strict currency consistency with CAD-denominated cash flows, our WACC uses the **3.70% Canada 10-Year Government Bond yield** (Nov 27, 2026), "
        "a **5.00% mature North America ERP**, a **1.05x blended levered beta** (`Ke = 8.95%`), and a **4.65% pre-tax CAD cost of debt** (`3.49%` after-tax at 25.0% tax rate, "
        "reflecting S&P's Nov 24, 2026 **A-** upgrade). Weighted across gross capitalization (`E = C$116,620M [81.86%]`, `D = C$25,846M [18.14%]`, `P = C$0 [0.00%]`), "
        "our **CAD WACC equals 7.96%**. Explicit 5-year UFCFs (`FY27E–FY31E`, retaining SBC as a real expense) total **C$22,635M in present value** on a mid-year convention (`t - 0.5`). "
        "Under the Perpetuity Growth method (`g = 3.00%`, discounted mid-year at `N - 0.5 = 4.5`), Implied EV is **C$118,736M** (`80.9%` TV share of EV—a natural diagnostic feature "
        "of perpetual-life rail infrastructure, which we disclose transparently rather than tuning assumptions) and Implied Share Price is **C$106.59 (US$74.81)**—implying a conservative "
        "`11.5x` FY31E exit EBITDA multiple. Cross-checked via the Exit Multiple method (`15.0x` FY31E GAAP EBITDA, strictly end-of-year discounted at `t = 5.0`), Implied EV is **C$143,020M** "
        "and Implied Share Price is **C$134.47 (US$94.38)**."
    ))

    # DCF Bridge Table
    dcf_bridge = [
        ["PV of Explicit 5-Year UFCF (FY27E–FY31E, mid-year)", f"C${ws_dcf['C28'].value:,.0f}", f"C${ws_dcf['D28'].value:,.0f}"],
        ["PV of Terminal Value (t=4.5 Perp / t=5.0 Exit)", f"C${ws_dcf['C31'].value:,.0f}", f"C${ws_dcf['D31'].value:,.0f}"],
        ["Implied Enterprise Value (EV)", f"C${ws_dcf['C32'].value:,.0f}", f"C${ws_dcf['D32'].value:,.0f}"],
        ["Terminal Value % of EV (Diagnostic Disclosure)", f"{ws_dcf['C33'].value*100:.1f}%", f"{ws_dcf['D33'].value*100:.1f}%"],
        ["Less: Total Gross Debt (Q3 2026A)", f"(C${abs(ws_dcf['C35'].value):,.0f})", f"(C${abs(ws_dcf['D35'].value):,.0f})"],
        ["Less: Non-Controlling Interest (Meridian Speedway)", f"(C${abs(ws_dcf['C37'].value):,.0f})", f"(C${abs(ws_dcf['D37'].value):,.0f})"],
        ["Plus: Cash & Cash Equivalents + Equity Investments", f"C${ws_dcf['C38'].value + ws_dcf['C39'].value:,.0f}", f"C${ws_dcf['D38'].value + ws_dcf['D39'].value:,.0f}"],
        ["Implied Equity Value (CAD Millions)", f"C${ws_dcf['C40'].value:,.0f}", f"C${ws_dcf['D40'].value:,.0f}"],
        ["Fully Diluted Shares (TSM, Millions)", f"{ws_dcf['C41'].value:.2f}M", f"{ws_dcf['D41'].value:.2f}M"],
        ["Implied Share Price — TSX: CP.TO (CAD)", f"C${dcf_perp_cad:.2f}", f"C${dcf_exit_cad:.2f}"],
        ["Implied Share Price — NYSE: CP (USD @ 1.4248)", f"US${dcf_perp_usd:.2f}", f"US${dcf_exit_usd:.2f}"],
        ["Implied Upside / (Downside) vs. Current", f"{ws_dcf['C44'].value*100:+.1f}%", f"{ws_dcf['D44'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge (CAD Millions, Base Case)", "Perpetuity Growth (3.0% g)", "Exit Multiple (15.0x FY31E)"],
                     dcf_bridge, col_widths=[3.7, 1.7, 1.7], bold_rows=[2, 7, 9, 10], highlight_rows=[9, 10], font_size=8.0, right_from=1,
                     source_note="CPKC Draft Financial Model (WACC & DCF tabs, verified by validate_dcf.py PASS). WACC = 7.96%.")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "CPKC Perpetuity DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)",
              "CPKC Draft Financial Model (DCF tab live SUMPRODUCT sensitivity grid, WACC 7.96% / g 3.00% Base).")

    add_heading_bar(doc, "Comparable Companies & Valuation Summary Reconciliation", level=2)
    add_body_p(doc, (
        "Benchmarking CPKC against North America's 4 other public Class I railroads (`CNI`, `UNP`, `CSX`, `NSC`) and 3 freight/rail-equipment peers (`JBHT`, `ODFL`, `WAB`) "
        "on an FX-normalized USD basis confirms that CPKC commands a substantial valuation premium: **18.0x LTM GAAP EV/EBITDA** (`17.5x` Adj. EBITDA) and **23.4x FY27E Core Adj. P/E** "
        "vs. the pure Class I median of **15.4x EV/EBITDA** and **21.3x NTM P/E**. Awarding CPKC a justified **+0.5x EV/EBITDA premium (`15.9x`)** and **+1.0x P/E premium (`22.3x`)** "
        "on FY27E earnings implies **C$133.42 (`US$93.64`)** on EV/EBITDA and **C$127.79 (`US$89.69`)** on NTM P/E—signaling fair valuation near current levels, whereas intrinsic "
        "Perpetuity DCF pulls our blended 12-month target back to **C$123.00 / US$86.00**."
    ))

    # Peer Comps Table (with mandatory Max/75th/Median/25th/Min)
    comp_rows_tbl = []
    for r in [6, 7, 8, 9, 10, 11, 12, 13, 16, 17, 18, 19, 20, 21]:
        nm = str(ws_comp.cell(r, 1).value)
        tkr = str(ws_comp.cell(r, 2).value or "—")
        mc = f"${ws_comp.cell(r, 4).value/1e3:.1f}B" if isinstance(ws_comp.cell(r, 4).value, (int, float)) else "—"
        ev = f"${ws_comp.cell(r, 6).value/1e3:.1f}B" if isinstance(ws_comp.cell(r, 6).value, (int, float)) else "—"
        ebm = f"{ws_comp.cell(r, 9).value*100:.1f}%" if isinstance(ws_comp.cell(r, 9).value, (int, float)) else "—"
        opm = f"{ws_comp.cell(r, 10).value*100:.1f}%" if isinstance(ws_comp.cell(r, 10).value, (int, float)) else "—"
        evr = f"{ws_comp.cell(r, 11).value:.1f}x" if isinstance(ws_comp.cell(r, 11).value, (int, float)) else "—"
        eve = f"{ws_comp.cell(r, 12).value:.1f}x" if isinstance(ws_comp.cell(r, 12).value, (int, float)) else "—"
        pe  = f"{ws_comp.cell(r, 13).value:.1f}x" if isinstance(ws_comp.cell(r, 13).value, (int, float)) else "—"
        comp_rows_tbl.append([nm, tkr, mc, ev, ebm, opm, evr, eve, pe])
    add_styled_table(doc, ["Company / Statistic", "Ticker", "MCap (USD)", "EV (USD)", "EBITDA %", "OpM %", "EV/Rev", "EV/EBITDA", "NTM P/E"],
                     comp_rows_tbl, col_widths=[2.1, 0.55, 0.72, 0.72, 0.62, 0.58, 0.58, 0.65, 0.58],
                     bold_rows=[7, 10, 13], highlight_rows=[7, 13], font_size=7.4, right_from=2,
                     source_note="Yahoo Finance (Nov 27, 2026) & CPKC Draft Model. CNI & CPKC CAD financials FX-normalized to USD @ 1.4248.")

    add_chart(doc, "chart_21_peer_margin_vs_multiple.png",
              "Peer Valuation vs. Operating Profitability (Bubble Size = Market Cap, USD)",
              "Yahoo Finance (Nov 27, 2026) & CPKC Draft Model (Comparable Companies tab).")

    # Blended Valuation Summary Table
    val_tbl = []
    for r in range(6, 12):
        val_tbl.append([
            str(ws_val.cell(r, 1).value),
            f"{ws_val.cell(r, 2).value*100:.0f}%",
            f"C${ws_val.cell(r, 3).value:.2f}",
            f"C${ws_val.cell(r, 4).value:.2f}",
            f"C${ws_val.cell(r, 5).value:.2f}",
            f"${ws_val.cell(r, 6).value:.2f}",
            f"${ws_val.cell(r, 7).value:.2f}",
            f"${ws_val.cell(r, 8).value:.2f}",
        ])
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Low CAD", "Base CAD", "High CAD", "Low USD", "Base USD", "High USD"],
                     val_tbl, col_widths=[2.65, 0.55, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
                     bold_rows=[5], highlight_rows=[5], font_size=7.6, right_from=1,
                     source_note="CPKC Draft Model (Valuation Summary tab). Rounded 12M Target = C$123.00 (TSX: CP.TO) / US$86.00 (NYSE: CP).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "CPKC Valuation Football Field — Dual Currency (TSX: CP.TO in CAD & NYSE: CP in USD)",
              "CPKC Draft Financial Model (Valuation Summary tab) & Yahoo Finance (Nov 27–28, 2026; FX = 1.4248).")

    add_heading_bar(doc, "Key Catalysts & Rating Upgrade/Downgrade Triggers", level=2)
    cats = [
        "**January 1, 2027 — Elk Valley Resources (EVR) 5-Year Coal Contract Kickoff:** Reclaims ~half of Kamloops-interchanged BC metallurgical coal traffic from CN (~1.5 trains/day cradle-to-grave), driving +14% modeled FY27E coal revenue growth.",
        "**Late January 2027 — Q4 2026 Results, FY2027 Guidance & NCIB Renewal:** Verification of sub-60% Q4 2026 OR, full-year Core Adjusted EPS ~C$5.05+, and authorization of a fresh 2027 NCIB buyback program upon expiry of the current 44.9M-share program on February 1, 2027.",
        "**2026–2027 — USMCA (CUSMA) Six-Year Joint Review:** Constructive trilateral renewal without punitive automotive/steel/intermodal rail tariffs would eliminate CPKC's primary valuation overhang.",
        "**Mid–Late 2027 — STB Ruling on Proposed UP–NS US$85B Merger:** Regulatory rejection or strict pro-competitive conditions would remove CPKC's biggest competitive threat and wind down C$44M+ in advisory costs.",
        "**Disciplined Entry Trigger:** We would upgrade CPKC from **HOLD to BUY** on pullbacks into the **US$75–$80 (C$107–C$114)** range—restoring `>= +15%` 12-month expected total return to our intrinsic target."
    ]
    for c_txt in cats:
        add_bullet_p(doc, c_txt, symbol="■ ", size=9.2)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Reconciled to Excel)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CAD MILLIONS)", level=1)
    ext_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    ext_hdrs = ["Line Item (CAD M)", "FY23A", "FY24A", "FY25A", "LTM 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    add_heading_bar(doc, "Table A1: Consolidated Income Statement (US GAAP & Non-GAAP Memo)", level=2)
    is_extract = [
        (8, "Total Revenues", FMT_INT := "{:,.0f}"),
        (11, "Compensation & Benefits", FMT_INT),
        (12, "Fuel", FMT_INT),
        (15, "Depreciation & Amortization", FMT_INT),
        (16, "Purchased Services & Other", FMT_INT),
        (17, "Total Operating Expenses", FMT_INT),
        (18, "GAAP Operating Income (EBIT)", FMT_INT),
        (19, "GAAP Operating Ratio (%)", "PCT"),
        (21, "GAAP EBITDA", FMT_INT),
        (27, "Net Interest Expense", FMT_INT),
        (29, "Income Tax (Expense)/Rec.", FMT_INT),
        (33, "GAAP Net Income (Controlling)", FMT_INT),
        (36, "GAAP Diluted EPS (CAD)", "EPS"),
        (41, "Core Adjusted OR (Non-GAAP)", "PCT"),
        (43, "Core Adjusted Diluted EPS", "EPS"),
    ]
    a1_rows = []
    for rr, lbl, kind in is_extract:
        row_vals = [lbl]
        for c in ext_cols:
            v = ws_is.cell(rr, c).value
            if kind == "PCT":
                row_vals.append(f"{v*100:.1f}%")
            elif kind == "EPS":
                row_vals.append(f"C${v:.2f}")
            else:
                row_vals.append(f"{v:,.0f}")
        a1_rows.append(row_vals)
    add_styled_table(doc, ext_hdrs, a1_rows, bold_rows=[0, 5, 6, 8, 11, 12, 13, 14], highlight_rows=[6, 14], font_size=6.8, right_from=1,
                     source_note="CPKC Financial Model (Income Statement tab, cached LibreOffice recalculation).")

    add_heading_bar(doc, "Table A2: Consolidated Cash Flow & Balance Sheet Highlights", level=2)
    cf_bs_extract = [
        (ws_cf, 15, "Operating Cash Flow (CFO)", FMT_INT),
        (ws_cf, 18, "Capital Expenditures (Additions to Properties)", FMT_INT),
        (ws_cf, 19, "Additions to Meridian Speedway Properties", FMT_INT),
        (ws_cf, 22, "Levered Free Cash Flow", FMT_INT),
        (ws_cf, 26, "Dividends Paid", FMT_INT),
        (ws_cf, 27, "NCIB Share Buybacks", FMT_INT),
        (ws_cf, 35, "Ending Cash & Equivalents", FMT_INT),
        (ws_bs, 18, "Total Assets", FMT_INT),
        (ws_bs, 41, "Total Gross Debt", FMT_INT),
        (ws_bs, 42, "Net Debt (Gross Debt - Cash)", FMT_INT),
        (ws_bs, 37, "Total Equity (incl. NCI)", FMT_INT),
        (ws_bs, 39, "Balance Sheet Check (=0.00)", "DEC"),
        (ws_bs, 43, "Net Debt / GAAP EBITDA (x)", "MULT"),
    ]
    a2_rows = []
    for ws_src, rr, lbl, kind in cf_bs_extract:
        row_vals = [lbl]
        for c in ext_cols:
            v = ws_src.cell(rr, c).value
            if kind == "MULT":
                row_vals.append(f"{v:.2f}x")
            elif kind == "DEC":
                row_vals.append(f"{v:.2f}")
            else:
                row_vals.append(f"{v:,.0f}")
        a2_rows.append(row_vals)
    ext_hdrs_bs = ext_hdrs.copy(); ext_hdrs_bs[4] = "Q3/LTM"
    add_styled_table(doc, ext_hdrs_bs, a2_rows, bold_rows=[0, 2, 6, 7, 10, 11], highlight_rows=[2, 10], font_size=6.8, right_from=1,
                     source_note="CPKC Financial Model (Cash Flow Statement & Balance Sheet tabs). Balance Check = 0.00 in all periods.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources = [
        ("CPKC FY2025 Annual Report on Form 10-K (filed February 26, 2026)", "https://www.sec.gov/Archives/edgar/data/16875/000001687526000008/cp-20251231.htm"),
        ("CPKC FY2025 Form 10-K/A — Part III Governance, Executive Bios & Ownership (filed April 23, 2026)", "https://www.sec.gov/Archives/edgar/data/16875/000119312526173665/d172022d10ka.htm"),
        ("CPKC Q3 2026 Quarterly Report on Form 10-Q (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/16875/000001687526000033/cp-20260930.htm"),
        ("CPKC Q3 2026 Form 8-K Exhibit 99.1 Earnings Release & Non-GAAP Reconciliations (October 28, 2026)", "https://www.sec.gov/Archives/edgar/data/16875/000001687526000031/exhibit991-q32026earningsr.htm"),
        ("CPKC FY2024 Annual Report on Form 10-K (filed February 27, 2025)", "https://www.sec.gov/Archives/edgar/data/16875/000001687525000008/cp-20241231.htm"),
        ("CPKC Executive Leadership Biographies (cpkcr.com)", "https://www.cpkcr.com/en/about-cpkc/executive-profiles"),
        ("CPKC Q3 2026 Earnings Call Transcript (October 28, 2026)", "https://www.fool.com/earnings/call-transcripts/2026/10/28/cp-cp-q3-2026-earnings-call-transcript/"),
        ("CPKC at 26th Annual Scotiabank Transportation & Industrials Conference (November 17, 2026)", "https://uk.investing.com/news/stock-market-news/cpkc-at-26th-annual-scotiabank-transportation--industrials-conference-growth-outlook-93CH-4987966"),
        ("S&P Global Ratings Upgrade of CPKC to A- & Tariff Impact Summary (November 24–25, 2026)", "https://www.railway.supply/sp-raises-cpkc-to-a-sees-tariffs-cutting-revenue-by-under-1-this-year/"),
        ("CPKC Rail Consolidation Regulatory Updates — Opposition to Proposed UP–NS Merger", "https://www.cpkcr.com/en/media/Rail-Consolidation-Updates"),
        ("Federal Register — STB Review of Proposed Union Pacific–Norfolk Southern Merger (May 29, 2026)", "https://www.federalregister.gov/documents/2026/05/29/2026-10751/union-pacific-corporation-and-union-pacific-railroad-company-control-norfolk-southern-corporation"),
        ("Trading Economics / Bank of Canada — Canada 10-Year Government Bond Yield (3.70%, Nov 27, 2026)", "https://tradingeconomics.com/canada/government-bond-yield"),
    ]
    for title, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• "); r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = C_NAVY
        add_hyperlink(p, title, url)
    add_body_p(doc, "Market Prices & Peer Financial Data: Yahoo Finance (yfinance) daily closing prices and fundamentals for CP, CP.TO, CAD=X, CNI, UNP, CSX, NSC, JBHT, ODFL, WAB, ^GSPC, and ^TNX, verified November 27–28, 2026.", size=8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has NOT been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions.",
        "**Not Investment Advice:** This draft is prepared solely for internal research and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security of Canadian Pacific Kansas City Limited (NYSE: CP / TSX: CP.TO) or any peer company mentioned herein.",
        "**Data Integrity & Assumption Disclosure:** Historical financial data is extracted from primary SEC EDGAR filings (FY2024 Form 10-K, FY2025 Form 10-K, FY2025 Form 10-K/A, Q3 2026 Form 10-Q, and Q3 2026 Form 8-K Exhibit 99.1) and verified market feeds cited in Appendix B. All forward financial projections, scenario parameters, WACC inputs, and valuation multiples represent illustrative draft analyst estimates (`[ASSUMPTION]`) subject to independent human verification. GAAP and Non-GAAP Core Adjusted figures are explicitly separated and reconciled throughout.",
        "**Rating Scale Definition:** Standardized 12-month expected total return thresholds: **Buy** (`>= +15.0%`), **Hold** (`-10.0%` to `+15.0%`), **Sell** (`<= -10.0%`). Currency conversions between TSX `CP.TO` (CAD) and NYSE `CP` (USD) utilize the verified November 28, 2026 spot rate of `1.4248` CAD/USD."
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.0, size=8.6)

    sign_tbl = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "PENDING"],
        ["Draft Preparation Date", "November 28, 2026", "INTERNAL DRAFT"],
    ]
    add_styled_table(doc, ["Review Stage", "Reviewer / Designation", "Status"], sign_tbl,
                     col_widths=[2.2, 3.3, 1.6], bold_rows=[], font_size=8.3, right_from=3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"SUCCESS: Assembled {OUT_DOCX} with {fig_counter[0]} embedded charts.")


if __name__ == "__main__":
    build_report()
