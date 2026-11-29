#!/usr/bin/env python3
"""
Task 5: Programmatically assemble institutional Initiating Coverage Draft Report (.docx)
for Alphabet Inc. (NASDAQ: GOOGL) as of November 28, 2026.

Reads verified cached values directly from recalculated GOOGL_Financial_Model_2026-11-28.xlsx
(data_only=True), integrates Task 1 Company Research prose verbatim (markdown stripped to native
Word styles), embeds all 16 300 DPI Task 4 charts (width <= 5.9"), and appends mandatory
Data Sources (clickable hyperlinks) and Disclosures & Important Disclaimers appendices.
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

MODEL_PATH  = Path("research/companies/GOOGL/models/GOOGL_Financial_Model_2026-11-28.xlsx")
RES_MD_PATH = Path("research/companies/GOOGL/reports/GOOGL_Research_Document_2026-11-28.md")
VAL_MD_PATH = Path("research/companies/GOOGL/reports/GOOGL_Valuation_Analysis_2026-11-28.md")
CHART_DIR   = Path("research/companies/GOOGL/reports/charts")
OUT_DOCX    = Path("research/companies/GOOGL/reports/GOOGL_Initiation_Report_2026-11-28.docx")

NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
ZEBRA_HEX  = "F7F9FC"
HL_HEX     = "BDD7EE"
RED_HEX    = "C00000"
GREY_HEX   = "595959"

NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB   = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB  = RGBColor(0x2E, 0x7D, 0x32)


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE"):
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


def prevent_row_split(row, is_header=False):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_styled_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold** and *italic* and `code` cleanly so zero markdown syntax remains."""
    # Remove any bare backticks
    text = text.replace("`", "")
    # Split on **bold** tokens first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold segment
            subparts = re.split(r"(\*[^*]+?\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp)
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_heading_bar(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        r = p.add_run(text)
        r.font.name = "Calibri"; r.font.size = Pt(13.5); r.bold = True; r.font.color.rgb = NAVY_RGB
        # Add bottom navy border rule
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(text)
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.bold = True; r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(text)
        r.font.name = "Calibri"; r.font.size = Pt(10.2); r.bold = True; r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text, symbol="•", size=9.5, space_after=3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(f"{symbol} ")
    rs.font.name = "Calibri"; rs.font.size = Pt(size); rs.bold = True; rs.font.color.rgb = NAVY_RGB
    add_styled_runs(p, text, base_size=size)
    return p


def add_chart(doc, img_name, caption, source, width_in=5.85):
    img_path = CHART_DIR / img_name
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(7)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    rc = cap_p.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB


def add_data_table(doc, headers, rows, col_widths=None, bold_rows=None, hl_rows=None, font_size=8.2, source_note=None, title=None):
    bold_rows = set(bold_rows or [])
    hl_rows = set(hl_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(7); tp.paragraph_format.space_after = Pt(2); tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.bold = True; rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row, is_header=True)
    for c_i, h in enumerate(headers):
        cell = hdr_row.cells[c_i]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    # Data rows
    for r_i, row_vals in enumerate(rows):
        row = tbl.rows[1 + r_i]
        prevent_row_split(row, is_header=False)
        is_hl = r_i in hl_rows
        is_b  = r_i in bold_rows or is_hl
        bg = HL_HEX if is_hl else (ZEBRA_HEX if r_i % 2 == 1 else "FFFFFF")
        for c_i, val in enumerate(row_vals):
            cell = row.cells[c_i]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_i, w_in in enumerate(col_widths):
                row.cells[c_i].width = Inches(w_in)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source_note}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = GREY_RGB
    return tbl


def fmt_curr(v, decimals=0):
    if v is None or isinstance(v, str):
        return "—" if v is None else v
    if v < 0:
        return f"({abs(v):,.{decimals}f})"
    return f"{v:,.{decimals}f}"


def fmt_pct(v, decimals=1):
    if v is None or isinstance(v, str):
        return "—"
    return f"{v*100:.{decimals}f}%"


def fmt_mult(v):
    if v is None or isinstance(v, str):
        return "NM" if v == "NM" else "—"
    return f"{v:.1f}x"


def fmt_price(v):
    if v is None or isinstance(v, str):
        return "—"
    return f"${v:,.2f}"


def render_markdown_section(doc, md_text, start_heading, end_heading=None, chart_inserts=None):
    """Extract a section from Task 1/3 markdown and render cleanly into native python-docx elements."""
    chart_inserts = chart_inserts or {}
    lines = md_text.splitlines()
    capturing = False
    buf_table = []

    def flush_table():
        nonlocal buf_table
        if len(buf_table) >= 2:
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in buf_table[0].strip("|").split("|")]
            data_rows = []
            b_rows = []
            for idx_t, ln in enumerate(buf_table[2:]):
                cells = [c.strip() for c in ln.strip("|").split("|")]
                if any("**" in c for c in cells):
                    b_rows.append(idx_t)
                clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in cells]
                if len(clean_cells) == len(hdrs):
                    data_rows.append(clean_cells)
            if data_rows:
                add_data_table(doc, hdrs, data_rows, bold_rows=b_rows, font_size=7.8)
        buf_table = []

    for ln in lines:
        s = ln.strip()
        if s.startswith("## ") and start_heading in s:
            capturing = True
            continue
        if capturing and end_heading and s.startswith("## ") and end_heading in s:
            flush_table()
            break
        if not capturing:
            continue

        # Table rows
        if s.startswith("|") and s.endswith("|"):
            buf_table.append(s)
            continue
        else:
            flush_table()

        if not s or s == "---":
            continue
        if s.startswith("### "):
            ht = s[4:].strip()
            add_heading_bar(doc, ht, level=2)
            if ht in chart_inserts:
                for ch in chart_inserts[ht]:
                    add_chart(doc, *ch)
        elif s.startswith("#### "):
            add_heading_bar(doc, s[5:].strip(), level=3)
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet(doc, s[2:].strip(), symbol="•")
        elif re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^\d+\.\s+", "", s)
            add_bullet(doc, txt, symbol="▪")
        elif s.startswith("*Source:") or s.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(s.strip("*"))
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.italic = True; r.font.color.rgb = GREY_RGB
        else:
            add_body(doc, s)

    flush_table()


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_w   = wb["WACC"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    res_md = RES_MD_PATH.read_text(encoding="utf-8")

    # Key live headline numbers from recalculated Excel
    cur_px    = float(ws_v["C26"].value)
    tgt_px    = float(ws_v["C27"].value)
    unrnd_px  = float(ws_v["C23"].value)
    upside    = float(ws_v["C28"].value)
    rating    = str(ws_v["C29"].value)
    w52_lo    = float(ws_v["B39"].value)
    w52_hi    = float(ws_v["D39"].value)
    mcap_dil  = float(ws_d["C14"].value) / 1e3  # $B
    ev_cur    = float(ws_c["F13"].value) / 1e3  # $B
    wacc_val  = float(ws_w["C30"].value)
    tg_val    = float(ws_d["C22"].value)
    dcf_perp  = float(ws_d["C57"].value)
    dcf_exit  = float(ws_d["C68"].value)
    comps_px  = float(ws_v["C21"].value)
    sotp_px   = float(ws_v["E14"].value)
    bear_px   = float(ws_v["C33"].value)
    bull_px   = float(ws_v["C35"].value)
    pw_ev_px  = float(ws_v["C36"].value)

    doc = Document()

    # Page margins: 0.70" left/right -> 7.10" usable width (all charts capped <= 5.95"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("ALPHABET INC. (NASDAQ: GOOGL)  |  INITIATING COVERAGE (HOLD — $281.00 PT)  |  NOVEMBER 28, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = GREY_RGB

        # Running footer (Pages 2+) with Draft Banner + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Analyst Sign-Off Required Prior to Any External Use")
        fr_f1.font.name = "Calibri"; fr_f1.font.size = Pt(7.8); fr_f1.bold = True; fr_f1.font.color.rgb = RED_RGB

    # Default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Prominent Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = ban_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.bold = True; br.font.color.rgb = WHITE_RGB

    # Masthead Banner: INITIATING COVERAGE
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mast_tbl.cell(0, 0), mast_tbl.cell(0, 1)
    set_cell_shading(mc0, NAVY_HEX); set_cell_shading(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=70, bottom=70, left=100, right=60)
    set_cell_margins(mc1, top=70, bottom=70, left=60, right=100)
    mc0.width = Inches(4.5); mc1.width = Inches(2.5)
    mp0 = mc0.paragraphs[0]; mp0.paragraph_format.space_after = Pt(0)
    r_ic = mp0.add_run("INITIATING COVERAGE\n"); r_ic.font.name = "Calibri"; r_ic.font.size = Pt(10.5); r_ic.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = mp0.add_run("Alphabet Inc. (NASDAQ: GOOGL)"); r_co.font.name = "Calibri"; r_co.font.size = Pt(18); r_co.bold = True; r_co.font.color.rgb = WHITE_RGB
    mp1 = mc1.paragraphs[0]; mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1.paragraph_format.space_after = Pt(0)
    r_dt = mp1.add_run("November 28, 2026\nCommunication Services / AI & Cloud\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.5); r_dt.font.color.rgb = WHITE_RGB

    # Headline Hook
    hp_sub = doc.add_paragraph()
    hp_sub.paragraph_format.space_before = Pt(5); hp_sub.paragraph_format.space_after = Pt(5)
    r_hook = hp_sub.add_run("Cloud Doubles & Backlog Hits $561B, But $200B AI CapEx & 4.9% Rates Balance Risk/Reward; Initiate at HOLD ($281 PT)")
    r_hook.font.name = "Calibri"; r_hook.font.size = Pt(11.5); r_hook.bold = True; r_hook.font.color.rgb = NAVY_RGB

    # Key Rating & Market Data Strip (2 rows x 4 cols)
    box_tbl = doc.add_table(rows=2, cols=4)
    box_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(box_tbl, color="BDD7EE")
    box_items = [
        [("RATING", f"{rating}"), ("CURRENT PRICE (11/27/26)", f"${cur_px:.2f}"), ("12-MONTH PRICE TARGET", f"${tgt_px:.2f} ({upside*100:+.1f}%)"), ("BEAR / BULL RANGE", f"${bear_px:.0f} / ${bull_px:.0f}")],
        [("52-WEEK RANGE", f"${w52_lo:.2f} – ${w52_hi:.2f}"), ("MARKET CAP (DILUTED)", f"${mcap_dil:,.1f}B"), ("ENTERPRISE VALUE", f"${ev_cur:,.1f}B"), ("WACC / TERMINAL g", f"{wacc_val*100:.2f}% / {tg_val*100:.2f}%")],
    ]
    for r_i, r_data in enumerate(box_items):
        for c_i, (k_lbl, v_lbl) in enumerate(r_data):
            c = box_tbl.cell(r_i, c_i)
            set_cell_shading(c, HL_HEX if (r_i == 0 and c_i in (0, 2)) else ZEBRA_HEX)
            set_cell_margins(c, top=40, bottom=40, left=60, right=60)
            p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0)
            rk = p.add_run(k_lbl + "\n"); rk.font.name = "Calibri"; rk.font.size = Pt(7.2); rk.bold = True; rk.font.color.rgb = GREY_RGB
            rv = p.add_run(v_lbl); rv.font.name = "Calibri"; rv.font.size = Pt(10.5 if r_i == 0 else 9.2); rv.bold = True; rv.font.color.rgb = NAVY_RGB

    # Page 1 Quantified Summary Bullets (4 bullets)
    p_b_hdr = doc.add_paragraph()
    p_b_hdr.paragraph_format.space_before = Pt(6); p_b_hdr.paragraph_format.space_after = Pt(2)
    r_bh = p_b_hdr.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    r_bh.font.name = "Calibri"; r_bh.font.size = Pt(9.5); r_bh.bold = True; r_bh.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating Coverage at HOLD with a $281.00 12-Month Target (+2.2% Upside):** Alphabet's full-stack AI inflection is undeniable—Q3 2026 revenue grew +24.7% YoY to $127.6B ($500B+ run rate) and Google Cloud surged +102.6% YoY to $30.7B at a 36.2% margin—but at $274.96 in a 4.94% 10Y Treasury regime (10.16% WACC), near-term negative FCF from ~$198B FY26E CapEx caps upside.",
        "**$560.8B Cloud Backlog, Wiz ($29.5B) & Custom TPUs Anchor Structural Growth:** Google Cloud RPO jumped 6x in under two years (>55% recognized within 24 months), supporting our Base Case Cloud growth of +95% (FY26E) and +52% (FY27E to $174.0B) alongside multicloud security leader Wiz and direct Ironwood TPU7x system sales.",
        "**Historic 2026 CapEx & Capital-Structure Shift Compresses Explicit Cash Flow:** Alphabet paused buybacks ($0 in 9M'26), raised $147B+ across debt ($85.2B + €6B/C$6B Nov notes), common equity ($42.9B incl. $10B Berkshire Hathaway placement), and 6.25% mandatory convertible preferred ($19.1B), pushing 81.8% of Perpetuity DCF EV into Terminal Value ($264.02/sh; -4.0%).",
        "**SOTP ($298.06) & $400B Liquidity/Equity Fortress Limit Downside:** Alphabet holds $265.1B in cash/marketable securities (incl. $75.2B SpaceX) plus $135.2B non-marketable equity (Anthropic), net of $27.8B DTL, $126.1B debt, $19.3B preferred, and $6.9B NCI (+$220.2B net bridge), while DOJ Search & AdTech remedies avoided structural breakups.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.1, space_after=1.6)

    # Page 1 Figure 1 Stock Chart (compact width so Page 1 fits cleanly on 1 single front page!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Alphabet Inc. (GOOGL) 24-Month Share Price vs. S&P 500",
              "Yahoo Finance closing prices through November 27, 2026; Equity Research Model.", width_in=3.60)

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Metric ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenue"] + [fmt_curr(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth"] + ["—"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols[1:]],
        ["Google Cloud Revenue"] + [fmt_curr(ws_rev.cell(18, c).value) for c in p1_cols],
        ["GAAP EBIT (Margin %)"] + [f"{fmt_curr(ws_is.cell(15, c).value)} ({fmt_pct(ws_is.cell(16, c).value)})" for c in p1_cols],
        ["GAAP EBITDA (SBC Exp.)"] + [fmt_curr(ws_is.cell(39, c).value) for c in p1_cols],
        ["Diluted GAAP EPS ($)"] + [fmt_price(ws_is.cell(32, c).value) for c in p1_cols],
        ["CapEx / Levered FCF"] + [f"{fmt_curr(-ws_cf.cell(16, c).value)} / {fmt_curr(ws_cf.cell(37, c).value)}" for c in p1_cols],
    ]
    add_data_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 3, 5, 6], font_size=7.3,
                   title="Table 1 — Financial Summary (Base Case, USD Millions except per-share)",
                   source_note="Alphabet FY2025 10-K, Q3 2026 10-Q; Equity Research Model [ASSUMPTION] for FY2026E–FY2028E.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Note: Page numbers in this Table of Contents refresh automatically upon PDF export via LibreOffice or Microsoft Word.", size=8.5)

    # Static Report Structure Overview Table on Page 2 for crisp readability
    toc_rows = [
        ["Section 1", "Investment Thesis, Key Debates & Balanced Risk Assessment"],
        ["Section 2", "Company 101: Overview, History, Management & Governance, Products, GTM, Industry, Competition & TAM"],
        ["Section 3", "Financial Analysis, Projection Assumptions & Bear / Base / Bull Scenarios"],
        ["Section 4", "Valuation Analysis: WACC, DCF, Sensitivities, Comparable Companies, SOTP & Catalysts"],
        ["Appendix A", "Extended Financial Statements & Balance Sheet / Capital Structure Schedules"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable Hyperlinks)"],
        ["Appendix C", "Disclosures, Methodology Guardrails & Important Disclaimers (MANDATORY)"],
    ]
    add_data_table(doc, ["Report Section", "Coverage Scope"], toc_rows, col_widths=[1.4, 5.6], font_size=8.8,
                   title="Initiation Report Roadmap (19 Embedded Charts | 14 Model-Linked Tables)")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY DEBATES", level=1)
    add_body(doc, "We initiate coverage on Alphabet Inc. (NASDAQ: GOOGL) with a HOLD rating and a 12-month Price Target of $281.00 (+2.2% upside vs. $274.96 on November 27, 2026). Alphabet enters 2027 as one of the world's premier full-stack AI compounders—yet its transition from an asset-light share-repurchasing giant into a $200B/year AI infrastructure builder creates an unusually balanced risk/reward profile at current multiples and 4.94% 10-year Treasury yields.")

    add_heading_bar(doc, "1.1 Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Google Cloud Hyper-Growth & Operating Leverage Inflection:** Google Cloud revenue more than doubled (+102.6% YoY) in Q3 2026 to $30,709M ($122.8B run rate) while segment operating margin surged to 36.2% ($11,121M EBIT, +209.4% YoY). Contracted remaining performance obligations reached $560.8B (>55% converting within 24 months), providing multi-year visibility for our Base Case Cloud trajectory ($114.5B FY26E -> $174.0B FY27E -> $369.6B FY31E) reinforced by the March 2026 $29.5B Wiz cybersecurity acquisition and direct Ironwood TPU7x system sales.",
        "**Pillar 2 — Full-Stack Vertical AI Silicon & Distribution Moat:** Unlike merchant-GPU-dependent peers, Alphabet co-designs custom TPUs (Ironwood TPU7x), frontier models (Gemini 3/4), and seven global consumer/commercial distribution surfaces (Search, YouTube, Android, Chrome, Maps, Gmail, Play), plus a 1B+ MAU Gemini app. Lower unit inference costs protect long-term gross margins as AI Overviews and conversational AI Mode scale across billions of queries.",
        "**Pillar 3 — Search Monetization Bridge Is the Defining Near-Term Debate:** While total Search query growth hit a five-year high in Q3 2026 (paid clicks +8% YoY, CPC +4%), Search & Other revenue growth moderated to +12.0% YoY because conversational AI Mode currently monetizes below traditional commercial search links. We model prudent Base Case Search deceleration (13.6% FY26E -> 10.5% FY27E -> 6.5% FY31E) pending evidence of AI Mode monetization parity.",
        "**Pillar 4 — Peak AI CapEx Supercycle Defers Free Cash Flow & Halts Buybacks:** Management guided FY2026 CapEx to ~$195B–$205B ($198.0B modeled, 39.6% of revenue), turning Q3 2026 FCF negative (-$9.1B) and prompting $0 common stock repurchases in 9M 2026 alongside $147B+ of debt, common equity ($10B Berkshire Hathaway private placement + public/ATM offerings), and 6.25% mandatory convertible preferred financings. As annual D&A ramps from $21.1B (FY25A) to $110.8B (FY31E), FCF inflection depends squarely on CapEx tapering from 39.6% (FY26E) toward 13.0% (FY31E).",
        "**Pillar 5 — Antitrust Structural Relief & $400B Balance-Sheet / SOTP Cushion:** Both U.S. DOJ antitrust remedy decisions rejected forced structural breakups (Judge Mehta on Search Dec 2025; Judge Brinkema on AdTech Sept 2026), and the EU Android fine ($5.2B) was settled in July 2026. Combined with Waymo's 15-city commercial autonomy lead ($85B Base SOTP) and $400.3B in gross cash, marketable securities ($75.2B SpaceX), and non-marketable equity stakes (Anthropic), Alphabet possesses formidable downside support.",
    ]
    for pl in pillars:
        add_bullet(doc, pl, symbol="■")

    add_heading_bar(doc, "1.2 Balanced Risk Assessment (12 Risks Across Four Categories)", level=2)
    render_markdown_section(doc, res_md, "9. RISK ASSESSMENT", "10. DATA SOURCES")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY 101: BUSINESS, LEADERSHIP, INDUSTRY & COMPETITIVE MOAT", level=1)

    add_heading_bar(doc, "2.1 Company Overview", level=2)
    render_markdown_section(doc, res_md, "1. COMPANY OVERVIEW", "2. COMPANY HISTORY")
    add_chart(doc, "chart_06_cloud_backlog_rpo.png",
              "Figure 2 — Google Cloud Remaining Performance Obligations (Backlog) Expansion ($93B to $561B)",
              "Alphabet FY2024/FY2025 10-Ks, Q2 & Q3 2026 Form 10-Q (Note 2).", width_in=5.55)

    add_heading_bar(doc, "2.2 Company History & 2025–2026 Strategic Transformation", level=2)
    render_markdown_section(doc, res_md, "2. COMPANY HISTORY", "3. MANAGEMENT TEAM")

    add_heading_bar(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_markdown_section(doc, res_md, "3. MANAGEMENT TEAM", "4. PRODUCTS & SERVICES")

    add_heading_bar(doc, "2.4 Products & Services Portfolio", level=2)
    render_markdown_section(doc, res_md, "4. PRODUCTS & SERVICES", "5. CUSTOMERS & GO-TO-MARKET")
    add_chart(doc, "chart_05_google_cloud_margin_inflection.png",
              "Figure 3 — Google Cloud Revenue, Operating Income & Margin Inflection (FY2023A–FY2031E)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Revenue Model tab [ASSUMPTION].", width_in=5.85)

    add_heading_bar(doc, "2.5 Customers & Go-to-Market Strategy", level=2)
    render_markdown_section(doc, res_md, "5. CUSTOMERS & GO-TO-MARKET", "6. INDUSTRY OVERVIEW")

    add_heading_bar(doc, "2.6 Industry Overview & Regulatory Landscape", level=2)
    render_markdown_section(doc, res_md, "6. INDUSTRY OVERVIEW", "7. COMPETITIVE LANDSCAPE")

    add_heading_bar(doc, "2.7 Competitive Landscape & Sustainable Moats", level=2)
    render_markdown_section(doc, res_md, "7. COMPETITIVE LANDSCAPE", "8. MARKET OPPORTUNITY")

    add_heading_bar(doc, "2.8 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_markdown_section(doc, res_md, "8. MARKET OPPORTUNITY", "9. RISK ASSESSMENT")
    add_chart(doc, "chart_08_waymo_and_tam.png",
              "Figure 4 — Waymo Weekly Paid Rides Trajectory (15 U.S. Cities) & Global Addressable Markets",
              "Waymo / Alphabet earnings remarks (Oct 2026); Research Document TAM synthesis [ASSUMPTION].", width_in=5.90)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading_bar(doc, "3.1 Revenue Trajectory, Segment Mix & Geographic Profile", level=2)
    add_body(doc, "Alphabet delivered accelerating top-line momentum across FY2023–Q3 2026, expanding revenue from $307.4B in FY2023A to $350.0B in FY2024A (+13.9%), $402.8B in FY2025A (+15.1%), and $471.1B in LTM Q3 2026A (+24.7% YoY in Q3 2026). In our Base Case [ASSUMPTION], consolidated revenue reaches $499.9B in FY2026E (+24.1%, anchored to $357.3B 9M actuals), $599.3B in FY2027E (+19.9%), and $955.4B by FY2031E (13.8% FY26E–FY31E CAGR). The primary mix shift is structural: Google Cloud rises from 14.6% of consolidated revenue in FY2025A ($58.7B) to 38.7% by FY2031E ($369.6B), while Google Search & Other moderates from 55.7% to 39.2% despite compounding steadily at 6.5%–10.5% annually.")

    add_chart(doc, "chart_02_revenue_growth_trajectory.png",
              "Figure 5 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 6 — Revenue by Product / Segment (Stacked Area, FY2023A–FY2031E)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Revenue Model tab [ASSUMPTION].", width_in=5.85)

    # Table 2: Revenue by Segment & Geography (FY24A, FY25A, LTM Q3'26A, FY26E..FY31E -> compact 8 cols: FY24A, FY25A, LTM, FY26E, FY27E, FY29E, FY31E)
    rev_cols = [3, 4, 5, 6, 7, 9, 11]
    rev_hdrs = ["Segment / Geography ($M)"] + [ws_rev.cell(4, c).value for c in rev_cols]
    rev_rows = [
        ["Google Search & other"] + [fmt_curr(ws_rev.cell(6, c).value) for c in rev_cols],
        ["YouTube ads"] + [fmt_curr(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Google Network"] + [fmt_curr(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Google Subscriptions, Platforms & Devices"] + [fmt_curr(ws_rev.cell(14, c).value) for c in rev_cols],
        ["Google Services Total"] + [fmt_curr(ws_rev.cell(16, c).value) for c in rev_cols],
        ["Google Cloud (GCP + Wiz + TPUs)"] + [fmt_curr(ws_rev.cell(18, c).value) for c in rev_cols],
        ["Other Bets (Waymo & Moonshots)"] + [fmt_curr(ws_rev.cell(20, c).value) for c in rev_cols],
        ["Hedging gains (losses)"] + [fmt_curr(ws_rev.cell(22, c).value) for c in rev_cols],
        ["Consolidated Total Revenues"] + [fmt_curr(ws_rev.cell(23, c).value) for c in rev_cols],
        ["United States"] + [fmt_curr(ws_rev.cell(35, c).value) for c in rev_cols],
        ["EMEA"] + [fmt_curr(ws_rev.cell(36, c).value) for c in rev_cols],
        ["APAC"] + [fmt_curr(ws_rev.cell(37, c).value) for c in rev_cols],
        ["Other Americas"] + [fmt_curr(ws_rev.cell(38, c).value) for c in rev_cols],
    ]
    add_data_table(doc, rev_hdrs, rev_rows, bold_rows=[4, 5, 8], hl_rows=[8], font_size=7.6,
                   title="Table 2 — Revenue Disaggregation by Segment & Geography ($M, Base Case)",
                   source_note="Alphabet FY2025 10-K, Q3 2026 10-Q; Revenue Model tab [ASSUMPTION] for FY2026E–FY2031E.")

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7 — Revenue by Geography & U.S. Revenue Share (FY2023A–FY2031E)",
              "Alphabet FY2025 10-K (Table 95), Q3 2026 10-Q (Table 30); Revenue Model tab [ASSUMPTION].", width_in=5.85)

    add_heading_bar(doc, "3.2 Profitability, Margin Dynamics & The AI Depreciation Wave", level=2)
    add_body(doc, "Alphabet expanded GAAP operating margin from 27.4% in FY2023A to 32.0% in FY2025A and 33.3% in LTM Q3 2026A ($157.0B GAAP EBIT), driven by Google Cloud's leap from 5.2% margin (FY23A) to 36.2% (Q3'26A) and disciplined headcount efficiency under CFO Anat Ashkenazi. Looking forward [ASSUMPTION], the central margin tension is absorbing a massive depreciation wave: annual PP&E depreciation rises from $21.1B (5.2% of revenue) in FY2025A to $51.5B (8.6%) in FY2027E and $109.9B (11.5%) in FY2031E as ~$195B–$198B/year data center and TPU investments enter service. Accordingly, we model slight near-term EBIT margin consolidation from 34.0% (FY26E) to 33.6% (FY27E) before TPU unit-cost leverage, Wiz high-margin software mix, and OpEx scale lift GAAP EBIT margin to 36.5% by FY2031E (with Stock-Based Compensation strictly expensed inside GAAP EBIT at 4.8%–6.3% of revenue).")

    add_chart(doc, "chart_07_segment_ebit_bridge.png",
              "Figure 8 — Segment Operating Income Bridge (Google Services, Cloud, Other Bets & DeepMind)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Revenue Model tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_10_profitability_margins.png",
              "Figure 9 — Gross, GAAP EBITDA, GAAP EBIT & Net Margin Evolution (FY2023A–FY2031E)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_11_opex_and_sbc_intensity.png",
              "Figure 10 — Operating Expense & Stock-Based Compensation Intensity (% of Revenue)",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION].", width_in=5.85)

    # Table 3: Consolidated Income Statement (FY23A, FY24A, FY25A, FY26E, FY27E, FY29E, FY31E)
    is_cols = [2, 3, 4, 6, 7, 9, 11]
    is_hdrs = ["Income Statement ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in is_cols]
    is_rows = [
        ["Total Revenues"] + [fmt_curr(ws_is.cell(5, c).value) for c in is_cols],
        ["Cost of Revenues"] + [fmt_curr(ws_is.cell(7, c).value) for c in is_cols],
        ["Gross Profit"] + [fmt_curr(ws_is.cell(8, c).value) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in is_cols],
        ["Research & Development"] + [fmt_curr(ws_is.cell(10, c).value) for c in is_cols],
        ["Sales & Marketing"] + [fmt_curr(ws_is.cell(11, c).value) for c in is_cols],
        ["General & Administrative"] + [fmt_curr(ws_is.cell(12, c).value) for c in is_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_curr(ws_is.cell(15, c).value) for c in is_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(16, c).value) for c in is_cols],
        ["Other Income (Expense), net*"] + [fmt_curr(ws_is.cell(20, c).value) for c in is_cols],
        ["Income Before Taxes (EBT)"] + [fmt_curr(ws_is.cell(21, c).value) for c in is_cols],
        ["Provision for Income Taxes"] + [fmt_curr(ws_is.cell(22, c).value) for c in is_cols],
        ["GAAP Net Income"] + [fmt_curr(ws_is.cell(24, c).value) for c in is_cols],
        ["Net Income Available to Common"] + [fmt_curr(ws_is.cell(26, c).value) for c in is_cols],
        ["Diluted GAAP EPS ($/share)"] + [fmt_price(ws_is.cell(32, c).value) for c in is_cols],
        ["Operating EPS ex-Equity MTM ($)"] + [fmt_price(ws_is.cell(33, c).value) for c in is_cols],
        ["Memo: Total D&A"] + [fmt_curr(ws_is.cell(38, c).value) for c in is_cols],
        ["Memo: GAAP EBITDA (SBC Exp.)"] + [fmt_curr(ws_is.cell(39, c).value) for c in is_cols],
        ["Memo: Stock-Based Comp (SBC)"] + [fmt_curr(ws_is.cell(41, c).value) for c in is_cols],
    ]
    add_data_table(doc, is_hdrs, is_rows, bold_rows=[0, 2, 7, 12, 13, 14, 17], hl_rows=[7, 14], font_size=7.4,
                   title="Table 3 — Consolidated Income Statement (US GAAP, Base Case)",
                   source_note="Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION]. *FY26E includes $126.8B 9M actual SpaceX/Anthropic equity gains; $0 assumed FY27E+.")

    add_heading_bar(doc, "3.3 Cash Flow, AI CapEx Supercycle & 2026 Balance-Sheet Transformation", level=2)
    add_body(doc, "The single sharpest discontinuity in Alphabet's financial profile occurred in 2026: capital expenditures surged from $52.5B (FY24A) and $91.4B (FY25A) to $132.0B in 9M 2026 ($51.4B in Q3 alone, FY26E modeled at $198.0B or 39.6% of revenue), temporarily compressing FY2026E levered FCF to $7.4B (with negative -$9.1B FCF in Q3 2026). To fund CapEx plus $35.4B of strategic M&A (Wiz $29.5B + Intersect $5.9B) without draining liquidity, Alphabet paused common buybacks ($0 in 9M 2026), issued $85.2B net debt in 9M 2026 (plus €6B Euro and C$6B CAD notes in November 2026), raised $42.9B common equity (including $10.0B from Berkshire Hathaway), and issued $19.1B of 6.25% Mandatory Convertible Preferred Stock. In our Base Case [ASSUMPTION], CapEx plateaus near ~$195B in FY2027E (32.5% of revenue) before tapering toward 13.0% by FY2031E ($124.2B vs. $110.8B D&A), driving a powerful FCF inflection from $7.4B (FY26E) to $62.6B (FY27E), $132.9B (FY28E), and $331.8B (FY31E) and enabling buybacks to resume in FY2028E ($25B scaling to $100B by FY31E).")

    add_chart(doc, "chart_12_ai_capex_vs_fcf.png",
              "Figure 11 — Operating Cash Flow, $198B Peak AI CapEx, D&A Wave & Levered FCF Inflection",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Cash Flow Statement tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_13_balance_sheet_liquidity_debt.png",
              "Figure 12 — Balance Sheet Fortress: Cash, Marketable/Non-Marketable Equity & Gross Debt",
              "Alphabet FY2024/FY2025 10-Ks, Q3 2026 10-Q; Balance Sheet tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_14_capital_allocation_buybacks.png",
              "Figure 13 — Capital Return Shift: 2026–2027 Buyback Pause & FY2028E+ Resumption",
              "Alphabet FY2025 10-K, Q3 2026 10-Q; Cash Flow Statement tab [ASSUMPTION].", width_in=5.85)

    # Table 4: Cash Flow & Balance Sheet Highlights
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_curr(ws_cf.cell(13, c).value) for c in is_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_curr(ws_cf.cell(16, c).value) for c in is_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_curr(ws_cf.cell(37, c).value) for c in is_cols],
        ["  CapEx % of Revenue"] + [fmt_pct(ws_cf.cell(40, c).value) for c in is_cols],
        ["Acquisitions (Wiz/Intersect)"] + [fmt_curr(ws_cf.cell(18, c).value) for c in is_cols],
        ["Net Debt Issuance / (Repayment)"] + [fmt_curr(ws_cf.cell(28, c).value) for c in is_cols],
        ["Common & Preferred Equity Issued"] + [fmt_curr((ws_cf.cell(26, c).value or 0) + (ws_cf.cell(27, c).value or 0)) for c in is_cols],
        ["Share Repurchases"] + [fmt_curr(ws_cf.cell(24, c).value) for c in is_cols],
        ["Cash & Marketable Securities (BS)"] + [fmt_curr(ws_bs.cell(41, c).value) for c in is_cols],
        ["Non-Marketable Equity Inv. (BS)"] + [fmt_curr(ws_bs.cell(12, c).value) for c in is_cols],
        ["Total Gross Debt (BS)"] + [fmt_curr(ws_bs.cell(42, c).value) for c in is_cols],
        ["Total Assets (BS)"] + [fmt_curr(ws_bs.cell(19, c).value) for c in is_cols],
        ["Total Stockholders' Equity (BS)"] + [fmt_curr(ws_bs.cell(36, c).value) for c in is_cols],
        ["Balance Sheet Check (A - L&E)"] + [fmt_curr(ws_bs.cell(38, c).value, 2) for c in is_cols],
    ]
    add_data_table(doc, ["Cash Flow & Balance Sheet ($M)"] + [ws_is.cell(4, c).value for c in is_cols], cf_rows,
                   bold_rows=[0, 2, 8, 10, 11, 12, 13], hl_rows=[2, 13], font_size=7.4,
                   title="Table 4 — Cash Flow Statement & Balance Sheet Summary (Base Case; Balance Check = 0.00 Every Period)",
                   source_note="Alphabet FY2025 10-K, Q3 2026 10-Q; Cash Flow Statement & Balance Sheet tabs [ASSUMPTION].")

    add_heading_bar(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body(doc, "Our integrated workbook evaluates all three scenarios via a single Case selector (Scenarios!B4), preserving exact Balance Sheet balance (0.00) and Cash tie-out (0.00) across Bear, Base, and Bull runs:")
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "20%", "$559.8B", "$749.7B (8.7%)", "32.8%", "$220.2B", "$162.50", "$210.80 ($211)", "-23.3%"],
        ["Base Case (Case = 2)", "60%", "$599.3B", "$955.4B (13.8%)", "36.5%", "$331.8B", "$264.02", "$280.73 ($281)", "+2.1%"],
        ["Bull Case (Case = 3)", "20%", "$626.8B", "$1,140.3B (17.7%)", "40.1%", "$434.9B", "$359.12", "$347.98 ($348)", "+26.6%"],
        ["Prob.-Weighted EV", "100%", "—", "—", "—", "—", "—", "$280.20", "+1.9%"],
    ]
    add_data_table(doc, ["Scenario", "Prob.", "FY27E Rev", "FY31E Rev (CAGR)", "FY31E EBIT%", "FY31E FCF", "DCF Perp", "Blended Target", "Return"],
                   sc_tbl_rows, bold_rows=[1, 3], hl_rows=[1, 3], font_size=7.5,
                   title="Table 5 — Bear / Base / Bull Full-Model Scenario Outputs [ASSUMPTION]",
                   source_note="Alphabet Financial Model (`Scenarios` & `Valuation Summary` tabs evaluated across Case = 1, 2, 3).")
    add_chart(doc, "chart_15_scenario_comparison.png",
              "Figure 14 — Bear / Base / Bull Revenue Trajectory & Probability-Weighted Target Prices",
              "Alphabet Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].", width_in=5.90)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    add_body(doc, "We value Alphabet using four complementary institutional methodologies—Perpetuity Growth DCF (40% weight), Exit EV/EBITDA Multiple DCF (15% weight), Mega-Cap Comparable Companies (25% weight), and FY2027E Sum-of-the-Parts (20% weight)—arriving at a blended 12-month Price Target of $281.00 (unrounded $280.73, +2.2% vs. $274.96) and a standardized HOLD rating.")

    add_heading_bar(doc, "4.1 WACC Build (3-Tranche Gross Capitalization: E + D + P)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX Nov 27, 2026)", fmt_pct(ws_w["C5"].value, 2), "Yahoo Finance (^TNX = 4.936%)"],
        ["Blume-Adjusted 5Y Monthly Equity Beta", f"{ws_w['C6'].value:.2f}", "0.67 × 1.226 raw + 0.33 × 1.0 [ASSUMPTION]"],
        ["Equity Risk Premium (US Implied ERP)", fmt_pct(ws_w["C7"].value, 2), "Institutional ERP in ~4.9% Rf regime [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_pct(ws_w["C8"].value, 2), "Weight: 95.97% ($3,458.4B Diluted Mkt Cap)"],
        ["Pre-Tax / After-Tax Cost of Debt (21% Marginal Tax)", f"{ws_w['C11'].value*100:.2f}% / {ws_w['C13'].value*100:.2f}%", "Weight: 3.50% ($126.1B Q3'26 Gross Debt)"],
        ["Cost of Preferred Stock (6.25% Conv., Non-Tax-Ded.)", fmt_pct(ws_w["C16"].value, 2), "Weight: 0.53% ($19.25B Liquidation Pref.)"],
        ["Weighted Average Cost of Capital (WACC)", fmt_pct(ws_w["C30"].value, 2), "3-Tranche Gross Cap Sum = 100.00% (NCI in Bridge)"],
    ]
    add_data_table(doc, ["WACC Component", "Value", "Source / Weighting Basis"], wacc_rows, col_widths=[3.1, 1.3, 2.6],
                   bold_rows=[3, 6], hl_rows=[6], font_size=8.0,
                   title="Table 6 — 3-Tranche Gross-Capitalization WACC Construction",
                   source_note="Alphabet Financial Model (`WACC` tab); Q3 2026 10-Q Notes 6 & 11; Yahoo Finance (Nov 27, 2026).")

    add_heading_bar(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities", level=2)
    add_body(doc, "Our primary DCF discounts five explicit forward years (FY2027E–FY2031E, starting January 1, 2027) on a mid-year basis (t = 0.5..4.5) at 10.16% WACC, retaining Stock-Based Compensation strictly as a real cash-equivalent operating expense. Explicit PV of UFCF equals $564.4B ($26.8B FY27E ramping to $272.7B FY31E), while Perpetuity Terminal Value (g = 3.00%, mid-year t = 4.5 discounting) contributes $2,536.2B (81.8% of Enterprise Value, implying 8.5x FY31E EBITDA). We explicitly retain our fundamental 10.16% WACC and 3.00% terminal growth without tuning assumptions to force TV/EV inside the 50%–70% mature-company diagnostic band: the 81.8% TV weight authentically reflects Alphabet's ~$373B front-loaded FY27E–FY28E AI CapEx wave. Cross-checking via an Exit Multiple TV (13.5x FY31E EBITDA of $459.5B, discounted strictly at end-of-year N = 5.0) yields $366.36/share (+33.2%).")

    # Table 7: DCF UFCF & Equity Bridge
    dcf_u_hdrs = ["DCF Explicit UFCF & Valuation Bridge ($M)"] + [ws_d.cell(26, c).value for c in range(3, 8)]
    dcf_u_rows = [
        ["Total Revenue"] + [fmt_curr(ws_d.cell(27, c).value) for c in range(3, 8)],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_curr(ws_d.cell(28, c).value) for c in range(3, 8)],
        ["NOPAT (19.0% Cash Tax Rate)"] + [fmt_curr(ws_d.cell(31, c).value) for c in range(3, 8)],
        ["Plus: Total D&A"] + [fmt_curr(ws_d.cell(32, c).value) for c in range(3, 8)],
        ["Less: Capital Expenditures"] + [fmt_curr(ws_d.cell(33, c).value) for c in range(3, 8)],
        ["Less: Change in Net Working Capital"] + [fmt_curr(ws_d.cell(34, c).value) for c in range(3, 8)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_curr(ws_d.cell(35, c).value) for c in range(3, 8)],
        ["Mid-Year Discount Factor (@ 10.16% WACC)"] + [f"{ws_d.cell(39, c).value:.4f}" for c in range(3, 8)],
        ["Present Value of Explicit UFCF"] + [fmt_curr(ws_d.cell(40, c).value) for c in range(3, 8)],
    ]
    add_data_table(doc, dcf_u_hdrs, dcf_u_rows, bold_rows=[2, 6, 8], hl_rows=[6, 8], font_size=7.8,
                   title="Table 7 — Base Case 5-Year Explicit Unlevered Free Cash Flow Schedule ($M)",
                   source_note="Alphabet Financial Model (`DCF` tab, linked live to `Income Statement`, `Cash Flow Statement`, `Balance Sheet`) [ASSUMPTION].")

    bridge_rows = [
        ["PV of Explicit 5-Year UFCF (FY27E–FY31E)", fmt_curr(ws_d["C43"].value), fmt_curr(ws_d["C43"].value)],
        ["PV of Terminal Value (Perp: t=4.5 @ 3.00% | Exit: t=5.0 @ 13.5x)", fmt_curr(ws_d["C45"].value), fmt_curr(ws_d["C64"].value)],
        ["Implied Enterprise Value ($M)", fmt_curr(ws_d["C46"].value), fmt_curr(ws_d["C65"].value)],
        ["Less: Gross Debt ($126.1B), Preferred ($19.3B) & NCI ($6.9B)", fmt_curr(ws_d["C49"].value + ws_d["C50"].value + ws_d["C51"].value), fmt_curr(ws_d["C49"].value + ws_d["C50"].value + ws_d["C51"].value)],
        ["Plus: Cash & Marketable Securities (incl. $75.2B SpaceX)", fmt_curr(ws_d["C52"].value), fmt_curr(ws_d["C52"].value)],
        ["Plus: Non-Marketable Equity ($135.2B) Less Equity DTL ($27.8B)", fmt_curr(ws_d["C53"].value + ws_d["C54"].value), fmt_curr(ws_d["C53"].value + ws_d["C54"].value)],
        ["Implied Equity Value ($M)", fmt_curr(ws_d["C55"].value), fmt_curr(ws_d["C67"].value)],
        ["Fully Diluted Shares (12,294M Basic + 284M RSUs)", "12,578", "12,578"],
        ["Implied Share Price ($/share)", fmt_price(dcf_perp), fmt_price(dcf_exit)],
        ["Implied Upside / (Downside) vs. $274.96", fmt_pct(ws_d["C58"].value), fmt_pct(ws_d["C69"].value)],
    ]
    add_data_table(doc, ["Enterprise-to-Equity Valuation Bridge ($M)", "Perpetuity Growth", "Exit Multiple (13.5x)"],
                   bridge_rows, col_widths=[3.8, 1.6, 1.6], bold_rows=[2, 6, 8, 9], hl_rows=[8], font_size=8.0,
                   title="Table 8 — DCF Enterprise Value to Implied Share Price Bridge (as of Q3 2026 10-Q)",
                   source_note="Alphabet Financial Model (`DCF` tab) & Q3 2026 10-Q. ASC 842 operating leases excluded from debt (rent expensed in UFCF).")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 15 — DCF Valuation Waterfall Bridge: Enterprise Value to Equity Value ($264.02/share)",
              "Alphabet Financial Model (`DCF` tab) & Q3 2026 Form 10-Q.", width_in=5.85)

    # Table 9: 5x5 Sensitivity Matrix
    s_hdrs = ["WACC \\ Terminal g"] + [fmt_pct(ws_d.cell(73, c).value, 2) for c in range(3, 8)]
    s_rows = []
    for r in range(74, 79):
        row_s = [fmt_pct(ws_d.cell(r, 2).value, 2)] + [fmt_price(ws_d.cell(r, c).value) for c in range(3, 8)]
        s_rows.append(row_s)
    add_data_table(doc, s_hdrs, s_rows, bold_rows=[2], hl_rows=[2], font_size=8.2,
                   title="Table 9 — DCF Perpetuity 5×5 Sensitivity Matrix ($/share; Live SUMPRODUCT Center = $264.02)",
                   source_note="Alphabet Financial Model (`DCF` tab rows 73–78) [ASSUMPTION].")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 — DCF Perpetuity Growth 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)",
              "Alphabet Financial Model (`DCF` tab live SUMPRODUCT grid) [ASSUMPTION].", width_in=5.65)

    add_heading_bar(doc, "4.3 Comparable Company Analysis (7 Mega-Cap Tech & Cloud Peers)", level=2)
    add_body(doc, "Following the November 2026 tech multiple compression, our 7-peer mega-cap group trades at a median 16.0x LTM EV/EBITDA, 4.9x NTM EV/Revenue, and 17.7x NTM P/E. Alphabet trades at 17.4x LTM EV/EBITDA and 21.1x our conservative FY2027E GAAP EPS ($13.02; 18.0x Street consensus EPS of $15.30), sitting slightly above peer medians. Blending 50% EV/EBITDA ($230.53 / $254.05 / $271.83) and 50% NTM P/E ($168.58 / $230.41 / $283.79) produces a Trading Comps range of $199.56 – $242.23 – $277.81/share (-11.9% at median).")

    c_hdrs = ["Company", "Price", "EV ($B)", "LTM Rev", "YoY Gr", "EBITDA%", "EV/LTM Rev", "EV/EBITDA", "NTM P/E"]
    c_rows = []
    for r in [5, 6, 7, 8, 9, 10, 11, 13, 15, 16, 17, 18, 19]:
        nm = str(ws_c.cell(r, 1).value).replace(" Corporation", "").replace(", Inc.", "").replace(" Inc.", "")
        px = fmt_price(ws_c.cell(r, 2).value) if r <= 13 else "—"
        evb = f"${ws_c.cell(r, 6).value/1e3:,.0f}B" if r <= 13 else "—"
        rvb = f"${ws_c.cell(r, 7).value/1e3:,.0f}B" if r <= 13 else "—"
        c_rows.append([
            nm, px, evb, rvb,
            fmt_pct(ws_c.cell(r, 9).value), fmt_pct(ws_c.cell(r, 12).value),
            fmt_mult(ws_c.cell(r, 13).value), fmt_mult(ws_c.cell(r, 15).value), fmt_mult(ws_c.cell(r, 16).value)
        ])
    add_data_table(doc, c_hdrs, c_rows, bold_rows=[7, 10], hl_rows=[7, 10], font_size=7.4,
                   title="Table 10 — Comparable Company Valuation & Operating Benchmarks (as of November 27, 2026)",
                   source_note="Yahoo Finance (Nov 27, 2026) & SEC filings; `Comparable Companies` tab (statistics exclude target GOOGL).")

    add_chart(doc, "chart_30_peer_multiples_comparison.png",
              "Figure 17 — Comparable Companies Trading Multiples (EV/LTM EBITDA & NTM P/E)",
              "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.", width_in=5.90)

    add_heading_bar(doc, "4.4 Sum-of-the-Parts (SOTP) Valuation & Multi-Method Reconciliation", level=2)
    add_body(doc, "An FY2027E Sum-of-the-Parts cross-check highlights why Alphabet's conglomerate assets provide strong downside support: valuing Search ($1.83T at 6.5x FY27E Rev), YouTube ($375B at 7.5x Ad Rev), Network & Subscriptions/Devices ($254B at 2.8x Rev), Google Cloud + Wiz ($1.27T at 20.0x FY27E EBIT of $63.5B), Waymo ($85B direct), less Alphabet-level DeepMind/Corporate (-$288B at 10x), plus our $220.2B net cash & SpaceX/Anthropic equity bridge yields $298.06/share (+8.4% upside; range $251.88–$345.03).")

    sotp_t_rows = []
    for r in range(6, 12):
        basis = ws_v.cell(r, 3).value
        met = fmt_curr(ws_v.cell(r, 2).value) if basis != "Direct ($M)" else "Direct"
        bm = fmt_curr(ws_v.cell(r, 5).value) if basis == "Direct ($M)" else fmt_mult(ws_v.cell(r, 5).value)
        sotp_t_rows.append([ws_v.cell(r, 1).value, met, basis, bm, fmt_curr(ws_v.cell(r, 7).value), fmt_price(ws_v.cell(r, 8).value)])
    sotp_t_rows.append(["SOTP Operating Enterprise Value", "—", "—", "—", fmt_curr(ws_v["G12"].value), fmt_price(ws_v["H12"].value)])
    sotp_t_rows.append(["Plus: Net Cash & SpaceX/Anthropic Bridge (net DTL)", "—", "Q3'26A BS", "Exact", fmt_curr(ws_v["G13"].value), fmt_price(ws_v["H13"].value)])
    sotp_t_rows.append(["SOTP Implied Equity Value & Share Price", "—", "—", "—", fmt_curr(ws_v["G14"].value), fmt_price(ws_v["H14"].value)])
    add_data_table(doc, ["Segment / Asset", "FY27E Metric", "Basis", "Base Mult", "Base Value ($M)", "Base $/Share"],
                   sotp_t_rows, bold_rows=[6, 8], hl_rows=[8], font_size=7.8,
                   title="Table 11 — Sum-of-the-Parts (SOTP) Valuation Cross-Check (FY2027E Basis)",
                   source_note="Alphabet Financial Model (`Valuation Summary` tab) [ASSUMPTION].")

    add_chart(doc, "chart_31_sotp_valuation_breakdown.png",
              "Figure 18 — Sum-of-the-Parts (SOTP) Implied Value per Share Breakdown ($298.06/share Base)",
              "Alphabet Financial Model (`Valuation Summary` SOTP tab) [ASSUMPTION].", width_in=5.85)

    # Table 12: Blended Reconciliation Table
    rec_rows = []
    for r in range(19, 24):
        rec_rows.append([
            ws_v.cell(r, 1).value, fmt_price(ws_v.cell(r, 2).value), fmt_price(ws_v.cell(r, 3).value),
            fmt_price(ws_v.cell(r, 4).value), fmt_pct(ws_v.cell(r, 5).value, 0),
            fmt_price(ws_v.cell(r, 6).value), fmt_pct(ws_v.cell(r, 7).value)
        ])
    add_data_table(doc, ["Valuation Methodology", "Low", "Base", "High", "Weight", "Wtd Base", "Return"],
                   rec_rows, bold_rows=[4], hl_rows=[4], font_size=7.8,
                   title="Table 12 — Multi-Methodology Valuation Reconciliation (12M Rounded Price Target: $281.00 | HOLD)",
                   source_note="Alphabet Financial Model (`Valuation Summary` tab). Precedent M&A assigned 0% weight (not applicable at $3.4T scale).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 — Alphabet Inc. (GOOGL) Valuation Football Field ($274.96 Current vs. $281.00 Target)",
              "Alphabet Financial Model (`Valuation Summary` tab) & Yahoo Finance (Nov 27, 2026).", width_in=5.90)

    add_heading_bar(doc, "4.5 Key Catalysts & Rating Triggers (Next 12–18 Months)", level=2)
    cats = [
        "**Q4 2026 Earnings & FY2027 CapEx Guidance (Early Feb 2027):** Confirmation of FY2027 CapEx plateauing <=$200B alongside >50% Cloud growth and >35% Cloud margin is the primary catalyst to unlock FCF inflection and upgrade GOOGL to BUY ($315+).",
        "**AI Mode Search Monetization & Gemini 4 Rollout (H1 2027):** Re-acceleration of Search & Other revenue growth above 14% YoY would confirm AI Mode commercial parity and alleviate AI disruption fears.",
        "**DOJ Search Appeal & Apple Safari ISA Renewal (2027):** Appellate affirmation rejecting structural remedies and stable annual Safari distribution terms would remove lingering antitrust risk.",
        "**SpaceX ($75.2B) & Anthropic Public Equity Monetization (2027):** Orderly post-IPO monetization could fund tens of billions of AI CapEx non-dilutively and accelerate buyback resumption.",
        "**Waymo 1M+ Weekly Paid Rides & Tokyo/London Launch (2027):** Scaling commercial driverless operations while narrowing Other Bets losses crystallizes standalone SOTP value ($85B–$120B+).",
    ]
    for c_txt in cats:
        add_bullet(doc, c_txt, symbol="▪")

    # =========================================================================
    # APPENDIX A: EXTENDED CAPITAL STRUCTURE & DEBT FOOTNOTE SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: CAPITAL STRUCTURE, DEBT & OFF-BALANCE-SHEET COMMITMENTS", level=1)
    add_body(doc, "As of September 30, 2026 (Q3 2026 Form 10-Q, Notes 6, 10 & 11), Alphabet's capital structure underwent a historic transformation to finance ~$200B/year AI infrastructure CapEx and $35.4B of M&A (Wiz + Intersect):")
    cap_rows = [
        ["2020 & 2025 USD Senior Notes (due 2027–2075)", "$31,500", "0.80%–5.70% coupon; fixed-rate"],
        ["2025 & 2026 Euro Senior Notes (due 2028–2064)", "$25,285", "2.38%–4.80% coupon (excl. €6B Nov 5, 2026 8-K raise)"],
        ["2026 USD Senior Notes (due 2028–2066)", "$45,000", "3.70%–6.50% coupon; Q3 avg 5.55%, 15Y maturity"],
        ["2026 GBP Sterling Notes (due 2029–2126 — 100Y Tranche)", "$7,287", "4.13%–6.13% coupon incl. 6.125% century bond due 2126"],
        ["2026 CAD, AUD, CHF, JPY Notes & Other Debt (incl. Intersect)", "$18,413", "Multi-currency global issuance (excl. C$6B Nov 24, 2026 8-K)"],
        ["Total Face Value / Carrying Value of Debt (Sep 30, 2026)", "$127,485 / $126,118", "$125,102M LT carrying + $1,016M current portion"],
        ["Series A & B 6.25% Mandatory Convertible Preferred (GOOGM/N)", "$19,250 / $18,023", "385M depositary shs; mandatory conversion May 15, 2029; $532.67/$527.80 cap"],
        ["Off-Balance-Sheet Material Purchase Commitments", "$924,400", "$802.1B multi-year tech infra/energy/content ($213.4B <12M)"],
        ["Uncommenced Data Center & Energy Leases (2026–2031)", "$130,500", "1–26 year non-cancelable terms; plus $21.9B equity funding commitments"],
    ]
    add_data_table(doc, ["Capital / Commitment Item", "Amount ($M)", "Key Terms & Primary Source (Q3 2026 10-Q / Nov 2026 8-Ks)"],
                   cap_rows, col_widths=[2.7, 1.3, 3.0], bold_rows=[5, 6], font_size=7.8,
                   title="Table 13 — Alphabet Inc. Debt Schedule, Preferred Stock & Off-Balance-Sheet Commitments",
                   source_note="Alphabet Q3 2026 Form 10-Q (Notes 6, 10 & 11, filed Oct 29, 2026); Forms 8-K filed Nov 5 & Nov 24, 2026.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    add_body(doc, "All historical financials, share counts, debt schedules, executive biographies, and regulatory disclosures are sourced directly from Alphabet Inc.'s SEC EDGAR filings (CIK 0001652044) and verified market feeds:", size=9.0)

    sources = [
        ("Alphabet Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; filed Oct 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1652044/000165204426000084/goog-20260930.htm"),
        ("Alphabet FY2025 Form 10-K (Period Ended Dec 31, 2025; filed Feb 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1652044/000165204426000018/goog-20251231.htm"),
        ("Alphabet FY2024 Form 10-K (Period Ended Dec 31, 2024; filed Feb 5, 2025)", "https://www.sec.gov/Archives/edgar/data/1652044/000165204425000014/goog-20241231.htm"),
        ("Alphabet 2026 Definitive Proxy Statement (DEF 14A; filed Apr 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1652044/000130817926000342/goog-20260424.htm"),
        ("Alphabet Form 8-K — €6 Billion Euro Senior Notes Offering (filed Nov 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1652044/000119312526449835/d174184d8k.htm"),
        ("Alphabet Form 8-K — C$6 Billion Canadian Dollar Senior Notes Offering (filed Nov 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1652044/000119312526475973/d91615d8k.htm"),
        ("Alphabet Q3 2026 Earnings Call Transcript (Oct 28, 2026)", "https://s206.q4cdn.com/479360582/files/doc_events/2026/Oct/28/2026_Q3_Earnings_Transcript.pdf"),
        ("European Commission Press Release IP/26/333 — Unconditional Approval of Google/Wiz (Feb 10, 2026)", "https://ec.europa.eu/commission/presscorner/detail/pt/ip_26_333"),
        ("DOJ Ad Tech Antitrust Remedies Ruling Summary — Judge Brinkema 106-Page Opinion (Sep 18, 2026)", "https://corp-intl.com/news/us-judge-orders-six-year-antitrust-monitor-over-google-ad-te"),
        ("Waymo Commercial Fleet & 15-City Deployment Fact Sheet (Nov 26, 2026)", "https://futuresearch.ai/fact-sheets/waymo/"),
    ]
    for title_s, url_s in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title_s, url_s)
    add_bullet(doc, "Market Data Feed: Yahoo Finance (`yfinance`, accessed Nov 28, 2026) for GOOGL closing price ($274.96 on Nov 27, 2026), 3Y daily prices, 10Y Treasury yield (`^TNX` = 4.936%), and peer comparable metrics (MSFT, META, AMZN, AAPL, NFLX, ORCL, NVDA).", size=8.8)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external publication, client distribution, or trade execution without independent verification and supervisory sign-off by a qualified human equity research analyst.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security (including Alphabet Inc. Class A `GOOGL`, Class C `GOOG`, Series A/B Preferred `GOOGM`/`GOOGN`, or any comparable peer security). Investors should consult registered financial advisors and review primary SEC filings independently.",
        "**Assumptions, GAAP/Non-GAAP & Unsourced Data Disclosure:** All forward-looking financial projections, WACC inputs, terminal growth rates, SOTP multiples, and market sizing estimates are explicitly tagged `[ASSUMPTION]` and reflect analytical judgment subject to substantial uncertainty. Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. Where primary SEC filings do not disclose granular private data (e.g., Waymo standalone P&L, OpenAI/Perplexity financials, or customer cohorts), figures are explicitly tagged `[ASSUMPTION]` or omitted rather than fabricated.",
        "**Model Integrity & Verification:** All quantitative tables and charts in this report are extracted programmatically from the LibreOffice-recalculated Excel workbook `GOOGL_Financial_Model_2026-11-28.xlsx` (verified via `scripts/recalc_xlsx.py` with 0 formula errors and 0 uncached formulas, and `.agents/skills/dcf-model/scripts/validate_dcf.py` with status `PASS`).",
        "**Rating Scale Definition:** Standardized 12-month total expected return thresholds: **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), **SELL** (`<= -10.0%`).",
    ]
    for d_txt in disc_items:
        add_bullet(doc, d_txt, symbol="▪", size=8.6, space_after=3.5)

    # Analyst Review Sign-Off Box
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Completion Date", "November 28, 2026"],
        ["Distribution Status", "INTERNAL DRAFT ONLY — DO NOT DISTRIBUTE EXTERNALLY"],
    ]
    add_data_table(doc, ["Review Governance Field", "Status / Attribution"], sign_rows, col_widths=[2.6, 4.4],
                   bold_rows=[3], hl_rows=[3], font_size=8.5, title="Table 14 — Internal Research Review & Compliance Sign-Off")

    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
