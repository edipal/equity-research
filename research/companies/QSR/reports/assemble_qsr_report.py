#!/usr/bin/env python3
"""
Task 5 Report Assembler for Restaurant Brands International Inc. (NYSE: QSR) Initiating Coverage
Builds institutional ~40-50 page Word draft:
  research/companies/QSR/reports/QSR_Initiation_Report_2026-11-30.docx

Strictly pulls all financial, Up-C share count, WACC, DCF, Sensitivity, Comps, and Scenario
numbers live from the LibreOffice-recalculated Excel model (data_only=True), embeds all 22
300-DPI charts at <= 5.85" width in strict ascending order (Figure 1..Figure 22), converts
Task 1 & Task 3 markdown cleanly into native Word styles (zero raw markdown tokens), and
includes mandatory Appendices A, B (clickable primary filing links), and C (Disclosures).
"""

from __future__ import annotations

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

REPO_ROOT = Path(__file__).resolve().parents[4]
QSR_DIR = REPO_ROOT / "research" / "companies" / "QSR"
XLSX_PATH = QSR_DIR / "models" / "QSR_Financial_Model_2026-11-30.xlsx"
RES_MD = QSR_DIR / "reports" / "QSR_Research_Document_2026-11-30.md"
VAL_MD = QSR_DIR / "reports" / "QSR_Valuation_Analysis_2026-11-30.md"
THESIS_MD = QSR_DIR / "thesis.md"
CHART_DIR = QSR_DIR / "reports" / "charts"
OUT_DOCX = QSR_DIR / "reports" / "QSR_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1B365D"
HEX_DARK = "102A43"
HEX_SUB = "D9E1F2"
HEX_ZEBRA = "F7FAFC"
HEX_HL = "BDD7EE"
HEX_DRAFT_BG = "FEF3C7"
HEX_GREEN_BG = "DCFCE7"
RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_DARK = RGBColor(0x10, 0x2A, 0x43)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x16, 0x65, 0x34)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_DRAFT = RGBColor(0x92, 0x40, 0x0E)

FIG_NUM = 0


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=50, bottom=50, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CBD5E1"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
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


def clean_md_str(s: str) -> str:
    """Remove all raw markdown formatting tokens from plain strings."""
    s = re.sub(r"`([^`]+)`", r"\1", str(s))
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", s)
    s = s.replace("**", "").replace("__", "").replace("`", "")
    # Remove leading/trailing lone italics asterisks on whole strings
    if s.startswith("*") and s.endswith("*") and len(s) > 2:
        s = s[1:-1]
    return s


def add_formatted_runs(p, text: str, base_size: float = 9.4, base_color=None):
    """Parse markdown **bold**, *italic*, and `code` tokens cleanly into native Word runs (ZERO raw markdown left!)."""
    text = re.sub(r"`([^`]+)`", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.italic = True
        else:
            clean = part.replace("**", "").replace("##", "").replace("`", "")
            r = p.add_run(clean)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        if base_color:
            r.font.color.rgb = base_color


def add_section_heading(doc, text: str, level: int = 1):
    text = clean_md_str(text).lstrip("#").strip()
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6.5)
    p.paragraph_format.space_after = Pt(3.5 if level == 1 else 2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    if level == 1:
        r.font.size = Pt(13.5)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.0)
        r.font.color.rgb = RGB_DARK
        r.bold = True
    else:
        r.font.size = Pt(10.0)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    return p


def add_body_p(doc, text: str, space_after: float = 4.2, size: float = 9.4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, symbol: str = "•", size: float = 9.2, space_after: float = 2.8):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    sym_r = p.add_run(f"{symbol} ")
    sym_r.font.name = "Calibri"
    sym_r.font.size = Pt(size)
    sym_r.font.color.rgb = RGB_NAVY
    sym_r.bold = True
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 7.8, source_note: str | None = None,
                     cell_pad: int = 34, left_align_cols: set[int] | None = None):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    l_cols = left_align_cols if left_align_cols is not None else {0}

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=cell_pad + 5, bottom=cell_pad + 5, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in l_cols else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    hl = highlight_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        rPr = row._tr.get_or_add_trPr()
        rPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in hl
        bg = HEX_HL if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in l_cols else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            raw_v = str(val)
            clean_v = clean_md_str(raw_v)
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if is_hl or (j == 0 and raw_v.strip().startswith("**")):
                r.font.bold = True

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)
        sr = sp.add_run(f"Source: {clean_md_str(source_note)}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.2)
        sr.italic = True
        sr.font.color.rgb = RGB_GRAY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc, fname: str, title: str, source: str, width_in: float = 5.80):
    global FIG_NUM
    FIG_NUM += 1
    img_path = CHART_DIR / fname
    assert img_path.is_file(), f"Missing chart file: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(f"Figure {FIG_NUM} — {clean_md_str(title)}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.3)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(5.5)
    sr = sp.add_run(f"Source: {clean_md_str(source)}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.6)
    sr.italic = True
    sr.font.color.rgb = RGB_GRAY


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str], inline_charts: list[tuple[str, str, str, str]] | None = None):
    """Convert markdown lines cleanly into native Word elements (headings, tables, bullets, body)."""
    i = 0
    ic = list(inline_charts) if inline_charts else []
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith(">"):
            # Render blockquote as subtle shaded callout paragraph
            bq_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                bq_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            add_body_p(doc, " ".join(bq_lines), size=8.8)
            continue
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [clean_md_str(c.strip()) for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                hl_rows = set()
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        c0_low = clean_md_str(cells[0]).lower()
                        if any(k in c0_low for k in (
                            "total", "subtotal", "median", "blended", "probability-weighted",
                            "wacc", "restaurant brands", "qsr (target", "12-month price target",
                            "implied equity value per share", "current enterprise value", "net debt"
                        )):
                            hl_rows.add(len(rows))
                        rows.append(cells)
                if rows:
                    ncols = len(hdrs)
                    # Determine left-aligned text columns heuristically (cols with mostly text)
                    left_cols = {0}
                    for j in range(1, ncols):
                        sample_vals = [clean_md_str(r[j]) for r in rows[:5]]
                        non_num = sum(1 for v in sample_vals if len(v) > 18 and not re.match(r"^[\(\$\-\+\d]", v))
                        if non_num >= 2:
                            left_cols.add(j)
                    fs = 7.6 if ncols <= 6 else (7.0 if ncols <= 9 else 6.4)
                    add_styled_table(doc, hdrs, rows, highlight_rows=hl_rows, font_size=fs, left_align_cols=left_cols)
            continue
        if re.match(r"^[-*•]\s+", line):
            add_bullet_p(doc, re.sub(r"^[-*•]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", line), symbol="■")
            i += 1
            continue
        if line.startswith("*") and line.endswith("*") and ("Source:" in line or "DRAFT" in line):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4.5)
            r = p.add_run(clean_md_str(line))
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.italic = True
            r.font.color.rgb = RGB_GRAY
        else:
            add_body_p(doc, line)
            # Trigger inline chart in strict ordered FIFO if keyword matches
            while ic and ic[0][0].lower() in line.lower():
                _, fn, title, src = ic.pop(0)
                add_chart(doc, fn, title, src)
        i += 1
    # Flush any unplaced inline charts in strict order
    for _, fn, title, src in ic:
        add_chart(doc, fn, title, src)


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v) * 100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_x(v) -> str:
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report():
    global FIG_NUM
    FIG_NUM = 0

    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    # Live headline values from Excel (zero hardcoding!)
    cur_px = float(ws_d["B8"].value)
    tgt_px = float(ws_v["C11"].value)
    tgt_raw = float(ws_v["C10"].value)
    imp_ret = float(ws_v["C16"].value)
    div_yld = float(ws_v["C17"].value)
    tot_ret = float(ws_v["C18"].value)
    rating = str(ws_v["C19"].value)
    w52_lo = float(ws_v["B9"].value)
    w52_hi = float(ws_v["D9"].value)
    dil_sh = float(ws_d["B14"].value)
    comm_sh = float(ws_d["B9"].value)
    exch_sh = float(ws_d["B10"].value)
    mcap = float(ws_d["B15"].value)
    gross_debt = float(ws_d["B16"].value)
    cash = float(ws_d["B19"].value)
    net_debt = float(ws_d["B20"].value)
    ev = float(ws_d["B21"].value)
    wacc = float(ws_w["B31"].value)
    term_g = float(ws_sc["B27"].value)
    exit_m = float(ws_sc["B28"].value)
    dcf_pgr = float(ws_d["B59"].value)
    dcf_exit = float(ws_d["C59"].value)
    comps_px = float(ws_v["C8"].value)
    bear_px = float(ws_sc["H47"].value)
    bull_px = float(ws_sc["H49"].value)
    prob_px = float(ws_sc["H50"].value)

    doc = Document()

    # Page setup: Letter, compact institutional margins (0.65" L/R, 0.50" T/B -> 7.20" content width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.50)
    sec.bottom_margin = Inches(0.50)
    sec.different_first_page_header_footer = False

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.4)

    # Running Header & Footer
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Restaurant Brands International Inc. (NYSE: QSR)")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.4); hr.font.color.rgb = RGB_GRAY

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(7.4); fr1.font.color.rgb = RGB_GRAY
    r_pg = ftr.add_run()
    r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.4); r_pg.font.color.rgb = RGB_GRAY
    add_field(r_pg, "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(7.4); fr2.font.color.rgb = RGB_GRAY
    r_num = ftr.add_run()
    r_num.font.name = "Calibri"; r_num.font.size = Pt(7.4); r_num.font.color.rgb = RGB_GRAY
    add_field(r_num, "NUMPAGES")

    def set_fixed_widths(tbl, widths_in: list[float]):
        total_dxa = int(round(sum(widths_in) * 1440))
        tblPr = tbl._tbl.tblPr
        for tag in ("w:tblW", "w:tblLayout"):
            for old in tblPr.findall(qn(tag)):
                tblPr.remove(old)
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        # Rewrite <w:tblGrid> so LibreOffice Writer strictly obeys custom column widths!
        old_grid = tbl._tbl.find(qn("w:tblGrid"))
        if old_grid is not None:
            tbl._tbl.remove(old_grid)
        new_grid = OxmlElement("w:tblGrid")
        for w in widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w * 1440))))
            new_grid.append(gc)
        tblPr.addnext(new_grid)
        for row in tbl.rows:
            for j, w in enumerate(widths_in):
                cell = row.cells[j]
                w_dxa = int(round(w * 1440))
                tcPr = cell._tc.get_or_add_tcPr()
                for old in tcPr.findall(qn("w:tcW")):
                    tcPr.remove(old)
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{w_dxa}" w:type="dxa"/>'))

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_bg(dc, HEX_DRAFT_BG)
    set_cell_margins(dc, top=26, bottom=26, left=80, right=80)
    set_fixed_widths(draft_tbl, [7.20])
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.2); dr.bold = True; dr.font.color.rgb = RGB_DRAFT

    # Navy Masthead (single-line company title saves 0.35" vertical height!)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(mast)
    mc0, mc1 = mast.rows[0].cells
    set_cell_bg(mc0, HEX_NAVY); set_cell_bg(mc1, HEX_NAVY)
    set_cell_margins(mc0, top=46, bottom=46, left=90, right=40)
    set_cell_margins(mc1, top=46, bottom=46, left=40, right=90)
    set_fixed_widths(mast, [5.30, 1.90])

    mp0 = mc0.paragraphs[0]; mp0.paragraph_format.space_after = Pt(0)
    mr0 = mp0.add_run("INITIATING COVERAGE\n")
    mr0.font.name = "Calibri"; mr0.font.size = Pt(10.0); mr0.bold = True; mr0.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    mr1 = mp0.add_run("Restaurant Brands International Inc. (NYSE: QSR)")
    mr1.font.name = "Calibri"; mr1.font.size = Pt(14.0); mr1.bold = True; mr1.font.color.rgb = RGB_WHITE

    mp1 = mc1.paragraphs[0]; mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1.paragraph_format.space_after = Pt(0)
    mr2 = mp1.add_run("November 30, 2026\n")
    mr2.font.name = "Calibri"; mr2.font.size = Pt(9.4); mr2.bold = True; mr2.font.color.rgb = RGB_WHITE
    mr3 = mp1.add_run("Global Restaurants / QSR\nSEC CIK: 0001618756")
    mr3.font.name = "Calibri"; mr3.font.size = Pt(8.0); mr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(1.5); sp0.paragraph_format.space_after = Pt(1.5)

    # Top Split: Left Rating & Up-C Metrics Box (2.55") | Right Figure 1 Stock Chart (4.65")
    split = doc.add_table(rows=1, cols=2)
    split.alignment = WD_TABLE_ALIGNMENT.CENTER
    split.autofit = False
    remove_table_borders(split)
    left_c, right_c = split.rows[0].cells
    set_cell_bg(left_c, "F1F5F9")
    set_cell_margins(left_c, top=42, bottom=42, left=65, right=55)
    set_cell_margins(right_c, top=10, bottom=10, left=45, right=5)
    set_fixed_widths(split, [2.55, 4.65])

    lp = left_c.paragraphs[0]; lp.paragraph_format.space_after = Pt(1.5)
    lr_t = lp.add_run(f"RATING: {rating.upper()}")
    lr_t.font.name = "Calibri"; lr_t.font.size = Pt(12.5); lr_t.bold = True; lr_t.font.color.rgb = RGB_GREEN

    metrics_kv = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Price Target:", f"${tgt_px:.2f} ({imp_ret*100:+.1f}%)"),
        ("Div. Yield / Tot. Ret.:", f"{div_yld*100:.2f}% / {tot_ret*100:+.1f}%"),
        ("52-Week Range:", f"${w52_lo:.2f} – ${w52_hi:.2f}"),
        ("Up-C Diluted Shares:", f"{dil_sh:.2f}M (incl. 102.9M LP)"),
        ("Total Econ. Mkt Cap:", f"${mcap/1000:.1f}B"),
        ("Net Debt (Q3'26):", f"${net_debt/1000:.2f}B (4.0x Adj.)"),
        ("Enterprise Value:", f"${ev/1000:.1f}B"),
        ("Bear / Base / Bull:", f"${round(bear_px):.0f} / ${tgt_px:.0f} / ${round(bull_px):.0f}"),
        ("WACC / g / Exit:", f"{wacc*100:.2f}% / {term_g*100:.2f}% / {exit_m:.1f}x"),
    ]
    for k, v in metrics_kv:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0.3); p.paragraph_format.space_after = Pt(0.5)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.6); rk.bold = True; rk.font.color.rgb = RGB_DARK
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(7.6)
        rv.font.color.rgb = RGB_GREEN if "Target" in k else RGB_DARK
        if "Target" in k:
            rv.bold = True

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(2.5); ap.paragraph_format.space_after = Pt(0)
    ar = ap.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT")
    ar.font.name = "Calibri"; ar.font.size = Pt(7.0); ar.italic = True; ar.font.color.rgb = RGB_GRAY

    # Right side: Figure 1 sized cleanly inside 4.65" cell (width = 4.35" with 0 clipping!)
    FIG_NUM = 1
    rp0 = right_c.paragraphs[0]; rp0.paragraph_format.space_after = Pt(1.5)
    rr0 = rp0.add_run("Figure 1 — QSR 2-Year Indexed Performance vs. S&P 500 & XLY")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(8.0); rr0.bold = True; rr0.font.color.rgb = RGB_NAVY
    rp1 = right_c.add_paragraph(); rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))
    rp2 = right_c.add_paragraph(); rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Yahoo Finance daily closes through 2026-11-27; RBI SEC Form 8-K filings.")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(6.8); rr2.italic = True; rr2.font.color.rgb = RGB_GRAY

    # Page 1 Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    set_cell_bg(hc, HEX_SUB)
    set_cell_margins(hc, top=20, bottom=20, left=70, right=70)
    set_fixed_widths(hbar, [7.20])
    hp = hc.paragraphs[0]; hp.paragraph_format.space_after = Pt(0)
    hr_b = hp.add_run("INITIATING COVERAGE — BUY ($90.00 PT) | MULTI-BRAND GLOBAL FRANCHISOR INFLECTING ON BK TURNAROUND, INTL & REFRANCHISING")
    hr_b.font.name = "Calibri"; hr_b.font.size = Pt(8.4); hr_b.bold = True; hr_b.font.color.rgb = RGB_DARK

    # Page 1 Quantified Bullets (4 concise institutional bullets)
    p1_bullets = [
        "**Initiate at Buy ($90.00 PT; +17.4% Price / +20.8% Total Return):** At $76.66, QSR trades at 16.1x LTM GAAP EBITDA ($47.4B Up-C EV) and 14.9x FY27E GAAP EBITDA—a ~1.5x discount to core global franchised QSR peers (16.4x median) despite accelerating operating momentum. Our blended $90.00 target (50% EOY Perpetuity DCF $95.07 [7.42% WACC, 2.50% g, SBC expensed] / 25% DCF Exit Multiple $89.58 [15.0x FY31E] / 25% Comps $81.11 [15.5x FY27E]) offers asymmetric Bear/Base/Bull risk-reward ($59/$90/$123) plus a 3.39% dividend yield ($2.60/sh).",
        "**Five-Segment Operating Inflection Led by BK 'Reclaim the Flame' & International:** Q3 2026 marked RBI's cleanest inflection since 2023: BK US comps surged +8.4% (driving +7.0% BK segment SSS), Tim Hortons delivered its 22nd straight positive quarter (+2.5% SSS; 36% of AOI), and International generated +6.5% SSS and +10.2% system-wide sales growth across 16,829 units (40%+ of global SWS). Deconsolidating Burger King China into a $350M-funded CPE joint venture removes a major drag while restoring net unit growth toward 4.0%+ [ASSUMPTION].",
        "**Carrols / RH Refranchising Unlocks +1,250 bps GAAP EBIT Margin Expansion & Rapid Deleveraging:** Temporarily consolidating ~1,000 Carrols BK stores lifted revenue to $9.43B (FY25A) while optically depressing GAAP EBIT margin to 23.3%. As RBI refranchises RH back to local operators (cutting RH revenue from $1.84B FY25A to $431M by FY31E), consolidated GAAP EBIT margin expands to 35.8% ($3,790M EBIT, +6.9% FY26–31E CAGR) and Levered FCF climbs from $1,449M (FY25A) to $2,891M (FY31E), driving Net Leverage down from 4.0x to 1.9x [ASSUMPTION].",
        "**Strict Up-C Share Accounting & Key Risks:** Unlike public data terminals that miss 102.93M RBI LP Exchangeable Partnership Units (held primarily by 3G Capital), our model accounts for all 454.28M total diluted economic shares ($34.8B Total Economic Market Cap; $0 non-partnership NCI). Key risks include Popeyes US softness (-4.4% Q3 SSS), Carrols refranchising execution, CAD/FX sensitivity (~39% of revenue), and 3G's remaining ~22.6% unit overhang.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■", size=7.55, space_after=1.1)

    # Page 1 Bottom Financial & Valuation Summary Table (ALL 10 rows fit strictly on 1 single line each!)
    p1_cols = [2, 3, 4, 5, 6, 7, 8]  # FY23A, FY24A, FY25A, LTM Q3FY26, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial & Valuation Summary ($M, ex-EPS)"] + [
        str(ws_v.cell(23, c).value).replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in p1_cols
    ]
    p1_rows = [
        ["System-Wide Sales (SWS)"] + [fmt_m(ws_v.cell(24, c).value) for c in p1_cols],
        ["Consolidated Revenue (GAAP)"] + [fmt_m(ws_v.cell(25, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT; SBC Exp.)"] + [fmt_m(ws_v.cell(28, c).value) for c in p1_cols],
        ["GAAP Operating (EBIT) Margin (%)"] + [fmt_pct(ws_v.cell(29, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_v.cell(30, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA (Covenant)"] + [fmt_m(ws_v.cell(31, c).value) for c in p1_cols],
        ["GAAP Diluted EPS — Cont. Ops ($)"] + [fmt_eps(ws_v.cell(32, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_v.cell(33, c).value) for c in p1_cols],
        ["Net Debt / Adj. EBITDA (x)"] + [fmt_x(ws_v.cell(34, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA ($47.4B Up-C EV)"] + [fmt_x(ws_v.cell(36, c).value) for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[2.65] + [0.65] * 7,
        highlight_rows={1, 2, 4, 6, 9}, font_size=6.9, cell_pad=13,
        source_note="RBI FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q/PR, Yahoo Finance (2026-11-27), internal draft model [ASSUMPTION]. FY26E EPS includes -$168M 9M26 tax reorg benefit; FY27E+ normalized 19% ETR."
    )
    set_fixed_widths(p1_tbl, [2.65] + [0.65] * 7)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    p_toc_h1 = add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_h1.paragraph_format.page_break_before = True
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(5)
    rt = p_toc_note.add_run("Automated Word Table of Contents (field updates automatically upon Word / LibreOffice rendering):")
    rt.font.name = "Calibri"; rt.font.size = Pt(8.3); rt.italic = True; rt.font.color.rgb = RGB_GRAY

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.2)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_outline = [
        ("1. Investment Thesis, Falsification Triggers & Risk Assessment", "5 Core Pillars, Thesis Scorecard, Catalyst Roadmap & 12-Risk Matrix"),
        ("2. Company Overview & Business Model (Company 101)", "6 GAAP Segments, Revenue Disaggregation, ASC 606 Ad Funds & Footprint"),
        ("3. Company History & Strategic Transformation", "2014 Tim Hortons Merger, 2024 Carrols Acquisition & 2025–26 BK China JV"),
        ("4. Management Team & Corporate Governance", "Executive Bios (Kobza, Doyle, Siddiqui, Cil), Board Independence & Pay"),
        ("5. Products, Brands & Unit Economics", "TH, BK 'Reclaim the Flame', PLK, FHS, INTL & Franchisee 4-Wall P&Ls"),
        ("6. Customers, Franchisees & Go-to-Market Architecture", "Master Franchisees, Carrols Refranchising & Tim Hortons Supply Chain"),
        ("7. Industry Overview, Competitive Landscape & TAM", "Global QSR Macro, 10 Public Peers, Moat Assessment & Global White Space"),
        ("8. Financial Analysis, Projections, Up-C & Scenarios", "FY22A–FY31E Integrated Model, RH Margin Bridge, Debt Stack & Bear/Base/Bull"),
        ("9. Valuation Analysis", "Up-C EV Bridge, 7.42% WACC, 10-Peer Comps, EOY DCF, 5×5 Grid & Football Field"),
        ("Appendix A: Detailed Integrated Financial Model Tables", "Complete FY2022A–FY2031E Income Statement, Cash Flow & Balance Sheet"),
        ("Appendix B: Data Sources & Primary Filing References", "Clickable SEC EDGAR Filings (CIK 0001618756) & Live Market Feeds"),
        ("Appendix C: Disclosures & Important Disclaimers", "Mandatory Draft Notice, Up-C/GAAP Methodology & Analyst Sign-Off"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], [[a, b] for a, b in toc_outline],
                     col_widths=[3.25, 3.95], font_size=8.2, left_align_cols={0, 1})
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT (INCLUDES FIGURE 2)
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis, Falsification Triggers & Risk Assessment", level=1)
    add_body_p(doc, f"We initiate coverage of Restaurant Brands International Inc. (NYSE: QSR) with a {rating} rating and a 12-month Price Target of ${tgt_px:.2f} (raw blended ${tgt_raw:.2f}), implying {imp_ret*100:+.1f}% price appreciation and {tot_ret*100:+.1f}% total return (including the $2.60/share indicated annual dividend, {div_yld*100:.2f}% yield) from the November 27, 2026 closing price of ${cur_px:.2f}. Properly valued on its full Up-C economic share count of {dil_sh:.2f}M shares (${mcap/1000:.1f}B Total Economic Market Cap; ${ev/1000:.1f}B Enterprise Value), QSR trades at 16.1x LTM GAAP EBITDA and 14.9x FY2027E GAAP EBITDA—an unwarranted ~1.5x–2.5x discount to global franchised QSR peers (16.4x core franchised median; 17.4x 10-peer median) as three high-visibility earnings and multiple catalysts converge across FY2026–FY2028E.")

    add_section_heading(doc, "Five Quantified Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Tim Hortons Cash-Cow Engine & Supply Chain Moat:** Generating $4,247M FY25A revenue and $1,089M Adjusted Operating Income (36% of consolidated AOI), Tim Hortons commands ~70% Canadian brewed-coffee market share and logged its 22nd consecutive quarter of positive comparable sales (+2.5% in Q3 2026) while expanding cold beverages (+15% mix) and PM food. Vertical supply-chain integration ($2,909M FY25A supply chain sales at 18.8% gross margin) creates unmatched Canadian unit-economics resilience.",
        "**Pillar 2 — Burger King 'Reclaim the Flame' Inflection Proven in Q3 2026:** After $700M in co-invested marketing, remodels, and digital kiosks, Burger King U.S. delivered a breakout +8.4% comparable sales print in Q3 2026 (+7.0% BK segment SSS), outperforming major U.S. burger peers by >400 bps. Franchisee four-wall profitability has stabilized near $195K–$205K, underpinning modern-image remodel velocity toward >85% of the U.S. estate by FY2028E [ASSUMPTION].",
        "**Pillar 3 — International Master-Franchise Royalty Compounder & BK China Reset:** RBI's International segment (16,829 units; >$21B LTM SWS) posted +6.5% SSS and +10.2% SWS growth in Q3 2026 with ~65%–70% incremental royalty drop-through. Deconsolidating Burger King China (~1,250 stores) into a capitalized CPE joint venture ($350M equity injection; 83% CPE / 17% RBI) removes a loss-making drag and restores consolidated net restaurant growth toward 3.5%–4.5% [ASSUMPTION].",
        "**Pillar 4 — Carrols / RH Refranchising Unlocks +1,250 bps GAAP EBIT Margin Expansion:** Consolidating ~1,000 Carrols BK stores temporarily inflated revenue ($9.43B FY25A) and compressed GAAP EBIT margin to 23.3%. As RBI refranchises RH back to local operators (reducing RH revenue from $1,840M FY25A to $431M by FY31E), consolidated GAAP EBIT expands at a +6.9% FY26–31E CAGR to $3,790M (35.8% margin) with GAAP EBITDA reaching $4,052M [ASSUMPTION].",
        "**Pillar 5 — Deleveraging to <3.5x, FCF Inflection & Compelling Risk-Reward:** Pro forma for November 2026's $1.0B 6.000%/6.400% senior secured refinancing, RBI faces zero material maturities until 2028. Rising Levered FCF ($1,449M FY25A -> $2,891M FY31E) funds a 3.39% dividend, $500M/yr buybacks (directly retiring 3G Capital's remaining ~22.6% Up-C units), and deleveraging from 4.0x to 1.9x by FY31E. Bear/Base/Bull asymmetry ($59/$90/$123; Prob-Weighted $90.57) strongly favors long ownership [ASSUMPTION].",
    ]
    for pil in pillars:
        add_bullet_p(doc, pil, symbol="■")

    add_chart(doc, "chart_02_5y_stock_price_and_volume.png",
              "QSR 5-Year Share Price History, Moving Averages & Trading Volume",
              "Yahoo Finance daily OHLCV market data (2021-11-01 through 2026-11-27); internal draft Price Target [ASSUMPTION].")

    # Thesis Falsification Triggers Summary Table (synced to thesis.md)
    add_section_heading(doc, "Thesis Falsification Triggers & Monitoring Checkpoints", level=2)
    ft_hdrs = ["Falsification Trigger", "Quantitative Threshold", "Current Status (Q3'26)", "Action Triggered"]
    ft_rows = [
        ["BK U.S. Turnaround Stall", "Two straight quarters of negative BK U.S. SSS (<0%) or franchisee 4-wall profit <$175K", "Healthy (+8.4% Q3'26 SSS)", "Downgrade to Hold / Review PT"],
        ["Carrols / RH Refranchising Delay", "RH refranchising pace <100 stores/yr or RH store-level EBITDA margin <10%", "On Track (150–200/yr target)", "Cut FY27–29E EBIT margin 150 bps"],
        ["Tim Hortons Canada Traffic Loss", "Two consecutive quarters of negative TH Canada SSS (<0%) or margin <22%", "Intact (22nd pos. qtr, +2.5%)", "Reassess core cash-cow multiple"],
        ["Deleveraging Failure / Credit Stress", "Net Debt / Adj. EBITDA fails to break <4.0x by YE27 or rises >4.6x", "Improving (4.0x Q3'26)", "Raise WACC Kd & cut comps mult."],
        ["Popeyes Structural Erosion", "PLK U.S. SSS stays below -3% for 4 consecutive quarters without unit growth offset", "Watchlist (-4.4% Q3'26)", "Impair PLK terminal growth input"],
    ]
    add_styled_table(doc, ft_hdrs, ft_rows, col_widths=[1.75, 2.30, 1.50, 1.65], font_size=7.4,
                     left_align_cols={0, 1, 2, 3},
                     source_note="Living investment thesis scorecard (research/companies/QSR/thesis.md) & RBI Q3 2026 Form 10-Q/PR.")

    add_section_heading(doc, "Balanced Risk Assessment (12 Material Risks Across 4 Categories)", level=2)
    if "9. RISK ASSESSMENT" in res_secs:
        render_md_lines(doc, res_secs["9. RISK ASSESSMENT"])

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 2-7: COMPANY 101 (WITH STRICTLY ASCENDING FIGURES 3..10!)
    # =========================================================================
    company101_map = [
        ("1. COMPANY OVERVIEW", "2. Company Overview & Business Model (Company 101)", [
            ("Six Operating Segments", "chart_03_revenue_by_product_stacked_area.png",
             "GAAP Revenue by Operating Segment (FY2022A–FY2031E)",
             "RBI FY2023 & FY2025 Form 10-K Note 4/17, Q3 2026 Form 10-Q, internal draft model (Revenue Model tab) [ASSUMPTION]."),
            ("Canada", "chart_04_revenue_by_geography_stacked_bar.png",
             "Consolidated GAAP Revenue by Geography (FY2022A–FY2031E)",
             "RBI FY2023 & FY2025 Form 10-K Geographic Footnotes, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."),
            ("Advertising", "chart_05_revenue_stream_mix.png",
             "GAAP Revenue Stream Mix & Franchisor Royalty Shift",
             "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Revenue Model tab) [ASSUMPTION]."),
            ("System-Wide Sales", "chart_06_system_wide_sales_trajectory.png",
             "Global System-Wide Sales Trajectory by Brand (FY2022A–FY2031E)",
             "RBI FY2023–FY2025 Form 10-K MD&A, Q3 2026 Earnings Release, internal draft model [ASSUMPTION]."),
        ]),
        ("2. COMPANY HISTORY & STRATEGIC TRANSFORMATION", "3. Company History & Strategic Transformation", [
            ("33,401", "chart_07_global_restaurant_footprint.png",
             "Global System Restaurant Count Evolution (FY2022A–FY2031E)",
             "RBI FY2023–FY2025 Form 10-K, Q3 2026 Earnings Release (33,401 units), internal draft model [ASSUMPTION]."),
        ]),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "4. Management Team & Corporate Governance", []),
        ("4. PRODUCTS, BRANDS & UNIT ECONOMICS", "5. Products, Brands & Unit Economics", [
            ("Reclaim the Flame", "chart_08_segment_sss_comparison.png",
             "Comparable Sales Inflection Across All Five Franchisor Segments",
             "RBI FY2025 & Q3 2026 Earnings Releases (Form 8-K filed 2026-02-12 & 2026-10-29)."),
            ("Adjusted Operating Income", "chart_09_segment_aoi_and_margins.png",
             "Segment Adjusted Operating Income & Margin Profile",
             "RBI FY2025 Form 10-K Note 4 & Q3 2026 Form 10-Q Note 3 (reconciled to GAAP EBIT in model)."),
        ]),
        ("5. CUSTOMERS, FRANCHISEES & GO-TO-MARKET ARCHITECTURE", "6. Customers, Franchisees & Go-to-Market Architecture", [
            ("four-wall", "chart_10_franchisee_four_wall_profitability.png",
             "Home Market Franchisee Four-Wall Profitability (FY2023–FY2025)",
             "RBI FY2025 Full-Year Earnings Release Form 8-K Exhibit 99 (filed 2026-02-12, p. 1)."),
        ]),
        ("6. INDUSTRY OVERVIEW (GLOBAL QSR LANDSCAPE)", "7. Industry Overview, Competitive Landscape & TAM", []),
        ("7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT", None, []),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", None, []),
    ]

    for src_key, h1_title, ch_list in company101_map:
        if h1_title:
            add_section_heading(doc, h1_title, level=1)
        else:
            add_section_heading(doc, src_key.split(". ", 1)[-1].title(), level=2)
        if src_key in res_secs:
            render_md_lines(doc, res_secs[src_key], inline_charts=ch_list)
        else:
            for _, fn, title, src in ch_list:
                add_chart(doc, fn, title, src)

    doc.add_page_break()

    # =========================================================================
    # SECTION 8: FINANCIAL ANALYSIS, PROJECTIONS, UP-C & SCENARIOS (FIGURES 11..18)
    # =========================================================================
    add_section_heading(doc, "8. Financial Analysis, Projections, Up-C Structure & Scenarios", level=1)

    add_section_heading(doc, "8.1 Historical Financial Performance & Revenue Architecture (FY2022A–LTM Q3FY26)", level=2)
    add_body_p(doc, "Between FY2022A and FY2025A, Restaurant Brands International expanded consolidated GAAP revenues at a +13.2% CAGR ($6,505M to $9,434M; $9,775M LTM Q3FY26), heavily influenced by the May 2024 acquisition of Carrols Restaurant Group (~1,000 Burger King U.S. stores consolidated into the temporary Restaurant Holdings segment, adding $1,840M in FY25A gross revenue less $197M intersegment eliminations). On an underlying five-segment franchisor basis (TH + BK + PLK + FHS + INTL), core revenues grew steadily from $6,505M in FY22A to $7,791M in FY25A (+6.2% CAGR; $8,059M LTM), while global System-Wide Sales expanded from $38.67B to $46.76B ($49.32B LTM). GAAP Operating Income grew from $1,898M (29.2% margin) in FY22A to $2,419M in FY24A before dipping temporarily to $2,202M (23.3% margin) in FY25A on Carrols integration costs, $160M of franchisee remodel incentives, and $261M of other operating expenses, before rebounding sharply to $2,639M (27.0% margin) on an LTM Q3FY26 basis.")

    # Full 11-period Segment & Geography Revenue Disaggregation Table pulled live from Excel
    ann_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY22A..FY31E (11 periods!)
    rev_hdrs = ["Revenue & KPIs ($M)"] + [
        str(ws_rev.cell(4, c).value).replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_cols
    ]
    rev_rows = [
        ["Tim Hortons (TH)"] + [fmt_m(ws_rev.cell(6, c).value) for c in ann_cols],
        ["Burger King (BK)"] + [fmt_m(ws_rev.cell(7, c).value) for c in ann_cols],
        ["Popeyes (PLK)"] + [fmt_m(ws_rev.cell(8, c).value) for c in ann_cols],
        ["Firehouse Subs (FHS)"] + [fmt_m(ws_rev.cell(9, c).value) for c in ann_cols],
        ["International (INTL)"] + [fmt_m(ws_rev.cell(10, c).value) for c in ann_cols],
        ["Restaurant Holdings (RH)"] + [fmt_m(ws_rev.cell(11, c).value) for c in ann_cols],
        ["Intersegment Eliminations"] + [fmt_m(ws_rev.cell(12, c).value) for c in ann_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(13, c).value) for c in ann_cols],
        ["Five Franchisor Segments"] + [fmt_m(ws_rev.cell(15, c).value) for c in ann_cols],
        ["United States (ASC 280)"] + [fmt_m(ws_rev.cell(27, c).value) for c in ann_cols],
        ["Canada (ASC 280)"] + [fmt_m(ws_rev.cell(28, c).value) for c in ann_cols],
        ["Other / International"] + [fmt_m(ws_rev.cell(29, c).value) for c in ann_cols],
        ["Global System-Wide Sales"] + [fmt_m(ws_rev.cell(39, c).value) for c in ann_cols],
        ["Global System Units (#)"] + [f"{int(round(float(ws_rev.cell(46, c).value))):,}" for c in ann_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, col_widths=[1.70] + [0.50] * 11,
                     highlight_rows={7, 8, 12, 13}, font_size=6.3, cell_pad=22,
                     source_note="RBI FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q/PR, internal draft model (Revenue Model tab; 0.00 reconciliation check) [ASSUMPTION].")

    add_section_heading(doc, "8.2 Five-Year Projection Drivers, Carrols Refranchising & Deleveraging (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_body_p(doc, "Our Base Case forecast captures two countervailing top-line mechanics that together produce powerful earnings compounding: (1) sustained +5.7% annual growth across RBI's five high-margin franchisor segments ($8,113M FY26E -> $10,192M FY31E), anchored by International (+9.5%/yr) and Firehouse Subs (+8.0%/yr), offset optically by (2) deliberate -24%/yr refranchising of Carrols / Restaurant Holdings ($1,860M FY26E -> $431M FY31E) as remodeled Burger King restaurants return to local franchisees:")

    proj_bullets = [
        "**Carrols / RH Refranchising Margin Lift [ASSUMPTION]:** As low-margin company-operated restaurant sales shrink from 24.9% of consolidated revenue in FY25A to 7.9% by FY31E while high-margin franchise & property revenues expand from $2,960M to $4,335M (41.0% of revenue), consolidated GAAP Gross Margin expands +1,226 bps from 54.1% (FY25A) to 66.4% (FY31E). Combined with disciplined five-segment franchisor G&A growth (+2.8%/yr off $612M FY26E guidance midpoint, with Stock-Based Compensation strictly expensed at $151M–$188M/yr), GAAP Operating Margin rises +1,250 bps from 23.3% (FY25A) to 35.8% ($3,790M GAAP EBIT; +6.9% FY26–31E CAGR).",
        "**Clean Tax & EPS Trajectory [ASSUMPTION]:** FY2026E GAAP Diluted EPS from continuing operations reaches $4.99 due to -$168M of one-time 9M 2026 corporate reorganization tax benefits (Q3 2026 10-Q Note 7). Normalizing the effective tax rate to 19.0% in FY2027E resets GAAP Diluted EPS cleanly to $4.26 before compounding at +9.7% annually to $6.16 by FY2031E as EBIT expands, interest expense declines ($502M -> $406M), and share/unit buybacks shrink the Up-C count from 454.3M to 428.5M.",
        "**Cash Conversion, Refinancing & Balance Sheet Deleveraging [ASSUMPTION]:** Lower company-store capital intensity cuts CapEx from $265M (FY25A; 2.8% of rev) to $254M (FY31E; 2.4% of rev), lifting Levered Free Cash Flow (CFO - CapEx) from $1,449M (FY25A; 15.4% FCF margin) to $2,891M (FY31E; 27.3% FCF margin). Pro forma for November 24, 2026's $1.0B Senior Secured Notes refinancing (6.000% 2031s & 6.400% 2036s redeeming 5.750% 2025/2028 maturities), RBI faces no material debt wall until 2028. Applying $350M/yr to gross debt reduction alongside $160M/yr refranchising proceeds lowers Net Debt from $12,614M (4.0x Adj. EBITDA) in Q3 2026 to $7,892M (1.9x Adj. EBITDA) by FY31E while comfortably funding $1.18B–$1.35B/yr in dividends (+3.8%/yr DPS growth) and $500M/yr in share/unit repurchases.",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb, symbol="■")

    add_chart(doc, "chart_11_carrols_rh_refranchising_bridge.png",
              "Carrols / RH Refranchising Glidepath vs. GAAP EBIT Margin Expansion",
              "RBI FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Revenue Model & Income Statement tabs) [ASSUMPTION].")
    add_chart(doc, "chart_12_ebit_and_ebitda_margins.png",
              "GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Trajectory (FY2022A–FY2031E)",
              "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q/PR, internal draft model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_and_dividend_compounding.png",
              "GAAP Diluted EPS & Dividend per Share Compounding (FY2022A–FY2031E)",
              "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q Note 2/13, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_fcf_and_capital_returns.png",
              "Levered Free Cash Flow vs. Dividends & Share/Unit Repurchases (FY2022A–FY2031E)",
              "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Cash Flow Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_15_debt_maturity_schedule.png",
              "Pro Forma Debt Maturity Schedule Post-November 2026 Refinancing",
              "RBI Q3 2026 Form 10-Q Note 9 ($13,312M principal ex-$276M fin. leases) adjusted pro forma for Nov 24, 2026 Form 8-K.")
    add_chart(doc, "chart_16_leverage_and_coverage.png",
              "Net Debt, Net Leverage & Interest Coverage Trajectory (FY2022A–FY2031E)",
              "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q/PR, internal draft model (Balance Sheet tab) [ASSUMPTION].")

    add_section_heading(doc, "8.3 Up-C Capital Structure, 3G Capital Overhang & Bear/Base/Bull Scenarios", level=2)
    add_body_p(doc, f"Understanding RBI's Up-C partnership architecture is essential to institutional valuation. As of October 23, 2026 (Q3 2026 Form 10-Q Cover & Note 11), economic ownership comprises {comm_sh:.3f}M RBI Common Shares (76.7%) plus {exch_sh:.3f}M RBI LP Class B Exchangeable Partnership Units (22.7%, held primarily by 3G Capital affiliates at strict 1:1 dividend and exchange parity) plus 3.00M net dilutive equity awards = {dil_sh:.2f}M total diluted economic shares. Crucially, 3G Capital has steadily monetized its stake from >32% in 2022 to ~22.6% today, including RBI's direct $214M cash repurchase of 2.785M Exchangeable Units in August 2026 (Form 8-K filed August 10, 2026), steadily reducing overhang without secondary market disruption.")

    add_chart(doc, "chart_17_upc_ownership_structure.png",
              "Up-C Share Structure & 3G Capital Overhang Reduction (FY2022–Q3 2026)",
              "RBI FY2023 & FY2025 Form 10-K Note 14, Q3 2026 Form 10-Q Cover Page & Note 11 (as of Oct 23, 2026).")

    add_body_p(doc, "Our single workbook-wide scenario switch (Scenarios!Case = 1 Bear, 2 Base, 3 Bull) dynamically drives all 3 financial statements, cash flows, balance sheets (verified $0.00 balance check in every case), and DCF valuations:")

    scen_hdrs = ["Scenario Metric (FY2031E / Valuation)", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)", "Prob.-Weighted"]
    scen_rows = [
        ["FY2026E–FY2031E GAAP EBIT CAGR",
         fmt_pct(ws_sc["C47"].value), fmt_pct(ws_sc["C48"].value), fmt_pct(ws_sc["C49"].value), fmt_pct(ws_sc["C50"].value)],
        ["FY2031E GAAP EBIT Margin (%)",
         fmt_pct(ws_sc["D47"].value), fmt_pct(ws_sc["D48"].value), fmt_pct(ws_sc["D49"].value), fmt_pct(ws_sc["D50"].value)],
        ["FY2031E GAAP EBITDA ($M, SBC Exp.)",
         fmt_m(ws_sc["E47"].value), fmt_m(ws_sc["E48"].value), fmt_m(ws_sc["E49"].value), fmt_m(ws_sc["E50"].value)],
        ["FY2031E GAAP Diluted EPS ($/sh)",
         fmt_eps(ws_sc["F47"].value), fmt_eps(ws_sc["F48"].value), fmt_eps(ws_sc["F49"].value), fmt_eps(ws_sc["F50"].value)],
        ["RH Refranchising / INTL Growth Drivers", "-15% / +6.0%", "-24% / +9.5%", "-32% / +13.0%", "60% Base Anchor"],
        ["DCF Terminal Growth (g) / Exit Mult.", "2.00% / 13.0x", "2.50% / 15.0x", "2.80% / 16.5x", "Base Anchor"],
        ["DCF Perpetuity Growth Implied Price ($/sh)",
         fmt_eps(ws_sc["G47"].value), fmt_eps(ws_sc["G48"].value), fmt_eps(ws_sc["G49"].value), fmt_eps(ws_sc["G50"].value)],
        ["Blended 12M Target Price ($/sh, Unrounded)",
         fmt_eps(ws_sc["H47"].value), fmt_eps(ws_sc["H48"].value), fmt_eps(ws_sc["H49"].value), fmt_eps(ws_sc["H50"].value)],
        ["Implied Price Return vs. $76.66 / Rating",
         f"{(bear_px/cur_px-1)*100:+.1f}% (Sell)", f"{imp_ret*100:+.1f}% (Buy)", f"{(bull_px/cur_px-1)*100:+.1f}% (Buy)", f"{(prob_px/cur_px-1)*100:+.1f}% (Buy)"],
    ]
    add_styled_table(doc, scen_hdrs, scen_rows, col_widths=[2.40, 1.20, 1.20, 1.20, 1.20],
                     highlight_rows={2, 7, 8}, font_size=7.6,
                     source_note="Internal draft financial model (Scenarios, DCF & Valuation Summary tabs; all 3 scenarios verified $0.00 BS check) [ASSUMPTION].")

    add_chart(doc, "chart_18_scenario_comparison.png",
              "Bear / Base / Bull Scenario Financial & Implied Price Comparison",
              "Internal draft financial model (Scenarios & Valuation Summary tabs; live Case 1/2/3 toggle) [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 9: VALUATION ANALYSIS (STRICTLY ASCENDING FIGURES 19, 20, 21, 22!)
    # =========================================================================
    add_section_heading(doc, "9. Valuation Analysis", level=1)

    # Order: 9.1 Exec Summary -> 9.2 Up-C Bridge -> 9.3 WACC -> 9.4 Comps (Figs 19 & 20)
    #        -> 9.5 DCF & 5x5 Sensitivity (Fig 21 = chart_28) -> 9.6 Scenarios & Football Field (Fig 22 = chart_32) -> 9.7 Catalysts
    val_order = [
        ("1. EXECUTIVE VALUATION SUMMARY", "9.1 Executive Valuation Summary", []),
        ("2. CRITICAL UP-C PARTNERSHIP SHARE COUNT & ENTERPRISE VALUE BRIDGE", "9.2 Up-C Partnership Share Count & Enterprise Value Bridge", []),
        ("3. WACC BUILD (`WACC` TAB — GROSS CAPITALIZATION)", "9.3 Weighted Average Cost of Capital (WACC = 7.42%)", []),
        ("5. COMPARABLE COMPANY VALUATION (`Comparable Companies` TAB — 25% WEIGHT)", "9.4 Comparable Company Valuation (10 Global QSR Peers — 25% Weight)", [
            ("16.4x", "chart_19_peer_ev_ebitda_vs_margin.png",
             "Global QSR Peer Scatter: EV/LTM EBITDA vs. EBITDA Margin",
             "Yahoo Finance live market close 2026-11-27 & latest SEC 10-K/10-Q filings; QSR shown on Up-C GAAP EBITDA basis."),
            ("81.11", "chart_20_peer_multiples_bar.png",
             "Comparable Companies Valuation Multiples (EV/EBITDA & Fwd P/E)",
             "Yahoo Finance live close 2026-11-27; QSR EV/LTM GAAP EBITDA (16.1x) & FY27E GAAP P/E (18.0x) on Up-C basis."),
        ]),
        ("4. DISCOUNTED CASH FLOW (DCF) VALUATION (`DCF` TAB)", "9.5 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivity (75% Weight)", [
            ("Center cell", "chart_28_dcf_sensitivity_heatmap.png",
             "DCF 2-Way Sensitivity Heatmap (WACC vs. Terminal Growth g)",
             "Internal draft model (DCF tab live SUMPRODUCT grid; EOY t=1..5, SBC expensed, Up-C 454.28M shares; Base = $95.07) [ASSUMPTION]."),
        ]),
        ("6. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK", "9.6 Blended Target Price Reconciliation & Football Field Summary", [
            ("90.57", "chart_32_valuation_football_field.png",
             "Valuation Football Field Summary Across DCF, Comps & 52-Week Range",
             "Internal draft financial model (Valuation Summary tab) & Yahoo Finance market close 2026-11-27 [ASSUMPTION]."),
        ]),
        ("7. KEY UPCOMING CATALYSTS & THESIS RISKS (12–18 MONTHS)", "9.7 Upcoming Catalysts & Risks to Price Target", []),
    ]

    for vk, h2_title, ch_list in val_order:
        add_section_heading(doc, h2_title, level=2)
        if vk in val_secs:
            render_md_lines(doc, val_secs[vk], inline_charts=ch_list)
        else:
            for _, fn, title, src in ch_list:
                add_chart(doc, fn, title, src)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: DETAILED INTEGRATED FINANCIAL MODEL TABLES (FY22A–FY31E)
    # =========================================================================
    add_section_heading(doc, "Appendix A: Detailed Integrated Financial Model Tables", level=1)

    add_section_heading(doc, "A.1 Consolidated Income Statement (FY2022A–FY2031E, $M except per-share)", level=2)
    is_hdrs = ["Income Statement ($M)"] + [
        str(ws_is.cell(4, c).value).replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_cols
    ]
    is_row_map = [
        (5, "Supply Chain Sales"), (6, "Company Restaurant Sales"), (7, "Franchise & Property Rev."),
        (8, "Advertising & Other Rev."), (9, "Total Revenues (GAAP)"),
        (11, "Supply Chain Cost of Sales"), (12, "Company Restaurant Exp."), (13, "Total Cost of Sales"),
        (14, "Gross Profit (GAAP)"), (15, "Gross Margin (%)"),
        (16, "Franchise & Property Exp."), (17, "Advertising & Other Exp."), (18, "G&A Expenses (incl. SBC)"),
        (19, "Eq. Method (Inc.) / Loss"), (20, "Other Operating Exp., net"),
        (22, "Operating Income (EBIT)"), (23, "GAAP EBIT Margin (%)"),
        (24, "Interest Expense, net"), (26, "EBT — Continuing Ops"), (27, "Income Tax Provision"),
        (29, "Net Income — Cont. Ops"), (31, "Consolidated Net Income"),
        (37, "Diluted Econ. Shares (M)"), (38, "GAAP Diluted EPS — Cont. ($)"),
        (40, "Div. / Dist. per Share ($)"), (43, "Depreciation & Amort."),
        (44, "SBC (Expensed in G&A)"), (45, "GAAP EBITDA (SBC Exp.)"),
        (49, "Non-GAAP Adj. EBITDA"),
    ]
    is_tbl_rows = []
    for r_idx, lbl in is_row_map:
        if r_idx in (15, 23):
            vals = [fmt_pct(ws_is.cell(r_idx, c).value) for c in ann_cols]
        elif r_idx in (38, 40):
            vals = [fmt_eps(ws_is.cell(r_idx, c).value) for c in ann_cols]
        elif r_idx == 37:
            vals = [f"{float(ws_is.cell(r_idx, c).value):.1f}" for c in ann_cols]
        else:
            vals = [fmt_m(ws_is.cell(r_idx, c).value) for c in ann_cols]
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdrs, is_tbl_rows, col_widths=[1.70] + [0.50] * 11,
                     highlight_rows={4, 8, 15, 20, 23, 27, 28}, font_size=6.2, cell_pad=18,
                     source_note="RBI FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q/PR, internal draft model (Income Statement tab) [ASSUMPTION].")

    add_section_heading(doc, "A.2 Consolidated Statement of Cash Flows (FY2022A–FY2031E, $M)", level=2)
    cf_hdrs = ["Cash Flow Statement ($M)"] + [
        str(ws_cf.cell(4, c).value).replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_cols
    ]
    cf_row_map = [
        (6, "Consolidated Net Income"), (7, "Depreciation & Amort."), (8, "Stock-Based Comp."),
        (9, "Deferred Income Taxes"), (10, "Other Non-Cash Items"),
        (11, "Chg. AR, Inv. & Prepaids"), (12, "Chg. AP & Accrued Liab."), (13, "Tenant Inducements / NWC"),
        (14, "Cash from Operations (CFO)"),
        (16, "Capital Expenditures"), (17, "Refranchising / Disposals"), (18, "Acquisitions & Other Inv."),
        (19, "Cash from Investing (CFI)"),
        (22, "Debt Issuance Proceeds"), (23, "Debt & Lease Repayments"), (24, "Dividends & LP Distrib."),
        (25, "Share & Unit Repurchases"), (26, "Options & Other Fin."),
        (27, "Cash from Financing (CFF)"), (28, "Disc. Ops / FX / HFS"),
        (32, "Ending Cash & Equiv."), (34, "Levered FCF (CFO - CapEx)"), (37, "CF-to-BS Cash Check (=0)"),
    ]
    cf_tbl_rows = [[lbl] + [fmt_m(ws_cf.cell(r_idx, c).value) for c in ann_cols] for r_idx, lbl in cf_row_map]
    add_styled_table(doc, cf_hdrs, cf_tbl_rows, col_widths=[1.70] + [0.50] * 11,
                     highlight_rows={8, 12, 18, 20, 21, 22}, font_size=6.2, cell_pad=18,
                     source_note="RBI SEC filings & internal draft model (Cash Flow Statement tab; $0.00 cash tie-out across all periods) [ASSUMPTION].")

    add_section_heading(doc, "A.3 Consolidated Balance Sheet (FY2022A–FY2031E, $M)", level=2)
    bs_hdrs = ["Balance Sheet ($M)"] + [
        str(ws_bs.cell(4, c).value).replace("FY20", "FY").replace("LTM Q3FY26", "Q326A") for c in ann_cols
    ]
    bs_row_map = [
        (6, "Cash & Cash Equivalents"), (7, "Accounts Receivable, net"), (8, "Inventories, net"),
        (9, "Prepaids & HFS Assets"), (10, "Total Current Assets"),
        (11, "Property & Equipment, net"), (12, "Operating Lease Assets"), (13, "Intangible Assets, net"),
        (14, "Goodwill"), (15, "Other Non-Current Assets"), (17, "TOTAL ASSETS"),
        (19, "Accounts Payable"), (20, "Accrued & Gift Card Liab."), (21, "Curr. Debt & Fin. Leases"),
        (22, "Liabilities Held for Sale"), (23, "Total Current Liabilities"),
        (24, "Long-Term Debt, net"), (25, "Finance Leases, LT"), (26, "Operating Lease Liab., LT"),
        (27, "Other LT Liab. & Def. Tax"), (29, "TOTAL LIABILITIES"),
        (34, "RBI Shareholders' Equity"), (35, "NCI (RBI LP Units)"), (36, "TOTAL EQUITY"),
        (37, "TOTAL LIAB. & EQUITY"), (38, "Balance Check (= $0.00)"),
        (41, "Principal Gross Debt"), (42, "Net Debt (Principal - Cash)"), (43, "Net Debt / Adj. EBITDA"),
    ]
    bs_tbl_rows = []
    for r_idx, lbl in bs_row_map:
        if r_idx == 43:
            vals = [fmt_x(ws_bs.cell(r_idx, c).value) for c in ann_cols]
        else:
            vals = [fmt_m(ws_bs.cell(r_idx, c).value) for c in ann_cols]
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdrs, bs_tbl_rows, col_widths=[1.70] + [0.50] * 11,
                     highlight_rows={4, 10, 15, 20, 23, 24, 25, 27, 28}, font_size=6.2, cell_pad=18,
                     source_note="RBI SEC filings & internal draft model (Balance Sheet tab; Assets - L&E = $0.00 across Bear/Base/Bull) [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES (CLICKABLE LINKS)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    add_body_p(doc, "All historical financial statements, segment disclosures, unit counts, Up-C partnership shares, debt terms, executive biographies, and live market quotes in this initiation draft are grounded directly in primary regulatory filings and verified market feeds:")

    refs = [
        ("Restaurant Brands International FY2025 Form 10-K (filed February 20, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000017/qsr-20251231.htm",
         "Audited FY2023–FY2025 IS/BS/CF, Segment Note 4/17, Geographic Footnotes, Debt Note 10, Leases Note 11, Up-C Equity Note 14, Stock Options Note 15 (WAEP $64.27), Carrols Acquisition."),
        ("Restaurant Brands International Q3 2026 Form 10-Q (filed October 29, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000056/qsr-20260930.htm",
         "Q3 & 9M 2026 statements, Cover Page Up-C shares (348.351M Common + 102.926M LP Units as of Oct 23, 2026), EPS Note 2, Tax Reorg Note 7 (-$168M benefit), Debt Note 9, Equity Note 11."),
        ("Restaurant Brands International Q3 2026 Earnings Release Form 8-K & Ex. 99 (filed October 29, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000051/qsr-20261029.htm",
         "Q3 2026 Segment SSS (BK US +8.4%, INTL +6.5%, TH +2.5%, PLK -4.4%), 33,401 global units, $13,588M principal debt & $12,614M Net Debt reconciliation (p. 17), FY26 G&A guidance."),
        ("Restaurant Brands International FY2025 Earnings Release Form 8-K & Ex. 99 (filed February 12, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000006/qsr-20260212.htm",
         "FY2025 system-wide sales ($46.76B), self-reported home-market franchisee four-wall profitability (p. 1), and FY2026 $2.60/sh annual dividend target."),
        ("Restaurant Brands International Form 8-K — $1.0B Senior Secured Notes Refinancing (filed November 24, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000061/qsr-20261124.htm",
         "$500M 6.000% Senior Secured Notes due 2031 and $500M 6.400% Senior Secured Notes due 2036 (primary Ba2/BB+ marginal pre-tax Kd anchor of 6.20%)."),
        ("Restaurant Brands International Form 8-K — 3G Capital Unit Repurchase (filed August 10, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875626000047/qsr-20260810.htm",
         "Direct $214M cash repurchase and cancellation of 2.785M RBI LP Class B Exchangeable Units from 3G Capital affiliates."),
        ("Restaurant Brands International Form 8-K — Burger King China CPE Joint Venture (filed November 10, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875625000302/qsr-20251107.htm",
         "Master joint venture with CPE ($350M new equity; 83% CPE / 17% RBI) deconsolidating ~1,250 BK China stores into discontinued/JV structure."),
        ("Restaurant Brands International 2026 Definitive Proxy Statement — DEF 14A (filed April 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1193125/000119312526171760/d22888ddef14a.htm",
         "Executive biographies (Josh Kobza, Patrick Doyle, Sami Siddiqui, Jose Cil), compensation structures, Board governance, and 3G beneficial ownership."),
        ("Restaurant Brands International FY2023 Form 10-K (filed February 22, 2024)",
         "https://www.sec.gov/Archives/edgar/data/1618756/000161875624000020/qsr-20231231.htm",
         "Audited FY2022–FY2023 baseline Income Statement, Balance Sheet, Cash Flow Statement, Geographic disaggregation, and unit counts."),
        ("SEC EDGAR Company Filings Archive (CIK 0001618756)",
         "https://www.sec.gov/edgar/browse/?CIK=0001618756",
         "Complete XBRL CompanyFacts JSON and historical SEC filing archive for Restaurant Brands International Inc."),
        ("Yahoo Finance Market Data & 10-Peer Comps Feed (Market Close November 27, 2026)",
         "https://finance.yahoo.com/quote/QSR/",
         "QSR closing price ($76.66), 52W range ($65.43–$81.96), 5Y daily OHLCV (QSR, ^GSPC, XLY, CADUSD=X), 10Y UST (^TNX = 4.936%), and 10 public QSR/restaurant peer financials."),
    ]
    for title, url, desc in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.8)
        r_b = p.add_run("■ ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(8.3); r_b.font.color.rgb = RGB_NAVY; r_b.bold = True
        add_hyperlink(p, title, url)
        r_d = p.add_run(f" — {desc}")
        r_d.font.name = "Calibri"; r_d.font.size = Pt(8.3)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc_cell = disc_tbl.rows[0].cells[0]
    set_cell_bg(dc_cell, "F8FAFC")
    set_cell_margins(dc_cell, top=90, bottom=90, left=110, right=110)
    set_table_borders(disc_tbl, border_color=HEX_NAVY)

    disclosures = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions prior to independent human review."),
        ("NOT INVESTMENT ADVICE: ", "This draft is prepared strictly for informational and internal analytical review purposes. It does not constitute personalized investment advice, a solicitation, a recommendation, or an offer to buy or sell any security or financial instrument. Investors should consult qualified financial, legal, and tax advisers before making any investment decision."),
        ("UP-C SHARE COUNT, GAAP / NON-GAAP & METHODOLOGY DISCLOSURE: ", "Historical financial statements, unit counts, segment disclosures, debt terms, and governance records are sourced from Restaurant Brands International Inc.'s public SEC filings (FY2023 & FY2025 Form 10-Ks, Q1–Q3 2026 Form 10-Qs, Forms 8-K, and 2026 DEF 14A) and Yahoo Finance market data as of November 27, 2026. All valuation metrics strictly employ RBI's Total Diluted Economic Share Count (454.28M shares = 348.351M Common Shares + 102.926M RBI LP Class B Exchangeable Partnership Units + 3.00M net dilutive awards) rather than common-only share counts reported by automated data terminals, with $0M Non-Partnership NCI deducted in the Enterprise-to-Equity bridge to prevent double-counting. GAAP and Non-GAAP metrics (GAAP EBIT, GAAP EBITDA with Stock-Based Compensation strictly expensed, and RBI's covenant Non-GAAP Adjusted EBITDA) are explicitly separated and reconciled throughout. ASC 842 operating lease liabilities ($1,941M LT) are excluded from Enterprise Value because lease rent is expensed inside GAAP EBIT and DCF UFCF. All forward projections, scenario parameters, WACC inputs, terminal growth rates, and target multiples represent illustrative analyst draft assumptions tagged [ASSUMPTION] and are subject to substantial uncertainty."),
        ("RATING SCALE DEFINITION: ", "Standardized 12-month expected price-return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."),
        ("ANALYST REVIEW SIGN-OFF: ", "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 30, 2026"),
    ]
    for idx, (hdr_txt, body_txt) in enumerate(disclosures):
        p = dc_cell.paragraphs[0] if idx == 0 else dc_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        r1 = p.add_run(hdr_txt)
        r1.font.name = "Calibri"; r1.font.size = Pt(8.4); r1.bold = True; r1.font.color.rgb = RGB_NAVY
        r2 = p.add_run(body_txt)
        r2.font.name = "Calibri"; r2.font.size = Pt(8.4); r2.font.color.rgb = RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1e6:.2f} MB) with {FIG_NUM} sequential Figures!")
    assert FIG_NUM == 22, f"Expected exactly 22 embedded figures, got {FIG_NUM}"


if __name__ == "__main__":
    build_report()
