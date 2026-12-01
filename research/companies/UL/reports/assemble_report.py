#!/usr/bin/env python3
"""Programmatic DOCX report assembler for Unilever PLC (NYSE: UL) Initiating Coverage.

Reads verified cached values from `UL_Financial_Model_2026-11-30.xlsx` (data_only=True),
`model_summary.json`, `UL_Research_Document_2026-11-30.md`, `UL_Valuation_Analysis_2026-11-30.md`,
and embeds all 20 high-resolution 300 DPI PNG charts from `reports/charts/`.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path(__file__).resolve().parents[4]
UL_DIR = REPO_ROOT / "research" / "companies" / "UL"
DATA_DIR = UL_DIR / "data"
MODEL_PATH = UL_DIR / "models" / "UL_Financial_Model_2026-11-30.xlsx"
CHART_DIR = UL_DIR / "reports" / "charts"
RESEARCH_MD = UL_DIR / "reports" / "UL_Research_Document_2026-11-30.md"
VALUATION_MD = UL_DIR / "reports" / "UL_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = UL_DIR / "reports" / "UL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
BORDER_HEX = "BFBFBF"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    sz.set(qn("w:val"), "17")  # 8.5pt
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


def add_formatted_runs(p, text: str, font_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into Word runs — zero raw markdown tokens left!"""
    # Strip backticks first
    text = text.replace("`", "")
    # Split on **...** or *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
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
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_banner(doc, title: str, level: int = 1):
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title.upper())
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text: str, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc, text: str, glyph="■", font_size=9.3, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(f"{glyph} ")
    rg.font.name = "Calibri"
    rg.font.size = Pt(font_size - 0.5)
    rg.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, font_size=8.2, highlight_rows=None, source=None):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for c_idx, h_txt in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_txt.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, row_vals in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        is_hl = (r_idx in highlight_rows) or any(str(v).startswith("**") for v in row_vals[:1])
        bg = TOTAL_HEX if r_idx in highlight_rows else (ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_vals):
            cell = row_obj.cells[c_idx]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            s_val = str(val).replace("`", "")
            is_italic = s_val.startswith("*") and s_val.endswith("*") and not s_val.startswith("**")
            clean = s_val.replace("**", "").strip("*")
            r = p.add_run(clean)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (str(val).startswith("**") and str(val).endswith("**"))
            r.font.italic = is_italic
            r.font.color.rgb = NAVY_RGB if r_idx in highlight_rows else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row.cells[c_idx].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


class FigCounter:
    def __init__(self, start=1):
        self.n = start

    def next(self) -> int:
        v = self.n
        self.n += 1
        return v


def add_chart(doc, fig_ctr: FigCounter, fname: str, title: str, source: str, width_in: float = 5.8):
    path = CHART_DIR / fname
    assert path.exists(), f"Missing chart {path}"
    fnum = fig_ctr.next()
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(f"Figure {fnum} — {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split a markdown document by `## ` headers into ordered dict of lines."""
    sections: dict[str, list[str]] = {}
    cur = "_PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str]):
    """Render markdown paragraphs, ### headings, bullets, and tables cleanly with zero raw tokens."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_banner(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            add_section_banner(doc, ln[5:].strip(), level=3)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                hl_rows = []
                for r_i, rl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in rl.strip("|").split("|")]
                    if len(cells) < len(hdrs):
                        cells += [""] * (len(hdrs) - len(cells))
                    elif len(cells) > len(hdrs):
                        cells = cells[:len(hdrs)]
                    if any(k in cells[0].lower() for k in ("total", "median", "blended", "rounded", "probability-weighted", "unilever plc")):
                        hl_rows.append(r_i)
                    body_rows.append(cells)
                add_styled_table(doc, hdrs, body_rows, font_size=8.0, highlight_rows=hl_rows)
            continue
        # Bullets or numbered lists
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet(doc, ln[2:].strip(), glyph="•", font_size=9.2)
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", ln)
                add_bullet(doc, m.group(2).strip(), glyph=m.group(1), font_size=9.2)
            i += 1
            continue
        # Source italic line
        if ln.startswith("*Source:") or ln.startswith("*Note"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            add_formatted_runs(p, ln, font_size=8.0, base_color=MUTED_RGB)
            i += 1
            continue
        # Regular paragraph
        add_body(doc, ln, space_after=4.5, font_size=9.3)
        i += 1


def assemble():
    summary = json.loads((DATA_DIR / "model_summary.json").read_text())
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    H = summary["headline"]
    IS = summary["is"]
    CF = summary["cf"]
    BS = summary["bs"]
    SEGS = summary["segments"]
    GEOS = summary["geographies"]
    CS = summary["comps_stats"]

    res_secs = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))

    doc = docx.Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Subsequent pages header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("UNILEVER PLC (NYSE: UL)  |  INITIATING COVERAGE  |  HOLD ($74.00 / €67.44 PT)  |  DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = MUTED_RGB

        # Subsequent pages footer (Draft notice + Page X of Y)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

        # First page footer
        f1p = sec.first_page_footer.paragraphs[0]
        f1p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        f1r = f1p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
        f1r.font.name = "Calibri"
        f1r.font.size = Pt(7.5)
        f1r.font.color.rgb = MUTED_RGB

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    fig_ctr = FigCounter(start=1)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET (DENSE SINGLE PAGE)
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(b_tbl)
    c0 = b_tbl.rows[0].cells[0]
    shade_cell(c0, "A61C1C")
    set_cell_margins(c0, top=25, bottom=25, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=45, bottom=45, left=80, right=80)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE  |  UNILEVER PLC (NYSE: UL / LSE: ULVR.L / EURONEXT: UNA.AS)  |  November 30, 2026")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(10.5); r1a.font.bold = True; r1a.font.color.rgb = WHITE_RGB
    for r in b_tbl.rows:
        r.cells[0].width = Inches(7.2)

    # Top 2-column Tearsheet Block: Left = Rating/Snapshot + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(top_tbl)
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(3.25)
    right_c.width = Inches(3.95)
    set_cell_margins(left_c, top=30, bottom=15, left=10, right=50)
    set_cell_margins(right_c, top=30, bottom=15, left=30, right=10)

    # Nested compact rating table inside left_c
    rt = left_c.add_table(rows=10, cols=2)
    set_table_borders(rt)
    rating_kv = [
        ("Rating (Standardized Scale)", f"{H['rating']}"),
        ("Price (2026-11-27 Close)", f"${H['price_usd']:.2f} (€{H['price_eur']:.2f})"),
        ("12-Month Price Target", f"${H['target_usd_rounded']:.2f} (€{H['target_eur_rounded']:.2f})"),
        ("Implied Price / Total Return", f"+{H['implied_return']*100:.1f}% / +{H['total_return']*100:.1f}%"),
        ("52-Week Range (NYSE: UL)", "$54.75 – $74.98"),
        ("Market Cap (Diluted)", f"${H['mcap_usd_m']/1000:.1f}B (€{H['mcap_eur_m']/1000:.1f}B)"),
        ("Enterprise Value (Ex-Leases)", f"${H['ev_usd_m']/1000:.1f}B (€{H['ev_eur_m']/1000:.1f}B)"),
        ("Annualized Dividend Yield", f"{H['div_yield']*100:.1f}% (€1.87/sh)"),
        ("Spot EUR/USD (1:1 ADR)", f"{H['fx_eurusd']:.4f}"),
        ("Analyst Review Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx, (k, v) in enumerate(rating_kv):
        rc0, rc1 = rt.rows[idx].cells[0], rt.rows[idx].cells[1]
        rc0.width = Inches(1.58); rc1.width = Inches(1.52)
        bg = TOTAL_HEX if idx in (0, 2) else (ZEBRA_HEX if idx % 2 == 1 else "FFFFFF")
        if bg != "FFFFFF":
            shade_cell(rc0, bg); shade_cell(rc1, bg)
        set_cell_margins(rc0, top=16, bottom=16, left=35, right=25)
        set_cell_margins(rc1, top=16, bottom=16, left=25, right=35)
        pk = rc0.paragraphs[0]; pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.6); rk.font.bold = (idx in (0, 2))
        pv = rc1.paragraphs[0]; pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pv.paragraph_format.space_before = Pt(0); pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.4 if idx == 9 else 7.6); rv.font.bold = (idx in (0, 1, 2, 3))
        if idx == 0:
            rv.font.color.rgb = NAVY_RGB

    # Right cell: Figure 1 Stock Performance Chart
    f1_num = fig_ctr.next()
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_before = Pt(0); rp0.paragraph_format.space_after = Pt(2)
    rr0 = rp0.add_run(f"Figure {f1_num} — Unilever (NYSE: UL) 24M Price Performance vs. XLP & S&P 500")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(8.0); rr0.font.bold = True; rr0.font.color.rgb = NAVY_RGB
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_before = Pt(0); rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.60))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Yahoo Finance (yfinance) through 2026-11-27; adjusted for Dec 2025 8-for-9 split.")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(6.8); rr2.font.italic = True; rr2.font.color.rgb = MUTED_RGB

    # Section Bar
    sbar = doc.add_table(rows=1, cols=1)
    sbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(sbar)
    sbc = sbar.rows[0].cells[0]
    sbc.width = Inches(7.2)
    shade_cell(sbc, SUBHDR_HEX)
    set_cell_margins(sbc, top=22, bottom=22, left=60, right=60)
    sbp = sbc.paragraphs[0]; sbp.paragraph_format.space_before = Pt(0); sbp.paragraph_format.space_after = Pt(0)
    sbr = sbp.add_run("INITIATING COVERAGE — HOLD | PUREPLAY HPC TRANSFORMATION ADVANCING, BUT VALUATION FAIRLY REFLECTS EXECUTION")
    sbr.font.name = "Calibri"; sbr.font.size = Pt(8.8); sbr.font.bold = True; sbr.font.color.rgb = NAVY_RGB

    # 4 Quantified Tearsheet Bullets
    p1_bullets = [
        "**Initiating at HOLD with $74.00 (€67.44) 12-Month Target (+11.4% Price / +14.5% Total Return).** We initiate coverage on Unilever PLC (NYSE: UL 1:1 USD ADR) at HOLD following its re-rating post-Ice-Cream demerger (Dec 2025) and Foods-McCormick announcement (Mar 2026). Our $74.00 target blends 50% Mid-Year EUR DCF ($77.42 at 7.14% WACC, 2.25% g), 25% EV/EBITDA Comps ($71.08 at 14.9x FY26E IFRS EBITDA), and 25% Forward P/E Comps ($71.12 at 19.5x FY27E UEPS)—below our +15.0% BUY hurdle.",
        "**Best Volume Momentum in a Decade Led by Power Brands & Emerging Markets.** Under CEO Fernando Fernandez, 9M 2026 underlying sales grew +4.9% with +3.8% volume (UVG), prompting an upgrade to FY2026 UVG guidance of >=3.0% (Q3 2026 Form 6-K). Power Brands (78% of H1 sales) expanded +6.0% USG in H1 and +5.8% in Q3, anchored by Asia Pacific Africa (+8.3% 9M USG) and Latin America (+8.5% Q3 USG), while completed €800M and new €1.0B (2029) productivity programmes fund 16.1% BMI and steady margin expansion (UOM 20.0% FY25A → 21.4% FY30E [ASSUMPTION]).",
        "**Transformational $44.8B Foods-McCormick RMT Unlocks Pureplay HPC Structure by Mid-2027.** Having demerged 80.15% of The Magnum Ice Cream Company (retaining a 19.85% €1,852M stake), Unilever agreed on March 31, 2026 to combine Foods (ex-India) with McCormick at 13.8x EV/EBITDA ($15.7B upfront cash + 65.0% combined equity; €6B 2026–2029 buybacks). Our SOTP cross-check ($74.90 at 15.0x HPC UEBITDA) aligns closely with our consolidated target, indicating pureplay re-rating above 16.0x EBITDA is needed for >$80 upside.",
        "**Key Watch Items Cap Near-Term Upside: RMT Closing Risk, US Wellbeing Softness & EM FX Drag.** Near-term hurdles include antitrust/Works Council execution on the McCormick RMT, US Wellbeing deceleration (-1.0% YTD on Liquid I.V. club private-label entry), Europe softness (-1.2% 9M USG), competitive pressure from the newly merged Kimberly-Clark + Kenvue, and chronic EM FX headwinds (-5.9% FY25 / -2.9% 9M26) plus HUL minority leakage (38.1% float ~€18.9B MTM vs. €2.1B book NCI).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, glyph="■", font_size=8.0, space_after=1.8)

    # Bottom Page 1 Compact Financial Summary Table (FY23A–FY27E) — wide Col 0 so every row stays on 1 crisp line!
    p1_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_hdrs = ["Summary Continuing Financials (€M, IFRS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    ev_cur = H["ev_eur_m"]
    px_eur = H["price_eur"]
    p1_rows = [
        ["Turnover (Revenue, €M)"] + [f"{IS['revenue'][y]:,.0f}" for y in p1_yrs],
        ["  Reported YoY Growth (%)"] + ["N/A"] + [f"{IS['rev_growth'][y]*100:+.1f}%" for y in p1_yrs[1:]],
        ["Gross Margin (%)"] + [f"{IS['gross_margin'][y]*100:.1f}%" for y in p1_yrs],
        ["Underlying Operating Profit (UOP, €M)"] + [f"{IS['uop'][y]:,.0f}" for y in p1_yrs],
        ["  Underlying Operating Margin (UOM %)"] + [f"{IS['uom'][y]*100:.1f}%" for y in p1_yrs],
        ["Operating Profit (Statutory IFRS EBIT, €M)"] + [f"{IS['ebit'][y]:,.0f}" for y in p1_yrs],
        ["Statutory IFRS EBITDA (€M)"] + [f"{IS['ebitda'][y]:,.0f}" for y in p1_yrs],
        ["Diluted EPS — Continuing Ops (€, IFRS)"] + [f"€{IS['diluted_eps_cont'][y]:.2f}" for y in p1_yrs],
        ["Underlying Diluted EPS (€, Non-GAAP)"] + [f"€{IS['underlying_eps'][y]:.2f}" for y in p1_yrs],
        ["EV / IFRS EBITDA (x, at EV €156.1B)"] + [f"{ev_cur/IS['ebitda'][y]:.1f}x" for y in p1_yrs],
        ["P / Underlying EPS (x, at €60.54)"] + [f"{px_eur/IS['underlying_eps'][y]:.1f}x" for y in p1_yrs],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[3.20, 0.80, 0.80, 0.80, 0.80, 0.80],
        font_size=7.4, highlight_rows=[0, 5, 8],
        source="Unilever FY2025 Form 20-F (filed 2026-03-12, continuing ops ex-Ice Cream) & Internal Draft Model [ASSUMPTION]. 'A' = Actual, 'E' = Estimate."
    )
    for r_obj in p1_tbl.rows:
        for cell in r_obj.cells:
            set_cell_margins(cell, top=16, bottom=16, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "*Note: Table of Contents page numbers populate automatically upon Word/LibreOffice field update. Report Roadmap:*", font_size=8.5)
    roadmap = [
        ("Page 1", "Initiating Coverage Tear Sheet — Rating, Price Target, Figure 1 & Key Financial Summary"),
        ("Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment (10 Risks Across 4 Categories)"),
        ("Section 2", "Company 101 — Business Overview, History, Management & Governance, Portfolio, GTM, Industry, Comps & TAM"),
        ("Section 3", "Financial Analysis, Projection Assumptions (FY26E–FY30E) & Bear / Base / Bull Scenario Analysis"),
        ("Section 4", "Valuation Analysis — EUR WACC, Integrated DCF, 5×5 Sensitivities, 8-Peer Comps, Foods-McCormick SOTP & Football Field"),
        ("Appendix A", "Extended 3-Statement Model Tables (FY2023A–FY2030E Income Statement, Cash Flow & Balance Sheet)"),
        ("Appendix B", "Data Sources & Primary Filing References (Clickable SEC EDGAR & IR Hyperlinks)"),
        ("Appendix C", "Disclosures, Methodology Guardrails & Important Disclaimers (Mandatory Draft Sign-Off)"),
    ]
    add_styled_table(doc, ["Report Section", "Contents & Analytical Scope"], roadmap, col_widths=[1.3, 5.9], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_body(
        doc,
        "We initiate coverage on **Unilever PLC (NYSE: UL / LSE: ULVR.L / Euronext: UNA.AS)** with a **HOLD** rating and a **12-month Price Target of $74.00 per NYSE ADR (€67.44 per ordinary share)**, representing **+11.4% price appreciation** (+14.5% total return including the 3.1% annualized dividend yield) vs. the November 27, 2026 closing price of **$66.42** (€60.54 parity at spot EUR/USD = 1.0972). Our investment thesis rests on five falsifiable pillars balanced against ten structural and tactical risks."
    )
    add_section_banner(doc, "Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Inflection to Volume-Led Power Brands Growth:** Following three years of inflation-driven price waves that pressured volumes, Unilever achieved its strongest quarterly volume expansion in over a decade during Q2 2026 (+5.5% UVG) and sustained +3.8% UVG (+4.9% USG) through 9M 2026, prompting management to upgrade FY2026 UVG guidance to >=3.0% (Q3 2026 Form 6-K). Power Brands (78% of H1 sales) are compounding at +5.8%–6.0% USG, anchored by double-digit gains in Dove, Vaseline, Sunsilk, Clear, K18, Cif, Wild, and Dr. Squatch.",
        "**Pillar 2 — Structural Margin Expansion Funded by €1.8B Cumulative Productivity:** Gross margin expanded +340 bps from 43.5% in FY2023 to 46.9% in FY2025 while funding a +300 bps four-year step-up in Brand & Marketing Investment (16.1% of sales). Having completed its €800M productivity programme ahead of plan by H1 2026, management unveiled a fresh **€1.0 billion productivity programme through end-2029** on November 4, 2026 to neutralize Foods stranded costs and drive Base Case Underlying Operating Margin from 20.0% (FY25A) to 21.4% (FY30E) [ASSUMPTION].",
        "**Pillar 3 — Back-to-Back Portfolio Simplification Toward Pureplay HPC:** Completing the 80.15% demerger of The Magnum Ice Cream Company (Dec 6, 2025; retaining a 19.85% stake worth €1,852M) and signing the $44.8B Reverse Morris Trust to combine Foods (ex-India) with McCormick (expected close mid-2027) will transform Unilever into a focused Beauty, Personal Care, and Home Care pureplay with ~€6B in planned 2026–2029 buybacks.",
        "**Pillar 4 — Emerging-Market Scale Advantage Offset by FX Translation Reality:** Emerging Markets generate 59.4% of continuing sales (€30.0B in FY25), led by 61.9%-owned Hindustan Unilever (HUL) in India and high-growth franchises in Brazil and Indonesia. While EM volume compounding (+8.3% 9M26 APA USG; +8.5% Q3 LatAm USG) underpins superior organic growth vs. Western peers, chronic FX drag (-5.9% FY25, -2.9% 9M26) tempers hard-currency EUR EPS compounding.",
        "**Pillar 5 — Valuation Discipline Dictates HOLD Pending RMT Execution & Wellbeing Recovery:** At $66.42 (14.0x FY26E IFRS EBITDA / 13.1x UEBITDA / 18.2x FY27E Underlying EPS), Unilever trades just ~6%–7% below our 8-peer Global Staples median (14.9x EV/EBITDA, 19.5x Fwd P/E) and within 11.4% of our $74.00 blended target ($77.42 DCF Perpetuity, $71.08 EV/EBITDA Comps, $71.12 Fwd P/E Comps, $74.90 SOTP cross-check). We prefer to await cleaner regulatory visibility on the mid-2027 Foods-McCormick close, a US Wellbeing inflection, or a more attractive entry near $60–$62 before upgrading to BUY.",
    ]
    for pl in pillars:
        add_bullet(doc, pl, glyph="■", font_size=9.2)

    add_chart(doc, fig_ctr, "chart_05_usg_uvg_upg_disaggregation.png",
              "Unilever USG = UVG + UPG Disaggregation (FY23A–9M 2026A)",
              "Unilever FY2025 Form 20-F, H1 2026 Form 6-K, and Q3 2026 Trading Statement (2026-10-28).")
    add_chart(doc, fig_ctr, "chart_06_segment_growth_margin_matrix.png",
              "Continuing Business Group Positioning: 9M 2026 USG vs. FY2025 UOM",
              "Unilever FY2025 Form 20-F Note 2 & Q3 2026 Trading Statement (2026-10-28).")

    add_section_banner(doc, "Comprehensive Risk Assessment (10 Risks Across 4 Categories)", level=2)
    render_md_lines(doc, res_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. Company Overview & Industry Landscape (Company 101)", level=1)

    company_101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY & STRATEGIC TRANSFORMATION", "2.2 Company History & Strategic Transformation", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS, BRANDS & PORTFOLIO ARCHITECTURE", "2.4 Products, Brands & Portfolio Architecture",
         ("chart_03_revenue_by_product_stacked_area.png", "Continuing Turnover by Business Group (FY23A–FY30E, Stacked Area)", "Unilever FY2025 Form 20-F Note 2 & Internal Base Case Draft Model [ASSUMPTION].")),
        ("5. CUSTOMERS, CHANNELS & GO-TO-MARKET STRATEGY", "2.5 Customers, Channels & Go-to-Market Strategy",
         ("chart_04_revenue_by_geography_stacked_bar.png", "Continuing Turnover by Geographical Region (FY23A–FY30E, Stacked Bar)", "Unilever FY2025 Form 20-F Note 2 & Internal Base Case Draft Model [ASSUMPTION].")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview",
         ("chart_07_emerging_vs_developed_mix.png", "Emerging vs. Developed Market Mix & 9M 2026 Regional Growth", "Unilever FY2025 Form 20-F Note 2 & Q3 2026 Trading Statement (2026-10-28).")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape",
         ("chart_16_peer_margin_benchmarking.png", "Global Consumer Staples Peer Gross & EBITDA Margin Benchmarking", "Yahoo Finance (yfinance) LTM peer metrics (2026-11-27) & Unilever FY26E Draft Model.")),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", None),
    ]
    for src_key, sec_title, chart_spec in company_101_map:
        add_section_banner(doc, sec_title, level=2)
        render_md_lines(doc, res_secs.get(src_key, []))
        if chart_spec:
            add_chart(doc, fig_ctr, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_section_banner(doc, "3.1 Historical Financial Performance & Continuing Operations Re-Presentation", level=2)
    add_body(
        doc,
        "Following the December 6, 2025 demerger of The Magnum Ice Cream Company N.V. (TMICC), Unilever's audited FY2025 Form 20-F re-presents FY2023A–FY2025A Income Statement and Segment metrics strictly on a **Continuing Operations basis** (Beauty & Wellbeing, Personal Care, Home Care, and Foods). Continuing turnover moved from **€51,680M** (FY23A) to **€52,479M** (FY24A, +1.5%) and **€50,503M** (FY25A, -3.8% reported due to a -5.9% FX headwind and -1.2% net disposals offsetting +3.5% USG). Crucially, underlying profitability improved materially across this period: Gross Margin expanded **+340 bps** from 43.5% (FY23A) to 46.9% (FY25A), allowing Unilever to step up Brand & Marketing Investment (BMI) from 14.6% to 16.1% of turnover while lifting Non-GAAP Underlying Operating Margin (UOM) by **+240 bps** from 17.6% (€9,079M) to 20.0% (€10,084M) and Statutory IFRS Operating Margin to **17.9%** (€9,037M)."
    )
    add_body(
        doc,
        "Operational momentum accelerated markedly during the first nine months of 2026: **9M 2026 continuing turnover reached €38,919M (+2.7% reported; LTM Q3 2026 €51,509M)** on **+4.9% USG** (+3.8% UVG, +1.1% UPG), with H1 2026 UOM rising +10 bps YoY to **20.3%** (€5,193M) and Statutory IFRS Operating Profit increasing +2.6% YoY to **€4,885M** (19.1% margin, +40 bps YoY; H1/Q3 2026 Form 6-Ks). Non-underlying operating items (€1,047M in FY25A, primarily €599M restructuring and €288M acquisition/disposal costs) are already trending lower (€308M in H1 2026 vs. €386M in H1 2025) following completion of the €800M productivity programme."
    )
    add_chart(doc, fig_ctr, "chart_02_total_turnover_trajectory.png",
              "Total Continuing Turnover (€B) & Reported YoY Growth Trajectory (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F & Internal Base Case Draft Model [ASSUMPTION].")

    # Segment & Geography Forecast Table
    add_section_banner(doc, "3.2 Five-Year Operating Projections & Explicit Forecast Assumptions (FY26E–FY30E)", level=2)
    add_body(
        doc,
        "Our Base Case 5-year forecast (`Case = 2` in `UL_Financial_Model_2026-11-30.xlsx` `[ASSUMPTION]`) projects continuing turnover compounding at a **4.1% 5-year CAGR (FY25A–FY30E)** from €50,503M to **€61,820M** (FY26E–FY30E CAGR of 4.3% under neutral outer-year FX). Key segment and cost assumptions include: (1) **Beauty & Wellbeing** compounding at ~6.1% annually (€12,848M → €17,221M) as Prestige Beauty (K18, Hourglass), Vaseline, Hair Care, and Grüns offset near-term Wellbeing channel rebalancing; (2) **Personal Care** growing ~5.1% annually (€13,161M → €16,907M) led by Dove, Deodorants, and Dr. Squatch/Wild full-year run-rates; (3) **Home Care** expanding ~4.2% annually (€11,565M → €14,225M) driven by India/LatAm liquid conversion; and (4) **Foods** stabilizing from -3.1% reported in FY26E to +1.5%–2.0% outer-year growth (€12,929M → €13,467M on consolidated status-quo basis)."
    )
    yrs_all = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    seg_hdrs = ["Turnover Breakdown (€M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_rows = [
        ["Beauty & Wellbeing"] + [f"{SEGS['Beauty & Wellbeing'][y]:,.0f}" for y in yrs_all],
        ["Personal Care"] + [f"{SEGS['Personal Care'][y]:,.0f}" for y in yrs_all],
        ["Home Care"] + [f"{SEGS['Home Care'][y]:,.0f}" for y in yrs_all],
        ["Foods"] + [f"{SEGS['Foods'][y]:,.0f}" for y in yrs_all],
        ["Total Continuing Turnover"] + [f"{SEGS['Total'][y]:,.0f}" for y in yrs_all],
        ["Asia Pacific Africa"] + [f"{GEOS['Asia Pacific Africa'][y]:,.0f}" for y in yrs_all],
        ["The Americas"] + [f"{GEOS['The Americas'][y]:,.0f}" for y in yrs_all],
        ["Europe"] + [f"{GEOS['Europe'][y]:,.0f}" for y in yrs_all],
    ]
    add_styled_table(doc, seg_hdrs, seg_rows, col_widths=[2.0, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
                     font_size=7.6, highlight_rows=[4],
                     source="Unilever FY2025 Form 20-F Note 2 & Revenue Model tab in UL_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_body(
        doc,
        "On profitability, we model **Gross Margin expanding +125 bps over five years from 46.9% (FY25A) to 48.2% (FY30E)** `[ASSUMPTION]` driven by Power Brands mix shift toward higher-margin Beauty & Personal Care and supply-chain automation. We hold **BMI** at a highly competitive **16.0%–16.4% of turnover**, while the newly unveiled **€1.0B productivity programme** lowers **Overheads** from 10.9% (FY25A) to **10.4% (FY30E)**, lifting **Non-GAAP UOM from 20.0% to 21.4%** (€13,229M). As non-underlying restructuring expenses moderate from 2.1% of sales (FY25A) to 0.8% (FY29E–FY30E), **Statutory IFRS EBIT margin expands +270 bps from 17.9% to 20.6%** (€12,735M) and **Statutory IFRS EBITDA reaches €14,342M (23.2% margin)**—with Share-Based Compensation (`~0.5%` of sales) remaining strictly expensed throughout."
    )
    add_chart(doc, fig_ctr, "chart_08_gross_margin_opex_bridge.png",
              "Gross Margin, Brand Investment, Overheads & Operating Margin Trajectory (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F Note 3 & Internal Base Case Draft Model [ASSUMPTION].")
    add_chart(doc, fig_ctr, "chart_09_uop_vs_ifrs_ebit_reconciliation.png",
              "Non-GAAP Underlying Operating Profit (UOP) vs. Statutory IFRS EBIT (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F & Internal Base Case Draft Model [ASSUMPTION].")
    add_chart(doc, fig_ctr, "chart_10_ebitda_margin_trajectory.png",
              "Statutory IFRS EBITDA vs. Underlying UEBITDA & Margin Trajectory (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F & Internal Base Case Draft Model [ASSUMPTION].")
    add_chart(doc, fig_ctr, "chart_11_eps_growth_bridge.png",
              "Continuing IFRS Diluted EPS vs. Non-GAAP Underlying Diluted EPS (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F Note 7 (restated post 8-for-9 split) & Draft Model [ASSUMPTION].")

    add_section_banner(doc, "3.3 Cash Flow Generation, Working Capital & Capital Allocation", level=2)
    add_body(
        doc,
        "Unilever's structural negative working capital (216–231 payables days vs. 47–55 receivables/inventory days) and modest capital intensity (**CapEx = 3.1% of turnover**, ~€1.6B–€1.9B/year `[ASSUMPTION]`) generate exceptional cash flow durability. Under our Base Case, Operating Cash Flow expands from **€8,350M** (FY25A) to **€11,234M** (FY30E), lifting **Free Cash Flow (CFO less CapEx)** from **€6,759M** (FY25A) to **€9,318M** (FY30E, 15.1% FCF margin)—comfortably funding Unilever's ~60% underlying dividend payout (€4.0B–€5.2B/year) and recurring **€1.5B/year share buybacks** without breaching its ~2.0x Net Debt/UEBITDA leverage target or €3.5B minimum cash floor."
    )
    add_chart(doc, fig_ctr, "chart_12_fcf_and_cash_conversion.png",
              "Cash Flow Durability: CFO, CapEx & Free Cash Flow Conversion (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F Cash Flow Statement & Internal Base Case Draft Model [ASSUMPTION].")
    add_chart(doc, fig_ctr, "chart_13_capital_allocation_returns.png",
              "Shareholder Capital Returns: Ordinary Dividends & Share Buybacks (FY23A–FY30E)",
              "Unilever FY2025 Form 20-F, H1 2026 Form 6-K & Internal Base Case Draft Model [ASSUMPTION].")
    add_chart(doc, fig_ctr, "chart_14_balance_sheet_net_debt_bridge.png",
              "Enterprise Value Bridge Waterfall (30 June 2026 Balance Sheet & 2026-11-27 Market Cap)",
              "Unilever H1 2026 Form 6-K Note 9 & yfinance 2026-11-27 close (Ex-IFRS 16 Leases €1,308M).")

    add_section_banner(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body(
        doc,
        "Our workbook's single `Case` selector (`Scenarios!B5`) dynamically stress-tests all three statements and DCF valuation simultaneously while preserving exact `0.00` Balance Sheet and Cash Flow tie-out checks across every case: (1) **Bear Case (`Case = 1`, 20% probability, $52.93 / €48.24, -20.3%):** Persistent EM FX/macro drag, prolonged US Wellbeing/Foods softness, sticky overheads, 1.7% 5Y revenue CAGR, 18.7% FY30E IFRS EBIT margin, 1.75% terminal g / 12.0x exit EBITDA; (2) **Base Case (`Case = 2`, 60% probability, $74.26 raw → $74.00 PT, +11.4%):** Mid-single-digit HPC growth, gradual €1.0B productivity capture, 4.1% 5Y revenue CAGR, 20.6% FY30E EBIT margin, 2.25% g / 13.5x exit EBITDA; (3) **Bull Case (`Case = 3`, 20% probability, $103.84 / €94.64, +56.3%):** Accelerating Power Brands + Wellbeing surge, full €1.0B cost savings, Pureplay HPC multiple re-rating post-McCormick RMT, 5.5% 5Y revenue CAGR, 22.8% FY30E EBIT margin, 2.75% g / 15.5x exit EBITDA. The probability-weighted expected value is **$75.91** (€69.19), tightly confirming our **$74.00** blended target."
    )
    add_chart(doc, fig_ctr, "chart_15_scenario_comparison_bars.png",
              "Bear / Base / Bull Scenario Operating & Valuation Comparison",
              "Internal 3-Scenario Financial Model (UL_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FULL TASK 3 TABLES + CORE PRIORITY CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    for sec_k, sub_t, ch_list in [
        ("1. EXECUTIVE VALUATION SUMMARY & RATING", "4.1 Executive Valuation Summary & Rating", []),
        ("3. DISCOUNTED CASH FLOW (DCF) VALUATION (IFRS EUR → USD ADR)", "4.2 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivity", [
            ("chart_18_ufcf_pv_and_tv_mix.png", "DCF Explicit 5-Year UFCF Present Value & Terminal Value Mix", "Internal Base Case DCF Model (UL_Financial_Model_2026-11-30.xlsx, SBC Strictly Expensed) [ASSUMPTION]."),
            ("chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Live Sensitivity Heatmap (EUR WACC × Terminal Growth g, USD per ADR)", "Internal Live-Formula SUMPRODUCT DCF Matrix (DCF!C64:G68, Spot EUR/USD = 1.0972) [ASSUMPTION]."),
        ]),
        ("4. COMPARABLE COMPANY ANALYSIS & SOTP CROSS-CHECK", "4.3 Comparable Company Analysis & Pureplay HPC SOTP Cross-Check", [
            ("chart_17_peer_valuation_multiples.png", "Global Consumer Staples Peer Valuation Multiples (EV/EBITDA & Forward P/E)", "Yahoo Finance (yfinance) as of 2026-11-27 & Internal Base Case Draft Model."),
        ]),
        ("5. WEIGHTED VALUATION RECONCILIATION & SCENARIO ANALYSIS", "4.4 Weighted Valuation Summary & Valuation Football Field", [
            ("chart_32_valuation_football_field.png", "Unilever PLC (NYSE: UL) — Valuation Football Field & 12-Month Price Target", "Internal Valuation Model (UL_Financial_Model_2026-11-30.xlsx, Valuation Summary tab) [ASSUMPTION]."),
        ]),
        ("6. CATALYSTS & RISKS TO PRICE TARGET", "4.5 Catalysts & Rating Change Triggers", []),
    ]:
        add_section_banner(doc, sub_t, level=2)
        render_md_lines(doc, val_secs.get(sec_k, []))
        for ch in ch_list:
            add_chart(doc, fig_ctr, ch[0], ch[1], ch[2])

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES (RECONCILED TO EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix A: Extended Financial Model Statements (FY2023A–FY2030E)", level=1)
    add_body(doc, "All figures extracted directly from the LibreOffice-recalculated canonical workbook (`UL_Financial_Model_2026-11-30.xlsx`, `Case = 2` Base Case, 0 errors, 0 uncached formulas). Units: EUR millions, except per-share data.", font_size=8.5)

    # A1: Full Income Statement
    add_section_banner(doc, "Table A-1: Consolidated Income Statement (Continuing Operations, IFRS EUR Millions)", level=2)
    is_rows = [
        ["Turnover (Revenue)"] + [f"{IS['revenue'][y]:,.0f}" for y in yrs_all],
        ["Gross Profit"] + [f"{IS['gross_profit'][y]:,.0f}" for y in yrs_all],
        ["  Gross Margin (%)"] + [f"{IS['gross_margin'][y]*100:.1f}%" for y in yrs_all],
        ["Brand & Marketing Investment (BMI)"] + [f"{IS['bmi'][y]:,.0f}" for y in yrs_all],
        ["Overheads (incl. R&D)"] + [f"{IS['overheads'][y]:,.0f}" for y in yrs_all],
        ["Underlying Operating Profit (Non-GAAP UOP)"] + [f"{IS['uop'][y]:,.0f}" for y in yrs_all],
        ["  Underlying Operating Margin (%)"] + [f"{IS['uom'][y]*100:.1f}%" for y in yrs_all],
        ["Non-Underlying Operating Items"] + [f"{IS['non_underlying'][y]:,.0f}" for y in yrs_all],
        ["Operating Profit (Statutory IFRS EBIT)"] + [f"{IS['ebit'][y]:,.0f}" for y in yrs_all],
        ["  Statutory IFRS EBIT Margin (%)"] + [f"{IS['ebit_margin'][y]*100:.1f}%" for y in yrs_all],
        ["Profit Before Taxation (EBT)"] + [f"{IS['ebt'][y]:,.0f}" for y in yrs_all],
        ["Income Tax Expense"] + [f"{IS['tax'][y]:,.0f}" for y in yrs_all],
        ["Net Income from Continuing Operations (IFRS)"] + [f"{IS['net_income_cont'][y]:,.0f}" for y in yrs_all],
        ["Continuing Profit Available to Ordinary Shareholders"] + [f"{IS['cont_attr'][y]:,.0f}" for y in yrs_all],
        ["Total Net Profit Attributable to Owners (IFRS)"] + [f"{IS['total_attr'][y]:,.0f}" for y in yrs_all],
        ["Diluted Shares (Millions, Post 8-for-9 Split)"] + [f"{IS['diluted_shares'][y]:,.1f}" for y in yrs_all],
        ["Diluted EPS — Continuing Ops (€, IFRS)"] + [f"€{IS['diluted_eps_cont'][y]:.2f}" for y in yrs_all],
        ["Underlying Diluted EPS (€, Non-GAAP)"] + [f"€{IS['underlying_eps'][y]:.2f}" for y in yrs_all],
        ["Statutory IFRS EBITDA"] + [f"{IS['ebitda'][y]:,.0f}" for y in yrs_all],
        ["Underlying EBITDA (UEBITDA, Non-GAAP)"] + [f"{IS['uebitda'][y]:,.0f}" for y in yrs_all],
    ]
    add_styled_table(doc, ["Income Statement (€M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                     is_rows, col_widths=[2.40, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
                     font_size=7.3, highlight_rows=[0, 5, 8, 12, 16, 17],
                     source="Unilever FY2025 Form 20-F & UL_Financial_Model_2026-11-30.xlsx (Income Statement tab).")

    # A2: Cash Flow & Balance Sheet Summary
    add_section_banner(doc, "Table A-2: Consolidated Cash Flow & Balance Sheet Summary (IFRS EUR Millions)", level=2)
    cfbs_rows = [
        ["Net Cash from Continuing Operating Activities"] + [f"{CF['cfo_cont'][y]:,.0f}" for y in yrs_all],
        ["Total Cash Flows from Operating Activities (CFO)"] + [f"{CF['cfo_total'][y]:,.0f}" for y in yrs_all],
        ["Capital Expenditures (PP&E & Intangibles)"] + [f"{CF['capex'][y]:,.0f}" for y in yrs_all],
        ["Free Cash Flow (CFO less CapEx)"] + [f"{CF['fcf'][y]:,.0f}" for y in yrs_all],
        ["  Free Cash Flow Margin (% of Turnover)"] + [f"{CF['fcf_margin'][y]*100:.1f}%" for y in yrs_all],
        ["Ordinary Dividends Paid"] + [f"{CF['dividends'][y]:,.0f}" for y in yrs_all],
        ["Share Repurchases (Buybacks)"] + [f"{CF['buybacks'][y]:,.0f}" for y in yrs_all],
        ["Ending Cash & Cash Equivalents (per BS)"] + [f"{CF['ending_cash'][y]:,.0f}" for y in yrs_all],
        ["Total Assets"] + [f"{BS['total_assets'][y]:,.0f}" for y in yrs_all],
        ["Total Liabilities"] + [f"{BS['total_liabilities'][y]:,.0f}" for y in yrs_all],
        ["Shareholders' Equity (Owners of Parent)"] + [f"{BS['shareholders_equity'][y]:,.0f}" for y in yrs_all],
        ["Non-Controlling Interests (Book Value)"] + [f"{BS['nci'][y]:,.0f}" for y in yrs_all],
        ["Total Equity"] + [f"{BS['total_equity'][y]:,.0f}" for y in yrs_all],
        ["Balance Sheet Check (Assets − L&E)"] + [f"{BS['bs_check'][y]:.2f}" for y in yrs_all],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet (€M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                     cfbs_rows, col_widths=[2.40, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60, 0.60],
                     font_size=7.3, highlight_rows=[1, 3, 8, 12, 13],
                     source="Unilever FY2025 Form 20-F & UL_Financial_Model_2026-11-30.xlsx (Cash Flow & Balance Sheet tabs). FY23–24 BS includes Ice Cream pre-demerger.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_banner(doc, "Appendix B: Data Sources & Primary References", level=1)
    refs = [
        ("Unilever PLC FY2025 Annual Report on Form 20-F (filed 2026-03-12)", "https://www.sec.gov/Archives/edgar/data/217410/000021741026000007/ul-20251231.htm"),
        ("Unilever PLC FY2025 Full Year Results Form 6-K (filed 2026-02-12)", "https://www.sec.gov/Archives/edgar/data/217410/000165495426001155/a6773s.htm"),
        ("Unilever Foods & McCormick Reverse Morris Trust Form 6-K (filed 2026-03-31)", "https://www.sec.gov/Archives/edgar/data/217410/000021741026000019/apollo6-kfiling.htm"),
        ("Unilever Press Release: Unilever Combines Unilever Foods with McCormick (2026-03-31)", "https://www.unilever.com/news/press-and-media/press-releases/2026/unilever-announces-the-combination-of-unilever-foods-with-mccormick/"),
        ("Unilever Share Buy-Back Programme Form 6-K (filed 2026-04-30)", "https://www.sec.gov/Archives/edgar/data/217410/000165495426004088/a5599c.htm"),
        ("Unilever H1 2026 Interim Results Form 6-K (filed 2026-07-28)", "https://www.sec.gov/Archives/edgar/data/217410/000021741026000057/ul-20260630.htm"),
        ("Unilever Q3 2026 Trading Statement Form 6-K (filed 2026-10-28)", "https://www.sec.gov/Archives/edgar/data/217410/000021741026000061/a2026-10x28xunileverq320.htm"),
        ("Unilever Total Voting Rights Form 6-K (filed 2026-11-02)", "https://www.sec.gov/Archives/edgar/data/217410/000165495426009377/a4901b.htm"),
        ("Unilever Investor Event 2026 Form 6-K (filed 2026-11-03) & Webcast (2026-11-04)", "https://www.sec.gov/Archives/edgar/data/217410/000165495426009451/a6665b.htm"),
        ("Kimberly-Clark Completion of Kenvue Acquisition Press Release (2026-11-02)", "https://www.investor.kimberly-clark.com/news-releases/news-release-details/kimberly-clark-completes-acquisition-kenvue-creating-preeminent"),
        ("BNP Paribas Fixed Income Focus — German 10Y Bund Benchmark (November 2026)", "https://wealthmanagement.bnpparibas/asia/en/insights/market-strategy/fixed-income-focus-november-2026.html"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body(doc, "Market Data: Yahoo Finance (yfinance) closing equity prices, 52-week ranges, spot FX rates (EURUSD=X, EURGBP=X, CHFUSD=X, INR=X), and peer trading multiples as of November 27, 2026.", font_size=8.3)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_banner(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated analytical assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be published, redistributed, or relied upon externally prior to formal compliance approval.",
        "**Not Investment Advice:** This draft report is provided solely for internal institutional research review and discussion. It does not constitute personalized investment advice, a fiduciary recommendation, an offer to sell, or a solicitation of an offer to buy any security, including ordinary shares or American Depositary Receipts of Unilever PLC.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial data are extracted directly from Unilever PLC's audited SEC Form 20-F and Form 6-K filings (IFRS in EUR millions) and reconciled against SEC EDGAR XBRL. Statutory IFRS (GAAP) and management Non-GAAP ('Underlying') metrics are explicitly separated and reconciled throughout; Share-Based Compensation is strictly expensed in Statutory EBIT and DCF UFCF. Forward projections (FY2026E–FY2030E), WACC parameters, and scenario probabilities represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human verification. Any figure not directly verifiable from primary filings is explicitly tagged [UNSOURCED].",
        "**Rating Methodology:** Standardized 12-month price-return rating thresholds: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%). Unilever's +11.4% implied price return (+14.5% total return incl. 3.1% dividend yield) maps strictly to HOLD.",
    ]
    for d in disclosures:
        add_body(doc, d, space_after=4.0, font_size=8.5)

    signoff_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Date: 2026-11-30"],
        ["Document Classification", "DRAFT — INTERNAL REVIEW ONLY", "Ticker: NYSE: UL / CIK: 0000217410"],
    ]
    add_styled_table(doc, ["Governance Field", "Designation / Placeholder", "Control Metadata"],
                     signoff_rows, col_widths=[2.0, 3.0, 2.2], font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} (Figures embedded: {fig_ctr.n - 1})")


if __name__ == "__main__":
    assemble()
