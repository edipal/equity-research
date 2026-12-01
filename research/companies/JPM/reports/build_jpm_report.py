#!/usr/bin/env python3
"""
Task 5 — Programmatic Institutional Initiation Report Assembly for JPMorgan Chase & Co. (NYSE: JPM).
Generates: research/companies/JPM/reports/JPM_Initiation_Report_2026-11-30.docx

Reads reconciled cached values from JPM_Financial_Model_2026-11-30.xlsx (data_only=True),
Task 1 prose (JPM_Research_Document_2026-11-30.md), Task 3 prose (JPM_Valuation_Analysis_2026-11-30.md),
and all 21 300 DPI charts in research/companies/JPM/reports/charts/.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path(__file__).resolve().parents[4]
BASE = REPO / "research/companies/JPM"
DATA_DIR = BASE / "data"
MODELS_DIR = BASE / "models"
REPORTS_DIR = BASE / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

MODEL_PATH = MODELS_DIR / "JPM_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = REPORTS_DIR / "JPM_Research_Document_2026-11-30.md"
TASK3_PATH = REPORTS_DIR / "JPM_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "JPM_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
HEADER_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
TOTAL_HEX = "BDD7EE"
ACCENT_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=80, right=80) -> None:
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, col, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instruction: str) -> None:
    fb = OxmlElement("w:fldChar")
    fb.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instruction} "
    fs = OxmlElement("w:fldChar")
    fs.set(qn("w:fldCharType"), "separate")
    fe = OxmlElement("w:fldChar")
    fe.set(qn("w:fldCharType"), "end")
    run._r.extend([fb, it, fs, fe])


def clean_inline_md(text: str) -> list[tuple[str, bool, bool]]:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) into clean styled runs with ZERO raw tokens."""
    # Strip markdown links [text](url) -> text
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Unescape \*
    text = text.replace(r"\*", "*")
    tokens: list[tuple[str, bool, bool]] = []
    pos = 0
    for m in re.finditer(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text):
        if m.start() > pos:
            tokens.append((text[pos:m.start()], False, False))
        seg = m.group(0)
        if seg.startswith("**") and seg.endswith("**"):
            tokens.append((seg[2:-2], True, False))
        elif seg.startswith("*") and seg.endswith("*"):
            tokens.append((seg[1:-1], False, True))
        pos = m.end()
    if pos < len(text):
        tokens.append((text[pos:], False, False))
    return tokens


def add_styled_paragraph(doc, text: str, *, size: float = 9.5, space_after: float = 4.5,
                         bullet: bool = False, square_bullet: bool = False, bold_prefix: str | None = None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bullet or square_bullet:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        rb = p.add_run("■ " if square_bullet else "• ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.color.rgb = NAVY_RGB
        rb.bold = True
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.font.name = "Calibri"
        rp.font.size = Pt(size)
        rp.bold = True
        rp.font.color.rgb = DARK_RGB
    for chunk, is_b, is_i in clean_inline_md(text):
        if not chunk:
            continue
        r = p.add_run(chunk)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.bold = is_b
        r.italic = is_i
        r.font.color.rgb = DARK_RGB
    return p


def add_heading_bar(doc, text: str, level: int = 1):
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    elif level == 2:
        p = doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    else:
        p = doc.add_paragraph(style="Heading 3")
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.bold = True
        r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        return p


def add_table(doc, headers: list[str], rows: list[list[str]], *,
              highlight_rows: set[int] | None = None, font_size: float = 8.0,
              source_note: str | None = None, col_widths: list[float] | None = None,
              compact: bool = False):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    pad_v_hdr = 26 if compact else 40
    pad_v_row = 18 if compact else 32

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v_hdr, bottom=pad_v_hdr, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        clean_h = re.sub(r"\*\*|\*|`|\\", "", str(h))
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        fill = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            shade_cell(cell, fill)
            set_cell_margins(cell, top=pad_v_row, bottom=pad_v_row, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            # Strip any accidental markdown markers
            clean_v = re.sub(r"\*\*|\*|`|\\", "", str(val))
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hi or (j == 0 and (clean_v.startswith("Total") or clean_v.startswith("Blended") or clean_v.startswith("JPMorgan")))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown file by '## ' level-2 headings into ordered section blocks."""
    sections: dict[str, list[str]] = {}
    cur = "_HEADER_"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str], *, sub_level: int = 2) -> None:
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly with zero raw tokens."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, ln[4:].strip(), level=sub_level)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            # Parse markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            rows = []
            hi = set()
            while i < n and lines[i].strip().startswith("|"):
                rcells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(c.startswith("**") for c in rcells[:2]) and (
                    "Total" in rcells[0] or "Median" in rcells[0] or "Blended" in rcells[0] or "Expected" in rcells[0] or "JPMorgan" in rcells[0]
                ):
                    hi.add(len(rows))
                rows.append(rcells)
                i += 1
            src = None
            if i < n and lines[i].strip().startswith("*Source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_table(doc, hdrs, rows, highlight_rows=hi, font_size=7.8, source_note=src)
            continue
        if ln.startswith("*Source:"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(4)
            sr = sp.add_run(ln.strip("*"))
            sr.font.name = "Calibri"
            sr.font.size = Pt(8.0)
            sr.italic = True
            sr.font.color.rgb = MUTED_RGB
            i += 1
            continue
        if re.match(r"^[-*]\s+", ln):
            add_styled_paragraph(doc, re.sub(r"^[-*]\s+", "", ln), bullet=True)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_styled_paragraph(doc, ln, size=9.5, space_after=4.0)
            i += 1
            continue
        add_styled_paragraph(doc, ln)
        i += 1


def fmt_m(val) -> str:
    if val is None or isinstance(val, str):
        return "—"
    v = float(val)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(val, dec=1) -> str:
    if val is None or isinstance(val, str):
        return "—"
    return f"{float(val)*100:.{dec}f}%"


def main() -> Path:
    ms = json.loads((DATA_DIR / "model_summary.json").read_text())
    H = ms["headline"]
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is, ws_bs, ws_cf, ws_rev, ws_sc, ws_w, ws_d, ws_c, ws_v = [
        wb[n] for n in ("Income Statement", "Balance Sheet", "Cash Flow Statement", "Revenue Model",
                        "Scenarios", "WACC", "DCF", "Comparable Companies", "Valuation Summary")
    ]

    t1_sec = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))
    t3_sec = parse_md_sections(TASK3_PATH.read_text(encoding="utf-8"))

    doc = Document()

    # Configure compact institutional margins (0.65" left/right -> 7.2" usable width, charts <= 5.85")
    for s in doc.sections:
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)
        s.top_margin = Inches(0.55)
        s.bottom_margin = Inches(0.55)
        s.left_margin = Inches(0.65)
        s.right_margin = Inches(0.65)
        s.different_first_page_header_footer = False

        # Running Header
        hp = s.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("JPMorgan Chase & Co. (NYSE: JPM) | Initiating Coverage — HOLD ($331.00 Target) | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Mandatory Draft Footer + Page X of Y
        fp = s.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.bold = True
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        add_field(r_np, "NUMPAGES")

    # Normal style default Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, "FCE4D6")
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead Header Table (Left: INITIATING COVERAGE + Title; Right: Rating Box)
    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mh.cell(0, 0), mh.cell(0, 1)
    c_l.width, c_r.width = Inches(4.7), Inches(2.5)
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, HEADER_HEX)
    set_cell_margins(c_l, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_r, top=60, bottom=60, left=80, right=80)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  U.S. LARGE-CAP BANKS (G-SIB)\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r2 = pl.add_run("JPMorgan Chase & Co. (NYSE: JPM)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.5); r2.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("Unrivaled $5.1T Universal Bank Fortress; Balanced Risk/Reward at 2.87x TBV — Initiate at HOLD\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.italic = True; r3.font.color.rgb = WHITE_RGB
    r4 = pl.add_run("Date: 2026-11-30  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]")
    r4.font.name = "Calibri"; r4.font.size = Pt(8.0); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.paragraph_format.space_after = Pt(1)
    pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for k, v, b_flag in [
        ("Rating: ", f"{H['rating']}  (Hold: -10% to +15%)\n", True),
        ("Price (2026-11-27): ", f"${H['price']:.2f}\n", True),
        ("12M Target Price: ", f"${H['target_rounded']:.2f}  ({H['implied_return_pct']:+.1f}%)\n", True),
        ("Expected Total Return: ", f"{H['total_return_pct']:+.1f}% (incl. {H['div_yield_fwd_pct']:.2f}% Div.)\n", False),
        ("52-Week Range: ", f"${H['week52_low']:.2f} – ${H['week52_high']:.2f}\n", False),
        ("Diluted Market Cap: ", f"${H['market_cap']/1e3:.1f}B ({H['diluted_shares']:,.1f}M sh)\n", False),
        ("Q3'26 TBVPS / CET1: ", f"${H['q3_tbvps']:.2f} (2.87x)  |  {H['q3_cet1_pct']:.1f}%", False),
    ]:
        rk = pr.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(8.3); rk.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = pr.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.3); rv.bold = b_flag; rv.font.color.rgb = DARK_RGB

    # Page 1 Quantified Thesis Bullets (4 concise institutional bullets)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(1.5)
    r_th = p_sp.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.2); r_th.bold = True; r_th.font.color.rgb = NAVY_RGB

    p1_bullets = [
        ("Initiate at HOLD with $331.00 12M Target (+2.5% Price / +4.6% Total Return): ",
         "All five bank equity valuation methods converge tightly around $331 — Excess-Capital DDM ($332.12, 50% wt), Justified P/TBV vs. ROTCE ($332.97, 25% wt, R² = 90.3%), Forward P/E ($325.62, 25% wt), Residual Income ($336.84), and Exit P/E ($325.52) — corroborated by our $329.44 probability-weighted scenario value (Bear $249 / Base $331 / Bull $406)."),
        ("Gold-Standard $5.09T Franchise Compounding at ~20% ROTCE: ",
         "Through 9M 2026, GAAP net revenue rose +15.2% YoY to $157.4B (NII $77.9B +10.6%, NIR $79.4B +20.0% incl. $4.6B Q2 Visa gain) with $19.20 GAAP diluted EPS (+24.8% YoY). #1 U.S. retail deposits ($2.78T total deposits), #1 Global IB fees (9.2% wallet share), $5.21T AWM AUM (46% ROE), and a $19.8B tech/AI budget sustain ~19–20% ROTCE through FY2031E vs. 17% long-term target."),
        ("Full Valuation & Asymmetric Capital/Succession Overhangs Cap Near-Term Upside: ",
         "At $322.96 (2.87x Q3 TBVPS of $112.64; 12.9x FY27E EPS of $25.05) against a 4.94% 10Y Treasury yield (9.53% Ke), upside is constrained by Q3 Standardized CET1 stepping down to 14.0% (slowing buybacks to $1B/qtr), an estimated +4% Basel III Endgame CET1 increase unique to JPM vs. ~5% peer relief, and active CEO/CFO transitions (Co-Presidents Petno/Rohrbaugh June 2026; incoming CFO Bregje de Best Nov 2026)."),
        ("Actionable Entry Discipline: ",
         "We view JPM as a core long-term compounder but await a more asymmetric entry point in the $280–$290 zone (~2.2x FY27E TBVPS / ~11.2x FY27E P/E) or constructive Basel III Endgame capital relief to upgrade to BUY."),
    ]
    for pref, body in p1_bullets:
        add_styled_paragraph(doc, body, size=8.1, space_after=1.8, square_bullet=True, bold_prefix=pref)

    # Page 1 Figure 1 (compact height so Page 1 fits cleanly on a single tear sheet!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — JPMorgan Chase (NYSE: JPM) 2-Year Stock Price vs. S&P 500 & XLF Financials",
              "Yahoo Finance closing prices through 2026-11-27; Equity Research Model.", width_in=3.95)

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_cols = [2, 3, 4, 6, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, except per-share)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_rows = [
        ["GAAP Total Net Revenue"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["Net Interest Income (GAAP)"] + [fmt_m(ws_is.cell(18, c).value) for c in p1_cols],
        ["Pre-Provision Profit (PPNR)"] + [fmt_m(ws_is.cell(31, c).value) for c in p1_cols],
        ["Provision for Credit Losses"] + [fmt_m(ws_is.cell(23, c).value) for c in p1_cols],
        ["NI Applicable to Common Stockholders"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(43, c).value:.2f}" for c in p1_cols],
        ["Tangible Book Value Per Share ($)"] + [f"${ws_bs.cell(46, c).value:.2f}" for c in p1_cols],
        ["ROTCE (%) / Std. CET1 Ratio (%)"] + [f"{ws_bs.cell(52, c).value*100:.1f}% / {ws_bs.cell(49, c).value*100:.1f}%" for c in p1_cols],
        ["Implied P/E (x) / P/TBV (x) at $322.96"] + [f"{H['price']/ws_is.cell(43, c).value:.1f}x / {H['price']/ws_bs.cell(46, c).value:.2f}x" for c in p1_cols],
    ]
    add_table(doc, p1_hdr, p1_rows, highlight_rows={5, 7}, font_size=7.4, compact=True,
              col_widths=[2.22, 0.83, 0.83, 0.83, 0.83, 0.83, 0.83],
              source_note="FY2025 10-K (2026-02-13), Q3 2026 10-Q (2026-11-03), & JPM Financial Model [ASSUMPTION FY26E–FY28E].")

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Update field in Microsoft Word or LibreOffice to refresh page numbers. All sections, tables, and 21 charts are fully reconciled to JPM_Financial_Model_2026-11-30.xlsx.")
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.5); r_tn.italic = True; r_tn.font.color.rgb = MUTED_RGB

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean static roadmap summary right below TOC field for PDF clarity
    toc_items = [
        ("Section 1", "Investment Thesis, Pillars & Key Risk Matrix"),
        ("Section 2", "Company 101: Business Model, History, Management, Products, Industry & Competitive Moat"),
        ("Section 3", "Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios"),
        ("Section 4", "Equity-Level Bank Valuation Analysis (DDM, Residual Income, P/TBV vs. ROTCE, Forward P/E)"),
        ("Appendix A", "Extended Audited GAAP Financial Model Schedules (Balance Sheet, Cash Flow, Residual Income)"),
        ("Appendix B", "Data Sources & Primary SEC EDGAR References (Clickable Links)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Review Sign-Off)"),
    ]
    add_table(doc, ["Report Section", "Coverage Scope & Deliverables"], toc_items, font_size=8.5,
              col_widths=[1.4, 5.8], source_note="JPMorgan Chase & Co. Initiating Coverage Package (2026-11-30).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_styled_paragraph(
        doc,
        "We initiate coverage on **JPMorgan Chase & Co. (NYSE: JPM)** with a **HOLD** rating and a **12-Month Target Price of $331.00** "
        "(exact weighted value **$330.71**), implying **+2.5% price upside** and **+4.6% expected 12-month total return** (inclusive of our "
        "projected **2.09%** forward cash dividend yield of $6.74 per share in FY2027E) from the November 27, 2026 NYSE closing price of **$322.96**. "
        "JPMorgan Chase represents the undisputed benchmark for scale, capital discipline, and through-the-cycle profitability in global banking. "
        "Nevertheless, equity returns depend on both franchise compounding and entry price. At **2.87x Q3 2026 tangible book value per share ($112.64)** "
        "and **12.9x FY2027E GAAP diluted EPS ($25.05)** against a **4.94% 10-Year Treasury yield**, JPM already discounts near-peak franchise execution.",
    )

    add_heading_bar(doc, "Four Pillars of Our Investment Thesis", level=2)
    pillars = [
        ("1. Unrivaled Deposit-Funded NII Durability ($2.78T Deposits; 57% L/D Ratio): ",
         "Ranked #1 in U.S. retail deposits for six consecutive years, JPM ended Q3 2026 with $2.78 trillion in total deposits ($1.10T CCB at a 2.78% deposit margin; $1.34T CIB; $261B AWM) at a blended 2.13% interest-bearing deposit cost alongside $676 billion of noninterest-bearing balances. This low-beta funding base drives $105.8B in FY2026E GAAP NII (+10.9% YoY) and supports a durable +4.5% Base NII CAGR through FY2031E ($131.0B) [ASSUMPTION]."),
        ("2. Diversified, High-ROE Fee Engines (CIB + AWM = 55% of Managed Revenue): ",
         "JPM's capital-light fee businesses insulate earnings across interest-rate regimes. CIB captured #1 global investment banking fee wallet share (9.2% YTD 9M 2026; IB fees +24% YoY), grew Payments +13% YoY ($16.0B 9M26), and surged +49% YoY in Equity Markets while overseeing $44.1T in Assets Under Custody. Meanwhile, AWM scaled to $5.21T AUM and $7.90T client assets (+$522B 9M26 net inflows) at a 46% segment ROE."),
        ("3. Technology & AI Industrialization Moat ($19.8B FY2026 Tech Budget): ",
         "JPM's ~$19.8B technology budget (~$2B/yr dedicated to AI across 450+ production use cases already generating ~$2B in annual measurable benefits) creates a scale barrier that regional banks and monoline fintechs cannot replicate, holding GAAP overhead near 53.0% while funding ongoing branch expansion (5,164 branches across 48 states) and Kinexys programmable payments."),
        ("4. Valuation Fullness & Capital/Succession Overhangs Cap Near-Term Re-Rating: ",
         "Three real headwinds prevent a BUY rating at $322.96: (a) Standardized CET1 fell from 15.7% (FY24) to 14.0% (Q3'26) on +13% YoY RWA growth, prompting management to cut Q3 buybacks to $1.0B; (b) under the March 19, 2026 Basel III Endgame re-proposal, JPM uniquely faces an estimated +4% CET1 capital increase (vs. ~5% relief for peers) due to its 4.5% G-SIB surcharge; and (c) active C-suite transitions (Co-Presidents Petno/Rohrbaugh elected June 2026; CFO transition to Bregje de Best post-Q1 2027) signal Jamie Dimon's medium-term CEO succession window."),
    ]
    for pref, body in pillars:
        add_styled_paragraph(doc, body, square_bullet=True, bold_prefix=pref)

    add_heading_bar(doc, "Balanced Risk Matrix (12 Risks Across Four Categories)", level=2)
    risk_rows = [
        ["Company-Specific", "CEO & CFO Succession Transition", "Medium / High", "June 2026 Co-Presidents + $100M 3Y ROTCE RSUs; Nov 2026 CFO handoff"],
        ["Company-Specific", "Cybersecurity & $19.8B Tech/AI ROI", "Medium / High", "Dimon cites cyber as #1 risk; $2B AI spend tracking ~$2B annual benefit"],
        ["Company-Specific", "Capital Deployment / RWA Inflation", "Medium / Med", "Q3 buybacks cut to $1B on RWA surge; $1.5T 10Y SRI requires ROA rigor"],
        ["Company-Specific", "Regulatory Consent Orders / Conduct", "Low-Med / Med", "OCC lifted surveillance order Mar 2026; Fed/CFTC orders remain active"],
        ["Industry / Market", "Basel III Endgame (+4% JPM CET1)", "High / High", "4.5% G-SIB surcharge; ~$30B+ excess capital cushion absorbs transition"],
        ["Industry / Market", "Private Credit & Fintech Competition", "Med-High / Med", "JPM counters via direct lending, Kinexys payments & $19.8B tech moat"],
        ["Industry / Market", "CIB Trading & IB Fee Cyclicality", "High / Med", "44.5% of 9M26 rev from CIB; offset by 55% recurring CCB/AWM/Payments"],
        ["Financial", "Card & Wholesale Credit Cycle", "Medium / High", "Card NCO 2.91% Q3'26; $31.9B total ACL (6.16% Card coverage)"],
        ["Financial", "AFS Duration & AOCI Volatility", "Medium / Med", "Q3 AOCI -$19.8B on 4.94% 10Y yield; pulls to par over duration"],
        ["Financial", "Deposit Beta / Cash Sorting", "Medium / Med", "NIB deposits stabilized at $676B (+8% YoY); #1 U.S. checking acquisition"],
        ["Macroeconomic", "Rate Cuts / Earnings-at-Risk", "Medium / Med", "-100 bps parallel rate shock = -$2.2B NII (+100 bps = +$1.4B NII)"],
        ["Macroeconomic", "Stagflation / Geopolitics / Deficits", "Medium / High", "$1.5T HQLA, 111% LCR, 12.4% DFAST stressed minimum CET1"],
    ]
    add_table(doc, ["Category", "Risk Factor", "Prob. / Impact", "Quantified Context & Mitigants"], risk_rows,
              font_size=7.8, col_widths=[1.15, 1.75, 1.0, 3.3],
              source_note="FY2025 10-K Item 1A, Q3 2026 10-Q, 2026 DFAST Form 8-K (2026-06-24), & Task 1 Research.")

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    add_heading_bar(doc, "2. COMPANY 101 — FRANCHISE, LEADERSHIP & INDUSTRY DEEP DIVE", level=1)

    t1_order = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", [
            ("chart_03_revenue_by_product_stacked_area.png",
             "Figure 3 — Managed Net Revenue by Operating Segment (CCB, CIB, AWM, Corporate, FY23A–FY31E)",
             "FY2025 10-K Note 32, Q3 2026 Supplement, & JPM Revenue Model [ASSUMPTION FY26E–FY31E]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Figure 4 — GAAP Net Revenue by Geographic Region (North America, EMEA, APAC, LatAm, FY23A–FY31E)",
             "FY2025 10-K Note 32 Table 639 & JPM Revenue Model [ASSUMPTION FY26E–FY31E]."),
        ]),
        ("2. COMPANY HISTORY", "2.2 Corporate History & Strategic Evolution", []),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team, CEO/CFO Succession & Governance", []),
        ("4. PRODUCTS & SERVICES", "2.4 Operating Lines of Business & Product Architecture", [
            ("chart_05_segment_roe_and_profit_mix.png",
             "Figure 5 — Operating Segment Profitability: ROE & Net Income Contribution (FY25A vs. 9M 2026A)",
             "FY2025 10-K Table 108 & Q3 2026 Form 10-Q Table 30."),
            ("chart_07_cib_revenue_engine.png",
             "Figure 7 — Commercial & Investment Bank (CIB) Revenue Mix by Sub-Business (FY23A–FY31E)",
             "FY2025 10-K Table 124, Q3 2026 Supplement Table 16, & Revenue Model [ASSUMPTION]."),
            ("chart_08_awm_aum_and_client_assets.png",
             "Figure 8 — Asset & Wealth Management: $5.21T AUM & $7.90T Client Assets Trajectory",
             "FY2025 10-K Table 152 & Q3 2026 Supplement Table 22."),
            ("chart_09_ccb_consumer_franchise.png",
             "Figure 9 — Consumer & Community Banking (CCB) Sub-Segment Revenue Breakdown (FY23A–FY31E)",
             "FY2025 10-K Table 113, Q3 2026 Supplement Table 12, & Revenue Model [ASSUMPTION]."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Omnichannel Go-to-Market", []),
        ("6. INDUSTRY OVERVIEW", "2.6 U.S. G-SIB Banking Industry & Regulatory Environment", []),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Peer Positioning", []),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Organic Growth Runways", []),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment", []),
    ]

    for key, heading_lbl, charts_after in t1_order:
        add_heading_bar(doc, heading_lbl, level=2)
        if key in t1_sec:
            render_md_lines(doc, t1_sec[key], sub_level=3)
        for cf_name, cap, src in charts_after:
            add_chart(doc, cf_name, cap, src, width_in=5.80)

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL)
    # =========================================================================
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "3.1 Historical Financial Performance (FY2023A–9M 2026A) & FY2026E Anchor", level=2)
    add_styled_paragraph(
        doc,
        "JPMorgan Chase has delivered extraordinary multi-year operating compounding across shifting rate and capital-markets environments. "
        "GAAP Total Net Revenue expanded from **$158,104 million** in FY2023A to **$177,556 million** in FY2024A (+12.3%, including a $7.9 billion "
        "Visa Class B-1 share exchange gain) and **$182,447 million** in FY2025A (+2.8% reported; +7.5% core ex-FY24 Visa gain). Momentum accelerated "
        "sharply through **9M 2026A**, with GAAP Total Net Revenue climbing **+15.2% YoY to $157,355 million** (NII $77,913 million +10.6%; NIR $79,442 "
        "million +20.0%, boosted by a **$4.6 billion Q2 2026 Visa Class B-2 share exchange gain** and $1.0 billion of equity investment gains) and "
        "GAAP Diluted EPS jumping **+24.8% YoY to $19.20**. Incorporating management's Q4 2026 earnings call guidance (Total NII ~$28.0B, NII ex-Markets "
        "~$25.5B, Noninterest Expense ~$27.5B), our **FY2026E Anchor** projects **$208,205 million** in GAAP net revenue (+14.1% YoY), **$105,801 million** "
        "in GAAP NII, **$108,961 million** in GAAP noninterest expense (52.3% overhead ratio), **$10,565 million** in credit provisions, and **$67,053 million** "
        "in net income applicable to common stockholders (**$24.94 GAAP diluted EPS**, **22.3% ROTCE**) [ASSUMPTION].",
    )

    add_chart(doc, "chart_02_total_revenue_trajectory.png",
              "Figure 2 — Total GAAP Net Revenue Trajectory (NII vs. Noninterest Revenue, FY23A–FY31E)",
              "FY2025 10-K, Q3 2026 10-Q, & JPM Financial Model [ASSUMPTION FY26E–FY31E].", width_in=5.80)

    # Full Consolidated GAAP Income Statement Table (FY23A–FY31E, 9 annual cols + 9M26A)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdr = ["GAAP Income Statement ($M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_table_rows = [
        ["Net Interest Income (GAAP)"] + [fmt_m(ws_is.cell(18, c).value) for c in is_cols],
        ["Noninterest Revenue (GAAP)"] + [fmt_m(ws_is.cell(15, c).value) for c in is_cols],
        ["Total Net Revenue (GAAP)"] + [fmt_m(ws_is.cell(19, c).value) for c in is_cols],
        ["  Memo: Managed Revenue (FTE)"] + [fmt_m(ws_rev.cell(24, c).value) for c in is_cols],
        ["Total Noninterest Expense"] + [fmt_m(ws_is.cell(30, c).value) for c in is_cols],
        ["Pre-Provision Profit (PPNR)"] + [fmt_m(ws_is.cell(31, c).value) for c in is_cols],
        ["Provision for Credit Losses"] + [fmt_m(ws_is.cell(23, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(34, c).value) for c in is_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(35, c).value) for c in is_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(37, c).value) for c in is_cols],
        ["Preferred Div. & Partic. Alloc."] + [fmt_m((ws_is.cell(38, c).value or 0) + (ws_is.cell(39, c).value or 0)) for c in is_cols],
        ["NI Applicable to Common"] + [fmt_m(ws_is.cell(40, c).value) for c in is_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(42, c).value:,.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(43, c).value:.2f}" for c in is_cols],
        ["Common DPS Declared ($)"] + [f"${ws_is.cell(44, c).value:.2f}" for c in is_cols],
        ["GAAP Overhead Ratio (%)"] + [fmt_pct(ws_is.cell(47, c).value) for c in is_cols],
    ]
    add_table(doc, is_hdr, is_table_rows, highlight_rows={2, 5, 11, 13}, font_size=6.8,
              source_note="JPM_Financial_Model_2026-11-30.xlsx (Income Statement tab); SBC strictly expensed in Compensation.")

    add_heading_bar(doc, "3.2 Forward Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]", level=2)
    add_styled_paragraph(
        doc,
        "Crucially, our FY2027E Base Case removes Q2 2026's non-recurring **$4.6 billion Visa Class B-2 exchange gain** and $1.0 billion of equity "
        "investment gains from Corporate Other Income (normalizing Corporate net revenue to $2,600 million annually). As a result, optical FY2027E "
        "GAAP revenue grows **+2.6% YoY to $213,683 million**, masking robust **+5.5% underlying core revenue growth**, before compounding cleanly at "
        "**+5.4% CAGR from FY2027E to FY2031E ($263,278 million)** [ASSUMPTION]:",
    )
    assump_bullets = [
        ("Net Interest Income & NIM (+4.5% Core NII Growth): ",
         "NII ex-Markets grows from $97.2B (FY26E) to $101.6B (FY27E) and $121.1B (FY31E) alongside +4.8% annual deposit growth and +5.2% loan growth, holding Managed NIM near ~2.45%–2.48% (ex-Markets NIM ~3.6%–3.7%) as deposit mix stabilizes."),
        ("Segment Fee Drivers (CCB +4.8%, CIB +5.2%, AWM +7.5%): ",
         "CCB is led by Card Services & Auto (~6.2% growth on $253B+ card outstandings), CIB by Payments (+6.8%) and #1 Investment Banking (+6.0%), and AWM by recurring Asset Management & Global Private Bank fees (+7.5% on $5.21T+ AUM compounding)."),
        ("Noninterest Expense & AI Operating Leverage (53.0% Base Overhead Ratio): ",
         "GAAP noninterest expense scales to $113.3B in FY27E (53.0% of GAAP revenue), accommodating a $20B+ annual technology/AI budget, ongoing branch openings, and full GAAP expensing of SBC ($4.5B–$5.7B/yr)."),
        ("Credit Quality Normalization (0.80% Provision Rate): ",
         "Credit provisions normalize from 0.66% of gross loans in FY26E ($10.6B) to 0.80% across FY27E–FY31E ($13.5B in FY27E → $16.5B in FY31E), reflecting benign Card NCO normalization (~3.4%) and prudent wholesale reserve builds (1.65% ACL/loans)."),
        ("Capital, CET1 & Buybacks (14.0% Target Standardized CET1 Floor): ",
         "Standardized RWA moderates from 2026's +11.5% surge to +4.8% annually ($2.21T FY26E → $2.79T FY31E). Retaining 14.0% CET1 against ΔRWA leaves ~78% of common net income ($50.8B in FY27E → $63.4B in FY31E) available for common dividends (+7.0%/yr DPS growth) and share repurchases (retiring ~3.2%–3.5% of shares/yr while keeping CET1 in a 14.3%–15.9% fortress range)."),
    ]
    for pref, body in assump_bullets:
        add_styled_paragraph(doc, body, bullet=True, bold_prefix=pref)

    add_chart(doc, "chart_06_nii_ex_markets_and_nim.png",
              "Figure 6 — Net Interest Income (ex-Markets vs. Markets) & Managed NIM (FY23A–FY31E)",
              "FY2025 10-K Table 99, Q3 2026 Supplement Table 29, & Revenue Model [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_10_opex_tech_and_efficiency.png",
              "Figure 10 — Noninterest Expense Composition & GAAP Overhead Ratio (FY23A–FY31E)",
              "FY2025 10-K, Q3 2026 10-Q, & Income Statement [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_11_credit_quality_provisions_nco.png",
              "Figure 11 — Credit Quality: Annual Credit Provisions, Loan Loss Reserves & Provision Rate",
              "FY2025 10-K, Q3 2026 Supplement, & Financial Model [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_12_gaap_net_income_and_eps.png",
              "Figure 12 — GAAP Net Income Applicable to Common Stockholders & Diluted EPS (FY23A–FY31E)",
              "FY2025 10-K, Q3 2026 10-Q, & Income Statement [ASSUMPTION].", width_in=5.80)

    add_heading_bar(doc, "3.3 Balance Sheet, Fortress Liquidity, CET1 Capital & ROTCE", level=2)
    add_styled_paragraph(
        doc,
        "JPMorgan Chase's balance sheet crossed **$5.092 trillion** in Q3 2026A (+11.7% YoY), funded by **$2.781 trillion in deposits** (57% loans-to-deposits "
        "ratio) and backed by **$1.5 trillion in cash and marketable securities** (111% firm LCR) and **$599 billion in eligible external TLAC**. "
        "Standardized CET1 capital reached **$304,146 million** (14.0% ratio on $2,177.5B RWA per the Q3 2026 Form 10-Q — 250 bps above the 11.5% Fed "
        "regulatory requirement and 160 bps above JPM's 12.4% DFAST Severely Adverse stressed minimum). In our Base Case, TBVPS compounds at a **+10.5% "
        "5-year CAGR** from **$117.05 (FY26E)** to **$129.73 (FY27E)** and **$193.13 (FY31E)**, while ROTCE moderates gradually from **22.3% (FY26E)** "
        "to **20.3% (FY27E)** and **19.1% (FY31E)** — consistently 200+ bps above management's 17% through-the-cycle target [ASSUMPTION].",
    )

    add_chart(doc, "chart_13_balance_sheet_loans_deposits.png",
              "Figure 13 — Fortress Funding Base: Deposits vs. Gross Loans & L/D Ratio (FY23A–FY31E)",
              "FY2025 10-K, Q3 2026 10-Q, & Balance Sheet [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_14_cet1_rwa_and_stress_buffer.png",
              "Figure 14 — Basel III Standardized CET1 Ratio, Fed Minimum (11.5%), DFAST Stressed Min & RWA",
              "FY2025 10-K, Q3 2026 10-Q, 2026 DFAST Form 8-K, & Balance Sheet [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_15_rotce_and_tbvps_compounding.png",
              "Figure 15 — Tangible Book Value Per Share Compounding & ROTCE vs. 17% Target",
              "FY2025 10-K, Q3 2026 Supplement, & Balance Sheet [ASSUMPTION].", width_in=5.80)
    add_chart(doc, "chart_16_excess_capital_return_bridge.png",
              "Figure 16 — 5-Year Excess-Capital Distributable Equity Cash Flow Bridge (FY27E–FY31E)",
              "JPM Financial Model DCF tab (14.0% Target CET1, +4.8% RWA CAGR) [ASSUMPTION].", width_in=5.80)

    add_heading_bar(doc, "3.4 Bear / Base / Bull Scenario Analysis [ASSUMPTION]", level=2)
    sc_tbl = [
        ["CCB / CIB / AWM Growth (FY27E–31E)", "2.5% / 2.0% / 4.0%", "4.8% / 5.2% / 7.5%", "6.8% / 7.8% / 10.5%"],
        ["Core NII Growth / Overhead Ratio", "+1.5% / 55.5%", "+4.5% / 53.0%", "+6.8% / 50.5%"],
        ["Provision Rate (% Ending Loans)", "1.10%", "0.80%", "0.62%"],
        ["RWA Growth / Target Std. CET1 Ratio", "+4.2% / 14.5%", "+4.8% / 14.0%", "+5.5% / 13.5%"],
        ["Terminal Growth (g) / Exit P/E / Fwd P/E", "2.75% / 10.5x / 11.5x", "3.25% / 12.5x / 13.0x", "3.50% / 14.0x / 14.5x"],
        ["FY2027E GAAP Net Revenue ($M)", "$206,516", "$213,683", "$220,112"],
        ["FY2027E / FY2031E GAAP Diluted EPS ($)", "$21.11 / $24.45", "$25.05 / $35.03", "$28.46 / $46.60"],
        ["FY2027E / FY2031E ROTCE (%)", "17.2% / 14.0%", "20.3% / 19.1%", "23.1% / 24.0%"],
        ["Excess-Capital DDM Implied Value ($/sh)", "$225.52", "$332.12", "$432.95"],
        ["Blended Implied Equity Value ($/sh)", "$248.83 ($249)", "$330.71 ($331)", "$406.23 ($406)"],
        ["Implied Return vs. $322.96 / Rating", "-22.9% (SELL)", "+2.5% (HOLD)", "+25.7% (BUY)"],
    ]
    add_table(doc, ["Scenario Parameter / Output", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"],
              sc_tbl, highlight_rows={6, 9, 10}, font_size=8.0, col_widths=[2.7, 1.5, 1.5, 1.5],
              source_note="JPM_Financial_Model_2026-11-30.xlsx (Scenarios, DCF, & Valuation Summary tabs; BS Check = $0.00 across all 3 cases).")

    add_chart(doc, "chart_17_scenario_comparison_bear_base_bull.png",
              "Figure 17 — Bear / Base / Bull Scenario Comparison (FY27E GAAP EPS & Blended Implied Share Price)",
              "JPM Financial Model Scenarios & Valuation Summary tabs [ASSUMPTION].", width_in=5.80)

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: EQUITY-LEVEL BANK VALUATION ANALYSIS (TASK 3 + CHARTS)
    # =========================================================================
    add_heading_bar(doc, "4. EQUITY-LEVEL BANK VALUATION ANALYSIS", level=1)

    t3_order = [
        ("1. EXECUTIVE VALUATION SUMMARY", "4.1 Executive Valuation Summary", []),
        ("2. G-SIB BANK VALUATION METHODOLOGY (NO INDUSTRIAL EV/EBITDA OR WACC)", "4.2 G-SIB Bank Valuation Framework", []),
        ("3. COST OF EQUITY (`Ke`) BUILD", "4.3 CAPM Cost of Equity (Ke = 9.53%)", []),
        ("4. EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME CROSS-CHECK (50% WEIGHT)", "4.4 Excess-Capital Equity DDM, Residual Income & 5×5 Sensitivity", [
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 20 — Excess-Capital DDM 5×5 Sensitivity Heatmap (Cost of Equity Ke vs. Terminal Growth g)",
             "JPM Financial Model DCF tab (cells B70:F74, centered on Ke = 9.53%, g = 3.25%, Base = $332.12).", 5.45),
        ]),
        ("5. JUSTIFIED P/TBV VS. ROTCE & FORWARD P/E COMPS (50% COMBINED WEIGHT)", "4.5 Comparable Bank Multiples, P/TBV vs. ROTCE Regression & Forward P/E", [
            ("chart_18_peer_forward_pe_comparison.png",
             "Figure 18 — U.S. G-SIB & Super-Regional Bank Forward P/E Comparison (JPM vs. 8 Peers)",
             "Yahoo Finance consensus forward P/E as of 2026-11-27; JPM FY27E GAAP EPS ($25.05).", 5.75),
            ("chart_19_peer_ptbv_vs_rotce_regression.png",
             "Figure 19 — Peer P/TBV vs. ROTCE OLS Regression (R² = 90.3%, JPM vs. 8 U.S. Banks)",
             "SEC EDGAR Q3 2026 XBRL filings & Yahoo Finance (2026-11-27); Comparable Companies tab.", 5.75),
        ]),
        ("6. VALUATION RECONCILIATION, FOOTBALL FIELD & SCENARIO ANALYSIS", "4.6 Multi-Methodology Reconciliation & Valuation Football Field", [
            ("chart_32_valuation_football_field.png",
             "Figure 21 — Valuation Football Field: Multi-Methodology Reconciliation vs. Current Price ($322.96)",
             "JPM Financial Model Valuation Summary tab (50% DDM / 25% P/TBV / 25% Fwd P/E).", 5.85),
        ]),
        ("7. KEY CATALYSTS & RISKS TO TARGET PRICE", "4.7 Dated Catalysts & Rating Upgrade/Downgrade Triggers", []),
    ]

    for key, heading_lbl, charts_after in t3_order:
        add_heading_bar(doc, heading_lbl, level=2)
        if key in t3_sec:
            render_md_lines(doc, t3_sec[key], sub_level=3)
        for cf_name, cap, src, w_in in charts_after:
            add_chart(doc, cf_name, cap, src, width_in=w_in)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED AUDITED FINANCIAL MODEL SCHEDULES
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A — EXTENDED GAAP FINANCIAL MODEL SCHEDULES", level=1)

    add_heading_bar(doc, "A.1 Consolidated Balance Sheet & Regulatory Capital Schedule (FY2023A–FY2031E)", level=2)
    bs_hdr = ["GAAP Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Deposits with Banks"] + [fmt_m(ws_bs.cell(8, c).value) for c in is_cols],
        ["Resale Agreements & Sec. Borrowed"] + [fmt_m(ws_bs.cell(9, c).value) for c in is_cols],
        ["Trading Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in is_cols],
        ["Investment Securities (AFS+HTM)"] + [fmt_m(ws_bs.cell(11, c).value) for c in is_cols],
        ["Loans, Net of Allowance"] + [fmt_m(ws_bs.cell(14, c).value) for c in is_cols],
        ["Goodwill, MSRs & Other Intang."] + [fmt_m(ws_bs.cell(17, c).value) for c in is_cols],
        ["All Other Assets"] + [fmt_m((ws_bs.cell(15, c).value or 0)+(ws_bs.cell(16, c).value or 0)+(ws_bs.cell(18, c).value or 0)) for c in is_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(19, c).value) for c in is_cols],
        ["Total Deposits"] + [fmt_m(ws_bs.cell(22, c).value) for c in is_cols],
        ["Repo, ST Borrowings & VIEs"] + [fmt_m((ws_bs.cell(23, c).value or 0)+(ws_bs.cell(24, c).value or 0)) for c in is_cols],
        ["Long-Term Debt (TLAC)"] + [fmt_m(ws_bs.cell(27, c).value) for c in is_cols],
        ["Trading & Other Liabilities"] + [fmt_m((ws_bs.cell(25, c).value or 0)+(ws_bs.cell(26, c).value or 0)) for c in is_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(28, c).value) for c in is_cols],
        ["Preferred Stock (AT1)"] + [fmt_m(ws_bs.cell(31, c).value) for c in is_cols],
        ["Common Stockholders' Equity"] + [fmt_m(ws_bs.cell(36, c).value) for c in is_cols],
        ["TOTAL STOCKHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(38, c).value) for c in is_cols],
        ["Balance Check (Assets - L&E)"] + [f"${ws_bs.cell(40, c).value:.2f}" for c in is_cols],
        ["Tangible Common Equity (TCE)"] + [fmt_m(ws_bs.cell(44, c).value) for c in is_cols],
        ["Standardized CET1 Capital"] + [fmt_m(ws_bs.cell(47, c).value) for c in is_cols],
        ["Standardized RWA"] + [fmt_m(ws_bs.cell(48, c).value) for c in is_cols],
        ["Standardized CET1 Ratio (%)"] + [fmt_pct(ws_bs.cell(49, c).value) for c in is_cols],
        ["TBVPS ($) / ROTCE (%)"] + [f"${ws_bs.cell(46, c).value:.2f} / {ws_bs.cell(52, c).value*100:.1f}%" for c in is_cols],
    ]
    add_table(doc, bs_hdr, bs_rows, highlight_rows={7, 12, 15, 16, 20}, font_size=6.6,
              source_note="JPM_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); Assets - (Liab + Equity) = $0.00 every period.")

    add_heading_bar(doc, "A.2 Consolidated Cash Flow & Capital Return Summary (FY2023A–FY2031E)", level=2)
    cf_hdr = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(12, c).value) for c in is_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(19, c).value) for c in is_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(34, c).value) for c in is_cols],
        ["  Common Dividends Paid"] + [fmt_m(ws_cf.cell(26, c).value) for c in is_cols],
        ["  Common Share Repurchases"] + [fmt_m(ws_cf.cell(33, c).value) for c in is_cols],
        ["Ending Cash & Bank Deposits"] + [fmt_m(ws_cf.cell(40, c).value) for c in is_cols],
        ["Cash Tie-Out Check (CF - BS)"] + [f"${ws_cf.cell(41, c).value:.2f}" for c in is_cols],
    ]
    add_table(doc, cf_hdr, cf_rows, highlight_rows={5, 6}, font_size=6.8,
              source_note="JPM_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); Ending Cash ties 100% to Balance Sheet Row 8.")

    add_heading_bar(doc, "A.3 Residual Income (Excess-Return on Tangible Equity) Cross-Check", level=2)
    ri_hdr = ["Residual Income Schedule ($M)", "FY26E Anchor", "FY27E (t=1)", "FY28E (t=2)", "FY29E (t=3)", "FY30E (t=4)", "FY31E (t=5)", "Total / PV"]
    ri_rows = [
        ["Beginning Tangible Common Equity"] + [fmt_m(ws_d.cell(58, c).value) for c in range(2, 9)],
        ["NI Applicable to Common"] + [fmt_m(ws_d.cell(30, c).value) for c in range(2, 8)] + ["—"],
        ["Less: Equity Capital Charge (Ke = 9.53%)"] + [fmt_m(ws_d.cell(60, c).value) for c in range(2, 9)],
        ["Annual Residual Income (Excess Return)"] + [fmt_m(ws_d.cell(61, c).value) for c in range(2, 9)],
        ["PV of Explicit Residual Income (EOY)"] + [fmt_m(ws_d.cell(62, c).value) for c in range(2, 9)],
        ["PV of Continuing Terminal RI (EOY t=5)", "—", "—", "—", "—", "—", "—", fmt_m(ws_d["H63"].value)],
        ["Residual Income Implied Equity Value", "—", "—", "—", "—", "—", "—", fmt_m(ws_d["H64"].value)],
        ["Residual Income Implied Share Price", "—", "—", "—", "—", "—", "—", f"${ws_d['H65'].value:.2f}"],
    ]
    add_table(doc, ri_hdr, ri_rows, highlight_rows={3, 6, 7}, font_size=7.4,
              source_note="JPM_Financial_Model_2026-11-30.xlsx (DCF tab, rows 58–65); converges within 1.4% of $332.12 Excess-Capital DDM.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B — DATA SOURCES & REFERENCES", level=1)
    sources = [
        ("JPMorgan Chase & Co. FY2025 Form 10-K (filed 2026-02-13)", "https://www.sec.gov/Archives/edgar/data/19617/000162828026008131/jpm-20251231.htm"),
        ("JPMorgan Chase & Co. Q3 2026 Form 10-Q (filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/19617/000162828026069523/jpm-20260930.htm"),
        ("JPMorgan Chase & Co. Q3 2026 Earnings Release & Financial Supplement Form 8-K (filed 2026-10-13)", "https://www.sec.gov/Archives/edgar/data/19617/000162828026065582/a3q26erfex992supplement.htm"),
        ("JPMorgan Chase & Co. 2026 Definitive Proxy Statement Form DEF 14A (filed 2026-04-06)", "https://www.sec.gov/Archives/edgar/data/19617/000001961726000096/jpm-20260402.htm"),
        ("JPMorgan Chase & Co. Form 8-K Item 5.02 — Co-Presidents Petno & Rohrbaugh, Lake Retirement & Retention RSUs (filed 2026-06-25)", "https://www.sec.gov/Archives/edgar/data/19617/000001961726000241/jpm-20260624.htm"),
        ("JPMorgan Chase & Co. Form 8-K Item 5.02 — Incoming CFO Bregje de Best Succeeding Jeremy Barnum (filed 2026-11-17)", "https://www.sec.gov/Archives/edgar/data/19617/000001961726000407/jpm-20261117.htm"),
        ("JPMorgan Chase & Co. 2026 Annual DFAST Stress Test Disclosure Form 8-K (filed 2026-06-24)", "https://www.sec.gov/Archives/edgar/data/19617/000162828026045169/a2026_resultsandmethodol.htm"),
        ("JPMorgan Chase & Co. 2026 Company Update Speaker Biographies Form 8-K (filed 2026-02-23)", "https://www.sec.gov/Archives/edgar/data/19617/000162828026010693/speakerbiographies.htm"),
        ("JPMorgan Chase & Co. Q4 2023 Earnings Financial Supplement Form 8-K (filed 2024-01-12)", "https://www.sec.gov/Archives/edgar/data/19617/000001961724000049/a4q23erfex992supplement.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — CIK 0000019617 & 8 Peer U.S. Banks (pulled 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000019617.json"),
        ("Yahoo Finance Market Data — JPM, ^GSPC, XLF, ^TNX & 8 U.S. Bank Peers (as of 2026-11-27)", "https://finance.yahoo.com/quote/JPM/"),
        ("Board of Governors of the Federal Reserve System — 2026 Stress Test Scenarios & Basel III Framework", "https://www.federalreserve.gov/publications/2026-stress-test-scenarios.htm"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.20)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.bold = True; r_num.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        ("DRAFT STATUS — INTERNAL REVIEW ONLY: ",
         "This document is staged strictly as a DRAFT FOR INTERNAL ANALYST REVIEW ONLY. It has not been approved by supervisory research review or compliance and must not be distributed externally, published, or relied upon as a final research publication."),
        ("NOT INVESTMENT ADVICE OR SOLICITATION: ",
         "Nothing contained in this draft report constitutes personalized investment advice, a recommendation to buy, hold, or sell any security, or an offer or solicitation to enter into any financial transaction. Investors should conduct independent due diligence and consult licensed financial advisors before making investment decisions."),
        ("METHODOLOGY, ASSUMPTIONS & DATA INTEGRITY: ",
         "All historical financial figures are sourced directly from JPMorgan Chase & Co.'s primary SEC filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and Forms 8-K) and verified via automated SEC EDGAR XBRL reconciliation. All forward projections (FY2026E–FY2031E), scenario probabilities, Cost of Equity inputs, and valuation multiples represent explicit analytical estimates tagged [ASSUMPTION] and are subject to substantial macroeconomic, credit, interest-rate, and regulatory uncertainty. GAAP Reported and Non-GAAP Managed (FTE) figures are separated and explicitly reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP Net Income and distributable equity cash flows."),
        ("STANDARDIZED RATING DEFINITIONS: ",
         "BUY = Expected 12-month price appreciation >= +15.0%; HOLD = Expected 12-month price change between -10.0% and +15.0%; SELL = Expected 12-month price decline <= -10.0%. Current initiation rating on NYSE: JPM is HOLD (+2.5% implied price upside; +4.6% expected 12M total return)."),
    ]
    for pref, body in disclosures:
        add_styled_paragraph(doc, body, size=8.5, space_after=4.0, bold_prefix=pref)

    # Mandatory Review Sign-Off Box
    sign_rows = [
        ["Primary Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING REVIEW"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", "Date: 2026-11-30"],
        ["Linked Audited Model", "research/companies/JPM/models/JPM_Financial_Model_2026-11-30.xlsx", "1,409 Formulas | 0 Errors"],
    ]
    add_table(doc, ["Governance Checkpoint", "Attribution / Path", "Verification Status"],
              sign_rows, font_size=8.2, col_widths=[2.0, 3.5, 1.7])

    doc.save(OUT_DOCX)
    print(f"Saved JPM Initiation Report DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
    return OUT_DOCX


if __name__ == "__main__":
    main()
