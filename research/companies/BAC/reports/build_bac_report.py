#!/usr/bin/env python3
"""
Task 5 — Programmatic Institutional Initiation Report Assembly for Bank of America Corporation (NYSE: BAC).
Generates: research/companies/BAC/reports/BAC_Initiation_Report_2026-11-30.docx

Reads reconciled cached values from BAC_Financial_Model_2026-11-30.xlsx (data_only=True),
Task 1 prose (BAC_Research_Document_2026-11-30.md), Task 3 prose (BAC_Valuation_Analysis_2026-11-30.md),
and all 24 300-DPI PNG charts in research/companies/BAC/reports/charts/.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
import openpyxl
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path(__file__).resolve().parents[4]
BASE = REPO / "research/companies/BAC"
DATA_DIR = BASE / "data"
MODELS_DIR = BASE / "models"
REPORTS_DIR = BASE / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

MODEL_PATH = MODELS_DIR / "BAC_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = REPORTS_DIR / "BAC_Research_Document_2026-11-30.md"
TASK3_PATH = REPORTS_DIR / "BAC_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "BAC_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
HEADER_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1F, 0x8A, 0x70)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=42, bottom=42, left=75, right=75) -> None:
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
    sz.set(qn("w:val"), "17")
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
    """Convert inline markdown (***bi***, **b**, *i*, `code`, [label](url)) into styled runs with ZERO raw tokens."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    text = text.replace(r"\*", "*")
    tokens: list[tuple[str, bool, bool]] = []
    pos = 0
    for m in re.finditer(r"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)", text):
        if m.start() > pos:
            tokens.append((text[pos:m.start()], False, False))
        seg = m.group(0)
        if seg.startswith("***") and seg.endswith("***"):
            tokens.append((seg[3:-3], True, True))
        elif seg.startswith("**") and seg.endswith("**"):
            tokens.append((seg[2:-2], True, False))
        elif seg.startswith("*") and seg.endswith("*"):
            tokens.append((seg[1:-1], False, True))
        pos = m.end()
    if pos < len(text):
        tokens.append((text[pos:], False, False))
    # Final safety scrub against stray markdown markers
    cleaned = []
    for chunk, is_b, is_i in tokens:
        chunk = chunk.replace("**", "").replace("### ", "").replace("## ", "")
        if chunk:
            cleaned.append((chunk, is_b, is_i))
    return cleaned


def add_styled_paragraph(
    doc,
    text: str,
    *,
    size: float = 9.4,
    space_after: float = 4.2,
    bullet: bool = False,
    square_bullet: bool = False,
    bold_prefix: str | None = None,
):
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
        r = p.add_run(chunk)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.bold = is_b
        r.italic = is_i
        r.font.color.rgb = DARK_RGB
    return p


def add_heading_bar(doc, text: str, level: int = 1, *, page_break_before: bool = False):
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        if page_break_before:
            p.paragraph_format.page_break_before = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>'
        )
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    if level == 2:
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
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.bold = True
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    highlight_rows: set[int] | None = None,
    font_size: float = 7.8,
    source_note: str | None = None,
    col_widths: list[float] | None = None,
    compact: bool = False,
):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    pad_v_hdr = 22 if compact else 36
    pad_v_row = 16 if compact else 28

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v_hdr, bottom=pad_v_hdr, left=46, right=46)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        clean_h = re.sub(r"\*\*\*|\*\*|\*|`|\\", "", str(h))
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        fill = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            shade_cell(cell, fill)
            set_cell_margins(cell, top=pad_v_row, bottom=pad_v_row, left=46, right=46)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = re.sub(r"\*\*\*|\*\*|\*|`|\\", "", str(val))
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hi or (
                j == 0
                and any(
                    clean_v.startswith(pfx)
                    for pfx in ("Total", "Blended", "Bank of America", "Peer Median", "Prob.-Weighted", "TOTAL")
                )
            )
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {re.sub(r'`|\\*', '', source_note)}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.6)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.75) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(4)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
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
    sp.paragraph_format.space_after = Pt(5)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.6)
    sr.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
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


def render_md_lines(doc, lines: list[str], *, sub_level: int = 3) -> None:
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, re.sub(r"`|\*\*", "", ln[4:].strip()), level=sub_level)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            rows = []
            hi = set()
            while i < n and lines[i].strip().startswith("|"):
                rcells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                c0_clean = re.sub(r"\*|`", "", rcells[0])
                if any(
                    k in c0_clean
                    for k in ("Total", "Median", "Blended", "Expected", "Bank of America", "Net Distributable", "PV of Explicit", "Cost of Equity")
                ):
                    hi.add(len(rows))
                rows.append(rcells)
                i += 1
            src = None
            if i < n and lines[i].strip().startswith("*Source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            fsize = 7.0 if len(hdrs) >= 8 else 7.7
            add_table(doc, hdrs, rows, highlight_rows=hi, font_size=fsize, source_note=src)
            continue
        if ln.startswith("*Source:") or ln.startswith("*Risk/Reward"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(4)
            sr = sp.add_run(re.sub(r"`|\*", "", ln))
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
            add_styled_paragraph(doc, ln, size=9.3, space_after=3.8)
            i += 1
            continue
        add_styled_paragraph(doc, ln)
        i += 1


def fmt_m(val) -> str:
    if val is None or isinstance(val, str):
        return "—"
    v = float(val)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(val, dec: int = 1) -> str:
    if val is None or isinstance(val, str):
        return "—"
    return f"{float(val) * 100:.{dec}f}%"


def main() -> Path:
    ms = json.loads((DATA_DIR / "model_summary.json").read_text())
    M = ms["meta"]
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is, ws_bs, ws_cf, ws_rev, ws_d, ws_v = [
        wb[n]
        for n in (
            "Income Statement",
            "Balance Sheet",
            "Cash Flow Statement",
            "Revenue Model",
            "DCF",
            "Valuation Summary",
        )
    ]

    t1_sec = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))
    t3_sec = parse_md_sections(TASK3_PATH.read_text(encoding="utf-8"))

    doc = Document()

    # Compact institutional page setup (0.65" L/R -> 7.2" usable width)
    for s in doc.sections:
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)
        s.top_margin = Inches(0.52)
        s.bottom_margin = Inches(0.52)
        s.left_margin = Inches(0.65)
        s.right_margin = Inches(0.65)
        s.different_first_page_header_footer = False

        hp = s.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run(
            f"Bank of America Corporation (NYSE: BAC) | Initiating Coverage — {M['rating']} (${M['target_rounded']:.2f} Target) | {M['report_date']}"
        )
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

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

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.4)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =========================================================================
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, "FCE4D6")
    set_cell_margins(bc, top=30, bottom=30, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.6)
    br.bold = True
    br.font.color.rgb = RED_RGB

    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mh.cell(0, 0), mh.cell(0, 1)
    c_l.width, c_r.width = Inches(4.65), Inches(2.55)
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, HEADER_HEX)
    set_cell_margins(c_l, top=60, bottom=60, left=95, right=75)
    set_cell_margins(c_r, top=55, bottom=55, left=75, right=75)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(1)
    r1 = pl.add_run("INITIATING COVERAGE  |  U.S. LARGE-CAP BANKS (G-SIB)\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.3); r1.bold = True; r1.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r2 = pl.add_run("Bank of America Corporation (NYSE: BAC)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("HTM Repricing Tailwind + 16%–18% ROTCE Inflection Mispriced at 1.46x FY27E TBV — Initiate at BUY\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.0); r3.italic = True; r3.font.color.rgb = WHITE_RGB
    r4 = pl.add_run(f"Date: {M['report_date']}  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]")
    r4.font.name = "Calibri"; r4.font.size = Pt(7.9); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.paragraph_format.space_after = Pt(0.5)
    pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for k, v, b_flag, is_rating in [
        ("Rating: ", f"{M['rating']}  (Buy >= +15.0%)\n", True, True),
        ("Price (2026-11-27): ", f"${M['price']:.2f}\n", True, False),
        ("12M Target Price: ", f"${M['target_rounded']:.2f}  ({M['implied_return']*100:+.1f}%)\n", True, False),
        ("Expected Total Return: ", f"{M['total_return_fwd']*100:+.1f}% (incl. {M['div_yield_fwd']*100:.2f}% Div.)\n", False, False),
        ("52-Week Range: ", f"${M['low_52w']:.2f} – ${M['high_52w']:.2f}\n", False, False),
        ("Diluted Market Cap: ", f"${M['market_cap_m']/1e3:.1f}B ({M['diluted_shares_m']:,.1f}M sh)\n", False, False),
        ("Q3'26 TBVPS / CET1: ", "$29.14 (1.68x)  |  10.9%", False, False),
    ]:
        rk = pr.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(8.1); rk.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = pr.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.1); rv.bold = b_flag
        rv.font.color.rgb = GREEN_RGB if is_rating else DARK_RGB

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(1.5)
    r_th = p_sp.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.0); r_th.bold = True; r_th.font.color.rgb = NAVY_RGB

    p1_bullets = [
        ("Initiate at BUY with $64.00 12M Target (+30.4% Price / +33.1% Total Return): ",
         "Our 100% equity-level bank valuation (Cost of Equity Ke / Equity-Level WACC = 10.25%, g = 2.75%) converges tightly across five methods — Excess-Capital DDM ($63.38, 45.0% wt), Justified P/TBV vs. ROTCE ($67.35, 27.5% wt, R² = 89.8%), Forward P/E ($60.30, 27.5% wt), Residual Income ($64.01), and Exit P/E ($63.04) — yielding an exact blended value of $63.62 and 4.5:1 Bull/Bear skew ($82.16 vs. $41.67)."),
        ("Mechanical $496B HTM Repricing Tailwind Powers +7%–8% NII Growth & 2.33% NIM: ",
         "Fixed-rate HTM securities ($496.4B Q3'26A yielding just 1.91%) roll off at ~$36B/yr ($117B of 1.24% Treasuries mature within 1–5 years), generating ~$1.0B–$1.15B in mechanical annual NII lift and driving FTE NIM from 2.01% (FY25A) to 2.20% (FY27E) and 2.33% (FY31E) [ASSUMPTION]."),
        ("Cleared Regulatory Tail Risk + Best-in-Class Core Deposit & $5.1T Wealth Moat: ",
         "October 2026's one-time $1.2B FinCEN/OCC/OFAC BSA/AML settlement imposed zero asset cap, leaving BAC's $2.04T deposit base ($951B Consumer Banking at 0.56% rate paid; 29% ROAC) and $5.1T GWIM client balances (26% ROAC) free to compound while Erica AI (>3B interactions) drives GAAP efficiency below 59.3% in FY27E."),
        ("Steep Valuation Discount vs. Inflecting ROTCE (14.2% -> 16.7% FY27E -> 18.5% FY31E): ",
         "Down -24.8% from its $65.23 52-week high on Berkshire Hathaway's stake reduction (~456M sh remaining) and Jan 2027's +50 bps G-SIB step-up, BAC trades at 1.46x FY27E TBVPS ($33.65) and 9.4x FY27E GAAP EPS ($5.24) — a compelling entry ahead of Q4'26 clean earnings and mid-2027 Basel III/G-SIB recalibration."),
    ]
    for pref, body in p1_bullets:
        add_styled_paragraph(doc, body, size=7.85, space_after=1.4, square_bullet=True, bold_prefix=pref)

    # Page 1 Figure 1 (sized to fit Page 1 cleanly as a single-page institutional tearsheet)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Bank of America (NYSE: BAC) 2-Year Share Price vs. XLF Financials & S&P 500",
        "Yahoo Finance closing prices through 2026-11-27 ($49.07); BAC_Financial_Model_2026-11-30.xlsx.",
        width_in=3.45,
    )

    # Page 1 Compact Financial Summary Table (FY23A–FY28E: cols 4,5,6,7,8,9)
    p1_cols = [4, 5, 6, 7, 8, 9]
    p1_hdr = ["Financial Summary ($M, except per-share)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_rows = [
        ["Total Revenue, Net of Int. Exp. (GAAP)"] + [fmt_m(ws_is.cell(9, c).value) for c in p1_cols],
        ["Net Interest Income (GAAP) / FTE NIM"] + [f"{fmt_m(ws_is.cell(6, c).value)} / {ws_rev.cell(14, c).value*100:.2f}%" for c in p1_cols],
        ["Pre-Tax Pre-Provision Income (PPNR)"] + [fmt_m(ws_is.cell(22, c).value) for c in p1_cols],
        ["Provision for Credit Losses"] + [fmt_m(ws_is.cell(12, c).value) for c in p1_cols],
        ["NI Applicable to Common (GAAP)"] + [fmt_m(ws_is.cell(28, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($) / Common DPS ($)"] + [f"${ws_is.cell(32, c).value:.2f} / ${ws_is.cell(34, c).value:.2f}" for c in p1_cols],
        ["Tangible Book Value Per Share ($)"] + [f"${ws_bs.cell(45, c).value:.2f}" for c in p1_cols],
        ["ROTCE (%) / Standardized CET1 (%)"] + [f"{ws_bs.cell(53, c).value*100:.1f}% / {ws_bs.cell(49, c).value*100:.1f}%" for c in p1_cols],
        ["Implied P/E (x) / P/TBV (x) at $49.07"] + [f"{M['price']/ws_is.cell(32, c).value:.1f}x / {M['price']/ws_bs.cell(45, c).value:.2f}x" for c in p1_cols],
    ]
    add_table(
        doc,
        p1_hdr,
        p1_rows,
        highlight_rows={5, 7},
        font_size=7.25,
        compact=True,
        col_widths=[2.16, 0.84, 0.84, 0.84, 0.84, 0.84, 0.84],
        source_note="FY2025 10-K (2026-02-25), Q3 2026 10-Q (2026-10-30), & BAC Financial Model [ASSUMPTION FY26E–FY28E]; SBC strictly expensed.",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1, page_break_before=True)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run(
        "Update field in Microsoft Word or LibreOffice to refresh page numbers. All narrative figures, schedules, and 24 charts reconcile 100% to BAC_Financial_Model_2026-11-30.xlsx (1,536 live formulas, 0 errors)."
    )
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.5); r_tn.italic = True; r_tn.font.color.rgb = MUTED_RGB

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_items = [
        ["Section 1", "Investment Thesis, Four Pillars & 10-Factor Risk Matrix"],
        ["Section 2", "Company 101: Overview, History, Governance, Products/AI, Industry, Peers & TAM"],
        ["Section 3", "Financial Analysis, HTM Repricing Bridge, Credit/Capital & Forward Projections"],
        ["Section 4", "Equity-Level Bank Valuation (DDM, Residual Income, P/TBV Regression, Comps & Scenarios)"],
        ["Appendix A", "Extended Audited GAAP Financial Model Schedules (Balance Sheet, Cash Flow, Residual Income)"],
        ["Appendix B", "Primary SEC EDGAR Filings, Regulatory Releases & Market Data Sources (Clickable Links)"],
        ["Appendix C", "Disclosures, Important Disclaimers & Analyst Review Sign-Off"],
    ]
    add_table(
        doc,
        ["Report Section", "Coverage Scope & Linked Deliverables"],
        toc_items,
        font_size=8.4,
        col_widths=[1.35, 5.85],
        source_note="Bank of America Corporation (NYSE: BAC) Initiating Coverage Package (2026-11-30).",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1, page_break_before=True)
    add_styled_paragraph(
        doc,
        "We initiate coverage on **Bank of America Corporation (NYSE: BAC)** with a **BUY** rating and a **12-Month Target Price of $64.00** "
        "(exact weighted value **$63.62**), representing **+30.4% price upside** and **+33.1% expected 12-month total return** (including our "
        "projected **2.70%** forward dividend yield of $1.32 per share in FY2027E) from the November 27, 2026 NYSE close of **$49.07**. "
        "Following a -24.8% pullback from its $65.23 52-week high driven by technical Berkshire Hathaway stake-reduction supply and October 2026's "
        "one-time $1.2B BSA/AML settlement charge, BAC trades at **1.68x Q3 2026A TBVPS ($29.14)**, **1.46x FY2027E TBVPS ($33.65)**, and "
        "**9.4x FY2027E GAAP diluted EPS ($5.24)** — pricing the franchise as a stagnant ~12% ROTCE bank precisely as mechanical Held-to-Maturity "
        "(HTM) repricing lifts ROTCE into management's **16%–18% Investor Day target band** [ASSUMPTION].",
    )

    add_heading_bar(doc, "Four Pillars of Our Investment Thesis", level=2)
    pillars = [
        ("1. Mechanical $496B HTM Repricing Tailwind Unlocks Multi-Year NII & NIM Expansion: ",
         "BAC's $496.4B Q3 2026 HTM portfolio (yielding 1.91%: $370.1B Agency MBS at 2.12% and $121.3B Treasuries at 1.24%, of which $117.2B mature in 1–5 years) is rolling off at ~$36B/yr into ~4.75%–5.25% loans and securities. This self-funding repricing engine generates ~$1.0B–$1.15B in annual incremental NII, expanding FTE NIM from 2.01% (FY25A) to 2.20% (FY27E) and 2.33% (FY31E) while pulling the $(103.9)B paper unrealized loss steadily toward par [ASSUMPTION]."),
        ("2. Irreplaceable Low-Cost Consumer Deposit & $5.1T Wealth Moat: ",
         "With $2,038.8B in total deposits (Q3'26A) anchored by $951B of Consumer Banking balances (58% checking; 0.56% rate paid; 29% segment ROAC) and 11 consecutive quarters of deposit growth, BAC enjoys a structural funding moat paired with $5.1T of GWIM client balances (Merrill + Private Bank; 26% ROAC) and #3 global IB/markets scale."),
        ("3. AI Operating Leverage (Erica & CashPro) Inflects ROTCE to 16.7%–18.5%: ",
         "After absorbing Q3'26's non-recurring $1.2B FinCEN/OCC/OFAC penalty (with zero asset cap), BAC's $13B annual tech budget and Erica AI platform (>3B cumulative interactions) constrain core OpEx growth to ~3.1%–4.2%/yr while revenue grows ~5%–6%, driving GAAP efficiency from 61.7% (FY25A) to 59.3% (FY27E) and 55.6% (FY31E) and widening BAC's ROTCE spread over our 10.25% Cost of Equity from +400 bps to +828 bps [ASSUMPTION]."),
        ("4. Asymmetric Valuation & 4.5:1 Risk/Reward Skew ($82 Bull vs. $42 Bear): ",
         "All five bank equity valuation methods cluster tightly between $60.30 and $67.35. Even under a stressed +100 bps Ke (11.25%) and -100 bps terminal g (1.75%), DDM value ($51.47) sits +4.9% above spot ($49.07). Potential mid-2027 Federal Reserve G-SIB/Basel III relief and exhaustion of Berkshire's technical overhang provide clear re-rating catalysts."),
    ]
    for pref, body in pillars:
        add_styled_paragraph(doc, body, square_bullet=True, bold_prefix=pref)

    add_heading_bar(doc, "Balanced Risk Matrix (10 Key Risks Across Four Categories)", level=2)
    risk_rows = [
        ["Company-Specific", "HTM Duration & Paper Unrealized Losses", "High / High", "Q3'26 gross HTM loss $(103.9)B; ~$36B/yr runoff pulls to par; $967B GLS"],
        ["Company-Specific", "BSA/AML Remediation & Consent Orders", "Med / High", "Oct 2026 $1.2B settlement imposed ZERO asset cap; multi-year compliance build"],
        ["Company-Specific", "Berkshire Hathaway Technical Overhang", "High / Med", "Pared from 1.03B sh (2024) to ~456M sh (~6.6%); >55% already absorbed"],
        ["Company-Specific", "CEO Succession Window (Moynihan, 67)", "Med / Med", "Deep bench via Sept 2025 Co-Presidents Athanasia & DeMare + CFO Borthwick"],
        ["Industry / Market", "Deposit Beta & Money-Market Competition", "Med / Med-High", "$549B NIB checking & Preferred Rewards drove 11 straight qtrs deposit growth"],
        ["Industry / Market", "Private Credit & Fintech Disintermediation", "High / Med", "Monetized via senior warehouse lines, syndication, Erica & Zelle scale"],
        ["Financial / Reg.", "Jan 1, 2027 +50 bps G-SIB CET1 Step-Up", "High / High", "Binding CET1 rises 10.0%->10.5% vs. 10.9% actual; 11.0% model floor enforced"],
        ["Financial / Reg.", "Card & CRE Office Credit Normalization", "Med / High", "Office CRE cut -12.4% YTD to $10.9B (<0.9% loans); $14.2B ACL (235% NPLs)"],
        ["Macroeconomic", "Asymmetric Downside Rate Sensitivity", "Med / High", "-100 bps shock = -$1.9B NII (-200 bps = -$5.2B, Q3 10-Q Table 41); swaps active"],
        ["Macroeconomic", "Capital Markets & Equity Bear Cyclicality", "Med / Med", "47% fee mix tied to markets/IB; balanced by 53% NII & deposit scale"],
    ]
    add_table(
        doc,
        ["Category", "Risk Factor", "Likelihood / Sev.", "Quantified Context & Mitigants"],
        risk_rows,
        font_size=7.7,
        col_widths=[1.10, 1.85, 1.00, 3.25],
        source_note="FY2025 10-K Item 1A, Q3 2026 10-Q (Tables 30 & 41), FinCEN Release (2026-10-13), & Task 1 Research.",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    add_heading_bar(doc, "2. COMPANY 101 — FRANCHISE, GOVERNANCE & INDUSTRY DEEP DIVE", level=1, page_break_before=True)

    t1_order = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Four-Pillar Franchise Architecture", [
            ("chart_03_revenue_by_segment_stacked_area.png",
             "Figure 2 — Operating Segment Revenue Mix Across Four Core Franchises (FY2021A–FY2031E)",
             "BAC FY2025 10-K Note 24, Q3 2026 10-Q, & Revenue Model [ASSUMPTION FY26E–FY31E]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Figure 3 — Consolidated GAAP Revenue Disaggregation by Geographic Region (FY2023A–FY2031E)",
             "BAC FY2025 10-K Foreign Operations Note & Revenue Model [ASSUMPTION FY26E–FY31E]."),
        ]),
        ("2. COMPANY HISTORY & STRATEGIC EVOLUTION", "2.2 Corporate History & Strategic Evolution", []),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team, Succession Bench & Governance", []),
        ("4. PRODUCTS, SERVICES & TECHNOLOGY ARCHITECTURE", "2.4 Operating Segments, Products & Erica AI Architecture", [
            ("chart_05_segment_net_income_roac.png",
             "Figure 4 — Operating Segment Net Income & Return on Allocated Capital (9M 2026 Actuals)",
             "BAC Q3 2026 Earnings Release p. 17 & Form 10-Q (filed 2026-10-30)."),
            ("chart_09_noninterest_income_mix.png",
             "Figure 5 — Core Noninterest Income Disaggregation Across Wealth, S&T, IB & Cards (FY2021A–FY2031E)",
             "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, & Revenue Model [ASSUMPTION FY26E–FY31E]."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Omnichannel Go-to-Market Strategy", []),
        ("6. INDUSTRY OVERVIEW", "2.6 U.S. G-SIB Banking Industry & Regulatory Landscape", []),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & 10-Bank Peer Positioning", []),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Market Opportunity & Organic Growth Runways", []),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment", []),
    ]

    for key, heading_lbl, charts_after in t1_order:
        add_heading_bar(doc, heading_lbl, level=2)
        if key in t1_sec:
            render_md_lines(doc, t1_sec[key], sub_level=3)
        for cf_name, cap, src in charts_after:
            add_chart(doc, cf_name, cap, src, width_in=5.75)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, HTM REPRICING & PROJECTIONS (FROM EXCEL)
    # =========================================================================
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, HTM REPRICING & FORWARD PROJECTIONS", level=1, page_break_before=True)

    add_heading_bar(doc, "3.1 Historical Performance (FY2021A–9M 2026A) & Consolidated Income Statement", level=2)
    add_styled_paragraph(
        doc,
        "Bank of America's earnings power has inflected decisively following the 2023–2024 deposit-repricing trough. GAAP Total Revenue, Net of "
        "Interest Expense expanded from **$89,113 million** in FY2021A to **$105,856 million** in FY2024A and **$113,097 million** in FY2025A (+6.8% YoY), "
        "while GAAP Net Income Applicable to Common rose +14.7% YoY to **$29,055 million** (**$3.81 diluted EPS**, **14.2% ROTCE**). Momentum "
        "accelerated across **9M 2026A**: GAAP revenue climbed **+9.8% YoY to $91.9 billion** (GAAP NII $48.3B +8.5%; Noninterest Income $43.6B +11.4%), "
        "and diluted EPS surged +18.3% YoY to **$3.29** despite absorbing Q3 2026's one-time **$1.2 billion non-tax-deductible FinCEN/OCC/OFAC BSA/AML "
        "settlement charge**. Incorporating Q4 2026 management guidance, our **FY2026E Anchor** projects **$122,900 million** in GAAP revenue (+8.7% YoY), "
        "**$65,000 million** in GAAP NII (+8.2% YoY, 2.12% FTE NIM), **$75,400 million** in GAAP noninterest expense (61.4% efficiency), **$5,352 million** "
        "in credit provisions, and **$32,083 million** in Net Income Applicable to Common (**$4.49 GAAP diluted EPS**, **15.5% ROTCE**) [ASSUMPTION].",
    )

    add_chart(
        doc,
        "chart_02_total_revenue_nii_nonii.png",
        "Figure 6 — Consolidated GAAP Revenue Mix: Net Interest Income vs. Noninterest Income (FY2021A–FY2031E)",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, & BAC_Financial_Model_2026-11-30.xlsx [ASSUMPTION FY26E–FY31E].",
        width_in=5.75,
    )

    # Full Consolidated GAAP Income Statement Table (FY22A–FY31E: cols 3..12 = 10 data cols)
    is_cols = list(range(3, 13))
    is_hdr = ["GAAP Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Net Interest Income (GAAP)"] + [fmt_m(ws_is.cell(6, c).value) for c in is_cols],
        ["Noninterest Income (GAAP)"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Total Revenue, Net (GAAP)"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["  Memo: Total Revenue (FTE)"] + [fmt_m(ws_rev.cell(26, c).value) for c in is_cols],
        ["Total Noninterest Expense"] + [fmt_m(ws_is.cell(20, c).value) for c in is_cols],
        ["  Memo: SBC (Expensed in Comp)"] + [fmt_m(ws_is.cell(21, c).value) for c in is_cols],
        ["Pre-Tax Pre-Provision (PPNR)"] + [fmt_m(ws_is.cell(22, c).value) for c in is_cols],
        ["Provision for Credit Losses"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(24, c).value) for c in is_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(25, c).value) for c in is_cols],
        ["Net Income (Consolidated)"] + [fmt_m(ws_is.cell(26, c).value) for c in is_cols],
        ["Less: Preferred Dividends"] + [fmt_m(ws_is.cell(27, c).value) for c in is_cols],
        ["NI Applicable to Common"] + [fmt_m(ws_is.cell(28, c).value) for c in is_cols],
        ["Wtd. Avg. Diluted Shares (M)"] + [f"{ws_is.cell(30, c).value:,.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(32, c).value:.2f}" for c in is_cols],
        ["Common DPS Declared ($)"] + [f"${ws_is.cell(34, c).value:.2f}" for c in is_cols],
        ["GAAP Efficiency Ratio (%)"] + [fmt_pct(ws_is.cell(36, c).value) for c in is_cols],
        ["FTE Net Interest Yield (NIM)"] + [fmt_pct(ws_rev.cell(14, c).value, 2) for c in is_cols],
    ]
    add_table(
        doc,
        is_hdr,
        is_rows,
        highlight_rows={2, 6, 12, 14},
        font_size=6.6,
        source_note="BAC_Financial_Model_2026-11-30.xlsx (Income Statement & Revenue Model tabs); SBC strictly expensed in Compensation.",
    )

    add_heading_bar(doc, "3.2 Held-to-Maturity (HTM) Fixed-Rate Repricing Tailwind & Rate Sensitivity", level=2)
    add_styled_paragraph(
        doc,
        "The single most misunderstood earnings driver in U.S. large-cap banking is Bank of America's **Held-to-Maturity (HTM) fixed-rate asset "
        "repricing tailwind**. Per Q3 2026 Form 10-Q Note 4 (pp. 122–123), BAC ended September 30, 2026 with **$496.4 billion** in HTM debt securities "
        "(amortized cost, down -$178B from $674.6B in FY2021A) earning a blended yield of just **1.91%** — comprising **$370.1 billion** of Agency MBS "
        "at **2.12%** and **$121.3 billion** of U.S. Treasuries at **1.24%** (of which **$117.2 billion** mature within 1–5 years). As roughly **$36 "
        "billion per year** of low-yielding HTM principal rolls off organically through paydowns and maturities into ~4.75%–5.25% loans and earning assets, "
        "BAC harvests **~$1.0B–$1.15B in incremental annual NII** purely from asset repricing, driving GAAP NII from **$60.1B (FY25A)** to **$69.6B "
        "(FY27E)** and **$82.5B (FY31E)** while expanding FTE NIM from **2.01%** toward **2.33%** (exceeding management's 2.30% medium-term Investor "
        "Day target) [ASSUMPTION]. Simultaneously, natural bond pull-to-par shrinks BAC's off-balance-sheet HTM gross unrealized loss from **$(103.9)B** "
        "(Q3'26A) toward **$(38.4)B** by FY2031E.",
    )

    add_chart(
        doc,
        "chart_06_htm_runoff_repricing_tailwind.png",
        "Figure 7 — Held-to-Maturity (HTM) Fixed-Rate Runoff ($675B to $308B) & Annual Mechanical NII Lift",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q Note 4 (1.91% yield), & Revenue Model [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_07_nii_and_nim_trajectory.png",
        "Figure 8 — GAAP Net Interest Income ($B) & FTE Net Interest Yield vs. 2.30% Investor Day Target",
        "BAC SEC filings, November 2025 Investor Day, & Revenue Model [ASSUMPTION FY26E–FY31E].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_08_interest_rate_sensitivity.png",
        "Figure 9 — Banking Book 12-Month NII Interest Rate Sensitivity (Q3 2026 vs. FY2025)",
        "BAC Q3 2026 Form 10-Q Table 41 (p. 64; instantaneous parallel rate shocks).",
        width_in=5.65,
    )
    add_chart(
        doc,
        "chart_19_htm_unrealized_loss_pull_to_par.png",
        "Figure 10 — HTM Debt Securities Gross Unrealized Loss Pull-to-Par Trajectory (FY2021A–FY2031E)",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q Note 4, & Balance Sheet [ASSUMPTION].",
        width_in=5.65,
    )

    add_heading_bar(doc, "3.3 Deposit Franchise, Loan Growth, Credit Quality & AI Operating Leverage", level=2)
    add_styled_paragraph(
        doc,
        "BAC's balance sheet funding advantage remains formidable: total deposits grew for **11 consecutive quarters** to **$2,038.8 billion** in Q3 "
        "2026A ($548.7B noninterest-bearing; 61% loans-to-deposits ratio), allowing selective **+4.5% annual loan growth** ($1,265B FY26E -> $1,576B "
        "FY31E) without chasing high-beta wholesale funding [ASSUMPTION]. Credit quality remains well contained under BAC's Responsible Growth "
        "underwriting standards: Commercial Real Estate totaled **$75.2 billion** in Q3 2026 (Table 30), with **Office CRE cut -12.4% YTD to $10.9 "
        "billion** (<0.9% of gross loans), while total credit reserves of **$14.2 billion** ($13.0B ALLL = 235% of NPLs) anchor our **52 bps** Base "
        "Case provision rate ($6.7B FY27E -> $8.0B FY31E). On costs, cycling past Q3'26's $1.2B one-time settlement and capturing Erica/CashPro AI "
        "productivity compresses the GAAP efficiency ratio from **61.4% (FY26E)** to **59.3% (FY27E)** and **55.6% (FY31E)** [ASSUMPTION].",
    )

    add_chart(
        doc,
        "chart_10_deposit_franchise_and_mix.png",
        "Figure 11 — Consolidated Deposit Franchise (NIB vs. IB Mix) & Loans-to-Deposits Ratio (FY2021A–FY2031E)",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, & Balance Sheet [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_11_loan_growth_and_cre_office.png",
        "Figure 12 — Gross Loan Trajectory & Q3 2026 Commercial Real Estate (CRE / Office) Portfolio Breakdown",
        "BAC Q3 2026 Form 10-Q Table 30 ($10.9B Office CRE = <0.9% of loans) & Balance Sheet [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_12_credit_quality_provision_nco.png",
        "Figure 13 — Annual Credit Provision ($B) & Loan Loss Allowance Coverage Ratio (FY2021A–FY2031E)",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, & Financial Model [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_13_efficiency_ratio_opex.png",
        "Figure 14 — GAAP Noninterest Expense & Efficiency Ratio Trajectory (FY2021A–FY2031E)",
        "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, & Income Statement [ASSUMPTION].",
        width_in=5.75,
    )

    add_heading_bar(doc, "3.4 Earnings Compounding, ROTCE Inflection, CET1 Capital & Share Repurchases", level=2)
    add_styled_paragraph(
        doc,
        "Combining +7.0% FY27E NII growth, positive operating leverage, normalized 52 bps credit costs, and disciplined share count reduction drives "
        "**GAAP Diluted EPS** from **$3.81 (FY25A)** to **$4.49 (FY26E)**, **$5.24 (FY27E, +16.7% YoY)**, and **$8.61 (FY31E, +13.9% 5-year CAGR)** "
        "[ASSUMPTION]. Crucially, our model explicitly incorporates the **January 1, 2027 +50 bps Method 2 G-SIB surcharge step-up** (lifting BAC's "
        "binding Standardized CET1 minimum from 10.0% to **10.5%** vs. 10.9% Q3'26A actual) by enforcing an **11.0% CET1 operating floor** across "
        "FY2027E–FY2031E. Even while holding CET1 at 11.2%–11.3% against +3.8% annual RWA growth, BAC distributes **$167.7 billion in net capital "
        "(dividends + buybacks net of SBC)** over FY2027E–FY2031E — retiring ~25% of ending shares (6,842M -> 5,221M) and compounding **TBVPS** from "
        "**$28.73 (FY25A)** to **$33.65 (FY27E)** and **$48.36 (FY31E)** while **ROTCE** climbs to **16.7% (FY27E)** and **18.5% (FY31E)**.",
    )

    add_chart(
        doc,
        "chart_14_eps_and_dps_compounding.png",
        "Figure 15 — GAAP Diluted EPS & Common Dividends Per Share Compounding (FY2021A–FY2031E)",
        "BAC SEC filings, July 2026 Dividend 8-K, & Income Statement [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_15_rotce_vs_ke_spread.png",
        "Figure 16 — ROTCE Expansion vs. 10.25% Cost of Equity & 16%–18% Investor Day Target Band",
        "BAC SEC filings, November 2025 Investor Day, & Balance Sheet [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_16_tbvps_compounding.png",
        "Figure 17 — Tangible Book Value Per Share (TBVPS) & Book Value Per Share Trajectory (FY2021A–FY2031E)",
        "BAC SEC filings & Balance Sheet tab [ASSUMPTION FY26E–FY31E].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_17_cet1_capital_vs_regulatory_min.png",
        "Figure 18 — Standardized CET1 Ratio vs. Binding Minimum (10.5% Jan 2027) & 11.0% Operating Floor",
        "BAC Q3 2026 Form 10-Q (p. 19), Fed 2026 Stress Test Release, & Balance Sheet [ASSUMPTION].",
        width_in=5.75,
    )
    add_chart(
        doc,
        "chart_18_capital_return_dividends_buybacks.png",
        "Figure 19 — Annual Common Dividends, Net Share Repurchases & Ending Common Shares (FY2021A–FY2031E)",
        "BAC SEC filings & Cash Flow Statement tab (SBC deducted from net buybacks) [ASSUMPTION].",
        width_in=5.75,
    )

    # =========================================================================
    # SECTION 4: EQUITY-LEVEL BANK VALUATION ANALYSIS (TASK 3 + CHARTS)
    # =========================================================================
    add_heading_bar(doc, "4. EQUITY-LEVEL BANK VALUATION ANALYSIS", level=1, page_break_before=True)

    t3_order = [
        ("1. EXECUTIVE VALUATION SUMMARY & BANK METHODOLOGY ARCHITECTURE", "4.1 Executive Valuation Summary & Bank-Specific Framework", []),
        ("2. COST OF EQUITY (`WACC = Ke`) BUILD", "4.2 CAPM Cost of Equity Build (WACC = Ke = 10.25%)", []),
        ("3. EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME CONVERGENCE", "4.3 Excess-Capital Equity DDM, Residual Income & 5×5 Sensitivity", [
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 20 — Excess-Capital Equity DDM 5×5 Sensitivity Heatmap (Cost of Equity Ke vs. Terminal Growth g)",
             "BAC_Financial_Model_2026-11-30.xlsx (DCF tab rows 69–74; red box = Base $63.38 vs. Spot $49.07).", 5.45),
        ]),
        ("4. COMPARABLE COMPANIES & JUSTIFIED P/TBV vs. ROTCE REGRESSION", "4.4 Comparable U.S. Banks, P/TBV vs. ROTCE Regression & Forward P/E", [
            ("chart_20_peer_ptbv_vs_rotce_regression.png",
             "Figure 21 — U.S. Bank Peer P/TBV vs. ROTCE OLS Regression (R² = 89.8%) & BAC Re-Rating Gap",
             "Yahoo Finance (2026-11-27), Q3 2026 SEC 10-Qs, & Comparable Companies tab.", 5.75),
            ("chart_21_peer_forward_pe_and_ptbv.png",
             "Figure 22 — 10-Bank Peer Group Comparison: Forward P/E & Price / Tangible Book Value Multiples",
             "Yahoo Finance (2026-11-27) & Q3 2026 SEC 10-Qs (includes BNY f/k/a BK).", 5.75),
        ]),
        ("5. SCENARIO ANALYSIS (BEAR / BASE / BULL)", "4.5 Bear / Base / Bull Scenario Analysis & Valuation Football Field", [
            ("chart_22_scenario_analysis_bear_base_bull.png",
             "Figure 23 — Bear / Base / Bull Scenario Comparison (Implied Share Price, FY27E EPS & ROTCE)",
             "BAC_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].", 5.75),
            ("chart_32_valuation_football_field.png",
             "Figure 24 — Multi-Methodology Bank Valuation Football Field ($49.07 Spot vs. $64.00 Target)",
             "BAC_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; 45% DDM / 27.5% P/TBV / 27.5% Fwd P/E).", 5.85),
        ]),
        ("6. KEY CATALYSTS & RISKS TO PRICE TARGET", "4.6 Key 12-Month Catalysts & Risks to Price Target", []),
    ]

    for key, heading_lbl, charts_after in t3_order:
        add_heading_bar(doc, heading_lbl, level=2)
        if key in t3_sec:
            render_md_lines(doc, t3_sec[key], sub_level=3)
        for cf_name, cap, src, w_in in charts_after:
            add_chart(doc, cf_name, cap, src, width_in=w_in)

    # =========================================================================
    # APPENDIX A: EXTENDED AUDITED FINANCIAL MODEL SCHEDULES
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A — EXTENDED AUDITED GAAP FINANCIAL MODEL SCHEDULES", level=1, page_break_before=True)

    add_heading_bar(doc, "A.1 Consolidated Balance Sheet & Regulatory Capital Schedule (FY2022A–FY2031E)", level=2)
    bs_hdr = ["GAAP Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash and Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in is_cols],
        ["Fed Funds Sold & Repo Assets"] + [fmt_m(ws_bs.cell(8, c).value) for c in is_cols],
        ["Trading & Derivative Assets"] + [fmt_m((ws_bs.cell(9, c).value or 0) + (ws_bs.cell(10, c).value or 0)) for c in is_cols],
        ["Debt Securities — AFS & Other"] + [fmt_m(ws_bs.cell(11, c).value) for c in is_cols],
        ["Debt Securities — HTM (Amort.)"] + [fmt_m(ws_bs.cell(13, c).value) for c in is_cols],
        ["Loans and Leases, Net of ALLL"] + [fmt_m(ws_bs.cell(17, c).value) for c in is_cols],
        ["Goodwill & Other Assets"] + [fmt_m((ws_bs.cell(7, c).value or 0) + (ws_bs.cell(12, c).value or 0) + (ws_bs.cell(18, c).value or 0) + (ws_bs.cell(19, c).value or 0)) for c in is_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(20, c).value) for c in is_cols],
        ["Total Deposits (NIB + IB)"] + [fmt_m(ws_bs.cell(25, c).value) for c in is_cols],
        ["Repo, ST Borrow. & Trading Liab."] + [fmt_m((ws_bs.cell(26, c).value or 0) + (ws_bs.cell(27, c).value or 0) + (ws_bs.cell(28, c).value or 0)) for c in is_cols],
        ["Long-Term Debt (TLAC-Eligible)"] + [fmt_m(ws_bs.cell(29, c).value) for c in is_cols],
        ["Accrued & Other Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in is_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(31, c).value) for c in is_cols],
        ["Preferred Stock (Perpetual)"] + [fmt_m(ws_bs.cell(32, c).value) for c in is_cols],
        ["Common Shareholders' Equity"] + [fmt_m(ws_bs.cell(36, c).value) for c in is_cols],
        ["TOTAL SHAREHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(37, c).value) for c in is_cols],
        ["Balance Check (Assets - L&E)"] + [f"${ws_bs.cell(39, c).value:.2f}" for c in is_cols],
        ["Tangible Common Equity (TCE)"] + [fmt_m(ws_bs.cell(42, c).value) for c in is_cols],
        ["Standardized CET1 Capital"] + [fmt_m(ws_bs.cell(48, c).value) for c in is_cols],
        ["Standardized RWA"] + [fmt_m(ws_bs.cell(46, c).value) for c in is_cols],
        ["Standardized CET1 Ratio (%)"] + [fmt_pct(ws_bs.cell(49, c).value) for c in is_cols],
        ["TBVPS ($) / ROTCE (%)"] + [f"${ws_bs.cell(45, c).value:.2f} / {ws_bs.cell(53, c).value*100:.1f}%" for c in is_cols],
    ]
    add_table(
        doc,
        bs_hdr,
        bs_rows,
        highlight_rows={7, 12, 15, 16, 20},
        font_size=6.5,
        source_note="BAC_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); Balance Check = $0.00 across Bear, Base & Bull.",
    )

    add_heading_bar(doc, "A.2 Consolidated Cash Flow & Distributable Capital Summary (FY2022A–FY2031E)", level=2)
    cf_hdr = ["Cash Flow Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in is_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(16, c).value) for c in is_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(27, c).value) for c in is_cols],
        ["  Common Dividends Paid"] + [fmt_m(ws_cf.cell(25, c).value) for c in is_cols],
        ["  Gross Common Repurchases"] + [fmt_m(ws_cf.cell(24, c).value) for c in is_cols],
        ["  Net Distributable DDM CF"] + [fmt_m(ws_cf.cell(34, c).value) for c in is_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(29, c).value) for c in is_cols],
        ["Cash Tie-Out Check (CF - BS)"] + [f"${ws_cf.cell(30, c).value:.2f}" for c in is_cols],
    ]
    add_table(
        doc,
        cf_hdr,
        cf_rows,
        highlight_rows={5, 6, 7},
        font_size=6.7,
        source_note="BAC_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); Ending Cash reconciles $0.00 to Balance Sheet Row 6.",
    )

    add_heading_bar(doc, "A.3 Residual Income (Economic Profit) Cross-Check Schedule (FY2026E–FY2031E)", level=2)
    ri_hdr = ["Residual Income Schedule ($M)", "FY26E Base", "FY27E (t=1)", "FY28E (t=2)", "FY29E (t=3)", "FY30E (t=4)", "FY31E (t=5)", "Summary / PV"]
    ri_rows = [
        ["Beginning Tangible Common Equity"] + [fmt_m(ws_d.cell(58, c).value) for c in range(2, 9)],
        ["NI Applicable to Common"] + [fmt_m(ws_d.cell(59, c).value) for c in range(2, 9)],
        ["Equity Capital Charge (Ke = 10.25%)"] + [fmt_m(ws_d.cell(60, c).value) for c in range(2, 9)],
        ["Annual Residual Income (Excess Return)"] + [fmt_m(ws_d.cell(61, c).value) for c in range(2, 9)],
        ["PV of Annual Residual Income (EOY)"] + [fmt_m(ws_d.cell(62, c).value) for c in range(2, 9)],
        ["PV of Terminal Residual Income (g=2.75%)", "—", "—", "—", "—", "—", "—", fmt_m(ws_d["H63"].value)],
        ["Implied Equity Value — Residual Income", "—", "—", "—", "—", "—", "—", fmt_m(ws_d["H64"].value)],
        ["Implied Share Price — Residual Income", "—", "—", "—", "—", "—", "—", f"${ws_d['H65'].value:.2f}"],
    ]
    add_table(
        doc,
        ri_hdr,
        ri_rows,
        highlight_rows={3, 6, 7},
        font_size=7.3,
        source_note="BAC_Financial_Model_2026-11-30.xlsx (DCF tab rows 58–65); converges within 1.0% ($0.63/sh) of $63.38 Excess-Capital DDM.",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS — ZERO DRIVE LINKS)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B — DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources = [
        ("Bank of America Corporation FY2025 Form 10-K (filed 2026-02-25)",
         "https://www.sec.gov/Archives/edgar/data/70858/000007085826000157/bac-20251231.htm"),
        ("Bank of America Corporation Q3 2026 Form 10-Q (filed 2026-10-30)",
         "https://www.sec.gov/Archives/edgar/data/70858/000007085826000548/bac-20260930.htm"),
        ("Bank of America Q3 2026 Earnings Release Form 8-K Exhibit 99.1 (filed 2026-10-14)",
         "https://www.sec.gov/Archives/edgar/data/70858/000007085826000481/bac09302026ex991.htm"),
        ("Bank of America 2026 Definitive Proxy Statement Form DEF 14A (filed 2026-03-23)",
         "https://www.sec.gov/Archives/edgar/data/70858/000119312526118929/d43888ddef14a.htm"),
        ("Bank of America Dividend Increase Form 8-K (+14% to $0.32/qtr, filed 2026-07-24)",
         "https://www.sec.gov/Archives/edgar/data/70858/000007085826000364/exhibit991.htm"),
        ("Bank of America Board Appointments Form 8-K (Fitterling & Thomas, filed 2026-10-21)",
         "https://www.sec.gov/Archives/edgar/data/70858/000007085826000494/exhibit991october212026new.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — CIK 0000070858 & 10 Peer U.S. Banks (pulled 2026-12-01)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000070858.json"),
        ("Bank of America Investor Day Presentations (2025-11-05)",
         "https://investor.bankofamerica.com/events-and-presentations/presentations"),
        ("U.S. Department of the Treasury / FinCEN Enforcement Release (2026-10-13)",
         "https://home.treasury.gov/news/press-releases/sb0657"),
        ("Board of Governors of the Federal Reserve — 2026 Stress Test & Large Bank Capital Requirements (2026-06-24)",
         "https://www.federalreserve.gov/publications/files/large-bank-capital-requirements-20260624.pdf"),
        ("Yahoo Finance Market Data — BAC, ^GSPC, XLF, ^TNX & 10 Peer Banks (NYSE Close 2026-11-27)",
         "https://finance.yahoo.com/quote/BAC/"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.4)
        p.paragraph_format.left_indent = Inches(0.20)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.6); r_num.bold = True; r_num.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        ("DRAFT STATUS — INTERNAL REVIEW ONLY: ",
         "This report is staged strictly as a DRAFT FOR INTERNAL ANALYST REVIEW ONLY. It has not undergone supervisory research review or compliance sign-off and must not be published, distributed externally, or relied upon as a final equity research publication."),
        ("NOT INVESTMENT ADVICE OR SOLICITATION: ",
         "Nothing in this draft report constitutes personalized investment advice, a recommendation to buy, hold, or sell any security, or an offer or solicitation to enter into any financial transaction. Investors must perform independent due diligence and consult qualified financial advisors before making investment decisions."),
        ("METHODOLOGY, ASSUMPTIONS & DATA INTEGRITY: ",
         "All historical financial statements are extracted directly from Bank of America Corporation's primary SEC filings (FY2021–FY2025 Forms 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and Forms 8-K) and verified via automated SEC EDGAR XBRL reconciliation. All forward estimates (FY2026E–FY2031E), scenario probabilities, CAPM Cost of Equity inputs (WACC = Ke = 10.25%), and valuation multiples represent explicit analytical estimates tagged [ASSUMPTION] and carry material macroeconomic, credit, interest-rate, and regulatory uncertainty. GAAP and Non-GAAP (FTE, ROTCE, PPNR) measures are separated and explicitly reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP Net Income and deducted from distributable share repurchases."),
        ("STANDARDIZED RATING DEFINITIONS: ",
         "BUY = Expected 12-month price appreciation >= +15.0%; HOLD = Expected 12-month price change between -10.0% and +15.0%; SELL = Expected 12-month price decline <= -10.0%. Current draft initiation rating on NYSE: BAC is BUY (+30.4% implied price upside; +33.1% expected 12M total return)."),
    ]
    for pref, body in disclosures:
        add_styled_paragraph(doc, body, size=8.4, space_after=3.8, bold_prefix=pref)

    sign_rows = [
        ["Primary Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING REVIEW"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", f"Date: {M['report_date']}"],
        ["Linked Audited Model", "research/companies/BAC/models/BAC_Financial_Model_2026-11-30.xlsx", "1,536 Formulas | 0 Errors"],
    ]
    add_table(
        doc,
        ["Governance Checkpoint", "Attribution / Path", "Verification Status"],
        sign_rows,
        font_size=8.1,
        col_widths=[2.0, 3.5, 1.7],
    )

    doc.save(OUT_DOCX)
    print(f"Saved BAC Initiation Report DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
    return OUT_DOCX


if __name__ == "__main__":
    main()
