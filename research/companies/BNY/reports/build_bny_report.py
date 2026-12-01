#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Assembler for BNY (NYSE: BNY)
Reads:
  - research/companies/BNY/models/BNY_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice-cached)
  - research/companies/BNY/reports/BNY_Research_Document_2026-11-30.md
  - research/companies/BNY/reports/BNY_Valuation_Analysis_2026-11-30.md
  - research/companies/BNY/thesis.md
  - research/companies/BNY/reports/charts/chart_*.png (22 charts @ 300 DPI)
  - research/companies/BNY/data/source_log.json & model_summary.json

Outputs:
  - research/companies/BNY/reports/BNY_Initiation_Report_2026-11-30.docx
Zero raw markdown tokens (#, **, ```), all charts <= 5.9", clickable hyperlinks,
Word TOC + PAGE/NUMPAGES fields, mandatory Disclosures & Important Disclaimers appendix.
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

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
MODELS_DIR = ROOT / "models"
REPORTS_DIR = ROOT / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

MODEL_PATH = MODELS_DIR / "BNY_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REPORTS_DIR / "BNY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FB"
WARN_HEX = "FCE4D6"

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_BLUE = RGBColor(0x2E, 0x75, 0xB6)
C_DARK = RGBColor(0x22, 0x22, 0x22)
C_MUTED = RGBColor(0x59, 0x59, 0x59)
C_RED = RGBColor(0x9C, 0x00, 0x06)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / python-docx Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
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
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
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


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, base_color=C_DARK, base_italic: bool = False) -> None:
    """Parse **bold**, *italic*, and `code` inline markdown cleanly into Word runs (zero raw markdown)."""
    # Strip any stray backticks first while preserving content
    clean = text.replace("`", "")
    # Split on **...** and *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
        else:
            r = paragraph.add_run(tok)
            r.italic = base_italic
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_h1(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = C_NAVY
    # Bottom navy rule
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = C_BLUE


def add_h3(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = C_DARK


def add_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, symbol: str = "■ ", font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.bold = True
    rs.font.color.rgb = C_NAVY
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = C_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = C_MUTED


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    total_rows: set[int] | None = None,
    right_align_from: int = 1,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()

    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = C_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row (repeat across page splits!)
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = C_WHITE

    for i, row_vals in enumerate(rows):
        is_tot = i in total_rows
        is_b = is_tot or (i in bold_rows)
        fill = TOTAL_HEX if is_tot else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = tbl.cell(i + 1, j)
            if fill:
                set_cell_shading(cell, fill)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = C_NAVY if is_tot else C_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        r = sp.add_run(f"Source: {source}")
        r.font.name = "Calibri"
        r.font.size = Pt(7.8)
        r.font.italic = True
        r.font.color.rgb = C_MUTED


def render_markdown_section(doc: Document, md_text: str, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles (zero raw markdown)."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        if line.startswith("# "):
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_h1(doc, title)
            i += 1
            continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_h2(doc, title)
            for fname, cap, src in chart_hooks.get(title, []):
                add_chart(doc, fname, cap, src)
            i += 1
            continue
        if line.startswith("#### "):
            add_h3(doc, line[5:].strip())
            i += 1
            continue
        # Markdown Table
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip().strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            tots = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if raw_cells and (raw_cells[0].startswith("**") or "Total" in raw_cells[0] or "Blended" in raw_cells[0] or "Consolidated" in raw_cells[0]):
                    if any(k in raw_cells[0] for k in ("Total", "Blended", "Consolidated", "Headline")):
                        tots.add(len(trows))
                    else:
                        brows.add(len(trows))
                trows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells])
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=brows, total_rows=tots, right_align_from=1, font_size=7.6)
            continue
        # Bullet or numbered list
        if re.match(r"^\s*[-*]\s+", line):
            add_bullet(doc, re.sub(r"^\s*[-*]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\s*\d+\.\s+", line):
            m = re.match(r"^\s*(\d+\.)\s+(.*)$", line)
            if m:
                add_bullet(doc, m.group(2), symbol=f"{m.group(1)} ")
            i += 1
            continue
        # Italic source note line
        if line.strip().startswith("*(") and line.strip().endswith(")*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            add_rich_runs(p, line.strip()[1:-1], font_size=8.0, base_color=C_MUTED, base_italic=True)
            i += 1
            continue
        # Regular paragraph
        add_para(doc, line.strip())
        i += 1


# ---------------------------------------------------------------------------
# Excel Extractors (Live Cached Values Only — Zero Hardcoded Projections)
# ---------------------------------------------------------------------------
def fmt_num(v, kind="usd") -> str:
    if v is None or v == "":
        return "—"
    if isinstance(v, str):
        return v
    f = float(v)
    if kind == "usd":
        return f"({abs(f):,.0f})" if f < 0 else f"{f:,.0f}"
    if kind == "ps":
        return f"$({abs(f):,.2f})" if f < 0 else f"${f:,.2f}"
    if kind == "pct":
        return f"{f*100:.1f}%"
    if kind == "pct2":
        return f"{f*100:.2f}%"
    if kind == "mult":
        return f"{f:.2f}x"
    if kind == "mult1":
        return f"{f:.1f}x"
    if kind == "bps":
        return f"{f:+,.0f}"
    if kind == "sh":
        return f"{f:,.1f}"
    return f"{f:,.2f}"


def extract_sheet_rows(ws, row_specs: list[tuple[int, str, str]], cols: list[str]) -> list[list[str]]:
    out = []
    for r, lbl, kind in row_specs:
        vals = [fmt_num(ws[f"{c}{r}"].value, kind) for c in cols]
        out.append([lbl] + vals)
    return out


# ---------------------------------------------------------------------------
# Main Assembly
# ---------------------------------------------------------------------------
def build_report() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_rev = wb["Revenue Model"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    summary = json.loads((DATA_DIR / "model_summary.json").read_text())
    sources = json.loads((DATA_DIR / "source_log.json").read_text())
    market = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    research_md = (REPORTS_DIR / "BNY_Research_Document_2026-11-30.md").read_text(encoding="utf-8")
    val_md = (REPORTS_DIR / "BNY_Valuation_Analysis_2026-11-30.md").read_text(encoding="utf-8")

    base = summary["base"]
    bear = summary["bear"]
    bull = summary["bull"]

    doc = Document()
    # Margins: 0.65" left/right, 0.55" top/bottom -> 7.2" usable width, ultra-clean institutional density
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | THE BANK OF NEW YORK MELLON CORPORATION (NYSE: BNY) | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = C_MUTED

        # Running Footer with Draft Notice + PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.bold = True
        fr1.font.color.rgb = C_RED
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Compliance Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ban = ban_tbl.cell(0, 0)
    set_cell_shading(c_ban, WARN_HEX)
    set_cell_margins(c_ban, top=40, bottom=40, left=80, right=80)
    bp = c_ban.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = C_RED

    # Main Navy Header Banner
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.cell(0, 0), hdr_tbl.cell(0, 1)
    c_left.width = Inches(4.9)
    c_right.width = Inches(2.3)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=75, bottom=75, left=100, right=60)
    set_cell_margins(c_right, top=75, bottom=75, left=60, right=100)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(2)
    r = lp1.add_run("INITIATING COVERAGE  |  U.S. TRUST & CUSTODY BANKS")
    r.font.name = "Calibri"
    r.font.size = Pt(8.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_after = Pt(2)
    r = lp2.add_run("The Bank of New York Mellon Corp. (NYSE: BNY)")
    r.font.name = "Calibri"
    r.font.size = Pt(15.5)
    r.font.bold = True
    r.font.color.rgb = C_WHITE

    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_after = Pt(0)
    r = lp3.add_run("Platform Execution & 30% ROTCE Shine, But Valuation Rerating Tempers Upside; Initiate at HOLD")
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)

    rp1 = c_right.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp1.paragraph_format.space_after = Pt(1)
    r = rp1.add_run(f"RATING: {base['rating']}")
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)

    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp2.paragraph_format.space_after = Pt(1)
    r = rp2.add_run(f"12M Target Price: ${base['target_rounded']:.2f}")
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = C_WHITE

    rp3 = c_right.add_paragraph()
    rp3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp3.paragraph_format.space_after = Pt(0)
    r = rp3.add_run(f"Price (11/27/26): $149.66  |  {base['implied_return_pct']:+.1f}% ({base['total_return_pct']:+.1f}% TR)")
    r.font.name = "Calibri"
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Key Market & Valuation Strip (compact 4-column table)
    strip_rows = [
        ["Ticker / Exchange", "NYSE: BNY (fka BK)", "Current Share Price (2026-11-27)", "$149.66"],
        ["Report Date / Analyst", "2026-11-30 | [ANALYST NAME]", "12M Target (Raw / Rounded)", f"${base['blended_raw']:.2f} / ${base['target_rounded']:.2f}"],
        ["52-Week Range", f"${market['52w_low']:.2f} – ${market['52w_high']:.2f}", "Implied Price / Total Return", f"{base['implied_return_pct']:+.1f}% / {base['total_return_pct']:+.1f}%"],
        ["Diluted Shares / Mkt Cap", "680.3M / $101.8B", "Bear / Bull / Prob-Wt Value", f"${bear['blended_raw']:.2f} / ${bull['blended_raw']:.2f} / ${base['prob_weighted_val']:.2f}"],
        ["AUC/A / AUM (Q3 26A)", "$63.4T / $2.19T", "Cost of Equity (Ke) / Term. g", f"{base['ke']*100:.2f}% / {base['terminal_g']*100:.2f}%"],
        ["CET1 / Tier 1 Leverage", "11.0% / 5.7% (Min 8.5%/4.0%)", "Target FY27E P/E / P/TBV", f"{base['target_fy27_pe']:.1f}x / {base['target_fy27_ptbv']:.2f}x"],
    ]
    st = doc.add_table(rows=len(strip_rows), cols=4)
    st.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(st)
    for i, rvals in enumerate(strip_rows):
        for j, val in enumerate(rvals):
            c = st.cell(i, j)
            if j in (0, 2):
                set_cell_shading(c, ZEBRA_HEX)
            set_cell_margins(c, top=26, bottom=26, left=50, right=50)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in (0, 2) else WD_ALIGN_PARAGRAPH.RIGHT
            run = p.add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(7.8)
            run.font.bold = j in (1, 3)
            run.font.color.rgb = C_NAVY if j in (0, 2) else C_DARK

    # Page 1 Executive Thesis Bullets (4 crisp quantified bullets)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(2)
    r_th = p_sp.add_run("EXECUTIVE INVESTMENT SUMMARY")
    r_th.font.name = "Calibri"
    r_th.font.size = Pt(9.5)
    r_th.font.bold = True
    r_th.font.color.rgb = C_NAVY

    p1_bullets = [
        "**Best-in-Class Custody Platform Turnaround Driving ~30% ROTCE:** Under CEO Robin Vince and CFO Dermot McDonogh, BNY's Platform Operating Model and **Eliza AI** (`400+` live production solutions) drove `-12.7%` headcount reduction since FY23 (`53.4K` → `46.6K` FTEs) alongside `+12.6%` 9M 2026A revenue growth (`$16,783M`), expanding pre-tax margin to **38.5%** (`+1,430 bps` vs FY23) and **9M26A ROTCE to 29.9%** — highest among all U.S. G-SIB peers.",
        "**Market & Wealth Services (51.4% Margin) Unlocks Secular Growth:** BNY's MWS crown jewel (`35%` of revenue, `47%` of pre-tax profit) combines dominant U.S. Treasury clearing (`$8.26T` avg collateral, `+14%` YoY) ahead of the SEC Treasury central-clearing mandate with rejuvenated **Wealth Solutions** (Pershing/Wove/Archer: `$3.6T` AUC/A, `$48B` Q3 NNA) and Payments & Trade (`+15%` YoY).",
        "**Capital-Light Return Engine Anchored by Binding Tier 1 Leverage:** With `~75%` fee revenue, `0.04%` NPA ratio (`$37M`), `96% AAA/AA-` securities, `11.0%` CET1 (`+246 bps` vs `8.5%` min), and `5.7%` Tier 1 Leverage (target `5.5%–6.0%`), BNY returns `~85%–95%` of common earnings via a `+19%`-hiked dividend (`$0.63/qtr`) and a `$10.0B` buyback authorization, compounding GAAP EPS at `+13.3%` CAGR (`$9.30` FY26E → `$17.37` FY31E).",
        "**Initiate at HOLD ($170 Target, +13.6% Price / +15.3% Total Return):** After a `+188%` 3-year rally, BNY trades at `14.3x` FY27E EPS (`$10.43`) and `4.65x` Q3 26A TBVPS (`$32.22`) — a `+3.7x` P/E premium to STT (`10.6x`). Sitting just `141 bps` below our `+15.0%` BUY threshold amid a `4.94%` 10Y Treasury yield (`Ke = 9.48%`), we await a pullback below `$147.80` or `>= 7%` FY27E fee acceleration to upgrade.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, font_size=8.4, space_after=2.0)

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_cols = ["C", "D", "E", "G", "H", "I"]
    p1_hdrs = ["Financial Summary ($M / sh)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_rows = [
        ["Total Revenue"] + [fmt_num(ws_is[f"{c}17"].value, "usd") for c in p1_cols],
        ["Pre-Tax Operating Margin"] + [fmt_num(ws_is[f"{c}33"].value, "pct") for c in p1_cols],
        ["Net Income to Common"] + [fmt_num(ws_is[f"{c}39"].value, "usd") for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_num(ws_is[f"{c}44"].value, "ps") for c in p1_cols],
        ["ROTCE (Non-GAAP %)"] + [fmt_num(ws_is[f"{c}51"].value, "pct") for c in p1_cols],
        ["TBVPS (Non-GAAP $)"] + [fmt_num(ws_bs[f"{c}57"].value, "ps") for c in p1_cols],
        ["Standardized CET1 / T1 Lev"] + [f"{ws_bs[f'{c}50'].value*100:.1f}% / {ws_bs[f'{c}53'].value*100:.2f}%" for c in p1_cols],
        ["P/E (@ $149.66) / P/TBV"] + [f"{149.66/ws_is[f'{c}44'].value:.1f}x / {149.66/ws_bs[f'{c}57'].value:.2f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 3, 4}, font_size=7.4)

    # Figure 1 directly on Page 1 (3.85" wide -> ~1.76" tall, fits cleanly on Page 1 tear sheet!)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — BNY 2-Year Share Price Performance & Indexed Return vs. XLF and S&P 500",
        "Yahoo Finance daily closes through 2026-11-27; Model Valuation Summary.",
        width_in=3.85,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Note: Right-click TOC and select 'Update Field' in Microsoft Word if page numbers require refresh after edits (automatically populated in LibreOffice PDF export).")
    r_tn.font.name = "Calibri"
    r_tn.font.size = Pt(8.0)
    r_tn.font.italic = True
    r_tn.font.color.rgb = C_MUTED

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis, Trackable Pillars & Catalyst Calendar")
    thesis_md = (ROOT / "thesis.md").read_text(encoding="utf-8")
    # Strip top header metadata lines down to ## 1. Core Investment Thesis
    th_start = thesis_md.find("## 1. Core Investment Thesis")
    th_body = thesis_md[th_start:] if th_start != -1 else thesis_md
    # Demote ## to ### inside Section 1 so TOC hierarchy is clean
    th_body = re.sub(r"^## ", "### ", th_body, flags=re.M)
    render_markdown_section(doc, th_body)

    # =========================================================================
    # SECTION 2: COMPANY 101 — RESEARCH DOCUMENT PROSE + INLINE CHARTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company 101: Franchise, Segments, Technology & Competitive Moat")
    res_start = research_md.find("## 1. Executive Summary")
    res_body = research_md[res_start:] if res_start != -1 else research_md
    # Demote headings by one level so Section 2 owns the H1
    res_body = re.sub(r"^#### ", "##### ", res_body, flags=re.M)
    res_body = re.sub(r"^### ", "#### ", res_body, flags=re.M)
    res_body = re.sub(r"^## ", "### ", res_body, flags=re.M)
    res_body = res_body.replace("##### ", "#### ")

    chart_hooks_company = {
        "4. Business Model, Operating Segments & Product Architecture": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Operating Segment (FY23A–FY31E) [Core Priority Chart]", "BNY FY2025 10-K Note 23, Q3 2026 Supplement, Revenue Model [ASSUMPTION]."),
            ("chart_05_segment_margin_comparison.png", "Figure 5 — Segment Pre-Tax Operating Margin Expansion (FY23A–9M26A)", "BNY FY2025 10-K Note 23 & Q3 2026 Financial Supplement."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (FY23A–FY31E) [Core Priority Chart]", "BNY FY2025 10-K Note 24 & Q3 2026 Supplement (36% Non-U.S.)."),
        ],
        "5. Technology Architecture: Platform Operating Model & Eliza AI": [
            ("chart_09_headcount_and_revenue_per_fte.png", "Figure 9 — Platform Operating Model & Eliza AI Productivity: FTEs vs. Revenue/FTE", "BNY FY2025 10-K, Q3 2026 Supplement (46.6K FTEs), Model Base [ASSUMPTION]."),
        ],
        "6. Industry Landscape, Secular Tailwinds & TAM Sizing": [
            ("chart_06_auca_aum_scale.png", "Figure 6 — Global Custody Scale: Firmwide AUC/A & Pershing Wealth Solutions", "BNY FY2025 10-K, Q3 2026 Supplement ($63.4T AUC/A), Model Base [ASSUMPTION]."),
            ("chart_15_clear_collateral_and_pershing_nna.png", "Figure 15 — MWS Secular Growth Engines: Collateral Balances & Pershing NNA", "BNY Q3 2026 Financial Supplement (Pages 12–13)."),
        ],
    }
    render_markdown_section(doc, res_body, chart_hooks=chart_hooks_company)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenario Framework")

    add_h2(doc, "3.1 Consolidated Revenue & Positive Operating Leverage Trajectory")
    add_para(
        doc,
        "BNY's financial transformation from FY2023A through 9M 2026A reflects a structural expansion in both top-line growth quality and operational scalability. Consolidated GAAP revenue expanded from **$17,697M** in FY2023A to **$20,080M** in FY2025A (+13.5% cumulative) and accelerated to **$16,783M** in 9M 2026A (+12.6% YoY), anchored by broad-based strength across Investment Services fees (+12.6% YoY), Foreign Exchange (+23.2% YoY), and Net Interest Income (+17.8% YoY on 1.43% Q3 2026 NIM). Anchored directly to CFO Dermot McDonogh's raised Q3 2026 guidance (revenue +12%–13%, NII +15%, expenses +7%–8%, nearly 500 bps of positive operating leverage), our FY2026E forecast models **$22,590M** in total revenue (+12.5% YoY), **$5,685M** in NII (+15.0% YoY), and **$14,033M** in noninterest expense (+7.5% YoY), delivering **+500 bps** of positive operating leverage and **$9.30** in GAAP diluted EPS (+25.7% YoY)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory: Fee & Other vs. Net Interest Income (FY23A–FY31E)", "BNY FY2025 10-K, Q3 2026 10-Q, Model Base Case [ASSUMPTION].")
    add_chart(doc, "chart_07_nii_and_nim_trajectory.png", "Figure 7 — Net Interest Income ($M) & Net Interest Margin (%) Trajectory", "BNY FY2025 10-K, Q3 2026 Supplement, Model Base Case [ASSUMPTION].")

    add_h2(doc, "3.2 Key Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    assump_bullets = [
        "**Securities Services (+5.3% to +4.8%/yr Base):** Asset Servicing grows +5.5% in FY27E tapering -20 bps/yr on ~6.5% AUC/A compounding (`$64.5T` FY26E → `$88.4T` FY31E) and +20%+ ETF servicing momentum; Issuer Services grows +4.5% tapering gently after strong FY26 debt/DR issuance.",
        "**Market & Wealth Services (+7.6% to +6.5%/yr Base — Primary Growth Engine):** Clearance & Collateral Management leads the firm at +9.5% initial growth on SEC U.S. Treasury central-clearing adoption (`$8.26T+` collateral); Wealth Solutions (Pershing/Wove/Archer) compounds at +7.5% on ~5% organic NNA; Payments & Trade grows +5.5%.",
        "**Net Interest Income (+3.0%/yr Base):** After FY26E's +15.0% peak jump (`$5,685M`, 1.43% NIM), we model conservative +3.0% annual NII growth as fixed-rate AFS/HTM reinvestment yields (~3.6% portfolio yield rolling higher) and +3.5% deposit growth offset modest Federal Reserve rate normalization (NIM stabilizing near 1.40%).",
        "**Expense Discipline & Eliza AI (+3.8% Driver → ~150–200 bps Annual Positive Operating Leverage):** Staff costs (~52% of OpEx, strictly including SBC) grow at 0.85x base inflation via Eliza AI (`400+` live solutions) and natural attrition (`46.6K` → `44.0K` FTEs), while software/equipment compounds +5.1%/yr to sustain technology leadership. Consolidated pre-tax margin expands from **37.9%** (FY26E) to **38.8%** (FY27E) and **42.8%** (FY31E).",
        "**Credit Quality, Taxes & Preferred Dividends:** Provision for credit losses normalizes from net releases (`$(10)M` FY26E) to **7 bps** of gross loans (`$66M–$82M/yr`). Effective tax rate stabilizes at **22.5%** (vs. 21.0% 9M26A, 23% Q4 guide). Preferred dividends reflect the post-Series F/H redemption run-rate of **$252M/yr** (`~5.9%` on `$4,259M` preferred stock).",
        "**Binding Capital Return Engine (Tier 1 Leverage 5.75% Base):** Holding Tier 1 Leverage squarely at management's `5.75%` midpoint (`5.5%–6.0%` range) and Standardized CET1 at `11.3%–11.5%` requires retaining only `~9%–12%` of common earnings, freeing `~88%–91%` as economic distributable cash flow (driving ~3.5%/yr net share count reduction and **+13.3% 5-year EPS CAGR** from `$9.30` FY26E to **`$17.37`** FY31E).",
    ]
    for b in assump_bullets:
        add_bullet(doc, b)

    add_chart(doc, "chart_08_operating_leverage_and_pretax_margin.png", "Figure 8 — Positive Operating Leverage (bps) & Pre-Tax Operating Margin Expansion", "BNY FY2025 10-K, Q3 2026 Guidance, Model Base Case [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_and_ni_common_growth.png", "Figure 10 — Net Income Applicable to Common ($B) & GAAP Diluted EPS Compounding", "BNY FY2025 10-K, Q3 2026 10-Q, Model Base Case [ASSUMPTION].")

    # Full Consolidated Income Statement Table (Extracted Live from Excel)
    is_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
    is_hdrs = ["Income Statement ($M / sh)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_specs = [
        (7,  "Investment Services Fees", "usd"),
        (8,  "Investment Mgmt & Perf. Fees", "usd"),
        (9,  "Foreign Exchange Revenue", "usd"),
        (13, "Total Fee & Other Revenue", "usd"),
        (16, "Net Interest Income (NII)", "usd"),
        (17, "Total Revenue (GAAP)", "usd"),
        (18, "Provision for Credit Losses", "usd"),
        (21, "  Staff (incl. SBC)", "usd"),
        (22, "  Software & Equipment", "usd"),
        (31, "Total Noninterest Expense", "usd"),
        (32, "Pre-Tax Income", "usd"),
        (33, "Pre-Tax Operating Margin (%)", "pct"),
        (35, "Provision for Income Taxes", "usd"),
        (38, "Preferred Stock Dividends", "usd"),
        (39, "Net Income to Common (GAAP)", "usd"),
        (43, "Avg Diluted Shares (M)", "sh"),
        (44, "GAAP Diluted EPS ($/sh)", "ps"),
        (46, "Cash Dividends Per Share ($)", "ps"),
        (51, "ROTCE (Non-GAAP %)", "pct"),
    ]
    add_styled_table(
        doc, is_hdrs, extract_sheet_rows(ws_is, is_specs, is_cols),
        bold_rows={3, 9, 10, 11, 16, 18}, total_rows={5, 14}, font_size=6.9,
        caption="Table 1 — Consolidated GAAP Income Statement & Profitability Summary (FY23A–FY31E Base Case)",
        source="BNY FY2025 10-K, Q3 2026 10-Q, Recalculated BNY_Financial_Model_2026-11-30.xlsx (Income Statement Tab)."
    )

    add_h2(doc, "3.3 Profitability, Balance Sheet Fortress & Regulatory Capital Allocation")
    add_para(
        doc,
        "BNY's balance sheet reflects the structural safety of a global custody G-SIB rather than a leveraged credit lender. As of September 30, 2026, **$110.5B** (`22.4%` of `$494.0B` total assets) sat directly at the Federal Reserve and global central banks, **$50.8B** in collateralized reverse repos, and **$152.0B** in investment securities rated **`96% AAA/AA-`** (`4% A+/A-`, `0% BBB` or below). Nonperforming assets totaled just **$37M** (`0.04%` of `$89.2B` gross loans), while liquidity ratios remained well above regulatory minimums (`111%` LCR, `129%` NSFR). Under Federal Reserve eSLR reform, BNY's consolidated minimum SLR dropped to **`3.5%`** (vs. `6.0%` actual), leaving **Tier 1 Leverage (`5.7%` actual vs. `5.5%–6.0%` target)** as the firm's primary capital-return governor."
    )
    add_chart(doc, "chart_11_rotce_and_tbvps_compounding.png", "Figure 11 — ROTCE vs. Cost of Equity Spread & TBVPS Compounding", "BNY FY2025 10-K, Q3 2026 Supplement, Model Base Case [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_ratios_and_binding_floors.png", "Figure 12 — Regulatory Capital Ratios: CET1, Binding Tier 1 Leverage & eSLR", "BNY FY2025 10-K, Q3 2026 10-Q, Model Base Case [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_return_and_payout.png", "Figure 13 — Capital Return Engine: Common Dividends, Share Repurchases & Payout Ratio", "BNY FY2025 10-K, Q3 2026 Supplement ($10B Auth Apr 2026), Model Base [ASSUMPTION].")
    add_chart(doc, "chart_16_securities_portfolio_and_credit_quality.png", "Figure 16 — Fortress Balance Sheet: Securities Rating Mix & Ultra-Low Credit Risk", "BNY Q3 2026 Financial Supplement (Pages 17–18).")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_para(
        doc,
        "Our model links a single workbook-wide `Case` switch (`1 = Bear, 2 = Base, 3 = Bull`) across all nine tabs with exact `0.00` balance sheet tie-out in every period and scenario. In the **Bull Case** (20% probability, **`$242.12`**, `+61.7%`), global asset appreciation and full SEC Treasury central-clearing monetization drive +8.5% revenue growth and 48.5% FY31E pre-tax margins, pushing FY27E EPS to **$11.33** and ROTCE to **33.6%**. In the **Bear Case** (20% probability, **`$105.37`**, `-29.8%`), a global market drawdown and aggressive Fed rate cuts reduce NII (-2.5%/yr) and slow consolidated revenue to +2.0%, creating negative operating leverage (FY31E PTM 32.3%) and lifting the binding Tier 1 Leverage floor to **6.00%**, compressing FY27E EPS to **$9.20**."
    )
    add_chart(doc, "chart_14_scenario_eps_and_rev_comparison.png", "Figure 14 — Bear / Base / Bull Revenue & GAAP Diluted EPS Trajectories (FY25A–FY31E)", "BNY Financial Model Scenarios Tab [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Equity-Level Valuation Analysis & Price Target Reconciliation")
    val_start = val_md.find("## 1. Executive Valuation Summary")
    val_body = val_md[val_start:] if val_start != -1 else val_md
    val_body = re.sub(r"^### ", "#### ", val_body, flags=re.M)
    val_body = re.sub(r"^## ", "### ", val_body, flags=re.M)

    chart_hooks_val = {
        "1. Executive Valuation Summary & Rating Decision": [
            ("chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field & 5-Method Triangulation [Core Priority Chart]", "BNY Financial Model Valuation Summary Tab (As of 2026-11-27) [ASSUMPTION]."),
        ],
        "3. Excess-Capital Equity DDM & Residual Income Cross-Check (`DCF` Tab)": [
            ("chart_29_ddm_value_bridge.png", "Figure 29 — Equity DDM Value Composition & Residual Income Cross-Check", "BNY Financial Model DCF Tab [ASSUMPTION]."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — Excess-Capital Equity DDM 5×5 Sensitivity Heatmap (Ke vs. g) [Core Priority Chart]", "BNY Financial Model DCF Tab (Live-Formula 5×5 Grid) [ASSUMPTION]."),
        ],
        "4. Relative Valuation: Justified P/TBV vs. ROTCE Regression & Forward P/E Comps": [
            ("chart_30_ptbv_vs_rotce_regression.png", "Figure 30 — Empirical P/TBV vs. ROTCE Regression Across 7 Banking/Custody Peers (R² = 97.3%)", "Yahoo Finance (2026-11-27), Q3 2026 SEC Filings, Comparable Companies Tab."),
            ("chart_31_peer_fwd_pe_multiples.png", "Figure 31 — Forward P/E Benchmarking: Custody Banks, G-SIBs & Market Infrastructure", "Yahoo Finance (2026-11-27), Model Base FY27E EPS ($10.43)."),
        ],
        "5. Scenario Analysis (Bear / Base / Bull) & Risk/Reward Profile": [
            ("chart_33_scenario_target_prices.png", "Figure 33 — Bear / Base / Bull & Probability-Weighted Target Price Skew", "BNY Financial Model Valuation Summary Tab [ASSUMPTION]."),
        ],
    }
    render_markdown_section(doc, val_body, chart_hooks=chart_hooks_val)

    # =========================================================================
    # APPENDIX A: EXTENDED BALANCE SHEET, CAPITAL & CASH FLOW SCHEDULES
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Model Schedules (Balance Sheet, Capital & Cash Flow)")

    bs_hdrs = ["Balance Sheet & Capital ($M / sh)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_specs = [
        (7,  "Cash & Due from Banks", "usd"),
        (8,  "Central Bank Interest-Bearing Dep.", "usd"),
        (10, "Fed Funds Sold & Reverse Repos", "usd"),
        (11, "Investment Securities (AFS + HTM)", "usd"),
        (15, "Net Loans", "usd"),
        (18, "Goodwill", "usd"),
        (19, "Intangible Assets", "usd"),
        (21, "Total Assets", "usd"),
        (24, "Deposits (Institutional Custody)", "usd"),
        (31, "Long-Term Debt", "usd"),
        (32, "Total Liabilities", "usd"),
        (34, "Preferred Stock", "usd"),
        (39, "Total BNY Shareholders' Equity", "usd"),
        (43, "Balance Sheet Check (Assets - L&E)", "usd"),
        (48, "CET1 Capital", "usd"),
        (49, "Standardized RWA", "usd"),
        (50, "Standardized CET1 Ratio (%)", "pct"),
        (53, "Tier 1 Leverage Ratio (%)", "pct2"),
        (54, "Supplementary Leverage Ratio (SLR)", "pct"),
        (55, "Tangible Common Equity (TCE)", "usd"),
        (56, "Book Value Per Share (BVPS $)", "ps"),
        (57, "Tangible Book Value Per Share ($)", "ps"),
    ]
    add_styled_table(
        doc, bs_hdrs, extract_sheet_rows(ws_bs, bs_specs, is_cols),
        bold_rows={10, 12, 13, 16, 17, 21}, total_rows={7}, font_size=6.8,
        caption="Table A1 — Consolidated Balance Sheet & Regulatory Capital Schedule (FY23A–FY31E Base Case)",
        source="BNY FY2024/FY2025 10-K, Q3 2026 10-Q, Recalculated BNY_Financial_Model_2026-11-30.xlsx (Balance Sheet Tab)."
    )

    cf_hdrs = ["Cash Flow & Capital Bridge ($M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_specs = [
        (12, "Operating Cash Flow (CFO)", "usd"),
        (15, "CapEx & Capitalized Software", "usd"),
        (17, "Investing Cash Flow (CFI)", "usd"),
        (21, "Common Stock Dividends Paid", "usd"),
        (22, "Preferred Stock Dividends Paid", "usd"),
        (23, "Common Share Repurchases", "usd"),
        (24, "Financing Cash Flow (CFF)", "usd"),
        (26, "Ending Cash & Due from Banks", "usd"),
        (30, "Net Income to Common (DDM Anchor)", "usd"),
        (33, "Binding Required CET1 Capital", "usd"),
        (36, "Required Capital Retained", "usd"),
        (37, "Distributable Common Equity CF", "usd"),
        (39, "Economic Distributable Payout (%)", "pct"),
    ]
    add_styled_table(
        doc, cf_hdrs, extract_sheet_rows(ws_cf, cf_specs, is_cols),
        bold_rows={0, 2, 6, 7, 12}, total_rows={11}, font_size=6.8,
        caption="Table A2 — Consolidated Cash Flow Statement & Excess-Capital Distributable Equity CF Engine",
        source="BNY FY2025 10-K, Q3 2026 10-Q, Recalculated BNY_Financial_Model_2026-11-30.xlsx (Cash Flow Statement Tab)."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix B: Primary Data Sources & Dated References")
    add_para(doc, "Every historical financial figure, capital ratio, segment metric, and market benchmark cited in this report has been verified directly against primary SEC EDGAR filings and dated market feeds:")
    for item in sources["primary_sec_filings"]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(3.0)
        r0 = p.add_run(f"■ {item['filing']} (Filed: {item['filed_date']}) — ")
        r0.font.name = "Calibri"
        r0.font.size = Pt(8.8)
        r0.font.color.rgb = C_DARK
        add_hyperlink(p, item["url"], item["url"])
    for m_item in sources["market_and_peer_data"]:
        add_bullet(doc, m_item, font_size=8.8, space_after=2.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status — Internal Analyst Review Only:** This document is staged strictly as `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`. It has not been approved by supervisory research review and may not be published, distributed externally, or relied upon as personalized investment advice or a solicitation to buy or sell any security.",
        "**Analytical Methodology & Assumption Tagging:** All historical GAAP and Non-GAAP financial metrics are extracted from primary SEC EDGAR filings (FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, Q3 2026 Earnings Release/Supplement, and 2026 DEF 14A). Forward financial projections (FY2026E–FY2031E), CAPM equity risk premium (4.50%), terminal growth rates (2.75%–4.00%), and target multiples represent explicit analyst estimates `[ASSUMPTION]` subject to macroeconomic, market-value, interest-rate, and regulatory capital uncertainty.",
        "**Standardized Rating Scale:** Ratings are assigned strictly on 12-month expected price return relative to the closing market price as of the valuation date (`2026-11-27`, `$149.66`): **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), **SELL** (`<= -10.0%`). At `$170.00` (`+13.6%` price return / `+15.3%` total return), BNY is rated **HOLD**.",
        "**GAAP vs. Non-GAAP Separation:** GAAP financial measures (Consolidated Revenue, Pre-Tax Income, Net Income Applicable to Common, Diluted EPS, BVPS) are explicitly separated from Non-GAAP industry metrics (Tangible Common Equity net of goodwill/intangibles deferred tax liabilities, TBVPS, ROTCE, and adjusted metrics excluding notable items) in full conformance with BNY's Form 10-K and Q3 2026 Financial Supplement reconciliations. Stock-based compensation is strictly treated as a real economic expense.",
        "**Supervisory Review & Sign-Off Block:** Primary Analyst: `[ANALYST NAME — REVIEW REQUIRED]`  |  Supervisory Review: `[SUPERVISORY REVIEW — PENDING]`  |  Date: `2026-11-30`.",
    ]
    for d_txt in disclaimers:
        add_bullet(doc, d_txt, font_size=8.6, space_after=3.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
    return OUT_DOCX


if __name__ == "__main__":
    build_report()
