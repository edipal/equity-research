"""Build institutional Initiating Coverage DOCX report for Tencent Holdings Limited (TCEHY / 0700.HK)."""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/TCEHY")
MODEL_PATH = ROOT / "models" / "TCEHY_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data" / "model_snapshot.json"
RES_MD = ROOT / "reports" / "TCEHY_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports" / "TCEHY_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "TCEHY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
ZEBRA_HEX = "F2F6FA"
TOTAL_HEX = "E6EEF5"
BORDER_HEX = "CBD5E1"
WARN_BG_HEX = "FEF2F2"
WARN_BD_HEX = "DC2626"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
SLATE_RGB = RGBColor(0x33, 0x41, 0x55)
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
GREEN_RGB = RGBColor(0x15, 0x80, 0x3D)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=BORDER_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_page_number_fields(run_p):
    """Add Page X of Y dynamic XML fields."""
    def _fld(p, field_name):
        r1 = p.add_run()
        r1.font.name = "Calibri"
        r1.font.size = Pt(8)
        r1.font.color.rgb = MUTED_RGB
        fld1 = OxmlElement("w:fldChar")
        fld1.set(qn("w:fldCharType"), "begin")
        r1._r.append(fld1)

        r2 = p.add_run()
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {field_name} "
        r2._r.append(instr)

        r3 = p.add_run()
        fld2 = OxmlElement("w:fldChar")
        fld2.set(qn("w:fldCharType"), "separate")
        r3._r.append(fld2)

        r4 = p.add_run()
        fld3 = OxmlElement("w:fldChar")
        fld3.set(qn("w:fldCharType"), "end")
        r4._r.append(fld3)

    r = run_p.add_run("Page ")
    r.font.name = "Calibri"; r.font.size = Pt(8); r.font.color.rgb = MUTED_RGB
    _fld(run_p, "PAGE")
    r = run_p.add_run(" of ")
    r.font.name = "Calibri"; r.font.size = Pt(8); r.font.color.rgb = MUTED_RGB
    _fld(run_p, "NUMPAGES")


def add_hyperlink(paragraph, url: str, text: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), STEEL_HEX)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
    rPr.append(c); rPr.append(u); rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=SLATE_RGB):
    """Parse lightweight inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly so ZERO raw tokens remain."""
    # Strip markdown link syntax to plain label (keep URLs clean in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color


def add_section_heading(doc: Document, text: str, level: int = 1):
    text = text.replace("**", "").replace("`", "").strip()
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(text)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(13.5); r.font.color.rgb = NAVY_RGB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(11.0); r.font.color.rgb = STEEL_RGB
    else:
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(10.0); r.font.color.rgb = NAVY_RGB
    return p


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", font_size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet_char} ")
    rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(font_size); rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_rows: set[int] | None = None,
    font_size: float = 8.0,
):
    right_align_cols = right_align_cols or set(range(1, len(headers)))
    bold_rows = bold_rows or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("*", "").replace("`", ""))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_bold = i in bold_rows
        bg = TOTAL_HEX if is_bold else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "")
            has_bold = is_bold or ("**" in clean_v)
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.bold = has_bold
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if (is_bold and j == 0) else SLATE_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc: Document, filename: str, fig_num: int, title: str, source: str, width_in: float = 5.95):
    img_path = CHART_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart image: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.keep_with_next = True
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(9.2); r1.font.color.rgb = NAVY_RGB
    r2 = p_cap.add_run(title)
    r2.bold = True; r2.font.name = "Calibri"; r2.font.size = Pt(9.2); r2.font.color.rgb = SLATE_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.color.rgb = MUTED_RGB


def ingest_markdown_section(doc: Document, md_text: str, skip_first_h1: bool = True, heading_offset: int = 1):
    """Convert structured markdown prose, bullets, and tables cleanly into native Word elements."""
    lines = md_text.splitlines()
    i = 0
    in_table = False
    tbl_lines: list[str] = []

    def flush_table():
        nonlocal tbl_lines
        if len(tbl_lines) < 2:
            tbl_lines = []
            return
        headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
        rows = []
        bold_r = set()
        for rline in tbl_lines[2:]:
            cells = [c.strip() for c in rline.strip("|").split("|")]
            if len(cells) < len(headers):
                cells += [""] * (len(headers) - len(cells))
            cells = cells[:len(headers)]
            if any(k in cells[0].lower() for k in ("total", "median", "blended", "tencent", "consolidated", "wacc", "implied")):
                bold_r.add(len(rows))
            rows.append(cells)
        # Detect numeric columns for right alignment
        ra_cols = set()
        for j in range(1, len(headers)):
            sample = " ".join(r[j] for r in rows[:4])
            if re.search(r"[\d%$x]", sample) and not re.search(r"[A-Za-z]{8,}", sample):
                ra_cols.add(j)
        add_styled_table(doc, headers, rows, right_align_cols=ra_cols, bold_rows=bold_r, font_size=7.6 if len(headers) >= 7 else 8.1)
        tbl_lines = []

    while i < len(lines):
        line = lines[i].rstrip()
        if line.strip().startswith("|") and line.strip().endswith("|"):
            in_table = True
            tbl_lines.append(line.strip())
            i += 1
            continue
        elif in_table:
            in_table = False
            flush_table()

        s = line.strip()
        if not s or s == "---" or s.startswith("> "):
            i += 1
            continue
        if s.startswith("# ") and skip_first_h1:
            i += 1
            continue
        if s.startswith("## "):
            add_section_heading(doc, s[3:].strip(), level=min(heading_offset + 1, 3))
        elif s.startswith("### "):
            add_section_heading(doc, s[4:].strip(), level=3)
        elif re.match(r"^\d+\.\s+", s):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", s), bullet_char=s.split(".")[0] + ".")
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet_p(doc, s[2:].strip(), bullet_char="•")
        elif s.startswith("*") and s.endswith("*") and len(s) > 6 and not s.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            clean_note = s[1:-1].replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(clean_note)
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = MUTED_RGB
        else:
            add_body_p(doc, s)
        i += 1

    if in_table:
        flush_table()


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text())
    base, bear, bull = snap["base"], snap["bear"], snap["bull"]
    ws_r = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]

    doc = Document()

    # Page setup: Letter, 0.60" left/right, 0.45" top/bottom for crisp institutional density
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.60)
    sec.right_margin = Inches(0.60)
    sec.top_margin = Inches(0.45)
    sec.bottom_margin = Inches(0.45)
    sec.different_first_page_header_footer = True

    # Running header & footer for Pages 2+
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("Tencent Holdings Limited (OTCMKTS: TCEHY | HKEX: 0700.HK) — Initiating Coverage  |  DRAFT FOR ANALYST REVIEW")
    rh.font.name = "Calibri"; rh.font.size = Pt(8.0); rh.font.color.rgb = MUTED_RGB

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rf = ftr.add_run("DRAFT — NOT INVESTMENT ADVICE  |  Report Date: November 30, 2026  |  ")
    rf.font.name = "Calibri"; rf.font.size = Pt(8.0); rf.font.color.rgb = MUTED_RGB
    add_page_number_fields(ftr)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # 1. Prominent DRAFT Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    bc = b_tbl.rows[0].cells[0]
    bc.width = Inches(7.3)
    set_cell_shading(bc, WARN_BG_HEX)
    set_cell_margins(bc, top=28, bottom=28, left=70, right=70)
    tcPr = bc._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:color="{WARN_BD_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:color="{WARN_BD_HEX}"/>'
        f'<w:left w:val="single" w:sz="8" w:color="{WARN_BD_HEX}"/>'
        f'<w:right w:val="single" w:sz="8" w:color="{WARN_BD_HEX}"/>'
        f'</w:tcBorders>'
    ))
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(7.9); br.font.color.rgb = RED_RGB

    # 2. Institutional Title Masthead
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    m_tbl.autofit = False
    mc0, mc1 = m_tbl.rows[0].cells
    mc0.width = Inches(5.0); mc1.width = Inches(2.3)
    set_cell_shading(mc0, NAVY_HEX); set_cell_shading(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=55, bottom=55, left=90, right=70)
    set_cell_margins(mc1, top=55, bottom=55, left=70, right=90)

    mp0 = mc0.paragraphs[0]; mp0.paragraph_format.space_after = Pt(1)
    r = mp0.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGBColor(0x9D, 0xC3, 0xE6)
    mp0b = mc0.add_paragraph(); mp0b.paragraph_format.space_after = Pt(1)
    r = mp0b.add_run("Tencent Holdings Limited")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(16.5); r.font.color.rgb = WHITE_RGB
    mp0c = mc0.add_paragraph(); mp0c.paragraph_format.space_after = Pt(0)
    r = mp0c.add_run("OTCMKTS: TCEHY (1:1 USD ADR)  |  HKEX: 0700.HK  |  China Internet & Interactive Entertainment")
    r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    mp1 = mc1.paragraphs[0]; mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1.paragraph_format.space_after = Pt(1)
    r = mp1.add_run("RATING: BUY")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(13.5); r.font.color.rgb = RGBColor(0x86, 0xEF, 0xAC)
    mp1b = mc1.add_paragraph(); mp1b.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1b.paragraph_format.space_after = Pt(1)
    r = mp1b.add_run("Target: $74.00  |  HK$580.00")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(10.0); r.font.color.rgb = WHITE_RGB
    mp1c = mc1.add_paragraph(); mp1c.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1c.paragraph_format.space_after = Pt(0)
    r = mp1c.add_run("Report: Nov 30, 2026 | Close: Nov 27, 2026")
    r.font.name = "Calibri"; r.font.size = Pt(7.6); r.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # Headline Tagline
    ptag = doc.add_paragraph()
    ptag.paragraph_format.space_before = Pt(3.5); ptag.paragraph_format.space_after = Pt(3.5)
    r = ptag.add_run("AI CapEx J-Curve Dislocation Creates Rare 6.8x Core EBITDA Entry into China's Premier Super-App; Initiating at BUY ($74.00 / HK$580.00)")
    r.bold = True; r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(9.8); r.font.color.rgb = NAVY_RGB

    # 3. Two-Column Key Metrics Box (Left) + Figure 1 Stock Performance Chart (Right)
    hero_tbl = doc.add_table(rows=1, cols=2)
    hero_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hero_tbl.autofit = False
    hero_tbl._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    hero_tbl._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10512" w:type="dxa"/>'))
    for old_grid in hero_tbl._tbl.findall(qn("w:tblGrid")):
        hero_tbl._tbl.remove(old_grid)
    hero_tbl._tbl.insert(1, parse_xml(f'<w:tblGrid {nsdecls("w")}><w:gridCol w:w="3816"/><w:gridCol w:w="6696"/></w:tblGrid>'))
    hc0, hc1 = hero_tbl.rows[0].cells
    hc0._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="3816" w:type="dxa"/>'))
    hc1._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="6696" w:type="dxa"/>'))
    set_cell_shading(hc0, ZEBRA_HEX)
    set_cell_margins(hc0, top=35, bottom=35, left=55, right=45)
    set_cell_margins(hc1, top=10, bottom=10, left=35, right=10)

    kv_lines = [
        ("Current Price (2026-11-27)", "$45.29 / HK$352.00"),
        ("12-Month Target Price", "$74.00 / HK$580.00"),
        ("Implied 12M Price Return", "+63.4% (+64.9% Tot.)"),
        ("Bear / Base / Bull", "$42 / $74 / $112"),
        ("52-Week Trading Range", "$41.43 – $82.47"),
        ("Diluted Shares (TSM)", "9,129.5M (1:1 ADR)"),
        ("Market Capitalization", "$413.5B (RMB 2,755B)"),
        ("Consolidated EV", "$428.5B (RMB 2,855B)"),
        ("Disc. Inv. Portfolio (30%)", "$94.8B ($10.39/ADR)"),
        ("Implied Core EV (Ex-Inv)", "$333.7B (6.8x EBITDA)"),
        ("LTM IFRS / Non-IFRS P/E", "11.7x / 10.3x"),
        ("WACC / Terminal g / Exit", "9.51% / 2.50% / 10.0x"),
        ("Spot FX (CNY=X / HKD)", "6.6640 / 0.8504"),
    ]
    p0 = hc0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(2)
    r0 = p0.add_run("KEY MARKET & VALUATION DATA")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(7.9); r0.font.color.rgb = NAVY_RGB
    for k, v in kv_lines:
        pk = hc0.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.0)
        rk = pk.add_run(f"{k}: ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.2); rk.font.color.rgb = SLATE_RGB
        rv = pk.add_run(v)
        rv.bold = True; rv.font.name = "Calibri"; rv.font.size = Pt(7.2)
        rv.font.color.rgb = GREEN_RGB if "+63.4%" in v else NAVY_RGB

    # Right cell: Figure 1 (cleanly scaled to fit inside 4.65" cell with zero clipping)
    p_fig1 = hc1.paragraphs[0]
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(0); p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_performance.png"), width=Inches(4.35))
    p_f1c = hc1.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_before = Pt(0); p_f1c.paragraph_format.space_after = Pt(0)
    rf1 = p_f1c.add_run("Figure 1: 24M Relative Stock Performance vs. S&P 500, HSI & KWEB (Yahoo Finance, 2026-11-27)")
    rf1.italic = True; rf1.font.name = "Calibri"; rf1.font.size = Pt(6.9); rf1.font.color.rgb = MUTED_RGB

    # 4. Four Quantified Investment Bullets (■)
    p_bh = doc.add_paragraph()
    p_bh.paragraph_format.space_before = Pt(4); p_bh.paragraph_format.space_after = Pt(1.5)
    rbh = p_bh.add_run("INVESTMENT SUMMARY")
    rbh.bold = True; rbh.font.name = "Calibri"; rbh.font.size = Pt(8.6); rbh.font.color.rgb = NAVY_RGB

    page1_bullets = [
        "**CapEx J-Curve Selloff Misprices Intact Core Earnings Power:** TCEHY fell 45.1% off its 52-week high ($82.47) to $45.29 after 3Q2026 revealed RMB 81.4B (+527% YoY) accrued AI CapEx, ~RMB 86B compute prepayments (-RMB 69.1B FCF), and -RMB 15.2B standalone AI losses. Yet core Non-IFRS operating profit ex-New AI grew +8% YoY to RMB 83.3B (40% margin) in 3Q26, with AI already accelerating Marketing Services (+19% YoY) and Tencent Cloud (+35% YoY).",
        "**6.8x Core EV/EBITDA Entry Backed by $94.8B Discounted Strategic Portfolio:** At $45.29, Tencent trades at 11.7x LTM IFRS P/E (10.3x Non-IFRS P/E) — a 14%–24% discount to China peers (13.6x median). Stripping out Tencent's RMB 902.6B ($135.4B) strategic portfolio at a conservative 30% holdco discount ($94.8B / $10.39/ADR) values the 1,449M-MAU Weixin super-app & global gaming leader at just 6.8x LTM Core EV/EBITDA.",
        "**Clear 2028 Margin & FCF Inflection Visibility:** CSO James Mitchell guided CapEx has peaked around 3Q26 levels and President Martin Lau signaled clear financial improvement in 2028. As ~RMB 440B FY26–27E cash CapEx normalizes toward 10.5% of revenue by FY30E and compute prepayments unwind, FCF rebounds from -RMB 2.0B (FY26E) to RMB 178.2B (FY27E) and RMB 282.4B (FY28E), enabling buybacks to re-accelerate above Prosus (22.6% stake) selldowns.",
        "**Asymmetric ~9:1 Risk/Reward Across Methodologies:** Our $74.00 (HK$580.00) 12-month target blends 60% DCF Perpetuity ($79.57 at 9.51% WACC, 2.50% g, SBC strictly expensed), 20% SOTP Core EV/FY27E EBITDA ($66.24 @ 9.0x), and 20% FY27E Non-IFRS P/E ($65.03 @ 14.5x). Even our stressed Bear Case ($42.00; 10.51% WACC, 40% holdco discount, permanent AI margin drag) implies limited -7.3% downside vs. +63.4% Base and +147.3% Bull ($112.00) upside.",
    ]
    for btxt in page1_bullets:
        add_bullet_p(doc, btxt, bullet_char="■", font_size=7.7, space_after=1.6)

    # 5. Page 1 Bottom Financial Summary Table (FY2024A - FY2028E live from Excel!)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(3); p_th.paragraph_format.space_after = Pt(1.5)
    rth = p_th.add_run("SUMMARY CONSOLIDATED FINANCIALS — BASE CASE (IFRS, RMB MILLIONS EXCEPT PER-SHARE)")
    rth.bold = True; rth.font.name = "Calibri"; rth.font.size = Pt(8.0); rth.font.color.rgb = NAVY_RGB

    # Map FY24A(D=4), FY25A(E=5), FY26E(G=7), FY27E(H=8), FY28E(I=9) on IS/REV; CF: D=4, E=5, F=6, G=7, H=8
    p1_is_cols = [4, 5, 7, 8, 9]
    p1_cf_cols = [4, 5, 6, 7, 8]
    p1_headers = ["Metric (RMB M / Per-Share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue (RMB M)"] + [f"{ws_is.cell(7, c).value:,.0f}" for c in p1_is_cols],
        ["  YoY Revenue Growth (%)"] + [f"{ws_r.cell(15, c).value*100:+.1f}%" for c in p1_is_cols],
        ["Gross Margin (%)"] + [f"{ws_is.cell(10, c).value*100:.1f}%" for c in p1_is_cols],
        ["IFRS Operating Profit (RMB M)"] + [f"{ws_is.cell(15, c).value:,.0f}" for c in p1_is_cols],
        ["  IFRS Operating Margin (%)"] + [f"{ws_is.cell(16, c).value*100:.1f}%" for c in p1_is_cols],
        ["IFRS Operating EBITDA (RMB M)"] + [f"{ws_is.cell(35, c).value:,.0f}" for c in p1_is_cols],
        ["Non-IFRS Net Profit Attr. (RMB M)"] + [f"{ws_is.cell(43, c).value:,.0f}" for c in p1_is_cols],
        ["Non-IFRS Diluted EPS (USD / ADR)"] + [f"${ws_is.cell(45, c).value:.2f}" for c in p1_is_cols],
        ["Free Cash Flow — Tencent Def. (RMB M)"] + [f"{ws_cf.cell(37, c).value:,.0f}" for c in p1_cf_cols],
    ]
    t_p1 = add_styled_table(doc, p1_headers, p1_rows, col_widths=[2.55, 0.95, 0.95, 0.95, 0.95, 0.95], bold_rows={0, 3, 7, 8}, font_size=7.3)
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE THESIS OVERVIEW
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet — Headline Rating, Market Snapshot, Figure 1 & Summary Financials"],
        ["Section 1", "Investment Thesis, Falsifiable Pillars, Catalysts & Key Disconfirming Risks"],
        ["Section 2", "Company 101 — Business Model, Weixin Architecture, Management, Segments, Industry & Risk Matrix"],
        ["Section 3", "Financial Analysis, 3-Statement Projections & The 2026–2028 AI CapEx J-Curve (Figures 2–15)"],
        ["Section 4", "Valuation Analysis — WACC, SOTP Strategic Portfolio DCF, 9-Peer Comps & Scenarios (Figures 16–20)"],
        ["Appendix A", "Extended Integrated Financial Model Tables (FY2022A–FY2030E) & Audit Verification Summary"],
        ["Appendix B", "Primary Data Sources, HKEX/SEC Filing References & Methodological Guardrails"],
        ["Appendix C", "Mandatory Research Integrity Disclosures & Important Disclaimers"],
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_rows, col_widths=[1.2, 6.0], right_align_cols=set(), bold_rows={0}, font_size=8.5)

    # SECTION 1: INVESTMENT THESIS, PILLARS & CATALYSTS (from thesis.md)
    add_section_heading(doc, "1. Investment Thesis, Catalysts & Key Risks", level=1)
    ingest_markdown_section(doc, THESIS_MD.read_text(), skip_first_h1=True, heading_offset=1)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM INSTITUTIONAL PROSE FROM TASK 1)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business Overview, Ecosystem, Governance & Competitive Moat", level=1)
    ingest_markdown_section(doc, RES_MD.read_text(), skip_first_h1=True, heading_offset=1)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & VISUAL EXHIBIT PACK (CHARTS 2–15)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, 3-Statement Projections & AI CapEx J-Curve", level=1)
    add_body_p(
        doc,
        "Our integrated 3-statement financial model (TCEHY_Financial_Model_2026-11-30.xlsx, 1,473 live formulas, 0 errors, balance check = 0.00 across Bear/Base/Bull) is built in Tencent's exact IFRS reporting currency (RMB millions) to preserve audited historical fidelity before live FX conversion to USD per ADR (CNY=X: 6.6640) and HKD per ordinary share (HKDCNY=X: 0.850363). Across FY2025A–FY2030E Base Case, we project consolidated revenue compounding at +9.3% CAGR from RMB 751.8B to RMB 1,173.0B, IFRS operating profit expanding from RMB 241.6B (32.1% margin) through a brief FY2027E GPU depreciation trough (30.2%) to RMB 425.2B (36.3% margin), and Free Cash Flow inflecting from -RMB 2.0B (FY26E) to RMB 282.4B (FY28E) and RMB 379.1B (FY30E) [ASSUMPTION]."
    )

    # Embed Figures 2 to 15 with concise analytical framing
    figs_sec3 = [
        ("chart_02_revenue_growth.png", 2, "Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "Tencent Audited HKEX Filings (FY22–FY25); 3Q26 Release; Analyst Base Case Estimates [ASSUMPTION]."),
        ("chart_03_revenue_by_segment.png", 3, "Revenue Mix by Operating Segment — Stacked Area (FY2022A–FY2030E)", "Tencent Audited HKEX Filings; Model 'Revenue Model' Tab [ASSUMPTION]."),
        ("chart_04_revenue_by_geography.png", 4, "Geographic Revenue Breakdown: Chinese Mainland vs. International", "Tencent FY2025 Annual Report Note 6(a) (p. 194, Audited IFRS); Model 'Revenue Model' Tab [ASSUMPTION]."),
        ("chart_05_vas_subsegments.png", 5, "Value-Added Services (VAS) Sub-Segment Breakdown (FY2022A–FY2030E)", "Tencent Audited HKEX Filings (FY22–FY25); 3Q26 Release; Model 'Revenue Model' Tab [ASSUMPTION]."),
        ("chart_06_segment_gross_margins.png", 6, "Segment & Consolidated Gross Margin Evolution (FY2022A–FY2030E)", "Tencent Audited HKEX Filings; Model 'Revenue Model' Tab [ASSUMPTION]."),
        ("chart_07_operating_margins_ifrs_nonifrs.png", 7, "IFRS vs. Non-IFRS Operating & EBITDA Margin Trajectory (SBC Expensed)", "Tencent Audited HKEX Filings; 3Q26 Release; Model 'Income Statement' Tab [ASSUMPTION]."),
        ("chart_08_ai_capex_vs_cfo_fcf.png", 8, "AI CapEx Supercycle vs. CFO & Free Cash Flow J-Curve (FY2022A–FY2030E)", "Tencent Audited Cash Flow Statements; 3Q26 Release; Model 'Cash Flow Statement' Tab [ASSUMPTION]."),
        ("chart_09_rd_and_opex_intensity.png", 9, "Operating Expense Intensity & AI R&D Investment Wave (% of Revenue)", "Tencent Audited HKEX Filings; 3Q26 Release; Model 'Income Statement' Tab [ASSUMPTION]."),
        ("chart_10_ebitda_and_net_profit.png", 10, "IFRS Operating EBITDA vs. IFRS & Non-IFRS Net Profit Attributable", "Tencent Audited HKEX Filings; Model 'Income Statement' Tab [ASSUMPTION]."),
        ("chart_11_eps_and_share_count.png", 11, "Non-IFRS Diluted EPS (USD/ADR) & Buyback-Driven Share Shrinkage", "Tencent Audited HKEX Filings; Model 'Income Statement' Tab at spot 6.6640 CNY/USD [ASSUMPTION]."),
        ("chart_12_capital_return_vs_prosus.png", 12, "Shareholder Capital Returns: Share Buybacks & Cash Dividends (FY2022A–FY2030E)", "Tencent Audited Cash Flow Statements; 3Q26 Release; Model 'Cash Flow Statement' Tab [ASSUMPTION]."),
        ("chart_13_balance_sheet_net_cash.png", 13, "Balance Sheet Liquidity: Cash & Term Deposits vs. Gross Debt & Net Cash", "Tencent Audited Balance Sheets; 3Q26A Balance Sheet; Model 'Balance Sheet' Tab [ASSUMPTION]."),
        ("chart_14_strategic_investment_portfolio.png", 14, "Strategic Investment Portfolio SOTP Bridge (RMB 902.6B Gross) & Holdco Discount", "Tencent 3Q2026 Results Release (2026-11-18); Model 'DCF' Tab."),
        ("chart_15_operating_kpis_weixin.png", 15, "Weixin/WeChat Combined MAU, QQ Mobile MAU & Fee-Based VAS Subscriptions", "Tencent Audited Annual Reports (FY22–FY25); 3Q26 Release; Model Estimates [ASSUMPTION]."),
    ]
    for fname, fno, ftitle, fsrc in figs_sec3:
        add_figure(doc, fname, fno, ftitle, fsrc, width_in=5.85)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS, SOTP DCF, PEER COMPS & FOOTBALL FIELD (CHARTS 16–20)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis: WACC, SOTP DCF, Comparable Companies & Scenarios", level=1)
    ingest_markdown_section(doc, VAL_MD.read_text(), skip_first_h1=True, heading_offset=1)

    figs_sec4 = [
        ("chart_16_scenario_comparison.png", 16, "Scenario Analysis: Bear ($42) / Base ($74) / Bull ($112) Revenue & Target Price", "Model 'Scenarios' & 'Valuation Summary' Tabs (Cases 1/2/3; as of 2026-11-27 close)."),
        ("chart_17_peer_multiples_ev_ebitda.png", 17, "Comparable Companies: EV / LTM EBITDA (TCEHY Consolidated vs. Core Ex-Portfolio)", "Yahoo Finance (2026-11-27); SEC 20-F/10-K & HKEX Filings; Model 'Comparable Companies' Tab."),
        ("chart_18_peer_pe_vs_growth.png", 18, "Relative Valuation Map: LTM P/E Multiple vs. LTM Revenue Growth", "Yahoo Finance (2026-11-27); SEC 20-F/10-K & HKEX Filings; Model 'Comparable Companies' Tab."),
        ("chart_28_dcf_sensitivity_heatmap.png", 19, "5×5 DCF Sensitivity Heatmap: WACC × Terminal Growth Rate g (USD / TCEHY ADR)", "Model 'DCF' Tab Live SUMPRODUCT Sensitivity Grid (Center Cell = $79.57; Center Check = 0.00)."),
        ("chart_32_valuation_football_field.png", 20, "Valuation Football Field Across Methodologies ($45.29 Current vs. $74.00 Target)", "Model 'Valuation Summary', 'DCF' & 'Comparable Companies' Tabs; Yahoo Finance 52W Range."),
    ]
    for fname, fno, ftitle, fsrc in figs_sec4:
        add_figure(doc, fname, fno, ftitle, fsrc, width_in=5.90)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & CASH FLOW)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Balance Sheet & Cash Flow Summary (RMB Millions)", level=1)
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 11]  # FY23A, FY24A, FY25A, 3Q26A, FY26E, FY27E, FY28E, FY30E
    bs_hdr = ["Balance Sheet Item (RMB M)", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY30E"]
    bs_row_spec = [
        ("PP&E, CIP, LUR & ROU Assets", 7),
        ("Intangible Assets & Goodwill", 8),
        ("Associates & Joint Ventures", 9),
        ("FVPL & FVOCI Strategic Inv.", 10),
        ("Non-Curr. Prepayments (Compute)", 12),
        ("Cash & Cash Equivalents", 19),
        ("Current Term Deposits & Restr.", 20),
        ("Total Assets", 24),
        ("Total Gross Debt (Ex-Leases)", 46),
        ("Total Liabilities", 40),
        ("Equity Attr. to Shareholders", 41),
        ("Non-Controlling Interests (NCI)", 42),
        ("Total Equity", 43),
        ("Net Cash / (Net Debt) Ex-FVPL", 48),
        ("Balance Sheet Check (A - L&E)", 45),
    ]
    bs_rows = [[lbl] + [f"{ws_bs.cell(r, c).value:,.0f}" if r != 45 else f"{ws_bs.cell(r, c).value:.2f}" for c in bs_cols] for lbl, r in bs_row_spec]
    add_styled_table(doc, bs_hdr, bs_rows, bold_rows={7, 9, 12, 13, 14}, font_size=7.4)

    cf_cols_ext = [3, 4, 5, 6, 7, 8, 9, 10]  # FY23A..FY30E
    cf_hdr = ["Cash Flow Item (RMB M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_row_spec = [
        ("Operating Cash Flow (CFO)", 13),
        ("CapEx Paid (AI Compute & PP&E)", 16),
        ("Media Content & Intangibles Paid", 17),
        ("Investing Cash Flow (CFI)", 20),
        ("Share Repurchases Paid", 24),
        ("Dividends Paid (Sh. + NCI)", 25),
        ("Financing Cash Flow (CFF)", 28),
        ("Ending Cash & Equivalents", 34),
        ("Free Cash Flow (Tencent Def.)", 37),
        ("Cash Tie-Out Check (CF - BS)", 35),
    ]
    cf_rows = [[lbl] + [f"{ws_cf.cell(r, c).value:,.0f}" if r != 35 else f"{ws_cf.cell(r, c).value:.2f}" for c in cf_cols_ext] for lbl, r in cf_row_spec]
    add_styled_table(doc, cf_hdr, cf_rows, bold_rows={0, 3, 6, 7, 8, 9}, font_size=7.4)

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & CLICKABLE REFERENCES
    # =========================================================================
    add_section_heading(doc, "Appendix B: Primary Data Sources & Reference Links", level=1)
    refs = [
        ("Tencent Holdings 2026 Third Quarter Results Announcement (2026-11-18)", "https://www.prnewswire.com/apac/news-releases/tencent-announces-2026-third-quarter-results-302943839.html"),
        ("Tencent Holdings 2026 Second Quarter & Interim Results Announcement (2026-08-12)", "https://www.prnewswire.com/apac/news-releases/tencent-announces-2026-second-quarter-results-302849608.html"),
        ("Tencent Holdings 2026 First Quarter HKEX Announcement (2026-05-13)", "https://static.www.tencent.com/uploads/2026/05/13/59cf8219adbb046153f69387479350ac.pdf"),
        ("Tencent Holdings Limited 2025 Annual Report — Audited IFRS (2026-04-09)", "https://static.www.tencent.com/uploads/2026/04/09/62d786fcf3d3c8cb7e54791ee95439ac.pdf"),
        ("Tencent Holdings 2025 Annual & 4Q25 HKEX Results Announcement (2026-03-18)", "https://static.www.tencent.com/uploads/2026/03/18/f78591955e05a6db4e31e128bdaefefa.pdf"),
        ("Tencent Holdings 2023 Annual & 4Q23 HKEX Results Announcement (2024-03-20)", "https://static.www.tencent.com/uploads/2024/03/20/24a000d9b92e5f16ce75c7df13a3aee4.pdf"),
        ("Prosus N.V. H1 FY2027 Results Release — Tencent 22.6% Stake Update (2026-11-25)", "https://www.prosus.com/news-insights/2026/strong-ecosystem-execution-alongside-investment-in-food-adjusted-eps-up-12-percent"),
        ("Yahoo Finance Market & FX Quotes — TCEHY, 0700.HK, CNY=X, ^TNX (2026-11-27 Close)", "https://finance.yahoo.com/quote/TCEHY"),
        ("SEC EDGAR Company Search — Peer Form 20-F & 10-K Filings (BABA, NTES, PDD, JD, BIDU, META, GOOGL, SONY)", "https://www.sec.gov/edgar/searchedgar/companysearch"),
    ]
    for title, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• ")
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, url, title)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Mandatory Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "DRAFT RESEARCH NOTICE: This report is a DRAFT prepared solely for internal analyst review by [ANALYST NAME — REVIEW REQUIRED]. It has not been approved for external publication, distribution, or client dissemination, and does not constitute personalized investment advice, an offer, or a solicitation to buy or sell any security.",
        "RATING SCALE DEFINITION: Standardized 12-month total price return thresholds (excluding dividends): BUY >= +15.0% implied upside; HOLD = -10.0% to +15.0%; SELL <= -10.0% implied downside. Ratings reflect fundamental risk-adjusted valuation relative to our 12-month blended price target ($74.00 / HK$580.00).",
        "ACCOUNTING & NON-IFRS RECONCILIATION DISCLOSURE: Tencent Holdings Limited reports under International Financial Reporting Standards (IFRS) in Chinese Renminbi (RMB). Stock-Based Compensation (SBC) is strictly expensed in all IFRS Operating Profit, IFRS Operating EBITDA, and DCF Operating Unlevered Free Cash Flow (UFCF) calculations. Non-IFRS operating and net profit figures are presented separately and explicitly reconciled to IFRS.",
        "FOREIGN ISSUER, CURRENCY & GEOPOLITICAL RISK NOTICE: Tencent Holdings Limited is a Cayman Islands holding company listed on the Hong Kong Stock Exchange (HKEX: 0700.HK) with U.S. OTC ADRs (OTCMKTS: TCEHY, 1:1 parity) operating Mainland China businesses through Variable Interest Entity (VIE) contractual structures. Investors face currency translation risk (RMB/HKD/USD), PRC regulatory oversight, major shareholder supply overhang (Prosus 22.6%), and geopolitical restrictions including U.S. DoD Section 1260H designation.",
        "DATA INTEGRITY & ASSUMPTION DISCLOSURE: All historical financials are extracted from audited Tencent Holdings HKEX filings and official quarterly announcements; all market prices and FX rates reflect verified November 27, 2026 market closes. Forward projections (FY2026E–FY2030E), discount rates, multiples, and holding-company discounts represent explicit analyst assumptions subject to material revision.",
    ]
    for dtxt in disclosures:
        add_body_p(doc, dtxt, space_after=3.5, font_size=8.2)

    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
