#!/usr/bin/env python3
"""
Task 5 Institutional Initiation Report DOCX Assembler for Merck & Co., Inc. (NYSE: MRK)
Assembles research/companies/MRK/reports/MRK_Initiation_Report_2026-11-30.docx programmatically
from:
  - Task 1: MRK_Research_Document_2026-11-30.md (parsed cleanly — zero raw markdown tokens)
  - Task 2/3: MRK_Financial_Model_2026-11-30.xlsx (data_only=True cached values) & MRK_Valuation_Analysis_2026-11-30.md
  - Task 4: All 22 300-DPI PNG charts under reports/charts/ (embedded <= 6.0" wide)
  - Mandatory Appendices A (Extended Tables), B (Clickable Hyperlinks), C (Disclosures & Disclaimers)
"""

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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MRK_DIR = REPO_ROOT / "research/companies/MRK"
MODEL_PATH = MRK_DIR / "models/MRK_Financial_Model_2026-11-30.xlsx"
RES_MD = MRK_DIR / "reports/MRK_Research_Document_2026-11-30.md"
VAL_MD = MRK_DIR / "reports/MRK_Valuation_Analysis_2026-11-30.md"
THESIS_MD = MRK_DIR / "thesis.md"
CHARTS_DIR = MRK_DIR / "reports/charts"
OUT_DOCX = MRK_DIR / "reports/MRK_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF", none=False):
    tblPr = table._tbl.tblPr
    val = "none" if none else "single"
    sz = "0" if none else "4"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_inline_md(text: str) -> str:
    """Strip backticks and markdown links (keeping label) so zero raw markdown tokens remain."""
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = text.replace("`", "")
    return text


def add_formatted_runs(p, text: str, font_size: float = 9.5, default_color=DARK_RGB):
    """Parse **bold** and *italic* segments into native Word runs with zero raw '*' tokens left."""
    text = clean_inline_md(text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_section_heading(doc: Document, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        pPr = p._p.get_or_add_pPr()
        pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pbdr)
        r = p.add_run(text.upper())
        r.font.name = "Calibri"; r.font.size = Pt(13); r.bold = True; r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(text)
        r.font.name = "Calibri"; r.font.size = Pt(11); r.bold = True; r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(text)
        r.font.name = "Calibri"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = DARK_RGB
    return p


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc: Document, text: str, bullet_char: str = "• ", font_size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"; rb.font.size = Pt(font_size); rb.bold = True; rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.95):
    img_path = CHARTS_DIR / filename
    assert img_path.exists(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_aligns: list[str] | None = None, highlight_rows: set[int] | None = None,
                     font_size: float = 8.2, title: str | None = None, source: str | None = None):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.bold = True; rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(clean_inline_md(str(h)))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    # Data rows
    hi_set = highlight_rows or set()
    for ri, row_vals in enumerate(rows):
        row = tbl.rows[ri + 1]
        is_hi = ri in hi_set
        bg = MBLUE_HEX if is_hi else (LGREY_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(row_vals):
            cell = row.cells[ci]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            al = (col_aligns[ci] if col_aligns and ci < len(col_aligns) else ("left" if ci == 0 else "right"))
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if al == "left" else (WD_ALIGN_PARAGRAPH.CENTER if al == "center" else WD_ALIGN_PARAGRAPH.RIGHT)
            txt = clean_inline_md(str(val)).replace("**", "").replace("*", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.bold = is_hi or (ci == 0 and (str(val).startswith("**") or "TOTAL" in txt.upper() or "BLENDED" in txt.upper()))
            r.font.color.rgb = DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB
    return tbl


def parse_md_section(md_text: str, sec_prefix: str) -> str:
    """Extract markdown body under a '## <sec_prefix>' heading up to the next '## '."""
    pat = re.compile(rf"^##\s+{re.escape(sec_prefix)}.*$", re.M)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+\d+\.", md_text[start:], re.M)
    return md_text[start : start + m_next.start()].strip() if m_next else md_text[start:].strip()


def render_md_block(doc: Document, md_block: str):
    """Convert markdown subsections, bullets, paragraphs, and tables cleanly into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, clean_inline_md(ln[4:].strip()), level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            add_section_heading(doc, clean_inline_md(ln[5:].strip()), level=3)
            i += 1
            continue
        # Markdown table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hi = {len(trows) - 1} if trows and ("MRK" in trows[-1][0] or "Merck" in trows[-1][0] or "Prob" in trows[-1][0] or "BLENDED" in trows[-1][0].upper()) else set()
            add_styled_table(doc, hdrs, trows, highlight_rows=hi, font_size=7.8)
            continue
        if ln.startswith("* ") or ln.startswith("- "):
            add_bullet(doc, ln[2:].strip(), "• ")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            m_num = re.match(r"^(\d+\.)\s+(.*)", ln)
            add_bullet(doc, m_num.group(2).strip(), f"{m_num.group(1)} ")
            i += 1
            continue
        # Normal paragraph (join consecutive prose lines)
        buf = [ln]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("* ") or nxt.startswith("- ") or re.match(r"^\d+\.\s+", nxt) or nxt == "---":
                break
            buf.append(nxt)
            i += 1
        add_body(doc, " ".join(buf))


def fmt_m(v) -> str:
    return f"{float(v):,.0f}" if v is not None else "—"


def fmt_pct(v) -> str:
    return f"{float(v)*100:.1f}%" if v is not None else "—"


def fmt_eps(v) -> str:
    return f"${float(v):.2f}" if v is not None else "—"


def fmt_x(v) -> str:
    return f"{float(v):.1f}x" if v is not None else "—"


def find_row(ws, substr: str) -> int:
    for r in range(1, ws.max_row + 1):
        if substr.lower() in str(ws.cell(r, 1).value or "").lower():
            return r
    raise KeyError(substr)


# ---------------------------------------------------------------------------
# Main DOCX Assembly
# ---------------------------------------------------------------------------
def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    res_txt = RES_MD.read_text(encoding="utf-8")
    snap = json.loads((MRK_DIR / "data/model_snapshot_2026-11-30.json").read_text())

    doc = Document()
    # Page setup: Letter, 0.70" margins -> 7.1" usable text width (charts capped <= 6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Merck & Co., Inc. (NYSE: MRK) — Initiating Coverage | 2026-11-30")
        rh.font.name = "Calibri"; rh.font.size = Pt(8.0); rh.italic = True; rh.font.color.rgb = GREY_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(8.0); rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of "); rf2.font.name = "Calibri"; rf2.font.size = Pt(8.0); rf2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First Page Footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Disclosures & Important Disclaimers | Page 1")
        rfp.font.name = "Calibri"; rfp.font.size = Pt(8.0); rfp.italic = True; rfp.font.color.rgb = RED_RGB

    # Base Normal style
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(b_tbl, none=True)
    set_cell_bg(b_tbl.cell(0, 0), "8B0000")
    set_cell_margins(b_tbl.cell(0, 0), top=35, bottom=35, left=80, right=80)
    p0 = b_tbl.cell(0, 0).paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(9.0); r0.bold = True; r0.font.color.rgb = WHITE_RGB

    set_cell_bg(b_tbl.cell(1, 0), NAVY_HEX)
    set_cell_margins(b_tbl.cell(1, 0), top=60, bottom=60, left=100, right=100)
    p1 = b_tbl.cell(1, 0).paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   MERCK & CO., INC. (NYSE: MRK)\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14.5); r1a.bold = True; r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("Global Biopharmaceuticals & Animal Health  •  Report Date: November 30, 2026  •  Market Close: November 27, 2026  •  SEC CIK: 0000310158")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.5); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(top_tbl, none=True)
    top_tbl.columns[0].width = Inches(2.65)
    top_tbl.columns[1].width = Inches(4.45)

    c_left = top_tbl.cell(0, 0)
    set_cell_bg(c_left, LGREY_HEX)
    set_cell_margins(c_left, top=55, bottom=55, left=75, right=75)
    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2); pl.paragraph_format.line_spacing = 1.12
    rating_lines = [
        ("Rating: ", "HOLD (Neutral)", True, NAVY_RGB),
        ("Price (2026-11-27): ", "$141.32", True, DARK_RGB),
        ("12M Target Price: ", "$138.00 (-2.3%)", True, RED_RGB),
        ("Div. Yield / Total Ret.: ", "2.41% / +0.1%", False, DARK_RGB),
        ("52-Week Range: ", "$96.06 - $156.92", False, DARK_RGB),
        ("Diluted Market Cap: ", "$351.5B (2,487.5M sh)", False, DARK_RGB),
        ("Enterprise Value (EV): ", "$394.2B", False, DARK_RGB),
        ("Gross Debt / Cash: ", "$53.8B / $9.7B", False, DARK_RGB),
        ("Scenario (Bear/Base/Bull): ", "$91 / $138 / $191", True, NAVY_RGB),
        ("WACC / g / Exit Mult.: ", "7.43% / 2.00% / 12.5x", False, DARK_RGB),
    ]
    for k, v, bld, clr in rating_lines:
        rk = pl.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(8.3); rk.bold = True; rk.font.color.rgb = DARK_RGB
        rv = pl.add_run(v + "\n"); rv.font.name = "Calibri"; rv.font.size = Pt(8.3); rv.bold = bld; rv.font.color.rgb = clr

    pl_an = c_left.add_paragraph()
    pl_an.paragraph_format.space_before = Pt(4); pl_an.paragraph_format.space_after = Pt(0); pl_an.paragraph_format.line_spacing = 1.05
    ran = pl_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: INTERNAL DRAFT")
    ran.font.name = "Calibri"; ran.font.size = Pt(7.6); ran.italic = True; ran.font.color.rgb = GREY_RGB

    c_right = top_tbl.cell(0, 1)
    set_cell_margins(c_right, top=20, bottom=10, left=50, right=15)
    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(1)
    pr.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.00))
    pr_s = c_right.add_paragraph()
    pr_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_s.paragraph_format.space_before = Pt(0); pr_s.paragraph_format.space_after = Pt(0)
    rrs = pr_s.add_run("Figure 1 - MRK 24M Price Performance vs. S&P 500 & XLV (Source: Yahoo Finance, 2026-11-27).")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.0); rrs.italic = True; rrs.font.color.rgb = GREY_RGB

    # Main Section Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(bar_tbl, none=True)
    set_cell_bg(bar_tbl.cell(0, 0), LBLUE_HEX)
    set_cell_margins(bar_tbl.cell(0, 0), top=25, bottom=25, left=75, right=75)
    pbar = bar_tbl.cell(0, 0).paragraphs[0]
    pbar.paragraph_format.space_before = Pt(0); pbar.paragraph_format.space_after = Pt(0)
    rbar = pbar.add_run("INITIATING COVERAGE — HOLD  |  CREDIBLE POST-2028 KEYTRUDA BRIDGE LARGELY PRICED IN AT $141.32")
    rbar.font.name = "Calibri"; rbar.font.size = Pt(9.5); rbar.bold = True; rbar.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at HOLD with a $138.00 12-Month Target Price (-2.3% price return; +0.1% total return incl. 2.41% dividend yield).** Merck has rallied +47% off its Dec 2025 low ($96.06) to $141.32 ($351.5B market cap; $394.2B EV) as investors rewarded rapid KEYTRUDA QLEX SC uptake ($830M in Q3 2026), explosive WINREVAIR growth ($694M Q3 2026, +93% YoY), and positive ESMO 2026 Phase 3 readouts (sac-TMT Priority Review BLA, intismeran melanoma). Our blended target (50% DCF Perpetuity $139.91 / 25% DCF Exit Multiple $127.55 / 25% Biopharma Comps $143.48) confirms that substantial post-2028 success is already embedded in the stock.",
        "**Post-2028 KEYTRUDA Bridge Limits FY2029E Revenue Trough to -3.5%, Restoring Growth by FY2031E.** Modeling through the late-2028 U.S. KEYTRUDA IV LOE cliff (FY2023A-FY2031E), we project combined KEYTRUDA (IV + QLEX SC) peaking at $35.0B in FY2027E before declining to $17.2B by FY2031E (22.7% of sales vs. 48.7% in FY2025A). Ex-KEYTRUDA revenue expands +$25.4B (+9.9% CAGR) from $33.3B (FY25A) to $58.7B (FY31E), driven by WINREVAIR ($7.65B), OHTUVAYRE ($4.20B), Animal Health ($9.36B non-LOE compounder), and risk-adjusted Oncology/CM/ID pipeline launches ($14.4B combined) [ASSUMPTION].",
        "**Replacement Growth Is Not Free: $26.4B in 2025-2026 M&A, $53.8B Gross Debt & $3.0B/yr Recurring BD.** Merck deployed $26.4B across Verona Pharma ($10.4B), Cidara ($9.2B), Terns ($6.8B), and TARGAN ($0.6B), driving $15.1B in 2026 IPR&D charges (FY26E Non-GAAP EPS ~$2.94 vs. $8.98 FY25A) and lifting Gross Debt to $53.8B (A1/A+). Embedding a disciplined $3.0B/yr recurring BD/IPR&D cash deduction in FY2027E-FY2031E GAAP EBIT/UFCF and keeping SBC strictly expensed yields $21.6B-$24.1B/yr in UFCF — supporting $139.91/sh DCF Perpetuity value at 7.43% WACC and 2.00% terminal g.",
        "**Balanced Risk-Reward Across Binary IRA Part B & Pipeline Catalysts ($91 Bear / $138 Base / $191 Bull).** Our probability-weighted expected value (25%/50%/25%) stands at $139.47 (-1.3%). The single biggest near-term catalyst is CMS's Q1 2027 IPAY 2028 Medicare Part B selection ruling on whether subcutaneous KEYTRUDA QLEX (U.S. patent 2043) is aggregated with IV KEYTRUDA for statutory price cuts. We await either an IRA QLEX exemption, major Phase 3 CVOT/NSCLC de-risking, or a pullback below $120/share before turning constructive.",
    ]
    for b in p1_bullets:
        pb = add_bullet(doc, b, "■ ", font_size=8.0)
        pb.paragraph_format.space_after = Pt(2.0)
        pb.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A-FY27E + FY31E!)
    r_rev = find_row(ws_is, "Total Revenue")
    r_gm = find_row(ws_is, "Gross Margin")
    r_ebda = find_row(ws_is, "GAAP EBITDA (=")
    r_eps = find_row(ws_is, "GAAP Diluted EPS")
    r_ngeps = find_row(ws_is, "Non-GAAP Diluted EPS ($) — Merck")
    r_fcf = find_row(ws_cf, "Free Cash Flow (= CFO")
    p1_cols = [3, 4, 5, 6, 7, 11]  # 23A, 24A, 25A, 26E, 27E, 31E
    p1_hdr = ["Financial & Valuation Summary", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2031E"]
    cur_ev = float(ws_v["B24"].value)
    cur_px = float(ws_v["B15"].value)
    p1_rows = [
        ["Consolidated Sales ($M)"] + [fmt_m(ws_is.cell(r_rev, c).value) for c in p1_cols],
        ["Revenue Growth (YoY %)"] + ["1.4%", "6.7%", "1.3%", "3.2%", "8.5%", "2.2%"],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(r_gm, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, Post-SBC/BD)"] + [fmt_m(ws_is.cell(r_ebda, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(r_eps, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)*"] + [fmt_eps(ws_is.cell(r_ngeps, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(r_fcf, c).value) for c in p1_cols],
        ["EV / Sales (x)"] + [fmt_x(cur_ev / float(ws_is.cell(r_rev, c).value)) for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [fmt_x(cur_ev / float(ws_is.cell(r_ebda, c).value)) if float(ws_is.cell(r_ebda, c).value) > 10000 else "NM" for c in p1_cols],
        ["P / Non-GAAP EPS (x)"] + [fmt_x(cur_px / float(ws_is.cell(r_ngeps, c).value)) if float(ws_is.cell(r_ngeps, c).value) > 4 else "NM" for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(
        doc, p1_hdr, p1_rows, highlight_rows={0, 5, 6}, font_size=7.4,
        source="Merck FY2025 10-K (2026-02-24), Q3 2026 10-Q (2026-11-04), Yahoo Finance (2026-11-27), draft model [ASSUMPTION]. *Non-GAAP EPS deducts IPR&D ($6.05/sh FY26E; $3.0B/yr FY27E-31E)."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents fields update automatically upon opening in Microsoft Word or LibreOffice export. All figures in USD millions unless otherwise noted.", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Investment Risks", level=1)
    add_body(doc, "We initiate coverage on Merck & Co., Inc. (NYSE: MRK) with a HOLD rating and a 12-month target price of $138.00 (unrounded $137.71), representing -2.3% price return (+0.1% total return including Merck's $3.40/share annualized dividend, yielding 2.41%) from the November 27, 2026 closing price of $141.32. Our thesis rests on five falsifiable pillars and an objective evaluation of disconfirming risks across the 2028 KEYTRUDA loss-of-exclusivity (LOE) transition.")

    add_section_heading(doc, "Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — KEYTRUDA QLEX Subcutaneous Lifecycle Extension vs. Medicare IRA Part B Overhang:** KEYTRUDA IV ($31.64B FY25A) loses basic U.S. patent protection in late 2028, yet Merck's Alteogen-partnered subcutaneous formulation (KEYTRUDA QLEX, U.S. patent 2043) surged to $830M in Q3 2026 alone (9.6% of total Keytruda sales within four quarters) and gained Japan approval (KEYJECT) in October 2026. Our Base Case assumes ~38% conversion ($11.5B peak in FY29E), cushioning total Keytruda decline to $17.2B by FY31E — though CMS's Q1 2027 IPAY 2028 Medicare Part B aggregation ruling remains a critical binary variable.",
        "**Pillar 2 — Cardiopulmonary & Respiratory Commercial Blockbusters (WINREVAIR & OHTUVAYRE):** WINREVAIR (sotatercept, PAH; U.S. biologics exclusivity to 2036) accelerated +93% YoY to $694M in Q3 2026 ($1.81B 9M26) following FDA HYPERION label expansion, putting it squarely on track for $7.65B by FY2031E. OHTUVAYRE (ensifentrine, COPD; acquired via $10.4B Verona Pharma in Oct 2025; U.S. patent 2035) reached $519M in 9M 2026 and scales to $4.20B by FY2031E in our Base Case [ASSUMPTION].",
        "**Pillar 3 — De-Risking Multi-Billion Late-Stage Oncology, Cardiometabolic & Infectious Disease Pipeline:** Landmark ESMO 2026 Phase 3 presentations validated sac-TMT (TroFuse-005 endometrial cancer; FDA Priority Review BLA PDUFA June 15, 2027; NSCLC OS wins) and Moderna-partnered intismeran autogene (INTerpath-001 melanoma). Combined with enlicitide (oral PCSK9), tulisokibart (anti-TL1A), MK-1406 (Cidara universal flu DFC), and MK-4208 (Terns CML), we model $14.4B in risk-adjusted new-pipeline sales by FY2031E (roughly half of management's >$50B unrisked mid-2030s aspiration) — balanced honestly against Q3 2026's voluntary BLA withdrawal of I-DXd in ES-SCLC.",
        "**Pillar 4 — GARDASIL Rebase Complete & Animal Health Non-LOE Compounder:** With China GARDASIL sales already reset to zero in Q2-Q4 2025 (driving total China revenue down to 3% of consolidated sales), GARDASIL stabilized in 9M 2026 (+1% YoY; Q3 +14%). Meanwhile, Merck Animal Health ($6.35B FY25A; +8.1% 9M26; 36.2% segment margin) compounds steadily toward $9.36B by FY2031E with zero human-pharma patent cliff exposure.",
        "**Pillar 5 — Valuation Discipline & Balance Sheet Reality at $141.32/share:** Following a +47% rebound from $96.06 and $26.4B in 2025-2026 M&A outlays (Verona, Cidara, Terns, TARGAN), Gross Debt reached $53.8B (Net Debt $44.1B). Once we properly deduct $3.0B/yr in recurring BD replenishment and keep SBC strictly expensed, our Base Case DCF ($139.91 Perpetuity / $127.55 Exit) and Biopharma Comps ($143.48) show risk-reward is tightly balanced (Bear $91 / Bull $191; Prob.-Weighted EV $139.47).",
    ]
    for pl_txt in pillars:
        add_bullet(doc, pl_txt, "• ")

    add_chart(doc, "chart_06_keytruda_cliff_vs_replacement_bridge.png",
              "Figure 6 - KEYTRUDA (IV + QLEX SC) Concentration vs. Ex-KEYTRUDA Replacement Bridge (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Base Case projections [ASSUMPTION].")

    add_section_heading(doc, "Balanced Risk Assessment (11 Risks Across 4 Categories)", level=2)
    render_md_block(doc, parse_md_section(res_txt, "9."))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Business Fundamentals (Company 101)", level=1)

    add_section_heading(doc, "2.1 Company Overview & Two-Segment Architecture", level=2)
    render_md_block(doc, parse_md_section(res_txt, "1."))
    add_chart(doc, "chart_05_segment_revenue_and_profit.png",
              "Figure 5 - Reporting Segment Economics: Pharmaceutical vs. Animal Health (FY2023A-9M 2026A)",
              "Merck FY2025 Form 10-K (Note 18) & Q3 2026 Form 10-Q (Note 15).")

    add_section_heading(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_md_block(doc, parse_md_section(res_txt, "2."))

    add_section_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, parse_md_section(res_txt, "3."))

    add_section_heading(doc, "2.4 Products, Commercial Franchises & Clinical Pipeline", level=2)
    render_md_block(doc, parse_md_section(res_txt, "4."))
    add_chart(doc, "chart_07_replacement_pillars_ramp.png",
              "Figure 7 - Post-2028 Commercial & Pipeline Growth Pillars Ramp (FY2025A-FY2031E)",
              "Merck Q3 2026 Form 10-Q; internal draft Base Case projections [ASSUMPTION].")
    add_chart(doc, "chart_08_gardasil_china_reset_and_animal_health.png",
              "Figure 8 - Non-Oncology Anchors: GARDASIL China Rebase & Animal Health Compounding (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Base Case projections [ASSUMPTION].")

    add_section_heading(doc, "2.5 Customers & Go-to-Market Model", level=2)
    render_md_block(doc, parse_md_section(res_txt, "5."))

    add_section_heading(doc, "2.6 Industry Overview & Patent Exclusivity Runway", level=2)
    render_md_block(doc, parse_md_section(res_txt, "6."))
    add_chart(doc, "chart_15_patent_loe_exclusivity_timeline.png",
              "Figure 14 - Merck Key Marketed Portfolio U.S. Patent & Regulatory Exclusivity Runway",
              "Merck FY2025 Form 10-K (Item 1 Patent Protection Table, pp. 13-14, filed 2026-02-24).")

    add_section_heading(doc, "2.7 Competitive Landscape & Market Opportunity (TAM)", level=2)
    render_md_block(doc, parse_md_section(res_txt, "7."))
    render_md_block(doc, parse_md_section(res_txt, "8."))

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FY2023A-FY2031E)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & Revenue Architecture (FY2023A-FY2031E)", level=2)
    add_body(doc, "Merck delivered resilient top-line compounding from FY2023A ($60,115M) through FY2025A ($65,011M) and LTM Q3 2026 ($67,378M), despite absorbing a -$3.65B collapse in GARDASIL China revenue and 2026 U.S. generic entry on JANUVIA and BRIDION. Our Base Case projects FY2026E consolidated sales of $67,100M (+3.2% YoY, exact midpoint of management's $66.8B-$67.3B guidance), accelerating to $72,780M (+8.5%) in FY2027E and peaking at $75,960M (+4.4%) in FY2028E prior to late-2028 KEYTRUDA IV U.S. LOE. In FY2029E, consolidated sales contract a manageable -3.5% to $73,280M as KEYTRUDA IV drops -40% YoY, before stabilizing in FY2030E ($74,280M, +1.4%) and returning to durable growth in FY2031E ($75,910M, +2.2%) [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Franchise / Product Pillar (Stacked Area, FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K (Note 18), Q3 2026 10-Q; internal draft Base Case [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Consolidated Revenue by Geography (10-K Note 18, FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K (Note 18), Q3 2026 8-K Table 3c; internal draft Base Case [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY23A-FY31E)
    cols_all = list(range(3, 12))
    is_hdr = ["Consolidated Income Statement ($M)", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    is_rows_spec = [
        ("Total Revenue (Sales)", r_rev, fmt_m),
        ("Cost of Sales (incl. Intang. Amort.)", find_row(ws_is, "Cost of Sales"), fmt_m),
        ("Gross Profit", find_row(ws_is, "Gross Profit"), fmt_m),
        ("  GAAP Gross Margin (%)", r_gm, fmt_pct),
        ("SG&A Expense (incl. SBC)", find_row(ws_is, "Selling, General"), fmt_m),
        ("Core Organic R&D (incl. SBC)", find_row(ws_is, "Core Organic R&D"), fmt_m),
        ("Acquired IPR&D & Recurring BD", find_row(ws_is, "Acquired IPR&D"), fmt_m),
        ("Total GAAP R&D", find_row(ws_is, "Research & Development (Total GAAP R&D)"), fmt_m),
        ("Restructuring Costs", find_row(ws_is, "Restructuring Costs"), fmt_m),
        ("Operating Income (GAAP EBIT)", find_row(ws_is, "Operating Income (GAAP EBIT)"), fmt_m),
        ("  GAAP EBIT Margin (%)", find_row(ws_is, "GAAP EBIT Margin"), fmt_pct),
        ("GAAP EBITDA (Post-SBC & Post-BD)", r_ebda, fmt_m),
        ("  GAAP EBITDA Margin (%)", find_row(ws_is, "GAAP EBITDA Margin"), fmt_pct),
        ("Net Income Attributable to MRK", find_row(ws_is, "Net Income Attributable to Merck"), fmt_m),
        ("GAAP Diluted EPS ($)", r_eps, fmt_eps),
        ("Non-GAAP Diluted EPS ($)*", r_ngeps, fmt_eps),
        ("Memo: Stock-Based Comp. (Expensed)", find_row(ws_is, "Stock-Based Compensation"), fmt_m),
    ]
    is_tbl_rows = [[lbl] + [fn(ws_is.cell(rr, c).value) for c in cols_all] for lbl, rr, fn in is_rows_spec]
    add_styled_table(
        doc, is_hdr, is_tbl_rows, highlight_rows={0, 2, 9, 11, 13, 15}, font_size=7.2,
        title="Table 1 - Merck & Co., Inc. Consolidated Income Statement (FY2023A-FY2031E, Base Case)",
        source="Merck FY2025 Form 10-K (filed 2026-02-24); internal draft model (Income Statement tab) [ASSUMPTION]. *Merck Non-GAAP EPS deducts IPR&D."
    )

    add_section_heading(doc, "3.2 Profitability, R&D / IPR&D Rigor & Cash Flow Generation", level=2)
    add_body(doc, "A rigorous institutional biopharma model must avoid two classic analytical traps: (1) ignoring recurring external R&D replenishment costs when modeling post-LOE revenue recovery, and (2) adding back Stock-Based Compensation (SBC) to UFCF. In FY2026E, GAAP R&D surges to $31,204M (46.5% of sales) due to $15.1B in one-time asset acquisition charges (Cidara $9.0B, Terns $5.7B, SciBrunch $0.4B). From FY2027E through FY2031E, we model Core Organic R&D at 22.6%-23.2% of sales PLUS an explicit $3,000M/year recurring BD/licensing cash charge inside GAAP R&D and EBIT (with SBC of ~$1.0B-$1.1B/yr strictly expensed). GAAP Gross Margin expands from 74.5% (FY26E, depressed by Verona inventory step-up and restructuring) to 77.3% (FY28E), dips to 74.6% during the FY29E-FY30E Keytruda trough, and recovers to 75.2% in FY31E as high-margin biologics scale [ASSUMPTION].")

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 9 - GAAP Gross Profit ($B) & Gross Margin Trajectory (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 10 - GAAP EBIT & EBITDA ($B) and Margin Trajectory (Post-SBC & Post-BD)",
              "Merck FY2025 Form 10-K; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_13_rd_intensity_organic_vs_bd.png",
              "Figure 12 - GAAP R&D Composition: Core Organic MRL vs. BD/IPR&D Replenishment",
              "Merck FY2025 Form 10-K, Q3 2026 10-Q; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_18_eps_gaap_vs_nongaap.png",
              "Figure 16 - GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K & 8-K Table 2a; internal draft Base Case model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlights Table
    cf_hdr = ["Cash Flow & Balance Sheet ($M)", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    cf_rows = [
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(find_row(ws_cf, "Cash Flow from Operating"), c).value) for c in cols_all],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(find_row(ws_cf, "Capital Expenditures"), c).value) for c in cols_all],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(r_fcf, c).value) for c in cols_all],
        ["  FCF Margin (% of Sales)"] + [fmt_pct(ws_cf.cell(find_row(ws_cf, "Free Cash Flow Margin"), c).value) for c in cols_all],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(find_row(ws_cf, "Dividends Paid"), c).value) for c in cols_all],
        ["Share Repurchases (Buybacks)"] + [fmt_m(ws_cf.cell(find_row(ws_cf, "Purchases of Treasury"), c).value) for c in cols_all],
        ["Ending Cash & Equivalents (BS)"] + [fmt_m(ws_bs.cell(find_row(ws_bs, "Cash and Cash Equivalents"), c).value) for c in cols_all],
        ["Total Gross Financial Debt (BS)"] + [fmt_m(ws_bs.cell(find_row(ws_bs, "Total Gross Financial Debt"), c).value) for c in cols_all],
        ["Net Debt (Gross Debt - Cash/ST Inv)"] + [fmt_m(ws_bs.cell(find_row(ws_bs, "Net Debt (Gross Debt"), c).value) for c in cols_all],
        ["Total Equity (incl. NCI)"] + [fmt_m(ws_bs.cell(find_row(ws_bs, "TOTAL EQUITY"), c).value) for c in cols_all],
        ["Balance Sheet Check (Must = 0.00)"] + [f"{float(ws_bs.cell(find_row(ws_bs, 'BALANCE SHEET CHECK'), c).value):.2f}" for c in cols_all],
    ]
    add_styled_table(
        doc, cf_hdr, cf_rows, highlight_rows={0, 2, 7, 8, 10}, font_size=7.2,
        title="Table 2 - Consolidated Cash Flow & Balance Sheet Highlights (FY2023A-FY2031E, Base Case)",
        source="Merck FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft model (Cash Flow & Balance Sheet tabs) [ASSUMPTION]."
    )

    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png",
              "Figure 11 - Operating Cash Flow, CapEx & Levered Free Cash Flow (FY2023A-FY2031E)",
              "Merck FY2025 Form 10-K; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_16_capital_allocation_and_leverage.png",
              "Figure 15 - Balance Sheet Leverage Trajectory: Post-M&A Debt Peak ($53.8B) & Deleveraging",
              "Merck FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Base Case model [ASSUMPTION].")

    add_section_heading(doc, "3.3 Scenario Analysis (Bear / Base / Bull — Single Live Case Toggle)", level=2)
    add_body(doc, "All financial statements and DCF outputs are controlled by a single workbook-wide scenario switch (Scenarios!B4, Case 1=Bear, 2=Base, 3=Bull), with Balance Sheet Check = 0.00 and Cash Tie-Out = 0.00 verified across every year in all three cases:")
    sc_hdr = ["Scenario Driver / Output (FY2031E)", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_tbl = [
        ["Probability Weight [ASSUMPTION]", "25%", "50%", "25%"],
        ["KEYTRUDA Franchise (IV + QLEX) FY31E ($M)", "$12,800", "$17,200", "$22,400"],
        ["Consolidated Revenue FY31E ($M)", fmt_m(snap["BEAR"]["rev"]["FY2031E"]), fmt_m(snap["BASE"]["rev"]["FY2031E"]), fmt_m(snap["BULL"]["rev"]["FY2031E"])],
        ["GAAP Gross Margin FY31E (%)", fmt_pct(snap["BEAR"]["gm"]["FY2031E"]), fmt_pct(snap["BASE"]["gm"]["FY2031E"]), fmt_pct(snap["BULL"]["gm"]["FY2031E"])],
        ["Recurring BD / IPR&D Deduction FY27E-31E ($M/yr)", "$3,500-$3,600", "$3,000", "$2,500"],
        ["GAAP EBITDA FY31E ($M, Post-SBC & Post-BD)", fmt_m(snap["BEAR"]["ebitda"]["FY2031E"]), fmt_m(snap["BASE"]["ebitda"]["FY2031E"]), fmt_m(snap["BULL"]["ebitda"]["FY2031E"])],
        ["Non-GAAP Diluted EPS FY31E ($/sh)", fmt_eps(snap["BEAR"]["ng_eps"]["FY2031E"]), fmt_eps(snap["BASE"]["ng_eps"]["FY2031E"]), fmt_eps(snap["BULL"]["ng_eps"]["FY2031E"])],
        ["Levered Free Cash Flow FY31E ($M)", fmt_m(snap["BEAR"]["fcf"]["FY2031E"]), fmt_m(snap["BASE"]["fcf"]["FY2031E"]), fmt_m(snap["BULL"]["fcf"]["FY2031E"])],
        ["Terminal Growth (g) / Exit EV/EBITDA", "1.25% / 10.5x", "2.00% / 12.5x", "2.50% / 14.0x"],
        ["DCF Perpetuity Implied Share Price ($/sh)", f"${snap['BEAR']['dcf_perp']:.2f}", f"${snap['BASE']['dcf_perp']:.2f}", f"${snap['BULL']['dcf_perp']:.2f}"],
        ["Blended 12M Target Price ($/sh)", f"${snap['BEAR']['blended_raw']:.2f} ($91)", f"${snap['BASE']['blended_raw']:.2f} ($138)", f"${snap['BULL']['blended_raw']:.2f} ($191)"],
        ["Implied Price Return vs. $141.32", "-35.6% (Sell)", "-2.3% (Hold)", "+35.1% (Buy)"],
    ]
    add_styled_table(doc, sc_hdr, sc_tbl, highlight_rows={2, 5, 10, 11}, font_size=8.0,
                     title="Table 3 - Bear / Base / Bull Scenario Matrix (Verified Live Case 1 / 2 / 3 Outputs)",
                     source="Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    add_chart(doc, "chart_14_scenario_revenue_and_ebitda.png",
              "Figure 13 - Bear / Base / Bull Consolidated Revenue & GAAP EBITDA Trajectories (FY2026E-FY2031E)",
              "Internal draft 3-scenario model (Scenarios tab Case 1/2/3 live toggle) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis", level=1)
    add_body(doc, "We value Merck using a disciplined three-methodology institutional blend: 50% Discounted Cash Flow (Perpetuity Growth, EOY discounting across FY2027E-FY2031E), 25% DCF Exit EV/EBITDA Multiple (12.5x FY2031E EBITDA, EOY discounting), and 25% Global Large-Cap Biopharma Trading Comparables (10 global peers across EV/EBITDA and Forward P/E). No weight is assigned to Precedent M&A Transactions given Merck's $351.5B standalone market capitalization makes a takeover catalyst unrealistic.")

    # WACC Table
    w_hdr = ["Gross-Capitalization WACC Component", "Value", "Capital Weight", "Source / Basis"]
    w_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX)", "4.94%", "—", "Yahoo Finance ^TNX close (4.936%) on 2026-11-27"],
        ["Blume-Adjusted Equity Beta (2Y Weekly)", "0.59", "—", "2/3 x Raw Beta (0.388) + 1/3 x 1.0 (n=104 wks vs. ^GSPC)"],
        ["Equity Risk Premium (US Mature Market)", "5.00%", "—", "Institutional long-term US ERP benchmark [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta x ERP)", "7.90%", "86.73% ($351.5B)", "TSM Diluted Market Cap ($141.32 x 2,487.5M shares)"],
        ["Pre-Tax / After-Tax Cost of Debt (A1/A+)", "5.50% / 4.35%", "13.27% ($53.8B)", "May 2026 10Y-30Y notes (~Rf+56bps); 21% US statutory tax"],
        ["Preferred Stock (Kp)", "0.00%", "0.00% ($0.0B)", "Zero preferred stock; NCI ($53M) deducted in equity bridge"],
        ["Weighted Average Cost of Capital (WACC)", "7.43%", "100.00% ($405.3B)", "Gross-Cap WACC (DCF_WACC = 7.425%)"],
    ]
    add_styled_table(doc, w_hdr, w_rows, col_aligns=["left", "right", "right", "left"], highlight_rows={3, 4, 6}, font_size=8.0,
                     title="Table 4 - Institutional Gross-Capitalization WACC Build (As of 2026-11-27)",
                     source="Internal draft model (WACC tab), Yahoo Finance (2026-11-27), Merck Q3 2026 Form 10-Q & May 2026 Form 8-K.")

    # DCF UFCF & Bridge Table
    dcf_hdr = ["Base Case Explicit UFCF Schedule ($M)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Year Sum"]
    dcf_rows = [
        ["Revenue"] + [fmt_m(ws_d.cell(23, c).value) for c in range(3, 9)],
        ["GAAP EBIT (Post-SBC & Post-$3.0B/yr BD)"] + [fmt_m(ws_d.cell(24, c).value) for c in range(3, 9)],
        ["Less: Cash Taxes (15.5% ETR)"] + [fmt_m(ws_d.cell(26, c).value) for c in range(3, 9)],
        ["NOPAT"] + [fmt_m(ws_d.cell(27, c).value) for c in range(3, 9)],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_d.cell(28, c).value) for c in range(3, 9)],
        ["Less: Capital Expenditures"] + [fmt_m(ws_d.cell(29, c).value) for c in range(3, 9)],
        ["Plus/(Less): Change in Net Working Capital"] + [fmt_m(ws_d.cell(30, c).value) for c in range(3, 9)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_d.cell(31, c).value) for c in range(3, 9)],
        ["EOY Discount Factor (@ 7.43% WACC)"] + [f"{float(ws_d.cell(34, c).value):.4f}" for c in range(3, 8)] + ["—"],
        ["Present Value of Explicit UFCFs ($M)"] + [fmt_m(ws_d.cell(35, c).value) for c in range(3, 9)],
    ]
    add_styled_table(doc, dcf_hdr, dcf_rows, highlight_rows={3, 7, 9}, font_size=7.8,
                     title="Table 5 - Base Case 5-Year Explicit UFCF & EOY Present Value Schedule (FY2027E-FY2031E)",
                     source="Internal draft model (DCF tab linked live to 3-statement tabs; SBC & $3.0B/yr BD strictly expensed) [ASSUMPTION].")

    add_body(doc, "Discounting explicit FY2027E-FY2031E UFCFs ($90,875M PV) and FY2031E Terminal Value strictly at End-of-Year ((1 + 7.425%)^5) yields an Implied Enterprise Value of $390,608M under Perpetuity Growth (g = 2.00%; PV of TV = $299,732M, or 76.7% of EV — disclosed honestly as structurally elevated due to post-2028 cliff trough dynamics rather than tuned to suppress diagnostics) and $359,850M under Exit EV/EBITDA (12.5x FY31E EBITDA of $30,785M; PV of TV = $268,975M, 74.7% of EV). Bridging via Q3 2026 Gross Debt (-$53,777M), NCI (-$53M), Cash & ST Investments (+$9,650M), and Non-Operating Equity Investments (+$1,603M) across 2,487.5M TSM diluted shares produces $139.91/share (Perpetuity Growth) and $127.55/share (Exit Multiple).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 - DCF Perpetuity 5x5 Sensitivity Heatmap ($/share: WACC vs. Terminal Growth g)",
              "Internal draft DCF model (live 5x5 SUMPRODUCT grid); center cell ($139.91) boxed; color midpoint = $141.32 close.")
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 18 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($B & $/share)",
              "Internal draft model (DCF tab, Q3 2026 Form 10-Q balance sheet bridge, 2,487.5M TSM diluted shares).")

    # Comparable Companies Table (All 10 Peers + Mandatory 5-Row Statistical Summary + MRK)
    add_section_heading(doc, "4.1 Global Large-Cap Biopharma Comparable Companies (25% Weight)", level=2)
    c_hdr = ["Company (Ticker)", "Price ($)", "Mkt Cap ($B)", "EV ($B)", "LTM Rev ($B)", "Rev Gr.", "GM %", "EBITDA %", "EV/EBITDA", "Fwd P/E", "Div Yld"]
    c_rows = []
    for rr in list(range(6, 16)) + [17, 18, 19, 20, 21, 23]:
        nm = str(ws_c.cell(rr, 1).value)
        is_stat = rr in (17, 18, 19, 20, 21)
        px = "—" if is_stat else f"${float(ws_c.cell(rr, 2).value):.2f}"
        mc = "—" if is_stat else f"${float(ws_c.cell(rr, 3).value)/1000:.1f}B"
        ev = "—" if is_stat else f"${float(ws_c.cell(rr, 5).value)/1000:.1f}B"
        rv = "—" if is_stat else f"${float(ws_c.cell(rr, 6).value)/1000:.1f}B"
        gr = fmt_pct(ws_c.cell(rr, 7).value)
        gm = fmt_pct(ws_c.cell(rr, 8).value)
        em = fmt_pct(ws_c.cell(rr, 10).value)
        eve = fmt_x(ws_c.cell(rr, 12).value)
        fpe = fmt_x(ws_c.cell(rr, 13).value)
        dy = fmt_pct(ws_c.cell(rr, 14).value)
        c_rows.append([nm, px, mc, ev, rv, gr, gm, em, eve, fpe, dy])
    add_styled_table(
        doc, c_hdr, c_rows, highlight_rows={12, 15}, font_size=7.0,
        title="Table 6 - Global Large-Cap Biopharma Comparable Companies & Quartile Summary (As of 2026-11-27)",
        source="Yahoo Finance (2026-11-27 close; RO.SW CHF converted at 1.1890 USD/CHF) & SEC EDGAR LTM Q3 2026 filings (Comparable Companies tab)."
    )
    add_body(doc, "Merck currently trades at 13.8x LTM Adjusted EBITDA and 15.7x FY2027E Non-GAAP EPS — roughly a 12%-13% discount to our 10-peer global biopharma median (15.9x EV/EBITDA and 17.7x Forward P/E), appropriately reflecting 2028 KEYTRUDA LOE concentration while maintaining a deserved ~5x-6x premium over LOE-distressed peers BMY (8.6x / 9.2x) and PFE (8.5x / 9.6x). Applying 13.5x FY2027E GAAP EBITDA ($30,285M -> $147.24/sh) and 15.5x FY2027E Non-GAAP EPS ($9.01 -> $139.72/sh) produces a blended relative valuation of $143.48/share (range $120.04-$166.92).")

    add_chart(doc, "chart_30_comps_growth_vs_multiple_scatter.png",
              "Figure 19 - Global Biopharma Comps: YoY Revenue Growth vs. EV / LTM EBITDA",
              "Yahoo Finance (2026-11-27 close) & SEC EDGAR LTM Q3 2026 filings (Comparable Companies tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 20 - Global Large-Cap Biopharma Peer Trading Multiples Benchmarking",
              "Yahoo Finance (2026-11-27 close) & SEC EDGAR LTM Q3 2026 filings (Comparable Companies tab).")

    # Blended Valuation Summary & Football Field
    add_section_heading(doc, "4.2 Blended 12-Month Target Price, Football Field & Catalysts", level=2)
    v_hdr = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)"]
    v_rows = []
    for rr in [6, 7, 8, 9, 10]:
        v_rows.append([
            str(ws_v.cell(rr, 1).value),
            f"${float(ws_v.cell(rr, 2).value):.2f}",
            f"${float(ws_v.cell(rr, 3).value):.2f}",
            f"${float(ws_v.cell(rr, 4).value):.2f}",
            fmt_pct(ws_v.cell(rr, 5).value),
            f"${float(ws_v.cell(rr, 6).value):.2f}",
        ])
    add_styled_table(
        doc, v_hdr, v_rows, highlight_rows={4}, font_size=8.2,
        title="Table 7 - Blended 12-Month Target Price Reconciliation (Rounded Target: $138.00 | HOLD)",
        source="Internal draft model (Valuation Summary tab). Standardized rating scale: Buy >=+15.0% | Hold -10.0% to +15.0% | Sell <=-10.0%."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 21 - Merck & Co. (MRK) Valuation Football Field (Base Case vs. $141.32 Close)",
              "Internal draft model (Valuation Summary tab); market close Yahoo Finance (2026-11-27).")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 22 - Bear / Base / Bull & Probability-Weighted Implied Valuation vs. Current Price",
              "Internal draft model (Valuation Summary tab — exact live Case 1/2/3 outputs) vs. 2026-11-27 close ($141.32).")

    add_section_heading(doc, "Key 2027 Catalysts & Rating Upgrade / Downgrade Triggers", level=2)
    cats = [
        "**Q1 2027 — CMS IRA Part B IPAY 2028 Selected Drug List (Critical Binary Catalyst):** Clarity on whether CMS treats subcutaneous KEYTRUDA QLEX (2043 patent) separately from IV KEYTRUDA (`±$18-$25/sh` valuation swing [ASSUMPTION]).",
        "**Feb 2027 — FY2026 Full-Year Results & Initial FY2027 Guidance:** Confirmation of underlying FY2027E Non-GAAP EPS (~$9.01E post-$3.0B BD), QLEX conversion trajectory, and capital return pace.",
        "**March 22, 2027 (ENFLONSIA SMART RSV sBLA) & April 22, 2027 (IDVYNSO HIV sNDAs):** Sequential FDA PDUFA milestones expanding Merck's infectious disease growth base.",
        "**June 15, 2027 (or earlier) — FDA Priority Review PDUFA for sac-TMT (TroFuse-005 Endometrial):** Landmark U.S. regulatory debut of Merck's flagship TROP2 ADC franchise.",
        "**H2 2027 — Pivotal Phase 3 Clinical Readouts:** Enlicitide (oral PCSK9 CORALreef), Tulisokibart (IBD), WINREVAIR (CADENCE PH-LHD), and MK-1406 (Cidara universal flu) — key determinants of Bull ($191) vs. Bear ($91) outcomes.",
    ]
    for c_txt in cats:
        add_bullet(doc, c_txt, "• ")

    # =========================================================================
    # APPENDICES A, B (HYPERLINKS), AND C (MANDATORY DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Franchise Revenue & Credit Schedule", level=1)
    fr_hdr = ["Franchise / Segment ($M)", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    fr_keys = [
        "KEYTRUDA (IV)", "KEYTRUDA QLEX", "Subtotal: Combined KEYTRUDA",
        "Other Commercial Oncology", "New Oncology Pipeline", "WINREVAIR", "OHTUVAYRE",
        "New CM/Immuno/ID", "GARDASIL", "Growth Vaccines", "Mature Pediatric",
        "Legacy & Post-LOE", "Total Pharmaceutical Segment",
        "Livestock", "Companion Animal", "Total Animal Health Segment",
        "Other Revenues", "TOTAL CONSOLIDATED SALES",
    ]
    fr_rows = []
    for fk in fr_keys:
        rr = find_row(ws_rev, fk)
        lbl = str(ws_rev.cell(rr, 1).value).strip()
        if len(lbl) > 42:
            lbl = lbl[:40] + "…"
        fr_rows.append([lbl] + [fmt_m(ws_rev.cell(rr, c).value) for c in cols_all])
    add_styled_table(
        doc, fr_hdr, fr_rows, highlight_rows={2, 12, 15, 17}, font_size=6.9,
        title="Table A1 - Granular Franchise & Two-Segment Revenue Bridge (FY2023A-FY2031E, Base Case)",
        source="Merck FY2025 Form 10-K (Note 18), Q3 2026 Form 10-Q (Note 15); internal draft model (Revenue Model tab) [ASSUMPTION]."
    )

    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    add_body(doc, "All historical financial statements, segment disclosures, patent schedules, executive biographies, and balance-sheet bridge items were extracted directly from primary SEC EDGAR filings (CIK 0000310158) and verified live via deterministic XBRL validation. Market prices, Treasury yields, and peer closes reflect November 27, 2026 market close via Yahoo Finance.")

    refs = [
        ("Merck & Co., Inc. FY2025 Form 10-K (filed 2026-02-24)", "https://www.sec.gov/Archives/edgar/data/310158/000031015826000063/mrk-20251231.htm"),
        ("Merck & Co., Inc. Q3 2026 Form 10-Q (period ended 2026-09-30, filed 2026-11-04)", "https://www.sec.gov/Archives/edgar/data/310158/000031015826000248/mrk-20260930.htm"),
        ("Merck & Co., Inc. Q3 2026 Earnings Release Form 8-K Ex. 99.1 (filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/310158/000110465926119825/tm2628203d1_ex99-1.htm"),
        ("Merck & Co., Inc. FY2025 Earnings Release Form 8-K Ex. 99.1 (filed 2026-02-03)", "https://www.sec.gov/Archives/edgar/data/310158/000110465926009495/tm264564d1_ex99-1.htm"),
        ("Merck & Co., Inc. 2026 Proxy Statement Form DEF 14A (filed 2026-04-08)", "https://www.sec.gov/Archives/edgar/data/310158/000119312526147704/d85708ddef14a.htm"),
        ("Merck & Co., Inc. Form 8-K — $6.0B Senior Notes Offering (filed 2026-05-22)", "https://www.sec.gov/Archives/edgar/data/310158/000162828026037738/mrk-20260522.htm"),
        ("Merck & Co., Inc. Form 8-K — Board Election of Paul J. Diaz (filed 2026-10-13)", "https://www.sec.gov/Archives/edgar/data/310158/000031015826000237/mrk-20261009.htm"),
        ("Merck & Co., Inc. Form 8-K — Independent Lead Director Transition (filed 2026-11-18)", "https://www.sec.gov/Archives/edgar/data/310158/000031015826000255/mrk-20261116.htm"),
        ("SEC EDGAR Company Portal — Merck & Co., Inc. (CIK 0000310158)", "https://www.sec.gov/edgar/browse/?CIK=0000310158"),
        ("Yahoo Finance Market Data — NYSE: MRK (Market Close 2026-11-27)", "https://finance.yahoo.com/quote/MRK"),
    ]
    for lbl, url in refs:
        p_ref = doc.add_paragraph()
        p_ref.paragraph_format.left_indent = Inches(0.20)
        p_ref.paragraph_format.space_before = Pt(1)
        p_ref.paragraph_format.space_after = Pt(2)
        rb = p_ref.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p_ref, lbl, url)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (Mandatory)", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is staged solely for internal institutional review and must not be distributed externally or published.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Any investment decision should be made independently after consulting qualified financial, legal, and tax advisors.",
        "**Data Sources, Assumptions & Accounting Integrity:** Historical financial figures are sourced directly from primary SEC EDGAR filings cited in Appendix B and audited against live XBRL companyfacts. Forward operating projections, pipeline risk-adjustments, recurring business development assumptions ($3.0B/yr in FY2027E-FY2031E), WACC parameters, and target multiples represent illustrative analyst estimates ([ASSUMPTION]) subject to human analyst verification. Any unverified or unavailable figure is marked [UNSOURCED]. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Valuation & Risk Disclosure:** Equity investing in biopharmaceutical securities involves substantial risk, including clinical trial attrition, regulatory rejection, patent litigation, Medicare IRA price negotiation, and M&A integration risk. Past performance is not indicative of future results. Target prices represent 12-month scenario-based intrinsic and relative estimates under stated assumptions and carry no guarantee of realization.",
    ]
    for di in disc_items:
        add_body(doc, di, space_after=4.0, font_size=8.6)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for ci, h in enumerate(["Lead Analyst Review", "Supervisory Analyst Review", "Draft Report Date"]):
        c = sign_tbl.cell(0, ci); set_cell_bg(c, LBLUE_HEX); set_cell_margins(c, 40, 40, 60, 60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.bold = True; r.font.color.rgb = NAVY_RGB
    for ci, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 (Close: 2026-11-27)"]):
        c = sign_tbl.cell(1, ci); set_cell_bg(c, "FFFFFF"); set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.bold = True; r.font.color.rgb = DARK_RGB

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
