#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional Initiation Report Assembler (.docx)
for Rheinmetall AG (XETRA: RHM.DE | Workspace Ticker: RHMG).

Integrates:
  - Task 1 prose verbatim (RHMG_Research_Document_2026-11-30.md)
  - Task 2 & 3 audited model values (RHMG_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 3 valuation synthesis (RHMG_Valuation_Analysis_2026-11-30.md) & living thesis (thesis.md)
  - Task 4 23 high-resolution 300 DPI PNG charts (reports/charts/)
  - Mandatory Disclosures & Important Disclaimers + Clickable Data Sources Appendix

Guarantees:
  - Zero raw markdown syntax (**, ##, backticks, etc.) in rendered output
  - Calibri typography throughout
  - All embedded charts capped <= 6.0 inches wide with sequential Figure 1..23 numbering
  - Prominent DRAFT — FOR INTERNAL ANALYST REVIEW ONLY banner & footer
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

REPO = Path("/home/antigravity/edipal/equity-research")
BASE = REPO / "research/companies/RHMG"
MODEL_PATH = BASE / "models/RHMG_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE / "reports/RHMG_Research_Document_2026-11-30.md"
VALUATION_MD = BASE / "reports/RHMG_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE / "thesis.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/RHMG_Initiation_Report_2026-11-30.docx"

# Institutional Color Palette
NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_BG_HEX = "F2F5F9"
ALT_ROW_HEX = "F7F9FC"
TOTAL_BG_HEX = "BDD7EE"
RED_HEX = "C00000"
GREEN_HEX = "2E7D32"
GRAY_HEX = "595959"
BORDER_HEX = "BFBFBF"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Utilities
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith("shd"):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color: str = BORDER_HEX, sz: str = "4", inside_h: bool = True, inside_v: bool = False) -> None:
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    sides = {
        "top": ("single", "8", NAVY_HEX),
        "bottom": ("single", "8", NAVY_HEX),
        "left": ("none", "0", "auto"),
        "right": ("none", "0", "auto"),
        "insideH": ("single" if inside_h else "none", sz, color),
        "insideV": ("single" if inside_v else "none", sz, color),
    }
    for side, (val, width, col) in sides.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), width)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), col)
        borders.append(el)
    tblPr.append(borders)


def set_box_borders(table, color: str = NAVY_HEX, sz: str = "8") -> None:
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "bottom", "left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    for side in ("insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_col_widths_xml(table, widths_in: list[float]) -> None:
    """Enforce exact column widths in both Microsoft Word and LibreOffice Writer."""
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag.endswith("tblW") or child.tag.endswith("tblLayout"):
            tblPr.remove(child)
    total_dxa = int(sum(widths_in) * 1440)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for w in widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(w * 1440)))
            tblGrid.append(gc)

    for row in table.rows:
        for j, w in enumerate(widths_in):
            if j < len(row.cells):
                tcPr = row.cells[j]._tc.get_or_add_tcPr()
                for child in list(tcPr):
                    if child.tag.endswith("tcW"):
                        tcPr.remove(child)
                tcW = OxmlElement("w:tcW")
                tcW.set(qn("w:w"), str(int(w * 1440)))
                tcW.set(qn("w:type"), "dxa")
                tcPr.append(tcW)


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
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


# Inline markdown tokenizer -> native Word runs (ZERO raw **, *, `, []() left)
INLINE_TOKEN_RE = re.compile(
    r"(\[[^\]]+\]\(https?://[^)]+\)"      # [text](url)
    r"|\*\*[^*]+\*\*"                      # **bold**
    r"|\*[^*\n]+\*"                        # *italic*
    r"|`[^`]+`)"                           # `code`
)


def append_rich_text(p, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB, base_bold: bool = False, base_italic: bool = False) -> None:
    """Parse inline markdown tokens into clean Calibri Word runs and clickable hyperlinks."""
    # Clean stray markdown escapes or smart sequences
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("["):
            lm = re.match(r"\[([^\]]+)\]\((https?://[^)]+)\)", tok)
            if lm:
                add_hyperlink(p, lm.group(1), lm.group(2), font_size=base_size)
        elif tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        pos = m.end()
    if pos < len(text):
        rem = text[pos:].replace("**", "").replace("`", "")
        r = p.add_run(rem)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        # Bottom navy accent rule
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    append_rich_text(p, text, base_size=size)


def add_bullet_para(doc: Document, text: str, marker: str = "• ", indent_in: float = 0.22, size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent_in)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.font.name = "Calibri"
    mr.font.size = Pt(size)
    mr.font.bold = True
    mr.font.color.rgb = NAVY_RGB
    append_rich_text(p, text, base_size=size)


def add_formatted_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2.5)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    nrows = len(rows) + 1
    ncols = len(headers)
    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    right_align_cols = right_align_cols or set(range(1, ncols))
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        is_bold = i in bold_rows or is_hl
        bg = TOTAL_BG_HEX if is_hl else (ALT_ROW_HEX if i % 2 == 1 else "FFFFFF")
        for j in range(ncols):
            val = str(rdata[j]) if j < len(rdata) else ""
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            append_rich_text(p, val, base_size=font_size, base_color=DARK_RGB, base_bold=is_bold)

    if col_widths:
        set_col_widths_xml(tbl, col_widths)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5.5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GRAY_RGB


# Sequential Figure Counter
FIG_COUNTER = 0


def add_figure(doc: Document, filename: str, title: str, source: str, width_in: float = 6.0) -> None:
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHARTS_DIR / filename
    assert img_path.exists(), f"Missing chart: {img_path}"

    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(f"Figure {FIG_COUNTER} – {title}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = GRAY_RGB


def parse_md_table(lines: list[str]) -> tuple[list[str], list[list[str]]]:
    cleaned = [ln.strip().strip("|") for ln in lines if ln.strip().startswith("|")]
    if len(cleaned) < 2:
        return [], []
    headers = [c.strip() for c in cleaned[0].split("|")]
    rows = []
    for ln in cleaned[2:]:
        cells = [c.strip() for c in ln.split("|")]
        rows.append(cells)
    return headers, rows


def render_md_section_lines(doc: Document, lines: list[str]) -> None:
    """Render markdown body lines cleanly into native Word headings, paragraphs, bullets, and tables."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].rstrip()
        s = ln.strip()
        if not s or s == "---":
            i += 1
            continue
        # Table block
        if s.startswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i])
                i += 1
            headers, rows = parse_md_table(tbl_lines)
            if headers and rows:
                # Auto right-align numeric columns
                right_cols = set()
                for c_idx in range(1, len(headers)):
                    sample = rows[0][c_idx] if c_idx < len(rows[0]) else ""
                    if re.search(r"[€$£%0-9]", sample) and len(sample) < 26:
                        right_cols.add(c_idx)
                ncols = len(headers)
                if ncols == 3:
                    widths = [1.1, 2.2, 3.4]
                elif ncols == 6:
                    widths = [1.05, 0.85, 0.85, 1.35, 1.3, 1.3]
                else:
                    widths = [6.7 / ncols] * ncols
                add_formatted_table(doc, headers, rows, col_widths=widths, right_align_cols=right_cols, font_size=7.8)
            continue
        if s.startswith("#### "):
            add_section_heading(doc, s[5:].replace("**", "").replace("`", ""), level=3)
            i += 1
            continue
        if s.startswith("### "):
            add_section_heading(doc, s[4:].replace("**", "").replace("`", ""), level=2)
            i += 1
            continue
        if s.startswith("- "):
            add_bullet_para(doc, s[2:], marker="• ", indent_in=0.22, size=9.3)
            i += 1
            continue
        if s.startswith("  - ") or ln.startswith("  - "):
            add_bullet_para(doc, s[2:], marker="◦ ", indent_in=0.40, size=9.0)
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", s)
        if m_num:
            # Handle multi-line continuation indented under numbered item
            full_txt = m_num.group(2)
            while i + 1 < n and (lines[i + 1].startswith("   ") or lines[i + 1].startswith("    ")) and not lines[i + 1].strip().startswith("-") and not lines[i + 1].strip().startswith("|"):
                i += 1
                full_txt += " " + lines[i].strip()
            add_bullet_para(doc, full_txt, marker=f"{m_num.group(1)} ", indent_in=0.26, size=9.3)
            i += 1
            continue
        # Italicized source footnote line
        if s.startswith("*Sources:") or s.startswith("*Source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            append_rich_text(p, s.strip("*"), base_size=8.0, base_color=GRAY_RGB, base_italic=True)
            i += 1
            continue
        add_body_para(doc, s)
        i += 1


# ---------------------------------------------------------------------------
# Formatters for Excel Data
# ---------------------------------------------------------------------------
def f_eur_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def f_eur_sh(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(€{abs(v):,.2f})" if v < 0 else f"€{v:,.2f}"


def f_pct(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return "N/A"
    return f"{float(v) * 100:.{dec}f}%"


def f_mult(v) -> str:
    if v is None or isinstance(v, str):
        return "NM"
    return f"{float(v):.1f}x"


# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page setup (Letter, 0.75" left/right -> 7.0" usable width; 0.65" top/bottom)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Rheinmetall AG (XETRA: RHM.DE | RHMG)  |  INITIATING COVERAGE — BUY (€1,065.00 Target)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GRAY_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GRAY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

        # First Page Footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Page 1")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.bold = True
        r1.font.color.rgb = RED_RGB

    # Base Normal Style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Key extracted scalars from model
    cur_px = float(ws_dcf["C8"].value)           # 791.10
    tgt_px = float(ws_val["B7"].value)           # 1065.00
    tgt_raw = float(ws_val["B6"].value)          # 1065.39
    ret_pct = float(ws_val["B8"].value)          # 0.3462
    div_yld = float(ws_val["E8"].value)          # 0.0148
    mcap = float(ws_dcf["C12"].value)            # 37577.23
    ev0 = float(ws_dcf["C18"].value)             # 40365.23
    wacc_v = float(ws_dcf["C19"].value)          # 0.08468
    g_v = float(ws_dcf["C20"].value)             # 0.025
    exit_m = float(ws_dcf["C21"].value)          # 11.0
    dcf_perp_px = float(ws_dcf["B56"].value)     # 1063.03
    dcf_exit_px = float(ws_dcf["C56"].value)     # 1220.09
    comps_px = float(ws_val["C14"].value)        # 915.41
    bear_px = float(ws_val["E20"].value)         # 452.04
    bull_px = float(ws_val["E22"].value)         # 1748.24
    prob_px = float(ws_val["E23"].value)         # 1082.77

    # =====================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =====================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    c0 = b_tbl.rows[0].cells[0]
    c0.width = Inches(7.0)
    set_cell_shading(c0, RED_HEX)
    set_cell_margins(c0, top=28, bottom=28, left=70, right=70)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.bold = True
    r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    c1.width = Inches(7.0)
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=48, bottom=48, left=90, right=90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   RHEINMETALL AG (XETRA: RHM.DE | RHMG)")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13.0)
    r1a.font.bold = True
    r1a.font.color.rgb = WHITE_RGB
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(1)
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("European Aerospace & Defense  |  Non-SEC German Issuer (DAX 40 & EURO STOXX 50; IFRS in EUR)  |  Report Date: 2026-11-30 (Close: 2026-11-27)")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.0)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Small spacer
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(2)

    # Top 2-Column Split: Rating/Analyst Box (Left) + Figure 1 Stock Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    set_col_widths_xml(top_tbl, [2.85, 4.15])
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    set_cell_shading(left_c, LIGHT_BG_HEX)
    set_cell_margins(left_c, top=35, bottom=35, left=60, right=55)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=15)

    # Rating header inside left box
    lp0 = left_c.paragraphs[0]
    lp0.paragraph_format.space_after = Pt(2)
    rl0 = lp0.add_run("RATING: BUY   |   TARGET: €1,065.00")
    rl0.font.name = "Calibri"
    rl0.font.size = Pt(10.0)
    rl0.font.bold = True
    rl0.font.color.rgb = GREEN_RGB

    kv_items = [
        ("Current Price (2026-11-27):", f"€{cur_px:,.2f} (XETRA)"),
        ("12M Target Price (Rounded):", f"€{tgt_px:,.2f} (Raw €{tgt_raw:,.2f})"),
        ("Implied Price / Total Return:", f"+{ret_pct*100:.1f}% / +{(ret_pct+div_yld)*100:.1f}%"),
        ("52-Week Trading Range:", "€692.30 – €1,946.54"),
        ("Diluted Market Cap / EV:", f"€{mcap/1000:.2f}B / €{ev0/1000:.2f}B"),
        ("Diluted Shares (If-Conv.):", "47.50M (46.67M Basic)"),
        ("EUR Nominal WACC / g:", f"{wacc_v*100:.2f}% / {g_v*100:.2f}% (Exit {exit_m:.1f}x)"),
        ("Bear / Base / Bull Value:", f"€{bear_px:,.0f} / €{tgt_px:,.0f} / €{bull_px:,.0f}"),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Review Date:", "DRAFT (Internal) | 2026-11-30"),
    ]
    for k, v in kv_items:
        kp = left_c.add_paragraph()
        kp.paragraph_format.space_before = Pt(0)
        kp.paragraph_format.space_after = Pt(1.0)
        kp.paragraph_format.line_spacing = 1.02
        rk = kp.add_run(k + " ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.6)
        rk.font.bold = True
        rk.font.color.rgb = NAVY_RGB
        rv = kp.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.6)
        rv.font.color.rgb = DARK_RGB

    # Right cell: Figure 1 (sized cleanly inside 4.15" cell with zero clipping)
    global FIG_COUNTER
    FIG_COUNTER += 1
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_after = Pt(1.5)
    rr0 = rp0.add_run("Figure 1 – Rheinmetall AG (RHM.DE) 24M Stock Performance vs. DAX 40")
    rr0.font.name = "Calibri"
    rr0.font.size = Pt(8.0)
    rr0.font.bold = True
    rr0.font.color.rgb = NAVY_RGB

    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_after = Pt(1.0)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))

    rp_src = right_c.add_paragraph()
    rp_src.paragraph_format.space_after = Pt(0)
    rrs = rp_src.add_run("Source: XETRA monthly closes (Digrin/StockInvest through 2026-11-27), DAX 40, draft model.")
    rrs.font.name = "Calibri"
    rrs.font.size = Pt(6.8)
    rrs.font.italic = True
    rrs.font.color.rgb = GRAY_RGB

    # Main Headline Bar on Page 1
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hbar.autofit = False
    set_col_widths_xml(hbar, [7.0])
    hc = hbar.rows[0].cells[0]
    set_cell_shading(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=28, bottom=28, left=70, right=70)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    rh1 = hp1.add_run("INITIATING COVERAGE — BUY (€1,065.00)  |  €78B BACKLOG & PURE-PLAY DEFENSE PIVOT MISPRICED AFTER 50% RESET")
    rh1.font.name = "Calibri"
    rh1.font.size = Pt(9.0)
    rh1.font.bold = True
    rh1.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Reset Expectations Create Attractive Entry After 50% Drawdown.** Following two FY2026 sales cuts (down to ~€13.2B), -€1,698M 9M 2026 OFCF, and management's Nov 27 Hamburg CMD cut of 2030 revenue ambitions from ~€45B to €33–37B, RHM.DE fell from €1,946.54 to €791.10 (10.6x FY27E EV/EBITDA and 19.6x FY27E P/E vs. 16.5x LTM EV/EBITDA and 20.9x forward P/E peer medians). We initiate Buy with a €1,065.00 12M target (+34.6% price / +36.1% total return), modeling conservative FY30E sales of €30.6B (~7% below CMD floor) and 19.2% operating margin [ASSUMPTION].",
        "**Record €78.0B Backlog Underpins 25.3% Revenue CAGR Through FY2030E.** Continuing defense sales rose 28.8% in FY25A to €9,935M and accelerated 38.3% YoY in 9M 2026 to €8,376M, while backlog climbed 37.6% YoY to €78.0B (6.3x FY26E sales). Germany's constitutional debt-brake exemption for defense and the €150B EU SAFE loan facility (yielding €4.3B in 2026 Romanian Lynx/Naval orders) anchor multi-year conversion across all five pure-play defense divisions.",
        "**Pure-Play Defense Transformation Complete; Diversification Offsets 155mm Margin Fade.** With Naval Vessels Lürssen (NVL) closed March 1, 2026 and the binding €350M Power Systems divestiture SPA to AEQUITA closing Q4 2026, civilian ICE drag is eliminated. While we conservatively model Weapon & Ammunition margins normalizing from 29.4% (FY25A) to 24.2% (FY30E) [ASSUMPTION], high-growth Air Defence (+63% YoY, 18.5% margin), Digital Systems (€20.4B backlog), and Vehicle Systems scale lift group IFRS EBITDA from €2.09B (FY25A) to €6.96B (FY30E).",
        "**Working Capital Normalization Is the Primary Watch Item; 2.8:1 Asymmetric Skew.** Swelling inventories (€6.25B at Q3 2026) and deferred sovereign advances lifted net debt to €2.90B (1.16x LTM EBITDA); Q4 2026 milestone receipts and FY2027 deliveries are critical to restoring FCF conversion (>€2.19B FY27E levered FCF). Our 50% DCF Perpetuity (€1,063) / 25% DCF Exit (€1,220) / 25% Comps (€915) blend yields €1,065.39, corroborated by €1,082.77 probability-weighted value (Bear €452 vs. Bull €1,748).",
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, marker="■ ", indent_in=0.16, size=8.1, space_after=1.6)

    # Bottom Page 1 Summary Financial & Valuation Table (FY24A–FY28E) — single-line labels, compact padding
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdrs = ["Summary Metrics (€M, except €/sh & x)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    revs_p1 = [float(ws_is.cell(6, c).value) for c in p1_cols]
    ebitda_p1 = [float(ws_is.cell(19, c).value) for c in p1_cols]
    eps_p1 = [float(ws_is.cell(35, c).value) for c in p1_cols]
    p1_rows = [
        ["Consolidated Revenue (€M)", *[f_eur_m(v) for v in revs_p1]],
        ["Revenue YoY Growth (%)", *[f_pct(ws_is.cell(7, c).value) for c in p1_cols]],
        ["Gross Margin (%)", *[f_pct(ws_is.cell(10, c).value) for c in p1_cols]],
        ["Operating Result — Pre-PPA (€M)", *[f_eur_m(ws_is.cell(16, c).value) for c in p1_cols]],
        ["Operating Result Margin (%)", *[f_pct(ws_is.cell(17, c).value) for c in p1_cols]],
        ["IFRS EBITDA (€M)", *[f_eur_m(v) for v in ebitda_p1]],
        ["IFRS EBITDA Margin (%)", *[f_pct(ws_is.cell(20, c).value) for c in p1_cols]],
        ["Diluted EPS — Continuing Ops (€)", *[f_eur_sh(v) for v in eps_p1]],
        ["P / E (x) at €791.10", *[f"{cur_px / v:.1f}x" for v in eps_p1]],
        ["EV / Revenue (x) at €40.4B EV", *[f"{ev0 / v:.2f}x" for v in revs_p1]],
        ["EV / EBITDA (x) at €40.4B EV", *[f"{ev0 / v:.1f}x" for v in ebitda_p1]],
    ]
    p1_tbl = doc.add_table(rows=len(p1_rows) + 1, cols=6)
    p1_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    p1_tbl.autofit = False
    set_table_borders(p1_tbl)
    p1_w = [2.85, 0.83, 0.83, 0.83, 0.83, 0.83]
    set_col_widths_xml(p1_tbl, p1_w)
    set_row_header(p1_tbl.rows[0])
    set_row_cant_split(p1_tbl.rows[0])
    for j, h in enumerate(p1_hdrs):
        cell = p1_tbl.rows[0].cells[j]
        cell.width = Inches(p1_w[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=24, bottom=24, left=45, right=45)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(7.5)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB
    for i, rdata in enumerate(p1_rows):
        row = p1_tbl.rows[i + 1]
        set_row_cant_split(row)
        is_b = i in {0, 5, 7, 10}
        bg = ALT_ROW_HEX if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            cell.width = Inches(p1_w[j])
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(7.4)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB
    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(1.5)
    sp1.paragraph_format.space_after = Pt(0)
    sr1 = sp1.add_run("Source: Rheinmetall FY2025 Annual Report (IFRS 5 continuing ops), Q3 2026 Statement, RHMG_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]; SBC strictly expensed).")
    sr1.font.name = "Calibri"
    sr1.font.size = Pt(7.1)
    sr1.font.italic = True
    sr1.font.color.rgb = GRAY_RGB

    # =====================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(4)
    rn = p_toc_note.add_run("Dynamic Table of Contents (automatically populated on LibreOffice / Microsoft Word field update):")
    rn.font.name = "Calibri"
    rn.font.size = Pt(8.5)
    rn.font.italic = True
    rn.font.color.rgb = GRAY_RGB

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Static executive navigation summary table on Page 2
    nav_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "Rating box (Buy, €1,065.00), Figure 1 stock chart, 4 thesis bullets, FY24A–FY28E summary"],
        ["Section 1", "Investment Thesis, Scorecard & Risk Framework", "5 falsifiable thesis pillars, living scorecard, 12 balanced risks & disconfirming exit triggers"],
        ["Section 2", "Company 101: Business, Management & Markets", "Full Task 1 deep dive: 5 divisions, executive bios, GTM/backlog, NATO TAM/SAM/SOM, 9 peers"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–FY30E IS/CF/BS/Segments/Geographies, CapEx & WC cycle, Bear/Base/Bull scenarios"],
        ["Section 4", "Valuation Analysis & 12-Month Price Target", "8.47% EUR WACC, 5Y UFCF DCF, 5×5 heatmaps, 12-peer comps, football field & catalysts"],
        ["Appendices", "Extended Model Extracts, Sources & Disclosures", "Backlog/convertible schedules, clickable reference hyperlinks & mandatory compliance disclaimers"],
    ]
    add_formatted_table(
        doc,
        ["Report Section", "Coverage Scope", "Key Institutional Deliverables"],
        nav_rows,
        col_widths=[1.05, 2.35, 3.60],
        right_align_cols=set(),
        bold_rows=set(),
        font_size=8.3,
        caption="Report Navigation & Deliverable Architecture",
        source="RHMG Initiating Coverage Draft Package (2026-11-30).",
    )

    # =====================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK FRAMEWORK", level=1)

    add_body_para(
        doc,
        "We initiate coverage on **Rheinmetall AG (XETRA: RHM.DE | Workspace Ticker: RHMG)** with a **Buy** rating and a **12-Month Target Price of €1,065.00**, representing **+34.6% price appreciation** (+36.1% total return including a 1.5% FY2026E dividend yield) from the November 27, 2026 XETRA close of €791.10. After rallying more than +1,870% from year-end 2021 through year-end 2025, Rheinmetall endured a severe ~50% valuation reset across 2026 as two downward FY2026 revenue guidance revisions (to ~€13.2B), -€1,698M in 9M 2026 Operating Free Cash Flow, and management's November 27, 2026 Capital Markets Day cut of 2030 organic revenue targets from ~€45B to €33–37B forced a painful repricing of perfection. At 10.6x FY2027E EV/EBITDA and 19.6x FY2027E P/E, we believe the market has over-penalized temporary procurement timing friction while undervaluing €78.0B of sovereign defense backlog and a structurally superior 25.3% Base Case 5-year revenue CAGR [ASSUMPTION]."
    )

    add_section_heading(doc, "1.1 Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Multi-Year Backlog Conversion with Built-In Margin of Safety:** Rheinmetall's €78.0B backlog (as of September 30, 2026; +37.6% YoY; 2.28x 9M 2026 book-to-bill) covers 6.3 years of FY2026E revenue. Even after applying a conservative ~7% haircut below the bottom of management's freshly reset €33–37B 2030 CMD range, our Base Case models revenue scaling 3.1x from €9,935M (FY2025A) to €30,639M (FY2030E, 25.3% CAGR) and Diluted Continuing EPS compounding at 27.7% annually from €22.60 to €76.75 [ASSUMPTION].",
        "**Pillar 2 — Pure-Play Multi-Domain Defense Prime Transformation:** The December 2025 IFRS 5 reclassification and June 3, 2026 binding €350M SPA to divest civilian Power Systems to AEQUITA (closing Q4 2026) eliminate Rheinmetall's historical automotive conglomerate discount. Simultaneously, closing Naval Vessels Lürssen (NVL) on March 1, 2026 and splitting Electronic Solutions into high-growth Air Defence (+63% YoY in 9M 2026; 18.5% margin) and Digital Systems (€20.4B backlog) establish a balanced five-domain defense prime capable of sustaining 19.2% group operating margins even as 155mm ammunition margins normalize from 29.4% toward 24.2% [ASSUMPTION].",
        "**Pillar 3 — Unmatched 'Local-for-Local' European Sovereignty Moat:** Germany's 2025 constitutional debt-brake reform exempting defense outlays above 1.0% of GDP (driving German budgets from €95B in 2025 toward €184B by 2030) and the €150B EU SAFE loan facility explicitly favor EU-domiciled manufacturing. Rheinmetall's localized JVs across Germany, Spain (Expal), Romania (298 Lynx IFVs + 4 naval vessels = €4.26B SAFE wins in 2026), Italy (LRMV 50:50 JV with Leonardo), the UK (RBSL/Telford), Hungary, and the U.S. (Loc Performance) create prohibitive switching costs.",
        "**Pillar 4 — Working Capital & Cash Conversion Inflection (FY2027E–FY2030E):** 9M 2026's -€1,698M OFCF—driven by €6.25B peak inventories awaiting delayed Arminius Boxer and artillery lot acceptances—represents the single largest overhang on the stock. As delayed deliveries clear and industrial CapEx moderates from 11.0% of sales in FY2026E (€1.45B) toward 5.5% in FY2030E (€1.69B), headline levered FCF rebounds from €831M (FY26E) to €2,194M (FY27E) and €4,073M (FY30E), with structural FCF excluding customer advance swings inflecting positively to €3,311M (10.8% margin) by FY2030E [ASSUMPTION].",
        "**Pillar 5 — Compelling Valuation Discount & 2.8:1 Risk/Reward Asymmetry:** At €791.10, RHM.DE trades at 16.1x LTM EV/EBITDA (10.6x FY27E) vs. the 12-peer global defense median of 16.5x LTM EV/EBITDA—and at a massive 38%–46% discount to fast-growing European peers Saab (29.7x) and Kongsberg (25.9x)—despite delivering 2.4x peer median revenue growth and +730 bps superior EBITDA margins. Upside to our Bull Case (€1,748, +121.0%) outweighs Bear Case downside (€452, -42.9%) by 2.8-to-1.",
    ]
    for pt in pillars:
        add_bullet_para(doc, pt, marker="■ ", indent_in=0.22, size=9.2, space_after=3.2)

    # Living Thesis Scorecard Table
    sc_rows = [
        ["1. Backlog Conversion", "€13.2B FY26E → €30.6B FY30E (25.3% CAGR)", "9M26 sales €8,376M (+38.3%); €78.0B backlog", "On Track"],
        ["2. Pure-Play Portfolio & Mix", "Close €350M AEQUITA SPA; defend 19.2% FY30E OpM", "NVL closed Mar 26; 9M26 OpM +290 bps YoY to 16.0%", "Improving"],
        ["3. Cash Conversion / WC", "Reverse -€1.70B 9M OFCF; normalize DIO 295d → 205d", "Q3 Inv €6.25B; Net Debt €2.90B (1.16x EBITDA)", "Watch (Lagging)"],
        ["4. Sovereign Local-for-Local", "Capture German & €150B EU SAFE rearmament spend", "Romania €4.3B SAFE wins; Arminius slipped to 2027", "Strong (Timing)"],
        ["5. Valuation Re-Rating", "Re-rate 10.6x → 13.5x FY27E EBITDA / €1,065 target", "Nov 27 CMD reset +3.3%; >€702K insider buys", "Inflecting"],
    ]
    add_formatted_table(
        doc,
        ["Thesis Pillar", "Initiation Benchmark [ASSUMPTION]", "Current Evidence (Nov 2026)", "Trend"],
        sc_rows,
        col_widths=[1.45, 2.15, 2.35, 1.05],
        right_align_cols=set(),
        bold_rows=set(),
        font_size=8.0,
        caption="Table 1 – Living Investment Thesis Scorecard & Monitoring Framework",
        source="Rheinmetall Q3 2026 Statement (2026-11-05), CMD 2026 Presentation (2026-11-27), RHMG thesis.md.",
    )

    add_section_heading(doc, "1.2 Disconfirming Evidence & Thesis Exit Triggers", level=2)
    add_body_para(
        doc,
        "Analytical discipline demands tracking objective falsification triggers alongside bullish catalysts. We would downgrade or exit our Buy thesis if: (1) full-year FY2026 Operating Free Cash Flow remains worse than -€200M with Net Debt failing to fall below €1.8B by Q1 2027 (ex-M&A); (2) management issues a third consecutive FY2027 sales or margin cut below €15.5B / 17.5% operating margin; (3) Weapon & Ammunition operating margin breaks below 21.0% for two consecutive quarters ahead of 2028; (4) Berlin cancels or indefinitely defers the ~€20B Arminius Boxer framework; or (5) debt-funded M&A pushes Net Debt / LTM EBITDA above 2.5x, threatening Moody's Baa1 rating."
    )

    # =====================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY 101: BUSINESS, MANAGEMENT, PORTFOLIO & INDUSTRY", level=1)

    # Parse Task 1 markdown by ## headings
    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    sec_splits = re.split(r"^## (\d+\.\s+.*)$", res_text, flags=re.MULTILINE)
    # sec_splits = [preamble, hdr1, body1, hdr2, body2, ...]
    t1_sections: dict[int, tuple[str, list[str]]] = {}
    for idx in range(1, len(sec_splits), 2):
        hdr_txt = sec_splits[idx].strip()
        m_i = re.match(r"^(\d+)\.", hdr_txt)
        if m_i:
            t1_sections[int(m_i.group(1))] = (hdr_txt, sec_splits[idx + 1].splitlines())

    # Render Task 1 Sections 1–9 cleanly with embedded Task 4 charts inline
    sec_map = [
        (1, "2.1 Company Overview", None),
        (2, "2.2 Company History & Strategic Transformation", ("chart_06_strategic_transformation_timeline.png", "Rheinmetall Strategic Transformation Timeline (2021–2026)", "Rheinmetall Annual Reports FY2021–FY2025, NVL & AEQUITA Releases, CMD 2026 (2026-11-27).")),
        (3, "2.3 Management Team & Corporate Governance", None),
        (4, "2.4 Products, Services & Five-Division Architecture", ("chart_08_segment_revenue_ebit_mix_fy26_vs_fy30.png", "Portfolio Diversification: Segment Revenue & Profit Mix (FY2026E vs. FY2030E)", "RHMG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Base Case [ASSUMPTION]).")),
        (5, "2.5 Customers, Go-to-Market & Backlog Architecture", ("chart_05_backlog_and_book_to_bill.png", "Rheinmetall Backlog, Order Nomination & Book-to-Bill Ratio (FY2022A–FY2030E)", "Rheinmetall FY22–FY25 Annual Reports, Q3 2026 Statement (€78.0B backlog), RHMG_Financial_Model_2026-11-30.xlsx.")),
        (6, "2.6 Industry Overview: European Defense Supercycle", None),
        (7, "2.7 Competitive Landscape & Moat Assessment", ("chart_16_competitive_positioning_matrix.png", "Global Defense Competitive Positioning: Revenue Growth vs. EBITDA Margin", "RHMG_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance / XETRA snapshots (Nov 27–30, 2026).")),
        (8, "2.8 Market Opportunity (TAM / SAM / SOM)", ("chart_15_tam_sam_som_evolution.png", "European Defense Rearmament & Rheinmetall Addressable Market (2026E vs. 2030E)", "NATO / NuWays European Defense TAM Report (Aug 2026), German Federal Budget, RHMG_Research_Document_2026-11-30.md.")),
        (9, "2.9 Comprehensive Risk Assessment (12 Material Risks)", None),
    ]

    for sec_num, title_out, chart_spec in sec_map:
        if sec_num in t1_sections:
            add_section_heading(doc, title_out, level=2)
            render_md_section_lines(doc, t1_sections[sec_num][1])
            if chart_spec:
                add_figure(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_in=5.95)

    # =====================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Performance & IFRS 5 Continuing Operations Transition", level=2)
    add_body_para(
        doc,
        "Evaluating Rheinmetall's historical financials requires explicit separation between pre-carve-out consolidated reporting (FY2022A–FY2023A, which included ~€2.0B/yr of civilian Power Systems automotive revenue) and IFRS 5 restated continuing defense operations (FY2024A–LTM Q3 2026A and our FY2026E–FY2030E forecast). On a pure continuing-defense basis, revenue expanded +28.8% YoY in FY2025A from €7,715M to €9,935M, while Operating Result (pre-PPA and special items) grew +32.5% YoY to €1,841M (18.5% margin, +50 bps YoY) and IFRS EBITDA reached €2,090M (21.0% margin). Across 9M 2026, consolidated revenue accelerated +38.3% YoY to €8,376M (lifting LTM Q3 2026A sales to €12,254M and LTM IFRS EBITDA to €2,500M) with Operating Result jumping +68.4% YoY to €1,339M (16.0% margin vs. 13.1% in 9M 2025)."
    )
    add_figure(
        doc,
        "chart_02_revenue_and_growth.png",
        "Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25 (*FY22-23 incl. Civil Power Systems; FY24-30E IFRS 5 Continuing Defense Ops); RHMG_Financial_Model_2026-11-30.xlsx.",
        width_in=5.95,
    )

    # Full Consolidated Income Statement Table (FY22A–FY30E)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["€ Millions (IFRS)", "FY22A*", "FY23A*", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Consolidated Revenue", *[f_eur_m(ws_is.cell(6, c).value) for c in is_cols]],
        ["  YoY Growth (%)", *[f_pct(ws_is.cell(7, c).value) for c in is_cols]],
        ["Cost of Sales & Materials", *[f_eur_m(ws_is.cell(8, c).value) for c in is_cols]],
        ["Gross Profit", *[f_eur_m(ws_is.cell(9, c).value) for c in is_cols]],
        ["  Gross Margin (%)", *[f_pct(ws_is.cell(10, c).value) for c in is_cols]],
        ["Net Self-Funded R&D", *[f_eur_m(ws_is.cell(11, c).value) for c in is_cols]],
        ["SG&A & Personnel (incl. SBC)", *[f_eur_m(ws_is.cell(12, c).value) for c in is_cols]],
        ["PPA Amort. & Special Items", *[f_eur_m(ws_is.cell(13, c).value) for c in is_cols]],
        ["IFRS Operating Income (EBIT)", *[f_eur_m(ws_is.cell(14, c).value) for c in is_cols]],
        ["  IFRS EBIT Margin (%)", *[f_pct(ws_is.cell(15, c).value) for c in is_cols]],
        ["Operating Result (Pre-PPA)", *[f_eur_m(ws_is.cell(16, c).value) for c in is_cols]],
        ["  Operating Result Margin (%)", *[f_pct(ws_is.cell(17, c).value) for c in is_cols]],
        ["IFRS EBITDA (SBC Expensed)", *[f_eur_m(ws_is.cell(19, c).value) for c in is_cols]],
        ["  IFRS EBITDA Margin (%)", *[f_pct(ws_is.cell(20, c).value) for c in is_cols]],
        ["Net Financial Income / (Exp.)", *[f_eur_m(float(ws_is.cell(21, c).value) + float(ws_is.cell(22, c).value)) for c in is_cols]],
        ["Income Tax Expense", *[f_eur_m(ws_is.cell(24, c).value) for c in is_cols]],
        ["Net Income — Continuing Ops", *[f_eur_m(ws_is.cell(26, c).value) for c in is_cols]],
        ["Discontinued Ops (Power Sys.)", *[f_eur_m(ws_is.cell(27, c).value) for c in is_cols]],
        ["Less: Non-Controlling Interests", *[f_eur_m(ws_is.cell(29, c).value) for c in is_cols]],
        ["Parent Net Income (RHM AG)", *[f_eur_m(ws_is.cell(30, c).value) for c in is_cols]],
        ["Diluted Shares (M, If-Conv.)", *[f"{float(ws_is.cell(33, c).value):.2f}" for c in is_cols]],
        ["Diluted EPS — Cont. Ops (€)", *[f_eur_sh(ws_is.cell(35, c).value) for c in is_cols]],
        ["Dividend per Share (€)", *[f_eur_sh(ws_is.cell(37, c).value) for c in is_cols]],
    ]
    add_formatted_table(
        doc,
        is_hdrs,
        is_rows,
        col_widths=[1.60] + [0.54] * 10,
        right_align_cols=set(range(1, 11)),
        bold_rows={0, 3, 8, 10, 12, 16, 19, 21},
        highlight_rows={0, 12, 21},
        font_size=6.8,
        caption="Table 2 – Consolidated Income Statement (IFRS, FY2022A*–FY2030E Base Case [ASSUMPTION])",
        source="Rheinmetall Annual Reports FY22–FY25, Q3 2026 Statement, RHMG_Financial_Model_2026-11-30.xlsx (Income Statement tab). *FY22–23 include Power Systems.",
    )

    add_section_heading(doc, "3.2 Segment & Geographic Projection Assumptions (FY2026E–FY2030E)", level=2)
    add_body_para(
        doc,
        "Our Base Case builds consolidated revenue bottom-up across Rheinmetall's five continuing defense divisions effective January 1, 2026 [ASSUMPTION]: (1) **Vehicle Systems** grows from €4,992M (FY25A) to €5,851M (FY26E, +17.2%, aligned with CMD's €5.8–5.9B guide) and €12,827M (FY30E, 20.8% CAGR), supported by Puma Batch 2, Romania's 298 Lynx IFVs (€3.34B), Italian LRMV ramp, and delayed German Arminius Boxer call-offs beginning 2027; (2) **Weapon and Ammunition** expands from €3,532M (FY25A) to €4,450M (FY26E, +26.0%) and €9,502M (FY30E, 21.9% CAGR) as 155mm output scales toward 1.1M–1.5M rounds/yr across Unterlüß, Expal, Lithuania, and Bulgaria; (3) **Digital Systems** scales from €1,800M (FY25A) to €5,473M (FY30E, 24.9% CAGR) converting its €20.4B backlog across TaWAN, D-LBO, FV-014 loitering munitions, SPOCK1 satellites, and Weeze F-35 fuselages; (4) **Air Defence** leads growth at 32.7% CAGR (€704M → €2,891M) on pan-European Skyranger 30/35 C-UAS adoption; and (5) **Naval Systems (NVL)** contributes €1,150M in FY26E (10 months post-March 1 closing) scaling to €3,200M by FY30E excluding the cancelled F126 frigate program. Intersegment eliminations remain ~9.6%–10.5% of gross segment sales (-€1,549M in FY26E → -€3,254M in FY30E), reconciling to **€30,639M** in FY2030E consolidated revenue (~7% below the bottom of management's €33–37B CMD range)."
    )

    # Segment & Geography Revenue Table
    sg_cols = [4, 5, 6, 7, 8, 9, 10, 11]
    sg_hdrs = ["Segment / Geography (€M)", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    sg_rows = [
        ["Vehicle Systems", *[f_eur_m(ws_rev.cell(6, c).value) for c in sg_cols]],
        ["Weapon and Ammunition", *[f_eur_m(ws_rev.cell(7, c).value) for c in sg_cols]],
        ["Digital Systems", *[f_eur_m(ws_rev.cell(8, c).value) for c in sg_cols]],
        ["Air Defence", *[f_eur_m(ws_rev.cell(9, c).value) for c in sg_cols]],
        ["Naval Systems (NVL)", *[f_eur_m(ws_rev.cell(10, c).value) for c in sg_cols]],
        ["Gross Segment Revenue", *[f_eur_m(ws_rev.cell(12, c).value) for c in sg_cols]],
        ["Intersegment Eliminations", *[f_eur_m(ws_rev.cell(13, c).value) for c in sg_cols]],
        ["Total Consolidated Revenue", *[f_eur_m(ws_rev.cell(14, c).value) for c in sg_cols]],
        ["Germany (Domestic)", *[f_eur_m(ws_rev.cell(43, c).value) for c in sg_cols]],
        ["Rest of Europe (incl. UA/UK/RO/IT)", *[f_eur_m(ws_rev.cell(44, c).value) for c in sg_cols]],
        ["Americas (incl. U.S. Loc Perf.)", *[f_eur_m(ws_rev.cell(45, c).value) for c in sg_cols]],
        ["Asia-Pacific (incl. Australia)", *[f_eur_m(ws_rev.cell(46, c).value) for c in sg_cols]],
        ["Rest of World (MEA)", *[f_eur_m(ws_rev.cell(47, c).value) for c in sg_cols]],
        ["Total Geographic Revenue (Check=0)", *[f_eur_m(ws_rev.cell(48, c).value) for c in sg_cols]],
    ]
    add_formatted_table(
        doc,
        sg_hdrs,
        sg_rows,
        col_widths=[1.88] + [0.64] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={5, 7, 13},
        highlight_rows={7},
        font_size=7.3,
        caption="Table 3 – Continuing Defense Revenue by Operating Segment & Geography (FY2024A–FY2030E [ASSUMPTION])",
        source="Rheinmetall FY2025 Annual Report, Q3 2026 Statement, RHMG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Segment-Geography diff = 0.00).",
    )

    add_figure(
        doc,
        "chart_03_revenue_by_product_stacked_area.png",
        "Continuing Defense Revenue by Operating Segment — Stacked Area (FY2024A–FY2030E)",
        "Rheinmetall FY2025 Annual Report, Q3 2026 Statement, CMD 2026, RHMG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; pre-eliminations).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_04_revenue_by_geography_stacked_bar.png",
        "Consolidated Revenue by Geography — Stacked Bar (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, Q3 2026 Statement (41.3% Germany in 9M 2026), RHMG_Financial_Model_2026-11-30.xlsx.",
        width_in=5.95,
    )

    add_section_heading(doc, "3.3 Profitability, Operating Leverage & Margin Bridge", level=2)
    add_body_para(
        doc,
        "A core debate among institutional investors is whether Rheinmetall can sustain ~19%–20% group operating margins as wartime 155mm ammunition scarcity eases and lower-margin Naval Systems (~10.5% margin) consolidates. Our Base Case confronts this head-on [ASSUMPTION]: we explicitly model **Weapon and Ammunition** operating margin compressing by -520 bps from 29.4% (FY25A) to 24.2% (FY30E) as European competitors (KNDS, Nammo/Diehl, CSG, BAE) expand shell lines, and we model group Gross Margin easing modestly from 52.4% (FY25A) to 50.5% (FY30E). However, operating leverage across **Vehicle Systems** (11.7% → 14.2%), **Digital Systems** (12.9% → 15.5%), **Air Defence** (19.0% → 21.5%), and **Naval Systems** (10.5% → 12.5%), combined with SG&A leverage (28.7% → 27.1% of sales, keeping Stock-Based Compensation strictly expensed at 0.6% of sales) and R&D efficiency (4.6% → 4.2%), lifts **Group Operating Result Margin** from 18.5% (FY25A/FY26E) to **19.2% (FY30E)** and **IFRS EBITDA Margin** from 21.0% to **22.7%** (€6,955M FY30E EBITDA). PPA amortization & special items fade from 1.5% of sales (FY26E) to 1.0% (FY30E), driving IFRS EBIT margin from 17.0% to 18.2%."
    )
    add_figure(
        doc,
        "chart_07_segment_margin_evolution.png",
        "Segment Operating Result Margin Trajectories (FY2024A–FY2030E)",
        "Rheinmetall FY2025 Annual Report, Q3 2026 Statement, RHMG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Base Case [ASSUMPTION]).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_10_gross_and_operating_margins.png",
        "Profitability Profile: Gross, Operating Result & IFRS EBIT Margins (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, RHMG_Financial_Model_2026-11-30.xlsx (Income Statement tab).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_11_ebitda_and_margin_trajectory.png",
        "IFRS EBITDA & Margin Expansion (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, RHMG_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_13_diluted_eps_and_dps_growth.png",
        "Continuing Diluted EPS & Dividend per Share Growth (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, RHMG_Financial_Model_2026-11-30.xlsx (Income Statement tab; 27.7% 2025–2030E EPS CAGR).",
        width_in=5.95,
    )

    add_section_heading(doc, "3.4 Cash Flow Quality, CapEx Cycle & Balance Sheet Deleveraging", level=2)
    add_body_para(
        doc,
        "Cash flow quality is the decisive execution test for Rheinmetall over the next 12–18 months. In 9M 2026, Operating Free Cash Flow plunged to -€1,698M (pushing LTM Q3 2026 levered FCF to near breakeven at €20M) as Rheinmetall built inventories to €6,250M ahead of delayed vehicle and munitions acceptances while absorbing €1.10B of net M&A cash outflow for NVL and peak industrial CapEx. Consequently, Net Financial Debt swung from -€410M (net cash) at year-end FY2025 to **€2,901M** (€3,537M gross debt less €636M cash, or 1.16x LTM EBITDA) at September 30, 2026. Our Base Case explicitly models a disciplined five-year normalization [ASSUMPTION]: (1) **Peak CapEx of €1,452M (11.0% of sales) in FY2026E** (part of €7.71B cumulative 5-year CapEx across Unterlüß, Weeze, Telford, Albacete, Lithuania, and Loc Performance) tapering to 5.5% of sales by FY2030E; (2) **Inventory Days (DIO)** normalizing gradually from 295 days (FY26E) to 205 days (FY30E) and DSO from 72 to 65 days; (3) **Customer Advance Payments** moderating conservatively from 56.8% of revenue (FY25A) to 47.0% (FY26E) and 36.0% (FY30E) so late-period FCF does not rely on perpetual prepayment tailwinds; and (4) receipt of **€350M Power Systems SPA proceeds** in Q4 2026. Under these assumptions, Headline Levered FCF rebounds to €831M (FY26E), €2,194M (FY27E), and €4,073M (FY30E)—while **Structural FCF excluding customer advance swings** turns decisively positive at €268M (FY26E), €649M (FY27E), and €3,311M (10.8% margin, FY30E)—returning Rheinmetall to a net cash position of **€1,478M by year-end FY2027E** and **€8,142M by FY2030E**."
    )

    # Cash Flow & Balance Sheet Summary Table
    cf_cols = [4, 5, 6, 7, 8, 9, 10, 11]
    cf_hdrs = ["Cash Flow & Balance Sheet (€M)", "FY24A", "FY25A", "3Q26/LTM", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["Cash Flow from Operations (CFO)", *[f_eur_m(ws_cf.cell(15, c).value) for c in cf_cols]],
        ["Capital Expenditures (CapEx)", *[f_eur_m(ws_cf.cell(16, c).value) for c in cf_cols]],
        ["Headline Levered FCF (CFO + CapEx)", *[f_eur_m(ws_cf.cell(30, c).value) for c in cf_cols]],
        ["  Levered FCF Margin (%)", *[f_pct(ws_cf.cell(31, c).value) for c in cf_cols]],
        ["Structural FCF (Ex-Advance Swings)", *[f_eur_m(ws_cf.cell(33, c).value) for c in cf_cols]],
        ["  Structural FCF Margin (%)", *[f_pct(ws_cf.cell(34, c).value) for c in cf_cols]],
        ["M&A / Divestitures (Net CFI ex-CapEx)", *[f_eur_m(float(ws_cf.cell(17, c).value) + float(ws_cf.cell(18, c).value)) for c in cf_cols]],
        ["Cash & Cash Equivalents (Ending)", *[f_eur_m(ws_bs.cell(6, c).value) for c in cf_cols]],
        ["Inventories (Ending)", *[f_eur_m(ws_bs.cell(8, c).value) for c in cf_cols]],
        ["Customer Advances (Contract Liab.)", *[f_eur_m(ws_bs.cell(19, c).value) for c in cf_cols]],
        ["Total Gross Financial Debt", *[f_eur_m(ws_bs.cell(37, c).value) for c in cf_cols]],
        ["Net Financial Debt / (Net Cash)", *[f_eur_m(ws_bs.cell(38, c).value) for c in cf_cols]],
        ["Net Debt / IFRS EBITDA (x)", *[f"{float(ws_bs.cell(39, c).value):.2f}x" for c in cf_cols]],
        ["Total Equity (incl. NCI)", *[f_eur_m(ws_bs.cell(33, c).value) for c in cf_cols]],
        ["Balance Sheet Check (Assets - L&E)", *[f"{float(ws_bs.cell(35, c).value):.2f}" for c in cf_cols]],
    ]
    add_formatted_table(
        doc,
        cf_hdrs,
        cf_rows,
        col_widths=[1.96] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={0, 2, 4, 11, 14},
        highlight_rows={2, 11},
        font_size=7.2,
        caption="Table 4 – Cash Flow Quality, Working Capital & Balance Sheet Trajectory (FY2024A–FY2030E [ASSUMPTION])",
        source="Rheinmetall FY2025 Annual Report, Q3 2026 Statement, RHMG_Financial_Model_2026-11-30.xlsx (Cash Flow & Balance Sheet tabs; BS Check = 0.00 all periods).",
    )

    add_figure(
        doc,
        "chart_12_free_cash_flow_and_structural_fcf.png",
        "Cash Flow Quality: Headline Levered FCF vs. Structural FCF Ex-Customer Advances",
        "Rheinmetall Annual Reports FY22–FY25, RHMG_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; Base Case [ASSUMPTION]).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_23_capex_and_rd_intensity.png",
        "Reinvestment Cycle: Industrial CapEx & Self-Funded R&D Intensity (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, RHMG_Financial_Model_2026-11-30.xlsx (€7.7B cumulative 5Y CapEx [ASSUMPTION]).",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_25_working_capital_and_net_debt.png",
        "Balance Sheet & Working Capital Normalization (FY2022A–FY2030E)",
        "Rheinmetall Annual Reports FY22–FY25, Q3 2026 Statement (Net Debt €2.90B), RHMG_Financial_Model_2026-11-30.xlsx (Balance Sheet tab).",
        width_in=5.95,
    )

    add_section_heading(doc, "3.5 Scenario Analysis: Bear / Base / Bull Cases", level=2)
    add_body_para(
        doc,
        "To quantify execution, geopolitical, and margin dispersion transparently, our workbook operates a single Case toggle (Scenarios!B4: 1=Bear, 2=Base, 3=Bull) with verified 0.00 Balance Sheet and Cash Flow checks across all three cases. In the **Bear Case (25% probability; €452.04 implied, -42.9%)**, a 2027 Ukraine ceasefire accelerates European 155mm oversupply, German budget delays slow revenue CAGR to 15.2% (€20.1B FY30E), operating margin compresses to 15.5%, DIO remains elevated at 250 days, and terminal valuation de-rates to 2.00% g / 9.5x exit EBITDA. In the **Base Case (50% probability; €1,065.39 implied / €1,065.00 target, +34.6%)**, disciplined backlog conversion drives €30.6B FY30E revenue (25.3% CAGR, ~7% below CMD floor) and 19.2% operating margin. In the **Bull Case (25% probability; €1,748.24 implied, +121.0%)**, Rheinmetall executes near the top of its €33–37B CMD guidance (€36.9B FY30E revenue, 30.0% CAGR), sustains 21.8% operating margins, wins the U.S. Army XM30 down-select, and releases working capital faster (185 DIO, 42% customer advances). The resulting probability-weighted expected value is **€1,082.77 (+36.9%)**, corroborating our €1,065.00 blended target."
    )
    scen_rows = [
        ["Bear Case (Case 1)", "25%", "12,578", "20,134", "15.2%", "15.5%", "3,846", "€38.75", "1,391", "2.0% / 9.5x", "€452.04", "-42.9%"],
        ["Base Case (Case 2)", "50%", "13,202", "30,639", "25.3%", "19.2%", "6,955", "€76.75", "3,802", "2.5% / 11.0x", "€1,065.39", "+34.7%"],
        ["Bull Case (Case 3)", "25%", "13,476", "36,889", "30.0%", "21.8%", "9,296", "€107.88", "6,526", "3.0% / 12.5x", "€1,748.24", "+121.0%"],
        ["Prob.-Weighted EV", "100%", "13,114", "29,575", "24.4%", "18.9%", "6,763", "€75.03", "3,880", "Blended", "€1,082.77", "+36.9%"],
    ]
    add_formatted_table(
        doc,
        ["Scenario", "Prob.", "FY26E Rev", "FY30E Rev", "5Y CAGR", "FY30 OpM", "FY30 EBITDA", "FY30 EPS", "FY30 UFCF", "g / Exit", "Implied €", "Return"],
        scen_rows,
        col_widths=[1.06, 0.38, 0.56, 0.58, 0.48, 0.50, 0.58, 0.52, 0.54, 0.68, 0.60, 0.52],
        right_align_cols=set(range(1, 12)),
        bold_rows={1, 3},
        highlight_rows={3},
        font_size=6.8,
        caption="Table 5 – Full-Model Bear / Base / Bull Scenario Matrix (EUR Millions, except per-share € [ASSUMPTION])",
        source="RHMG_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; Bear/Base/Bull individually recalculated & audited at BS Check = 0.00).",
    )
    add_figure(
        doc,
        "chart_14_scenario_revenue_and_ebitda_comparison.png",
        "Scenario Analysis: Bear / Base / Bull Financial Trajectories vs. Nov 2026 CMD Band",
        "RHMG_Financial_Model_2026-11-30.xlsx (Scenarios tab); Rheinmetall CMD 2026 (€33–37B 2030 target).",
        width_in=5.95,
    )

    # =====================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_body_para(
        doc,
        "We derive our **€1,065.00 12-month target price** (exact blended €1,065.39 rounded to the nearest €5) via a disciplined three-methodology institutional framework: **50% DCF Perpetuity Growth (€1,063.03)**, **25% DCF Terminal Exit Multiple (€1,220.09)**, and **25% Trading Comparables across 12 Global Defense Primes (€915.41)**. Precedent M&A transactions are excluded (0% weight) because German national-security investment controls (*Außenwirtschaftsverordnung*) render a hostile or foreign change-of-control takeover of Rheinmetall unrealistic."
    )

    # 4.1 WACC
    add_section_heading(doc, "4.1 Cost of Capital: EUR Nominal Gross-Capitalization WACC (8.47%)", level=2)
    add_body_para(
        doc,
        "We compute a strictly currency-matched EUR nominal WACC of **8.47%** using a 3-tranche gross-capitalization structure (E + D + P, excluding Non-Controlling Interest from WACC and deducting NCI explicitly in the equity bridge). Critically, rather than relying on Rheinmetall's war-distorted 5-year trailing Yahoo beta (0.45x), we apply a normalized forward-looking raw beta of **1.05x** (Blume-adjusted **1.0335x**) against the **3.26% German 10-Year Bund yield** (Nov 25–27, 2026) and a **5.50% Eurozone ERP**, yielding an **8.94% Cost of Equity**. Pre-tax EUR cost of debt of **4.25%** reflects Moody's **Baa1 (Stable)** investment-grade spreads (~99 bps over Bund), equating to **3.04% after-tax** at our 28.5% marginal German tax rate. To avoid convertible double-counting, €243M of deep-in-the-money 2030 convertible bonds (conversion price ~€320) are included in diluted shares (47.50M) and removed from gross debt (€3,537M - €243M = €3,294M)."
    )

    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund Yield)", "Rf", "3.26%", "German 10Y Bund yield as of Nov 25–27, 2026 (Trading Economics / CaixaBank)"],
        ["Forward Raw Beta / Blume-Adjusted Beta", "β_raw / β_adj", "1.05x / 1.0335x", "Replaces distorted 0.45x 5Y war beta; Blume = 0.67×1.05 + 0.33×1.00 [ASSUMPTION]"],
        ["Eurozone / Germany Equity Risk Premium", "ERP", "5.50%", "Mature Eurozone / German equity risk premium (Damodaran benchmark)"],
        ["Cost of Equity (CAPM = Rf + β_adj × ERP)", "Ke", "8.94%", "3.26% + 1.0335 × 5.50% = 8.944% EUR nominal required equity return"],
        ["Pre-Tax / After-Tax Cost of Debt (t = 28.5%)", "Kd / Kd_at", "4.25% / 3.04%", "Bund 3.26% + ~99 bps Moody's Baa1 EUR spread; tax shield applied"],
        ["Diluted Market Cap (E) — Equity Weight", "E / (E+D+P)", "€37,577M (91.94%)", "47.50M fully diluted shares × €791.10 → weighted cost 8.22%"],
        ["Gross Non-Convertible Debt (D) — Debt Weight", "D / (E+D+P)", "€3,294M (8.06%)", "Q3 2026A €3,537M gross debt less €243M ITM 2030 convert → weighted cost 0.24%"],
        ["Preferred Stock (P) / Total Capitalization", "P / (E+D+P)", "€0M / €40,871M", "0.00% preferred weight; NCI (€680M) excluded from WACC & deducted in bridge"],
        ["EUR Nominal WACC (Named: DCF_WACC)", "WACC", "8.47%", "91.94% × 8.944% + 8.06% × 3.039% = 8.468%"],
    ]
    add_formatted_table(
        doc,
        ["WACC Component", "Symbol", "Value", "Institutional Basis & Source"],
        wacc_rows,
        col_widths=[2.15, 0.85, 1.15, 2.85],
        right_align_cols={2},
        bold_rows={3, 8},
        highlight_rows={8},
        font_size=7.6,
        caption="Table 6 – EUR Nominal Gross-Capitalization WACC Build",
        source="RHMG_Financial_Model_2026-11-30.xlsx (WACC tab), Trading Economics / CaixaBank (Nov 2026), Moody's Baa1.",
    )

    # 4.2 DCF Analysis
    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Analysis & Value Bridge", level=2)
    add_body_para(
        doc,
        "Our 5-year DCF (FY2026E–FY2030E) links live to the 3-statement model, keeps Stock-Based Compensation strictly expensed inside IFRS EBIT/UFCF, and applies conservative **End-of-Year (EOY) discounting** across both explicit cash flows (t = 1..5) and Terminal Value (t = 5.0)—conservatively reducing implied share price by ~4.1% (~€45/sh) compared to mid-year discounting. Explicit discounted UFCFs total **€9,788.5M**. Under our primary **Perpetuity Growth method (g = 2.50%, 50% target weight)**, undiscounted Terminal Value is €65,303.8M (PV €43,493.5M, implying a conservative 9.39x FY2030E EBITDA exit multiple), yielding Implied Enterprise Value of **€53,282.0M** and Equity Value of **€50,494.0M (€1,063.03/sh, +34.4%)** after deducting €3,294.0M non-convertible gross debt and €680.0M NCI and adding €636.0M spot cash and €550.0M non-operating investments (€200M LRMV JV + €350M binding AEQUITA Power Systems SPA proceeds). Under our **Exit Multiple cross-check (11.0x FY2030E EBITDA, 25% target weight)**, Implied EV reaches **€60,742.5M** and Equity Value **€57,954.5M (€1,220.09/sh, +54.2%)**, implying 3.33% perpetuity growth. **Diagnostic Disclosure:** Terminal Value represents **81.6%** of EV under Perpetuity Growth (83.9% under Exit Multiple), above the 50%–70% mature-company diagnostic benchmark. In strict adherence to valuation integrity, we do not tune WACC or operating assumptions to suppress TV%; high terminal share reflects Rheinmetall's front-loaded €7.7B industrial factory buildout and 3.1x revenue expansion through FY2030E."
    )

    # 5-Year UFCF Table
    uf_cols = [2, 3, 4, 5, 6, 7]
    uf_hdrs = ["UFCF Line Item (€M)", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Sum"]
    uf_rows = [
        ["Consolidated Revenue", *[f_eur_m(ws_dcf.cell(26, c).value) for c in uf_cols], f_eur_m(ws_dcf["H26"].value)],
        ["IFRS EBIT (SBC Expensed)", *[f_eur_m(ws_dcf.cell(28, c).value) for c in uf_cols], f_eur_m(ws_dcf["H28"].value)],
        ["Less: Cash Taxes on EBIT", *[f_eur_m(ws_dcf.cell(30, c).value) for c in uf_cols], f_eur_m(sum(float(ws_dcf.cell(30, c).value) for c in range(3, 8)))],
        ["NOPAT", *[f_eur_m(ws_dcf.cell(31, c).value) for c in uf_cols], f_eur_m(ws_dcf["H31"].value)],
        ["Plus: Total D&A (incl. PPA)", *[f_eur_m(ws_dcf.cell(32, c).value) for c in uf_cols], f_eur_m(sum(float(ws_dcf.cell(32, c).value) for c in range(3, 8)))],
        ["Less: Capital Expenditures", *[f_eur_m(ws_dcf.cell(33, c).value) for c in uf_cols], f_eur_m(sum(float(ws_dcf.cell(33, c).value) for c in range(3, 8)))],
        ["Plus/(Less): ΔNWC (incl. Adv.)", *[f_eur_m(ws_dcf.cell(34, c).value) for c in uf_cols], f_eur_m(sum(float(ws_dcf.cell(34, c).value) for c in range(3, 8)))],
        ["Unlevered Free Cash Flow", *[f_eur_m(ws_dcf.cell(35, c).value) for c in uf_cols], f_eur_m(ws_dcf["H35"].value)],
        ["  UFCF Margin (%)", *[f_pct(ws_dcf.cell(36, c).value) for c in uf_cols], f_pct(ws_dcf["H36"].value)],
        ["Discount Factor (EOY 8.47%)", "—", *[f"{float(ws_dcf.cell(39, c).value):.4f}" for c in range(3, 8)], "—"],
        ["PV of Explicit UFCFs (€M)", "—", *[f_eur_m(ws_dcf.cell(40, c).value) for c in range(3, 8)], f_eur_m(ws_dcf["H40"].value)],
    ]
    add_formatted_table(
        doc,
        uf_hdrs,
        uf_rows,
        col_widths=[1.82] + [0.74] * 7,
        right_align_cols=set(range(1, 8)),
        bold_rows={3, 7, 10},
        highlight_rows={7, 10},
        font_size=7.4,
        caption="Table 7 – Five-Year Unlevered Free Cash Flow (UFCF) Schedule (Base Case [ASSUMPTION])",
        source="RHMG_Financial_Model_2026-11-30.xlsx (DCF tab; live cross-sheet links to 3-statement model).",
    )

    add_figure(
        doc,
        "chart_29_dcf_value_bridge_waterfall.png",
        "DCF Perpetuity Enterprise-to-Equity Value Bridge (€ Billions, Base Case)",
        "RHMG_Financial_Model_2026-11-30.xlsx (DCF tab; 47.50M if-converted diluted shares).",
        width_in=5.95,
    )

    # DCF Bridge & Sensitivity Summary Table
    br_rows = [
        ["PV of Explicit 5Y UFCFs (FY26E–FY30E)", f"€{float(ws_dcf['B44'].value):,.1f}M", f"€{float(ws_dcf['C44'].value):,.1f}M"],
        ["Undiscounted Terminal Value (EOY FY30E)", f"€{float(ws_dcf['B45'].value):,.1f}M", f"€{float(ws_dcf['C45'].value):,.1f}M"],
        ["PV of Terminal Value (EOY t = 5.0)", f"€{float(ws_dcf['B46'].value):,.1f}M", f"€{float(ws_dcf['C46'].value):,.1f}M"],
        ["Implied Enterprise Value (EV)", f"€{float(ws_dcf['B47'].value):,.1f}M", f"€{float(ws_dcf['C47'].value):,.1f}M"],
        ["Terminal Value % of EV (Diagnostic Disclosure)", f"{float(ws_dcf['B48'].value)*100:.1f}%", f"{float(ws_dcf['C48'].value)*100:.1f}%"],
        ["Less: Non-Convertible Gross Debt (Q3 2026A)", "(€3,294.0M)", "(€3,294.0M)"],
        ["Less: Non-Controlling Interest (NCI — Q3 2026A)", "(€680.0M)", "(€680.0M)"],
        ["Plus: Spot Cash & Equivalents (Q3 2026A)", "€636.0M", "€636.0M"],
        ["Plus: Equity Inv. (LRMV €200M) + AEQUITA SPA (€350M)", "€550.0M", "€550.0M"],
        ["Implied Equity Value", f"€{float(ws_dcf['B54'].value):,.1f}M", f"€{float(ws_dcf['C54'].value):,.1f}M"],
        ["Fully Diluted Shares (If-Converted)", "47.500M", "47.500M"],
        ["Implied Share Price (€/share)", f_eur_sh(dcf_perp_px), f_eur_sh(dcf_exit_px)],
        ["Implied Upside vs. Current (€791.10)", f"+{(dcf_perp_px/cur_px-1)*100:.1f}%", f"+{(dcf_exit_px/cur_px-1)*100:.1f}%"],
        ["Cross-Check: Implied Exit Mult. / Implied g", f"{float(ws_dcf['B58'].value):.2f}x EBITDA", f"{float(ws_dcf['C59'].value)*100:.2f}% g"],
    ]
    add_formatted_table(
        doc,
        ["Enterprise-to-Equity Bridge Line Item", "Perpetuity Growth (g = 2.50%)", "Exit Multiple (11.0x EBITDA)"],
        br_rows,
        col_widths=[3.60, 1.70, 1.70],
        right_align_cols={1, 2},
        bold_rows={3, 9, 11, 12},
        highlight_rows={11},
        font_size=7.9,
        caption="Table 8 – DCF Enterprise-to-Equity Valuation Bridge (Base Case)",
        source="RHMG_Financial_Model_2026-11-30.xlsx (DCF tab), Q3 2026 Statement (2026-11-05), AEQUITA SPA (2026-06-03).",
    )

    # 5x5 Sensitivity Matrix Table + Heatmap
    s1_hdrs = ["WACC \\ Terminal g", "1.50%", "2.00%", "2.50% (Base)", "3.00%", "3.50%"]
    s1_rows = []
    for r in range(63, 68):
        w_lbl = f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"
        if r == 65:
            w_lbl += " (Base)"
        s1_rows.append([w_lbl] + [f_eur_sh(ws_dcf.cell(r, c).value) for c in range(3, 8)])
    add_formatted_table(
        doc,
        s1_hdrs,
        s1_rows,
        col_widths=[1.50, 1.10, 1.10, 1.10, 1.10, 1.10],
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={2},
        highlight_rows={2},
        font_size=8.0,
        caption="Table 9 – DCF Perpetuity 5×5 Sensitivity Table: Implied Share Price (€/share)",
        source="RHMG_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; center cell €1,063.03 = Base DCF exact).",
    )
    add_figure(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "DCF Perpetuity Sensitivity Analysis 5×5 Heatmap (€/share)",
        "RHMG_Financial_Model_2026-11-30.xlsx (DCF tab; center cell €1,063.03; color midpoint = €791.10 spot price).",
        width_in=5.4,
    )

    # 4.3 Comparable Companies
    add_section_heading(doc, "4.3 Comparable Company Analysis (12 Global Defense Primes)", level=2)
    add_body_para(
        doc,
        "We benchmark Rheinmetall against 12 European and U.S. defense primes converted to EUR at November 27–30, 2026 spot FX rates (EUR/USD 1.0972, GBP/EUR 1.1904, EUR/SEK 11.2301, EUR/NOK 10.7005). At €791.10, Rheinmetall trades at **16.1x LTM EV/EBITDA** (and just **10.6x FY2027E EV/EBITDA**) and **19.6x FY2027E P/E**—below the 12-peer medians of **16.5x LTM EV/EBITDA** and **20.9x forward P/E**, despite delivering 32.9% FY26E revenue growth (vs. 13.5% peer median) and 20.4% LTM EBITDA margin (vs. 13.1% peer median). Applying disciplined FY2027E multiples of **13.5x EV/EBITDA** (range 11.5x–15.5x, implying €862.78–€1,023.03–€1,183.29) and **20.0x P/E** (range 17.0x–23.0x, implying €686.61–€807.78–€928.95) yields a 50/50 blended trading comps value of **€915.41/sh** (range €774.70–€1,056.12), weighted at 25% in our target price."
    )

    comp_hdrs = ["Company (Ticker)", "Region", "Mkt Cap €M", "EV €M", "LTM Rev", "Rev Gr.", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in range(9, 21):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value).replace("Europe ", "EU "),
            f_eur_m(ws_comp.cell(r, 5).value),
            f_eur_m(ws_comp.cell(r, 6).value),
            f_eur_m(ws_comp.cell(r, 7).value),
            f_pct(ws_comp.cell(r, 8).value),
            f_pct(ws_comp.cell(r, 10).value),
            f_mult(ws_comp.cell(r, 11).value),
            f_mult(ws_comp.cell(r, 12).value),
            f_mult(ws_comp.cell(r, 13).value),
        ])
    for r, lbl in [(22, "Maximum"), (23, "75th Percentile"), (24, "Median (12-Peer)"), (25, "25th Percentile"), (26, "Minimum")]:
        comp_rows.append([
            lbl, "—", "—", "—", "—",
            f_pct(ws_comp.cell(r, 8).value),
            f_pct(ws_comp.cell(r, 10).value),
            f_mult(ws_comp.cell(r, 11).value),
            f_mult(ws_comp.cell(r, 12).value),
            f_mult(ws_comp.cell(r, 13).value),
        ])
    comp_rows.append([
        "Rheinmetall AG (RHM.DE)", "EU (DE)",
        f_eur_m(ws_comp.cell(28, 5).value),
        f_eur_m(ws_comp.cell(28, 6).value),
        f_eur_m(ws_comp.cell(28, 7).value),
        f_pct(ws_comp.cell(28, 8).value),
        f_pct(ws_comp.cell(28, 10).value),
        f_mult(ws_comp.cell(28, 11).value),
        f_mult(ws_comp.cell(28, 12).value),
        f_mult(ws_comp.cell(28, 13).value),
    ])
    add_formatted_table(
        doc,
        comp_hdrs,
        comp_rows,
        col_widths=[1.48, 0.58, 0.68, 0.68, 0.64, 0.56, 0.62, 0.56, 0.62, 0.58],
        right_align_cols={2, 3, 4, 5, 6, 7, 8, 9},
        bold_rows={14, 17},
        highlight_rows={14, 17},
        font_size=7.0,
        caption="Table 10 – Comparable Company Analysis: 12 European & U.S. Defense Primes (EUR Millions)",
        source="RHMG_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance / XETRA / Euronext live snapshots (Nov 27–30, 2026).",
    )
    add_figure(
        doc,
        "chart_30_comps_growth_vs_multiple_scatter.png",
        "Trading Comparables Regression: Revenue Growth vs. LTM EV/EBITDA",
        "RHMG_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance / XETRA snapshots (Nov 27–30, 2026).",
        width_in=5.90,
    )
    add_figure(
        doc,
        "chart_31_peer_multiples_comparison.png",
        "Global Defense Peer Multiples Benchmarking: LTM EV/EBITDA & Forward P/E",
        "RHMG_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance / XETRA snapshots (Nov 27–30, 2026).",
        width_in=5.95,
    )

    # 4.4 Valuation Reconciliation, Football Field, Catalysts & Risks
    add_section_heading(doc, "4.4 Valuation Summary, Football Field & Price Target Reconciliation", level=2)
    val_rows = [
        ["DCF — Perpetuity Growth (EOY t=1..5)", f_eur_sh(ws_val["B12"].value), f_eur_sh(ws_val["C12"].value), f_eur_sh(ws_val["D12"].value), "50.0%", f_eur_sh(ws_val["F12"].value), "WACC 8.47%, g 2.50% (±50 bps)"],
        ["DCF — Terminal Exit Multiple (EOY t=5)", f_eur_sh(ws_val["B13"].value), f_eur_sh(ws_val["C13"].value), f_eur_sh(ws_val["D13"].value), "25.0%", f_eur_sh(ws_val["F13"].value), "FY30E EBITDA × 11.0x (±1.0x / ±50bp)"],
        ["Trading Comps (12 Defense Primes)", f_eur_sh(ws_val["B14"].value), f_eur_sh(ws_val["C14"].value), f_eur_sh(ws_val["D14"].value), "25.0%", f_eur_sh(ws_val["F14"].value), "50/50 FY27E EV/EBITDA (13.5x) & P/E (20x)"],
        ["52-Week Trading Range (Reference Only)", "€692.30", "€791.10", "€1,946.54", "0.0%", "€0.00", "Historical corridor; zero weight"],
        ["Blended 12M Valuation Target (Exact)", f_eur_sh(ws_val["B16"].value), f_eur_sh(ws_val["C16"].value), f_eur_sh(ws_val["D16"].value), "100.0%", f_eur_sh(ws_val["F16"].value), "Rounded to €1,065.00 (+34.6% → BUY)"],
    ]
    add_formatted_table(
        doc,
        ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Wtd. Base", "Key Assumptions"],
        val_rows,
        col_widths=[1.85, 0.68, 0.72, 0.72, 0.55, 0.72, 1.76],
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={4},
        highlight_rows={4},
        font_size=7.4,
        caption="Table 11 – Multi-Methodology Valuation Reconciliation & 12-Month Target Price",
        source="RHMG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); XETRA close 2026-11-27 (€791.10).",
    )
    add_figure(
        doc,
        "chart_32_valuation_football_field.png",
        "Valuation Football Field: Multi-Methodology Price Target Reconciliation",
        "RHMG_Financial_Model_2026-11-30.xlsx (Valuation Summary, DCF & Comparable Companies tabs); XETRA close Nov 27, 2026.",
        width_in=5.95,
    )
    add_figure(
        doc,
        "chart_33_scenario_implied_prices.png",
        "Scenario Valuation Asymmetry: Bear / Base / Bull & Probability-Weighted Value",
        "RHMG_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs; 2.8:1 Bull/Bear skew).",
        width_in=5.90,
    )

    add_section_heading(doc, "4.5 Key Catalysts & Quantified Risks to Price Target", level=2)
    cats = [
        "**Q4 2026 / Q1 2027 — Power Systems Divestiture Closing (€350M AEQUITA SPA):** Final closing removes legacy civilian earnings volatility and delivers €350M in non-dilutive cash proceeds.",
        "**March 2027 — FY2026 Full-Year Results & Cash Conversion Proof:** Reversing 9M 2026's -€1,698M OFCF toward positive full-year levered FCF (~€831M) and guiding FY2027E revenue >=€17.0B is the primary credibility catalyst.",
        "**H1 2027 — German Arminius Boxer Contract Award (~€20B Framework):** Bundestag 25-Millionen-Euro-Vorlage approval restores Vehicle Systems momentum and unlocks upfront sovereign advance payments.",
        "**Q2–Q3 2027 — 155mm Lot Acceptance & Unterlüß Serial Ramp:** Resolution of artillery testing delays and Murcia recovery confirms Weapon & Ammunition margin resilience (>=26%–28%).",
        "**Late 2027 — U.S. Army XM30 Down-Select ($45B+ Program):** Selection of American Rheinmetall's Lynx offering (1 of 2 finalists vs. General Dynamics) represents major unmodeled Bull Case upside.",
    ]
    for c_txt in cats:
        add_bullet_para(doc, c_txt, marker="▶ ", indent_in=0.22, size=9.1, space_after=2.6)

    val_risks = [
        "**Working Capital / Advance-Payment Shock (-€120 to -€200/sh):** Persistent DIO >295 days and stalled sovereign prepayments keep net debt >€2.5B and delay multiple re-rating.",
        "**Accelerated 155mm Margin Compression (-€140 to -€210/sh):** Every -200 bps permanent cut in FY30E group EBIT margin reduces Perpetuity DCF fair value by ~€115/sh.",
        "**Ukraine Ceasefire Multiple Compression (-€150 to -€300/sh):** Geopolitical de-escalation could compress European defense multiples toward 10x–11x NTM EBITDA even as NATO restocking continues.",
        "**German Sovereign Pricing Caps (-€100 to -€180/sh):** Single-customer BAAINBw leverage (~41% of sales) following the F126 frigate cancellation could cap group operating margins below 18%.",
        "**Eurozone Sovereign Yield Spike (+100 bps WACC → -€173/sh):** A +100 bps rise in German 10Y Bund yields (WACC 8.47% → 9.47%) cuts Base Case Perpetuity DCF from €1,063.03 to €890.05/sh.",
    ]
    for rk in val_risks:
        add_bullet_para(doc, rk, marker="▲ ", indent_in=0.22, size=9.1, space_after=2.6)

    # =====================================================================
    # APPENDICES (A: MODEL EXTRACTS, B: SOURCES, C: MANDATORY DISCLOSURES)
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED MODEL EXTRACTS & BRIDGE RECONCILIATIONS", level=1)

    # Backlog & Segment Operating Result Table
    ap_cols = [4, 5, 6, 7, 8, 9, 10, 11]
    ap_hdrs = ["Segment Op. Result & Backlog (€M)", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ap_rows = [
        ["Vehicle Systems Op. Result", *[f_eur_m(ws_rev.cell(29, c).value) for c in ap_cols]],
        ["  Vehicle Systems Op. Margin", *[f_pct(ws_rev.cell(30, c).value) for c in ap_cols]],
        ["Weapon & Ammo Op. Result", *[f_eur_m(ws_rev.cell(31, c).value) for c in ap_cols]],
        ["  Weapon & Ammo Op. Margin", *[f_pct(ws_rev.cell(32, c).value) for c in ap_cols]],
        ["Digital Systems Op. Result", *[f_eur_m(ws_rev.cell(33, c).value) for c in ap_cols]],
        ["  Digital Systems Op. Margin", *[f_pct(ws_rev.cell(34, c).value) for c in ap_cols]],
        ["Air Defence Op. Result", *[f_eur_m(ws_rev.cell(35, c).value) for c in ap_cols]],
        ["  Air Defence Op. Margin", *[f_pct(ws_rev.cell(36, c).value) for c in ap_cols]],
        ["Naval Systems (NVL) Op. Result", *[f_eur_m(ws_rev.cell(37, c).value) for c in ap_cols]],
        ["  Naval Systems Op. Margin", *[f_pct(ws_rev.cell(38, c).value) for c in ap_cols]],
        ["Group Operating Result (Pre-PPA)", *[f_eur_m(ws_rev.cell(39, c).value) for c in ap_cols]],
        ["Order Nomination / Intake", *[f_eur_m(ws_rev.cell(54, c).value) for c in ap_cols]],
        ["Ending Rheinmetall Backlog", *[f_eur_m(ws_rev.cell(56, c).value) for c in ap_cols]],
        ["Book-to-Bill Ratio (x)", *[f"{float(ws_rev.cell(57, c).value):.2f}x" for c in ap_cols]],
        ["Backlog Coverage (Years Rev.)", *[f"{float(ws_rev.cell(58, c).value):.1f} yrs" for c in ap_cols]],
    ]
    add_formatted_table(
        doc,
        ap_hdrs,
        ap_rows,
        col_widths=[1.96] + [0.63] * 8,
        right_align_cols=set(range(1, 9)),
        bold_rows={10, 12},
        highlight_rows={10, 12},
        font_size=7.2,
        caption="Table A1 – Segment Operating Result, Margins & Backlog Coverage Schedule (FY2024A–FY2030E)",
        source="RHMG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; Base Case [ASSUMPTION]).",
    )

    # DCF Exit Multiple 5x5 Sensitivity Table
    s2_hdrs = ["WACC \\ Exit EV/EBITDA", "9.0x", "10.0x", "11.0x (Base)", "12.0x", "13.0x"]
    s2_rows = []
    for r in range(72, 77):
        w_lbl = f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"
        if r == 74:
            w_lbl += " (Base)"
        s2_rows.append([w_lbl] + [f_eur_sh(ws_dcf.cell(r, c).value) for c in range(3, 8)])
    add_formatted_table(
        doc,
        s2_hdrs,
        s2_rows,
        col_widths=[1.50, 1.10, 1.10, 1.10, 1.10, 1.10],
        right_align_cols={1, 2, 3, 4, 5},
        bold_rows={2},
        highlight_rows={2},
        font_size=7.9,
        caption="Table A2 – DCF Exit Multiple 5×5 Sensitivity Table: Implied Share Price (€/share)",
        source="RHMG_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; center cell €1,220.09 = Base Exit DCF exact).",
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    refs = [
        ("Rheinmetall AG — Annual Report 2025 (Published March 11, 2026):", "Consolidated IFRS Financial Statements (IFRS 5 restated continuing operations), Segment Reporting, Backlog, Convertible Bonds, Remuneration Report.", "https://www.rheinmetall.com/en/media/news-watch/news/2026/03/2026-03-11-rheinmetall-presents-annual-report-for-2025"),
        ("Rheinmetall AG — Quarterly Statement Q3 / 9M 2026 (Published November 5, 2026):", "9M 2026 Group & 5-Segment Financials, Backlog (€78.0B), OFCF (-€1,698M), Revised FY2026 Guidance (~€13.2B, ~18.5% margin).", "https://www.rheinmetall.com/en/media/news-watch/news/2026/11/2026-11-05-rheinmetall-news-quarterly-statement-q3"),
        ("Rheinmetall AG — Capital Markets Day 2026 Presentation (Hamburg, November 27, 2026):", "Revised 2030 Organic Ambition (€33–37B, ~20% margin), Segment Building Blocks, F126 & Arminius Update.", "https://www.rheinmetall.com/Rheinmetall%20Group/Investor%20Relations/Termine/Capital%20Markets%20Day/2026/Rheinmetall-CMD-2026-Presentation.pdf"),
        ("Rheinmetall AG — NVL Acquisition Closing Release (March 2, 2026):", "Closing of Naval Vessels Lürssen (NVL) effective March 1, 2026 establishing Naval Systems.", "https://www.rheinmetall.com/en/media/news-watch/news/2026/03/2026-03-02-rheinmetall-takes-over-nvl"),
        ("Rheinmetall AG — Power Systems Divestiture SPA Release (June 3, 2026):", "Binding agreement to sell civilian Power Systems division to AEQUITA for provisional €350M.", "https://www.rheinmetall.com/en/media/news-watch/news/2026/06/2026-06-03-deal-finalised-rheinmetall-divests-its-civilian-division"),
        ("Rheinmetall AG — Executive Board Overview & FY2025 Remuneration Report (Accessed November 30, 2026):", "Executive Board biographies, tenures, supervisory mandates, and §162 AktG compensation disclosures.", "https://www.rheinmetall.com/en/company/management/executive-board/executive-board-overview"),
        ("XETRA / StockInvest Market Close Data (November 27, 2026):", "RHM.DE closing price €791.10, trading range, and DAX relative session metrics.", "https://stockinvest.us/stock/RHM.DE"),
        ("Digrin Historical Price Series (Accessed November 30, 2026):", "24-month verified XETRA monthly closing prices for Rheinmetall AG (RHM.DE).", "https://www.digrin.com/stocks/detail/RHM.DE/price"),
        ("Macrotrends DAX 40 Historical Data (November 27, 2026):", "DAX 40 closing level 25,441.24 and 12-month benchmark performance.", "https://www.macrotrends.net/2595/dax-30-index-germany-historical-chart-data"),
    ]
    for idx, (label, desc, url) in enumerate(refs, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.24)
        p.paragraph_format.first_line_indent = Inches(-0.24)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.8)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.5)
        r_num.font.bold = True
        r_lbl = p.add_run(label + " ")
        r_lbl.font.name = "Calibri"
        r_lbl.font.size = Pt(8.5)
        r_lbl.font.bold = True
        r_d = p.add_run(desc + " ")
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(8.5)
        add_hyperlink(p, "[Source Link]", url, font_size=8.5)

    add_body_para(
        doc,
        "Additional cross-checked institutional & market data feeds: Yahoo Finance / Euronext peer snapshots (BA.L, HO.PA, SAF.PA, AM.PA, LDO.MI, SAAB-B.ST, HAG.DE, KOG.OL, LMT, NOC, GD, RTX as of Nov 27–30, 2026), Trading Economics / CaixaBank Research (German 10Y Bund 3.26%), Moody's Credit Opinion (Baa1 Stable, March 2025), and NuWays European Defense TAM Report (Aug 2026). Paid terminal feeds (FactSet, Bloomberg, S&P Capital IQ) are noted as subscription required where referenced.",
        size=8.2,
    )

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    disc_tbl.autofit = False
    dc = disc_tbl.rows[0].cells[0]
    dc.width = Inches(7.0)
    set_cell_shading(dc, LIGHT_BG_HEX)
    set_cell_margins(dc, top=70, bottom=70, left=95, right=95)
    set_box_borders(disc_tbl, color=NAVY_HEX, sz="8")

    disclosures = [
        ("Draft Status Notice:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions."),
        ("Not Investment Advice:", "This draft is provided strictly for informational and internal research workflow purposes. It does not constitute personalized investment advice, an offer, or a solicitation to buy, sell, or hold any security, financial instrument, or derivative. Past performance is not indicative of future results."),
        ("Data Sources, GAAP/IFRS Separation & Assumption Notice:", "Historical financial figures are sourced from Rheinmetall AG's published IFRS annual reports, quarterly statements, and capital markets presentations cited in Appendix B. Non-GAAP/Non-IFRS management KPIs (such as Rheinmetall Operating Result pre-PPA and Rheinmetall Backlog including framework agreements) are explicitly distinguished from IFRS EBIT, IFRS EBITDA, and binding IFRS order backlog. All forward financial projections, scenario paths, and valuation multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to independent human verification. Any figure that cannot be verified from a primary source is marked [UNSOURCED]."),
        ("Standardized Rating Definitions:", "Buy: >= +15.0% expected 12-month total return; Hold: -10.0% to +15.0% expected 12-month total return; Sell: <= -10.0% expected 12-month total return."),
        ("Analyst & Supervisory Review Sign-Off:", "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]   |   Supervisory Review: [SUPERVISORY REVIEW — PENDING]   |   Draft Date: 2026-11-30"),
    ]
    for idx, (hdr_d, txt_d) in enumerate(disclosures):
        dp = dc.paragraphs[0] if idx == 0 else dc.add_paragraph()
        dp.paragraph_format.space_before = Pt(0)
        dp.paragraph_format.space_after = Pt(4.0 if idx < len(disclosures) - 1 else 0)
        dp.paragraph_format.line_spacing = 1.08
        r_h = dp.add_run(hdr_d + " ")
        r_h.font.name = "Calibri"
        r_h.font.size = Pt(8.3)
        r_h.font.bold = True
        r_h.font.color.rgb = RED_RGB if idx == 0 else NAVY_RGB
        r_t = dp.add_run(txt_d)
        r_t.font.name = "Calibri"
        r_t.font.size = Pt(8.3)
        r_t.font.color.rgb = DARK_RGB

    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB) with {FIG_COUNTER} embedded figures.")


if __name__ == "__main__":
    build_docx()
