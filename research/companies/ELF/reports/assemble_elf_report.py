#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional DOCX Assembler for e.l.f. Beauty, Inc. (NYSE: ELF).
Generates: research/companies/ELF/reports/ELF_Initiation_Report_2026-11-30.docx

Integrates:
  - Task 1 prose: research/companies/ELF/reports/ELF_Research_Document_2026-11-30.md
  - Task 2 & 3 Excel model (cached LibreOffice values): research/companies/ELF/models/ELF_Financial_Model_2026-11-30.xlsx
  - Task 3 valuation narrative: research/companies/ELF/reports/ELF_Valuation_Analysis_2026-11-30.md
  - Task 4 300-DPI PNG charts (25 charts): research/companies/ELF/reports/charts/
  - Mandatory Disclosures & Important Disclaimers + Clickable SEC EDGAR Hyperlinks

Zero raw markdown syntax (#, **, `) in rendered DOCX.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
ELF_DIR = REPO_ROOT / "research" / "companies" / "ELF"
MODEL_PATH = ELF_DIR / "models" / "ELF_Financial_Model_2026-11-30.xlsx"
RES_MD = ELF_DIR / "reports" / "ELF_Research_Document_2026-11-30.md"
VAL_MD = ELF_DIR / "reports" / "ELF_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ELF_DIR / "reports" / "charts"
OUT_DOCX = ELF_DIR / "reports" / "ELF_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FA"
TOTAL_HEX = "BDD7EE"
WARN_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_SLATE = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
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


def prevent_row_split(row, is_header: bool = False) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str) -> None:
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
    sz.set(qn("w:val"), "18")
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Parse lightweight markdown bold (**text**), italic (*text*), and backticks cleanly so ZERO raw tokens remain."""
    clean = text.replace("`", "")
    # Replace only explicit LaTeX tokens (e.g. $R_f$, $K_e$, $\beta_{\text{adj}}$, $\Delta$) without ever touching currency $ amounts!
    latex_map = {
        "$R_f$": "Rf", "$\\beta_{\\text{raw}}$": "β_raw", "$\\beta_{\\text{adj}}$": "β_adj",
        "$ERP$": "ERP", "$K_e$": "Ke", "$K_d$": "Kd", "$t$": "t", "$K_{d,\\text{at}}$": "Kd_at",
        "$W_e$": "We", "$W_d$": "Wd", "$W_p$": "Wp", "$R_f + \\beta_{\\text{adj}} \\times ERP$": "Rf + β_adj × ERP",
        "$K_d \\times (1 - t)$": "Kd × (1 - t)", "$W_e K_e + W_d K_{d,\\text{at}} + W_p K_p$": "We×Ke + Wd×Kd_at + Wp×Kp",
        "$E / (E+D+P)$": "E/(E+D+P)", "$D / (E+D+P)$": "D/(E+D+P)", "$P / (E+D+P)$": "P/(E+D+P)",
        "$0.67 \\times 1.584 + 0.33 \\times 1.0$": "0.67 × 1.584 + 0.33 × 1.0",
        "$\\Delta$": "Δ", "$t - 0.5$": "t - 0.5",
    }
    for k_l, v_l in latex_map.items():
        clean = clean.replace(k_l, v_l)
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_banner(doc, text: str, hex_bg: str = NAVY_HEX, text_rgb=RGB_WHITE, font_size: float = 10.5) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.0)
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    shade_cell(cell, hex_bg)
    set_cell_margins(cell, top=65, bottom=65, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(font_size)
    r.bold = True
    r.font.color.rgb = text_rgb


def add_section_h1(doc, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.bold = True
    r.font.color.rgb = RGB_NAVY


def add_section_h2(doc, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.bold = True
    r.font.color.rgb = RGB_NAVY


def add_section_h3(doc, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.bold = True
    r.font.color.rgb = RGB_DARK


def add_body_p(doc, text: str, space_after: float = 4.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=9.5)


def add_bullet_p(doc, text: str, symbol: str = "■ ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.16)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    r_sym = p.add_run(symbol)
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(9.0)
    r_sym.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=9.3)


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    if col_widths is None:
        first_w = 2.1 if ncols >= 6 else 2.6
        rem_w = (7.0 - first_w) / max(1, ncols - 1)
        col_widths = [first_w] + [rem_w] * (ncols - 1)

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row, is_header=True)
    for ci, h_txt in enumerate(headers):
        cell = hdr_row.cells[ci]
        cell.width = Inches(col_widths[ci])
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_txt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    for ri, r_vals in enumerate(rows):
        row = tbl.rows[ri + 1]
        prevent_row_split(row, is_header=False)
        is_hl = ri in highlight_rows
        is_bld = ri in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(r_vals):
            cell = row.cells[ci]
            cell.width = Inches(col_widths[ci])
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bld
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = RGB_SLATE


class ChartTracker:
    def __init__(self):
        self.num = 0

    def embed(self, doc, filename: str, title: str, source: str, width_in: float = 5.9) -> None:
        img_path = CHART_DIR / filename
        if not img_path.is_file():
            raise FileNotFoundError(f"Missing chart PNG: {img_path}")
        self.num += 1
        cap = doc.add_paragraph()
        cap.paragraph_format.space_before = Pt(6)
        cap.paragraph_format.space_after = Pt(2)
        cap.paragraph_format.keep_with_next = True
        cr = cap.add_run(f"Figure {self.num} - e.l.f. Beauty (NYSE: ELF): {title}")
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.bold = True
        cr.font.color.rgb = RGB_NAVY

        img_p = doc.add_paragraph()
        img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_p.paragraph_format.space_before = Pt(0)
        img_p.paragraph_format.space_after = Pt(2)
        img_p.paragraph_format.keep_with_next = True
        run_img = img_p.add_run()
        run_img.add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(7)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.italic = True
        sr.font.color.rgb = RGB_SLATE


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract markdown text starting from a '## <heading_prefix>' up to the next '## '."""
    pattern = rf"^## {re.escape(heading_prefix)}.*$"
    m = re.search(pattern, md_text, flags=re.MULTILINE)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^## \d+\.", md_text[start:], flags=re.MULTILINE)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc, md_block: str) -> None:
    """Convert markdown paragraphs, headings, bullets, and tables cleanly into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            bld_rows = set()
            hl_rows = set()
            for r_idx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if len(cells) < len(hdrs):
                    cells += [""] * (len(hdrs) - len(cells))
                if cells[0].startswith("**") or "Total" in cells[0] or "Blended" in cells[0] or "Median" in cells[0]:
                    bld_rows.add(r_idx)
                if "Blended" in cells[0] or "Prob.-Weighted" in cells[0] or "Peer Median" in cells[0] or "Weighted Average Cost" in cells[0]:
                    hl_rows.add(r_idx)
                data_rows.append(cells[:len(hdrs)])
            # Compute smart column widths
            if len(hdrs) <= 5:
                cw = [1.5] + [(7.0 - 1.5) / (len(hdrs) - 1)] * (len(hdrs) - 1)
            elif len(hdrs) <= 8:
                cw = [1.85] + [(7.0 - 1.85) / (len(hdrs) - 1)] * (len(hdrs) - 1)
            else:
                cw = [1.55] + [(7.0 - 1.55) / (len(hdrs) - 1)] * (len(hdrs) - 1)
            add_styled_table(doc, hdrs, data_rows, col_widths=cw, bold_rows=bld_rows, highlight_rows=hl_rows, font_size=7.6 if len(hdrs) >= 9 else 8.0)
            continue
        if ln.startswith("#### "):
            add_section_h3(doc, ln[5:].strip())
        elif ln.startswith("### "):
            add_section_h2(doc, ln[4:].strip())
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), symbol="• ")
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), symbol="■ ")
        elif ln.startswith("*Source:"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(6)
            sr = sp.add_run(ln.strip("*"))
            sr.font.name = "Calibri"
            sr.font.size = Pt(7.8)
            sr.italic = True
            sr.font.color.rgb = RGB_SLATE
        else:
            add_body_p(doc, ln)
        i += 1


def fmt_m(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "—")
    return f"({abs(val):,.1f})" if val < 0 else f"{val:,.1f}"


def fmt_pct(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "—")
    return f"{val*100:.1f}%"


def fmt_eps(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "—")
    return f"${val:.2f}"


def fmt_mult(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "—")
    return f"{val:.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_text = RES_MD.read_text(encoding="utf-8")
    val_text = VAL_MD.read_text(encoding="utf-8")

    doc = Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" usable width), 0.65" top/bottom
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("e.l.f. Beauty, Inc. (NYSE: ELF) | Initiating Coverage — Hold | 12M Target: $106.00 | November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = RGB_SLATE

        # Running Footer with Draft Notice + Dynamic Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_SLATE
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_SLATE
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_SLATE
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = RGB_SLATE
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    charts = ChartTracker()

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    add_banner(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", hex_bg=WARN_HEX, text_rgb=RGB_RED, font_size=8.8)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(2)
    add_banner(doc, "INITIATING COVERAGE  |  e.l.f. Beauty, Inc. (NYSE: ELF)  |  November 30, 2026", hex_bg=NAVY_HEX, text_rgb=RGB_WHITE, font_size=12.0)

    # Top Tearsheet 2-Column Table: Left = Rating & Analyst Box; Right = Figure 1 Stock Chart
    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(3)
    p_gap.paragraph_format.space_after = Pt(0)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c, right_c = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    left_c.width = Inches(3.25)
    right_c.width = Inches(3.75)
    set_cell_margins(left_c, top=40, bottom=40, left=60, right=80)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)
    shade_cell(left_c, ZEBRA_HEX)

    spot_px = float(ws_val["B7"].value)
    tgt_px = float(ws_val["B9"].value)
    imp_ret = float(ws_val["B10"].value)
    rating_s = str(ws_val["B11"].value)
    mcap_v = float(ws_dcf["C14"].value)
    ev_v = float(ws_dcf["C20"].value)

    rating_lines = [
        ("Rating:", f"{rating_s}  (-10% to +15% band)", True),
        ("Price (Nov 30, 2026):", f"${spot_px:.2f}  (Nov 27: $112.98)", True),
        ("12M Price Target:", f"${tgt_px:.2f}  ({imp_ret*100:+.1f}%)", True),
        ("Bear / Base / Bull:", "$70.00 / $106.00 / $148.00", False),
        ("52-Week Range:", "$48.82 – $123.13", False),
        ("Market Cap (TSM):", f"${mcap_v:,.1f}M  (${mcap_v/1000:.2f}B)", False),
        ("Enterprise Value:", f"${ev_v:,.1f}M  (${ev_v/1000:.2f}B)", False),
        ("FY End / SEC CIK:", "March 31  /  0001600033", False),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False),
        ("Review Date / Status:", "November 30, 2026 | DRAFT", False),
    ]
    for idx_l, (k, v, bld) in enumerate(rating_lines):
        p = left_c.paragraphs[0] if idx_l == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.bold = True
        rk.font.color.rgb = RGB_NAVY
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.bold = bld
        rv.font.color.rgb = RGB_DARK

    # Figure 1 in Right Cell
    charts.num += 1
    rc_cap = right_c.paragraphs[0]
    rc_cap.paragraph_format.space_before = Pt(0)
    rc_cap.paragraph_format.space_after = Pt(1)
    r_rc = rc_cap.add_run(f"Figure {charts.num} - e.l.f. Beauty (ELF) 2-Year Share Price vs. S&P 500")
    r_rc.font.name = "Calibri"
    r_rc.font.size = Pt(8.0)
    r_rc.bold = True
    r_rc.font.color.rgb = RGB_NAVY
    rc_img = right_c.add_paragraph()
    rc_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc_img.paragraph_format.space_before = Pt(0)
    rc_img.paragraph_format.space_after = Pt(1)
    rc_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.25))
    rc_src = right_c.add_paragraph()
    rc_src.paragraph_format.space_before = Pt(0)
    rc_src.paragraph_format.space_after = Pt(0)
    r_rs = rc_src.add_run("Source: Yahoo Finance (yfinance) daily closes through Nov 30, 2026.")
    r_rs.font.name = "Calibri"
    r_rs.font.size = Pt(7.0)
    r_rs.italic = True
    r_rs.font.color.rgb = RGB_SLATE

    # Thesis Headline Section Bar
    p_sp2 = doc.add_paragraph()
    p_sp2.paragraph_format.space_before = Pt(2)
    p_sp2.paragraph_format.space_after = Pt(2)
    add_banner(doc, "INITIATING COVERAGE — HOLD  |  RHODE & INTERNATIONAL GROWTH PRICED IN; SBC DISCIPLINE & CORE DECELERATION CAP UPSIDE", hex_bg=SUBHDR_HEX, text_rgb=RGB_NAVY, font_size=8.6)

    # 4 Quantified Page 1 Bullets (compact institutional tearsheet density)
    p1_bullets = [
        "**Initiating at Hold with $106.00 12M Target (-8.4% vs. $115.72 Spot).** Following a +137% rally off its 52-week low ($48.82) propelled by two FY2027 guidance raises ($2,003–$2,029M sales, +22%–24% YoY) and $51.7M in one-time H1 FY2027 IEEPA tariff refunds, risk/reward is balanced. Our $106.00 target blends 50% Intrinsic DCF (25% Perpetuity $74.86 + 25% Exit Multiple $131.03) and 50% Relative Comps (25% EV/FY27E Adj. EBITDA 17.0x = $111.22 + 25% Forward P/E 27.5x = $106.00), matching our probability-weighted Bear/Base/Bull value ($107.50) [ASSUMPTION].",
        "**rhode Is a Blockbuster Prestige Engine Offsetting Core U.S. Mass Deceleration.** Acquired Aug 5, 2025 for $897.5M GAAP consideration (up to $1.0B w/ earnouts), Hailey Bieber's rhode generated $293.5M in ~8M of FY2026 and lifted Sephora to 10% of FY2026 sales ($91.4M cumulative earnout FV charges). Conversely, legacy ex-rhode organic growth slowed to +2.2% (+$29.5M) in FY2026 with -$10.5M unit volume, leaving growth reliant on rhode and International (21.0% of FY26 sales, +37.9% YoY).",
        "**Strict SBC Discipline & Post-rhode Leverage Temper Multiple Expansion.** All-employee equity grants drove $86.9M (FY26A) to $93.0M (FY27E, 4.6% of sales) in SBC—widening the gap between FY27E GAAP EPS ($1.72; 67.2x P/E) and Adjusted EPS ($3.85; 30.1x P/E). Strictly expensing SBC in UFCF at 11.06% WACC / 3.00% g yields $74.86/sh Perpetuity DCF, alongside $824.6M gross debt and $98.5M contingent earnout liabilities.",
        "**Tariff Normalization & Key Catalysts.** H1 FY27's 76.9% GAAP gross margin included a non-recurring 520 bps boost from $51.7M IEEPA tariff refunds (~71.7% underlying); China manufacturing exposure keeps replacement tariff risk elevated. Upcoming catalysts: Q3 FY27 Sephora holiday sell-through (Feb 2027) and initial FY28 post-rhode organic guidance (May 2027).",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.05
        r_sym = p.add_run("■ ")
        r_sym.font.name = "Calibri"
        r_sym.font.size = Pt(8.0)
        r_sym.font.color.rgb = RGB_NAVY
        add_formatted_runs(p, b, base_size=8.1)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A–FY28E) — compact so ALL rows fit cleanly on Page 1
    p1_cols = [4, 5, 6, 8, 9]
    p1_hdrs = ["Financial & Valuation Summary ($M, except per-share)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(14, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M — SBC Expensed)"] + [fmt_m(ws_is.cell(30, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
        ["  Adjusted EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(37, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(26, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(41, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(33, c).value) for c in p1_cols],
        ["EV / Net Sales (x) | EV / Adj. EBITDA (x)"] + [f"{ev_v/ws_is.cell(5,c).value:.1f}x / {ev_v/ws_is.cell(36,c).value:.1f}x" for c in p1_cols],
        ["P / Non-GAAP Adjusted EPS (x, at $115.72)"] + [fmt_mult(spot_px / ws_is.cell(41, c).value) for c in p1_cols],
    ]
    # Compact table helper for Page 1
    p1_tbl = doc.add_table(rows=1 + len(p1_rows), cols=6)
    p1_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    p1_tbl.autofit = False
    set_table_borders(p1_tbl)
    p1_w = [2.65, 0.87, 0.87, 0.87, 0.87, 0.87]
    prevent_row_split(p1_tbl.rows[0], is_header=True)
    for ci, ht in enumerate(p1_hdrs):
        cell = p1_tbl.rows[0].cells[ci]
        cell.width = Inches(p1_w[ci])
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=28, bottom=28, left=45, right=45)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(ht)
        r.font.name = "Calibri"
        r.font.size = Pt(7.3)
        r.bold = True
        r.font.color.rgb = RGB_WHITE
    for ri, rv_list in enumerate(p1_rows):
        row = p1_tbl.rows[ri + 1]
        prevent_row_split(row)
        is_hl = ri in {5, 8}
        is_bld = ri in {0, 3, 5, 7, 8, 9}
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(rv_list):
            cell = row.cells[ci]
            cell.width = Inches(p1_w[ci])
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(7.3)
            r.bold = is_bld
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK
    p1_src = doc.add_paragraph()
    p1_src.paragraph_format.space_before = Pt(2)
    p1_src.paragraph_format.space_after = Pt(0)
    r_p1s = p1_src.add_run("Source: FY2024–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q/8-K, ELF_Financial_Model_2026-11-30.xlsx. 'A' = Actual; 'E' = Base Draft Estimate [ASSUMPTION].")
    r_p1s.font.name = "Calibri"
    r_p1s.font.size = Pt(7.0)
    r_p1s.italic = True
    r_p1s.font.color.rgb = RGB_SLATE

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(8)
    r_toc = toc_p.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_note = doc.add_paragraph()
    r_tn = toc_note.add_run("Report Navigation Overview (25 Embedded Institutional Charts | 9-Tab Live Excel Financial Model):")
    r_tn.font.name = "Calibri"
    r_tn.font.size = Pt(9.5)
    r_tn.bold = True
    r_tn.font.color.rgb = RGB_NAVY
    toc_items = [
        ("1. Investment Thesis & Key Risks", "Four core thesis pillars, disconfirming evidence, and 11 quantified risks across 4 categories."),
        ("2. Company Overview & History (Company 101)", "Business model, five-brand evolution, $897.5M rhode acquisition, and milestone timeline."),
        ("3. Management Team & Corporate Governance", "Detailed executive biographies (DEF 14A), 'One-Team' equity culture, Board independence, and ownership."),
        ("4. Products, Customers & Go-to-Market", "Brand tiering (e.l.f., Naturium, rhode), Sephora/Target/Walmart/Amazon mix, and 24% marketing engine."),
        ("5. Industry Overview, Competition & TAM", "Global beauty market sizing, U.S. mass normalization, 8 peer benchmarks, and international whitespace."),
        ("6. Financial Analysis, Projections & Scenarios", "5Y historicals + LTM Q2 FY27, projection assumptions, SBC & tariff audit, and Bear/Base/Bull scenarios."),
        ("7. Valuation Analysis", "Gross-cap WACC (11.06%), 5Y mid-year SBC-expensed DCF, 5x5 sensitivity heatmaps, peer comps, and football field."),
        ("8. Appendices, Data Sources & Mandatory Disclosures", "Extended 10-year statements, clickable SEC EDGAR hyperlinks, and draft compliance disclaimers."),
    ]
    for title_t, desc_t in toc_items:
        add_bullet_p(doc, f"**{title_t}** — {desc_t}", symbol="▸ ")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "1. INVESTMENT THESIS & KEY RISKS")
    add_section_h2(doc, "Investment Thesis: A High-Quality Multi-Brand Platform Fairly Priced for Perfection")
    add_body_p(doc, "e.l.f. Beauty, Inc. (NYSE: ELF) has executed one of the most impressive multi-year growth and brand-extension transformations in public consumer equities, scaling net sales more than 4.1x from $392.2M in FY2022 to $1,636.5M in FY2026 (+43% 4-year CAGR) and crossing $1,939.0M LTM through Q2 FY2027. Yet disciplined institutional equity research requires separating an extraordinary operational story from an asymmetric investment entry point. At **$115.72/share** (November 30, 2026)—up +137% from its 52-week low of $48.82—the equity market prices ELF at **17.6x FY2027E EV/Adjusted EBITDA**, **30.1x FY2027E Adjusted P/E**, and **67.2x FY2027E GAAP P/E**, leaving limited margin of safety against decelerating core U.S. mass cosmetics growth, recurring $93M+/yr stock-based compensation dilution, and China supply-chain tariff volatility. We initiate at **Hold** with a **$106.00** 12-month price target (**-8.4%**).")

    thesis_pillars = [
        "**Pillar 1 — rhode Is a Transformative Prestige Breakout Driving Top-Line & Mix Accretion.** Closed on August 5, 2025 for $897.5M GAAP purchase consideration ($590.1M cash + 2.58M ELF shares worth $300.3M + $7.1M initial earnout FV; up to $1.0B max), Hailey Bieber's rhode generated $293.5M in ~8 months of FY2026 and propelled Sephora to 10% of consolidated FY2026 net sales. Outperformance against contractual earnout thresholds triggered $57.6M (FY2026) and $33.8M (H1 FY2027) in non-cash contingent consideration remeasurement charges, lifting the accrued earnout liability to $98.5M. rhode's $18–$40 prestige pricing structurally elevates consolidated gross margins and opens global Sephora doors across North America and Europe.",
        "**Pillar 2 — Core Ex-rhode Organic Deceleration Limits Valuation Re-Rating.** Stripping out rhode's $293.5M FY2026 contribution reveals that e.l.f. Beauty's existing core portfolio (e.l.f. Cosmetics, Naturium, Well People, Keys Soulcare) grew only **+2.2% (+$29.5M)** in FY2026, with unit volumes contracting -$10.5M while price/mix added +$333.5M (FY2026 10-K MD&A). Having achieved 13.5% U.S. mass cosmetics market share (Nielsen xAOC), incremental domestic shelf-space gains at Target (18% of FY26 sales, down from 25% in FY24) and Walmart (13%) face natural maturation, placing heavy execution weight on International expansion (21.0% of FY26 sales, projected to reach 27.9% / $850M by FY31E) [ASSUMPTION].",
        "**Pillar 3 — Institutional SBC Discipline Exposes Wide GAAP vs. Non-GAAP Valuation Divergence.** Under e.l.f. Beauty's 'One-Team' model, all 849 full-time employees receive annual equity grants, driving SBC from $19.6M (FY22) to $86.9M (FY26, 5.3% of sales) and $91.9M LTM ($146.6M unrecognized RSU cost over 2.6 years). Adding back SBC inflates FY2027E Adjusted EBITDA ($424.3M) by +51% over GAAP EBITDA ($280.5M). Strictly expensing SBC in our 5-year Perpetuity DCF (11.06% WACC, 3.00% g) yields **$74.86/share**, creating a healthy analytical check against headline Non-GAAP trading multiples.",
        "**Pillar 4 — Tariff Volatility & Post-rhode Leverage Require Margin Vigilance.** H1 FY2027 GAAP gross margin surged +760 bps YoY to 76.9% only because of $51.7M (~520 bps) in one-time IEEPA tariff refunds following the February 20, 2026 Supreme Court ruling; underlying gross margin (~71.7%) remains vulnerable to replacement U.S. tariffs on Chinese contract manufacturing. Meanwhile, post-rhode gross debt ($824.6M carrying value at 5.5% floating SOFR rate) plus $98.5M in earnout liabilities constrain financial flexibility until FCF ($284.5M FY27E → $601.1M FY31E) deleverages the balance sheet.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, symbol="■ ")

    charts.embed(doc, "chart_05_fy26_organic_vs_rhode_bridge.png",
                 "FY2026 Net Sales Growth Bridge: Core Organic (+2.2%) vs. rhode Acquisition",
                 "FY2026 Form 10-K MD&A (p. 51, filed May 21, 2026).", width_in=5.8)

    add_section_h2(doc, "Balanced Risk Assessment (11 Key Risks Across Four Categories)")
    risk_md = parse_md_section(res_text, "9. RISK ASSESSMENT")
    render_md_block(doc, risk_md)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "2. COMPANY OVERVIEW & CORPORATE HISTORY (COMPANY 101)")
    add_section_h2(doc, "Business Description & Operating Architecture")
    render_md_block(doc, parse_md_section(res_text, "1. COMPANY OVERVIEW"))
    charts.embed(doc, "chart_03_revenue_by_channel_stacked_area.png",
                 "Revenue by Distribution Channel — Retailers vs. E-Commerce (FY2022A–FY2031E)",
                 "FY2024–FY2026 Form 10-Ks (MD&A reconciled channel bridge), internal draft model [ASSUMPTION].", width_in=5.9)
    charts.embed(doc, "chart_04_revenue_by_geography_stacked_bar.png",
                 "Revenue by Geography — United States vs. International Mix (FY2022A–FY2031E)",
                 "Audited Note 2 Geographic Disaggregation (FY2024 & FY2026 Form 10-Ks), internal draft model [ASSUMPTION].", width_in=5.9)

    add_section_h2(doc, "Corporate History & Strategic Evolution (2004–2026)")
    render_md_block(doc, parse_md_section(res_text, "2. COMPANY HISTORY"))

    add_section_h1(doc, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE")
    render_md_block(doc, parse_md_section(res_text, "3. MANAGEMENT TEAM"))

    add_section_h1(doc, "4. PRODUCTS, CUSTOMERS & GO-TO-MARKET ENGINE")
    add_section_h2(doc, "Five-Brand Product Portfolio & Price-Tier Architecture")
    render_md_block(doc, parse_md_section(res_text, "4. PRODUCTS"))
    add_section_h2(doc, "Distribution Channels, Customer Concentration & Marketing Engine")
    render_md_block(doc, parse_md_section(res_text, "5. CUSTOMERS"))
    charts.embed(doc, "chart_06_customer_concentration_shift.png",
                 "Customer Concentration Diversification (Target, Walmart, Amazon, Sephora, Ulta: FY24A–FY26A)",
                 "FY2024, FY2025, and FY2026 Form 10-Ks (Note 2 Customer Concentration).", width_in=5.8)
    charts.embed(doc, "chart_09_marketing_investment_engine.png",
                 "Marketing & Digital Reinvestment Engine ($M and % of Revenue, FY2022A–FY2031E)",
                 "FY2024–FY2026 Form 10-Ks (Item 1 / MD&A), internal draft model [ASSUMPTION].", width_in=5.9)

    add_section_h1(doc, "5. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM")
    add_section_h2(doc, "Global Beauty Industry Landscape & Structural Trends")
    render_md_block(doc, parse_md_section(res_text, "6. INDUSTRY OVERVIEW"))
    add_section_h2(doc, "Competitive Positioning & Moat Analysis")
    render_md_block(doc, parse_md_section(res_text, "7. COMPETITIVE LANDSCAPE"))
    add_section_h2(doc, "Total Addressable Market (TAM) & Multi-Year Growth Runway")
    render_md_block(doc, parse_md_section(res_text, "8. MARKET OPPORTUNITY"))

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "6. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS")

    add_section_h2(doc, "Historical Financial Performance & LTM Q2 FY2027 Trajectory")
    add_body_p(doc, "Between FY2022 and FY2026, e.l.f. Beauty scaled consolidated net sales at a **43.0% CAGR** from $392.2M to $1,636.5M, expanding GAAP gross margin by +650 bps from 64.2% to 70.7% despite persistent Section 301 tariffs on China-manufactured goods. Trailing twelve-month (LTM) revenue through Q2 FY2027 (ended September 30, 2026) reached **$1,939.0M**, fueled by $1,000.2M in H1 FY2027 net sales (+43.4% YoY) as rhode's Sephora launch and +84% e-commerce growth compounded alongside international retail expansion. Importantly, GAAP operating income dipped to $73.6M (4.5% margin) in FY2026 before rebounding to $172.1M (8.9% margin) LTM Q2 FY2027 due to two substantial non-operating / equity-related drags: **$57.6M (FY26) and $91.4M (LTM)** in non-cash rhode contingent earnout remeasurement expenses, and **$86.9M (FY26) and $91.9M (LTM)** in stock-based compensation.")

    charts.embed(doc, "chart_02_revenue_and_growth.png",
                 "Consolidated Net Sales ($M) & YoY Growth Rate (FY2022A–FY2031E)",
                 "FY2024–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q, internal draft model [ASSUMPTION].", width_in=5.9)
    charts.embed(doc, "chart_07_quarterly_revenue_trajectory.png",
                 "Quarterly Net Sales & Gross Profit Step-Change (Q1 FY2024 – Q2 FY2027)",
                 "FY2026 Form 10-K (Note 18 Quarterly Financial Summary) and Q1–Q2 FY2027 Form 10-Qs.", width_in=5.9)

    # Full Historical + Projected Income Statement Table (FY24A–FY31E)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement ($M, except EPS)", "FY24A", "FY25A", "FY26A", "LTM Q2'27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows_spec = [
        ("Net Sales (Revenue)", 5, fmt_m),
        ("  YoY Growth (%)", 6, fmt_pct),
        ("Cost of Sales", 7, fmt_m),
        ("Gross Profit (GAAP)", 8, fmt_m),
        ("  GAAP Gross Margin (%)", 9, fmt_pct),
        ("SG&A (incl. Marketing, SBC & D&A)", 10, fmt_m),
        ("  SG&A (% of Revenue)", 11, fmt_pct),
        ("Contingent Consideration FV Charge", 12, fmt_m),
        ("Operating Income (GAAP EBIT)", 14, fmt_m),
        ("  GAAP Operating Margin (%)", 15, fmt_pct),
        ("Interest Expense, Net", 16, fmt_m),
        ("Other Income / (Expense), Net", 17, fmt_m),
        ("Pre-Tax Income (EBT)", 18, fmt_m),
        ("Income Tax Provision", 19, fmt_m),
        ("Net Income (GAAP)", 21, fmt_m),
        ("GAAP Diluted EPS ($)", 26, fmt_eps),
        ("GAAP EBITDA (SBC Expensed)", 30, fmt_m),
        ("Stock-Based Compensation (Memo)", 32, fmt_m),
        ("Non-GAAP Adjusted EBITDA", 36, fmt_m),
        ("  Adjusted EBITDA Margin (%)", 37, fmt_pct),
        ("Non-GAAP Adjusted Net Income", 40, fmt_m),
        ("Non-GAAP Adjusted Diluted EPS ($)", 41, fmt_eps),
    ]
    is_tbl_rows = [[lbl] + [fn(ws_is.cell(r_i, c).value) for c in is_cols] for lbl, r_i, fn in is_rows_spec]
    add_styled_table(
        doc, is_hdrs, is_tbl_rows,
        col_widths=[1.85] + [0.572] * 9,
        bold_rows={0, 3, 8, 14, 15, 16, 18, 20, 21},
        highlight_rows={8, 18, 21},
        font_size=7.0,
        source_note="SEC Form 10-K/10-Q filings (XBRL verified); internal draft model (ELF_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].",
    )

    add_section_h2(doc, "Detailed 5-Year Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    assump_bullets = [
        "**Revenue Growth & Channel / Geographic Mix:** Our Base Case projects FY2027E net sales of **$2,020.9M (+23.5% YoY)**—squarely centered in management's twice-raised Q2 FY2027 guidance of $2,003–$2,029M (+22%–24%). Thereafter, growth moderates to +13.9% (FY28E), +11.6% (FY29E), +9.8% (FY30E), and +8.1% (FY31E), reaching **$3,052.1M (13.3% 5-year CAGR)**. E-Commerce expands at a 20.1% 5Y CAGR (from 22.8% to 30.6% of sales) and International grows at a 19.8% 5Y CAGR (from 21.0% to 27.9% of sales, or $850.5M by FY31E), while Retailers compound at 11.0% annually.",
        "**Gross Margin & Post-IEEPA Tariff Normalization:** FY2027E GAAP gross margin is modeled at **73.4%** (+270 bps YoY), reflecting the non-recurring $51.7M H1 FY2027 IEEPA tariff refund (~255 bps full-year tailwind on ~70.9% underlying margin). In FY2028E, GAAP gross margin normalizes to **71.5%** as one-time refunds roll off, then expands gradually to **72.5%** by FY2031E via higher-margin rhode and Naturium skincare mix and gradual non-China supplier diversification.",
        "**Operating Leverage, Marketing Intensity & SBC Realism:** Marketing and digital spend remains disciplined at **24.5% → 23.2% of net sales** ($495M FY27E → $708M FY31E) to defend brand heat. Total SG&A (inclusive of marketing, D&A, and SBC) leverages -850 bps from 62.5% in FY2027E to **54.0% in FY2031E** as fixed G&A and acquired intangible amortization (~$44.5M tapering to $37.4M per Q2 FY27 10-Q Note 5) scale over a $3B+ revenue base. Crucially, **SBC remains expensed** inside GAAP SG&A ($93.0M / 4.6% in FY27E → $116.0M / 3.8% in FY31E). As non-cash rhode earnout FV charges conclude ($38.8M FY27E → $10.0M FY28E → $0 FY29E+), GAAP operating margin inflects from **9.0% (FY27E)** to **18.5% (FY31E)**, while Non-GAAP Adjusted EBITDA margin rises from **21.0% ($424.3M, dead-center of $421–$427M guidance)** to **26.1% ($795.5M)**.",
        "**Cash Flow, Working Capital, Deleveraging & Buybacks:** Asset-light PP&E CapEx (~0.9%–1.1% of sales) plus ~$10M/yr in retail display/software investments keep total capital intensity near ~1.4% of sales. Working capital efficiency stabilizes near 39–41 DSO, 148–158 DIO, and 75 DPO. Levered Free Cash Flow grows from **$284.5M (14.1% margin)** in FY2027E to **$601.1M (19.7% margin)** by FY2031E—sufficient to fully fund cash settlements of the rhode earnout (~$113.5M across FY27E–FY29E), reduce gross debt from $824.6M to **$541.9M** (shifting back to net cash by FY2029E), and execute $50M–$100M/yr in share repurchases under the $500M authorization ($350M remaining).",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab, symbol="■ ")

    charts.embed(doc, "chart_08_gross_margin_and_tariff_impact.png",
                 "GAAP Gross Margin Evolution & Post-IEEPA Tariff Normalization (FY2022A–FY2031E)",
                 "FY2024–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q (MD&A), internal draft model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_10_sga_and_operating_leverage.png",
                 "Operating Leverage Pathway: SG&A Ratio vs. GAAP EBIT Margin (FY2022A–FY2031E)",
                 "SEC Form 10-K filings, internal draft model (SBC strictly expensed) [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_11_gaap_vs_adjusted_ebitda_bridge.png",
                 "GAAP EBITDA vs. Non-GAAP Adjusted EBITDA — Quantifying the SBC & Earnout Wedge",
                 "FY2024–FY2026 Form 10-Ks, Q4 FY26 & Q2 FY27 8-K Ex. 99.1, internal draft model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_12_sbc_dilution_and_margin_impact.png",
                 "Stock-Based Compensation Expense ('One-Team' Equity Program, FY2022A–FY2031E)",
                 "FY2022–FY2026 Form 10-Ks (Note 12), Q2 FY2027 Form 10-Q (Note 10), internal draft model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_13_gaap_vs_adjusted_eps.png",
                 "GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY2022A–FY2031E)",
                 "FY2024–FY2026 Form 10-Ks, Q2 FY2027 8-K Guidance ($3.82–$3.86 Adj. EPS), internal draft model [ASSUMPTION].", width_in=5.8)

    add_section_h2(doc, "Cash Flow Generation, Working Capital & Post-rhode Balance Sheet Strength")
    charts.embed(doc, "chart_14_cash_flow_and_fcf_margin.png",
                 "Cash Flow Generation: CFO, Levered FCF & FCF Margin (FY2022A–FY2031E)",
                 "FY2022–FY2026 Form 10-Ks, internal draft model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_15_working_capital_efficiency.png",
                 "Working Capital Cycle Efficiency: DIO, DPO & DSO (FY2022A–FY2031E)",
                 "FY2022–FY2026 Form 10-Ks, internal draft Balance Sheet model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_16_debt_and_deleveraging_profile.png",
                 "Balance Sheet Deleveraging Post-rhode: Gross Debt, Cash & Net Debt (FY2022A–FY2031E)",
                 "FY2022–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q (Note 7), internal draft model [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_17_rhode_earnout_liability_evolution.png",
                 "rhode Contingent Earnout Liability: Outperformance Remeasurement & Cash Settlement",
                 "Q2 FY2027 Form 10-Q (Note 4; max $200M earnout through Sep 30, 2028), internal draft model [ASSUMPTION].", width_in=5.8)

    add_section_h2(doc, "Scenario Analysis: Bear / Base / Bull Financial Trajectories")
    add_body_p(doc, "Our workbook incorporates a single live scenario control (`Scenarios!Case`, toggling `1=Bear`, `2=Base`, `3=Bull`) that drives all three financial statements and DCF projections simultaneously while maintaining exact `0.00` balance-sheet checks across all three cases. In our **Bull Case (25% probability, $148.00 target, +27.9%)**, rapid global Sephora rollout for rhode, core U.S. mass re-acceleration, and permanent tariff de-escalation drive a **17.2% 5Y revenue CAGR** ($3,625M FY31E) and **24.0% FY31E GAAP operating margin**. In our **Bear Case (25% probability, $70.00 target, -39.5%)**, replacement China tariffs compress gross margin to 68.5%, core U.S. mass cosmetics stagnates, and rhode cools post-Sephora pipeline fill, capping 5Y revenue CAGR at **8.4%** ($2,445M FY31E) and FY31E GAAP operating margin at **9.5%**.")

    charts.embed(doc, "chart_18_scenario_revenue_comparison.png",
                 "Scenario Analysis: Bear / Base / Bull Revenue Projections (FY2026A–FY2031E)",
                 "Scenarios tab of ELF_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_in=5.8)
    charts.embed(doc, "chart_19_scenario_ebit_margin_comparison.png",
                 "Scenario Analysis: Bear / Base / Bull GAAP Operating Margin (FY2026A–FY2031E)",
                 "Scenarios tab of ELF_Financial_Model_2026-11-30.xlsx (SBC strictly expensed) [ASSUMPTION].", width_in=5.8)

    # =========================================================================
    # SECTION 7: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "7. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    render_md_block(doc, parse_md_section(val_text, "1. EXECUTIVE VALUATION SUMMARY"))

    add_section_h2(doc, "Discounted Cash Flow (DCF) Analysis & Gross-Cap WACC Build")
    render_md_block(doc, parse_md_section(val_text, "3. DISCOUNTED CASH FLOW"))
    charts.embed(doc, "chart_20_wacc_and_capital_structure.png",
                 "Gross-Capitalization Structure (E + D + P) & CAPM WACC Build (11.06%)",
                 "WACC tab of ELF_Financial_Model_2026-11-30.xlsx; ^TNX & beta via yfinance (Nov 30, 2026).", width_in=5.9)
    charts.embed(doc, "chart_21_ufcf_and_pv_waterfall.png",
                 "Perpetuity DCF Enterprise-to-Equity Valuation Bridge (WACC 11.06%, g 3.00%, SBC Expensed)",
                 "DCF tab of ELF_Financial_Model_2026-11-30.xlsx (SBC strictly expensed; ASC 842 leases excluded).", width_in=5.9)
    charts.embed(doc, "chart_28_dcf_sensitivity_heatmap.png",
                 "Perpetuity DCF 2-Way Sensitivity Heatmap (5x5 WACC x Terminal g — Base Center = $74.86)",
                 "DCF tab live SUMPRODUCT sensitivity matrix (DCF!B66:G71; Spot = $115.72).", width_in=5.8)

    add_section_h2(doc, "Comparable Company Analysis (Global Beauty & High-Growth Consumer)")
    render_md_block(doc, parse_md_section(val_text, "4. COMPARABLE COMPANY ANALYSIS"))
    charts.embed(doc, "chart_22_peer_comps_multiples.png",
                 "Peer Comparable Multiples: EV/EBITDA & Forward P/E vs. e.l.f. Beauty (GAAP & Adjusted)",
                 "Comparable Companies tab (yfinance as of Nov 30, 2026); GAAP & Adjusted bases separated explicitly.", width_in=6.0)
    charts.embed(doc, "chart_23_peer_growth_vs_multiple_scatter.png",
                 "Relative Valuation vs. Growth Positioning: EV/EBITDA vs. Revenue Growth (%)",
                 "Comparable Companies tab (yfinance as of Nov 30, 2026); internal draft model.", width_in=5.8)

    add_section_h2(doc, "Valuation Reconciliation, Football Field & Catalysts")
    render_md_block(doc, parse_md_section(val_text, "5. VALUATION RECONCILIATION"))
    charts.embed(doc, "chart_32_valuation_football_field.png",
                 "Valuation Football Field & 12-Month Target Reconciliation ($106.00 Hold vs. $115.72 Spot)",
                 "Valuation Summary tab of ELF_Financial_Model_2026-11-30.xlsx (Spot $115.72; 12M Target $106.00).", width_in=6.0)
    render_md_block(doc, parse_md_section(val_text, "6. UPCOMING CATALYSTS"))

    # =========================================================================
    # SECTION 8: APPENDICES (A: MODEL TABLES, B: HYPERLINKED SOURCES, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "8. APPENDICES, DATA SOURCES & MANDATORY DISCLOSURES")

    add_section_h2(doc, "Appendix A: Extended Financial Model Extracts (Cash Flow Statement & Balance Sheet)")
    # Cash Flow Table (FY24A–FY31E)
    cf_hdrs = ["Cash Flow Statement ($M)", "FY24A", "FY25A", "FY26A", "LTM Q2'27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_spec = [
        ("Net Income (GAAP)", 6), ("Depreciation & Amortization", 7), ("Stock-Based Compensation", 8),
        ("Contingent Earnout FV (Non-Cash)", 9), ("Working Capital Changes (-ΔNWC)", 11),
        ("Operating Cash Flow (CFO)", 12), ("Capital Expenditures (PP&E)", 16),
        ("Acquisitions / Earnout Settlements", 17), ("Investing Cash Flow (CFI)", 19),
        ("Debt Issuance / (Repayment), Net", None), ("Share Repurchases", 24),
        ("Financing Cash Flow (CFF)", 26), ("Ending Cash & Equivalents", 29), ("Levered Free Cash Flow (FCF)", 33),
    ]
    cf_tbl_rows = []
    for lbl, r_i in cf_spec:
        if r_i is None:
            vals = [fmt_m((ws_cf.cell(22, c).value or 0) + (ws_cf.cell(23, c).value or 0)) for c in is_cols]
        else:
            vals = [fmt_m(ws_cf.cell(r_i, c).value) for c in is_cols]
        cf_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, cf_hdrs, cf_tbl_rows,
        col_widths=[1.85] + [0.572] * 9,
        bold_rows={5, 8, 11, 12, 13}, highlight_rows={5, 13}, font_size=7.0,
        source_note="Cash Flow Statement tab of ELF_Financial_Model_2026-11-30.xlsx (SEC Form 10-K/10-Q actuals; FY27E–FY31E [ASSUMPTION]).",
    )

    # Balance Sheet Table (FY24A–FY31E)
    bs_hdrs = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_spec = [
        ("Cash & Cash Equivalents", 6), ("Accounts Receivable, Net", 7), ("Inventory, Net", 8),
        ("Total Current Assets", 10), ("Property & Equipment, Net", 11), ("Intangible Assets, Net", 12),
        ("Goodwill", 13), ("Total Assets", 16), ("Current Debt", 19), ("Current Contingent Earnout", 20),
        ("Total Current Liabilities", 23), ("Long-Term Debt, Net", 25), ("LT Contingent Earnout", 26),
        ("Total Liabilities", 31), ("Total Stockholders' Equity", 37), ("Total Liabilities & Equity", 38),
        ("Balance Check (Must = 0.0)", 39), ("Total Gross Debt", 47), ("Net Debt / (Net Cash)", 48),
    ]
    bs_tbl_rows = [[lbl] + [fmt_m(ws_bs.cell(r_i, c).value) for c in is_cols] for lbl, r_i in bs_spec]
    add_styled_table(
        doc, bs_hdrs, bs_tbl_rows,
        col_widths=[1.85] + [0.572] * 9,
        bold_rows={3, 7, 10, 13, 14, 15, 16, 17, 18}, highlight_rows={7, 15, 16}, font_size=7.0,
        source_note="Balance Sheet tab of ELF_Financial_Model_2026-11-30.xlsx (Balance Check = 0.00 across every period and Bear/Base/Bull cases).",
    )

    # Appendix B: Clickable Data Sources & References
    add_section_h2(doc, "Appendix B: Data Sources & References (Primary SEC Filings & Market Data)")
    sec_links = [
        ("FY2026 Form 10-K (Fiscal Year Ended March 31, 2026; filed May 21, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000020/elf-20260331.htm"),
        ("Q2 FY2027 Form 10-Q (Quarter Ended September 30, 2026; filed November 5, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000050/elf-20260930.htm"),
        ("Q1 FY2027 Form 10-Q (Quarter Ended June 30, 2026; filed August 6, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000040/elf-20260630.htm"),
        ("2026 Definitive Proxy Statement DEF 14A (filed July 8, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000030/elf-20260706.htm"),
        ("Q2 FY2027 Earnings Release Form 8-K Exhibit 99.1 (filed November 4, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000048/q22027er-991.htm"),
        ("Q4 FY2026 Earnings Release Form 8-K Exhibit 99.1 (filed May 20, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000018/q42026er-991.htm"),
        ("Form 8-K — Chief Accounting Officer / Principal Accounting Officer Appointment (filed November 16, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003326000052/elf-20261112.htm"),
        ("FY2025 Form 10-K (filed May 29, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003325000016/elf-20250331.htm"),
        ("FY2024 Form 10-K (filed May 23, 2024)",
         "https://www.sec.gov/Archives/edgar/data/1600033/000160003324000020/elf-20240331.htm"),
        ("SEC EDGAR XBRL Company Facts API — CIK 0001600033 (accessed November 30, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001600033.json"),
    ]
    for title_l, url_l in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        add_hyperlink(p, title_l, url_l)

    add_bullet_p(doc, "**Market Data & Peer Financial Feeds:** Yahoo Finance (yfinance) daily price histories, 52-week ranges, peer multiples, 5-year monthly beta, EUR/USD FX rate (1.0896), and CBOE 10-Year Treasury Yield (^TNX = 4.92%) as of November 30, 2026.", symbol="• ")
    add_bullet_p(doc, "**Third-Party Industry Benchmarks:** Nielsen xAOC (52 weeks ended March 21, 2026; cited in FY2026 Form 10-K & 2026 DEF 14A); Piper Sandler Semi-Annual Taking Stock With Teens Survey (Fall 2025; cited in 2026 DEF 14A); Euromonitor International / L'Oréal Annual Report beauty market sizing (subscription required).", symbol="• ")

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_h2(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    add_banner(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", hex_bg=WARN_HEX, text_rgb=RGB_RED, font_size=9.5)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be published, distributed externally, or relied upon for trading decisions prior to full human analyst verification.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, including shares of e.l.f. Beauty, Inc. (NYSE: ELF). Any investment decision involves substantial risk of loss.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are sourced directly from primary SEC EDGAR filings (FY2022–FY2026 Form 10-Ks, Q1–Q2 FY2027 Form 10-Qs, 2026 DEF 14A, and Form 8-K releases) and verified live market feeds (Yahoo Finance as of November 30, 2026). GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. All forward projections, scenario parameters, and valuation assumptions represent illustrative analyst estimates tagged [ASSUMPTION] subject to human review.",
        "**Rating Methodology:** Standardized 12-month expected total return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for d_txt in disc_items:
        add_body_p(doc, d_txt, space_after=4.0)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sign_tbl.autofit = False
    set_table_borders(sign_tbl)
    s_hdrs = ["Prepared for Review By", "Supervisory Review Status", "Draft Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026"]
    for ci in range(3):
        c0 = sign_tbl.cell(0, ci)
        c1 = sign_tbl.cell(1, ci)
        c0.width = Inches(2.33)
        c1.width = Inches(2.33)
        shade_cell(c0, SUBHDR_HEX)
        set_cell_margins(c0, top=45, bottom=45, left=60, right=60)
        set_cell_margins(c1, top=55, bottom=55, left=60, right=60)
        p0 = c0.paragraphs[0]
        r0 = p0.add_run(s_hdrs[ci])
        r0.font.name = "Calibri"
        r0.font.size = Pt(8.5)
        r0.bold = True
        r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]
        r1 = p1.add_run(s_vals[ci])
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.5)
        r1.bold = True
        r1.font.color.rgb = RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report: {OUT_DOCX} (Embedded charts: {charts.num})")


if __name__ == "__main__":
    build_report()
