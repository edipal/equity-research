#!/usr/bin/env python3
"""
Assemble the institutional Initiating Coverage Report (.docx) for Roche Holding AG
(SIX: RO.SW / RO.S) directly from:
  - RO.S_Financial_Model_2026-11-30.xlsx (data_only=True cached values)
  - RO.S_Research_Document_2026-11-30.md (Task 1)
  - RO.S_Valuation_Analysis_2026-11-30.md (Task 3)
  - thesis.md (Living Thesis)
  - reports/charts/chart_*.png (Task 4 — all 20 institutional 300 DPI charts)
"""

import json
import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# Paths
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/RO.S")
MODEL_PATH = ROOT / "models" / "RO.S_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "RO.S_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "RO.S_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
SCEN_JSON = ROOT / "data" / "model_scenarios_audit.json"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "RO.S_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_DARK = "122B43"
HEX_BLUE = "0B66C3"
HEX_PALE = "EAF1F8"
HEX_ZEBRA = "F5F8FC"
HEX_BORDER = "CBD5E1"
HEX_RED_BG = "FDECEC"
HEX_RED_TXT = "991B1B"
HEX_GREEN_BG = "E8F5E9"
HEX_GREEN_TXT = "1B5E20"
HEX_AMBER_BG = "FFF8E1"
HEX_AMBER_TXT = "92400E"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x0B, 0x66, 0xC3)
RGB_BODY = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x64, 0x74, 0x8B)
RGB_RED = RGBColor(0x99, 0x1B, 0x1B)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ------------------------------------------------------------------
# Low-level XML Styling Helpers
# ------------------------------------------------------------------
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, border_color=HEX_NAVY, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text, font_size=8, color=RGB_MUTED):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_text} "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_bottom_border(paragraph, color_hex=HEX_NAVY, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


# ------------------------------------------------------------------
# Clean Inline Markdown Parser (Guarantees ZERO raw **, `, or # tokens)
# ------------------------------------------------------------------
TOKEN_RE = re.compile(r'(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*|\[([^\]]+)\]\((https?://[^)]+)\))')


def clean_str(text):
    """Strip any stray markdown symbols from plain text contexts."""
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1 (\2)', text)
    text = text.replace("**", "").replace("`", "")
    # Remove single italic asterisks wrapping words
    text = re.sub(r'(?<!\w)\*([^*\n]+)\*(?!\w)', r'\1', text)
    return text.strip()


def add_rich_runs(p, text, base_size=9.5, base_color=RGB_BODY, base_bold=False, base_italic=False):
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].replace("`", "").replace("**", "")
            if chunk:
                r = p.add_run(chunk)
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color
                r.bold = base_bold
                r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = RGB_NAVY
            r.bold = base_bold or (inner in ("RO.SW", "ROP.SW", "RO.S", "HOLD", "BUY", "SELL"))
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif tok.startswith("["):
            lbl = m.group(2)
            url = m.group(3)
            r = p.add_run(f"{lbl} ({url})")
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = RGB_BLUE
            r.bold = base_bold
            r.italic = base_italic
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("`", "").replace("**", "")
        if tail:
            r = p.add_run(tail)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic


def add_section_h1(doc, title):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_str(title))
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    add_bottom_border(p, HEX_NAVY, sz="10")
    return p


def add_section_h2(doc, title):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_str(title))
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_section_h3(doc, title):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_str(title))
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body_p(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text, bullet_char="▪", size=9.2, space_after=2.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, right_align_cols=None, font_size=8.2, bold_last_row=False, compact=False, add_spacer=True):
    right_align_cols = set(right_align_cols or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    pad_tb = 18 if compact else 48
    pad_lr = 55 if compact else 75

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=pad_tb + 6, bottom=pad_tb + 6, left=pad_lr, right=pad_lr)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(clean_str(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_bold_row = (bold_last_row and i == len(rows) - 1)
        first_txt = str(row_vals[0]) if row_vals else ""
        if first_txt.startswith("**") or any(k in first_txt for k in ("Total ", "TOTAL ", "Blended ", "12-Month Price Target", "Operating Profit (IFRS EBIT)", "Core Operating Profit", "Free Cash Flow", "Current Economic Enterprise Value", "Implied Equity Value", "Implied Fair Value")):
            is_bold_row = True
        bg = HEX_PALE if is_bold_row else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_tb, bottom=pad_tb, left=pad_lr, right=pad_lr)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            txt = clean_str(str(val))
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold_row or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_NAVY if is_bold_row else RGB_BODY

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if add_spacer:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc, img_name, fig_num, caption, width_in=5.95):
    img_path = CHARTS_DIR / img_name
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.italic = True; r2.font.color.rgb = RGB_MUTED


def render_markdown_block(doc, md_text, chart_hooks=None, fig_counter=None, skip_h1=True, skip_toc=True):
    """Parse structured markdown (headings, tables, bullets, paragraphs) into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    n = len(lines)
    in_toc = False

    while i < n:
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Skip top draft banner / title metadata lines that are already on Page 1
        if stripped.startswith("**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY"):
            i += 1
            continue

        # Headings
        if stripped.startswith("# "):
            if skip_h1:
                i += 1
                continue
            add_section_h1(doc, stripped[2:])
            i += 1
            continue

        if stripped.startswith("## "):
            heading = stripped[3:].strip()
            if skip_toc and "TABLE OF CONTENTS" in heading.upper():
                in_toc = True
                i += 1
                continue
            in_toc = False
            add_section_h2(doc, heading)
            # Trigger any chart hooks attached to this heading
            for key, charts in chart_hooks.items():
                if key.lower() in heading.lower():
                    for img_name, cap in charts:
                        fig_counter[0] += 1
                        add_figure(doc, img_name, fig_counter[0], cap)
            i += 1
            continue

        if in_toc:
            i += 1
            continue

        if stripped.startswith("### "):
            heading = stripped[4:].strip()
            add_section_h3(doc, heading)
            for key, charts in chart_hooks.items():
                if key.lower() in heading.lower():
                    for img_name, cap in charts:
                        fig_counter[0] += 1
                        add_figure(doc, img_name, fig_counter[0], cap)
            i += 1
            continue

        # Markdown Table
        if stripped.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in stripped.strip("|").split("|")]
            sep = [c.strip() for c in lines[i + 1].strip().strip("|").split("|")]
            right_cols = {idx for idx, s in enumerate(sep) if s.endswith(":")}
            i += 2
            t_rows = []
            while i < n and lines[i].strip().startswith("|"):
                vals = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(vals) < len(hdrs):
                    vals.append("")
                t_rows.append(vals[:len(hdrs)])
                i += 1
            fs = 7.6 if len(hdrs) >= 7 else 8.2
            add_styled_table(doc, hdrs, t_rows, right_align_cols=right_cols, font_size=fs)
            continue

        # Bullets & numbered items
        if stripped.startswith("- ") or stripped.startswith("* "):
            add_bullet_p(doc, stripped[2:].strip())
            i += 1
            continue
        m_num = re.match(r'^(\d+)\.\s+(.*)$', stripped)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet_char=f"{m_num.group(1)}.")
            i += 1
            continue

        # Italic source footnote lines
        if stripped.startswith("*") and stripped.endswith("*") and not stripped.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(clean_str(stripped))
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.italic = True; r.font.color.rgb = RGB_MUTED
            i += 1
            continue

        # Regular paragraph (merge consecutive plain lines)
        para_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("- ") or nxt.startswith("* ") or nxt == "---" or re.match(r'^\d+\.\s+', nxt):
                break
            para_lines.append(nxt)
            i += 1
        add_body_p(doc, " ".join(para_lines))


def fmt_m(val):
    if val is None:
        return "—"
    v = float(val)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(val, dec=1):
    if val is None:
        return "—"
    return f"{float(val)*100:.{dec}f}%"


def fmt_chf(val, dec=2):
    if val is None:
        return "—"
    return f"{float(val):,.{dec}f}"


def fmt_x(val, dec=1):
    if val is None:
        return "—"
    return f"{float(val):.{dec}f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    with open(SCEN_JSON) as f:
        scen_data = json.load(f)

    doc = Document()

    # Page Margins (0.65" left/right, 0.58" top/bottom for dense institutional feel)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = True

    # Base Normal Style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_BODY

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("ROCHE HOLDING AG (SIX: RO.SW / RO.S)  |  INITIATING COVERAGE  |  HOLD (12M PT: CHF 442.00)")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.bold = True; hr.font.color.rgb = RGB_NAVY
    add_bottom_border(hp, HEX_BORDER, sz="4")

    # Running Footer (Pages 2+ and First Page)
    for ftr in (sec.footer, sec.first_page_footer):
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_pre = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r_pre.font.name = "Calibri"; r_pre.font.size = Pt(7.8); r_pre.font.color.rgb = RGB_MUTED
        add_field(fp, "PAGE", font_size=7.8)
        r_mid = fp.add_run(" of ")
        r_mid.font.name = "Calibri"; r_mid.font.size = Pt(7.8); r_mid.font.color.rgb = RGB_MUTED
        add_field(fp, "NUMPAGES", font_size=7.8)

    fig_counter = [0]

    # ==================================================================
    # PAGE 1 — INSTITUTIONAL TEAR SHEET ("INITIATING COVERAGE")
    # ==================================================================
    # 1. Draft Banner
    t_ban = doc.add_table(rows=1, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_box_borders(t_ban, border_color=HEX_RED_TXT, sz="6")
    c_ban = t_ban.cell(0, 0)
    c_ban.width = Inches(7.2)
    set_cell_shading(c_ban, HEX_RED_BG)
    set_cell_margins(c_ban, top=32, bottom=32, left=80, right=80)
    p_ban = c_ban.paragraphs[0]
    p_ban.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ban.paragraph_format.space_after = Pt(0)
    rb = p_ban.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.bold = True; rb.font.color.rgb = RGB_RED

    # 2. Masthead Bar
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c_idx, (txt, align, w_in) in enumerate([
        ("EQUITY RESEARCH  |  INITIATING COVERAGE", WD_ALIGN_PARAGRAPH.LEFT, 4.4),
        ("SWISS & GLOBAL BIOPHARMA / IVD  |  30 NOVEMBER 2026", WD_ALIGN_PARAGRAPH.RIGHT, 2.8),
    ]):
        cell = t_mast.cell(0, c_idx)
        cell.width = Inches(w_in)
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=90, right=90)
        p = cell.paragraphs[0]
        p.alignment = align; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(txt)
        r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    # 3. Company Title & Subtitle
    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_before = Pt(5); p_t.paragraph_format.space_after = Pt(1)
    r_co = p_t.add_run("Roche Holding AG ")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(18.5); r_co.font.bold = True; r_co.font.color.rgb = RGB_NAVY
    r_tk = p_t.add_run("(SIX: RO.SW / RO.S)")
    r_tk.font.name = "Calibri"; r_tk.font.size = Pt(13.5); r_tk.font.bold = True; r_tk.font.color.rgb = RGB_BLUE

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0); p_sub.paragraph_format.space_after = Pt(4)
    r_s = p_sub.add_run("Pipeline Inflection Meets Re-Rated Valuation; Initiate at HOLD with CHF 442.00 Target (+9.5% Total Return)")
    r_s.font.name = "Calibri"; r_s.font.size = Pt(10.0); r_s.font.italic = True; r_s.font.color.rgb = RGB_BODY

    # 4. KPI Callout Strip (Rating / Price / Target / Total Return)
    t_kpi = doc.add_table(rows=2, cols=5)
    t_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_box_borders(t_kpi, border_color=HEX_NAVY, sz="6")
    kpi_widths = [1.25, 1.35, 1.35, 1.55, 1.70]
    kpi_hdrs = ["RATING", "CURRENT PRICE", "12M PRICE TARGET", "IMPLIED RETURN", "PREPARED FOR REVIEW BY"]
    kpi_vals = [
        ("HOLD", HEX_AMBER_BG, RGBColor(0x92, 0x40, 0x0E), 13.0),
        ("CHF 412.80", "FFFFFF", RGB_NAVY, 11.5),
        ("CHF 442.00", HEX_PALE, RGB_NAVY, 11.5),
        ("+7.1% (+9.5% TR)", HEX_GREEN_BG, RGB_GREEN, 10.5),
        ("[ANALYST NAME —\nREVIEW REQUIRED]", "FFFFFF", RGB_MUTED, 7.8),
    ]
    for j in range(5):
        c0 = t_kpi.cell(0, j); c0.width = Inches(kpi_widths[j])
        set_cell_shading(c0, HEX_DARK); set_cell_margins(c0, top=28, bottom=28, left=45, right=45)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(kpi_hdrs[j]); r0.font.name = "Calibri"; r0.font.size = Pt(7.3); r0.font.bold = True; r0.font.color.rgb = RGB_WHITE

        val_txt, bg_c, fg_c, sz = kpi_vals[j]
        c1 = t_kpi.cell(1, j); c1.width = Inches(kpi_widths[j]); c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(c1, bg_c); set_cell_margins(c1, top=42, bottom=42, left=45, right=45)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(val_txt); r1.font.name = "Calibri"; r1.font.size = Pt(sz); r1.font.bold = True; r1.font.color.rgb = fg_c

    # 5. Compact Market Snapshot Bar
    p_snap = doc.add_paragraph()
    p_snap.paragraph_format.space_before = Pt(3.5); p_snap.paragraph_format.space_after = Pt(3.5)
    add_rich_runs(
        p_snap,
        "**Market Close:** 2026-11-27  |  **ROP.SW (Part. Cert):** CHF 404.10 (-2.1%)  |  **RHHBY ADR:** USD 60.18  |  "
        "**Diluted Shares (RO+ROP):** 814.15M  |  **Market Cap:** CHF 336.1B  |  **Economic EV (incl. Chugai MV NCI):** CHF 382.5B  |  "
        "**FY26E Div. Yield:** 2.4% (CHF 9.95E)  |  **Bear / Base / Bull:** CHF 360 / 442 / 537",
        base_size=7.7, base_color=RGB_BODY
    )

    # 6. Page 1 Figure 1 (compact 4.45" width so entire Tear Sheet fits cleanly on Page 1!)
    fig_counter[0] += 1
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(0); p_f1.paragraph_format.space_after = Pt(1)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))

    p_f1c = doc.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_before = Pt(0); p_f1c.paragraph_format.space_after = Pt(2.5)
    r_c1 = p_f1c.add_run("Figure 1: Roche Holding AG (RO.SW) 24-Month Share Price vs. SMI & XLV and 12M CHF 442.00 Target.")
    r_c1.font.name = "Calibri"; r_c1.font.size = Pt(7.4); r_c1.font.italic = True; r_c1.font.color.rgb = RGB_MUTED

    # 7. Four Quantified Investment Highlights
    p_hl_hdr = doc.add_paragraph()
    p_hl_hdr.paragraph_format.space_before = Pt(1); p_hl_hdr.paragraph_format.space_after = Pt(1.5)
    r_hh = p_hl_hdr.add_run("KEY INVESTMENT HIGHLIGHTS")
    r_hh.font.name = "Calibri"; r_hh.font.size = Pt(8.5); r_hh.font.bold = True; r_hh.font.color.rgb = RGB_NAVY
    add_bottom_border(p_hl_hdr, HEX_NAVY, sz="6")

    highlights = [
        "**R&D Inflection Validated:** Dual Nov 2026 FDA approvals for **Wilserdly (giredestrant)** in ER+ breast cancer (`evERA` -62% PFS; `lidERA` -30% iDFS), **fenebrutinib** FDA Priority Review (RMS/PPMS), and Phase III obesity assets (**CT-388**, **petrelintide**) drive +4.0% CHF (+~6% CER) 5Y revenue CAGR to CHF 77.0B.",
        "**Diagnostics Inflecting Past China VBP:** Global #1 IVD leader (CHF 13.8B FY25A) launched **AXELIOS 1 (SBX)** NGS (June 2026) and cleared **Elecsys pTau217** (Aug 2026), lifting division growth from +1% (FY26E) to +5% CHF (FY28E–30E).",
        "**Valuation & Chugai MV NCI Anchor HOLD:** After a +53.9% 24M rally to CHF 412.80 (19.6x FY27E Core P/E, 15.7x EV/EBITDA), deducting Chugai's 38.9% Tokyo float (**CHF 24.6B MV NCI** vs. CHF 4.0B book, **-CHF 25.28/sh**) caps target at **CHF 442.00 (+7.1% / +9.5% TR)**.",
        "**Cash Flow Durability & 39+ Yr Dividend Streak:** FCF expands from CHF 13.1B (FY25A) to CHF 19.5B (FY30E), covering Roche's CHF 9.95E–10.75E CHF dividend >2.2x and shifting the AA/Aa2 balance sheet to net cash by FY2029E.",
    ]
    for hl in highlights:
        add_bullet_p(doc, hl, bullet_char="■", size=7.6, space_after=1.4)

    # 8. Compact Tear Sheet Financial Summary Table (FY24A - FY28E)
    ts_cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    ts_hdrs = ["Financial Summary (CHF M, except /sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ts_rows = [
        ["Total Revenue (IFRS)", *[fmt_m(ws_is.cell(8, c).value) for c in ts_cols]],
        ["  YoY Growth (CHF %)", *[fmt_pct(ws_is.cell(9, c).value) for c in ts_cols]],
        ["IFRS EBIT (SBC Expensed)", *[fmt_m(ws_is.cell(18, c).value) for c in ts_cols]],
        ["Core Operating Profit (Non-GAAP)", *[fmt_m(ws_is.cell(42, c).value) for c in ts_cols]],
        ["IFRS Diluted EPS (CHF)", *[fmt_chf(ws_is.cell(32, c).value) for c in ts_cols]],
        ["Core Diluted EPS (CHF, Non-GAAP)", *[fmt_chf(ws_is.cell(48, c).value) for c in ts_cols]],
        ["Free Cash Flow (CFO − Total CapEx)", *[fmt_m(ws_cf.cell(19, c).value) for c in ts_cols]],
        ["Dividend / Share & Cert (CHF)", *[fmt_chf(ws_is.cell(33, c).value) for c in ts_cols]],
        ["Core P/E (at RO.SW CHF 412.80)", *[fmt_x(412.80 / float(ws_is.cell(48, c).value)) for c in ts_cols]],
        ["EV / Core EBITDA (Econ. EV 382.5B)", *[fmt_x(382503.6 / float(ws_is.cell(45, c).value)) for c in ts_cols]],
    ]
    add_styled_table(
        doc, ts_hdrs, ts_rows,
        col_widths=[2.80, 0.88, 0.88, 0.88, 0.88, 0.88],
        right_align_cols={1, 2, 3, 4, 5},
        font_size=7.3, compact=True, add_spacer=False
    )

    doc.add_page_break()

    # ==================================================================
    # PAGE 2 — TABLE OF CONTENTS
    # ==================================================================
    add_section_h1(doc, "TABLE OF CONTENTS")
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(4)
    rn = p_toc_note.add_run("Right-click and select 'Update Field' in Microsoft Word to refresh dynamic page numbers.")
    rn.font.name = "Calibri"; rn.font.size = Pt(8.2); rn.font.italic = True; rn.font.color.rgb = RGB_MUTED

    # Native Word TOC field
    p_toc = doc.add_paragraph()
    add_field(p_toc, 'TOC \\o "1-2" \\h \\z \\u', font_size=9.0, color=RGB_BODY)

    # Clean visual section roadmap table (ensures PDF TOC page is immediately informative)
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet — Headline Rating, KPIs, Stock Chart & Summary Financials"],
        ["Section 1", "Executive Investment Thesis, Pillars, Disconfirming Evidence & Catalyst Calendar"],
        ["Section 2", "Comprehensive Company Research (Overview, History, Governance, Pharma & Diagnostics Portfolios, Pipeline, Industry, Competition, TAM/SAM/SOM & 12-Factor Risk Matrix)"],
        ["Section 3", "Financial Analysis, 3-Statement Model Projections (FY2022A–FY2030E), Core vs. IFRS Reconciliation & Bear/Base/Bull Scenario Framework"],
        ["Section 4", "Valuation Analysis — Dual-Class & Chugai Market-Value NCI Bridge, CHF WACC (5.37%), Dual-Method DCF, Centered 5×5 Sensitivities, 10-Peer Trading Comps & SOTP"],
        ["Appendix A", "Extended Consolidated Financial Statements (Income Statement, Cash Flow Statement & Balance Sheet, FY2022A–FY2030E)"],
        ["Appendix B", "Primary Data Sources, Audited IFRS Filings & Market Reference Register"],
        ["Appendix C", "Mandatory Disclosures, Non-Advice Disclaimer & Analyst Review Sign-Off Block"],
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_rows, col_widths=[1.15, 6.05], font_size=8.6)
    doc.add_page_break()

    # ==================================================================
    # SECTION 1 — EXECUTIVE INVESTMENT THESIS & KEY RISKS
    # ==================================================================
    add_section_h1(doc, "1. EXECUTIVE INVESTMENT THESIS & SCENARIO OUTLOOK")
    thesis_text = THESIS_MD.read_text()
    # Strip top header block before "## 1. CORE INVESTMENT THESIS"
    idx_t = thesis_text.find("## 1. CORE INVESTMENT THESIS")
    if idx_t != -1:
        thesis_text = thesis_text[idx_t:]
    render_markdown_block(
        doc, thesis_text,
        chart_hooks={
            "CORE INVESTMENT THESIS": [
                ("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field (CHF/Share) Anchoring CHF 442.00 Target & HOLD Rating."),
            ],
            "SCENARIO FRAMEWORK": [
                ("chart_14_scenario_revenue_and_eps.png", "Bear, Base & Bull Financial Trajectories (FY2025A–FY2030E Total Revenue & Core Diluted EPS)."),
            ],
        },
        fig_counter=fig_counter,
        skip_h1=True, skip_toc=True,
    )
    doc.add_page_break()

    # ==================================================================
    # SECTION 2 — COMPREHENSIVE COMPANY RESEARCH (COMPANY 101)
    # ==================================================================
    add_section_h1(doc, "2. COMPANY OVERVIEW, PORTFOLIO, INDUSTRY & RISK ASSESSMENT")
    res_text = RESEARCH_MD.read_text()
    # Split off Section 10 (Data Sources) for Appendix B so Section 2 ends cleanly on Risk Assessment
    sec10_idx = res_text.find("## 10. DATA SOURCES")
    if sec10_idx != -1:
        res_main = res_text[:sec10_idx]
        res_sources = res_text[sec10_idx:]
    else:
        res_main = res_text
        res_sources = ""

    idx_r1 = res_main.find("## 1. COMPANY OVERVIEW")
    if idx_r1 != -1:
        res_main = res_main[idx_r1:]

    render_markdown_block(
        doc, res_main,
        chart_hooks={
            "Board Composition, Controlling Family Governance": [
                ("chart_07_dual_class_ro_vs_rop.png", "Dual-Class Governance Spread: RO.SW Bearer Voting Shares vs. ROP.SW Participation Certificates (2024–2026)."),
            ],
            "A. Pharmaceuticals Division Portfolio": [
                ("chart_03_revenue_by_product_stacked_area.png", "Group Sales Mix by Pharmaceuticals Therapeutic Area & Diagnostics Division (FY2024A–FY2030E)."),
                ("chart_05_top_pharma_products_9m26.png", "Top 12 Pharmaceuticals Products by 9M 2026 Sales (CHF Millions) and Constant Exchange Rate (CER) Growth %."),
            ],
            "B. Transformational Late-Stage Pharmaceutical Pipeline": [
                ("chart_23_rd_intensity_and_pipeline.png", "Industry-Leading IFRS R&D Investment Intensity (CHF B & % Revenue) and 2026–2030 Launch Wave."),
            ],
            "C. Diagnostics Division Portfolio": [
                ("chart_06_diagnostics_customer_areas.png", "Diagnostics Division Sales by Customer Area (Core Lab, Molecular, Near Patient Care, Pathology) FY24A–FY30E."),
            ],
            "5. CUSTOMERS & GO-TO-MARKET STRATEGY": [
                ("chart_04_revenue_by_geography_stacked_bar.png", "Group Sales by Geography (FY2022A–FY2030E): North America Expands to 51% as China Stabilizes."),
            ],
            "8. MARKET OPPORTUNITY": [
                ("chart_15_tam_pharma_ivd.png", "Global Rx Pharma + IVD Total Addressable Market (TAM) and Roche Addressable SAM Expansion (2026E–2030E)."),
            ],
            "Macroeconomic & Currency Risks": [
                ("chart_08_chf_fx_headwind_cer_vs_chf.png", "Structural Swiss Franc (CHF) Appreciation: CER vs. Reported CHF Sales Growth Gap & 3-Year USD/CHF Trend."),
            ],
        },
        fig_counter=fig_counter,
        skip_h1=True, skip_toc=True,
    )
    doc.add_page_break()

    # ==================================================================
    # SECTION 3 — FINANCIAL ANALYSIS & 3-STATEMENT MODEL PROJECTIONS
    # ==================================================================
    add_section_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO FRAMEWORK")

    add_body_p(
        doc,
        "Our integrated 9-tab IFRS financial model (`RO.S_Financial_Model_2026-11-30.xlsx`, 1,504 live formulas, 0 errors, exact 0.00 Balance Sheet check across Bear, Base, and Bull cases) projects Roche Holding AG from audited FY2022A–FY2025A actuals and reviewed H1 2026A / 9M 2026A disclosures through FY2030E in native Swiss Francs (CHF millions). "
        "Base Case Total IFRS Revenue expands from CHF 63,356M (FY2025A) to CHF 77,009M (FY2030E), a **+4.0% CHF CAGR** (~+6.0% CER assuming ~200 bps structural CHF FX drag). "
        "Profitability improves meaningfully as high-margin biologics and oral oncology launches (**Wilserdly**, **Vabysmo**, **Hemlibra**, **Polivy**, **fenebrutinib**) drive Gross Margin from 73.7% (FY2025A) to 75.3% (FY2030E), while normalized non-core intangible impairments lift statutory **IFRS Operating Margin** by **+440 bps** from 29.2% to 33.6% (with Share-Based Compensation of CHF 857M–1,040M/yr strictly expensed in IFRS EBIT and DCF UFCF)."
    )

    fig_counter[0] += 1
    add_figure(doc, "chart_02_revenue_and_growth.png", fig_counter[0], "Roche Group Total IFRS Revenue (CHF Billions) and YoY CHF Growth Trajectory (FY2022A–FY2030E).")

    add_section_h2(doc, "3.1 Profitability, Margin Expansion & IFRS vs. Non-GAAP Core Reconciliation")
    add_body_p(
        doc,
        "In accordance with institutional accounting rigor, we maintain strict separation between **Statutory IFRS** metrics and Roche's **Non-GAAP Core** metrics (which exclude amortization/impairment of acquisition-related intangibles, global restructuring plans, and M&A/legal items, while retaining Share-Based Compensation as an operating expense in both bases). "
        "In FY2025A, Non-Core operating adjustments totaled CHF 3,357M (5.3% of revenue, down sharply from CHF 7,406M in FY2024A following the Flatiron/Spark goodwill/intangible write-downs), bridging Statutory IFRS EBIT of **CHF 18,476M (29.2% margin)** to Non-GAAP Core Operating Profit of **CHF 21,833M (34.5% of total revenue / 35.5% of Group sales)**. "
        "We forecast Non-Core adjustments declining steadily toward 3.0% of revenue by FY2030E as restructuring completes, narrowing the GAAP/Core EPS spread from CHF 3.41/share in FY2025A to CHF 2.28/share by FY2030E."
    )

    fig_counter[0] += 1
    add_figure(doc, "chart_10_gross_and_operating_margins.png", fig_counter[0], "Margin Expansion Trajectory: Gross Margin, Core Operating Margin, and Statutory IFRS EBIT Margin (FY22A–FY30E).")

    fig_counter[0] += 1
    add_figure(doc, "chart_11_core_vs_ifrs_bridge_fy25.png", fig_counter[0], "FY2025 Statutory IFRS Operating Profit (CHF 18,476M) to Non-GAAP Core Operating Profit (CHF 21,833M) Bridge.")

    add_section_h2(doc, "3.2 Cash Flow Generation, Capital Allocation & Balance Sheet Deleveraging")
    add_body_p(
        doc,
        "Roche is one of global healthcare's premier organic cash compounders. Operating Cash Flow rises from CHF 18,852M (FY2025A) to CHF 25,999M (FY2030E), funding CHF 5.5B–6.5B in annual combined PP&E and recurring intangible/licensing CapEx (8.5% of revenue, incorporating Roche's multi-year US manufacturing expansion) while expanding Free Cash Flow from **CHF 13,073M (20.6% FCF margin)** to **CHF 19,454M (25.3% FCF margin)**. "
        "Following the 2023–2025 bolt-on M&A wave (Telavant, Carmot, Poseida, 89bio), H1 2026A Net Financial Debt stood at CHF 22,071M (0.9x Core EBITDA, AA / Aa2 rated) with 52% of bonds maturing beyond five years. Absent large unannounced M&A, organic FCF cleanly covers Roche's **39+ consecutive years of CHF dividend growth** (CHF 9.80 FY25A → CHF 9.95E FY26E → CHF 10.75E FY30E) and transitions the balance sheet to a net cash position by FY2029E."
    )

    fig_counter[0] += 1
    add_figure(doc, "chart_12_free_cash_flow_and_dividends.png", fig_counter[0], "Cash Flow Generation (CFO, Total CapEx, Free Cash Flow) and 39+ Year Consecutive CHF Dividend Progression.")

    fig_counter[0] += 1
    add_figure(doc, "chart_26_debt_maturity_and_net_debt.png", fig_counter[0], "FY2025 Bond Maturity Profile (Note 21) and Net Financial Debt / IFRS EBITDA Deleveraging Trajectory (FY22A–FY30E).")

    # Bear / Base / Bull Financial Summary Table (Live from model_scenarios_audit.json)
    add_section_h2(doc, "3.3 Bear / Base / Bull Scenario Financial Comparison (FY2026E–FY2030E)")
    fig_counter[0] += 1
    add_figure(doc, "chart_14_scenario_revenue_and_eps.png", fig_counter[0], "Bear, Base & Bull Scenario Financial Trajectories (FY2025A–FY2030E Total Revenue & Core Diluted EPS).")
    sc_hdrs = ["Scenario Metric", "Bear Case (Case=1, 25%)", "Base Case (Case=2, 55%)", "Bull Case (Case=3, 20%)"]
    sc_rows = [
        ["FY2026E Total IFRS Revenue (CHF M)", fmt_m(scen_data["Bear"]["rev_fy25_30"][1]), fmt_m(scen_data["Base"]["rev_fy25_30"][1]), fmt_m(scen_data["Bull"]["rev_fy25_30"][1])],
        ["FY2030E Total IFRS Revenue (CHF M)", fmt_m(scen_data["Bear"]["rev_fy25_30"][5]), fmt_m(scen_data["Base"]["rev_fy25_30"][5]), fmt_m(scen_data["Bull"]["rev_fy25_30"][5])],
        ["FY25A–FY30E Revenue CAGR (CHF)", "+2.3%", "+4.0%", "+5.7%"],
        ["FY2030E IFRS EBIT Margin", fmt_pct(scen_data["Bear"]["ebit_margin_fy25_30"][5]), fmt_pct(scen_data["Base"]["ebit_margin_fy25_30"][5]), fmt_pct(scen_data["Bull"]["ebit_margin_fy25_30"][5])],
        ["FY2030E IFRS Diluted EPS (CHF)", fmt_chf(scen_data["Bear"]["ifrs_eps_fy25_30"][5]), fmt_chf(scen_data["Base"]["ifrs_eps_fy25_30"][5]), fmt_chf(scen_data["Bull"]["ifrs_eps_fy25_30"][5])],
        ["FY2030E Core Diluted EPS (CHF)", fmt_chf(scen_data["Bear"]["core_eps_fy25_30"][5]), fmt_chf(scen_data["Base"]["core_eps_fy25_30"][5]), fmt_chf(scen_data["Bull"]["core_eps_fy25_30"][5])],
        ["FY2030E Free Cash Flow (CHF M)", fmt_m(scen_data["Bear"]["fcf_fy25_30"][5]), fmt_m(scen_data["Base"]["fcf_fy25_30"][5]), fmt_m(scen_data["Bull"]["fcf_fy25_30"][5])],
        ["Balance Sheet Max Abs Check (CHF M)", "0.00 (PASS)", "0.00 (PASS)", "0.00 (PASS)"],
        ["DCF Perpetuity Implied Value (CHF/sh)", f"CHF {scen_data['Bear']['dcf_perp']:.2f}", f"CHF {scen_data['Base']['dcf_perp']:.2f}", f"CHF {scen_data['Bull']['dcf_perp']:.2f}"],
        ["DCF Exit-Multiple Implied Value (CHF/sh)", f"CHF {scen_data['Bear']['dcf_exit']:.2f}", f"CHF {scen_data['Base']['dcf_exit']:.2f}", f"CHF {scen_data['Bull']['dcf_exit']:.2f}"],
        ["**Blended 12M Target Price (CHF/sh)**", f"**CHF {scen_data['Bear']['blended_target']:.2f} (-12.8% | SELL)**", f"**CHF {scen_data['Base']['blended_target']:.2f} (+7.1% | HOLD)**", f"**CHF {scen_data['Bull']['blended_target']:.2f} (+30.1% | BUY)**"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, col_widths=[2.55, 1.55, 1.55, 1.55], right_align_cols={1, 2, 3}, font_size=8.2, bold_last_row=True)

    doc.add_page_break()

    # ==================================================================
    # SECTION 4 — VALUATION ANALYSIS & PRICE TARGET DERIVATION
    # ==================================================================
    add_section_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_text = VALUATION_MD.read_text()
    idx_v1 = val_text.find("## 1. EXECUTIVE VALUATION SUMMARY")
    if idx_v1 != -1:
        val_text = val_text[idx_v1:]

    render_markdown_block(
        doc, val_text,
        chart_hooks={
            "C. Terminal Value Diagnostics": [
                ("chart_29_dcf_ev_to_equity_bridge.png", "DCF Perpetuity Enterprise-to-Equity Value Bridge Highlighting Chugai Market-Value NCI (-CHF 25.28/Share)."),
            ],
            "D. Centered 5×5 DCF Perpetuity Sensitivity": [
                ("chart_28_dcf_sensitivity_heatmap.png", "Centered 5×5 DCF Sensitivity Heatmap (CHF WACC 4.37%–6.37% × Terminal Growth g 1.00%–2.00%)."),
            ],
            "A. Global Biopharma & Diagnostics Trading Comparables": [
                ("chart_30_comps_margin_vs_multiple.png", "Global Biopharma & Diagnostics Peers: LTM EBITDA Margin vs. EV/LTM EBITDA Valuation Scatter."),
                ("chart_31_peer_multiples_comparison.png", "Relative Valuation Multiples: Roche vs. 10 Global Biopharma & Diagnostics Peers (EV/EBITDA & Fwd P/E)."),
            ],
        },
        fig_counter=fig_counter,
        skip_h1=True, skip_toc=True,
    )
    doc.add_page_break()

    # ==================================================================
    # APPENDIX A — EXTENDED FINANCIAL STATEMENTS (FY2022A–FY2030E)
    # ==================================================================
    add_section_h1(doc, "APPENDIX A: CONSOLIDATED FINANCIAL STATEMENTS (FY2022A–FY2030E)")
    add_body_p(doc, "All figures in CHF millions (except per-share CHF and percentages). Historical actuals (FY2022A–FY2025A) sourced from audited Roche Finance Reports (IFRS); Base Case projections (FY2026E–FY2030E) linked directly to `RO.S_Financial_Model_2026-11-30.xlsx`.", size=8.5)

    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_hdrs = ["Line Item (CHF M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w_fin = [2.25] + [0.55] * 9

    # A1. Income Statement
    add_section_h2(doc, "A.1 Consolidated Income Statement & Core Results Reconciliation")
    is_spec = [
        ("Group Sales", 6, fmt_m),
        ("Other Revenue", 7, fmt_m),
        ("**Total Revenue (IFRS)**", 8, fmt_m),
        ("  YoY Growth (CHF %)", 9, fmt_pct),
        ("Cost of Sales", 10, fmt_m),
        ("**Gross Profit**", 11, fmt_m),
        ("  Gross Margin %", 12, fmt_pct),
        ("Research & Development (R&D)", 13, fmt_m),
        ("Selling, General & Admin (SG&A)", 15, fmt_m),
        ("Other Operating Income / (Exp)", 17, fmt_m),
        ("**Operating Profit (IFRS EBIT)**", 18, fmt_m),
        ("  IFRS EBIT Margin %", 19, fmt_pct),
        ("Financing Costs & Other Fin. Net", None, None),
        ("Profit Before Taxes (EBT)", 22, fmt_m),
        ("Income Tax Expense", 23, fmt_m),
        ("**Consolidated Net Income (IFRS)**", 25, fmt_m),
        ("Less: Net Income to NCI (Chugai)", 26, fmt_m),
        ("**Net Income to Roche Shareholders**", 27, fmt_m),
        ("IFRS Diluted EPS (CHF)", 32, fmt_chf),
        ("Core Operating Profit (Non-GAAP)", 42, fmt_m),
        ("Core EBITDA (Non-GAAP)", 45, fmt_m),
        ("**Core Diluted EPS (CHF, Non-GAAP)**", 48, fmt_chf),
        ("Dividend per Share / Cert (CHF)", 33, fmt_chf),
    ]
    is_rows = []
    for lbl, r, fn in is_spec:
        if r is None:
            vals = [fmt_m(-float(ws_is.cell(20, c).value) + float(ws_is.cell(21, c).value)) for c in ann_cols]
        else:
            vals = [fn(ws_is.cell(r, c).value) for c in ann_cols]
        is_rows.append([lbl] + vals)
    add_styled_table(doc, ann_hdrs, is_rows, col_widths=w_fin, right_align_cols=set(range(1, 10)), font_size=7.0, compact=True)

    # A2. Cash Flow Statement
    add_section_h2(doc, "A.2 Consolidated Statement of Cash Flows")
    cf_spec = [
        ("Consolidated Net Income (IFRS)", 6, fmt_m),
        ("D&A (Excl. Impairments)", 7, fmt_m),
        ("Asset & Intangible Impairments", 8, fmt_m),
        ("Share-Based Comp (Non-Cash)", 9, fmt_m),
        ("Working Capital & Other Operating", 10, fmt_m),
        ("**Operating Cash Flow (CFO)**", 11, fmt_m),
        ("PP&E Capital Expenditures", 13, fmt_m),
        ("Intangible / Licensing CapEx", 14, fmt_m),
        ("**Free Cash Flow (CFO − |CapEx|)**", 19, fmt_m),
        ("  FCF Margin %", 20, fmt_pct),
        ("Acquisitions & Marketable Sec. Net", None, None),
        ("Net Debt Issuance / (Repayment)", 21, fmt_m),
        ("Dividends Paid (Roche + NCI)", None, None),
        ("Own Shares, Leases & Other Fin.", None, None),
        ("**Ending Cash & Cash Equivalents**", 29, fmt_m),
    ]
    cf_rows = []
    for lbl, r, fn in cf_spec:
        if lbl.startswith("Acquisitions"):
            vals = [fmt_m(float(ws_cf.cell(16, c).value) + float(ws_cf.cell(17, c).value)) for c in ann_cols]
        elif lbl.startswith("Dividends"):
            vals = [fmt_m(float(ws_cf.cell(22, c).value) + float(ws_cf.cell(23, c).value)) for c in ann_cols]
        elif lbl.startswith("Own Shares"):
            vals = [fmt_m(float(ws_cf.cell(24, c).value) + float(ws_cf.cell(25, c).value) + float(ws_cf.cell(27, c).value)) for c in ann_cols]
        else:
            vals = [fn(ws_cf.cell(r, c).value) for c in ann_cols]
        cf_rows.append([lbl] + vals)
    add_styled_table(doc, ann_hdrs, cf_rows, col_widths=w_fin, right_align_cols=set(range(1, 10)), font_size=7.0, compact=True)

    # A3. Balance Sheet
    add_section_h2(doc, "A.3 Consolidated Balance Sheet & Leverage Profile")
    bs_spec = [
        ("Cash & Cash Equivalents", 6, fmt_m),
        ("Marketable Securities", 7, fmt_m),
        ("Accounts Receivable & Inventory", None, None),
        ("Other Current Assets", 10, fmt_m),
        ("**Total Current Assets**", 11, fmt_m),
        ("PP&E & ROU Assets", 13, fmt_m),
        ("Goodwill & Intangible Assets", None, None),
        ("Other Non-Current Assets & DTA", None, None),
        ("**TOTAL ASSETS**", 19, fmt_m),
        ("Short-Term Debt", 22, fmt_m),
        ("Payables, Provisions & Other CL", None, None),
        ("Long-Term Debt", 27, fmt_m),
        ("Pensions & Other Non-Current Liab.", None, None),
        ("**TOTAL LIABILITIES**", 31, fmt_m),
        ("Equity Attributable to Roche Sh.", 39, fmt_m),
        ("Non-Controlling Interests (IFRS Book)", 40, fmt_m),
        ("**TOTAL EQUITY**", 41, fmt_m),
        ("**Balance Sheet Check (A − L&E)**", 43, fmt_m),
        ("Memo: Total Gross Financial Debt", 33, fmt_m),
        ("Memo: Net Financial Debt / (Cash)", 34, fmt_m),
        ("Memo: Net Debt / IFRS EBITDA (x)", 49, fmt_x),
    ]
    bs_rows = []
    for lbl, r, fn in bs_spec:
        if lbl == "Accounts Receivable & Inventory":
            vals = [fmt_m(float(ws_bs.cell(8, c).value) + float(ws_bs.cell(9, c).value)) for c in ann_cols]
        elif lbl == "Goodwill & Intangible Assets":
            vals = [fmt_m(float(ws_bs.cell(14, c).value) + float(ws_bs.cell(15, c).value)) for c in ann_cols]
        elif lbl == "Other Non-Current Assets & DTA":
            vals = [fmt_m(float(ws_bs.cell(16, c).value) + float(ws_bs.cell(17, c).value)) for c in ann_cols]
        elif lbl == "Payables, Provisions & Other CL":
            vals = [fmt_m(float(ws_bs.cell(23, c).value) + float(ws_bs.cell(24, c).value) + float(ws_bs.cell(25, c).value)) for c in ann_cols]
        elif lbl == "Pensions & Other Non-Current Liab.":
            vals = [fmt_m(float(ws_bs.cell(28, c).value) + float(ws_bs.cell(29, c).value)) for c in ann_cols]
        else:
            vals = [fn(ws_bs.cell(r, c).value) for c in ann_cols]
        bs_rows.append([lbl] + vals)
    add_styled_table(doc, ann_hdrs, bs_rows, col_widths=w_fin, right_align_cols=set(range(1, 10)), font_size=7.0, compact=True)

    doc.add_page_break()

    # ==================================================================
    # APPENDIX B — PRIMARY DATA SOURCES & REFERENCES
    # ==================================================================
    add_section_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    if res_sources:
        # Strip the "## 10. DATA SOURCES..." header line since Appendix B H1 already introduces it
        src_lines = res_sources.splitlines()[1:]
        render_markdown_block(doc, "\n".join(src_lines), fig_counter=fig_counter, skip_h1=True, skip_toc=True)

    # ==================================================================
    # APPENDIX C — MANDATORY DISCLOSURES & ANALYST SIGN-OFF
    # ==================================================================
    add_section_h1(doc, "APPENDIX C: IMPORTANT DISCLOSURES & ANALYST REVIEW SIGN-OFF")

    disclosures = [
        "**Draft Status & Non-Advice Disclaimer:** This document is a **DRAFT** prepared strictly for internal institutional analyst review and educational/research workflow demonstration. It does **NOT** constitute personalized investment advice, a solicitation, an offer to buy or sell any security, or a published sell-side equity research report. All forward financial estimates, valuation multiples, discount rates, and scenario probabilities represent explicit analytical `[ASSUMPTION]` inputs subject to human analyst verification prior to any investment decision.",
        "**Rating Methodology (Standardized 12-Month Scale):** BUY = Implied 12-month price upside >= +15.0%; HOLD = Implied 12-month price return between -10.0% and +15.0%; SELL = Implied 12-month price downside <= -10.0%. Our **HOLD** rating on Roche Holding AG (`SIX: RO.SW` / `RO.S`) reflects +7.1% implied price return (+9.5% total return including the 2.4% forward CHF dividend yield) to our CHF 442.00 12-month price target relative to the 2026-11-27 SIX closing price of CHF 412.80.",
        "**IFRS vs. Non-GAAP Core Basis & Share-Based Compensation:** Roche reports audited consolidated financial statements under International Financial Reporting Standards (IFRS) in Swiss Francs (CHF) and supplemental Non-GAAP 'Core' performance measures excluding amortization/impairment of acquisition-related intangibles, global restructuring plans, and M&A/legal items. Throughout this report and accompanying Excel model, GAAP/IFRS and Non-GAAP Core figures are explicitly separated and reconciled. Equity compensation / Share-Based Compensation (CHF 857M in FY2025A) remains strictly expensed inside IFRS EBIT and DCF Unlevered Free Cash Flow.",
        "**Dual-Class Security Structure & Chugai NCI Disclosure:** Effective 17 March 2026, Roche's 106,691,000 Bearer Voting Shares (`SIX: RO.SW`) and 702,562,700 Non-Voting Participation Certificates (`SIX: ROP.SW`, exchanged 1:1 from former Genussscheine `ROG`) carry identical CHF 0.001 nominal value and 1:1 equal dividend and economic claims. Headline share price and target price are anchored on `RO.SW` (CHF) across 814.15 million TSM diluted economic securities. Because Roche consolidates 100% of 61.1%-owned Chugai Pharmaceutical (`TSE: 4519.T`), our Economic Enterprise Value and DCF Equity Bridge deduct Chugai's 38.9% public market-value minority stake (CHF 24,466M) plus other book NCI (CHF 142M) = CHF 24,608M Market-Value NCI rather than CHF 4,023M IFRS book NCI.",
        "**Data Freshness & Sources:** All historical financials are extracted directly from primary audited Roche Holding AG IFRS Finance Reports (FY2022–FY2025), reviewed Half-Year Report 2026 (ended 30 June 2026), and 9M 2026 Sales Update (released October 2026). Market prices, FX rates (`USD/CHF = 0.8345`, `EUR/CHF = 0.9155`, `JPY/CHF = 0.005240`), Swiss 10-year Confederation bond yield (`0.55%`), and 10-peer trading multiples are captured as of 2026-11-27.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.5, size=8.4)

    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Signature / Date:", "________________________"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — REQUIRED]", "Approval Status:", "DRAFT — PENDING REVIEW"],
        ["Linked Financial Model", "RO.S_Financial_Model_2026-11-30.xlsx", "Automated QA Status:", "1,504 Formulas | 0 Errors | PASS"],
    ]
    add_styled_table(
        doc,
        ["Review Role", "Assigned Reviewer / Artifact", "Checkpoint", "Status"],
        signoff_rows,
        col_widths=[1.85, 2.25, 1.35, 1.75],
        font_size=8.0, compact=True
    )

    doc.save(str(OUT_DOCX))
    print(f"Saved institutional DOCX report to: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB, {fig_counter[0]} embedded figures)")


if __name__ == "__main__":
    build_report()
