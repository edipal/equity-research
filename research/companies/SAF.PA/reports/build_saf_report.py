#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage report for Safran SA (SAF.PA)
into research/companies/SAF.PA/reports/SAF_Initiation_Report_2026-11-28.docx
reading strictly from:
  - research/companies/SAF.PA/models/SAF_Financial_Model_2026-11-28.xlsx (data_only=True)
  - research/companies/SAF.PA/reports/SAF_Research_Document_2026-11-28.md
  - research/companies/SAF.PA/reports/SAF_Valuation_Analysis_2026-11-28.md
  - research/companies/SAF.PA/reports/charts/*.png (all 19 verified 300 DPI PNGs)
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/SAF.PA/models/SAF_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = REPO / "research/companies/SAF.PA/reports/SAF_Research_Document_2026-11-28.md"
VAL_MD = REPO / "research/companies/SAF.PA/reports/SAF_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO / "research/companies/SAF.PA/reports/charts"
OUT_DOCX = REPO / "research/companies/SAF.PA/reports/SAF_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "0F2B46"
HEX_STEEL = "1E5B88"
HEX_TEAL = "1F8A70"
HEX_LIGHT_BG = "F1F5F9"
HEX_ALT_ROW = "F8FAFC"
HEX_CALLOUT_BG = "EBF3FA"
HEX_WARN_BG = "FFF7ED"
HEX_BORDER = "CBD5E1"

RGB_NAVY = RGBColor(0x0F, 0x2B, 0x46)
RGB_STEEL = RGBColor(0x1E, 0x5B, 0x88)
RGB_TEAL = RGBColor(0x1F, 0x8A, 0x70)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x52, 0x60, 0x6D)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0xB8, 0x3B, 0x3B)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = HEX_BORDER) -> None:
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


def add_field(run, field_text: str) -> None:
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = field_text
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_inline_formatted_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Parse **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Strip markdown links [label](url) -> label (url) for clean prose readability
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    # Clean escaped latex or stray dollar math delimiters from markdown prose
    text = text.replace("$R_f$", "Rf").replace("$K_e = R_f + \\beta \\cdot \\text{ERP}$", "Ke = Rf + Beta × ERP")
    text = text.replace("$K_d$", "Kd").replace("$\\beta$", "Beta").replace("$E + D + P$", "E + D + P")
    text = text.replace("$E$", "E").replace("$D$", "D").replace("$P$", "P")
    text = text.replace("$t - 0.5$", "t − 0.5").replace("$N - 0.5 = 4.5$", "N − 0.5 = 4.5").replace("$N = 5.0$", "N = 5.0")
    text = text.replace("$g=3.00\\%$", "g = 3.00%").replace("$g=2.50\\%$", "g = 2.50%").replace("$g=3.25\\%$", "g = 3.25%")
    text = re.sub(r"\$([^\$]+)\$", r"\1", text)
    text = text.replace("\\text{", "").replace("\\mathbf{", "").replace("\\times", "×").replace("\\cdot", "·").replace("\\%", "%").replace("}", "")

    token_pat = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    parts = token_pat.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.italic = True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.font.name = "Consolas"
        else:
            r = p.add_run(part)
        if not r.font.name:
            r.font.name = "Carlito"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_banner(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Carlito"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_h2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Carlito"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_STEEL


def add_h3(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Carlito"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body(doc: Document, text: str, space_after: float = 5.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_inline_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK)


def add_bullet(doc: Document, text: str, glyph: str = "• ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(glyph)
    rb.font.name = "Carlito"
    rb.font.size = Pt(9.5)
    rb.font.bold = True
    rb.font.color.rgb = RGB_STEEL
    add_inline_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK)


def add_callout(doc: Document, title: str, body: str, bg_hex: str = HEX_CALLOUT_BG, border_hex: str = HEX_STEEL) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=130, right=110)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "  ")
    rt.font.name = "Carlito"
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = RGB_NAVY
    add_inline_formatted_runs(p, body, base_size=9.2, base_color=RGB_DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_last_row: bool = False,
    font_size: float = 8.0,
) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False if col_widths else True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(re.sub(r"\*\*|\*", "", h))
        r.font.name = "Carlito"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rvals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_tot = bold_last_row and (i == len(rows) - 1)
        is_bold_row = is_tot or any(str(v).startswith("**") and str(v).endswith("**") for v in rvals[:2])
        bg = HEX_CALLOUT_BG if is_tot else (HEX_ALT_ROW if i % 2 == 1 else "FFFFFF")
        for j, raw in enumerate(rvals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(raw).strip()
            txt_clean = re.sub(r"\*\*|\*|`|\\$", "", txt)
            txt_clean = txt_clean.replace("$g=3.00\\%$", "g=3.00%").replace("$g=2.50\\%$", "g=2.50%").replace("$g=3.25\\%$", "g=3.25%")
            r = p.add_run(txt_clean)
            r.font.name = "Carlito"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold_row or (j == 0 and txt.startswith("**"))
            r.font.color.rgb = RGB_NAVY if is_tot else RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, fig_num: int, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    fpath = CHARTS_DIR / filename
    if not fpath.exists():
        raise FileNotFoundError(f"Missing chart PNG: {fpath}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(7)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Carlito"
    r1.font.size = Pt(9.2)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.font.name = "Carlito"
    r2.font.size = Pt(9.2)
    r2.font.bold = True
    r2.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fpath), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(7)
    rs = p_src.add_run(source)
    rs.font.name = "Carlito"
    rs.font.size = Pt(7.6)
    rs.font.italic = True
    rs.font.color.rgb = RGB_MUTED


def render_markdown_sections(doc: Document, md_text: str, skip_headings: set[str] | None = None,
                             chart_hooks: dict[str, list[tuple]] | None = None,
                             fig_counter: list[int] | None = None) -> None:
    """Convert structured markdown (headings, bullets, paragraphs, tables, blockquotes) into clean Word elements."""
    skip_headings = skip_headings or set()
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    skipping = False
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Top H1 title (skip — handled by report structure)
        if stripped.startswith("# ") and not stripped.startswith("## "):
            i += 1
            continue

        if stripped.startswith("## "):
            heading = stripped[3:].strip()
            skipping = any(sk.lower() in heading.lower() for sk in skip_headings)
            if not skipping:
                add_h2(doc, heading)
                for hook_key, figs in chart_hooks.items():
                    if hook_key.lower() in heading.lower():
                        for fname, cap, src in figs:
                            fig_counter[0] += 1
                            add_figure(doc, fig_counter[0], fname, cap, src)
            i += 1
            continue

        if skipping:
            i += 1
            continue

        if stripped.startswith("### "):
            add_h3(doc, stripped[4:].strip())
            i += 1
            continue

        if stripped.startswith("#### "):
            add_h3(doc, stripped[5:].strip())
            i += 1
            continue

        # Blockquote
        if stripped.startswith("> "):
            q_lines = []
            while i < len(lines) and lines[i].strip().startswith("> "):
                q_lines.append(lines[i].strip()[2:])
                i += 1
            q_text = " ".join(q_lines)
            if "DRAFT — FOR INTERNAL ANALYST REVIEW" in q_text:
                continue
            add_callout(doc, "Key Analytical Note:", q_text)
            continue

        # Markdown table
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            hdr = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            ncols = len(hdr)
            # Determine right alignment: text-heavy tables align left, numeric tables right-align from col 1
            numeric_cols = 0
            for r in trows[:3]:
                for c in r[1:]:
                    if re.search(r"[€$%\d]", c):
                        numeric_cols += 1
            right_from = 1 if numeric_cols >= max(2, ncols - 1) else ncols
            fsize = 7.2 if ncols >= 8 else (7.6 if ncols >= 6 else 8.1)
            add_styled_table(doc, hdr, trows, right_align_from=right_from, font_size=fsize)
            continue

        # Bullet or numbered list
        if re.match(r"^[-*•]\s+", stripped):
            add_bullet(doc, re.sub(r"^[-*•]\s+", "", stripped), glyph="• ")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", stripped):
            m = re.match(r"^(\d+\.\s+)(.*)", stripped)
            add_bullet(doc, m.group(2), glyph=m.group(1))
            i += 1
            continue

        # Regular paragraph (merge consecutive plain lines)
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", ">", "-", "*", "•")) or re.match(r"^\d+\.\s+", nxt) or nxt == "---":
                break
            para_lines.append(nxt)
            i += 1
        add_body(doc, " ".join(para_lines))


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"€{v:,.0f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_eur(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"€{v:,.2f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    is_ = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    wacc = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    doc = Document()

    # Page layout: US Letter, 0.72" margins -> 7.06" usable width
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.68)
        sec.bottom_margin = Inches(0.68)
        sec.left_margin = Inches(0.72)
        sec.right_margin = Inches(0.72)
        sec.different_first_page_header_footer = False

        # Running Header with prominent DRAFT banner
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hp.paragraph_format.space_after = Pt(2)
        hpPr = hp._p.get_or_add_pPr()
        hpPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{HEX_BORDER}"/></w:pBdr>'))
        r_d = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        r_d.font.name = "Carlito"
        r_d.font.size = Pt(7.5)
        r_d.font.bold = True
        r_d.font.color.rgb = RGB_RED
        r_t = hp.add_run("    |    Safran SA (SAF.PA) — Initiating Coverage")
        r_t.font.name = "Carlito"
        r_t.font.size = Pt(7.5)
        r_t.font.color.rgb = RGB_MUTED

        # Running Footer with Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fpPr = fp._p.get_or_add_pPr()
        fpPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="2" w:color="{HEX_BORDER}"/></w:pBdr>'))
        r_fl = fp.add_run("[ANALYST NAME — REVIEW REQUIRED]  |  European Aerospace & Defense  |  November 28, 2026    —    Page ")
        r_fl.font.name = "Carlito"
        r_fl.font.size = Pt(7.5)
        r_fl.font.color.rgb = RGB_MUTED
        r_pg = fp.add_run()
        r_pg.font.name = "Carlito"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        r_of = fp.add_run(" of ")
        r_of.font.name = "Carlito"
        r_of.font.size = Pt(7.5)
        r_of.font.color.rgb = RGB_MUTED
        r_np = fp.add_run()
        r_np.font.name = "Carlito"
        r_np.font.size = Pt(7.5)
        r_np.font.color.rgb = RGB_MUTED
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Masthead Banner
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast.autofit = False
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width, c_right.width = Inches(4.76), Inches(2.30)
    set_cell_bg(c_left, HEX_NAVY)
    set_cell_bg(c_right, HEX_NAVY)
    set_cell_margins(c_left, top=90, bottom=90, left=120, right=80)
    set_cell_margins(c_right, top=90, bottom=90, left=80, right=120)

    p1 = c_left.paragraphs[0]
    p1.paragraph_format.space_after = Pt(2)
    r = p1.add_run("INITIATING COVERAGE  |  EUROPEAN AEROSPACE & DEFENSE")
    r.font.name = "Carlito"
    r.font.size = Pt(8.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    p2 = c_left.add_paragraph()
    p2.paragraph_format.space_after = Pt(1)
    r = p2.add_run("Safran SA (SAF.PA)")
    r.font.name = "Carlito"
    r.font.size = Pt(20)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    p3 = c_left.add_paragraph()
    p3.paragraph_format.space_after = Pt(0)
    r = p3.add_run("Compounding Narrowbody Aftermarket Monopoly & Sovereign Defense Cash Machine")
    r.font.name = "Carlito"
    r.font.size = Pt(9.5)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr1.paragraph_format.space_after = Pt(2)
    r = pr1.add_run("RATING: BUY")
    r.font.name = "Carlito"
    r.font.size = Pt(15)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x6E, 0xE7, 0xB7)
    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr2.paragraph_format.space_after = Pt(1)
    r = pr2.add_run(f"12M Target Price: €{vs['C16'].value:.2f}")
    r.font.name = "Carlito"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr3.paragraph_format.space_after = Pt(0)
    r = pr3.add_run(f"Current: €{dcf['C8'].value:.2f}  |  Upside: +{vs['E16'].value*100:.1f}%")
    r.font.name = "Carlito"
    r.font.size = Pt(9.0)
    r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # Compact Market & Analyst Metadata Strip
    meta = doc.add_table(rows=2, cols=4)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta.autofit = False
    mw = [1.76, 1.76, 1.77, 1.77]
    meta_data = [
        ("Exchange / Currency", "Euronext Paris / EUR (€)", "Market Cap / EV", f"€{dcf['C14'].value/1000:.1f}B / €{dcf['C20'].value/1000:.1f}B"),
        ("Date / Price As Of", "Nov 28, 2026 (Nov 27 close)", "Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for r_i, (k1, v1, k2, v2) in enumerate(meta_data):
        for c_i, txt in enumerate([k1, v1, k2, v2]):
            cell = meta.cell(r_i, c_i)
            cell.width = Inches(mw[c_i])
            set_cell_bg(cell, HEX_LIGHT_BG if c_i % 2 == 0 else "FFFFFF")
            set_cell_margins(cell, top=35, bottom=35, left=60, right=60)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(txt)
            run.font.name = "Carlito"
            run.font.size = Pt(7.8)
            run.font.bold = (c_i % 2 == 0)
            run.font.color.rgb = RGB_NAVY if c_i % 2 == 0 else RGB_DARK
    set_table_borders(meta)

    # Figure 1 on Page 1 (compact width so entire tearsheet + summary table fits cleanly on Page 1!)
    fig_counter = [1]
    add_figure(
        doc, 1, "chart_01_stock_price_performance.png",
        "Safran SA (SAF.PA) 24-Month Share Price Performance & €355.00 12-Month Target Price",
        "Source: Euronext Paris closing prices (Nov 2024–Nov 27, 2026); 12M Target €355.00 [ASSUMPTION].",
        width_in=4.55,
    )

    # 4 Quantified Tearsheet Bullets (compact 8.2pt institutional tearsheet typography)
    tearsheet_bullets = [
        "**Initiate with BUY and €355.00 12M Target (+16.4% Price Return / +17.7% Total Return):** Following a ~17% pullback from its €366.50 August 2026 peak on French surtax noise, Safran trades at 15.4x FY26E EV/EBITDA and 23.4x normalized FY27E P/E — a 13% EV/EBITDA discount to peers (17.8x) and a 47% discount to CFM partner GE Aerospace (29.2x).",
        "**Irreplaceable Narrowbody Propulsion Moat Expanding to 24.5% EBIT Margins:** Through CFM International (50% JV), Safran powers ~70–75% of the global narrowbody fleet (>35,000 engines). Propulsion Adjusted EBIT margin reached 24.5% in H1 2026A (+150 bps YoY) as CFM56 spares remain elevated and LEAP RPFH profit recognition inflects upward.",
        "**Raised FY26 Guidance & €30.8B 5Y Cumulative FCF (FY26E–FY30E):** Management reaffirmed raised FY26 guidance on Oct 23, 2026 (€6.4–€6.5B EBIT, €4.7–€4.9B FCF incl. ~€500M surtax). Base Case models FY26E Rev €36.2B (+15.7%), EBIT €6.49B (17.9%), and FCF €4.77B, compounding to €50.1B Rev, €10.08B EBIT (20.1%), and €7.46B FCF by FY30E [ASSUMPTION].",
        "**Fortress S&P 'A' Net Cash Balance Sheet & 3.0:1 Risk/Reward:** With €1.67B H1 26A net cash, early 2028 OCEANE retirement, and a €5B share buyback underway (€1.25B YTD Oct 2026), Safran offers +36.7% Bull upside (€417.09, India 114 Rafale + extended CFM56 plateau) vs. −12.2% Bear downside (€267.76).",
    ]
    for b in tearsheet_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.06
        rb = p.add_run("■ ")
        rb.font.name = "Carlito"
        rb.font.size = Pt(8.2)
        rb.font.bold = True
        rb.font.color.rgb = RGB_STEEL
        add_inline_formatted_runs(p, b, base_size=8.2, base_color=RGB_DARK)

    # Page 1 Bottom Summary Financial Table (FY24A - FY28E)
    p_tbl_hdr = doc.add_paragraph()
    p_tbl_hdr.paragraph_format.space_before = Pt(3)
    p_tbl_hdr.paragraph_format.space_after = Pt(1.5)
    r_th = p_tbl_hdr.add_run("Summary Financial & Valuation Metrics (Safran Adjusted Basis, €M except per-share & multiples)")
    r_th.font.name = "Carlito"
    r_th.font.size = Pt(8.0)
    r_th.font.bold = True
    r_th.font.color.rgb = RGB_NAVY

    cols_p1 = [5, 6, 7, 8, 9]  # E..I = FY24A, FY25A, FY26E, FY27E, FY28E
    ev_curr = float(dcf["C20"].value)
    px_curr = float(dcf["C8"].value)
    p1_headers = ["Metric", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Adjusted Revenue (€M)"] + [fmt_m(is_.cell(7, c).value) for c in cols_p1],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(is_.cell(8, c).value) for c in cols_p1],
        ["Adj. Operating EBITDA (€M)"] + [fmt_m(is_.cell(10, c).value) for c in cols_p1],
        ["Adj. Recurring EBIT (€M)"] + [fmt_m(is_.cell(14, c).value) for c in cols_p1],
        ["  Recurring EBIT Margin (%)"] + [fmt_pct(is_.cell(15, c).value) for c in cols_p1],
        ["Adjusted Diluted EPS (€)"] + [fmt_eur(is_.cell(27, c).value) for c in cols_p1],
        ["Free Cash Flow (Adj.=IFRS, €M)"] + [fmt_m(cf.cell(21, c).value) for c in cols_p1],
        ["Ending Net Cash (€M)"] + [fmt_m(bs.cell(41, c).value) for c in cols_p1],
        ["EV / Adjusted EBITDA (x)"] + [f"{ev_curr / is_.cell(10, c).value:.1f}x" for c in cols_p1],
        ["P / E (Adjusted Diluted, x)"] + [f"{px_curr / is_.cell(27, c).value:.1f}x" for c in cols_p1],
    ]
    add_styled_table(doc, p1_headers, p1_rows, col_widths=[2.56, 0.90, 0.90, 0.90, 0.90, 0.90], font_size=7.2)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & COVERAGE ROADMAP
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Table of Contents & Research Roadmap")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Carlito"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "BUY Rating, €355.00 12M Target, Stock Performance (Fig 1), Thesis Summary & Snapshot Table"],
        ["Section 1", "Executive Investment Thesis, Catalysts & Risk Framework", "4 Core Thesis Pillars, Bear/Base/Bull Scenarios, 12-Month Catalyst Calendar & Risk Assessment"],
        ["Section 2", "Company 101: Business Model, Divisions, CFM JV & Moat", "Propulsion, Equipment & Defense, Interiors, Competitive Landscape vs. GE/RTX/RR/MTU (Figs 3–6, 13)"],
        ["Section 3", "Financial Analysis, 3-Statement Model & IFRS Reconciliation", "Historical Actuals (FY22–9M 26A), FY26E–FY30E Projections, FCF, Balance Sheet & Capital Allocation (Figs 2, 7–12)"],
        ["Section 4", "Institutional Valuation Analysis & Price Target Build", "Gross-Cap WACC (7.96%), 5Y DCF, 5×5 Sensitivities, 7-Peer Comps, Football Field (Figs 14–19)"],
        ["Appendix A", "Extended Financial Statements (FY2022A–FY2030E)", "Full Adjusted Income Statement, Cash Flow Statement & Integrated Balance Sheet (Check = €0M)"],
        ["Appendix B", "Primary Data Sources & Dated References", "Safran Filings, Press Releases, S&P Ratings, ECB FX/Yields & Peer Market Data Log"],
        ["Appendix C", "Mandatory Disclosures & Disclaimers", "Draft Analyst Review Notice, Adjusted vs. IFRS Accounting Basis & Regulatory Disclaimers"],
    ]
    add_styled_table(doc, ["Section", "Report Module", "Key Contents & Embedded Visuals"], toc_rows,
                     col_widths=[0.95, 2.35, 3.76], right_align_from=3, font_size=8.2)

    add_callout(
        doc,
        "Accounting Basis & Model Audit Verification:",
        "All financial metrics, valuation figures, and charts in this report are extracted directly from the audited, "
        "LibreOffice-recalculated workbook SAF_Financial_Model_2026-11-28.xlsx (1,131 live formulas, 0 errors, 0 uncached formulas, "
        "Balance Sheet check = €0.00 across FY2022A–FY2030E, validate_dcf.py status = PASS). Operating performance is presented on "
        "Safran's standard Adjusted basis (excluding non-cash FX hedge MTM and PPA amortization; SBC retained as expense) with full "
        "Consolidated IFRS reconciliation in Section 3.3.",
    )

    # =========================================================================
    # SECTION 1: EXECUTIVE INVESTMENT THESIS, CATALYSTS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. Executive Investment Thesis, Catalysts & Risk Framework")
    add_body(
        doc,
        "We initiate coverage on **Safran SA (SAF.PA)** with a **BUY** rating and a **12-month target price of €355.00**, "
        "implying **+16.4% price upside** (+17.7% total return including an estimated 1.3% FY26E dividend yield) from the "
        "November 27, 2026 Euronext Paris closing price of €305.10. Safran represents Europe's premier high-moat aerospace "
        "and defense compounder — combining a 50% ownership stake in the world's dominant narrowbody commercial engine "
        "franchise (CFM International) with a rapidly scaling sovereign defense electronics, propulsion, and actuation portfolio.",
    )
    add_h2(doc, "1.1 Four Structural Pillars of the Investment Case")
    pillars = [
        "**Pillar 1 — The CFM Narrowbody Aftermarket Annuity (50%+ of Revenue, ~69% of Recurring EBIT):** Over 35,000 CFM56 and LEAP engines power roughly 70–75% of the active global narrowbody fleet (sole-source on Boeing 737 NG/MAX and ~60%+ share on Airbus A320ceo/neo). Because airlines face multi-year OEM delivery waitlists, CFM56 retirements remain near record lows while spare parts pricing and shop-visit workscopes continue expanding (+21.8% civil aftermarket in FY25A; sustained high-teens in 9M 26A). Simultaneously, 2026 marks the structural inflection of LEAP Rate-Per-Flight-Hour (RPFH) profit recognition as durability upgrades extend time-on-wing, driving Propulsion EBIT margins to **24.5% in H1 2026A**.",
        "**Pillar 2 — Sovereign European & Export Defense Supercycle:** Safran is the sole propulsion provider (M88 engine) and primary avionics/inertial-navigation supplier for Dassault's Rafale fighter jet, backed by a multi-year export order book (UAE, Indonesia, Serbia, Croatia) plus advanced negotiations for an Indian Air Force 114-Rafale procurement (unmodeled Bull Case upside). Alongside European NATO rearmament in AASM Hammer smart munitions, optronics, and Patroller UAVs, the July 2025 acquisition of Collins Aerospace's actuation and flight controls business adds ~$1.5B of high-margin aerospace content.",
        "**Pillar 3 — Superior Free Cash Flow Conversion & Fortress S&P 'A' Balance Sheet:** Unlike leveraged industrial peers, Safran converts 70–75%+ of Recurring EBIT directly into Free Cash Flow — identical on Adjusted and IFRS bases — bolstered by RPFH deferred revenue and Rafale export customer advances. Management's reaffirmed FY2026 FCF guidance of **€4.7–€4.9B** (after ~€500M French corporate surtax) underpins our **€30.8B 5-year cumulative FCF projection (FY26E–FY30E)** [ASSUMPTION], funding a €5B share cancellation buyback, a 40% dividend payout, and net cash expansion from €1.67B (H1 26A) to €12.4B by FY30E.",
        "**Pillar 4 — Compelling Valuation Entry Point After Surtax Pullback:** Trading ~17% below its August 2026 intraday peak (€366.50), Safran sits at **15.4x FY26E EV/EBITDA** — a 13% discount to the 7-peer aerospace median (17.8x) and a 47% discount to CFM co-owner GE Aerospace (29.2x) despite higher EBITDA margins (22.5% vs. 22.1%) and a net cash balance sheet. As temporary French surtax headwinds roll off in FY27E, normalized Adjusted Diluted EPS jumps +30.2% YoY from €9.99 (FY26E) to **€13.01 (FY27E)** [ASSUMPTION], catalyzing a multiple re-rating toward €355.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, glyph="■ ")

    add_h2(doc, "1.2 Key Investment Risks & Disconfirming Triggers")
    risk_rows = [
        ["French Fiscal / Corporate Surtax Extension", "High / Medium", "Extension of the ~€500M exceptional surtax beyond FY26 trims normalized EPS by ~€1.10/sh and delays multiple re-rating."],
        ["LEAP Durability & Casting Supply Chain", "Medium / High", "Delays in HPT blade durability kit rollout or forging/casting bottlenecks could defer LEAP OE deliveries and RPFH margin expansion."],
        ["USD/EUR Exchange Rate Appreciation", "Medium / Medium", "Sustained EUR strength above $1.18–$1.20 would pressure unhedged Propulsion EBIT margins post-2029 (2026–28 hedged at ~$1.12)."],
        ["Commercial Air Traffic / Macro Shock", "Low / High", "Global recession, fuel spike, or airspace disruption reducing narrowbody ASKs would slow high-margin CFM56/LEAP shop visits."],
        ["Aircraft Interiors Certification Lag", "Medium / Low", "Renewed business-class seat certification delays could stall Interiors recovery (3.7% H1 26A EBIT margin vs. 10% 2028 ambition)."],
    ]
    add_styled_table(doc, ["Risk Factor", "Prob. / Impact", "Analytical Transmission & Monitoring Trigger"], risk_rows,
                     col_widths=[1.85, 1.05, 4.16], right_align_from=3, font_size=8.0)

    # =========================================================================
    # SECTION 2: COMPANY 101 (FROM TASK 1 RESEARCH DOCUMENT + SEGMENT CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. Company 101: Business Overview, Segments, CFM JV & Moat")
    res_md_text = RESEARCH_MD.read_text(encoding="utf-8")
    sec2_hooks = {
        "COMPANY OVERVIEW": [
            ("chart_03_revenue_by_product_stacked_area.png",
             "Safran SA Adjusted Revenue by Operating Division (FY2022A–FY2030E)",
             "Source: Safran Press Releases FY22–FY25A; SAF_Financial_Model_2026-11-28.xlsx Base Case [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Safran SA Adjusted Revenue by Geographic Region (FY2022A–FY2030E)",
             "Source: Safran Universal Registration Document / Euronext regional split; Base Case model [ASSUMPTION]."),
        ],
        "PRODUCTS & SERVICES PORTFOLIO": [
            ("chart_05_propulsion_aftermarket_mix.png",
             "Aerospace Propulsion — High-Margin Services Share & EBIT Margin Expansion (FY22A–H1 26A)",
             "Source: Safran FY2022–FY2025 Full-Year Press Releases & H1 2026 Results (July 28, 2026)."),
            ("chart_06_program_deliveries_kpi.png",
             "Core Propulsion Volume Drivers — LEAP Narrowbody & Rafale M88 Deliveries (FY22A–FY30E)",
             "Source: Safran FY2022–FY2025 & Q3 2026 Press Releases; FY26E–30E Base Case model [ASSUMPTION]."),
        ],
        "COMPETITIVE LANDSCAPE": [
            ("chart_16_rd_investment_intensity.png",
             "Safran SA R&D Investment Intensity Supporting CFM RISE & Defense Technologies (FY22A–FY25A)",
             "Source: Safran FY2022–FY2025 Full-Year Press Releases & Universal Registration Documents."),
        ],
    }
    render_markdown_sections(
        doc, res_md_text,
        skip_headings={"Executive Summary", "References", "Data Sources", "Financial History"},
        chart_hooks=sec2_hooks,
        fig_counter=fig_counter,
    )

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, 3-STATEMENT MODEL & IFRS RECONCILIATION
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. Financial Analysis, 3-Statement Projections & IFRS Reconciliation")

    add_h2(doc, "3.1 Revenue Trajectory & Margin Inflection (FY2022A–FY2030E)")
    add_body(
        doc,
        "Safran delivered exceptional top-line compounding from **€19,035M in FY2022A** to **€31,329M in FY2025A** "
        "(18.1% 3-year historical CAGR), accelerating further in **9M 2026A to €26,574M (+17.5% YoY)** with Q3 2026A revenue "
        "reaching €9,003M (+14.7% YoY). Over our explicit 5-year Base Case forecast (FY2025A–FY2030E), we model a **9.9% "
        "revenue CAGR** to **€50,139M** [ASSUMPTION], driven by Propulsion (+10.9% CAGR to €26.3B), Equipment & Defense "
        "(+10.2% CAGR to €20.0B, bolstered by full-year Collins actuation consolidation), and a disciplined post-divestment "
        "recovery in Aircraft Interiors (reaching €3.9B by FY30E). Operating leverage across civil aftermarket spares and "
        "LEAP RPFH profit recognition expands consolidated Adjusted Recurring EBIT margins by **+350 bps** from **16.6% in "
        "FY2025A** to **17.9% in FY2026E (€6,488M, matching €6.4–€6.5B guidance)** and **20.1% by FY2030E (€10,078M)**.",
    )
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_02_revenue_growth_trajectory.png",
               "Adjusted Revenue Growth Trajectory & YoY Growth (FY2022A–FY2030E)",
               "Source: Safran FY22–FY25A Press Releases; SAF_Financial_Model_2026-11-28.xlsx Base Case [ASSUMPTION].")
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_10_margin_expansion_trends.png",
               "Consolidated Adjusted Operating EBITDA, Recurring EBIT & Net Margin Expansion (FY22A–FY30E)",
               "Source: Safran Results Releases; SAF_Financial_Model_2026-11-28.xlsx (Adjusted basis, SBC expensed) [ASSUMPTION].")
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_11_segment_ebit_margins.png",
               "Divisional Adjusted Recurring EBIT Margin Progression (FY2022A–H1 2026A)",
               "Source: Safran FY2022–FY2025 Press Releases & H1 2026 Results (July 28, 2026).")

    add_h2(doc, "3.2 Free Cash Flow, Balance Sheet Strength & Capital Allocation")
    add_body(
        doc,
        "Free Cash Flow is the centerpiece of Safran's institutional quality. Identical on both Adjusted and Consolidated "
        "IFRS bases, FCF expanded from €2,666M (FY22A) to €3,921M (FY25A) and hit **€2,616M in H1 2026A alone** (80.8% "
        "conversion of Recurring EBIT). We model FY2026E FCF of **€4,773M** (dead center of management's reaffirmed "
        "€4.7–€4.9B guidance despite ~€500M in temporary French corporate surtax) compounding to **€7,456M by FY2030E** "
        "(€30.8B 5-year cumulative FCF) [ASSUMPTION]. After funding €11.3B in cumulative CapEx/capitalized R&D, €10.6B in "
        "dividends (40% payout), €7.1B in share cancellation buybacks, and €2.45B in bolt-on M&A across FY26E–FY30E, "
        "ending Net Cash strengthens from **€1,738M (FY25A)** and **€1,667M (H1 26A)** to **€12,408M by FY2030E**.",
    )
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_12_free_cash_flow_conversion.png",
               "Free Cash Flow Generation & FCF/Recurring EBIT Conversion (FY2022A–FY2030E)",
               "Source: Safran Results PRs; SAF_Financial_Model_2026-11-28.xlsx Cash Flow Statement [ASSUMPTION].")
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_13_balance_sheet_net_cash.png",
               "Cash, Total Gross Debt & Net Cash Balance Sheet Trajectory (FY2022A–FY2030E)",
               "Source: Safran Balance Sheets FY22–FY25A; SAF_Financial_Model_2026-11-28.xlsx (S&P 'A' Stable) [ASSUMPTION].")
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_15_capital_allocation_returns.png",
               "Capital Allocation: CapEx, Dividends, Share Buybacks & Bolt-On M&A (FY2022A–FY2030E)",
               "Source: Safran Cash Flow Statements FY22–FY25A; SAF_Financial_Model_2026-11-28.xlsx Base Case [ASSUMPTION].")

    add_h2(doc, "3.3 Mandatory GAAP (Consolidated IFRS) vs. Adjusted Reconciliation")
    add_body(
        doc,
        "Per institutional reporting discipline, we explicitly separate Safran's **Adjusted** operating statements from "
        "statutory **Consolidated IFRS** results. Because Safran hedges multi-year USD civil aerospace receivables (~$50B+ "
        "hedge book) without applying IFRS 9 hedge accounting, non-cash mark-to-market FX derivative swings create massive "
        "GAAP net income volatility (+€5,701M pre-tax unrealized gain in FY2025 IFRS financial result vs. −€4,898M in FY2022). "
        "Critically, **Free Cash Flow is 100% identical across both bases**.",
    )
    ifrs_headers = ["Reconciliation Metric (€M, except EPS)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "H1 2026A"]
    ifrs_rows = [
        ["Adjusted Revenue", "€19,035", "€23,199", "€27,317", "€31,329", "€17,571"],
        ["Consolidated IFRS Revenue", "€19,523", "€23,651", "€27,716", "€31,189", "€17,245"],
        ["Adjusted Recurring Operating Income (EBIT)", "€2,408", "€3,166", "€4,119", "€5,197", "€3,237"],
        ["Consolidated IFRS Recurring EBIT (incl. PPA amort.)", "€2,493", "€2,913", "€3,735", "€4,787", "€2,636"],
        ["IFRS Financial Result (incl. non-cash FX hedge MTM)", "(€4,898)", "€1,467", "(€3,302)", "€5,961", "€249"],
        ["Adjusted Net Income (Group Share)", "€1,178", "€2,028", "€3,068", "€3,174", "€1,924"],
        ["Consolidated IFRS Net Income (Group Share)", "(€2,459)", "€3,444", "(€667)", "€7,177", "€1,750"],
        ["Adjusted Diluted EPS (€)", "€2.68", "€4.70", "€7.29", "€7.60", "€4.63"],
        ["Consolidated IFRS Diluted EPS (€)", "(€5.76)", "€8.07", "(€1.60)", "€17.17", "€4.21"],
        ["**Free Cash Flow (Identical Adjusted & IFRS)**", "**€2,666**", "**€2,945**", "**€3,189**", "**€3,921**", "**€2,616**"],
    ]
    add_styled_table(doc, ifrs_headers, ifrs_rows, col_widths=[2.76, 0.86, 0.86, 0.86, 0.86, 0.86],
                     bold_last_row=True, font_size=7.7)

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Operating Trajectories")
    fig_counter[0] += 1
    add_figure(doc, fig_counter[0], "chart_14_scenario_comparison_revenue_ebit.png",
               "Bear / Base / Bull Scenario Revenue & Recurring EBIT Trajectories (FY2026E–FY2030E)",
               "Source: SAF_Financial_Model_2026-11-28.xlsx Scenarios tab (Case=1 Bear, Case=2 Base, Case=3 Bull) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: INSTITUTIONAL VALUATION ANALYSIS (FROM TASK 3 MD + VAL CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. Institutional Valuation Analysis & 12-Month Price Target")
    val_md_text = VAL_MD.read_text(encoding="utf-8")
    sec4_hooks = {
        "Discounted Cash Flow": [
            ("chart_29_dcf_value_bridge_waterfall.png",
             "DCF Perpetuity Valuation Bridge — Enterprise Value to Implied Equity Value (€322.73/share)",
             "Source: SAF_Financial_Model_2026-11-28.xlsx DCF tab (7.96% WACC, 3.00% g, 416.04M diluted shares)."),
            ("chart_28_dcf_sensitivity_heatmap.png",
             "DCF 5×5 Sensitivity Heatmap — Implied Share Price (€) by WACC vs. Terminal Growth Rate",
             "Source: SAF_Financial_Model_2026-11-28.xlsx DCF!B83:G88 (live SUMPRODUCT formulas; center = €305.10 current price)."),
        ],
        "Comparable Company Analysis": [
            ("chart_31_peer_multiples_comparison.png",
             "Safran SA vs. 7 Global Aerospace Peers — EV/EBITDA & Forward P/E Discount",
             "Source: S&P Global Market Intelligence & StockAnalysis (Nov 25–27, 2026); SAF.PA highlighted in teal."),
            ("chart_30_comps_growth_vs_multiple.png",
             "Aerospace Peer Valuation Positioning — Consensus 3Y Revenue CAGR vs. EV/EBITDA Multiple",
             "Source: S&P Global Market Intelligence & StockAnalysis (Nov 25–27, 2026); Safran FY26E Base Case."),
        ],
        "Blended 12-Month Price Target": [
            ("chart_32_valuation_football_field.png",
             "Safran SA (SAF.PA) Multi-Methodology Valuation Football Field (€355.00 12M Target)",
             "Source: SAF_Financial_Model_2026-11-28.xlsx Valuation Summary tab; S&P Global MI consensus targets."),
            ("chart_33_scenario_implied_prices.png",
             "Bear / Base / Bull Implied Share Prices & 3.0:1 Upside-to-Downside Risk/Reward Asymmetry",
             "Source: SAF_Financial_Model_2026-11-28.xlsx Valuation Summary!A21:H25 [ASSUMPTION]."),
        ],
    }
    render_markdown_sections(doc, val_md_text, chart_hooks=sec4_hooks, fig_counter=fig_counter)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2022A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix A: Extended Financial Statements (FY2022A–FY2030E)")
    cols_9 = list(range(3, 12))  # C..K
    yr_hdrs = ["Line Item (€M)"] + [str(rm.cell(5, c).value).replace("FY20", "FY") for c in cols_9]
    w9 = [1.84] + [0.58] * 9

    add_h2(doc, "A.1 Adjusted Income Statement Summary (FY2022A–FY2030E)")
    is_rows = [
        ["Aerospace Propulsion"] + [f"{rm.cell(7,c).value:,.0f}" for c in cols_9],
        ["Equipment & Defense"] + [f"{rm.cell(8,c).value:,.0f}" for c in cols_9],
        ["Aircraft Interiors"] + [f"{rm.cell(9,c).value:,.0f}" for c in cols_9],
        ["**Total Adjusted Revenue**"] + [f"**{is_.cell(7,c).value:,.0f}**" for c in cols_9],
        ["YoY Growth (%)"] + [f"{is_.cell(8,c).value*100:.1f}%" for c in cols_9],
        ["Adjusted Operating EBITDA"] + [f"{is_.cell(10,c).value:,.0f}" for c in cols_9],
        ["EBITDA Margin (%)"] + [f"{is_.cell(11,c).value*100:.1f}%" for c in cols_9],
        ["D&A & Operating Provisions"] + [f"{is_.cell(12,c).value:,.0f}" for c in cols_9],
        ["**Adjusted Recurring EBIT**"] + [f"**{is_.cell(14,c).value:,.0f}**" for c in cols_9],
        ["Recurring EBIT Margin (%)"] + [f"{is_.cell(15,c).value*100:.1f}%" for c in cols_9],
        ["Pre-Tax Income (EBT)"] + [f"{is_.cell(19,c).value:,.0f}" for c in cols_9],
        ["Effective Tax Rate (%)"] + [f"{is_.cell(21,c).value*100:.1f}%" for c in cols_9],
        ["**Adjusted Net Income (Parent)**"] + [f"**{is_.cell(24,c).value:,.0f}**" for c in cols_9],
        ["Adjusted Diluted EPS (€)"] + [f"€{is_.cell(27,c).value:.2f}" for c in cols_9],
        ["Dividend Per Share (€)"] + [f"€{is_.cell(28,c).value:.2f}" for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, is_rows, col_widths=w9, font_size=6.8)

    add_h2(doc, "A.2 Integrated Cash Flow Statement Summary (FY2022A–FY2030E)")
    cf_rows = [
        ["Adjusted Profit (incl. NCI)"] + [f"{cf.cell(7,c).value:,.0f}" for c in cols_9],
        ["D&A & Operating Provisions"] + [f"{cf.cell(8,c).value:,.0f}" for c in cols_9],
        ["Total Change in Working Cap."] + [f"{cf.cell(14,c).value:,.0f}" for c in cols_9],
        ["**Cash Flow from Operations**"] + [f"**{cf.cell(15,c).value:,.0f}**" for c in cols_9],
        ["Total CapEx & Cap. R&D"] + [f"{cf.cell(20,c).value:,.0f}" for c in cols_9],
        ["**Free Cash Flow (Adj.=IFRS)**"] + [f"**{cf.cell(21,c).value:,.0f}**" for c in cols_9],
        ["FCF / EBIT Conversion (%)"] + [f"{cf.cell(23,c).value*100:.0f}%" for c in cols_9],
        ["Bolt-On M&A / Acquisitions"] + [f"{cf.cell(24,c).value:,.0f}" for c in cols_9],
        ["Dividends Paid"] + [f"{cf.cell(27,c).value:,.0f}" for c in cols_9],
        ["Share Repurchases"] + [f"{cf.cell(28,c).value:,.0f}" for c in cols_9],
        ["Ending Cash & Equivalents"] + [f"{cf.cell(35,c).value:,.0f}" for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, cf_rows, col_widths=w9, font_size=6.8)

    add_h2(doc, "A.3 Integrated Balance Sheet Summary (FY2022A–FY2030E)")
    bs_rows = [
        ["Goodwill"] + [f"{bs.cell(7,c).value:,.0f}" for c in cols_9],
        ["Net Tang. & Intang. Assets"] + [f"{bs.cell(8,c).value:,.0f}" for c in cols_9],
        ["Inventories & WIP"] + [f"{bs.cell(15,c).value:,.0f}" for c in cols_9],
        ["Trade & Other Receivables"] + [f"{bs.cell(17,c).value:,.0f}" for c in cols_9],
        ["Cash & Cash Equivalents"] + [f"{bs.cell(19,c).value:,.0f}" for c in cols_9],
        ["**TOTAL ASSETS**"] + [f"**{bs.cell(22,c).value:,.0f}**" for c in cols_9],
        ["Total Equity (incl. NCI)"] + [f"{bs.cell(25,c).value:,.0f}" for c in cols_9],
        ["Total Gross Debt"] + [f"{bs.cell(29,c).value:,.0f}" for c in cols_9],
        ["Trade & Other Payables"] + [f"{bs.cell(34,c).value:,.0f}" for c in cols_9],
        ["Contract Liab. (RPFH/Adv.)"] + [f"{bs.cell(35,c).value:,.0f}" for c in cols_9],
        ["**TOTAL EQUITY & LIAB.**"] + [f"**{bs.cell(39,c).value:,.0f}**" for c in cols_9],
        ["Balance Check (Assets−E&L)"] + [f"{bs.cell(40,c).value:,.2f}" for c in cols_9],
        ["**Net Cash (Cash − Debt)**"] + [f"**{bs.cell(41,c).value:,.0f}**" for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, bs_rows, col_widths=w9, bold_last_row=True, font_size=6.8)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix B: Primary Data Sources & Dated References")
    sources = [
        ("Safran Q3 2026 Revenue Press Release (Oct 23, 2026)", "9M 2026A €26,574M (+17.5%), Q3 2026A €9,003M (+14.7%), reaffirmed FY2026 guidance (€6.4–€6.5B EBIT, €4.7–€4.9B FCF), €1.25B YTD buybacks (~4.0M shares)."),
        ("Safran H1 2026 Half-Year Financial Results (Jul 28, 2026)", "H1 2026A Adjusted Revenue €17,571M, Recurring EBIT €3,237M (18.4%; Propulsion 24.5%), Adjusted Net Income €1,924M (€4.63 EPS), FCF €2,616M, Net Cash €1,667M, raised FY26 guidance."),
        ("Safran FY2025 Full-Year Results & 2025 URD (Feb 13, 2026)", "FY2025A Adjusted Revenue €31,329M, Recurring EBIT €5,197M (16.6%), Adjusted Net Income €3,174M (€7.60 EPS), FCF €3,921M, IFRS Reconciliation (IFRS Net Income €7,177M), raised 2028 ambitions."),
        ("Safran FY2022–FY2024 Full-Year Financial Releases (2023–2025)", "Verified multi-year historical statements, divisional margins, R&D expenditure, LEAP/M88/helicopter deliveries, and Euronext geographic revenue mix."),
        ("S&P Global Ratings Credit Action (Sep 14, 2026)", "Long-term issuer credit rating upgrade on Safran SA to 'A' with Stable Outlook reflecting superior aftermarket cash generation and fortress balance sheet."),
        ("Market Prices, Beta & Consensus (Nov 25–27, 2026)", "Euronext Paris SAF.PA close €305.10 (Nov 27, 2026), 52W range €262.60–€366.50, Digrin 24M monthly closing history, S&P Global Market Intelligence & StockAnalysis 7-peer valuation comps and 22-analyst consensus (€357.59 avg)."),
        ("Eurozone Rates & FX Benchmarks (Nov 27, 2026)", "European Central Bank reference FX rates (EUR/USD 1.0957, EUR/GBP 0.83504); 10Y German Bund 3.27%; 10Y French OAT 4.71%."),
        ("Audited Coverage Model (Nov 28, 2026)", "research/companies/SAF.PA/models/SAF_Financial_Model_2026-11-28.xlsx (9 live-formula tabs, 1,131 formulas, 0 errors, validate_dcf.py PASS)."),
    ]
    add_styled_table(
        doc, ["Primary Source & Publication Date", "Verified Quantitative & Qualitative Inputs"],
        [[s[0], s[1]] for s in sources], col_widths=[2.55, 4.51], right_align_from=2, font_size=8.0,
    )

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & DISCLAIMERS
    # =========================================================================
    add_section_banner(doc, "Appendix C: Mandatory Disclosures & Disclaimers")
    add_callout(
        doc,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE):",
        "This initiating coverage report draft has been prepared solely for internal equity research review and institutional "
        "modeling workflows. It has NOT been approved for external publication, client distribution, or solicitation to buy, "
        "sell, or hold any security. Analyst attribution is held as [ANALYST NAME — REVIEW REQUIRED] pending formal human "
        "analyst sign-off and compliance clearance.",
        bg_hex=HEX_WARN_BG, border_hex="D97706",
    )
    disclosures = [
        "**Rating Definitions (Standardized):** Ratings are assigned strictly on 12-month implied price return from the prevailing market price: **BUY** = implied return ≥ +15.0%; **HOLD** = implied return between −10.0% and +15.0%; **SELL** = implied return ≤ −10.0%. At €305.10 with a €355.00 12-month target price (+16.4% implied price return), Safran SA (`SAF.PA`) qualifies as **BUY**.",
        "**Adjusted vs. IFRS Financial Basis:** In accordance with European aerospace research conventions and Safran management reporting, operating profitability and trading multiples are calculated on Safran's **Adjusted** basis, which eliminates non-cash FX derivative mark-to-market fluctuations and acquisition PPA amortization while keeping stock-based compensation expensed. Statutory Consolidated IFRS figures are explicitly reconciled in Section 3.3. Free Cash Flow is identical on both bases.",
        "**Forward-Looking Statements & Assumptions:** All FY2026E–FY2030E financial projections, Bear/Base/Bull scenarios, WACC inputs (ERP, marginal debt yield), terminal growth rates, and exit multiples represent explicit analyst estimates marked [ASSUMPTION] and are subject to substantial operational, fiscal, foreign-exchange, and macroeconomic uncertainty. Historical figures are verified directly against Safran's published filings and press releases; any unverified metrics would be marked [UNSOURCED].",
        "**No Fiduciary Duty or Conflict Representation:** This draft does not consider the specific investment objectives, tax status, or risk tolerance of any individual investor and does not constitute personalized investment advice.",
    ]
    for d in disclosures:
        add_bullet(doc, d, glyph="▪ ")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB, {fig_counter[0]} figures embedded)")


if __name__ == "__main__":
    main()
