#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage report for
MTU Aero Engines AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE) into:
  research/companies/MTXGn.DE/reports/MTXGn.DE_Initiation_Report_2026-11-30.docx

Reads strictly from verified local deliverables:
  - research/companies/MTXGn.DE/models/MTXGn.DE_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/MTXGn.DE/reports/MTXGn.DE_Research_Document_2026-11-30.md
  - research/companies/MTXGn.DE/reports/MTXGn.DE_Valuation_Analysis_2026-11-30.md
  - research/companies/MTXGn.DE/reports/charts/*.png (all 22 verified 300 DPI PNGs)
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path("/home/antigravity/edipal/equity-research")
BASE = REPO / "research/companies/MTXGn.DE"
MODEL_PATH = BASE / "models/MTXGn.DE_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE / "reports/MTXGn.DE_Research_Document_2026-11-30.md"
VAL_MD = BASE / "reports/MTXGn.DE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/MTXGn.DE_Initiation_Report_2026-11-30.docx"

# Institutional Palette (matches charts)
HEX_NAVY = "1B365D"
HEX_STEEL = "2C5E8A"
HEX_TEAL = "1F8A70"
HEX_LIGHT_BG = "F1F5F9"
HEX_ALT_ROW = "F8FAFC"
HEX_CALLOUT_BG = "EBF3FA"
HEX_WARN_BG = "FFF7ED"
HEX_BORDER = "CBD5E1"

RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_STEEL = RGBColor(0x2C, 0x5E, 0x8A)
RGB_TEAL = RGBColor(0x1F, 0x8A, 0x70)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x52, 0x60, 0x6D)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0xB8, 0x3B, 0x3B)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80) -> None:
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
        f"</w:tblBorders>"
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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 8.0) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Carlito")
    rFonts.set(qn("w:hAnsi"), "Carlito")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), HEX_STEEL)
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


def clean_plain_text(text: str) -> str:
    """Remove any stray markdown or LaTeX syntax cleanly for tables/runs."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    text = text.replace("\\$", "$")
    text = text.replace("$R_f$", "Rf").replace("$K_e$", "Ke").replace("$K_d$", "Kd")
    text = text.replace("$\\beta$", "Beta").replace("\\times", "×").replace("\\cdot", "·")
    text = text.replace("\\%", "%").replace("\\text{", "").replace("\\mathbf{", "")
    text = re.sub(r"\$([^\$]+)\$", r"\1", text)
    text = text.replace("`", "")
    return text


def add_inline_formatted_runs(p, text: str, base_size: float = 9.4, base_color=RGB_DARK) -> None:
    """Parse **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    text = text.replace("\\$", "$")
    text = text.replace("$R_f$", "Rf").replace("$K_e$", "Ke").replace("$K_d$", "Kd")
    text = text.replace("$\\beta$", "Beta").replace("\\times", "×").replace("\\cdot", "·")
    text = text.replace("\\%", "%")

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
            r = p.add_run(part.replace("**", "").replace("##", ""))
        if not r.font.name:
            r.font.name = "Carlito"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_banner(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>'
    )
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Carlito"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_h2(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_plain_text(text))
    r.font.name = "Carlito"
    r.font.size = Pt(11.2)
    r.font.bold = True
    r.font.color.rgb = RGB_STEEL


def add_h3(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6.5)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_plain_text(text))
    r.font.name = "Carlito"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body(doc: Document, text: str, space_after: float = 4.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_inline_formatted_runs(p, text, base_size=9.3, base_color=RGB_DARK)


def add_bullet(doc: Document, text: str, glyph: str = "• ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.2)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(glyph)
    rb.font.name = "Carlito"
    rb.font.size = Pt(9.3)
    rb.font.bold = True
    rb.font.color.rgb = RGB_STEEL
    add_inline_formatted_runs(p, text, base_size=9.3, base_color=RGB_DARK)


def add_callout(
    doc: Document, title: str, body: str, bg_hex: str = HEX_CALLOUT_BG, border_hex: str = HEX_STEEL
) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, bg_hex)
    set_cell_margins(cell, top=75, bottom=75, left=125, right=105)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
            f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
            f"</w:tcBorders>"
        )
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "  ")
    rt.font.name = "Carlito"
    rt.font.size = Pt(9.2)
    rt.font.bold = True
    rt.font.color.rgb = RGB_NAVY
    add_inline_formatted_runs(p, body, base_size=9.0, base_color=RGB_DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3.5)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_last_row: bool = False,
    font_size: float = 7.8,
) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False if col_widths else True
    set_table_borders(tbl)

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=48, bottom=48, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_plain_text(re.sub(r"\*\*|\*", "", h)))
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
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(raw).strip()
            txt_clean = clean_plain_text(re.sub(r"\*\*|\*", "", txt))
            r = p.add_run(txt_clean)
            r.font.name = "Carlito"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold_row or (j == 0 and txt.startswith("**"))
            r.font.color.rgb = RGB_NAVY if is_tot else RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3.5)


def add_figure(
    doc: Document, fig_num: int, filename: str, caption: str, source: str, width_in: float = 5.90
) -> None:
    fpath = CHARTS_DIR / filename
    if not fpath.exists():
        raise FileNotFoundError(f"Missing chart PNG: {fpath}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(1.5)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Carlito"
    r1.font.size = Pt(9.0)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.font.name = "Carlito"
    r2.font.size = Pt(9.0)
    r2.font.bold = True
    r2.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fpath), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(source)
    rs.font.name = "Carlito"
    rs.font.size = Pt(7.5)
    rs.font.italic = True
    rs.font.color.rgb = RGB_MUTED


def render_markdown_sections(
    doc: Document,
    md_text: str,
    include_headings: set[str] | None = None,
    skip_headings: set[str] | None = None,
    chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None,
    fig_counter: list[int] | None = None,
) -> None:
    """Convert structured markdown into clean native Word elements without raw markdown tokens."""
    skip_headings = skip_headings or set()
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    active = include_headings is None
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Top H1 or metadata header block before first ##
        if stripped.startswith("# ") and not stripped.startswith("## "):
            i += 1
            continue

        if stripped.startswith("## "):
            heading = stripped[3:].strip()
            if include_headings is not None:
                active = any(inc.lower() in heading.lower() for inc in include_headings)
            else:
                active = not any(sk.lower() in heading.lower() for sk in skip_headings)
            if active:
                add_h2(doc, heading)
                for hook_key, figs in chart_hooks.items():
                    if hook_key.lower() in heading.lower():
                        for fname, cap, src in figs:
                            fig_counter[0] += 1
                            add_figure(doc, fig_counter[0], fname, cap, src)
            i += 1
            continue

        if not active:
            i += 1
            continue

        # Skip raw metadata lines that start with **Report Date:** etc. at top of doc
        if stripped.startswith("**DRAFT") or stripped.startswith("**Report Date:"):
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
            add_callout(doc, "Analytical Note:", q_text)
            continue

        # Markdown table
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            hdr = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                # Pad/trim to header width defensively
                if len(row_cells) < len(hdr):
                    row_cells += [""] * (len(hdr) - len(row_cells))
                elif len(row_cells) > len(hdr):
                    row_cells = row_cells[: len(hdr)]
                trows.append(row_cells)
                i += 1
            ncols = len(hdr)
            numeric_cols = 0
            for r in trows[:4]:
                for c in r[1:]:
                    if re.search(r"[€$%\d]", c):
                        numeric_cols += 1
            right_from = 1 if numeric_cols >= max(2, ncols - 1) else ncols
            fsize = 6.7 if ncols >= 9 else (7.1 if ncols >= 7 else (7.5 if ncols >= 5 else 8.0))
            bold_last = bool(
                trows
                and any(
                    kw in trows[-1][0].lower()
                    for kw in ["total", "blended", "probability-weighted", "mtu aero engines"]
                )
            )
            add_styled_table(doc, hdr, trows, right_align_from=right_from, bold_last_row=bold_last, font_size=fsize)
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

        # Regular paragraph
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith(("#", "|", ">", "-", "*", "•"))
                or re.match(r"^\d+\.\s+", nxt)
                or nxt == "---"
            ):
                break
            para_lines.append(nxt)
            i += 1
        add_body(doc, " ".join(para_lines))


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v * 100:.1f}%"


def fmt_eur(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"(€{abs(v):,.2f})" if v < 0 else f"€{v:,.2f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    is_ = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    doc = Document()

    # Configure default styles cleanly
    for st_name in ["Normal", "Heading 1", "Heading 2", "Heading 3"]:
        st = doc.styles[st_name]
        st.font.name = "Carlito"

    # Page layout: US Letter, 0.65" top/bottom, 0.70" left/right -> 7.10" usable width
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.62)
        sec.bottom_margin = Inches(0.62)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header with prominent DRAFT banner
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hp.paragraph_format.space_after = Pt(2)
        hpPr = hp._p.get_or_add_pPr()
        hpPr.append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{HEX_BORDER}"/></w:pBdr>'
            )
        )
        r_d = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        r_d.font.name = "Carlito"
        r_d.font.size = Pt(7.5)
        r_d.font.bold = True
        r_d.font.color.rgb = RGB_RED
        r_t = hp.add_run("   |   MTU Aero Engines AG (XETRA: MTX.DE | MTXGn.DE) — Initiating Coverage")
        r_t.font.name = "Carlito"
        r_t.font.size = Pt(7.5)
        r_t.font.color.rgb = RGB_MUTED

        # Running Footer with Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fpPr = fp._p.get_or_add_pPr()
        fpPr.append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="2" w:color="{HEX_BORDER}"/></w:pBdr>'
            )
        )
        r_fl = fp.add_run(
            "[ANALYST NAME — REVIEW REQUIRED]  |  European Aerospace & Defense (DAX 40)  |  November 30, 2026   —   Page "
        )
        r_fl.font.name = "Carlito"
        r_fl.font.size = Pt(7.4)
        r_fl.font.color.rgb = RGB_MUTED
        r_pg = fp.add_run()
        r_pg.font.name = "Carlito"
        r_pg.font.size = Pt(7.4)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        r_of = fp.add_run(" of ")
        r_of.font.name = "Carlito"
        r_of.font.size = Pt(7.4)
        r_of.font.color.rgb = RGB_MUTED
        r_np = fp.add_run()
        r_np.font.name = "Carlito"
        r_np.font.size = Pt(7.4)
        r_np.font.color.rgb = RGB_MUTED
        add_field(r_np, "NUMPAGES")

    px_curr = float(dcf["C8"].value)       # 353.90
    tgt_round = float(vs["B7"].value)      # 431.00
    tgt_raw = float(vs["E7"].value)        # 430.89
    imp_ret = float(vs["B8"].value)        # 0.21786
    mkt_cap = float(dcf["C12"].value)      # 19064.95
    ev_curr = float(dcf["C18"].value)      # 20228.95
    wacc_val = float(dcf["C19"].value)     # 0.07780
    g_val = float(dcf["C20"].value)        # 0.025

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast.autofit = False
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width, c_right.width = Inches(4.95), Inches(2.15)
    set_cell_bg(c_left, HEX_NAVY)
    set_cell_bg(c_right, HEX_NAVY)
    set_cell_margins(c_left, top=55, bottom=55, left=100, right=60)
    set_cell_margins(c_right, top=55, bottom=55, left=60, right=100)

    p1 = c_left.paragraphs[0]
    p1.paragraph_format.space_after = Pt(1)
    r = p1.add_run("INITIATING COVERAGE  |  EUROPEAN AEROSPACE & DEFENSE (DAX 40)")
    r.font.name = "Carlito"
    r.font.size = Pt(8.0)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    p2 = c_left.add_paragraph()
    p2.paragraph_format.space_after = Pt(1)
    r = p2.add_run("MTU Aero Engines AG (XETRA: MTX.DE)")
    r.font.name = "Carlito"
    r.font.size = Pt(16.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    p3 = c_left.add_paragraph()
    p3.paragraph_format.space_after = Pt(0)
    r = p3.add_run("Pure-Play Propulsion Compounder at a Historic Cash Conversion Inflection [Ticker: MTXGn.DE]")
    r.font.name = "Carlito"
    r.font.size = Pt(8.6)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr1.paragraph_format.space_after = Pt(1)
    r = pr1.add_run("RATING: BUY")
    r.font.name = "Carlito"
    r.font.size = Pt(14.0)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x6E, 0xE7, 0xB7)
    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr2.paragraph_format.space_after = Pt(1)
    r = pr2.add_run(f"12M Target Price: €{tgt_round:.2f}")
    r.font.name = "Carlito"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr3.paragraph_format.space_after = Pt(0)
    r = pr3.add_run(f"Current: €{px_curr:.2f}  |  Upside: +{imp_ret*100:.1f}%")
    r.font.name = "Carlito"
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # Compact Market & Analyst Metadata Strip (3 rows x 4 cols)
    meta = doc.add_table(rows=3, cols=4)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta.autofit = False
    mw = [1.55, 2.00, 1.55, 2.00]
    meta_data = [
        ("Exchange / Currency", "XETRA (MTX.DE) / EUR (€)", "Market Cap / EV", f"€{mkt_cap/1000:.2f}B / €{ev_curr/1000:.2f}B"),
        ("52-Week Range (€)", "€265.20 – €400.21", "Diluted Shares / Credit", "53.871M / Moody's Baa2, Fitch BBB"),
        ("Report / Price Date", "Nov 30, 2026 (Nov 27 close)", "Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for r_i, (k1, v1, k2, v2) in enumerate(meta_data):
        for c_i, txt in enumerate([k1, v1, k2, v2]):
            cell = meta.cell(r_i, c_i)
            cell.width = Inches(mw[c_i])
            set_cell_bg(cell, HEX_LIGHT_BG if c_i % 2 == 0 else "FFFFFF")
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(txt)
            run.font.name = "Carlito"
            run.font.size = Pt(7.4)
            run.font.bold = (c_i % 2 == 0)
            run.font.color.rgb = RGB_NAVY if c_i % 2 == 0 else RGB_DARK
    set_table_borders(meta)

    # Figure 1 on Page 1 (compact height so entire tear sheet + 12-row summary table fits cleanly on Page 1)
    fig_counter = [1]
    p_cap1 = doc.add_paragraph()
    p_cap1.paragraph_format.space_before = Pt(3)
    p_cap1.paragraph_format.space_after = Pt(1)
    r1a = p_cap1.add_run("Figure 1: ")
    r1a.font.name, r1a.font.size, r1a.font.bold, r1a.font.color.rgb = "Carlito", Pt(8.4), True, RGB_NAVY
    r1b = p_cap1.add_run("MTU Aero Engines (XETRA: MTX.DE) 24-Month Share Price Performance & €431.00 12M Target")
    r1b.font.name, r1b.font.size, r1b.font.bold, r1b.font.color.rgb = "Carlito", Pt(8.4), True, RGB_DARK
    p_img1 = doc.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_before = Pt(0)
    p_img1.paragraph_format.space_after = Pt(1)
    p_img1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    p_src1 = doc.add_paragraph()
    p_src1.paragraph_format.space_before = Pt(0)
    p_src1.paragraph_format.space_after = Pt(2.5)
    rs1 = p_src1.add_run("Source: Yahoo Finance daily closes (MTX.DE, SAF.PA, ^GDAXI) through Nov 27, 2026; 12M Target €431.00 [ASSUMPTION].")
    rs1.font.name, rs1.font.size, rs1.font.italic, rs1.font.color.rgb = "Carlito", Pt(7.1), True, RGB_MUTED

    tearsheet_bullets = [
        "**Initiate with BUY and €431.00 12M Target (+21.8% Upside):** Trades at 11.2x LTM EV/EBITDA and 17.3x FY27E P/E — a 42% EV/EBITDA discount to the 8-peer aerospace median (19.3x) despite ~15% EBIT margins and €29.8B backlog (>3.1 yrs visibility).",
        "**The 2027 GTF Powder Metal Cash Inflection (CCR 39% → 81%+):** Final ~€225M GTF customer settlements conclude in FY26E. Base Case FCF surges +67% YoY from €543M (FY26E, 54.6% CCR) to €907M (FY27E, 81.4% CCR) and €1,391M by FY30E, flipping MTU to Net Cash (€291M) in FY27E [ASSUMPTION].",
        "**Capital Markets Day 2030 Anchors Compounding:** Nov 30, 2026 CMD targets €13–€14B revenue, 14.5%–15.5% Adj. EBIT margin, and 80%–100% CCR. Base Case models €13.52B revenue (+9.2% CAGR), €2.06B EBIT (15.3%), and DPS compounding to €11.26 (40% payout) [ASSUMPTION].",
        "**Asymmetric 3.5:1 Risk/Reward & Clean Capital Structure:** Bull €519.72 (+46.9%) vs. Bear €343.35 (−3.0%). Jan 2026 €600M 2033 CB (€578.29 strike, +63% OTM) is anti-dilutive and kept in €2.67B Gross Debt (incl. €470M IFRS 16 leases) with zero double-counting.",
    ]
    for b in tearsheet_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.16)
        p.paragraph_format.first_line_indent = Inches(-0.11)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.4)
        p.paragraph_format.line_spacing = 1.03
        rb = p.add_run("■ ")
        rb.font.name = "Carlito"
        rb.font.size = Pt(7.8)
        rb.font.bold = True
        rb.font.color.rgb = RGB_STEEL
        add_inline_formatted_runs(p, b, base_size=7.8, base_color=RGB_DARK)

    # Page 1 Bottom Summary Financial Table (FY2023A – FY2027E: cols C, D, E, G, H)
    p_tbl_hdr = doc.add_paragraph()
    p_tbl_hdr.paragraph_format.space_before = Pt(2)
    p_tbl_hdr.paragraph_format.space_after = Pt(1)
    r_th = p_tbl_hdr.add_run(
        "Summary Financial & Valuation Metrics (EUR Millions except Per-Share & Multiples | IFRS Primary + Adjusted KPI Memo)"
    )
    r_th.font.name = "Carlito"
    r_th.font.size = Pt(7.6)
    r_th.font.bold = True
    r_th.font.color.rgb = RGB_NAVY

    cols_p1 = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_headers = ["Metric (€M / € / x)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Adjusted Revenue (€M)"] + [fmt_m(rm.cell(14, c).value) for c in cols_p1],
        ["  YoY Adjusted Growth (%)"] + [fmt_pct(rm.cell(15, c).value) for c in cols_p1],
        ["Reported IFRS Revenue (€M)"] + [fmt_m(is_.cell(6, c).value) for c in cols_p1],
        ["Adjusted EBIT (€M)"] + [fmt_m(is_.cell(41, c).value) for c in cols_p1],
        ["  Adjusted EBIT Margin (%)"] + [fmt_pct(is_.cell(42, c).value) for c in cols_p1],
        ["Reported IFRS EBITDA (€M)"] + [fmt_m(is_.cell(21, c).value) for c in cols_p1],
        ["Diluted EPS (IFRS, €)"] + [fmt_eur(is_.cell(36, c).value) for c in cols_p1],
        ["Free Cash Flow (CFO − CapEx, €M)"] + [fmt_m(cf.cell(33, c).value) for c in cols_p1],
        ["Cash Conversion Rate (CCR, %)"] + [fmt_pct(cf.cell(36, c).value) for c in cols_p1],
        ["Net Financial Debt / (Cash) (€M)"] + [fmt_m(bs.cell(45, c).value) for c in cols_p1],
        ["EV / IFRS EBITDA (x)"] + [
            "NM" if c == 3 else f"{ev_curr / is_.cell(21, c).value:.1f}x" for c in cols_p1
        ],
        ["P / E (Diluted, x)"] + [
            "NM" if is_.cell(36, c).value <= 0 else f"{px_curr / is_.cell(36, c).value:.1f}x" for c in cols_p1
        ],
    ]
    # Compact single-line table specifically for Page 1 tear sheet
    tbl_p1 = doc.add_table(rows=1 + len(p1_rows), cols=6)
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_p1.autofit = False
    set_table_borders(tbl_p1)
    p1w = [2.60, 0.90, 0.90, 0.90, 0.90, 0.90]
    for j, h in enumerate(p1_headers):
        cell = tbl_p1.rows[0].cells[j]
        cell.width = Inches(p1w[j])
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=26, bottom=26, left=45, right=45)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= 1 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(0), Pt(0)
        r = p.add_run(h)
        r.font.name, r.font.size, r.font.bold, r.font.color.rgb = "Carlito", Pt(7.1), True, RGB_WHITE
    for i, rvals in enumerate(p1_rows):
        row = tbl_p1.rows[i + 1]
        bg = HEX_ALT_ROW if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(rvals):
            cell = row.cells[j]
            cell.width = Inches(p1w[j])
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(0), Pt(0)
            r = p.add_run(val)
            r.font.name, r.font.size, r.font.color.rgb = "Carlito", Pt(7.0), RGB_DARK
            r.font.bold = j == 0 and not val.startswith("  ")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & COVERAGE ROADMAP
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Table of Contents & Research Roadmap")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Carlito"
    r_toc.font.size = Pt(9.2)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet", "BUY Rating, €431.00 12M Target (+21.8%), Stock Performance (Fig 1), 4 Thesis Bullets & Snapshot"],
        ["Section 1", "Executive Investment Thesis, Catalysts & Risk Matrix", "4 Core Pillars, FY26E–FY30E Growth Trajectory (Fig 2), 12M Catalyst Calendar & Top Risks"],
        ["Section 2", "Company 101: Overview, Governance, Programs & GTM", "OEM vs. MRO Economics, CEO Transition, €29.8B Backlog, AeroDesignWorks (Figs 3–6)"],
        ["Section 3", "Financial Analysis, 3-Statement Model & GTF Inflection", "IFRS vs. Adjusted Bridge, GTF Cash Wind-Down, Net Cash Deleveraging, Scenarios (Figs 7–14)"],
        ["Section 4", "Industry Overview, Competition, TAM & Risk Assessment", "Global Propulsion/MRO TAM, 8-Peer Moat Analysis, USD/EUR FX Sensitivity, 12 Risks (Figs 15–16)"],
        ["Section 5", "Institutional Valuation Analysis & 12M Price Target", "EUR Gross-Cap WACC (7.78%), 5Y DCF, 5×5 Sensitivities, 8-Peer Comps, Football Field (Figs 17–22)"],
        ["Appendix A", "Extended Financial Statements (FY2022A–FY2030E)", "Full Segment Revenue, IFRS IS, Cash Flow Statement & Balanced BS (Check = €0.00)"],
        ["Appendix B", "Primary Data Sources & Hyperlinked References", "MTU Filings (FY23–9M26, CMD Nov 30, 2026), EQS Releases, Fitch/Moody's, Yahoo Finance"],
        ["Appendix C", "Mandatory Disclosures, Disclaimers & Analyst Sign-Off", "Draft Review Notice, IFRS/Adjusted Basis, Rating Scale & Compliance Clearance Block"],
    ]
    add_styled_table(
        doc,
        ["Section", "Report Module", "Key Contents & Embedded Visuals (Figures 1–22)"],
        toc_rows,
        col_widths=[0.95, 2.35, 3.80],
        right_align_from=3,
        font_size=8.0,
    )

    add_callout(
        doc,
        "Model Audit & Accounting Integrity Verification:",
        "All financial metrics, valuation outputs, and figures in this draft are extracted directly from the LibreOffice-recalculated "
        "workbook MTXGn.DE_Financial_Model_2026-11-30.xlsx (9 tabs, 1,410 live Excel formulas, 0 errors, 0 uncached formulas, "
        "Balance Sheet check = €0.00 and Cash Tie-Out = €0.00 across FY2022A–FY2030E under Bear, Base, and Bull cases; "
        "validate_dcf.py status = PASS). Primary statements follow IFRS (EUR) with Stock-Based Compensation strictly expensed, "
        "supplemented by full Adjusted Revenue / Adjusted EBIT / Adjusted Net Income reconciliation memos.",
    )

    # =========================================================================
    # SECTION 1: EXECUTIVE INVESTMENT THESIS, CATALYSTS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. Executive Investment Thesis, Catalysts & Key Risks")
    add_body(
        doc,
        "We initiate coverage on **MTU Aero Engines AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE)** with a **BUY** rating "
        "and a **12-month target price of €431.00** (raw blended €430.89), implying **+21.8% price return** (+23.1% total "
        "return including an estimated 1.3% FY26E dividend yield) from the November 27, 2026 XETRA closing price of **€353.90**. "
        "MTU is Germany's sole sovereign commercial and military aero-engine manufacturer and the world's #1 independent "
        "commercial engine MRO provider — entering a historic 2027 free cash flow inflection as GTF powder metal settlements conclude.",
    )

    add_h2(doc, "1.1 Four Structural Pillars of the Investment Case")
    pillars = [
        "**Pillar 1 — The 2027 GTF Powder Metal Cash Conversion Inflection (CCR 39% → 81%+):** Following the ~€1.0B FY2023 GTF powder metal charge, customer compensation outflows suppressed MTU's Cash Conversion Rate (CCR = FCF / Adjusted Net Income) to 24.0% in FY24A and 39.0% in FY25A. With the final ~€225M GTF cash settlement concluding in FY26E and expansion CapEx normalizing from 5.4% to 4.2% of revenue, we model Levered FCF surging **+67.1% YoY from €542.5M (FY26E, 54.6% CCR) to €906.6M (FY27E, 81.4% CCR)** and **€1,390.6M by FY30E (91.7% CCR)**, matching management's November 30, 2026 CMD target of €1.3–€1.5B (80%–100% CCR) [ASSUMPTION].",
        "**Pillar 2 — Irreplaceable Propulsion RRSP Moat & €29.8B Backlog (>3.1 Years Visibility):** MTU holds ~18% Risk-and-Revenue-Sharing Partnership (RRSP) stakes on Pratt & Whitney's PW1100G-JM GTF (A320neo), V2500 (A320ceo), GEnx (787/747-8), GE9X (777X), and PW800, commanding ~29% OEM Adjusted EBIT margins from long-tail aftermarket spare parts. Combined with #1 global independent MRO scale (MTU Maintenance Zhuhai, Hannover, Fort Worth, Serbia), MTU's **€29.8B backlog** (Sep 30, 2026) underwrites a **9.2% 5-year revenue CAGR** to €13.52B by FY30E [ASSUMPTION].",
        "**Pillar 3 — Sovereign European Defense Rearmament & MRO Margin Scaling:** Despite the 2026 cancellation of the Franco-German FCAS program, German and NATO defense spending supports high-single-digit Military Engine compounding (EJ200 Eurofighter Tranche 4/5, TP400 A400M, T408 CH-53K, plus the newly acquired AeroDesignWorks propulsion unit). Meanwhile, Commercial MRO Adjusted EBIT margins expand from **7.9% (FY25A)** toward **9.1% by FY30E** as higher-margin third-party shop visits and GTF Advantage durability kits scale.",
        "**Pillar 4 — Deep Valuation Disconnect (42% Peer EV/EBITDA Discount) & Net Cash Inflection:** Trading at **11.2x LTM EV/EBITDA** and **17.3x FY27E P/E** versus the 8-peer aerospace median of **19.3x EV/EBITDA** and **24.4x Forward P/E**, MTU is priced as if GTF cash drag were permanent. Flipping to **€291M Net Cash in FY27E** (expanding to **€2.63B Net Cash by FY30E**) restores MTU's 40% dividend payout target (DPS compounding from €3.60 FY25A to €11.26 FY30E) and catalyzes multiple re-rating toward €431 [ASSUMPTION].",
    ]
    for pil in pillars:
        add_bullet(doc, pil, glyph="■ ")

    fig_counter[0] += 1  # Figure 2
    add_figure(
        doc,
        fig_counter[0],
        "chart_02_revenue_and_growth.png",
        "MTU Aero Engines Adjusted Revenue Trajectory & YoY Growth (FY2022A–FY2030E)",
        "Source: MTU FY22–FY25 Annual Reports & 9M 2026 Release; MTXGn.DE_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "1.2 Summary Risk & Disconfirming Evidence Framework")
    top_risks = [
        ["Pratt & Whitney / GTF Concentration", "Medium / High", "GTF represents MTU's single largest OEM program (~18% RRSP); fresh durability issues or inspection extensions beyond FY26 would delay CCR normalization."],
        ["USD/EUR FX Volatility", "High / Medium", "Over 80% of revenue is USD-denominated (~75% natural USD cost hedge; $1.9B FY26 forward book @ 1.13). Sustained EUR > $1.20 compresses unhedged post-2028 EBIT."],
        ["MRO Margin & Lease Mix Drag", "Medium / Medium", "Higher share of lower-margin GTF warranty shop visits vs. third-party MRO could cap MRO Adjusted EBIT margin below the 8.5%–9.5% 2030 target."],
        ["Supply Chain & Casting Bottlenecks", "Medium / High", "Forging/casting constraints across isothermal nickel alloys and single-crystal HPT blades could slow commercial OE & spare parts deliveries."],
        ["Executive Transition & Defense Pivot", "Low / Medium", "CEO Dr. Johannes Bussmann succeeded Lars Wagner in 2025; post-FCAS national/NATO next-gen engine roadmap requires execution discipline."],
    ]
    add_styled_table(
        doc,
        ["Key Risk Factor", "Prob. / Impact", "Analytical Transmission & Monitoring Trigger"],
        top_risks,
        col_widths=[1.85, 1.05, 4.20],
        right_align_from=3,
        font_size=7.9,
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (RESEARCH DOC SECTIONS 1–5 + FIGURES 3–6)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. Company 101: Business Model, Governance, Programs & GTM")
    res_md_text = RESEARCH_MD.read_text(encoding="utf-8")
    sec2_hooks = {
        "1. COMPANY OVERVIEW": [
            (
                "chart_03_revenue_by_product_stacked_area.png",
                "Adjusted Revenue by Operating Segment: OEM Engine Business vs. Commercial MRO (FY2022A–FY2030E)",
                "Source: MTU FY22–FY25 Annual Reports; MTXGn.DE_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
            ),
            (
                "chart_04_revenue_by_geography_stacked_bar.png",
                "Reported IFRS Revenue by Geographic Region (FY2022A–FY2030E)",
                "Source: MTU FY22–FY25 Annual Reports Geographic Footnotes; FY26E–FY30E Base Case [ASSUMPTION].",
            ),
        ],
        "4. PRODUCTS & SERVICES": [
            (
                "chart_05_segment_ebit_and_margins.png",
                "Segment Profitability Divergence: High-Margin OEM Annuity (~29%) vs. Scaling MRO (8.0%→9.1%)",
                "Source: MTU FY23–9M26 IR Releases & Nov 30, 2026 CMD Segment Targets; FY26E–30E [ASSUMPTION].",
            ),
            (
                "chart_06_order_backlog_and_coverage.png",
                "Multi-Year Order Backlog (€B) & Production Coverage (>3.1 Years Visibility)",
                "Source: MTU FY23–9M26 IR Releases (€29.8B at Sep 30, 2026); FY26E–30E Base Case [ASSUMPTION].",
            ),
        ],
    }
    render_markdown_sections(
        doc,
        res_md_text,
        include_headings={
            "1. COMPANY OVERVIEW",
            "2. COMPANY HISTORY",
            "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE",
            "4. PRODUCTS & SERVICES",
            "5. CUSTOMERS & GO-TO-MARKET",
        },
        chart_hooks=sec2_hooks,
        fig_counter=fig_counter,
    )

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, 3-STATEMENT MODEL & GTF INFLECTION (FIGS 7–14)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. Financial Analysis, 3-Statement Projections & GTF Cash Inflection")

    add_h2(doc, "3.1 IFRS vs. Adjusted Accounting Reconciliation & Margin Expansion")
    add_body(
        doc,
        "A rigorous institutional analysis of MTU Aero Engines requires explicitly separating statutory **Reported IFRS** "
        "results from management's **Adjusted** KPIs. In FY2023A, MTU booked ~€1.0B in special items tied to the Pratt & "
        "Whitney GTF powdered-metal inspection program, depressing Reported IFRS Revenue to **€5,363M** (vs. €6,326M Adjusted) "
        "and Reported IFRS EBIT to **−€161M** (vs. +€818M Adjusted). As special items wound down in FY2024A–9M 2026A, IFRS and "
        "Adjusted metrics converged tightly (FY2025A IFRS EBIT €1,379M vs. Adjusted EBIT €1,351M; LTM 9M 2026A IFRS EBIT €1,350M "
        "vs. Adjusted EBIT €1,398M). Throughout our forecast (FY26E–FY30E), we conservatively treat Stock-Based Compensation as "
        "fully expensed inside IFRS EBIT and align forecast Adjusted EBIT with IFRS EBIT (zero fabricated add-backs) [ASSUMPTION].",
    )

    cols_hist = [2, 3, 4, 5, 6]  # FY22A, FY23A, FY24A, FY25A, LTM 9M26A
    ifrs_headers = ["Reconciliation Metric (€M, except EPS)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 9M26A"]
    ifrs_rows = [
        ["Adjusted Revenue"] + [fmt_m(rm.cell(14, c).value) for c in cols_hist],
        ["Reported IFRS Revenue"] + [fmt_m(is_.cell(6, c).value) for c in cols_hist],
        ["Special Items / PPA / FX Adj. on Revenue"] + [fmt_m(rm.cell(16, c).value) for c in cols_hist],
        ["Adjusted EBIT"] + [fmt_m(is_.cell(41, c).value) for c in cols_hist],
        ["  Adjusted EBIT Margin (%)"] + [fmt_pct(is_.cell(42, c).value) for c in cols_hist],
        ["Reported IFRS EBIT"] + [fmt_m(is_.cell(18, c).value) for c in cols_hist],
        ["  Reported IFRS EBIT Margin (%)"] + [fmt_pct(is_.cell(19, c).value) for c in cols_hist],
        ["Adjusted Net Income"] + [fmt_m(is_.cell(43, c).value) for c in cols_hist],
        ["Reported IFRS Net Income (Parent)"] + [fmt_m(is_.cell(31, c).value) for c in cols_hist],
        ["Reported IFRS Diluted EPS (€)"] + [fmt_eur(is_.cell(36, c).value) for c in cols_hist],
        ["**Free Cash Flow (CFO − CapEx)**"] + [f"**{fmt_m(cf.cell(33, c).value)}**" for c in cols_hist],
        ["MTU IR-Defined Cash Flow (Memo)"] + [fmt_m(cf.cell(35, c).value) for c in cols_hist],
    ]
    add_styled_table(
        doc,
        ifrs_headers,
        ifrs_rows,
        col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_last_row=False,
        font_size=7.4,
    )

    fig_counter[0] += 1  # Figure 7
    add_figure(
        doc,
        fig_counter[0],
        "chart_07_ifrs_vs_adjusted_ebit_bridge.png",
        "Reported IFRS EBIT vs. Adjusted EBIT Reconciliation (Post-GTF Convergence)",
        "Source: MTU FY22–FY25 Annual Reports & 9M 2026 Quarterly Statement; FY26E Base Case [ASSUMPTION].",
    )
    fig_counter[0] += 1  # Figure 8
    add_figure(
        doc,
        fig_counter[0],
        "chart_08_gross_and_ebitda_margins.png",
        "Consolidated Gross Margin, IFRS EBITDA Margin & Adjusted EBIT Margin Progression (FY2022A–FY2030E)",
        "Source: MTU IFRS Financial Statements; MTXGn.DE_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "3.2 The 2027 GTF Powder Metal Cash Outflow Inflection & CapEx Normalization")
    add_body(
        doc,
        "The single most underappreciated fundamental catalyst in the MTU Aero Engines equity story is the **2027 Cash Conversion "
        "Rate (CCR) inflection**. While MTU accrued the majority of its ~€1.0B GTF powdered-metal liability on the FY2023 P&L, "
        "cash compensation payments to airlines stretched across FY2024–FY2026. This compressed MTU's IR-defined Free Cash Flow "
        "to **€183M (24.0% CCR)** in FY24A and **€378M (39.0% CCR)** in FY25A (IFRS CFO − CapEx: €74M FY24A, €333M FY25A) — "
        "masking the true underlying earnings power of the business. Management confirmed in 2026 that the final ~€225M (~$250M) "
        "tranche of GTF cash settlements completes in FY26E. Simultaneously, peak expansion CapEx across Munich, Serbia, Fort Worth, "
        "and Zhuhai MRO facilities tapers from **5.4% of revenue in FY26E (€519M)** to **4.2% by FY30E (€568M)**. As a result, "
        "Base Case Levered FCF inflects from **€542.5M (54.6% CCR) in FY26E** to **€906.6M (81.4% CCR) in FY27E** and **€1,390.6M "
        "(91.7% CCR) in FY30E** — directly matching management's November 30, 2026 Capital Markets Day guidance of €1.3–€1.5B FCF "
        "and 80%–100% CCR [ASSUMPTION].",
    )

    fig_counter[0] += 1  # Figure 9
    add_figure(
        doc,
        fig_counter[0],
        "chart_09_gtf_outflow_and_fcf_ccr_inflection.png",
        "The 2027 Cash Inflection: GTF Powder Metal Wind-Down Drives FCF Surge & CCR Expansion (24% → 92%)",
        "Source: MTU FY23–9M26 IR Releases, Nov 30, 2026 CMD & Cash Flow Statement tab; FY26E–30E [ASSUMPTION].",
    )
    fig_counter[0] += 1  # Figure 10
    add_figure(
        doc,
        fig_counter[0],
        "chart_10_capex_and_rd_intensity.png",
        "Capital Expenditure & R&D Investment Profile (Peak Expansion CapEx Normalizing Post-FY26)",
        "Source: MTU IFRS Statements; MTXGn.DE_Financial_Model_2026-11-30.xlsx Base Case [ASSUMPTION].",
    )

    add_h2(doc, "3.3 Balance Sheet Deleveraging, Convertible Bond Treatment & Dividend Recovery")
    add_body(
        doc,
        "As of September 30, 2026, MTU carries **€2,670M in Total Gross Financial Debt** — explicitly separated in our model "
        "between **€2,200M Corporate Financial Debt** (comprising the €750M 3.875% 2031 Eurobond, €500M 3.00% 2025/refinanced "
        "tranches, promissory notes, and the January 8, 2026 **€600M 0.00% Senior Unsecured Convertible Bond due July 15, 2033**) "
        "and **€470M IFRS 16 Lease Liabilities**. Against **€1,563M Cash & Equivalents**, Model Net Financial Debt stands at "
        "**€1,107M** (0.61x LTM IFRS EBITDA), underpinned by **Moody's Baa2 (Stable)** and **Fitch BBB (Stable)** investment-grade "
        "credit ratings. Crucially, the January 2026 2033 Convertible Bond carries an initial conversion price of **€578.2891** "
        "(+63.4% out-of-the-money vs. €353.90), making it strictly **anti-dilutive** under the if-converted method; we keep 100% "
        "of the bond inside Gross Debt and maintain **53.871M diluted shares** with zero double-counting. Post-GTF cash generation "
        "flips MTU to **€291M Net Cash in FY27E** and **€2,628M Net Cash by FY30E**, enabling a full restoration of the **40% "
        "dividend payout target** (DPS compounding from €3.60 in FY25A to **€11.26 by FY30E**) [ASSUMPTION].",
    )

    fig_counter[0] += 1  # Figure 11
    add_figure(
        doc,
        fig_counter[0],
        "chart_11_net_debt_to_net_cash_deleveraging.png",
        "Balance Sheet Deleveraging Path: Inflection from Net Debt to Net Cash in FY2027E",
        "Source: MTU Balance Sheets (Gross Debt incl. IFRS 16 Leases minus Cash); FY26E–30E Base Case [ASSUMPTION].",
    )
    fig_counter[0] += 1  # Figure 12
    add_figure(
        doc,
        fig_counter[0],
        "chart_12_dividend_and_payout_recovery.png",
        "Capital Return Recovery: Dividend per Share Compounding as Payout Ratio Restores to 40%",
        "Source: MTU AGM Declarations (FY22–FY25A €3.60) & Nov 30, 2026 CMD 40% Target; FY26E–30E [ASSUMPTION].",
    )
    fig_counter[0] += 1  # Figure 13
    add_figure(
        doc,
        fig_counter[0],
        "chart_13_debt_maturity_and_capital_structure.png",
        "Gross Debt Composition (Corporate Debt vs. IFRS 16 Leases) & Long-Dated Maturity Ladder",
        "Source: MTU 9M 2026 Release, Jan 8, 2026 EQS Convertible Bond Release & Fitch Rating Report (Aug 2026).",
    )

    add_h2(doc, "3.4 Projection Assumptions & Bear / Base / Bull Scenario Trajectories")
    add_body(
        doc,
        "Our dynamic `Scenarios` engine (`Case = 1 Bear, 2 Base, 3 Bull`) stress-tests MTU across commercial narrowbody "
        "spares demand, GTF durability execution, MRO capacity ramp, and USD/EUR FX regimes. All scenarios maintain exact "
        "balance-sheet and cash tie-outs (`€0.00` check across FY2022A–FY2030E). In the **Base Case**, Adjusted Revenue grows "
        "at a **9.2% CAGR** to **€13,521M** in FY30E (Adjusted EBIT €2,062M / 15.3%, Levered FCF €1,391M). The **Bull Case** "
        "models **€15,193M** FY30E revenue (+11.8% CAGR), **€2,526M** EBIT (16.6%), and **€1,730M** FCF; the **Bear Case** "
        "stress-tests an extended GTF/FX slowdown yielding **€11,881M** revenue (+6.4% CAGR), **€1,599M** EBIT (13.5%), and "
        "**€1,073M** FCF [ASSUMPTION].",
    )

    fig_counter[0] += 1  # Figure 14
    add_figure(
        doc,
        fig_counter[0],
        "chart_14_bear_base_bull_financials.png",
        "Bear / Base / Bull Scenario FY2030E Revenue, Adjusted EBIT & Levered FCF Comparison",
        "Source: MTXGn.DE_Financial_Model_2026-11-30.xlsx Scenarios tab (Case=1/2/3 audited outputs) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4: INDUSTRY, COMPETITION, TAM & FULL RISK ASSESSMENT (FIGS 15–16)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. Industry Overview, Competitive Landscape, TAM & Risk Assessment")
    sec4_res_hooks = {
        "8. MARKET OPPORTUNITY (TAM)": [
            (
                "chart_15_tam_aerospace_propulsion_mro.png",
                "Global Aerospace Propulsion & Engine MRO Total Addressable Market Evolution (2025E–2030E)",
                "Source: Synthesized from IATA, Oliver Wyman Fleet & MRO Forecast, SIPRI & MTU CMD 2026 [ASSUMPTION].",
            ),
        ],
        "9. RISK ASSESSMENT": [
            (
                "chart_16_fx_sensitivity_usd_eur.png",
                "USD/EUR Foreign Exchange Sensitivity (~75% Natural USD Cost Hedge + $1.9B FY26 Forward Book)",
                "Source: MTU FY2025 Investor Presentation (2026-02-24) & Q3 2026 Guidance (USD/EUR 1.15 base; spot 1.0972).",
            ),
        ],
    }
    render_markdown_sections(
        doc,
        res_md_text,
        include_headings={
            "6. INDUSTRY OVERVIEW",
            "7. COMPETITIVE LANDSCAPE",
            "8. MARKET OPPORTUNITY (TAM)",
            "9. RISK ASSESSMENT",
        },
        chart_hooks=sec4_res_hooks,
        fig_counter=fig_counter,
    )

    # =========================================================================
    # SECTION 5: INSTITUTIONAL VALUATION ANALYSIS & PRICE TARGET (FIGS 17–22)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "5. Institutional Valuation Analysis & 12-Month Price Target")
    val_md_text = VAL_MD.read_text(encoding="utf-8")
    sec5_hooks = {
        "3. DISCOUNTED CASH FLOW": [
            (
                "chart_28_dcf_sensitivity_heatmap.png",
                "DCF 5×5 Sensitivity Heatmap — Implied Share Price (€/share) by WACC vs. Terminal Growth Rate",
                "Source: MTXGn.DE_Financial_Model_2026-11-30.xlsx DCF tab (live SUMPRODUCT grid; center = €411.81 vs. €353.90 market).",
            ),
            (
                "chart_29_dcf_ev_to_equity_waterfall.png",
                "Base Case DCF Enterprise-to-Equity Value Bridge (€23,349M EV → €22,185M Equity = €411.81/sh)",
                "Source: MTXGn.DE_Financial_Model_2026-11-30.xlsx DCF tab (WACC 7.78%, g 2.50%, EOY t=5.0, 53.871M diluted shares).",
            ),
        ],
        "4. COMPARABLE COMPANY ANALYSIS": [
            (
                "chart_30_comps_growth_vs_ev_ebitda.png",
                "Valuation Disconnect: Peer EBITDA Margin vs. LTM EV/EBITDA Scatter (MTU at ~42% Discount)",
                "Source: Yahoo Finance peer closes (Nov 27, 2026) & Comparable Companies tab (MTU IFRS LTM EBITDA = €1,805M).",
            ),
            (
                "chart_31_peer_multiples_comparison.png",
                "Global Aerospace Propulsion & Defense Peer Multiples Comparison (LTM EV/EBITDA & Forward P/E)",
                "Source: Yahoo Finance (Nov 27, 2026) & Comparable Companies tab (8-peer medians: 19.3x EV/EBITDA, 24.4x Fwd P/E).",
            ),
        ],
        "5. VALUATION RECONCILIATION": [
            (
                "chart_32_valuation_football_field.png",
                "MTU Aero Engines Multi-Methodology Valuation Football Field (€431.00 12M Target Price)",
                "Source: MTXGn.DE_Financial_Model_2026-11-30.xlsx Valuation Summary tab (50% DCF / 25% EV/EBITDA / 25% P/E).",
            ),
            (
                "chart_33_scenario_implied_prices.png",
                "Bear / Base / Bull & Probability-Weighted Implied Share Prices (3.5:1 Upside/Downside Ratio)",
                "Source: MTXGn.DE_Financial_Model_2026-11-30.xlsx Valuation Summary & Scenarios tabs [ASSUMPTION].",
            ),
        ],
    }
    render_markdown_sections(doc, val_md_text, chart_hooks=sec5_hooks, fig_counter=fig_counter)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2022A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix A: Extended Financial Statements (FY2022A–FY2030E)")
    # Select 9 annual columns: B(2)=FY22A, C(3)=FY23A, D(4)=FY24A, E(5)=FY25A, G(7)=FY26E, H(8)=FY27E, I(9)=FY28E, J(10)=FY29E, K(11)=FY30E
    cols_9 = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    yr_hdrs = ["Line Item (€M)"] + [str(rm.cell(5, c).value).replace("FY20", "FY") for c in cols_9]
    w9 = [1.88] + [0.58] * 9

    add_h2(doc, "A.1 Segment Revenue & Consolidated IFRS Income Statement (FY2022A–FY2030E)")
    is_rows = [
        ["Commercial Engine Business (OEM)"] + [fmt_m(rm.cell(6, c).value) for c in cols_9],
        ["Military Engine Business (OEM)"] + [fmt_m(rm.cell(8, c).value) for c in cols_9],
        ["Commercial Maintenance (MRO)"] + [fmt_m(rm.cell(11, c).value) for c in cols_9],
        ["Consolidation / Eliminations"] + [fmt_m(rm.cell(13, c).value) for c in cols_9],
        ["**Total Adjusted Revenue**"] + [f"**{fmt_m(rm.cell(14, c).value)}**" for c in cols_9],
        ["**Total Reported IFRS Revenue**"] + [f"**{fmt_m(is_.cell(6, c).value)}**" for c in cols_9],
        ["IFRS Gross Profit"] + [fmt_m(is_.cell(9, c).value) for c in cols_9],
        ["  IFRS Gross Margin (%)"] + [fmt_pct(is_.cell(10, c).value) for c in cols_9],
        ["Profit from Equity-Accounted JVs"] + [fmt_m(is_.cell(17, c).value) for c in cols_9],
        ["**Operating Income (EBIT, IFRS)**"] + [f"**{fmt_m(is_.cell(18, c).value)}**" for c in cols_9],
        ["Memo: Adjusted EBIT"] + [fmt_m(is_.cell(41, c).value) for c in cols_9],
        ["  Adjusted EBIT Margin (%)"] + [fmt_pct(is_.cell(42, c).value) for c in cols_9],
        ["Reported IFRS EBITDA"] + [fmt_m(is_.cell(21, c).value) for c in cols_9],
        ["Pre-Tax Income (EBT, IFRS)"] + [fmt_m(is_.cell(26, c).value) for c in cols_9],
        ["**Net Income (MTU Parent, IFRS)**"] + [f"**{fmt_m(is_.cell(31, c).value)}**" for c in cols_9],
        ["Diluted EPS (IFRS, €)"] + [fmt_eur(is_.cell(36, c).value) for c in cols_9],
        ["Dividend Per Share (€)"] + [fmt_eur(is_.cell(45, c).value) for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, is_rows, col_widths=w9, font_size=6.6)

    add_h2(doc, "A.2 Integrated Cash Flow Statement Summary (FY2022A–FY2030E)")
    cf_rows = [
        ["Net Income (IFRS Total)"] + [fmt_m(cf.cell(6, c).value) for c in cols_9],
        ["Depreciation & Amortization"] + [fmt_m(cf.cell(7, c).value) for c in cols_9],
        ["Change in Working Cap. & Provisions"] + [
            fmt_m(sum(float(cf.cell(r, c).value or 0) for r in [8, 9, 10, 11, 12, 13])) for c in cols_9
        ],
        ["**Cash Flow from Operations (CFO)**"] + [f"**{fmt_m(cf.cell(14, c).value)}**" for c in cols_9],
        ["Capital Expenditures (PP&E/Intang.)"] + [fmt_m(cf.cell(16, c).value) for c in cols_9],
        ["**Levered Free Cash Flow (CFO−CapEx)**"] + [f"**{fmt_m(cf.cell(33, c).value)}**" for c in cols_9],
        ["MTU Reported FCF (IR Basis)"] + [fmt_m(cf.cell(35, c).value) for c in cols_9],
        ["Cash Conversion Rate (CCR, %)"] + [fmt_pct(cf.cell(36, c).value) for c in cols_9],
        ["Memo: GTF Powder Metal Outflow"] + [fmt_m(cf.cell(37, c).value) for c in cols_9],
        ["Dividends Paid to Shareholders"] + [fmt_m(cf.cell(23, c).value) for c in cols_9],
        ["Ending Cash & Equivalents"] + [fmt_m(cf.cell(29, c).value) for c in cols_9],
        ["Cash Tie-Out Check vs. BS (=0.00)"] + [f"{float(cf.cell(30, c).value or 0):.2f}" for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, cf_rows, col_widths=w9, font_size=6.6)

    add_h2(doc, "A.3 Integrated Consolidated Balance Sheet Summary (FY2022A–FY2030E)")
    bs_rows = [
        ["Cash and Cash Equivalents"] + [fmt_m(bs.cell(6, c).value) for c in cols_9],
        ["Short-Term Financial Assets"] + [fmt_m(bs.cell(7, c).value) for c in cols_9],
        ["Accounts Receivable, Net"] + [fmt_m(bs.cell(8, c).value) for c in cols_9],
        ["Inventories"] + [fmt_m(bs.cell(9, c).value) for c in cols_9],
        ["PP&E, Net"] + [fmt_m(bs.cell(12, c).value) for c in cols_9],
        ["Goodwill & Intangibles"] + [fmt_m(bs.cell(13, c).value) for c in cols_9],
        ["Equity-Method JVs (Zhuhai / EME)"] + [fmt_m(bs.cell(14, c).value) for c in cols_9],
        ["**TOTAL ASSETS**"] + [f"**{fmt_m(bs.cell(17, c).value)}**" for c in cols_9],
        ["Corporate Financial Debt (ex-Leases)"] + [fmt_m(bs.cell(42, c).value) for c in cols_9],
        ["IFRS 16 Lease Liabilities"] + [fmt_m(bs.cell(43, c).value) for c in cols_9],
        ["Total Gross Financial Debt"] + [fmt_m(bs.cell(44, c).value) for c in cols_9],
        ["Current Provisions (incl. GTF) & OCL"] + [fmt_m(bs.cell(23, c).value) for c in cols_9],
        ["Total Equity (incl. NCI)"] + [fmt_m(bs.cell(37, c).value) for c in cols_9],
        ["**TOTAL LIABILITIES & EQUITY**"] + [f"**{fmt_m(bs.cell(38, c).value)}**" for c in cols_9],
        ["Balance Sheet Check (A − L&E)"] + [f"{float(bs.cell(39, c).value or 0):.2f}" for c in cols_9],
        ["**Net Financial Debt / (Net Cash)**"] + [f"**{fmt_m(bs.cell(45, c).value)}**" for c in cols_9],
    ]
    add_styled_table(doc, yr_hdrs, bs_rows, col_widths=w9, bold_last_row=True, font_size=6.6)

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & HYPERLINKED REFERENCES
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix B: Primary Data Sources & Hyperlinked References")
    add_body(
        doc,
        "Every historical figure, guidance benchmark, credit rating, bond term, and peer multiple in this initiating coverage "
        "report is verified directly against primary public filings, official company press releases, and live market feeds. "
        "Clickable source links are provided below for institutional auditability.",
    )
    sources = [
        (
            "MTU Aero Engines Capital Markets Day 2026 Release (Nov 30, 2026)",
            "https://www.mtu.de/news-media/press-releases/",
            "2030 strategic targets: €13–€14B revenue, 14.5%–15.5% Adjusted EBIT margin, €1.3–€1.5B FCF (80%–100% CCR), 40% dividend payout restoration.",
        ),
        (
            "MTU Aero Engines 9M 2026 Quarterly Statement (Oct 22, 2026)",
            "https://www.mtu.de/investor-relations/financial-reports/",
            "9M 2026A Adj. Rev €7,100M (+13%), Adj. EBIT €1,089M (15.3%), FCF €276M, Backlog €29.8B, Cash €1,563M, Net Financial Debt €1,076M (IR), updated FY26 guidance.",
        ),
        (
            "MTU Aero Engines H1 2026 Interim Report (Jul 23, 2026)",
            "https://www.mtu.de/investor-relations/financial-reports/",
            "H1 2026A segment split, MRO capacity expansions (Fort Worth, Serbia, Zhuhai), AeroDesignWorks acquisition integration, IFRS 16 lease schedule.",
        ),
        (
            "MTU Aero Engines FY2025 Annual Report & Investor Slides (Feb 24, 2026)",
            "https://www.mtu.de/investor-relations/financial-reports/",
            "Audited FY2025A IFRS & Adjusted statements (Adj. Rev €8,717M, IFRS Rev €8,763M, Adj. EBIT €1,354M, IFRS EBIT €1,334M, FCF €378M, DPS €3.60), USD/EUR hedge book ($1.9B @ 1.13).",
        ),
        (
            "EQS Ad-Hoc: €600M 2033 Convertible Bond & 2027 Redemption (Jan 8 & Jan 30, 2026)",
            "https://www.eqs-news.com/",
            "€600M 0.00% Senior Unsecured Convertible Bonds due Jul 15, 2033 (105% redemption, €578.2891 conversion price, anti-dilutive); 92.88% tender & early redemption of 2027 CB.",
        ),
        (
            "Credit Rating Actions — Moody's (Aug 27, 2025) & Fitch (Aug 12, 2026)",
            "https://www.fitchratings.com/",
            "Moody's Baa2 (Stable) upgrade and Fitch BBB (Stable) affirmation; €750M 3.875% Sep 2031 benchmark Eurobond trading at 3.97% YTW.",
        ),
        (
            "Yahoo Finance Live Market, FX & 8-Peer Comps Snapshot (Nov 27, 2026)",
            "https://finance.yahoo.com/quote/MTX.DE/",
            "XETRA MTX.DE close €353.90, 52W €265.20–€400.21, 53.871M shares, EUR/USD 1.0972, GBP/EUR 1.1904, peer multiples (SAF.PA, GE, RR.L, RTX, HWM, TDG, AIR.PA, BA.L).",
        ),
        (
            "Bundesbank / Eurozone 10Y Bund Yield Reference (Nov 2026)",
            "https://www.bundesbank.de/",
            "10-Year German Federal Bund benchmark yield at 3.25% (late November 2026 range 3.21%–3.28%) used as EUR risk-free rate in WACC build.",
        ),
    ]

    src_tbl = doc.add_table(rows=1 + len(sources), cols=2)
    src_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    src_tbl.autofit = False
    set_table_borders(src_tbl)
    sw = [2.65, 4.45]
    for j, h in enumerate(["Primary Source & Publication Date (Clickable Link)", "Verified Quantitative & Qualitative Inputs"]):
        c = src_tbl.rows[0].cells[j]
        c.width = Inches(sw[j])
        set_cell_bg(c, HEX_NAVY)
        set_cell_margins(c, top=48, bottom=48, left=60, right=60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        r.font.name = "Carlito"
        r.font.size = Pt(7.9)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE
    src_tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    for idx, (label, url, desc) in enumerate(sources):
        row = src_tbl.rows[idx + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = HEX_ALT_ROW if idx % 2 == 1 else "FFFFFF"
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Inches(sw[0]), Inches(sw[1])
        set_cell_bg(c0, bg)
        set_cell_bg(c1, bg)
        set_cell_margins(c0, top=40, bottom=40, left=60, right=60)
        set_cell_margins(c1, top=40, bottom=40, left=60, right=60)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        add_hyperlink(p0, label, url, font_size=7.8)
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(desc)
        r1.font.name = "Carlito"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES, DISCLAIMERS & ANALYST SIGN-OFF
    # =========================================================================
    add_section_banner(doc, "Appendix C: Mandatory Disclosures, Disclaimers & Analyst Sign-Off")
    add_callout(
        doc,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE):",
        "This initiating coverage report draft has been prepared solely for internal institutional equity research review "
        "and financial modeling workflows. It has NOT been approved for external publication, client distribution, or "
        "solicitation to buy, sell, or hold any security. Analyst attribution is held as [ANALYST NAME — REVIEW REQUIRED] "
        "pending formal human analyst sign-off and regulatory compliance clearance.",
        bg_hex=HEX_WARN_BG,
        border_hex="D97706",
    )
    disclosures = [
        "**Standardized Rating Definitions:** Investment ratings are assigned strictly based on 12-month implied price return from the prevailing market close: **BUY** = implied return ≥ +15.0%; **HOLD** = implied return between −10.0% and +15.0%; **SELL** = implied return ≤ −10.0%. At €353.90 (XETRA: MTX.DE, Nov 27, 2026) with a €431.00 12-month target price (+21.8% implied price return), MTU Aero Engines AG qualifies as **BUY**.",
        "**IFRS Primary Basis & Non-IFRS (Adjusted) Separation:** Primary financial statements, DCF unlevered cash flows, and balance sheet debt bridges follow International Financial Reporting Standards (IFRS, EUR) with Stock-Based Compensation strictly expensed. Management's Adjusted Revenue, Adjusted EBIT, Adjusted Net Income, and Cash Conversion Rate (CCR) are explicitly separated and reconciled in Section 3.1 to prevent mixing bases.",
        "**Forward-Looking Statements & Explicit Assumptions:** All FY2026E–FY2030E projections, Bear/Base/Bull scenarios, EUR WACC inputs (Rf 3.25%, Beta 0.95, ERP 5.50%, Kd 4.00%), terminal growth rate (2.50%), exit multiple cross-check (14.0x), and target trading multiples (13.0x FY27E EV/EBITDA, 21.0x FY27E P/E) represent explicit analyst estimates marked [ASSUMPTION] and carry material execution, currency, supply-chain, and geopolitical risks.",
        "**No Fiduciary Duty or Conflict Representation:** This internal draft does not consider the specific investment objectives, financial situation, tax status, or risk tolerance of any individual investor and does not constitute personalized investment advice under MiFID II, MAR, SEC, or FINRA regulations.",
    ]
    for d in disclosures:
        add_bullet(doc, d, glyph="▪ ")

    signoff = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Supervisory Analyst / Compliance", "[PENDING INTERNAL APPROVAL]"],
        ["Coverage Status", "DRAFT — Pre-Publication Review", "Model & Verification Status", "recalc_xlsx PASS | validate_dcf PASS"],
    ]
    add_styled_table(
        doc,
        ["Sign-Off Field", "Status / Attribution", "Review Control", "Verification Status"],
        signoff,
        col_widths=[1.55, 2.00, 1.75, 1.80],
        right_align_from=4,
        font_size=7.8,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(
        f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB, "
        f"{fig_counter[0]} figures embedded)"
    )
    if fig_counter[0] != 22:
        raise RuntimeError(f"Expected 22 embedded figures, got {fig_counter[0]}!")


if __name__ == "__main__":
    main()
